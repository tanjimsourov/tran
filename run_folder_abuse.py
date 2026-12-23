"""One live, path-free CSV for every MP4 beneath the selected source folder."""
import argparse
import hashlib
from collections import Counter, defaultdict
from concurrent.futures import Future, ThreadPoolExecutor
from http.client import IncompleteRead
import json
import math
import ntpath
import os
from pathlib import Path
import re
import shutil
import socket
import ssl
import stat
import subprocess
import sys
import tempfile
import time
import threading
from urllib.error import HTTPError, URLError
import uuid

from download_reports import Client, file_hash
from export_catalog_abuse import FIELDS, duration_text
from run_live_abuse import SHA, process_snapshot, write_live_csv
from run_uploaded_batches import local_lock, route, signature, stage, write_plan


MAX_BATCH_BYTES = 60 * 1024**3
_retry_notice_lock = threading.Lock()
_retry_notice_at = 0.0


class BatchProgress:
    """Independent, throttled sequences for upload and results."""
    def __init__(self, total_batches, *, reporter=print, interval=3, clock=time.monotonic):
        self.total_batches = total_batches
        self.reporter = reporter
        self.interval = interval
        self.clock = clock
        self.last = {}
        self.lock = threading.Lock()

    def log(self, batch, phase, count, total, *, detail='', force=False, cap=100):
        pct = min(cap, 100 * count // total) if total else 100
        now = self.clock()
        key = (batch, phase)
        with self.lock:
            last = self.last.get(key)
            if not force and last is not None and now-last < self.interval:
                return
            self.last[key] = now
            self.reporter(f'[Batch {batch}/{self.total_batches}] {phase}: {pct:3d}% {detail}'.rstrip())


def workbook_tags(workbook):
    from openpyxl import load_workbook
    book = load_workbook(workbook, read_only=True)
    try:
        rows = iter(book['WithTag'].values)
        headers = [str(v).strip().lower() for v in next(rows)]
        keys = ('filename','title','artist','time')
        if any(headers.count(k)!=1 for k in keys):
            raise ValueError('Expected unique filename,title,artist,time fields in WithTag.')
        cols = [headers.index(k) for k in keys]
        tags = defaultdict(list)
        for row in rows:
            filename,title,artist,duration = (row[i] for i in cols)
            if isinstance(filename,str) and filename == ntpath.basename(filename):
                try:
                    dur = duration_text(duration)
                except ValueError:
                    dur = ''
                tags[ntpath.normcase(filename)].append([str(title or ''),str(artist or ''),dur])
        return {k:r[0] for k,r in tags.items() if len(r)==1}
    finally:
        book.close()


def media_metadata(file, ffprobe, preferred):
    title,artist,duration = preferred or ('','','')
    if ffprobe and not all((title,artist,duration)):
        try:
            completed = subprocess.run([ffprobe,'-v','error','-show_entries',
                 'format=duration:format_tags=title,artist,album_artist','-of','json',str(file)],
                 check=True,capture_output=True,text=True,encoding='utf-8',timeout=25)
            report = json.loads(completed.stdout).get('format',{})
            tags = {k.lower():v for k,v in report.get('tags',{}).items()}
            title = title or tags.get('title','')
            artist = artist or tags.get('artist','') or tags.get('album_artist','')
            if not duration:
                seconds = float(report.get('duration','nan'))
                if math.isfinite(seconds) and seconds > 0:
                    sec = round(seconds)
                    duration = f'{sec//3600:02d}:{sec//60%60:02d}:{sec%60:02d}'
        except (OSError,ValueError,subprocess.SubprocessError):
            pass
    return [title or file.stem,artist or '',duration or '']


def make_plan(state, source, client, chunk_size, workbook=None, *, refresh=False, folder_name=None, exclude_folder_contains=None, skip_titles_file=None, min_age_seconds=0, allow_empty=False):
    owner = {'source':str(source),'api':client.base,'size':chunk_size,
             'workbook':file_hash(workbook) if workbook else None}
    known_titles = set()
    if skip_titles_file:
        from openpyxl import load_workbook
        known_flags = {}
        book = load_workbook(skip_titles_file, read_only=True, data_only=True)
        try:
            rows = iter(book.active.values)
            if tuple(next(rows))[:2] != ('title', 'abuse'):
                raise ValueError('Known verdicts workbook needs title, abuse columns.')
            for row in rows:
                if row[0] is not None and row[1] in (0, 1):
                    key = str(row[0]).casefold()
                    if key in known_flags and known_flags[key] != row[1]:
                        raise ValueError(f'Conflicting known verdicts for {key}.')
                    known_flags[key] = int(row[1])
        finally:
            book.close()
        known_titles = set(known_flags)
    if folder_name is not None:
        owner['folder_name'] = folder_name.casefold()
    excluded = ()
    if exclude_folder_contains is not None:
        excluded = tuple(sorted({term.strip().casefold()
                                 for term in exclude_folder_contains.split(',')
                                 if term.strip()}))
        if not excluded:
            raise ValueError('The folder exclusion must contain at least one name fragment.')
        # Keep earlier single-term checkpoints compatible; order and case
        # changes in a list don't change the identity of a saved run.
        owner['exclude_folder_contains'] = ','.join(excluded)
    if state.exists() and not refresh:
        plan = json.loads(state.read_text(encoding='utf-8'))
        # Older plans included a hash of the mutable skip workbook. The output
        # workbook now grows during scanning, so that legacy identity field must
        # not prevent resuming the same source/API plan.
        plan['identity'].pop('skip_titles_hash', None)
        if plan['identity'] != owner:
            raise ValueError('Use the original folder/workbook/API or start a new output directory.')
        if excluded and any(
                any(term in part.casefold() for part in Path(item['path']).parts[:-1] for term in excluded)
                for batch in plan['batches'] for item in batch['files']):
            raise ValueError('Saved plan contains an excluded folder. Archive this plan before starting a new scan.')
        return plan
    if refresh:
        if not state.is_file():
            raise ValueError('No previous folder run exists to refresh in this output directory.')
        prior = json.loads(state.read_text(encoding='utf-8'))
        if (prior['identity'] != owner
                or len(prior['done']) != len(prior['batches'])):
            raise ValueError('Refresh requires a finished run for the same source root; otherwise resume it.')
    elif any((state.parent/name).exists() or (state.parent/name).is_symlink()
             for name in ('abuse_status.csv','abuse_status.xlsx','abuse_status.xls')):
        raise FileExistsError('Choose a new output directory; it already contains an abuse report.')
    def raise_walk_error(error):
        raise error
    files = []
    mp4_seen = 0
    skipped_known = 0
    skipped_writing = 0
    for root, dirs, names in os.walk(source, onerror=raise_walk_error, followlinks=False):
        root = Path(root)
        def normal_dir(name):
            folded = name.casefold()
            if any(term in folded for term in excluded):
                return False  # Prune the whole subtree without opening it.
            entry = root/name
            attrs = getattr(entry.lstat(), 'st_file_attributes', 0)
            return not entry.is_symlink() and not attrs & getattr(stat,'FILE_ATTRIBUTE_REPARSE_POINT',0x400)
        dirs[:] = [name for name in dirs if normal_dir(name)]
        if folder_name is not None and not any(
                part.casefold() == owner['folder_name'] for part in root.relative_to(source).parts):
            continue
        for name in names:
            p = root/name
            if p.suffix.lower() != '.mp4':
                continue
            mp4_seen += 1
            if p.stem.casefold() in known_titles:
                skipped_known += 1
                continue
            info = p.lstat()
            if min_age_seconds and time.time() - info.st_mtime < min_age_seconds:
                skipped_writing += 1
                continue
            if stat.S_ISREG(info.st_mode) and p.resolve().is_relative_to(source):
                files.append({'path':p.relative_to(source).as_posix(),
                              'bytes':info.st_size,'mtime_ns':info.st_mtime_ns,'metadata':None})
    files.sort(key=lambda row:row['path'])
    # A single plan and Excel writer can serve both source folders while
    # alternating uploads. This keeps either folder from monopolizing the GPU.
    roots = {Path(row['path']).parts[0].casefold() for row in files}
    if roots == {'clips3', 'clips4'}:
        from collections import deque
        groups = {name:deque(row for row in files
                             if Path(row['path']).parts[0].casefold() == name)
                  for name in ('clips3', 'clips4')}
        files = []
        while groups['clips3'] or groups['clips4']:
            for name in ('clips3', 'clips4'):
                if groups[name]:
                    files.append(groups[name].popleft())
    if not refresh:
        print(f'Input inventory: {mp4_seen} MP4 files; {skipped_known} already in Excel; '
              f'{skipped_writing} still being written; {len(files)} eligible.', flush=True)
    if refresh:
        previous = {item['path']: item for batch in prior['batches'] for item in batch['files']}
        changed = {item['path'] for item in files if item['path'] in previous
                   and (item['bytes'], item['mtime_ns']) !=
                   (previous[item['path']]['bytes'], previous[item['path']]['mtime_ns'])}
        if changed:
            raise ValueError(f'{len(changed)} previously scanned video(s) changed; '
                             'keep the current report and inspect these files before rescanning.')
        files = [item for item in files if item['path'] not in previous]
        if not files:
            return prior
    if not files and not allow_empty:
        label = f' in folders named {folder_name!r}' if folder_name else ''
        if excluded:
            label += f' after excluding folders containing {exclude_folder_contains!r}'
        raise ValueError(f'No MP4 files found{label} under the source folder.')
    tags = workbook_tags(workbook) if workbook else {}
    if workbook and file_hash(workbook) != owner['workbook']:
        raise ValueError('Optional tag workbook changed during preflight.')
    names = Counter(ntpath.normcase(Path(row['path']).name) for row in files)
    for row in files:
        key = ntpath.normcase(Path(row['path']).name)
        row['tags'] = tags.get(key) if names[key]==1 else None
    batches, items, nbytes = [], [], 0
    for item in files:
        size = item['bytes'] if 0 < item['bytes'] <= MAX_BATCH_BYTES else 0
        if items and (len(items)==chunk_size or nbytes+size>MAX_BATCH_BYTES):
            batches.append({'id':uuid.uuid4().hex,'files':items})
            items, nbytes = [], 0
        items.append(item)
        nbytes += size
    if items:
        batches.append({'id':uuid.uuid4().hex,'files':items})
    if refresh:
        plan = {**prior, 'batches': [*prior['batches'], *batches]}
    else:
        plan = {'identity':owner,'batches':batches,'done':[],'rows':{},'scanner_signature':None}
    write_plan(state,plan)
    return plan


def prepare(client, source, output, batch, ffprobe, notify=None):
    checkpoint = output/('.selection-'+batch['id']+'.json')
    if checkpoint.exists():
        selected = json.loads(checkpoint.read_text(encoding='utf-8'))
        for item in batch['files']:
            path = source/item['path']
            if (path.is_symlink() or not path.resolve().is_relative_to(source)
                    or signature(path)!=(item['bytes'],item['mtime_ns'])):
                raise ValueError(f'Source changed since this run began: {path}')
        if notify: notify(len(batch['files']),len(batch['files']),True)
        return selected
    digests, metadata, invalid = {},{},[]
    count = len(batch['files'])
    if notify: notify(0,count,True)
    for index,item in enumerate(batch['files'],1):
        rel = item['path']
        path = source/rel
        expected = item['bytes'],item['mtime_ns']
        if path.is_symlink() or not path.resolve().is_relative_to(source) or signature(path)!=expected:
            raise ValueError(f'Source changed since inventory: {path}')
        metadata[rel] = media_metadata(path,ffprobe,item['tags'])
        if 0 < expected[0] <= MAX_BATCH_BYTES:
            digests[rel] = file_hash(path)
        else:
            invalid.append(rel)
        if signature(path)!=expected:
            raise ValueError(f'Source changed while preparing: {path}')
        if notify:
            notify(index,count,index==count)
    hashes = list(dict.fromkeys(digests.values()))
    response = client.cache(hashes) if hashes else {'signature':None,'hits':{}}
    sig,hits = response['signature'],response['hits']
    if (not isinstance(hits,dict) or (sig is not None and (not isinstance(sig,str) or not SHA.fullmatch(sig)))
            or (hits and sig is None) or any(k not in hashes or type(v) is not int or v not in (0,1) for k,v in hits.items())):
        raise ValueError('The server returned an invalid cache lookup result.')
    first = {}
    for rel,digest in digests.items():
        if digest not in hits:
            first.setdefault(digest,rel)
    selected = {'signature':sig,'hits':hits,'digests':digests,'invalid':invalid,
                'metadata':metadata,'upload':list(first.values())}
    write_plan(checkpoint,selected)
    return selected


def selected_stage(client, source, batch, selection, notify=None):
    picked = selection.result()
    include = set(picked['upload'])
    upload = {'id':batch['id'],'files':[item for item in batch['files'] if item['path'] in include]}
    if upload['files']:
        # Redeclare the identical manifest after a failed request. The GPU returns
        # the missing slots, so verified files (even with a lost response) aren't sent again.
        stats = retry_network(
            lambda: stage(client,source,upload,return_digests=True,
                          known_digests=picked['digests'],progress=notify),
            'batch upload', conflicts={'Another upload is in progress.',
                                       'Rolling staging window is full.'},
            quiet=getattr(client,'quiet',False))
        return upload, stats['sha256']
    if notify: notify(0,0,True)
    return upload, []


def commit(output, state, plan):
    write_plan(state,plan)
    write_live_csv(output,plan)


def write_status_excel(output, plan):
    """Publish an Excel copy with one row per completed or unscannable MP4."""
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell

    file = output/'abuse_status.xlsx'
    if file.is_symlink():
        raise ValueError('Excel output cannot be a symlink.')
    metadata = {item['path']:item['metadata'] for batch in plan['batches'] for item in batch['files']}
    book = Workbook(write_only=True)
    sheet = book.create_sheet('Abuse Status')
    sheet.freeze_panes = 'A2'
    sheet.auto_filter.ref = f'A1:E{len(plan["rows"])+1}'
    sheet.append([*FIELDS, 'file_name'])
    for rel, flag in plan['rows'].items():
        title, artist, duration = metadata[rel]
        cells = []
        for value in (title, artist, duration, flag, Path(rel).name):
            cell = WriteOnlyCell(sheet, value=value)
            if isinstance(value, str):
                cell.data_type = 's'  # Treat literal names/tags as text, not formulas.
            cells.append(cell)
        sheet.append(cells)
    fd, name = tempfile.mkstemp(dir=output, prefix='.status-excel-', suffix='.xlsx')
    os.close(fd)
    try:
        book.save(name)
        with open(name, 'r+b') as stream:
            os.fsync(stream.fileno())
        os.replace(name,file)
        if os.name == 'posix':
            dfd = os.open(output, os.O_RDONLY | os.O_DIRECTORY)
            try:
                os.fsync(dfd)
            finally:
                os.close(dfd)
    finally:
        book.close()
        Path(name).unlink(missing_ok=True)
    write_status_xls(output, plan, metadata)


def write_status_xls(output, plan, metadata):
    """Publish the same statuses in the legacy Excel .xls format."""
    import xlwt

    if len(plan['rows']) + 1 > 65536:
        raise ValueError('The .xls format supports at most 65,535 song rows.')
    file = output/'abuse_status.xls'
    if file.is_symlink():
        raise ValueError('Excel output cannot be a symlink.')
    book = xlwt.Workbook(encoding='utf-8')
    sheet = book.add_sheet('Abuse Status')
    for column, value in enumerate([*FIELDS, 'file_name']):
        sheet.write(0, column, value)
    for row, (rel, flag) in enumerate(plan['rows'].items(), 1):
        title, artist, duration = metadata[rel]
        for column, value in enumerate((title, artist, duration, flag, Path(rel).name)):
            if value is not None:
                sheet.write(row, column, value[:32767] if isinstance(value, str) else value)
    fd, name = tempfile.mkstemp(dir=output, prefix='.status-excel-', suffix='.xls')
    os.close(fd)
    try:
        book.save(name)
        with open(name, 'r+b') as stream:
            os.fsync(stream.fileno())
        os.replace(name, file)
    finally:
        Path(name).unlink(missing_ok=True)


def run_folder(client, source, output, state, plan, ffprobe, *, interval=1, retry=False,
               progress=None, quiet=False, on_song=None, allowed_ids=None,
               rolling=False):
    write_live_csv(output,plan)
    pending = [b for b in plan['batches'] if b['id'] not in plan['done']
               and (allowed_ids is None or b['id'] in allowed_ids)]
    if not pending:
        write_status_excel(output,plan)
        return
    index_by_id = {b['id']:i for i,b in enumerate(plan['batches'],1)}
    with ThreadPoolExecutor(max_workers=1) as pool:
        def schedule(batch):
            idx=index_by_id[batch['id']]
            def prep(n,total,final):
                progress.log(idx,'Prepare',n,total,detail=f'({n}/{total} files hashed)',force=final)
            def upload(n,total,verified):
                detail = ('(no new upload)' if not total else '(verified)' if verified else
                          f'({n/1024**2:.1f}/{total/1024**2:.1f} MiB read by HTTP client)')
                progress.log(idx,'Upload',n,total,detail=detail,force=verified,
                             cap=100 if verified else 99)
            selection = pool.submit(prepare,client,source,output,batch,ffprobe,prep if progress else None)
            def stage_and_start():
                staged, expected = selected_stage(
                    client,source,batch,selection,upload if progress else None)
                if rolling and staged['files']:
                    # Start the prefetched batch as soon as its upload is verified.
                    # The rolling API can scan it while the preceding batch drains.
                    client.info(route(batch['id'])+'/start','PUT',{'retry':retry})
                return staged, expected
            return selection,pool.submit(stage_and_start)
        selection, staged = schedule(pending[0])
        for n,batch in enumerate(pending):
            idx=index_by_id[batch['id']]
            total=len(batch['files'])
            files_for_batch=[item['path'] for item in batch['files']]
            def scan_progress(status, *, force=False):
                count=sum(rel in plan['rows'] for rel in files_for_batch)
                if progress:
                    progress.log(idx,'Scan results',count,total,
                                 detail=f'({count}/{total} rows; {status})',force=force)
            announced = {rel for rel in files_for_batch if rel in plan['rows']}
            def announce():
                if on_song:
                    for rel in files_for_batch:
                        if rel not in announced and plan['rows'].get(rel) is not None:
                            on_song(rel, plan['rows'][rel])
                            announced.add(rel)
            prepared = selection.result()
            sig,hits = prepared['signature'],prepared['hits']
            if hits and plan['scanner_signature'] not in (None,sig):
                raise ValueError('Active scan settings changed; use a fresh output folder.')
            if hits:
                # Revalidate active signature and cached flags on resume before publishing old selections.
                current = client.cache(list(hits))
                if current != {'signature':sig,'hits':hits}:
                    raise ValueError('Cached results changed; use a fresh output folder.')
                plan['scanner_signature'] = sig
            for item in batch['files']:
                item['metadata'] = prepared['metadata'][item['path']]
            reuse = {rel:hits[digest] for rel,digest in prepared['digests'].items() if digest in hits}
            reuse.update((rel,None) for rel in prepared['invalid'])
            plan['rows'].update(reuse)
            # Persist metadata before any per-file results are published.
            commit(output,state,plan)
            announce()
            upload,expected = staged.result()
            if n+1<len(pending):
                selection,staged = schedule(pending[n+1])
            if upload['files']:
                base = route(batch['id'])
                if not rolling:
                    client.info(base+'/start','PUT',{'retry':retry})
                scan_progress('submitted',force=True)
                representative = {prepared['digests'][i['path']]:i['path'] for i in upload['files']}
                while True:
                    response = client.info(base+'/results')
                    changed,receipt = process_snapshot(plan,upload,expected,response)
                    if changed:
                        for rel,digest in prepared['digests'].items():
                            first = representative.get(digest)
                            if first in plan['rows']:
                                plan['rows'][rel] = plan['rows'][first]
                        commit(output,state,plan)
                        announce()
                        if progress is None and not quiet:
                            print(f'{len(plan["rows"])} rows saved',flush=True)
                    scan_progress(response['status'],force=bool(changed and not receipt))
                    if receipt:
                        write_status_excel(output,plan)
                        ack = client.info(base+'/ack','PUT',{'live_sha256':receipt})
                        if ack.get('released') is not True:
                            raise ValueError('The server did not confirm batch cleanup.')
                        break
                    time.sleep(interval)
            else:
                write_status_excel(output,plan)
            plan['done'].append(batch['id'])
            write_plan(state,plan)
            blank=sum(plan['rows'].get(rel) is None for rel in files_for_batch)
            if progress:
                scan_progress(f'Excel saved; {blank} incomplete; {len(plan["rows"])} total rows',force=True)
            elif not quiet:
                print(f'Folder group {idx}: {len(reuse)-len(prepared["invalid"])} cached, '
                      f'{len(upload["files"])} unique submitted, {len(plan["rows"])} total rows.',flush=True)


def run_song_stream(client, source, output, state, plan, ffprobe, *, retry=False,
                    on_song=None, window=20, upload_workers=4, local_cache=None,
                    combined_prior=None, combined_output=None):
    """Upload one song at a time; save and ACK completed songs out of order."""
    pending = [b for b in plan['batches'] if b['id'] not in plan['done']]
    if any(len(b['files']) != 1 for b in pending):
        raise ValueError('Song streaming requires one MP4 per pending batch.')
    write_live_csv(output, plan)
    def publish_excel():
        write_status_excel(output, plan)
        if combined_prior and combined_output:
            from compare_clips import write_excel
            from merge_clip_results import read_rows
            merged = dict(read_rows(combined_prior, 'title'))
            for rel, flag in plan['rows'].items():
                if flag not in (0, 1):
                    continue
                key = Path(rel).stem
                if key in merged and merged[key] != flag:
                    raise ValueError(f'Conflicting abuse values for clip {key}.')
                merged[key] = flag
            write_excel(combined_output, merged)
    if combined_prior and combined_output and plan['rows']:
        publish_excel()
    if not pending:
        if not plan['rows']:
            print('No eligible clips now; watching for new MP4 files.', flush=True)
        return
    announced = set(plan['rows'])
    since_excel = 0
    last_excel = time.monotonic()
    def maybe_excel():
        nonlocal since_excel, last_excel
        since_excel += 1
        if since_excel >= 20 or time.monotonic()-last_excel >= 60:
            publish_excel()
            since_excel = 0
            last_excel = time.monotonic()
    def announce():
        if on_song:
            for rel in plan['rows']:
                if rel not in announced and plan['rows'][rel] is not None:
                    on_song(rel, plan['rows'][rel])
                    announced.add(rel)

    def stage_song(batch):
        prior_checkpoint = (output/('.selection-'+batch['id']+'.json')).exists()
        selected = prepare(client, source, output, batch, ffprobe)
        local_hits = {}
        if local_cache and not prior_checkpoint and selected['signature']:
            for rel, digest in selected['digests'].items():
                flag = local_cache.get((selected['signature'], digest))
                if flag in (0, 1):
                    local_hits[rel] = flag
        if local_hits:
            return selected, {'id':batch['id'], 'files':[]}, [], local_hits
        ready = Future()
        ready.set_result(selected)
        upload, expected = selected_stage(client, source, batch, ready)
        if upload['files']:
            client.info(route(batch['id'])+'/start', 'PUT', {'retry':retry})
        return selected, upload, expected, local_hits

    next_index = 0
    inflight = {}
    with ThreadPoolExecutor(max_workers=min(upload_workers, window)) as pool:
        while next_index < len(pending) or inflight:
            while next_index < len(pending) and len(inflight) < window:
                batch = pending[next_index]
                inflight[batch['id']] = {'batch':batch, 'future':pool.submit(stage_song,batch),
                                         'prepared':None}
                next_index += 1
            advanced = False
            for bid, entry in list(inflight.items()):
                future = entry['future']
                if entry['prepared'] is None:
                    if not future.done():
                        continue
                    selected, upload, expected, local_hits = future.result()
                    sig, hits = selected['signature'], selected['hits']
                    if hits and plan['scanner_signature'] not in (None,sig):
                        raise ValueError('Active scan settings changed; use a fresh output folder.')
                    if hits and client.cache(list(hits)) != {'signature':sig,'hits':hits}:
                        raise ValueError('Cached results changed; use a fresh output folder.')
                    if hits:
                        plan['scanner_signature'] = sig
                    batch = entry['batch']
                    for item in batch['files']:
                        item['metadata'] = selected['metadata'][item['path']]
                    reuse = {rel:hits[digest] for rel,digest in selected['digests'].items()
                             if digest in hits}
                    reuse.update((rel,None) for rel in selected['invalid'])
                    reuse.update(local_hits)
                    plan['rows'].update(reuse)
                    commit(output,state,plan)
                    announce()
                    entry['prepared'] = (selected,upload,expected)
                    advanced = True
                    if not upload['files']:
                        plan['done'].append(bid)
                        write_plan(state,plan)
                        maybe_excel()
                        del inflight[bid]
                        continue
                selected, upload, expected = entry['prepared']
                response = client.info(route(bid)+'/results')
                changed, receipt = process_snapshot(plan,upload,expected,response)
                if changed:
                    commit(output,state,plan)
                    announce()
                    advanced = True
                if receipt:
                    # The plan and CSV are durable before the GPU copy is deleted.
                    commit(output,state,plan)
                    ack = client.info(route(bid)+'/ack','PUT',{'live_sha256':receipt})
                    if ack.get('released') is not True:
                        raise ValueError('The server did not confirm song cleanup.')
                    plan['done'].append(bid)
                    write_plan(state,plan)
                    maybe_excel()
                    del inflight[bid]
                    advanced = True
            if not advanced:
                time.sleep(1)
    publish_excel()


def retry_network(operation, label, *, conflicts=(), budget=None, quiet=False):
    # Recover from transient HTTP and transport failures, not auth or data faults.
    global _retry_notice_at
    deadline = None
    delay = 2
    while True:
        try:
            return operation()
        except HTTPError as exc:
            transient = exc.code in {408, 429, 500, 502, 503, 504}
            if exc.code == 409 and conflicts:
                try:
                    transient = json.loads(exc.read(4096)).get('error') in conflicts
                except (OSError, ValueError, AttributeError):
                    transient = False
            if not transient:
                raise
            exc.close()
        except URLError as exc:
            reason = exc.reason
            if not (isinstance(reason, (TimeoutError, ConnectionError))
                    or isinstance(reason, socket.gaierror) and reason.errno == socket.EAI_AGAIN
                    or isinstance(reason, ssl.SSLEOFError)
                    or isinstance(reason, ssl.SSLError)
                       and 'UNEXPECTED_EOF_WHILE_READING' in str(reason)):
                raise
        except (TimeoutError, ConnectionError, IncompleteRead, ssl.SSLEOFError):
            pass
        now = time.monotonic()
        if deadline is None and budget is not None:
            deadline = now + budget
        remaining = deadline - now if deadline is not None else None
        if remaining is not None and remaining <= 0:
            raise TimeoutError(f'{label}: API did not recover during the retry window. '
                               'Progress is saved; rerun the same command to resume.')
        seconds = min(delay, max(1, int(remaining))) if remaining is not None else delay
        if not quiet:
            print(f'{label}: temporary API interruption; retrying in {seconds}s.',flush=True)
        else:
            with _retry_notice_lock:
                if now - _retry_notice_at >= 300:
                    print('GPU upload slots busy; waiting and retrying.', flush=True)
                    _retry_notice_at = now
        time.sleep(seconds)
        delay = min(delay*2,30)


class FolderClient(Client):
    cache_supported = True
    upload_timeout = 180
    quiet = False

    def info(self, route, method='GET', data=None):
        send = super().info
        is_start = method == 'PUT' and route.endswith('/start')
        def request_info():
            nonlocal data
            payload = data
            if is_start:
                # An ambiguous response may already have queued this job. On replay,
                # reuse the same ID but never trigger another GPU retry automatically.
                data = {'retry':False}
            return send(route,method,payload)
        conflicts = {'A scan is already active. Try again after it finishes.'} if is_start else ()
        return retry_network(request_info, 'API '+route.rsplit('/',1)[-1],
                             conflicts=conflicts,quiet=self.quiet)

    def cache(self, digests):
        if not self.cache_supported:
            return {'signature':None,'hits':{}}
        def lookup():
            with self.call('/abuse/v1/batches/cache/lookup','POST',{'sha256':digests},timeout=240) as response:
                return json.loads(response.read(16384))
        return retry_network(lookup, 'result cache lookup',quiet=self.quiet)


def drain_prepared(client, source, out, ffprobe):
    # A client stop does not cancel an API job. Finish only batches with a saved
    # selection (saved before the old client could declare/upload the batch).
    state = out/'folder-plan.json'
    if not state.is_file():
        return
    plan = json.loads(state.read_text(encoding='utf-8'))
    prepared = {b['id'] for b in plan['batches']
                if re.fullmatch(r'[a-f0-9]{32}',b['id']) and b['id'] not in plan['done']
                and (out/('.selection-'+b['id']+'.json')).is_file()}
    if not prepared:
        return
    if plan['identity']['api'] != client.base or plan['identity']['source'] != str(source):
        raise ValueError('A previous batch needs the original API and media mount before a new scan.')
    # Every accepted report is saved before ACK. No cleanup outside the existing API.
    run_folder(client,source,out,state,plan,ffprobe,retry=True,quiet=True,allowed_ids=prepared)


def archive_run(out):
    names = ['abuse_status.xlsx','abuse_status.xls','abuse_status.csv']
    names.extend(path.name for path in out.glob('.selection-*.json')
                 if re.fullmatch(r'\.selection-[a-f0-9]{32}\.json',path.name))
    names.append('folder-plan.json')  # Move checkpoint last.
    existing = [out/name for name in names if (out/name).exists() or (out/name).is_symlink()]
    if not existing:
        return
    if any(path.is_symlink() or not path.is_file() for path in existing):
        raise ValueError('A previous report or checkpoint is not a regular file.')
    previous = out/'.previous'
    if previous.is_symlink():
        raise ValueError('The report archive directory cannot be a symlink.')
    previous.mkdir(exist_ok=True)
    stamp = time.strftime('%Y%m%d-%H%M%S',time.gmtime())
    archive = previous/f'{stamp}-{uuid.uuid4().hex[:8]}'
    archive.mkdir()
    moved = []
    try:
        for path in existing:
            path.replace(archive/path.name)
            moved.append(path)
    except OSError:
        for path in reversed(moved):
            (archive/path.name).replace(path)
        archive.rmdir()
        raise


def fresh_plan(client, source, out, ffprobe, size, workbook, folder_name, exclude):
    # Check both current output and the previously shipped output layout.
    legacy = out/'non-christmas'
    if (legacy/'folder-plan.json').is_file():
        if legacy.is_symlink():
            raise ValueError('The previous result directory cannot be a symlink.')
        with local_lock(legacy):
            drain_prepared(client,source,legacy,ffprobe)
    drain_prepared(client,source,out,ffprobe)
    with tempfile.TemporaryDirectory(dir=out,prefix='.new-run-') as temp:
        candidate = Path(temp)/'folder-plan.json'
        plan = make_plan(candidate,source,client,size,workbook,folder_name=folder_name,
                         exclude_folder_contains=exclude)
        archive_run(out)
        candidate.replace(out/'folder-plan.json')
    client.cache_supported = False  # Fresh run: never use results from older scans.
    return plan


def migrate_endpoint_plan(state, source, new_api, batch_size):
    """Keep verified local verdicts when moving an unfinished run to a new GPU."""
    if not state.is_file():
        return
    plan = json.loads(state.read_text(encoding='utf-8'))
    if plan['identity']['api'] == new_api and plan['identity']['size'] == batch_size:
        return
    previous = state.with_name('folder-plan-before-gpu-move-' +
                               time.strftime('%Y%m%d-%H%M%S', time.gmtime()) + '.json')
    shutil.copy2(state, previous)
    batches, done, rows, pending_files = [], [], dict(plan['rows']), []
    for batch in plan['batches']:
        complete = []
        for item in batch['files']:
            rel = item['path']
            path = source/rel
            saved = rows.get(rel)
            valid = (type(saved) is int and saved in (0, 1)
                     and path.is_file() and not path.is_symlink()
                     and path.resolve().is_relative_to(source)
                     and signature(path) == (item['bytes'], item['mtime_ns']))
            if valid:
                complete.append(item)
            else:
                rows.pop(rel, None)
                pending_files.append(item)
        if complete:
            completed_id = batch['id'] if batch['id'] in plan['done'] else uuid.uuid4().hex
            batches.append({'id': completed_id, 'files': complete})
            done.append(completed_id)
    pending_count = len(pending_files)
    group, group_bytes = [], 0
    for item in pending_files:
        size = item['bytes'] if 0 < item['bytes'] <= MAX_BATCH_BYTES else 0
        if group and (len(group) == batch_size or group_bytes + size > MAX_BATCH_BYTES):
            batches.append({'id': uuid.uuid4().hex, 'files': group})
            group, group_bytes = [], 0
        group.append(item)
        group_bytes += size
    if group:
        batches.append({'id': uuid.uuid4().hex, 'files': group})
    plan['identity']['api'] = new_api
    plan['identity']['size'] = batch_size
    plan['batches'], plan['done'], plan['rows'] = batches, done, rows
    plan['scanner_signature'] = None
    write_plan(state, plan)
    write_live_csv(state.parent, plan)
    print(f'Moved plan to new GPU: {len(rows)} completed songs kept; '
          f'{pending_count} queued in batches of up to {batch_size}.', flush=True)


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('--api',required=True)
    p.add_argument('--ca-bundle',required=True,type=Path)
    p.add_argument('--source',required=True,type=Path,help='Top-level media folder; scanned recursively')
    p.add_argument('--folder-name',help='Only include files inside a folder with this exact name (case-insensitive)')
    p.add_argument('--exclude-folder-contains',help='Skip whole subtrees with any of these comma-separated folder-name fragments (case-insensitive)')
    p.add_argument('--output',required=True,type=Path)
    p.add_argument('--workbook',type=Path,help='Optional WithTag metadata, never limits folder coverage')
    p.add_argument('--ffprobe',default='ffprobe')
    p.add_argument('--batch-size',type=int,default=20)
    p.add_argument('--retry-failed',action='store_true')
    p.add_argument('--refresh',action='store_true',help='Inventory new/changed files after a finished run')
    p.add_argument('--follow',action='store_true',help='Keep watching for newly added MP4 files after the current plan finishes')
    p.add_argument('--songs-only',action='store_true',help='Only print saved song verdicts and errors')
    p.add_argument('--fresh',action='store_true',help='Finish prepared old batches safely and start a new scan')
    p.add_argument('--skip-titles-file',type=Path,help='Excel title,abuse file with clip IDs already classified')
    p.add_argument('--local-history-dir',type=Path,help='Historical result folder containing folder-plan and selection JSON')
    p.add_argument('--combined-output',type=Path,help='Publish prior and newly scanned clip verdicts together')
    p.add_argument('--required-window',type=int,help='Stop before uploading unless the GPU API reports this streaming window')
    p.add_argument('--max-inflight',type=int,default=20,
                   help='Maximum songs uploading, queued, or scanning at once (default: 20)')
    p.add_argument('--upload-workers',type=int,default=20,
                   help='Maximum simultaneous MP4 transfers (default: 20)')
    a = p.parse_args(argv)
    token = os.environ.get('ABUSE_CHECKER_API_TOKEN','')
    if (not re.fullmatch(r'[A-Za-z0-9._~+/=-]{32,256}',token)
            or not 1<=a.batch_size<=100 or a.max_inflight < 1 or a.upload_workers < 1):
        p.error('Set the private API token and use 1–100 files per group.')
    try:
        source,out = a.source.resolve(strict=True),a.output.resolve()
        if not source.is_dir() or out.is_relative_to(source):
            raise ValueError('Use a source directory and an output directory outside the media tree.')
        workbook = a.workbook.resolve(strict=True) if a.workbook else None
        skip_titles_file = a.skip_titles_file.resolve(strict=True) if a.skip_titles_file else None
        if a.local_history_dir and not a.combined_output:
            raise ValueError('Local history requires combined-output.')
        if a.combined_output and not skip_titles_file:
            raise ValueError('Combined output requires skip-titles-file as its prior results.')
        local_cache = None
        if a.local_history_dir:
            from clip_result_cache import load_cache
            print('Loading local result cache...', flush=True)
            try:
                local_cache, conflicts = load_cache(a.local_history_dir.resolve(strict=True))
            except (OSError, ValueError, KeyError, TypeError) as exc:
                local_cache, conflicts = {}, 0
                print(f'Local result cache unavailable ({type(exc).__name__}); continuing with the saved Excel.', flush=True)
            else:
                print(f'Local JSON cache: {len(local_cache)} exact completed hashes; '
                      f'{conflicts} conflicting hashes excluded.', flush=True)
        ffprobe = shutil.which(a.ffprobe)
        if ffprobe is None:
            print('ffprobe not found. Missing artist/duration tags will stay blank.',file=sys.stderr)
        client = FolderClient(a.api,token,a.ca_bundle)
        client.quiet = a.songs_only
        health = client.health()
        if health.get('mode')!='upload' or health.get('live_results') is not True:
            raise ValueError('The endpoint is not the existing upload API with live results enabled.')
        client.cache_supported = health.get('result_cache') is True
        song_window = health.get('rolling_window') if a.batch_size == 1 else None
        if a.required_window is not None and song_window != a.required_window:
            raise ValueError(f'GPU API window is {song_window!r}; expected {a.required_window}. No clips uploaded.')
        rolling = song_window == 2
        active_window = min(song_window, a.max_inflight) if song_window else None
        if song_window and song_window >= 4:
            print(f'Song streaming active: up to {active_window} songs upload/scan concurrently; '
                  'each GPU copy is removed after its report is saved.', flush=True)
        elif rolling:
            print('Rolling pipeline active: the next batch uploads and starts while this batch scans.',
                  flush=True)
        out.mkdir(parents=True,exist_ok=True)
        with local_lock(out):
            state = out/'folder-plan.json'
            if not a.fresh:
                migrate_endpoint_plan(state, source, client.base, a.batch_size)
            if a.fresh:
                plan = fresh_plan(client,source,out,ffprobe,a.batch_size,workbook,
                                  a.folder_name,a.exclude_folder_contains)
                write_status_excel(out,plan)
            else:
                auto_refresh = a.refresh
                if state.is_file() and not auto_refresh:
                    saved = json.loads(state.read_text(encoding='utf-8'))
                    auto_refresh = len(saved['done']) == len(saved['batches'])
                plan = make_plan(state,source,client,a.batch_size,workbook,refresh=auto_refresh,
                                 folder_name=a.folder_name,exclude_folder_contains=a.exclude_folder_contains,
                                 skip_titles_file=skip_titles_file,
                                 min_age_seconds=60 if a.follow else 0,allow_empty=a.follow)
            def log_song(rel, status):
                verdict = '1 | ABUSE FLAGGED' if status else '0 | NO ABUSE FLAG'
                print(f'{verdict} | {Path(rel).name!r}',flush=True)
            while True:
                if song_window and song_window >= 4:
                    run_song_stream(client,source,out,state,plan,ffprobe,retry=a.retry_failed,
                                    on_song=log_song if a.songs_only else None,window=active_window,
                                    upload_workers=a.upload_workers,
                                    local_cache=local_cache,combined_prior=skip_titles_file,
                                    combined_output=a.combined_output)
                else:
                    run_folder(client,source,out,state,plan,ffprobe,retry=a.retry_failed,quiet=a.songs_only,
                               on_song=log_song if a.songs_only else None,
                               rolling=rolling,
                               progress=None if a.songs_only else BatchProgress(
                                   len(plan['batches']),reporter=lambda line:print(line,flush=True)))
                incomplete = sum(v is None for v in plan['rows'].values())
                if incomplete:
                    if a.songs_only:
                        print(f'{incomplete} incomplete song(s) remain blank; '
                              'watching for new MP4 files.' if a.follow else
                              f'{incomplete} incomplete song(s); see the blank statuses in the report.',
                              file=sys.stderr, flush=True)
                    if not a.follow:
                        return 2
                if not a.follow:
                    return 0
                while True:
                    time.sleep(60)
                    previous_count = len(plan['batches'])
                    plan = make_plan(state,source,client,a.batch_size,workbook,refresh=True,
                                     folder_name=a.folder_name,
                                     exclude_folder_contains=a.exclude_folder_contains,
                                     skip_titles_file=skip_titles_file,min_age_seconds=60)
                    if len(plan['batches']) > previous_count:
                        print(f'Found {len(plan["batches"])-previous_count} new song(s); continuing scan.',flush=True)
                        break
    except HTTPError as exc:
        print(f'API HTTP {exc.code}; resume with the same output folder after fixing the error.',file=sys.stderr)
        exc.close()
        return 1
    except (OSError,ValueError,KeyError) as exc:
        print(f'Folder abuse scan: {exc}',file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print('Client stopped. Keep the result folder so the next run can close any staged batches.',file=sys.stderr)
        return 130


if __name__=='__main__':
    raise SystemExit(main())
