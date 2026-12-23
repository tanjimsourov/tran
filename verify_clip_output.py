"""Fail closed before stopping the rented GPU: every current MP4 needs a 0/1 row."""
import argparse
from pathlib import Path
from openpyxl import load_workbook


def verify(source, output, minimum, minimum_clips4=0):
    clips = {p.stem for p in source.rglob('*') if p.is_file() and p.suffix.lower() == '.mp4'}
    if len(clips) < minimum:
        raise ValueError(f'Only {len(clips)} MP4 files found; expected at least {minimum}.')
    clips4 = [p for p in (source / 'clips4').rglob('*')
              if p.is_file() and p.suffix.lower() == '.mp4']
    if len(clips4) < minimum_clips4:
        raise ValueError(f'Only {len(clips4)} clips4 MP4 files found; expected at least {minimum_clips4}.')
    book = load_workbook(output, read_only=True, data_only=True)
    try:
        rows = iter(book.active.values)
        if tuple(next(rows))[:2] != ('title', 'abuse'):
            raise ValueError('Workbook must start with title, abuse.')
        values = {}
        for row in rows:
            title, abuse = row[:2]
            title = str(title)
            if title in values and values[title] != abuse:
                raise ValueError(f'Conflicting verdicts for {title}.')
            values[title] = abuse
    finally:
        book.close()
    missing = [title for title in clips if type(values.get(title)) is not int or values[title] not in (0, 1)]
    if missing:
        raise ValueError(f'{len(missing)} clips lack a final 0/1 row; first: {missing[:5]}')
    print(f'Verified {len(clips)} MP4 files in {output}.', flush=True)


if __name__ == '__main__':
    p = argparse.ArgumentParser()
    p.add_argument('--source', type=Path, required=True)
    p.add_argument('--output', type=Path, required=True)
    p.add_argument('--minimum', type=int, default=1)
    p.add_argument('--minimum-clips4', type=int, default=0)
    a = p.parse_args()
    verify(a.source, a.output, a.minimum, a.minimum_clips4)
