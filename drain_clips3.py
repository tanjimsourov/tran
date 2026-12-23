"""Finish only previously staged clips3 batches before switching to a union plan."""
import os
from pathlib import Path

from run_folder_abuse import FolderClient, drain_prepared


if __name__ == '__main__':
    token = Path('/credentials/token').read_text(encoding='utf-8-sig').strip()
    client = FolderClient(os.environ['API_URL'], token, Path('/credentials/ca.pem'))
    client.quiet = True
    drain_prepared(client, Path('/clips').resolve(),
                   Path('/result/clip-scan-clips3'), 'ffprobe')
    print('Prepared clips3 batches drained.', flush=True)
