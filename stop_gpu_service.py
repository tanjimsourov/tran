"""Stop the GPU scanner service, leaving the Vast instance running."""
import os
import time
from pathlib import Path
from urllib.error import HTTPError

from run_folder_abuse import FolderClient


if __name__ == '__main__':
    token = Path('/credentials/token').read_text(encoding='utf-8-sig').strip()
    client = FolderClient(os.environ['API_URL'], token, Path('/credentials/ca.pem'))
    for attempt in range(30):
        try:
            result = client.info('/admin/stop-gpu', 'POST', {})
            if result.get('status') != 'gpu_service_stopping':
                raise ValueError('GPU service did not acknowledge stop request')
            print('GPU scanner service stop requested; Vast instance remains running.', flush=True)
            break
        except HTTPError as exc:
            if exc.code != 409 or attempt == 29:
                raise
            exc.close()
            time.sleep(10)
