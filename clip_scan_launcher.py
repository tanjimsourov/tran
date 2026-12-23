"""Launch clip scanning with the saved API token; preserve the original client."""
import os
from pathlib import Path
import re
import sys

from run_folder_abuse import main
from prepare_resume import main as prepare_resume


if __name__ == '__main__':
    token = Path('/credentials/token').read_text(encoding='utf-8-sig').strip()
    if not re.fullmatch(r'[A-Za-z0-9._~+/=-]{32,256}', token):
        raise SystemExit('Saved API token has the wrong format.')
    os.environ['ABUSE_CHECKER_API_TOKEN'] = token
    prepare_resume()
    raise SystemExit(main(sys.argv[1:]))
