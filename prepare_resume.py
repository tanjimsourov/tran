"""Seed the fixed skip workbook from supplied and previously saved clip verdicts."""
from pathlib import Path
from openpyxl import load_workbook

from compare_clips import write_excel


OUTPUT = Path('/output/clip_abuse_status.xlsx')


def read_flags(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = iter(book.active.values)
        if tuple(next(rows))[:2] != ('title', 'abuse'):
            raise ValueError(f'{path} must have title, abuse columns.')
        flags = {}
        for row in rows:
            title, flag = row[:2]
            if title is None or type(flag) is not int or flag not in (0, 1):
                raise ValueError(f'{path} contains an incomplete verdict.')
            title = str(title)
            if title in flags and flags[title] != flag:
                raise ValueError(f'{path} contains conflicting verdicts for {title}.')
            flags[title] = flag
        return flags
    finally:
        book.close()


def main():
    prior = read_flags(OUTPUT) if OUTPUT.is_file() else {}
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    if not OUTPUT.is_file():
        write_excel(OUTPUT, prior)
    print(f'Skip list ready: {len(prior)} completed clips.', flush=True)


if __name__ == '__main__':
    main()
