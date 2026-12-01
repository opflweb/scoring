#!/usr/bin/env python3
"""Replace a scoring workbook with its highest-numbered download."""

import argparse
import re
from pathlib import Path


def promote_workbook(workbook: Path) -> Path | None:
    """Replace the canonical path and return the winning copy's original path."""
    pattern = re.compile(rf'{re.escape(workbook.stem)} \(([0-9]+)\){re.escape(workbook.suffix)}')
    copies = []
    for path in workbook.parent.iterdir():
        match = pattern.fullmatch(path.name)
        if match and path.is_file():
            copies.append((int(match[1]), path))

    if not copies:
        if not workbook.is_file():
            raise FileNotFoundError(f'Workbook not found: {workbook}')
        return None

    _, newest = max(copies)
    # Discard superseded copies before moving the winner so a retry cannot pick an older file.
    for _, path in copies:
        if path != newest:
            path.unlink()
    newest.replace(workbook)
    return newest


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path, help='Canonical workbook path')
    args = parser.parse_args()
    try:
        newest = promote_workbook(args.workbook)
    except FileNotFoundError as exc:
        raise SystemExit(str(exc)) from exc

    if newest is None:
        print(f'Using {args.workbook.name}')
    else:
        print(f'Promoted {newest.name} to {args.workbook.name}')


if __name__ == '__main__':
    main()
