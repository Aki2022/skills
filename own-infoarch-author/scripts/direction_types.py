"""The deliverable types an outline may name, read from own-deliverable-route's `references/types/*.md`.

The type files are the one place that says which types exist and which sections each has (an `id` column in a table).
This module reads them and keeps no list of its own. It follows the rule that own-deliverable-route's own reader
(`scripts/outline_lib.mjs`, `loadTypeSections`) documents in `references/outline-check.md`:

- a `## ` heading that holds a type name in backticks and is followed by a table (before the next heading) is that
  type's section table (`flyer.md` holds `flyer` and `poster` that way);
- otherwise a file `<type>.md` is a type of that name, its section table being the first table in the file.

`test_direction.py` runs both readers over the same files and compares them. A file or table that cannot be read is an
error, never an empty list of types.
"""
from __future__ import annotations

import re
from pathlib import Path

from common import SKILL

TYPES_DIR = SKILL.parent / 'own-deliverable-route' / 'references' / 'types'
NAME = re.compile(r'[a-z][a-z0-9-]*')
TICKED = re.compile(r'`([a-z][a-z0-9-]*)`')


class TypesError(Exception):
    """The type files cannot be read as a list of types (named in the message)."""


def _table_after(lines, start, stop_at_heading):
    """The first table at or after `start` (rows as lines), or None; with `stop_at_heading` a heading ends the search."""
    i = start
    while i < len(lines) and not lines[i].lstrip().startswith('|'):
        if stop_at_heading and re.match(r'#{1,6}\s', lines[i]):
            return None
        i += 1
    rows = []
    while i < len(lines) and lines[i].lstrip().startswith('|'):
        rows.append(lines[i])
        i += 1
    return rows or None


def _cells(row):
    return [c.strip() for c in row.strip().removeprefix('|').removesuffix('|').split('|')]


def _ids(rows, where):
    if not rows or len(rows) < 3:
        raise TypesError(f'{where}: 節の表（id 列つき）が無い')
    head = _cells(rows[0])
    col = next((i for i, h in enumerate(head) if h.lower() == 'id'), None)
    if col is None:
        raise TypesError(f'{where}: 表に id 列が無い')
    out = []
    for row in rows[2:]:
        cells = _cells(row)
        ident = (cells[col] if col < len(cells) else '').replace('`', '').strip()
        if not NAME.fullmatch(ident):
            raise TypesError(f'{where}: id「{ident}」が読めない')
        if ident in out:
            raise TypesError(f'{where}: id {ident} が重複している')
        out.append(ident)
    return out


def load(types_dir=None):
    """-> {type name: [section ids in the type's order]}. TypesError when the files cannot be read as types."""
    types_dir = Path(types_dir) if types_dir is not None else TYPES_DIR
    if not types_dir.is_dir():
        raise TypesError(f'型の置き場 {types_dir.name}/ が無い（own-deliverable-route の references/types/ を、この skill の隣に置く）')
    files = sorted(p for p in types_dir.iterdir() if p.suffix == '.md' and p.is_file())
    if not files:
        raise TypesError(f'{types_dir.name}/ に型のファイル（*.md）が 0 件（0 件を「型が無い」ではなく失敗にする）')
    out, texts = {}, {path: path.read_text(encoding='utf-8').splitlines() for path in files}
    for path, lines in texts.items():  # first, every table a heading names (across all files, as the route's reader looks)
        for n, line in enumerate(lines):
            if not line.startswith('## '):
                continue
            rows = _table_after(lines, n + 1, True) if TICKED.search(line) else None
            for name in TICKED.findall(line) if rows else ():
                if name not in out:
                    out[name] = _ids(rows, f'{path.name}（{name}）')
    for path, lines in texts.items():  # then a file is a type of its own name; its first table is the section table
        if path.stem not in out:
            if not NAME.fullmatch(path.stem):
                raise TypesError(f'{path.name}: 型の名前（小文字・数字・-）でないファイル名')
            out[path.stem] = _ids(_table_after(lines, 0, False), f'{path.name}')
    return out
