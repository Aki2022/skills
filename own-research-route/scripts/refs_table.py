#!/usr/bin/env python3
"""調査報告書の「参照と資料パス」表を、publish-map.json から作る。手で写さない。

  refs_table.py <topic> [--out <file>]

列: 番号 | 種別 | 話題フォルダの中のパス（出していなければ「vault に出していない（理由）」） | 元の URL | メモ。
メモは作業フォルダの任意の source-notes.json（{ファイル名: 1 行のメモ}）から。無ければ —。生成レポートの元の URL は書かない。
次のどれでも、表を作らず（--out にも書かず）終了コード 1 で止まる: publish-map.json が無い・読めない・形が違う／
載せるファイルが作業フォルダに無い／中身が map の sha256 と合わない／原文の行が 0 件／source-notes.json が読めない。
標準ライブラリだけ。
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import locations  # noqa: E402
from _common import atomic_write_text  # noqa: E402
from _ledger import file_sha256  # noqa: E402

PUBLISH_MAP = "publish-map.json"
NOTES = "source-notes.json"
HEADER = "| 番号 | 種別 | 話題フォルダの中のパス | 元の URL | メモ |"
SEPARATOR = "|---|---|---|---|---|"
DASH = "—"
REPORT_KIND, GENERATED_KIND = "調査報告書", "生成レポート"


class TableError(Exception):
    pass


def _cell(text) -> str:
    return str(text or "").replace("|", "\\|").replace("\n", " ").strip() or DASH


def _load_entries(work: Path) -> list[dict]:
    path = work / PUBLISH_MAP
    if not path.is_file():
        raise TableError(f"{PUBLISH_MAP} が無い（先に publish.py --plan を実行する）: {path}")
    try:
        doc = json.loads(path.read_text(encoding="utf-8"))
        entries = doc["entries"]
        if not isinstance(entries, list):
            raise TypeError("entries が list でない")
        for e in entries:
            for key in ("file", "sha256", "kind", "source_id", "status"):
                if key not in e:
                    raise KeyError(f"{key} が無い: {e}")
    except (OSError, ValueError, KeyError, TypeError) as exc:
        raise TableError(f"{PUBLISH_MAP} を読めない・形が違う: {exc}") from exc
    return entries


def _load_notes(work: Path) -> dict[str, str]:
    path = work / NOTES
    if not path.is_file():
        return {}
    try:
        notes = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(notes, dict) or not all(isinstance(k, str) and isinstance(v, str) for k, v in notes.items()):
            raise TypeError("{ファイル名: メモ} の形でない")
    except (OSError, ValueError, TypeError) as exc:
        raise TableError(f"{NOTES} を読めない: {exc}") from exc
    return notes


def build_table_with_warnings(work: Path) -> tuple[str, list[str]]:
    work = Path(work)
    entries = [e for e in _load_entries(work) if e["kind"] != REPORT_KIND]
    if not entries:
        raise TableError("原文の行が 0 件。表を作らない（資料が 1 件も無い）")
    notes = _load_notes(work)
    problems = []
    for e in entries:
        path = work / e["file"]
        if not path.is_file():
            raise TableError(f"{e['file']} が作業フォルダに無い")
        if file_sha256(path) != e["sha256"]:
            raise TableError(f"{e['file']} の中身が publish-map.json の sha256 と合わない。publish.py --plan をやり直す")
    lines = [HEADER, SEPARATOR]
    for e in entries:
        name = Path(e["file"]).name
        if e["status"] == "withheld":
            where = f"vault に出していない（{e.get('reason') or '理由の記録なし'}）"
        else:
            where = e.get("vault_path") or DASH
        url = DASH if e["kind"] == GENERATED_KIND else _cell(e.get("original_url"))
        lines.append("| " + " | ".join([_cell(e["source_id"]), _cell(e["kind"]), _cell(where), url, _cell(notes.get(name))]) + " |")
    known = {Path(e["file"]).name for e in entries}
    warnings = [f"{NOTES} のキー {k} に当たる資料が無い（メモが表に出ない）" for k in notes if k not in known]
    return "\n".join(lines) + "\n", warnings


def build_table(work: Path) -> str:
    return build_table_with_warnings(work)[0]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="参照と資料パスの表を publish-map.json から作る")
    parser.add_argument("topic")
    parser.add_argument("--out", help="成功したときだけ、この場所に書く（標準出力には出さない）")
    args = parser.parse_args(argv)
    try:
        _, work, _ = locations.resolve(args.topic)
        table, warnings = build_table_with_warnings(work)
    except (locations.LocationError, TableError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    for w in warnings:
        print(f"WARN: {w}", file=sys.stderr)
    if args.out:
        atomic_write_text(Path(args.out), table)
    else:
        sys.stdout.write(table)
    return 0


if __name__ == "__main__":
    sys.exit(main())
