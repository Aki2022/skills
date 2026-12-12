#!/usr/bin/env python3
"""調査のまとめ（summary.md）の「参照と資料パス」表を、fetch-log.jsonl と map.md から作る。

  summary_table.py <topic_dir> [--out <file>] [--include-conversation-url]

- fetch-log.jsonl が取得の正本。status が OK の行だけが表の行になる。
- map.md は注釈（資料の題）にだけ使う。無くてよい。map.md にしか無い資料は表に出さない。
- 生成レポートは、ファイル名が `gemini-report-` で始まるものだけ（_ledger.GENERATED_REPORT_PREFIX）。表で「生成レポート」と書く。
  生成レポートの元の URL（Gemini の会話の URL になりうる）は、既定では表に書かない。
- 次のどれでも、表を作らず（--out のファイルにも書かず）終了コード 1 で止まる:
  記録が無い・読めない／必須の欄が欠けた行／sources/ に無いファイル／OK の行が 1 件も無い／
  同じファイル名に違うハッシュ／ファイルの内容が記録のハッシュと合わない。
手で写さない。標準ライブラリだけ。
"""

from __future__ import annotations

import argparse
import os
import re
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _ledger import LedgerError, checked_ok_rows, is_generated_report  # noqa: E402

TableError = LedgerError
HEADER = "| 資料 | ファイル | 元の URL | 一次出典 | 公開日 | 種別 |"
SEPARATOR = "|---|---|---|---|---|---|"
DASH = "—"
_MAP_SECTION = re.compile(r"^##\s*原文")


def _cell(text: str) -> str:
    return text.replace("|", "\\|").replace("\n", " ").strip() or DASH


def _clean_file_cell(cell: str) -> str:
    cell = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", cell)  # [text](url) -> text
    cell = cell.strip().strip("`").strip()
    return Path(cell).name


def read_map_titles(topic_dir: Path) -> dict[str, str]:
    """map.md の「原文（sources/）」の表から {ファイル名: 資料の題} を読む。無い・読めないときは空（注釈なので止めない）。"""
    path = topic_dir / "map.md"
    if not path.is_file():
        return {}
    try:
        lines = path.read_text(encoding="utf-8").splitlines()
    except (OSError, UnicodeDecodeError):
        return {}
    titles: dict[str, str] = {}
    in_section = False
    for line in lines:
        if line.startswith("## "):
            in_section = bool(_MAP_SECTION.match(line))
            continue
        if not in_section or not line.lstrip().startswith("|"):
            continue
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if len(cells) < 2 or set(cells[0]) <= set("-: ") or cells[0] == "論文・資料":
            continue
        file_name = _clean_file_cell(cells[1])
        if file_name and cells[0]:
            titles.setdefault(file_name, cells[0])
    return titles


def build_table(topic_dir: Path, *, include_conversation_url: bool = False) -> str:
    topic_dir = Path(topic_dir)
    ok_rows = checked_ok_rows(topic_dir)
    if not ok_rows:
        raise TableError("status が OK の行が 1 件も無い。表を作らない（取得できた資料が 0 件）")
    titles = read_map_titles(topic_dir)
    lines = [HEADER, SEPARATOR]
    for row in ok_rows:
        file_name = row["file"]
        generated = is_generated_report(file_name)
        url = row["url"]
        if generated and not include_conversation_url:
            url = ""
        title = titles.get(file_name) or row["name"]
        lines.append(
            "| "
            + " | ".join(
                [
                    _cell(title),
                    f"[sources/{_cell(file_name)}](sources/{_cell(file_name)})",
                    _cell(url),
                    _cell(str(row.get("origin") or "")),
                    _cell(str(row.get("published") or "")),
                    "生成レポート" if generated else "原文",
                ]
            )
            + " |"
        )
    return "\n".join(lines) + "\n"


def _write_atomic(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=str(path.parent), prefix=".summary-table-")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(text)
        os.replace(tmp, path)
    except BaseException:
        if os.path.exists(tmp):
            os.unlink(tmp)
        raise


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="参照と資料パスの表を fetch-log.jsonl から作る")
    parser.add_argument("topic_dir")
    parser.add_argument("--out", help="成功したときだけ、この場所に書く（標準出力には出さない）")
    parser.add_argument(
        "--include-conversation-url",
        action="store_true",
        help="生成レポートの元の URL も表に書く。非公開 repo で共同作業者がいないときだけ使う",
    )
    args = parser.parse_args(argv)
    try:
        table = build_table(Path(args.topic_dir), include_conversation_url=args.include_conversation_url)
    except LedgerError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    if args.out:
        _write_atomic(Path(args.out), table)
    else:
        sys.stdout.write(table)
    return 0


if __name__ == "__main__":
    sys.exit(main())
