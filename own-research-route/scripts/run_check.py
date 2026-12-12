#!/usr/bin/env python3
"""実行を「完了」にする前の照合。

  run_check.py <topic_dir> --since <実行の開始時刻（タイムゾーン付き ISO 8601）> <保存したファイル名>...

この実行で保存したファイルが、(1) sources/ に実在し、(2) fetch-log.jsonl に開始時刻以降の status OK の行を持ち、
(3) 内容がその行の sha256 と合うことを確かめる。どれかが欠けたら終了コード 1。
上流の取り込みは、記録の書き込みに失敗しても警告だけで成功を返す。コマンドの成功を保存の証拠にしない。
標準ライブラリだけ。
"""

from __future__ import annotations

import argparse
import sys
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _ledger import SOURCES_NAME, LedgerError, file_sha256, read_rows  # noqa: E402

RunCheckError = LedgerError


def parse_timestamp(text: str, *, label: str) -> datetime:
    raw = (text or "").strip()
    if raw.endswith(("Z", "z")):
        raw = raw[:-1] + "+00:00"
    try:
        value = datetime.fromisoformat(raw)
    except ValueError as exc:
        raise RunCheckError(f"{label} が ISO 8601 の時刻として読めない: {text!r}") from exc
    if value.tzinfo is None:
        raise RunCheckError(f"{label} にタイムゾーンが無い（例: 2026-12-12T12:00:00+00:00 か末尾 Z）: {text!r}")
    return value.astimezone(timezone.utc)


def verify_run(topic_dir: Path, files: list[str], *, since: str) -> None:
    topic_dir = Path(topic_dir)
    started = parse_timestamp(since, label="since")
    if not files:
        raise RunCheckError("この実行で保存したファイルが 0 件。何も保存していない実行を完了にしない")
    for name in files:
        if not name or "/" in name or "\\" in name or Path(name).name != name or name in (".", ".."):
            raise RunCheckError(f"ファイル名は sources/ 直下の名前で書く: {name!r}")
    rows = read_rows(topic_dir)  # 記録が無い・読めないときはここで止まる
    problems: list[str] = []
    for name in files:
        path = topic_dir / SOURCES_NAME / name
        if not path.is_file():
            problems.append(f"{name}: sources/ に実在しない")
            continue
        candidates = []
        for row in rows:
            if row.get("status") != "OK" or row.get("file") != name:
                continue
            try:
                at = parse_timestamp(str(row.get("at", "")), label="at")
            except RunCheckError:
                continue
            if at >= started:
                candidates.append(row)
        if not candidates:
            problems.append(f"{name}: fetch-log.jsonl に開始時刻以降の status OK の行が無い（保存の記録が書けていない）")
            continue
        actual = file_sha256(path)
        if not any(row.get("sha256") == actual for row in candidates):
            problems.append(f"{name}: 内容が記録の sha256 と合わない（保存後に変わったか、別のファイルが上書きした）")
    if problems:
        raise RunCheckError("; ".join(problems))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="実行の完了前に、保存したファイルと取得記録を照合する")
    parser.add_argument("topic_dir")
    parser.add_argument("--since", required=True, help="実行の開始時刻（タイムゾーン付き ISO 8601。例 2026-12-12T12:00:00+00:00）")
    parser.add_argument("files", nargs="*", help="この実行で保存したファイル名（sources/ 直下）")
    args = parser.parse_args(argv)
    try:
        verify_run(Path(args.topic_dir), args.files, since=args.since)
    except LedgerError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    print(f"OK: {len(args.files)} 件のファイルが実在し、取得記録の行と一致した")
    return 0


if __name__ == "__main__":
    sys.exit(main())
