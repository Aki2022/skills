#!/usr/bin/env python3
"""Gemini Deep Research の画面から取り出した結果の照合。

  gemini_check.py --report <保存した生成レポート.md> --sources <参照先 URL の JSON 配列>
                  --screen <画面を別の経路で読んだ JSON> --expected-url <投入した会話の URL>

取り出しを成功とするのは次の 3 つが確かめられたときだけ。どれかが欠けたら終了コード 1。
  1. 保存した本文の最後の見出しと最後の段落が、画面のレポートの最後と一致する（末尾が欠けていない）
  2. 保存した参照先 URL の件数（重複を除く）が、画面の参照先一覧の件数と一致する。0 件は失敗。欄が開いていなければ失敗
  3. 読んだ会話が、投入した会話のものである
--screen は取り出しとは別の経路（画面の構造の読み取り）で読んだ値を書く:
  {"conversation_url", "last_heading", "last_paragraph_tail", "source_count", "sources_expanded"}
標準ライブラリだけ。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

SCREEN_KEYS = ("conversation_url", "last_heading", "last_paragraph_tail", "source_count", "sources_expanded")


class GeminiCheckError(Exception):
    pass


def _squash(text: str) -> str:
    return re.sub(r"\s+", "", text or "")


def verify_extraction(report: str, sources: list, screen: dict, *, expected_url: str) -> None:
    if not isinstance(screen, dict):
        raise GeminiCheckError("screen が JSON のオブジェクトでない")
    missing = [key for key in SCREEN_KEYS if key not in screen]
    if missing:
        raise GeminiCheckError(f"screen に項目が無い: {', '.join(missing)}")
    tail = _squash(str(screen["last_paragraph_tail"]))
    heading = _squash(str(screen["last_heading"]))
    if not tail:
        raise GeminiCheckError("screen の last_paragraph_tail が空（画面の最後の段落を読めていない）")
    if not heading:
        raise GeminiCheckError("screen の last_heading が空（画面の最後の見出しを読めていない）")
    if not isinstance(sources, list) or not all(isinstance(u, str) for u in sources):
        raise GeminiCheckError("sources が URL の配列でない")
    problems: list[str] = []
    if not expected_url or screen["conversation_url"] != expected_url:
        problems.append(f"読んだ会話が投入した会話と違う（画面 {screen['conversation_url']!r}）")
    headings = [_squash(m.group(1)) for m in re.finditer(r"^#{1,6}\s+(.+)$", report or "", flags=re.M)]
    if not headings or headings[-1] != heading:
        problems.append(f"保存した本文の最後の見出しが画面と違う（画面: {screen['last_heading']!r}）")
    blocks = [b for b in re.split(r"\n\s*\n", (report or "").strip()) if b.strip() and not b.lstrip().startswith("#")]
    if not blocks or not _squash(blocks[-1]).endswith(tail):
        problems.append("保存した本文の最後の段落が画面の最後の段落で終わっていない（末尾が欠けている）")
    unique = {u.strip() for u in sources if u.strip()}
    if screen["sources_expanded"] is not True:
        problems.append("参照先の欄が開いていない")
    if not unique:
        problems.append("参照先が 0 件（0 件は失敗）")
    elif not isinstance(screen["source_count"], int) or isinstance(screen["source_count"], bool) or len(unique) != screen["source_count"]:
        problems.append(f"参照先の件数が画面と違う（保存 {len(unique)} / 画面 {screen['source_count']!r}）")
    if problems:
        raise GeminiCheckError("; ".join(problems))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Gemini の画面から取り出した本文と参照先を、画面の読みと照合する")
    parser.add_argument("--report", required=True)
    parser.add_argument("--sources", required=True, help="参照先 URL の JSON 配列のファイル")
    parser.add_argument("--screen", required=True, help="画面を別の経路で読んだ JSON のファイル")
    parser.add_argument("--expected-url", required=True, help="投入した会話の URL（状態記録の値）")
    args = parser.parse_args(argv)
    try:
        try:
            report = Path(args.report).read_text(encoding="utf-8")
            sources = json.loads(Path(args.sources).read_text(encoding="utf-8"))
            screen = json.loads(Path(args.screen).read_text(encoding="utf-8"))
        except (OSError, ValueError) as exc:
            raise GeminiCheckError(f"入力を読めない: {exc}") from exc
        verify_extraction(report, sources, screen, expected_url=args.expected_url)
    except GeminiCheckError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    print(f"OK: 本文の末尾・参照先 {len(set(sources))} 件・会話が画面と一致した")
    return 0


if __name__ == "__main__":
    sys.exit(main())
