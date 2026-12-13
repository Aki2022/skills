#!/usr/bin/env python3
"""Gemini Deep Research の画面から取り出した結果の照合。

  gemini_check.py --report <保存した生成レポート.md> --sources <参照先 URL の JSON 配列>
                  --screen <画面を別の経路で読んだ JSON> --expected-url <投入した会話の URL>

取り出しを成功とするのは次の 4 つが確かめられたときだけ。どれかが欠けたら終了コード 1。
  1. 保存した本文の見出しの並びが、画面のレポートの見出しの並びと一致する（途中の節が欠けていない）。
     最後の見出しと最後の段落も画面の最後と一致する（末尾が欠けていない）
  2. 保存した参照先 URL の集合が、画面の参照先一覧の URL の集合と一致する（件数が同じでも入れ替わっていない）。
     件数（重複を除く）も画面の件数と一致する。0 件は失敗。欄が開いていなければ失敗
  3. 読んだ会話が、投入した会話のものである
--screen は取り出しとは別の経路（画面の構造の読み取り）で読んだ値を書く:
  {"conversation_url", "last_heading", "last_paragraph_tail", "source_count", "sources_expanded", "headings": [見出しの文字を順に], "source_urls": [参照先の URL]}
標準ライブラリだけ。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

SCREEN_KEYS = (
    "conversation_url", "last_heading", "last_paragraph_tail", "source_count", "sources_expanded", "headings", "source_urls",
)


class GeminiCheckError(Exception):
    pass


def _squash(text: str) -> str:
    return re.sub(r"\s+", "", text or "")


def _headings(report: str) -> list[str]:
    """コードの囲み（```）の中を除いた見出しの文字を、空白を除いて順に並べる。"""
    out, fenced = [], False
    for line in (report or "").split("\n"):
        if line.lstrip().startswith("```"):
            fenced = not fenced
            continue
        m = None if fenced else re.match(r"^#{1,6}\s+(.+)$", line)
        if m:
            out.append(_squash(m.group(1)))
    return out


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
    headings = _headings(report)
    if not headings or headings[-1] != heading:
        problems.append(f"保存した本文の最後の見出しが画面と違う（画面: {screen['last_heading']!r}）")
    screen_headings = screen["headings"]
    if not isinstance(screen_headings, list) or not screen_headings or not all(isinstance(h, str) for h in screen_headings):
        raise GeminiCheckError("screen の headings が空か文字列の配列でない（画面の見出しを読めていない）")
    screen_urls = screen["source_urls"]
    if not isinstance(screen_urls, list) or not screen_urls or not all(isinstance(u, str) for u in screen_urls):
        raise GeminiCheckError("screen の source_urls が空か文字列の配列でない（画面の参照先を読めていない）")
    if headings != [_squash(h) for h in screen_headings]:
        extra = [h for h in screen_headings if _squash(h) not in headings]
        problems.append(f"保存した本文の見出しの並びが画面と違う（保存 {len(headings)} 個 / 画面 {len(screen_headings)} 個。画面にあって保存に無い: {extra[:5]}）")
    blocks = [b for b in re.split(r"\n\s*\n", (report or "").strip()) if b.strip() and not b.lstrip().startswith("#")]
    if not blocks or not _squash(blocks[-1]).endswith(tail):
        problems.append("保存した本文の最後の段落が画面の最後の段落で終わっていない（末尾が欠けている）")
    unique = {u.strip() for u in sources if u.strip()}
    if screen["sources_expanded"] is not True:
        problems.append("参照先の欄が開いていない")
    if not unique:
        problems.append("参照先が 0 件（0 件は失敗）")
    else:
        shown = {u.strip() for u in screen_urls if u.strip()}
        count = screen["source_count"]
        if not isinstance(count, int) or isinstance(count, bool) or len(unique) != count or len(shown) != count:
            problems.append(f"参照先の件数が画面と違う（保存 {len(unique)} / 画面の件数 {count!r} / 画面の URL {len(shown)}）")
        if unique != shown:
            problems.append(
                f"参照先の URL の集合が画面と違う（画面にあって保存に無い {sorted(shown - unique)[:3]} / 保存にあって画面に無い {sorted(unique - shown)[:3]}）"
            )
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
    print(f"OK: 見出しの並び・本文の末尾・参照先 {len(set(sources))} 件の URL・会話が画面と一致した")
    return 0


if __name__ == "__main__":
    sys.exit(main())
