#!/usr/bin/env python3
"""調査報告書を検査する。作業フォルダのドラフト（report.draft.md）があればそれを、無ければ vault の調査報告書を読み、どちらを検査したかを出す。

  report_check.py <topic> [--allow-no-confirmed]

必須: front matter（title・kind: research-report・question・date・methods・status・repos は list）、使い方の注意・実行の記録（表に 1 行以上）・
主張の表の節。date が 2026-12-15 以降（と読めない日付）の報告書は、冒頭の「使った手順」の表（手順 | 実施 | 本数・モデル・エフォート |
省略・変更の理由）に 1 行以上が要り、実施が 省略・変更 の行は理由が要る。主張の表の列は 主張 | 状態 | 根拠 | 引用。状態が 確認済み の行は、根拠（`<topic>#<n>`）が publish-map.json にあり、
生成レポートでも vault に出ていない資料でもなく、引用が対応する作業フォルダの原文の中にそのまま（前後の空白を除いて）在ること。
主張の行が 0 件は失敗。確認済みが 0 件も失敗（--allow-no-confirmed を付けたときだけ、何も確認されていないと表示して通す）。
vault に出していない資料は、報告書の本文にファイル名と「vault に出していない」が書かれていること。
失敗は 1 件ずつ該当の行を出して終了コード 1。標準ライブラリだけ。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import _frontmatter  # noqa: E402
import locations  # noqa: E402
from _common import DRAFT_NAME, legacy_warning, split_draft  # noqa: E402

PUBLISH_MAP = "publish-map.json"
CLAIM_COLUMNS = ["主張", "状態", "根拠", "引用"]
CONFIRMED, UNCONFIRMED = "確認済み", "未確認"
WITHHELD_PHRASE = "vault に出していない"
GENERATED = "生成レポート"
PROCEDURE = "使った手順"
PROCEDURE_STATES = ("実施", "省略", "変更")
PROCEDURE_ROLLOUT = "2026-12-15"  # この日付以降（と読めない日付）の報告書は「使った手順」の節が必須
_NO_REASON = {"", "—", "-", "–", "なし"}
REQUIRED_KEYS = ("title", "kind", "question", "date", "methods", "status")


class ReportCheckError(Exception):
    def __init__(self, problems: list[str]):
        self.problems = problems
        super().__init__("; ".join(problems))


@dataclass
class Result:
    confirmed: int
    claims: int
    notice: str = ""


def _section(lines: list[str], title: str) -> list[str] | None:
    """見出しに title を含む最初の節の本文（次の同じか上の階層の見出しまで）。無ければ None。"""
    start = level = None
    for i, line in enumerate(lines):
        m = re.match(r"^(#{1,6})\s+(.*)$", line)
        if not m:
            continue
        if start is None:
            if title in m.group(2):
                start, level = i + 1, len(m.group(1))
        elif len(m.group(1)) <= level:
            return lines[start:i]
    return lines[start:] if start is not None else None


def _split_row(line: str) -> list[str]:
    inner = line.strip()
    inner = inner[1:] if inner.startswith("|") else inner
    inner = inner[:-1] if inner.endswith("|") and not inner.endswith("\\|") else inner
    cells = re.split(r"(?<!\\)\|", inner)
    return [c.strip().replace("\\|", "|") for c in cells]


def _table(section: list[str]):
    """節の最初の表: (header, [(元の行, cells)])。表が無ければ None。区切り行は除く。"""
    rows = []
    started = False
    for line in section:
        if line.lstrip().startswith("|"):
            started = True
            rows.append(line)
        elif started:
            break
    if len(rows) < 2:
        return None
    header = _split_row(rows[0])
    body = [(r, _split_row(r)) for r in rows[2:]]
    return header, body


def _procedure_problems(lines: list[str], date) -> list[str]:
    date_text = str(date or "")
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", date_text) and date_text < PROCEDURE_ROLLOUT:
        return []
    sec = _section(lines, PROCEDURE)
    tbl = _table(sec) if sec is not None else None
    if tbl is None or not tbl[1] or len(tbl[0]) < 4:
        return [f"{PROCEDURE}の節に、手順 | 実施 | 本数・モデル・エフォート | 省略・変更の理由 の表と 1 行以上が要る（報告の冒頭に置く。省略した手順も行に書く）"]
    problems = []
    for raw, cells in tbl[1]:
        if len(cells) < 4:
            problems.append(f"{PROCEDURE}の行の列数が足りない: {raw.strip()}")
            continue
        step, state, reason = cells[0], cells[1], cells[3]
        if state not in PROCEDURE_STATES:
            problems.append(f"{PROCEDURE}の行「{step}」: 実施の欄が {' / '.join(PROCEDURE_STATES)} でない: {state!r}")
        elif state != "実施" and reason.strip() in _NO_REASON:
            problems.append(f"{PROCEDURE}の行「{step}」: {state}したのに理由が無い")
    return problems


def check_report(text: str, topic: str, entries: list[dict], work_dir: Path, *, allow_no_confirmed: bool = False) -> Result:
    problems: list[str] = []
    lead = _frontmatter.leading_block(text)
    if lead is None or not lead[1]:
        raise ReportCheckError(["front matter が無いか閉じていない（先頭の --- から --- まで）"])
    fm = _frontmatter.parse(lead[0])
    for key in REQUIRED_KEYS:
        value = fm.get(key)
        if value in (None, "", []):
            problems.append(f"front matter の {key} が無いか空")
    if fm.get("kind") not in (None, "", "research-report"):
        problems.append(f"front matter の kind が research-report でない: {fm.get('kind')!r}")
    if not isinstance(fm.get("repos"), list):
        problems.append("front matter の repos が list でない（無ければ [] と書く）")
    lines = text.split("\n")
    problems.extend(_procedure_problems(lines, fm.get("date")))
    if _section(lines, "使い方の注意") is None:
        problems.append("使い方の注意の節が無い")
    run = _section(lines, "実行の記録")
    run_table = _table(run) if run is not None else None
    if run is None:
        problems.append("実行の記録の節が無い")
    elif run_table is None or not run_table[1] or not any("実行" in h for h in run_table[0]) or not any("状態" in h for h in run_table[0]):
        problems.append("実行の記録の節に、実行・状態の列を持つ表と 1 行以上の記録が要る")
    by_id = {e["source_id"]: e for e in entries if e.get("source_id")}
    confirmed = claims = 0
    claim_sec = _section(lines, "主張の表")
    if claim_sec is None:
        problems.append("主張の表の節が無い")
    else:
        tbl = _table(claim_sec)
        if tbl is None or [h.strip() for h in tbl[0]] != CLAIM_COLUMNS:
            problems.append(f"主張の表の列が {' | '.join(CLAIM_COLUMNS)} でない")
        else:
            for raw, cells in tbl[1]:
                if len(cells) != 4:
                    problems.append(f"主張の表の行の列数が 4 でない: {raw.strip()}")
                    continue
                claims += 1
                claim, state, sid, quote = cells[0], cells[1], cells[2].strip("` "), cells[3].strip()
                where = f"主張の行「{claim}」"
                if state not in (CONFIRMED, UNCONFIRMED):
                    problems.append(f"{where}: 状態が 確認済み / 未確認 でない: {state!r}")
                    continue
                if state == UNCONFIRMED:
                    continue
                confirmed += 1
                ent = by_id.get(sid) if sid.startswith(f"{topic}#") else None
                if ent is None:
                    problems.append(f"{where}: 根拠 {sid!r} が publish-map.json に無い（<話題>#<番号> で書く）")
                    continue
                if ent.get("kind") == GENERATED:
                    problems.append(f"{where}: 根拠 {sid} は生成レポート。生成レポートは根拠にできない")
                    continue
                if ent.get("status") == "withheld":
                    problems.append(f"{where}: 根拠 {sid} は vault に出ていない（withheld）。確認済みにできない")
                    continue
                if not quote:
                    problems.append(f"{where}: 引用が空")
                    continue
                path = Path(work_dir) / ent["file"]
                try:
                    source_text = path.read_text(encoding="utf-8", errors="replace")
                except OSError as exc:
                    problems.append(f"{where}: 根拠の原文 {ent['file']} を読めない: {exc}")
                    continue
                if quote not in source_text:
                    problems.append(f"{where}: 引用が根拠 {sid}（{ent['file']}）の中にそのままは無い: {quote!r}")
        if claims == 0 and not any("列が" in p for p in problems):
            problems.append("主張の表に行が 0 件（0 件は失敗）")
    if claims and confirmed == 0 and not allow_no_confirmed:
        problems.append("確認済みの行が 0 件（--allow-no-confirmed を付けたときだけ通せる）")
    withheld = [e for e in entries if e.get("status") == "withheld"]
    for e in withheld:
        names = {e["file"], Path(e["file"]).name}
        if not any(n in text for n in names):
            problems.append(f"vault に出していない {e['file']} が報告書に書かれていない（未解決の点に書く）")
    if withheld and WITHHELD_PHRASE not in text:
        problems.append(f"vault に出していない資料があるのに、報告書に「{WITHHELD_PHRASE}」と書かれていない")
    # 逆向き: 出す（出した）資料を「vault に出していない」と書いていれば食い違い
    not_in_vault_lines = [l for l in text.splitlines() if WITHHELD_PHRASE in l]
    for e in entries:
        if e.get("status") == "withheld" or not e.get("vault_path") or e.get("kind") == "調査報告書":
            continue
        name = Path(e["file"]).name
        if any(re.search(rf"(?<![\w.-]){re.escape(name)}(?![\w.-])", l) for l in not_in_vault_lines):
            problems.append(f"{e['file']} は vault に出す（出した）のに、報告書は「{WITHHELD_PHRASE}」と書いている")
    if problems:
        raise ReportCheckError(problems)
    notice = "確認済みの主張は 0 件（何も確認されていない）" if confirmed == 0 else ""
    return Result(confirmed=confirmed, claims=claims, notice=notice)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="調査報告書を vault へ出す前に検査する")
    parser.add_argument("topic")
    parser.add_argument("--allow-no-confirmed", action="store_true", help="確認済みの行が 0 件でも通す（何も確認されていないと表示する）")
    args = parser.parse_args(argv)
    try:
        _, work, vault = locations.resolve(args.topic)
        legacy = legacy_warning(work)
        if legacy:
            print(f"WARN {legacy}")
        draft, vault_report = work / DRAFT_NAME, vault / f"{args.topic}.md"
        if draft.is_file():
            report, label = draft, f"ドラフト（{DRAFT_NAME}）"
        elif vault_report.is_file():
            report, label = vault_report, "vault の調査報告書"
        else:
            raise locations.LocationError(f"調査報告書が無い（作業フォルダの {DRAFT_NAME} も vault の {args.topic}.md も無い）")
        mp = work / PUBLISH_MAP
        if not mp.is_file():
            raise locations.LocationError(f"{PUBLISH_MAP} が無い。先に publish.py {args.topic} --plan を実行する: {mp}")
        entries = json.loads(mp.read_text(encoding="utf-8"))["entries"]
        text = split_draft(report.read_bytes())[1].decode("utf-8") if report == draft else report.read_text(encoding="utf-8")  # マーカー行は検査しない
        res = check_report(text, args.topic, entries, work, allow_no_confirmed=args.allow_no_confirmed)
    except locations.LocationError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    except (OSError, ValueError, KeyError) as exc:
        print(f"ERROR: 入力を読めない: {exc}", file=sys.stderr)
        return 1
    except ReportCheckError as exc:
        for p in exc.problems:
            print(f"ERROR: {p}", file=sys.stderr)
        return 1
    print(f"検査した対象: {label}")
    print(f"OK: 主張 {res.claims} 行、確認済み {res.confirmed} 行")
    if res.notice:
        print(res.notice)
    return 0


if __name__ == "__main__":
    sys.exit(main())
