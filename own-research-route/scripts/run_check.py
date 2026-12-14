#!/usr/bin/env python3
"""実行を「完了」にする前の照合。実行ごとの一覧（作業フォルダの runs/<run-id>.json）と取得記録を突き合わせる。

  run_check.py <topic> --run <run-id> --begin --model <m> --effort <e> --estimate <見込み>
                                                                    … 実行を始める（開始時刻と、依頼者が選んだモデル・エフォート・見込みつきの一覧を作る。3 つとも必須）
  run_check.py <topic> --run <run-id> --add <file> --url <url>      … 取得した 1 件を一覧に足す（ハッシュは sources/<file> から）
  run_check.py <topic> --run <run-id> [--since <時刻>]              … 照合する（既定）

一覧の取得 1 件ごとに、(1) sources/ にファイルが実在し、(2) 中身が一覧の sha256 と合い、(3) fetch-log.jsonl に file・url・sha256 が全部同じで
status が OK の行があり、その行の at が実行の開始以降であることを確かめる。どれかが欠けたら終了コード 1。
別の実行が残した同じファイル名の行は、url・ハッシュ・時刻のどれかが違えばこの実行の証拠にならない。--since は追加の絞り込み。
上流の取り込みは、記録の書き込みに失敗しても警告だけで成功を返す。コマンドの成功を保存の証拠にしない。標準ライブラリだけ。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import locations  # noqa: E402
from _common import atomic_write_text  # noqa: E402
from _ledger import SOURCES_NAME, LedgerError, file_sha256, read_rows  # noqa: E402

RunCheckError = LedgerError
RUNS_DIR = "runs"
_RUN_ID = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$")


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


def _plain_name(name: str) -> bool:
    return bool(name) and "/" not in name and "\\" not in name and Path(name).name == name and name not in (".", "..")


def _manifest_path(work: Path, run_id: str) -> Path:
    if not isinstance(run_id, str) or not _RUN_ID.match(run_id):
        raise RunCheckError(f"run-id は英数字・. _ - で書く（64 字以内）: {run_id!r}")
    return Path(work) / RUNS_DIR / f"{run_id}.json"


def _read_manifest(work: Path, run_id: str) -> dict:
    path = _manifest_path(work, run_id)
    try:
        doc = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(doc, dict) or not isinstance(doc["acquisitions"], list) or not isinstance(doc["started_at"], str):
            raise TypeError("形が違う")
    except OSError as exc:
        raise RunCheckError(f"実行 {run_id} の一覧 {RUNS_DIR}/{run_id}.json を読めない（--begin で始めたか）: {exc}") from exc
    except (ValueError, KeyError, TypeError) as exc:
        raise RunCheckError(f"実行 {run_id} の一覧が読めない・形が違う: {exc}") from exc
    return doc


CHOICE_FIELDS = ("model", "effort", "estimate")


def begin_run(work: Path, run_id: str, *, model: str | None, effort: str | None, estimate: str | None) -> Path:
    """依頼者に聞いて決めたモデル・エフォート・見込みが無ければ始めない（既定の値で黙って走らせない）。"""
    path = _manifest_path(work, run_id)
    choice = {"model": model, "effort": effort, "estimate": estimate}
    missing = [k for k in CHOICE_FIELDS if not isinstance(choice[k], str) or not choice[k].strip()]
    if missing:
        flags = "・".join(f"--{k}" for k in missing)
        raise RunCheckError(f"{flags} が無い（{', '.join(missing)}）。調査を始める前に、使うモデルとエフォートを見込み（費用・時間）と一緒に依頼者に聞いて、その答えを書く")
    if path.exists():
        raise RunCheckError(f"実行 {run_id} の一覧は既にある（別の run-id にする）: {path}")
    doc = {"run_id": run_id, "started_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
           **{k: choice[k].strip() for k in CHOICE_FIELDS}, "acquisitions": []}
    atomic_write_text(path, json.dumps(doc, ensure_ascii=False, indent=2) + "\n")
    return path


def add_acquisition(work: Path, run_id: str, *, file: str, url: str) -> None:
    doc = _read_manifest(work, run_id)
    if not _plain_name(file):
        raise RunCheckError(f"ファイル名は sources/ 直下の名前で書く: {file!r}")
    path = Path(work) / SOURCES_NAME / file
    if not path.is_file():
        raise RunCheckError(f"{file}: sources/ に実在しない。一覧に足さない")
    doc["acquisitions"].append({"url": url, "file": file, "sha256": file_sha256(path)})
    atomic_write_text(_manifest_path(work, run_id), json.dumps(doc, ensure_ascii=False, indent=2) + "\n")


def verify_run(work: Path, run_id: str, *, since: str | None = None) -> int:
    """一覧のすべての取得が取得記録と一致すれば、その件数を返す。"""
    work = Path(work)
    doc = _read_manifest(work, run_id)
    started = parse_timestamp(doc["started_at"], label="started_at")
    floor = max(started, parse_timestamp(since, label="since")) if since else started
    acquisitions = doc["acquisitions"]
    if not acquisitions:
        raise RunCheckError(f"実行 {run_id} の一覧が 0 件。何も保存していない実行を完了にしない")
    for acq in acquisitions:
        if not isinstance(acq, dict) or not all(isinstance(acq.get(k), str) for k in ("url", "file", "sha256")) or not _plain_name(acq["file"]):
            raise RunCheckError(f"一覧の取得の形が違う（url・file・sha256 が文字列で、file は sources/ 直下の名前）: {acq!r}")
    rows = read_rows(work)  # 記録が無い・読めないときはここで止まる
    problems: list[str] = []
    for acq in acquisitions:
        name = acq["file"]
        path = work / SOURCES_NAME / name
        if not path.is_file():
            problems.append(f"{name}: sources/ に実在しない")
            continue
        if file_sha256(path) != acq["sha256"]:
            problems.append(f"{name}: 内容が一覧の sha256 と合わない（保存後に変わったか、別のファイルが上書きした）")
            continue
        matched = False
        for row in rows:
            if row.get("status") != "OK" or row.get("file") != name or row.get("url") != acq["url"] or row.get("sha256") != acq["sha256"]:
                continue
            try:
                at = parse_timestamp(str(row.get("at", "")), label="at")
            except RunCheckError:
                continue
            if at >= floor:
                matched = True
                break
        if not matched:
            problems.append(f"{name}: fetch-log.jsonl に、この実行（開始 {floor.isoformat()} 以降）の file・url・sha256 が一致する status OK の行が無い（保存の記録が書けていない）")
    if problems:
        raise RunCheckError("; ".join(problems))
    return len(acquisitions)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="実行の完了前に、実行の一覧と取得記録を照合する")
    parser.add_argument("topic")
    parser.add_argument("--run", required=True, metavar="RUN_ID")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--begin", action="store_true", help="実行を始める（一覧を作る）")
    mode.add_argument("--add", metavar="FILE", help="取得した 1 件（sources/ 直下のファイル名）を一覧に足す。--url が要る")
    parser.add_argument("--url", help="--add で、取得に使った URL（取り込みで --url を付けなかったときは空文字）")
    parser.add_argument("--since", help="追加の絞り込み: この時刻（タイムゾーン付き ISO 8601）以降の記録だけを証拠にする")
    parser.add_argument("--model", help="--begin で必須: 依頼者が選んだモデル（調査手段ごと。例: 'Gemini: <画面のモード>; サブエージェント: <モデル>'）")
    parser.add_argument("--effort", help="--begin で必須: 依頼者が選んだエフォート（推論の深さ）")
    parser.add_argument("--estimate", help="--begin で必須: 依頼者に見せた見込み（費用・使用量・時間。例: 'サブエージェント 4 本・約 30 分'）")
    args = parser.parse_args(argv)
    try:
        _, work, _ = locations.resolve(args.topic)
        if args.begin:
            path = begin_run(work, args.run, model=args.model, effort=args.effort, estimate=args.estimate)
            print(f"OK: 実行 {args.run} を始めた: {path}")
        elif args.add is not None:
            if args.url is None:
                raise RunCheckError("--add には --url が要る（url の無い取り込みは --url '' と書く）")
            add_acquisition(work, args.run, file=args.add, url=args.url)
            print(f"OK: {args.add} を実行 {args.run} の一覧に足した")
        else:
            n = verify_run(work, args.run, since=args.since)
            print(f"OK: {n} 件の取得が実在し、取得記録の行と一致した")
    except (locations.LocationError, LedgerError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
