#!/usr/bin/env python3
"""作業フォルダから話題フォルダ（vault）へ、決まった種類だけを出す。

  publish.py <topic> [--plan] [--scanner CMD] [--hold NAME]... [--release NAME]... [--allow-no-confirmed]

出すもの（許可リスト）: 調査報告書（作業フォルダの report.md → <topic>.md）・sources/*.md の原文・兄弟の .pdf を持つ sources/*.txt（中身を 1 バイトも
変えず <stem>.pdf-text.md の名前で）・sources/gemini-report-*.md の生成レポート。map.md・log.md・article.md・insight.md・html・json・jsonl・pdf・
鍵・状態記録は出さない。
- 出す原文はすべて fetch-log.jsonl に OK の行があり、sha256 が中身と合うこと。1 件でも合わなければ何も出さずに失敗する。
- ファイルごとに出す前の検査をする。当たったファイルは出さず、作業フォルダにだけ残し、理由つきで一覧に出す（withheld）。
  scanner（vibe-guard scan-text。--scanner か環境変数 RESEARCH_ROUTE_SCANNER で差し替え可）／先頭が --- の本文・leading frontmatter の project／
  聞いてから出す種類（via=user-browser の原文・--hold で名指ししたファイル。--release で外す）。検査器が無ければ止まる（fail closed）。
  `---` の行が 2 つ以上ある原文は出すが、map に警告 index-may-drop-leading-text を残す。
- publish-map.json（作業フォルダ）に、ファイル・vault の中のパス・sha256・種別・元の URL・原文の番号（<話題>#<n>、再実行で不変）・状態を残す。
- 一式を作業フォルダの中の作業場所（vault の外）でそろえて照合してから話題フォルダへ置く。途中で失敗したら置いたものを戻し、戻せなければ
  作業フォルダに .publish-incomplete を残して失敗する。再実行で何も変わらない。人が vault で直した調査報告書は上書きしない。
- --plan は vault へ何も書かず、map だけを作る（調査報告書を書く前に、原文の番号と参照の表を得るため）。
vault のデータ repo では git を動かさない。標準ライブラリだけ。
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shlex
import shutil
import subprocess
import sys
from dataclasses import dataclass, field
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import _frontmatter  # noqa: E402
import locations  # noqa: E402
import report_check  # noqa: E402
from _common import atomic_write_text, sha256_bytes  # noqa: E402
from _ledger import LedgerError, checked_ok_rows, is_generated_report, read_rows  # noqa: E402
from topic_lock import LockError, TopicLock  # noqa: E402

PUBLISH_MAP = "publish-map.json"
STAGING_NAME = ".publish-staging"
INCOMPLETE_MARKER = ".publish-incomplete"
SCANNER_ENV = "RESEARCH_ROUTE_SCANNER"
DEFAULT_SCANNER = "vibe-guard"
SCAN_TIMEOUT = 120
KIND_ORIGINAL, KIND_PDF_TEXT, KIND_GENERATED, KIND_REPORT = "原文", "PDF の本文", "生成レポート", "調査報告書"
WARN_INDEX = "index-may-drop-leading-text"
_PROJECT = re.compile(r"^project\s*:")


class PublishError(Exception):
    pass


@dataclass
class Candidate:
    file: str  # 作業フォルダからの相対パス（sources/a.md・report.md）
    kind: str
    vault_path: str | None
    data: bytes
    sha: str
    url: str | None = None
    source_id: str | None = None
    status: str = "publish"
    reason: str | None = None
    detail: str | None = None
    warnings: list[str] = field(default_factory=list)

    @property
    def name(self) -> str:
        return Path(self.file).name


@dataclass
class Result:
    placed: list[str] = field(default_factory=list)
    unchanged: list[str] = field(default_factory=list)
    withheld: list[dict] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    plan: bool = False


# --- discovery ---------------------------------------------------------------------------------------

def _discover(work: Path, topic: str) -> list[Candidate]:
    cands: list[Candidate] = []
    report = work / "report.md"
    if report.is_file():
        data = report.read_bytes()
        cands.append(Candidate("report.md", KIND_REPORT, f"{topic}.md", data, sha256_bytes(data)))
    src = work / "sources"
    if not src.is_dir():
        raise PublishError(f"作業フォルダに sources/ が無い: {src}")
    for path in sorted(src.iterdir(), key=lambda p: p.name):
        if not path.is_file() or path.name.startswith("."):
            continue
        name, suffix = path.name, path.suffix.lower()
        data = path.read_bytes()
        rel = f"sources/{name}"
        if suffix == ".md":
            kind = KIND_GENERATED if is_generated_report(name) else KIND_ORIGINAL
            cands.append(Candidate(rel, kind, rel, data, sha256_bytes(data)))
        elif suffix == ".txt":
            if (src / f"{path.stem}.pdf").is_file():
                cands.append(Candidate(rel, KIND_PDF_TEXT, f"sources/{path.stem}.pdf-text.md", data, sha256_bytes(data)))
            else:
                c = Candidate(rel, KIND_ORIGINAL, None, data, sha256_bytes(data), status="withheld", reason="not-allowlisted")
                c.detail = "兄弟の .pdf が無い .txt は許可リストに無い"
                cands.append(c)
    seen: dict[str, str] = {}
    for c in cands:
        if c.vault_path:
            key = c.vault_path.lower()  # 大文字小文字を区別しない置き場（macOS）でも重ならないように
            if key in seen:
                raise PublishError(f"vault での名前が重なる: {c.file} と {seen[key]} がどちらも {c.vault_path} になる")
            seen[key] = c.file
    return cands


def _attach_ledger(work: Path, cands: list[Candidate]) -> dict[str, list[dict]]:
    """原文の候補すべてに OK の行があり sha256 が中身と合うことを確かめる。url を付ける。ファイル名ごとの OK の行を返す。"""
    try:
        rows = read_rows(work)
        checked = {r["file"]: r for r in checked_ok_rows(work, rows)}
    except LedgerError as exc:
        raise PublishError(f"取得記録の照合に失敗した（sha256 / 行 / ファイル）: {exc}") from exc
    by_file: dict[str, list[dict]] = {}
    for r in rows:
        if r.get("status") == "OK" and isinstance(r.get("file"), str):
            by_file.setdefault(r["file"], []).append(r)
    for c in cands:
        if c.file == "report.md":
            continue
        row = checked.get(c.name)
        if row is None:
            raise PublishError(f"{c.file} に status OK の取得記録が無い（出さない）")
        if row["sha256"] != c.sha:
            raise PublishError(f"{c.file} の中身が取得記録の sha256 と合わない")
        c.url = row["url"] or None
    return by_file


def _assign_ids(topic: str, cands: list[Candidate], previous: dict) -> int:
    ids = {e["file"]: e["source_id"] for e in previous.get("entries", []) if e.get("source_id")}
    counter = int(previous.get("id_counter", 0))
    for sid in ids.values():
        m = re.search(r"#(\d+)$", sid)
        if m:
            counter = max(counter, int(m.group(1)))
    for c in cands:
        if c.file == "report.md":
            continue
        if c.file in ids:
            c.source_id = ids[c.file]
        else:
            counter += 1
            c.source_id = f"{topic}#{counter}"
    return counter


# --- preflight ---------------------------------------------------------------------------------------

def _frontmatter_issue(text: str) -> tuple[str | None, list[str]]:
    lead = _frontmatter.leading_block(text)
    if lead is not None:
        if any(_PROJECT.match(l.strip()) for l in lead[0]):
            return "frontmatter-project", []
        return "frontmatter-start", []
    rules = sum(1 for l in text.split("\n") if l.rstrip("\r") == "---")
    return None, ([WARN_INDEX] if rules >= 2 else [])


def _project_in_report(text: str) -> bool:
    lead = _frontmatter.leading_block(text)
    return lead is not None and any(_PROJECT.match(l.strip()) for l in lead[0])


def _scanner_argv(scanner: str) -> list[str]:
    try:
        argv = shlex.split(scanner)
    except ValueError as exc:
        raise PublishError(f"検査器の指定が読めない: {exc}") from exc
    if not argv or shutil.which(argv[0]) is None:
        raise PublishError(
            f"検査器（vibe-guard）が見つからない: {scanner!r}。検査しないまま出さず、止まる（--scanner / {SCANNER_ENV} で指定できる）"
        )
    return argv


def _scan(argv: list[str], c: Candidate, work: Path, topic: str, data_root: Path) -> str | None:
    """検査に当たったら理由、通れば None。起動できない・時間切れは止める（fail closed）。"""
    source_path = f"vault/research/{topic}/{c.vault_path}"
    cmd = [*argv, "scan-text", str(work / c.file), "--source-path", source_path, "--source-root", str(data_root)]
    try:
        out = subprocess.run(cmd, capture_output=True, text=True, timeout=SCAN_TIMEOUT)
    except (OSError, subprocess.SubprocessError) as exc:
        raise PublishError(f"検査器を実行できない（{c.file}）: {exc}。検査しないまま出さず、止まる") from exc
    if out.returncode == 0:
        return None
    msg = (out.stderr or out.stdout or "").strip().splitlines()
    return (msg[0] if msg else f"終了コード {out.returncode}")[:200]


def _preflight(cands: list[Candidate], by_file: dict[str, list[dict]], work: Path, topic: str, loc, scanner_argv, hold, release) -> None:
    names = {c.name for c in cands} | {c.vault_path for c in cands if c.vault_path} | {Path(c.vault_path).name for c in cands if c.vault_path}
    for opt, values in (("--hold", hold), ("--release", release)):
        for v in values:
            if v not in names:
                raise PublishError(f"{opt} に指定した {v} に当たるファイルが無い（名前の打ち間違いで黙って効かないのを防ぐ）")

    def named(c: Candidate, values) -> bool:
        return any(v in (c.name, c.file, c.vault_path, Path(c.vault_path or "").name) for v in values)

    for c in cands:
        text = c.data.decode("utf-8", errors="replace")
        if c.file == "report.md":
            if _project_in_report(text):
                raise PublishError("調査報告書の front matter に project の欄がある（vault 全体の夜間の検査に当たる）。消してから出す")
            hit = _scan(scanner_argv, c, work, topic, loc.root)
            if hit:
                raise PublishError(f"調査報告書が vibe-guard の検査に当たった: {hit}")
            continue
        if c.status == "withheld":
            continue
        released = named(c, release)
        user_browser = (not c.kind == KIND_GENERATED) and any(r.get("via") == "user-browser" for r in by_file.get(c.name, []))
        if (named(c, hold) or user_browser) and not released:
            c.status, c.reason = "withheld", "ask-first"
            c.detail = "--hold で名指しされた" if named(c, hold) else "依頼者が渡した・ログインが要るページから取った本文（via=user-browser）。依頼者に聞いてから --release で出す"
            continue
        reason, warns = _frontmatter_issue(text)
        if reason:
            c.status, c.reason = "withheld", reason
            c.detail = "先頭が --- の本文は frontmatter として読まれる（vault 全体の夜間の検査に当たる）"
            continue
        c.warnings = warns
        hit = _scan(scanner_argv, c, work, topic, loc.root)
        if hit:
            c.status, c.reason, c.detail = "withheld", "scanner", hit


# --- map ---------------------------------------------------------------------------------------------

def _entries(cands: list[Candidate], vault: Path, *, final: bool) -> list[dict]:
    out = []
    ordered = sorted(cands, key=lambda c: (c.file != "report.md", int(c.source_id.rsplit("#", 1)[1]) if c.source_id else 0))
    for c in ordered:
        withheld = c.status == "withheld"
        if withheld:
            status = "withheld"
        elif final:
            status = "published"
        else:  # 計画: vault に同じ中身が既にあれば published、なければ planned
            dest = vault / c.vault_path
            status = "published" if dest.is_file() and sha256_bytes(dest.read_bytes()) == c.sha else "planned"
        out.append(
            {
                "file": c.file,
                "vault_path": None if withheld else c.vault_path,
                "sha256": c.sha,
                "kind": c.kind,
                "original_url": c.url,
                "source_id": c.source_id,
                "status": status,
                "reason": c.reason if withheld else None,
                "warnings": c.warnings,
            }
        )
    return out


def _load_map(work: Path) -> dict:
    path = work / PUBLISH_MAP
    if not path.is_file():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        raise PublishError(f"{PUBLISH_MAP} を読めない（壊れている。消さずに人が確かめる）: {exc}") from exc
    if not isinstance(data, dict):
        raise PublishError(f"{PUBLISH_MAP} が JSON のオブジェクトでない")
    return data


def _write_map(work: Path, topic: str, entries: list[dict], counter: int, report_digest) -> None:
    doc = {"version": 1, "topic": topic, "id_counter": counter, "report_digest": report_digest, "entries": entries}
    text = json.dumps(doc, ensure_ascii=False, indent=2) + "\n"
    path = work / PUBLISH_MAP
    if path.is_file() and path.read_text(encoding="utf-8") == text:
        return  # 何も変わらないときは書かない（再実行で何も変わらない）
    atomic_write_text(path, text)


# --- placement ---------------------------------------------------------------------------------------

def _place_file(staged: Path, dest: Path) -> None:
    """作業場所のファイルを dest と同じフォルダの一時名へ写してから置き換える（別の drive でも途中の姿を見せない）。"""
    tmp = dest.parent / f".{dest.name}.publish-tmp"
    try:
        shutil.copyfile(staged, tmp)
        os.replace(tmp, dest)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass


def _remove_file(path: Path) -> None:
    path.unlink()


def _undo(placed: list[tuple[Path, bytes | None]], created_dirs: list[Path]) -> list[str]:
    """置いたものを戻す。戻せなかったものの一覧を返す。"""
    failed: list[str] = []
    for dest, backup in reversed(placed):
        try:
            if backup is None:
                if dest.exists():
                    _remove_file(dest)
            else:
                dest.write_bytes(backup)
        except OSError as exc:
            failed.append(f"{dest}: {exc}")
    for d in reversed(created_dirs):
        try:
            d.rmdir()
        except OSError:
            pass
    return failed


def run(
    topic: str,
    loc: locations.Locations,
    *,
    scanner: str | None = None,
    hold=(),
    release=(),
    plan: bool = False,
    allow_no_confirmed: bool = False,
) -> Result:
    work, vault = locations.topic_paths(loc, topic)
    scanner_argv = _scanner_argv(scanner or os.environ.get(SCANNER_ENV) or DEFAULT_SCANNER)
    if not work.is_dir():
        raise PublishError(f"作業フォルダが無い: {work}")
    result = Result(plan=plan)
    with TopicLock(work):
        previous = _load_map(work)
        cands = _discover(work, topic)
        if not any(c.file == "report.md" for c in cands) and not plan:
            raise PublishError(f"作業フォルダに report.md が無い（調査報告書を書いてから出す）: {work}")
        by_file = _attach_ledger(work, cands)
        counter = _assign_ids(topic, cands, previous)
        _preflight(cands, by_file, work, topic, loc, scanner_argv, list(hold), list(release))
        entries = _entries(cands, vault, final=not plan)
        report = next((c for c in cands if c.file == "report.md"), None)
        result.withheld = [e for e in entries if e["status"] == "withheld"]
        for e in entries:
            for w in e["warnings"]:
                result.warnings.append(f"{e['file']}: {w}")
        for e in result.withheld:  # すでに vault にある原文が今回は出せない
            for c in cands:
                if c.file == e["file"] and c.vault_path and (vault / c.vault_path).exists():
                    result.warnings.append(f"{c.file} は出せないが、vault に既にある（自動では消さない）: {c.vault_path}")
        if plan:
            _write_map(work, topic, entries, counter, previous.get("report_digest"))
            return result
        try:
            report_check.check_report(report.data.decode("utf-8"), topic, entries, work, allow_no_confirmed=allow_no_confirmed)
        except (report_check.ReportCheckError, UnicodeDecodeError) as exc:
            detail = "; ".join(exc.problems) if isinstance(exc, report_check.ReportCheckError) else "UTF-8 でない"
            raise PublishError(f"調査報告書の検査に失敗した（出さない）: {detail}") from exc
        _publish(topic, work, vault, cands, entries, counter, previous, result)
    return result


def _publish(topic, work: Path, vault: Path, cands, entries, counter, previous, result: Result) -> None:
    todo = [c for c in cands if c.status != "withheld"]
    report = next(c for c in cands if c.file == "report.md")
    # 人が直した調査報告書を上書きしない
    vault_report = vault / report.vault_path
    if vault_report.is_file():
        current = sha256_bytes(vault_report.read_bytes())
        if current != report.sha and current != previous.get("report_digest"):
            raise PublishError(f"vault の調査報告書 {report.vault_path} は、skill が最後に書いた後に人が直した（または skill が書いたものでない）。上書きしない。確かめてから対処する")
    # 原文は書き換えない決まり。違うものが既にあれば止まる（上書きしない）
    for c in todo:
        dest = vault / c.vault_path
        if c is not report and dest.is_file() and sha256_bytes(dest.read_bytes()) != c.sha:
            raise PublishError(f"vault の {c.vault_path}（{c.file}）が作業フォルダの原文と違う。人が直したか別の資料が上書きした可能性がある。上書きせずに止まる")
    staging = work / STAGING_NAME
    shutil.rmtree(staging, ignore_errors=True)
    try:
        # 1. vault の外で一式をそろえて照合する
        for c in todo:
            target = staging / c.vault_path
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(c.data)
            if sha256_bytes(target.read_bytes()) != c.sha:
                raise PublishError(f"作業場所での写しが元と合わない: {c.file}")
        # 2. 置く（原文を先、調査報告書を最後）。置いたものは記録し、失敗したら戻す
        order = [c for c in todo if c is not report] + [report]
        created: list[Path] = []
        d = vault
        missing = []
        while not d.exists():
            missing.append(d)
            d = d.parent
        for d in reversed(missing):
            d.mkdir()
            created.append(d)
        placed: list[tuple[Path, bytes | None]] = []
        try:
            for c in order:
                dest = vault / c.vault_path
                if dest.exists() and sha256_bytes(dest.read_bytes()) == c.sha:
                    result.unchanged.append(c.vault_path)
                    continue
                if not dest.parent.exists():
                    dest.parent.mkdir(parents=True)
                    created.append(dest.parent)
                backup = dest.read_bytes() if dest.exists() else None
                _place_file(staging / c.vault_path, dest)
                placed.append((dest, backup))
                result.placed.append(c.vault_path)
            for c in todo:  # 置いた先をもう一度照合する
                if sha256_bytes((vault / c.vault_path).read_bytes()) != c.sha:
                    raise PublishError(f"置いた先の中身が一致しない: {c.vault_path}")
        except BaseException as exc:
            failed = _undo(placed, created)
            result.placed.clear()
            if failed:
                (work / INCOMPLETE_MARKER).write_text(
                    "vault への公開が途中で失敗し、戻しきれなかった。次のファイルを確かめる:\n" + "\n".join(failed) + "\n", encoding="utf-8"
                )
                raise PublishError(f"公開が未完了のまま止まった（{exc}）。戻せなかったファイルがある。{INCOMPLETE_MARKER} を作業フォルダに残した: {'; '.join(failed)}") from exc
            if isinstance(exc, PublishError):
                raise
            raise PublishError(f"公開の途中で失敗した（{exc}）。置いたものは戻した。何も公開していない") from exc
        _write_map(work, topic, entries, counter, report.sha)
        marker = work / INCOMPLETE_MARKER
        if marker.exists():
            marker.unlink()
    finally:
        shutil.rmtree(staging, ignore_errors=True)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="作業フォルダから話題フォルダ（vault）へ決まった種類だけを出す")
    parser.add_argument("topic")
    parser.add_argument("--plan", action="store_true", help="vault へ何も書かず、publish-map.json だけを作る")
    parser.add_argument("--scanner", help=f"検査器のコマンド（既定は環境変数 {SCANNER_ENV}、なければ {DEFAULT_SCANNER}）")
    parser.add_argument("--hold", action="append", default=[], metavar="NAME", help="聞いてから出すファイルを名指しで止める（繰り返し可）")
    parser.add_argument("--release", action="append", default=[], metavar="NAME", help="依頼者に確認できた ask-first のファイルを出す（繰り返し可）")
    parser.add_argument("--allow-no-confirmed", action="store_true", help="確認済みの行が 0 件でも通す")
    args = parser.parse_args(argv)
    try:
        loc, _, _ = locations.resolve(args.topic)
        res = run(
            args.topic, loc, scanner=args.scanner, hold=args.hold, release=args.release, plan=args.plan, allow_no_confirmed=args.allow_no_confirmed
        )
    except (locations.LocationError, PublishError, LockError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    if res.plan:
        print("計画: publish-map.json を作った（vault へは何も書いていない）")
    else:
        print(f"OK: 置いた {len(res.placed)} 件、変更なし {len(res.unchanged)} 件")
        for p in res.placed:
            print(f"  置いた {p}")
    for e in res.withheld:
        print(f"WITHHELD {e['file']}（{e['reason']}）: 作業フォルダにだけ残した。調査報告書の未解決の点に「vault に出していない」と書く")
    for w in res.warnings:
        print(f"WARN {w}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
