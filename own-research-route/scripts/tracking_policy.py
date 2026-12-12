#!/usr/bin/env python3
"""research/ の git 追跡の決まりを、repo の状態から決める。

  tracking_policy.py [<repo_dir>] [--visibility public|private|unknown --collaborators yes|no|unknown]
                     [--tracked-from-stdin] [--json]

- decide(): 純粋な判定（ネットワークなし）。公開・非公開・判定できない・追跡済みの 4 つの状態をテストで固定している。
- lookup_repo_state(): gh で公開か非公開か・共同作業者の有無を引く。判定と分けてあり、失敗は unknown（共同作業者は None）にする。
- 公開扱い（public_like）= 非公開と確かめられなかったすべて、または共同作業者がいる／分からない repo。
- 追跡済みのファイルのうち、除外すべきものが 1 つでもあれば violations に入れ、終了コード 1。
  `.gitignore` に書いただけでは追跡済みのファイルは外れない。`git rm --cached` が要る。
標準ライブラリだけ。
"""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
from pathlib import PurePosixPath

# path class names (the keys of the decision)
SUMMARY, MAP, LOG, FETCH_LOG = "summary", "map", "log", "fetch_log"
SOURCES_TEXT, SOURCES_PDF, GENERATED_HTML, STATE_RECORD = "sources_text", "sources_pdf", "generated_html", "state_record"
UNSPECIFIED = "unspecified"

RECORD_FILES = {"summary.md": SUMMARY, "map.md": MAP, "log.md": LOG, "fetch-log.jsonl": FETCH_LOG}
STATE_RECORD_NAME = ".run-state.json"  # 実行の状態記録（会話の URL・開始時刻・状態）。話題フォルダ直下。常に除外


def classify_path(path: str) -> str | None:
    """research/<話題>/... のパスを決まりの上の分類に。research/ の外は None。"""
    parts = PurePosixPath(path).parts
    if len(parts) < 3 or parts[0] != "research":
        return None
    rel = parts[2:]
    name = rel[-1]
    lower = name.lower()
    if rel[0] == "sources" and len(rel) >= 2:
        if lower.endswith(".pdf"):
            return SOURCES_PDF
        if lower.endswith((".html", ".htm")):
            return GENERATED_HTML
        return SOURCES_TEXT
    if len(rel) == 1 and name in RECORD_FILES:
        return RECORD_FILES[name]
    if lower.endswith((".html", ".htm")):
        return GENERATED_HTML
    if name == STATE_RECORD_NAME or lower.endswith(".lock"):
        return STATE_RECORD
    return UNSPECIFIED


def _is_private_clean(visibility: str, has_collaborators: bool | None) -> bool:
    return visibility == "private" and has_collaborators is False


def decide(visibility: str, has_collaborators: bool | None, tracked_paths: list[str]) -> dict:
    """公開か非公開か・共同作業者・追跡済みのパスから、追跡と除外の決まりを返す（純粋関数）。

    非公開と確かめられた repo で共同作業者がいないと確かめられたときだけ「非公開扱い」。
    visibility が public/private 以外、共同作業者が None（分からない）は、公開扱いに倒す。
    """
    private_clean = _is_private_clean(visibility, has_collaborators)
    public_like = not private_clean
    tracked = [SUMMARY, MAP, LOG, FETCH_LOG]
    ignored = [SOURCES_PDF, GENERATED_HTML, STATE_RECORD]
    (ignored if public_like else tracked).append(SOURCES_TEXT)
    violations = [p for p in tracked_paths if classify_path(p) in set(ignored)]
    gitignore = [
        "research/*/sources/*.pdf",
        "research/**/*.html",
        f"research/**/{STATE_RECORD_NAME}",
        "research/**/*.lock",
    ]
    if public_like:
        gitignore.append("research/*/sources/*")
    return {
        "visibility": visibility,
        "has_collaborators": has_collaborators,
        "public_like": public_like,
        "tracked": tracked,
        "ignored": ignored,
        "conversation_url_in_summary": private_clean,
        "gitignore_lines": gitignore,
        "violations": violations,
        "note": (
            "公開扱い: sources/ のテキスト・会話の URL は git に入れない" if public_like
            else "非公開扱い: sources/ のテキストと会話の URL（summary.md）を追跡してよい"
        ),
    }


def lookup_repo_state(repo_dir: str, runner=subprocess.run) -> tuple[str, bool | None]:
    """gh で (visibility, has_collaborators) を引く。判定できなければ ("unknown", None)。判定ロジックとは分けてある。"""
    def run(cmd: list[str]):
        try:
            return runner(cmd, cwd=repo_dir, capture_output=True, text=True, timeout=30)
        except (OSError, subprocess.SubprocessError):
            return None

    view = run(["gh", "repo", "view", "--json", "visibility,nameWithOwner"])
    if view is None or view.returncode != 0:
        return "unknown", None
    try:
        info = json.loads(view.stdout)
        raw = str(info["visibility"]).upper()
        slug = str(info["nameWithOwner"])
    except (ValueError, KeyError, TypeError):
        return "unknown", None
    visibility = {"PUBLIC": "public", "PRIVATE": "private"}.get(raw, "unknown")
    collab = run(["gh", "api", f"repos/{slug}/collaborators", "--jq", "length"])
    has_collaborators: bool | None = None
    if collab is not None and collab.returncode == 0:
        try:
            has_collaborators = int(collab.stdout.strip()) > 1  # 1 人は所有者本人
        except ValueError:
            has_collaborators = None
    return visibility, has_collaborators


def git_tracked_research_paths(repo_dir: str) -> list[str]:
    out = subprocess.run(["git", "ls-files", "research/"], cwd=repo_dir, capture_output=True, text=True)
    if out.returncode != 0:
        raise RuntimeError(f"git ls-files research/ が失敗した: {out.stderr.strip()}")
    return [l for l in out.stdout.splitlines() if l.strip()]


def _collab_arg(value: str) -> bool | None:
    return {"yes": True, "no": False, "unknown": None}[value]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="research/ の git 追跡の決まりを決める")
    parser.add_argument("repo_dir", nargs="?", default=".")
    parser.add_argument("--visibility", choices=["public", "private", "unknown"], help="指定すると gh を引かない")
    parser.add_argument("--collaborators", choices=["yes", "no", "unknown"], default="unknown")
    parser.add_argument("--tracked-from-stdin", action="store_true", help="git ls-files の代わりに標準入力の行を追跡済みとして使う")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args(argv)

    if args.visibility:
        visibility, collab = args.visibility, _collab_arg(args.collaborators)
    else:
        visibility, collab = lookup_repo_state(args.repo_dir)
    if args.tracked_from_stdin:
        tracked = [l.strip() for l in sys.stdin.read().splitlines() if l.strip()]
    else:
        try:
            tracked = git_tracked_research_paths(args.repo_dir)
        except RuntimeError as exc:
            print(f"ERROR: {exc}", file=sys.stderr)
            return 2
    decision = decide(visibility, collab, tracked)
    if args.json:
        print(json.dumps(decision, ensure_ascii=False, indent=2))
    else:
        print(f"{decision['note']} (visibility={visibility}, collaborators={collab})")
        print("追跡: " + ", ".join(decision["tracked"]))
        print("除外: " + ", ".join(decision["ignored"]))
        print(".gitignore に足す行:")
        for line in decision["gitignore_lines"]:
            print(f"  {line}")
    if decision["violations"]:
        print("ERROR: 除外すべきファイルが追跡済み（.gitignore だけでは外れない。git rm --cached で外す）:", file=sys.stderr)
        for p in decision["violations"]:
            print(f"  {p}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
