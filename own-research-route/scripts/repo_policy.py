"""写しの置き先 repo の公開・非公開と共同作業者の判定（fail closed）。標準ライブラリだけ。

- lookup_repo_state(): gh で (visibility, has_collaborators) を引く。判定できなければ ("unknown", None)。判定ロジックとは分けてある。
- push_destination(): git の push 先（origin）を host/owner/repo に直す。読めなければ None。
- decide_sync(): 非公開と確かめられ、共同作業者がいないと確かめられ、push 先も分かるときだけ聞かずに進める。それ以外は先に聞く。
  承認（--approved <host>/<owner>/<repo>）は、解決した push 先と完全に一致したときだけ効く。
"""

from __future__ import annotations

import json
import re
import subprocess
from dataclasses import dataclass


def lookup_repo_state(repo_dir: str, runner=subprocess.run, slug: str | None = None) -> tuple[str, bool | None]:
    """gh で (visibility, has_collaborators) を引く。判定できなければ ("unknown", None)。

    slug（owner/repo）を渡すと、その repo を引く（push 先の repo を判定するため）。gh の答えがその repo のものでなければ unknown。
    """
    def run(cmd: list[str]):
        try:
            return runner(cmd, cwd=repo_dir, capture_output=True, text=True, timeout=30)
        except (OSError, subprocess.SubprocessError):
            return None

    view_cmd = ["gh", "repo", "view"] + ([slug] if slug else []) + ["--json", "visibility,nameWithOwner"]
    view = run(view_cmd)
    if view is None or view.returncode != 0:
        return "unknown", None
    try:
        info = json.loads(view.stdout)
        raw = str(info["visibility"]).upper()
        name = str(info["nameWithOwner"])
    except (ValueError, KeyError, TypeError):
        return "unknown", None
    if slug and name.lower() != slug.lower():
        return "unknown", None
    visibility = {"PUBLIC": "public", "PRIVATE": "private"}.get(raw, "unknown")
    collab = run(["gh", "api", f"repos/{name}/collaborators", "--jq", "length"])
    has_collaborators: bool | None = None
    if collab is not None and collab.returncode == 0:
        try:
            has_collaborators = int(collab.stdout.strip()) > 1  # 1 人は所有者本人
        except ValueError:
            has_collaborators = None
    return visibility, has_collaborators


_SCP = re.compile(r"^(?:[^@/]+@)?([^:/]+):(?!//)([^/]+)/([^/]+?)(?:\.git)?/?$")
_URL = re.compile(r"^(?:https?|ssh|git)://(?:[^@/]+@)?([^:/]+)(?::\d+)?/([^/]+)/([^/]+?)(?:\.git)?/?$")


def parse_remote(url: str) -> str | None:
    """git の remote URL を host/owner/repo にする。読めなければ None。"""
    url = (url or "").strip()
    for pattern in (_URL, _SCP):
        m = pattern.match(url)
        if m:
            return "/".join(m.groups())
    return None


def push_destination(repo_dir: str, runner=subprocess.run) -> str | None:
    try:
        out = runner(["git", "-C", repo_dir, "remote", "get-url", "--push", "origin"], capture_output=True, text=True, timeout=30)
    except (OSError, subprocess.SubprocessError):
        return None
    if out.returncode != 0:
        return None
    return parse_remote(out.stdout)


@dataclass(frozen=True)
class SyncDecision:
    allowed: bool
    ask: bool
    message: str


def decide_sync(visibility: str, has_collaborators: bool | None, destination: str | None, *, approved: str | None) -> SyncDecision:
    """純粋な判定。非公開・共同作業者なしと確かめられ、push 先が分かるときだけ allowed。承認は push 先と完全一致のときだけ効く。"""
    if destination is None:
        return SyncDecision(False, True, "push 先（origin）を読めない。写しは原文の引用を含むので、置き先を依頼者に聞く")
    if visibility == "private" and has_collaborators is False:
        return SyncDecision(True, False, f"{destination}: 非公開で共同作業者なし")
    if approved is not None and approved == destination:
        return SyncDecision(True, False, f"{destination}: 依頼者の承認（{approved}）と push 先が一致")
    state = f"visibility={visibility}, collaborators={has_collaborators}"
    return SyncDecision(
        False, True,
        f"{destination} へ写しを置く前に依頼者に聞く（{state}）。承認が取れたら --approved {destination} を付けて再実行する",
    )
