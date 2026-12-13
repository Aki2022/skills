#!/usr/bin/env python3
"""vault の調査報告書から、いま居る repo の写し（research/<topic>.md）を作る・直す・調べる。

  sync_copy.py <topic> --repo <path> [--check] [--approved <host>/<owner>/<repo>] [--add-repo]

写しは vault の調査報告書の決まった変換: sources/ へのリンクは [<原文の番号>](<元の URL>) に、Gemini の会話の URL は
（vault の調査報告書を参照）に置き換える。冒頭に、写しであること・vault の中の正のパス・正のハッシュ（source_sha256、ファイル全体）・
写しの本文のハッシュ（copy_body_sha256、冒頭の欄を除いた本文）を書く。repo 側を直接直さない。
状態と終了コード: 0 最新（作った・書き直したときも 0）／1 失敗／3 先に聞く（公開・判定不能・共同作業者あり。--approved が push 先と完全一致なら進む）／
10 古い（--check のみ。通常は書き直す）／11 repo で直接直されている（上書きしない）／12 写しが無い（--check のみ）／13 印の無い同名のファイルがある（上書きしない）／
14 --add-repo でドラフト（作業フォルダの report.draft.md）の repos に足した（再公開が要る）。
--add-repo は、ドラフトが無ければ publish.py の checkout をしてから、ドラフトの本文だけを直す（1 行目のマーカーは保つ）。vault の調査報告書は直さない（vault の報告書が既にその repo を
載せていればドラフトも作らず 0）。標準ライブラリだけ。
"""

from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import unquote

sys.path.insert(0, str(Path(__file__).resolve().parent))
import _frontmatter  # noqa: E402
import locations  # noqa: E402
import publish  # noqa: E402
import repo_policy  # noqa: E402
from _common import DRAFT_NAME, atomic_write_bytes, atomic_write_text, draft_bytes, sha256_bytes, split_draft  # noqa: E402
from topic_lock import LockError, TopicLock  # noqa: E402

OK, ERROR, ASK_FIRST, STALE, EDITED, MISSING, FOREIGN, REPUBLISH = 0, 1, 3, 10, 11, 12, 13, 14
MARKER = "<!-- own-research-route:copy -->"
GEMINI_NOTE = "（vault の調査報告書を参照）"
PUBLISH_MAP = "publish-map.json"
INCOMPLETE_MARKER = ".publish-incomplete"
_ENVELOPE = re.compile(
    re.escape(MARKER) + r"\n> 写し: [^\n]*\n> source: ([^\n]+)\n> source_sha256: ([0-9a-f]{64})\n> copy_body_sha256: ([0-9a-f]{64})\n\n", re.S
)
_GEMINI_URL = r"https://gemini\.google\.com/app/[^\s)>\]|\"']*"
_MD_LINK = re.compile(r"\[[^\]]*\]\(\s*<?(sources/[^)\s>#]+)(?:#[^)\s>]*)?>?\s*\)")
_WIKI_LINK = re.compile(r"\[\[(sources/[^\]|#]+?)(?:#[^\]|]*)?(?:\|[^\]]*)?\]\]")
_LEFTOVER = re.compile(r"\]\(\s*<?sources/|\[\[\s*sources/")


class SyncError(Exception):
    pass


@dataclass
class Result:
    code: int
    message: str
    warnings: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class Envelope:
    source: str
    source_sha256: str
    copy_body_sha256: str
    body: str


def _link_target(url: str) -> str:
    return url.replace(" ", "%20").replace("(", "%28").replace(")", "%29")


def transform(text: str, topic: str, entries: list[dict]) -> str:
    """vault の調査報告書の文面 → 写しの本文。リンクを置き換えられない sources/ の参照があれば SyncError。"""
    by_path: dict[str, dict] = {}
    for e in entries:
        if e.get("source_id") and e.get("vault_path") and e.get("status") != "withheld":
            by_path[e["vault_path"]] = e
    missing: list[str] = []

    def repl(path: str) -> str | None:
        key = unquote(path)
        e = by_path.get(key) or by_path.get(key + ".md")  # Obsidian のリンクは .md を省く
        if e is None:
            missing.append(path)
            return None
        sid, url = e["source_id"], e.get("original_url") or ""
        if e["kind"] == "生成レポート":
            return f"{sid}（生成レポート）"
        if not url or re.search(_GEMINI_URL, url):
            return sid
        return f"[{sid}]({_link_target(url)})"

    def sub_md(m):
        out = repl(m.group(1))
        return m.group(0) if out is None else out

    out = _MD_LINK.sub(sub_md, text)
    out = _WIKI_LINK.sub(sub_md, out)
    if missing:
        raise SyncError("sources/ へのリンクが publish-map.json に無い（または vault に出していない）ため、写しを作れない: " + ", ".join(sorted(set(missing))))
    out = re.sub(rf"\[[^\]]*\]\(\s*<?{_GEMINI_URL}>?\s*\)", GEMINI_NOTE, out)
    out = re.sub(_GEMINI_URL, GEMINI_NOTE, out)
    if _LEFTOVER.search(out) or "gemini.google.com/app" in out:
        raise SyncError("写しに vault の中のリンクか Gemini の会話の URL が残った。変換を見直す")
    return out


def build_copy(body: str, source: str, source_sha: str) -> str:
    head = (
        f"{MARKER}\n> 写し: vault の調査報告書から skill が作った複製。正ではない。直接直さない（直すと同期が止まる）\n"
        f"> source: {source}\n> source_sha256: {source_sha}\n> copy_body_sha256: {sha256_bytes(body.encode('utf-8'))}\n\n"
    )
    return head + body


def parse_copy(text: str) -> Envelope | None:
    """印（冒頭の行）が無ければ None。印があるのに欄が読めなければ ValueError（直接直されている）。"""
    if not text.startswith(MARKER):
        return None
    m = _ENVELOPE.match(text)
    if m is None:
        raise ValueError("写しの冒頭の欄が壊れている")
    return Envelope(m.group(1), m.group(2), m.group(3), text[m.end():])


def _git_toplevel(repo: Path) -> Path:
    try:
        out = subprocess.run(["git", "-C", str(repo), "rev-parse", "--show-toplevel"], capture_output=True, text=True, timeout=30)
    except (OSError, subprocess.SubprocessError) as exc:
        raise SyncError(f"git を実行できない: {exc}") from exc
    if out.returncode != 0 or not out.stdout.strip():
        raise SyncError(f"git の repo でない: {repo}")
    return Path(out.stdout.strip())


def _state(copy_path: Path, vault_sha: str) -> tuple[int, Envelope | None]:
    if not copy_path.exists() and not copy_path.is_symlink():
        return MISSING, None
    if copy_path.is_symlink() or not copy_path.is_file():
        return FOREIGN, None
    try:
        text = copy_path.read_text(encoding="utf-8")
        env = parse_copy(text)
    except UnicodeDecodeError:
        return FOREIGN, None
    except ValueError:
        return EDITED, None
    if env is None:
        return FOREIGN, None
    if sha256_bytes(env.body.encode("utf-8")) != env.copy_body_sha256:
        return EDITED, env
    return (OK if env.source_sha256 == vault_sha else STALE), env


def _repo_name(top: Path) -> str:
    """repo の名前。linked worktree の中では最上位のフォルダ名が worktree の名前になるので、共通の .git の親で決める。"""
    try:
        out = subprocess.run(["git", "-C", str(top), "rev-parse", "--path-format=absolute", "--git-common-dir"], capture_output=True, text=True, timeout=30)
    except (OSError, subprocess.SubprocessError):
        return top.name
    common = Path(out.stdout.strip()) if out.returncode == 0 and out.stdout.strip() else None
    if common is not None and common.name == ".git":
        return common.parent.name
    return top.name


def run(topic: str, loc, repo: Path, *, check: bool = False, approved: str | None = None, add_repo: bool = False,
        lookup=repo_policy.lookup_repo_state, destination=repo_policy.push_destination) -> Result:
    work, vault = locations.topic_paths(loc, topic)
    try:
        top = _git_toplevel(Path(repo))
    except SyncError as exc:
        return Result(ERROR, str(exc))
    root = Path(loc.root).resolve()
    if root in top.resolve().parents or top.resolve() == root:
        return Result(ERROR, f"repo がデータの根の中にある。写しをデータの根へ置かない: {top}")
    copy_path = top / "research" / f"{topic}.md"
    vault_report = vault / f"{topic}.md"
    if not work.is_dir():
        return Result(ERROR, f"作業フォルダが無い: {work}")
    if add_repo:
        return _add_repo(topic, work, vault, _repo_name(top))
    if not vault_report.is_file():
        return Result(ERROR, f"vault に調査報告書が無い（先に publish.py を実行する）: {topic}/{topic}.md")
    vault_bytes = vault_report.read_bytes()
    vault_sha = sha256_bytes(vault_bytes)
    if check:
        code, _ = _state(copy_path, vault_sha)
        names = {OK: "最新", STALE: "古い（vault の調査報告書が変わった）", EDITED: "repo で直接直されている", MISSING: "写しが無い", FOREIGN: "印の無い同名のファイルがある"}
        return Result(code, f"写しの状態: {names[code]}（{copy_path}）")
    with TopicLock(work):
        if (work / INCOMPLETE_MARKER).exists():
            return Result(ERROR, f"vault への公開が未完了（{INCOMPLETE_MARKER}）。公開し終えてから写しを同期する")
        mp = work / PUBLISH_MAP
        try:
            entries = json.loads(mp.read_text(encoding="utf-8"))["entries"]
        except (OSError, ValueError, KeyError) as exc:
            return Result(ERROR, f"{PUBLISH_MAP} を読めない。先に publish.py を実行する: {exc}")
        code, env = _state(copy_path, vault_sha)
        if code == OK:
            return Result(OK, f"写しは最新（変更なし）: {copy_path}")
        if code == EDITED:
            return Result(EDITED, f"写しが repo で直接直されている。上書きせず止まる。直したいときは vault の調査報告書を直して publish.py → 同期する: {copy_path}")
        if code == FOREIGN:
            return Result(FOREIGN, f"同名で、写しの印が無いファイルがある。上書きせず止まる（人が確かめる）: {copy_path}")
        try:
            body = transform(vault_bytes.decode("utf-8"), topic, entries)
        except (SyncError, UnicodeDecodeError) as exc:
            return Result(ERROR, str(exc))
        dest = destination(str(top))
        slug = "/".join(dest.split("/")[1:]) if dest else None
        visibility, collab = lookup(str(top), slug=slug) if slug else ("unknown", None)
        decision = repo_policy.decide_sync(visibility, collab, dest, approved=approved)
        if not decision.allowed:
            return Result(ASK_FIRST, f"先に聞く: {decision.message}")
        atomic_write_text(copy_path, build_copy(body, f"vault/research/{topic}/{topic}.md", vault_sha))
        warnings = []
        repos = _repos_of(vault_bytes.decode("utf-8", errors="replace"))
        if isinstance(repos, list) and _repo_name(top) not in repos:
            warnings.append(f"vault の調査報告書の repos に {_repo_name(top)} が無い。足すなら --add-repo → publish.py {topic}（同期は vault の報告書を書き換えない）")
        verb = "作った" if code == MISSING else "古かったので書き直した"
        return Result(OK, f"写しを{verb}: {copy_path}", warnings)


def _repos_of(text: str):
    lead = _frontmatter.leading_block(text)
    return _frontmatter.parse(lead[0]).get("repos") if lead else None


def _add_repo(topic: str, work: Path, vault: Path, repo_name: str) -> Result:
    draft = work / DRAFT_NAME
    with TopicLock(work):
        if not draft.is_file():
            vault_report = vault / f"{topic}.md"
            if not vault_report.is_file():
                return Result(ERROR, f"vault に調査報告書もドラフトも無い。{DRAFT_NAME} を references/report-template.md の形で書いてから実行する")
            vault_repos = _repos_of(vault_report.read_text(encoding="utf-8", errors="replace"))
            if isinstance(vault_repos, list) and repo_name in vault_repos:
                return Result(OK, f"vault の調査報告書の repos に {repo_name} は既にある（ドラフトは作らない・変更なし）")
            try:
                publish.checkout_locked(topic, work, vault)
            except publish.PublishError as exc:
                return Result(ERROR, f"ドラフトを checkout できない: {exc}")
        try:
            base, body = split_draft(draft.read_bytes())  # マーカー行は本文に含めない（1 行目に残す）
            new, changed = _frontmatter.add_to_list(body.decode("utf-8"), "repos", repo_name)
        except (OSError, ValueError) as exc:  # DraftMarkerError・UnicodeDecodeError は ValueError
            return Result(ERROR, f"ドラフトの repos を直せない: {exc}")
        if not changed:
            return Result(OK, f"ドラフトの repos に {repo_name} は既にある（変更なし）")
        atomic_write_bytes(draft, draft_bytes(base, new.encode("utf-8")))
    return Result(REPUBLISH, f"ドラフト（{DRAFT_NAME}）の repos に {repo_name} を足した。vault の調査報告書は変えていない。publish.py {topic} で再公開してから同期する")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="vault の調査報告書から repo の写しを作る・直す・調べる")
    parser.add_argument("topic")
    parser.add_argument("--repo", required=True, help="写しを置く repo のフォルダ")
    parser.add_argument("--check", action="store_true", help="状態だけを調べる（書かない。gh も引かない）")
    parser.add_argument("--approved", metavar="HOST/OWNER/REPO", help="依頼者が承認した push 先。解決した push 先と完全に一致したときだけ効く")
    parser.add_argument("--add-repo", action="store_true", help=f"ドラフト（{DRAFT_NAME}。無ければ checkout する）の repos に、この repo の名前を足す（同期はしない）")
    args = parser.parse_args(argv)
    try:
        loc, _, _ = locations.resolve(args.topic)
        res = run(args.topic, loc, Path(args.repo), check=args.check, approved=args.approved, add_repo=args.add_repo)
    except (locations.LocationError, LockError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return ERROR
    stream = sys.stderr if res.code == ERROR else sys.stdout
    print(("ERROR: " if res.code == ERROR else "") + res.message, file=stream)
    for w in res.warnings:
        print(f"WARN {w}")
    return res.code


if __name__ == "__main__":
    sys.exit(main())
