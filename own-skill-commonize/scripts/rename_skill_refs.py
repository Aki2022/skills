#!/usr/bin/env python3
"""Rewrite references to a renamed skill, refusing to touch files with uncommitted work.

usage: rename_skill_refs.py OLD NEW PATH [PATH ...] [--apply]

PATH is a file or a directory inside a git repository. Every non-ignored text
file under it (tracked or untracked) that mentions OLD as a whole name becomes
a target. A whole name means OLD is not glued to [A-Za-z0-9_-] on either side,
so `OLD-extra`, `xOLD` and `OLD_VAR` are left alone.

Before anything is written, `git status --porcelain` (untracked included) is
read in the repository of every target file. If any target file is dirty
(modified, staged, untracked, renamed, ...), nothing is written, those files
are listed, and the exit code is 1. This holds for the dry run too.

Without --apply the script only prints what would change.

Exit codes: 0 clean (dry run or applied), 1 dirty targets, 2 usage or git error.

Out of scope on purpose: directory moves and symlink rewiring stay manual, and
runtime paths that happen to share the skill's spelling are not told apart from
references. Read the dry-run output before --apply.
"""
from __future__ import annotations

import argparse
import os
import re
import subprocess
import sys
from pathlib import Path

NAME_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9_-]*$")
EXIT_OK, EXIT_DIRTY, EXIT_ERROR = 0, 1, 2


class GitError(Exception):
    pass


def _git(cwd: Path, *args: str) -> bytes:
    env = {k: v for k, v in os.environ.items() if not k.startswith("GIT_")}
    proc = subprocess.run(
        ["git", "-C", str(cwd), *args], capture_output=True, env=env, check=False
    )
    if proc.returncode != 0:
        raise GitError(proc.stderr.decode("utf-8", "replace").strip() or "git failed")
    return proc.stdout


def repo_root(path: Path) -> Path:
    cwd = path if path.is_dir() else path.parent
    return Path(_git(cwd, "rev-parse", "--show-toplevel").decode().strip()).resolve()


def candidate_files(path: Path) -> tuple[Path, list[Path]]:
    """Return (repo root, non-ignored tracked + untracked files under path)."""
    path = path.resolve()
    root = repo_root(path)
    cwd = path if path.is_dir() else path.parent
    spec = "." if path.is_dir() else path.name
    out = _git(
        cwd, "ls-files", "-z", "--cached", "--others", "--exclude-standard", "--", spec
    )
    files = []
    for raw in out.split(b"\0"):
        if not raw:
            continue
        candidate = cwd / os.fsdecode(raw)
        if candidate.is_symlink() or not candidate.is_file():
            continue
        files.append(candidate)
    return root, sorted(set(files))


def dirty_paths(root: Path) -> set[Path]:
    """Absolute paths that `git status --porcelain` reports in this repo."""
    out = _git(root, "status", "--porcelain", "-z", "--untracked-files=all")
    entries = out.split(b"\0")
    dirty: set[Path] = set()
    i = 0
    while i < len(entries):
        entry = entries[i]
        i += 1
        if len(entry) < 4:
            continue
        status, rel = entry[:2].decode(), os.fsdecode(entry[3:])
        dirty.add(root / rel)
        if "R" in status or "C" in status:  # next entry is the original path
            if i < len(entries) and entries[i]:
                dirty.add(root / os.fsdecode(entries[i]))
            i += 1
    return dirty


def name_pattern(old: str) -> re.Pattern[bytes]:
    return re.compile(rb"(?<![A-Za-z0-9_-])" + re.escape(old.encode()) + rb"(?![A-Za-z0-9_-])")


def plan_file(path: Path, pattern: re.Pattern[bytes], new: str) -> tuple[bytes, int] | None:
    data = path.read_bytes()
    try:
        data.decode("utf-8")
    except UnicodeDecodeError:
        return None  # binary or non-UTF-8: never rewritten
    new_data, count = pattern.subn(new.encode(), data)
    return (new_data, count) if count else None


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("old")
    ap.add_argument("new")
    ap.add_argument("paths", nargs="+", type=Path)
    ap.add_argument("--apply", action="store_true", help="write the changes (default: dry run)")
    args = ap.parse_args(argv)

    for name in (args.old, args.new):
        if not NAME_RE.match(name):
            print(f"error: bad skill name: {name!r}", file=sys.stderr)
            return EXIT_ERROR
    if args.old == args.new:
        print("error: old and new names are identical", file=sys.stderr)
        return EXIT_ERROR

    pattern = name_pattern(args.old)
    plans: dict[Path, tuple[bytes, int]] = {}
    roots: dict[Path, Path] = {}  # file -> repo root
    try:
        for p in args.paths:
            if not p.exists():
                print(f"error: no such path: {p}", file=sys.stderr)
                return EXIT_ERROR
            root, files = candidate_files(p)
            for f in files:
                if f in plans:
                    continue
                planned = plan_file(f, pattern, args.new)
                if planned:
                    plans[f] = planned
                    roots[f] = root
        dirty_targets: list[Path] = []
        for root in sorted(set(roots.values())):
            dirty = dirty_paths(root)
            dirty_targets += [f for f, r in roots.items() if r == root and f in dirty]
    except GitError as exc:
        print(f"error: git: {exc}", file=sys.stderr)
        return EXIT_ERROR

    if dirty_targets:
        print(
            f"STOP: {len(dirty_targets)} target file(s) have uncommitted changes. "
            "Nothing was written.",
            file=sys.stdout,
        )
        for f in sorted(dirty_targets):
            print(f"  dirty: {f}")
        print("Commit or stash that work (or leave those files out), then run again.")
        return EXIT_DIRTY

    total = sum(c for _, c in plans.values())
    for f in sorted(plans):
        print(f"{f}: {plans[f][1]} replacement(s)")
    print(
        f"{len(plans)} file(s), {total} replacement(s) "
        f"{'applied' if args.apply else 'would change (dry run; pass --apply to write)'}"
    )
    if args.apply:
        for f, (data, _) in plans.items():
            f.write_bytes(data)
    return EXIT_OK


if __name__ == "__main__":
    sys.exit(main())
