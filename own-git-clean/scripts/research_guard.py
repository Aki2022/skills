#!/usr/bin/env python3
"""List git-ignored files under a worktree's research/ before the worktree is removed.

`git worktree remove` (without --force) refuses when tracked changes or untracked
files exist, but it deletes git-ignored files silently. research/ keeps ignored
files (PDFs, generated HTML, state records) that exist nowhere else, so own-git-clean
runs this guard first and stops when it reports anything.

Read-only. Usage: research_guard.py <worktree-root>

Exit codes:
  0  checked; no ignored files under research/ (prints "0 files")
  1  ignored files exist under research/ (they are listed; removal would lose them)
  2  the path is not the root of a git worktree, or git could not be run
  3  the worktree has no research/ directory (nothing was checked)
"""
import subprocess
import sys
from pathlib import Path

EXIT_OK = 0
EXIT_FILES = 1
EXIT_CANNOT_CHECK = 2
EXIT_NO_RESEARCH = 3


def git(path, *args):
    return subprocess.run(
        ["git", "-C", str(path), *args],
        capture_output=True,
        text=True,
        check=False,
        timeout=60,
    )


def main(argv):
    if len(argv) != 2:
        print("usage: research_guard.py <worktree-root>", file=sys.stderr)
        return EXIT_CANNOT_CHECK
    path = Path(argv[1])
    if not path.is_dir():
        print(f"cannot check: not a directory: {path}", file=sys.stderr)
        return EXIT_CANNOT_CHECK
    try:
        top = git(path, "rev-parse", "--show-toplevel")
    except (OSError, subprocess.SubprocessError) as exc:
        print(f"cannot check: git failed: {exc}", file=sys.stderr)
        return EXIT_CANNOT_CHECK
    if top.returncode != 0 or Path(top.stdout.strip()).resolve() != path.resolve():
        print(f"cannot check: not a git worktree root: {path}", file=sys.stderr)
        return EXIT_CANNOT_CHECK
    if not (path / "research").is_dir():
        print(f"not checked: no research/ directory in {path}", file=sys.stderr)
        return EXIT_NO_RESEARCH
    listed = git(path, "ls-files", "-z", "--others", "--ignored", "--exclude-standard", "--", "research")
    if listed.returncode != 0:
        print(f"cannot check: git ls-files failed: {listed.stderr.strip()}", file=sys.stderr)
        return EXIT_CANNOT_CHECK
    files = sorted(name for name in listed.stdout.split("\0") if name)
    if not files:
        print("research/ ignored files: 0 files")
        return EXIT_OK
    print(f"research/ ignored files: {len(files)} files would be lost by worktree removal")
    for name in files:
        print(name)
    return EXIT_FILES


if __name__ == "__main__":
    sys.exit(main(sys.argv))
