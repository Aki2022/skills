"""Tests for rename_skill_refs.py: reference rewrite that refuses dirty targets."""

from __future__ import annotations

import os
import subprocess
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

SCRIPT = Path(__file__).resolve().parents[1] / "rename_skill_refs.py"
OLD = "own-old-name"
NEW = "own-new-name"


def _git(repo: Path, *args: str) -> None:
    subprocess.run(
        ["git", "-C", str(repo), "-c", "user.name=t", "-c", "user.email=fixture", *args],
        check=True,
        capture_output=True,
        env={k: v for k, v in os.environ.items() if not k.startswith("GIT_")},
    )


def _make_repo(root: Path, name: str, files: dict[str, str]) -> Path:
    repo = root / name
    repo.mkdir()
    _git(repo, "init", "-q")
    for rel, text in files.items():
        path = repo / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(text, encoding="utf-8")
    _git(repo, "add", "-A")
    _git(repo, "commit", "-q", "-m", "init")
    return repo


def _run(*args: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, "-I", str(SCRIPT), *args],
        capture_output=True,
        text=True,
        env={k: v for k, v in os.environ.items() if not k.startswith("GIT_")},
    )


class RenameSkillRefsTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.repo = _make_repo(
            self.root,
            "repo",
            {
                "a.md": f"see {OLD} and {OLD}.\n",
                "sub/b.md": f"call `{OLD}`\n",
                "other.md": "nothing here\n",
            },
        )

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_a_clean_dry_run_lists_and_writes_nothing(self) -> None:
        result = _run(OLD, NEW, str(self.repo))
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("a.md", result.stdout)
        self.assertIn("sub/b.md", result.stdout)
        self.assertNotIn("other.md", result.stdout)
        self.assertIn(OLD, (self.repo / "a.md").read_text(encoding="utf-8"))
        self.assertNotIn(NEW, (self.repo / "a.md").read_text(encoding="utf-8"))

    def test_a_clean_apply_rewrites(self) -> None:
        result = _run(OLD, NEW, str(self.repo), "--apply")
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual((self.repo / "a.md").read_text(encoding="utf-8"), f"see {NEW} and {NEW}.\n")
        self.assertEqual((self.repo / "sub/b.md").read_text(encoding="utf-8"), f"call `{NEW}`\n")
        self.assertEqual((self.repo / "other.md").read_text(encoding="utf-8"), "nothing here\n")

    def test_b_dirty_target_blocks_everything_and_is_listed(self) -> None:
        (self.repo / "a.md").write_text(f"see {OLD}\nuncommitted work\n", encoding="utf-8")
        result = _run(OLD, NEW, str(self.repo), "--apply")
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("a.md", result.stdout + result.stderr)
        # the clean target must not be written either
        self.assertEqual((self.repo / "sub/b.md").read_text(encoding="utf-8"), f"call `{OLD}`\n")
        self.assertEqual(
            (self.repo / "a.md").read_text(encoding="utf-8"), f"see {OLD}\nuncommitted work\n"
        )

    def test_b_staged_only_change_is_dirty(self) -> None:
        (self.repo / "a.md").write_text(f"see {OLD}\nstaged\n", encoding="utf-8")
        _git(self.repo, "add", "a.md")
        result = _run(OLD, NEW, str(self.repo), "--apply")
        self.assertNotEqual(result.returncode, 0)
        self.assertEqual((self.repo / "sub/b.md").read_text(encoding="utf-8"), f"call `{OLD}`\n")

    def test_b_dirty_dry_run_also_reports_and_fails(self) -> None:
        (self.repo / "a.md").write_text(f"see {OLD}\nuncommitted\n", encoding="utf-8")
        result = _run(OLD, NEW, str(self.repo))
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("a.md", result.stdout + result.stderr)

    def test_dirty_file_without_the_old_name_is_not_a_target(self) -> None:
        (self.repo / "other.md").write_text("uncommitted, no old name\n", encoding="utf-8")
        result = _run(OLD, NEW, str(self.repo), "--apply")
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual((self.repo / "a.md").read_text(encoding="utf-8"), f"see {NEW} and {NEW}.\n")

    def test_c_untracked_target_is_dirty(self) -> None:
        (self.repo / "new_note.md").write_text(f"draft about {OLD}\n", encoding="utf-8")
        result = _run(OLD, NEW, str(self.repo), "--apply")
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("new_note.md", result.stdout + result.stderr)
        self.assertEqual((self.repo / "a.md").read_text(encoding="utf-8"), f"see {OLD} and {OLD}.\n")
        self.assertEqual(
            (self.repo / "new_note.md").read_text(encoding="utf-8"), f"draft about {OLD}\n"
        )

    def test_dirty_in_second_repo_blocks_first_repo(self) -> None:
        repo2 = _make_repo(self.root, "repo2", {"c.md": f"{OLD}\n"})
        (repo2 / "c.md").write_text(f"{OLD}\nwip\n", encoding="utf-8")
        result = _run(OLD, NEW, str(self.repo), str(repo2), "--apply")
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("c.md", result.stdout + result.stderr)
        self.assertEqual((self.repo / "a.md").read_text(encoding="utf-8"), f"see {OLD} and {OLD}.\n")

    def test_word_boundary_keeps_longer_names_and_paths(self) -> None:
        repo = _make_repo(
            self.root,
            "repo3",
            {"d.md": f"{OLD}-extra x{OLD} {OLD}_VAR ok {OLD}\n"},
        )
        result = _run(OLD, NEW, str(repo), "--apply")
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(
            (repo / "d.md").read_text(encoding="utf-8"),
            f"{OLD}-extra x{OLD} {OLD}_VAR ok {NEW}\n",
        )

    def test_single_file_target(self) -> None:
        result = _run(OLD, NEW, str(self.repo / "a.md"), "--apply")
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn(NEW, (self.repo / "a.md").read_text(encoding="utf-8"))
        self.assertIn(OLD, (self.repo / "sub/b.md").read_text(encoding="utf-8"))

    def test_path_outside_git_is_refused(self) -> None:
        plain = self.root / "plain"
        plain.mkdir()
        (plain / "x.md").write_text(f"{OLD}\n", encoding="utf-8")
        result = _run(OLD, NEW, str(plain), "--apply")
        self.assertNotEqual(result.returncode, 0)
        self.assertIn(OLD, (plain / "x.md").read_text(encoding="utf-8"))

    def test_symlink_and_binary_are_skipped(self) -> None:
        outside = self.root / "outside.md"
        outside.write_text(f"{OLD}\n", encoding="utf-8")
        os.symlink(outside, self.repo / "link.md")
        (self.repo / "bin.dat").write_bytes(b"\xff\xfe" + OLD.encode())
        _git(self.repo, "add", "-A")
        _git(self.repo, "commit", "-q", "-m", "more")
        result = _run(OLD, NEW, str(self.repo), "--apply")
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(outside.read_text(encoding="utf-8"), f"{OLD}\n")
        self.assertEqual((self.repo / "bin.dat").read_bytes(), b"\xff\xfe" + OLD.encode())

    def test_crlf_is_preserved(self) -> None:
        (self.repo / "w.md").write_bytes(f"{OLD}\r\nline\r\n".encode())
        _git(self.repo, "add", "-A")
        _git(self.repo, "commit", "-q", "-m", "crlf")
        result = _run(OLD, NEW, str(self.repo), "--apply")
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual((self.repo / "w.md").read_bytes(), f"{NEW}\r\nline\r\n".encode())

    def test_bad_names_are_refused(self) -> None:
        self.assertNotEqual(_run(OLD, OLD, str(self.repo)).returncode, 0)
        self.assertNotEqual(_run("bad name", NEW, str(self.repo)).returncode, 0)


if __name__ == "__main__":
    unittest.main()
