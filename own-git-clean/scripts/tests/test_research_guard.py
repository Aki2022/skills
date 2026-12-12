import subprocess
import tempfile
import unittest
from pathlib import Path


GUARD = Path(__file__).resolve().parents[1] / "research_guard.py"


def run(command, *, cwd=None):
    return subprocess.run(
        command,
        cwd=cwd,
        capture_output=True,
        text=True,
        check=False,
        timeout=30,
    )


class ResearchGuardTest(unittest.TestCase):
    def setUp(self):
        # No commit and no git identity are needed: the guard only asks whether the
        # path is a worktree root and which ignored files sit under research/.
        self.tmp = tempfile.TemporaryDirectory()
        self.repo = Path(self.tmp.name) / "repo"
        self.repo.mkdir()
        run(["git", "init", "-b", "main"], cwd=self.repo)
        self.wt = Path(self.tmp.name) / "wt"
        result = run(
            ["git", "worktree", "add", "--orphan", "-b", "topic", str(self.wt)],
            cwd=self.repo,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        (self.wt / ".gitignore").write_text("research/**/*.pdf\n", encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def guard(self, path):
        return run(["python3", str(GUARD), str(path)])

    def test_ignored_research_file_blocks(self):
        sources = self.wt / "research" / "x" / "sources"
        sources.mkdir(parents=True)
        (sources / "a.pdf").write_text("pdf\n", encoding="utf-8")
        result = self.guard(self.wt)
        self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
        self.assertIn("research/x/sources/a.pdf", result.stdout)

    def test_removing_the_ignored_file_clears_the_guard(self):
        sources = self.wt / "research" / "x" / "sources"
        sources.mkdir(parents=True)
        pdf = sources / "a.pdf"
        pdf.write_text("pdf\n", encoding="utf-8")
        self.assertEqual(self.guard(self.wt).returncode, 1)
        pdf.unlink()
        result = self.guard(self.wt)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertIn("0 files", result.stdout)

    def test_tracked_research_file_is_not_reported(self):
        research = self.wt / "research" / "x"
        research.mkdir(parents=True)
        (research / "summary.md").write_text("kept\n", encoding="utf-8")
        run(["git", "add", "research/x/summary.md"], cwd=self.wt)
        result = self.guard(self.wt)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertIn("0 files", result.stdout)

    def test_ignored_file_outside_research_is_not_reported(self):
        (self.wt / "other.pdf").write_text("x\n", encoding="utf-8")
        (self.wt / ".gitignore").write_text("*.pdf\n", encoding="utf-8")
        (self.wt / "research").mkdir()
        result = self.guard(self.wt)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)

    def test_no_research_directory_is_not_reported_clean(self):
        result = self.guard(self.wt)
        self.assertEqual(result.returncode, 3, result.stdout + result.stderr)
        self.assertNotIn("0 files", result.stdout)

    def test_not_a_worktree_is_not_reported_clean(self):
        plain = Path(self.tmp.name) / "plain"
        (plain / "research").mkdir(parents=True)
        result = self.guard(plain)
        self.assertEqual(result.returncode, 2, result.stdout + result.stderr)
        self.assertNotIn("0 files", result.stdout)

    def test_missing_path_is_not_reported_clean(self):
        result = self.guard(Path(self.tmp.name) / "nope")
        self.assertEqual(result.returncode, 2, result.stdout + result.stderr)

    def test_subdirectory_of_a_worktree_is_rejected(self):
        sub = self.wt / "research"
        sub.mkdir()
        result = self.guard(sub)
        self.assertEqual(result.returncode, 2, result.stdout + result.stderr)


if __name__ == "__main__":
    unittest.main()
