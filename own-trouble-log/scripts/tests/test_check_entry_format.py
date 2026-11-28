#!/usr/bin/env python3

import subprocess
import tempfile
import unittest
from pathlib import Path


SCRIPT = Path(__file__).resolve().parents[1] / "check_entry_format.sh"

HEADINGS = (
    "## 意図 — 何をしようとしていたか",
    "## 実際にやったこと — 実行したコマンド・書いたコードを実文で",
    "## 観測された壊れ方 — ログ / エラーを実文で。実害を含む",
    "## 気づいた経緯 — 誰が / 何がどうやって気づいたか",
    "## 既に存在していた正解 — 具体パス。「無かった」「不明」も可",
    "## 本来どうすべきだったか（仮説）",
    "## なぜそうしなかったか（仮説）",
)
ACTION_HEADING = HEADINGS[1]
BREAKAGE_HEADING = HEADINGS[2]

USER_PATH_ERROR = "entry contains a user-named absolute path"
FRONTMATTER_USER_PATH_ERROR = "frontmatter contains a user-named absolute path"


def make_entry(action_lines=("echo fixture",), frontmatter_lines=()):
    lines = [
        "---",
        "date: 2026-11-01",
        "summary: fixture entry",
        "skills: none",
        "canon: none",
        "paths: none",
        *frontmatter_lines,
        "---",
        "",
    ]
    for heading in HEADINGS:
        lines += [heading, ""]
        if heading == ACTION_HEADING:
            lines += ["```bash", *action_lines, "```", ""]
        elif heading == BREAKAGE_HEADING:
            lines += ["```text", "fixture error", "```", ""]
        else:
            lines += ["fixture text", ""]
    return "\n".join(lines)


class CheckEntryFormatTests(unittest.TestCase):
    def setUp(self):
        self.tempdir = tempfile.TemporaryDirectory()
        self.root = Path(self.tempdir.name)

    def tearDown(self):
        self.tempdir.cleanup()

    def check(self, text):
        path = self.root / "2026-11-01-fixture.md"
        path.write_text(text, encoding="utf-8")
        return subprocess.run(
            ["bash", str(SCRIPT), str(path)],
            check=False,
            capture_output=True,
            text=True,
        )

    def assertPasses(self, text):
        result = self.check(text)
        self.assertEqual(result.returncode, 0, result.stdout)
        self.assertIn("OK: entry format checks passed", result.stdout)

    def assertFailsWith(self, text, message):
        result = self.check(text)
        self.assertEqual(result.returncode, 1, result.stdout)
        self.assertIn(message, result.stdout)

    def test_valid_fixture_passes(self):
        self.assertPasses(make_entry())

    def test_placeholder_user_in_command_passes(self):
        self.assertPasses(make_entry(["cd /Users/<user>/code/x && make"]))

    def test_grep_alternation_pattern_passes(self):
        self.assertPasses(make_entry([r'grep -rl "/Users/\|<user>" .']))

    def test_grep_alternation_with_path_tail_passes(self):
        # Same shape as the real entry: "\|/private/tmp" gives the old rule a
        # trailing "/" to match against.
        self.assertPasses(make_entry([r'grep -rl "/Users/\|<user>\|/private/tmp" .']))

    def test_real_user_name_in_command_still_fails(self):
        self.assertFailsWith(make_entry(["cd /Users/exampleuser/x"]), USER_PATH_ERROR)

    def test_real_home_name_in_command_still_fails(self):
        self.assertFailsWith(make_entry(["cd /home/exampleuser/x"]), USER_PATH_ERROR)

    def test_real_name_after_alternation_on_same_line_still_fails(self):
        self.assertFailsWith(
            make_entry([r'grep -rl "/Users/\|/Users/exampleuser/" .']),
            USER_PATH_ERROR,
        )

    def test_real_name_after_placeholder_on_same_line_still_fails(self):
        self.assertFailsWith(
            make_entry(["cp /Users/<user>/a /Users/exampleuser/b"]),
            USER_PATH_ERROR,
        )

    def test_placeholder_home_path_passes(self):
        self.assertPasses(make_entry(["cd /home/<user>/x"]))

    def test_placeholder_in_frontmatter_passes(self):
        self.assertPasses(make_entry(frontmatter_lines=["source: /Users/<user>/notes"]))

    def test_real_name_in_frontmatter_still_fails(self):
        self.assertFailsWith(
            make_entry(frontmatter_lines=["source: /Users/exampleuser/notes"]),
            FRONTMATTER_USER_PATH_ERROR,
        )


if __name__ == "__main__":
    unittest.main()
