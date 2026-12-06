"""S9 が「自前かどうか」を接頭辞ではなく mirrors.yaml の台帳で決めることを確かめるテスト。

欠陥（ISSUE-20260921-improve-loop-s9-skips-unprefixed-skills）: S9 は
`case "$name" in own-*|origin-*)` でしか検査に入らず、接頭辞を付けずに作った skill が
命名規則を完全に素通りした。黙って間違う型。

規則: 正典 root（mirrors.yaml を持つ root）では、`mirrors:` に載る第三者と `retired:` の退役名
だけを対象外とし、**残り全部を自前として S9 に通す**。台帳の状態を機械で判定できないとき
（両方に載る・台帳が読めない等）は自前として扱う（fail closed）。

**実装前にこのテストを走らせて赤を見ること。** 接頭辞なしの skill が FAIL S9 にならなければ
test_unprefixed_skill_fails が赤になる。
"""
from __future__ import annotations

import subprocess
import textwrap
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

SCRIPTS_DIR = Path(__file__).resolve().parents[1]
SKILL_LINT = SCRIPTS_DIR / "skill_lint.sh"


def _write_skill(root: Path, name: str) -> None:
    p = root / name / "SKILL.md"
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(
        textwrap.dedent(f"""\
            ---
            name: {name}
            description: fixture for the S9 ledger test
            ---
            body
            """)
    )


def _lint(root: Path) -> subprocess.CompletedProcess:
    return subprocess.run(
        ["bash", str(SKILL_LINT), str(root)],
        capture_output=True, text=True, stdin=subprocess.DEVNULL,
        env={"PATH": "/usr/bin:/bin:/usr/local/bin", "HOME": str(root), "SKILL_LINT_SKIP_PYTEST": "1"},
    )


def _s9_failures(result: subprocess.CompletedProcess) -> list[str]:
    return [l for l in (result.stdout + result.stderr).splitlines() if l.startswith("FAIL S9")]


LEDGER = (
    "mirrors:\n"
    "  - dir: cloudflare-one-migrations\n"
    "    upstream: example/skills\n"
    "retired:\n"
    "  - dir: retired-third-party\n"
    "    upstream: example/skills\n"
)


class LedgerDecidesOwnership(unittest.TestCase):
    def _canon(self, root: Path, ledger: str = LEDGER) -> None:
        (root / "mirrors.yaml").write_text(ledger)

    def test_unprefixed_skill_fails_and_only_it(self):
        """受け入れ条件。台帳に無い接頭辞なしの skill だけが FAIL S9 になる。

        陽性対照として、台帳掲載の第三者ミラーと own-* の正しい名前は通り続ける。
        """
        with TemporaryDirectory() as d:
            root = Path(d)
            self._canon(root)
            _write_skill(root, "cloudflare-one-migrations")   # 台帳掲載の第三者
            _write_skill(root, "own-thing-update")             # 正しい自前
            _write_skill(root, "notprefixed-thing")            # 接頭辞なし・台帳なし
            r = _lint(root)
            fails = _s9_failures(r)
            self.assertNotEqual(r.returncode, 0, f"接頭辞なしは落ちるべき\n{r.stdout}{r.stderr}")
            self.assertEqual(len(fails), 1, f"S9 の指摘は 1 件だけのはず: {fails}")
            self.assertIn("notprefixed-thing", fails[0])
            self.assertIn("own-", fails[0], "直し方（own- 接頭辞）が出力から読めること")

    def test_third_party_and_own_alone_pass(self):
        """陰性対照。台帳掲載の第三者と正しい自前だけの正典は rc=0。"""
        with TemporaryDirectory() as d:
            root = Path(d)
            self._canon(root)
            _write_skill(root, "cloudflare-one-migrations")
            _write_skill(root, "own-thing-update")
            r = _lint(root)
            self.assertEqual(r.returncode, 0, f"{r.stdout}{r.stderr}")
            self.assertEqual(_s9_failures(r), [])

    def test_retired_physical_skill_is_not_flagged(self):
        """retired: は現役ではない。物理的に残っていても自前として赤くしない。"""
        with TemporaryDirectory() as d:
            root = Path(d)
            self._canon(root)
            _write_skill(root, "retired-third-party")
            r = _lint(root)
            self.assertEqual(_s9_failures(r), [], f"{r.stdout}{r.stderr}")

    def test_entry_in_both_sections_fails_closed(self):
        """mirrors と retired の両方に載る名前は状態を判定できない。自前として扱い赤にする。"""
        with TemporaryDirectory() as d:
            root = Path(d)
            self._canon(
                root,
                "mirrors:\n  - dir: ambiguous-thing\nretired:\n  - dir: ambiguous-thing\n",
            )
            _write_skill(root, "ambiguous-thing")
            r = _lint(root)
            out = r.stdout + r.stderr
            self.assertNotEqual(r.returncode, 0, out)
            self.assertTrue(any("ambiguous-thing" in l for l in _s9_failures(r)), out)

    def test_unreadable_ledger_fails_closed(self):
        """台帳が読めないとき、第三者の除外を黙って 0 件にしない。"""
        with TemporaryDirectory() as d:
            root = Path(d)
            self._canon(root)
            (root / "mirrors.yaml").chmod(0)
            try:
                _write_skill(root, "cloudflare-one-migrations")
                r = _lint(root)
            finally:
                (root / "mirrors.yaml").chmod(0o644)
            out = r.stdout + r.stderr
            self.assertNotEqual(r.returncode, 0, out)
            self.assertIn("S9", out)

    def test_malformed_ledger_name_is_reported(self):
        """台帳の解析エラー（不正な名前）は S9 として表に出す。握りつぶさない。"""
        with TemporaryDirectory() as d:
            root = Path(d)
            self._canon(root, "mirrors:\n  - dir: bad name with spaces\n")
            _write_skill(root, "own-thing-update")
            r = _lint(root)
            self.assertNotEqual(r.returncode, 0, r.stdout + r.stderr)
            self.assertTrue(any("mirrors.yaml" in l for l in _s9_failures(r)), r.stdout + r.stderr)

    def test_root_without_ledger_keeps_prefix_rule(self):
        """台帳の無い root（リポジトリ固有）は従来どおり。第三者か自前かを機械で決める
        手段が無いので、この変更は台帳を持つ正典 root にだけ効く。"""
        with TemporaryDirectory() as d:
            root = Path(d)
            _write_skill(root, "plain-thing")
            r = _lint(root)
            self.assertEqual(_s9_failures(r), [], f"{r.stdout}{r.stderr}")


if __name__ == "__main__":
    unittest.main()
