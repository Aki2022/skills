"""Every active work unit has a real due date and a route; nothing is exempt by age forever.

Three holes this file closes (found 2026-12-15 on a live repository whose validator was green):
  1. `due: none` was accepted, so an issue could carry no deadline and still validate;
  2. an issue owned by a workstream was never asked for a due date at all;
  3. nothing looked at a date that had already passed, so eleven workstreams ran overdue unseen.

Fixtures use created_at 2000-01-01 (before every rollout date) and 2099-01-01 (after), so
the gates are exercised without depending on the rollout constants.
"""
import datetime as dt
import sys
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent))

import ownership  # noqa: E402
import test_ownership as T  # noqa: E402

TODAY = dt.date(2026, 12, 15)
FUTURE = "2099-12-31"


def validate(root, today=TODAY):
    return T.VALIDATOR.validate_repo(root, today=today)


def about(messages, rel, *words):
    prefix = f"{rel}: "
    return [m for m in messages if m.startswith(prefix) and any(w in m[len(prefix):] for w in words)]


def make_strict(root: Path) -> None:
    """A repository that opts out of the legacy exemption (index front matter)."""
    index = root / "docs/00_index.md"
    index.write_text(index.read_text().replace("current_focus: []", "current_focus: []\nlegacy_exemption: none", 1))


def route_standalone(root: Path, *issue_ids: str) -> None:
    T.write_index(root, "\n".join(f"- [{i}](issues/{i}.md) — t" for i in issue_ids))


class DueValueTest(unittest.TestCase):
    def test_none_is_not_a_due_date(self):
        self.assertFalse(ownership.valid_due("none"))

    def test_only_real_calendar_dates_are_due_dates(self):
        for value in ("", "soon", "2026-13-01", "2026-02-30", "26-12-31", "2026/12/31"):
            self.assertFalse(ownership.valid_due(value), value)
        self.assertTrue(ownership.valid_due("2026-12-31"))


class NewFilesNeedARealDueTest(unittest.TestCase):
    def test_new_standalone_issue_with_due_none_is_an_error(self):
        root = T.make_repo()
        T.write_issue(root, "ISSUE-20990101-s", T.POST, fm="workstream: none\npriority: low\ndue: none\n")
        route_standalone(root, "ISSUE-20990101-s")
        errors, _ = validate(root)
        self.assertTrue(about(errors, "docs/issues/ISSUE-20990101-s.md", "due"), errors)

    def test_new_workstream_with_due_none_is_an_error(self):
        root = T.make_repo()
        T.write_ws(root, "WS-20990101-w", T.POST, fm="priority: low\ndue: none\n")
        errors, _ = validate(root)
        self.assertTrue(about(errors, "docs/workstreams/WS-20990101-w.md", "due"), errors)

    def test_new_owned_issue_without_due_is_an_error(self):
        # the hole: an owned issue used to `continue` before any due check
        root = T.make_repo()
        T.write_ws(root, "WS-20990101-w", T.POST, fm=f"priority: low\ndue: {FUTURE}\n",
                   body=T.split_block("ISSUE-20990101-a"))
        T.write_issue(root, "ISSUE-20990101-a", T.POST, fm="workstream: WS-20990101-w\n")
        errors, _ = validate(root)
        self.assertTrue(about(errors, "docs/issues/ISSUE-20990101-a.md", "due"), errors)

    def test_new_owned_issue_with_a_real_due_is_clean(self):
        root = T.make_repo()
        T.write_ws(root, "WS-20990101-w", T.POST, fm=f"priority: low\ndue: {FUTURE}\n",
                   body=T.split_block("ISSUE-20990101-a"))
        T.write_issue(root, "ISSUE-20990101-a", T.POST, fm=f"workstream: WS-20990101-w\ndue: {FUTURE}\n")
        errors, _ = validate(root)
        self.assertEqual(about(errors, "docs/issues/ISSUE-20990101-a.md", "due"), [])

    def test_a_malformed_due_is_an_error_even_on_a_legacy_file(self):
        root = T.make_repo()
        T.write_issue(root, "ISSUE-20000101-s", T.PRE, fm="workstream: none\npriority: low\ndue: soon\n")
        route_standalone(root, "ISSUE-20000101-s")
        errors, _ = validate(root)
        self.assertTrue(about(errors, "docs/issues/ISSUE-20000101-s.md", "due"), errors)


class LegacyFilesAreNotExemptForeverTest(unittest.TestCase):
    """Before an opt-out a legacy gap is a warning that names itself; with `legacy_exemption: none` it is an error."""

    def legacy_gaps(self):
        root = T.make_repo()
        T.write_issue(root, "ISSUE-20000101-none", T.PRE, fm="workstream: none\npriority: low\ndue: none\n")
        T.write_issue(root, "ISSUE-20000101-bare", T.PRE, fm="workstream: none\npriority: low\n")
        T.write_ws(root, "WS-20000101-w", T.PRE, fm="priority: low\ndue: none\n",
                   body=T.split_block("ISSUE-20000101-owned"))
        T.write_issue(root, "ISSUE-20000101-owned", T.PRE, fm="workstream: WS-20000101-w\n")
        route_standalone(root, "ISSUE-20000101-none", "ISSUE-20000101-bare")
        return root

    FILES = (
        "docs/issues/ISSUE-20000101-none.md",
        "docs/issues/ISSUE-20000101-bare.md",
        "docs/issues/ISSUE-20000101-owned.md",
        "docs/workstreams/WS-20000101-w.md",
    )

    def test_default_keeps_the_legacy_exemption_as_a_named_warning(self):
        root = self.legacy_gaps()
        errors, warnings = validate(root)
        for rel in self.FILES:
            self.assertEqual(about(errors, rel, "due"), [], rel)
            self.assertTrue(about(warnings, rel, "due"), (rel, warnings))

    def test_opt_out_turns_every_legacy_gap_into_an_error(self):
        root = self.legacy_gaps()
        make_strict(root)
        errors, _ = validate(root)
        for rel in self.FILES:
            self.assertTrue(about(errors, rel, "due"), (rel, errors))

    def test_opt_out_makes_an_undeclared_legacy_issue_an_orphan_error(self):
        root = T.make_repo()
        T.write_issue(root, "ISSUE-20000101-legacy", T.PRE, fm=f"due: {FUTURE}\n")
        T.write_index(root, "")  # routed from nowhere
        make_strict(root)
        errors, _ = validate(root)
        rel = "docs/issues/ISSUE-20000101-legacy.md"
        self.assertTrue(about(errors, rel, "workstream"), errors)

    def test_without_opt_out_an_undeclared_legacy_issue_stays_a_warning(self):
        root = T.make_repo()
        T.write_issue(root, "ISSUE-20000101-legacy", T.PRE, fm=f"due: {FUTURE}\n")
        T.write_index(root, "")
        errors, warnings = validate(root)
        rel = "docs/issues/ISSUE-20000101-legacy.md"
        self.assertEqual(about(errors, rel, "workstream"), [])
        self.assertTrue(about(warnings, rel, "workstream"), warnings)

    def test_opt_out_lists_an_undeclared_legacy_issue_as_unassigned(self):
        root = T.make_repo()
        T.write_issue(root, "ISSUE-20000101-legacy", T.PRE, fm=f"due: {FUTURE}\n")
        make_strict(root)
        model = ownership.load_model(root, T.VALIDATOR.parse_front_matter)
        self.assertEqual([d.doc_id for d in model.unassigned()], ["ISSUE-20000101-legacy"])


class WorkstreamRoutingTest(unittest.TestCase):
    def test_a_workstream_routed_from_nowhere_is_an_orphan(self):
        root = T.make_repo()
        T.write_ws(root, "WS-20990101-w", T.POST, fm=f"priority: low\ndue: {FUTURE}\n")
        T.write_index(root, "", "")
        errors, _ = validate(root)
        self.assertTrue(about(errors, "docs/workstreams/WS-20990101-w.md", "workstream"), errors)

    def test_a_routed_workstream_is_clean(self):
        root = T.make_repo()
        T.write_ws(root, "WS-20990101-w", T.POST, fm=f"priority: low\ndue: {FUTURE}\n")
        T.write_index(root, "", "- [WS-20990101-w](workstreams/WS-20990101-w.md) — row")
        errors, _ = validate(root)
        self.assertEqual(about(errors, "docs/workstreams/WS-20990101-w.md", "route"), [])

    def test_a_legacy_orphan_workstream_warns_and_errors_under_opt_out(self):
        root = T.make_repo()
        T.write_ws(root, "WS-20000101-w", T.PRE, fm=f"priority: low\ndue: {FUTURE}\n")
        T.write_index(root, "", "")
        rel = "docs/workstreams/WS-20000101-w.md"
        errors, warnings = validate(root)
        self.assertEqual(about(errors, rel, "route"), [])
        self.assertTrue(about(warnings, rel, "route"), warnings)
        make_strict(root)
        errors, _ = validate(root)
        self.assertTrue(about(errors, rel, "route"), errors)


class OverdueTest(unittest.TestCase):
    def build(self, due):
        root = T.make_repo()
        T.write_issue(root, "ISSUE-20000101-s", T.PRE, fm=f"workstream: none\npriority: low\ndue: {due}\n")
        T.write_ws(root, "WS-20000101-w", T.PRE, fm=f"priority: low\ndue: {due}\n")
        T.write_index(root, "- [ISSUE-20000101-s](issues/ISSUE-20000101-s.md) — s",
                      "- [WS-20000101-w](workstreams/WS-20000101-w.md) — w")
        return root

    FILES = ("docs/issues/ISSUE-20000101-s.md", "docs/workstreams/WS-20000101-w.md")

    def test_a_passed_due_is_a_warning_on_the_file_never_an_error(self):
        # an error would turn unrelated PRs red the day a date passes
        root = self.build("2026-12-14")
        errors, warnings = validate(root)
        for rel in self.FILES:
            self.assertTrue(about(warnings, rel, "overdue"), (rel, warnings))
            self.assertEqual(about(errors, rel, "overdue"), [], rel)

    def test_due_today_is_not_overdue(self):
        root = self.build("2026-12-15")
        _, warnings = validate(root)
        for rel in self.FILES:
            self.assertEqual(about(warnings, rel, "overdue"), [], rel)

    def test_a_future_due_is_not_overdue(self):
        root = self.build(FUTURE)
        _, warnings = validate(root)
        for rel in self.FILES:
            self.assertEqual(about(warnings, rel, "overdue"), [], rel)


class HygieneDueReportTest(unittest.TestCase):
    def test_report_counts_missing_none_and_overdue_with_zero_printed(self):
        root = T.make_repo()
        T.write_issue(root, "ISSUE-20000101-missing", T.PRE, fm="workstream: none\npriority: low\n")
        T.write_issue(root, "ISSUE-20000101-none", T.PRE, fm="workstream: none\npriority: low\ndue: none\n")
        T.write_issue(root, "ISSUE-20000101-late", T.PRE, fm="workstream: none\npriority: low\ndue: 2026-12-01\n")
        T.write_issue(root, "ISSUE-20000101-ok", T.PRE, fm=f"workstream: none\npriority: low\ndue: {FUTURE}\n")
        route_standalone(root, "ISSUE-20000101-missing", "ISSUE-20000101-none", "ISSUE-20000101-late",
                         "ISSUE-20000101-ok")
        result = T.HYGIENE.run(root, fix=False, report=False, today=TODAY)
        due = result["report"]["R11_due"]
        states = {i["file"].rsplit("/", 1)[-1]: i["state"] for i in due["items"]}
        self.assertEqual(states, {
            "ISSUE-20000101-missing.md": "missing",
            "ISSUE-20000101-none.md": "none",
            "ISSUE-20000101-late.md": "overdue",
        })
        self.assertEqual(due["count"], 3)

    def test_report_prints_a_zero_when_everything_has_a_future_due(self):
        root = T.make_repo()
        T.write_issue(root, "ISSUE-20000101-ok", T.PRE, fm=f"workstream: none\npriority: low\ndue: {FUTURE}\n")
        route_standalone(root, "ISSUE-20000101-ok")
        result = T.HYGIENE.run(root, fix=False, report=False, today=TODAY)
        self.assertEqual(result["report"]["R11_due"]["count"], 0)


class CreateScriptsRequireADueTest(unittest.TestCase):
    def test_standalone_issue_rejects_due_none(self):
        root = T.make_repo()
        result = T.run("create_issue.py", "x", "--date", "20261215", "--repo", str(root), "--standalone",
                       "--priority", "low", "--due", "none", *T.ISSUE_BASE)
        self.assertNotEqual(result.returncode, 0)
        self.assertEqual(list((root / "docs/issues").glob("*.md")), [])

    def test_workstream_rejects_due_none(self):
        root = T.make_repo()
        result = T.run("create_workstream.py", "w", "--date", "20261215", "--repo", str(root),
                       "--priority", "low", "--due", "none", *T.WS_BASE)
        self.assertNotEqual(result.returncode, 0)
        self.assertEqual(list((root / "docs/workstreams").glob("*.md")), [])

    def test_owned_issue_inherits_the_workstream_due_and_writes_it(self):
        root = T.make_repo()
        T.write_ws(root, "WS-20000101-w", T.PRE, fm=f"priority: low\ndue: {FUTURE}\n")
        result = T.run("create_issue.py", "x", "--date", "20261215", "--repo", str(root),
                       "--workstream", "WS-20000101-w", *T.ISSUE_BASE)
        self.assertEqual(result.returncode, 0, result.stderr)
        issue = (root / "docs/issues/ISSUE-20261215-x.md").read_text()
        self.assertIn(f"due: {FUTURE}", issue)
        errors, _ = validate(root)
        self.assertEqual(about(errors, "docs/issues/ISSUE-20261215-x.md", "due"), [])

    def test_owned_issue_takes_an_explicit_due(self):
        root = T.make_repo()
        T.write_ws(root, "WS-20000101-w", T.PRE, fm=f"priority: low\ndue: {FUTURE}\n")
        result = T.run("create_issue.py", "x", "--date", "20261215", "--repo", str(root),
                       "--workstream", "WS-20000101-w", "--due", "2099-06-30", *T.ISSUE_BASE)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("due: 2099-06-30", (root / "docs/issues/ISSUE-20261215-x.md").read_text())

    def test_owned_issue_without_a_due_to_inherit_is_refused_and_leaves_nothing(self):
        root = T.make_repo()
        T.write_ws(root, "WS-20000101-w", T.PRE)  # a workstream with no due of its own
        result = T.run("create_issue.py", "x", "--date", "20261215", "--repo", str(root),
                       "--workstream", "WS-20000101-w", *T.ISSUE_BASE)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("--due", result.stderr)
        self.assertEqual(list((root / "docs/issues").glob("*.md")), [])


if __name__ == "__main__":
    unittest.main()
