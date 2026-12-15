import importlib.util
import re
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


SCRIPT = Path(__file__).resolve().parents[1] / "validate_repo_docs.py"
SPEC = importlib.util.spec_from_file_location("validate_repo_docs", SCRIPT)
MODULE = importlib.util.module_from_spec(SPEC)
assert SPEC.loader is not None
SPEC.loader.exec_module(MODULE)


class ValidateRepoDocsV2Test(unittest.TestCase):
    def make_repo(self) -> Path:
        root = Path(tempfile.mkdtemp())
        for path in (
            "docs/adrs",
            "docs/specs",
            "docs/issues/archive",
            "docs/workstreams/archive",
            "docs/guides",
        ):
            (root / path).mkdir(parents=True, exist_ok=True)
        (root / "docs/00_index.md").write_text(
            "---\nupdated_at: 2026-07-19\ncurrent_focus: []\n---\n\n# 00 Index\n"
        )
        return root

    def test_required_guide_impact_needs_a_guide_target(self):
        root = self.make_repo()
        (root / "docs/issues/ISSUE-20260719-example.md").write_text(
            """---
schema_version: 2
id: ISSUE-20260719-example
status: active
created_at: 2026-07-19
updated_at: 2026-07-19
guide_impact: required
guide_impact_reason: ""
related_guides: []
---

# Example
"""
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("guide_impact is required" in error for error in errors))

    def test_no_guide_impact_needs_a_reason(self):
        root = self.make_repo()
        (root / "docs/issues/ISSUE-20260719-example.md").write_text(
            """---
schema_version: 2
id: ISSUE-20260719-example
status: active
created_at: 2026-07-19
updated_at: 2026-07-19
guide_impact: none
guide_impact_reason: ""
related_guides: []
---

# Example
"""
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("guide_impact_reason" in error for error in errors))

    def test_workstream_requires_confirmed_human_boundary(self):
        root = self.make_repo()
        (root / "docs/workstreams/WS-20260719-example.md").write_text(
            """---
schema_version: 2
id: WS-20260719-example
status: active
created_at: 2026-07-19
updated_at: 2026-07-19
human_boundary_confirmed_at: ""
next_human_gate: final-review
---

# Example

## Authorization Envelope

## Issue Queue
"""
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(
            any("human_boundary_confirmed_at" in error for error in errors)
        )

    def test_required_guide_must_reference_its_source_issue(self):
        root = self.make_repo()
        (root / "docs/guides/example.md").write_text(
            """---
id: GUIDE-example
updated_at: 2026-07-19
source_issues: []
source_workstreams: []
---

# Example
"""
        )
        (root / "docs/issues/ISSUE-20260719-example.md").write_text(
            """---
schema_version: 2
id: ISSUE-20260719-example
status: active
created_at: 2026-07-19
updated_at: 2026-07-19
branch: ISSUE-20260719-example
guide_impact: required
guide_impact_reason: ""
related_guides: [GUIDE-example]
---

# Example
"""
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("must list source_issues" in error for error in errors))


class FlowStyleFrontMatterTest(unittest.TestCase):
    """A bracket list opened on the line *after* the key used to parse as []."""

    def write(self, body: str) -> Path:
        root = Path(tempfile.mkdtemp())
        path = root / "doc.md"
        path.write_text(body)
        return path

    def test_multiline_flow_list_is_parsed_not_silently_dropped(self):
        path = self.write(
            """---
id: GUIDE-example
source_issues:
  [
    ISSUE-a,
    ISSUE-b,
  ]
---

# Example
"""
        )

        fm = MODULE.parse_front_matter(path)

        self.assertEqual(fm["source_issues"], ["ISSUE-a", "ISSUE-b"])

    def test_single_line_flow_list_under_key_is_parsed(self):
        path = self.write(
            """---
id: GUIDE-example
source_issues:
  [ISSUE-a, ISSUE-b]
---

# Example
"""
        )

        fm = MODULE.parse_front_matter(path)

        self.assertEqual(fm["source_issues"], ["ISSUE-a", "ISSUE-b"])

    def test_flow_style_key_is_recorded_for_reporting(self):
        path = self.write(
            """---
id: GUIDE-example
source_issues:
  [ISSUE-a]
---

# Example
"""
        )

        fm = MODULE.parse_front_matter(path)

        self.assertEqual(MODULE.flow_style_keys(fm), ["source_issues"])

    def test_block_style_records_no_flow_style_key(self):
        path = self.write(
            """---
id: GUIDE-example
source_issues:
  - ISSUE-a
  - ISSUE-b
---

# Example
"""
        )

        fm = MODULE.parse_front_matter(path)

        self.assertEqual(fm["source_issues"], ["ISSUE-a", "ISSUE-b"])
        self.assertEqual(MODULE.flow_style_keys(fm), [])

    def test_same_line_flow_list_is_not_flagged(self):
        path = self.write(
            """---
id: GUIDE-example
source_issues: [ISSUE-a, ISSUE-b]
---

# Example
"""
        )

        fm = MODULE.parse_front_matter(path)

        self.assertEqual(fm["source_issues"], ["ISSUE-a", "ISSUE-b"])
        self.assertEqual(MODULE.flow_style_keys(fm), [])

    def test_empty_block_list_stays_empty(self):
        path = self.write(
            """---
id: GUIDE-example
source_issues:
source_workstreams: []
---

# Example
"""
        )

        fm = MODULE.parse_front_matter(path)

        self.assertEqual(fm["source_issues"], [])
        self.assertEqual(fm["source_workstreams"], [])
        self.assertEqual(MODULE.flow_style_keys(fm), [])


class FlowStyleValidationTest(ValidateRepoDocsV2Test):
    def test_validate_repo_errors_on_flow_style_front_matter(self):
        root = self.make_repo()
        (root / "docs/guides/example.md").write_text(
            """---
id: GUIDE-example
updated_at: 2026-07-19
source_issues:
  [
    ISSUE-20260719-example,
  ]
---

# Example
"""
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(
            any(
                "docs/guides/example.md" in error and "block style" in error
                for error in errors
            ),
            errors,
        )

    def test_flow_style_refs_still_reach_reference_validation(self):
        """The whole point: entries must actually be checked, not skipped."""
        root = self.make_repo()
        (root / "docs/guides/example.md").write_text(
            """---
id: GUIDE-example
updated_at: 2026-07-19
source_issues:
  [
    ISSUE-20260719-does-not-exist,
  ]
---

# Example
"""
        )

        _errors, warnings = MODULE.validate_repo(root)

        self.assertTrue(
            any("ISSUE-20260719-does-not-exist" in warning for warning in warnings),
            warnings,
        )


class DuplicateFrontMatterKeyTest(unittest.TestCase):
    """A key declared twice used to be applied twice, last one winning silently."""

    def write(self, body: str) -> Path:
        root = Path(tempfile.mkdtemp())
        path = root / "doc.md"
        path.write_text(body)
        return path

    def test_duplicate_scalar_key_is_recorded(self):
        path = self.write(
            """---
id: ISSUE-example
guide_impact: none
guide_impact_reason: "first reason"
related_specs: []
guide_impact: none
guide_impact_reason: "second reason"
---

# Example
"""
        )

        fm = MODULE.parse_front_matter(path)

        self.assertEqual(
            MODULE.duplicate_keys(fm), ["guide_impact", "guide_impact_reason"]
        )

    def test_last_declaration_still_wins(self):
        """Report the duplicate without changing which value is used."""
        path = self.write(
            """---
id: ISSUE-example
guide_impact_reason: "first reason"
guide_impact_reason: "second reason"
---

# Example
"""
        )

        fm = MODULE.parse_front_matter(path)

        self.assertEqual(fm["guide_impact_reason"], "second reason")

    def test_duplicate_block_list_key_is_recorded(self):
        path = self.write(
            """---
id: GUIDE-example
source_workstreams:
  - WS-a
source_issues:
  - ISSUE-a
source_workstreams:
  - WS-b
---

# Example
"""
        )

        fm = MODULE.parse_front_matter(path)

        self.assertEqual(MODULE.duplicate_keys(fm), ["source_workstreams"])
        self.assertEqual(fm["source_workstreams"], ["WS-b"])

    def test_distinct_keys_record_no_duplicate(self):
        path = self.write(
            """---
id: GUIDE-example
updated_at: 2026-08-21
source_issues:
  - ISSUE-a
  - ISSUE-b
source_workstreams: []
---

# Example
"""
        )

        fm = MODULE.parse_front_matter(path)

        self.assertEqual(MODULE.duplicate_keys(fm), [])

    def test_repeated_list_items_are_not_duplicate_keys(self):
        """`- item` lines are values, not keys; they must not trip the check."""
        path = self.write(
            """---
id: GUIDE-example
source_issues:
  - ISSUE-a
  - ISSUE-a
---

# Example
"""
        )

        fm = MODULE.parse_front_matter(path)

        self.assertEqual(MODULE.duplicate_keys(fm), [])

    def test_duplicate_key_is_reported_once_per_key(self):
        path = self.write(
            """---
id: GUIDE-example
updated_at: 2026-08-20
updated_at: 2026-08-21
updated_at: 2026-08-22
---

# Example
"""
        )

        fm = MODULE.parse_front_matter(path)

        self.assertEqual(MODULE.duplicate_keys(fm), ["updated_at"])


class DuplicateKeyValidationTest(ValidateRepoDocsV2Test):
    def test_validate_repo_errors_on_duplicate_front_matter_key(self):
        root = self.make_repo()
        (root / "docs/guides/example.md").write_text(
            """---
id: GUIDE-example
updated_at: 2026-08-21
source_workstreams:
  - WS-20260821-example
source_issues: []
source_workstreams:
  - WS-20260820-other
related_specs: []
---

# Example
"""
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(
            any(
                "docs/guides/example.md" in error
                and "source_workstreams" in error
                and "declared more than once" in error
                for error in errors
            ),
            errors,
        )

    def test_duplicate_key_in_any_docs_subtree_is_caught(self):
        """The sweep covers docs/**, including specs and archives."""
        root = self.make_repo()
        (root / "docs/specs/example.md").write_text(
            """---
id: SPEC-example
updated_at: 2026-08-21
updated_at: 2026-08-22
---

# Example
"""
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(
            any(
                "docs/specs/example.md" in error and "declared more than once" in error
                for error in errors
            ),
            errors,
        )

    def test_clean_repo_has_no_duplicate_key_error(self):
        root = self.make_repo()

        errors, _warnings = MODULE.validate_repo(root)

        self.assertFalse(
            [error for error in errors if "declared more than once" in error], errors
        )


class GeneratedFilesValidateTest(ValidateRepoDocsV2Test):
    """The generators and the validator must agree.

    Nothing used to assert this, which is how issue.template.md came to ship an
    inline `# required | none` comment on guide_impact: parse_front_matter does
    not strip comments, so every generated issue failed validation on creation,
    and the comment on guide_impact_reason made that value non-empty, silently
    satisfying the "reason required when none" check with garbage.
    """

    def run_script(self, name: str, *args: str) -> None:
        script = Path(__file__).resolve().parents[1] / name
        result = subprocess.run(
            [sys.executable, str(script), *args],
            capture_output=True,
            text=True,
        )
        self.assertEqual(result.returncode, 0, f"{name} failed: {result.stderr}")

    def errors_for(self, root: Path, relative: str) -> list[str]:
        errors, _warnings = MODULE.validate_repo(root)
        return [error for error in errors if error.startswith(relative)]

    def test_generated_issue_passes_validation(self):
        root = self.make_repo()
        self.run_script(
            "create_issue.py",
            "--next-action",
            "着手する",
            "example-generated-issue",
            "--standalone",
            "--priority",
            "medium",
            "--due",
            "2099-12-31",
            "--no-guide-reason",
            "internal refactor with unchanged behavior",
            "--verify-machine",
            "pytest tests/ exits 0",
            "--repo",
            str(root),
            "--date",
            "20260729",
        )
        target = "docs/issues/ISSUE-20260729-example-generated-issue.md"
        self.assertTrue((root / target).is_file())
        self.assertEqual(self.errors_for(root, target), [])

    def test_generated_adr_passes_validation(self):
        root = self.make_repo()
        self.run_script(
            "create_adr.py",
            "choose-storage-boundary",
            "--scope",
            "development",
            "--status",
            "accepted",
            "--title",
            "Choose Storage Boundary",
            "--repo",
            str(root),
            "--date",
            "20260729",
        )
        target = "docs/adrs/ADR-20260729-choose-storage-boundary.md"
        self.assertTrue((root / target).is_file())
        self.assertEqual(self.errors_for(root, target), [])

    def test_superseded_adr_requires_successor(self):
        root = self.make_repo()
        target = root / "docs/adrs/ADR-20260729-old.md"
        target.write_text(
            """---
id: ADR-20260729-old
status: superseded
scope: spec
created_at: 2026-07-29
updated_at: 2026-07-29
---

# Old decision
"""
        )
        errors, _warnings = MODULE.validate_repo(root)
        self.assertTrue(any("superseded_by is required" in error for error in errors))

    def test_create_issue_requires_a_guide_decision(self):
        """Classification is forced at creation, as it is for workstreams.

        Without it the generated file carries guide_impact: required against an
        empty related_guides, which the validator rejects, so a fresh issue could
        never validate.
        """
        root = self.make_repo()
        script = Path(__file__).resolve().parents[1] / "create_issue.py"
        result = subprocess.run(
            [sys.executable, str(script), "unclassified", "--repo", str(root)],
            capture_output=True,
            text=True,
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("--guide", result.stderr)

    def test_generated_issue_names_the_guide_it_must_update(self):
        root = self.make_repo()
        self.run_script(
            "create_issue.py",
            "--next-action",
            "着手する",
            "example-guide-bound-issue",
            "--standalone",
            "--priority",
            "medium",
            "--due",
            "2099-12-31",
            "--guide",
            "GUIDE-example",
            "--verify-human",
            "the guide owner reviews the updated section",
            "--repo",
            str(root),
            "--date",
            "20260729",
        )
        text = (root / "docs/issues/ISSUE-20260729-example-guide-bound-issue.md").read_text()
        self.assertIn("guide_impact: required", text)
        self.assertIn("related_guides: [GUIDE-example]", text)

    def test_generated_workstream_passes_validation(self):
        root = self.make_repo()
        self.run_script(
            "create_workstream.py",
            "example-generated-workstream",
            "--issue",
            "first-slice",
            "--scope",
            "Approved scope for the test",
            "--confirmed-at",
            "2026-07-29",
            "--next-human-gate",
            "review the first slice",
            "--autonomous",
            "edit docs and run tests",
            "--confirm-first",
            "external sends",
            "--verify-machine",
            "pytest tests/ exits 0",
            "--no-guide-reason",
            "internal refactor with unchanged behavior",
            "--priority",
            "medium",
            "--due",
            "2099-12-31",
            "--repo",
            str(root),
            "--date",
            "20260729",
        )
        matches = list((root / "docs/workstreams").glob("*example-generated-workstream*.md"))
        self.assertEqual(len(matches), 1, f"expected one generated workstream, got {matches}")
        target = str(matches[0].relative_to(root))
        self.assertEqual(self.errors_for(root, target), [])

    def test_issue_template_front_matter_carries_no_inline_comments(self):
        template = Path(__file__).resolve().parents[2] / "references/issue.template.md"
        front_matter = template.read_text().split("---", 2)[1]
        offenders = [
            line
            for line in front_matter.splitlines()
            if re.match(r"^[A-Za-z0-9_]+:", line) and "#" in line
        ]
        self.assertEqual(offenders, [], "front matter values must not carry inline comments")



class RecordCompletenessTest(ValidateRepoDocsV2Test):
    """The executors treat a missing record as a gate and stop.

    own-ws-drain reads runnability per issue and treats a missing record as
    `gated`; own-goal-run refuses to start on an unrecorded envelope and cannot
    verify empty acceptance. None of that used to be validated, so a workstream
    could pass clean and still stop every autonomous run at a gate nobody set.
    """

    WS_HEADER = (
        "---\nschema_version: 2\nid: WS-20260817-example\nstatus: active\n"
        "created_at: 2026-08-17\nupdated_at: 2026-08-17\nbranch: \"\"\npr: \"\"\n"
        "human_boundary_confirmed_at: 2026-08-17\nnext_human_gate: none-workstream-complete\n"
        "related_specs: []\nrelated_guides: []\n---\n\n# Example\n"
    )
    ENVELOPE = (
        "\n## Authorization Envelope\n\n"
        "- Approved scope: the example scope\n"
        "- Autonomous actions allowed: edit docs and run tests\n"
        "- Confirm first: external sends\n"
        "- Merge policy: CD (default)\n"
        "- Cost or usage ceiling: none\n"
        "- Out of scope: everything else\n"
        "\n## Human Gates\n\n"
        "- Start gate: confirmed on 2026-08-17\n"
        "- Next gate: none-workstream-complete\n"
        "- Stop conditions: three same-root-cause failures\n"
    )
    QUEUE = (
        "\n## Issue Queue\n\n"
        "| Issue | Status |\n| --- | --- |\n| ISSUE-01-example | pending |\n"
        "\n### ISSUE-01-example\n\n"
        "- status: pending\n"
        "- depends_on: []\n"
        "- runnability: ready\n"
        "- guide_impact: none\n"
        "- related_guides: []\n"
        "- guide_impact_reason: x\n"
        "\n#### Acceptance\n\n"
        "- verify: machine — pytest tests/ exits 0\n"
    )

    def write_ws(self, root, envelope=None, queue=None):
        text = self.WS_HEADER + (envelope or self.ENVELOPE) + (queue or self.QUEUE)
        (root / "docs/workstreams/WS-20260817-example.md").write_text(text)

    def test_a_complete_record_validates_clean(self):
        root = self.make_repo()
        self.write_ws(root)

        errors, _warnings = MODULE.validate_repo(root)

        self.assertEqual(
            [e for e in errors if "WS-20260817-example" in e], [], errors
        )

    def test_an_issue_block_without_runnability_is_an_error(self):
        root = self.make_repo()
        self.write_ws(root, queue=self.QUEUE.replace("- runnability: ready\n", ""))

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(
            any("runnability" in e for e in errors),
            "a missing runnability record is what stops every autonomous run",
        )

    def test_gated_runnability_needs_a_reason(self):
        root = self.make_repo()
        self.write_ws(
            root,
            queue=self.QUEUE.replace("- runnability: ready", "- runnability: gated"),
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("runnability" in e for e in errors))

    def test_an_issue_block_without_acceptance_verify_is_an_error(self):
        root = self.make_repo()
        self.write_ws(
            root,
            queue=self.QUEUE.replace(
                "- verify: machine — pytest tests/ exits 0\n", ""
            ),
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(
            any("verify" in e for e in errors),
            "empty acceptance makes an agent stall or overclaim",
        )

    def test_an_empty_envelope_bullet_is_an_error(self):
        root = self.make_repo()
        self.write_ws(
            root,
            envelope=self.ENVELOPE.replace(
                "- Autonomous actions allowed: edit docs and run tests",
                "- Autonomous actions allowed:",
            ),
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("Autonomous actions allowed" in e for e in errors))

    def test_an_indented_continuation_satisfies_an_envelope_bullet(self):
        root = self.make_repo()
        self.write_ws(
            root,
            envelope=self.ENVELOPE.replace(
                "- Confirm first: external sends",
                "- Confirm first:\n  - external sends\n  - deploys",
            ),
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertEqual([e for e in errors if "Confirm first" in e], [], errors)

    def test_a_standalone_issue_without_acceptance_verify_is_an_error(self):
        root = self.make_repo()
        (root / "docs/issues/ISSUE-20260817-example.md").write_text(
            """---
schema_version: 2
id: ISSUE-20260817-example
status: active
created_at: 2026-08-17
updated_at: 2026-08-17
branch: ISSUE-20260817-example
guide_impact: none
guide_impact_reason: docs only
related_guides: []
---

# Example

## Goal

## Notes
"""
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("verify" in e for e in errors))

    def test_a_standalone_issue_with_acceptance_verify_is_clean(self):
        root = self.make_repo()
        (root / "docs/issues/ISSUE-20260817-example.md").write_text(
            """---
schema_version: 2
id: ISSUE-20260817-example
status: active
created_at: 2026-08-17
updated_at: 2026-08-17
branch: ISSUE-20260817-example
guide_impact: none
guide_impact_reason: docs only
related_guides: []
---

# Example

## Acceptance

- verify: human-review — the owner reads the filed report
"""
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertEqual(
            [e for e in errors if "ISSUE-20260817-example" in e], [], errors
        )


class SilentPassTest(ValidateRepoDocsV2Test):
    """A check that cannot fail is worse than no check: it reports success."""

    WS_HEADER = '---\nschema_version: 2\nid: WS-20260803-example\nstatus: active\ncreated_at: 2026-08-03\nupdated_at: 2026-08-03\nbranch: ""\npr: ""\nhuman_boundary_confirmed_at: 2026-08-03\nnext_human_gate: none\nrelated_specs: []\nrelated_guides: []\n---\n\n# Example\n\n## Authorization Envelope\n\nx\n\n## Human Gates\n\nx\n\n## Issue Queue\n'

    def write_ws(self, root, body, name="WS-20260803-example.md"):
        (root / "docs/workstreams" / name).write_text(self.WS_HEADER + body)

    def test_a_workstream_without_schema_version_is_not_silently_exempt(self):
        root = self.make_repo()
        (root / "docs/workstreams/WS-20260803-noschema.md").write_text(
            "---\nid: WS-20260803-noschema\nstatus: active\n---\n\n# No envelope, no gates\n"
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(
            any("schema_version" in error for error in errors),
            "an unversioned workstream skipped the entire contract and passed",
        )

    def test_workstreams_readme_is_not_validated_as_a_workstream(self):
        root = self.make_repo()
        (root / "docs/workstreams/README.md").write_text(
            "# Workstreams\n\nThis file explains the directory.\n"
        )

        errors, warnings = MODULE.validate_repo(root)

        self.assertFalse(
            any("docs/workstreams/README.md:" in message for message in errors),
            errors,
        )
        self.assertFalse(
            any("docs/workstreams/README.md:" in message for message in warnings),
            warnings,
        )

    def test_an_issue_without_schema_version_is_not_silently_exempt(self):
        root = self.make_repo()
        (root / "docs/issues/ISSUE-20260803-noschema.md").write_text(
            "---\nid: ISSUE-20260803-noschema\nstatus: active\n---\n\n# No guide impact\n"
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("schema_version" in error for error in errors))

    def test_an_issue_in_the_queue_table_needs_a_block(self):
        root = self.make_repo()
        self.write_ws(
            root,
            """
| Issue | Status |
| --- | --- |
| ISSUE-01-done | complete |
| ISSUE-02-still-open | pending |

### ISSUE-01-done

- status: complete
- depends_on: []
- guide_impact: none
- related_guides: []
- guide_impact_reason: x
""",
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(
            any("ISSUE-02-still-open" in error for error in errors),
            "an issue listed in the queue table with no block was invisible to every gate",
        )

    def test_a_block_missing_from_the_queue_table_is_reported(self):
        root = self.make_repo()
        self.write_ws(
            root,
            """
| Issue | Status |
| --- | --- |
| ISSUE-01-done | complete |

### ISSUE-01-done

- status: complete
- depends_on: []
- guide_impact: none
- related_guides: []
- guide_impact_reason: x

### ISSUE-02-orphan

- status: pending
- depends_on: []
- guide_impact: none
- related_guides: []
- guide_impact_reason: x
""",
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("ISSUE-02-orphan" in error for error in errors))

    def test_a_duplicate_id_is_reported_rather_than_silently_shadowed(self):
        root = self.make_repo()
        for directory in ("docs/guides", "docs/guides/archive"):
            (root / directory).mkdir(parents=True, exist_ok=True)
            (root / directory / "GUIDE-dup.md").write_text(
                "---\nid: GUIDE-dup\nstatus: active\ncreated_at: 2026-08-03\n"
                "updated_at: 2026-08-03\nsource_workstreams: []\nsource_issues: []\n---\n\n# Dup\n"
            )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(
            any("GUIDE-dup" in error and "duplicate" in error.lower() for error in errors)
        )


class ArchiveGateTest(ValidateRepoDocsV2Test):
    """An archive gate that cannot see unfinished work reports success on it.

    Every fixture here must be valid apart from the one thing under test —
    otherwise the script exits non-zero for an unrelated reason and the test
    passes without exercising the gate at all.
    """

    ARCHIVE_WS = Path(__file__).resolve().parents[1] / "archive_workstream.py"
    ARCHIVE_ISSUE = Path(__file__).resolve().parents[1] / "archive_issue.py"

    WS_BODY = """
# Example

## Authorization Envelope

- Autonomous actions allowed: edit docs
- Confirm first: external sends

## Human Gates

x

## Issue Queue

| Issue | Status |
| --- | --- |
| ISSUE-01-a | complete |

### ISSUE-01-a

- status: complete
- depends_on: []
- runnability: ready
- guide_impact: none
- related_guides: []
- guide_impact_reason: x

#### Acceptance

- verify: machine — the check exits 0

## Completion

"""

    def run_script(self, script, *args):
        return subprocess.run(
            [sys.executable, str(script), *args], capture_output=True, text=True
        )

    def write_ws(self, root, completion, ws_id="WS-20260803-boxes", status_line="status: active\n"):
        (root / "docs/workstreams" / f"{ws_id}.md").write_text(
            "---\nschema_version: 2\n"
            f"id: {ws_id}\n" + status_line +
            "created_at: 2026-08-03\nupdated_at: 2026-08-03\n"
            'branch: ""\npr: ""\n'
            "human_boundary_confirmed_at: 2026-08-03\nnext_human_gate: none\n"
            "related_specs: []\nrelated_guides: []\n---\n"
            + self.WS_BODY
            + completion
        )
        (root / "docs/00_index.md").write_text(
            "---\nupdated_at: 2026-08-03\ncurrent_focus: x\n---\n\n# 00 Index\n\n"
            f"- [{ws_id}](workstreams/{ws_id}.md)\n"
        )

    def assert_fixture_is_otherwise_valid(self, root):
        errors, _warnings = MODULE.validate_repo(root)
        self.assertEqual(
            errors, [], "fixture is invalid for an unrelated reason; the test would pass vacuously"
        )

    def test_unchecked_boxes_in_other_spellings_still_block_archiving(self):
        for label, box in (
            ("canonical", "- [ ] item"),
            ("no inner space", "- [] item"),
            ("indented", "  - [ ] item"),
            ("asterisk bullet", "* [ ] item"),
            ("no trailing text", "- [ ]"),
        ):
            with self.subTest(label):
                root = self.make_repo()
                self.write_ws(root, "- [x] done\n" + box + "\n")
                self.assert_fixture_is_otherwise_valid(root)

                result = self.run_script(
                    self.ARCHIVE_WS, "WS-20260803-boxes", "--repo", str(root)
                )

                self.assertNotEqual(
                    result.returncode, 0, f"{label} archived with work unchecked"
                )
                self.assertIn(
                    "checklist",
                    (result.stdout + result.stderr).lower(),
                    f"{label} was blocked, but not by the checklist gate",
                )

    def test_a_fully_checked_workstream_still_archives(self):
        root = self.make_repo()
        self.write_ws(root, "- [x] done\n- [X] also done\n")
        self.assert_fixture_is_otherwise_valid(root)

        result = self.run_script(
            self.ARCHIVE_WS, "WS-20260803-boxes", "--repo", str(root)
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)

    def test_an_unstarted_issue_does_not_archive(self):
        root = self.make_repo()
        (root / "docs/issues/ISSUE-20260803-unstarted.md").write_text(
            "---\nschema_version: 2\nid: ISSUE-20260803-unstarted\nstatus: active\n"
            "created_at: 2026-08-03\nupdated_at: 2026-08-03\nbranch: main\n"
            "guide_impact: none\nguide_impact_reason: x\nrelated_guides: []\n---\n\n"
            "# Unstarted\n\n## Acceptance\n\n- verify: machine — the check exits 0\n\n"
            "## Completion\n\n- [ ] not done yet\n"
        )
        (root / "docs/00_index.md").write_text(
            "---\nupdated_at: 2026-08-03\ncurrent_focus: x\n---\n\n# 00 Index\n\n"
            "- [ISSUE-20260803-unstarted](issues/ISSUE-20260803-unstarted.md)\n"
        )
        self.assert_fixture_is_otherwise_valid(root)

        result = self.run_script(
            self.ARCHIVE_ISSUE, "ISSUE-20260803-unstarted.md", "--repo", str(root)
        )

        self.assertNotEqual(result.returncode, 0, "an unstarted issue archived cleanly")
        self.assertIn("checklist", (result.stdout + result.stderr).lower())

    def test_completed_issue_archives_from_id_and_reports_index_row(self):
        root = self.make_repo()
        issue_id = "ISSUE-20260803-completed"
        (root / "docs/issues" / f"{issue_id}.md").write_text(
            "---\nschema_version: 2\nid: " + issue_id + "\n"
            "status: active\ncreated_at: 2026-08-03\nupdated_at: 2026-08-03\n"
            "branch: main\nguide_impact: none\nguide_impact_reason: x\n"
            "related_guides: []\n---\n\n# Completed\n\n## Acceptance\n\n"
            "- verify: machine — archive script completes\n\n## Completion\n\n"
            "- [x] done\n"
        )
        (root / "docs/00_index.md").write_text(
            "---\nupdated_at: 2026-08-03\ncurrent_focus: x\n---\n\n# 00 Index\n\n"
            f"- [{issue_id}](issues/{issue_id}.md) — active\n"
        )
        self.assert_fixture_is_otherwise_valid(root)

        result = self.run_script(self.ARCHIVE_ISSUE, issue_id, "--repo", str(root))

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertFalse((root / "docs/issues" / f"{issue_id}.md").exists())
        archived = root / "docs/issues/archive" / f"{issue_id}.md"
        self.assertTrue(archived.exists())
        self.assertIn("status: archived", archived.read_text())
        self.assertNotIn(issue_id, (root / "docs/00_index.md").read_text())
        self.assertIn("removed 1 active reference", result.stdout)
        self.assertIn("line 8:", result.stdout)

    def test_the_self_referential_archive_box_does_not_block_archiving(self):
        """The "Workspace archived" box is the action this script performs.

        archive_issue.py already ticks its equivalent box on the script's behalf;
        archive_workstream.py did not, so every straight run failed on a box the
        caller could only satisfy by lying before the fact.
        """
        root = self.make_repo()
        self.write_ws(
            root,
            "- [x] Every issue meets its acceptance criteria\n"
            "- [ ] Workstream archived when complete\n",
        )
        self.assert_fixture_is_otherwise_valid(root)

        result = self.run_script(
            self.ARCHIVE_WS, "WS-20260803-boxes", "--repo", str(root)
        )

        self.assertEqual(
            result.returncode,
            0,
            f"self-referential box blocked archiving: {result.stdout}{result.stderr}",
        )

    def test_archiving_reports_a_status_it_could_not_set(self):
        root = self.make_repo()
        self.write_ws(root, "- [x] done\n", status_line="")
        # No `status:` line at all: update_scalar substitutes nothing, so the file
        # would move into archive/ having never been marked archived.
        result = self.run_script(
            self.ARCHIVE_WS, "WS-20260803-boxes", "--repo", str(root)
        )

        self.assertNotEqual(
            result.returncode, 0, "archived without ever marking the file archived"
        )
        self.assertIn("status", (result.stdout + result.stderr).lower())


class ValidatorReportsItsTargetTest(unittest.TestCase):
    SCRIPT = Path(__file__).resolve().parents[1] / "validate_repo_docs.py"

    def test_the_resolved_repository_is_printed(self):
        root = Path(tempfile.mkdtemp())
        for path in (
            "docs/adrs",
            "docs/specs",
            "docs/issues/archive",
            "docs/workstreams/archive",
            "docs/guides",
        ):
            (root / path).mkdir(parents=True, exist_ok=True)
        (root / "docs/00_index.md").write_text(
            "---\nupdated_at: 2026-08-03\ncurrent_focus: x\n---\n\n# 00 Index\n"
        )

        result = subprocess.run(
            [sys.executable, str(self.SCRIPT), str(root)],
            capture_output=True,
            text=True,
        )

        self.assertIn(
            str(root.resolve()),
            result.stdout,
            "the validator never said which repository it read",
        )

if __name__ == "__main__":
    unittest.main()


class SpecFrontMatterTest(ValidateRepoDocsV2Test):
    """docs/specs had no per-file check at all: a spec could rot and stay green."""

    VALID = (
        "---\nid: SPEC-example\nstatus: active\ncreated_at: 2026-08-21\n"
        "updated_at: 2026-08-21\nrelated_guides: []\naffected_workstreams: []\n"
        "related_adrs: []\n---\n\n# Example\n"
    )

    def write_spec(self, root, text, name="example.md"):
        (root / "docs/specs" / name).write_text(text)

    def test_a_valid_spec_passes(self):
        root = self.make_repo()
        self.write_spec(root, self.VALID)

        errors, _warnings = MODULE.validate_repo(root)

        self.assertEqual([e for e in errors if "docs/specs" in e], [])

    def test_a_bogus_status_is_reported(self):
        # The regression that motivated this check: breaking `status` on a real
        # spec changed nothing in the validator's output.
        root = self.make_repo()
        self.write_spec(root, self.VALID.replace("status: active", "status: bogus"))

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("status must be draft, active, implemented, or superseded" in e for e in errors))

    def test_implemented_is_a_valid_spec_status(self):
        # Added 2026-09-27. The vocabulary had no value for "the intent is also
        # shipped", so two specs that said it were flattened to `active` to
        # clear this check and the distinction their authors recorded was lost.
        # Without this test the value could be dropped again and only the
        # flattening would come back -- silently, because `active` validates.
        root = self.make_repo()
        self.write_spec(root, self.VALID.replace("status: active", "status: implemented"))

        errors, _warnings = MODULE.validate_repo(root)

        self.assertFalse([e for e in errors if "status must be" in e], errors)

    def test_an_id_without_the_spec_prefix_is_reported(self):
        root = self.make_repo()
        self.write_spec(root, self.VALID.replace("id: SPEC-example", "id: example"))

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("id must start with SPEC-" in e for e in errors))

    def test_a_missing_updated_at_is_reported(self):
        root = self.make_repo()
        self.write_spec(root, self.VALID.replace("updated_at: 2026-08-21\n", ""))

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("updated_at is required" in e for e in errors))

    def test_a_malformed_date_is_reported(self):
        root = self.make_repo()
        self.write_spec(root, self.VALID.replace("created_at: 2026-08-21", "created_at: 2026/08/21"))

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("created_at must be YYYY-MM-DD" in e for e in errors))

    def test_a_superseded_spec_needs_a_successor(self):
        root = self.make_repo()
        self.write_spec(root, self.VALID.replace("status: active", "status: superseded"))

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("superseded_by is required" in e for e in errors))

    def test_an_unresolved_reference_is_a_warning(self):
        root = self.make_repo()
        self.write_spec(root, self.VALID.replace("related_adrs: []", "related_adrs: [ADR-nope]"))

        errors, warnings = MODULE.validate_repo(root)

        self.assertEqual([e for e in errors if "docs/specs" in e], [])
        self.assertTrue(any("related_adrs ref not found: ADR-nope" in w for w in warnings))

    def test_a_spec_with_no_front_matter_is_warned_not_silently_skipped(self):
        root = self.make_repo()
        self.write_spec(root, "# Legacy report with no envelope\n", name="legacy.md")

        errors, warnings = MODULE.validate_repo(root)

        self.assertEqual([e for e in errors if "docs/specs" in e], [])
        self.assertTrue(any("no front matter" in w for w in warnings))

    def test_archive_and_template_are_not_scanned(self):
        root = self.make_repo()
        (root / "docs/specs/archive").mkdir(parents=True, exist_ok=True)
        (root / "docs/specs/template").mkdir(parents=True, exist_ok=True)
        (root / "docs/specs/archive/old.md").write_text("# history\n")
        (root / "docs/specs/template/prd_template.md").write_text("# placeholder\n")

        errors, warnings = MODULE.validate_repo(root)

        self.assertEqual([e for e in errors if "docs/specs" in e], [])
        self.assertEqual([w for w in warnings if "docs/specs" in w], [])

    def test_the_template_status_comment_is_tolerated(self):
        root = self.make_repo()
        self.write_spec(
            root,
            self.VALID.replace(
                "status: active", "status: draft # draft | active | superseded"
            ),
        )

        errors, _warnings = MODULE.validate_repo(root)

        self.assertEqual([e for e in errors if "docs/specs" in e], [])

    def test_a_bogus_status_behind_a_comment_still_fails(self):
        root = self.make_repo()
        self.write_spec(root, self.VALID.replace("status: active", "status: bogus # active"))

        errors, _warnings = MODULE.validate_repo(root)

        self.assertTrue(any("status must be draft, active, implemented, or superseded" in e for e in errors))


class _LinkRepoMixin:
    def make_repo(self) -> Path:
        root = Path(tempfile.mkdtemp())
        for path in ("docs/adrs", "docs/specs", "docs/issues/archive",
                     "docs/workstreams/archive", "docs/guides"):
            (root / path).mkdir(parents=True, exist_ok=True)
        (root / "docs/00_index.md").write_text(
            "---\nupdated_at: 2026-09-07\ncurrent_focus: []\n---\n\n# 00 Index\n"
        )
        return root

    def _errors(self, root: Path) -> list[str]:
        errors, _warnings = MODULE.validate_repo(root)
        return [e for e in errors if "broken relative link" in e]

    def _doc(self, root: Path, body: str) -> None:
        (root / "docs/specs/spec.md").write_text(
            f"---\nid: SPEC-x\n---\n\n# S\n\n{body}\n"
        )

    def _links(self, body: str) -> list[str]:
        root = self.make_repo()
        self._doc(root, body)
        return self._errors(root)


class RelativeLinkResolutionTest(_LinkRepoMixin, unittest.TestCase):
    """`docs/**` relative links must resolve.

    Archiving is the routine operation that breaks them: it moves a file one
    level deeper and leaves every referrer pointing at the old path. Measured in
    one session on a real repository, `archive_issue.py` broke 11 links and
    `archive_workstream.py` broke 5 more — and this validator stayed exit 0
    through all of it, because nothing here ever resolved a link.
    """

    def test_a_resolving_link_is_accepted(self):
        root = self.make_repo()
        (root / "docs/guides/example.md").write_text("---\nid: GUIDE-example\n---\n\n# G\n")
        self._doc(root, "See [the guide](../guides/example.md).")
        self.assertEqual(self._errors(root), [])

    def test_a_link_that_does_not_resolve_is_an_error(self):
        errors = self._links("See [the guide](../guides/missing.md).")
        self.assertEqual(len(errors), 1, errors)
        self.assertIn("docs/specs/spec.md", errors[0])
        self.assertIn("../guides/missing.md", errors[0])

    def test_the_archive_move_pattern_is_caught(self):
        """The exact shape archiving produces, in both directions."""
        root = self.make_repo()
        (root / "docs/issues/archive/ISSUE-20260101-moved.md").write_text(
            "---\nid: ISSUE-20260101-moved\n---\n\n# M\n\n[spec](../specs/spec.md)\n"
        )
        (root / "docs/adrs/ADR-20260101-x.md").write_text(
            "---\nid: ADR-20260101-x\n---\n\n# A\n\n"
            "[issue](../issues/ISSUE-20260101-moved.md)\n"
        )
        (root / "docs/specs/spec.md").write_text("---\nid: SPEC-x\n---\n\n# S\n")
        self.assertEqual(len(self._errors(root)), 2, self._errors(root))

    def test_external_and_anchor_links_are_ignored(self):
        self.assertEqual(
            self._links("[web](https://example.com/x.md) [mail](mailto:a@b.c) [here](#s)"),
            [],
        )

    def test_the_verdict_depends_only_on_whether_the_path_exists(self):
        """Randomised vocabularies, so no fixed word list is being relied on.

        **What this does not establish.** An exclusion written for a vocabulary
        this test never generates would still pass, and no behavioural test can
        rule that out — you cannot probe a name you have not thought of.
        Grepping the source is the complement, and is just as partial. What is
        checked is the property that matters in use: across unrelated
        vocabularies, a path that exists is never an error and one that does not
        is always one.
        """
        import random
        import string

        rng = random.Random(20260907)
        for _ in range(12):
            word = "".join(rng.choice(string.ascii_letters) for _ in range(8))
            root = self.make_repo()
            (root / f"docs/guides/{word}.md").write_text(
                f"---\nid: GUIDE-{word}\n---\n\n# G\n"
            )
            self._doc(
                root,
                f"[present](../guides/{word}.md)\n\n[absent](../{word}/{word}.md)",
            )
            errors = self._errors(root)
            self.assertEqual(len(errors), 1, f"vocabulary {word!r}: {errors}")
            self.assertIn(f"../{word}/{word}.md", errors[0])


class CodeSpanScopeTest(_LinkRepoMixin, unittest.TestCase):
    """Only inline code spans are excluded — and only within one line.

    Six review rounds each found a construct where block-level tracking (fences,
    indented blocks, blockquotes, HTML comments) opened a region it never closed
    and silently deleted every link to the end of the document. Measured across
    two real repositories, that whole layer changed the finding count by zero.
    It was removed. These tests pin the contract that replaced it.
    """

    def test_an_inline_span_hides_its_example(self):
        self.assertEqual(self._links("write `[a](../nowhere/x.md)` like this"), [])

    def test_a_double_backtick_span_hides_its_example(self):
        self.assertEqual(self._links("``[a](../nowhere/x.md)``"), [])

    def test_a_stray_backtick_cannot_reach_the_next_line(self):
        """The blind spot is bounded to its own line, and that is the point."""
        errors = self._links(
            "Do not use ` alone as a quote.\n[g](../guides/gone.md)"
        )
        self.assertEqual(len(errors), 1, errors)

    def test_a_link_between_two_spans_on_one_line_survives(self):
        """The span match must be lazy.

        A greedy one pairs the first backtick with the last, swallowing the link
        between them — silently, which is the class this whole check exists to
        remove. Nothing else in the suite fails if the quantifier changes.
        """
        errors = self._links("Set `A` then link [g](../guides/gone.md) then `B`.")
        self.assertEqual(len(errors), 1, errors)

    def test_a_link_inside_an_html_comment_is_reported(self):
        """Documented contract: comment stripping was removed with the rest."""
        errors = self._links("<!--\n[g](../guides/gone.md)\n-->")
        self.assertEqual(len(errors), 1, errors)

    def test_a_link_inside_a_fenced_block_is_reported(self):
        """Documented contract, not an oversight: fences are no longer parsed."""
        errors = self._links("```md\n[a](../nowhere/x.md)\n```")
        self.assertEqual(len(errors), 1, errors)

    def test_a_fenced_example_can_be_recorded_as_debt(self):
        """Which is how a repository that must show such an example proceeds."""
        root = self.make_repo()
        self._doc(root, "```md\n[a](../nowhere/x.md)\n```")
        (root / "docs/validator-link-baseline.txt").write_text(
            "docs/specs/spec.md\t../nowhere/x.md\n"
        )
        self.assertEqual(self._errors(root), [])


class RelativeLinkEdgeCaseTest(_LinkRepoMixin, unittest.TestCase):
    """A false positive here fails a repository whose markdown is legal."""

    def test_percent_encoded_paths_resolve(self):
        root = self.make_repo()
        (root / "docs/guides/my file.md").write_text("---\nid: GUIDE-a\n---\n\n# G\n")
        self._doc(root, "[a](../guides/my%20file.md)")
        self.assertEqual(self._errors(root), [])

    def test_a_query_suffix_is_not_part_of_the_path(self):
        root = self.make_repo()
        (root / "docs/guides/ok.md").write_text("---\nid: GUIDE-b\n---\n\n# G\n")
        self._doc(root, "[a](../guides/ok.md?plain=1)")
        self.assertEqual(self._errors(root), [])

    def test_parentheses_in_a_destination_are_kept(self):
        root = self.make_repo()
        (root / "docs/guides/note(1).md").write_text("---\nid: GUIDE-c\n---\n\n# G\n")
        self._doc(root, "[a](../guides/note(1).md)")
        self.assertEqual(self._errors(root), [])

    def test_a_link_carrying_a_title_still_resolves(self):
        root = self.make_repo()
        (root / "docs/guides/example.md").write_text("---\nid: GUIDE-d\n---\n\n# G\n")
        self._doc(root, '[g](../guides/example.md "The guide")')
        self.assertEqual(self._errors(root), [])

    def test_an_anchor_on_a_real_file_resolves(self):
        root = self.make_repo()
        (root / "docs/guides/example.md").write_text("---\nid: GUIDE-e\n---\n\n# G\n")
        self._doc(root, "[g](../guides/example.md#section)")
        self.assertEqual(self._errors(root), [])

    def test_case_differences_are_a_break_even_on_a_case_insensitive_disk(self):
        """Otherwise the verdict depends on which machine ran it."""
        root = self.make_repo()
        (root / "docs/guides/example.md").write_text("---\nid: GUIDE-f\n---\n\n# G\n")
        self._doc(root, "[a](../guides/Example.md)")
        self.assertEqual(len(self._errors(root)), 1)

    def test_a_bracket_inside_the_link_text_does_not_hide_the_destination(self):
        self.assertEqual(len(self._links("[see [note]](../x/gone.md)")), 1)

    def test_an_image_inside_a_link_does_not_hide_the_outer_destination(self):
        errors = self._links("[![img](../i/logo.png)](../x/gone.md)")
        self.assertEqual(len(errors), 2, errors)
        self.assertTrue(any("../x/gone.md" in e for e in errors), errors)

    def test_a_pathological_line_does_not_take_forever(self):
        """Generous margin on purpose: a wall-clock assertion that flakes is
        worse than no assertion, because a sometimes-red suite stops being read."""
        import time

        root = self.make_repo()
        self._doc(root, "[a](" * 2000)
        started = time.monotonic()
        self._errors(root)
        self.assertLess(time.monotonic() - started, 10.0)


class LinkBaselineTest(_LinkRepoMixin, unittest.TestCase):
    """An adopting repository can defer its historical rot, but only downwards.

    Turning a new check on across every repository at once, with no way to
    record existing breakage as debt, forces its owners to either fix an
    unbounded backlog immediately or ignore a permanently red validator — and a
    check nobody can get to green stops being read at all.
    """

    def _repo_with_rot(self) -> Path:
        root = self.make_repo()
        self._doc(root, "[a](../guides/gone.md)")
        return root

    def test_a_baselined_file_reports_a_warning_not_an_error(self):
        root = self._repo_with_rot()
        (root / "docs/validator-link-baseline.txt").write_text("docs/specs/spec.md\n")
        errors, warnings = MODULE.validate_repo(root)
        self.assertEqual([e for e in errors if "broken relative link" in e], [])
        self.assertTrue(any("link-baseline" in w for w in warnings), warnings)

    def test_a_baselined_file_that_is_now_clean_must_be_removed(self):
        """The list only shrinks: a stale exemption is itself an error."""
        root = self._repo_with_rot()
        (root / "docs/guides/gone.md").write_text("---\nid: GUIDE-g\n---\n\n# G\n")
        (root / "docs/validator-link-baseline.txt").write_text("docs/specs/spec.md\n")
        errors, _warnings = MODULE.validate_repo(root)
        self.assertTrue(any("no longer has broken links" in e for e in errors), errors)

    def test_a_baseline_entry_for_a_missing_file_is_an_error(self):
        root = self._repo_with_rot()
        (root / "docs/validator-link-baseline.txt").write_text("docs/specs/absent.md\n")
        errors, _warnings = MODULE.validate_repo(root)
        self.assertTrue(any("does not exist" in e for e in errors), errors)

    def test_without_the_file_nothing_is_exempt(self):
        self.assertEqual(len(self._errors(self._repo_with_rot())), 1)

    def test_a_baselined_file_still_reports_a_newly_added_link(self):
        """File-level exemption would hide tomorrow's breakage as well as today's."""
        root = self.make_repo()
        self._doc(root, "[old](../guides/old.md)\n\n[new](../guides/new.md)")
        (root / "docs/validator-link-baseline.txt").write_text(
            "docs/specs/spec.md\t../guides/old.md\n"
        )
        errors = self._errors(root)
        self.assertEqual(len(errors), 1, errors)
        self.assertIn("../guides/new.md", errors[0])

    def test_a_target_scoped_baseline_entry_that_is_fixed_must_be_removed(self):
        root = self.make_repo()
        (root / "docs/guides/old.md").write_text("---\nid: GUIDE-h\n---\n\n# G\n")
        self._doc(root, "[old](../guides/old.md)")
        (root / "docs/validator-link-baseline.txt").write_text(
            "docs/specs/spec.md\t../guides/old.md\n"
        )
        errors, _warnings = MODULE.validate_repo(root)
        self.assertTrue(any("no longer broken" in e for e in errors), errors)


class HygieneChecksTest(ValidateRepoDocsV2Test):
    """Accumulation is red: a bloated index, an unarchived complete, a bad status."""

    def issue(self, root: Path, id_: str, status: str) -> Path:
        path = root / "docs/issues" / f"{id_}.md"
        path.write_text(
            f"""---
schema_version: 2
id: {id_}
status: {status}
created_at: 2026-07-19
updated_at: 2026-07-19
branch: {id_}
guide_impact: none
guide_impact_reason: docs only
related_guides: []
---

# {id_}

## Acceptance

- verify: machine — true
"""
        )
        return path

    def test_index_over_size_ceiling_is_an_error(self):
        root = self.make_repo()
        index = root / "docs/00_index.md"
        filler = "".join(f"- [i{n}](issues/i{n}.md) — x\n" for n in range(2000))
        index.write_text(index.read_text() + filler)
        self.assertGreater(index.stat().st_size, MODULE.INDEX_MAX_BYTES)
        errors, _ = MODULE.validate_repo(root)
        self.assertTrue(any("00_index.md" in e and "KB" in e for e in errors), errors)

    def test_index_at_ceiling_passes(self):
        root = self.make_repo()
        index = root / "docs/00_index.md"
        base = index.read_text()
        pad = "- [a](issues/a.md) — " + "x" * 100 + "\n"
        content = base
        while len((content + pad).encode()) <= MODULE.INDEX_MAX_BYTES:
            content += pad
        index.write_text(content)
        errors, _ = MODULE.validate_repo(root)
        self.assertFalse(any("KB" in e for e in errors), errors)

    def test_index_near_ceiling_warns_before_it_turns_red(self):
        # 2026-09-22: an index sat at 32,688 of 32,768 bytes and every check was
        # silent, so the next row anyone added turned the default branch red.
        # Being 80 bytes from the ceiling must be visible before that happens.
        root = self.make_repo()
        index = root / "docs/00_index.md"
        pad = "- [a](issues/a.md) — " + "x" * 100 + "\n"
        content = index.read_text()
        while len((content + pad).encode()) <= MODULE.INDEX_TARGET_BYTES:
            content += pad
        while len((content + pad).encode()) <= MODULE.INDEX_MAX_BYTES:
            content += pad
        index.write_text(content)
        size = index.stat().st_size
        self.assertGreater(size, MODULE.INDEX_TARGET_BYTES)
        self.assertLessEqual(size, MODULE.INDEX_MAX_BYTES)
        errors, warnings = MODULE.validate_repo(root)
        self.assertFalse(any("ceiling" in e for e in errors), errors)
        self.assertTrue(
            any("00_index.md" in w and "from the" in w and "ceiling" in w for w in warnings),
            warnings,
        )

    def test_index_comfortably_under_target_is_silent(self):
        root = self.make_repo()
        errors, warnings = MODULE.validate_repo(root)
        self.assertFalse(any("ceiling" in w for w in warnings), warnings)

    def test_index_long_line_is_an_error_and_prose_ratio_is_a_warning(self):
        root = self.make_repo()
        index = root / "docs/00_index.md"
        index.write_text(index.read_text() + "\n## Active Issues\n\n- [a](issues/a.md) — " + "y" * 600 + "\n"
                         + "".join(f"prose {n}\n" for n in range(10)))
        errors, warnings = MODULE.validate_repo(root)
        self.assertTrue(any("00_index.md" in e and "chars" in e for e in errors), errors)
        self.assertTrue(any("00_index.md" in w and "routing" in w for w in warnings), warnings)

    def test_index_checks_can_be_baselined(self):
        root = self.make_repo()
        index = root / "docs/00_index.md"
        index.write_text(index.read_text() + "- [a](issues/a.md) — " + "y" * 600 + "\n")
        (root / "docs/validator-baseline.txt").write_text("docs/00_index.md\n")
        errors, warnings = MODULE.validate_repo(root)
        self.assertFalse(any("chars" in e for e in errors), errors)
        self.assertTrue(any("still exempt" in w for w in warnings), warnings)

    def test_standalone_issue_status_enum(self):
        root = self.make_repo()
        self.issue(root, "ISSUE-20260719-ok", "active")
        self.issue(root, "ISSUE-20260719-bad", "resolved")
        errors, _ = MODULE.validate_repo(root)
        bad = [e for e in errors if "status must be" in e]
        self.assertEqual(len(bad), 1, errors)
        self.assertIn("ISSUE-20260719-bad", bad[0])

    def test_complete_issue_outside_archive_is_an_error(self):
        root = self.make_repo()
        self.issue(root, "ISSUE-20260719-done", "complete")
        errors, _ = MODULE.validate_repo(root)
        self.assertTrue(any("complete but not archived" in e for e in errors), errors)

    def test_guide_without_front_matter_is_an_error(self):
        root = self.make_repo()
        (root / "docs/guides/bare.md").write_text("# Bare\n")
        errors, _ = MODULE.validate_repo(root)
        self.assertTrue(any("guides/bare.md" in e and "front matter" in e for e in errors), errors)


class HandoffChecksTest(HygieneChecksTest):
    def worked(self, path: Path) -> None:
        path.write_text(path.read_text().replace("updated_at: 2026-07-19", "updated_at: 2026-07-25"))

    def test_fresh_issue_without_next_actions_is_no_longer_exempt(self):
        """作りたてでも Next Actions 空なら赤。免除は 2026-09-21 に廃止した。

        免除の条件 `updated_at == created_at` は人手で書き換える値で、更新を
        忘れた作業単位は着手済みでも永久に免除され続けた（実測: 477 件中 56 件・
        13 リポジトリ・2 週間以上）。create_issue.py が --next-action を必須に
        したので、生成物は最初から次の一手を持ち、免除が要らなくなった。
        """
        root = self.make_repo()
        path = self.issue(root, "ISSUE-20260719-fresh", "active")
        path.write_text(path.read_text() + "\n## Next Actions\n\n## Notes\n")
        errors, _ = MODULE.validate_repo(root)
        self.assertTrue(any("Next Actions" in e for e in errors), errors)

    def test_active_issue_with_empty_next_actions_is_an_error(self):
        root = self.make_repo()
        path = self.issue(root, "ISSUE-20260719-blank", "active")
        path.write_text(path.read_text() + "\n## Current Status\n\nworking\n\n## Next Actions\n\n## Notes\n")
        self.worked(path)
        errors, _ = MODULE.validate_repo(root)
        self.assertTrue(any("Next Actions" in e and "blank" in e for e in errors), errors)

    def test_active_issue_with_next_actions_passes(self):
        root = self.make_repo()
        path = self.issue(root, "ISSUE-20260719-ok", "active")
        path.write_text(path.read_text() + "\n## Next Actions\n\n- run the thing\n")
        errors, _ = MODULE.validate_repo(root)
        self.assertFalse(any("Next Actions" in e for e in errors), errors)

    def test_blocked_issue_without_next_actions_is_fine_but_complete_is_not_checked(self):
        root = self.make_repo()
        path = self.issue(root, "ISSUE-20260719-blk", "blocked")
        path.write_text(path.read_text() + "\n## Next Actions\n\n## Notes\n")
        self.worked(path)
        errors, _ = MODULE.validate_repo(root)
        self.assertTrue(any("Next Actions" in e for e in errors), errors)


class ReviewOverdueTest(ValidateRepoDocsV2Test):
    def test_never_reviewed_repo_gets_a_warning_and_a_recent_review_silences_it(self):
        root = self.make_repo()
        _errors, warnings = MODULE.validate_repo(root)
        self.assertTrue(any("docs review" in w for w in warnings), warnings)
        (root / "docs/log").mkdir()
        import datetime
        recent = datetime.date.today().strftime("%Y%m%d")
        (root / "docs/log" / f"review-{recent}.md").write_text("---\nupdated_at: x\nkind: review\n---\n# r\n")
        _errors, warnings = MODULE.validate_repo(root)
        self.assertFalse(any("docs review" in w for w in warnings), warnings)

    def test_review_older_than_fourteen_days_warns_and_thirteen_does_not(self):
        import datetime
        self.assertEqual(MODULE.REVIEW_EVERY_DAYS, 14)
        for days, expect in ((15, True), (13, False)):
            root = self.make_repo()
            (root / "docs/log").mkdir(exist_ok=True)
            stamp = (datetime.date.today() - datetime.timedelta(days=days)).strftime("%Y%m%d")
            (root / "docs/log" / f"review-{stamp}.md").write_text("---\nupdated_at: x\nkind: review\n---\n# r\n")
            _e, warnings = MODULE.validate_repo(root)
            self.assertEqual(any("docs review" in w for w in warnings), expect, (days, warnings))


class SnapshotAndStatusWordTest(HygieneChecksTest):
    def test_current_status_without_as_of_warns_and_with_it_does_not(self):
        root = self.make_repo()
        path = self.issue(root, "ISSUE-20260719-snap", "active")
        path.write_text(path.read_text().replace("updated_at: 2026-07-19", "updated_at: 2026-07-25")
                        + "\n## Current Status\n\nworking on it\n\n## Next Actions\n\n- next\n")
        _e, warnings = MODULE.validate_repo(root)
        self.assertTrue(any("as of YYYY-MM-DD" in w and "snap" in w for w in warnings), warnings)
        path.write_text(path.read_text().replace("working on it", "as of 2026-07-25 — half done"))
        _e, warnings = MODULE.validate_repo(root)
        self.assertFalse(any("as of YYYY-MM-DD" in w for w in warnings), warnings)

    def test_index_row_with_status_word_warns(self):
        root = self.make_repo()
        index = root / "docs/00_index.md"
        index.write_text(index.read_text() + "\n## Active Issues\n\n- [a](issues/a.md) — 実装済み、残りは merge\n")
        _e, warnings = MODULE.validate_repo(root)
        self.assertTrue(any("status words" in w for w in warnings), warnings)


class OversizedDocWarningTest(ValidateRepoDocsV2Test):
    def test_guide_over_soft_max_warns(self):
        root = self.make_repo()
        (root / "docs/guides/big.md").write_text("---\nupdated_at: 2026-09-01\n---\n# B\n" + "y" * 40000)
        _e, warnings = MODULE.validate_repo(root)
        self.assertTrue(any("read whole" in w and "big.md" in w for w in warnings), warnings)


class SpecPlacementTest(ValidateRepoDocsV2Test):
    """spec の見出しが work unit の持ち分を持っていないか（ADR-20260922・seedion）。

    判定基準は「何が起きたらこの文が間違いになるか」。作業が完了したら間違いになる文
    （受入条件・人間ゲート・既存への影響・レビュー結果）は work unit の持ち分である。
    """

    def _spec(self, root: Path, body: str, name: str = "x.md") -> None:
        (root / "docs/specs" / name).write_text(
            "---\nid: SPEC-x\nstatus: active\nupdated_at: 2026-09-22\n---\n\n# S\n\n" + body
        )

    def _placement_errors(self, root: Path) -> list[str]:
        errors, _warnings = MODULE.validate_repo(root)
        return [e for e in errors if "spec に置けない見出し" in e]

    def test_english_work_unit_heading_is_an_error(self):
        root = self.make_repo()
        self._spec(root, "## Acceptance Criteria\n\n- done\n")
        self.assertEqual(len(self._placement_errors(root)), 1, self._placement_errors(root))

    def test_japanese_synonym_is_an_error(self):
        """英語だけを見る実装で 29KB のうち半分近くを見落とした。日本語を必ず見る。"""
        root = self.make_repo()
        self._spec(root, "## 受入条件\n\n1. テストがある\n")
        self.assertEqual(len(self._placement_errors(root)), 1, self._placement_errors(root))

    def test_implementation_status_in_heading_is_an_error(self):
        root = self.make_repo()
        self._spec(root, "## 処理パイプライン（実装完了）\n\n1. 保存\n")
        self.assertEqual(len(self._placement_errors(root)), 1, self._placement_errors(root))

    def test_ordinary_spec_heading_is_clean(self):
        """常に赤い検査にしない——普通の spec が通ることを固定する。"""
        root = self.make_repo()
        self._spec(root, "## Requirements\n\n- 現在形の規則\n\n## Design Direction\n\n- 方向\n")
        self.assertEqual(self._placement_errors(root), [])

    def test_heading_inside_a_fenced_block_is_not_a_heading(self):
        root = self.make_repo()
        self._spec(root, "## Requirements\n\n```text\n## Acceptance Criteria\n```\n")
        self.assertEqual(self._placement_errors(root), [])

    def test_baseline_exempts_one_entry_only(self):
        root = self.make_repo()
        self._spec(root, "## Acceptance Criteria\n\n- a\n")
        self._spec(root, "## レビュー結果\n\n- b\n", name="y.md")
        (root / "docs/validator-placement-baseline.txt").write_text(
            "docs/specs/x.md\tAcceptance Criteria\n"
        )
        remaining = self._placement_errors(root)
        self.assertEqual(len(remaining), 1, remaining)
        self.assertIn("y.md", remaining[0])

    def test_baseline_entry_that_is_resolved_is_an_error(self):
        """リストは縮むだけ。直したのに行を残すと別の赤になる。"""
        root = self.make_repo()
        self._spec(root, "## Requirements\n\n- ok\n")
        (root / "docs/validator-placement-baseline.txt").write_text(
            "docs/specs/x.md\tAcceptance Criteria\n"
        )
        errors, _warnings = MODULE.validate_repo(root)
        self.assertTrue(
            any("既に解決している" in e for e in errors), errors
        )


class CheckCoverageTest(ValidateRepoDocsV2Test):
    """検査が『何件を検査し、何件を分岐で外したか』を常に報告することを固定する。

    2026-09-20 の実測: validator は 477 件中 56 件の作業単位を条件式で飛ばしていたが、
    飛ばしたことをどこにも出していなかった。バグは検出できなかったのではなく
    報告されなかった。この 1 行があれば初日に見えていた。
    根拠: SPEC-justified-nonconformance F4 / WS-20260921 ISSUE-03。
    """

    def _issue(self, root, id_, status, updated=None):
        path = root / "docs/issues" / f"{id_}.md"
        path.write_text(
            f"---\nschema_version: 2\nid: {id_}\nstatus: {status}\n"
            f"created_at: 2026-07-19\nupdated_at: {updated or '2026-07-19'}\n"
            f"branch: {id_}\nguide_impact: none\nguide_impact_reason: docs only\n"
            f"related_guides: []\n---\n\n# {id_}\n\n## Acceptance\n\n"
            "- verify: machine — true\n\n## Current Status\n\n"
            "as of 2026-07-19 — 未着手\n\n## Next Actions\n"
        )
        return path

    def test_coverage_is_reported_for_the_next_actions_check(self):
        root = self.make_repo()
        self._issue(root, "ISSUE-20260719-one", "pending", updated="2026-07-25")
        MODULE.validate_repo(root)
        cov = getattr(MODULE, "LAST_COVERAGE", None)
        self.assertIsNotNone(cov, "validate_repo がカバレッジを公開していない")
        self.assertIn("next_actions", cov, cov)
        # 対象 0 件を黙って合格にしない。
        self.assertGreater(cov["next_actions"]["total"], 0, cov)

    def test_no_work_unit_is_silently_skipped(self):
        """分岐で検査から外れた作業単位が 1 件でもあれば赤。

        いま赤い: updated_at == created_at の免除が生きているため。
        ISSUE-04（免除の廃止）で緑になる。誰かが新しい分岐を足しても赤に戻る。
        """
        root = self.make_repo()
        # 作りたて（updated_at == created_at）＝現行の免除に当たる形。
        self._issue(root, "ISSUE-20260719-fresh", "pending")
        MODULE.validate_repo(root)
        cov = getattr(MODULE, "LAST_COVERAGE", {}).get("next_actions", {})
        self.assertEqual(
            cov.get("skipped"), 0,
            f"分岐で検査から外れた作業単位がある: {cov}",
        )


class NextActionRequiredTest(ValidateRepoDocsV2Test):
    """作業単位は生まれた時点で次の一手を持つ。

    `Next Actions` 空の検査は `updated_at == created_at` を免除していたが、
    その条件は人手で書き換える値なので、更新を忘れた作業単位は着手済みでも
    永久に免除され続けた。実測 2026-09-20: 477 件中 56 件が該当し、13 リポジトリに
    またがって 2 週間以上赤を出さずに残った。

    免除に期限を付けるのではなく廃止する。生成物が必ず次の一手を持てば、
    免除そのものが要らなくなり、時刻にも git にも依存しない。
    根拠: SPEC-justified-nonconformance / WS-20260921 ISSUE-04。
    """

    def test_create_issue_refuses_without_a_next_action(self):
        root = self.make_repo()
        script = Path(__file__).resolve().parents[1] / "create_issue.py"
        result = subprocess.run(
            [sys.executable, str(script), "no-next-step",
             "--guide", "GUIDE-example",
             "--verify-machine", "true",
             "--repo", str(root)],
            capture_output=True, text=True,
        )
        self.assertNotEqual(result.returncode, 0, result.stdout)
        self.assertIn("--next-action", result.stderr)

    def test_generated_issue_validates_without_a_dummy_step(self):
        root = self.make_repo()
        script = Path(__file__).resolve().parents[1] / "create_issue.py"
        result = subprocess.run(
            [sys.executable, str(script), "with-next-step",
             "--standalone", "--priority", "medium", "--due", "2099-12-31",
             "--guide", "GUIDE-example",
             "--verify-machine", "true",
             "--next-action", "実装先の scan_local_info_stream を読む",
             "--repo", str(root), "--date", "20260921"],
            capture_output=True, text=True,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        made = root / "docs/issues/ISSUE-20260921-with-next-step.md"
        self.assertTrue(made.is_file())
        self.assertIn("実装先の scan_local_info_stream を読む", made.read_text())
        errors, _w = MODULE.validate_repo(root)
        self.assertFalse(
            [e for e in errors if "Next Actions" in e],
            f"生成直後の issue が Next Actions の検査に落ちる: {errors}",
        )

    def test_the_exemption_is_gone(self):
        """作りたて（updated_at == created_at）でも Next Actions 空なら赤。"""
        root = self.make_repo()
        path = root / "docs/issues/ISSUE-20260719-fresh-empty.md"
        path.write_text(
            "---\nschema_version: 2\nid: ISSUE-20260719-fresh-empty\nstatus: pending\n"
            "created_at: 2026-07-19\nupdated_at: 2026-07-19\nbranch: b\n"
            "guide_impact: none\nguide_impact_reason: docs only\nrelated_guides: []\n---\n\n"
            "# fresh\n\n## Acceptance\n\n- verify: machine — true\n\n"
            "## Current Status\n\nas of 2026-07-19 — 未着手\n\n## Next Actions\n"
        )
        errors, _w = MODULE.validate_repo(root)
        self.assertTrue(
            any("Next Actions" in e and "fresh-empty" in e for e in errors),
            f"免除が残っている: {errors}",
        )


class IndexFrontMatterFenceTest(ValidateRepoDocsV2Test):
    def test_index_without_opening_fence_is_an_error(self):
        # No opening --- means there is no front matter at all: a broken index, not a
        # missing optional key. As a warning it let docs-check pass with the index broken.
        root = self.make_repo()
        (root / "docs/00_index.md").write_text("updated_at: 2026-07-19\ncurrent_focus: []\n---\n\n# 00 Index\n")
        errors, _w = MODULE.validate_repo(root)
        self.assertTrue(any("00_index.md" in e and "front matter" in e for e in errors), errors)

    def test_index_with_empty_front_matter_stays_a_warning(self):
        root = self.make_repo()
        (root / "docs/00_index.md").write_text("---\ncurrent_focus: []\n---\n\n# 00 Index\n")
        errors, warnings = MODULE.validate_repo(root)
        self.assertFalse(any("00_index.md" in e for e in errors), errors)
        self.assertTrue(any("00_index.md" in w and "updated_at" in w for w in warnings), warnings)
