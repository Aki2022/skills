#!/usr/bin/env python3
"""A draft spec made from own-spec-grill's template must pass own-doc-update's validator.

The validator (`validate_repo_docs.py`) forbids work-unit headings in `docs/specs/`
(`PLACEMENT_FORBIDDEN_IN_SPEC`). If the template scaffolds such a heading, every
draft the skill creates is red on the first `docs-check`.
"""

import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

SKILLS = Path(__file__).resolve().parents[3]
TEMPLATE = SKILLS / "own-spec-grill" / "references" / "spec.template.md"
INIT = SKILLS / "own-doc-update" / "scripts" / "init_repo_docs.py"
VALIDATE = SKILLS / "own-doc-update" / "scripts" / "validate_repo_docs.py"

PLACEMENT_MARKER = "spec に置けない見出し"
SPEC_REL = Path("docs") / "specs" / "SPEC-template-check.md"


def fill(template_text: str) -> str:
    """Fill the placeholders a user fills when starting a draft."""
    return (
        template_text.replace("id: SPEC-short-slug", "id: SPEC-template-check")
        .replace("created_at: YYYY-MM-DD", "created_at: 2026-12-01")
        .replace("updated_at: YYYY-MM-DD", "updated_at: 2026-12-01")
    )


def run(args, cwd):
    return subprocess.run(
        [sys.executable, *map(str, args)],
        cwd=cwd,
        capture_output=True,
        text=True,
    )


class TemplatePlacementTest(unittest.TestCase):
    def validate_spec(self, spec_text: str):
        with tempfile.TemporaryDirectory() as tmp:
            repo = Path(tmp)
            init = run([INIT, repo], cwd=repo)
            self.assertEqual(init.returncode, 0, init.stdout + init.stderr)
            spec = repo / SPEC_REL
            spec.write_text(spec_text, encoding="utf-8")
            return run([VALIDATE, repo], cwd=repo)

    def test_draft_from_template_passes_validator(self):
        result = self.validate_spec(fill(TEMPLATE.read_text(encoding="utf-8")))
        output = result.stdout + result.stderr
        self.assertNotIn(PLACEMENT_MARKER, output)
        self.assertEqual(result.returncode, 0, output)

    def test_template_is_a_draft(self):
        self.assertIn("status: draft", TEMPLATE.read_text(encoding="utf-8"))

    def test_check_bites_on_forbidden_heading(self):
        # Guard against a vacuous green: a forbidden heading must turn the same run red.
        text = fill(TEMPLATE.read_text(encoding="utf-8")) + "\n## Acceptance Criteria\n"
        result = self.validate_spec(text)
        output = result.stdout + result.stderr
        self.assertNotEqual(result.returncode, 0, output)
        self.assertIn(PLACEMENT_MARKER, output)


if __name__ == "__main__":
    unittest.main()
