"""The ship gate that reads `ux/judgments.json` fails while the ledger still holds stored page text, and names the command that fixes it.

A ledger with text in it cannot be committed (the repository's local-info check refuses a contact line inside it), so shipping on top
of one is shipping a defect: a blocked ship is the safe side. A fully redacted ledger passes, and a mixed ledger reports the number of
rows that still hold text. Every judgment here is invented."""
import copy
import json
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))

import judge  # noqa: E402
from test_judge import DATE, candidates, jl, layer_paths, repo, write_ledger  # noqa: E402,F401


def rows_of(repo):
    _, _, rows = candidates(repo)
    assert rows
    return rows


def text_ledger(repo, score=0.0):
    return write_ledger(repo, [{'candidate': r, 'score': score} for r in rows_of(repo)])


def redacted_ledger(repo, score=0.0):
    return write_ledger(repo, [{'candidate': jl.redact_candidate(r), 'score': score} for r in rows_of(repo)])


def codes(report, level):
    return [f for f in report.findings if f.level == level and f.code == 'IA_JUDGE_LEDGER_TEXT']


def test_a_ship_fails_while_the_ledger_holds_text_and_names_the_command(repo):
    n = len(text_ledger(repo)['rows'])
    report, _, _ = judge.run(repo, DATE, ship=True)
    fails = codes(report, 'fail')
    assert report.exit_code == 2 and len(fails) == 1, report.findings
    assert f'ledger has {n} rows with stored text' in fails[0].message
    assert 'judgment_ledger.py redact' in fails[0].message


def test_a_fully_redacted_ledger_passes_the_ship_gate(repo):
    redacted_ledger(repo)
    report, _, _ = judge.run(repo, DATE, ship=True)
    assert report.exit_code == 0 and not codes(report, 'fail') and not codes(report, 'info'), report.findings


def test_a_mixed_ledger_reports_the_number_of_rows_that_still_hold_text(repo):
    rows = rows_of(repo)
    keep = 1
    write_ledger(repo, [{'candidate': r if i < keep else jl.redact_candidate(r), 'score': 0.0} for i, r in enumerate(rows)])
    report, _, _ = judge.run(repo, DATE, ship=True)
    fails = codes(report, 'fail')
    assert report.exit_code == 2 and f'ledger has {keep} rows with stored text' in fails[0].message


def test_outside_a_ship_the_rows_are_reported_but_do_not_change_the_exit_code(repo):
    n = len(text_ledger(repo)['rows'])
    report, _, _ = judge.run(repo, DATE)
    notes = codes(report, 'info')
    assert report.exit_code == 0 and len(notes) == 1 and f'ledger has {n} rows with stored text' in notes[0].message
    assert 'judgment_ledger.py redact' in notes[0].message


def test_the_ship_stage_of_ia_asks_the_judge_gate_for_the_strict_form(repo):
    import ia_ship
    text_ledger(repo)
    report, _, _ = ia_ship.judge_stage_report(repo, DATE)    # the one call the ship path makes
    assert report.exit_code == 2 and codes(report, 'fail')
    redacted_ledger(repo)
    report, _, _ = ia_ship.judge_stage_report(repo, DATE)
    assert report.exit_code == 0
