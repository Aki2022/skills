"""The design ship gate reads `ux/judgments.json` and fails while it still holds stored text, naming the command that removes it.

The ledger is committed with the repository; a row that keeps the text of a page, source or document makes it uncommittable (the
repository's local-info check refuses a contact line inside it). A fully redacted ledger passes; a mixed one reports how many rows still
hold text. Every judgment here is invented."""
import copy
import json

import pytest

import layer_paths as lp
import judgment_ledger as jl
from test_core import approve_rows, check, project, write  # noqa: F401
from test_judgments import current_ledger, define_doc


def ready(project):
    """A design repository whose approved items are all judged: -> the judgment candidates the ledger has to cover."""
    root, _ = project
    define_doc(project)
    result = check(project)
    manifest = result['manifest']['web']
    approve_rows(project, [{'key': 'ds:web:item:dads-000001', 'value_hash': manifest['items']['dads-000001']['value_hash']},
                           {'key': 'ds:web:token:color.primary', 'value_hash': manifest['tokens']['color.primary']['value_hash']}])
    return result['judgment_candidates']


def store(project, ledger):
    write(lp.path(project[0], 'judgments'), ledger)


def test_ship_fails_while_the_ledger_holds_text_and_names_the_command(project):
    rows = ready(project)
    store(project, current_ledger(rows, [0.1] * len(rows)))
    result = check(project, ship=True)
    assert result['exit_code'] == 2, result
    message = next(e for e in result['errors'] if 'stored text' in e)
    assert f'ledger has {len(rows)} rows with stored text' in message and 'judgment_ledger.py redact' in message
    assert not lp.path(project[0], 'resolved', 'web.json').exists(), 'a blocked ship wrote its resolved output'


def test_ship_passes_with_a_fully_redacted_ledger(project):
    rows = ready(project)
    store(project, jl.redact_ledger(current_ledger(rows, [0.1] * len(rows))))
    result = check(project, ship=True)
    assert result['exit_code'] == 0, result
    assert not any('stored text' in e for e in result['errors'] + result['warnings'])


def test_a_mixed_ledger_reports_the_rows_that_still_hold_text(project):
    rows = ready(project)
    ledger = current_ledger(rows, [0.1] * len(rows))
    ledger['rows'] = [row if i < 1 else {**row, 'candidate': jl.redact_candidate(row['candidate'])} for i, row in enumerate(ledger['rows'])]
    assert jl.stored_text_rows(ledger) == 1
    store(project, ledger)
    result = check(project, ship=True)
    assert result['exit_code'] == 2
    assert any('ledger has 1 rows with stored text' in e for e in result['errors'])


def test_outside_a_ship_the_rows_are_a_warning_not_an_error(project):
    rows = ready(project)
    store(project, current_ledger(rows, [0.1] * len(rows)))
    result = check(project)
    assert not any('stored text' in e for e in result['errors'])
    assert any(f'ledger has {len(rows)} rows with stored text' in w and 'judgment_ledger.py redact' in w for w in result['warnings'])
