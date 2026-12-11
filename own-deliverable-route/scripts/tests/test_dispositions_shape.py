"""A malformed dispositions file is reported whole, with the expected shape, by every route script that reads one.

History (generic): the shape of the file was learned one error at a time. A bare list was rejected because it needs
{"schema": 1, "dispositions": [...]}; then a required field turned out to be missing; then another. Now each loader lists every problem
at once and prints the expected shape with an example. (The Jev stage's own file is covered in own-infoarch-author's tests.)
"""
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, node  # noqa: E402
from test_round9_audit_dispositions import audit, finding, setup  # noqa: E402

JUDGING = SCRIPTS / 'judging_lib.mjs'


def audit_with(tmp_path, raw):
    rep, page = setup(tmp_path, finding('F-1'))
    (tmp_path / 'audit-dispositions.json').write_text(raw if isinstance(raw, str) else json.dumps(raw, ensure_ascii=False), encoding='utf-8')
    rc, out, err = audit(rep, page)
    assert rc == 2, err
    return err


def finding_loader_error(tmp_path, raw):
    path = tmp_path / 'finding-dispositions.json'
    path.write_text(raw if isinstance(raw, str) else json.dumps(raw), encoding='utf-8')
    code = f'import {{ loadFindingDispositions }} from {json.dumps(JUDGING.as_uri())}; try {{ loadFindingDispositions({json.dumps(str(path))}); console.log("NO ERROR"); }} catch (e) {{ console.log(e.message); }}'
    rc, out, err = node('--input-type=module', '-e', code)
    assert rc == 0, err
    return out


# ---- audit-dispositions.json (required_runs.mjs audit-report) ----

def test_audit_a_bare_list_is_rejected_with_the_wrapper_and_the_entry_shape(tmp_path):
    err = audit_with(tmp_path, [{'rule': 'r', 'quote': 'q', 'state': 'accepted', 'reason': 'x'}])
    assert '配列だけ' in err and '"schema": 1' in err and '"dispositions"' in err
    for field in ('rule', 'quote', 'state', 'reason'):
        assert f'"{field}"' in err


def test_audit_every_problem_is_listed_at_once(tmp_path):
    err = audit_with(tmp_path, {'schema': 1, 'dispositions': [
        {'id': 'F-1', 'state': 'fixed', 'quote': 'q'},      # bad state, no rule
        {'state': 'accepted', 'rule': 'r'},                  # no quote
        'not an object',
    ]})
    for needle in ('F-1', 'fixed', 'rule', '2 件目', 'quote', '3 件目'):
        assert needle in err, f'{needle} missing from:\n{err}'
    assert err.count('\n  - ') >= 4 and '"dispositions"' in err


# ---- finding-dispositions.json (judging_lib.mjs loadFindingDispositions) ----

def test_findings_a_bare_list_is_rejected_with_the_wrapper_and_the_entry_shape(tmp_path):
    msg = finding_loader_error(tmp_path, [{'key': 'k', 'state': 'accepted', 'reason': 'x'}])
    assert '配列だけ' in msg and '"schema": 1' in msg
    for field in ('key', 'state', 'reason'):
        assert f'"{field}"' in msg


def test_findings_every_problem_is_listed_at_once(tmp_path):
    msg = finding_loader_error(tmp_path, {'schema': 1, 'dispositions': [{'key': 'a', 'state': 'fixed'}, {'state': 'accepted'}, 7]})
    for needle in ('fixed', '2 件目', 'key', '3 件目'):
        assert needle in msg, f'{needle} missing from:\n{msg}'
    assert msg.count('\n  - ') >= 3


def test_findings_a_good_file_still_loads(tmp_path):
    assert finding_loader_error(tmp_path, {'schema': 1, 'dispositions': [{'key': 'k', 'state': 'deferred', 'reason': 'x'}]}) .strip() == 'NO ERROR'
