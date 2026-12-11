"""The dispositions file of the Jev stage (jev-dispositions.json): a malformed file is reported whole, with the expected shape.

Before, the shape was learned one error at a time: a bare list was rejected (it needs {"schema": 1, "dispositions": [...]}), and only
then did `title` turn out to be required. Now every problem is listed at once, together with the expected shape and an example.
"""
import json
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))

import claim_judge as cj  # noqa: E402

GOOD = {'id': 'jev:claim-overclaim:lp/c-1/abcd1234', 'title': '14日間は無料で試せます', 'state': 'accepted', 'reason': '原文にある', 'bound_sha256': 'f' * 64}


def write(tmp_path, doc, raw=None):
    p = tmp_path / 'jev-dispositions.json'
    p.write_text(raw if raw is not None else json.dumps(doc, ensure_ascii=False), encoding='utf-8')
    return p


def problems_of(tmp_path, doc, raw=None):
    with pytest.raises(cj.NotRun) as exc:
        cj.read_dispositions(write(tmp_path, doc, raw))
    return str(exc.value)


def test_a_good_file_loads(tmp_path):
    assert list(cj.read_dispositions(write(tmp_path, {'schema': 1, 'dispositions': [GOOD]}))) == [GOOD['id']]


def test_a_bare_list_is_rejected_with_the_wrapper_and_the_whole_entry_shape(tmp_path):
    msg = problems_of(tmp_path, [GOOD])
    assert '配列だけ' in msg and '"schema": 1' in msg and '"dispositions"' in msg
    for field in ('id', 'title', 'state', 'reason', 'bound_sha256'):
        assert f'"{field}"' in msg, f'the expected shape must name {field}'


def test_every_problem_is_listed_at_once_not_the_first_only(tmp_path):
    doc = {'schema': 1, 'dispositions': [
        {'id': 'a', 'state': 'fixed', 'reason': 'r'},            # bad state AND no title
        {'title': 't', 'state': 'accepted', 'reason': 'r'},      # no id
        'not an object',
        {**GOOD, 'id': 'dup'}, {**GOOD, 'id': 'dup'},            # an id twice: the later one would silently replace the earlier
    ]}
    msg = problems_of(tmp_path, doc)
    for needle in ('1 件目', 'fixed', 'title', '2 件目', '3 件目', 'dup'):
        assert needle in msg, f'{needle} missing from:\n{msg}'
    assert msg.count('\n  - ') >= 5 and '"bound_sha256"' in msg


def test_a_wrong_schema_and_a_non_list_are_both_reported(tmp_path):
    msg = problems_of(tmp_path, {'schema': 2, 'dispositions': {}})
    assert 'schema' in msg and 'dispositions' in msg and msg.count('\n  - ') == 2


def test_a_file_that_is_not_json_still_shows_the_expected_shape(tmp_path):
    msg = problems_of(tmp_path, None, raw='{"schema": 1,')
    assert 'JSON' in msg and '"dispositions"' in msg and '"state"' in msg


def test_a_record_without_a_reason_or_hash_still_loads_and_leaves_its_flag_open(tmp_path):
    """Unchanged: such a record is not a malformed file, it just does not release the flag (the flag's `why` says so)."""
    loose = {k: v for k, v in GOOD.items() if k not in ('reason', 'bound_sha256')}
    assert list(cj.read_dispositions(write(tmp_path, {'schema': 1, 'dispositions': [loose]}))) == [GOOD['id']]
