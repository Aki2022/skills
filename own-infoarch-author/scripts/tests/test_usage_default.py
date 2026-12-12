"""The Jev stage and its sibling tools use the per-machine, per-month budget by default, never a file inside the skills tree.

Every Jev answer is a transport double and every ledger sits in a temporary directory (the conftest points JEV_USAGE_LEDGER there).
"""
import datetime
import hashlib
import json
import subprocess
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))

import claim_judge as cj  # noqa: E402
import claim_precision as cp  # noqa: E402
from test_claim_judge import claim_set, item, repo, stub  # noqa: E402,F401
from test_claim_precision import PERFECT, write_key  # noqa: E402,F401
from test_claim_precision import stub as precision_stub  # noqa: E402

DESIGN = SCRIPTS.parents[1] / 'own-design-author'
sys.path.insert(0, str(DESIGN / 'scripts'))
import classify  # noqa: E402

OLD_LEDGER = DESIGN / 'catalog/classification-usage.json'


@pytest.fixture(autouse=True)
def key(monkeypatch):
    monkeypatch.setenv('TYPESAFE_API_KEY', 'test-key')


def now_stamp():
    return datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')


def test_claim_judge_defaults_to_the_machine_ledger_and_dates_the_batch(repo, tmp_path, monkeypatch):
    target = tmp_path / 'fresh-state/dir/jev-usage.json'
    monkeypatch.setenv('JEV_USAGE_LEDGER', str(target))
    old = hashlib.sha256(OLD_LEDGER.read_bytes()).hexdigest()
    calls = []
    r = cj.run(repo, claim_set(item()), execute=True, transport=stub(calls=calls, default=0.0))
    assert r['exit_code'] == 0 and calls, r
    saved = json.loads(target.read_text(encoding='utf-8'))
    assert saved['batches'] and all(b['at'][:7] == now_stamp()[:7] for b in saved['batches'])
    assert hashlib.sha256(OLD_LEDGER.read_bytes()).hexdigest() == old, 'the old in-tree ledger must not be written'


def test_claim_judge_stops_before_paying_when_this_month_is_full(repo, tmp_path, monkeypatch):
    target = tmp_path / 'state/jev-usage.json'
    target.parent.mkdir()
    cap = classify.monthly_cap()
    target.write_text(json.dumps({'schema_version': 1, 'attempted_judgments': cap, 'batches': [
        {'model': 'jev-1.13.0', 'questions': cap, 'status': 'succeeded', 'at': now_stamp()}]}), encoding='utf-8')
    monkeypatch.setenv('JEV_USAGE_LEDGER', str(target))
    r = cj.run(repo, claim_set(item()), execute=True, transport=lambda *a: pytest.fail('paid over the monthly cap'))
    assert r['exit_code'] == 2 and r['status'] == 'not-run' and 'budget-exceeded' in r['reason'], r


def test_last_months_full_ledger_does_not_block_this_month(repo, tmp_path, monkeypatch):
    target = tmp_path / 'state/jev-usage.json'
    target.parent.mkdir()
    cap = classify.monthly_cap()
    target.write_text(json.dumps({'schema_version': 1, 'attempted_judgments': cap, 'batches': [
        {'model': 'jev-1.13.0', 'questions': cap, 'status': 'succeeded', 'at': '2020-01-15T00:00:00Z'}]}), encoding='utf-8')
    monkeypatch.setenv('JEV_USAGE_LEDGER', str(target))
    calls = []
    r = cj.run(repo, claim_set(item()), execute=True, transport=stub(calls=calls, default=0.0))
    assert r['exit_code'] == 0 and calls, r


def test_claim_precision_defaults_to_the_machine_ledger(tmp_path, monkeypatch):
    target = tmp_path / 'state/jev-usage.json'
    monkeypatch.setenv('JEV_USAGE_LEDGER', str(target))
    old = hashlib.sha256(OLD_LEDGER.read_bytes()).hexdigest()
    calls = []
    out = cp.measure(write_key(tmp_path), execute=True, transport=precision_stub(PERFECT, calls))
    assert calls and target.is_file(), out
    assert hashlib.sha256(OLD_LEDGER.read_bytes()).hexdigest() == old


@pytest.mark.parametrize('script', ['claim_judge.py', 'claim_precision.py'])
def test_the_help_names_the_machine_ledger_not_a_file_in_the_skills_tree(script):
    out = subprocess.run([sys.executable, str(SCRIPTS / script), '--help'], capture_output=True, text=True, check=False).stdout
    assert 'classification-usage' not in out and 'JEV_USAGE_LEDGER' in out and 'machine' in out
