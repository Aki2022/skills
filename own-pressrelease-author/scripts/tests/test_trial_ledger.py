import importlib.util
from pathlib import Path
import pytest

spec = importlib.util.spec_from_file_location('ledger', Path(__file__).parents[2] / 'scripts' / 'trial_ledger.py')
ledger = importlib.util.module_from_spec(spec)
spec.loader.exec_module(ledger)

def test_budget_rejects_twenty_fifth_and_counts_resumes(tmp_path):
    path = tmp_path / 'ledger.json'
    for n in range(24):
        ledger.update(path, 'launch', str(n))
        ledger.update(path, 'usage', str(n), 0)
    ledger.update(path, 'resume', '0')
    ledger.update(path, 'usage', '0', 123)
    with pytest.raises(RuntimeError): ledger.update(path, 'launch', '25')
    import json
    value = json.loads(path.read_text())
    assert value['runs'] == 24 and value['tokens'] == 123


def test_unknown_usage_prevents_future_launches(tmp_path):
    path = tmp_path / 'ledger.json'
    ledger.update(path, 'launch', 'interrupted')
    ledger.update(path, 'usage', 'interrupted', 154662)
    ledger.update(path, 'unknown', 'interrupted')
    with pytest.raises(RuntimeError, match='未確定'):
        ledger.update(path, 'launch', 'next')
    with pytest.raises(RuntimeError, match='未確定'):
        ledger.update(path, 'resume', 'interrupted')


def test_next_launch_reserves_tokens(tmp_path):
    path = tmp_path / 'ledger.json'
    ledger.update(path, 'launch', 'first')
    ledger.update(path, 'usage', 'first', 8_700_001)
    with pytest.raises(RuntimeError, match='トークン上限'):
        ledger.update(path, 'launch', 'next')


def test_inflight_reservations_prevent_overspend(tmp_path):
    path = tmp_path / 'ledger.json'
    ledger.update(path, 'launch', 'first')
    ledger.update(path, 'usage', 'first', 7_500_000)
    ledger.update(path, 'resume', 'first')
    with pytest.raises(RuntimeError, match='トークン上限'):
        ledger.update(path, 'launch', 'reporter')


def test_unknown_can_be_resolved_with_documented_reserve(tmp_path):
    path = tmp_path / 'ledger.json'
    ledger.update(path, 'launch', 'case')
    ledger.update(path, 'unknown', 'case')
    ledger.update(path, 'resolve_unknown', 'case', {'reserve': 200000, 'note': 'session log reviewed'})
    import json
    state = json.loads(path.read_text())
    assert state['tokens'] == 200000 and not state['unknown_usage']
    assert state['events'][-1]['note'] == 'session log reviewed'


def test_cumulative_session_log_is_not_double_counted(tmp_path):
    path = tmp_path / 'ledger.json'
    session = '00000000-0000-0000-0000-000000000001'
    ledger.update(path, 'launch', 'main')
    ledger.update(path, 'session_id', 'main', session)
    ledger.update(path, 'session_usage', 'main', {'session_id': session, 'tokens': 100})
    ledger.update(path, 'resume', 'main')
    ledger.update(path, 'session_usage', 'main', {'session_id': session, 'tokens': 150})
    import json
    state = json.loads(path.read_text())
    assert state['tokens'] == 150 and state['session_ids']['main'] == session
    assert state['pending'] == {}
