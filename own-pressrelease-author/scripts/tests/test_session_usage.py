import importlib.util
import json
from pathlib import Path
import pytest

SCRIPT = Path(__file__).resolve().parents[1] / 'trial_ledger.py'
spec = importlib.util.spec_from_file_location('ledger_usage', SCRIPT)
ledger = importlib.util.module_from_spec(spec)
spec.loader.exec_module(ledger)


def test_session_log_deduplicates_message_ids(tmp_path):
    path = tmp_path / 'session.jsonl'
    def row(mid, total):
        return json.dumps({'type': 'assistant', 'message': {'id': mid, 'usage': {'input_tokens': total, 'output_tokens': 2, 'cache_read_input_tokens': 3, 'cache_creation_input_tokens': 4}}})
    path.write_text('\n'.join([row('a', 1), row('a', 1), row('b', 2)]))
    assert ledger.read_usage_log(path) == 21


def test_session_log_missing_or_malformed_is_not_zero(tmp_path):
    with pytest.raises(ValueError): ledger.read_usage_log(tmp_path / 'missing')
    p = tmp_path / 'bad.jsonl'
    p.write_text('{bad\n')
    with pytest.raises(ValueError): ledger.read_usage_log(p)
