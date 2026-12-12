import importlib.util
from pathlib import Path
import pytest

spec = importlib.util.spec_from_file_location('ledger', Path(__file__).parents[2] / 'scripts' / 'trial_ledger.py')
ledger = importlib.util.module_from_spec(spec)
spec.loader.exec_module(ledger)

def test_budget_rejects_thirteenth_and_counts_resumes(tmp_path):
    path = tmp_path / 'ledger.json'
    for n in range(12): ledger.update(path, 'launch', str(n))
    ledger.update(path, 'resume', '0')
    ledger.update(path, 'usage', '0', 123)
    with pytest.raises(RuntimeError): ledger.update(path, 'launch', '13')
    import json
    value = json.loads(path.read_text())
    assert value['runs'] == 12 and value['tokens'] == 123
