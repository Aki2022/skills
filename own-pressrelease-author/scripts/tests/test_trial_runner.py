import importlib.util
import json
from pathlib import Path
from types import SimpleNamespace

TRIAL = Path(__file__).resolve().parents[2] / 'tests' / 'trial'


def load(monkeypatch):
    monkeypatch.syspath_prepend(str(TRIAL))
    spec = importlib.util.spec_from_file_location('run_trial', TRIAL / 'run_trial.py')
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_answers_follow_observed_turns_and_usage(monkeypatch, tmp_path):
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'OUTPUT', tmp_path / 'output')
    responses = iter(['発表とN1について確認させてください', 'テーマの候補から案を選んでください', 'FACTBOOK と原稿をご確認の上、承認してください', '承認を記録しました'])
    prompts = []
    def fake(command, *, input, cwd, env, text, capture_output, timeout):
        prompts.append(input)
        assert Path(env['PRESSRELEASE_TRIAL_LEDGER']).is_file()
        assert 'WebFetch,WebSearch' in command
        return SimpleNamespace(returncode=0, stderr='', stdout=json.dumps({'result': next(responses), 'session_id': 's', 'usage': {'input_tokens': 1, 'output_tokens': 2}}))
    monkeypatch.setattr(m.subprocess, 'run', fake)
    m.run_case(1)
    trace = json.loads((m.OUTPUT / 'case-1/trace.json').read_text())
    assert [turn['kind'] for turn in trace['turns']] == ['intake', 'choice', 'final']
    ledger = json.loads((m.OUTPUT / 'ledger.json').read_text())
    assert ledger['runs'] == 1 and ledger['tokens'] == 12
    assert len(prompts) == 4 and '表の最初の案' in prompts[2]
    assert '表の最初の案' not in prompts[0]


def test_classification_does_not_assign_unknown():
    import sys
    sys.path.insert(0, str(TRIAL))
    try:
        spec = importlib.util.spec_from_file_location('run_trial_unknown', TRIAL / 'run_trial.py')
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        assert m.classify('準備しました。') == 'unknown'
    finally:
        sys.path.remove(str(TRIAL))
