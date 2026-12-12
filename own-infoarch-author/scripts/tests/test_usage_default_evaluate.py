"""evaluate's Jev acquisition uses the per-machine ledger by default (the conftest points JEV_USAGE_LEDGER at a temporary directory)."""
import json
import sys
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))

import evaluate  # noqa: E402
from test_evaluate import DATE, git_init, repo, responder  # noqa: E402,F401


def test_evaluate_acquire_defaults_to_the_machine_ledger(repo, tmp_path, monkeypatch):
    target = tmp_path / 'state/jev-usage.json'
    monkeypatch.setenv('JEV_USAGE_LEDGER', str(target))
    monkeypatch.setenv('TYPESAFE_API_KEY', 'test-key')
    git_init(repo)
    answers, calls = tmp_path / 'answers', []
    answers.mkdir()
    result = evaluate.run(repo, DATE, ['lp-municipal'], acquire={'limit': 500, 'answers_dir': answers, 'execute': True,
                                                                  '_transport': responder(calls)})
    assert calls and result['acquisition']['status'] == 'answered', result.get('acquisition')
    saved = json.loads(target.read_text(encoding='utf-8'))
    assert saved['attempted_judgments'] == sum(calls) and all('at' in b for b in saved['batches'])


def test_the_preview_creates_no_ledger(repo, tmp_path, monkeypatch):
    target = tmp_path / 'state/jev-usage.json'
    monkeypatch.setenv('JEV_USAGE_LEDGER', str(target))
    answers = tmp_path / 'answers'
    answers.mkdir()
    result = evaluate.run(repo, DATE, ['lp-municipal'], acquire={'limit': 5, 'answers_dir': answers, 'execute': False})
    assert result['acquisition']['status'] == 'dry-run' and not target.parent.exists()
