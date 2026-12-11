"""A long page is judged in steps, without raising the per-run ceiling and without ever passing on a partial result.

History (generic): a real page needed 381 uncached judgments (~598k of the 600k token ceiling). One more section would have stopped the
run with "run it in parts", and page mode had no way to split. Now, with --execute, a run judges up to the ceiling, records every answer
in the hash-keyed ledger, and stops as "partial: N of M judged" (exit 2, never a pass). A rerun asks only what the ledger still lacks.
Every Jev answer is a transport double; no test reaches the service.
"""
import json
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))

import claim_judge as cj  # noqa: E402
import judge  # noqa: E402
from test_claim_judge import claim_set, item, key, repo, run, source, stub, usage  # noqa: E402,F401


def page_of(n):
    """n claims, each with its own source and number: 3 judgments each (one per claim kind)."""
    return claim_set(*[item(f'{k} 件の事例があります', f'c-{k}', [source(f'事例は {k} 件あります。', f'docs/s{k}.md')]) for k in range(1, n + 1)])


def ceiling(monkeypatch, **over):
    cfg = cj.policy()
    monkeypatch.setattr(cj, 'policy', lambda: {**cfg, **over})
    return {**cfg, **over}


def asked(calls):
    return [q for batch in calls for q in batch]


def test_a_run_over_the_ceiling_judges_up_to_it_records_and_stops_as_partial(repo, tmp_path, monkeypatch):
    ceiling(monkeypatch, max_judgments_per_run=5)
    calls = []
    r = run(repo, tmp_path, page_of(4), transport=stub(calls=calls))        # 12 judgments, 5 per run
    assert r['exit_code'] == 2 and r['status'] == 'not-run' and r['flags'] == []
    assert 'partial: 5 of 12 judged' in r['reason'] and '走らせ直す' in r['reason']
    assert r['progress'] == {'judged': 5, 'total': 12, 'asked_now': 5, 'remaining': 7}
    assert len(asked(calls)) == 5 and len(judge.read_ledger(repo)['rows']) == 5


def test_each_rerun_asks_only_what_is_left_and_the_last_one_passes(repo, tmp_path, monkeypatch):
    ceiling(monkeypatch, max_judgments_per_run=5)
    calls, cs = [], page_of(4)
    steps = [run(repo, tmp_path, cs, transport=stub(calls=calls)) for _ in range(3)]
    assert [s['exit_code'] for s in steps] == [2, 2, 0]
    assert [s.get('progress', {}).get('judged') for s in steps[:2]] == [5, 10]
    assert steps[2]['status'] == 'clean' and steps[2]['budget']['pending'] == 2
    q = asked(calls)
    assert len(q) == 12 and len(set(q)) == 12, 'every judgment asked exactly once across the reruns'
    again = run(repo, tmp_path, cs, transport=lambda *a: pytest.fail('a finished page asked again'))
    assert again['exit_code'] == 0 and again['budget']['pending'] == 0


def test_a_partial_result_is_never_a_pass_even_when_everything_judged_so_far_is_low(repo, tmp_path, monkeypatch):
    ceiling(monkeypatch, max_judgments_per_run=5)
    r = run(repo, tmp_path, page_of(4), transport=stub(default=0.0))
    assert r['exit_code'] != 0 and r['status'] != 'clean'


def test_the_ceiling_is_never_exceeded_in_a_step_judgments_or_tokens(repo, tmp_path, monkeypatch):
    cfg, cs = cj.policy(), page_of(4)
    jl = judge._jl()
    rows = [c for c, _ in cj.candidates(cs['items'], cs['scope'], jl, jl.load_policy(), cfg)]
    per_row = cj._estimate(rows[:1], cfg)
    limit = int(per_row * 4.5)                                          # about 4 judgments fit in a step
    ceiling(monkeypatch, max_input_tokens_per_run=limit)
    calls, steps = [], []
    for _ in range(6):                                                  # bounded: a step that makes no progress must fail the test, not hang it
        r = run(repo, tmp_path, cs, transport=stub(calls=calls))
        steps.append(r)
        if r['exit_code'] != 2:
            break
    assert steps[-1]['exit_code'] == 0 and len(steps) >= 3
    assert all(r['budget']['est_input_tokens_this_run'] <= limit for r in steps if 'budget' in r)
    assert max(len(b) for b in calls) <= 4 and len(asked(calls)) == 12


def test_without_execute_nothing_is_asked_and_the_message_says_how_the_steps_work(repo, tmp_path, monkeypatch):
    ceiling(monkeypatch, max_judgments_per_run=5)
    r = run(repo, tmp_path, page_of(4), execute=False, transport=lambda *a: pytest.fail('asked without --execute'))
    assert r['exit_code'] == 2 and '--execute' in r['reason'] and '12 件' in r['reason'] and '5 件' in r['reason']
    assert 'progress' not in r


def test_one_judgment_that_alone_exceeds_the_token_ceiling_is_refused_not_split(repo, tmp_path, monkeypatch):
    ceiling(monkeypatch, max_input_tokens_per_run=10)
    r = run(repo, tmp_path, page_of(1), transport=lambda *a: pytest.fail('asked over the ceiling'))
    assert r['exit_code'] == 2 and 'token' in r['reason'] and 'partial' not in r['reason']


def test_a_step_that_judges_everything_left_is_not_partial(repo, tmp_path, monkeypatch):
    ceiling(monkeypatch, max_judgments_per_run=12)
    r = run(repo, tmp_path, page_of(4), transport=stub())
    assert r['exit_code'] == 0 and r['status'] == 'clean' and 'progress' not in r


def test_an_edit_between_steps_asks_the_edited_claim_again_and_nothing_else_already_judged(repo, tmp_path, monkeypatch):
    ceiling(monkeypatch, max_judgments_per_run=6)
    calls, cs = [], page_of(4)
    run(repo, tmp_path, cs, transport=stub(calls=calls))                                         # c-1, c-2 judged (6 of 12)
    cs['items'][0] = item('1 件の事例が載っています', 'c-1', [source('事例は 1 件あります。', 'docs/s1.md')])    # c-1 edited
    calls.clear()
    r = run(repo, tmp_path, cs, transport=stub(calls=calls))
    texts = {t for _, t in asked(calls)}
    assert r['exit_code'] == 2 and '1 件の事例が載っています' in texts and '2 件の事例があります' not in texts


def test_a_failure_in_a_step_still_keeps_the_paid_answers(repo, tmp_path, monkeypatch):
    ceiling(monkeypatch, max_judgments_per_run=12)
    calls = []
    r = run(repo, tmp_path, page_of(4), transport=stub(calls=calls, fail_after=1))
    assert r['exit_code'] == 2 and 'partial' not in r['reason'] and len(judge.read_ledger(repo)['rows']) == len(asked(calls))
