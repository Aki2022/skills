"""Staged review, the Jev stage (claim_judge.py): mechanical checks first, then Jev through the shared client and ledger.

Every Jev answer here is a stub (a transport double): no test calls the live service. All claims, sources and
sentences are invented and generic.
"""
import json
import subprocess
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))

import claim_judge as cj  # noqa: E402
import judge  # noqa: E402
from test_check import write_repo  # noqa: E402

DESIGN = SCRIPTS.parents[1] / 'own-design-author'
sys.path.insert(0, str(DESIGN / 'scripts'))
import judgment_ledger as jl  # noqa: E402
import layer_paths  # noqa: E402

SPAN = '無料の試用期間は 14 日間です。期間が終わると月額 980 円がかかります。解約はいつでもできます。'
CLAIM = '14日間は無料で試せます'


@pytest.fixture
def repo(tmp_path):
    root = tmp_path / 'repo'
    write_repo(root)
    subprocess.run(['git', 'init', '-q', str(root)], check=True)
    return root


@pytest.fixture(autouse=True)
def key(monkeypatch):
    monkeypatch.setenv('TYPESAFE_API_KEY', 'test-key')


def usage(tmp_path, attempted=0):
    path = tmp_path / 'usage.json'
    path.write_text(json.dumps({'schema_version': 1, 'attempted_judgments': attempted, 'batches': []}), encoding='utf-8')
    return path


def month_full_usage(tmp_path):
    """A ledger whose current UTC month already holds the whole monthly cap."""
    import classify
    import datetime
    now = datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')
    entry = {'model': 'jev-1.13.0', 'questions': classify.monthly_cap(), 'status': 'succeeded', 'at': now}
    path = tmp_path / 'usage.json'
    path.write_text(json.dumps({'schema_version': 1, 'attempted_judgments': classify.monthly_cap(), 'batches': [entry]}), encoding='utf-8')
    return path


KIND = 'claim-unsupported-overclaim'


def source(text=SPAN, ref='docs/trial.md#terms', quote=None, **extra):
    return {'ref': ref, 'text': text, 'quote': quote, **extra}


def item(text=CLAIM, iid='c-1', sources=None, **extra):
    return {'id': iid, 'text': text, 'sources': [source()] if sources is None else sources, **extra}


def claim_set(*items, mode='outline'):
    return {'schema': 1, 'scope': 'lp-demo', 'mode': mode, 'items': list(items)}


def stub(scores=None, calls=None, default=0.1, fail_after=None):
    """A transport double. scores: {kind: score}. Every call is recorded as the list of (kind, text) it asked."""
    policy = jl.load_policy()
    scores = scores or {}

    def respond(payload, key, timeout):
        if fail_after is not None and len(calls) >= fail_after:
            raise OSError('service down')
        asked = []
        answers = {}
        for q, spec in payload['questions'].items():
            i = int(q[1:])
            row = payload['state']['items'][q]
            asked.append((row['kind'], row['text']))
            answers[q] = {'type': 'noul', 'noul': scores.get(row['kind'], default)}
        if calls is not None:
            calls.append(asked)
        return {'model': policy['model'], 'usage': {'input_tokens': 100, 'output_tokens': 1}, 'answers': answers}
    return respond


def promote(monkeypatch, *kinds):
    """Make these Jev kinds block, as if their precision evidence were valid (the evidence checks have their own tests)."""
    monkeypatch.setattr(cj, 'promoted_kinds', lambda cfg, pol, jl: frozenset(kinds))


def run(repo, tmp_path, cs, **kw):
    kw.setdefault('execute', True)
    kw.setdefault('usage_path', usage(tmp_path))
    return cj.run(repo, cs, **kw)


# ---- mechanical (no model) ----

def test_unresolved_source_is_flagged_and_jev_is_not_asked(repo, tmp_path):
    cs = claim_set(item(sources=[{'ref': 'https://example.test/x', 'text': None, 'unresolved': '取りに行かない'}]))
    r = run(repo, tmp_path, cs, transport=lambda *a: pytest.fail('Jev asked before the mechanical stage passed'))
    assert r['exit_code'] == 1 and [f['code'] for f in r['flags']] == ['span-unresolved']
    assert 'jev' in r and r['jev'].startswith('skipped')


def test_number_missing_from_the_source_is_flagged(repo, tmp_path):
    cs = claim_set(item(text='30日間は無料で試せます'))
    r = run(repo, tmp_path, cs, transport=lambda *a: pytest.fail('asked'))
    assert r['exit_code'] == 1 and r['flags'][0]['code'] == 'number-not-in-source' and r['flags'][0]['numbers'] == ['30']


def test_numbers_match_across_width_and_thousands_separators(repo, tmp_path):
    span = '年額 12,000 円です。'
    cs = claim_set(item(text='年額１２０００円で使えます', sources=[source(span)]))
    assert not cj.mechanical(cs['items'], 'lp-demo')


def test_a_quote_that_is_not_in_the_source_is_flagged(repo, tmp_path):
    cs = claim_set(item(sources=[source(quote='試用期間は 30 日間です')]))
    r = run(repo, tmp_path, cs, transport=lambda *a: pytest.fail('asked'))
    assert r['flags'][0]['code'] == 'quote-not-in-source'


def test_a_quote_in_the_source_passes_whatever_the_spacing(repo, tmp_path):
    cs = claim_set(item(sources=[source(quote='試用期間は14日間です')]))
    assert not cj.mechanical(cs['items'], 'lp-demo')


# ---- Jev through the shared ledger ----

def test_low_scores_are_clean_and_recorded_in_the_shared_ledger(repo, tmp_path):
    calls = []
    r = run(repo, tmp_path, claim_set(item()), transport=stub(calls=calls))
    assert r['exit_code'] == 0 and r['status'] == 'clean', r
    assert sorted(k for k, _ in calls[0]) == sorted(cj.CLAIM_KINDS)
    ledger = judge.read_ledger(repo)
    assert {row['candidate']['input']['kind'] for row in ledger['rows']} == set(cj.CLAIM_KINDS)
    assert r['model'] == jl.load_policy()['model'] and r['budget']['pending'] == 2


def test_an_unchanged_claim_is_never_asked_twice_and_only_the_changed_one_is(repo, tmp_path):
    calls = []
    two = claim_set(item(), item('更新はいつでも止められます', 'c-2', [source('解約はいつでもできます。', 'docs/stop.md')]))
    assert run(repo, tmp_path, two, transport=stub(calls=calls))['exit_code'] == 0
    assert sum(map(len, calls)) == 4
    calls.clear()
    again = run(repo, tmp_path, two, transport=lambda *a: pytest.fail('cached claims asked again'))
    assert again['exit_code'] == 0 and again['budget']['pending'] == 0 and again['budget']['cached'] == 4
    edited = claim_set(item(), item('更新はいつでも自分で止められます', 'c-2', [source('解約はいつでもできます。', 'docs/stop.md')]))
    r = run(repo, tmp_path, edited, transport=stub(calls=calls))
    assert r['exit_code'] == 0 and sum(map(len, calls)) == 2 and {t for _, t in calls[0]} == {'更新はいつでも自分で止められます'}
    ids = [row['candidate']['id'] for row in judge.read_ledger(repo)['rows']]
    assert len(ids) == len(set(ids)) == 4, 'the superseded row of the edited claim must be dropped, not kept beside it'


def test_a_score_at_theta_is_advisory_until_its_kind_is_promoted(repo, tmp_path):
    r = run(repo, tmp_path, claim_set(item()), transport=stub({KIND: 0.9}))
    f = r['flags'][0]
    assert r['exit_code'] == 0 and r['status'] == 'advisory' and r['open'] == 0 and r['open_advisory'] == 1, r
    assert f['code'] == KIND and f['state'] == 'open' and f['blocking'] is False and r['blocking_kinds'] == []


def test_a_mechanical_flag_blocks_whatever_the_policy_says(repo, tmp_path):
    r = run(repo, tmp_path, claim_set(item('30日間は無料で試せます')), transport=lambda *a: pytest.fail('asked'))
    assert r['exit_code'] == 1 and r['open'] == 1 and r['flags'][0]['blocking'] is True


def test_a_score_at_theta_of_a_promoted_kind_blocks_until_it_is_fixed_or_recorded(repo, tmp_path, monkeypatch):
    promote(monkeypatch, KIND)
    cs = claim_set(item())
    r = run(repo, tmp_path, cs, transport=stub({KIND: 0.9}))
    assert r['exit_code'] == 1 and [f['code'] for f in r['flags']] == [KIND] and r['flags'][0]['state'] == 'open'
    assert r['flags'][0]['blocking'] is True and r['blocking_kinds'] == [KIND]
    flag = r['flags'][0]
    path = tmp_path / 'jev-dispositions.json'
    rec = {'id': flag['id'], 'title': CLAIM, 'state': 'accepted', 'reason': '試用は 14 日間と原文にある。言い方の差は許容', 'bound_sha256': flag['bound_sha256']}
    path.write_text(json.dumps({'schema': 1, 'dispositions': [rec]}), encoding='utf-8')
    ok = run(repo, tmp_path, cs, dispositions=path, transport=lambda *a: pytest.fail('cached'))
    assert ok['exit_code'] == 0 and ok['flags'][0]['state'] == 'accepted'


@pytest.mark.parametrize('mutate,why', [
    (lambda d: d.update(reason=' '), '理由'),
    (lambda d: d.update(bound_sha256='0' * 64), 'bound_sha256'),
    (lambda d: d.update(title='まったく別の文'), 'title'),
])
def test_a_record_that_does_not_fit_leaves_the_flag_open(repo, tmp_path, monkeypatch, mutate, why):
    promote(monkeypatch, KIND)
    cs = claim_set(item())
    flag = run(repo, tmp_path, cs, transport=stub({KIND: 0.9}))['flags'][0]
    rec = {'id': flag['id'], 'title': CLAIM, 'state': 'accepted', 'reason': '理由', 'bound_sha256': flag['bound_sha256']}
    mutate(rec)
    path = tmp_path / 'd.json'
    path.write_text(json.dumps({'schema': 1, 'dispositions': [rec]}), encoding='utf-8')
    r = run(repo, tmp_path, cs, dispositions=path, transport=lambda *a: pytest.fail('cached'))
    assert r['exit_code'] == 1 and why in r['flags'][0]['why']


def test_editing_the_flagged_sentence_reopens_a_recorded_flag(repo, tmp_path, monkeypatch):
    promote(monkeypatch, KIND)
    cs = claim_set(item())
    flag = run(repo, tmp_path, cs, transport=stub({KIND: 0.9}))['flags'][0]
    rec = {'id': flag['id'], 'title': CLAIM, 'state': 'accepted', 'reason': 'ok', 'bound_sha256': flag['bound_sha256']}
    path = tmp_path / 'd.json'
    path.write_text(json.dumps({'schema': 1, 'dispositions': [rec]}), encoding='utf-8')
    edited = claim_set(item(CLAIM + 'と言えます'))  # the title still fits the new sentence: only the hash can tell
    r = run(repo, tmp_path, edited, dispositions=path, transport=stub({KIND: 0.9}))
    assert r['exit_code'] == 1 and r['flags'][0]['state'] == 'open' and 'bound_sha256' in r['flags'][0]['why']


def test_a_changed_source_reopens_a_recorded_flag(repo, tmp_path, monkeypatch):
    promote(monkeypatch, KIND)
    cs = claim_set(item())
    flag = run(repo, tmp_path, cs, transport=stub({KIND: 0.9}))['flags'][0]
    rec = {'id': flag['id'], 'title': CLAIM, 'state': 'deferred', 'reason': 'ok', 'bound_sha256': flag['bound_sha256']}
    path = tmp_path / 'd.json'
    path.write_text(json.dumps({'schema': 1, 'dispositions': [rec]}), encoding='utf-8')
    moved = claim_set(item(sources=[source(SPAN + '試用は新規の方だけです。')]))
    r = run(repo, tmp_path, moved, dispositions=path, transport=stub({KIND: 0.9}))
    assert r['exit_code'] == 1 and 'bound_sha256' in r['flags'][0]['why']


def test_a_bad_disposition_state_is_not_run_not_a_pass(repo, tmp_path):
    path = tmp_path / 'd.json'
    path.write_text(json.dumps({'schema': 1, 'dispositions': [{'id': 'x', 'title': 't', 'state': 'fixed', 'reason': 'r'}]}), encoding='utf-8')
    r = run(repo, tmp_path, claim_set(item()), dispositions=path, transport=stub())
    assert r['exit_code'] == 2 and 'fixed' in r['reason']


# ---- not run is never a pass ----

def test_missing_key_is_not_run(repo, tmp_path, monkeypatch):
    monkeypatch.delenv('TYPESAFE_API_KEY')
    monkeypatch.setenv('TYPESAFE_API_KEY_FILE', str(tmp_path / 'no-such-key'))
    r = run(repo, tmp_path, claim_set(item()))
    assert r['exit_code'] == 2 and r['status'] == 'not-run' and 'test-key' not in json.dumps(r)


def test_service_down_is_not_run(repo, tmp_path):
    r = run(repo, tmp_path, claim_set(item()), transport=stub(calls=[], fail_after=0))
    assert r['exit_code'] == 2 and 'Jev を呼べない' in r['reason']


def test_paid_answers_are_recorded_even_when_a_later_batch_fails(repo, tmp_path):
    many = claim_set(*[item(f'{n} 件の事例があります', f'c-{n}', [source(f'事例は {n} 件あります。')]) for n in range(1, 9)])
    calls = []
    r = run(repo, tmp_path, many, transport=stub(calls=calls, fail_after=1))
    assert r['exit_code'] == 2 and len(calls) == 1
    rows = judge.read_ledger(repo)['rows']
    assert len(rows) == len(calls[0]) == 10
    again = run(repo, tmp_path, many, transport=stub(calls=calls))
    assert again['budget']['cached'] == 10 and again['exit_code'] == 0


def test_uncached_judgments_without_execute_are_not_run(repo, tmp_path):
    r = run(repo, tmp_path, claim_set(item()), execute=False, transport=lambda *a: pytest.fail('asked'))
    assert r['exit_code'] == 2 and '--execute' in r['reason']
    assert not layer_paths.path(repo, 'judgments').exists()


def test_cached_judgments_pass_without_a_key_or_execute(repo, tmp_path, monkeypatch):
    assert run(repo, tmp_path, claim_set(item()), transport=stub())['exit_code'] == 0
    monkeypatch.delenv('TYPESAFE_API_KEY')
    r = run(repo, tmp_path, claim_set(item()), execute=False)
    assert r['exit_code'] == 0 and r['budget']['pending'] == 0


def test_over_the_per_run_ceiling_judges_up_to_it_then_stops_as_partial(repo, tmp_path, monkeypatch):
    """Was: refused before any call. Now the run asks up to the ceiling (never past it) and stops as partial; test_claim_resume.py has the rest."""
    cfg = cj.policy()
    monkeypatch.setattr(cj, 'policy', lambda: {**cfg, 'max_judgments_per_run': 1})
    calls = []
    r = run(repo, tmp_path, claim_set(item()), transport=stub(calls=calls))
    assert r['exit_code'] == 2 and 'partial: 1 of 2 judged' in r['reason'] and sum(map(len, calls)) == 1


def test_the_token_estimate_has_its_own_ceiling(repo, tmp_path, monkeypatch):
    cfg = cj.policy()
    monkeypatch.setattr(cj, 'policy', lambda: {**cfg, 'max_input_tokens_per_run': 10})
    r = run(repo, tmp_path, claim_set(item()), transport=lambda *a: pytest.fail('asked over the ceiling'))
    assert r['exit_code'] == 2 and 'token' in r['reason']


def test_the_shared_usage_budget_is_still_enforced(repo, tmp_path):
    r = cj.run(repo, claim_set(item()), execute=True, usage_path=month_full_usage(tmp_path),
               transport=lambda *a: pytest.fail('asked over the shared budget'))
    assert r['exit_code'] == 2


def test_zero_targets_is_not_run_not_green(repo, tmp_path):
    assert run(repo, tmp_path, claim_set())['exit_code'] == 2


def test_a_claim_with_no_proof_is_flagged_not_skipped(repo, tmp_path):
    r = run(repo, tmp_path, claim_set(item(sources=[])), transport=lambda *a: pytest.fail('asked'))
    assert r['exit_code'] == 1 and r['flags'][0]['code'] == 'no-proof'


def test_an_unmarked_page_sentence_needs_no_proof(repo, tmp_path):
    assert not cj.mechanical([sentence('お申し込みはこちらです')], 'lp-demo')


def test_a_malformed_claim_set_is_not_run(repo, tmp_path):
    assert run(repo, tmp_path, {'schema': 2, 'items': []})['exit_code'] == 2


# ---- page sentences (stage 2) ----

def sentence(text, sid='s-1', section='hero', **extra):
    return {'id': sid, 'kind': 'sentence', 'text': text, 'section': section, 'section_text': text, 'marks': {}, 'sources': [], **extra}


def test_a_page_sentence_is_asked_the_three_page_questions(repo, tmp_path):
    calls = []
    cs = claim_set(sentence('業界 No.1 の実績があります'), mode='page')
    r = run(repo, tmp_path, cs, transport=stub({'page-absolute-wording': 0.95}, calls=calls))
    assert sorted(k for k, _ in calls[0]) == sorted(cj.PAGE_KINDS)
    assert r['exit_code'] == 0 and r['status'] == 'advisory' and [f['code'] for f in r['flags']] == ['page-absolute-wording']


def test_a_marked_page_claim_gets_both_the_source_and_the_page_questions(repo, tmp_path):
    calls = []
    cs = claim_set(sentence(CLAIM, marks={'proof': True}, sources=[source()]), mode='page')
    run(repo, tmp_path, cs, transport=stub(calls=calls))
    assert sorted(k for k, _ in calls[0]) == sorted(cj.CLAIM_KINDS + cj.PAGE_KINDS)


def test_the_section_text_is_part_of_the_dropped_condition_key(repo, tmp_path):
    calls = []
    a = claim_set(sentence('今なら無料です', section_text='今なら無料です'), mode='page')
    run(repo, tmp_path, a, transport=stub(calls=calls))
    b = claim_set(sentence('今なら無料です', section_text='今なら無料です。2 か月目から月額がかかります'), mode='page')
    calls.clear()
    run(repo, tmp_path, b, transport=stub(calls=calls))
    assert [k for k, _ in calls[0]] == ['page-dropped-condition'], 'only the question whose context changed is asked again'


def test_a_ledger_recorded_before_these_kinds_joined_the_policy_is_carried_over(repo, tmp_path):
    old = jl.load_policy()
    old = {**old, 'prompts': {k: v for k, v in old['prompts'].items() if k in ('ia-value-fit', 'doc-relevance')}}
    row = {'candidate': jl.candidate('doc-relevance', 'dads-1', 'x', {'t': 1}, policy=old), 'score': 0.2}
    path = layer_paths.path(repo, 'judgments')
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps({'schema_version': 3, 'policy': old, 'rows': [row], 'holdout': {'source': 'unmeasured'}}), encoding='utf-8')
    r = run(repo, tmp_path, claim_set(item()), transport=stub())
    assert r['exit_code'] == 0, r
    ledger = judge.read_ledger(repo)
    kinds = {x['candidate']['input']['kind'] for x in ledger['rows']}
    assert kinds == {'doc-relevance', *cj.CLAIM_KINDS} and ledger['policy'] == jl.load_policy()


def test_a_long_source_is_cut_to_the_window_around_the_claim(repo):
    body = ''.join(f'段落 {n} は関係ない話です。\n' * 3 for n in range(300)) + '無料の試用期間は 14 日間です。\n'
    span = cj.select_span(body, CLAIM, 4000)
    assert len(span) <= 4000 and '無料の試用期間は 14 日間です' in span
    cs = claim_set(item(sources=[source(body)]))
    assert not cj.mechanical(cs['items'], 'lp-demo'), 'the mechanical checks read the whole source, not the cut'
