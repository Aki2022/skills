"""Question redesign of the Jev claim stage (claim_judge.candidates / mechanical): one question per claim over the union of
its cited sources, code sources kept away from the model, one merged support kind, page questions only for sentences that make an
offer or a claim, and an unresolved URL cleared by a co-cited source that resolves the claim.

Every claim, source and sentence is invented and generic. Every Jev answer is a stub: no test calls the live service.
"""
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import claim_judge as cj  # noqa: E402
from test_claim_judge import CLAIM, SPAN, claim_set, item, jl, key, repo, run, sentence, source, stub  # noqa: E402,F401

SCOPE = 'lp-demo'
TWO = [source('試用期間は 14 日間です。', 'docs/trial.md'), source('月額は 980 円です。', 'docs/price.md')]
TWO_CLAIM = '14日間は無料で、そのあとは月額980円です'


def cands(*items, cfg=None):
    return cj.candidates(list(items), SCOPE, jl, jl.load_policy(), cfg or cj.policy())


def kinds_of(out):
    return sorted(c['input']['kind'] for c, _ in out)


# ---- 1. one question per claim over the union of its sources ----

def test_the_claim_kinds_are_contradicted_and_one_merged_support_kind():
    assert cj.CLAIM_KINDS == ('claim-contradicted', 'claim-unsupported-overclaim')
    assert set(cj.CLAIM_KINDS) <= set(jl.load_policy()['prompts'])


def test_a_claim_citing_two_sources_is_one_question_per_kind_over_both():
    out = cands(item(TWO_CLAIM, sources=TWO))
    assert kinds_of(out) == sorted(cj.CLAIM_KINDS), 'two sources used to mean two questions per kind'
    src = out[0][0]['input']['context']['source']
    assert src['refs'] == ['docs/trial.md', 'docs/price.md']
    assert '[docs/trial.md]' in src['span'] and '[docs/price.md]' in src['span'] and '14 日間' in src['span'] and '980 円' in src['span']


def test_the_union_stays_within_the_span_cap_and_every_source_keeps_a_share():
    cfg = {**cj.policy(), 'span_cap_chars': 400}
    filler = ''.join(f'関係のない行 {n} です。\n' for n in range(300))
    a = source(filler + '試用期間は 14 日間です。\n' + filler, 'docs/trial.md')
    b = source(filler + '月額は 980 円です。\n' + filler, 'docs/price.md')
    span = cands(item(TWO_CLAIM, sources=[a, b]), cfg=cfg)[0][0]['input']['context']['source']['span']
    assert len(span) <= 400 and '14 日間' in span and '980 円' in span


def test_a_short_source_is_kept_whole_and_the_long_one_gets_what_is_left():
    cfg = {**cj.policy(), 'span_cap_chars': 500}
    short = source('月額は 980 円です。', 'docs/price.md')
    long = source(''.join(f'関係のない行 {n} です。\n' for n in range(200)) + '試用期間は 14 日間です。\n', 'docs/trial.md')
    span = cands(item(TWO_CLAIM, sources=[long, short]), cfg=cfg)[0][0]['input']['context']['source']['span']
    assert len(span) <= 500 and '月額は 980 円です。' in span and '14 日間' in span
    assert len(span) >= 450, 'what the short source leaves unused goes to the long one (an equal split would leave about half the cap unused)'


def test_the_cap_holds_even_when_the_labels_alone_would_not_fit():
    cfg = {**cj.policy(), 'span_cap_chars': 30}
    span = cands(item(TWO_CLAIM, sources=TWO), cfg=cfg)[0][0]['input']['context']['source']['span']
    assert len(span) <= 30


def test_sources_with_no_text_are_left_out_of_the_union():
    out = cands(item(TWO_CLAIM, sources=[TWO[0], {'ref': 'docs/gone.md', 'text': None, 'unresolved': '無い'}]))
    assert out[0][0]['input']['context']['source']['refs'] == ['docs/trial.md']


def test_each_source_scope_travels_with_its_ref():
    a = source('試用期間は 14 日間です。', 'prf-1', scope='学生 30 人 2026-11 アンケート')
    out = cands(item(TWO_CLAIM, sources=[a, TWO[1]]))
    assert out[0][0]['input']['context']['proof_scope'] == {'prf-1': '学生 30 人 2026-11 アンケート'}


def test_the_support_prompt_tells_the_judge_to_read_the_sources_together():
    prompt = jl.load_policy()['prompts']['claim-unsupported-overclaim']
    assert 'together' in prompt and 'another' in prompt


def test_the_retired_kinds_stay_readable_so_older_ledgers_stay_valid():
    prompts = jl.load_policy()['prompts']
    assert 'claim-unsupported' in prompts and 'claim-overclaim' in prompts
    assert 'claim-unsupported' not in cj.CLAIM_KINDS and 'claim-overclaim' not in cj.CLAIM_KINDS


def test_a_ledger_that_holds_the_retired_kinds_for_this_scope_is_cleaned_of_them(repo, tmp_path):
    import judge
    pol = jl.load_policy()
    old = [{'candidate': jl.candidate(k, f'{SCOPE}/c-1/abcd1234', CLAIM, {'source': {'ref': 'docs/trial.md', 'span': SPAN}}, policy=pol), 'score': 0.2}
           for k in ('claim-unsupported', 'claim-overclaim')]
    from test_claim_judge import layer_paths
    import json
    path = layer_paths.path(repo, 'judgments')
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps({'schema_version': 3, 'policy': pol, 'rows': old, 'holdout': {'source': 'unmeasured'}}), encoding='utf-8')
    r = run(repo, tmp_path, claim_set(item()), transport=stub())
    assert r['exit_code'] == 0, r
    assert {x['candidate']['input']['kind'] for x in judge.read_ledger(repo)['rows']} == set(cj.CLAIM_KINDS)


# ---- 2. code sources are not sent to Jev ----

CODE = source('export const TRIAL_DAYS = 14;', 'src/lib/service.ts')


def test_a_claim_that_cites_code_is_not_a_question_and_the_report_says_why(repo, tmp_path):
    calls = []
    cs = claim_set(item('試用は 14 日間です', 'c-code', [CODE]), item(CLAIM, 'c-doc'))
    r = run(repo, tmp_path, cs, transport=stub(calls=calls))
    assert r['exit_code'] == 0, r
    assert {t for batch in calls for _, t in batch} == {CLAIM}, 'the claim that cites code must not reach the model'
    skipped = r['jev_skipped']['code_source']
    assert [(s['id'], s['refs']) for s in skipped] == [('c-code', ['src/lib/service.ts'])] and 'コード' in skipped[0]['why']


def test_one_code_source_among_documents_keeps_the_whole_claim_away_from_jev():
    """The union would be missing the code's half: a verdict on it is the very mistake the union exists to remove."""
    out = cands(item(TWO_CLAIM, sources=[TWO[0], CODE]))
    assert out == []


def test_a_claim_that_cites_code_is_still_checked_mechanically(repo, tmp_path):
    r = run(repo, tmp_path, claim_set(item('試用は 30 日間です', 'c-code', [CODE])), transport=lambda *a: pytest.fail('asked'))
    assert r['exit_code'] == 1 and r['flags'][0]['code'] == 'number-not-in-source'


def test_the_code_extensions_come_from_the_policy_not_from_the_code():
    cfg = {**cj.policy(), 'code_source_extensions': ['.md']}
    assert cands(item(TWO_CLAIM, sources=[TWO[0]]), cfg=cfg) == [], 'a policy that lists .md makes a markdown source code-like'
    assert cands(item('試用は 14 日間です', sources=[CODE]), cfg=cfg), 'and a policy that does not list .ts lets a .ts source through'


def test_the_extension_is_read_from_the_path_not_from_a_fragment_or_a_prefix():
    cfg = cj.policy()
    assert cj.code_like('src/a.TSX#L10', cfg) and cj.code_like('repo:src/a.ts', cfg)
    assert not cj.code_like('docs/ts-notes.md', cfg) and not cj.code_like('prf-0003', cfg) and not cj.code_like('docs/a.md#x.ts', cfg)


# ---- 3. page questions only for sentences that make an offer or a claim ----

def page_kinds(text, **extra):
    return set(c['input']['kind'] for c, _ in cands(sentence(text, **extra))) & set(cj.PAGE_KINDS)


def test_a_cta_label_is_not_asked_dropped_condition_or_absolute_wording():
    assert page_kinds('14 日間無料で試す', interactive=True) == {'page-unmarked-sample'}


def test_an_audience_line_with_no_number_or_offer_term_is_not_asked_either():
    assert page_kinds('小さな医院を営む方へ') == {'page-unmarked-sample'}


def test_a_sentence_with_a_number_is_asked_all_three_page_questions():
    assert page_kinds('14 日間です') == set(cj.PAGE_KINDS), 'no offer term in it: the digit alone makes it a claim'
    assert page_kinds('１４日間です') == set(cj.PAGE_KINDS), 'a full-width digit is a digit'


def test_a_sentence_with_an_offer_term_from_the_policy_is_asked():
    assert page_kinds('いつでも無料で試せます') == set(cj.PAGE_KINDS)
    cfg = {**cj.policy(), 'offer_or_claim': {'digit': True, 'terms': ['返金']}}
    out = cj.candidates([sentence('いつでも無料で試せます')], SCOPE, jl, jl.load_policy(), cfg)
    assert {c['input']['kind'] for c, _ in out} == {'page-unmarked-sample'}, 'the terms are the policy\'s, not the code\'s'
    out = cj.candidates([sentence('全額返金します')], SCOPE, jl, jl.load_policy(), cfg)
    assert {c['input']['kind'] for c, _ in out} == set(cj.PAGE_KINDS)


def test_the_digit_rule_can_be_switched_off_by_the_policy():
    cfg = {**cj.policy(), 'offer_or_claim': {'digit': False, 'terms': []}}
    out = cj.candidates([sentence('14 日間です')], SCOPE, jl, jl.load_policy(), cfg)
    assert {c['input']['kind'] for c, _ in out} == {'page-unmarked-sample'}


def test_the_report_counts_the_page_questions_it_left_out(repo, tmp_path):
    cs = claim_set(sentence('小さな医院を営む方へ', 's-1'), sentence('14 日間無料で試す', 's-2', interactive=True), sentence('14 日間は無料です', 's-3'), mode='page')
    r = run(repo, tmp_path, cs, transport=stub())
    assert r['jev_skipped']['interactive_label'] == 1 and r['jev_skipped']['no_offer_or_claim'] == 1


# ---- 4. an unresolved URL is cleared by a co-cited source that resolves the claim ----

URL = {'ref': 'https://example.test/terms', 'text': None, 'unresolved': 'URL は取りに行かない'}


def codes(items):
    return [f['code'] for f in cj.mechanical(items, SCOPE)]


def test_an_unresolved_url_is_cleared_when_a_co_cited_source_resolves_the_claim():
    assert codes([item(CLAIM, sources=[source(), URL])]) == []


def test_the_cleared_url_is_reported_not_hidden():
    flags, cleared = cj.mechanical_detail([item(CLAIM, sources=[source(), URL])], SCOPE)
    assert flags == [] and cleared == [{'id': 'c-1', 'refs': ['https://example.test/terms'], 'by': ['docs/trial.md#terms']}]


def test_an_unresolved_url_alone_stays_flagged():
    assert codes([item(CLAIM, sources=[URL])]) == ['span-unresolved']


def test_the_url_is_not_cleared_when_the_resolved_sources_miss_a_number():
    assert sorted(codes([item('30日間は無料で試せます', sources=[source(), URL])])) == ['number-not-in-source', 'span-unresolved']


def test_the_url_is_not_cleared_when_it_carries_the_quote_nobody_could_check():
    assert codes([item(CLAIM, sources=[source(), {**URL, 'quote': '14 日間は無料'}])]) == ['span-unresolved']


def test_the_url_is_not_cleared_when_a_resolved_source_fails_its_own_quote():
    assert 'quote-not-in-source' in codes([item(CLAIM, sources=[source(quote='作った引用'), URL])])
    assert 'span-unresolved' in codes([item(CLAIM, sources=[source(quote='作った引用'), URL])])


def test_a_repo_path_that_cannot_be_read_is_never_cleared():
    gone = {'ref': 'docs/missing.md', 'text': None, 'unresolved': 'ファイルが無い'}
    assert codes([item(CLAIM, sources=[source(), gone])]) == ['span-unresolved']
