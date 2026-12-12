"""Hero (first view) fields of an outline: authority, offer, cta_microcopy, ad_keywords, with ad_traffic and trust_strip.

The decision logic is a library (hero_gate.mjs) tested without a browser; the page-side checks (message-match, hero-microcopy,
hero-authority, hero-offer) run through outline_check with a browser and skip with a reason when none is installed.
Synthetic outlines and pages only; no product text.
"""
import json
import subprocess
from pathlib import Path

import pytest

from test_outline_check import (FIXTURE_TYPES, REAL_TYPES, ROOT_CSS, SCRIPTS, node, pw_dir, work, run_check, failed, lib_eval)  # noqa: F401

GATE = SCRIPTS / 'hero_gate.mjs'
HERO_TYPES = FIXTURE_TYPES

SECTIONS = ['hero', 'trust-strip', 'body', 'end']
FACTS = 'facts:\n  cost: prf-0003\n  duration: prf-0004\n  destination: prf-0005\n'
DEFAULT_HERO = '{authority: prf-0001, offer: cost, cta_microcopy: [duration, destination], ad_keywords: []}'
DEFAULT_TRAFFIC = 'ad_traffic: 対象外：広告は使わない（検査用）'
DEFAULT_TRUST = 'trust_strip: {cue: prf-0002}'


def outline_text(hero=DEFAULT_HERO, traffic=DEFAULT_TRAFFIC, trust=DEFAULT_TRUST, facts=FACTS, proofs='[prf-0001, prf-0002]', type_='herolp'):
    lines = [f'id: o-1', f'type: {type_}', 'brand: default', 'target: seg-1', 'action:', '  id: act-1', '  label: 申し込む',
             'message:', '  id: msg-1', '  value: val-1', f'  proofs: {proofs}', '  compares: []', 'tone: 仮',
             'regulated: {field: none, why: 検査用の仮の題材}', 'sections:', 'variant:', '  base:', '  changes: []']
    if hero is not None:
        lines.append(f'hero: {hero}')
    if traffic:
        lines.append(traffic)
    if trust:
        lines.append(trust)
    return '\n'.join(lines) + '\n' + facts


def decide(tmp_path, text, repo=None, trust_expected=True, types=HERO_TYPES, type_name='herolp'):
    (tmp_path / 'o.yaml').write_text(text, encoding='utf-8')
    code = (f'import * as L from {json.dumps((SCRIPTS / "outline_lib.mjs").as_uri())}; import * as G from {json.dumps(GATE.as_uri())};'
            f'const o = L.loadOutline({json.dumps(str(tmp_path / "o.yaml"))}); const t = L.loadTypeSections({json.dumps(type_name)}, {json.dumps(str(types))});'
            f'console.log(JSON.stringify(G.heroDecision(o, t, {{repoDir: {json.dumps(repo)}, trustStripExpected: {json.dumps(trust_expected)}}})));')
    rc, out, err = node('--input-type=module', '-e', code)
    assert rc == 0, err
    return json.loads(out)


def problems(d):
    return ' / '.join(d['problems'])


# ---------------------------------------------------------------- the type says whether the hero fields are asked

def test_lp_asks_for_the_hero_fields_and_flyer_and_poster_do_not():
    lp = lib_eval(f'L.loadTypeSections("lp", {json.dumps(str(REAL_TYPES))})')
    flyer = lib_eval(f'L.loadTypeSections("flyer", {json.dumps(str(REAL_TYPES))})')
    poster = lib_eval(f'L.loadTypeSections("poster", {json.dumps(str(REAL_TYPES))})')
    assert lp['heroRequired'] is True
    assert flyer['heroRequired'] is False and poster['heroRequired'] is False


def test_a_type_without_the_marker_is_not_asked(tmp_path):
    d = decide(tmp_path, outline_text(hero=None, traffic=None, trust=None), types=REAL_TYPES, type_name='flyer')
    assert d['required'] is False and d['problems'] == []


# ---------------------------------------------------------------- green

def test_a_complete_hero_block_has_no_problem(tmp_path):
    d = decide(tmp_path, outline_text())
    assert d['required'] is True and d['problems'] == [], problems(d)
    assert d['authority'] == {'state': 'ref', 'ref': 'prf-0001', 'canonical': 'prf-0001'}
    assert d['offer']['state'] == 'ref' and d['offer']['ref'] == 'cost'
    assert d['cta_microcopy']['ids'] == ['duration', 'destination']
    assert d['ad_traffic'] == {'state': 'none', 'reason': '広告は使わない（検査用）'}


def test_none_with_a_reason_is_accepted_for_authority_and_offer(tmp_path):
    hero = '{authority: 対象外：まだ公表できる実績が無い, offer: 対象外：特典は無い, cta_microcopy: [destination], ad_keywords: []}'
    d = decide(tmp_path, outline_text(hero=hero))
    assert d['problems'] == [], problems(d)
    assert d['authority']['state'] == 'none' and d['offer']['state'] == 'none' and d['offer']['reason'] == '特典は無い'


# ---------------------------------------------------------------- red: one thing broken at a time

def test_a_missing_hero_block_is_a_problem(tmp_path):
    d = decide(tmp_path, outline_text(hero=None))
    assert 'hero' in problems(d) and 'authority' in problems(d)


@pytest.mark.parametrize('field', ['authority', 'offer', 'cta_microcopy'])
def test_a_missing_field_is_a_problem_that_names_it(tmp_path, field):
    parts = {'authority': 'authority: prf-0001', 'offer': 'offer: cost', 'cta_microcopy': 'cta_microcopy: [duration]', 'ad_keywords': 'ad_keywords: []'}
    del parts[field]
    d = decide(tmp_path, outline_text(hero='{' + ', '.join(parts.values()) + '}'))
    assert d['problems'] and f'hero.{field}' in problems(d), problems(d)
    assert len([p for p in d['problems'] if 'hero.' in p]) == 1


def test_a_template_placeholder_is_a_missing_field(tmp_path):
    d = decide(tmp_path, outline_text(hero='{authority: <証拠の id か 対象外：理由>, offer: cost, cta_microcopy: [duration], ad_keywords: []}'))
    assert 'hero.authority' in problems(d)


@pytest.mark.parametrize('value', ['対象外：', '対象外', 'none', 'none：'])
def test_none_without_a_reason_is_a_problem(tmp_path, value):
    d = decide(tmp_path, outline_text(hero=f'{{authority: {value}, offer: cost, cta_microcopy: [duration], ad_keywords: []}}'))
    assert 'hero.authority' in problems(d) and '理由' in problems(d), problems(d)


def test_an_english_none_with_a_reason_is_the_same_as_the_japanese_marker(tmp_path):
    d = decide(tmp_path, outline_text(hero='{authority: none：実績はまだ無い, offer: cost, cta_microcopy: [duration], ad_keywords: []}'))
    assert d['problems'] == [] and d['authority']['state'] == 'none'


def test_an_open_question_marker_is_not_a_value_for_the_hero(tmp_path):
    d = decide(tmp_path, outline_text(hero='{authority: 提案：どの実績を出すか, offer: cost, cta_microcopy: [duration], ad_keywords: []}'))
    assert 'hero.authority' in problems(d) and '提案' in problems(d)


@pytest.mark.parametrize('field,hero', [
    ('authority', '{authority: prf-9999, offer: cost, cta_microcopy: [duration], ad_keywords: []}'),
    ('offer', '{authority: prf-0001, offer: prf-9999, cta_microcopy: [duration], ad_keywords: []}'),
    ('cta_microcopy', '{authority: prf-0001, offer: cost, cta_microcopy: [duration, nowhere], ad_keywords: []}'),
])
def test_an_id_that_resolves_to_nothing_is_a_problem(tmp_path, field, hero):
    d = decide(tmp_path, outline_text(hero=hero))
    assert f'hero.{field}' in problems(d) and ('prf-9999' in problems(d) or 'nowhere' in problems(d)), problems(d)


def test_a_fact_that_is_only_an_open_question_cannot_back_the_offer_or_the_microcopy(tmp_path):
    facts = 'facts:\n  cost: 提案：無料にするか決める\n  duration: prf-0004\n  destination: prf-0005\n'
    d = decide(tmp_path, outline_text(facts=facts))
    assert 'hero.offer' in problems(d) and 'cost' in problems(d), problems(d)
    d = decide(tmp_path, outline_text(facts=facts, hero='{authority: prf-0001, offer: 対象外：特典なし, cta_microcopy: [cost], ad_keywords: []}'))
    assert 'hero.cta_microcopy' in problems(d) and 'cost' in problems(d), problems(d)


def test_two_authority_cues_are_a_problem(tmp_path):
    d = decide(tmp_path, outline_text(hero='{authority: [prf-0001, prf-0002], offer: cost, cta_microcopy: [duration], ad_keywords: []}'))
    assert 'hero.authority' in problems(d) and '1 つ' in problems(d)


def test_the_authority_that_repeats_the_trust_strip_cue_is_a_problem(tmp_path):
    d = decide(tmp_path, outline_text(trust='trust_strip: {cue: prf-0001}'))
    assert 'trust_strip' in problems(d) and 'prf-0001' in problems(d) and '同じ' in problems(d), problems(d)


def test_the_overlap_is_seen_through_a_fact_id_alias(tmp_path):
    """The hero names a fact (cost), the strip names the very ref that fact stands on (prf-0003): the same cue."""
    d = decide(tmp_path, outline_text(hero='{authority: cost, offer: 対象外：なし, cta_microcopy: [duration], ad_keywords: []}', trust='trust_strip: {cue: prf-0003}'))
    assert 'trust_strip' in problems(d) and '同じ' in problems(d), problems(d)


def test_a_different_trust_strip_cue_or_none_is_fine(tmp_path):
    assert decide(tmp_path, outline_text(trust='trust_strip: {cue: prf-0002}'))['problems'] == []
    assert decide(tmp_path, outline_text(trust='trust_strip: {cue: 対象外：置く物が無い}'))['problems'] == []


def test_a_missing_trust_strip_cue_is_a_warning_not_a_pass_in_silence(tmp_path):
    d = decide(tmp_path, outline_text(trust=None), trust_expected=True)
    assert d['problems'] == [] and any('trust_strip' in w for w in d['warnings']), d
    assert d['trust_strip'] == {'state': 'not-declared'}
    d = decide(tmp_path, outline_text(trust=None), trust_expected=False)
    assert d['warnings'] == []


# ---------------------------------------------------------------- ad traffic and keywords

def test_the_ad_traffic_must_be_declared(tmp_path):
    d = decide(tmp_path, outline_text(traffic=None))
    assert 'ad_traffic' in problems(d)


def test_the_traffic_none_needs_a_reason_and_bare_none_is_refused(tmp_path):
    assert 'ad_traffic' in problems(decide(tmp_path, outline_text(traffic='ad_traffic: 対象外：')))
    assert 'ad_traffic' in problems(decide(tmp_path, outline_text(traffic='ad_traffic: none')))


def test_paid_traffic_requires_ad_keywords(tmp_path):
    d = decide(tmp_path, outline_text(traffic='ad_traffic: listing'))
    assert 'hero.ad_keywords' in problems(d) and 'listing' in problems(d), problems(d)
    hero = '{authority: prf-0001, offer: cost, cta_microcopy: [duration], ad_keywords: [介護 シフト, 自動作成]}'
    d = decide(tmp_path, outline_text(traffic='ad_traffic: listing', hero=hero))
    assert d['problems'] == [] and d['ad_traffic'] == {'state': 'paid', 'kind': 'listing'} and d['ad_keywords'] == ['介護 シフト', '自動作成']


def test_a_blank_keyword_does_not_satisfy_the_paid_requirement(tmp_path):
    hero = '{authority: prf-0001, offer: cost, cta_microcopy: [duration], ad_keywords: ["", "  "]}'
    assert 'hero.ad_keywords' in problems(decide(tmp_path, outline_text(traffic='ad_traffic: listing', hero=hero)))


def test_unpaid_traffic_may_leave_the_keywords_empty(tmp_path):
    assert decide(tmp_path, outline_text())['problems'] == []


# ---------------------------------------------------------------- message match (the pure part)

def match(keywords, text):
    return lib_eval(f'(await import({json.dumps(GATE.as_uri())})).keywordMatch({json.dumps(keywords)}, {json.dumps(text)})')


def test_a_keyword_in_the_hero_text_matches_after_normalising_width_case_and_spaces():
    assert match(['ＡＢＣ 見積'], 'abc の無料 見積もり')['matched'] == ['ＡＢＣ 見積']      # full-width letters, case; every word is found
    assert match(['シフト表'], '勤務シフト\n表を作る')['matched'] == ['シフト表']                # a line break inside a phrase is not a different word


def test_every_word_of_a_keyword_must_appear_but_not_in_order():
    assert match(['介護 シフト 自動'], '自動で組む、介護のシフト')['matched'] == ['介護 シフト 自動']
    assert match(['介護 シフト 自動'], '介護のシフトを組む')['matched'] == []


def test_no_keyword_found_is_reported_with_the_keywords_that_were_missing():
    r = match(['無料 体験', '資料請求'], '最初の画面の文')
    assert r['matched'] == [] and r['missing'] == ['無料 体験', '資料請求']


# ---------------------------------------------------------------- the real type and the template

def test_the_real_lp_type_documents_the_hero_block():
    text = (REAL_TYPES / 'lp.md').read_text(encoding='utf-8')
    assert 'outline_check: hero=required' in text
    for word in ('authority', 'offer', 'cta_microcopy', 'ad_keywords', 'ad_traffic', 'trust_strip'):
        assert word in text, word


def test_the_template_carries_the_hero_fields_and_still_parses():
    template = (SCRIPTS.parent / 'assets' / 'outline.template.yaml').read_text(encoding='utf-8')
    v = lib_eval(f'L.parseYaml({json.dumps(template)})')
    assert {'hero', 'ad_traffic', 'trust_strip'} <= set(v)
    assert {'authority', 'offer', 'cta_microcopy', 'ad_keywords'} <= set(v['hero'])


# ---------------------------------------------------------------- the page side (browser)

def hero_html(hero_inner=None, trust_inner='<p data-proof="prf-0002">運営者の実績</p>', body_inner='<p data-proof="prf-0001">本文</p>', micro=True, css=ROOT_CSS):
    hero_inner = hero_inner if hero_inner is not None else (
        '<h1>誰の何が良くなる</h1>'
        '<p data-proof="prf-0001">実績の 1 文</p>'
        '<p data-proof="prf-0003">無料で試せる</p>'
        '<a href="#" data-action="act-1">申し込む</a>'
        + ('<p data-cta-microcopy data-proof="prf-0004 prf-0005">1 か月無料・いつでもやめられる</p>' if micro else ''))
    parts = [f'<section data-section="hero">{hero_inner}</section>',
             f'<section data-section="trust-strip">{trust_inner}</section>',
             f'<section data-section="body">{body_inner}</section>',
             '<section data-section="end"><h2>最後</h2><a href="#" data-action="act-1">申し込む</a></section>']
    return (f'<!doctype html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">'
            f'<title>t</title><style>{css}</style></head><body><main>{"".join(parts)}</main></body></html>')


def check(pw, work, html=None, **kw):
    return run_check(pw, work, html or hero_html(), outline=outline_text(**kw), types=HERO_TYPES)


def test_a_page_that_matches_its_outline_is_green_and_the_ledger_records_the_hero(pw_dir, work):
    rc, d, out = check(pw_dir, work)
    assert rc == 0 and failed(d) == [], out
    for name in ('hero-fields', 'hero-trust-strip', 'hero-microcopy', 'hero-authority', 'hero-offer'):
        assert d['checks'][name]['ok'], (name, d['checks'][name])
    assert 'message-match' not in d['checks'], 'no ad keywords, no message-match to run'
    assert d['hero']['authority'] == {'state': 'ref', 'ref': 'prf-0001', 'canonical': 'prf-0001'}
    assert d['hero']['ad_traffic']['state'] == 'none'


def test_missing_authority_goes_red_with_a_message_that_names_the_field(pw_dir, work):
    rc, d, out = check(pw_dir, work, hero='{offer: cost, cta_microcopy: [duration], ad_keywords: []}')
    assert rc == 1 and 'hero-fields' in failed(d) and 'hero.authority' in d['checks']['hero-fields']['detail']


def test_none_without_a_reason_goes_red(pw_dir, work):
    rc, d, out = check(pw_dir, work, hero='{authority: 対象外：, offer: cost, cta_microcopy: [duration], ad_keywords: []}')
    assert rc == 1 and 'hero-fields' in failed(d) and '理由' in d['checks']['hero-fields']['detail']


def test_an_unresolved_proof_id_goes_red(pw_dir, work):
    rc, d, out = check(pw_dir, work, hero='{authority: prf-9999, offer: cost, cta_microcopy: [duration], ad_keywords: []}')
    assert rc == 1 and 'hero-fields' in failed(d) and 'prf-9999' in d['checks']['hero-fields']['detail']


def test_a_hero_authority_that_repeats_the_trust_strip_goes_red(pw_dir, work):
    rc, d, out = check(pw_dir, work, trust='trust_strip: {cue: prf-0001}')
    assert rc == 1 and 'hero-trust-strip' in failed(d) and 'prf-0001' in d['checks']['hero-trust-strip']['detail']
    assert d['checks']['hero-fields']['ok']


def test_an_ad_keyword_absent_from_the_hero_goes_red(pw_dir, work):
    hero = '{authority: prf-0001, offer: cost, cta_microcopy: [duration, destination], ad_keywords: [別の言葉, 存在しない 語]}'
    rc, d, out = check(pw_dir, work, hero=hero, traffic='ad_traffic: listing')
    assert rc == 1 and failed(d) == ['message-match'], (failed(d), out)
    assert '別の言葉' in d['checks']['message-match']['detail']


def test_an_ad_keyword_in_the_hero_text_is_green(pw_dir, work):
    hero = '{authority: prf-0001, offer: cost, cta_microcopy: [duration, destination], ad_keywords: [別の言葉, 良くなる 誰]}'
    rc, d, out = check(pw_dir, work, hero=hero, traffic='ad_traffic: listing')
    assert rc == 0 and d['checks']['message-match']['ok'], out
    assert d['hero']['message_match']['matched'] == ['良くなる 誰']


def test_a_keyword_that_is_in_the_page_but_not_in_the_hero_does_not_count(pw_dir, work):
    hero = '{authority: prf-0001, offer: cost, cta_microcopy: [duration, destination], ad_keywords: [本文]}'
    rc, d, out = check(pw_dir, work, hero=hero, traffic='ad_traffic: listing')
    assert rc == 1 and failed(d) == ['message-match']


def test_a_keyword_hidden_on_the_narrow_screen_does_not_count(pw_dir, work):
    css = ROOT_CSS + ' @media (max-width:600px){ .wide-only{display:none} }'
    inner = ('<h1>見出し</h1><p class="wide-only">限定の語</p><p data-proof="prf-0001">実績</p><p data-proof="prf-0003">無料</p>'
             '<a href="#" data-action="act-1">申し込む</a><p data-cta-microcopy data-proof="prf-0004 prf-0005">無料</p>')
    hero = '{authority: prf-0001, offer: cost, cta_microcopy: [duration, destination], ad_keywords: [限定の語]}'
    rc, d, out = check(pw_dir, work, html=hero_html(hero_inner=inner, css=css), hero=hero, traffic='ad_traffic: listing')
    assert rc == 1 and failed(d) == ['message-match'] and '375' in d['checks']['message-match']['detail']


def test_missing_microcopy_mark_goes_red(pw_dir, work):
    rc, d, out = check(pw_dir, work, hero_html(micro=False))
    assert rc == 1 and failed(d) == ['hero-microcopy'] and 'data-cta-microcopy' in d['checks']['hero-microcopy']['detail']


@pytest.mark.parametrize('hidden_at, css, label', [
    ('narrow', '@media (max-width:600px){ .mc{display:none} }', '375'),
    ('wide', '@media (min-width:601px){ .mc{display:none} }', '1280'),
])
def test_microcopy_hidden_at_one_width_goes_red_and_names_that_width(pw_dir, work, hidden_at, css, label):
    inner = ('<h1>見出し</h1><p data-proof="prf-0001">実績</p><p data-proof="prf-0003">無料</p>'
             '<a href="#" data-action="act-1">申し込む</a><p class="mc" data-cta-microcopy data-proof="prf-0004 prf-0005">1 か月無料</p>')
    rc, d, out = check(pw_dir, work, html=hero_html(hero_inner=inner, css=ROOT_CSS + ' ' + css))
    assert rc == 1 and failed(d) == ['hero-microcopy'] and label in d['checks']['hero-microcopy']['detail'], (hidden_at, d['checks']['hero-microcopy'])


def test_microcopy_with_a_number_and_no_proof_goes_red(pw_dir, work):
    inner = ('<h1>見出し</h1><p data-proof="prf-0001">実績</p><p data-proof="prf-0003">無料</p><a href="#" data-action="act-1">申し込む</a>'
             '<p data-cta-microcopy>3 分で申し込める</p>')
    rc, d, out = check(pw_dir, work, hero_html(hero_inner=inner))
    assert rc == 1 and failed(d) == ['hero-microcopy'] and 'data-proof' in d['checks']['hero-microcopy']['detail']


def test_microcopy_proof_outside_the_declared_ids_goes_red(pw_dir, work):
    inner = ('<h1>見出し</h1><p data-proof="prf-0001">実績</p><p data-proof="prf-0003">無料</p><a href="#" data-action="act-1">申し込む</a>'
             '<p data-cta-microcopy data-proof="prf-0001">3 分で申し込める</p>')
    rc, d, out = check(pw_dir, work, hero_html(hero_inner=inner))
    assert rc == 1 and failed(d) == ['hero-microcopy'] and 'prf-0001' in d['checks']['hero-microcopy']['detail']


def test_declared_authority_missing_from_the_hero_goes_red(pw_dir, work):
    inner = ('<h1>見出し</h1><p data-proof="prf-0003">無料</p><a href="#" data-action="act-1">申し込む</a>'
             '<p data-cta-microcopy data-proof="prf-0004">1 か月</p>')
    rc, d, out = check(pw_dir, work, hero_html(hero_inner=inner, body_inner='<p data-proof="prf-0001">本文</p>'))
    assert rc == 1 and failed(d) == ['hero-authority'] and 'prf-0001' in d['checks']['hero-authority']['detail']


def test_declared_offer_missing_from_the_hero_goes_red(pw_dir, work):
    inner = ('<h1>見出し</h1><p data-proof="prf-0001">実績</p><a href="#" data-action="act-1">申し込む</a>'
             '<p data-cta-microcopy data-proof="prf-0004">1 か月</p>')
    rc, d, out = check(pw_dir, work, hero_html(hero_inner=inner))
    assert rc == 1 and failed(d) == ['hero-offer'] and 'prf-0003' in d['checks']['hero-offer']['detail']


def test_a_none_authority_asks_nothing_of_the_page(pw_dir, work):
    inner = ('<h1>見出し</h1><p data-proof="prf-0003">無料</p><a href="#" data-action="act-1">申し込む</a>'
             '<p data-cta-microcopy data-proof="prf-0004 prf-0005">1 か月・やめられる</p>')
    hero = '{authority: 対象外：公表できる実績がまだ無い, offer: cost, cta_microcopy: [duration, destination], ad_keywords: []}'
    rc, d, out = check(pw_dir, work, hero_html(hero_inner=inner), hero=hero)
    assert rc == 0 and failed(d) == [], out


def test_a_type_without_the_marker_runs_none_of_the_hero_checks(pw_dir, work):
    html = ('<!doctype html><html lang="ja"><head><meta charset="utf-8"><title>t</title><style>' + ROOT_CSS + '</style></head><body><main>'
            + ''.join(f'<section data-section="{s}"><h2>{s}</h2><p data-proof="src-1">仮</p><a href="#" data-action="act-1">申し込む</a></section>' for s in ['a-top', 'b-mid', 'c-more', 'd-end'])
            + '</main></body></html>')
    from test_outline_check import outline_yaml
    rc, d, out = run_check(pw_dir, work, html, outline=outline_yaml())
    assert rc == 0 and not [k for k in d['checks'] if k.startswith('hero') or k == 'message-match'], out
    assert d['hero'] is None
