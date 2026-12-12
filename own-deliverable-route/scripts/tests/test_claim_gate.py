"""claim_gate.mjs: the collector for the Jev stage (staged review). It reads claims.json or the built page, resolves each cited source to
its text, and hands a claim set to own-infoarch-author's claim_judge.py. No test here calls the live service: the judged cases pre-fill
the shared ledger (a cache hit needs no key and no network), and the not-run cases stop before the network. All text is invented."""
import json
import os
import subprocess
import sys
from pathlib import Path

import pytest

HERE = Path(__file__).resolve().parent
SCRIPTS = HERE.parent
SKILLS = SCRIPTS.parents[1]
GATE = SCRIPTS / 'claim_gate.mjs'
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(SKILLS / 'own-design-author/scripts'))
sys.path.insert(0, str(SKILLS / 'own-infoarch-author/scripts'))
import judgment_ledger as jl  # noqa: E402

NO_KEY_FILE = Path('/nonexistent/claim-gate-tests/no-typesafe-key')    # never created: the client finds no key
BLACKHOLE_PROXY = {name: 'http://127.0.0.1:9' for name in ('HTTPS_PROXY', 'https_proxy', 'HTTP_PROXY', 'http_proxy')}    # a closed local port
TRIAL = '# 試用\n\n## terms\n\n無料の試用期間は 14 日間です。期間が終わると月額 980 円がかかります。\n\n## stop\n\n解約はいつでもできます。\n'
PAGE = '''<!doctype html><html><head><title>x</title><style>.a{color:red}</style><script>var t = "これは文ではありません。";</script></head><body>
<section data-section="hero"><h1>14日間は無料で試せます</h1><p data-proof="docs/trial.md#terms">無料の試用期間は14日間です。月額は980円です。</p>
<p>業界 No.1 の実績があります。</p><p hidden>隠れた文の例です。</p><style>.b{color:blue}</style><script>var u = "本文ではない文字列です。";</script></section>
<section data-section="cta"><p data-sample="true">見本：A さんは満足しています。</p><a href="#">資料請求</a><p>解約はいつでもできます。</p></section></body></html>'''


@pytest.fixture
def repo(tmp_path):
    root = tmp_path / 'repo'
    (root / 'docs').mkdir(parents=True)
    (root / 'docs/trial.md').write_text(TRIAL, encoding='utf-8')
    return root


def env(**extra):
    # The conftest already isolates os.environ (no key, an absent key file, a closed proxy port); keep that isolation here too, because a
    # test that stripped TYPESAFE_* fell back to the default key file in the home directory and made live calls.
    e = {k: v for k, v in os.environ.items() if not k.startswith('TYPESAFE')}
    return {**e, 'TYPESAFE_API_KEY_FILE': str(NO_KEY_FILE), **BLACKHOLE_PROXY, **extra}


def gate(*args, cwd=None, environ=None):
    r = subprocess.run(['node', str(GATE), *map(str, args)], capture_output=True, text=True, cwd=cwd, env=environ or env())
    return r.returncode, r.stdout, r.stderr


def emit(tmp_path, mode, *args):
    out = tmp_path / 'set.json'
    rc, _, err = gate(mode, *args, '--emit-set', out)
    assert rc == 0, err
    return json.loads(out.read_text(encoding='utf-8'))


def report_of(repo, page, mode='page'):
    """Where the run keeps its report of `page`: under the repository's build entry, never beside the page."""
    import hashlib
    key = hashlib.sha256(str(Path(page).resolve()).encode()).hexdigest()[:16]
    return Path(repo) / 'ux/build/jev-reports' / f'{mode}-{key}.json'


def write_page(tmp_path, html=PAGE):
    p = tmp_path / 'index.html'
    p.write_text(html, encoding='utf-8')
    return p


# ---- collecting the page ----

def test_a_marked_block_is_one_item_with_its_sources_and_the_rest_are_sentences(tmp_path, repo):
    cs = emit(tmp_path, 'page', write_page(tmp_path), '--repo', repo)
    by_text = {i['text']: i for i in cs['items']}
    marked = by_text['無料の試用期間は14日間です。月額は980円です。']
    assert marked['marks']['proof'] and marked['sources'][0]['ref'] == 'docs/trial.md#terms' and '14 日間' in marked['sources'][0]['text']
    assert marked['section'] == 'hero' and all(i['kind'] == 'sentence' for i in cs['items'])
    assert '業界 No.1 の実績があります。' in by_text and not by_text['業界 No.1 の実績があります。']['sources']
    assert by_text['見本：A さんは満足しています。']['marks']['sample']


def test_what_a_reader_does_not_see_is_not_judged(tmp_path, repo):
    texts = [i['text'] for i in emit(tmp_path, 'page', write_page(tmp_path), '--repo', repo)['items']]
    assert not any('隠れた' in t or 'これは文ではありません' in t or '本文ではない' in t or 'color' in t for t in texts)


def test_short_labels_are_not_sentences(tmp_path, repo):
    texts = [i['text'] for i in emit(tmp_path, 'page', write_page(tmp_path, '<p>OK</p><p>無料で始められます</p>'), '--repo', repo)['items']]
    assert texts == ['無料で始められます']


def test_ids_survive_an_insertion_so_unchanged_sentences_keep_their_cache(tmp_path, repo):
    a = {i['text']: i['id'] for i in emit(tmp_path, 'page', write_page(tmp_path), '--repo', repo)['items']}
    inserted = PAGE.replace('<p>業界 No.1', '<p>新しく足した文です。</p><p>業界 No.1')
    b = {i['text']: i['id'] for i in emit(tmp_path, 'page', write_page(tmp_path, inserted), '--repo', repo)['items']}
    assert all(b[t] == i for t, i in a.items()) and '新しく足した文です。' in b


def test_the_section_text_is_the_context_of_each_sentence(tmp_path, repo):
    item = next(i for i in emit(tmp_path, 'page', write_page(tmp_path), '--repo', repo)['items'] if i['text'].startswith('解約は'))
    assert item['section'] == 'cta' and '資料請求' in item['section_text'] and '無料の試用期間' not in item['section_text']


def test_a_ref_that_cannot_be_read_is_unresolved_not_empty(tmp_path, repo):
    html = '<p data-proof="docs/missing.md#x">無料の試用期間は14日間です。</p><p data-proof="https://example.test/a">事例は 3 件あります。</p>'
    cs = emit(tmp_path, 'page', write_page(tmp_path, html), '--repo', repo)
    assert [s['text'] for i in cs['items'] for s in i['sources']] == [None, None]
    assert all(s['unresolved'] for i in cs['items'] for s in i['sources'])


def test_a_url_body_can_be_given_by_spans_and_overrides_nothing_else(tmp_path, repo):
    spans = tmp_path / 'spans.json'
    spans.write_text(json.dumps({'https://example.test/a': '事例は 3 件あります。'}), encoding='utf-8')
    html = '<p data-proof="https://example.test/a docs/trial.md#stop">事例は 3 件あります。</p>'
    cs = emit(tmp_path, 'page', write_page(tmp_path, html), '--repo', repo, '--spans', spans)
    assert [s['text'] is not None for s in cs['items'][0]['sources']] == [True, True]


# ---- collecting the outline's claims ----

def test_outline_claims_are_resolved_and_carry_the_proof_scope(tmp_path, repo):
    claims = tmp_path / 'claims.json'
    claims.write_text(json.dumps({'schema': 1, 'scope': 'o-1', 'claims': [
        {'id': 'c-1', 'text': '14日間は無料で試せます', 'proofs': [{'ref': 'docs/trial.md#terms', 'quote': '無料の試用期間は 14 日間です'}]},
        {'id': 'c-2', 'text': '解約はいつでもできます', 'proofs': ['docs/trial.md#stop']}]}), encoding='utf-8')
    cs = emit(tmp_path, 'outline', '--claims', claims, '--repo', repo)
    assert cs['scope'] == 'o-1' and [i['id'] for i in cs['items']] == ['c-1', 'c-2'] and all(i['kind'] == 'claim' for i in cs['items'])
    assert cs['items'][0]['sources'][0]['quote'].startswith('無料の試用期間')
    assert '解約はいつでも' in cs['items'][1]['sources'][0]['text']


def test_the_outlines_proof_scope_reaches_the_judge_as_context(tmp_path, repo):
    from test_outline_check import outline_yaml
    outline = tmp_path / 'outline.yaml'
    outline.write_text(outline_yaml(extra='proof_scope:\n  - {ref: docs/trial.md#terms, who: 新規の方, n: 120, when: 2026-10, how: 申込みの集計}\n'), encoding='utf-8')
    html = '<p data-proof="docs/trial.md#terms">無料の試用期間は14日間です。</p>'
    cs = emit(tmp_path, 'page', write_page(tmp_path, html), '--repo', repo, '--outline', outline)
    assert cs['scope'] == 'o-1' and 'who: 新規の方' in cs['items'][0]['sources'][0]['scope'] and 'n: 120' in cs['items'][0]['sources'][0]['scope']


def test_a_bad_claims_file_stops_with_exit_2(tmp_path, repo):
    claims = tmp_path / 'claims.json'
    claims.write_text(json.dumps({'schema': 1, 'scope': 'o', 'claims': [{'id': 'a', 'text': 'x', 'proofs': []}, {'id': 'a', 'text': 'y'}]}), encoding='utf-8')
    rc, _, err = gate('outline', '--claims', claims, '--repo', repo)
    assert rc == 2 and '重なっている' in err


# ---- the whole path, without the network ----

def prefill(set_path, repo, score=0.1, scores=None):
    """Record a ledger answer for every question the engine will ask (the test double for 'asked before')."""
    import claim_judge as cj
    cs = json.loads(Path(set_path).read_text(encoding='utf-8'))
    pol, cfg = jl.load_policy(), cj.policy()
    cands = [c for c, _ in cj.candidates(cs['items'], cs['scope'], jl, pol, cfg)]
    rows = [{'candidate': c, 'score': (scores or {}).get(c['input']['kind'], score)} for c in cands]
    path = repo / 'ux/judgments.json'
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps({'schema_version': 3, 'policy': pol, 'rows': rows, 'holdout': {'source': 'unmeasured'}}), encoding='utf-8')
    return len(rows)


def test_a_page_whose_judgments_are_all_recorded_and_low_passes_without_a_key(tmp_path, repo):
    page = write_page(tmp_path)
    cs = tmp_path / 'set.json'
    gate('page', page, '--repo', repo, '--emit-set', cs)
    n = prefill(cs, repo)
    rc, out, err = gate('page', page, '--repo', repo)
    data = json.loads(out)
    assert rc == 0 and data['status'] == 'clean' and data['budget']['cached'] == n and data['budget']['pending'] == 0, err


def test_an_edited_sentence_is_uncached_so_without_execute_it_is_not_run(tmp_path, repo):
    page = write_page(tmp_path)
    cs = tmp_path / 'set.json'
    gate('page', page, '--repo', repo, '--emit-set', cs)
    prefill(cs, repo)
    write_page(tmp_path, PAGE.replace('業界 No.1 の実績があります。', '業界で長く続けてきた実績があります。'))
    rc, out, err = gate('page', page, '--repo', repo)
    assert rc == 2 and json.loads(out)['status'] == 'not-run' and '未測定' in err


def test_a_high_jev_score_is_advisory_it_informs_and_does_not_block(tmp_path, repo):
    page = write_page(tmp_path)
    cs = tmp_path / 'set.json'
    gate('page', page, '--repo', repo, '--emit-set', cs)
    prefill(cs, repo, scores={'page-absolute-wording': 0.9})
    rc, out, err = gate('page', page, '--repo', repo)
    data = json.loads(out)
    flags = [f for f in data['flags'] if f['state'] == 'open']
    assert rc == 0 and data['status'] == 'advisory' and data['open'] == 0 and data['open_advisory'] == len(flags) > 0, err
    assert all(f['code'] == 'page-absolute-wording' and f['blocking'] is False for f in flags)
    assert '参考' in err and '止めない' in err and 'bound_sha256' not in err


def test_a_mechanical_flag_blocks_and_a_recorded_reason_releases_it(tmp_path, repo):
    page = write_page(tmp_path, '<p data-proof="docs/trial.md#terms">無料の試用期間は30日間です。</p>')
    rc, out, err = gate('page', page, '--repo', repo)
    flags = [f for f in json.loads(out)['flags'] if f['state'] == 'open']
    assert rc == 1 and flags and all(f['code'] == 'number-not-in-source' and f['blocking'] for f in flags) and 'bound_sha256' in err
    records = [{'id': f['id'], 'title': f['text'], 'state': 'accepted', 'reason': '30 日は別の契約の条件で、本文で示している', 'bound_sha256': f['bound_sha256']} for f in flags]
    (tmp_path / 'jev-dispositions.json').write_text(json.dumps({'schema': 1, 'dispositions': records}), encoding='utf-8')
    cs = tmp_path / 'set.json'
    gate('page', page, '--repo', repo, '--emit-set', cs)
    prefill(cs, repo)
    rc, out, err = gate('page', page, '--repo', repo)
    assert rc == 0 and json.loads(out)['open'] == 0, err


def test_without_a_key_the_run_is_not_run(tmp_path, repo):
    page = write_page(tmp_path)
    rc, out, err = gate('page', page, '--repo', repo, '--execute', '--usage-ledger', tmp_path / 'usage.json',
                        environ=env(TYPESAFE_API_KEY_FILE=str(tmp_path / 'absent')))
    assert rc == 2 and json.loads(out)['status'] == 'not-run'


def test_a_missing_interpreter_is_not_run_not_a_pass(tmp_path, repo):
    rc, _, err = gate('page', write_page(tmp_path), '--repo', repo, environ=env(CLAIM_GATE_PYTHON=str(tmp_path / 'no-python')))
    assert rc == 2


def test_a_page_with_no_sentences_is_not_run(tmp_path, repo):
    rc, out, _ = gate('page', write_page(tmp_path, '<p>OK</p>'), '--repo', repo)
    assert rc == 2 and json.loads(out)['status'] == 'not-run'


def test_a_key_file_in_home_is_never_read_by_the_default_test_environment(tmp_path, repo):
    """The product-session incident: the default key file was still present and a test run made live calls."""
    home = tmp_path / 'home'
    (home / '.config/typesafe').mkdir(parents=True)
    (home / '.config/typesafe/api-key').write_text('canary-not-a-real-key', encoding='utf-8')
    python = subprocess.run(['sh', str(SKILLS / 'own-design-author/scripts/dependency-python')], capture_output=True, text=True, env=env()).stdout.strip()
    subprocess.run(['git', 'init', '-q', str(repo)], check=True)    # the ledger preflight needs a git repo; without one the run stops before the key is ever looked up
    rc, out, err = gate('page', write_page(tmp_path), '--repo', repo, '--execute', '--usage-ledger', tmp_path / 'usage.json',
                        environ=env(HOME=str(home), CLAIM_GATE_PYTHON=python))    # the interpreter is found with the real HOME, then HOME moves
    assert rc == 2 and 'auth-unavailable' in json.loads(out or '{}').get('reason', err)


# ---- the mechanical number check across several cited sources (page mode, end to end) ----

PRODUCT = json.dumps({'plan': {'price_yen': 980, 'seats': 5}}, ensure_ascii=False, indent=2)


def two_source_page(sentence):
    return f'<p data-proof="docs/trial.md#terms docs/dictionary/product.json">{sentence}</p>'


def test_a_number_held_only_by_the_second_cited_source_is_not_blocked(tmp_path, repo):
    (repo / 'docs/dictionary').mkdir()
    (repo / 'docs/dictionary/product.json').write_text(PRODUCT, encoding='utf-8')
    rc, out, err = gate('page', write_page(tmp_path, two_source_page('無料の試用期間は14日間で、その後は月額980円です。')), '--repo', repo)
    flags = json.loads(out)['flags']
    assert not [f for f in flags if f['code'] == 'number-not-in-source'], err
    assert rc == 2 and 'number' not in err    # mechanical passed; only the uncached Jev judgments are missing


def test_a_number_held_by_no_cited_source_is_one_finding_naming_all_of_them(tmp_path, repo):
    (repo / 'docs/dictionary').mkdir()
    (repo / 'docs/dictionary/product.json').write_text(PRODUCT, encoding='utf-8')
    rc, out, err = gate('page', write_page(tmp_path, two_source_page('無料の試用期間は30日間です。')), '--repo', repo)
    flags = [f for f in json.loads(out)['flags'] if f['code'] == 'number-not-in-source']
    assert rc == 1 and len(flags) == 1 and flags[0]['refs'] == ['docs/trial.md#terms', 'docs/dictionary/product.json']
    assert 'docs/trial.md#terms' in err and 'docs/dictionary/product.json' in err


def test_an_open_flag_whose_record_does_not_fit_says_why_in_the_report(tmp_path, repo):
    """A record that exists but does not release the flag (stale hash, no reason) used to look like "no record" in the human report."""
    page = write_page(tmp_path)
    cs = tmp_path / 'set.json'
    gate('page', page, '--repo', repo, '--emit-set', cs)
    page = write_page(tmp_path, '<p data-proof="docs/trial.md#terms">無料の試用期間は30日間です。</p>')
    flags = [f for f in json.loads(gate('page', page, '--repo', repo)[1])['flags'] if f['state'] == 'open']
    records = [{'id': f['id'], 'title': f['text'], 'state': 'accepted', 'reason': '理由', 'bound_sha256': '0' * 64} for f in flags]
    (tmp_path / 'jev-dispositions.json').write_text(json.dumps({'schema': 1, 'dispositions': records}), encoding='utf-8')
    rc, out, err = gate('page', page, '--repo', repo)
    assert rc == 1 and '記録の bound_sha256 が今の文・根拠と違う' in err


# ---- the redesign, end to end ----

BUTTONS = ('<section data-section="hero"><p>小さな医院を営む方へ</p><button class="cta">14 日間無料で試す</button>'
           '<div role="button">資料を 3 分で請求</div><p>14日間は無料です。<a href="#t">料金の詳しい条件はこちら</a></p></section>')


def test_a_button_a_link_label_and_a_role_button_are_interactive_labels_and_a_paragraph_is_not(tmp_path, repo):
    items = {i['text']: i for i in emit(tmp_path, 'page', write_page(tmp_path, BUTTONS), '--repo', repo)['items']}
    assert items['14 日間無料で試す']['interactive'] is True
    assert items['資料を 3 分で請求']['interactive'] is True
    assert items['小さな医院を営む方へ']['interactive'] is False
    assert items['14日間は無料です。']['interactive'] is False, 'a sentence in a paragraph is a sentence, even when the paragraph holds a link'


# A control's text is never asked the dropped-condition / absolute-wording questions, whatever words it holds and wherever it sits:
# the answer is decided per character of text, not per block (a link next to other text shares its block with that text).
CTA_PAGE = ('<section data-section="a"><div class="row"><span>今なら無料。</span><a class="btn" href="#x">無料で申し込む</a></div></section>'
            '<section data-section="b"><div><a class="btn" href="#x">無料で申し込む</a> <small>※お申し込みの前にご確認ください</small></div></section>'
            '<section data-section="c"><p>まずは<a href="#x">無料で申し込む</a></p></section>'
            '<section data-section="d"><div data-action="act-1"><span>無料で申し込む</span></div></section>'
            '<section data-section="e"><div data-cta><span>無料で試す</span></div></section>'
            '<section data-section="f"><p>詳しくは<a href="#x">料金のページ</a>をご覧ください。</p></section>'
            '<section data-section="g"><form><input type="submit" value="無料で申し込む"><input type="button" value="無料で試す"></form></section>')


def questions_asked(tmp_path, repo, html):
    """-> {text: [page kinds the planner would ask]} for a page, with no model (claim_judge.plan on the collected set)."""
    import claim_judge
    items = emit(tmp_path, 'page', write_page(tmp_path, html), '--repo', repo)['items']
    cfg = claim_judge.policy()
    class _L:    # only the kinds matter here
        @staticmethod
        def candidate(kind, ident, text, ctx, policy=None):
            return (kind, text)
    out, _ = claim_judge.plan(items, 'page', _L, {}, cfg)
    asked = {}
    for (kind, text), _flag in out:
        asked.setdefault(text, []).append(kind)
    return items, asked


def condition_questions(asked):
    return {t: k for t, k in asked.items() if 'page-dropped-condition' in k or 'page-absolute-wording' in k}


def test_the_text_of_a_control_is_never_asked_a_condition_question_whatever_its_words(tmp_path, repo):
    items, asked = questions_asked(tmp_path, repo, f'<html><body>{CTA_PAGE}</body></html>')
    wrong = {t for t in condition_questions(asked) if '申し込む' in t or '無料で試す' in t}
    assert not wrong, f'condition questions asked of control text: {wrong}'


def test_a_short_offer_line_beside_a_button_is_still_asked_because_its_conditions_may_be_elsewhere(tmp_path, repo):
    _, asked = questions_asked(tmp_path, repo, f'<html><body>{CTA_PAGE}</body></html>')
    assert 'page-dropped-condition' in asked['今なら無料。'] and 'page-absolute-wording' in asked['今なら無料。']


def test_an_outline_marked_cta_is_a_control_even_inside_a_plain_element(tmp_path, repo):
    items = emit(tmp_path, 'page', write_page(tmp_path, f'<html><body>{CTA_PAGE}</body></html>'), '--repo', repo)['items']
    by_section = {i['section']: i for i in items}
    assert by_section['d']['interactive'] is True and by_section['e']['interactive'] is True


def test_a_sentence_that_holds_a_link_keeps_its_words_outside_the_link_for_the_question(tmp_path, repo):
    items, asked = questions_asked(tmp_path, repo, '<html><body><section data-section="a"><p>14日間は無料です。<a href="#t">条件はこちら</a></p></section></body></html>')
    assert 'page-dropped-condition' in asked['14日間は無料です。']


def test_a_link_that_is_the_whole_block_is_a_label(tmp_path, repo):
    items = emit(tmp_path, 'page', write_page(tmp_path, '<ul><li><a href="/p">料金のご案内を見る</a></li></ul>'), '--repo', repo)['items']
    assert [i['interactive'] for i in items] == [True]


def test_the_interactive_tags_come_from_the_policy(tmp_path, repo, monkeypatch):
    import re
    policy = SKILLS / 'own-design-author/references/execution-policy.json'
    doc = json.loads(policy.read_text(encoding='utf-8'))
    assert doc['claim_gate']['interactive_tags'] == ['a', 'button'] and doc['claim_gate']['interactive_roles'] == ['button', 'link']
    src = (SCRIPTS / 'claim_gate.mjs').read_text(encoding='utf-8')
    assert not re.search(r"""['"]button['"]\s*,\s*['"]a['"]|\[\s*['"]a['"]\s*,\s*['"]button""", src.replace('"button",\n  "br"', '')), 'the tag list must not be a literal in the collector'


def test_the_run_writes_a_report_in_the_build_entry_that_names_the_page_it_judged(tmp_path, repo):
    import hashlib
    page = write_page(tmp_path)
    cs = tmp_path / 'set.json'
    gate('page', page, '--repo', repo, '--emit-set', cs)
    prefill(cs, repo, scores={'page-absolute-wording': 0.9})
    rc, out, err = gate('page', page, '--repo', repo)
    report = json.loads(report_of(repo, page).read_text(encoding='utf-8'))
    assert rc == 0 and report['page_sha256'] == hashlib.sha256(page.read_bytes()).hexdigest() and report['mode'] == 'page'
    assert report['status'] == 'advisory' and report['exit_code'] == 0
    assert report['findings'] and all(f['code'] == 'page-absolute-wording' and f['state'] == 'open' and f['blocking'] is False for f in report['findings'])
    assert {'id', 'text', 'score'} <= set(report['findings'][0])


def test_a_run_that_did_not_run_still_writes_a_report_that_says_why(tmp_path, repo):
    page = write_page(tmp_path)
    rc, out, err = gate('page', page, '--repo', repo)            # nothing cached, no --execute
    report = json.loads(report_of(repo, page).read_text(encoding='utf-8'))
    assert rc == 2 and report['status'] == 'not-run' and report['exit_code'] == 2 and report['reason'] and report['findings'] == []


def test_the_report_goes_where_report_says(tmp_path, repo):
    site = tmp_path / 'site'
    site.mkdir()
    page = write_page(site)
    where = tmp_path / 'elsewhere' / 'r.json'
    where.parent.mkdir()
    gate('page', page, '--repo', repo, '--report', where)
    assert where.exists() and not (site / 'jev-report.json').exists() and not report_of(repo, page).exists()


def test_an_input_error_still_leaves_a_not_run_report_not_a_stale_one(tmp_path, repo):
    page = write_page(tmp_path)
    old = report_of(repo, page)
    old.parent.mkdir(parents=True)
    old.write_text(json.dumps({'schema': 1, 'status': 'clean', 'exit_code': 0}), encoding='utf-8')
    rc, _, _ = gate('page', page, '--repo', repo, '--spans', tmp_path / 'no-such-spans.json')    # an input error, after the report's place is known
    report = json.loads(old.read_text(encoding='utf-8'))
    assert rc == 2 and report['status'] == 'not-run'


def test_the_report_names_what_was_left_out_of_jev(tmp_path, repo):
    page = write_page(tmp_path, BUTTONS)
    cs = tmp_path / 'set.json'
    gate('page', page, '--repo', repo, '--emit-set', cs)
    prefill(cs, repo)
    rc, out, err = gate('page', page, '--repo', repo)
    data = json.loads(out)
    assert rc == 0 and data['jev_skipped']['interactive_label'] == 3 and data['jev_skipped']['no_offer_or_claim'] == 1    # the link in the paragraph is a label too: its policy word 料金 was the defect
    assert 'Jev に送らなかった' in err and 'jev_skipped' in json.loads(report_of(repo, page).read_text(encoding='utf-8'))


def test_a_claim_that_cites_code_is_reported_as_skipped_and_still_checked_mechanically(tmp_path, repo):
    (repo / 'src').mkdir()
    (repo / 'src/service.ts').write_text('export const TRIAL_DAYS = 14;\n', encoding='utf-8')
    claims = tmp_path / 'claims.json'
    claims.write_text(json.dumps({'schema': 1, 'scope': 'o', 'claims': [
        {'id': 'c-code', 'text': '無料の試用は 14 日間です', 'proofs': ['src/service.ts']},
        {'id': 'c-doc', 'text': '無料の試用期間は 14 日間です', 'proofs': ['docs/trial.md#terms']}]}), encoding='utf-8')
    cs = tmp_path / 'set.json'
    gate('outline', '--claims', claims, '--repo', repo, '--emit-set', cs)
    prefill(cs, repo)
    rc, out, err = gate('outline', '--claims', claims, '--repo', repo)
    data = json.loads(out)
    assert rc == 0 and [s['id'] for s in data['jev_skipped']['code_source']] == ['c-code'] and 'コード' in err
    bad = tmp_path / 'bad.json'
    bad.write_text(json.dumps({'schema': 1, 'scope': 'o', 'claims': [{'id': 'c-code', 'text': '無料の試用は 30 日間です', 'proofs': ['src/service.ts']}]}), encoding='utf-8')
    rc, out, err = gate('outline', '--claims', bad, '--repo', repo)
    assert rc == 1 and json.loads(out)['flags'][0]['code'] == 'number-not-in-source'


def test_an_unresolved_url_cleared_by_a_co_cited_source_is_named_not_hidden(tmp_path, repo):
    html = '<p data-proof="docs/trial.md#terms https://example.test/terms">無料の試用期間は14日間です。</p>'
    page = write_page(tmp_path, html)
    cs = tmp_path / 'set.json'
    gate('page', page, '--repo', repo, '--emit-set', cs)
    prefill(cs, repo)
    rc, out, err = gate('page', page, '--repo', repo)
    data = json.loads(out)
    assert rc == 0 and data['cleared_unresolved'][0]['refs'] == ['https://example.test/terms'] and 'https://example.test/terms' in err


# ---- the report never lands beside the page: a page in a deploy source folder would ship it (and it carries sentence excerpts) ----

def snapshot(folder):
    return sorted(str(p.relative_to(folder)) for p in Path(folder).rglob('*'))


def test_a_page_in_a_nested_folder_leaves_no_file_in_that_folder(tmp_path, repo):
    nested = tmp_path / 'site' / 'public' / 'lp'
    nested.mkdir(parents=True)
    page = nested / 'index.html'
    page.write_text(PAGE, encoding='utf-8')
    before = snapshot(tmp_path / 'site')
    rc, out, err = gate('page', page, '--repo', repo)
    assert rc == 2                                                  # nothing cached, no --execute: the report says so, and is still written
    assert snapshot(tmp_path / 'site') == before, 'the run wrote a file into the page\'s folder'
    assert json.loads(report_of(repo, page).read_text(encoding='utf-8'))['status'] == 'not-run'


def test_the_default_report_folder_ignores_itself_so_it_is_never_committed(tmp_path, repo):
    page = write_page(tmp_path)
    gate('page', page, '--repo', repo)
    folder = report_of(repo, page).parent
    assert (folder / '.gitignore').read_text(encoding='utf-8').strip() == '*'
    subprocess.run(['git', 'init', '-q', str(repo)], check=True)
    ignored = subprocess.run(['git', '-C', str(repo), 'check-ignore', '-q', str(report_of(repo, page).relative_to(repo))])
    assert ignored.returncode == 0, 'the report would be committed'


def test_report_may_not_name_a_place_inside_the_pages_folder(tmp_path, repo):
    page = write_page(tmp_path)
    for target in (tmp_path / 'jev-report.json', tmp_path / 'sub' / 'r.json'):
        rc, out, err = gate('page', page, '--repo', repo, '--report', target)
        assert rc == 2 and '--report' in err and not target.exists(), err


def test_the_outline_report_does_not_sit_beside_the_claims_file_either(tmp_path, repo):
    claims = tmp_path / 'claims' / 'claims.json'
    claims.parent.mkdir()
    claims.write_text(json.dumps({'scope': 'lp-demo', 'claims': [{'id': 'c-1', 'text': '14日間は無料で試せます', 'proofs': ['docs/trial.md#terms']}]}), encoding='utf-8')
    before = snapshot(claims.parent)
    gate('outline', '--claims', claims, '--repo', repo)
    assert snapshot(claims.parent) == before
    assert report_of(repo, claims, mode='outline').exists()
