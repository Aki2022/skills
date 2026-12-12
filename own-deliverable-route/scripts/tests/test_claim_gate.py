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


def test_a_high_score_blocks_and_a_recorded_reason_releases_it(tmp_path, repo):
    page = write_page(tmp_path)
    cs = tmp_path / 'set.json'
    gate('page', page, '--repo', repo, '--emit-set', cs)
    prefill(cs, repo, scores={'page-absolute-wording': 0.9})
    rc, out, err = gate('page', page, '--repo', repo)
    flags = [f for f in json.loads(out)['flags'] if f['state'] == 'open']
    assert rc == 1 and flags and all(f['code'] == 'page-absolute-wording' for f in flags) and 'bound_sha256' in err
    records = [{'id': f['id'], 'title': f['text'], 'state': 'accepted', 'reason': '比較の基準を本文で示している', 'bound_sha256': f['bound_sha256']} for f in flags]
    (tmp_path / 'jev-dispositions.json').write_text(json.dumps({'schema': 1, 'dispositions': records}), encoding='utf-8')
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
    prefill(cs, repo, scores={'page-absolute-wording': 0.9})
    flags = [f for f in json.loads(gate('page', page, '--repo', repo)[1])['flags'] if f['state'] == 'open']
    records = [{'id': f['id'], 'title': f['text'], 'state': 'accepted', 'reason': '理由', 'bound_sha256': '0' * 64} for f in flags]
    (tmp_path / 'jev-dispositions.json').write_text(json.dumps({'schema': 1, 'dispositions': records}), encoding='utf-8')
    rc, out, err = gate('page', page, '--repo', repo)
    assert rc == 1 and '記録の bound_sha256 が今の文・根拠と違う' in err
