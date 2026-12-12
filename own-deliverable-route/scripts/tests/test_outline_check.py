"""outline_check.mjs: the outline and its built page are checked and listed by machine.

Each check is shown to go red on its own fixture (and only its own check goes red); a green fixture passes.
The fixtures are tiny synthetic pages generated here (placeholder content only). Tests that need a browser
skip with an explicit reason when node or Playwright is missing; the others never need one.
"""
import base64
import json
import os
import shutil
import subprocess
from pathlib import Path

import pytest

HERE = Path(__file__).resolve().parent
SCRIPTS = HERE.parent
SKILL = SCRIPTS.parent
CHECK = SCRIPTS / 'outline_check.mjs'
LIB = SCRIPTS / 'outline_lib.mjs'
FIXTURE_TYPES = HERE / 'fixtures' / 'types'
REAL_TYPES = SKILL / 'references' / 'types'
TEMPLATE = SKILL / 'assets' / 'outline.template.yaml'
PW_HOME = Path(os.environ.get('OWN_PLAYWRIGHT_HOME') or Path.home() / '.cache' / 'own-playwright')

PIXEL = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==')
ROOT_CSS = ':root{--c-main:#123456;--c-text:rgb(10 10 10);--c-bg:hsl(0 0% 100%)} body{margin:0;color:var(--c-text);background:var(--c-bg);font:16px sans-serif} a{color:var(--c-main)}'
MINI = ['a-top', 'b-mid', 'c-more', 'd-end']
BUTTONS = ['a-top', 'c-more', 'd-end']
LABEL = '申し込む'


# ---------------------------------------------------------------- helpers

def node(*args, cwd=None):
    r = subprocess.run(['node', *map(str, args)], capture_output=True, text=True, cwd=cwd)
    return r.returncode, r.stdout, r.stderr


def lib_eval(expr):
    """Run a JS expression that may use the library's exports (no browser). Returns the JSON-decoded result."""
    code = f'import * as L from {json.dumps(LIB.as_uri())}; const out = await ({expr}); console.log(JSON.stringify(out ?? null));'
    rc, out, err = node('--input-type=module', '-e', code)
    assert rc == 0, err
    return json.loads(out)


def mod_eval(module, expr):
    """lib_eval for another module of the scripts dir (page_checks, brand_source)."""
    code = f'import * as M from {json.dumps((SCRIPTS / module).as_uri())}; const out = await ({expr}); console.log(JSON.stringify(out ?? null));'
    rc, out, err = node('--input-type=module', '-e', code)
    assert rc == 0, err
    return json.loads(out)


def lib_error(expr):
    code = f'import * as L from {json.dumps(LIB.as_uri())}; try {{ await ({expr}); console.log("NO-ERROR"); }} catch (e) {{ console.log(e.constructor.name + ": " + e.message); }}'
    rc, out, err = node('--input-type=module', '-e', code)
    assert rc == 0, err
    return out.strip()


def page_html(order=None, buttons=BUTTONS, labels=None, css=ROOT_CSS, head='', body='', proof='data-proof="src-1"', section_extra=None, header_button=True, mark='data-section'):
    order = MINI if order is None else order
    labels = labels or {}
    parts = []
    for sid in order:
        btn = f'<a href="#" data-action="act-1">{labels.get(sid, LABEL)}</a>' if sid in buttons else ''
        extra = (section_extra or {}).get(sid, '')
        parts.append(f'<section {mark}="{sid}"><h2>見出し {sid}</h2><p {proof}>仮の文</p>{btn}{extra}</section>')
    hb = f'<a href="#" data-action="act-1">{LABEL}</a>' if header_button else ''
    return (f'<!doctype html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">'
            f'<title>t</title><style>{css}</style>{head}</head><body><header>{hb}</header><main>{"".join(parts)}</main>{body}</body></html>')


def outline_yaml(type_='mini', brand='default', sections='', variant='', label=LABEL, message='val-1', extra='', proofs='[prf-1]'):
    brand_line = f'brand: {brand}\n' if brand is not None else ''
    return (f'id: o-1\ntype: {type_}\n{brand_line}target: seg-1\naction:\n  id: act-1\n  label: {label}\n'
            f'message:\n  id: msg-1\n  value: {message}\n  proofs: {proofs}\n  compares: []\ntone: 仮\n'
            f'sections:\n{sections}variant:\n{variant or "  base:\n  changes: []"}\n{extra}')


@pytest.fixture(scope='session')
def pw_dir():
    if shutil.which('node') is None:
        pytest.skip('node is not installed')
    versions = sorted(p.name for p in PW_HOME.iterdir() if (p / 'node_modules/playwright').is_dir()) if PW_HOME.is_dir() else []
    if not versions:
        pytest.skip(f'no Playwright is installed under {PW_HOME}')
    d = PW_HOME / versions[-1]
    probe = f'import {{createRequire}} from "node:module"; const r = createRequire({json.dumps(str(d / "node_modules") + "/")}); const b = await r("playwright").chromium.launch(); await b.close();'
    rc, _, err = node('--input-type=module', '-e', probe)
    if rc != 0:
        pytest.skip(f'Playwright cannot launch a browser here: {err[:120]}')
    return d


@pytest.fixture
def work(tmp_path):
    (tmp_path / 'p.png').write_bytes(PIXEL)
    return tmp_path


def run_check(pw, work, html, outline=None, types=FIXTURE_TYPES, extra=()):
    (work / 'index.html').write_text(html, encoding='utf-8')
    (work / 'outline.yaml').write_text(outline if outline is not None else outline_yaml(), encoding='utf-8')
    ledger = work / 'ledger.json'
    rc, out, err = node(CHECK, pw, work / 'outline.yaml', work / 'index.html', '--types', types, '--ledger', ledger, *extra)
    data = json.loads(ledger.read_text(encoding='utf-8')) if ledger.exists() else None
    return rc, data, out + err


def failed(data):
    return sorted(k for k, v in data['checks'].items() if not v['ok'])


# ---------------------------------------------------------------- green

def test_green_fixture_passes_and_lists_the_page(pw_dir, work):
    html = page_html(section_extra={'a-top': '<img src="p.png" alt="" width="40" height="40">'}, head='<link rel="stylesheet" href="s.css">')
    (work / 's.css').write_text('.x{margin:0;border:1px solid var(--c-main)} #fade{padding:0}', encoding='utf-8')
    rc, d, out = run_check(pw_dir, work, html)
    assert rc == 0, out
    assert failed(d) == []
    assert d['id'] == 'o-1' and d['type'] == 'mini' and d['brand'] == 'default'
    assert d['message']['id'] == 'msg-1' and d['variant'] == {'base': None, 'changes': []}
    assert [s['id'] for s in d['sections']] == MINI and [s['order'] for s in d['sections']] == [1, 2, 3, 4]
    assert [a['section'] for a in d['actions']] == [None, 'a-top', 'c-more', 'd-end']  # header action has no section
    assert all(a['id'] == 'act-1' and a['label'] == LABEL for a in d['actions'])
    assert d['proofs'][0] == {'section': 'a-top', 'text': '仮の文', 'source': 'src-1'}
    assert d['counts'] == {'sections': 4, 'actions': 4, 'proofs': 4, 'proposals': 0, 'samples': 0}
    assert d['blockers'] == {'sample': 0, 'proposal': 0, 'core': 0, 'dead_action': 0, 'ungrounded_promise': 0, 'open_facts': 0, 'repo_checks': 1}   # no --repo: the repo's own checks cannot be tied to a tree (test_repo_checks_gate.py)
    assert d['ok'] is True


def test_samples_and_proposals_are_counted_as_shipping_blockers_not_failures(pw_dir, work):
    html = page_html(section_extra={'b-mid': '<p data-sample="true">見本</p><p data-proposal="true">提案の文</p><p data-sample="true">見本 2</p>'})
    rc, d, out = run_check(pw_dir, work, html)
    assert rc == 0, out
    assert d['blockers'] == {'sample': 2, 'proposal': 1, 'core': 0, 'dead_action': 0, 'ungrounded_promise': 0, 'open_facts': 0, 'repo_checks': 1}
    assert d['proposals'][0]['section'] == 'b-mid' and d['proposals'][0]['text'] == '提案の文'
    assert '出荷の前に止まる' in out


def test_missing_brand_is_a_warning_not_a_crash(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=outline_yaml(brand=None))
    assert rc == 0, out
    assert d['brand'] is None
    assert any('brand' in w for w in d['warnings'])


# ---------------------------------------------------------------- red: one fixture per check, and only that check goes red

def test_missing_section_goes_red(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(order=['a-top', 'c-more', 'd-end']))
    assert rc == 1 and failed(d) == ['sections'] and 'b-mid' in d['checks']['sections']['detail']


def test_wrong_order_goes_red(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(order=['a-top', 'b-mid', 'd-end', 'c-more']))
    assert rc == 1 and failed(d) == ['sections'] and '順' in d['checks']['sections']['detail']


def test_extra_section_goes_red(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(order=MINI + ['z-extra']))
    assert rc == 1 and failed(d) == ['sections'] and 'z-extra' in d['checks']['sections']['detail']


def test_only_two_action_buttons_goes_red(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(buttons=['a-top', 'd-end']))
    assert rc == 1 and failed(d) == ['action'] and '2' in d['checks']['action']['detail']


def test_header_button_is_not_counted(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(buttons=['a-top', 'd-end'], header_button=True))
    assert rc == 1 and failed(d) == ['action']  # 2 in sections + 1 in header = 3 marks, but the header one is outside


def test_different_button_label_goes_red(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(labels={'c-more': '申し込みはこちら'}))
    assert rc == 1 and failed(d) == ['action'] and '申し込みはこちら' in d['checks']['action']['detail']


def test_hidden_button_is_not_counted(pw_dir, work):
    html = page_html(buttons=['a-top', 'c-more'], section_extra={'d-end': f'<a href="#" data-action="act-1" style="display:none">{LABEL}</a>'})
    rc, d, out = run_check(pw_dir, work, html)
    assert rc == 1 and failed(d) == ['action']


def test_button_hidden_only_on_a_narrow_screen_goes_red(pw_dir, work):
    css = ROOT_CSS + ' @media (max-width:600px){ .nb{display:none} }'
    html = page_html(buttons=['a-top', 'c-more'], css=css, section_extra={'d-end': f'<a href="#" class="nb" data-action="act-1">{LABEL}</a>'})
    rc, d, out = run_check(pw_dir, work, html)
    assert rc == 1 and failed(d) == ['action'] and '375' in d['checks']['action']['detail']


def test_button_hidden_only_on_a_wide_screen_goes_red(pw_dir, work):
    css = ROOT_CSS + ' @media (min-width:601px){ .wb{display:none} }'
    html = page_html(buttons=['a-top', 'c-more'], css=css, section_extra={'d-end': f'<a href="#" class="wb" data-action="act-1">{LABEL}</a>'})
    rc, d, out = run_check(pw_dir, work, html)
    assert rc == 1 and failed(d) == ['action'] and '1280' in d['checks']['action']['detail'] and '375' not in d['checks']['action']['detail']


def test_corrupt_image_file_goes_red(pw_dir, work):
    (work / 'bad.png').write_bytes(b'not an image')
    rc, d, out = run_check(pw_dir, work, page_html(section_extra={'a-top': '<img src="bad.png" alt="">'}))
    assert rc == 1 and failed(d) == ['images'] and 'bad.png' in d['checks']['images']['detail']


def test_raw_hex_colour_in_a_rule_goes_red(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(css=ROOT_CSS + ' .x{color:#abcdef}'))
    assert rc == 1 and failed(d) == ['colour-by-name'] and '#abcdef' in d['checks']['colour-by-name']['detail']


def test_empty_data_proof_goes_red(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(proof='data-proof=""'))
    assert rc == 1 and failed(d) == ['proof-nonempty']


def test_blank_data_proof_goes_red(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(section_extra={'a-top': '<p data-proof="  ">x</p>'}))
    assert rc == 1 and failed(d) == ['proof-nonempty']


def test_horizontal_overflow_at_1280_goes_red(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(section_extra={'a-top': '<div style="width:1600px;height:10px"></div>'}))
    assert rc == 1 and failed(d) == ['overflow'] and '1280' in d['checks']['overflow']['detail']


def test_horizontal_overflow_only_at_375_goes_red(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(section_extra={'a-top': '<div style="width:600px;height:10px"></div>'}))
    assert rc == 1 and failed(d) == ['overflow'] and '375' in d['checks']['overflow']['detail'] and '1280' not in d['checks']['overflow']['detail']


def test_broken_image_goes_red(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(section_extra={'a-top': '<img src="missing.png" alt="">'}))
    assert rc == 1 and failed(d) == ['images'] and 'missing.png' in d['checks']['images']['detail']


def test_external_request_goes_red(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(head='<link rel="stylesheet" href="https://example.invalid/x.css">'))
    assert rc == 1 and failed(d) == ['network'] and 'example.invalid' in d['checks']['network']['detail']


def test_page_without_any_section_mark_is_an_input_error_not_a_pass(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(mark='data-x'))
    assert rc == 2 and d is None and '節の印' in out


# ---------------------------------------------------------------- outline operations and the type file

def test_omit_move_and_add_decide_the_expected_sections(pw_dir, work):
    sections = ('  - omit: b-mid\n'
                '  - move: {id: d-end, after: a-top}\n'
                '  - add: {id: e-new, after: c-more, role: 仮}\n')
    rc, d, out = run_check(pw_dir, work, page_html(order=['a-top', 'd-end', 'c-more', 'e-new']), outline=outline_yaml(sections=sections))
    assert rc == 0, out
    assert d['expected_sections'] == ['a-top', 'd-end', 'c-more', 'e-new']


def test_page_that_ignores_the_omit_goes_red(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=outline_yaml(sections='  - omit: b-mid\n'))
    assert rc == 1 and failed(d) == ['sections'] and 'b-mid' in d['checks']['sections']['detail']


def test_omitting_a_section_the_type_says_cannot_be_omitted_is_a_warning(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(order=['b-mid', 'c-more', 'd-end'], buttons=['c-more', 'd-end']),
                           outline=outline_yaml(sections='  - omit: a-top\n'))
    assert any('a-top' in w and '省けない' in w for w in d['warnings'])


def test_type_that_allows_one_action_place_passes_with_one_button(pw_dir, work):
    html = page_html(order=['x-one', 'x-two'], buttons=['x-two'], header_button=False)
    rc, d, out = run_check(pw_dir, work, html, outline=outline_yaml(type_='single'))
    assert rc == 0, out


def test_variant_and_message_land_in_the_ledger(pw_dir, work):
    variant = '  base: o-0\n  changes: [message.value, action.label]'
    rc, d, out = run_check(pw_dir, work, page_html(), outline=outline_yaml(variant=variant))
    assert d['variant'] == {'base': 'o-0', 'changes': ['message.value', 'action.label']}


@pytest.mark.parametrize('expr,expected_head', [
    ('L.loadTypeSections("lp", %r)' % str(REAL_TYPES), 'hero'),
    ('L.loadTypeSections("flyer", %r)' % str(REAL_TYPES), 'catch'),
    ('L.loadTypeSections("poster", %r)' % str(REAL_TYPES), 'catch'),
])
def test_real_type_files_give_ids_from_their_tables(expr, expected_head):
    t = lib_eval(expr)
    assert t['sections'][0]['id'] == expected_head and len(t['sections']) >= 4


def test_lp_type_comes_from_the_table_and_poster_is_not_the_flyer():
    lp = lib_eval(f'L.loadTypeSections("lp", {str(REAL_TYPES)!r})')
    ids = [s['id'] for s in lp['sections']]
    assert ids[0] == 'hero' and ids[-1] == 'final-cta' and 'showcase' in ids and lp['minActions'] == 3
    poster = [s['id'] for s in lib_eval(f'L.loadTypeSections("poster", {str(REAL_TYPES)!r})')['sections']]
    flyer = [s['id'] for s in lib_eval(f'L.loadTypeSections("flyer", {str(REAL_TYPES)!r})')['sections']]
    assert set(poster) < set(flyer) | {'offer'} and poster != flyer and 'points' not in poster


def test_lp_table_matches_the_type_file_text():
    """The ids come from the table, not from a copy: every id in the LP table appears as a row in lp.md and nothing else does."""
    text = (REAL_TYPES / 'lp.md').read_text(encoding='utf-8')
    rows = [l.split('|')[1].strip().strip('`') for l in text.splitlines() if l.startswith('| `')]
    got = [s['id'] for s in lib_eval(f'L.loadTypeSections("lp", {str(REAL_TYPES)!r})')['sections']]
    assert rows[:len(got)] == got


# ---------------------------------------------------------------- input errors (exit 2): no browser needed

def run_cli(*args):
    return node(CHECK, *args)


def write_inputs(work, outline=None, html=None):
    (work / 'outline.yaml').write_text(outline if outline is not None else outline_yaml(), encoding='utf-8')
    (work / 'index.html').write_text(html if html is not None else page_html(), encoding='utf-8')
    return work / 'outline.yaml', work / 'index.html'


def test_missing_outline_file_is_exit_2(tmp_path):
    rc, out, err = run_cli(tmp_path, tmp_path / 'nope.yaml', tmp_path / 'x.html', '--types', FIXTURE_TYPES)
    assert rc == 2 and '入力エラー' in err


def test_missing_page_file_is_exit_2(tmp_path):
    o, h = write_inputs(tmp_path)
    rc, out, err = run_cli(tmp_path, o, tmp_path / 'nope.html', '--types', FIXTURE_TYPES)
    assert rc == 2 and '入力エラー' in err


def test_unknown_type_is_exit_2(tmp_path):
    o, h = write_inputs(tmp_path, outline=outline_yaml(type_='nosuchtype'))
    rc, out, err = run_cli(tmp_path, o, h, '--types', FIXTURE_TYPES)
    assert rc == 2 and 'nosuchtype' in err


def test_type_without_a_table_is_exit_2(tmp_path):
    o, h = write_inputs(tmp_path, outline=outline_yaml(type_='notable'))
    rc, out, err = run_cli(tmp_path, o, h, '--types', FIXTURE_TYPES)
    assert rc == 2 and '表' in err


def test_type_name_with_a_path_is_exit_2(tmp_path):
    o, h = write_inputs(tmp_path, outline=outline_yaml(type_='../mini'))
    rc, out, err = run_cli(tmp_path, o, h, '--types', FIXTURE_TYPES)
    assert rc == 2


def test_missing_playwright_dir_is_exit_2(tmp_path):
    o, h = write_inputs(tmp_path)
    rc, out, err = run_cli(tmp_path / 'no-playwright', o, h, '--types', FIXTURE_TYPES)
    assert rc == 2 and 'playwright' in err.lower()


def test_untouched_template_is_exit_2(tmp_path):
    o, h = write_inputs(tmp_path, outline=TEMPLATE.read_text(encoding='utf-8'))
    rc, out, err = run_cli(tmp_path, o, h, '--types', FIXTURE_TYPES)
    assert rc == 2 and '<' in err


@pytest.mark.parametrize('bad,why', [
    ('id: a\n\ttype: lp\n', 'tab'),
    ('id: &x a\ntype: mini\n', 'anchor'),
    ('id: a\ntype: |\n  mini\n', 'block scalar'),
    ('id: a: b\ntype: mini\n', 'colon in plain scalar'),
    ('id: a\nid: b\ntype: mini\n', 'duplicate key'),
    ('id: a\ntype: mini\naction:\n  id: act-1\n  label: x\n   deeper: 1\n', 'bad indent'),
    ('id: "a\ntype: mini\n', 'open quote'),
    ('id: [a, b\ntype: mini\n', 'open flow list'),
])
def test_unparsable_outline_fails_loudly(bad, why):
    assert 'InputError' in lib_error(f'L.parseYaml({json.dumps(bad)})'), why


def test_required_outline_fields_missing_are_exit_2(tmp_path):
    o, h = write_inputs(tmp_path, outline='id: o-1\ntype: mini\n')
    rc, out, err = run_cli(tmp_path, o, h, '--types', FIXTURE_TYPES)
    assert rc == 2 and 'action' in err


def test_omit_of_an_id_the_type_does_not_have_is_exit_2(tmp_path):
    o, h = write_inputs(tmp_path, outline=outline_yaml(sections='  - omit: nope\n'))
    rc, out, err = run_cli(tmp_path, o, h, '--types', FIXTURE_TYPES)
    assert rc == 2 and 'nope' in err


def test_unknown_section_operation_is_exit_2(tmp_path):
    o, h = write_inputs(tmp_path, outline=outline_yaml(sections='  - swap: {id: a-top}\n'))
    rc, out, err = run_cli(tmp_path, o, h, '--types', FIXTURE_TYPES)
    assert rc == 2 and 'swap' in err


# ---------------------------------------------------------------- the YAML subset the template uses

def test_yaml_subset_parses_what_the_template_uses():
    text = '''# comment
id: lp-x   # trailing comment
target: "提案：読み手 # not a comment"
action:
  id: act-1
  label: ボタン
message:
  proofs: [prf-1, "a/b: c", 'it''s']
  compares: []
sections:
  # only differences
  - omit: data   # 理由：なし
  - move: {id: showcase, after: hero}
  - add: {id: x-scene, after: how, role: 使う場面}
variant:
  base:
  changes: [message.value]
'''
    v = lib_eval(f'L.parseYaml({json.dumps(text)})')
    assert v['id'] == 'lp-x' and v['target'] == '提案：読み手 # not a comment'
    assert v['message']['proofs'] == ['prf-1', 'a/b: c', "it's"] and v['message']['compares'] == []
    assert v['sections'] == [{'omit': 'data'}, {'move': {'id': 'showcase', 'after': 'hero'}}, {'add': {'id': 'x-scene', 'after': 'how', 'role': '使う場面'}}]
    assert v['variant'] == {'base': None, 'changes': ['message.value']}


# An https URL may be a proof (an id, a repo path or an https URL are the three forms). The reader must take it as
# one plain value in every list form the template uses, and must not stop on its `:`, `#`, `?`, `,` or port.
PROOF_URLS = ['https://example.org/survey/2026?lang=ja#results', 'https://example.org:8443/a/b', 'https://example.org/path:with:colons']


def test_yaml_subset_reads_https_urls_in_a_block_list():
    text = ('id: lp-x\naction:\n  id: act-1\n  label: ボタン\nmessage:\n  id: msg-1\n  proofs:\n'
            + ''.join(f'    - {u}\n' for u in PROOF_URLS)
            + '    - https://example.org/with-comment   # 理由：公開調査\n    - "https://example.org/quoted#x"\n    - prf-1\n    - docs/evidence/a.md\n')
    v = lib_eval(f'L.parseYaml({json.dumps(text)})')
    assert v['message']['proofs'] == PROOF_URLS + ['https://example.org/with-comment', 'https://example.org/quoted#x', 'prf-1', 'docs/evidence/a.md']


def test_yaml_subset_reads_https_urls_in_a_flow_list():
    text = ('id: lp-x\naction:\n  id: act-1\n  label: ボタン\nmessage:\n  id: msg-1\n'
            '  proofs: [https://example.org/a#frag, "https://example.org/a,b", prf-1, https://example.org:8443/x?y=1]\n')
    v = lib_eval(f'L.parseYaml({json.dumps(text)})')
    assert v['message']['proofs'] == ['https://example.org/a#frag', 'https://example.org/a,b', 'prf-1', 'https://example.org:8443/x?y=1']


def test_an_outline_with_url_proofs_loads_with_the_urls_as_proofs(tmp_path):
    (tmp_path / 'outline.yaml').write_text(outline_yaml(proofs='[' + ', '.join(PROOF_URLS) + ']'), encoding='utf-8')
    out = lib_eval(f'L.loadOutline({json.dumps(str(tmp_path / "outline.yaml"))})')
    assert out['message']['proofs'] == PROOF_URLS
    assert not [w for w in out['warnings'] if 'proof' in w]


def test_the_page_check_does_not_exit_2_for_an_outline_whose_proofs_are_urls(pw_dir, work):
    """End to end: an https URL in the outline's proofs and in the page's `data-proof` is read, listed, and never fetched."""
    url = PROOF_URLS[0]
    html = page_html(proof=f'data-proof="{url}"')
    rc, d, out = run_check(pw_dir, work, html, outline=outline_yaml(proofs='[' + url + ']'))
    assert rc == 0, out
    assert failed(d) == []
    assert d['message']['proofs'] == [url] and d['proof_sources'] == [url]
    assert d['proofs'][0]['source'] == url
    assert d['checks']['network']['ok'] is True


def test_template_is_in_the_supported_subset():
    v = lib_eval(f'L.parseYaml({json.dumps(TEMPLATE.read_text(encoding="utf-8"))})')
    assert {'id', 'type', 'brand', 'target', 'action', 'message', 'tone', 'sections', 'variant'} <= set(v)


def test_template_stays_short():
    content = [l for l in TEMPLATE.read_text(encoding='utf-8').splitlines() if l.strip() and not l.lstrip().startswith('#')]
    assert len(content) <= 23   # the 20 original lines plus the three one-line first-view fields (hero, ad_traffic, trust_strip)


# ---------------------------------------------------------------- colour literals: where they may appear

def colours(html, base=None):
    return lib_eval(f'L.scanColours({json.dumps(html)}, {json.dumps(str(base) if base else None)}, "page.html")')


def html_with(css='', body='', head=''):
    return f'<!doctype html><html><head><style>{css}</style>{head}</head><body>{body}</body></html>'


@pytest.mark.parametrize('css', [
    ':root{--c-a:#fff;--c-b:#12345678;--c-c:rgb(1 2 3);--c-d:hsla(1,2%,3%,.5);--c-e:red}',
    '[data-theme="dark"]{--c-a:#000}',
    '@media (prefers-color-scheme:dark){:root{--c-a:#111}}',
    '.x{color:var(--c-a);background:linear-gradient(var(--c-a),transparent);border:1px solid currentColor;fill:none}',
    '#fade{margin:0} #abc .x{margin:0} a[href^="#fff"]{margin:0}',
    '.x{background:url(img.png#fff) no-repeat; content:"#fff"}',
    '/* #fff rgb(1,2,3) */ .x{margin:0}',
    '.x{--c-g:var(--c-a, #fff)}',
])
def test_allowed_colour_forms_are_not_offenders(css):
    assert colours(html_with(css=css)) == []


@pytest.mark.parametrize('css,literal', [
    ('.x{color:#fff}', '#fff'),
    ('.x{color:#FFFFFF80}', '#FFFFFF80'),
    ('.x{background:rgb(1,2,3)}', 'rgb('),
    ('.x{background-color:RGBA(1,2,3,.5)}', 'RGBA('),
    ('.x{border:1px solid hsl(10 20% 30%)}', 'hsl('),
    ('.x{color:oklch(60% .1 20)}', 'oklch('),
    ('.x{background:linear-gradient(#fff,#000)}', '#fff'),
    ('.x{box-shadow:0 0 4px red}', 'red'),
    ('.x{color:White}', 'White'),
    ('.x{color:var(--c-a,#fff)}', '#fff'),
    ('.x{background:color-mix(in srgb,#fff 50%,var(--c-a))}', '#fff'),
    ('@media (min-width:1px){.x{color:#abc}}', '#abc'),
])
def test_colour_literals_outside_custom_properties_are_offenders(css, literal):
    got = colours(html_with(css=css))
    assert [o['literal'] for o in got][:1] == [literal]
    assert got[0]['file'] == 'page.html' and got[0]['line'] >= 1


@pytest.mark.parametrize('body,literal', [
    ('<svg><rect fill="#fff"/></svg>', '#fff'),
    ('<svg><path stroke="rgb(1,2,3)"/></svg>', 'rgb('),
    ('<svg><stop stop-color="red"/></svg>', 'red'),
    ('<div style="color:#fff">x</div>', '#fff'),
    ('<div style="--c-x:#fff">x</div>', '#fff'),
    ('<svg><style>.a{fill:#fff}</style></svg>', '#fff'),
    ('<div style="background:url(\'data:image/svg+xml,%3Csvg xmlns=%22http://www.w3.org/2000/svg%22%3E%3Crect fill=%22%23ff0000%22/%3E%3C/svg%3E\')">x</div>', '#ff0000'),
])
def test_colour_literals_in_markup_are_offenders(body, literal):
    got = colours(html_with(body=body))
    assert [o['literal'] for o in got][:1] == [literal]


@pytest.mark.parametrize('body', [
    '<svg><rect fill="currentColor" stroke="var(--c-a)"/><path fill="none"/><circle fill="url(#g)"/><stop stop-color="var(--c-b)"/></svg>',
    '<div style="color:var(--c-a);--delay:200ms">x</div>',
    '<meta name="theme-color" content="#ffffff">',
    '<!-- <svg fill="#fff"> -->',
])
def test_allowed_markup_forms_are_not_offenders(body):
    assert colours(html_with(body=body)) == []


def test_linked_local_stylesheet_is_scanned(tmp_path):
    (tmp_path / 't.css').write_text('.y{color:rgb(1,2,3)}', encoding='utf-8')
    (tmp_path / 's.css').write_text(':root{--c:#fff}\n@import "t.css";\n.x{color:#bada55}', encoding='utf-8')
    got = colours(html_with(head='<link rel="stylesheet" href="s.css?v=1">'), base=tmp_path)
    assert sorted((o['file'], o['line'], o['literal']) for o in got) == [('s.css', 3, '#bada55'), ('t.css', 1, 'rgb(')]  # the @import is followed


def test_linked_stylesheet_that_cannot_be_read_is_an_offender_not_silence(tmp_path):
    got = colours(html_with(head='<link rel="stylesheet" href="gone.css">'), base=tmp_path)
    assert got and 'gone.css' in got[0]['file']


# ---------------------------------------------------------------- section operations (no browser)

def test_expected_sections_applies_operations_in_order():
    t = lib_eval(f'L.loadTypeSections("mini", {str(FIXTURE_TYPES)!r})')
    assert t['minActions'] == 3 and [s['id'] for s in t['sections']] == MINI and t['sections'][1]['omittable'] is True
    got = lib_eval(f'L.expectedSections({json.dumps(t)}, {json.dumps([{"omit": "b-mid"}, {"add": {"id": "n", "before": "a-top"}}, {"move": {"id": "d-end", "before": "c-more"}}])})')
    assert got['ids'] == ['n', 'a-top', 'd-end', 'c-more']


@pytest.mark.parametrize('ops', [
    [{'add': {'id': 'a-top', 'after': 'd-end'}}],         # already exists
    [{'add': {'id': 'n', 'after': 'ghost'}}],             # anchor missing
    [{'move': {'id': 'ghost', 'after': 'a-top'}}],        # nothing to move
    [{'add': {'id': 'n'}}],                               # no position
    [{'omit': 'b-mid'}, {'omit': 'b-mid'}],               # twice
])
def test_bad_section_operations_are_input_errors(ops):
    t = lib_eval(f'L.loadTypeSections("mini", {str(FIXTURE_TYPES)!r})')
    assert 'InputError' in lib_error(f'L.expectedSections({json.dumps(t)}, {json.dumps(ops)})')


# ---------------------------------------------------------------- variant comparison (--diff)

def ledger(**over):
    base = {'id': 'o-a', 'type': 'mini', 'brand': 'default', 'target': 'seg-1', 'tone': '仮',
            'action': {'id': 'act-1', 'label': '申し込む'}, 'message': {'id': 'msg-1', 'value': 'val-1', 'proofs': ['prf-1'], 'compares': []},
            'variant': {'base': None, 'changes': []},
            'sections': [{'id': i, 'order': n + 1} for n, i in enumerate(MINI)],
            'actions': [{'id': 'act-1', 'label': '申し込む', 'section': 'a-top'}], 'proof_sources': ['src-1']}
    for k, v in over.items():
        base[k] = v
    return base


def diff(tmp_path, a, b):
    (tmp_path / 'a.json').write_text(json.dumps(a), encoding='utf-8')
    (tmp_path / 'b.json').write_text(json.dumps(b), encoding='utf-8')
    return node(CHECK, '--diff', tmp_path / 'a.json', tmp_path / 'b.json')


def test_diff_with_nothing_different(tmp_path):
    rc, out, err = diff(tmp_path, ledger(), ledger(id='o-b', variant={'base': 'o-a', 'changes': []}))
    assert rc == 0 and '宣言していない違いあり' not in out + err and '違いなし' in out


def test_diff_declared_action_label_only(tmp_path):
    b = ledger(id='o-b', action={'id': 'act-1', 'label': '相談する'}, actions=[{'id': 'act-1', 'label': '相談する', 'section': 'a-top'}],
               variant={'base': 'o-a', 'changes': ['action.label']})
    rc, out, err = diff(tmp_path, ledger(), b)
    assert rc == 0 and '宣言していない違いあり' not in out + err
    assert 'action.label' in out and '違う' in out


def test_diff_declared_message_and_section_order(tmp_path):
    b = ledger(id='o-b', message={'id': 'msg-1', 'value': 'val-2', 'proofs': ['prf-1'], 'compares': []}, proof_sources=['src-1'],
               sections=[{'id': i, 'order': n + 1} for n, i in enumerate(['a-top', 'c-more', 'b-mid', 'd-end'])],
               variant={'base': 'o-a', 'changes': ['message.value', 'sections.order']})
    rc, out, err = diff(tmp_path, ledger(), b)
    assert rc == 0 and 'message' in out and 'sections.order' in out and '宣言していない違いあり' not in out + err


def test_diff_undeclared_axis_is_reported_and_exit_1(tmp_path):
    b = ledger(id='o-b', message={'id': 'msg-1', 'value': 'val-2', 'proofs': ['prf-1'], 'compares': []},
               action={'id': 'act-1', 'label': '相談する'}, variant={'base': 'o-a', 'changes': ['action.label']})
    rc, out, err = diff(tmp_path, ledger(), b)
    assert rc == 1 and '宣言していない違いあり' in out and 'message' in out.split('宣言していない違いあり')[1]


def test_diff_section_presence_declared_as_order_is_undeclared(tmp_path):
    b = ledger(id='o-b', sections=[{'id': i, 'order': n + 1} for n, i in enumerate(['a-top', 'c-more', 'd-end'])], variant={'base': 'o-a', 'changes': ['sections.order']})
    rc, out, err = diff(tmp_path, ledger(), b)
    assert rc == 1 and '宣言していない違いあり' in out and 'sections.presence' in out


def test_diff_bare_sections_declares_order_and_presence(tmp_path):
    b = ledger(id='o-b', sections=[{'id': i, 'order': n + 1} for n, i in enumerate(['d-end', 'a-top'])], variant={'base': 'o-a', 'changes': ['sections']})
    rc, out, err = diff(tmp_path, ledger(), b)
    assert rc == 0 and '宣言していない違いあり' not in out + err


@pytest.mark.parametrize('field,value', [('brand', 'other'), ('type', 'flyer'), ('target', 'seg-2'), ('tone', '別'), ('action', {'id': 'act-9', 'label': '申し込む'})])
def test_diff_other_fields_are_undeclared(tmp_path, field, value):
    b = ledger(id='o-b', variant={'base': 'o-a', 'changes': ['message.value', 'action.label', 'sections.order', 'sections.presence']}, **{field: value})
    rc, out, err = diff(tmp_path, ledger(), b)
    assert rc == 1 and '宣言していない違いあり' in out and field in out.split('宣言していない違いあり')[1]


def test_diff_page_label_difference_is_the_action_axis_even_if_outline_label_is_same(tmp_path):
    b = ledger(id='o-b', actions=[{'id': 'act-1', 'label': '別の文言', 'section': 'a-top'}])
    rc, out, err = diff(tmp_path, ledger(), b)
    assert rc == 1 and '宣言していない違いあり' in out and 'action.label' in out


def test_diff_declared_but_not_different_is_a_warning(tmp_path):
    b = ledger(id='o-b', variant={'base': 'o-a', 'changes': ['action.label']})
    rc, out, err = diff(tmp_path, ledger(), b)
    assert rc == 0 and '宣言したが違いが見えない' in out + err


def test_diff_base_mismatch_is_a_warning(tmp_path):
    rc, out, err = diff(tmp_path, ledger(), ledger(id='o-b', variant={'base': 'zzz', 'changes': []}))
    assert 'zzz' in out + err and '警告' in out + err


def test_diff_unreadable_ledger_is_exit_2(tmp_path):
    (tmp_path / 'a.json').write_text('{not json', encoding='utf-8')
    (tmp_path / 'b.json').write_text(json.dumps(ledger()), encoding='utf-8')
    rc, out, err = node(CHECK, '--diff', tmp_path / 'a.json', tmp_path / 'b.json')
    assert rc == 2 and '入力エラー' in err
    rc, out, err = node(CHECK, '--diff', tmp_path / 'b.json', tmp_path / 'missing.json')
    assert rc == 2


def test_diff_end_to_end_from_two_real_ledgers(pw_dir, tmp_path):
    a, b = tmp_path / 'a', tmp_path / 'b'
    a.mkdir(); b.mkdir()
    rc, da, out = run_check(pw_dir, a, page_html())
    assert rc == 0, out
    variant = '  base: o-1\n  changes: [action.label]'
    html_b = page_html().replace(LABEL, '相談する')
    rc, db, out = run_check(pw_dir, b, html_b, outline=outline_yaml(label='相談する', variant=variant).replace('id: o-1', 'id: o-2', 1))
    assert rc == 0, out
    rc, out, err = diff(tmp_path, da, db)
    assert rc == 0 and 'action.label' in out and '宣言していない違いあり' not in out + err


# ================================================================ first-pass reproducibility checks
# Every check below is shown red on its own bad input and green on a good one (the green case is the
# same input made right, so the red is attributable to the one property).

def sections_html(texts, order=None, extra_attrs=None, actions=True):
    """texts: {section id: inner html}. Same shape as page_html, with chosen bodies."""
    order = order or list(texts)
    parts = []
    for sid in order:
        btn = f'<a href="#" data-action="act-1">{LABEL}</a>' if actions else ''
        parts.append(f'<section data-section="{sid}"><h2>見出し {sid}</h2>{texts[sid]}{btn}</section>')
    return (f'<!doctype html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">'
            f'<title>t</title><style>{ROOT_CSS}</style></head><body><main>{"".join(parts)}</main></body></html>')


# ---- number-repeat (C)

def test_repeated_facts_pure_logic():
    secs = [{'id': 'a', 'text': '30日 無料'}, {'id': 'b', 'text': '30日 まで'}, {'id': 'c', 'text': '30日 の間'}, {'id': 'd', 'text': '3,000円と3000円'}]
    out = mod_eval('page_checks.mjs', f'M.repeatedFacts({json.dumps(secs)})')
    assert out == [{'fact': '30日', 'sections': ['a', 'b', 'c']}]
    # two sections is allowed; one-digit counts ("3つ") and unitless numbers are not facts
    ok = [{'id': 'a', 'text': '30日'}, {'id': 'b', 'text': '30日'}, {'id': 'c', 'text': '3つ 3つ 3つ 2026 2026'}, {'id': 'd', 'text': '3つ'}]
    assert mod_eval('page_checks.mjs', f'M.repeatedFacts({json.dumps(ok)})') == []
    price = [{'id': 'a', 'text': '3,000円'}, {'id': 'b', 'text': '3000円'}, {'id': 'c', 'text': '3000 円'}]
    assert mod_eval('page_checks.mjs', f'M.repeatedFacts({json.dumps(price)})')[0]['fact'] == '3000円'


def test_number_repeat_goes_red_alone_and_names_the_number(pw_dir, work):
    bad = sections_html({'a-top': '<p>無料の期間は 30日 です</p>', 'b-mid': '<p>30日 のあいだ試せる</p>', 'c-more': '<p>始めて 30日 は費用なし</p>', 'd-end': '<p>今すぐ</p>'})
    rc, d, out = run_check(pw_dir, work, bad)
    assert rc == 1 and failed(d) == ['number-repeat'], out
    assert '30日' in d['checks']['number-repeat']['detail'] and d['repeated_facts'][0]['sections'] == ['a-top', 'b-mid', 'c-more']


def test_number_repeat_is_green_when_the_number_sits_in_two_sections(pw_dir, work):
    good = sections_html({'a-top': '<p>無料の期間は 30日 です</p>', 'b-mid': '<p>のあいだ試せる</p>', 'c-more': '<p>始めて 30日 は費用なし</p>', 'd-end': '<p>今すぐ</p>'})
    rc, d, out = run_check(pw_dir, work, good)
    assert rc == 0 and failed(d) == [], out and d['repeated_facts'] == []


# ---- faq-duplicate (C)

COPY = '利用者は 5 分ほど入力すると、結果の一覧がそのまま画面に並びます。'


def test_faq_duplication_pure_logic():
    secs = [{'id': 'how', 'text': COPY + '手続きは申し込みのあとに連絡で進みます。'}, {'id': 'faq', 'text': COPY + '手続きは申し込みのあとに連絡で進みます。費用は相談で決めます、と書いてあります。'}]
    r = mod_eval('page_checks.mjs', f'M.faqDuplication({json.dumps(secs)})')
    assert r['duplicated'] == 2 and r['sentences'] == 3
    fresh = [{'id': 'how', 'text': COPY}, {'id': 'faq', 'text': '費用は相談で決めます。期間は申し込みから数日です。やめたいときは連絡だけでよいです。'}]
    assert mod_eval('page_checks.mjs', f'M.faqDuplication({json.dumps(fresh)})')['duplicated'] == 0
    assert mod_eval('page_checks.mjs', f'M.faqDuplication({json.dumps([{"id": "how", "text": COPY}])})') is None


def test_faq_that_restates_other_sections_goes_red_alone(pw_dir, work):
    html = sections_html({'a-top': '<p>仮</p>', 'b-offer': f'<p>{COPY}手続きは申し込みのあとに連絡で進みます。</p>', 'c-how': '<p>仮</p>',
                          'faq': f'<p>{COPY}手続きは申し込みのあとに連絡で進みます。</p>'})
    rc, d, out = run_check(pw_dir, work, html, outline=outline_yaml(type_='faqmini'))
    assert rc == 1 and failed(d) == ['faq-duplicate'], out
    assert d['faq']['duplicated'] == 2


def test_faq_with_its_own_answers_is_green(pw_dir, work):
    html = sections_html({'a-top': '<p>仮</p>', 'b-offer': f'<p>{COPY}</p>', 'c-how': '<p>仮</p>',
                          'faq': '<p>費用は相談で決めます。期間は申し込みから数日です。やめたいときは連絡だけでよいです。</p>'})
    rc, d, out = run_check(pw_dir, work, html, outline=outline_yaml(type_='faqmini'))
    assert rc == 0 and failed(d) == [], out
    assert d['checks']['faq-duplicate']['ok'] is True


# ---- destination promise vs action (B)

def action_ctx(href, note, section='a-top'):
    return {'section': section, 'tag': 'a', 'href': href, 'label': LABEL, 'context': note, 'targetHasForm': False}


def test_dead_promise_pure_logic():
    bad = [action_ctx('#', '押すと、申し込みフォームが開きます'), action_ctx('#offer', '押すと、購入の画面に進みます'), action_ctx('', '予約のページへ移ります'), action_ctx(None, '予約ページに進みます')]
    assert len(mod_eval('page_checks.mjs', f'M.deadPromises({json.dumps(bad)})')) == 4
    fine = [action_ctx('https://example.invalid/apply', '押すと、申し込みフォームが開きます'),   # wired
            action_ctx('#', '資料を見る'),                                                     # no promise
            dict(action_ctx('#apply', '押すと、申し込みフォームが開きます'), targetHasForm=True),  # in-page form that exists
            dict(action_ctx('#', '押すと、申し込みフォームが開きます'), tag='button'),           # JS wiring cannot be seen
            action_ctx('#', '押すと、申し込みフォームが開きます', section=None)]                  # header: not in a section
    assert mod_eval('page_checks.mjs', f'M.deadPromises({json.dumps(fine)})') == []


def test_dead_promise_is_counted_as_a_shipping_blocker_not_a_gate_failure(pw_dir, work):
    html = sections_html({'a-top': '<p>押すと、申し込みフォームが開きます</p>', 'b-mid': '<p>仮</p>', 'c-more': '<p>仮</p>', 'd-end': '<p>仮</p>'}, actions=True)
    rc, d, out = run_check(pw_dir, work, html)
    assert rc == 0, out                                   # the gate stays about the page, as during the working-folder build
    assert d['blockers']['dead_action'] == 1 and len(d['dead_actions']) == 1 and d['dead_actions'][0]['section'] == 'a-top'
    assert 'つながっていない' in out


def test_wired_action_or_in_page_form_is_not_a_dead_promise(pw_dir, work):
    html = sections_html({'a-top': '<p>押すと、申し込みフォームが開きます</p>', 'b-mid': '<p>仮</p>', 'c-more': '<p>仮</p>', 'd-end': '<form id="apply"><input name="x"></form>'}, actions=False)
    html = html.replace('</h2><p>押すと', '</h2><a href="#apply" data-action="act-1">申し込む</a><a href="https://example.invalid/x" data-action="act-1">申し込む</a><p>押すと')
    html = html.replace('<section data-section="b-mid"><h2>見出し b-mid</h2>', '<section data-section="b-mid"><h2>見出し b-mid</h2><a href="#apply" data-action="act-1">申し込む</a>')
    rc, d, out = run_check(pw_dir, work, html, outline=outline_yaml(label='申し込む'))
    assert d['blockers']['dead_action'] == 0, out


# ---- line-break (F)

PHRASES = '毎日の作業で迷わないように、すべての手順を同じ画面で確かめられる'   # at 10em the plain wrap breaks inside ない|よう (a phrase)


def test_heading_that_breaks_inside_a_phrase_goes_red_alone(pw_dir, work):
    html = page_html(section_extra={'a-top': f'<h1 style="width:10em;font-size:20px;margin:0">{PHRASES}</h1>'})
    rc, d, out = run_check(pw_dir, work, html)
    assert rc == 1 and failed(d) == ['line-break'], out
    assert '句の途中' in d['checks']['line-break']['detail']


def test_heading_with_phrase_aware_wrapping_is_green(pw_dir, work):
    html = page_html(section_extra={'a-top': f'<h1 style="width:10em;font-size:20px;margin:0;word-break:auto-phrase">{PHRASES}</h1>'})
    rc, d, out = run_check(pw_dir, work, html)
    assert rc == 0 and failed(d) == [], out


def test_label_that_wraps_one_character_per_line_goes_red_alone(pw_dir, work):
    html = page_html(section_extra={'b-mid': '<table><tr><th style="width:12px;font-size:16px;padding:0">人数</th></tr></table>'})
    rc, d, out = run_check(pw_dir, work, html)
    assert rc == 1 and failed(d) == ['line-break'], out
    assert '1 文字ずつ' in d['checks']['line-break']['detail']
    ok = page_html(section_extra={'b-mid': '<table><tr><th style="font-size:16px;padding:0">人数</th></tr></table>'})
    rc, d, out = run_check(pw_dir, work, ok)
    assert rc == 0 and failed(d) == [], out


# ---- brand-core source and colour source (A)

TOKENS = {'color': {'$type': 'color', 'main': {'$value': {'colorSpace': 'srgb', 'components': [0.0706, 0.2039, 0.3373], 'hex': '#123456'}},
                    'text': {'$value': '#0a0a0a'}, 'bg': {'$value': {'hex': '#ffffff'}}}}
CORE = 'schema_version: 1\nbrand: x\npersonality: [a]\n'


def make_design(root, record=False, proposal=False, tokens=True, proposal_tokens=None):
    d = root / 'ux' / 'design'
    (d / 'tokens').mkdir(parents=True)
    if tokens:
        (d / 'tokens' / 'brand.tokens.json').write_text(json.dumps(TOKENS), encoding='utf-8')
    if record:
        (d / 'brand-core.yaml').write_text(CORE, encoding='utf-8')
    if proposal:
        (d / 'proposals').mkdir()
        (d / 'proposals' / 'brand-core.yaml').write_text(CORE, encoding='utf-8')
        if proposal_tokens:
            (d / 'proposals' / 'brand-core.tokens.json').write_text(json.dumps(proposal_tokens), encoding='utf-8')
    return root


def resolve(repo, work):
    r = mod_eval('brand_source.mjs', f'(() => {{ const r = M.resolveBrandCore({json.dumps(str(repo))}, {json.dumps(str(work))}); return {{...r, colours: [...r.colours].sort()}}; }})()')
    return r


def test_brand_core_resolution_order_is_record_then_proposal_then_derived(tmp_path):
    work = tmp_path / 'work'; work.mkdir()
    (work / 'brand-core.yaml').write_text(CORE, encoding='utf-8')
    d = make_design(tmp_path / 'r1', record=True, proposal=True)
    assert resolve(d, work)['source'] == 'record'
    d = make_design(tmp_path / 'r2', proposal=True)
    assert resolve(d, work)['source'] == 'proposal'
    d = make_design(tmp_path / 'r3')
    assert resolve(d, work)['source'] == 'derived'
    empty = tmp_path / 'empty'; empty.mkdir()
    assert resolve(d, empty)['source'] == 'none'


def test_brand_core_colours_come_from_tokens_and_the_resolved_cores_proposal_tokens(tmp_path):
    work = tmp_path / 'work'; work.mkdir()
    d = make_design(tmp_path / 'r', proposal=True, proposal_tokens={'color': {'$type': 'color', 'leaf': {'$value': '#C8E06A'}}})
    r = resolve(d, work)
    assert r['colours'] == ['#0a0a0a', '#123456', '#c8e06a', '#ffffff']
    # a stray proposal-token file in the WORK folder is not read when the repo already has a core
    (work / 'brand-core.tokens.json').write_text(json.dumps({'color': {'$type': 'color', 'x': {'$value': '#fedcba'}}}), encoding='utf-8')
    assert '#fedcba' not in resolve(d, work)['colours']


def test_a_different_core_in_the_work_folder_is_a_problem_when_the_repo_has_one(tmp_path):
    work = tmp_path / 'work'; work.mkdir()
    d = make_design(tmp_path / 'r', proposal=True)
    assert resolve(d, work)['problems'] == []
    (work / 'brand-core.yaml').write_text(CORE, encoding='utf-8')            # same content: the proposal carried over
    assert resolve(d, work)['problems'] == []
    (work / 'brand-core.yaml').write_text(CORE + 'extra: 1\n', encoding='utf-8')   # a different core was derived
    assert len(resolve(d, work)['problems']) == 1


def test_colour_normalisation_makes_equal_colours_equal():
    expr = 'M.normaliseColour'
    assert mod_eval('brand_source.mjs', f'[{expr}("#FFF"), {expr}("rgb(255 255 255)"), {expr}("hsl(0 0% 100%)"), {expr}("#ffffffff")]') == ['#ffffff'] * 4
    assert mod_eval('brand_source.mjs', f'{expr}("rgba(0,0,0,.5)")') == '#00000080'
    assert mod_eval('brand_source.mjs', f'{expr}("#123456") !== {expr}("#123457")') is True


def run_with_design(pw, work, html, repo, outline=None):
    # a design repo requires the pre-build check, the static audit, the render measurement and the Jev text check; these tests are about other checks,
    # so they carry receipts for all four (the required-runs gate itself is tested in test_round2_gate.py)
    receipts = work / 'receipts.json'
    receipts.write_text(json.dumps({'schema': 1, 'runs': {n: {'exit_code': 0} for n in ('pre-build', 'static-audit', 'render-measure', 'jev-text')}}), encoding='utf-8')
    return run_check(pw, work, html, outline=outline, extra=('--repo', repo, '--receipts', receipts))


def test_page_colour_that_is_in_neither_tokens_nor_core_goes_red_alone(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', record=True)
    css = ROOT_CSS.replace('--c-main:#123456', '--c-main:#123456;--c-invented:#7a3b9c')
    rc, d, out = run_with_design(pw_dir, work, page_html(css=css), design)
    assert rc == 1 and failed(d) == ['colour-source'], out
    assert '#7a3b9c' in d['checks']['colour-source']['detail']


def test_page_colours_that_are_all_tokens_pass_and_the_ledger_records_the_source(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', record=True)
    rc, d, out = run_with_design(pw_dir, work, page_html(), design)
    assert rc == 0 and failed(d) == [], out
    assert d['brand_core']['source'] == 'record' and d['brand_core']['colours_allowed'] == 3
    assert d['blockers']['core'] == 0


def test_colour_from_the_repos_proposal_tokens_is_allowed_and_keeps_ship_blocked(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', proposal=True, proposal_tokens={'color': {'$type': 'color', 'leaf': {'$value': '#7a3b9c'}}})
    css = ROOT_CSS.replace('--c-main:#123456', '--c-main:#123456;--c-leaf:#7a3b9c')
    rc, d, out = run_with_design(pw_dir, work, page_html(css=css), design)
    assert rc == 0 and failed(d) == [], out
    assert d['brand_core']['source'] == 'proposal' and d['blockers']['core'] == 1
    assert '未承認の核 1' in out


def test_deriving_a_new_core_while_the_repo_has_a_proposal_goes_red_alone(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', proposal=True)
    (work / 'brand-core.yaml').write_text(CORE + 'extra: 1\n', encoding='utf-8')
    rc, d, out = run_with_design(pw_dir, work, page_html(), design)
    assert rc == 1 and failed(d) == ['core-order'], out
    # same page, the repo's proposal carried over unchanged: green
    (work / 'brand-core.yaml').write_text(CORE, encoding='utf-8')
    rc, d, out = run_with_design(pw_dir, work, page_html(), design)
    assert rc == 0 and failed(d) == [], out


def test_without_repo_the_colour_source_is_not_checked_and_says_so(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html())
    assert rc == 0 and d['brand_core'] == {'source': 'unchecked'} and 'colour-source' not in d['checks']
    assert '--repo が無い' in ' '.join(d['warnings'])


# ---- Playwright location (G)

def test_auto_finds_playwright_through_the_shared_runtime_mechanism(pw_dir, work):
    (work / 'index.html').write_text(page_html(), encoding='utf-8')
    (work / 'outline.yaml').write_text(outline_yaml(), encoding='utf-8')
    env = dict(os.environ, OWN_PLAYWRIGHT_DIR=str(pw_dir))
    r = subprocess.run(['node', str(CHECK), 'auto', str(work / 'outline.yaml'), str(work / 'index.html'), '--types', str(FIXTURE_TYPES), '--ledger', str(work / 'l.json')],
                       capture_output=True, text=True, env=env, cwd=work)
    assert r.returncode == 0, r.stderr


def test_missing_playwright_error_names_the_one_supported_way(work):
    (work / 'index.html').write_text(page_html(), encoding='utf-8')
    (work / 'outline.yaml').write_text(outline_yaml(), encoding='utf-8')
    rc, out, err = node(CHECK, work / 'nowhere', work / 'outline.yaml', work / 'index.html', '--types', FIXTURE_TYPES)
    assert rc == 2 and 'OWN_PLAYWRIGHT_DIR' in err and 'auto' in err and '自動では入れない' in err
    env = dict(os.environ, OWN_PLAYWRIGHT_DIR=str(work / 'nowhere'))
    r = subprocess.run(['node', str(CHECK), 'auto', str(work / 'outline.yaml'), str(work / 'index.html'), '--types', str(FIXTURE_TYPES)], capture_output=True, text=True, env=env, cwd=work)
    assert r.returncode == 2 and 'OWN_PLAYWRIGHT_DIR' in r.stderr


# ---- decision facts (B)

def facts_outline(lines):
    body = ''.join(f'  {k}: {v}\n' for k, v in lines.items())
    return outline_yaml(type_='factsmini', extra=f'facts:\n{body}' if lines else 'facts:\n')


ALL_THREE = {'cost-after-trial': 'docs/pricing.md', 'duration': 'prf-0001', 'stop': '対象外：期間の縛りが無い'}


def test_check_facts_pure_logic():
    req = ['cost-after-trial', 'duration', 'stop']
    r = mod_eval('outline_lib.mjs', f'M.checkFacts({json.dumps(req)}, {json.dumps({"cost-after-trial": "docs/x.md", "duration": "提案：最短は何か月か", "extra": "x"})})')
    assert r['missing'] == ['stop'] and r['open'] == ['duration'] and r['grounded'] == ['cost-after-trial'] and r['unknown'] == ['extra']
    empty_marks = mod_eval('outline_lib.mjs', f'M.checkFacts(["a", "b"], {json.dumps({"a": "提案：", "b": "対象外：　"})})')
    assert len(empty_marks['problems']) == 2
    assert mod_eval('outline_lib.mjs', 'M.checkFacts(["a"], {a: "<根拠>"})')['missing'] == ['a']


def test_outline_that_leaves_a_decision_fact_out_goes_red_alone(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=facts_outline({'cost-after-trial': 'docs/pricing.md', 'duration': 'prf-0001'}))
    assert rc == 1 and failed(d) == ['decision-facts'], out
    assert 'stop が無い' in d['checks']['decision-facts']['detail']
    rc, d, out = run_check(pw_dir, work, page_html(), outline=facts_outline({}))
    assert rc == 1 and failed(d) == ['decision-facts'], out


def test_outline_with_every_decision_fact_stated_is_green_and_open_ones_are_counted(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=facts_outline(ALL_THREE))
    assert rc == 0 and failed(d) == [], out
    assert d['facts'] == {'required': 3, 'grounded': 2, 'not_applicable': 1, 'open': 0, 'open_ids': []} and d['blockers']['open_facts'] == 0
    asked = dict(ALL_THREE, **{'cost-after-trial': '提案：無料の期間のあとの月額は', 'duration': '提案：最短の利用期間は'})
    rc, d, out = run_check(pw_dir, work, page_html(), outline=facts_outline(asked))
    assert rc == 0 and failed(d) == [], out                    # an owner question is a stated fact: not a gate failure
    assert d['facts']['open'] == 2 and d['facts']['open_ids'] == ['cost-after-trial', 'duration'] and d['blockers']['open_facts'] == 2
    assert 'オーナーに聞く事実 2' in out


def test_type_without_facts_declaration_is_not_held_to_the_check(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html())
    assert rc == 0 and 'decision-facts' not in d['checks'] and d['facts'] is None


def test_real_lp_type_declares_the_decision_facts():
    lp = (REAL_TYPES / 'lp.md').read_text(encoding='utf-8')
    got = lib_eval(f'L.loadTypeSections("lp", {json.dumps(str(REAL_TYPES))})')['facts']
    assert len(got) >= 6 and 'cost-after-trial' in got and 'limits' in got and all(f'`{g}`' in lp for g in got)
