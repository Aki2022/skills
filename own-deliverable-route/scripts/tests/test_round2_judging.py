"""judging_kit.mjs: the same render for every judge, the identity echoed back, a void render refused, two scorings per role.

Observed: a judge scored a different site (a temporary local port collided); one judged a render with images and fonts not
loaded; three of four judges could not render and scored from another's screenshots plus the source; the same page moved
3 points between two scorings by the same role.
"""
import hashlib
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, node, page_html, pw_dir, work, PIXEL  # noqa: F401

KIT = SCRIPTS / 'judging_kit.mjs'


def render(pw, work, html, out=None, extra=()):
    (work / 'index.html').write_text(html, encoding='utf-8')
    out = out or work / 'pack'
    rc, so, se = node(KIT, 'render', pw, work / 'index.html', out, *extra)
    return rc, out, so + se


TALL = '<div style="height:3200px;background:#ddd"></div>'


# ---------------------------------------------------------------- render once: the pack and the identity line

def test_render_gives_sliced_screenshots_for_both_widths_and_an_identity_line(pw_dir, work):
    html = page_html(body=TALL).replace('<title>t</title>', '<title>仮の題名</title>').replace('見出し a-top', '仮の見出し')
    rc, out, text = render(pw_dir, work, html)
    assert rc == 0, text
    ident = json.loads((out / 'identity.json').read_text(encoding='utf-8'))
    sha = hashlib.sha256(html.encode('utf-8')).hexdigest()
    assert ident['title'] == '仮の題名' and '仮の見出し' in ident['h1'] and ident['content_sha256'] == sha
    assert ident['line'] == f"{ident['title']} | {ident['h1']} | {sha[:12]}"
    assert ident['slices']['pc'] >= 2 and ident['slices']['sp'] >= 2
    names = sorted(p.name for p in out.glob('*.png'))
    assert names == sorted([f'pc-{i:02d}.png' for i in range(1, ident['slices']['pc'] + 1)] + [f'sp-{i:02d}.png' for i in range(1, ident['slices']['sp'] + 1)])
    assert ident['mode'] == 'allowed' and ident['void'] is False


def test_render_uses_a_file_url_and_never_a_server(pw_dir, work):
    rc, out, text = render(pw_dir, work, page_html())
    assert rc == 0, text
    assert 'localhost' not in json.dumps(json.loads((out / 'identity.json').read_text(encoding='utf-8')))
    assert 'http.server' not in KIT.read_text(encoding='utf-8') and 'createServer' not in KIT.read_text(encoding='utf-8')


# ---------------------------------------------------------------- a render with failed image or font requests is void

def test_a_missing_image_voids_the_render(pw_dir, work):
    rc, out, text = render(pw_dir, work, page_html(section_extra={'a-top': '<img src="absent.png" alt="" width="40" height="40">'}))
    assert rc == 2 and 'VOID' in text and 'absent.png' in text
    assert not list(out.glob('*.png')), 'a void render must not hand out screenshots'
    assert json.loads((out / 'VOID.json').read_text(encoding='utf-8'))['void'] is True


def test_a_font_that_fails_to_load_voids_the_render(pw_dir, work):
    css = '@font-face{font-family:"Gone";src:url("gone.woff2")} body{font-family:"Gone",sans-serif}'
    rc, out, text = render(pw_dir, work, page_html(css=css))
    assert rc == 2 and 'VOID' in text and 'gone.woff2' in text


def test_a_page_that_asks_a_font_host_for_the_font_voids_the_render(pw_dir, work):
    rc, out, text = render(pw_dir, work, page_html(head='<link rel="stylesheet" href="https://fonts.example/css?family=Brand">'))
    assert rc == 2 and 'VOID' in text and 'fonts.example' in text


def test_a_good_page_with_a_local_image_renders(pw_dir, work):
    rc, out, text = render(pw_dir, work, page_html(section_extra={'a-top': '<img src="p.png" alt="" width="40" height="40">'}))
    assert rc == 0, text


# ---------------------------------------------------------------- the ledger says whether judging may start

def test_a_blocked_ledger_refuses_to_start_judging(pw_dir, work):
    (work / 'ledger.json').write_text(json.dumps({'judging': 'blocked', 'verdict': 'unmeasured', 'machine_gate': {'unmeasured': ['render-measure']}}), encoding='utf-8')
    rc, out, text = render(pw_dir, work, page_html(), extra=('--ledger', work / 'ledger.json'))
    assert rc == 2 and 'blocked' in text and 'render-measure' in text
    assert not (out / 'identity.json').exists()


def test_a_draft_ledger_renders_but_the_pack_says_diagnosis_only(pw_dir, work):
    (work / 'ledger.json').write_text(json.dumps({'judging': 'diagnosis-only', 'verdict': 'draft'}), encoding='utf-8')
    rc, out, text = render(pw_dir, work, page_html(), extra=('--ledger', work / 'ledger.json'))
    assert rc == 0, text
    assert json.loads((out / 'identity.json').read_text(encoding='utf-8'))['mode'] == 'diagnosis-only'


# ---------------------------------------------------------------- the echo

def identity(tmp_path, line='題名 | 見出し | 0123456789ab'):
    p = tmp_path / 'identity.json'
    p.write_text(json.dumps({'line': line, 'mode': 'allowed'}), encoding='utf-8')
    return p


def echo(tmp_path, name, line):
    p = tmp_path / f'{name}.json'
    p.write_text(json.dumps({'identity_line': line}), encoding='utf-8')
    return p


def test_a_matching_echo_is_kept_and_a_different_one_voids_that_judging(tmp_path):
    ident = identity(tmp_path)
    good = echo(tmp_path, 'ad', '題名 | 見出し | 0123456789ab')
    other = echo(tmp_path, 'tg', '別の題名 | 別の見出し | ffffffffffff')
    rc, out, err = node(KIT, 'verify', ident, good)
    assert rc == 0, err
    rc, out, err = node(KIT, 'verify', ident, good, other)
    assert rc == 1 and 'VOID' in out + err and 'tg.json' in out + err and 'ad.json' not in (out + err).split('VOID')[-1]


def test_a_missing_echo_is_void(tmp_path):
    ident = identity(tmp_path)
    empty = tmp_path / 'mk.json'
    empty.write_text(json.dumps({'total': 20}), encoding='utf-8')
    rc, out, err = node(KIT, 'verify', ident, empty)
    assert rc == 1 and 'VOID' in out + err


# ---------------------------------------------------------------- two scorings per role, within one point, else a third and the median

def decide(tmp_path, roles, mode='allowed', extra=None):
    scores = tmp_path / 'scores.json'
    scores.write_text(json.dumps({'mode': mode, 'roles': roles, **(extra or {})}), encoding='utf-8')
    rc, out, err = node(KIT, 'decide', scores)
    return rc, json.loads(out), err


def s(total, max_=24, **kw):
    return {'total': total, 'max': max_, **kw}


PASSING = {'ad': [s(19), s(19)], 'mk': [s(27, 36), s(27, 36)], 'tg': [s(19), s(18)]}


def test_two_close_scorings_per_role_can_pass(tmp_path):
    rc, d, err = decide(tmp_path, PASSING)
    assert rc == 0 and d['verdict'] == 'pass', d
    assert d['roles']['tg']['rule'] == 'two-within-one-point'


def test_one_scoring_is_not_enough_to_pass(tmp_path):
    rc, d, err = decide(tmp_path, dict(PASSING, ad=[s(19)]))
    assert rc == 1 and d['verdict'] == 'incomplete' and d['roles']['ad']['need'] == 'second scoring'


def test_two_scorings_three_points_apart_need_a_third_and_the_median_decides(tmp_path):
    rc, d, err = decide(tmp_path, dict(PASSING, ad=[s(19), s(16)]))
    assert rc == 1 and d['verdict'] == 'incomplete' and d['roles']['ad']['need'] == 'third scoring'
    rc, d, err = decide(tmp_path, dict(PASSING, ad=[s(19), s(16), s(18)]))
    assert d['roles']['ad']['rule'] == 'median-of-three' and d['roles']['ad']['total'] == 18       # 75%: the median, not the best or the mean
    assert d['verdict'] == 'pass'
    rc, d, err = decide(tmp_path, dict(PASSING, ad=[s(19), s(16), s(15)]))
    assert d['roles']['ad']['total'] == 16 and d['verdict'] == 'fail'                               # 66.7% < 70%


def test_the_line_is_the_one_in_thresholds_and_every_role_must_clear_it(tmp_path):
    rc, d, err = decide(tmp_path, dict(PASSING, mk=[s(25, 36), s(25, 36)]))                        # 69.4% < 70%
    assert d['verdict'] == 'fail' and rc == 1
    rc, d, err = decide(tmp_path, {'ad': [s(17), s(17)], 'mk': [s(26, 36), s(26, 36)], 'tg': [s(17), s(17)]})   # each >= 70% but the mean < 75%
    assert d['verdict'] == 'fail'


def test_must_fix_or_an_item_under_the_line_fails_even_with_a_high_total(tmp_path):
    rc, d, err = decide(tmp_path, dict(PASSING, ad=[s(20, must_fix=1), s(20)]))
    assert d['verdict'] == 'fail'
    rc, d, err = decide(tmp_path, dict(PASSING, tg=[s(20, min_item=1), s(20, min_item=3)]))
    assert d['verdict'] == 'fail'


def test_a_draft_pack_reads_draft_never_pass_or_fail(tmp_path):
    rc, d, err = decide(tmp_path, PASSING, mode='diagnosis-only')
    assert d['verdict'] == 'draft' and rc == 0
    rc, d, err = decide(tmp_path, dict(PASSING, mk=[s(10, 36), s(10, 36)]), mode='diagnosis-only')
    assert d['verdict'] == 'draft'
