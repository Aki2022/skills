"""judging_kit.mjs: the same render for every judge, a void render refused, the ledger deciding whether judging may start.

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
    names = sorted(p.name for p in (out / 'images').glob('*.png'))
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


# The echo (identity line copied from the prompt), the two-scorings-within-one-point rule and the score-line pass/fail were replaced in
# round 4 by the per-role nonce echo and the verdict from evidenced findings: see test_round4_judging_trust.py.
