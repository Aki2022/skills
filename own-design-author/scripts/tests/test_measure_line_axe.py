"""Two readings of the render measurement that the docs and the report must agree on.

`line-length` is the length of the lines a long paragraph is actually drawn in (the widest drawn line in full-width units),
not the width of the paragraph's box: a long sentence in a wide box is not a long line, and a hard-wrapped paragraph is not
either.

`axe-incomplete` is a failure (unverified contrast is never a pass) that is NOT a violation: axe could not decide. The report
says so, names what it could not decide, and prints it apart from `axe-contrast` (a real violation).
"""
import json
import os
import subprocess

import pytest

from test_core import project  # noqa: F401  (pytest fixture)
from test_measure_endpoints import BROWSER, MEASURE, NODE, NORMAL, prepare
import layer_paths as lp

browser = pytest.mark.skipif(not BROWSER, reason='explicit real browser run required')

WIDE = 'max-width:none;width:1200px;margin:0;padding:0'


def run_page(root, content, width=1280):
    page = root / 'index.html'
    page.write_text(NORMAL.replace('CONTENT', content))
    output = root / 'measurement.json'
    output.unlink(missing_ok=True)
    run = subprocess.run([NODE, str(MEASURE), page.as_uri(), '--manifest', str(lp.path(root, 'resolved', 'web.json')),
                          '--viewports', str(width), '--schemes', 'light', '--json', str(output), '--profile', 'product-ui'],
                         cwd=root, env=os.environ.copy(), capture_output=True, text=True)
    return run, json.loads(output.read_text()) if output.is_file() else None


def failure(result, ident):
    return next((row for row in result['failures'] if row['id'] == ident), None)


# ---------------------------------------------------------------- line-length

CJK = '日本語の長い文章がここに続いていきます。' * 6          # about 120 full-width characters
LATIN = 'The quick brown fox jumps over the lazy dog and keeps running far away. Then it rests.'  # over 80 characters, one drawn line


@browser
def test_a_long_cjk_paragraph_drawn_in_long_lines_is_red(project):
    root = prepare(project)
    run, result = run_page(root, f'<p style="{WIDE}">{CJK}</p>')
    row = failure(result, 'line-length')
    assert row and row['got'] > 48, result['failures']


@browser
def test_a_long_paragraph_in_a_narrow_box_is_green(project):
    root = prepare(project)
    run, result = run_page(root, f'<p style="max-width:40em;margin:0">{CJK}</p>')
    assert failure(result, 'line-length') is None, result['failures']


@browser
def test_a_long_sentence_in_a_wide_box_is_not_a_long_line(project):
    """The box is 75 units wide, the text it holds is drawn in one line of about 36: the doc measures the drawn line."""
    root = prepare(project)
    run, result = run_page(root, f'<p style="{WIDE}">{LATIN}</p>')
    assert failure(result, 'line-length') is None, result['failures']


@browser
def test_a_hard_wrapped_paragraph_in_a_wide_box_is_not_a_long_line(project):
    root = prepare(project)
    lines = '<br>'.join(['日本語の文を短い行で区切って並べています。'] * 6)
    run, result = run_page(root, f'<p style="{WIDE}">{lines}</p>')
    assert failure(result, 'line-length') is None, result['failures']


@browser
def test_the_reported_length_is_the_drawn_line_in_font_size_units(project):
    root = prepare(project)
    run, result = run_page(root, f'<p style="{WIDE}">{CJK}</p>')
    got = result['runs'][0]['measureMaxCh']
    # a 1200px box of 16px full-width text draws 75 characters per line, wrapped at the box edge
    assert 70 <= got <= 75, got


# ---------------------------------------------------------------- axe-incomplete

OVER_IMAGE = ('<div style="background-image:linear-gradient(#fff,#ddd);padding:8px;width:300px">'
              '<p style="margin:0;color:#222">Text over a background image</p></div>')
LOW_CONTRAST = '<p style="margin:0;color:#aaaaaa">Pale text on white</p>'


@browser
def test_text_axe_cannot_decide_is_reported_as_unverified_and_not_as_a_violation(project):
    root = prepare(project)
    run, result = run_page(root, OVER_IMAGE, 375)
    row = failure(result, 'axe-incomplete')
    assert row, result['failures']
    assert failure(result, 'axe-contrast') is None
    assert row['kind'] == 'unverified' and 'not a violation' in row['note']
    entry = row['incomplete'][0]
    assert entry['id'] == 'color-contrast' and entry['count'] >= 1
    assert entry['targets'] and entry['why'], entry          # what could not be decided, and why axe could not decide it
    assert run.returncode == 1
    printed = run.stdout
    assert '違反ではない' in printed and 'axe-incomplete' in printed


@browser
def test_a_real_axe_violation_keeps_its_own_label(project):
    root = prepare(project)
    run, result = run_page(root, LOW_CONTRAST, 375)
    assert failure(result, 'axe-contrast'), result['failures']
    line = next(l for l in run.stdout.splitlines() if 'axe-contrast' in l)
    assert '違反ではない' not in line


def test_the_threshold_doc_describes_both_axe_rows():
    from test_core import SKILL
    text = (SKILL / 'references/measurement-thresholds.md').read_text(encoding='utf-8')
    assert '`axe-incomplete`' in text and '`axe-contrast`' in text
    row = next(l for l in text.splitlines() if l.startswith('| `axe-incomplete`'))
    assert '違反ではない' in row and '失格' in row
