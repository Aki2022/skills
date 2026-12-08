"""judging_kit.mjs, round 8: judges do not count headings, and the page does not end in a thin strip.

Observed on one real page run (generic description):
- a judge asked for "the 3rd heading from the top" counted a small label above a list (not a heading) as a heading,
  so its echo was wrong and the role went incomplete; the same label confused judges every time, even within the first 3;
- the last image was a thin, almost empty strip (the remainder after the overlap), and three judges wrote they could
  not tell what it showed.

The fix: render marks every h1-h3 with a number in a strip left of the page (outside it), and the prompt names the mark and
the image (never the heading's text); the last slice is merged into the one before when the new content left is below a
policy threshold.

All fixtures are invented and generic. Browser tests skip with a reason when Playwright is missing; the rest never need one.
"""
import json
import re
import struct
import sys
import zlib
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, SKILL, node, mod_eval, pw_dir, work  # noqa: F401
from test_round4_judging_trust import ROLES, render  # noqa: F401
from test_round5_judge_settings import Case, brief, HEADS  # noqa: F401

KIT = SCRIPTS / 'judging_kit.mjs'
POLICY = json.loads((SKILL / 'assets' / 'judging-policy.json').read_text(encoding='utf-8'))
S = POLICY['slice']


def png_pixels(p):
    """Decode an 8-bit, non-interlaced RGB/RGBA PNG (what Chromium screenshots are). Returns (w, h, rows of (r, g, b))."""
    b = Path(p).read_bytes()
    assert b[:8] == b'\x89PNG\r\n\x1a\n'
    i, idat, w, h, bpp = 8, b'', 0, 0, 3
    while i < len(b):
        n = struct.unpack('>I', b[i:i + 4])[0]
        t, d = b[i + 4:i + 8], b[i + 8:i + 8 + n]
        if t == b'IHDR':
            w, h, depth, ctype, _, _, inter = struct.unpack('>IIBBBBB', d)
            assert depth == 8 and ctype in (2, 6) and inter == 0, (depth, ctype, inter)
            bpp = 3 if ctype == 2 else 4
        elif t == b'IDAT':
            idat += d
        i += 12 + n
    raw, stride, rows, prev = zlib.decompress(idat), w * bpp, [], bytearray(w * bpp)
    for y in range(h):
        f, line = raw[y * (stride + 1)], bytearray(raw[y * (stride + 1) + 1:(y + 1) * (stride + 1)])
        for x in range(stride):
            a = line[x - bpp] if x >= bpp else 0
            up = prev[x]
            c = prev[x - bpp] if x >= bpp else 0
            if f == 1:
                line[x] = (line[x] + a) & 255
            elif f == 2:
                line[x] = (line[x] + up) & 255
            elif f == 3:
                line[x] = (line[x] + (a + up) // 2) & 255
            elif f == 4:
                pa, pb, pc = abs(up - c), abs(a - c), abs(a + up - 2 * c)
                line[x] = (line[x] + (a if pa <= pb and pa <= pc else up if pb <= pc else c)) & 255
        rows.append([tuple(line[x * bpp:x * bpp + 3]) for x in range(w)])
        prev = line
    return w, h, rows


# ================================================================ 1. a thin remainder at the end of the page is merged into the slice before

def plan(page_h, slice_h=S['height_px'], overlap=S['overlap_px'], tail=None):
    tail = S['min_tail_px'] if tail is None else tail
    return mod_eval('judging_kit.mjs', f'M.slicePlan({page_h}, {slice_h}, {overlap}, {tail})')


def test_the_tail_threshold_lives_in_the_policy():
    assert 0 < S['min_tail_px'] < S['height_px'] - S['overlap_px']
    assert 'min_tail_px' in KIT.read_text(encoding='utf-8')                                     # the kit reads it; it does not hard-code it
    assert S['mark_px'] > 0 and 'mark_px' in KIT.read_text(encoding='utf-8') and 'MARK_PX = ' not in KIT.read_text(encoding='utf-8')


def test_the_slice_plan_never_ends_in_a_thin_remainder_and_keeps_the_overlap():
    h, o, t = S['height_px'], S['overlap_px'], S['min_tail_px']
    step = h - o
    for page_h in [1, 500, h, h + 1, h + t - 1, h + t, h + step - 1, h + step + 1, 2 * h, h + 2 * step + 30, h + 2 * step + t, 9 * h + 7]:
        p = plan(page_h)
        assert p[0]['y'] == 0 and p[-1]['y'] + p[-1]['h'] == page_h, (page_h, p)                  # covers the page, ends at its bottom
        for a, b in zip(p, p[1:]):
            assert b['y'] == a['y'] + step and a['h'] == h, (page_h, p)                         # every cut overlaps by overlap_px
        if len(p) > 1:
            new = page_h - (p[-2]['y'] + h)
            assert new >= t and p[-1]['h'] >= o + t, (page_h, p)                                # the last image brings real content
        assert p[-1]['h'] < h + t, (page_h, p)                                                  # a merged slice grows by less than the threshold


def test_a_remainder_just_below_the_threshold_is_merged_and_one_at_it_is_kept():
    h, o, t = S['height_px'], S['overlap_px'], S['min_tail_px']
    assert plan(h + t - 1) == [{'y': 0, 'h': h + t - 1}]
    assert plan(h + t) == [{'y': 0, 'h': h}, {'y': h - o, 'h': o + t}]


def exact_page(height, pre=''):
    return ('<!doctype html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">'
            '<title>t</title><style>body{margin:0;font:16px sans-serif;background:#fff;color:#111} h1,h2,p,ul{margin:0}</style></head>'
            f'<body><section data-section="a-top" style="height:{height}px;overflow:hidden">{pre}<h1 style="height:60px">TOP-HEAD</h1></section></body></html>')


def test_render_does_not_end_in_a_thin_strip_and_labels_stay_consistent(pw_dir, work):
    h, o = S['height_px'], S['overlap_px']
    page_h = h + (h - o) + 30                       # the old cut left a last image of overlap + 30 px: almost all repeat
    rc, out, text = render(pw_dir, work, exact_page(page_h))
    assert rc == 0, text
    ident = json.loads((out / 'identity.json').read_text(encoding='utf-8'))
    key = json.loads((out / 'echo-key.json').read_text(encoding='utf-8'))
    assert ident['page_height']['pc'] == page_h
    pcs = sorted(n for n in ident['images'] if n.startswith('pc-'))
    heights = [png_pixels(out / 'images' / n)[1] - S['code_band_px'] for n in pcs]
    assert heights == [h, page_h - (h - o)], heights                                           # merged into pc-02, not a pc-03 strip
    assert ident['slices']['pc'] == len(pcs) and sorted(key['images']) == sorted(ident['images'])


# ================================================================ 2. every heading carries a numbered mark outside the page; prompts name the mark

EYEBROW = '<p class="eyebrow" style="font-size:13px;letter-spacing:.1em">A SMALL LABEL OVER A LIST</p><ul><li>one</li><li>two</li></ul>'


def marked_page():
    return ('<!doctype html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">'
            '<title>t</title><style>body{margin:0;font:16px sans-serif;background:#fff;color:#111} h1,h2,h3,p,ul{margin:0}</style></head><body>'
            '<section data-section="a-top" style="height:400px"><h1>FIRST-HEAD</h1></section>'
            f'<section data-section="b-mid" style="height:400px">{EYEBROW}</section>'
            '<section data-section="c-more" style="height:400px"><h2>SECOND-HEAD</h2></section>'
            '<section data-section="d-end" style="height:400px"><h3>THIRD-HEAD</h3></section></body></html>')


def test_render_marks_each_heading_in_a_strip_outside_the_page_and_not_the_label(pw_dir, work):
    rc, out, text = render(pw_dir, work, marked_page())
    assert rc == 0, text
    ident = json.loads((out / 'identity.json').read_text(encoding='utf-8'))
    marks = ident['heading_marks']
    g = marks['gutter_px']
    assert g == S['mark_gutter_px'] > 0
    w, hgt, rows = png_pixels(out / 'images' / 'pc-01.png')
    assert w == 1280 + g                                                                        # the page keeps its 1280px; the strip is outside
    got = marks['images']['pc-01.png']
    assert [m['n'] for m in got] == [1, 2, 3], got                                              # h1-h3 only; the label is not a heading
    assert [m['y'] for m in got] == [0, 800, 1200], got

    def ink(y0, y1):                                                                            # light pixels (a drawn number) in the dark strip
        return sum(1 for y in range(max(0, y0), min(hgt, y1)) for x in range(g) if sum(rows[y][x]) > 450)
    for m in got:
        assert ink(m['y'], m['y'] + 24) > 10, m
    assert ink(420, 780) == 0                                                                   # nothing beside the label and its list
    key = json.loads((out / 'echo-key.json').read_text(encoding='utf-8'))
    for r in ROLES:
        assert key['roles'][r]['detail'] == ['FIRST-HEAD', 'SECOND-HEAD', 'THIRD-HEAD'][key['roles'][r]['detail_index'] - 1]
    sps = [n for n in ident['images'] if n.startswith('sp-')]
    assert sorted(m['n'] for n in sps for m in marks['images'][n]) == [1, 2, 3]


def test_prompts_name_the_mark_and_its_image_and_never_ask_to_count(tmp_path):
    c = Case(tmp_path / 'c')
    out = tmp_path / 'brief'
    rc, so, se = brief(c, out)
    assert rc == 0, so + se
    for job in json.loads((out / 'jobs.json').read_text(encoding='utf-8')):
        text = Path(job['prompt']).read_text(encoding='utf-8')
        k = c.key[job['role']]
        n = k['detail_index']
        img = next(name for name, ms in c.marks['images'].items() if name.startswith('pc-') and n in [m['n'] for m in ms])
        assert f'#{n}' in text and img in text, job['id']
        assert '番目' not in text and '数え' in text, job['id']                                  # it says: do not count
        for hd in HEADS:
            assert hd not in text, (job['id'], hd)                                              # the answer is only in the image
        assert '左の帯' in text, job['id']


def test_brief_stops_for_a_pack_rendered_without_heading_marks(tmp_path):
    c = Case(tmp_path / 'c')
    ident = json.loads((c.pack / 'identity.json').read_text(encoding='utf-8'))
    ident.pop('heading_marks', None)
    (c.pack / 'identity.json').write_text(json.dumps(ident), encoding='utf-8')
    rc, so, se = brief(c, tmp_path / 'brief')
    assert rc == 2 and 'render' in se, so + se


def test_docs_describe_the_marks_and_the_tail():
    judging = (SKILL / 'references' / 'judging.md').read_text(encoding='utf-8')
    kit = (SKILL / 'references' / 'judging-kit.md').read_text(encoding='utf-8')
    for needle in ('min_tail_px', 'mark_gutter_px', 'heading_marks'):
        assert needle in judging + kit, needle
    assert '数えない' in judging


def row_page():
    cell = '<div style="flex:1"><h3>{}</h3><p>text</p></div>'
    return ('<!doctype html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">'
            '<title>t</title><style>body{margin:0;font:16px sans-serif;background:#fff;color:#111} h1,h2,h3,p{margin:0} .row{display:flex;gap:20px}'
            '@media (max-width:600px){.row{display:block}}</style></head><body>'
            '<section data-section="a-top" style="height:300px"><h1>ROW-H1</h1></section>'
            f'<section data-section="b-mid" style="height:300px"><div class="row">{"".join(cell.format(f"ROW-CELL-{i}") for i in (1, 2, 3))}</div></section>'
            '<section data-section="c-more" style="height:300px"><h2>ROW-H2</h2></section></body></html>')


def test_headings_side_by_side_get_no_overprinted_mark_and_are_never_the_target(pw_dir, work):
    # observed: three cards in one row put #3 #4 #5 at the same height; the numbers printed over each other
    for _ in range(3):
        rc, out, text = render(pw_dir, work, row_page())
        assert rc == 0, text
        ident = json.loads((out / 'identity.json').read_text(encoding='utf-8'))
        pc = [m['n'] for m in ident['heading_marks']['images']['pc-01.png']]
        assert pc == [1, 5], pc                                                                 # the three in one row are not marked at 1280px
        sp = sorted(m['n'] for n, ms in ident['heading_marks']['images'].items() if n.startswith('sp-') for m in ms)
        assert sp == [1, 2, 3, 4, 5], sp                                                        # at 375px they stack, so each is marked
        key = json.loads((out / 'echo-key.json').read_text(encoding='utf-8'))
        for r in ROLES:
            n = key['roles'][r]['detail_index']
            assert any(n in [m['n'] for m in ms] for ms in ident['heading_marks']['images'].values()), (r, n)


def test_the_echo_key_only_targets_headings_that_carry_a_mark():
    keys = mod_eval('judging_lib.mjs', 'Array.from({length: 40}, () => M.buildEchoKey(["A","B","C","D","E","F","G","H"], [], [1, 5, 6, 7, 8]))')
    for k in keys:
        idx = [k['roles'][r]['detail_index'] for r in ROLES]
        assert all(i in (1, 5, 6, 7, 8) for i in idx) and k['roles']['ad']['detail_index'] in (1, 5, 6), idx   # ad: the first 3 marked ones
        assert len(set(idx)) == len(idx)
