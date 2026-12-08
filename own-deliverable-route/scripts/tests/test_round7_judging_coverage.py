"""judging_kit.mjs, round 7: every image was opened, every source is readable whole, slice edges are not breakage.

Observed on one real page run (generic description):
- a judge wrote in its answer that it had not opened three of the images, yet `verify` passed it (it checked only the role's
  echo code), so its scoring counted;
- sources were cut at the judges' byte cap, so the fact-checking judge could not check 4-6 facts per round;
- a table cut at the bottom edge of one slice was read as broken layout (and a real breakage was taken for a cut).

All fixtures are invented and generic. Browser tests skip with a reason when Playwright is missing; the rest never need one.
"""
import hashlib
import json
import re
import struct
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, SKILL, node, mod_eval, page_html, pw_dir, work, PIXEL  # noqa: F401
from test_round4_judging_trust import Run, overclaim, ROLES, OVERCLAIM_QUOTE, SOURCE_QUOTE, render  # noqa: F401
from test_round5_judge_settings import Case, brief, judged, answer, UPHELD, PAGE_HTML, sha  # noqa: F401

KIT = SCRIPTS / 'judging_kit.mjs'
POLICY = json.loads((SKILL / 'assets' / 'judging-policy.json').read_text(encoding='utf-8'))
SCHEMA = json.loads((SKILL / 'assets' / 'judge-output.schema.json').read_text(encoding='utf-8'))


def others_valid(run, but):
    for r in ROLES:
        for _ in range(2 if r != but else 1):
            run.judge(r)


# ================================================================ 1. a judge must return the code drawn into every image it was given

def test_a_scoring_that_misses_one_image_code_is_void_and_names_the_image(tmp_path):
    run = Run(tmp_path / 'run')
    others_valid(run, 'mk')
    codes = dict(run.image_codes)
    codes.pop('sp-01.png')
    run.judge('mk', findings=[overclaim()], echo={'nonce': run.key['mk']['nonce'], 'detail': run.key['mk']['detail'], 'images': codes})
    rc, d, text = run.decide()
    void = d['roles']['mk']['void_scorings']
    assert [v['file'] for v in void] == ['mk-2.json'] and 'sp-01.png' in void[0]['reason'], text
    assert d['verdict'] == 'incomplete' and d['awaiting_verification_findings'] == [], text       # its finding is not counted
    rc, so, se = node(KIT, 'verify', run.pack, run.dir)
    assert rc == 1 and 'mk-2.json' in so and 'sp-01.png' in so, so + se


def test_a_wrong_code_for_one_image_voids_the_scoring_and_names_that_image(tmp_path):
    run = Run(tmp_path / 'run')
    others_valid(run, 'ad')
    codes = dict(run.image_codes, **{'pc-02.png': 'ZZZZ'})
    run.judge('ad', echo={'nonce': run.key['ad']['nonce'], 'detail': run.key['ad']['detail'], 'images': codes})
    rc, d, text = run.decide()
    [v] = d['roles']['ad']['void_scorings']
    assert 'pc-02.png' in v['reason'] and 'pc-01.png' not in v['reason'], text


def test_codes_are_compared_without_case_or_spaces(tmp_path):
    run = Run(tmp_path / 'run')
    others_valid(run, 'tg')
    codes = {k: ' '.join(v.lower()) for k, v in run.image_codes.items()}
    run.judge('tg', echo={'nonce': run.key['tg']['nonce'], 'detail': run.key['tg']['detail'], 'images': codes})
    rc, d, text = run.decide()
    assert rc == 0 and d['verdict'] == 'ready', text


def test_a_scoring_that_says_it_did_not_open_an_image_is_void_even_with_every_code(tmp_path):
    run = Run(tmp_path / 'run')
    others_valid(run, 'r1')
    run.judge('r1', echo={'nonce': run.key['r1']['nonce'], 'detail': run.key['r1']['detail'], 'images': dict(run.image_codes), 'not_opened': ['sp-01.png']})
    rc, d, text = run.decide()
    [v] = d['reader']['void_scorings']
    assert 'sp-01.png' in v['reason'], text


def test_a_pack_without_image_codes_never_passes_silently(tmp_path):
    run = Run(tmp_path / 'run')
    key = json.loads((run.pack / 'echo-key.json').read_text(encoding='utf-8'))
    del key['images']
    (run.pack / 'echo-key.json').write_text(json.dumps(key), encoding='utf-8')
    run.full()
    rc, d, text = run.decide()
    assert rc == 1 and d['verdict'] != 'ready', text
    assert all(v['reason'] for r in ('ad', 'mk', 'tg') for v in d['roles'][r]['void_scorings']) and len(d['roles']['ad']['void_scorings']) == 2


def test_the_schema_asks_for_every_image_code_and_lets_a_judge_say_what_it_did_not_open():
    echo = SCHEMA['properties']['echo']
    assert 'images' in echo['required'] and echo['properties']['images']['type'] == 'object'
    assert echo['properties']['not_opened']['type'] == 'array'


def test_prompts_ask_for_the_image_codes_but_never_carry_them(tmp_path):
    c = Case(tmp_path / 'c')
    out = tmp_path / 'brief'
    rc, so, se = brief(c, out)
    assert rc == 0, so + se
    for p in out.glob('*/prompt.md'):
        t = p.read_text(encoding='utf-8')
        assert 'echo.images' in t and 'not_opened' in t, p
        assert not any(code in t for code in c.image_codes.values()), p


# ================================================================ 2. a proof mark's source is readable whole, or the handout stops naming it

def big_source(n_lines=3000):
    return ''.join(f'行 {i:05d} の事実。\n' for i in range(n_lines)) + 'TAIL-FACT-AFTER-THE-CAP\n'


def handout_with(c, text):
    (c.repo / 'docs' / 'evidence.md').write_text(text, encoding='utf-8')
    return node(KIT, 'handout', c.page, c.pack, c.handout, '--repo', c.repo)


def parts_of(sources, pid):
    files = sorted(sources.glob(f'{pid}.*txt'), key=lambda p: (0, 0) if p.name == f'{pid}.txt' else (1, int(p.name.split('.')[1])))
    return files


def test_a_source_over_the_cap_is_split_into_numbered_parts_that_together_hold_it_all(tmp_path):
    c = Case(tmp_path / 'c')
    text = big_source()
    assert len(text.encode('utf-8')) > POLICY['source_cap_bytes'] * 2
    rc, so, se = handout_with(c, text)
    assert rc == 0, so + se
    files = parts_of(c.handout / 'sources', 'p-001')
    assert len(files) >= 3 and files[0].name == 'p-001.txt' and files[1].name == 'p-001.2.txt', [f.name for f in files]
    bodies = [f.read_text(encoding='utf-8') for f in files]
    assert all('バイトで切った' not in b for b in bodies)
    assert 'p-001.2.txt' in bodies[0]                                                       # the first part names where it continues
    joined = ''.join(bodies)
    for i in range(0, 3000, 97):
        assert f'行 {i:05d} の事実。' in joined, i
    assert 'TAIL-FACT-AFTER-THE-CAP' in bodies[-1]
    for b in bodies:
        assert len(b.encode('utf-8')) <= POLICY['source_cap_bytes'] + 400


def test_brief_hands_every_part_to_the_fact_checking_judge(tmp_path):
    c = Case(tmp_path / 'c')
    assert handout_with(c, big_source())[0] == 0
    out = tmp_path / 'brief'
    rc, so, se = brief(c, out)
    assert rc == 0, so + se
    want = sorted(p.name for p in (c.handout / 'sources').iterdir())
    assert sorted(p.name for p in (out / 'mk-1' / 'sources').iterdir()) == want and 'p-001.2.txt' in want


def test_a_source_too_large_to_hand_out_stops_the_handout_and_names_the_mark_and_the_file(tmp_path):
    c = Case(tmp_path / 'c')
    huge = 'x' * 80 + '\n'
    rc, so, se = handout_with(c, huge * (POLICY['verify_source_cap_bytes'] // len(huge) + 10))
    assert rc == 2 and 'p-001' in se and 'docs/evidence.md' in se and '#' in se, so + se


def test_the_verifier_without_a_repo_reads_all_parts_of_a_split_source(tmp_path):
    c = judged(tmp_path, mk_findings=(overclaim(source_quote='TAIL-FACT-AFTER-THE-CAP'),))
    assert handout_with(c, big_source())[0] == 0
    vf = tmp_path / 'vf'
    rc, so, se = node(KIT, 'candidates', c.dir, '--pack', c.pack, '--out', vf, '--handout', c.handout)
    assert rc == 0, so + se
    answer(c, vf, [dict(UPHELD, source_quote='TAIL-FACT-AFTER-THE-CAP')])
    rc, so, se = node(KIT, 'decide', c.dir, '--pack', c.pack, '--verify', vf)
    d = json.loads(so)
    assert d['verdict'] == 'not-ready' and d['confirmed_findings'][0]['basis'] == ['verified'], so + se


# ================================================================ 3. slices overlap, and judges are told the bottom edge is a cut

def png_size(p):
    b = Path(p).read_bytes()
    assert b[:8] == b'\x89PNG\r\n\x1a\n'
    return struct.unpack('>II', b[16:24])


def test_the_slice_parameters_live_in_the_policy_and_not_in_the_kit():
    s = POLICY['slice']
    assert s['height_px'] >= 200 and 0 < s['overlap_px'] < s['height_px'] and s['code_band_px'] > 0
    assert POLICY['echo']['image_code_length'] >= 4
    kit = KIT.read_text(encoding='utf-8')
    assert '1600' not in kit


def test_render_overlaps_consecutive_slices_and_records_codes_per_image(pw_dir, work):
    s = POLICY['slice']
    tall = f'<div style="height:{s["height_px"] * 2}px;background:#ddd"></div>'
    rc, out, text = render(pw_dir, work, page_html(body=tall))
    assert rc == 0, text
    ident = json.loads((out / 'identity.json').read_text(encoding='utf-8'))
    key = json.loads((out / 'echo-key.json').read_text(encoding='utf-8'))
    assert ident['slice'] == {'height_px': s['height_px'], 'overlap_px': s['overlap_px'], 'code_band_px': s['code_band_px']}
    assert sorted(key['images']) == sorted(ident['images'])
    assert all(re.fullmatch(r'[A-Z0-9]+', c) and len(c) == POLICY['echo']['image_code_length'] for c in key['images'].values())
    pcs = sorted(n for n in ident['images'] if n.startswith('pc-'))
    heights = [png_size(out / 'images' / n)[1] - s['code_band_px'] for n in pcs]
    page_h = ident['page_height']['pc']
    step = s['height_px'] - s['overlap_px']
    assert heights[:-1] == [s['height_px']] * (len(pcs) - 1)
    assert (len(pcs) - 1) * step + heights[-1] == page_h and len(pcs) >= 2, (heights, page_h)   # the last slice ends at the bottom; each step overlaps
    assert png_size(out / 'images' / pcs[0])[0] == 1280 + POLICY['slice']['mark_gutter_px']      # round 8: the page is 1280px; the heading marks sit left of it
    for code in key['images'].values():
        assert code not in (out / 'identity.json').read_text(encoding='utf-8') and code not in (out / 'page-text.txt').read_text(encoding='utf-8')


def test_judges_are_told_the_overlap_and_that_a_bottom_edge_is_a_cut(tmp_path):
    c = Case(tmp_path / 'c')
    ident = json.loads((c.pack / 'identity.json').read_text(encoding='utf-8'))
    ident['slice'] = {'height_px': 1500, 'overlap_px': 173, 'code_band_px': 40}
    (c.pack / 'identity.json').write_text(json.dumps(ident), encoding='utf-8')
    out = tmp_path / 'brief'
    rc, so, se = brief(c, out)
    assert rc == 0, so + se
    for role in ROLES:
        t = (out / f'{role}-1' / 'prompt.md').read_text(encoding='utf-8')
        assert '173px' in t and '切れ目' in t and '崩れではない' in t, role
    crit = (SKILL / 'references' / 'finding-criteria.md').read_text(encoding='utf-8')
    assert '重な' in crit


def test_brief_stops_for_a_pack_rendered_without_slice_geometry(tmp_path):
    c = Case(tmp_path / 'c')
    ident = json.loads((c.pack / 'identity.json').read_text(encoding='utf-8'))
    ident.pop('slice', None)
    (c.pack / 'identity.json').write_text(json.dumps(ident), encoding='utf-8')
    rc, so, se = brief(c, tmp_path / 'brief')
    assert rc == 2 and 'render' in se, so + se


def test_docs_describe_the_image_codes_the_parts_and_the_overlap():
    judging = (SKILL / 'references' / 'judging.md').read_text(encoding='utf-8')
    kit = (SKILL / 'references' / 'judging-kit.md').read_text(encoding='utf-8')
    for needle in ('echo.images', 'not_opened', 'overlap_px'):
        assert needle in judging + kit, needle
    assert '.2.txt' in kit and 'code_band_px' in kit
