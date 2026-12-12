"""First-view (hero) checks in the one render tool: fold-visual, hero-image-weight, fold-microcopy, microcopy-distance.

Synthetic pages only. The browser cases need DESIGN_BROWSER_TEST=1 and a Playwright runtime (OWN_PLAYWRIGHT_DIR); the
registry cases run everywhere. Each new check is shown red on a page that breaks only that property and green on its
repaired twin, and the profile that does not apply it (product-ui) is shown to skip it with a reason.
"""
import base64
import json
import os
import random
import struct
import subprocess
import sys
import zlib
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_core import project  # noqa: E402,F401
from test_measurement_profiles import (  # noqa: E402
    NODE, NORMAL, TOOL, REGISTRY, browser, emitted_ids, prepare, registry,
)
import layer_paths as lp  # noqa: E402

NEW_CHECKS = ['fold-visual', 'hero-image-weight', 'fold-microcopy', 'microcopy-distance']


# ---- the registry (no browser) ----

def test_the_four_first_view_checks_are_registered_with_their_lanes_and_emitted_by_the_tool():
    data = registry()
    assert {i: data['checks'][i]['lane'] for i in NEW_CHECKS} == {
        'fold-visual': 'fail', 'hero-image-weight': 'warn', 'fold-microcopy': 'fail', 'microcopy-distance': 'warn'}
    assert set(NEW_CHECKS) <= emitted_ids(TOOL.read_text())


def test_lp_applies_all_four_and_product_ui_skips_them_each_with_its_own_reason():
    data = registry()['profiles']
    assert set(NEW_CHECKS) <= set(data['lp']['applies'])
    skipped = {row['id']: row['reason'] for row in data['product-ui']['skips']}
    assert set(NEW_CHECKS) <= set(skipped)
    assert len(set(skipped[i] for i in NEW_CHECKS)) == len(NEW_CHECKS), 'a shared copy-pasted reason hides what each check is for'


def test_the_hero_thresholds_are_registry_numbers_and_documented():
    t = registry()['thresholds']
    for key in ('foldVisualMinVisible', 'heroImageMaxBytes', 'heroImageLegacyMinBytes', 'microcopyMaxGapPx'):
        assert type(t[key]) in (int, float) and t[key] > 0, key
    assert 0 < t['foldVisualMinVisible'] <= 1
    doc = (REGISTRY.parent / 'measurement-thresholds.md').read_text()
    for check in NEW_CHECKS:
        assert f'`{check}`' in doc, f'{check} has no row in measurement-thresholds.md'


# ---- fixtures ----

def png(width, height, seed=1):
    """An incompressible RGB PNG (random pixels): its byte size is about 3 * width * height."""
    rnd = random.Random(seed)
    raw = b''.join(b'\x00' + rnd.randbytes(width * 3) for _ in range(height))
    def chunk(tag, body):
        return struct.pack('>I', len(body)) + tag + body + struct.pack('>I', zlib.crc32(tag + body))
    return (b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0))
            + chunk(b'IDAT', zlib.compress(raw, 0)) + chunk(b'IEND', b''))


WEBP_1X1 = base64.b64decode('UklGRhoAAABXRUJQVlA4TA0AAAAvAAAAEAcQERGIiP4HAA==')    # a 1x1 lossless WebP


def webp(pad_bytes=0):
    """A valid 1x1 lossless WebP in the extended container, padded with an unknown chunk (decoders must ignore it)."""
    image = WEBP_1X1[12:]                                    # the VP8L chunk
    vp8x = b'VP8X' + struct.pack('<I', 10) + b'\x00\x00\x00\x00' + (0).to_bytes(3, 'little') + (0).to_bytes(3, 'little')
    junk = b'JUNK' + struct.pack('<I', pad_bytes + (pad_bytes & 1)) + b'\x00' * (pad_bytes + (pad_bytes & 1)) if pad_bytes else b''
    body = b'WEBP' + vp8x + image + junk
    return b'RIFF' + struct.pack('<I', len(body)) + body


COPY = '<p>Readable fixture copy that is long enough to count as body text on the page.</p>'


def hero_page(*, visual='<img data-hero-visual src="hero.png" alt="" width="240" height="240" style="display:block;margin:0 0 16px">',
              before='', cta='<button data-cta>Go</button>', after='', root='<section data-section="hero">{}</section>', gap=''):
    inner = f'{before}{COPY}{visual}{gap}{cta}{after}'
    return NORMAL.replace('CONTENT', root.format(inner))


def run(root, html, profile='lp', viewport=375, assets=None):
    page = root / 'index.html'
    page.write_text(html)
    for name, data in (assets or {'hero.png': png(40, 40)}).items():
        (root / name).write_bytes(data)
    out = root / 'measurement.json'
    out.unlink(missing_ok=True)
    argv = [NODE, str(TOOL), page.as_uri(), '--manifest', str(lp.path(root, 'resolved', 'web.json')), '--viewports', str(viewport),
            '--schemes', 'light', '--json', str(out), '--profile', profile]
    result = subprocess.run(argv, cwd=root, env=os.environ.copy(), capture_output=True, text=True)
    return result, json.loads(out.read_text()) if out.is_file() else None


def rows(report, key, check):
    return [r for r in report[key] if r['id'] == check]


# ---- fold-visual ----

@browser
def test_a_main_visual_inside_the_first_screen_is_green(project):
    root = prepare(project)
    result, report = run(root, hero_page())
    assert result.returncode == 0, result.stdout + result.stderr
    assert not rows(report, 'failures', 'fold-visual')


@browser
def test_a_main_visual_pushed_below_the_first_screen_is_red(project):
    root = prepare(project)
    result, report = run(root, hero_page(before='<div style="height:1000px"></div>'))
    assert result.returncode == 1, result.stdout + result.stderr
    row = rows(report, 'failures', 'fold-visual')
    assert row and row[0]['reason'] == 'below-fold' and row[0]['visibleFraction'] < registry()['thresholds']['foldVisualMinVisible'], report['failures']


@browser
def test_a_page_with_no_main_visual_is_red_not_a_silent_pass(project):
    root = prepare(project)
    result, report = run(root, hero_page(visual=''))
    assert result.returncode == 1, result.stdout + result.stderr
    row = rows(report, 'failures', 'fold-visual')
    assert row and row[0]['reason'] == 'not-found', report['failures']


@browser
def test_a_visual_hidden_at_this_width_is_red(project):
    root = prepare(project)
    hidden = '<img data-hero-visual src="hero.png" alt="" width="240" height="240" style="display:none">'
    result, report = run(root, hero_page(visual=hidden))
    row = rows(report, 'failures', 'fold-visual')
    assert result.returncode == 1 and row and row[0]['reason'] in ('hidden', 'not-found'), report['failures']


@browser
def test_the_data_hero_visual_mark_wins_over_the_largest_image(project):
    """Two pictures: a small marked one in the first screen, a big unmarked one far below. The mark decides (green);
    without the mark the largest image in the hero decides (red)."""
    root = prepare(project)
    small = '<img data-hero-visual src="hero.png" alt="" width="240" height="240" style="display:block;margin:0 0 16px">'
    big = '<img src="big.png" alt="" width="320" height="320" style="display:block;margin:1000px 0 16px">'
    assets = {'hero.png': png(40, 40), 'big.png': png(40, 40, seed=2)}
    marked, report = run(root, hero_page(visual=small, after=big), assets=assets)
    assert marked.returncode == 0 and not rows(report, 'failures', 'fold-visual'), marked.stdout + marked.stderr
    unmarked, report = run(root, hero_page(visual=small.replace(' data-hero-visual', ''), after=big), assets=assets)
    row = rows(report, 'failures', 'fold-visual')
    assert unmarked.returncode == 1 and row and row[0]['reason'] == 'below-fold', report['failures']
    assert row[0]['via'] == 'largest-in-hero'


@browser
def test_without_the_mark_the_largest_image_in_the_hero_section_is_the_visual(project):
    root = prepare(project)
    unmarked = '<img src="hero.png" alt="" width="240" height="240" style="display:block;margin:0 0 16px">'
    result, report = run(root, hero_page(visual=unmarked))
    assert result.returncode == 0 and not rows(report, 'failures', 'fold-visual'), result.stdout + result.stderr
    assert report['runs'][0]['fold']['heroVisual']['via'] == 'largest-in-hero'


@browser
def test_an_image_outside_the_hero_section_is_not_taken_for_the_visual(project):
    root = prepare(project)
    outside = NORMAL.replace('CONTENT', '<section data-section="hero">' + COPY + '<button data-cta>Go</button></section>'
                             '<img src="hero.png" alt="" width="240" height="240" style="display:block">')
    result, report = run(root, outside)
    row = rows(report, 'failures', 'fold-visual')
    assert result.returncode == 1 and row and row[0]['reason'] == 'not-found', report['failures']


@browser
def test_product_ui_does_not_judge_the_first_screen_visual(project):
    root = prepare(project)
    html = hero_page(before='<div style="height:1000px"></div>')
    result, report = run(root, html, profile='product-ui')
    assert result.returncode == 0, result.stdout + result.stderr
    assert not rows(report, 'failures', 'fold-visual')
    skipped = {row['id'] for row in report['skipped']}
    assert set(NEW_CHECKS) <= skipped and not set(NEW_CHECKS) & set(report['applied'])


@browser
def test_the_visual_is_judged_at_every_width_of_the_profile(project):
    """Visible in the first screen of a 1280 window but pushed down on a 375 window by a media query: red only at 375."""
    root = prepare(project)
    css = '<style>@media (max-width:500px){.pad{height:1000px}}</style><div class="pad"></div>'
    wide, report = run(root, hero_page(before=css), viewport=1280)
    assert wide.returncode == 0 and not rows(report, 'failures', 'fold-visual'), wide.stdout + wide.stderr
    narrow, report = run(root, hero_page(before=css), viewport=375)
    assert narrow.returncode == 1 and rows(report, 'failures', 'fold-visual')[0]['at'].endswith('/375px')


# ---- hero-image-weight (warn lane) ----

@browser
def test_a_heavy_hero_image_warns_and_does_not_fail(project):
    root = prepare(project)
    cap = registry()['thresholds']['heroImageMaxBytes']
    side = int((cap / 3) ** 0.5) + 40                        # a PNG of about 3 * side^2 bytes, above the cap
    result, report = run(root, hero_page(), assets={'hero.png': png(side, side)})
    row = rows(report, 'warnings', 'hero-image-weight')
    assert row and row[0]['kind'] == 'too-heavy' and row[0]['bytes'] > cap, report['warnings']
    assert result.returncode == 0 and not rows(report, 'failures', 'hero-image-weight')


@browser
def test_a_light_modern_hero_image_has_no_weight_warning(project):
    root = prepare(project)
    html = hero_page().replace('hero.png', 'hero.webp')
    result, report = run(root, html, assets={'hero.webp': webp()})
    assert not rows(report, 'warnings', 'hero-image-weight'), report['warnings']


@browser
def test_a_legacy_format_above_the_floor_warns_and_the_same_size_in_webp_does_not(project):
    root = prepare(project)
    t = registry()['thresholds']
    size = (t['heroImageLegacyMinBytes'] + t['heroImageMaxBytes']) // 2         # between the floor and the cap
    side = int((size / 3) ** 0.5)
    legacy, report = run(root, hero_page(), assets={'hero.png': png(side, side)})
    row = rows(report, 'warnings', 'hero-image-weight')
    assert row and row[0]['kind'] == 'legacy-format' and row[0]['format'] == 'png', report['warnings']
    modern, report = run(root, hero_page().replace('hero.png', 'hero.webp'), assets={'hero.webp': webp(size)})
    assert not rows(report, 'warnings', 'hero-image-weight'), report['warnings']


@browser
def test_a_tiny_legacy_image_is_not_flagged(project):
    root = prepare(project)
    result, report = run(root, hero_page(), assets={'hero.png': png(20, 20)})
    assert not rows(report, 'warnings', 'hero-image-weight'), report['warnings']


@browser
def test_a_vector_visual_has_nothing_to_weigh(project):
    root = prepare(project)
    svg = '<svg data-hero-visual role="img" aria-label="x" width="240" height="240" style="display:block;margin:0 0 16px"><rect width="240" height="240" fill="currentColor"/></svg>'
    result, report = run(root, hero_page(visual=svg))
    assert result.returncode == 0 and not rows(report, 'failures', 'fold-visual') and not rows(report, 'warnings', 'hero-image-weight')


@browser
def test_the_weight_floor_and_cap_are_read_from_the_registry(project, tmp_path):
    """Lower the cap in a copy of the skills: the light PNG that passed now warns (the tool keeps no copy of the number)."""
    from layer_testkit import copy_skills
    root = prepare(project)
    ok, report = run(root, hero_page(), assets={'hero.png': png(60, 60)})
    assert not rows(report, 'warnings', 'hero-image-weight')
    skills = copy_skills(tmp_path / 'skills', ('own-design-author', 'own-web-build'), lambda data: None)
    file = skills / 'own-design-author/references/measurement-profiles.json'
    data = json.loads(file.read_text())
    data['thresholds']['heroImageMaxBytes'] = 1000
    file.write_text(json.dumps(data))
    page = root / 'index.html'
    argv = [NODE, str(skills / 'own-web-build/scripts/measure_render.mjs'), page.as_uri(), '--manifest', str(lp.path(root, 'resolved', 'web.json')),
            '--viewports', '375', '--schemes', 'light', '--json', str(root / 'm2.json'), '--profile', 'lp']
    subprocess.run(argv, cwd=root, env=os.environ.copy(), capture_output=True, text=True)
    stricter = json.loads((root / 'm2.json').read_text())
    assert rows(stricter, 'warnings', 'hero-image-weight')


# ---- fold-microcopy and microcopy-distance ----

MICRO = '<p data-cta-microcopy style="margin:0 0 16px">Free for the first month, stop any time.</p>'


@browser
def test_microcopy_next_to_the_button_in_the_first_screen_is_green(project):
    root = prepare(project)
    result, report = run(root, hero_page(after=MICRO))
    assert result.returncode == 0, result.stdout + result.stderr
    assert not rows(report, 'failures', 'fold-microcopy') and not rows(report, 'warnings', 'microcopy-distance')


@browser
def test_microcopy_pushed_below_the_first_screen_is_red(project):
    root = prepare(project)
    far = '<div style="height:1000px"></div>' + MICRO
    result, report = run(root, hero_page(after=far))
    row = rows(report, 'failures', 'fold-microcopy')
    assert result.returncode == 1 and row and row[0]['reason'] == 'below-fold', report['failures']


@browser
def test_microcopy_far_from_the_button_but_still_in_the_screen_only_warns(project):
    root = prepare(project)
    gap = registry()['thresholds']['microcopyMaxGapPx']
    far = f'<div style="height:{int(gap) + 80}px"></div>' + MICRO
    result, report = run(root, hero_page(after=far))
    row = rows(report, 'warnings', 'microcopy-distance')
    assert row and row[0]['gap'] > gap, report['warnings']
    assert result.returncode == 0 and not rows(report, 'failures', 'fold-microcopy'), result.stdout + result.stderr


@browser
def test_a_page_without_a_microcopy_mark_is_not_judged_by_these_two(project):
    """The mark is opt-in on the render side; whether the outline requires one is outline_check's job."""
    root = prepare(project)
    result, report = run(root, hero_page())
    assert not rows(report, 'failures', 'fold-microcopy') and not rows(report, 'warnings', 'microcopy-distance')


# ---- the summary says which first-view rows passed, how the visual was found, and what was not evaluated ----

def first_view_lines(result, check):
    """The summary lines of the first-view section that name `check` (stdout only: a pass is not in the JSON failures)."""
    return [line for line in result.stdout.splitlines() if check in line and line.lstrip().startswith(('✓', '-'))]


@browser
def test_a_passing_visual_found_by_the_mark_is_listed_in_the_summary_as_via_mark(project):
    root = prepare(project)
    result, _ = run(root, hero_page())
    lines = first_view_lines(result, 'fold-visual')
    assert result.returncode == 0 and len(lines) == 1 and lines[0].lstrip().startswith('✓') and 'via mark' in lines[0], result.stdout


@browser
def test_a_passing_visual_found_without_the_mark_says_it_was_the_largest_image_in_the_hero(project):
    root = prepare(project)
    result, _ = run(root, hero_page(visual='<img src="hero.png" alt="" width="240" height="240" style="display:block;margin:0 0 16px">'))
    lines = first_view_lines(result, 'fold-visual')
    assert result.returncode == 0 and len(lines) == 1 and 'via largest image in hero' in lines[0], result.stdout


@browser
def test_a_failing_visual_is_not_listed_as_passed(project):
    root = prepare(project)
    result, _ = run(root, hero_page(before='<div style="height:1000px"></div>'))
    assert result.returncode == 1 and not [l for l in first_view_lines(result, 'fold-visual') if l.lstrip().startswith('✓')], result.stdout


@browser
def test_the_summary_lists_each_width_that_passed(project):
    root = prepare(project)
    result, _ = run(root, hero_page(), viewport='375,1280')
    line = first_view_lines(result, 'fold-visual')[0]
    assert '375px' in line and '1280px' in line, line


@browser
def test_microcopy_rows_that_passed_are_listed(project):
    root = prepare(project)
    result, _ = run(root, hero_page(after=MICRO))
    assert first_view_lines(result, 'fold-microcopy')[0].lstrip().startswith('✓'), result.stdout
    assert first_view_lines(result, 'microcopy-distance')[0].lstrip().startswith('✓'), result.stdout


@browser
def test_microcopy_distance_is_reported_as_not_evaluated_when_fold_microcopy_fails(project):
    root = prepare(project)
    result, report = run(root, hero_page(after='<div style="height:1000px"></div>' + MICRO))
    assert rows(report, 'failures', 'fold-microcopy') and not rows(report, 'warnings', 'microcopy-distance')
    line = first_view_lines(result, 'microcopy-distance')
    assert len(line) == 1 and line[0].lstrip().startswith('-') and 'fold-microcopy' in line[0], result.stdout


@browser
def test_an_unmarked_microcopy_is_reported_as_not_evaluated_not_as_passed(project):
    root = prepare(project)
    result, _ = run(root, hero_page())
    lines = first_view_lines(result, 'fold-microcopy')
    assert len(lines) == 1 and lines[0].lstrip().startswith('-') and 'data-cta-microcopy' in lines[0], result.stdout


@browser
def test_a_profile_that_skips_the_first_view_checks_prints_no_first_view_rows(project):
    root = prepare(project)
    result, _ = run(root, hero_page(), profile='product-ui')
    assert 'fold-visual' not in result.stdout, result.stdout


def test_a_stale_manifest_stops_the_render_tool_and_names_the_changed_input(project):
    """No browser needed: the tool stops at the manifest. The message used to say only 'rerun L0', not what changed."""
    import hashlib
    root = prepare(project)
    manifest = lp.path(root, 'resolved', 'web.json')
    recorded = json.loads(manifest.read_text())['input_hashes']
    key = sorted(recorded)[0]
    changed = lp.path(root, 'layers') / key
    changed.write_bytes(changed.read_bytes() + b'\n')
    now = hashlib.sha256(changed.read_bytes()).hexdigest()
    page = root / 'index.html'
    page.write_text(hero_page())
    result = subprocess.run([NODE, str(TOOL), page.as_uri(), '--manifest', str(manifest), '--viewports', '375', '--schemes', 'light', '--profile', 'lp'],
                            cwd=root, env=os.environ.copy(), capture_output=True, text=True)
    assert result.returncode == 2 and 'rerun L0' in result.stderr, result.stderr
    assert key in result.stderr and recorded[key][:12] in result.stderr and now[:12] in result.stderr, result.stderr
    assert str(root) not in result.stderr, 'no absolute local path in the message'


def test_the_docs_say_microcopy_distance_is_not_evaluated_when_fold_microcopy_fails():
    base = Path(__file__).resolve().parents[2]
    row = next(l for l in (base / 'references/measurement-thresholds.md').read_text(encoding='utf-8').splitlines() if l.startswith('| `microcopy-distance`'))
    assert 'fold-microcopy' in row and '測らない' in row, row
    doc = (base.parent / 'own-deliverable-route/references/outline-check.md').read_text(encoding='utf-8')
    assert 'fold-microcopy` が落ちたときは測らない' in doc and 'via mark' in doc and 'via largest image in hero' in doc
