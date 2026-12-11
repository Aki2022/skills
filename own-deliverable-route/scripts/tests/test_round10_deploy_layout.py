"""The deployed layout is checked, not the source tree: every local file the page references is in the build output, and the fonts are the pinned bytes.

Observed (a real product run, generic description): the page itself was deployed, but the deploy build left out the directory that holds the
self-hosted fonts. Production would have drawn the page with different fonts than the measured build. Every check up to then read the
source tree or the measured folder, so nothing could see it.

Decision: `deploy_check.mjs <deploy output dir> <page in it> --repo <repo>` walks the page's local references (links, scripts, images,
srcset, media, and every url() / @import of the inline and linked CSS, recursively) and fails on a file that is missing from the output
(`references`); and every self-hosted font the page's @font-face names must hash to a SHA-256 the fixed render environment pins
(`fonts-bytes`: the bytes the measurement drew). Remote, data:, fragment and navigation links are not files of the page. Without an
environment the font bytes cannot be compared: the run says so and exits 3 (never a pass). A recorded `deploy-layout` receipt binds the
ledger like the external audit's. No browser, no network. All fixtures are invented and generic.

Later additions (test_round12_deploy_mechanical.py) run in the same pass: links, head-meta, csp-hosts and tracked. The fixture below is
therefore a COMPLETE page: an absolute canonical and OGP on the site's origin, an image for the share card, a target for every local
link, and a git index that lists every file (a deploy output that is a work tree).
"""
import hashlib
import json
import subprocess
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, failed, mod_eval, node, outline_yaml, page_html, pw_dir, run_check, work  # noqa: F401,E402
from test_round2_gate import receipts  # noqa: F401,E402

CHECK = SCRIPTS / 'deploy_check.mjs'
FONT = b'wOF2 pinned font bytes (invented)'
FONT_SHA = hashlib.sha256(FONT).hexdigest()
PNG = b'\x89PNG invented'

PAGE = '''<!doctype html><html lang="ja"><head><meta charset="utf-8">
<link rel="stylesheet" href="css/app.css">
<link rel="icon" href="/favicon.ico">
<link rel="canonical" href="https://site.example/lp/">
<meta property="og:title" content="見出し"><meta property="og:url" content="https://site.example/lp/"><meta property="og:image" content="https://site.example/img/og.png">
<script src="/js/app.js" defer></script>
<style>.hero{background:url(img/bg.png)} @font-face{font-family:Inline;src:url(fonts/f.woff2) format("woff2")}</style>
</head><body><main>
<img src="img/a.png" srcset="img/a.png 1x, img/a@2x.png 2x" alt="">
<picture><source srcset="img/p.webp" type="image/webp"><img src="img/p.png" alt=""></picture>
<a href="other.html">別のページ（配信の対象は別に見る）</a><a href="#top">上</a><a href="mailto:?subject=contact">連絡</a>
<img src="https://cdn.example/remote.png" alt=""><img src="//cdn.example/r2.png" alt=""><img src="data:image/gif;base64,R0lGODlhAQABAAAAACw=" alt="">
</main></body></html>'''
CSS = '''@import "base.css";
@font-face{font-family:Self;src:url("../fonts/f.woff2") format("woff2"),url(../fonts/f.woff) format("woff")}
.x{background:url(../img/sprite.svg#icon)} .y{background:url(#local)} .z{background:url("data:image/png;base64,AA==")}'''
BASE = '.b{background:url(../img/base-bg.png)}'
FILES = {'index.html': PAGE, 'css/app.css': CSS, 'css/base.css': BASE, 'js/app.js': 'void 0', 'favicon.ico': 'ico',
         'other.html': '<p>別のページ</p>', 'img/og.png': PNG, 'img/bg.png': PNG, 'img/a.png': PNG, 'img/a@2x.png': PNG, 'img/p.webp': PNG, 'img/p.png': PNG, 'img/sprite.svg': '<svg/>', 'img/base-bg.png': PNG,
         'fonts/f.woff2': FONT, 'fonts/f.woff': FONT}


def env_json(fonts=((FONT_SHA, 'fonts/f.woff2'),), remote=None):
    cfg = {'schema_version': 1, 'fonts': [{'path': p, 'url_path': '/' + p, 'family': 'Pinned', 'sha256': s} for s, p in fonts]}
    if remote:
        cfg['remote_fonts'] = {'origins': ['https://fonts.example'], 'families': ['R'], 'files': remote}
    return cfg


def git(out, *args):
    r = subprocess.run(['git', '-C', str(out), *args], capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    return r.stdout


def build(tmp_path, files=None, drop=(), env=True, untracked=(), tracked=True, ignored=False):
    """A deploy output. By default it is a git work tree whose index lists every file (`untracked` names files left out of the index;
    `tracked=False` makes it a plain folder outside any repository; `ignored=True` makes the whole folder a gitignored build product)."""
    out = tmp_path / 'dist'
    for rel, body in (FILES if files is None else files).items():
        if rel in drop:
            continue
        p = out / rel
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_bytes(body if isinstance(body, bytes) else body.encode('utf-8'))
    if tracked:
        repo = tmp_path if ignored else out
        git(repo, 'init', '-q')
        if ignored:
            (tmp_path / '.gitignore').write_text('dist/\n', encoding='utf-8')
            git(tmp_path, 'add', '.gitignore')
        else:
            for rel in (files if files is not None else FILES):
                if rel not in drop and rel not in untracked:
                    git(out, 'add', '--', rel)
    if env is not False:
        (tmp_path / 'env.json').write_text(json.dumps(env_json() if env is True else env), encoding='utf-8')
    return out


def run(tmp_path, out, *extra, page='index.html', env=True):
    argv = [CHECK, out, page, *extra]
    if env:
        argv += ['--environment', tmp_path / 'env.json']
    rc, so, se = node(*argv)
    return rc, (json.loads(so) if so.strip().startswith('{') else None), se


def refs(tmp_path):
    return mod_eval('deploy_lib.mjs', 'M.localReferences(' + json.dumps(PAGE) + ', "index.html", ' + json.dumps(str(build(tmp_path))) + ')')


# ================================================================ green

def test_green_a_complete_deploy_with_pinned_fonts_passes_and_counts_what_it_walked(tmp_path):
    out = build(tmp_path)
    rc, d, err = run(tmp_path, out)
    assert rc == 0 and d['ok'] is True, err
    assert all(c['ok'] for c in d['checks'].values()) and set(d['checks']) == {'page', 'references', 'fonts-bytes', 'links', 'head-meta', 'csp-hosts', 'tracked'}
    assert d['references']['missing'] == [] and d['references']['total'] == 13, d['references']
    assert d['fonts']['checked'] == 2 and d['fonts']['mismatched'] == [], d['fonts']


def test_the_walk_finds_html_attributes_srcset_and_nested_css_urls_and_skips_what_is_not_a_file_of_the_page(tmp_path):
    found = sorted(refs(tmp_path))
    for want in ('css/app.css', 'favicon.ico', 'js/app.js', 'img/bg.png', 'img/a.png', 'img/a@2x.png', 'img/p.webp', 'img/p.png', 'fonts/f.woff2'):
        assert want in found, (want, found)
    for skip in ('other.html', '#top', 'lp/', 'https://cdn.example/remote.png', '//cdn.example/r2.png'):
        assert not any(skip in f for f in found), (skip, found)
    assert not any(f.startswith(('data:', 'mailto:')) for f in found)


# ================================================================ red: each named failure, and only its check

def test_red_the_fonts_directory_missing_from_the_output_is_the_reported_incident(tmp_path):
    out = build(tmp_path, drop=('fonts/f.woff2', 'fonts/f.woff'))
    rc, d, err = run(tmp_path, out)
    assert rc == 1 and d['ok'] is False, err
    assert [k for k, c in d['checks'].items() if not c['ok']] == ['references'], d['checks']
    assert 'fonts/f.woff2' in d['checks']['references']['detail'] and 'fonts/f.woff2' in json.dumps(d['references']['missing'])
    assert 'fonts/f.woff2' in err, 'the human report names the missing file'


@pytest.mark.parametrize('gone', ['img/a.png', 'img/a@2x.png', 'img/p.webp', 'img/bg.png', 'css/app.css', 'css/base.css', 'js/app.js', 'favicon.ico', 'img/base-bg.png', 'img/sprite.svg'])
def test_red_any_referenced_file_missing_from_the_output_is_named(tmp_path, gone):
    rc, d, err = run(tmp_path, build(tmp_path, drop=(gone,)))
    assert rc == 1 and not d['checks']['references']['ok'], (gone, err)
    assert gone in json.dumps(d['references']['missing']), (gone, d['references'])


def test_red_a_font_with_other_bytes_than_the_pin_is_a_mismatch_even_though_the_file_exists(tmp_path):
    files = {**FILES, 'fonts/f.woff2': b'a different subset of the same family'}
    rc, d, err = run(tmp_path, build(tmp_path, files))
    assert rc == 1, err
    assert [k for k, c in d['checks'].items() if not c['ok']] == ['fonts-bytes'], d['checks']
    assert 'fonts/f.woff2' in d['checks']['fonts-bytes']['detail'] and d['fonts']['mismatched'], d['fonts']


def test_red_the_page_itself_missing_from_the_output(tmp_path):
    rc, d, err = run(tmp_path, build(tmp_path, drop=('index.html',)))
    assert rc == 1 and not d['checks']['page']['ok'], err


def test_red_a_symlink_that_leaves_the_output_is_not_a_deployed_file(tmp_path):
    out = build(tmp_path, drop=('img/a.png',))
    outside = tmp_path / 'elsewhere.png'
    outside.write_bytes(PNG)
    (out / 'img' / 'a.png').symlink_to(outside)
    rc, d, err = run(tmp_path, out)
    assert rc == 1 and 'img/a.png' in json.dumps(d['references']['missing']), err


def test_a_root_relative_reference_resolves_against_the_output_root_not_the_page_directory(tmp_path):
    files = {**FILES, 'lp/index.html': PAGE.replace('href="css/app.css"', 'href="/css/app.css"').replace('<script src="/js/app.js"', '<script src="/js/app.js"')}
    out = build(tmp_path, files)
    rc, d, err = run(tmp_path, out, page='lp/index.html')
    assert 'css/app.css' not in json.dumps(d['references']['missing']), d['references']
    # relative references of the nested page resolve from lp/, where there is no img/ or fonts/
    assert rc == 1 and 'lp/img/a.png' in json.dumps(d['references']['missing']), d['references']


# ================================================================ never a silent pass

def test_without_an_environment_the_font_bytes_are_unchecked_and_the_run_is_not_a_pass(tmp_path):
    out = build(tmp_path, env=False)
    rc, d, err = run(tmp_path, out, env=False)
    assert rc == 3 and d['unchecked'] == ['fonts-bytes'] and d['ok'] is False, err
    assert '確かめていない' in err or '未確認' in err


def test_an_unreadable_environment_or_a_missing_output_is_an_input_error_exit_2(tmp_path):
    out = build(tmp_path)
    (tmp_path / 'env.json').write_text('{not json', encoding='utf-8')
    assert run(tmp_path, out)[0] == 2
    assert run(tmp_path, tmp_path / 'no-such-dir')[0] == 2


def test_remote_font_pins_of_the_environment_are_pinned_bytes_too(tmp_path):
    other = b'cdn font bytes (invented)'
    files = {**FILES, 'fonts/f.woff2': other, 'fonts/f.woff': other}
    out = build(tmp_path, files, env=env_json(fonts=((FONT_SHA, 'fonts/f.woff2'),), remote={'https://fonts.example/f.woff2': hashlib.sha256(other).hexdigest()}))
    rc, d, err = run(tmp_path, out)
    assert rc == 0, err


# ================================================================ the receipt binds the ledger (browser)

def test_a_red_deploy_layout_receipt_turns_the_ledger_red_and_blocks_judging(pw_dir, work, tmp_path):
    html = page_html()
    rec = receipts(tmp_path / 'r.json', {'deploy-layout': 1}, page_sha=hashlib.sha256(html.encode('utf-8')).hexdigest())
    rc, d, out = run_check(pw_dir, work, html, extra=('--receipts', rec))
    assert rc == 1 and d['machine_gate']['failed'] == ['deploy-layout'] and d['judging'] == 'blocked', out


def test_a_green_deploy_layout_receipt_passes_and_no_receipt_does_not_require_one(pw_dir, work, tmp_path):
    html = page_html()
    rec = receipts(tmp_path / 'r.json', {'deploy-layout': 0}, page_sha=hashlib.sha256(html.encode('utf-8')).hexdigest())
    rc, d, out = run_check(pw_dir, work, html, extra=('--receipts', rec))
    assert rc == 0 and d['machine_gate']['passed'] == ['deploy-layout'], out
    rc, d, out = run_check(pw_dir, work, html)
    assert rc == 0 and 'deploy-layout' not in json.dumps(d['machine_gate']), out
