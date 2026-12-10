"""A page in a build folder is measured without a server: the measurement serves the folder on a synthetic origin.

A `file://` page cannot pass the fixed environment: fonts are matched by origin + URL path, so a page that self-hosts its
fonts (the build-folder rule) always failed `font-fallback`, and a local server is forbidden at the judging step. With
`--folder <dir> <page>` the measurement answers every request to the synthetic origin from that folder (no listening
socket) and accepts a font file only when its SHA-256 is one the fixed environment pins, whatever its URL.

Both directions are shown: the pinned file goes green, a different file (also under the pinned URL) goes red.
"""
import hashlib
import json
import os
import shlex
import subprocess
import sys
from pathlib import Path

import pytest

from test_core import SKILL, project, check, write  # noqa: F401
import layer_paths as lp
from test_fixed_render import NODE, pin

MODULE = SKILL / 'scripts/folder_origin.mjs'
MEASURE = SKILL.parent / 'own-web-build/scripts/measure_render.mjs'
RECORD = SKILL.parent / 'own-deliverable-route/scripts/required_runs.mjs'
OUTLINE_CHECK_DOC = SKILL.parent / 'own-deliverable-route/references/outline-check.md'
BROWSER = pytest.mark.skipif(os.environ.get('DESIGN_BROWSER_TEST') != '1', reason='explicit real browser run required')


def js(expr):
    code = 'import * as F from ' + json.dumps(MODULE.as_uri()) + '; const out = await (' + expr + '); console.log(JSON.stringify(out ?? null));'
    run = subprocess.run([NODE, '--input-type=module', '-e', code], capture_output=True, text=True)
    assert run.returncode == 0, run.stderr
    return json.loads(run.stdout)


# ---------------------------------------------------------------- the folder as an origin (no browser)

@pytest.fixture
def folder(tmp_path):
    root = tmp_path / 'build'
    (root / 'assets/fonts').mkdir(parents=True)
    (root / 'index.html').write_text('<p>x</p>')
    (root / 'assets/fonts/site.woff2').write_bytes(b'font-bytes')
    (tmp_path / 'secret.txt').write_text('outside')
    return root


def served(root, pathname):
    got = js('F.folderFile(' + json.dumps(str(root)) + ',' + json.dumps(pathname) + ')')
    return None if got is None else Path(got).relative_to(Path(root).resolve()).as_posix()


def test_the_folder_serves_its_files_and_the_root_is_the_index(folder):
    assert served(folder, '/index.html') == 'index.html'
    assert served(folder, '/') == 'index.html'
    assert served(folder, '/assets/fonts/site.woff2') == 'assets/fonts/site.woff2'


@pytest.mark.parametrize('pathname', ['/../secret.txt', '/%2e%2e/secret.txt', '/assets/../../secret.txt', '/missing.css', '/assets', '/assets/%00x'])
def test_the_folder_never_serves_outside_itself_or_what_is_not_a_file(folder, pathname):
    assert served(folder, pathname) is None


def test_a_symlink_that_leaves_the_folder_is_not_served(folder, tmp_path):
    (folder / 'leak.txt').symlink_to(tmp_path / 'secret.txt')
    assert served(folder, '/leak.txt') is None


def test_a_font_counts_as_pinned_by_its_bytes_not_by_its_name(folder):
    pinned = hashlib.sha256(b'font-bytes').hexdigest()
    env = {'fonts': [{'url_path': '/fixture.woff2', 'sha256': pinned}], 'remote': None}
    other = {'fonts': [{'url_path': '/fixture.woff2', 'sha256': hashlib.sha256(b'another').hexdigest()}], 'remote': None}
    remote = {'fonts': [], 'remote': {'files': {'https://cdn.example/a.woff2': pinned}}}
    bytes_expr = 'Buffer.from("font-bytes")'
    assert js('F.pinnedDigest(' + json.dumps(env) + ',' + bytes_expr + ')') == pinned
    assert js('F.pinnedDigest(' + json.dumps(other) + ',' + bytes_expr + ')') is None
    assert js('F.pinnedDigest(' + json.dumps(remote) + ',' + bytes_expr + ')') == pinned   # a self-hosted copy of a pinned CDN file
    assert js('F.pinnedDigest(' + json.dumps(env) + ',Buffer.from("font-bytes!"))') is None


# ---------------------------------------------------------------- real browser

@pytest.fixture
def site(project, tmp_path):
    """A repository whose design pins one font, and a build folder that is not the repository."""
    root, _ = project
    env = dict(os.environ)
    if env.get('DESIGN_TEST_NODE_MODULES'):
        env['NODE_PATH'] = env['DESIGN_TEST_NODE_MODULES']
    config = pin(root, env)
    config['viewports'] = [{'width': 375, 'height': 812}, {'width': 1280, 'height': 900}]
    config['schemes'] = ['dark', 'light']
    write(lp.path(root, 'render_environment'), config)
    tokens = {'color': {'$type': 'color'}, 'font': {'$type': 'fontFamily', '$value': ['Inter', 'sans-serif'],
              '$extensions': {'org.own.design': {'origin': 'proposal'}}},
              'radius': {'$type': 'dimension', '$value': {'value': 0, 'unit': 'px'}, '$extensions': {'org.own.design': {'origin': 'proposal'}}}}
    for name, components, alpha in [('primary', [0, 0, 0], 1), ('white', [1, 1, 1], 1), ('clear', [0, 0, 0], 0)]:
        tokens['color'][name] = {'$value': {'colorSpace': 'srgb', 'components': components,
                                 'hex': '#ffffff' if name == 'white' else '#000000', 'alpha': alpha},
                                 '$extensions': {'org.own.design': {'origin': 'proposal'}}}
    write(lp.path(root, 'design_dir', 'tokens', 'brand.tokens.json'), tokens)
    assert check(project)['exit_code'] != 2
    pinned = lp.path(root, 'assets', 'fixture.woff2').read_bytes()
    build = tmp_path / 'build'
    (build / 'assets/fonts').mkdir(parents=True)
    page = ('<!doctype html><html lang="en"><head><title>Fixture</title><style>'
            '@font-face{font-family:Inter;src:url(assets/fonts/site.woff2)}'
            'body{font:16px/1.5 Inter,sans-serif;background:white;color:black}'
            '*{border-color:black;outline-color:black;text-decoration-color:black;border-radius:0}'
            '</style></head><body><main><h1>Fixture</h1><p>Stable text.</p></main></body></html>')
    (build / 'index.html').write_text(page)
    (build / 'assets/fonts/site.woff2').write_bytes(pinned)

    def measure(*extra, page_arg='index.html', environment=True, profile='lp', viewports='375,1280', schemes='dark,light'):
        output = root / 'folder-test.json'
        output.unlink(missing_ok=True)
        argv = [NODE, str(MEASURE), page_arg, '--manifest', str(lp.path(root, 'resolved', 'web.json')), '--profile', profile,
                '--viewports', viewports, '--schemes', schemes, '--json', str(output)]
        if environment:
            argv += ['--environment', str(lp.path(root, 'render_environment'))]
        run = subprocess.run([*argv, *extra], cwd=root, env=env, capture_output=True, text=True)
        return run, json.loads(output.read_text()) if output.exists() else None
    return measure, build, pinned, root, env


def font_failure(data):
    return next((f for f in data['failures'] if f['id'] == 'font-fallback'), None)


@BROWSER
def test_a_page_that_self_hosts_the_pinned_font_goes_green_from_the_folder(site):
    measure, build, pinned, *_ = site
    run, data = measure('--folder', str(build))
    assert run.returncode == 0, run.stdout + run.stderr
    evidence = data['runs'][0]['render_evidence']
    assert evidence['font_glyphs'] > 0 and evidence['fallbacks'] == [] and evidence['rejected_font_requests'] == 0
    assert evidence['font_sources'] == [{'family': os.environ.get('DESIGN_TEST_FONT_FAMILY', 'Inter'), 'sha256s': [hashlib.sha256(pinned).hexdigest()]}]
    assert data['environment']['repeat_equal'] is True


@BROWSER
def test_the_flags_may_name_the_environments_set_in_another_order_and_the_run_follows_the_environment(site):
    measure, build, *_ = site                              # the environment pins 375,1280 and dark,light
    run, data = measure('--folder', str(build), viewports='1280,375', schemes='light,dark')
    assert run.returncode == 0, run.stdout + run.stderr
    assert [(r['repeat'], r['scheme'], r['width']) for r in data['runs']] == [(rep, s, w) for rep in (0, 1) for s in ('dark', 'light') for w in (375, 1280)]
    assert data['environment']['repeat_equal'] is True


@BROWSER
def test_a_different_set_stops_with_the_cause_and_writes_no_report(site):
    measure, build, *_ = site
    run, data = measure('--folder', str(build), viewports='375,768', schemes='light,dark')
    assert run.returncode == 2 and data is None, run.stdout + run.stderr
    last = [line for line in run.stderr.splitlines() if line.strip()][-1]
    assert 'viewports-mismatch' in last and '375,1280' in last and '375,768' in last, run.stderr


@BROWSER
def test_a_self_hosted_font_that_is_not_the_pinned_file_goes_red(site):
    measure, build, pinned, *_ = site
    (build / 'assets/fonts/site.woff2').write_bytes(pinned + b'\0')
    run, data = measure('--folder', str(build))
    assert run.returncode == 1 and font_failure(data), run.stdout + run.stderr
    assert data['runs'][0]['render_evidence']['rejected_fonts'] == [{'reason': 'self-hosted font is not a pinned file'}]


@BROWSER
def test_a_different_font_under_the_pinned_url_is_not_trusted_by_its_url(site):
    measure, build, pinned, root, _ = site
    # The environment names /fixture.woff2: the folder's file at that URL is judged by its bytes like any other.
    (build / 'fixture.woff2').write_bytes(pinned + b'\0')
    page = (build / 'index.html').read_text().replace('assets/fonts/site.woff2', '/fixture.woff2')
    (build / 'index.html').write_text(page)
    run, data = measure('--folder', str(build))
    assert run.returncode == 1 and font_failure(data), run.stdout + run.stderr


@BROWSER
def test_a_page_without_the_font_in_its_folder_goes_red(site):
    measure, build, *_ = site
    (build / 'assets/fonts/site.woff2').unlink()
    run, data = measure('--folder', str(build))
    assert run.returncode == 1 and (font_failure(data) or any(f['id'] == 'console-error' for f in data['failures'])), run.stdout + run.stderr


@BROWSER
def test_a_file_url_is_still_red_with_a_pointer_to_the_folder_option(site):
    measure, build, *_ = site
    run, data = measure(page_arg=(build / 'index.html').as_uri())
    assert run.returncode == 1 and font_failure(data), run.stdout + run.stderr
    assert '--folder' in run.stdout + run.stderr


@BROWSER
@pytest.mark.parametrize('case', ['no-environment', 'outside-page', 'missing-page', 'a-url'])
def test_the_folder_option_refuses_what_it_cannot_serve_safely(site, case):
    measure, build, pinned, root, _ = site
    if case == 'no-environment':
        run, data = measure('--folder', str(build), environment=False)
    elif case == 'outside-page':
        (build.parent / 'outside.html').write_text('<p>x</p>')
        run, data = measure('--folder', str(build), page_arg='../outside.html')
    elif case == 'missing-page':
        run, data = measure('--folder', str(build), page_arg='nope.html')
    else:
        run, data = measure('--folder', str(build), page_arg='https://example.org/index.html')
    assert run.returncode == 2 and data is None, run.stdout + run.stderr


@BROWSER
def test_the_documented_render_measure_line_runs_as_written(site):
    """The command line in outline-check.md, with only its placeholders filled in, runs and records a green receipt."""
    _, build, _, root, env = site
    text = OUTLINE_CHECK_DOC.read_text(encoding='utf-8')
    line = next(l for l in text.splitlines() if 'required_runs.mjs record receipts.json render-measure' in l)
    # a line may continue on the next ones with a trailing backslash
    lines = text.splitlines()
    at = lines.index(line)
    command = line
    while command.rstrip().endswith('\\'):
        at += 1
        command = command.rstrip()[:-1] + ' ' + lines[at].strip()
    subs = {'<own-web-build>': str(MEASURE.parent.parent), '<repo>': str(root), '<build folder>': str(build),
            'scripts/required_runs.mjs': str(RECORD)}
    for key, value in subs.items():
        command = command.replace(key, value)
    assert '<' not in command, 'a placeholder is left that the test cannot fill: ' + command
    receipts = root / 'receipts.json'
    run = subprocess.run(shlex.split(command), cwd=root, env=env, capture_output=True, text=True)
    assert run.returncode == 0, run.stdout + run.stderr
    assert json.loads(receipts.read_text())['runs']['render-measure']['exit_code'] == 0
    for flag in ('--folder', '--environment', '--viewports', '--schemes', '--manifest', '--profile lp'):
        assert flag in command, flag + ' is missing from the documented line'
