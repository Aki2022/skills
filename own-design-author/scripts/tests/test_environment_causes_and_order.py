"""The fixed rendering environment: each cause of a stop has its own name, and the order of --viewports / --schemes does not matter.

Observed (a real LP run, generic description): `measure_render.mjs` exited 2 with the single line "fixed rendering environment unavailable
or mismatched", and the doc example (`--schemes dark,light`) did not match an environment that lists `light,dark`. One message covered a
wrong location, an unreadable file, a malformed file, a viewports mismatch, a schemes mismatch and a font hash mismatch.

Decision: the order does not change any result. Each (scheme, viewport) pair is rendered in its own fresh context, twice, and the two
renders of one pair are compared; the evidence is judged per pair. So the same set is accepted in any order and the run follows the
environment's own order (the order the ship contract expects its runs in). A different set is a mismatch, and the message prints the
environment's values and the given ones. The message is one line: the launcher shows only the last stderr line of a stopped measurement.
"""
import json
import os
import subprocess
from pathlib import Path

import pytest

from test_core import SKILL, project, check, write  # noqa: F401
import layer_paths as lp
from test_fixed_render import NODE, HELPER
from test_remote_fonts import BASE, REMOTE

MEASURE = SKILL.parent / 'own-web-build/scripts/measure_render.mjs'
SHIP = SKILL / 'scripts/ship_contract.py'
VIEWPORTS = [{'width': 375, 'height': 812}, {'width': 1280, 'height': 900}]


def env_config(viewports=VIEWPORTS, schemes=('light', 'dark'), **extra):
    return {**BASE, 'viewports': list(viewports), 'schemes': list(schemes), 'remote_fonts': REMOTE, **extra}


def load(root, widths, schemes, config=None, raw=None, path=None):
    """loadEnvironment on a config written to the repository's environment path. Returns the decoded outcome."""
    target = lp.path(root, 'render_environment')
    if raw is not None:
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(raw)
    elif config is not None:
        write(target, config)
    js = ('import {loadEnvironment} from ' + json.dumps(HELPER.as_uri()) + ';'
          'try {const e=loadEnvironment(process.argv[1],process.argv[2],JSON.parse(process.argv[3]),JSON.parse(process.argv[4]));'
          'console.log(JSON.stringify({ok:true,viewports:e.config.viewports.map(v=>v.width),schemes:e.config.schemes}))}'
          'catch(e){console.log(JSON.stringify({ok:false,code:e.code||null,message:e.message}))}')
    run = subprocess.run([NODE, '--input-type=module', '-e', js, str(path or target), str(root), json.dumps(widths), json.dumps(schemes)],
                         cwd=root, capture_output=True, text=True)
    assert run.returncode == 0, run.stderr
    return json.loads(run.stdout)


# ================================================================ the order does not matter

def test_the_same_widths_and_schemes_in_another_order_are_accepted_and_the_environments_order_is_kept(tmp_path):
    out = load(tmp_path, [1280, 375], ['dark', 'light'], env_config())
    assert out['ok'] is True, out
    assert out['viewports'] == [375, 1280] and out['schemes'] == ['light', 'dark'], 'the run follows the environment, not the flags'


def test_the_same_order_is_still_accepted(tmp_path):
    assert load(tmp_path, [375, 1280], ['light', 'dark'], env_config())['ok'] is True


def test_the_doc_example_order_dark_light_against_an_environment_listing_light_dark_now_runs(tmp_path):
    assert load(tmp_path, [375, 1280], ['dark', 'light'], env_config(schemes=('light', 'dark')))['ok'] is True


# ================================================================ a different set stops, and says what to pass

def test_a_viewports_mismatch_prints_the_environments_widths_and_the_given_widths(tmp_path):
    out = load(tmp_path, [375, 768], ['light', 'dark'], env_config())
    assert out['ok'] is False and out['code'] == 'viewports-mismatch', out
    assert '375,1280' in out['message'] and '375,768' in out['message'] and '\n' not in out['message']
    assert '--viewports' in out['message']


def test_a_schemes_mismatch_prints_the_environments_schemes_and_the_given_ones(tmp_path):
    out = load(tmp_path, [375, 1280], ['light'], env_config())
    assert out['ok'] is False and out['code'] == 'schemes-mismatch', out
    assert 'light,dark' in out['message'] and 'given light' in out['message'] and '--schemes' in out['message']


def test_a_repeated_width_is_a_mismatch_not_a_silent_dedupe(tmp_path):
    out = load(tmp_path, [375, 375, 1280], ['light', 'dark'], env_config())
    assert out['ok'] is False and out['code'] == 'viewports-mismatch', out


def test_a_scheme_other_than_light_or_dark_is_named(tmp_path):
    out = load(tmp_path, [375, 1280], ['sepia', 'dark'], env_config())
    assert out['ok'] is False and out['code'] == 'schemes-mismatch' and 'sepia' in out['message'], out


# ================================================================ the other causes each have a name of their own

def test_every_cause_has_its_own_code_and_a_one_line_message(tmp_path):
    for sub in 'abcdef':
        (tmp_path / sub).mkdir()
    one = dict(viewports=VIEWPORTS[:1], schemes=('light',))
    font = lp.path(tmp_path / 'd', 'assets', 'f.woff2')
    font.parent.mkdir(parents=True, exist_ok=True)
    font.write_bytes(b'not the pinned bytes')
    cases = {}
    cases['environment-unreadable'] = load(tmp_path / 'a', [375], ['light'], raw='{not json')
    cases['environment-schema'] = load(tmp_path / 'b', [375], ['light'], {'schema_version': 1})
    cases['fonts-missing'] = load(tmp_path / 'c', [375], ['light'], {**BASE, 'viewports': VIEWPORTS[:1], 'schemes': ['light']})
    cases['fonts-mismatch'] = load(tmp_path / 'd', [375], ['light'], {**BASE, 'viewports': VIEWPORTS[:1], 'schemes': ['light'],
                                                                    'fonts': [{'path': lp.rel('assets', 'f.woff2'), 'url_path': '/f.woff2', 'family': 'F', 'sha256': 'c' * 64}]})
    cases['environment-location'] = load(tmp_path / 'e', [375], ['light'], env_config(**one), path=tmp_path / 'e' / 'elsewhere.json')
    cases['viewports-mismatch'] = load(tmp_path / 'f', [768], ['light'], env_config(**one))
    for want, out in cases.items():
        assert out['ok'] is False and out['code'] == want, (want, out)
        assert '\n' not in out['message'] and len(out['message']) < 240, (want, out)
    assert len({o['message'] for o in cases.values()}) == len(cases), 'each cause reads differently'


def test_an_environment_file_that_is_absent_is_unreadable_not_a_mismatch(tmp_path):
    (tmp_path / 'g').mkdir()
    out = load(tmp_path / 'g', [375], ['light'])
    assert out['ok'] is False and out['code'] == 'environment-unreadable', out


# ================================================================ the command line

def runtime_version():
    home = Path(os.environ.get('OWN_PLAYWRIGHT_HOME') or Path.home() / '.cache' / 'own-playwright')
    versions = sorted(p.name for p in home.iterdir() if (p / 'node_modules/playwright').is_dir()) if home.is_dir() else []
    if not versions:
        pytest.skip('no Playwright runtime is installed for the command-line check')
    return versions[-1]


def test_measure_render_stops_before_any_browser_and_prints_the_viewports_cause_on_its_last_line(project, tmp_path):
    root, _ = project
    version = runtime_version()
    config = env_config()
    config['runtime'] = {**config['runtime'], 'playwright_version': version}
    write(lp.path(root, 'render_environment'), config)             # the manifest hashes the environment: write it before L0
    assert check(project)['exit_code'] != 2
    env = dict(os.environ)
    run = subprocess.run([NODE, str(MEASURE), 'http://127.0.0.1:9', '--manifest', str(lp.path(root, 'resolved', 'web.json')),
                          '--environment', str(lp.path(root, 'render_environment')), '--profile', 'lp',
                          '--viewports', '375,768', '--schemes', 'dark,light', '--json', str(root / 'out.json')],
                         cwd=root, env=env, capture_output=True, text=True)
    assert run.returncode == 2, run.stderr
    last = [line for line in run.stderr.splitlines() if line.strip()][-1]
    assert 'viewports-mismatch' in last and '375,1280' in last and '375,768' in last, run.stderr
    assert 'unavailable or mismatched' not in run.stderr


def test_the_run_order_the_ship_contract_expects_follows_the_environment_not_the_validation_list():
    text = SHIP.read_text()
    assert "for scheme in fixed['schemes'] for width in env_widths" in text
    assert "for scheme in config['schemes'] for width in config['viewports']" not in text


def test_the_measure_script_runs_in_the_environments_order_and_prints_the_cause():
    text = MEASURE.read_text()
    assert 'fixed rendering environment unavailable or mismatched' not in text
    assert 'fixed.config.viewports.map' in text and 'fixed.config.schemes' in text
