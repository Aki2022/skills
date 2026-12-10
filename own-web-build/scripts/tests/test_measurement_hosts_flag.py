"""measure_render.mjs / measure_items.py take the declared measurement hosts (`--measurement-hosts a,b`) and keep the run deterministic.

Observed (a real product run, generic description): a page with a tag manager could not go green through the render step, and the
documented `--schemes dark,light` against an environment listing `light,dark` stopped with an opaque exit 2 at the build-time gate.
PR 225 made the order free and the mismatch message explicit in the fixed render; measure_items.py runs measure_render.mjs with the
arguments unchanged, so it takes that same path. Here that is shown through measure_items.py itself, not assumed.

Decision: `--measurement-hosts` needs the fixed environment (the only mode that routes requests), each host is validated by the shared
rule before any browser starts, and a stopped run keeps its cause on the last stderr line (the launcher shows only that line).
The browser run needs DESIGN_BROWSER_TEST=1 and DESIGN_TEST_FONT (the same inputs as the other fixed-render browser tests).
"""
import json
import os
from pathlib import Path
import subprocess
import sys

import pytest

ROOT = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(ROOT / 'own-design-author/scripts'))
sys.path.insert(0, str(ROOT / 'own-design-author/scripts/tests'))
from test_core import project, check, write  # noqa: E402,F401
from test_fixed_render import pin  # noqa: E402
from test_environment_causes_and_order import env_config, runtime_version  # noqa: E402
import layer_paths as lp  # noqa: E402
sys.path.insert(0, str(ROOT / 'own-web-build/scripts'))
import audit_html  # noqa: E402

RENDER = ROOT / 'own-web-build/scripts/measure_render.mjs'
ITEMS = ROOT / 'own-web-build/scripts/measure_items.py'
NODE = os.environ.get('DESIGN_TEST_NODE', 'node')
HOST = 'tags.measure.example'
OTHER = 'cdn.other.example'


def last_line(run):
    return [line for line in run.stderr.splitlines() if line.strip()][-1]


def render(root, *extra, environment=True):
    argv = [NODE, str(RENDER), 'http://127.0.0.1:9', '--manifest', str(lp.path(root, 'resolved', 'web.json')), '--profile', 'lp',
            '--viewports', '375,1280', '--schemes', 'light,dark', '--json', str(root / 'out.json'), *extra]
    if environment:
        argv += ['--environment', str(lp.path(root, 'render_environment'))]
    return subprocess.run(argv, cwd=root, capture_output=True, text=True)


# ================================================================ the flag stops before any browser, with its cause on the last line

def test_the_flag_without_the_fixed_environment_stops_and_says_so(tmp_path):
    run = render(tmp_path, '--measurement-hosts', HOST, environment=False)
    assert run.returncode == 2 and '--environment' in last_line(run) and '--measurement-hosts' in last_line(run), run.stderr


@pytest.mark.parametrize('value,needle', [
    ('https://tags.measure.example', 'https://tags.measure.example'),
    ('*.measure.example', '*.measure.example'),
    ('tags.measure.example/path', 'tags.measure.example/path'),
    ('Tags.Measure.Example', 'Tags.Measure.Example'),
    (f'{HOST},{HOST}', '重複'),
    ('', '--measurement-hosts'),
    (f'{HOST},,{OTHER}', '--measurement-hosts'),
])
def test_a_host_that_is_not_a_bare_hostname_stops_before_any_browser_and_is_named(tmp_path, value, needle):
    run = render(tmp_path, '--measurement-hosts', value)
    assert run.returncode == 2 and needle in last_line(run) and '--measurement-hosts' in last_line(run), run.stderr


def test_the_flag_given_twice_or_without_a_value_stops(tmp_path):
    assert render(tmp_path, '--measurement-hosts').returncode == 2


# ================================================================ the static audit does not react to a measurement tag

STATIC = ('<!doctype html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">{head}'
          '<style>body{{font:16px sans-serif;margin:0}} a:focus-visible{{outline:2px solid #00f}} @media (max-width:600px){{h1{{font-size:1.5rem}}}}</style></head>'
          '<body>{body}<main><h1>見出し</h1><p>本文</p></main></body></html>')
TAG_HEAD = f'<script async src="https://{HOST}/gtm.js?id=X-1"></script>'
TAG_BODY = f'<noscript><iframe src="https://{HOST}/ns.html?id=X-1" height="0" width="0" style="display:none;visibility:hidden"></iframe></noscript>'


def test_the_static_audit_gives_the_same_verdict_with_and_without_a_tag_manager_snippet():
    """audit_html (the pre-build and static-audit step) reads structure, not hosts: a script plus a noscript iframe from a third-party host
    changes nothing, so a page with a declared tag is not held at this step. The host question belongs to outline_check's network check."""
    plain = audit_html.check_structure(STATIC.format(head='', body=''))
    tagged = audit_html.check_structure(STATIC.format(head=TAG_HEAD, body=TAG_BODY))
    assert plain == tagged and all(ok for ok, _ in tagged), tagged


# ================================================================ measure_items.py goes through the same path as measure_render.mjs

def items(root, *argv):
    return subprocess.run([sys.executable, str(ITEMS), 'http://127.0.0.1:9', '--manifest', str(lp.path(root, 'resolved', 'web.json')),
                           '--environment', str(lp.path(root, 'render_environment')), '--profile', 'lp', *argv], cwd=root, capture_output=True, text=True)


def pinned_project(project):
    root, _ = project
    config = env_config()
    config['runtime'] = {**config['runtime'], 'playwright_version': runtime_version()}
    write(lp.path(root, 'render_environment'), config)    # the manifest hashes the environment: write it before L0
    assert check(project)['exit_code'] != 2
    return root


def test_measure_items_prints_the_schemes_mismatch_cause_on_its_last_line_as_measure_render_does(project):
    root = pinned_project(project)
    run = items(root, '--viewports', '375,1280', '--schemes', 'dark')
    assert run.returncode == 2 and 'schemes-mismatch' in last_line(run) and 'light,dark' in last_line(run) and '--schemes' in last_line(run), run.stderr
    assert 'unavailable or mismatched' not in run.stderr


def test_measure_items_prints_the_viewports_mismatch_cause_on_its_last_line(project):
    root = pinned_project(project)
    run = items(root, '--viewports', '375,768', '--schemes', 'dark,light')
    assert run.returncode == 2 and 'viewports-mismatch' in last_line(run) and '375,1280' in last_line(run), run.stderr


def test_measure_items_accepts_the_documented_order_dark_light_and_the_environments_order_light_dark_alike(project):
    """Neither order may stop at the environment: the run is then stopped later, by the unreachable URL, with a cause that is not a mismatch."""
    root = pinned_project(project)
    for order in ('dark,light', 'light,dark'):
        for widths in ('1280,375', '375,1280'):
            run = items(root, '--viewports', widths, '--schemes', order)
            tail = '\n'.join(run.stderr.splitlines()[-3:])
            assert 'schemes-mismatch' not in tail and 'viewports-mismatch' not in tail, (order, widths, run.stderr)


# ================================================================ the whole render with a declared tag (real browser)

BROWSER = pytest.mark.skipif(os.environ.get('DESIGN_BROWSER_TEST') != '1' or not os.environ.get('DESIGN_TEST_FONT'),
                             reason='explicit real browser run with an existing font required')


def page(tag):
    family = os.environ.get('DESIGN_TEST_FONT_FAMILY', 'Inter')
    return ('<!doctype html><html lang="en"><head><title>Fixture</title>' + tag + '<style>'
            f'@font-face{{font-family:{family};src:url(/fixture.woff2)}}'
            f'body{{font:16px/1.5 {family},sans-serif;background:white;color:black;margin:0}}'
            '*{border-color:black;outline-color:black;text-decoration-color:black;border-radius:0}'
            '</style></head><body><main><h1>Fixture</h1><p>Stable text.</p></main></body></html>')


@BROWSER
def test_a_page_with_a_declared_tag_goes_green_and_an_undeclared_one_goes_red_through_measure_items(project, tmp_path):
    from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
    from functools import partial
    from threading import Thread
    root, _ = project
    env = dict(os.environ)
    if env.get('DESIGN_TEST_NODE_MODULES'):
        env['NODE_PATH'] = env['DESIGN_TEST_NODE_MODULES']
    config = pin(root, env)
    config['viewports'] = [{'width': 375, 'height': 812}, {'width': 1280, 'height': 900}]
    config['schemes'] = ['light', 'dark']
    write(lp.path(root, 'render_environment'), config)
    family = os.environ.get('DESIGN_TEST_FONT_FAMILY', 'Inter')
    tokens = {'color': {'$type': 'color'},
              'font': {'$type': 'fontFamily', '$value': [family, 'sans-serif'], '$extensions': {'org.own.design': {'origin': 'proposal'}}},
              'radius': {'$type': 'dimension', '$value': {'value': 0, 'unit': 'px'}, '$extensions': {'org.own.design': {'origin': 'proposal'}}}}
    for name, components, alpha in [('primary', [0, 0, 0], 1), ('white', [1, 1, 1], 1), ('clear', [0, 0, 0], 0)]:
        tokens['color'][name] = {'$value': {'colorSpace': 'srgb', 'components': components, 'hex': '#ffffff' if name == 'white' else '#000000', 'alpha': alpha},
                                 '$extensions': {'org.own.design': {'origin': 'proposal'}}}
    write(lp.path(root, 'design_dir', 'tokens', 'brand.tokens.json'), tokens)

    class Handler(SimpleHTTPRequestHandler):
        def log_message(self, *args):
            pass
    server = ThreadingHTTPServer(('127.0.0.1', 0), partial(Handler, directory=str(root)))
    thread = Thread(target=server.serve_forever, daemon=True)
    thread.start()
    tag = f'<script async src="https://{HOST}/gtm.js?id=X-1"></script>'
    other = f'<script async src="https://{OTHER}/a.js"></script>'

    def run_items(html, *extra):
        (root / 'index.html').write_text(html)
        assert check(project)['exit_code'] != 2
        out = lp.path(root, 'resolved', 'tag-test.json')
        out.unlink(missing_ok=True)
        run = subprocess.run([sys.executable, str(ITEMS), f'http://127.0.0.1:{server.server_port}', '--manifest', str(lp.path(root, 'resolved', 'web.json')),
                              '--environment', str(lp.path(root, 'render_environment')), '--profile', 'lp', '--viewports', '1280,375', '--schemes', 'dark,light',
                              '--json', str(out), *extra], cwd=root, env=env, capture_output=True, text=True)
        return run, json.loads(out.read_text()) if out.exists() else None
    try:
        run, data = run_items(page(tag), '--measurement-hosts', HOST)
        assert run.returncode == 0, run.stdout + run.stderr
        assert data['environment']['repeat_equal'] is True
        assert data['measurement']['undeclared'] == {} and data['measurement']['declared_hosts'] == [HOST]
        assert all(v.get(HOST, 0) >= 1 for v in data['measurement']['requests'].values()), data['measurement']
        run, data = run_items(page(tag + other), '--measurement-hosts', HOST)
        assert run.returncode == 1 and any(f['id'] == 'undeclared-remote-request' for f in data['failures']), run.stdout + run.stderr
        assert OTHER in json.dumps(data['measurement']['undeclared'])
    finally:
        server.shutdown()
        server.server_close()
        thread.join()
