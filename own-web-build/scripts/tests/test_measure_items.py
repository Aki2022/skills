"""The build-time render gate judges the item checks the way the pre-push ITEMS stage does.

measure_render.mjs collects every item check (dom:*, axe:*, palette:*, rules) into its report but does not fail on
them: at push time web_check.py judges them (ITEMS, with the thin-layer floor). Before 2026-12-08 the build-time
gate ran measure_render.mjs alone, so a real LP passed every build-time check and then failed at pre-push on
dom:h1-title, dom:ol and dom:table-align. measure_items.py runs the same measurement and the same judgment
(web_check.page_of / judge_items), so a page that fails ITEMS at push fails here too, and one that passes there
passes here. The browser case needs DESIGN_BROWSER_TEST=1."""
import json
import os
from pathlib import Path
import stat
import subprocess
import sys

import pytest

ROOT = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(ROOT / 'own-design-author/scripts'))
sys.path.insert(0, str(ROOT / 'own-design-author/scripts/tests'))
from test_core import project, write  # noqa: E402,F401
from test_thin_layer import thin, web, write_l2  # noqa: E402
from test_measurement_profiles import prepare, NORMAL, browser  # noqa: E402
import layer_paths as lp  # noqa: E402

ENTRY = ROOT / 'own-web-build/scripts/measure_items.py'
NODE = os.environ.get('DESIGN_TEST_NODE', 'node')
LABEL = 'DESIGN_WEB_URL'
THREE = {'dom:h1-title': 1, 'dom:ol': 1, 'dom:table-align': 36}  # what the real LP had at push time


def prepush(root, manifest, counts):
    """The pre-push judgment itself: web_check.verify_items on an l2-0.json, as design-check runs it."""
    import web_check
    from reporting import empty_report
    write_l2(root, manifest, counts=counts)
    report = {'exit_code': 2, 'stages': [], 'errors': [], 'report': empty_report()}
    web_check.verify_items(root, {'manifest': {'web': manifest}}, [{'label': LABEL}], report)
    return json.loads(lp.path(root, 'resolved', 'items.json').read_text())['failures']


def fake_node(tmp_path, measured, code=0):
    """A stand-in for node that writes the given measurement report to --json and exits with `code`."""
    report = tmp_path / 'measured.json'
    report.write_text(json.dumps(measured))
    script = tmp_path / 'fake-node'
    script.write_text('#!/bin/sh\nwhile [ "$#" -gt 0 ]; do if [ "$1" = --json ]; then cp "' + str(report)
                      + '" "$2"; fi; shift; done\nexit ' + str(code) + '\n')
    script.chmod(script.stat().st_mode | stat.S_IEXEC)
    return script


def build_gate(root, node=None, extra=()):
    env = dict(os.environ, **({'DESIGN_AUDIT_NODE': str(node)} if node else {}))
    argv = [sys.executable, str(ENTRY), 'index.html', '--manifest', str(lp.path(root, 'resolved', 'web.json')),
            '--profile', 'lp', '--target-label', LABEL, *extra]
    return subprocess.run(argv, cwd=root, env=env, capture_output=True, text=True)


def item_failures(run):
    """The item failures the build gate printed: one line each, after its ITEMS heading."""
    lines = run.stdout.splitlines()
    heads = [i for i, line in enumerate(lines) if line.startswith('■ ITEMS')]
    assert heads, run.stdout + run.stderr
    return [line[4:] for line in lines[heads[-1] + 1:] if line.startswith('  ✗ ')]


def measured_like_l2(root):
    return json.loads(lp.path(root, 'resolved', 'l2-0.json').read_text())


@pytest.mark.parametrize('mode', ['thin', 'items'])
def test_a_page_that_fails_items_at_push_fails_the_build_gate_with_the_same_failures(project, tmp_path, mode):
    root = thin(project) if mode == 'thin' else project[0]
    manifest = web(project)
    at_push = prepush(root, manifest, THREE)
    run = build_gate(root, fake_node(tmp_path, measured_like_l2(root)))
    if mode == 'thin':
        assert {f.split(': ')[1].split(' ')[0] for f in at_push} == set(THREE), at_push
    assert item_failures(run) == at_push, run.stdout + run.stderr
    assert run.returncode == (1 if at_push else 0), run.stdout + run.stderr


@pytest.mark.parametrize('mode', ['thin', 'items'])
def test_a_page_that_passes_items_at_push_passes_the_build_gate(project, tmp_path, mode):
    root = thin(project) if mode == 'thin' else project[0]
    manifest = web(project)
    assert prepush(root, manifest, {}) == []
    run = build_gate(root, fake_node(tmp_path, measured_like_l2(root)))
    assert run.returncode == 0 and item_failures(run) == [], run.stdout + run.stderr


def test_an_unmeasured_floor_check_fails_the_build_gate_as_it_fails_at_push(project, tmp_path):
    root = thin(project)
    manifest = web(project)
    write_l2(root, manifest, drop=['dom:ol'])
    run = build_gate(root, fake_node(tmp_path, measured_like_l2(root)))
    assert run.returncode == 1 and any('dom:ol was not measured' in f for f in item_failures(run)), run.stdout


def test_an_l2_failure_still_fails_when_the_items_are_clean(project, tmp_path):
    root = thin(project)
    write_l2(root, web(project))
    run = build_gate(root, fake_node(tmp_path, measured_like_l2(root), code=1))
    assert run.returncode == 1 and item_failures(run) == [], run.stdout


def test_a_measurement_that_could_not_run_is_not_judged_and_exits_2(project, tmp_path):
    root = thin(project)
    write_l2(root, web(project))
    run = build_gate(root, fake_node(tmp_path, measured_like_l2(root), code=2))
    assert run.returncode == 2 and '■ ITEMS' not in run.stdout


def test_a_report_without_item_evidence_is_not_a_pass(project, tmp_path):
    root = thin(project)
    web(project)
    run = build_gate(root, fake_node(tmp_path, {'runs': [{'repeat': 0, 'scheme': 'light', 'width': 375}]}))
    assert run.returncode == 2, run.stdout + run.stderr


# ---- the real path: a rendered page, the real measure_render.mjs, and the pre-push judgment on the same report ----

BAD = NORMAL.replace('<title>Fixture</title>', '<title>Other</title>').replace(
    'CONTENT', '<ol><li>One step</li><li>Two steps</li></ol>'
               '<table><tr><th>Name</th></tr><tr><td style="vertical-align:middle">Readable fixture cell</td></tr></table>')
GOOD = NORMAL.replace('CONTENT', '<ul><li>One step</li><li>Two steps</li></ul>'
                                 '<table><tr><th>Name</th></tr><tr><td style="vertical-align:top">Readable fixture cell</td></tr></table>')


@browser
def test_a_rendered_page_fails_the_build_gate_exactly_where_pre_push_fails_it(project):
    prepare(project)
    root = thin(project)
    manifest = web(project)
    for html, expect_three in ((BAD, True), (GOOD, False)):
        (root / 'index.html').write_text(html)
        out = root / 'measure.json'
        run = subprocess.run([sys.executable, str(ENTRY), (root / 'index.html').as_uri(), '--manifest',
                              str(lp.path(root, 'resolved', 'web.json')), '--profile', 'lp', '--viewports', '375',
                              '--schemes', 'light', '--target-label', LABEL, '--json', str(out)],
                             cwd=root, env=dict(os.environ, DESIGN_AUDIT_NODE=NODE), capture_output=True, text=True)
        built = item_failures(run)
        # The same report, judged by pre-push's own function.
        lp.path(root, 'resolved', 'l2-0.json').write_text(out.read_text())
        import web_check
        from reporting import empty_report
        report = {'exit_code': 2, 'stages': [], 'errors': [], 'report': empty_report()}
        web_check.verify_items(root, {'manifest': {'web': manifest}}, [{'label': LABEL}], report)
        at_push = json.loads(lp.path(root, 'resolved', 'items.json').read_text())['failures']
        assert built == at_push, (built, at_push)
        named = {c for c in THREE if any(f': {c} ' in f for f in built)}
        assert named == (set(THREE) if expect_three else set()), built
        if expect_three:assert run.returncode == 1, run.stdout + run.stderr
