"""A fixed runtime that does not match its pin names every differing key, and every layer carries that line.

Observed (a real repository, generic description): the pre-push design gate stopped with exit 2 and only
"no fresh fixed rendering report: fixed runtime mismatch" plus "input, runtime dependency or rendering endpoint
unavailable". The pin said one Node version; a system update had put another Node first on PATH. Nothing in the
report said which key differed, which Node was needed, or how to point the gate at it.

Decision: the fingerprint comparison stays (it is what keeps a different Node from measuring silently), and what it
prints changes. One line names every differing key with its expected and actual value; when node_version differs
the same line says which Node is needed and that DESIGN_AUDIT_NODE selects it. measure_render prints that line,
web_check keeps it as the reason (and no longer adds the generic endpoint line), ship forwards it into its errors.
The Node is still chosen by the caller (DESIGN_AUDIT_NODE, else PATH): no directory of version managers is searched.
"""
import json
import os
import stat
import subprocess
import sys
from pathlib import Path

import pytest

from test_core import SKILL, project, check, write  # noqa: F401
import layer_paths as lp
from test_fixed_render import NODE, HELPER
from test_environment_causes_and_order import env_config, MEASURE, runtime_version  # noqa: F401
from test_item_coverage import PAGE

WEB_CHECK = SKILL / 'scripts/web_check.py'
CAUSE = 'node_version expected v1.0.0 actual '


# ---------------------------------------------------------------- a hermetic Playwright: no browser, only a version and a launch

def fake_playwright(base, version='9.9.9'):
    """node_modules/playwright whose chromium launches nothing: enough for the fingerprint, never for a render."""
    package = base / 'node_modules/playwright'
    package.mkdir(parents=True)
    (package / 'package.json').write_text(json.dumps({'name': 'playwright', 'version': version, 'main': 'index.js'}))
    executable = base / 'stub-browser'
    executable.write_bytes(b'stub browser bytes')
    (package / 'index.js').write_text(
        'module.exports={chromium:{executablePath:()=>%s,launch:async()=>({version:()=>"1.0",close:async()=>{}})}};'
        % json.dumps(str(executable)))
    return base


def actual_fingerprint(playwright_dir):
    """The fingerprint this Node and the fake browser really have, taken by the module's own probe."""
    js = ('import {probe} from ' + json.dumps(HELPER.as_uri()) + ';'
          'import {createRequire} from "node:module";'
          'const require=createRequire(process.argv[1]+"/node_modules/");'
          'const p=require("playwright");'
          'console.log(JSON.stringify(await probe(p.chromium,require("playwright/package.json").version)));')
    run = subprocess.run([NODE, '--input-type=module', '-e', js, str(playwright_dir)], capture_output=True, text=True)
    assert run.returncode == 0, run.stderr
    return json.loads(run.stdout)


def verify(pinned, playwright_dir):
    """verifyRuntime against `pinned`. Returns {'ok': True} or {'ok': False, 'message': ...}."""
    js = ('import {probe,verifyRuntime} from ' + json.dumps(HELPER.as_uri()) + ';'
          'import {createRequire} from "node:module";'
          'const require=createRequire(process.argv[1]+"/node_modules/");'
          'const p=require("playwright");const v=require("playwright/package.json").version;'
          'const browser=await p.chromium.launch();'
          'try{await verifyRuntime({config:{runtime:JSON.parse(process.argv[2])},config_sha256:"x"},p.chromium,v,browser);'
          'console.log(JSON.stringify({ok:true}))}'
          'catch(e){console.log(JSON.stringify({ok:false,message:e.message,code:e.code||null}))}')
    run = subprocess.run([NODE, '--input-type=module', '-e', js, str(playwright_dir), json.dumps(pinned)],
                         capture_output=True, text=True)
    assert run.returncode == 0, run.stderr
    return json.loads(run.stdout)


@pytest.fixture
def stub(tmp_path):
    base = fake_playwright(tmp_path / 'pw')
    return base, actual_fingerprint(base)


# ================================================================ layer 0: the comparison itself (fixed_render.mjs)

def test_a_node_version_mismatch_names_the_key_both_values_and_how_to_recover(stub):
    base, actual = stub
    out = verify({**actual, 'node_version': 'v1.0.0'}, base)
    assert out['ok'] is False, out
    message = out['message']
    assert message.startswith('fixed runtime mismatch'), message
    assert CAUSE + actual['node_version'] in message, message
    assert '\n' not in message
    assert 'DESIGN_AUDIT_NODE' in message and 'Node v1.0.0' in message, 'the needed version and the variable are both named'


def test_every_differing_key_is_named_with_expected_and_actual_not_only_the_first(stub):
    base, actual = stub
    out = verify({**actual, 'node_version': 'v1.0.0', 'platform': 'plan9', 'arch': 'm68k'}, base)
    message = out['message']
    for key, expected, got in (('node_version', 'v1.0.0', actual['node_version']), ('platform', 'plan9', actual['platform']),
                               ('arch', 'm68k', actual['arch'])):
        assert f'{key} expected {expected} actual {got}' in message, (key, message)
    assert 'playwright_version' not in message, 'a key that matches is not listed'


def test_a_mismatch_in_another_key_does_not_send_the_reader_to_DESIGN_AUDIT_NODE(stub):
    base, actual = stub
    message = verify({**actual, 'platform': 'plan9'}, base)['message']
    assert f"platform expected plan9 actual {actual['platform']}" in message
    assert 'DESIGN_AUDIT_NODE' not in message and 'node_version' not in message, message


def test_a_pin_that_matches_passes(stub):
    base, actual = stub
    assert verify(actual, base) == {'ok': True}


def test_when_every_key_differs_the_line_stays_one_short_line_and_hashes_are_shortened(stub):
    base, actual = stub
    everything = {key: 'z' * 64 if key == 'browser_sha256' else 'v-' + key for key in actual}
    message = verify(everything, base)['message']
    assert all(key in message for key in actual), message
    assert '\n' not in message and len(message) < 600, len(message)
    assert 'z' * 64 not in message, 'a full 64-character hash is not printed'
    assert 'DESIGN_AUDIT_NODE' in message


def test_a_pinned_value_with_a_line_break_cannot_split_the_line(stub):
    base, actual = stub
    message = verify({**actual, 'platform': 'plan9\nsecond line\x1b[31m'}, base)['message']
    assert '\n' not in message and '\x1b' not in message, repr(message)


def test_the_failure_stage_keeps_its_fixed_text_for_a_runtime_that_changed_mid_run():
    """Reports persist only allow-listed details; the per-key line is for the launch-time stop, not for the report."""
    js = ('import {describeRenderFailure} from ' + json.dumps(HELPER.as_uri()) + ';'
          'console.log(JSON.stringify(describeRenderFailure(new Error("fixed runtime mismatch: node_version expected v1 actual v2"),"recheck")))')
    run = subprocess.run([NODE, '--input-type=module', '-e', js], capture_output=True, text=True)
    assert run.returncode == 0, run.stderr
    assert json.loads(run.stdout)['message'] == 'fixed runtime changed during measurement'


# ================================================================ layer 1: measure_render prints the line, and renders nothing

def environment(root, pinned, playwright_dir):
    config = env_config()
    config['runtime'] = pinned
    write(lp.path(root, 'render_environment'), config)           # the manifest hashes the environment: write it before L0


def measure(root, playwright_dir, extra_env=None):
    env = {k: v for k, v in os.environ.items() if k not in ('NODE_PATH', 'OWN_PLAYWRIGHT_HOME', 'INFOARCH_PLAYWRIGHT_DIR')}
    env.update(OWN_PLAYWRIGHT_DIR=str(playwright_dir), **(extra_env or {}))
    return subprocess.run([NODE, str(MEASURE), 'http://127.0.0.1:9', '--manifest', str(lp.path(root, 'resolved', 'web.json')),
                           '--environment', str(lp.path(root, 'render_environment')), '--profile', 'lp',
                           '--viewports', '375,1280', '--schemes', 'light,dark', '--json', str(root / 'out.json')],
                          cwd=root, env=env, capture_output=True, text=True)


def test_measure_render_prints_the_per_key_line_last_and_writes_no_report(project, stub):
    root, _ = project
    base, actual = stub
    environment(root, {**actual, 'node_version': 'v1.0.0'}, base)
    assert check(project)['exit_code'] != 2
    run = measure(root, base)
    assert run.returncode == 2, run.stderr
    last = [line for line in run.stderr.splitlines() if line.strip()][-1]
    assert last.startswith('fixed runtime mismatch: ') and CAUSE + actual['node_version'] in last, run.stderr
    assert 'DESIGN_AUDIT_NODE' in last
    assert not (root / 'out.json').exists(), 'nothing was rendered, so no report exists'


# ================================================================ layer 2: web_check keeps the cause and drops the generic line

def web_project(project, pinned, playwright_dir):
    root, catalogs = project
    environment(root, pinned, playwright_dir)
    write(lp.path(root, 'validation'), {'schema_version': 1, 'html': ['index.html'], 'urls': [{'env': 'DESIGN_FIXTURE_URL'}],
                                        'viewports': [375, 1280], 'schemes': ['light', 'dark']})
    (root / 'index.html').write_text(PAGE.replace('BODY', ''))
    return root, catalogs


def web_check(root, catalogs, env):
    full = {k: v for k, v in os.environ.items() if k not in ('NODE_PATH', 'OWN_PLAYWRIGHT_HOME', 'INFOARCH_PLAYWRIGHT_DIR')}
    full.update(DESIGN_FIXTURE_URL='http://127.0.0.1:9', **env)
    run = subprocess.run([sys.executable, str(WEB_CHECK), '--repo', str(root), '--catalog-dir', str(catalogs)],
                         env=full, capture_output=True, text=True)
    return run.returncode, json.loads(run.stdout.strip().splitlines()[-1])


GENERIC = 'rendering endpoint unavailable'
LONG_LINE = ('fixed runtime mismatch: ' + '; '.join(f'key{i} expected {"a" * 20} actual {"b" * 20}' for i in range(8))
             + '; to use Node v22.12.0 set DESIGN_AUDIT_NODE to that Node binary')


def test_web_check_forwards_a_long_cause_whole_and_does_not_add_the_generic_endpoint_line(project, tmp_path, stub):
    """Isolated from measure_render: a launcher that only prints a line and exits 2, no report."""
    base, actual = stub
    root, catalogs = web_project(project, actual, base)
    fake_node = tmp_path / 'fake-node'
    fake_node.write_text('#!/bin/sh\necho %s >&2\nexit 2\n' % json.dumps(LONG_LINE))
    fake_node.chmod(fake_node.stat().st_mode | stat.S_IXUSR)
    code, result = web_check(root, catalogs, {'DESIGN_AUDIT_NODE': str(fake_node)})
    assert code == 2 and result['exit_code'] == 2, result
    missing = [row for row in result['report']['missing'] if row['id'].startswith('L2:')]
    assert len(missing) == 1 and LONG_LINE in missing[0]['reason'], 'the whole line, not the first 240 characters: ' + str(missing)
    assert any(LONG_LINE in error for error in result['errors']), result['errors']
    assert not any(GENERIC in error for error in result['errors']), result['errors']
    assert not any(row['id'] == 'validation' for row in result['report']['missing']), result['report']['missing']


def test_web_check_says_so_when_the_measurement_printed_nothing(project, tmp_path, stub):
    base, actual = stub
    root, catalogs = web_project(project, actual, base)
    silent = tmp_path / 'silent-node'
    silent.write_text('#!/bin/sh\nexit 2\n')
    silent.chmod(silent.stat().st_mode | stat.S_IXUSR)
    code, result = web_check(root, catalogs, {'DESIGN_AUDIT_NODE': str(silent)})
    assert code == 2, result
    assert any('printed nothing' in error for error in result['errors']), result['errors']
    assert not any(GENERIC in error for error in result['errors']), result['errors']


def test_the_real_chain_measure_render_to_web_check_carries_the_key_and_both_versions(project, stub):
    base, actual = stub
    root, catalogs = web_project(project, {**actual, 'node_version': 'v1.0.0'}, base)
    assert check(project)['exit_code'] != 2
    code, result = web_check(root, catalogs, {'DESIGN_AUDIT_NODE': NODE, 'OWN_PLAYWRIGHT_DIR': str(base)})
    assert code == 2, result
    cause = [row['reason'] for row in result['report']['missing'] if row['id'].startswith('L2:')]
    assert cause and CAUSE + actual['node_version'] in cause[0] and 'DESIGN_AUDIT_NODE' in cause[0], result['report']['missing']
    assert not any(GENERIC in error for error in result['errors']), result['errors']


# ================================================================ layer 3: ship forwards the cause into its own errors and onto stderr

import ship  # noqa: E402
from test_ship_prepush_scope import repo, push, git  # noqa: E402,F401

CAUSE_LINE = ('L2 DESIGN_WEB_URL wrote no report: fixed runtime mismatch: node_version expected v22.12.0 actual v26.1.0; '
              'to use Node v22.12.0 set DESIGN_AUDIT_NODE to that Node binary')


def web_result(*errors, code=2):
    return {'exit_code': code, 'errors': list(errors), 'report': {'missing': []}}


def test_validation_errors_carry_the_specific_cause_after_the_generic_line():
    errors = ship.validation_errors(web_result(CAUSE_LINE))
    assert errors[0] == 'L0/L1/L2 validation failed'
    assert CAUSE_LINE in errors, errors


def test_validation_errors_stay_bounded_when_many_things_failed():
    errors = ship.validation_errors(web_result(*[f'problem {i}' for i in range(40)]))
    assert len(errors) <= 8 and 'problem 0' in errors and any('more' in line for line in errors), errors


def test_an_input_error_still_carries_only_its_own_message():
    assert ship.validation_errors(web_result('validation input error in validation.json: x', code=3)) == [
        'validation input error in validation.json: x']


@pytest.fixture
def failing_gate(monkeypatch):
    def gate(root, name, channel, catalogs, **kwargs):
        return {'exit_code': 2, 'channel': name, 'errors': ship.validation_errors(web_result(CAUSE_LINE))}
    monkeypatch.setattr(ship, 'gate', gate)


def test_the_pre_push_result_lists_the_cause_of_the_failed_gate_in_its_own_errors(repo, tmp_path, failing_gate):
    result = push(repo, tmp_path, {'apps/landing/index.html': '<html lang="en"><body>x</body></html>\n'})
    assert result['exit_code'] == 2, result
    assert 'predicted merge ship gate failed' in result['errors'], result['errors']
    assert CAUSE_LINE in result['errors'], 'the top-level errors name the cause, not only checks[].errors'


def test_pre_push_prints_each_error_on_stderr_so_the_hook_output_shows_the_cause(repo, tmp_path, failing_gate, capsys):
    git(repo, 'checkout', '-q', '-b', 'topic')
    (repo / 'apps/landing/index.html').write_text('<html lang="en"><body>y</body></html>\n')
    git(repo, 'add', '-A')
    git(repo, 'commit', '-q', '-m', 'topic')
    sha = git(repo, 'rev-parse', 'HEAD')
    refs = tmp_path / 'refs'
    refs.write_text(f'refs/heads/topic {sha} refs/heads/topic {"0" * 40}\n')
    code = ship.main(['--repo', str(repo), '--pre-push', '--refs-file', str(refs), '--catalog-dir', str(tmp_path)])
    captured = capsys.readouterr()
    assert code == 2
    assert 'design-ship: ' + CAUSE_LINE in captured.err.splitlines(), captured.err
    assert json.loads(captured.out)['exit_code'] == 2, 'stdout stays one JSON document'
