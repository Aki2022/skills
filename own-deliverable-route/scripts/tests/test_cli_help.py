"""claim_gate.mjs and deploy_check.mjs answer --help (they used to print "--repo が要る" / reject --help as an unknown option).

The help of claim_gate also carries the format of the dispositions file, with an example. That example is checked here against the real
reader (claim_judge.read_dispositions), so the help cannot drift from the format it teaches.
"""
import json
import re
import subprocess
import sys
from pathlib import Path

import pytest

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
SCRIPTS = HERE.parent
SKILLS = SCRIPTS.parents[1]
sys.path.insert(0, str(SKILLS / 'own-infoarch-author/scripts'))
sys.path.insert(0, str(SKILLS / 'own-design-author/scripts'))
from test_claim_gate import env  # noqa: E402

GATE, DEPLOY = SCRIPTS / 'claim_gate.mjs', SCRIPTS / 'deploy_check.mjs'


def run(script, *args):
    r = subprocess.run(['node', str(script), *map(str, args)], capture_output=True, text=True, env=env())
    return r.returncode, r.stdout, r.stderr


@pytest.mark.parametrize('args', [['--help'], ['-h'], ['page', '--help'], ['outline', '-h'], ['--help', '--repo']])
def test_claim_gate_help_exits_0_and_prints_to_stdout(args):
    rc, out, err = run(GATE, *args)
    assert rc == 0 and 'claim_gate.mjs' in out and not err


def test_claim_gate_help_names_every_option_and_the_exit_codes():
    out = run(GATE, '--help')[1]
    for needle in ('outline', 'page', '--repo', '--claims', '--outline', '--spans', '--dispositions', '--execute', '--usage-ledger', '--work',
                   '--emit-set', 'data-proof', '終了コード', 'jev-dispositions.json'):
        assert needle in out, needle
    assert re.search(r'^\s*2\b', out, re.M), 'the exit code 2 (not run, never a pass) must be explained'


def test_claim_gate_help_names_the_machine_ledger_and_the_monthly_cap():
    out = run(GATE, '--help')[1]
    assert 'classification-usage' not in out
    assert 'JEV_USAGE_LEDGER' in out and '月' in out, 'the default ledger is per-machine state and the cap is per calendar month'


def test_claim_gate_help_teaches_the_dispositions_format_with_a_valid_example(tmp_path):
    import claim_judge as cj
    out = run(GATE, '--help')[1]
    for field in ('schema', 'dispositions', 'id', 'title', 'state', 'reason', 'bound_sha256', 'accepted', 'deferred'):
        assert field in out, field
    block = re.search(r'^\{$.*?^\}$', out, re.M | re.S)
    assert block, 'an example block (a line with only "{" up to a line with only "}") is required'
    path = tmp_path / 'jev-dispositions.json'
    path.write_text(block.group(0), encoding='utf-8')
    loaded = cj.read_dispositions(path)       # raises NotRun when the example is malformed
    assert loaded and all(d['state'] in cj.STATES for d in loaded.values())


def test_claim_gate_without_arguments_points_to_help():
    rc, out, err = run(GATE)
    assert rc == 2 and '--help' in err


def test_claim_gate_unknown_option_points_to_help():
    rc, out, err = run(GATE, 'page', 'x.html', '--nope')
    assert rc == 2 and '--help' in err


@pytest.mark.parametrize('flag', ['--help', '-h'])
def test_deploy_check_help_exits_0_and_names_options_and_exit_codes(flag):
    rc, out, err = run(DEPLOY, flag)
    assert rc == 0 and 'deploy_check.mjs' in out and not err
    for needle in ('--repo', '--environment', '--measurement-hosts', '--measurement-host-kinds', '--json', 'links', 'head-meta', 'csp-hosts', 'tracked', 'fonts-bytes'):
        assert needle in out, needle
    for code in ('0', '1', '2', '3'):
        assert re.search(rf'^\s*{code}\b', out, re.M), f'exit code {code} must be explained'
    # the option is listed as an option (not only mentioned in another flag's text), with its kinds
    assert re.search(r'^\s+--measurement-host-kinds\s', out, re.M), 'the option list must carry --measurement-host-kinds'
    for kind in ('script', 'connect', 'img'):
        assert kind in out, kind


def test_deploy_check_unknown_option_points_to_help():
    rc, out, err = run(DEPLOY, 'a', 'b.html', '--nope')
    assert rc == 2 and '--help' in err
