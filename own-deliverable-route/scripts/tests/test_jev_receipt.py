"""The Jev text check (staged review, stage 2) is an ADVISORY receipt: after the mechanical runs, before the judges.

Until Jev's precision is proven it informs and does not block (owner decision, 2026-12-12). A run that could not run (no key, service
down, over the ceiling, nothing to judge, partial) exits 2: it does not stop the ship, and it is never silent: the gate names it as
"Jev 未実行". An exit 1 still blocks, because claim_gate exits 1 only for a finding that blocks (a mechanical one, or one of a
promoted kind); a plain Jev finding is exit 0. The outline-stage check (`jev-outline`) binds only when it was run, like the deploy layout.
"""
import json
import os
import sys

import pytest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, mod_eval, node, pw_dir, work  # noqa: E402,F401

REQ = ['pre-build', 'static-audit', 'render-measure', 'jev-text']
CLEAN = {'pre-build': {'exit_code': 0}, 'static-audit': {'exit_code': 0}, 'render-measure': {'exit_code': 0, 'command': 'python3 measure_items.py index.html'}}
VIA = 'node claim_gate.mjs page'


def gate(runs, required=REQ):
    return mod_eval('required_runs.mjs', f'M.gateOf({json.dumps(required)}, {json.dumps({**CLEAN, **runs})}, "sha")')


def test_the_jev_text_check_comes_after_the_mechanical_runs_and_before_judging():
    names = mod_eval('required_runs.mjs', 'Object.keys(M.REQUIRED_RUNS)')
    assert names == ['pre-build', 'static-audit', 'render-measure', 'jev-text']


def test_the_jev_text_run_is_advisory_and_the_outline_stage_is_too():
    assert mod_eval('required_runs.mjs', 'M.REQUIRED_RUNS["jev-text"].advisory') is True
    assert mod_eval('required_runs.mjs', 'M.CONDITIONAL_RUNS["jev-outline"].advisory') is True
    assert mod_eval('required_runs.mjs', 'Object.entries({...M.REQUIRED_RUNS, ...M.CONDITIONAL_RUNS}).filter(([, v]) => v.advisory).map(([k]) => k)') == ['jev-text', 'jev-outline']


def test_no_receipt_never_blocks_but_is_named_as_jev_not_run():
    g = gate({})
    assert g['status'] == 'passed' and g['unmeasured'] == [] and g['advisory_not_run'] == ['jev-text']
    assert g['detail']['jev-text'].startswith('Jev 未実行') and '受け取り証が無い' in g['detail']['jev-text']


def test_exit_0_passes_and_nothing_is_reported_as_not_run():
    g = gate({'jev-text': {'exit_code': 0, 'command': VIA}})
    assert g['status'] == 'passed' and g['passed'][-1] == 'jev-text' and g['advisory_not_run'] == []


def test_exit_1_is_still_red_because_only_a_mechanical_or_promoted_finding_exits_1():
    """claim_gate exits 1 only for a finding that blocks (a mechanical one, or one of a promoted kind); a plain Jev finding is exit 0."""
    g = gate({'jev-text': {'exit_code': 1, 'command': VIA}})
    assert g['status'] == 'failed' and g['failed'] == ['jev-text'] and g['advisory_not_run'] == []


def test_exit_2_does_not_block_ship_and_is_reported_as_jev_not_run():
    g = gate({'jev-text': {'exit_code': 2, 'command': VIA}})
    assert g['status'] == 'passed' and g['unmeasured'] == [] and g['advisory_not_run'] == ['jev-text']
    assert g['detail']['jev-text'].startswith('Jev 未実行') and '走れなかった' in g['detail']['jev-text']


def test_a_receipt_from_some_other_command_is_not_the_jev_text_check_and_is_reported_not_run():
    g = gate({'jev-text': {'exit_code': 0, 'command': 'echo hi'}})
    assert g['status'] == 'passed' and g['advisory_not_run'] == ['jev-text'] and 'claim_gate.mjs' in g['detail']['jev-text']


def test_a_receipt_for_an_older_page_is_reported_not_run_not_taken_as_a_pass():
    g = gate({'jev-text': {'exit_code': 0, 'command': VIA, 'page_sha256': 'old'}})
    assert g['status'] == 'passed' and g['advisory_not_run'] == ['jev-text'] and '古い' in g['detail']['jev-text']
    assert 'jev-text' not in g['passed']


def test_an_unknown_exit_code_is_reported_not_run():
    g = gate({'jev-text': {'exit_code': 7, 'command': VIA}})
    assert g['status'] == 'passed' and g['advisory_not_run'] == ['jev-text']


def test_a_jev_not_run_never_hides_a_red_or_unmeasured_mechanical_run():
    g = gate({'static-audit': {'exit_code': 1}, 'jev-text': {'exit_code': 2, 'command': VIA}})
    assert g['status'] == 'failed' and g['failed'] == ['static-audit'] and g['advisory_not_run'] == ['jev-text']
    g = mod_eval('required_runs.mjs', f'M.gateOf({json.dumps(REQ)}, {json.dumps({k: v for k, v in CLEAN.items() if k != "pre-build"})}, "sha")')
    assert g['status'] == 'unmeasured' and g['unmeasured'] == ['pre-build'] and g['advisory_not_run'] == ['jev-text']


def test_the_outline_stage_binds_only_when_it_was_run_and_a_not_run_one_is_reported():
    cond = ['pre-build', 'static-audit', 'render-measure', 'jev-text', 'jev-outline']
    base = {'jev-text': {'exit_code': 0, 'command': VIA}}
    assert gate({**base, 'jev-outline': {'exit_code': 1, 'command': 'node claim_gate.mjs outline'}}, cond)['failed'] == ['jev-outline']
    not_run = gate({**base, 'jev-outline': {'exit_code': 2, 'command': 'node claim_gate.mjs outline'}}, cond)      # a stage that could not run is reported, never a pass
    assert not_run['status'] == 'passed' and not_run['advisory_not_run'] == ['jev-outline'] and not_run['unmeasured'] == []
    assert gate(base, REQ)['status'] == 'passed' and gate(base, REQ)['advisory_not_run'] == []
    assert mod_eval('required_runs.mjs', "'jev-outline' in M.CONDITIONAL_RUNS") is True


def test_the_recorder_keeps_a_not_run_exit_2_from_the_real_collector(tmp_path):
    page = tmp_path / 'index.html'
    page.write_text('<p>OK</p>', encoding='utf-8')   # nothing to judge: not run
    rec = tmp_path / 'receipts.json'
    rc, out, err = node(SCRIPTS / 'required_runs.mjs', 'record', rec, 'jev-text', '--page', page, '--',
                        'node', SCRIPTS / 'claim_gate.mjs', 'page', page, '--repo', tmp_path)
    assert rc == 2
    run = json.loads(rec.read_text(encoding='utf-8'))['runs']['jev-text']
    assert run['exit_code'] == 2 and 'claim_gate.mjs' in run['command']
    g = mod_eval('required_runs.mjs', f'M.gateOf(["jev-text"], {json.dumps({"jev-text": run})}, {json.dumps(run["page_sha256"])})')
    assert g['status'] == 'passed' and g['advisory_not_run'] == ['jev-text']


def test_a_red_outline_stage_stops_the_gate_through_outline_check(pw_dir, work, tmp_path):
    import hashlib
    from test_outline_check import page_html, run_check
    from test_round2_gate import receipts, run_gated
    html = page_html()
    sha = hashlib.sha256(html.encode('utf-8')).hexdigest()
    rec = receipts(tmp_path / 'r.json', {'pre-build': 0, 'static-audit': 0, 'render-measure': 0, 'jev-text': 0, 'jev-outline': 1}, page_sha=sha)
    data = json.loads(rec.read_text(encoding='utf-8'))
    data['runs']['jev-outline']['command'] = 'node claim_gate.mjs outline'
    rec.write_text(json.dumps(data), encoding='utf-8')
    rc, d, out = run_gated(pw_dir, work, tmp_path, html, rec=rec)
    assert rc == 1 and d['machine_gate']['failed'] == ['jev-outline'], out


# ---- through outline_check: the not-run is loud in the output, the ledger and the last line, and never blocks ----

def gated(pw_dir, work, tmp_path, jev_code):
    import hashlib
    from test_outline_check import page_html
    from test_round2_gate import receipts, run_gated
    html = page_html()
    sha = hashlib.sha256(html.encode('utf-8')).hexdigest()
    runs = {'pre-build': 0, 'static-audit': 0, 'render-measure': 0, **({} if jev_code is None else {'jev-text': jev_code})}
    return run_gated(pw_dir, work, tmp_path, html, rec=receipts(tmp_path / 'r.json', runs, page_sha=sha))


@pytest.mark.parametrize('jev_code', [None, 2], ids=['no-receipt', 'exit-2'])
def test_a_jev_not_run_does_not_block_ship_but_is_named_everywhere(pw_dir, work, tmp_path, jev_code):
    rc, d, out = gated(pw_dir, work, tmp_path, jev_code)
    assert rc == 0 and d['machine_gate']['status'] == 'passed' and d['verdict'] == 'pass' and d['judging'] == 'allowed', out
    assert d['machine_gate']['advisory_not_run'] == ['jev-text']
    assert d['ship']['items'] == ['repo checks unchecked'], 'the only blocker is the repo-checks evidence (this fixture is no git repo): the missing Jev adds none'
    assert d['ship']['notes'] == ['Jev 未実行（jev-text）']
    assert 'Jev 未実行' in out and out.strip().splitlines()[-1].startswith('ship: blocked (repo checks unchecked)') and 'Jev 未実行' in out.strip().splitlines()[-1]
    assert any('Jev 未実行' in w for w in d['warnings'])


def test_a_jev_run_that_ran_adds_no_note(pw_dir, work, tmp_path):
    rc, d, out = gated(pw_dir, work, tmp_path, 0)
    assert rc == 0 and d['machine_gate']['advisory_not_run'] == [] and d['ship']['notes'] == [] and out.strip().splitlines()[-1] == 'ship: blocked (repo checks unchecked)'


def test_a_blocking_jev_finding_exit_1_still_blocks_through_outline_check(pw_dir, work, tmp_path):
    rc, d, out = gated(pw_dir, work, tmp_path, 1)
    assert rc == 1 and d['machine_gate']['failed'] == ['jev-text'], out


def test_the_judging_kit_treats_a_jev_not_run_as_allowed_and_a_red_one_as_diagnosis_only():
    kit = lambda ledger: mod_eval('judging_kit.mjs', f'M.stateOf({json.dumps(ledger)})')       # noqa: E731
    base = {'verdict': 'pass', 'judging': 'allowed', 'checks': {}}
    assert kit({**base, 'machine_gate': {'failed': [], 'unmeasured': [], 'advisory_not_run': ['jev-text']}})['mode'] == 'allowed'
    assert kit({**base, 'judging': 'blocked', 'machine_gate': {'failed': ['jev-text'], 'unmeasured': []}})['mode'] == 'diagnosis-only'
