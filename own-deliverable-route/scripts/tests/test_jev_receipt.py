"""The Jev text check (staged review, stage 2) is a required receipt: after the mechanical runs, before the judges.

A run that could not run (no key, service down, over the ceiling, nothing to judge) exits 2 and is `unmeasured`, never a pass.
The outline-stage check (`jev-outline`) binds only when it was run, like the deploy layout.
"""
import json
import os
import sys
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


def test_no_receipt_is_unmeasured():
    g = gate({})
    assert g['status'] == 'unmeasured' and g['unmeasured'] == ['jev-text']


def test_exit_0_passes_exit_1_is_red_and_exit_2_is_not_run():
    assert gate({'jev-text': {'exit_code': 0, 'command': VIA}})['status'] == 'passed'
    assert gate({'jev-text': {'exit_code': 1, 'command': VIA}})['failed'] == ['jev-text']
    g = gate({'jev-text': {'exit_code': 2, 'command': VIA}})
    assert g['status'] == 'unmeasured' and g['unmeasured'] == ['jev-text'] and '走れなかった' in g['detail']['jev-text']


def test_a_receipt_from_some_other_command_is_not_the_jev_text_check():
    g = gate({'jev-text': {'exit_code': 0, 'command': 'echo hi'}})
    assert g['status'] == 'unmeasured' and 'claim_gate.mjs' in g['detail']['jev-text']


def test_a_receipt_for_an_older_page_is_unmeasured():
    g = gate({'jev-text': {'exit_code': 0, 'command': VIA, 'page_sha256': 'old'}})
    assert g['status'] == 'unmeasured' and '古い' in g['detail']['jev-text']


def test_the_outline_stage_binds_only_when_it_was_run():
    cond = ['pre-build', 'static-audit', 'render-measure', 'jev-text', 'jev-outline']
    base = {'jev-text': {'exit_code': 0, 'command': VIA}}
    assert gate({**base, 'jev-outline': {'exit_code': 1, 'command': 'node claim_gate.mjs outline'}}, cond)['failed'] == ['jev-outline']
    not_run = gate({**base, 'jev-outline': {'exit_code': 2, 'command': 'node claim_gate.mjs outline'}}, cond)      # a stage that could not run is not a pass
    assert not_run['status'] == 'unmeasured' and not_run['unmeasured'] == ['jev-outline']
    assert gate(base, REQ)['status'] == 'passed'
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
    assert g['status'] == 'unmeasured'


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
