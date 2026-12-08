"""render-measure must be the measurement that also judges the item checks (own-web-build measure_items.py).

A real LP (2026-12-08) passed render-measure run as bare measure_render.mjs, then failed the pre-push ITEMS stage on
three item checks that measure_render.mjs only collects. A receipt recorded from a command other than
measure_items.py is therefore not a render-measure run: it is unmeasured, never a pass.
"""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, mod_eval, node  # noqa: E402

REQUIRED = ['pre-build', 'static-audit', 'render-measure']


def recorded(tmp_path, *command):
    rec = tmp_path / 'receipts.json'
    rc, out, err = node(SCRIPTS / 'required_runs.mjs', 'record', rec, 'render-measure', '--', *command)
    assert rc == 0, err
    return json.loads(rec.read_text(encoding='utf-8'))['runs']


def gate(runs):
    clean = {'pre-build': {'exit_code': 0}, 'static-audit': {'exit_code': 0}, **runs}
    return mod_eval('required_runs.mjs', f'M.gateOf({json.dumps(REQUIRED)}, {json.dumps(clean)}, null)')


def test_a_bare_measure_render_receipt_is_unmeasured_and_says_to_judge_the_items(tmp_path):
    fake = tmp_path / 'measure_render.mjs'
    fake.write_text('process.exit(0)\n')
    g = gate(recorded(tmp_path, 'node', str(fake)))
    assert g['status'] == 'unmeasured' and g['unmeasured'] == ['render-measure'], g
    assert 'measure_items.py' in g['detail']['render-measure'], g


def test_a_receipt_from_measure_items_is_a_render_measure_run(tmp_path):
    fake = tmp_path / 'measure_items.py'
    fake.write_text('pass\n')
    g = gate(recorded(tmp_path, sys.executable, str(fake)))
    assert g['status'] == 'passed' and g['passed'] == REQUIRED, g
