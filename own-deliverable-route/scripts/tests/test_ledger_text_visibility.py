"""claim_gate.mjs and required_runs.mjs say when the judgment ledger still holds stored text.

The Jev stage is advisory, so the receipt cannot stop a shipment; the ship gate of the ledger's own layer does (see the design and the
infoarch tests). What this file pins is that the run does not stay silent: the claim_gate output, its report and the receipt carry
"ledger has N rows with stored text" whenever N is above zero, and say nothing when it is zero. Every text is invented."""
import json
import os
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
SCRIPTS = HERE.parent
SKILLS = SCRIPTS.parents[1]
RUNS = SCRIPTS / 'required_runs.mjs'
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(SKILLS / 'own-design-author/scripts'))
sys.path.insert(0, str(SKILLS / 'own-infoarch-author/scripts'))
import judgment_ledger as jl  # noqa: E402
import layer_paths  # noqa: E402
from test_claim_gate import PAGE, gate, repo, report_of, write_page  # noqa: E402,F401
from test_outline_check import pw_dir, work  # noqa: E402,F401  (fixtures of the outline_check runs)

def prefilled(repo, tmp_path, *, redacted):
    """Record a ledger answer for every question the page asks (the test double for 'asked before'), in the old shape or the redacted one."""
    from test_claim_gate import prefill
    page = write_page(tmp_path)
    subprocess.run(['git', 'init', '-q', str(repo)], check=True)    # --execute checks that the ledger can be written before it calls anything
    cs = tmp_path / 'set.json'
    gate('page', page, '--repo', repo, '--emit-set', cs)
    n = prefill(cs, repo)
    path = layer_paths.path(repo, 'judgments')
    if redacted:
        path.write_text(json.dumps(jl.redact_ledger(json.loads(path.read_text(encoding='utf-8')))), encoding='utf-8')
    return page, path, n


def test_the_claim_gate_says_how_many_rows_hold_text_and_a_run_with_execute_removes_them(repo, tmp_path):
    page, ledger, n = prefilled(repo, tmp_path, redacted=False)
    rc, out, err = gate('page', page, '--repo', repo, '--usage-ledger', tmp_path / 'usage.json')
    assert rc == 0, err
    assert f'ledger has {n} rows with stored text' in err and 'judgment_ledger.py redact' in err, err
    report = json.loads(report_of(repo, page).read_text(encoding='utf-8'))
    assert report['ledger']['rows_with_text'] == n
    rc, out, err = gate('page', page, '--repo', repo, '--execute', '--usage-ledger', tmp_path / 'usage.json')
    assert rc == 0, err
    assert jl.stored_text_rows(json.loads(ledger.read_text(encoding='utf-8'))) == 0
    assert 'with stored text' not in err and f'{n} rows rewritten without stored text' in err
    assert json.loads(report_of(repo, page).read_text(encoding='utf-8'))['ledger']['rows_with_text'] == 0


def test_a_redacted_ledger_is_not_mentioned(repo, tmp_path):
    page, _, _ = prefilled(repo, tmp_path, redacted=True)
    rc, out, err = gate('page', page, '--repo', repo, '--execute', '--usage-ledger', tmp_path / 'usage.json')
    assert rc == 0 and 'stored text' not in err and 'rewritten' not in err, err


def test_the_receipt_keeps_the_note_the_command_left(tmp_path):
    receipts = tmp_path / 'receipts.json'
    script = tmp_path / 'noisy.mjs'
    script.write_text("import {appendFileSync} from 'node:fs'; appendFileSync(process.env.REQUIRED_RUNS_NOTE_FILE, 'ledger has 3 rows with stored text\\n');", encoding='utf-8')
    r = subprocess.run(['node', str(RUNS), 'record', str(receipts), 'jev-text', '--', 'node', str(script)], capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    run = json.loads(receipts.read_text(encoding='utf-8'))['runs']['jev-text']
    assert run['notes'] == ['ledger has 3 rows with stored text']
    quiet = tmp_path / 'quiet.mjs'
    quiet.write_text('', encoding='utf-8')
    subprocess.run(['node', str(RUNS), 'record', str(receipts), 'jev-text', '--', 'node', str(quiet)], capture_output=True, text=True, check=True)
    assert 'notes' not in json.loads(receipts.read_text(encoding='utf-8'))['runs']['jev-text']


def test_the_gate_summary_carries_the_receipt_notes(tmp_path):
    probe = tmp_path / 'probe.mjs'
    probe.write_text(f"import {{gateOf}} from '{(RUNS).as_posix()}';\n"
                     "const g = gateOf(['jev-text'], {'jev-text': {exit_code: 0, command: 'claim_gate.mjs page', notes: ['ledger has 3 rows with stored text']}}, null);\n"
                     "console.log(JSON.stringify(g));", encoding='utf-8')
    out = json.loads(subprocess.run(['node', str(probe)], capture_output=True, text=True, check=True).stdout)
    assert out['status'] == 'passed' and out['notes'] == ['jev-text: ledger has 3 rows with stored text']


def test_outline_check_warns_with_the_note_from_the_receipt_and_does_not_block_on_it(pw_dir, work, tmp_path):
    import hashlib
    from test_outline_check import page_html
    from test_round2_gate import receipts, run_gated
    html = page_html()
    sha = hashlib.sha256(html.encode('utf-8')).hexdigest()
    rec = receipts(tmp_path / 'r.json', {'pre-build': 0, 'static-audit': 0, 'render-measure': 0, 'jev-text': 0}, page_sha=sha)
    doc = json.loads(Path(rec).read_text(encoding='utf-8'))
    doc['runs']['jev-text']['notes'] = ['ledger has 3 rows with stored text（judgment_ledger.py redact を流す）']
    Path(rec).write_text(json.dumps(doc), encoding='utf-8')
    rc, d, out = run_gated(pw_dir, work, tmp_path, html, rec=rec)
    assert rc == 0 and d['machine_gate']['status'] == 'passed', out
    assert d['machine_gate']['notes'] == ['jev-text: ledger has 3 rows with stored text（judgment_ledger.py redact を流す）']
    assert any('ledger has 3 rows with stored text' in w for w in d['warnings'])
