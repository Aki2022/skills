"""The regulated-field decision is recorded in the outline and gated (placeholder content only).

Real LP trial: the playbook says to decide in step 1 whether the subject is a regulated field (closed list) and, if so, to make
the external-standards audit mandatory in step 8. Nothing held the decision and the gate never looked, so the audit could be
skipped silently. Now:

- the closed list lives in one asset (`assets/regulated-fields.json`) that the rules doc names and the checker reads;
- a type that asks for it (`<!-- outline_check: regulated=required -->`: lp, flyer, poster) needs `regulated: {field, why}` in
  the outline; missing, unknown id, `none` mixed with ids, or no reason fails the `regulated` check by name;
- a regulated subject (and a missing or broken decision: when unsure, treat as regulated) adds the required run
  `external-audit`; until its receipt is there (for this page), the ledger reads unmeasured and judging is blocked;
- the decision is in the ledger (`regulated`).
"""
import hashlib
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import (REAL_TYPES, SCRIPTS, SKILL, TEMPLATE, failed, lib_eval, make_design, node, outline_yaml,  # noqa: F401
                                page_html, pw_dir, run_check, work)
from test_round2_gate import REQUIRED, receipts

ASSET = SKILL / 'assets' / 'regulated-fields.json'
RULES = SKILL / 'references' / 'persuade-rules.md'
REG = 'regmini'
RUNS = SCRIPTS / 'required_runs.mjs'


def ids():
    return [f['id'] for f in json.loads(ASSET.read_text(encoding='utf-8'))['fields']]


def reg_outline(regulated=None, type_=REG):
    extra = f'regulated: {regulated}\n' if regulated is not None else ''
    return outline_yaml(type_=type_, extra=extra)


def sha(html):
    return hashlib.sha256(html.encode('utf-8')).hexdigest()


# ---------------------------------------------------------------- the closed list is in one place

def test_the_closed_list_is_one_asset_that_the_rules_name_and_the_code_does_not_copy():
    got = ids()
    assert len(got) == 8 and len(set(got)) == 8 and 'none' not in got
    rules = RULES.read_text(encoding='utf-8')
    assert 'assets/regulated-fields.json' in rules
    assert '| 1 | 医療・健康' not in rules                              # the table moved to the asset; the doc does not keep a second copy
    for f in ('outline_check.mjs', 'outline_lib.mjs', 'gate_lib.mjs', 'required_runs.mjs'):
        text = (SCRIPTS / f).read_text(encoding='utf-8')
        assert not [i for i in got if f"'{i}'" in text], f                # no hard-coded id array in the checker


def test_the_persuade_types_ask_for_the_decision_and_the_test_types_do_not():
    for t in ('lp', 'flyer', 'poster'):
        assert lib_eval(f'L.loadTypeSections("{t}", {json.dumps(str(REAL_TYPES))})')['regulatedRequired'] is True, t
    assert lib_eval(f'L.loadTypeSections("mini", {json.dumps(str(SCRIPTS / "tests/fixtures/types"))})')['regulatedRequired'] is False


def test_the_template_carries_the_decision_and_the_reader_reads_it():
    v = lib_eval(f'L.parseYaml({json.dumps(TEMPLATE.read_text(encoding="utf-8"))})')
    assert set(v['regulated']) == {'field', 'why'}


# ---------------------------------------------------------------- the check

def test_a_missing_decision_fails_by_name_and_is_treated_as_regulated(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=reg_outline())
    assert rc == 1 and failed(d) == ['regulated', 'required-runs'], out
    assert 'regulated' in d['checks']['regulated']['detail']
    assert d['machine_gate']['unmeasured'] == ['external-audit']           # unsure = regulated: the audit is still required
    assert d['regulated']['state'] == 'missing' and d['regulated']['audit_required'] is True


def test_an_id_outside_the_closed_list_fails_and_names_it(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=reg_outline('{field: cooking, why: 料理の題材}'))
    assert rc == 1 and 'regulated' in failed(d), out
    assert 'cooking' in d['checks']['regulated']['detail'] and 'people-assessment' in d['checks']['regulated']['detail']


def test_a_decision_without_a_reason_fails(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=reg_outline('{field: none, why: ""}'))
    assert rc == 1 and failed(d) == ['regulated', 'required-runs'], out
    assert 'why' in d['checks']['regulated']['detail']


def test_none_mixed_with_an_id_fails(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=reg_outline('{field: [none, medical], why: 迷う}'))
    assert rc == 1 and 'regulated' in failed(d), out


def test_none_with_a_reason_passes_and_needs_no_audit(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=reg_outline('{field: none, why: 文房具の販売で、どれにも当たらない}'))
    assert rc == 0 and failed(d) == [], out
    assert d['regulated'] == {'required': True, 'state': 'none', 'fields': [], 'why': '文房具の販売で、どれにも当たらない', 'audit_required': False}
    assert d['verdict'] == 'pass'


def test_a_regulated_subject_without_the_audit_receipt_is_unmeasured_never_pass(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=reg_outline('{field: people-assessment, why: 人材の適性を測る}'))
    assert rc == 3, out
    assert failed(d) == ['required-runs'] and d['machine_gate']['unmeasured'] == ['external-audit']
    assert d['verdict'] == 'unmeasured' and d['judging'] == 'blocked' and d['ship']['state'] == 'blocked'
    assert d['regulated']['state'] == 'regulated' and d['regulated']['fields'] == ['people-assessment']
    assert 'external-audit' in out


def test_a_regulated_subject_with_the_audit_receipt_for_this_page_passes(pw_dir, work, tmp_path):
    html = page_html()
    rec = receipts(tmp_path / 'r.json', {'external-audit': 0}, page_sha=sha(html))
    rc, d, out = run_check(pw_dir, work, html, outline=reg_outline('{field: [medical, sensitive-data], why: 健康状態を集める}'), extra=('--receipts', rec))
    assert rc == 0 and failed(d) == [] and d['verdict'] == 'pass', out
    assert d['machine_gate']['passed'] == ['external-audit'] and d['regulated']['fields'] == ['medical', 'sensitive-data']


def test_an_audit_receipt_for_an_older_page_is_unmeasured(pw_dir, work, tmp_path):
    rec = receipts(tmp_path / 'r.json', {'external-audit': 0}, page_sha='0' * 64)
    rc, d, out = run_check(pw_dir, work, page_html(), outline=reg_outline('{field: medical, why: 健康}'), extra=('--receipts', rec))
    assert rc == 3 and d['machine_gate']['unmeasured'] == ['external-audit'], out


def test_in_a_design_repo_the_audit_joins_the_three_required_runs(pw_dir, work, tmp_path):
    html = page_html()
    design = make_design(tmp_path / 'repo', record=True)
    rec = receipts(tmp_path / 'r.json', {n: 0 for n in REQUIRED}, page_sha=sha(html))
    rc, d, out = run_check(pw_dir, work, html, outline=reg_outline('{field: finance, why: 投資の助言}'), extra=('--repo', design, '--receipts', rec))
    assert rc == 3 and d['machine_gate']['required'] == REQUIRED + ['external-audit'] and d['machine_gate']['unmeasured'] == ['external-audit'], out


def test_a_type_that_does_not_ask_is_not_held_to_it(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=reg_outline(type_='mini'))
    assert rc == 0 and 'regulated' not in d['checks'] and d['machine_gate']['status'] == 'unchecked', out
    assert d['regulated']['required'] is False and d['regulated']['audit_required'] is False


# ---------------------------------------------------------------- the audit's receipt

REPORT = '# Website Audit Report\n\n## Summary\n- Target: index.html (page_sha256: {sha})\n- Mode: route\n- Overall status: Ready with fixes\n'


def audit_report(*args):
    return node(RUNS, 'audit-report', *args)


def test_the_audit_report_check_needs_a_report_for_this_page(tmp_path):
    page = tmp_path / 'index.html'
    page.write_text('<p>x</p>', encoding='utf-8')
    report = tmp_path / 'audit.md'
    rc, _, err = audit_report(report, '--page', page)
    assert rc == 2 and 'audit.md' in err                                     # no report: the audit did not run
    report.write_text(REPORT.format(sha='0' * 64), encoding='utf-8')
    rc, _, err = audit_report(report, '--page', page)
    assert rc == 2 and 'page_sha256' in err                                  # a report for another page
    report.write_text('page_sha256: ' + hashlib.sha256(b'<p>x</p>').hexdigest() + '\n', encoding='utf-8')
    rc, _, err = audit_report(report, '--page', page)
    assert rc == 2 and 'Website Audit Report' in err                         # not the audit's report
    report.write_text(REPORT.format(sha=hashlib.sha256(b'<p>x</p>').hexdigest()), encoding='utf-8')
    rc, _, err = audit_report(report, '--page', page)
    assert rc == 0, err


def test_the_audit_report_check_is_recorded_like_the_other_required_runs(tmp_path):
    page = tmp_path / 'index.html'
    page.write_text('<p>x</p>', encoding='utf-8')
    report = tmp_path / 'audit.md'
    report.write_text(REPORT.format(sha=hashlib.sha256(b'<p>x</p>').hexdigest()), encoding='utf-8')
    rec = tmp_path / 'receipts.json'
    rc, _, err = node(RUNS, 'record', rec, 'external-audit', '--page', page, '--', 'node', RUNS, 'audit-report', report, '--page', page)
    assert rc == 0, err
    run = json.loads(rec.read_text(encoding='utf-8'))['runs']['external-audit']
    assert run['exit_code'] == 0 and run['page_sha256'] == hashlib.sha256(b'<p>x</p>').hexdigest()
