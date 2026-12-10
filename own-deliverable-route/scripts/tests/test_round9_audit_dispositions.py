"""The external audit's page-text findings are fixed or recorded with a reason before a judging round starts.

Observed (a real run, generic description): each judging round (about a million tokens) confirmed one new overstatement that the
external-standards audit had already listed as a lower-priority page-text item. Six rounds went this way. Now `audit-report`
reads the audit's findings (each carries `Id` and `Scope`), and a page-text finding that is neither gone from the latest audit
of this page nor recorded in `audit-dispositions.json` (state accepted/deferred, with a reason) turns the `external-audit` run
red (exit 1). The ledger then reads `machine_gate.failed`, judging is blocked, and `render` refuses (or `--diagnose`).
All fixtures are invented and generic.
"""
import hashlib
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, SKILL, failed, mod_eval, node, outline_yaml, page_html, pw_dir, run_check, work  # noqa: F401,E402
from test_round2_gate import receipts  # noqa: F401,E402

RUNS = SCRIPTS / 'required_runs.mjs'
PAGE = '<p>x</p>'
SHA = hashlib.sha256(PAGE.encode('utf-8')).hexdigest()


def finding(id_, priority='P2', title='効果を言い切っている', scope='page-text', extra=''):
    lines = [f'### [{priority}] {title}']
    if id_ is not None:
        lines.append(f'- Id: {id_}')
    if scope is not None:
        lines.append(f'- Scope: {scope}')
    lines += ['- Category: Marketing', '- Evidence: hero の見出し', '- Impact: 誤認のおそれ', '- Recommendation: 言い方を弱める', '- Verification: 文を読み直す']
    return '\n'.join(lines) + extra + '\n'


def report(*findings, sha=SHA):
    return (f'# Website Audit Report\n\n## Summary\n- Target: index.html (page_sha256: {sha})\n- Overall status: Ready with fixes\n\n## Findings\n'
            + '\n'.join(findings) + '\n## Positive Notes\n- なし\n')


def setup(tmp_path, *findings, dispositions=None, name='audit-dispositions.json'):
    page = tmp_path / 'index.html'
    page.write_text(PAGE, encoding='utf-8')
    rep = tmp_path / 'audit.md'
    rep.write_text(report(*findings), encoding='utf-8')
    if dispositions is not None:
        (tmp_path / name).write_text(json.dumps({'schema': 1, 'dispositions': dispositions}, ensure_ascii=False), encoding='utf-8')
    return rep, page


def audit(rep, page, *extra):
    return node(RUNS, 'audit-report', rep, '--page', page, *extra)


def disp(id_='F-1', title='効果を言い切っている', state='accepted', reason='オーナーの判断：この言い方で出す'):
    d = {'id': id_, 'title': title, 'state': state}
    if reason is not None:
        d['reason'] = reason
    return d


# ================================================================ the gate reads the findings

def test_an_open_page_text_finding_with_no_record_turns_the_audit_red_and_names_it(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'), finding('F-2', 'P3', '語尾が強い'))
    rc, out, err = audit(rep, page)
    assert rc == 1, err
    assert 'F-1' in err and 'F-2' in err and 'page-text' in err and 'audit-dispositions.json' in err


def test_each_finding_recorded_as_accepted_or_deferred_with_a_reason_lets_the_audit_pass(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'), finding('F-2', 'P3', '語尾が強い'),
                      dispositions=[disp('F-1', state='accepted'), disp('F-2', '語尾が強い', state='deferred', reason='法務への確認待ち')])
    rc, out, err = audit(rep, page)
    assert rc == 0, err


def test_one_unrecorded_finding_among_recorded_ones_still_turns_it_red(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'), finding('F-2', 'P3', '語尾が強い'), dispositions=[disp('F-1')])
    rc, out, err = audit(rep, page)
    assert rc == 1 and 'F-2' in err and 'F-1' not in err, err


def test_a_record_without_a_reason_does_not_count(tmp_path):
    for reason in (None, '', '   '):
        rep, page = setup(tmp_path, finding('F-1'), dispositions=[disp(reason=reason)])
        rc, out, err = audit(rep, page)
        assert rc == 1 and '理由' in err, (reason, err)


def test_fixed_is_not_a_state_because_a_fixed_finding_leaves_the_next_audit(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'), dispositions=[disp(state='fixed')])
    rc, out, err = audit(rep, page)
    assert rc == 2 and 'fixed' in err and 'accepted' in err and 'deferred' in err, err


def test_a_finding_that_is_not_page_text_is_not_held(tmp_path):
    rep, page = setup(tmp_path, finding('F-1', 'P1', 'ヘッダーの構造', scope='other'), finding('F-2', 'P2', '計測タグ', scope='other'))
    rc, out, err = audit(rep, page)
    assert rc == 0, err


def test_a_scope_other_than_page_text_or_other_is_a_malformed_report_so_a_typo_cannot_skip_the_hold(tmp_path):
    for scope in ('page text', 'structure'):
        rep, page = setup(tmp_path, finding('F-1', scope=scope))
        rc, out, err = audit(rep, page)
        assert rc == 2 and 'page-text' in err and 'other' in err, (scope, err)


def test_scope_is_read_without_regard_to_case_or_spaces(tmp_path):
    rep, page = setup(tmp_path, finding('F-1', scope='Page-Text '))
    assert audit(rep, page)[0] == 1


def test_the_same_id_twice_is_a_malformed_report(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'), finding('F-1', title='別の所見'))
    rc, out, err = audit(rep, page)
    assert rc == 2 and 'F-1' in err, err


def test_a_finding_that_the_latest_audit_no_longer_lists_is_fixed_and_needs_no_record(tmp_path):
    rep, page = setup(tmp_path, dispositions=[disp('F-9', 'もう無い所見')])
    rc, out, err = audit(rep, page)
    assert rc == 0, err


def test_a_record_whose_title_no_longer_matches_the_finding_is_stale_and_the_finding_is_open(tmp_path):
    rep, page = setup(tmp_path, finding('F-1', title='別の所見に変わった'), dispositions=[disp('F-1', '効果を言い切っている')])
    rc, out, err = audit(rep, page)
    assert rc == 1 and 'F-1' in err and 'title' in err, err


def test_a_finding_without_an_id_or_scope_is_a_malformed_report_not_a_pass(tmp_path):
    for bad in (finding(None), finding('F-1', scope=None)):
        rep, page = setup(tmp_path, bad)
        rc, out, err = audit(rep, page)
        assert rc == 2 and ('Id' in err or 'Scope' in err), err


def test_a_report_with_no_findings_passes(tmp_path):
    rep, page = setup(tmp_path)
    rc, out, err = audit(rep, page)
    assert rc == 0, err


def test_the_records_file_may_be_named_on_the_command_line(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'), dispositions=[disp()], name='mine.json')
    assert audit(rep, page)[0] == 1
    assert audit(rep, page, '--dispositions', tmp_path / 'mine.json')[0] == 0


def test_a_broken_records_file_is_an_input_error(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'))
    (tmp_path / 'audit-dispositions.json').write_text('{not json', encoding='utf-8')
    rc, out, err = audit(rep, page)
    assert rc == 2 and 'audit-dispositions.json' in err, err


# ================================================================ the red reaches the ledger and the kit

def test_the_gate_reads_exit_1_of_the_audit_as_red_not_as_unmeasured():
    runs = {'external-audit': {'exit_code': 1, 'page_sha256': 'x'}}
    g = mod_eval('required_runs.mjs', f'M.gateOf(["external-audit"], {json.dumps(runs)}, "x")')
    assert g['failed'] == ['external-audit'] and g['unmeasured'] == [] and g['status'] == 'failed'


def test_the_ledger_blocks_judging_while_a_page_text_finding_has_no_record(pw_dir, work, tmp_path):
    html = page_html()
    rec = receipts(tmp_path / 'r.json', {'external-audit': 1}, page_sha=hashlib.sha256(html.encode('utf-8')).hexdigest())
    rc, d, out = run_check(pw_dir, work, html, outline=outline_yaml(type_='regmini', extra='regulated: {field: medical, why: 健康状態を集める}\n'), extra=('--receipts', rec))
    assert rc == 1 and d['machine_gate']['failed'] == ['external-audit'] and d['judging'] == 'blocked', out


def test_the_kit_refuses_to_start_a_round_on_that_ledger_and_labels_a_diagnosis():
    ledger = {'judging': 'blocked', 'verdict': 'fail', 'machine_gate': {'failed': ['external-audit'], 'unmeasured': []}}
    code = (f'import {{stateOf}} from {json.dumps((SCRIPTS / "judging_kit.mjs").as_uri())}; console.log(JSON.stringify(stateOf({json.dumps(ledger)})));')
    rc, so, se = node('--input-type=module', '-e', code)
    s = json.loads(so)
    assert s['blocked'] is True and s['label'] == 'diagnosis-only (machine gate red: external-audit)'


# ================================================================ the audit skill emits the findings list, the docs fix the order

def test_the_audit_skill_asks_for_an_id_and_a_scope_on_every_finding():
    text = (SKILL.parent / 'own-website-audit' / 'SKILL.md').read_text(encoding='utf-8')
    assert '- Id:' in text and '- Scope:' in text and 'page-text' in text


def test_the_docs_put_the_audit_and_its_records_before_a_judging_round():
    playbook = (SKILL / 'playbooks' / 'persuade.md').read_text(encoding='utf-8')
    judging = (SKILL / 'references' / 'judging.md').read_text(encoding='utf-8')
    check = (SKILL / 'references' / 'outline-check.md').read_text(encoding='utf-8')
    assert 'audit-dispositions.json' in check and 'accepted' in check and 'deferred' in check
    assert 'audit-dispositions.json' in judging
    assert playbook.index('- **外の基準の監査**') < playbook.index('- **審査員**'), 'the audit comes before the judges in step 8'
