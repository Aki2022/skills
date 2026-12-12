"""Legacy audit files: a previous report and a dispositions file written before the Rule / Quote / Blocks-ship / Fix-in fields existed.

Observed (a real LP re-audit, generic description): `audit-report --prev-report <old> --prev-page <old page>` where the old report predates
the required fields exited 2 on dozens of missing fields, and there was no migration path, so the operator dropped `--prev-report`. A
legacy `audit-dispositions.json` without rule/quote exited 2 too, and the operator copied Rule/Quote by hand from the new report.

Decisions (all of them on the safe side; none can hide a finding):
- A previous report that cannot be read in the current format cannot give content keys. It is not an input error. The re-audit then
  carries nothing over: every current blocking finding is open (as on a first audit), and a notice says the previous report was in the
  old format and no carry-over was applied. A previous report that is not a report at all, or is missing, is still exit 2, and so is a
  malformed CURRENT report.
- `audit-dispositions-migrate --report <current.md> --dispositions <old.json> --out <new.json>` fills rule/quote of each old record from
  the finding of the current report that its id (and title) names, keeps state and reason verbatim, writes a NEW file (never
  overwrites), and lists what it could not match (exit 1). A record is filled only when exactly one finding matches. The gate itself stays
  strict: a record without rule/quote is still a malformed file (exit 2). All fixtures are invented and generic.
"""
import json
import sys
import unicodedata
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_round9_audit_dispositions import (  # noqa: E402
    OLD_PAGE, NEW_PAGE_SAME_TEXT, QUOTE, RULE, RUNS, SHA, audit, disp, finding, report, setup,
)
from test_outline_check import SKILL, node  # noqa: F401,E402
import hashlib  # noqa: E402

def nfkc(text):
    """The report reader normalises full-width forms (NFKC) before it keeps a Rule or Quote; the gate's content key does the same, so the
    migrated value and the report's own text are the same finding."""
    return unicodedata.normalize('NFKC', text)


LEGACY_FIELDS = dict(blocks=None, fix_in=None, rule=None, quote=None)
NOTICE_WORDS = ('古い形式', '引き継ぎ')


def legacy_prev(tmp_path, *findings, page=OLD_PAGE):
    prev = tmp_path / 'prev'
    prev.mkdir(exist_ok=True)
    (prev / 'index.html').write_text(page, encoding='utf-8')
    (prev / 'audit.md').write_text(report(*findings, sha=hashlib.sha256(page.encode('utf-8')).hexdigest()), encoding='utf-8')
    return ('--prev-report', prev / 'audit.md', '--prev-page', prev / 'index.html')


def old_findings(n=3):
    return [finding(f'F-{i}', 'P1', title=f'旧い所見 {i}', **LEGACY_FIELDS) for i in range(1, n + 1)]


# ================================================================ 3. a legacy previous report is not an input error

def test_a_legacy_previous_report_does_not_stop_the_re_audit_it_blocks_on_what_is_open_and_says_why(tmp_path):
    prev = legacy_prev(tmp_path, *old_findings())
    rep, page = setup(tmp_path, finding('F-1'), page=NEW_PAGE_SAME_TEXT)
    rc, out, err = audit(rep, page, *prev)
    assert rc == 1, err                                    # was exit 2 on the missing fields
    assert 'F-1' in err and all(w in err for w in NOTICE_WORDS), err


def test_the_notice_is_printed_on_a_pass_too(tmp_path):
    prev = legacy_prev(tmp_path, *old_findings())
    rep, page = setup(tmp_path, finding('F-1'), page=NEW_PAGE_SAME_TEXT, dispositions=[disp()])
    rc, out, err = audit(rep, page, *prev)
    assert rc == 0 and all(w in err for w in NOTICE_WORDS), err


def test_no_carry_over_is_applied_a_finding_in_unchanged_text_is_open_not_late(tmp_path):
    # with a readable previous report this P2 would be "late" (it blocks nothing); a legacy one proves nothing, so it must block
    prev = legacy_prev(tmp_path, *old_findings())
    rep, page = setup(tmp_path, finding('F-9', 'P2', title='遅れて見つかった所見', rule='ad-rule:x', quote='実績の数字は別の所にある'), page=NEW_PAGE_SAME_TEXT)
    rc, out, err = audit(rep, page, *prev)
    assert rc == 1 and 'F-9' in err and '遅れて見つかった止める所見' not in err, err


def test_the_legacy_notice_is_in_the_json_and_in_the_owner_block(tmp_path):
    prev = legacy_prev(tmp_path, *old_findings())
    rep, page = setup(tmp_path, finding('F-1'), page=NEW_PAGE_SAME_TEXT)
    j, md = tmp_path / 'gate.json', tmp_path / 'owner.md'
    rc, out, err = audit(rep, page, *prev, '--json', j, '--owner-md', md)
    assert rc == 1, err
    data = json.loads(j.read_text(encoding='utf-8'))
    assert data['previous_report']['status'] == 'legacy-no-carry-over' and data['previous_report']['reason'], data
    assert 'F-1' in [f['id'] for f in data['open']]
    assert all(w in md.read_text(encoding='utf-8') for w in NOTICE_WORDS)


def test_a_previous_report_with_unreadable_finding_headings_is_the_same_case_no_carry_over_not_exit_2(tmp_path):
    prev = tmp_path / 'prev'
    prev.mkdir()
    (prev / 'index.html').write_text(OLD_PAGE, encoding='utf-8')
    (prev / 'audit.md').write_text(f'# Website Audit Report\n\n## Summary\n- page_sha256: {SHA}\n\n## Findings\n### [重大] 旧い見出しの形\n- Id: F-1\n', encoding='utf-8')
    rep, page = setup(tmp_path, finding('F-1'), page=NEW_PAGE_SAME_TEXT)
    rc, out, err = audit(rep, page, '--prev-report', prev / 'audit.md', '--prev-page', prev / 'index.html')
    assert rc == 1 and all(w in err for w in NOTICE_WORDS), err


def test_a_malformed_current_report_is_still_exit_2_whatever_the_previous_one_is(tmp_path):
    prev = legacy_prev(tmp_path, *old_findings())
    rep, page = setup(tmp_path, finding('F-1', rule=None), page=NEW_PAGE_SAME_TEXT)
    rc, out, err = audit(rep, page, *prev)
    assert rc == 2 and 'Rule' in err, err


def test_a_previous_report_that_is_not_an_audit_report_at_all_is_still_exit_2(tmp_path):
    prev = tmp_path / 'prev'
    prev.mkdir()
    (prev / 'index.html').write_text(OLD_PAGE, encoding='utf-8')
    (prev / 'audit.md').write_text('# メモ\n\n何かの文書\n', encoding='utf-8')
    rep, page = setup(tmp_path, finding('F-1'), page=NEW_PAGE_SAME_TEXT)
    rc, out, err = audit(rep, page, '--prev-report', prev / 'audit.md', '--prev-page', prev / 'index.html')
    assert rc == 2 and '前回の報告' in err, err


def test_a_readable_previous_report_gets_no_legacy_notice(tmp_path):
    prev = tmp_path / 'prev'
    prev.mkdir()
    (prev / 'index.html').write_text(OLD_PAGE, encoding='utf-8')
    (prev / 'audit.md').write_text(report(finding('F-1'), sha=hashlib.sha256(OLD_PAGE.encode('utf-8')).hexdigest()), encoding='utf-8')
    rep, page = setup(tmp_path, finding('F-1'), page=NEW_PAGE_SAME_TEXT)
    rc, out, err = audit(rep, page, '--prev-report', prev / 'audit.md', '--prev-page', prev / 'index.html')
    assert rc == 1 and '古い形式' not in err, err


# ================================================================ 4. audit-dispositions-migrate

R2, Q2 = 'a11y:wcag-1.4.3', 'ボタンの文字色が薄い（cta）'


def legacy_record(id_='F-1', title='効果を言い切っている', state='accepted', reason='オーナーの判断：この言い方で出す', **more):
    d = {'id': id_, 'title': title, 'state': state, 'reason': reason, **more}
    return {k: v for k, v in d.items() if v is not None}


def current_report(tmp_path, *findings):
    rep = tmp_path / 'current.md'
    rep.write_text(report(*findings), encoding='utf-8')
    return rep


def old_file(tmp_path, records, name='audit-dispositions.json', wrap=True):
    p = tmp_path / name
    p.write_text(json.dumps({'schema': 1, 'dispositions': records} if wrap else records, ensure_ascii=False), encoding='utf-8')
    return p


def migrate(rep, old, new, *extra):
    return node(RUNS, 'audit-dispositions-migrate', '--report', rep, '--dispositions', old, '--out', new, *extra)


def two_findings():
    return [finding('F-1'), finding('F-2', 'P1', title='文字色が薄い', rule=R2, quote=Q2, category='Accessibility')]


def test_rule_and_quote_are_filled_from_the_finding_the_id_and_title_name_and_state_and_reason_are_kept_verbatim(tmp_path):
    rep = current_report(tmp_path, *two_findings())
    old = old_file(tmp_path, [legacy_record(), legacy_record('F-2', '文字色が薄い', 'deferred', '次の改修で直す（担当: デザイン）')])
    new = tmp_path / 'new.json'
    rc, out, err = migrate(rep, old, new)
    assert rc == 0, err
    doc = json.loads(new.read_text(encoding='utf-8'))
    assert doc['schema'] == 1
    a, b = doc['dispositions']
    assert (a['rule'], a['quote'], a['state'], a['reason']) == (RULE, nfkc(QUOTE), 'accepted', 'オーナーの判断：この言い方で出す')
    assert (b['rule'], b['quote'], b['state'], b['reason']) == (R2, nfkc(Q2), 'deferred', '次の改修で直す（担当: デザイン）')
    assert a['id'] == 'F-1' and a['title'] == '効果を言い切っている'


def test_the_migrated_file_is_accepted_by_the_gate_and_the_legacy_file_still_is_not(tmp_path):
    rep, page = setup(tmp_path, *two_findings())
    old = old_file(tmp_path, [legacy_record(), legacy_record('F-2', '文字色が薄い')])
    rc, out, err = audit(rep, page, '--dispositions', old)
    assert rc == 2 and 'rule' in err and 'quote' in err, err                 # the gate itself stays strict
    new = tmp_path / 'new.json'
    assert migrate(rep, old, new)[0] == 0
    rc, out, err = audit(rep, page, '--dispositions', new)
    assert rc == 0, err


def test_a_renumbered_finding_is_found_by_its_title(tmp_path):
    rep = current_report(tmp_path, finding('F-7', title='効果を言い切っている'))
    old = old_file(tmp_path, [legacy_record('F-1', '効果を言い切っている')])
    new = tmp_path / 'new.json'
    rc, out, err = migrate(rep, old, new)
    assert rc == 0, err
    rec = json.loads(new.read_text(encoding='utf-8'))['dispositions'][0]
    assert rec['quote'] == nfkc(QUOTE) and rec['matched_by'] == 'title', rec


def test_an_old_id_that_now_names_a_different_finding_is_not_taken_on_the_id_alone(tmp_path):
    # F-1 used to be the wording finding; in the new report F-1 is a different finding. The title says which one the record is about.
    rep = current_report(tmp_path, finding('F-1', title='文字色が薄い', rule=R2, quote=Q2, category='Accessibility'), finding('F-2'))
    old = old_file(tmp_path, [legacy_record('F-1', '効果を言い切っている')])
    new = tmp_path / 'new.json'
    rc, out, err = migrate(rep, old, new)
    assert rc == 0, err
    rec = json.loads(new.read_text(encoding='utf-8'))['dispositions'][0]
    assert (rec['rule'], rec['quote']) == (RULE, nfkc(QUOTE)) and rec['matched_by'] == 'title', rec


def test_a_record_it_cannot_match_is_listed_not_guessed_and_not_given_to_the_gate(tmp_path):
    rep = current_report(tmp_path, *two_findings())
    old = old_file(tmp_path, [legacy_record(), legacy_record('F-9', '今の報告に無い所見', 'deferred', '前の監査の所見')])
    new = tmp_path / 'new.json'
    rc, out, err = migrate(rep, old, new)
    assert rc == 1, err                                     # something needs a human
    assert 'F-9' in err and '今の報告に無い所見' in err, err
    doc = json.loads(new.read_text(encoding='utf-8'))
    assert [d['id'] for d in doc['dispositions']] == ['F-1']
    assert [d['id'] for d in doc['migration']['unmatched']] == ['F-9'] and doc['migration']['unmatched'][0]['reason'] == '前の監査の所見'
    rep2, page = setup(tmp_path, *two_findings())
    assert audit(rep2, page, '--dispositions', new)[0] == 1                      # F-2 has no record: open (safe side), nothing hidden


def test_two_findings_with_the_same_title_are_not_guessed_between(tmp_path):
    rep = current_report(tmp_path, finding('F-5', title='同じ題'), finding('F-6', title='同じ題', rule=R2, quote=Q2))
    old = old_file(tmp_path, [legacy_record('F-1', '同じ題')])
    new = tmp_path / 'new.json'
    rc, out, err = migrate(rep, old, new)
    assert rc == 1 and 'F-1' in err and '複数' in err, err
    assert json.loads(new.read_text(encoding='utf-8'))['dispositions'] == []


def test_a_record_that_already_has_rule_and_quote_is_kept_as_it_is(tmp_path):
    rep = current_report(tmp_path, *two_findings())
    old = old_file(tmp_path, [legacy_record(rule='my-rule', quote='my quote')])
    new = tmp_path / 'new.json'
    rc, out, err = migrate(rep, old, new)
    assert rc == 0, err
    rec = json.loads(new.read_text(encoding='utf-8'))['dispositions'][0]
    assert (rec['rule'], rec['quote']) == ('my-rule', 'my quote') and rec['matched_by'] == 'kept'


def test_it_never_overwrites_an_existing_file(tmp_path):
    rep = current_report(tmp_path, *two_findings())
    old = old_file(tmp_path, [legacy_record()])
    new = tmp_path / 'new.json'
    new.write_text('KEEP', encoding='utf-8')
    rc, out, err = migrate(rep, old, new)
    assert rc == 2 and new.read_text(encoding='utf-8') == 'KEEP' and '上書きしない' in err, err
    before = old.read_text(encoding='utf-8')
    rc, out, err = migrate(rep, old, old)
    assert rc == 2 and old.read_text(encoding='utf-8') == before and '上書きしない' in err, err


def test_a_malformed_current_report_writes_nothing_and_exits_2(tmp_path):
    rep = current_report(tmp_path, finding('F-1', rule=None))
    old = old_file(tmp_path, [legacy_record()])
    new = tmp_path / 'new.json'
    rc, out, err = migrate(rep, old, new)
    assert rc == 2 and not new.exists() and 'Rule' in err, err


@pytest.mark.parametrize('what,word', [('no-report', '今の報告が無い'), ('no-old', '古い記録のファイルが無い'), ('not-json', 'JSON'), ('no-dir', '書けない')])
def test_input_errors_exit_2_and_write_nothing(tmp_path, what, word):
    rep = current_report(tmp_path, *two_findings())
    old = old_file(tmp_path, [legacy_record()])
    new = tmp_path / 'new.json'
    if what == 'no-report':
        rep = tmp_path / 'missing.md'
    if what == 'no-old':
        old = tmp_path / 'missing.json'
    if what == 'not-json':
        old.write_text('{ nope', encoding='utf-8')
    if what == 'no-dir':
        new = tmp_path / 'nodir' / 'new.json'
    rc, out, err = migrate(rep, old, new)
    assert rc == 2 and not new.exists() and word in err, err


def test_a_missing_option_prints_the_usage(tmp_path):
    rc, out, err = node(RUNS, 'audit-dispositions-migrate', '--report', tmp_path / 'x.md')
    assert rc == 2 and '--dispositions' in err and '--out' in err, err


def test_a_state_the_gate_would_reject_is_kept_verbatim_and_flagged_for_the_human(tmp_path):
    rep = current_report(tmp_path, *two_findings())
    old = old_file(tmp_path, [legacy_record(state='fixed')])
    new = tmp_path / 'new.json'
    rc, out, err = migrate(rep, old, new)
    assert json.loads(new.read_text(encoding='utf-8'))['dispositions'][0]['state'] == 'fixed'
    assert 'fixed' in err and 'accepted' in err, err


def test_a_bare_array_of_old_records_is_accepted_and_written_in_the_wrapped_form(tmp_path):
    rep = current_report(tmp_path, *two_findings())
    old = old_file(tmp_path, [legacy_record()], wrap=False)
    new = tmp_path / 'new.json'
    rc, out, err = migrate(rep, old, new)
    assert rc == 0, err
    assert json.loads(new.read_text(encoding='utf-8'))['dispositions'][0]['rule'] == RULE


def test_the_new_file_carries_no_local_path_only_the_old_file_name(tmp_path):
    rep = current_report(tmp_path, *two_findings())
    old = old_file(tmp_path, [legacy_record()])
    new = tmp_path / 'new.json'
    assert migrate(rep, old, new)[0] == 0
    text = new.read_text(encoding='utf-8')
    assert str(tmp_path) not in text and 'audit-dispositions.json' in text


# ================================================================ the reference teaches both

def test_the_reference_teaches_the_legacy_previous_report_and_the_migration_helper():
    text = (SKILL / 'references' / 'outline-check.md').read_text(encoding='utf-8')
    for needle in ('audit-dispositions-migrate', 'legacy-no-carry-over', 'migration.unmatched', '古い形式', '上書きしない'):
        assert needle in text, needle
