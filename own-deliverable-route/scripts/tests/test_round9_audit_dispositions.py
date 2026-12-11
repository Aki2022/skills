"""The external audit gate blocks on what blocks shipping, not on where the text sits.

History (generic description of a real run): the first gate held every `scope: page-text` finding (even a P3) and never looked at
severity, so a P0 outside the page text (privacy, an accessibility blocker, broken measurement) could not block, while eight audits
and seven judging rounds each re-found small wording items. The owner also lost time to items that were not theirs to decide.

Now every finding carries `Blocks-ship: yes|no` and `Fix-in: page|site-config|product|legal`. `audit-report` blocks (exit 1) on
`Blocks-ship: yes` and on any P0 or P1, whatever the place of the fix; a finding with `Blocks-ship: no` never blocks and never needs a
record; a missing or unknown field, or a P0/P1 that says `Blocks-ship: no`, is a malformed report (exit 2: not run, never a pass).
A blocking finding is cleared by being gone from the latest audit or by a record in `audit-dispositions.json` matched by CONTENT
(rule + quoted text), not by Id + title: a renumbered or retitled finding keeps its record, and a different finding that reuses an
Id or a title is not hidden by it. A re-run that gets the previous report and page blocks only on still-open blocking findings and on
new blocking findings in changed text. All fixtures are invented and generic.
"""
import hashlib
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, SKILL, failed, mod_eval, node, outline_yaml, page_html, pw_dir, run_check, work  # noqa: F401,E402
from test_round2_gate import receipts  # noqa: F401,E402

RUNS = SCRIPTS / 'required_runs.mjs'
AUDIT_SKILL = SKILL.parent / 'own-website-audit'
PAGE = '<p>x</p>'
SHA = hashlib.sha256(PAGE.encode('utf-8')).hexdigest()
RULE = 'ad-rule:no-absolute-claims'
QUOTE = '必ず効果が出ます（hero の見出し）'


def finding(id_, priority='P2', title='効果を言い切っている', blocks='yes', fix_in='page', category='Compliance', rule=RULE, quote=QUOTE, extra=''):
    """One finding block. A field set to None is left out (to build malformed reports)."""
    lines = [f'### [{priority}] {title}']
    for key, value in (('Id', id_), ('Blocks-ship', blocks), ('Fix-in', fix_in), ('Category', category), ('Rule', rule), ('Quote', quote)):
        if value is not None:
            lines.append(f'- {key}: {value}')
    lines += ['- Evidence: hero の見出し', '- Impact: 黙って誤認させる', '- Recommendation: 言い方を弱める', '- Verification: 文を読み直す']
    return '\n'.join(lines) + extra + '\n'


def report(*findings, sha=SHA, mode='route', status='Ready with fixes'):
    summary = ['# Website Audit Report', '', '## Summary', f'- Target: index.html', f'- page_sha256: {sha}']
    if mode is not None:
        summary.append(f'- Mode: {mode}')
    if status is not None:
        summary.append(f'- Overall status: {status}')
    return '\n'.join(summary) + '\n\n## Findings\n' + '\n'.join(findings) + '\n## Positive Notes\n- なし\n'


def setup(tmp_path, *findings, dispositions=None, name='audit-dispositions.json', page=PAGE, **kw):
    pg = tmp_path / 'index.html'
    pg.write_text(page, encoding='utf-8')
    rep = tmp_path / 'audit.md'
    rep.write_text(report(*findings, sha=hashlib.sha256(page.encode('utf-8')).hexdigest(), **kw), encoding='utf-8')
    if dispositions is not None:
        (tmp_path / name).write_text(json.dumps({'schema': 1, 'dispositions': dispositions}, ensure_ascii=False), encoding='utf-8')
    return rep, pg


def audit(rep, page, *extra):
    return node(RUNS, 'audit-report', rep, '--page', page, *extra)


def disp(id_='F-1', title='効果を言い切っている', state='accepted', reason='オーナーの判断：この言い方で出す', rule=RULE, quote=QUOTE):
    d = {'id': id_, 'title': title, 'state': state, 'rule': rule, 'quote': quote}
    if reason is not None:
        d['reason'] = reason
    return {k: v for k, v in d.items() if v is not None}


def not_run(rep, page, *needles):
    rc, out, err = audit(rep, page)
    assert rc == 2, f'exit {rc}: {err}'
    for n in needles:
        assert n in err, (n, err)
    return err


# ================================================================ what blocks: Blocks-ship, and severity whatever the place of the fix

def test_a_blocking_finding_with_no_record_turns_the_audit_red_and_names_it(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'), finding('F-2', 'P3', '語尾が強い', quote='絶対におすすめ'))
    rc, out, err = audit(rep, page)
    assert rc == 1, err
    assert 'F-1' in err and 'F-2' in err and 'audit-dispositions.json' in err


def test_a_p0_whose_fix_is_not_the_page_text_blocks_where_the_old_gate_never_would(tmp_path):
    # the inversion that started this: a P0 with the fix elsewhere (privacy, a11y blocker, broken measurement) never blocked
    for fix_in in ('site-config', 'product', 'legal'):
        rep, page = setup(tmp_path, finding('F-1', 'P0', '同意なしで計測が走る', blocks='yes', fix_in=fix_in, category='Technical Measurement', rule='consent-before-tags', quote='gtag("config"'))
        rc, out, err = audit(rep, page)
        assert rc == 1 and 'F-1' in err and 'P0' in err, (fix_in, err)


def test_a_p1_blocks_whatever_the_fix_in(tmp_path):
    rep, page = setup(tmp_path, finding('F-1', 'P1', 'フォーカスが見えない', fix_in='site-config', category='Accessibility', rule='WCAG 2.2 SC 2.4.7', quote='outline:none'))
    assert audit(rep, page)[0] == 1


def test_blocks_ship_yes_blocks_even_at_p3(tmp_path):
    rep, page = setup(tmp_path, finding('F-1', 'P3', '表記の決まり', blocks='yes'))
    assert audit(rep, page)[0] == 1


def test_findings_that_do_not_block_never_block_and_need_no_record_whatever_the_fix_in(tmp_path):
    rep, page = setup(tmp_path,
                      finding('F-1', 'P2', '語尾が強い', blocks='no', fix_in='page', quote='絶対におすすめ'),
                      finding('F-2', 'P3', 'API が参加者のメールを返す', blocks='no', fix_in='product', category='Technical Measurement', rule='data-minimisation', quote='GET /participants'),
                      finding('F-3', 'P2', 'favicon が無い', blocks='no', fix_in='site-config', category='SEO', rule='favicon', quote='<head>'),
                      finding('F-4', 'P3', '運営者の住所の書き方', blocks='no', fix_in='legal', quote='所在地'))
    rc, out, err = audit(rep, page)
    assert rc == 0, err
    assert 'audit-dispositions.json' not in err


def test_a_p0_or_p1_that_says_blocks_ship_no_is_a_contradictory_report_not_a_pass_and_not_a_silent_block(tmp_path):
    for priority in ('P0', 'P1'):
        rep, page = setup(tmp_path, finding('F-1', priority, '矛盾', blocks='no'))
        not_run(rep, page, 'F-1', priority, 'Blocks-ship')


@pytest.mark.parametrize('blocks', [None, '', 'maybe', 'true', '要確認'])
def test_a_missing_or_unknown_blocks_ship_is_a_malformed_report_never_a_pass(tmp_path, blocks):
    rep, page = setup(tmp_path, finding('F-1', 'P3', blocks=blocks))
    not_run(rep, page, 'F-1', 'Blocks-ship', 'yes', 'no')


@pytest.mark.parametrize('fix_in', [None, '', 'somewhere', 'design', 'page-text'])
def test_a_missing_or_unknown_fix_in_is_a_malformed_report_never_a_pass(tmp_path, fix_in):
    rep, page = setup(tmp_path, finding('F-1', 'P3', blocks='no', fix_in=fix_in))
    err = not_run(rep, page, 'F-1', 'Fix-in')
    assert 'page' in err and 'site-config' in err and 'product' in err and 'legal' in err


def test_the_two_fields_are_read_without_regard_to_case_or_spaces_and_bold(tmp_path):
    text = finding('F-1', 'P3', blocks='no').replace('- Blocks-ship: no', '- **Blocks-ship**: No ').replace('- Fix-in: page', '- fix-in:  PAGE')
    rep, page = setup(tmp_path, text)
    assert audit(rep, page)[0] == 0
    text = finding('F-1', 'P3', blocks='yes').replace('- Blocks-ship: yes', '- Blocks-ship: YES')
    rep, page = setup(tmp_path, text)
    assert audit(rep, page)[0] == 1


def test_the_old_scope_line_is_not_what_the_gate_reads_any_more(tmp_path):
    # a report that still carries Scope: other must not make a blocking finding disappear
    rep, page = setup(tmp_path, finding('F-1', 'P2', blocks='yes', extra='- Scope: other\n'))
    assert audit(rep, page)[0] == 1


def test_the_same_id_twice_is_a_malformed_report(tmp_path):
    rep, page = setup(tmp_path, finding('F-1', blocks='no'), finding('F-1', title='別の所見', blocks='no'))
    not_run(rep, page, 'F-1')


def test_a_finding_without_an_id_is_a_malformed_report_not_a_pass(tmp_path):
    rep, page = setup(tmp_path, finding(None))
    not_run(rep, page, 'Id')


def test_a_report_with_no_findings_passes(tmp_path):
    rep, page = setup(tmp_path, status='Ready')
    assert audit(rep, page)[0] == 0


# ================================================================ rule and quote are required: the content key and the cited rule

@pytest.mark.parametrize('field,kw', [('Rule', {'rule': None}), ('Quote', {'quote': None}), ('Rule', {'rule': '   '}), ('Quote', {'quote': '「 」'}), ('Rule', {'rule': '…'})])
def test_a_finding_without_a_rule_or_a_quote_is_a_malformed_report(tmp_path, field, kw):
    rep, page = setup(tmp_path, finding('F-1', 'P3', blocks='no', **kw))
    not_run(rep, page, 'F-1', field)


# ================================================================ records (accepted / deferred) clear a blocking finding; matched by content

def test_each_blocking_finding_recorded_as_accepted_or_deferred_with_a_reason_lets_the_audit_pass(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'), finding('F-2', 'P1', '語尾が強い', quote='絶対におすすめ'),
                      dispositions=[disp('F-1', state='accepted'), disp('F-2', '語尾が強い', state='deferred', reason='法務への確認待ち', quote='絶対におすすめ')])
    rc, out, err = audit(rep, page)
    assert rc == 0, err


def test_one_unrecorded_blocking_finding_among_recorded_ones_still_turns_it_red(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'), finding('F-2', 'P1', '語尾が強い', quote='絶対におすすめ'), dispositions=[disp('F-1')])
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


@pytest.mark.parametrize('missing', ['rule', 'quote'])
def test_a_record_without_the_rule_or_the_quote_cannot_be_matched_so_it_is_a_malformed_records_file(tmp_path, missing):
    rep, page = setup(tmp_path, finding('F-1'), dispositions=[disp(**{missing: None})])
    rc, out, err = audit(rep, page)
    assert rc == 2 and missing in err and 'audit-dispositions.json' in err, err


def test_a_renumbered_and_retitled_finding_keeps_its_record_so_it_does_not_reopen_silently(tmp_path):
    rep, page = setup(tmp_path, finding('F-7', title='言い切りの表現（別の言い方に直した題）'), dispositions=[disp('F-1', '効果を言い切っている')])
    rc, out, err = audit(rep, page)
    assert rc == 0, err


def test_a_different_finding_that_reuses_the_id_and_the_title_is_not_hidden_by_the_old_record(tmp_path):
    rep, page = setup(tmp_path, finding('F-1', title='効果を言い切っている', quote='業界 No.1 の実績'), dispositions=[disp('F-1', '効果を言い切っている')])
    rc, out, err = audit(rep, page)
    assert rc == 1 and 'F-1' in err, err


def test_the_same_quote_under_another_rule_is_a_different_finding(tmp_path):
    rep, page = setup(tmp_path, finding('F-1', rule='another-rule:guarantee-wording'), dispositions=[disp('F-1')])
    assert audit(rep, page)[0] == 1


def test_the_key_ignores_spacing_punctuation_width_and_case(tmp_path):
    rep, page = setup(tmp_path, finding('F-1', rule='AD-RULE: no-absolute-claims', quote='「必ず効果が出ます」 （ｈｅｒｏ の見出し）'), dispositions=[disp('F-1')])
    rc, out, err = audit(rep, page)
    assert rc == 0, err


def test_one_record_covers_every_finding_with_the_same_content(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'), finding('F-2', title='同じ文を別の節でも'), dispositions=[disp('F-1')])
    assert audit(rep, page)[0] == 0


def test_a_finding_that_the_latest_audit_no_longer_lists_is_fixed_and_needs_no_record(tmp_path):
    rep, page = setup(tmp_path, dispositions=[disp('F-9', 'もう無い所見', quote='消えた文')], status='Ready')
    rc, out, err = audit(rep, page)
    assert rc == 0, err
    assert 'F-9' in err, 'the unused record is named so a changed finding is not mistaken for a fixed one'


def test_a_record_for_a_finding_that_does_not_block_is_never_needed_and_never_blocks(tmp_path):
    rep, page = setup(tmp_path, finding('F-1', 'P3', blocks='no'), dispositions=[])
    assert audit(rep, page)[0] == 0


def test_the_records_file_may_be_named_on_the_command_line(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'), dispositions=[disp()], name='mine.json')
    assert audit(rep, page)[0] == 1
    assert audit(rep, page, '--dispositions', tmp_path / 'mine.json')[0] == 0


def test_a_broken_records_file_is_an_input_error(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'))
    (tmp_path / 'audit-dispositions.json').write_text('{not json', encoding='utf-8')
    rc, out, err = audit(rep, page)
    assert rc == 2 and 'audit-dispositions.json' in err, err


# ================================================================ the report is the route's: Mode, categories, Overall status

def test_a_report_that_does_not_say_it_is_a_route_report_is_not_what_the_gate_takes(tmp_path):
    for mode in (None, 'standalone', 'general'):
        rep, page = setup(tmp_path, finding('F-1', 'P3', blocks='no'), mode=mode)
        not_run(rep, page, 'Mode', 'route')


@pytest.mark.parametrize('category', ['Marketing', 'Design UX', 'Design / UX', 'Comprehension'])
def test_a_marketing_or_design_finding_in_a_route_report_stops_the_run_because_the_jev_stage_and_judging_own_them(tmp_path, category):
    rep, page = setup(tmp_path, finding('F-1', 'P3', blocks='no', category=category))
    not_run(rep, page, 'F-1', 'Category', 'Compliance')


@pytest.mark.parametrize('category', ['Compliance', 'SEO', 'Accessibility', 'Technical Measurement', 'compliance'])
def test_the_external_rule_categories_are_accepted(tmp_path, category):
    rep, page = setup(tmp_path, finding('F-1', 'P3', blocks='no', category=category))
    assert audit(rep, page)[0] == 0


def test_not_ready_with_nothing_that_blocks_is_a_contradiction_not_a_pass(tmp_path):
    rep, page = setup(tmp_path, finding('F-1', 'P3', blocks='no'), status='Not ready')
    not_run(rep, page, 'Not ready', 'Blocks-ship')


def test_not_ready_with_a_blocking_finding_blocks_as_the_finding_says(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'), status='Not ready')
    assert audit(rep, page)[0] == 1


@pytest.mark.parametrize('status', [None, 'Maybe', 'Go'])
def test_a_missing_or_unknown_overall_status_is_a_malformed_report(tmp_path, status):
    rep, page = setup(tmp_path, finding('F-1', 'P3', blocks='no'), status=status)
    not_run(rep, page, 'Overall status')


def test_ready_with_an_open_blocking_finding_still_blocks_and_says_the_report_contradicts_itself(tmp_path):
    rep, page = setup(tmp_path, finding('F-1', 'P0', '重大'), status='Ready')
    rc, out, err = audit(rep, page)
    assert rc == 1 and 'Overall status' in err and 'F-1' in err, err


def test_the_report_must_name_the_page_it_audited(tmp_path):
    rep, page = setup(tmp_path, finding('F-1', 'P3', blocks='no'))
    rep.write_text(report(finding('F-1', 'P3', blocks='no'), sha='0' * 64), encoding='utf-8')
    not_run(rep, page, 'page_sha256')


# ================================================================ a re-audit gets the previous report and page: only still-open and new-on-changed-text block

OLD_PAGE = '<h1>ご案内</h1><p>必ず効果が出ます（hero の見出し）と書いてある文。</p><p>実績の数字は別の所にある。</p>'
NEW_PAGE_SAME_TEXT = OLD_PAGE + '<p>末尾に足した文。</p>'
LONG_QUOTE = '実績の数字は別の所にある'


def rerun(tmp_path, prev_findings, cur_findings, cur_page, dispositions=None, prev_page=OLD_PAGE):
    prev = tmp_path / 'prev'
    prev.mkdir()
    (prev / 'index.html').write_text(prev_page, encoding='utf-8')
    (prev / 'audit.md').write_text(report(*prev_findings, sha=hashlib.sha256(prev_page.encode('utf-8')).hexdigest()), encoding='utf-8')
    rep, page = setup(tmp_path, *cur_findings, page=cur_page, dispositions=dispositions)
    return audit(rep, page, '--prev-report', prev / 'audit.md', '--prev-page', prev / 'index.html')


def test_a_blocking_finding_still_there_after_the_fix_round_blocks(tmp_path):
    rc, out, err = rerun(tmp_path, [finding('F-1')], [finding('F-5', title='題を変えた')], NEW_PAGE_SAME_TEXT)
    assert rc == 1 and 'F-5' in err, err


def test_a_new_blocking_finding_in_text_that_changed_blocks(tmp_path):
    changed = OLD_PAGE.replace('実績の数字は別の所にある', '誰でも必ず痩せる保証つきの実績')
    rc, out, err = rerun(tmp_path, [], [finding('F-2', 'P1', '保証', quote='誰でも必ず痩せる保証つきの実績')], changed)
    assert rc == 1 and 'F-2' in err, err


def test_a_new_blocking_finding_in_text_that_did_not_change_is_reported_late_but_does_not_block(tmp_path):
    rc, out, err = rerun(tmp_path, [], [finding('F-2', 'P2', '別の観点の指摘', rule='another-rule', quote=LONG_QUOTE)], NEW_PAGE_SAME_TEXT)
    assert rc == 0, err
    assert 'F-2' in err and '遅れて' in err, 'it is never silent: the late finding is named'


@pytest.mark.parametrize('priority', ['P0', 'P1'])
def test_a_late_p0_or_p1_in_unchanged_text_still_blocks_because_a_missed_severe_finding_must_not_ship(tmp_path, priority):
    # An earlier audit missing a P0 (e.g. a privacy leak) must not let the page ship just because the text did not change.
    rc, out, err = rerun(tmp_path, [], [finding('F-2', priority, '見落とされた重い所見', rule='another-rule', quote=LONG_QUOTE)], NEW_PAGE_SAME_TEXT)
    assert rc == 1 and 'F-2' in err, err
    assert '遅れて' in err, 'the block still says the finding was found late, so the owner knows why it appears now'


def test_a_short_quote_cannot_prove_the_text_is_unchanged_so_it_blocks(tmp_path):
    rc, out, err = rerun(tmp_path, [], [finding('F-2', 'P1', '短い引用', rule='another-rule', quote='実績')], NEW_PAGE_SAME_TEXT)
    assert rc == 1 and 'F-2' in err, err


def test_a_quote_that_is_not_in_the_page_at_all_cannot_prove_the_text_is_unchanged_so_it_blocks(tmp_path):
    rc, out, err = rerun(tmp_path, [], [finding('F-2', 'P1', '要素が無い', rule='another-rule', quote='<head> に canonical が無い（要素の不在）')], NEW_PAGE_SAME_TEXT)
    assert rc == 1, err


def test_a_recorded_finding_stays_recorded_across_the_re_run(tmp_path):
    rc, out, err = rerun(tmp_path, [finding('F-1')], [finding('F-9', title='別の題')], NEW_PAGE_SAME_TEXT, dispositions=[disp('F-1')])
    assert rc == 0, err


def test_non_blocking_findings_never_block_a_re_run(tmp_path):
    changed = OLD_PAGE.replace('実績の数字は別の所にある', '新しい文に差し替えた')
    rc, out, err = rerun(tmp_path, [], [finding('F-2', 'P3', '新しい', blocks='no', quote='新しい文に差し替えた')], changed)
    assert rc == 0, err


@pytest.mark.parametrize('only', ['--prev-report', '--prev-page'])
def test_the_previous_report_and_page_come_together(tmp_path, only):
    rep, page = setup(tmp_path, finding('F-1', 'P3', blocks='no'))
    rc, out, err = audit(rep, page, only, rep)
    assert rc == 2 and '--prev-report' in err and '--prev-page' in err, err


def test_an_unreadable_previous_report_is_an_input_error_not_a_first_run(tmp_path):
    rep, page = setup(tmp_path, finding('F-1'))
    (tmp_path / 'p.md').write_text('# something else\n', encoding='utf-8')
    rc, out, err = audit(rep, page, '--prev-report', tmp_path / 'p.md', '--prev-page', page)
    assert rc == 2, err


# ================================================================ the owner-facing block: only what blocks, one line first, the rest grouped by where the fix lives

def owner(tmp_path, *findings, dispositions=None):
    rep, page = setup(tmp_path, *findings, dispositions=dispositions)
    md = tmp_path / 'owner.md'
    js = tmp_path / 'gate.json'
    rc, out, err = audit(rep, page, '--owner-md', md, '--json', js)
    return rc, md.read_text(encoding='utf-8'), json.loads(js.read_text(encoding='utf-8')), err


MIXED = (
    finding('F-1', 'P0', '同意の前に計測タグが走る', blocks='yes', fix_in='site-config', category='Technical Measurement', rule='consent-before-tags', quote='gtag("config"'),
    finding('F-2', 'P2', '語尾が強い', blocks='no', fix_in='page', quote='絶対におすすめ'),
    finding('F-3', 'P3', 'API が参加者のメールを返す', blocks='no', fix_in='product', category='Technical Measurement', rule='data-minimisation', quote='GET /participants'),
    finding('F-4', 'P2', 'favicon が無い', blocks='no', fix_in='site-config', category='SEO', rule='favicon', quote='<head> の favicon'),
    finding('F-5', 'P3', '運営者の書き方', blocks='no', fix_in='legal', quote='運営者の欄'),
)


def test_the_owner_block_lists_only_what_blocks_and_each_item_starts_with_one_line_saying_so(tmp_path):
    rc, md, js, err = owner(tmp_path, *MIXED)
    assert rc == 1
    top, _, rest = md.partition('## この成果物の外')
    assert 'F-1' in top and 'F-2' not in top and 'F-3' not in top and 'F-4' not in top
    lines = top.split('\n')
    at = next(i for i, l in enumerate(lines) if 'F-1' in l)
    first = next(l for l in lines[at + 1:] if l.strip())
    assert first.startswith('出荷を止める: はい') and '重大度: P0' in first, first


def test_the_non_blocking_items_are_one_block_grouped_by_fix_in_and_nobody_is_asked(tmp_path):
    rc, md, js, err = owner(tmp_path, *MIXED)
    _, _, rest = md.partition('## この成果物の外')
    assert not [l for l in rest.split('\n') if l.startswith('## ')], 'one block, not several sections'
    for group in ('page', 'site-config', 'product', 'legal'):
        assert f'### {group}' in rest, group
    assert rest.index('### page') < rest.index('### site-config') < rest.index('### product') < rest.index('### legal')
    assert 'F-3' in rest.split('### product')[1].split('###')[0] and 'F-4' in rest.split('### site-config')[1].split('###')[0]
    assert '聞かない' in md and '？' not in rest and '?' not in rest


def test_no_blocking_finding_means_no_question_section_at_all(tmp_path):
    rc, md, js, err = owner(tmp_path, *MIXED[1:])
    assert rc == 0
    assert '出荷を止めるもの' in md and '無し' in md
    assert 'F-2' in md.partition('## この成果物の外')[2]


def test_a_recorded_blocking_finding_is_shown_as_the_owners_decision_not_as_a_question(tmp_path):
    rc, md, js, err = owner(tmp_path, finding('F-1'), dispositions=[disp('F-1', reason='オーナーの判断で出す')])
    assert rc == 0
    assert 'オーナーの判断で出す' in md and md.count('出荷を止める: はい') == 0


def test_the_json_carries_the_same_classification(tmp_path):
    rc, md, js, err = owner(tmp_path, *MIXED)
    assert [f['id'] for f in js['open']] == ['F-1'] and js['recorded'] == [] and js['late'] == []
    assert {k: [f['id'] for f in v] for k, v in js['non_blocking_by_fix_in'].items()} == {'page': ['F-2'], 'site-config': ['F-4'], 'product': ['F-3'], 'legal': ['F-5']}


# ================================================================ the red reaches the ledger and the kit

def test_the_gate_reads_exit_1_of_the_audit_as_red_not_as_unmeasured():
    runs = {'external-audit': {'exit_code': 1, 'page_sha256': 'x'}}
    g = mod_eval('required_runs.mjs', f'M.gateOf(["external-audit"], {json.dumps(runs)}, "x")')
    assert g['failed'] == ['external-audit'] and g['unmeasured'] == [] and g['status'] == 'failed'


def test_the_ledger_blocks_judging_while_a_blocking_finding_has_no_record(pw_dir, work, tmp_path):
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


# ================================================================ the audit skill tells the auditor the format; the docs fix the order

def audit_format_text():
    return (AUDIT_SKILL / 'SKILL.md').read_text(encoding='utf-8') + '\n' + (AUDIT_SKILL / 'references' / 'report-format.md').read_text(encoding='utf-8')


def test_the_audit_skill_asks_for_the_two_fields_the_page_hash_and_the_rule_and_quote_on_every_finding():
    text = audit_format_text()
    for needle in ('- Id:', '- Blocks-ship:', '- Fix-in:', '- Rule:', '- Quote:', 'page_sha256', 'Mode: route'):
        assert needle in text, needle
    for value in ('page', 'site-config', 'product', 'legal'):
        assert value in text


def test_the_audit_skill_defines_both_fields_with_criteria():
    ref = (AUDIT_SKILL / 'references' / 'report-format.md').read_text(encoding='utf-8')
    assert '\n## Blocks-ship' in ref and '\n## Fix-in' in ref
    for needle in ('P0', 'P1', 'silently'):
        assert needle in ref


def test_the_docs_put_the_audit_and_its_records_before_a_judging_round():
    playbook = (SKILL / 'playbooks' / 'persuade.md').read_text(encoding='utf-8')
    judging = (SKILL / 'references' / 'judging.md').read_text(encoding='utf-8')
    check = (SKILL / 'references' / 'outline-check.md').read_text(encoding='utf-8')
    assert 'audit-dispositions.json' in check and 'accepted' in check and 'deferred' in check
    assert 'audit-dispositions.json' in judging
    assert playbook.index('- **外の基準の監査**') < playbook.index('- **審査員**'), 'the audit comes before the judges in step 8'
