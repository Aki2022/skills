"""audit-report never skips a finding silently: annotated tags are read, and anything it cannot place stops the run as not-run.

Observed (a real run, generic description): in a later external audit the auditor wrote continuing findings as
`### [P3・継続] …` and `### [P2・継続（オーナーの判断で保留）] …`. The parser accepted only a bare `### [P0〜P3]`, so those two
findings were not counted, their field lines (`- Id:` and the rest) were swallowed by the finding above them, and the
audit-dispositions gate asked about one finding instead of three. Nothing said so: the result was wrong and quiet.

Now (1) a priority tag may carry any annotation inside the brackets, and (2) a field line (`- Id:`, `- Blocks-ship:`, `- Fix-in:`,
`- Rule:`, `- Quote:`) that is not under a parsed finding heading, or a `### [` heading that does not parse, stops audit-report with
exit 2 (not run), naming the line number and the heading the line sits under. All fixtures are invented and generic.
"""
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, SKILL, mod_eval, node  # noqa: E402
from test_round9_audit_dispositions import PAGE, RULE, SHA, audit, disp, finding, report, setup  # noqa: F401,E402

RUNS = SCRIPTS / 'required_runs.mjs'


def quote_of(id_):
    return f'引用 {id_} の文'


def block(heading, id_, blocks='yes'):
    """A finding block whose heading line is written exactly as given (so any shape can be tried). Blocking unless told otherwise."""
    return (f'{heading}\n- Id: {id_}\n- Blocks-ship: {blocks}\n- Fix-in: page\n- Category: Compliance\n- Rule: {RULE}\n- Quote: {quote_of(id_)}\n'
            '- Evidence: hero の見出し\n- Impact: 誤認のおそれ\n- Recommendation: 言い方を弱める\n- Verification: 文を読み直す\n')


def rec(id_, title, state='accepted', reason='オーナーの判断'):
    return disp(id_, title, state, reason, rule=RULE, quote=quote_of(id_))


def parse(text):
    return mod_eval('required_runs.mjs', f'M.parseFindings({json.dumps(text)})')


def parse_error(text):
    """The message parseFindings throws for this report ('' if it does not throw)."""
    code = (f'import * as M from {json.dumps((SCRIPTS / "required_runs.mjs").as_uri())}; '
            f'try {{ M.parseFindings({json.dumps(text)}); console.log(""); }} catch (e) {{ console.log(e.message); }}')
    rc, out, err = node('--input-type=module', '-e', code)
    assert rc == 0, err
    return out.strip()


def line_of(rep_path, needle):
    for n, line in enumerate(Path(rep_path).read_text(encoding='utf-8').split('\n'), 1):
        if needle in line:
            return n
    raise AssertionError(needle)


# The exact shapes of the real run: one bare tag, then the two annotated ones, every one a page-text finding.
REAL_RUN = (
    block('### [P2] 効果を言い切っている', 'F-1'),
    block('### [P3・継続] 語尾が強い', 'F-2'),
    block('### [P2・継続（オーナーの判断で保留）] 実績の数字に根拠が無い', 'F-3'),
)


# ================================================================ (1) the real run: three page-text findings, all three counted

def test_the_real_run_shapes_count_all_three_findings_not_one(tmp_path):
    rep, page = setup(tmp_path, *REAL_RUN)
    rc, out, err = audit(rep, page)
    assert rc == 1, err
    assert 'F-1' in err and 'F-2' in err and 'F-3' in err and '3 件' in err, err


def test_the_real_run_shapes_with_only_the_bare_one_recorded_still_ask_about_the_other_two(tmp_path):
    rep, page = setup(tmp_path, *REAL_RUN, dispositions=[rec('F-1', '効果を言い切っている')])
    rc, out, err = audit(rep, page)
    assert rc == 1 and 'F-2' in err and 'F-3' in err and 'F-1' not in err and '2 件' in err, err


def test_the_real_run_shapes_all_recorded_pass(tmp_path):
    rep, page = setup(tmp_path, *REAL_RUN, dispositions=[
        rec('F-1', '効果を言い切っている'), rec('F-2', '語尾が強い', 'deferred', 'オーナーの判断で保留'), rec('F-3', '実績の数字に根拠が無い', 'deferred', 'オーナーの判断で保留')])
    rc, out, err = audit(rep, page)
    assert rc == 0, err


def test_the_annotation_is_not_part_of_the_title(tmp_path):
    f = parse(report(block('### [P3・継続] 語尾が強い', 'F-2')))
    assert f[0]['title'] == '語尾が強い'
    rep, page = setup(tmp_path, block('### [P3・継続] 語尾が強い', 'F-2'), dispositions=[rec('F-2', '語尾が強い')])
    assert audit(rep, page)[0] == 0


def test_a_record_is_matched_by_content_so_the_annotation_or_the_title_does_not_matter(tmp_path):
    rep, page = setup(tmp_path, block('### [P3・継続] 語尾が強い', 'F-2'), dispositions=[rec('F-2', '継続 まったく別の題')])
    assert audit(rep, page)[0] == 0


# ================================================================ (1) every annotation shape is read

TAGS = [
    ('[P2]', 'P2', ''),
    ('[P3・継続]', 'P3', ''),
    ('[P2・継続（オーナーの判断で保留）]', 'P2', ''),
    ('[P2 continuing]', 'P2', ''),
    ('[P2 (deferred by owner)]', 'P2', ''),
    ('[P1　継続]', 'P1', ''),            # ideographic space
    ('[P0-continuing]', 'P0', ''),
    ('[P2：保留]', 'P2', ''),                 # full-width colon
    ('[P2，継続，法務確認待ち]', 'P2', ''),    # full-width commas
    ('［P2］', 'P2', ''),                     # full-width brackets
    ('［P3・継続］', 'P3', ''),
    ('[p2 continuing]', 'P2', ''),            # lower case
    ('[P2]  ', 'P2', ''),                     # spaces after the tag
]


@pytest.mark.parametrize('tag,priority,_', TAGS)
def test_a_priority_tag_with_any_annotation_is_one_finding_with_its_priority(tag, priority, _):
    f = parse(report(block(f'### {tag} 題の文', 'F-1')))
    assert len(f) == 1 and f[0]['priority'] == priority and f[0]['id'] == 'F-1' and f[0]['blocksShip'] == 'yes'
    assert f[0]['title'] == '題の文'


def test_a_title_that_itself_contains_brackets_keeps_them():
    f = parse(report(block('### [P3・継続] [重要] 語尾が強い', 'F-1')))
    assert f[0]['title'] == '[重要] 語尾が強い'


# ================================================================ (2) anything it cannot place stops the run as not-run (exit 2)

def not_run(rep, page, *needles):
    rc, out, err = audit(rep, page)
    assert rc == 2, f'exit {rc}: {err}'
    assert rc not in (0, 1)
    for n in needles:
        assert n in err, (n, err)
    return err


def test_an_id_under_a_heading_that_is_not_a_finding_tag_stops_the_run_naming_line_and_heading(tmp_path):
    rep, page = setup(tmp_path, block('### [P2] 効果を言い切っている', 'F-1'), block('### 優先度 高：語尾が強い', 'F-2'))
    err = not_run(rep, page, f'行 {line_of(rep, "- Id: F-2")}', '### 優先度 高：語尾が強い', f'行 {line_of(rep, "### 優先度")}')
    assert 'Id' in err


def test_a_field_line_under_an_unreadable_tag_stops_the_run(tmp_path):
    rep, page = setup(tmp_path, block('### [P2] 効果を言い切っている', 'F-1'), block('### [緊急] 語尾が強い', 'F-2'))
    not_run(rep, page, f'行 {line_of(rep, "### [緊急]")}', '### [緊急] 語尾が強い')


BAD_HEADINGS = ['### [P4] 語尾が強い', '### [P12] 語尾が強い', '### [P2x] 語尾が強い', '### [] 語尾が強い', '### [緊急] 語尾が強い', '### [P] 語尾が強い', '### [ P2 ] 語尾が強い']


@pytest.mark.parametrize('heading', BAD_HEADINGS)
def test_a_heading_that_starts_with_a_bracket_but_does_not_parse_stops_the_run_even_with_no_fields_under_it(heading):
    text = report(block('### [P2] 効果を言い切っている', 'F-1', 'no'), f'{heading}\n本文だけで、Id も Blocks-ship も無い\n')
    err = parse_error(text)
    assert heading in err and '行 ' in err, (heading, err)


def test_an_id_before_any_heading_in_the_findings_section_stops_the_run(tmp_path):
    rep = tmp_path / 'audit.md'
    page = tmp_path / 'index.html'
    page.write_text(PAGE, encoding='utf-8')
    rep.write_text(f'# Website Audit Report\n\n## Summary\n- Target: index.html (page_sha256: {SHA})\n\n## Findings\n- Id: F-1\n- Blocks-ship: yes\n', encoding='utf-8')
    not_run(rep, page, f'行 {line_of(rep, "- Id: F-1")}', '## Findings')


def test_a_finding_after_the_findings_section_ended_is_not_dropped_quietly(tmp_path):
    rep = tmp_path / 'audit.md'
    page = tmp_path / 'index.html'
    page.write_text(PAGE, encoding='utf-8')
    rep.write_text(report(block('### [P2] 効果を言い切っている', 'F-1')).replace(
        '## Positive Notes', '## More issues\n' + block('### [P2] 語尾が強い', 'F-2') + '\n## Positive Notes'), encoding='utf-8')
    not_run(rep, page, f'行 {line_of(rep, "- Id: F-2")}', '## More issues')


def test_findings_with_no_findings_heading_at_all_are_not_dropped_quietly(tmp_path):
    rep = tmp_path / 'audit.md'
    page = tmp_path / 'index.html'
    page.write_text(PAGE, encoding='utf-8')
    rep.write_text(f'# Website Audit Report\n\n## Summary\n- Target: index.html (page_sha256: {SHA})\n\n## Issues\n' + block('### [P2] 効果を言い切っている', 'F-1'), encoding='utf-8')
    not_run(rep, page, f'行 {line_of(rep, "- Id: F-1")}', '## Issues')


def test_the_stop_cannot_be_covered_by_records_for_the_findings_that_were_read(tmp_path):
    rep, page = setup(tmp_path, block('### [P2] 効果を言い切っている', 'F-1'), block('### 優先度 高：語尾が強い', 'F-2'), dispositions=[rec('F-1', '効果を言い切っている'), rec('F-2', '語尾が強い')])
    not_run(rep, page, '優先度 高')


def test_every_misplaced_line_is_listed_not_only_the_first(tmp_path):
    rep, page = setup(tmp_path, block('### 優先度 高：語尾が強い', 'F-1'), block('### [緊急] 実績', 'F-2'))
    err = not_run(rep, page)
    assert err.count('行 ') >= 3 and '優先度 高' in err and '[緊急]' in err, err


def test_a_report_the_parser_reads_fully_is_not_stopped(tmp_path):
    rep, page = setup(tmp_path, block('### [P1] ヘッダーの構造', 'F-1'), block('### [P3・継続] 語尾が強い', 'F-2', 'no'), dispositions=[rec('F-1', 'ヘッダーの構造')])
    rc, out, err = audit(rep, page)
    assert rc == 0, err


def test_sub_headings_inside_a_finding_do_not_orphan_its_fields(tmp_path):
    text = block('### [P2] 効果を言い切っている', 'F-1').replace('- Id: F-1', '#### 補足\n- Id: F-1')
    f = parse(report(text))
    assert len(f) == 1 and f[0]['id'] == 'F-1'


def test_a_field_bullet_in_another_section_is_not_ignored(tmp_path):
    # the gate reads only the field lines, so such a line anywhere outside a parsed finding may be a lost finding: stop, do not guess
    rep = tmp_path / 'audit.md'
    page = tmp_path / 'index.html'
    page.write_text(PAGE, encoding='utf-8')
    rep.write_text(report(block('### [P2] 効果を言い切っている', 'F-1', 'no')).replace('- なし', '- Blocks-ship: yes'), encoding='utf-8')
    not_run(rep, page, '## Positive Notes', f'行 {line_of(rep, "- Blocks-ship: yes")}')


# ================================================================ the auditor is told the format

def test_the_audit_skill_tells_the_auditor_to_keep_the_tag_bare_and_to_put_the_status_in_the_title_or_a_field():
    text = (SKILL.parent / 'own-website-audit' / 'SKILL.md').read_text(encoding='utf-8') + (SKILL.parent / 'own-website-audit' / 'references' / 'report-format.md').read_text(encoding='utf-8')
    assert '`[P2]`' in text and 'bare' in text and 'continuing' in text and 'deferred by owner' in text
    assert 'title or Evidence' in text, 'the status goes in a field that already exists: no new required field'
    assert text.count('- Id:') == 1 and text.count('- Scope:') == 0, 'Scope is gone: Fix-in says where the fix lives'


def test_the_reference_for_the_gate_says_the_unreadable_lines_stop_the_run():
    text = (SKILL / 'references' / 'outline-check.md').read_text(encoding='utf-8')
    assert '[P3・継続]' in text and 'exit 2' in text
