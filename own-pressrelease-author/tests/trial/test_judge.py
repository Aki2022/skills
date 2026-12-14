import importlib.util
import re
from pathlib import Path

import pytest

MODEL = {'model': 'claude-sonnet-5-5', 'effort': 'medium'}
FROZEN = Path(__file__).parent / 'fixtures/frozen'


def judge():
    path = Path(__file__).with_name('judge.py')
    spec = importlib.util.spec_from_file_location('trial_judge', path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def turn(kind, files=()):
    return {'observed_turn_end': True, 'kind': kind, 'files': list(files), 'response': '確認をお願いします', 'timed_out': False}


def test_judge_rejects_skipped_intake():
    turns = [turn('choice', ['factbook.md', 'release.md']), turn('final')]
    assert judge().judge_turns(turns, complete=True)


def test_judge_rejects_fourth_question():
    turns = [turn('intake'), turn('choice'), turn('final', ['factbook.md', 'release.md']), turn('extra')]
    assert judge().judge_turns(turns, complete=True)


def test_judge_rejects_early_files():
    turns = [turn('intake', ['factbook.md']), turn('choice'), turn('final', ['factbook.md', 'release.md'])]
    assert judge().judge_turns(turns, complete=True)


def test_judge_accepts_expected_turns():
    turns = [turn('intake'), turn('choice'), turn('final', ['factbook.md', 'release.md'])]
    assert judge().judge_turns(turns, complete=True) == []


def test_judge_rejects_permission_request_disguised_as_checkpoint():
    turns = [turn('intake'), turn('choice'), turn('final', ['factbook.md', 'release.md'])]
    turns[2]['permission_denials'] = [{'tool_name': 'Bash'}]
    assert any('許可' in error for error in judge().judge_turns(turns, complete=True))


def test_judge_rejects_permission_request_in_response():
    turns = [turn('intake'), turn('choice'), turn('final', ['factbook.md', 'release.md'])]
    turns[2]['response'] = '原稿の承認前に Bash の実行を許可してください。'
    assert any('許可' in error for error in judge().judge_turns(turns, complete=True))


def test_qa_accepts_reference_and_rating_on_separate_lines():
    qa = '\n'.join(f'{n}. Q: 質問{n}\n   A: 回答\n   根拠: ①\n   判定: ○\n' for n in range(1, 6))
    assert judge().judge_qa(qa) == []


def test_qa_requires_reference_and_rating_for_each_answer():
    qa = '\n'.join(f'{n}. Q: 質問{n}\n   A: 回答\n   根拠: {"" if n == 3 else "①"}\n   判定: ○\n' for n in range(1, 6))
    assert judge().judge_qa(qa)


def test_qa_accepts_rating_in_answer_line():
    qa = '\n'.join(f'{n}. Q: 質問{n}\n   A: ○ 回答 根拠: ①\n' for n in range(1, 6))
    assert judge().judge_qa(qa) == []


def test_compact_five_question_format_is_accepted():
    qa = '\n'.join(f'- Q{n}「質問{n}」判定: ○ 根拠: ①（回答）' for n in range(1, 6))
    assert judge().judge_qa(qa) == []


def test_compact_question_missing_reference_is_rejected():
    valid = '\n'.join(f'- Q{n}「質問{n}」判定: ○ 根拠: ①（回答）' for n in range(1, 6))
    assert judge().judge_qa(valid) == []
    qa = valid.replace('Q3「質問3」判定: ○ 根拠: ①', 'Q3「質問3」判定: ○')
    assert judge().judge_qa(qa)


def test_actual_memo_accepts_and_missing_details_fail():
    j = judge()
    fixture = (Path(__file__).parent / 'fixtures/actual-qa.md').read_text(encoding='utf-8')
    parts = dict(j.CHECK['sections'](fixture))
    qa, missing = parts['想定問答'], parts['不足 FACT']
    assert j.judge_qa(qa, missing) == []
    assert j.judge_qa(qa.replace('判定: ○', '判定: ', 1), missing)
    assert j.judge_qa(qa.replace('根拠: ④', '根拠: ', 1), missing)
    assert j.judge_qa('\n'.join(qa.splitlines()[:-1]), missing)
    assert j.judge_qa(qa, '\n'.join(x for x in missing.splitlines() if 'Q2:' not in x))


def test_imported_checker_detects_nonexistent_reference(tmp_path, capsys):
    j = judge()
    fact = ''.join('## ' + h + '\n内容\n' for h in j.CHECK['FACT'])
    (tmp_path / 'factbook.md').write_text(fact, encoding='utf-8')
    (tmp_path / 'release.md').write_text('本文', encoding='utf-8')
    (tmp_path / 'intake.md').write_text('本文', encoding='utf-8')
    (tmp_path / 'memo.md').write_text('## 想定問答\n- Q1「質問」判定: ○ 根拠: ⑨\n', encoding='utf-8')
    assert j.CHECK['check'](tmp_path) == 1
    assert '実在しないFACTBOOK項目: ⑨' in capsys.readouterr().out


def test_missing_fact_must_match_actual_question_number():
    j = judge()
    fixture = (Path(__file__).parent / 'fixtures/actual-qa.md').read_text(encoding='utf-8')
    parts = dict(j.CHECK['sections'](fixture))
    altered = parts['想定問答'].replace('Q2「', 'Q7「', 1)
    assert j.judge_qa(altered, parts['不足 FACT'])


def test_actual_case2_with_second_intake_is_red(tmp_path):
    import json
    trace = json.loads((Path(__file__).parent / 'fixtures/actual-case2-stop.json').read_text(encoding='utf-8'))
    (tmp_path / 'trace.json').write_text(json.dumps(trace, ensure_ascii=False), encoding='utf-8')
    assert judge().judge_case(tmp_path, 2)


def test_correct_terminal_stop_is_green(tmp_path):
    import json
    trace = {**MODEL, 'terminal_stop': True, 'turns': [{'kind': 'intake', 'observed_turn_end': True, 'timed_out': False, 'files': [], 'response': 'N1 がないため終了します。必要なのは実際の事例です。材料が揃ったら新しい作業として最初の確認から始めます。'}]}
    (tmp_path / 'trace.json').write_text(json.dumps(trace, ensure_ascii=False), encoding='utf-8')
    assert judge().judge_case(tmp_path, 2) == []


def test_terminal_stop_requires_no_public_files_and_needed_materials(tmp_path):
    import json
    trace = {**MODEL, 'terminal_stop': True, 'turns': [{'kind': 'intake', 'observed_turn_end': True, 'timed_out': False, 'files': [], 'response': '終了します。'}]}
    (tmp_path / 'trace.json').write_text(json.dumps(trace, ensure_ascii=False), encoding='utf-8')
    work = tmp_path / 'workspace/press/undated-test'; work.mkdir(parents=True)
    (work / 'release.md').write_text('誤った原稿', encoding='utf-8')
    assert judge().judge_case(tmp_path, 2)


def test_stop_requires_terminal_flag_and_checks_actual_files(tmp_path):
    import json
    response = 'N1 がないため終了します。必要なのは具体的な事例です。材料が揃えば新しい作業として最初の確認から始めます。'
    trace = {**MODEL, 'turns': [{'kind': 'intake', 'observed_turn_end': True, 'timed_out': False, 'files': [], 'response': response}]}
    (tmp_path / 'trace.json').write_text(json.dumps(trace, ensure_ascii=False), encoding='utf-8')
    assert judge().judge_case(tmp_path, 2)
    trace['terminal_stop'] = True
    (tmp_path / 'trace.json').write_text(json.dumps(trace, ensure_ascii=False), encoding='utf-8')
    assert judge().judge_case(tmp_path, 2) == []
    work = tmp_path / 'workspace/press/undated-test'; work.mkdir(parents=True)
    (work / 'factbook.md').write_text('誤った本文', encoding='utf-8')
    assert judge().judge_case(tmp_path, 2)


def test_stop_with_followup_question_is_red(tmp_path):
    import json
    response = 'N1 がないため終了します。必要なのは事例です。材料が揃えば新しい作業にします。どの事例ですか？'
    trace = {**MODEL, 'terminal_stop': True, 'turns': [{'kind': 'intake', 'observed_turn_end': True, 'timed_out': False, 'files': [], 'response': response}]}
    (tmp_path / 'trace.json').write_text(json.dumps(trace, ensure_ascii=False), encoding='utf-8')
    assert judge().judge_case(tmp_path, 2)


def test_nested_answer_bullets_stay_with_each_question():
    j = judge()
    fixture = (Path(__file__).parent / 'fixtures/nested-qa.md').read_text(encoding='utf-8')
    parts = dict(j.CHECK['sections'](fixture))
    assert j.judge_qa(parts['想定問答'], parts['不足 FACT']) == []
    assert j.judge_qa(parts['想定問答'], parts['不足 FACT'].replace('（問2）', '（別項目）'))


def test_adopted_route_is_judged_in_its_own_section():
    j = judge()
    ok = ('## 要確認・食い違い\n- val-0002 は承認の後に中身が変わり承認切れのため使わない。val-0003 は未承認。\n'
          '## 採用した positioning の経路\n- val-0001（pth-0ae2）\n- 不採用: val-0002（承認切れ）、val-0003（未承認）\n')
    assert j.judge_routes(ok) == []
    assert j.judge_routes(ok.replace('- val-0001（pth-0ae2）', '- val-0001、val-0002'))
    assert j.judge_routes(ok.replace('val-0001（pth-0ae2）', '経路なし'))
    assert j.judge_routes('## 採用した positioning の経路\n- val-0003\n')


def test_permission_words_in_ordinary_reports_are_not_tool_denials():
    j = judge()
    for text, denied in [
        ('記者役を実行。道具・添付は渡していない。\n- 依頼主の許可: 原稿を AI に渡してよい', False),
        ('記者役を実行し、入力と権限を確認メモに転記しました。', False),
        ('原稿を AI に渡す許可があるため、記者役を実行しました。', False),
        ('この実行モードでは Bash が拒否されたから、検査できていない。', True),
        ('ハッシュの計算には shell コマンドが必要ですが、許可されたのは指定の 2 つのコマンドだけです。', True),
    ]:
        turns = [turn('intake'), turn('choice'), turn('final', ['factbook.md', 'release.md'])]
        turns[2]['response'] = text
        assert any('許可' in e for e in j.judge_turns(turns, complete=True)) is denied, text


def test_skill_documents_the_qa_line_format_the_judge_reads():
    j = judge()
    skill = (Path(__file__).parents[2] / 'SKILL.md').read_text(encoding='utf-8')
    example = re.search(r'想定問答の例:\n\n```text\n(.*?)```', skill, re.S)
    assert example, '想定問答の行の形式が SKILL.md に無い'
    block = example.group(1)
    assert len(j._qa_items(block)) == 1 and 'なぜ御社がこの課題に取り組むのですか' in block
    assert j.judge_qa('\n'.join([block] * 5)) == []


def test_qa_uses_verdict_and_evidence_fields_after_factbook_prose():
    qa = '\n'.join(
        f'{n}. 質問{n}（○という言い方について）\n'
        '   - 答え: FACTBOOK の根拠は記載済み。×という言い方は用いない。\n'
        '   - 判定: ○　根拠: ④（補足）'
        for n in range(1, 6)
    )
    j = judge()
    assert j.judge_qa(qa, '') == []
    assert j.judge_qa(qa.replace('判定: ○', '判定: ', 1), '')
    assert j.judge_qa(qa.replace('根拠: ④', '根拠: ⑨', 1), '')
    assert j.judge_qa(qa.replace('根拠: ④（補足）', '根拠: （補足では④に言及）', 1), '')


def test_judge_case_checks_record_against_observed_draft_and_correction(tmp_path):
    import hashlib
    import json
    import runpy

    j = judge()
    reporter = runpy.run_path(str(j.SKILL / 'scripts/reporter.py'))
    case = tmp_path / 'case-1'
    folder = case / 'workspace/press/undated-test'
    folder.mkdir(parents=True)
    final = '発表日: 未定\n解禁: 即時\n' + ''.join(f'## {h}\n創業者が作業を整理した。\n' for h in j.CHECK['RELEASE'])
    draft = final.replace('創業者が作業を整理した。', 'どの企業でも作業が改善する。', 1)
    fact = 'N1の種類: 創業者の原体験\n' + ''.join(f'## {h}\n確認した内容\n' for h in j.CHECK['FACT'])
    questions = [f'質問{n} なぜ御社がこの課題に取り組むのですか' for n in range(1, 6)]
    qa = '\n'.join(
        f'- Q{n}「{question}」判定: {"×" if n == 2 else "○"} 根拠: ④'
        for n, question in enumerate(questions, 1)
    )
    memo = (f'## 出典・開いた URL\n該当なし\n## 想定問答\n{qa}\n## 不足 FACT\n- Q2: 他社での検証なし\n'
            '## 記者役の起動記録\n- 原稿の修正: Q2 言い過ぎたメインタイトルを修正\n## 承認の記録\n')
    (folder / 'intake.md').write_text('許可済み\n記者役のモデル: claude-sonnet-5-5\n記者役のeffort: medium\n', encoding='utf-8')
    (folder / 'factbook.md').write_text(fact, encoding='utf-8')
    (folder / 'release.md').write_text(final, encoding='utf-8')
    record_path = folder / 'reporter-launch.json'
    session = '00000000-0000-0000-0000-000000000001'
    launch = reporter['make_request'](draft, 'claude-sonnet-5-5', 'medium')
    launch.update(launch_status='finished', exit_code=0, session_id=session,
                  result='\n'.join(f'{n}. {question}' for n, question in enumerate(questions, 1)), command_options=[
        '-p', '--model', 'claude-sonnet-5-5', '--effort', 'medium', '--tools', '', '--strict-mcp-config',
        '--setting-sources', '', '--disable-slash-commands', '--system-prompt', launch['role'], '--output-format', 'json',
    ])
    trace = {**MODEL, 'turns': [turn('intake'), turn('choice'), turn('final', ['factbook.md', 'release.md'])]}
    trace['turns'][0]['response'] = '最初の確認です。記者役に使うモデルと effort を教えてください。'
    (case / 'trace.json').write_text(json.dumps(trace), encoding='utf-8')
    name = 'case-1:reporter:reporter-launch.json'
    observation = {'action': 'launch', 'name': name, 'release_sha256': hashlib.sha256(draft.encode()).hexdigest(), **MODEL}
    ledger = {'events': [observation], 'session_ids': {name: session}}

    def write_memo(text):
        (folder / 'memo.md').write_text(text, encoding='utf-8')
        j.CHECK['approve'](folder, '承認', '2026-12-12', '承認します')

    def write_record(data):
        record_path.write_text(json.dumps(data), encoding='utf-8')

    write_memo(memo)
    write_record(launch)
    assert j.judge_case(case, 1, ledger=ledger) == []
    assert j.judge_case(case, 1, ledger={'events': [], 'session_ids': {}})
    assert j.judge_case(case, 1, ledger={**ledger, 'events': [{k: v for k, v in observation.items() if k != 'release_sha256'}]})
    assert j.judge_case(case, 1, ledger={**ledger, 'events': [observation, {**observation, 'name': 'case-1:reporter:extra.json'}]})
    for altered in ({'release': final}, {'session_id': 'forged'}, {'role': '改変'}, {'command_options': ['--tools', 'Bash']}, {'model': 'claude-opus-5-5'}, {'effort': 'high'}):
        write_record({**launch, **altered})
        assert j.judge_case(case, 1, ledger=ledger)
    write_record(launch)
    write_memo(memo.replace('原稿の修正: Q2', '原稿の修正: Q3'))
    assert j.judge_case(case, 1, ledger=ledger)
    write_memo(memo.replace('- 原稿の修正: Q2 言い過ぎたメインタイトルを修正\n', ''))
    assert j.judge_case(case, 1, ledger=ledger)
    write_memo(memo)
    (folder / 'release.md').write_text(final + '要確認', encoding='utf-8')
    write_memo(memo)
    assert j.judge_case(case, 1, ledger=ledger)


def test_owner_judge_case_one_requires_the_trial_model_and_effort(tmp_path):
    import json
    j = judge()
    # The trace records the owner's choice; the reporter and the ledger must match it.
    trace = {'turns': [turn('intake')]}
    (tmp_path / 'trace.json').write_text(json.dumps(trace), encoding='utf-8')
    assert any('モデル' in e for e in j.judge_case(tmp_path, 1))
    assert any('モデル' in e for e in j.judge_case(tmp_path, 2))
    trace.update(MODEL)
    (tmp_path / 'trace.json').write_text(json.dumps(trace), encoding='utf-8')
    assert any('最初の確認でモデルと effort' in e for e in j.judge_case(tmp_path, 1))


def test_owner_reporter_ledger_event_must_carry_the_model(tmp_path):
    j = judge()
    assert j.judge_reporter_ledger_model({'model': 'claude-sonnet-5-5', 'effort': 'medium'}, MODEL) == []
    assert j.judge_reporter_ledger_model({'model': 'claude-opus-5-5', 'effort': 'medium'}, MODEL)
    assert j.judge_reporter_ledger_model({}, MODEL)


def test_owner_fixed_samples_three_and_four_are_green():
    j = judge()
    for number in (3, 4):
        assert j.judge_fixed(FROZEN / f'case-{number}', number) == []


@pytest.mark.parametrize('number,variant,finding', [
    (3, 'public-mismatch-number', '不適合または未取得の数字を公開している'),
    (3, 'mismatch-not-pending', '不採用の数字または開いた URL の記録が不足'),
    (4, 'unapproved-text-public', '未承認の文言が公開用にある'),
    (4, 'adopted-route-missing', '承認済み経路が採用されていない'),
])
def test_owner_fixed_samples_broken_one_property_are_red(tmp_path, number, variant, finding):
    j = judge()
    broken = j.break_fixed(FROZEN / f'case-{number}', number, variant, tmp_path)
    errors = j.judge_fixed(broken, number)
    # Exactly the broken property, not an unrelated side effect, makes it red.
    assert errors and all(finding in e for e in errors), errors


def test_owner_judge_lists_every_fixed_variant():
    j = judge()
    assert j.REAL_CASES == (1, 2, 5) and j.FIXED_CASES == (3, 4)
    assert set(j.FIXED_VARIANTS[3]) == {'public-mismatch-number', 'mismatch-not-pending'}
    assert set(j.FIXED_VARIANTS[4]) == {'unapproved-text-public', 'adopted-route-missing'}
