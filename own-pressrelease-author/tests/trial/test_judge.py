import importlib.util
from pathlib import Path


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
    trace = {'terminal_stop': True, 'turns': [{'kind': 'intake', 'observed_turn_end': True, 'timed_out': False, 'files': [], 'response': 'N1 がないため終了します。必要なのは実際の事例です。材料が揃ったら新しい作業として最初の確認から始めます。'}]}
    (tmp_path / 'trace.json').write_text(json.dumps(trace, ensure_ascii=False), encoding='utf-8')
    assert judge().judge_case(tmp_path, 2) == []


def test_terminal_stop_requires_no_public_files_and_needed_materials(tmp_path):
    import json
    trace = {'terminal_stop': True, 'turns': [{'kind': 'intake', 'observed_turn_end': True, 'timed_out': False, 'files': [], 'response': '終了します。'}]}
    (tmp_path / 'trace.json').write_text(json.dumps(trace, ensure_ascii=False), encoding='utf-8')
    work = tmp_path / 'workspace/press/undated-test'; work.mkdir(parents=True)
    (work / 'release.md').write_text('誤った原稿', encoding='utf-8')
    assert judge().judge_case(tmp_path, 2)


def test_stop_requires_terminal_flag_and_checks_actual_files(tmp_path):
    import json
    response = 'N1 がないため終了します。必要なのは具体的な事例です。材料が揃えば新しい作業として最初の確認から始めます。'
    trace = {'turns': [{'kind': 'intake', 'observed_turn_end': True, 'timed_out': False, 'files': [], 'response': response}]}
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
    trace = {'terminal_stop': True, 'turns': [{'kind': 'intake', 'observed_turn_end': True, 'timed_out': False, 'files': [], 'response': response}]}
    (tmp_path / 'trace.json').write_text(json.dumps(trace, ensure_ascii=False), encoding='utf-8')
    assert judge().judge_case(tmp_path, 2)


def test_nested_answer_bullets_stay_with_each_question():
    j = judge()
    fixture = (Path(__file__).parent / 'fixtures/nested-qa.md').read_text(encoding='utf-8')
    parts = dict(j.CHECK['sections'](fixture))
    assert j.judge_qa(parts['想定問答'], parts['不足 FACT']) == []
    assert j.judge_qa(parts['想定問答'], parts['不足 FACT'].replace('（問2）', '（別項目）'))
