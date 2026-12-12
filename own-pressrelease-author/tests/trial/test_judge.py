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
    qa = '\n'.join(f'{n}. Q: 質問{n}\n   A: 回答\n   根拠: {"⑨" if n == 3 else "①"}\n   判定: ○\n' for n in range(1, 6))
    assert judge().judge_qa(qa)


def test_qa_accepts_rating_in_answer_line():
    qa = '\n'.join(f'{n}. Q: 質問{n}\n   A: ○ 回答 根拠: ①\n' for n in range(1, 6))
    assert judge().judge_qa(qa) == []
