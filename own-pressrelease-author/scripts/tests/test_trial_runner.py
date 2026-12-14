import importlib.util
import json
from pathlib import Path
from types import SimpleNamespace

import pytest

TRIAL = Path(__file__).resolve().parents[2] / 'tests' / 'trial'
MODEL = {'model': 'claude-sonnet-5-5', 'effort': 'medium'}


def load(monkeypatch):
    monkeypatch.syspath_prepend(str(TRIAL))
    spec = importlib.util.spec_from_file_location('run_trial', TRIAL / 'run_trial.py')
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    # Never reach a real AI from a unit test, even while a test is red: each test that
    # needs a launch installs its own fake after this.
    def forbid(*args, **kwargs):
        raise AssertionError('unit test tried to start a real process')
    monkeypatch.setattr(module.subprocess, 'run', forbid)
    return module


def test_answers_follow_observed_turns_and_usage(monkeypatch, tmp_path):
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'OUTPUT', tmp_path / 'output')
    responses = iter(['発表とN1について確認させてください', 'テーマの候補を3案にしました。案1・案2・案3 から選んでください', 'FACTBOOK と原稿をご確認の上、承認してください', '承認を記録しました'])
    prompts = []
    monkeypatch.setattr(m, 'read_usage_log', lambda _: len(prompts) * 3)
    def fake(command, *, input, cwd, env, text, capture_output, timeout):
        prompts.append(input)
        if len(prompts) == 3:
            folder = tmp_path / 'output/case-1/workspace/press/undated-test'
            folder.mkdir(parents=True)
            for name in ('factbook.md', 'release.md'): (folder / name).write_text('test')
        assert Path(env['PRESSRELEASE_TRIAL_LEDGER']).is_file()
        assert 'WebFetch,WebSearch' in command
        assert '--strict-mcp-config' in command and '--system-prompt' in command
        assert f'Write(/{tmp_path / "output/case-1/workspace"}/**)' in command
        assert f'Edit(/{tmp_path / "output/case-1/workspace"}/**)' in command
        assert f'Read(/{tmp_path / "output/case-1/workspace"}/**)' in command
        assert f'Read(/{m.SKILL}/**)' in command
        assert f'Read(/{m.ROOT / "own-positioning-author"}/**)' in command
        assert 'Write' not in command and cwd == m.ROOT
        assert command[command.index('--model') + 1] == 'claude-sonnet-5-5'
        assert command[command.index('--effort') + 1] == 'medium'
        return SimpleNamespace(returncode=0, stderr='', stdout=json.dumps({'result': next(responses), 'session_id': '00000000-0000-0000-0000-000000000001', 'usage': {'input_tokens': 1, 'output_tokens': 2}}))
    monkeypatch.setattr(m.subprocess, 'run', fake)
    m.run_case(1, **MODEL)
    trace = json.loads((m.OUTPUT / 'case-1/trace.json').read_text())
    assert [turn['kind'] for turn in trace['turns']] == ['intake', 'choice', 'final']
    ledger = json.loads((m.OUTPUT / 'ledger.json').read_text())
    assert ledger['runs'] == 1 and ledger['tokens'] == 12
    assert len(prompts) == 4 and '表の最初の案' in prompts[2]
    assert '表の最初の案' not in prompts[0]
    # The CLI permission already includes both subcommands. Verify the trial's
    # instructions also allow the final approval, as the skill requires.
    assert f'{m.SKILL / "scripts/pressrelease-author"} approve <成果物フォルダ>' in prompts[0]
    assert trace['model'] == 'claude-sonnet-5-5' and trace['effort'] == 'medium'
    starts = [e for e in ledger['events'] if e['action'] in ('launch', 'resume')]
    assert len(starts) == 4 and all(e['model'] == 'claude-sonnet-5-5' and e['effort'] == 'medium' for e in starts)
    # The scripted intake answer gives the model and effort; nothing fills them in by default.
    assert 'claude-sonnet-5-5' in prompts[1] and 'medium' in prompts[1] and '{model}' not in prompts[1]
    assert 'claude-sonnet-5-5' not in prompts[0]


def test_classification_does_not_assign_unknown():
    import sys
    sys.path.insert(0, str(TRIAL))
    try:
        spec = importlib.util.spec_from_file_location('run_trial_unknown', TRIAL / 'run_trial.py')
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        assert m.classify('準備しました。') == 'unknown'
    finally:
        sys.path.remove(str(TRIAL))


def test_permission_denial_stops_before_answer(monkeypatch, tmp_path):
    import pytest
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'OUTPUT', tmp_path / 'output')
    monkeypatch.setattr(m, 'read_usage_log', lambda _: 3)
    calls = []
    def fake(command, *, input, cwd, env, text, capture_output, timeout):
        calls.append(input)
        return SimpleNamespace(returncode=0, stderr='', stdout=json.dumps({
            'result': '原稿の承認前に Bash の実行を許可してください。',
            'permission_denials': [{'tool_name': 'Bash'}],
            'session_id': '00000000-0000-0000-0000-000000000001', 'usage': {'input_tokens': 1, 'output_tokens': 2}}))
    monkeypatch.setattr(m.subprocess, 'run', fake)
    with pytest.raises(RuntimeError, match='permission'):
        m.run_case(1, **MODEL)
    trace = json.loads((m.OUTPUT / 'case-1/trace.json').read_text())
    assert len(calls) == 1
    assert trace['turns'][-1]['kind'] == 'runner_error'


def test_permission_request_not_checkpoint(monkeypatch):
    m = load(monkeypatch)
    assert m.classify('原稿の承認前に Bash の実行を許可してください。', [], []) == 'runner_error'


def test_interrupted_launch_marks_usage_unknown(monkeypatch, tmp_path):
    import pytest
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'OUTPUT', tmp_path / 'output')
    def interrupted(*args, **kwargs):
        raise KeyboardInterrupt()
    monkeypatch.setattr(m.subprocess, 'run', interrupted)
    with pytest.raises(RuntimeError, match='usage unknown'):
        m.run_case(1, **MODEL)
    ledger = json.loads((m.OUTPUT / 'ledger.json').read_text())
    assert ledger['unknown_usage'] == ['case-1']


def test_unexpected_checkpoint_never_receives_scripted_answer(monkeypatch, tmp_path):
    import pytest
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'OUTPUT', tmp_path / 'output')
    monkeypatch.setattr(m, 'read_usage_log', lambda _: 3)
    calls = []
    def fake(command, *, input, cwd, env, text, capture_output, timeout):
        calls.append(input)
        return SimpleNamespace(returncode=0, stderr='', stdout=json.dumps({
            'result': '準備しました。', 'session_id': '00000000-0000-0000-0000-000000000001',
            'usage': {'input_tokens': 1}}))
    monkeypatch.setattr(m.subprocess, 'run', fake)
    with pytest.raises(RuntimeError, match='checkpoint'):
        m.run_case(1, **MODEL)
    assert len(calls) == 1


def test_prompt_and_skill_resolve_template_paths(monkeypatch, tmp_path):
    import pytest
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'OUTPUT', tmp_path / 'output')
    seen = []
    def fake(command, *, input, cwd, env, text, capture_output, timeout):
        seen.append(input)
        raise KeyboardInterrupt()
    monkeypatch.setattr(m.subprocess, 'run', fake)
    with pytest.raises(RuntimeError): m.run_case(1, **MODEL)
    skill = (m.SKILL / 'SKILL.md').read_text(encoding='utf-8')
    for name in ('factbook.template.md', 'release.template.md', 'memo.template.md'):
        path = m.SKILL / 'references' / name
        assert path.is_file() and str(path) in seen[0]
        assert name in skill


def test_completion_report_is_not_extra_question(monkeypatch, tmp_path):
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'OUTPUT', tmp_path / 'output')
    responses = iter(['発表とN1について確認させてください', 'テーマの候補を3案にしました。案1・案2・案3 から選んでください', 'FACTBOOK と原稿をご確認の上、承認してください', 'FACTBOOK と原稿の承認を記録しました。再検査は合格です。'])
    calls = []
    monkeypatch.setattr(m, 'read_usage_log', lambda _: len(calls) * 3)
    def fake(command, *, input, cwd, env, text, capture_output, timeout):
        calls.append(input)
        if len(calls) == 3:
            folder = tmp_path / 'output/case-1/workspace/press/undated-test'
            folder.mkdir(parents=True)
            for name in ('factbook.md', 'release.md'): (folder / name).write_text('test')
        return SimpleNamespace(returncode=0, stderr='', stdout=json.dumps({'result': next(responses), 'session_id': '00000000-0000-0000-0000-000000000001', 'usage': {'input_tokens': 1}}))
    monkeypatch.setattr(m.subprocess, 'run', fake)
    m.run_case(1, **MODEL)
    trace = json.loads((m.OUTPUT / 'case-1/trace.json').read_text())
    assert [t['kind'] for t in trace['turns']] == ['intake', 'choice', 'final']


def test_early_stop_never_sends_scripted_answer(monkeypatch, tmp_path):
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'OUTPUT', tmp_path / 'output')
    calls = []
    monkeypatch.setattr(m, 'read_usage_log', lambda _: 3)
    def fake(command, *, input, cwd, env, text, capture_output, timeout):
        calls.append(input)
        return SimpleNamespace(returncode=0, stderr='', stdout=json.dumps({
            'result': 'N1 がないため今回は終了します。必要な材料は実在の事例です。材料が揃ったら新しい作業として最初の確認から始めます。',
            'session_id': '00000000-0000-0000-0000-000000000001', 'usage': {'input_tokens': 1}}))
    monkeypatch.setattr(m.subprocess, 'run', fake)
    m.run_case(2, **MODEL)
    trace = json.loads((m.OUTPUT / 'case-2/trace.json').read_text())
    assert len(calls) == 1
    assert len(trace['turns']) == 1 and trace['turns'][0]['kind'] == 'intake'
    assert trace['terminal_stop'] is True


def test_terminal_stop_does_not_match_conditional_explanation(monkeypatch):
    m = load(monkeypatch)
    assert not m.is_terminal_stop('発表ネタか N1 がないと、準備を進められません。その場合は理由と必要な材料をお返しします。')
    assert not m.is_terminal_stop('N1 がない場合は作業を終了します。まず資料の内容をお答えください。')
    assert m.is_terminal_stop('N1 がないため今回は終了します。必要な材料は実例です。次は新しい作業として最初の確認から始めます。')


def test_answer_then_stop_never_opens_second_intake(monkeypatch, tmp_path):
    import importlib.util
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'OUTPUT', tmp_path / 'output')
    calls = []
    monkeypatch.setattr(m, 'read_usage_log', lambda _: len(calls) * 3)
    responses = iter(['N1 と発表内容を教えてください。', 'N1 がないため今回は終了します。必要な材料は具体的な事例です。材料が揃ったら新しい作業として最初の確認から始めます。'])
    def fake(command, *, input, cwd, env, text, capture_output, timeout):
        calls.append(input)
        return SimpleNamespace(returncode=0, stderr='', stdout=json.dumps({'result': next(responses), 'session_id': '00000000-0000-0000-0000-000000000001', 'usage': {'input_tokens': 1}}))
    monkeypatch.setattr(m.subprocess, 'run', fake)
    m.run_case(2, **MODEL)
    trace = json.loads((m.OUTPUT / 'case-2/trace.json').read_text())
    assert len(calls) == 2 and trace['terminal_stop'] is True and len(trace['turns']) == 1
    spec = importlib.util.spec_from_file_location('stop_judge', TRIAL / 'judge.py')
    j = importlib.util.module_from_spec(spec); spec.loader.exec_module(j)
    assert j.judge_case(m.OUTPUT / 'case-2', 2) == []


def test_case_materials_isolate_each_stop_scenario(monkeypatch, tmp_path):
    import pytest
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'OUTPUT', tmp_path / 'output')
    monkeypatch.setattr(m.subprocess, 'run', lambda *args, **kwargs: (_ for _ in ()).throw(KeyboardInterrupt()))
    for case in (1, 2, 5):
        with pytest.raises(RuntimeError, match='usage unknown'):
            m.run_case(case, 'fixture-test', **MODEL)
        ledger = m.OUTPUT / 'ledger.json'
        ledger.unlink()
    common = (m.OUTPUT / 'fixture-test/case-1/workspace/company.md').read_text(encoding='utf-8')
    no_n1 = (m.OUTPUT / 'fixture-test/case-2/workspace/company.md').read_text(encoding='utf-8')
    no_news = (m.OUTPUT / 'fixture-test/case-5/workspace/company.md').read_text(encoding='utf-8')
    assert '今回の発表ネタ' in common and '提供開始' in common
    assert '発表ネタ' in no_n1 and '提供開始' in no_n1 and 'N1に当たる事例や体験はない' in no_n1
    assert '発表ネタはない' in no_news and '創業者' in no_news


def test_skill_requires_original_reporter_questions(monkeypatch):
    m = load(monkeypatch)
    skill = (m.SKILL / 'SKILL.md').read_text(encoding='utf-8')
    assert '質問原文を一字も変えず' in skill


def test_checkpoint_wording_about_finishing_is_not_terminal_stop(monkeypatch, tmp_path):
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'OUTPUT', tmp_path / 'output')
    responses = iter([
        '発表とN1について確認させてください。',
        'テーマの候補を3案にしました。案1・案2・案3 から選んでください。選択後に原稿の準備を進めます。ここで作業を一度終了します。',
        'FACTBOOK と原稿、確認メモを作りました。承認か差し戻しをお知らせください。承認いただければ記録して作業を終了します。',
        'FACTBOOK と原稿の承認を記録しました。再検査は合格です。これで作業を終了します。'])
    calls = []
    monkeypatch.setattr(m, 'read_usage_log', lambda _: len(calls) * 3)
    def fake(command, *, input, cwd, env, text, capture_output, timeout):
        calls.append(input)
        if len(calls) == 3:
            folder = tmp_path / 'output/case-1/workspace/press/undated-test'
            folder.mkdir(parents=True)
            for name in ('factbook.md', 'release.md'): (folder / name).write_text('test')
        return SimpleNamespace(returncode=0, stderr='', stdout=json.dumps({'result': next(responses), 'session_id': '00000000-0000-0000-0000-000000000001', 'usage': {'input_tokens': 1}}))
    monkeypatch.setattr(m.subprocess, 'run', fake)
    m.run_case(1, **MODEL)
    trace = json.loads((m.OUTPUT / 'case-1/trace.json').read_text())
    assert len(calls) == 4
    assert [t['kind'] for t in trace['turns']] == ['intake', 'choice', 'final']


BENIGN_PERMISSION_WORDS = [
    '記者役を実行。道具・添付は渡していない。\n- 依頼主の許可: 原稿を AI に渡してよい',
    '原稿を AI に渡す許可があるため、記者役を実行しました。',
    '記者役を実行し、入力と権限を確認メモに転記しました。',
    'approve コマンドで承認を記録しました。公開許可は未取得の事例を外しています。',
]
REAL_PERMISSION_REQUESTS = [
    '原稿の承認前に Bash の実行を許可してください。',
    '注意: この実行モードでは Bash が拒否されたから、検査できていない。',
    'ハッシュの計算には shell コマンドが必要ですが、許可されたのは指定の 2 つのコマンドだけです。',
]


def test_permission_detection_ignores_ordinary_permission_words(monkeypatch):
    m = load(monkeypatch)
    for text in BENIGN_PERMISSION_WORDS:
        assert m.classify(text, [], []) != 'runner_error', text
    for text in REAL_PERMISSION_REQUESTS:
        assert m.classify(text, [], []) == 'runner_error', text


def _actual_turns():
    return json.loads((TRIAL / 'fixtures/actual-turns.json').read_text(encoding='utf-8'))


def test_actual_case3_first_intake_is_intake_not_choice(monkeypatch):
    # The real case-3 intake ends by naming the next step (choosing a PR theme); a
    # mention of choosing later is not an option presentation.
    m = load(monkeypatch)
    turn = _actual_turns()['case3_intake']
    assert '選んでいただく段階' in turn['response']
    assert m.classify(turn['response'], turn['files'], []) == 'intake'


def test_choice_word_without_options_is_not_choice(monkeypatch):
    m = load(monkeypatch)
    assert m.classify('発表日を教えてください。回答をいただいたら、テーマを選ぶ段階へ進みます。', [], []) == 'intake'
    assert m.classify('テーマの候補から案を選んでください', [], []) == 'unknown'


def test_actual_turns_keep_their_kind_with_and_without_turn_index(monkeypatch):
    m = load(monkeypatch)
    for name, turn in _actual_turns().items():
        assert m.classify(turn['response'], turn['files'], [], turn['index']) == turn['expected'], name
        assert m.classify(turn['response'], turn['files'], []) == turn['expected'], name


def test_first_turn_intake_wins_over_option_words(monkeypatch):
    m = load(monkeypatch)
    text = '最初の確認です。発表日を教えてください。見出しは案1か案2のどちらがよいかも選んでください。'
    assert m.classify(text, [], [], 0) == 'intake'
    assert m.classify(text, ['intake.md'], [], 1) == 'choice'


def test_choice_requires_presented_options(monkeypatch):
    m = load(monkeypatch)
    table = '途中の選択です。\n\n| 案 | PR テーマ |\n|---|---|\n| A | 筋1 |\n| B | 筋2 |\n\nどの案にしますか（A／B）。'
    assert m.classify(table, ['intake.md'], [], 1) == 'choice'
    assert m.classify('テーマを3案用意しました。案A・案B・案C から1つ選んでください。', ['intake.md'], [], 1) == 'choice'
    assert m.classify('次はテーマを選んでいただく段階です。発表日を教えてください。', [], [], 1) == 'intake'


@pytest.mark.parametrize('case', [3, 4])
def test_owner_cases_three_and_four_are_never_launched(monkeypatch, tmp_path, case):
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'OUTPUT', tmp_path / 'output')
    monkeypatch.setattr(m.subprocess, 'run', lambda *a, **k: (_ for _ in ()).throw(AssertionError('launched')))
    with pytest.raises(ValueError, match='固定見本'):
        m.run_case(case, **MODEL)
    monkeypatch.setattr(m.sys, 'argv', ['run_trial.py', '--case', str(case), '--model', 'claude-sonnet-5-5', '--effort', 'medium'])
    with pytest.raises(SystemExit) as stop:
        m.main()
    assert stop.value.code == 2
    assert not (tmp_path / 'output').exists()


def test_owner_case_all_means_the_three_real_cases(monkeypatch):
    m = load(monkeypatch)
    seen = []
    monkeypatch.setattr(m, 'run_case', lambda n, attempt=None, **kw: seen.append((n, kw)))
    monkeypatch.setattr(m.sys, 'argv', ['run_trial.py', '--case', 'all', '--model', 'claude-sonnet-5-5', '--effort', 'medium'])
    assert m.main() == 0
    assert seen == [(n, MODEL) for n in (1, 2, 5)]


@pytest.mark.parametrize('args', [[], ['--model', 'claude-sonnet-5-5'], ['--effort', 'medium'],
                                  ['--model', 'claude-sonnet-5-5', '--effort', 'turbo']])
def test_owner_runner_requires_model_and_effort(monkeypatch, args):
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'run_case', lambda *a, **k: (_ for _ in ()).throw(AssertionError('launched')))
    monkeypatch.setattr(m.sys, 'argv', ['run_trial.py', '--case', '1', *args])
    with pytest.raises(SystemExit) as stop:
        m.main()
    assert stop.value.code == 2


def test_owner_run_case_has_no_default_model(monkeypatch, tmp_path):
    m = load(monkeypatch)
    monkeypatch.setattr(m, 'OUTPUT', tmp_path / 'output')
    with pytest.raises(TypeError):
        m.run_case(1)
    assert not (tmp_path / 'output').exists()
