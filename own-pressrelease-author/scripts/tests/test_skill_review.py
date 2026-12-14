from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
SKILL = ROOT / 'SKILL.md'


def test_review_m7_positioning_fallback_is_in_the_intake_steps():
    workflow = SKILL.read_text().split('## 進め方', 1)[1].split('## 検査で使う記録形式', 1)[0]
    assert 'コマンドが使えない場合は positioning を採用しない' in workflow
    assert '最初の確認で伝える' in workflow
    assert 'positioning.yaml を直接読んで経路を採用しない' in workflow


def test_review_skill_has_one_name_per_path():
    skill = SKILL.read_text()
    for obsolete in ('<作業フォルダ>', '<folder>', '<skill>'):
        assert obsolete not in skill


def test_review_m8_exclusions_precede_general_routing():
    route = (ROOT.parent / 'own-deliverable-route' / 'SKILL.md').read_text()
    step = route.split('### 2.', 1)[1].split('### 3.', 1)[0]
    assert step.index('0. 表の「対象外」') < step.index('1. 器や目的')
    assert '成功の条件で判定せず' in step.split('1. 器や目的')[0]
    assert 'LP とリリースを両方頼まれた場合' in step


def test_review_skill_paths_use_one_skill_dir_notation():
    import re
    skill = SKILL.read_text()
    bare = re.findall(r'(?<![\w/>-])(?:references|scripts)/[\w.-]+', skill)
    assert not bare, bare


def test_review_skill_names_artifact_folder_when_resuming():
    intro = SKILL.read_text().split('## 言葉', 1)[0]
    resume = next(sentence for sentence in intro.split('。') if '中断時' in sentence)
    assert '<成果物フォルダ>' in resume and 'intake.md' in resume, resume



def test_owner_intake_always_asks_model_and_effort_and_reporter_uses_them():
    skill = SKILL.read_text()
    workflow = skill.split('## 進め方', 1)[1]
    intake = workflow.split('3. **途中の選択', 1)[0]
    assert 'モデルと effort' in intake and '既定値' in intake
    assert '記者役のモデル:' in skill and '記者役のeffort:' in skill
    assert '--model <記者役のモデル> --effort <記者役のeffort>' in workflow
    assert '模擬取材の省略理由: モデルと effort の答えが無い' in workflow
    template = (ROOT / 'references' / 'intake.template.md').read_text()
    assert '記者役のモデル:' in template and '記者役のeffort:' in template
    assert '<skill-dir>/references/intake.template.md' in skill.split('## 言葉', 1)[0]


def test_reporter_step_runs_the_command_alone_and_reads_the_record_separately():
    # 2026-12-14 Sonnet 5.5 の試しで、記者役の起動を変数代入と `; echo` `; cat` につないだ
    # 複合コマンドにして許可の規則で拒否された。手順 6 が単独実行を求めていることを固定する。
    import re
    workflow = SKILL.read_text().split('## 進め方', 1)[1]
    step = re.search(r'(?m)^6\. (.*)$', workflow).group(1)
    command = re.search(r'`(python3 <skill-dir>/scripts/reporter\.py [^`]*)`', step).group(1)
    assert not re.search(r'[;&|$]', command), command
    assert '単独の 1 コマンドで実行' in step
    for connector in ('変数代入', '`;`', '`&&`', 'パイプ', '`cat`'):
        assert connector in step, connector
    assert re.search(r'reporter-launch\.json` は実行後に別の読み取りで確認', step)


def test_review2_h3_step_6_has_the_failed_launch_path_and_verbatim_questions():
    # 2026-12-14 第 2 回外部レビュー H3: 起動が失敗した時に AI が自分で 5 問を書く道を塞ぐ。
    import re
    workflow = SKILL.read_text().split('## 進め方', 1)[1]
    step = re.search(r'(?m)^6\. (.*)$', workflow).group(1)
    failed = step[step.index('記者役の起動が失敗した'):]
    for phrase in ('`launch_status` が `finished` でない', '`exit_code` が 0 でない', '`result` が空',
                   '2 回目を起動せず', '道具は 2 回目を断る', '`模擬取材の省略理由: <失敗の内容>`',
                   '「想定問答」は省略するか「該当なし」とする', '質問を代わりに作らない'):
        assert phrase in failed, phrase
    assert '`result` の質問と一字一句同じ' in step
