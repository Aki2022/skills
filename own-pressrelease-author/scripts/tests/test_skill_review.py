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
