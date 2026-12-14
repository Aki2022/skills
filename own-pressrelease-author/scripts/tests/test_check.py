import hashlib
import json
import re
import runpy
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[2]
CLI = ROOT / 'scripts' / 'pressrelease-author'
FACT_HEADS = ['①自社を紹介する一文', '②向き合う社会・業界の課題', '③事業を通じた取り組み', '④公開できる顧客事例・確認済みの外部データ', '⑤会社概要（表）', '⑥主な商品・サービス', '⑦顧客・販売実績', '⑧事業の特徴・強み']
QA = '1. なぜ\n   - 根拠: ④'
REPORTER = runpy.run_path(str(ROOT / 'scripts' / 'reporter.py'))


def launch_record(release, **change):
    # reporter.py が成功した起動で書く欄と同じ形の記録。
    record = {**REPORTER['make_request'](release, 'claude-sonnet-5-5', 'medium'),
              'command_options': REPORTER['command_options']('claude-sonnet-5-5', 'medium'),
              'launch_status': 'finished', 'exit_code': 0, 'usage': {'output_tokens': 1},
              'session_id': '00000000-0000-0000-0000-000000000001', 'result': '1. なぜ'}
    record.update(change)
    return {key: value for key, value in record.items() if value is not None}


def write_launch(folder, **change):
    release = (folder / 'release.md').read_text(encoding='utf-8')
    (folder / 'reporter-launch.json').write_text(json.dumps(launch_record(release, **change), ensure_ascii=False), encoding='utf-8')
RELEASE_HEADS = ['メインタイトル', 'リード文', '背景｜社会・顧客の課題', '自社の取り組み', '今回の発表', '顧客の声・根拠', '今後の展開', '会社概要の定型文', '問い合わせ先']

def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()

def run(folder):
    return subprocess.run([sys.executable, str(CLI), 'check', str(folder)], text=True, capture_output=True)

@pytest.fixture
def good(tmp_path):
    (tmp_path / 'intake.md').write_text('# 最初の確認\nN1の種類: 創業者の原体験\n公開許可: 該当なし\n記者役のモデル: claude-sonnet-5-5\n記者役のeffort: medium\n', encoding='utf-8')
    fact = ''.join(f'## {h}\n' + ('N1の種類: 創業者の原体験\n' if h.startswith('④') else '該当なし\n') for h in FACT_HEADS)
    (tmp_path / 'factbook.md').write_text(fact, encoding='utf-8')
    release = '発表日: 未定\n解禁: 即時\n' + ''.join(f'## {h}\n' + ('窓口あり\n' if h == '問い合わせ先' else '該当なし\n') for h in RELEASE_HEADS)
    (tmp_path / 'release.md').write_text(release, encoding='utf-8')
    write_launch(tmp_path)
    memo = f'# 確認メモ\n## 出典・開いた URL\n該当なし\n## 想定問答\n{QA}\n## 記者役の起動記録\n起動済み\n## 表現の点検\n該当なし\n## 公開許可\n該当なし\n## 承認の記録\n' + f'状態: 承認\n日付: 2026-12-12\n依頼主の言葉: 承認します\nfactbook.sha256: {sha(tmp_path / "factbook.md")}\nrelease.sha256: {sha(tmp_path / "release.md")}\n'
    (tmp_path / 'memo.md').write_text(memo, encoding='utf-8')
    return tmp_path

def replace(path, old, new):
    value = path.read_text(encoding='utf-8')
    assert old in value
    path.write_text(value.replace(old, new, 1), encoding='utf-8')

def test_good(good):
    p = run(good)
    assert p.returncode == 0, p.stdout + p.stderr
    assert '調べた' in p.stdout and '調べなかった' in p.stdout

@pytest.mark.parametrize('name', ['intake.md', 'factbook.md', 'release.md', 'memo.md'])
def test_missing_file(good, name):
    (good / name).unlink()
    p = run(good)
    assert p.returncode == 1, p.stdout + p.stderr
    assert '調べた' in p.stdout and '調べなかった' in p.stdout

@pytest.mark.parametrize('mutation', ['order', 'duplicate', 'empty', 'date', 'embargo', 'contact', 'unconfirmed', 'source', 'n1', 'qa', 'expression', 'permission', 'hash'])
def test_broken(good, mutation):
    f, r, m, i = (good / x for x in ('factbook.md', 'release.md', 'memo.md', 'intake.md'))
    if mutation == 'order':
        replace(f, FACT_HEADS[0], 'TEMP')
        replace(f, FACT_HEADS[1], FACT_HEADS[0])
        replace(f, 'TEMP', FACT_HEADS[1])
    elif mutation == 'duplicate': replace(f, '## ' + FACT_HEADS[1], '## ' + FACT_HEADS[0] + '\n重複\n## ' + FACT_HEADS[1])
    elif mutation == 'empty': replace(f, '## ' + FACT_HEADS[0] + '\n該当なし', '## ' + FACT_HEADS[0])
    elif mutation == 'date': replace(r, '発表日: 未定', '発表日: ')
    elif mutation == 'embargo': replace(r, '解禁: 即時', '解禁: ')
    elif mutation == 'contact': replace(r, '## 問い合わせ先\n窓口あり', '## 問い合わせ先\n')
    elif mutation == 'unconfirmed': replace(f, '該当なし', '要確認')
    elif mutation == 'source': replace(f, 'N1の種類: 創業者の原体験', 'N1の種類: 創業者の原体験\n外部FACT: 42%\n引用: 数字は42%\n発表主体: 調査者\n調査対象: 企業\n分母: 100社\n時期: 2026年\nURL: ')
    elif mutation == 'n1':
        replace(f, 'N1の種類: 創業者の原体験', 'N1の種類: 不明')
    elif mutation == 'qa': replace(m, QA, '1. なぜ\n   - 判定: ○ 根拠: ⑨')
    elif mutation == 'expression': replace(r, '## 今回の発表\n該当なし', '## 今回の発表\n業界初')
    elif mutation == 'permission':
        replace(r, '## 顧客の声・根拠\n該当なし', '## 顧客の声・根拠\n公開顧客情報: 「便利です」')
    elif mutation == 'hash': replace(m, sha(f), '0' * 64)
    # For non-hash cases refresh hashes so the named failure must be detected independently.
    if mutation != 'hash':
        s = m.read_text(encoding='utf-8')
        s = re.sub(r'factbook.sha256: [0-9a-f]{64}', 'factbook.sha256: ' + sha(f), s)
        s = re.sub(r'release.sha256: [0-9a-f]{64}', 'release.sha256: ' + sha(r), s)
        m.write_text(s, encoding='utf-8')
    p = run(good)
    assert p.returncode == 1, (mutation, p.stdout, p.stderr)
    assert '調べた' in p.stdout and '調べなかった' in p.stdout

def test_empty_directory(tmp_path):
    p = run(tmp_path)
    assert p.returncode == 2
    assert '調べた' in p.stdout and '調べなかった' in p.stdout

def test_no_headings(good):
    (good / 'factbook.md').write_text('本文だけ', encoding='utf-8')
    (good / 'release.md').write_text('本文だけ', encoding='utf-8')
    assert run(good).returncode == 2

def test_missing_file_lists_skipped_checks(good):
    (good / 'factbook.md').unlink()
    p = run(good)
    assert p.returncode == 1
    assert '調べなかったもの' in p.stdout and 'N1の種類' in p.stdout.split('調べなかったもの:', 1)[1]

def test_empty_factbook_is_not_accepted(good):
    (good / 'factbook.md').write_text('', encoding='utf-8')
    assert run(good).returncode != 0


def test_approve_records_current_hashes_and_invalidates_after_edit(good):
    memo = good / 'memo.md'
    replace(memo, '状態: 承認', '状態: 未承認')
    p = subprocess.run([sys.executable, str(CLI), 'approve', str(good), '--status', '承認', '--date', '2026-12-12', '--words', 'この版を承認します'], text=True, capture_output=True)
    assert p.returncode == 0, p.stdout + p.stderr
    data = memo.read_text(encoding='utf-8')
    assert '状態: 承認\n' in data and '依頼主の言葉: この版を承認します\n' in data
    assert sha(good / 'factbook.md') in data and sha(good / 'release.md') in data
    assert run(good).returncode == 0
    with (good / 'release.md').open('a', encoding='utf-8') as f: f.write('変更')
    assert run(good).returncode == 1


def test_bulleted_approval_record_is_read(good):
    p = good / 'memo.md'
    text = p.read_text(encoding='utf-8')
    for key in ('状態', '日付', '依頼主の言葉', 'factbook.sha256', 'release.sha256'):
        text = text.replace('\n' + key + ':', '\n- ' + key + ':')
    p.write_text(text, encoding='utf-8')
    assert run(good).returncode == 0


def test_rejection_is_recorded_and_not_accepted(good):
    p = subprocess.run([sys.executable, str(CLI), 'approve', str(good), '--status', '差し戻し', '--date', '2026-12-12', '--words', '直してください'], text=True, capture_output=True)
    assert p.returncode == 0
    assert '状態: 差し戻し' in (good / 'memo.md').read_text(encoding='utf-8')
    assert run(good).returncode == 1


def test_approval_invalidated_by_line_ending_change(good):
    path = good / 'release.md'
    data = path.read_bytes()
    assert b'\n' in data
    path.write_bytes(data.replace(b'\n', b'\r\n', 1))
    assert run(good).returncode == 1


def check_updated(good, code, finding):
    for name in ('factbook', 'release'):
        path = good / (name + '.md')
        memo = good / 'memo.md'
        old = re.search(name + r'\.sha256: [0-9a-f]{64}', memo.read_text()).group()
        replace(memo, old, name + '.sha256: ' + sha(path))
    result = run(good)
    assert result.returncode == code, result.stdout + result.stderr
    if finding:
        assert finding in result.stdout


@pytest.mark.parametrize('marker', ['- ', '* ', '### '])
def test_review_h1_incomplete_external_fact_with_marker(good, marker):
    replace(good / 'factbook.md', 'N1の種類: 創業者の原体験',
            'N1の種類: 創業者の原体験\n\n' + marker + '外部FACT: 調査で83%\n'
            '- 引用: 83%\n- 発表主体: 例\n- 調査対象: 企業\n'
            '- 分母: 100社\n- 時期: 2026年\n- URL:')
    check_updated(good, 1, '外部FACTの出典欄が空: URL')


@pytest.mark.parametrize('claim', ['公的調査によると83%', '回答の８３％', '公的調査によると需要がある', '外部FACT 参考情報'])
def test_review_h1_external_claim_without_block(good, claim):
    replace(good / 'factbook.md', '該当なし', claim)
    check_updated(good, 1, '外部FACTの出典ブロックが無い')


@pytest.mark.parametrize('old,new,finding', [
    (f'## 想定問答\n{QA}\n', '', '想定問答の見出し'),
    (f'## 想定問答\n{QA}', '## 想定問答（記者役の5問）\n1. なぜ\n   - 根拠: ⑨', '実在しないFACTBOOK項目: ⑨'),
    (QA, '1. なぜ\n   - 根拠: FACTBOOK 9', '想定問答1の根拠番号'),
    (QA, QA + '\n2. いつ\n   - 答え: 明日', '想定問答2の根拠番号'),
])
def test_review_m1_qa(good, old, new, finding):
    replace(good / 'memo.md', old, new)
    result = run(good)
    assert result.returncode == 1, result.stdout
    assert finding in result.stdout


@pytest.mark.parametrize('section', ['記者役の起動記録', '出典・開いた URL'])
def test_review_m1_required_memo_section(good, section):
    memo = good / 'memo.md'
    memo.write_text(memo.read_text().replace(f'## {section}\n', ''))
    result = run(good)
    assert result.returncode == 1, result.stdout
    assert section in result.stdout


@pytest.mark.parametrize('file', ['intake.md', 'memo.md'])
def test_review_m2_internal_bullet_marks(good, file):
    replace(good / 'release.md', '## 顧客の声・根拠\n該当なし', '## 顧客の声・根拠\n田中様の事例')
    with (good / file).open('a') as doc:
        doc.write('\n- 公開顧客情報: 田中様\n')
    check_updated(good, 1, '公開許可の記録が無い顧客情報: 田中様')
    with (good / 'memo.md').open('a') as doc:
        doc.write('\n- 公開許可: 田中様\n')
    check_updated(good, 0, None)


def test_review_m2_bulleted_permission_for_legacy_mark(good):
    replace(good / 'release.md', '## 顧客の声・根拠\n該当なし', '## 顧客の声・根拠\n公開顧客情報: 田中様')
    with (good / 'memo.md').open('a') as doc:
        doc.write('\n- 公開許可: 田中様\n')
    check_updated(good, 0, None)


def test_review_m2_internal_permission_table(good):
    replace(good / 'factbook.md', 'N1の種類: 創業者の原体験', 'N1の種類: 創業者の原体験\n田中様の事例')
    with (good / 'memo.md').open('a') as doc:
        doc.write('\n| 値 | 種類 | 公開許可 |\n| --- | --- | --- |\n| 田中様 | 名前 | 未許可 |\n')
    check_updated(good, 1, '公開許可の記録が無い顧客情報: 田中様')
    replace(good / 'memo.md', '| 未許可 |', '| 許可 |')
    check_updated(good, 0, None)


def test_review_m6_preserves_decisions_and_checks_only_latest(good):
    previous = sha(good / 'release.md')
    for state, words in (('差し戻し', '修正してください'), ('承認', '修正済みの版を承認')):
        if state == '承認':
            replace(good / 'release.md', '窓口あり', '広報窓口')
        result = subprocess.run([sys.executable, str(CLI), 'approve', str(good),
                                 '--status', state, '--date', '2026-12-12', '--words', words],
                                text=True, capture_output=True)
        assert result.returncode == 0, result.stdout + result.stderr
    memo = (good / 'memo.md').read_text()
    latest, history = memo.split('### 過去の記録', 1)
    assert '修正済みの版を承認' in latest
    assert '状態: 差し戻し' in history and '修正してください' in history and previous in history
    assert run(good).returncode == 0


@pytest.mark.parametrize('file', ['factbook.md', 'release.md'])
def test_review_m9_pending_publication(good, file):
    with (good / 'memo.md').open('a') as doc:
        doc.write('\n- 要確認: 創業者の受注台帳 | 体験談の公開許可待ち\n')
    check_updated(good, 0, None)
    replace(good / file, '該当なし', '当時は創業者の受注台帳を使用。')
    check_updated(good, 1, '要確認の値が公開用にある: 創業者の受注台帳')


@pytest.mark.parametrize('old,new,finding', [
    ('発表日: 未定', '発表日: 該当なし', '発表日'),
    ('解禁: 即時', '解禁: 該当なし', '解禁'),
    ('窓口あり', '該当なし', '問い合わせ先'),
    ('発表日: 未定\n解禁: 即時\n## メインタイトル',
     '## メインタイトル\n発表日: 未定\n解禁: 即時', '原稿冒頭'),
])
def test_review_l1_release_required_fields(good, old, new, finding):
    replace(good / 'release.md', old, new)
    check_updated(good, 1, finding)


def test_review_l3_check_reads_expression_word_file(good, tmp_path):
    import shutil
    directory = tmp_path / 'skill'
    (directory / 'scripts').mkdir(parents=True)
    (directory / 'references').mkdir()
    shutil.copy(CLI, directory / 'scripts')
    # check は同じ scripts の reporter.py の仕様（役割・起動コマンド）と記録を照合する。
    shutil.copy(ROOT / 'scripts' / 'reporter.py', directory / 'scripts')
    (directory / 'references' / 'expression-words.txt').write_text('唯一無二\n', encoding='utf-8')
    replace(good / 'release.md', '窓口あり', '唯一無二の広報窓口')
    memo = good / 'memo.md'
    old = re.search(r'release.sha256: [0-9a-f]{64}', memo.read_text()).group()
    replace(memo, old, 'release.sha256: ' + sha(good / 'release.md'))
    result = subprocess.run([sys.executable, str(directory / 'scripts' / CLI.name), 'check', str(good)],
                            capture_output=True, text=True)
    assert result.returncode == 1 and '点検一覧に無い語: 唯一無二' in result.stdout, result.stdout


def test_qa_suffix_with_valid_number(good):
    replace(good / 'memo.md', '## 想定問答', '## 想定問答（記者役の5問）')
    assert run(good).returncode == 0


def test_explicit_reporter_skip_without_qa(good):
    # 省略した場合は起動していないので、起動記録は無い。
    (good / 'reporter-launch.json').unlink()
    memo = good / 'memo.md'
    replace(memo, f'## 想定問答\n{QA}\n', '')
    replace(memo, '起動済み', '模擬取材の省略理由: 解禁前原稿をAIに渡す許可が無い')
    assert run(good).returncode == 0


def test_heading_and_bullet_external_fact_blocks_do_not_share_sources(good):
    facts = ('### 外部FACT: 42%\n- 引用: 42%\n- 発表主体: 例\n- 調査対象: 企業\n'
             '- 分母: 100社\n- 時期: 2026年\n- URL: https://example.com\n'
             '- 外部FACT: 25%\n- 引用: 25%\n- 発表主体: 例\n- 調査対象: 企業\n'
             '- 分母: 100社\n- 時期: 2026年\n- URL:')
    path = good / 'factbook.md'
    replace(path, 'N1の種類: 創業者の原体験', 'N1の種類: 創業者の原体験\n' + facts)
    check_updated(good, 1, '外部FACTの出典欄が空: URL')
    replace(path, '- URL:\n', '- URL: https://example.org\n')
    check_updated(good, 0, None)


def test_review_h1_numbered_external_fact_block_is_checked(good):
    facts = ('- 外部FACT: 42%\n- 引用: 42%\n- 発表主体: 例\n- 調査対象: 企業\n'
             '- 分母: 100社\n- 時期: 2026年\n- URL: https://example.com\n\n'
             '1. 外部FACT: 83%\n   - 引用: 83%\n   - 発表主体: 例\n   - 調査対象: 企業\n'
             '   - 分母: 100社\n   - 時期: 2026年\n   - URL:')
    path = good / 'factbook.md'
    replace(path, 'N1の種類: 創業者の原体験', 'N1の種類: 創業者の原体験\n' + facts)
    check_updated(good, 1, '外部FACTの出典欄が空: URL')
    replace(path, '   - URL:\n', '   - URL: https://example.org\n')
    check_updated(good, 0, None)


@pytest.mark.parametrize('record', ['- 公開顧客情報: なし\n', '| 値 | 種類 | 公開許可 |\n| --- | --- | --- |\n| なし | 該当なし | 該当なし |\n'])
def test_review_m2_none_sentinel_is_not_a_customer_value(good, record):
    # 「なし」は顧客情報が無いという記録で、公開用の「該当なし」に当てない。
    with (good / 'intake.md').open('a', encoding='utf-8') as doc:
        doc.write('\n' + record)
    check_updated(good, 0, None)
    with (good / 'intake.md').open('a', encoding='utf-8') as doc:
        doc.write('\n- 公開顧客情報: 田中様\n')
    replace(good / 'release.md', '## 顧客の声・根拠\n該当なし', '## 顧客の声・根拠\n田中様の事例')
    check_updated(good, 1, '公開許可の記録が無い顧客情報: 田中様')


@pytest.mark.parametrize('example', ['1. 公開許可: 田中様', '- 公開許可: 田中様', '* 公開許可: 田中様'])
def test_review_fenced_permission_example_is_not_a_record(good, example):
    # コードフェンス内の記入例は、実際の公開許可の記録として数えない。
    with (good / 'intake.md').open('a', encoding='utf-8') as doc:
        doc.write('\n- 公開顧客情報: 田中様\n')
    replace(good / 'release.md', '## 顧客の声・根拠\n該当なし', '## 顧客の声・根拠\n田中様の事例')
    replace(good / 'memo.md', '## 公開許可\n該当なし', '## 公開許可\n記入例:\n```\n' + example + '\n```')
    check_updated(good, 1, '公開許可の記録が無い顧客情報: 田中様')
    replace(good / 'memo.md', '```\n' + example + '\n```', example)
    check_updated(good, 0, None)


def test_review_fenced_external_fact_example_is_not_a_source_block(good):
    example = '```\n1. 外部FACT: 記入例\n   - URL:\n```\n'
    replace(good / 'factbook.md', 'N1の種類: 創業者の原体験', 'N1の種類: 創業者の原体験\n' + example)
    check_updated(good, 0, None)


@pytest.mark.parametrize('name', ['intake.md', 'factbook.md', 'release.md', 'memo.md'])
def test_review_unclosed_code_fence_is_reported(good, name):
    # 閉じていないフェンスは、以降の欄を黙って隠すので、検出して止める。
    with (good / name).open('a', encoding='utf-8') as doc:
        doc.write('\n```\n- 公開許可: 田中様\n')
    check_updated(good, 1, 'コードフェンスが閉じていない: ' + name)


def test_review_none_value_row_with_a_real_status_is_inconsistent(good):
    # 値が「なし」なのに公開許可が書かれた行は、記録の矛盾として止める。
    with (good / 'intake.md').open('a', encoding='utf-8') as doc:
        doc.write('\n| 値 | 種類 | 公開許可 |\n| --- | --- | --- |\n| なし | 実在の顧客 | 未許可 |\n')
    check_updated(good, 1, '許可表の値が空なのに公開許可が書かれている')


# 2026-12-14 audit: block starts and records written in other common Markdown forms.
SECOND_SOURCE = ('外部FACT: 42%\n引用: 42%\n発表主体: 例\n調査対象: 企業\n分母: 100社\n'
                 '時期: 2026年\nURL: https://example.com\n\n')


@pytest.mark.parametrize('start', ['+ 外部FACT:', '> 外部FACT:', '**外部FACT**:', '- **外部FACT:**',
                                   '外部 FACT:', '- 外部ＦＡＣＴ：'])
def test_audit_h1_other_block_starts_are_checked(good, start):
    replace(good / 'factbook.md', 'N1の種類: 創業者の原体験',
            'N1の種類: 創業者の原体験\n\n' + SECOND_SOURCE + start + ' 83%\n引用: 83%\n発表主体: 例\n'
            '調査対象: 企業\n分母: 100社\n時期: 2026年\nURL:\n')
    check_updated(good, 1, '外部FACT')


def test_audit_h1_percentage_outside_any_source_block_is_red(good):
    # A source block for 42% must not let an unsourced 83% elsewhere pass.
    replace(good / 'factbook.md', 'N1の種類: 創業者の原体験', 'N1の種類: 創業者の原体験\n\n' + SECOND_SOURCE)
    check_updated(good, 0, None)
    replace(good / 'factbook.md', '## ②向き合う社会・業界の課題\n該当なし',
            '## ②向き合う社会・業界の課題\n回答者の42%が困り、調査では８３％が紙を使う。')
    check_updated(good, 1, '出典ブロックの引用に無い数値: 83%')


def test_audit_m2_permission_table_with_extra_column(good):
    replace(good / 'factbook.md', 'N1の種類: 創業者の原体験', 'N1の種類: 創業者の原体験\n山田工務店の事例')
    with (good / 'memo.md').open('a', encoding='utf-8') as doc:
        doc.write('\n| 値 | 種類 | 公開許可 | 備考 |\n| --- | --- | --- | --- |\n| 山田工務店 | 社名 | 未許可 | 口頭 |\n')
    check_updated(good, 1, '公開許可の記録が無い顧客情報: 山田工務店')
    replace(good / 'memo.md', '| 未許可 | 口頭 |', '| 許可 | 書面 |')
    check_updated(good, 0, None)


def test_audit_m9_pending_value_with_full_width_bar(good):
    with (good / 'memo.md').open('a', encoding='utf-8') as doc:
        doc.write('\n- 要確認: 受注台帳 ｜ 体験談の公開許可待ち\n')
    check_updated(good, 0, None)
    replace(good / 'release.md', '## 今後の展開\n該当なし', '## 今後の展開\n受注台帳を使う。')
    check_updated(good, 1, '要確認の値が公開用にある: 受注台帳')


@pytest.mark.parametrize('heading', ['問い合わせ先', '今後の展開'])
def test_audit_l1_comment_only_body_is_empty(good, heading):
    body = '窓口あり' if heading == '問い合わせ先' else '該当なし'
    replace(good / 'release.md', f'## {heading}\n{body}', f'## {heading}\n<!-- 後で書く -->')
    check_updated(good, 1, heading)


def test_audit_h1_release_percentage_needs_a_factbook_source(good):
    # 原稿の数値も、FACTBOOK の出典ブロックで照合したものだけを使う。
    replace(good / 'factbook.md', 'N1の種類: 創業者の原体験', 'N1の種類: 創業者の原体験\n\n' + SECOND_SOURCE)
    replace(good / 'release.md', '## 今回の発表\n該当なし', '## 今回の発表\n調査では42%が困っている。')
    check_updated(good, 0, None)
    replace(good / 'release.md', '調査では42%', '調査では42%、別の調査では83%')
    check_updated(good, 1, '出典ブロックの引用に無い数値: 83%')


# 2026-12-14 owner decision: the model and effort are asked, recorded in intake.md and used as is.
@pytest.mark.parametrize('change,finding', [
    ({'model': None}, 'モデル・effort'),
    ({'effort': 'high'}, 'モデル・effort'),
    ({'command_options': ['-p', '--model', 'claude-opus-5-5', '--effort', 'medium']}, '起動コマンド'),
])
def test_owner_launch_record_must_carry_the_intake_model_and_effort(good, change, finding):
    write_launch(good, **change)
    result = run(good)
    assert result.returncode == 1 and finding in result.stdout, result.stdout


@pytest.mark.parametrize('answer', ['記者役のモデル: 未回答\n', ''])
def test_owner_launch_without_an_intake_answer_is_red(good, answer):
    replace(good / 'intake.md', '記者役のモデル: claude-sonnet-5-5\n', answer)
    result = run(good)
    assert result.returncode == 1 and '答えが無いのに記者役を起動した' in result.stdout, result.stdout


def test_owner_qa_without_launch_record_or_skip_reason_is_red(good):
    (good / 'reporter-launch.json').unlink()
    result = run(good)
    assert result.returncode == 1 and '模擬取材の省略理由も無い' in result.stdout, result.stdout


def test_owner_no_answer_and_recorded_skip_is_green(good):
    (good / 'reporter-launch.json').unlink()
    replace(good / 'intake.md', '記者役のモデル: claude-sonnet-5-5\n', '記者役のモデル: 未回答\n')
    replace(good / 'memo.md', f'## 想定問答\n{QA}\n', '')
    replace(good / 'memo.md', '起動済み', '模擬取材の省略理由: モデルと effort の答えが無い')
    result = run(good)
    assert result.returncode == 0, result.stdout


def test_owner_effort_field_with_a_space_is_read(good):
    replace(good / 'intake.md', '記者役のeffort:', '記者役の effort:')
    assert run(good).returncode == 0


# 2026-12-14 第 2 回外部レビュー H1: % 以外の割合・件数の表現も、出典ブロックの引用と照合する。
UNSOURCED = ['国内の中小企業の7割が人手不足', '2人に1人が困っている', '作業時間が3倍になった',
             '約120万社が利用している', '回答者の83パーセントが困っている', '国内の中小企業の七割が人手不足',
             '二人に一人が困っている', '3分の1が紙を使う', '百二十万社が利用している', '回答者の83 percent',
             '10人中7人が困っている', '市場は1.2億円になった', '3社に1社が困っている']


@pytest.mark.parametrize('claim', UNSOURCED)
def test_review2_h1_release_ratio_or_count_needs_a_source(good, claim):
    replace(good / 'factbook.md', 'N1の種類: 創業者の原体験', 'N1の種類: 創業者の原体験\n\n' + SECOND_SOURCE)
    replace(good / 'release.md', '## 今回の発表\n該当なし', '## 今回の発表\n' + claim + '。')
    check_updated(good, 1, '出典ブロックの引用に無い数値')


@pytest.mark.parametrize('claim', UNSOURCED)
def test_review2_h1_factbook_ratio_or_count_without_a_block(good, claim):
    replace(good / 'factbook.md', '## ②向き合う社会・業界の課題\n該当なし', '## ②向き合う社会・業界の課題\n' + claim + '。')
    check_updated(good, 1, '外部FACTの出典ブロックが無い')


@pytest.mark.parametrize('quote,claim', [
    ('回答者の7割が困っている', '国内の中小企業の七割が困っている'),
    ('回答者の70%が困っている', '回答者の7割が困っている'),
    ('2人に1人が困っている', '二人に一人が困っている'),
    ('利用は120万社', '約百二十万社が利用'),
    ('83パーセント', '回答者の８３％'),
    ('作業時間が3倍', '作業時間が三倍'),
])
def test_review2_h1_sourced_ratio_or_count_is_green(good, quote, claim):
    source = SECOND_SOURCE.replace('引用: 42%', '引用: 42%。' + quote)
    replace(good / 'factbook.md', 'N1の種類: 創業者の原体験', 'N1の種類: 創業者の原体験\n\n' + source)
    replace(good / 'release.md', '## 今回の発表\n該当なし', '## 今回の発表\n' + claim + '。')
    check_updated(good, 0, None)


def test_review2_h1_dates_phones_addresses_and_company_profile_stay_green(good):
    # 正しい原稿が赤にならない側: 日付・時刻・電話・住所・郵便番号・URL・会社概要の資本金。
    replace(good / 'release.md', '## 今回の発表\n該当なし',
            '## 今回の発表\n2026年12月20日（日）10時30分から、東京都架空区1丁目2番3号（〒100-0001）で第3回の説明会を開く。'
            '電話: 03-1234-5678。詳細は https://example.com/news/2026%20event?id=50%25 を参照。')
    replace(good / 'release.md', '## 会社概要の定型文\n該当なし', '## 会社概要の定型文\n株式会社例は2020年4月1日設立、資本金1,000万円、従業員30人。')
    replace(good / 'factbook.md', '## ⑤会社概要（表）\n該当なし',
            '## ⑤会社概要（表）\n| 項目 | 内容 |\n| --- | --- |\n| 資本金 | 1,000万円 |\n| 電話 | 03-1234-5678 |')
    check_updated(good, 0, None)


def test_review2_h1_frozen_green_samples_have_no_source_findings():
    check = runpy.run_path(str(CLI))
    frozen = ROOT / 'tests' / 'trial' / 'fixtures' / 'frozen'
    for case in ('case-3', 'case-4'):
        errors = []
        check['check_sources']((frozen / case / 'factbook.md').read_text(encoding='utf-8'), errors,
                               (frozen / case / 'release.md').read_text(encoding='utf-8'))
        assert errors == [], (case, errors)


# H2: 出典として数えるのは `引用:` とその続きの行だけ。
@pytest.mark.parametrize('block', [
    '外部FACT: 83%\n引用: 42%\n発表主体: 例\n調査対象: 企業\n分母: 100社\n時期: 2026年\nURL: https://example.com\n',
    SECOND_SOURCE.rstrip('\n') + '\n当社利用者の83%が満足\n',
    SECOND_SOURCE.replace('発表主体: 例\n', '発表主体: 例\n出典: 架空白書（83%）\n'),
])
def test_review2_h2_numbers_outside_the_quote_are_not_sourced(good, block):
    replace(good / 'factbook.md', 'N1の種類: 創業者の原体験', 'N1の種類: 創業者の原体験\n\n' + block)
    replace(good / 'release.md', '## 今回の発表\n該当なし', '## 今回の発表\n調査では83%が困っている。')
    check_updated(good, 1, '出典ブロックの引用に無い数値: 83%')


def test_review2_h2_unsourced_number_added_to_a_block_is_red_without_release_use(good):
    block = SECOND_SOURCE.rstrip('\n') + '\n当社利用者の83%が満足\n'
    replace(good / 'factbook.md', 'N1の種類: 創業者の原体験', 'N1の種類: 創業者の原体験\n\n' + block)
    check_updated(good, 1, '出典ブロックの引用に無い数値: 83%')


@pytest.mark.parametrize('quote', ['引用: 「42%が困り、\n  83%が紙を使う」', '引用: 42%が困る。\n  別の設問では83%が紙を使う。'])
def test_review2_h2_quote_continuation_lines_are_sourced(good, quote):
    block = SECOND_SOURCE.replace('引用: 42%', quote)
    replace(good / 'factbook.md', 'N1の種類: 創業者の原体験', 'N1の種類: 創業者の原体験\n\n' + block)
    replace(good / 'release.md', '## 今回の発表\n該当なし', '## 今回の発表\n調査では83%が紙を使う。')
    check_updated(good, 0, None)


# H3: 失敗した記者役の起動を成功と見ない。記録の入力・権限・道具を仕様と照合する。
@pytest.mark.parametrize('change', [
    {'launch_status': 'starting', 'exit_code': None, 'result': None, 'usage': None, 'session_id': None},
    {'exit_code': 1}, {'exit_code': 99}, {'result': ''}, {'result': '  \n'},
    {'launch_status': 'failed', 'exit_code': None, 'result': None, 'error': 'timeout'},
    {'exit_code': None}, {'exit_code': True},
])
def test_review2_h3_failed_launch_is_not_a_successful_launch(good, change):
    write_launch(good, **change)
    result = run(good)
    assert result.returncode == 1 and '記者役の起動が成功していない' in result.stdout, result.stdout


@pytest.mark.parametrize('change', [
    {'command_options': REPORTER['command_options']('claude-sonnet-5-5', 'medium')[:-2] + ['--tools', 'default']},
    {'command_options': [option if option != '' else 'default' for option in REPORTER['command_options']('claude-sonnet-5-5', 'medium')]},
    {'tools': ['Read']}, {'attachments': ['factbook.md']}, {'workdir': '/repo'}, {'role': 'あなたは広報担当です。'},
    {'tools': None},
])
def test_review2_h3_launch_record_must_match_the_specification(good, change):
    write_launch(good, **change)
    result = run(good)
    assert result.returncode == 1 and '記者役の起動記録が仕様と違う' in result.stdout, result.stdout


def test_review2_h3_launch_record_with_factbook_input_is_red(good):
    release = (good / 'release.md').read_text(encoding='utf-8')
    factbook = (good / 'factbook.md').read_text(encoding='utf-8')
    for text in (release + '\n' + factbook, factbook + '\n' + release):
        (good / 'reporter-launch.json').write_text(json.dumps(launch_record(text), ensure_ascii=False), encoding='utf-8')
        result = run(good)
        assert result.returncode == 1 and '記者役の起動記録の入力が原稿だけではない' in result.stdout, result.stdout


def test_review2_h3_trial_record_without_session_persistence_option_is_green(good):
    write_launch(good, command_options=REPORTER['command_options']('claude-sonnet-5-5', 'medium') + ['--no-session-persistence'])
    assert run(good).returncode == 0


def test_review2_h3_failed_launch_with_skip_reason_and_no_questions_is_green(good):
    write_launch(good, launch_status='starting', exit_code=None, result=None, usage=None, session_id=None)
    replace(good / 'memo.md', '起動済み', '模擬取材の省略理由: 記者役の起動が starting のまま止まった')
    replace(good / 'memo.md', f'## 想定問答\n{QA}\n', '')
    assert run(good).returncode == 0
    write_launch(good, exit_code=99, result='')
    (good / 'memo.md').write_text((good / 'memo.md').read_text(encoding='utf-8').replace('## 記者役の起動記録', '## 想定問答\n該当なし\n## 記者役の起動記録'), encoding='utf-8')
    assert run(good).returncode == 0


def test_review2_h3_failed_launch_with_ai_written_questions_is_red(good):
    write_launch(good, exit_code=99, result='')
    replace(good / 'memo.md', '起動済み', '模擬取材の省略理由: 記者役が exit 99 で終わった')
    result = run(good)
    assert result.returncode == 1 and '記者役の起動が成功していないのに想定問答に質問がある' in result.stdout, result.stdout


def test_review2_h3_failed_launch_without_skip_reason_is_red(good):
    write_launch(good, exit_code=1)
    replace(good / 'memo.md', f'## 想定問答\n{QA}\n', '')
    result = run(good)
    assert result.returncode == 1 and '模擬取材の省略理由' in result.stdout, result.stdout


def test_review2_h3_questions_without_any_launch_record_are_red(good):
    (good / 'reporter-launch.json').unlink()
    replace(good / 'memo.md', '起動済み', '模擬取材の省略理由: 解禁前原稿をAIに渡す許可が無い')
    result = run(good)
    assert result.returncode == 1 and '想定問答に質問がある' in result.stdout, result.stdout


@pytest.mark.parametrize('result_text', ['1. なぜ御社がこの課題に取り組むのですか', '1. なぜ\n2. いつですか', ''])
def test_review2_h3_qa_questions_must_be_the_reporter_questions_verbatim(good, result_text):
    write_launch(good, result=result_text or '質問を作れませんでした')
    result = run(good)
    assert result.returncode == 1 and '記者役の質問' in result.stdout, result.stdout


def test_review2_h3_verbatim_questions_with_five_items_are_green(good):
    questions = ['なぜ御社がこの課題に取り組むのですか。', '「小道」は何ですか？', '対象は誰ですか', '価格は？', '今後は？']
    write_launch(good, result='\n'.join(f'{n}. {q}' for n, q in enumerate(questions, 1)) + '\n')
    qa = '\n'.join(f'{n}. {q}\n   - 答え: 例\n   - 判定: △　根拠: ④' for n, q in enumerate(questions, 1))
    replace(good / 'memo.md', QA, qa)
    assert run(good).returncode == 0
    replace(good / 'memo.md', '2. 「小道」は何ですか？', '2. 「小道」とは何ですか？')
    result = run(good)
    assert result.returncode == 1 and '記者役の質問' in result.stdout, result.stdout


def test_review2_h3_compact_qa_line_is_compared_by_the_quoted_question(good):
    write_launch(good, result='1. なぜ「小道」なのですか。')
    replace(good / 'memo.md', QA, '- Q1「なぜ「小道」なのですか。」判定: ○ 根拠: ④')
    assert run(good).returncode == 0
    replace(good / 'memo.md', '- Q1「なぜ「小道」なのですか。」', '- Q1「なぜ小道なのですか。」')
    result = run(good)
    assert result.returncode == 1 and '記者役の質問' in result.stdout, result.stdout
