import hashlib
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[2]
CLI = ROOT / 'scripts' / 'pressrelease-author'
FACT_HEADS = ['①自社を紹介する一文', '②向き合う社会・業界の課題', '③事業を通じた取り組み', '④公開できる顧客事例・確認済みの外部データ', '⑤会社概要（表）', '⑥主な商品・サービス', '⑦顧客・販売実績', '⑧事業の特徴・強み']
RELEASE_HEADS = ['メインタイトル', 'リード文', '背景｜社会・顧客の課題', '自社の取り組み', '今回の発表', '顧客の声・根拠', '今後の展開', '会社概要の定型文', '問い合わせ先']

def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()

def run(folder):
    return subprocess.run([sys.executable, str(CLI), 'check', str(folder)], text=True, capture_output=True)

@pytest.fixture
def good(tmp_path):
    (tmp_path / 'intake.md').write_text('# 最初の確認\nN1の種類: 創業者の原体験\n公開許可: 該当なし\n', encoding='utf-8')
    fact = ''.join(f'## {h}\n' + ('N1の種類: 創業者の原体験\n' if h.startswith('④') else '該当なし\n') for h in FACT_HEADS)
    (tmp_path / 'factbook.md').write_text(fact, encoding='utf-8')
    release = '発表日: 未定\n解禁: 即時\n' + ''.join(f'## {h}\n' + ('窓口あり\n' if h == '問い合わせ先' else '該当なし\n') for h in RELEASE_HEADS)
    (tmp_path / 'release.md').write_text(release, encoding='utf-8')
    memo = '# 確認メモ\n## 出典\n該当なし\n## 想定問答\n該当なし\n## 表現の点検\n該当なし\n## 公開許可\n該当なし\n## 承認の記録\n' + f'状態: 承認\n日付: 2026-12-12\n依頼主の言葉: 承認します\nfactbook.sha256: {sha(tmp_path / "factbook.md")}\nrelease.sha256: {sha(tmp_path / "release.md")}\n'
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
    elif mutation == 'qa': replace(m, '## 想定問答\n該当なし', '## 想定問答\nQ: なぜ\nA: ○ 根拠: ⑨')
    elif mutation == 'expression': replace(r, '## 今回の発表\n該当なし', '## 今回の発表\n業界初')
    elif mutation == 'permission':
        replace(r, '## 顧客の声・根拠\n該当なし', '## 顧客の声・根拠\n公開顧客情報: 「便利です」')
    elif mutation == 'hash': replace(m, sha(f), '0' * 64)
    # For non-hash cases refresh hashes so the named failure must be detected independently.
    if mutation != 'hash':
        import re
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
