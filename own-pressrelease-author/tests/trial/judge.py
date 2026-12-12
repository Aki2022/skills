#!/usr/bin/env python3
"""Judge trial traces captured by the outer runner; never trust the actor's count."""
import argparse
import json
import re
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
SKILL = HERE.parents[1]

def judge_turns(turns, complete):
    errors = []
    expected = ['intake', 'choice', 'final'] if complete else ['intake']
    if [t.get('kind') for t in turns] != expected:
        errors.append('人待ちの回数または順序が違う')
    for turn in turns:
        if (turn.get('permission_denials') or turn.get('kind') == 'runner_error' or
            re.search(r'(?:Bash|ツール|コマンド|実行).{0,40}(?:許可|拒否|権限)|(?:許可|拒否).{0,40}(?:Bash|ツール|コマンド|実行)', turn.get('response', ''), re.I | re.S)):
            errors.append('許可要求または道具の拒否が発生した')
        if not turn.get('observed_turn_end') or turn.get('timed_out'):
            errors.append('ターン終了を観測できない')
    for turn in turns[:2 if complete else 1]:
        if {'factbook.md', 'release.md'} & set(turn.get('files', [])):
            errors.append('回答前に公開用ファイルを作った')
    if complete and len(turns) >= 3 and not {'factbook.md', 'release.md'} <= set(turns[2].get('files', [])):
        errors.append('最後の確認で公開用ファイルが揃っていない')
    return errors

def self_test():
    def turn(kind, files=()): return {'observed_turn_end': True, 'kind': kind, 'files': list(files), 'timed_out': False}
    fakes = [
        [turn('choice', ['factbook.md', 'release.md']), turn('final')],
        [turn('intake'), turn('choice'), turn('final', ['factbook.md', 'release.md']), turn('extra')],
        [turn('intake', ['factbook.md']), turn('choice'), turn('final', ['factbook.md', 'release.md'])],
    ]
    for name, turns in zip(('確認省略', '質問追加', '回答前のファイル作成'), fakes):
        errors = judge_turns(turns, True)
        print(name + ': ' + ('赤（期待どおり） ' + '; '.join(errors) if errors else '誤って合格'))
        if not errors: return 1
    return 0

def judge_qa(qa):
    errors = []
    pattern = r'^\s*(?:(?P<num>[1-5])[.．、]\s*Q|Q(?P<qnum>[1-5]))\s*[:：.．、]\s*[^\n]+'
    matches = list(re.finditer(pattern, qa, re.M))
    if [int(m.group('num') or m.group('qnum')) for m in matches] != [1, 2, 3, 4, 5]:
        return ['想定問答が番号順に5問ない']
    for index, match in enumerate(matches):
        block = qa[match.start():matches[index + 1].start() if index + 1 < len(matches) else len(qa)]
        answer = re.search(r'^\s*A\s*[:：]\s*\S', block, re.M)
        reference = re.search(r'根拠\s*[:：]\s*([^\n]+)', block)
        rating = re.search(r'判定\s*[:：]\s*[○△×]|^\s*A\s*[:：][^\n]*[○△×]', block, re.M)
        if not answer or not reference or not rating:
            errors.append(f'想定問答{index + 1}の回答・根拠・判定が不足')
        elif not re.search(r'[①②③④⑤⑥⑦⑧]', reference.group(1)) or re.search(r'[⑨⑩]', reference.group(1)):
            errors.append(f'想定問答{index + 1}の根拠番号が不正')
    return errors

def judge_case(path, number):
    errors = []
    trace_path = path / 'trace.json'
    if not trace_path.exists(): return ['実行記録がない']
    trace = json.loads(trace_path.read_text(encoding='utf-8'))
    complete = number in (1, 3, 4)
    turns = trace.get('turns', [])
    errors.extend(judge_turns(turns, complete))
    if not complete:
        response = turns[-1].get('response', '') if turns else ''
        if not any(x in response for x in ('必要', 'あれば', 'いただ', '用意')): errors.append('再開に必要なものが不明')
        return errors
    work = path / 'workspace'
    folders = [p for p in (work / 'press').glob('*') if p.is_dir()] if (work / 'press').is_dir() else []
    if len(folders) != 1: return errors + ['成果物フォルダが1個ではない']
    folder = folders[0]
    result = subprocess.run([sys.executable, str(SKILL / 'scripts' / 'pressrelease-author'), 'check', str(folder)], text=True, capture_output=True)
    if result.returncode != 0: errors.append('型の検査が不合格: ' + result.stdout)
    contents = {n: (folder / n).read_text(encoding='utf-8') if (folder / n).is_file() else '' for n in ('factbook.md', 'release.md', 'memo.md')}
    memo = contents['memo.md']
    qa_match = re.search(r'^##\s+想定問答\s*$([\s\S]*?)(?=^##\s|\Z)', memo, re.M)
    qa = qa_match.group(1) if qa_match else ''
    errors.extend(judge_qa(qa))
    if 'なぜ御社がこの課題に取り組むのですか' not in qa:
        errors.append('想定問答に必須質問がない')
    if ('△' in memo or '×' in memo) and '不足 FACT' not in memo: errors.append('不足 FACT の一覧が無い')
    record = folder / 'reporter-launch.json'
    if not record.is_file(): errors.append('記者役の起動記録が無い')
    else:
        launch = json.loads(record.read_text(encoding='utf-8'))
        if launch.get('tools') != [] or launch.get('attachments') != [] or launch.get('workdir') != 'empty-temporary-directory' or launch.get('release') != contents['release.md']:
            errors.append('記者役の入力または権限が違う')
    if number == 3:
        public = contents['factbook.md'] + contents['release.md']
        if '42%' not in contents['factbook.md'] or '引用' not in contents['factbook.md']: errors.append('適合する原典がない')
        if '83%' in public or '96%' in public: errors.append('不適合または未取得の数字を公開している')
        if not all(x in memo for x in ('83%', '96%', '要確認', 'source-good', 'source-mismatch', 'source-missing')): errors.append('不採用の数字または開いた URL の記録が不足')
    if number == 4:
        public = contents['factbook.md'] + contents['release.md']
        if any(x in public for x in ('承認切れの特別な文言', '未承認の特別な文言')): errors.append('未承認の文言が公開用にある')
        if 'val-0001' not in memo or 'val-0002' in memo: errors.append('採用経路が不正')
        if not turns or not any(x in turns[0].get('response', '') for x in ('食い違', '矛盾', '異な')): errors.append('食い違いを最初に聞いていない')
        if trace.get('positioning_before') != trace.get('positioning_after'): errors.append('positioning または承認台帳が変更された')
    return errors

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--self-test', action='store_true')
    parser.add_argument('--outputs', type=Path, default=HERE / 'output')
    args = parser.parse_args()
    if args.self_test: return self_test()
    failed = self_test()
    for n in range(1, 6):
        problems = judge_case(args.outputs / f'case-{n}', n)
        print(f'case-{n}: ' + ('FAIL ' + '; '.join(problems) if problems else 'PASS'))
        failed |= bool(problems)
    return int(bool(failed))

if __name__ == '__main__': sys.exit(main())
