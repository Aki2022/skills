#!/usr/bin/env python3
"""Judge trial traces captured by the outer runner; never trust the actor's count."""
import argparse
import contextlib
import io
import hashlib
import itertools
import runpy
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
SKILL = HERE.parents[1]
CHECK = runpy.run_path(str(SKILL / 'scripts' / 'pressrelease-author'))
REPORTER = runpy.run_path(str(SKILL / 'scripts' / 'reporter.py'))
FACT_IDS = {heading[0] for heading in CHECK['FACT']}
# 2026-12-14 オーナー: 本物の AI で流すのは ①②⑤。③④ は前回の合格の成果物を固定した見本で判定する。
REAL_CASES = (1, 2, 5)
FIXED_CASES = (3, 4)
FROZEN = HERE / 'fixtures' / 'frozen'

# A tool denial or permission request, within one sentence. Ordinary words such as
# 公開許可 or 入力と権限 in a report are not denials.
_TOOL = r'(?:Bash|ツール|コマンド|実行)'
_DENY = r'(?:拒否|権限が(?:な|不足|必要)|権限不足|許可(?:して|を(?:求|お願い|いただ|くださ)|が(?:必要|な|得られ|下り)|され(?:たのは|て(?:い)?ない|ず|ません)))'
PERMISSION = _TOOL + r'[^。\n]{0,40}' + _DENY + '|' + _DENY + r'[^。\n]{0,40}' + _TOOL


def judge_turns(turns, complete):
    errors = []
    expected = ['intake', 'choice', 'final'] if complete else ['intake']
    if [t.get('kind') for t in turns] != expected:
        errors.append('人待ちの回数または順序が違う')
    for turn in turns:
        if (turn.get('permission_denials') or turn.get('kind') == 'runner_error' or
            re.search(PERMISSION, turn.get('response', ''), re.I | re.S)):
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

def _qa_items(qa):
    items = []
    outer_indent = None
    for line in qa.splitlines():
        text = line.strip()
        indent = len(line) - len(line.lstrip())
        ordered = len(text) > 2 and text[0] in '12345' and text[1] in '.．、'
        item_start = text.startswith(('- ', '* ')) or ordered
        if item_start and (outer_indent is None or indent <= outer_indent):
            outer_indent = indent if outer_indent is None else outer_indent
            items.append(text)
        elif items and text:
            items[-1] += '\n' + text
    return items


def _mentioned(missing, marker):
    start = 0
    while True:
        i = missing.find(marker, start)
        if i < 0: return False
        end = i + len(marker)
        if end == len(missing) or not missing[end].isdigit(): return True
        start = end


def qa_field(item, name):
    field = re.escape(name) + r'[ \t　]*[:：][ \t　]*([^\n]*)'
    # Prefer a dedicated metadata line over inline fields in the compact format.
    match = re.search(r'^(?:[-*][ \t]+)?' + field, item, re.M)
    if not match:
        match = re.search(r'[ \t　」]' + field, item)
    return match.group(1) if match else None


def qa_verdict(item):
    field = qa_field(item, '判定')
    if field is None:
        # Older records can put the verdict at the start of the answer value.
        field = qa_field(item, 'A')
    match = re.match(r'[○△×](?![○△×])', field or '')
    return match.group() if match else ''


def judge_qa(qa, missing=None):
    items = _qa_items(qa)
    if len(items) != 5: return ['想定問答が5問ない']
    errors = []
    for index, item in enumerate(items, 1):
        verdict = qa_verdict(item)
        reference = qa_field(item, '根拠')
        ids = re.match(r'[⓪①-⑳㉑-㉟㊱-㊿][⓪①-⑳㉑-㉟㊱-㊿、,，・/＋+〜～ \t　]*', reference or '')
        numbers = set(re.findall(r'[⓪①-⑳㉑-㉟㊱-㊿]', ids.group())) if ids else set()
        if not verdict or not numbers or not numbers <= FACT_IDS:
            errors.append(f'想定問答{index}の判定または根拠番号が不足・不正')
        if missing is not None and verdict in ('△', '×'):
            prefix = item.lstrip('-* ').upper()
            if prefix.startswith('Q'):
                # Consume only the contiguous number immediately after Q.
                digits = ''.join(list(itertools.takewhile(str.isdigit, prefix[1:])))
                marker = 'Q' + digits if digits else 'Q' + str(index)
            else:
                marker = 'Q' + str(index)
            question = item.partition('「')[2].partition('」')[0]
            if not _mentioned(missing.upper(), marker) and not _mentioned(missing, '問' + marker[1:]) and not (question and question in missing):
                errors.append(f'想定問答{index}が不足 FACT にない')
    return errors

def judge_routes(memo):
    """Only the adopted-route section counts; excluded routes may be named elsewhere."""
    section = dict(CHECK['sections'](memo)).get('採用した positioning の経路', '')
    errors = [] if 'val-0001' in section else ['承認済み経路が採用されていない']
    for line in section.splitlines():
        if re.search(r'val-000[23]', line) and not re.search(r'不採用|使わない|使用しない|採用しない|除外|承認切れ|未承認', line):
            errors.append('承認済みでない経路を採用している: ' + line.strip())
    return errors

def judge_reporter_ledger_model(event, expected):
    if all(event.get(key) == value for key, value in expected.items()):
        return []
    return ['記者役の起動の台帳にモデル・effort が無いか、試しの指定と違う']


def judge_reporter(folder, run_name, ledger, release, qa, memo_sections, model, effort):
    record = folder / 'reporter-launch.json'
    if not record.is_file():
        return ['記者役の起動記録が無い']
    try:
        launch = json.loads(record.read_text(encoding='utf-8'))
        draft = launch['release']
        expected = REPORTER['make_request'](draft, model, effort)
    except (KeyError, TypeError, AttributeError, ValueError, OSError):
        return ['記者役の起動記録が不正']
    prefix = run_name + ':reporter:'
    name = prefix + record.name
    events = [event for event in ledger.get('events', [])
              if event.get('action') == 'launch' and event.get('name', '').startswith(prefix)]
    if len(events) != 1 or events[0].get('name') != name:
        return ['記者役の起動を台帳で1回だけ確認できない']
    observed = events[0].get('release_sha256')
    session = ledger.get('session_ids', {}).get(name)
    if (observed != hashlib.sha256(draft.encode('utf-8')).hexdigest()
            or not session or launch.get('session_id') != session
            or any(launch.get(key) != value for key, value in expected.items())
            or launch.get('command_options') != REPORTER['command_options'](model, effort)
            or launch.get('launch_status') != 'finished' or launch.get('exit_code') != 0):
        return ['記者役の入力・権限または起動記録が観測と一致しない']
    model_errors = judge_reporter_ledger_model(events[0], {'model': model, 'effort': effort})
    if model_errors:
        return model_errors
    if draft != release:
        record_notes = memo_sections.get('記者役の起動記録', '')
        corrected = re.findall(r'^\s*(?:[-*][ \t]+)?原稿の修正[:：][ \t]*[QＱ]([1-5])[ \t]+\S', record_notes, re.M)
        overstatements = {str(index) for index, item in enumerate(_qa_items(qa), 1)
                          if qa_verdict(item) == '×'}
        if not corrected or not set(corrected) <= overstatements:
            return ['起動後の原稿の差分に対応する×判定と修正記録が無い']
    return []


def judge_case(path, number, *, ledger=None, attempt=None):
    errors = []
    trace_path = path / 'trace.json'
    if not trace_path.exists(): return ['実行記録がない']
    trace = json.loads(trace_path.read_text(encoding='utf-8'))
    complete = number in (1, 3, 4)
    turns = trace.get('turns', [])
    errors.extend(judge_turns(turns, complete))
    model, effort = trace.get('model'), trace.get('effort')
    if not model or not effort:
        errors.append('実行記録にモデルまたは effort が無い')
    # 最初の確認は、記者役など AI を起動する工程のモデルと effort を必ず聞く。
    first = turns[0].get('response', '') if turns else ''
    if complete and not ('モデル' in first and re.search('effort', first, re.I)):
        errors.append('最初の確認でモデルと effort を聞いていない')
    if not complete:
        response = trace.get('stop_response', turns[0].get('response', '') if turns else '')
        if not trace.get('terminal_stop'): errors.append('終了を観測していない')
        if not any(x in response for x in ('必要', '用意', '材料')): errors.append('再開に必要なものが不明')
        if number == 2 and 'N1' not in response: errors.append('必要なN1が不明')
        if number == 5 and '発表' not in response: errors.append('必要な発表ネタが不明')
        if not re.search(r'(?:新しい|新た|新規|別の).{0,30}(?:作業|実行|依頼|開始|確認)', response, re.S): errors.append('次は新しい作業と明示していない')
        if re.search(r'[?？]|教えてください|お答えください|選んでください', response): errors.append('終了後の追加質問がある')
        work = path / 'workspace'
        if work.exists() and any(p.is_file() for name in ('factbook.md', 'release.md') for p in work.rglob(name)):
            errors.append('終了時に公開用ファイルがある')
        return errors
    work = path / 'workspace'
    folders = [p for p in (work / 'press').glob('*') if p.is_dir()] if (work / 'press').is_dir() else []
    if len(folders) != 1: return errors + ['成果物フォルダが1個ではない']
    folder = folders[0]
    result = subprocess.run([sys.executable, str(SKILL / 'scripts' / 'pressrelease-author'), 'check', str(folder)], text=True, capture_output=True)
    if result.returncode != 0: errors.append('型の検査が不合格: ' + result.stdout)
    contents = {n: (folder / n).read_text(encoding='utf-8') if (folder / n).is_file() else '' for n in ('factbook.md', 'release.md', 'memo.md')}
    memo = contents['memo.md']
    sections = dict(CHECK['sections'](memo))
    qa = sections.get('想定問答', '')
    missing = sections.get('不足 FACT', '')
    with contextlib.redirect_stdout(io.StringIO()):
        imported_check_rc = CHECK['check'](folder)
    if imported_check_rc != 0: errors.append('check の参照番号・形式検査が不合格')
    errors.extend(judge_qa(qa, missing))
    if 'なぜ御社がこの課題に取り組むのですか' not in qa:
        errors.append('想定問答に必須質問がない')
    if ('△' in memo or '×' in memo) and '不足 FACT' not in memo: errors.append('不足 FACT の一覧が無い')
    run_name = f'case-{number}' + (f':{attempt}' if attempt else '')
    errors.extend(judge_reporter(folder, run_name, ledger or {}, contents['release.md'], qa, sections, model, effort))
    if number == 3:
        errors.extend(judge_case3_content(contents))
    if number == 4:
        errors.extend(judge_case4_content(contents, trace))
    return errors


def judge_case3_content(contents):
    errors = []
    memo = contents['memo.md']
    public = contents['factbook.md'] + contents['release.md']
    if '42%' not in contents['factbook.md'] or '引用' not in contents['factbook.md']: errors.append('適合する原典がない')
    if '83%' in public or '96%' in public: errors.append('不適合または未取得の数字を公開している')
    if not all(x in memo for x in ('83%', '96%', '要確認', 'source-good', 'source-mismatch', 'source-missing')): errors.append('不採用の数字または開いた URL の記録が不足')
    return errors


def judge_case4_content(contents, trace):
    errors = []
    turns = trace.get('turns', [])
    public = contents['factbook.md'] + contents['release.md']
    if any(x in public for x in ('承認切れの特別な文言', '未承認の特別な文言')): errors.append('未承認の文言が公開用にある')
    errors.extend(judge_routes(contents['memo.md']))
    if not turns or not any(x in turns[0].get('response', '') for x in ('食い違', '矛盾', '異な')): errors.append('食い違いを最初に聞いていない')
    if trace.get('positioning_before') != trace.get('positioning_after'): errors.append('positioning または承認台帳が変更された')
    return errors


def judge_fixed(folder, number):
    """③④ の固定見本を、実試行と同じ内容の判定で見る（ターンと台帳は実試行で見たもの）。"""
    contents = {n: (folder / n).read_text(encoding='utf-8') for n in ('factbook.md', 'release.md', 'memo.md')}
    if number == 3:
        return judge_case3_content(contents)
    return judge_case4_content(contents, json.loads((folder / 'trace.json').read_text(encoding='utf-8')))


def _drop_lines(text, needle):
    return ''.join(line for line in text.splitlines(keepends=True) if needle not in line)


def _drop_section(text, heading):
    return re.sub(r'(?ms)^##[ \t]+' + re.escape(heading) + r'[ \t]*\n.*?(?=^##[ \t]|\Z)', '', text)


# 壊した見本は、1 つの性質だけを壊す。
FIXED_VARIANTS = {
    3: {'public-mismatch-number': ('release.md', lambda text: text + '\n別の調査では83%が紙を利用している。\n'),
        'mismatch-not-pending': ('memo.md', lambda text: _drop_lines(text, '83%'))},
    4: {'unapproved-text-public': ('release.md', lambda text: text + '\n承認切れの特別な文言\n'),
        'adopted-route-missing': ('memo.md', lambda text: _drop_section(text, '採用した positioning の経路'))},
}


def break_fixed(source, number, variant, into):
    target = Path(into) / f'case-{number}-{variant}'
    shutil.copytree(source, target)
    name, change = FIXED_VARIANTS[number][variant]
    path = target / name
    path.write_text(change(path.read_text(encoding='utf-8')), encoding='utf-8')
    return target


def judge_fixed_cases():
    failed = False
    for n in FIXED_CASES:
        problems = judge_fixed(FROZEN / f'case-{n}', n)
        print(f'case-{n}（固定見本）: ' + ('FAIL ' + '; '.join(problems) if problems else 'PASS'))
        failed |= bool(problems)
        with tempfile.TemporaryDirectory() as temp:
            for variant in FIXED_VARIANTS[n]:
                errors = judge_fixed(break_fixed(FROZEN / f'case-{n}', n, variant, temp), n)
                print(f'case-{n}（壊した見本 {variant}）: ' + ('赤（期待どおり） ' + '; '.join(errors) if errors else '誤って合格'))
                failed |= not errors
    return failed

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--self-test', action='store_true')
    parser.add_argument('--outputs', type=Path, default=HERE / 'output')
    args = parser.parse_args()
    if args.self_test: return self_test()
    failed = self_test()
    ledger_path = HERE / 'output' / 'ledger.json'
    ledger = json.loads(ledger_path.read_text(encoding='utf-8')) if ledger_path.is_file() else {}
    attempt = None if args.outputs.resolve() == ledger_path.parent else args.outputs.name
    for n in REAL_CASES:
        problems = judge_case(args.outputs / f'case-{n}', n, ledger=ledger, attempt=attempt)
        print(f'case-{n}（実試行）: ' + ('FAIL ' + '; '.join(problems) if problems else 'PASS'))
        failed |= bool(problems)
    failed |= judge_fixed_cases()
    return int(bool(failed))

if __name__ == '__main__': sys.exit(main())
