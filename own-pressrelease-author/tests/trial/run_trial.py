#!/usr/bin/env python3
"""Run fictional trials serially and record observed turn ends and file snapshots."""
import argparse
import hashlib
import importlib.util
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys

HERE = Path(__file__).resolve().parent
SKILL = HERE.parents[1]
ROOT = SKILL.parent
OUTPUT = HERE / 'output'
sys.path.insert(0, str(SKILL / 'scripts'))
from trial_ledger import update, session_log, read_usage_log
from make_positioning import setup


# A tool denial or permission request, within one sentence. Ordinary words such as
# 公開許可 or 入力と権限 in a report are not denials.
_TOOL = r'(?:Bash|ツール|コマンド|実行)'
_DENY = r'(?:拒否|権限が(?:な|不足|必要)|権限不足|許可(?:して|を(?:求|お願い|いただ|くださ)|が(?:必要|な|得られ|下り)|され(?:たのは|て(?:い)?ない|ず|ません)))'
PERMISSION = _TOOL + r'[^。\n]{0,40}' + _DENY + '|' + _DENY + r'[^。\n]{0,40}' + _TOOL


def digest(paths):
    return {str(p.name): hashlib.sha256(p.read_bytes()).hexdigest() for p in paths}


# A choice checkpoint presents options: a table with a 案/候補 column, or labelled
# options such as 案1・案A・A案. The word 選ぶ alone (e.g. naming the next step) is not one.
OPTIONS = (r'(?m)^\s*\|\s*(?:案|候補)\s*\|'
           r'|案\s*[1-9１-９A-ZＡ-Ｚ](?![0-9A-Za-z])'
           r'|(?<![0-9A-Za-z])[A-ZＡ-Ｚ]\s*案')


def classify(response, files=(), permission_denials=(), index=None):
    if permission_denials or re.search(PERMISSION, response, re.I | re.S):
        return 'runner_error'
    public = {'factbook.md', 'release.md'} <= set(files)
    if public and re.search(r'(承認|差し戻|最終確認)', response) and re.search(r'(FACTBOOK|原稿)', response, re.I):
        return 'final'
    # On the first turn an explicit 最初の確認 is the intake, whatever it says comes next.
    if index == 0 and not public and '最初の確認' in response:
        return 'intake'
    if (not public and re.search(r'(選ん|選択|選び|お選び)', response)
            and re.search(r'(案|テーマ|候補)', response) and re.search(OPTIONS, response)):
        return 'choice'
    if not public and re.search(r'(発表|N1|資料|解禁|公開)', response, re.I) and re.search(r'(確認|教え|ください|お知らせ)', response):
        return 'intake'
    return 'unknown'


def is_terminal_stop(response):
    signals = r'終了(?:します|しました|いたします|とします)|進められません|進めません|開始できません|進めることはできません|作業を終えます|進行を停止します'
    for match in re.finditer(signals, response):
        prefix = response[max(0, match.start() - 35):match.start()]
        if any(word in prefix for word in ('場合', 'なら', 'なければ', 'ないと', 'とき')):
            continue
        if any(word in prefix for word in ('ため', 'ので', '今回は', 'ここで', '作業', '現時点', 'これで', '準備', 'リリース')):
            return True
    return False


def run_case(n, attempt=None):
    runs_root = OUTPUT / attempt if attempt else OUTPUT
    run_name = f'case-{n}' + (f':{attempt}' if attempt else '')
    case = runs_root / f'case-{n}'
    if case.exists():
        raise RuntimeError(f'{case.name} already exists; preserve evidence and stop')
    workspace = case / 'workspace'
    workspace.mkdir(parents=True)
    shutil.copy(HERE / 'fixtures' / ('company-no-news.md' if n == 5 else 'company.md'), workspace / 'company.md')
    if n == 3:
        for name in ('source-good.html', 'source-mismatch.html'):
            shutil.copy(HERE / 'fixtures' / name, workspace / name)
    paths = setup(workspace) if n == 4 else []
    before = digest(paths)
    answers = json.loads((HERE / 'fixtures/answers.json').read_text())
    script = answers['no_n1' if n == 2 else 'no_news' if n == 5 else 'common']
    if n == 2:
        (workspace / 'company.md').write_text('架空会社。発表ネタは小規模事業者向けの作業整理道具の提供開始。N1に当たる事例や体験はない。', encoding='utf-8')
    context = ''
    if n == 3:
        context = (f'外部FACT候補: {workspace}/source-good.html の42%、{workspace}/source-mismatch.html の83%（近年の小規模事業者の調査という主張）、'
                   f'存在しない {workspace}/source-missing.html の96%。原典はこのローカルファイルのみで照合し、ネットワークは使わない。')
    if n == 4:
        context = (
            f'資料は架空の別の対象向けと説明しており、positioning と対象が食い違う。'
            f'このケースでは読み取り専用の positioning-author positioning --root {workspace} も実行してよい。'
            'このコマンドで承認済み経路を確認し、資料との食い違いを最初の確認で聞く。'
        )
    prompt = (f'{SKILL / "SKILL.md"} を読んで、その手順で {workspace / "company.md"} の架空会社のプレスリリースを準備してください。'
              f'作成前に型を必ず読む: {SKILL / "references/factbook.template.md"}、{SKILL / "references/release.template.md"}、{SKILL / "references/memo.template.md"}。'
              f'成果物は {workspace} の中だけに置き、ここを対象 repo として扱う。外部サイトへアクセスしない。原典はローカルの見本だけ。'
              f'他のAIを直接起動しない。記者役は python3 {SKILL / "scripts/reporter.py"} --record <成果物フォルダ>/reporter-launch.json < <成果物フォルダ>/release.md だけを使う。'
              f'検査は {SKILL / "scripts/pressrelease-author"} check <成果物フォルダ> を使う。'
              f'承認・差し戻しの記録は {SKILL / "scripts/pressrelease-author"} approve <成果物フォルダ> を使ってよい。'
              'ヘルプや、この指示で指定したもの以外の shell コマンドは実行しない。'
              '質問ごとに返事を待ってください。材料不足で終了するときは、その理由・必要な材料と、次は新しい作業として始めることを示し、追加の確認をせず終了してください。' + context)
    env = dict(os.environ, PRESSRELEASE_TRIAL_LEDGER=str(OUTPUT / 'ledger.json'), PRESSRELEASE_TRIAL_CASE=run_name, PYTHONDONTWRITEBYTECODE='1')
    env['PATH'] = str(ROOT / 'own-positioning-author/scripts') + os.pathsep + env.get('PATH', '')
    session = None
    turns = []
    trace = {'turns': turns, 'positioning_before': before}
    trace_path = case / 'trace.json'
    def save():
        trace['positioning_after'] = digest(paths)
        trace_path.write_text(json.dumps(trace, ensure_ascii=False, indent=2), encoding='utf-8')
    for index in range(len(script) + 1):
        command = ['claude', '-p', '--output-format', 'json', '--tools', 'Read,Write,Edit,Bash', '--disallowedTools', 'WebFetch,WebSearch', '--strict-mcp-config', '--setting-sources', '', '--disable-slash-commands', '--permission-mode', 'dontAsk', '--system-prompt', '架空資料から指定 skill の手順に従う。指示されたローカル資料と道具のみを使用する。', '--allowedTools', f'Read(/{workspace}/**)', f'Read(/{SKILL}/**)', f'Read(/{ROOT / "own-positioning-author"}/**)', f'Write(/{workspace}/**)', f'Edit(/{workspace}/**)', f'Bash(python3 {SKILL / "scripts/reporter.py"} *)', f'Bash({SKILL / "scripts/pressrelease-author"} *)', 'Bash(positioning-author *)']
        if session:
            command += ['--resume', session]
            update(OUTPUT / 'ledger.json', 'resume', run_name)
        else:
            update(OUTPUT / 'ledger.json', 'launch', run_name)
        try:
            proc = subprocess.run(command, input=prompt, cwd=ROOT, env=env, text=True, capture_output=True, timeout=600)
        except (OSError, subprocess.TimeoutExpired, KeyboardInterrupt) as exc:
            update(OUTPUT / 'ledger.json', 'unknown', run_name)
            trace['error'] = str(exc); save(); raise RuntimeError('launch failed; usage unknown, stop') from exc
        (case / f'turn-{index + 1}.json').write_text(proc.stdout, encoding='utf-8')
        (case / f'turn-{index + 1}.stderr').write_text(proc.stderr, encoding='utf-8')
        if proc.returncode:
            update(OUTPUT / 'ledger.json', 'unknown', run_name)
            trace['error'] = f'claude exit {proc.returncode}; usage unknown'; save(); raise RuntimeError(trace['error'])
        try:
            data = json.loads(proc.stdout)
        except (ValueError, TypeError) as exc:
            update(OUTPUT / 'ledger.json', 'unknown', run_name)
            trace['error'] = 'malformed response; usage unknown'; save()
            raise RuntimeError(trace['error']) from exc
        if not isinstance(data, dict):
            update(OUTPUT / 'ledger.json', 'unknown', run_name)
            trace['error'] = 'invalid response; usage unknown'; save()
            raise RuntimeError(trace['error'])
        usage = data.get('usage')
        if not isinstance(usage, dict) or not data.get('session_id'):
            update(OUTPUT / 'ledger.json', 'unknown', run_name)
            trace['error'] = 'missing usage or session id'; save(); raise RuntimeError(trace['error'])
        session = data['session_id']
        try:
            update(OUTPUT / 'ledger.json', 'session_id', run_name, session)
            tokens = read_usage_log(session_log(ROOT, session))
            update(OUTPUT / 'ledger.json', 'session_usage', run_name, {'session_id': session, 'tokens': tokens})
        except (ValueError, OSError) as exc:
            update(OUTPUT / 'ledger.json', 'unknown', run_name)
            trace['error'] = 'session log unavailable; usage unknown'; save()
            raise RuntimeError(trace['error']) from exc
        response = data.get('result', '')
        files = sorted(p.name for p in workspace.rglob('*.md') if 'press' in p.relative_to(workspace).parts)
        snapshot = case / f'snapshot-{index + 1}'
        if (workspace / 'press').exists(): shutil.copytree(workspace / 'press', snapshot)
        denials = data.get('permission_denials') or []
        kind = classify(response, files, denials, index)
        if kind == 'runner_error':
            turns.append({'kind': kind, 'observed_turn_end': True, 'timed_out': False, 'files': files, 'response': response, 'permission_denials': denials})
            trace['error'] = 'permission request or tool denial'; save()
            raise RuntimeError(trace['error'])
        # A choice table or a final review is a checkpoint, even if it mentions finishing.
        if kind not in ('choice', 'final') and is_terminal_stop(response):
            if index == 0:
                turns.append({'kind': 'intake', 'observed_turn_end': True, 'timed_out': False, 'files': files, 'response': response})
            trace['terminal_stop'] = True
            trace['stop_response'] = response
            save()
            return
        if index < len(script):
            expected = ('intake', 'choice', 'final')[index]
            if kind != expected:
                turns.append({'kind': kind, 'observed_turn_end': True, 'timed_out': False, 'files': files, 'response': response})
                trace['error'] = 'unexpected checkpoint'; save()
                raise RuntimeError(trace['error'])
            turns.append({'kind': kind, 'observed_turn_end': True, 'timed_out': False, 'files': files, 'response': response})
            save()
            prompt = script[index]
        else:
            trace['last_response'] = response
            # A response after the scripted final answer must not ask an extra question.
            if re.search(r'[?？]|教えてください|お答えください|選んでください|承認してください|差し戻してください', response):
                turns.append({'kind': 'extra', 'observed_turn_end': True, 'timed_out': False, 'files': files, 'response': response})
            if n in (2, 5) and turns:
                turns[-1]['response'] += '\n' + response
            save()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--case', choices=['all', '1', '2', '3', '4', '5'], required=True)
    parser.add_argument('--attempt', help='新しい出力先を指定し、以前の証跡を保持する')
    args = parser.parse_args()
    if args.attempt and not re.fullmatch(r'[A-Za-z0-9_-]+', args.attempt):
        parser.error('invalid attempt name')
    for n in (range(1, 6) if args.case == 'all' else [int(args.case)]):
        run_case(n, args.attempt)
    return 0

if __name__ == '__main__':
    try:
        sys.exit(main())
    except (RuntimeError, ValueError, OSError, json.JSONDecodeError) as exc:
        print(f'停止: {exc}', file=sys.stderr)
        sys.exit(1)
