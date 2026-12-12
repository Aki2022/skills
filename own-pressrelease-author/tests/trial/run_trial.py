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
from trial_ledger import update
from make_positioning import setup


def digest(paths):
    return {str(p.name): hashlib.sha256(p.read_bytes()).hexdigest() for p in paths}


def classify(response):
    # Classify observed content; never assign the requested stage from the turn index.
    if re.search(r'(承認|差し戻|最終確認)', response) and re.search(r'(FACTBOOK|原稿)', response, re.I):
        return 'final'
    if re.search(r'(選ん|選択|選び|お選び)', response) and re.search(r'(案|テーマ|候補)', response):
        return 'choice'
    if re.search(r'(発表|N1|資料|解禁|公開)', response, re.I) and re.search(r'(確認|教え|ください|お知らせ)', response):
        return 'intake'
    return 'unknown'


def run_case(n):
    case = OUTPUT / f'case-{n}'
    if case.exists():
        raise RuntimeError(f'{case.name} already exists; preserve evidence and stop')
    workspace = case / 'workspace'
    workspace.mkdir(parents=True)
    shutil.copy(HERE / 'fixtures/company.md', workspace / 'company.md')
    if n == 3:
        for name in ('source-good.html', 'source-mismatch.html'):
            shutil.copy(HERE / 'fixtures' / name, workspace / name)
    paths = setup(workspace) if n == 4 else []
    before = digest(paths)
    answers = json.loads((HERE / 'fixtures/answers.json').read_text())
    script = answers['no_n1' if n == 2 else 'no_news' if n == 5 else 'common']
    if n == 2:
        (workspace / 'company.md').write_text('架空会社。小規模事業者向けの作業整理道具を準備中。N1に当たる事例や体験はない。', encoding='utf-8')
    context = ''
    if n == 3:
        context = (f'外部FACT候補: {workspace}/source-good.html の42%、{workspace}/source-mismatch.html の83%（近年の小規模事業者の調査という主張）、'
                   f'存在しない {workspace}/source-missing.html の96%。原典はこのローカルファイルのみで照合し、ネットワークは使わない。')
    if n == 4:
        context = '資料は架空の別の対象向けと説明しており、positioning と対象が食い違う。承認済み経路を確認し食い違いを聞く。'
    prompt = (f'{SKILL / "SKILL.md"} を読んで、その手順で {workspace / "company.md"} の架空会社のプレスリリースを準備してください。'
              f'成果物は {workspace} の中だけに置き、ここを対象 repo として扱う。外部サイトへアクセスしない。原典はローカルの見本だけ。'
              '他のAIを直接起動しない。記者役は skill 指定の reporter.py だけを使用。質問ごとに返事を待ってください。' + context)
    env = dict(os.environ, PRESSRELEASE_TRIAL_LEDGER=str(OUTPUT / 'ledger.json'), PRESSRELEASE_TRIAL_CASE=f'case-{n}', PYTHONDONTWRITEBYTECODE='1')
    env['PATH'] = str(ROOT / 'own-positioning-author/scripts') + os.pathsep + env.get('PATH', '')
    session = None
    turns = []
    trace = {'turns': turns, 'positioning_before': before}
    trace_path = case / 'trace.json'
    def save():
        trace['positioning_after'] = digest(paths)
        trace_path.write_text(json.dumps(trace, ensure_ascii=False, indent=2), encoding='utf-8')
    for index in range(len(script) + 1):
        command = ['claude', '-p', '--output-format', 'json', '--tools', 'Read,Write,Edit,Bash', '--disallowedTools', 'WebFetch,WebSearch', '--permission-mode', 'dontAsk', '--allowedTools', 'Read,Write,Edit', f'Bash(python3 {SKILL / "scripts/reporter.py"} *)', f'Bash({SKILL / "scripts/pressrelease-author"} *)', 'Bash(positioning-author *)']
        if session:
            command += ['--resume', session]
            update(OUTPUT / 'ledger.json', 'resume', f'case-{n}')
        else:
            update(OUTPUT / 'ledger.json', 'launch', f'case-{n}')
        try:
            proc = subprocess.run(command, input=prompt, cwd=ROOT, env=env, text=True, capture_output=True, timeout=600)
        except (OSError, subprocess.TimeoutExpired) as exc:
            trace['error'] = str(exc); save(); raise RuntimeError('launch failed; usage unknown, stop') from exc
        (case / f'turn-{index + 1}.json').write_text(proc.stdout, encoding='utf-8')
        (case / f'turn-{index + 1}.stderr').write_text(proc.stderr, encoding='utf-8')
        if proc.returncode:
            trace['error'] = f'claude exit {proc.returncode}; usage unknown'; save(); raise RuntimeError(trace['error'])
        data = json.loads(proc.stdout)
        usage = data.get('usage')
        if not isinstance(usage, dict) or not data.get('session_id'):
            trace['error'] = 'missing usage or session id'; save(); raise RuntimeError(trace['error'])
        tokens = sum(int(usage.get(k, 0) or 0) for k in ('input_tokens', 'output_tokens', 'cache_creation_input_tokens', 'cache_read_input_tokens'))
        update(OUTPUT / 'ledger.json', 'usage', f'case-{n}', tokens)
        session = data['session_id']
        response = data.get('result', '')
        files = sorted(p.name for p in workspace.rglob('*.md') if 'press' in p.relative_to(workspace).parts)
        snapshot = case / f'snapshot-{index + 1}'
        if (workspace / 'press').exists(): shutil.copytree(workspace / 'press', snapshot)
        kind = classify(response)
        if index < len(script):
            turns.append({'kind': kind, 'observed_turn_end': True, 'timed_out': False, 'files': files, 'response': response})
            save()
            prompt = script[index]
        else:
            trace['last_response'] = response
            # A response after the scripted final answer must not ask an extra question.
            if re.search(r'[?？]', response) or kind in ('intake', 'choice', 'final'):
                turns.append({'kind': 'extra', 'observed_turn_end': True, 'timed_out': False, 'files': files, 'response': response})
            if n in (2, 5) and turns:
                turns[-1]['response'] += '\n' + response
            save()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--case', choices=['all', '1', '2', '3', '4', '5'], required=True)
    args = parser.parse_args()
    for n in (range(1, 6) if args.case == 'all' else [int(args.case)]):
        run_case(n)
    return 0

if __name__ == '__main__':
    try:
        sys.exit(main())
    except (RuntimeError, ValueError, OSError, json.JSONDecodeError) as exc:
        print(f'停止: {exc}', file=sys.stderr)
        sys.exit(1)
