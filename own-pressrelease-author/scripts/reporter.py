#!/usr/bin/env python3
"""Launch a context-free reporter with only a release and a fixed role."""
import argparse
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

ROLE = 'あなたは独立した記者です。渡されたプレスリリースの本文だけを読み、取材の質問を日本語で5問だけ作ってください。1問は必ず「なぜ御社がこの課題に取り組むのですか」としてください。質問だけを番号付きで出力してください。'

def make_request(release, *, extra_input=None, workdir=None):
    if extra_input is not None or workdir is not None:
        raise ValueError('原稿以外の入力と作業フォルダは渡せません')
    if not release.strip():
        raise ValueError('原稿が空です')
    return {'role': ROLE, 'release': release, 'tools': [], 'attachments': [], 'workdir': 'empty-temporary-directory'}

def main():
    parser = argparse.ArgumentParser(description='原稿を標準入力から受け取り、記者役を起動する')
    parser.add_argument('--record', required=True, type=Path, help='起動記録の保存先')
    args = parser.parse_args()
    req = make_request(sys.stdin.read())
    if args.record.exists():
        raise SystemExit('起動記録が既にあります。上書きしません')
    command = ['claude', '-p', '--tools', '', '--strict-mcp-config', '--setting-sources', '', '--disable-slash-commands', '--no-session-persistence', '--system-prompt', ROLE, '--output-format', 'json']
    with tempfile.TemporaryDirectory(prefix='press-reporter-') as temp:
        if any(Path(temp).iterdir()):
            raise RuntimeError('記者役の作業場所が空ではありません')
        req['command_options'] = command[1:]
        req['launch_status'] = 'starting'
        with args.record.open('x', encoding='utf-8') as out:
            json.dump(req, out, ensure_ascii=False, indent=2)
        ledger_path = os.environ.get('PRESSRELEASE_TRIAL_LEDGER')
        ledger_name = os.environ.get('PRESSRELEASE_TRIAL_CASE', 'case') + ':reporter:' + args.record.name
        if ledger_path:
            from trial_ledger import update
            update(ledger_path, 'launch', ledger_name)
        try:
            result = subprocess.run(command, input=req['release'], text=True, capture_output=True, cwd=temp, timeout=300)
        except (OSError, subprocess.TimeoutExpired) as exc:
            req['launch_status'] = 'failed'
            req['error'] = str(exc)
            args.record.write_text(json.dumps(req, ensure_ascii=False, indent=2), encoding='utf-8')
            print(str(exc), file=sys.stderr)
            return 1
        req['launch_status'] = 'finished'
        req['exit_code'] = result.returncode
        try:
            response = json.loads(result.stdout)
            req['usage'] = response.get('usage', {})
            req['result'] = response.get('result', '')
        except (ValueError, AttributeError):
            req['result'] = result.stdout
        args.record.write_text(json.dumps(req, ensure_ascii=False, indent=2), encoding='utf-8')
        if ledger_path:
            usage = req.get('usage', {})
            tokens = sum(int(usage.get(k, 0) or 0) for k in ('input_tokens', 'output_tokens', 'cache_creation_input_tokens', 'cache_read_input_tokens'))
            update(ledger_path, 'usage', ledger_name, tokens)
        print(req['result'])
        if result.stderr: print(result.stderr, file=sys.stderr)
        return result.returncode

if __name__ == '__main__':
    sys.exit(main())
