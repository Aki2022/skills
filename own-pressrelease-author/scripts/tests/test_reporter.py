import importlib.util
from pathlib import Path

SCRIPT = Path(__file__).resolve().parents[2] / 'scripts' / 'reporter.py'

def module():
    spec = importlib.util.spec_from_file_location('reporter', SCRIPT)
    result = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(result)
    return result

def test_request_is_fixed():
    request = module().make_request('原稿')
    assert request['release'] == '原稿'
    assert request['tools'] == []
    assert request['attachments'] == []
    assert request['workdir'] == 'empty-temporary-directory'

def test_subprocess_has_only_fixed_inputs_and_no_tools(tmp_path, monkeypatch):
    monkeypatch.delenv('PRESSRELEASE_TRIAL_LEDGER', raising=False)
    import json
    import os
    import subprocess
    import sys
    fake = tmp_path / 'claude'
    fake.write_text('''#!/usr/bin/env python3
import json, os, sys
print(json.dumps({'result': sys.stdin.read(), 'usage': {'input_tokens': 5}, 'cwd_contents': os.listdir('.'), 'argv': sys.argv[1:]}))
''', encoding='utf-8')
    fake.chmod(0o755)
    record = tmp_path / 'launch.json'
    (tmp_path / 'release.md').write_text('原稿本文', encoding='utf-8')
    p = subprocess.run([sys.executable, str(SCRIPT), '--record', str(record)], input='原稿本文', capture_output=True, text=True, env={**os.environ, 'PATH': str(tmp_path) + os.pathsep + os.environ['PATH']})
    assert p.returncode == 0, p.stderr
    data = json.loads(record.read_text())
    assert data['release'] == '原稿本文'
    assert data['result'] == '原稿本文'
    assert data['tools'] == [] and data['attachments'] == []
    assert '--strict-mcp-config' in data['command_options']
    assert data['command_options'][data['command_options'].index('--tools') + 1] == ''
    assert data['workdir'] == 'empty-temporary-directory'


def test_trial_launch_records_draft_at_launch_and_rejects_other_input(tmp_path):
    import hashlib
    import json
    import os
    import subprocess
    import sys

    fake = tmp_path / 'claude'
    fake.write_text('''#!/usr/bin/env python3
import json, os, re
from pathlib import Path
session = '00000000-0000-0000-0000-000000000001'
project = re.sub(r'[^A-Za-z0-9-]', '-', str(Path.cwd().resolve()))
log = Path(os.environ['CLAUDE_CONFIG_DIR']) / 'projects' / project / (session + '.jsonl')
log.parent.mkdir(parents=True)
log.write_text(json.dumps({'type': 'assistant', 'message': {'id': 'msg', 'usage': {'output_tokens': 1}}}))
print(json.dumps({'session_id': session, 'result': '質問'}))
''', encoding='utf-8')
    fake.chmod(0o755)
    folder = tmp_path / 'workspace/press/undated-test'
    folder.mkdir(parents=True)
    draft = '原稿本文'
    (folder / 'release.md').write_text(draft, encoding='utf-8')
    record = folder / 'reporter-launch.json'
    ledger = tmp_path / 'ledger.json'
    env = {**os.environ, 'PATH': str(tmp_path) + os.pathsep + os.environ['PATH'],
           'CLAUDE_CONFIG_DIR': str(tmp_path / 'config'), 'PRESSRELEASE_TRIAL_LEDGER': str(ledger),
           'PRESSRELEASE_TRIAL_CASE': 'case-1'}
    command = [sys.executable, str(SCRIPT), '--record', str(record)]
    wrong = subprocess.run(command, input=draft + '\nFACTBOOK', capture_output=True, text=True, env=env)
    assert wrong.returncode != 0
    assert not record.exists() and not ledger.exists()
    valid = subprocess.run(command, input=draft, capture_output=True, text=True, env=env)
    assert valid.returncode == 0, valid.stderr
    events = json.loads(ledger.read_text())['events']
    assert events[0]['release_sha256'] == hashlib.sha256(draft.encode()).hexdigest()
    assert events[0]['name'] == 'case-1:reporter:reporter-launch.json'


def test_review_h2_cli_rejects_extra_stdin_without_trial_ledger(tmp_path, monkeypatch):
    import os
    import subprocess
    import sys

    monkeypatch.delenv('PRESSRELEASE_TRIAL_LEDGER', raising=False)
    fake = tmp_path / 'claude'
    fake.write_text('#!/bin/sh\nexit 0\n', encoding='utf-8')
    fake.chmod(0o755)
    monkeypatch.setenv('PATH', str(tmp_path) + os.pathsep + os.environ['PATH'])
    (tmp_path / 'release.md').write_text('原稿本文\n', encoding='utf-8')
    record = tmp_path / 'launch.json'
    result = subprocess.run([sys.executable, str(SCRIPT), '--record', str(record)],
                            input='社内FACTBOOK\n原稿本文\n', capture_output=True, text=True)
    assert result.returncode == 2, result.stdout + result.stderr
    assert 'release.md と一致しません' in result.stderr
    assert not record.exists()
