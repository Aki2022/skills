import importlib.util
from pathlib import Path
import pytest

SCRIPT = Path(__file__).resolve().parents[2] / 'scripts' / 'reporter.py'

def module():
    spec = importlib.util.spec_from_file_location('reporter', SCRIPT)
    result = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(result)
    return result

def test_reject_factbook_in_input():
    with pytest.raises(ValueError):
        module().make_request('原稿', extra_input='FACTBOOK の秘密')

def test_reject_working_directory():
    with pytest.raises(ValueError):
        module().make_request('原稿', workdir='/some/folder')

def test_request_is_fixed():
    request = module().make_request('原稿')
    assert request['release'] == '原稿'
    assert request['tools'] == []
    assert request['attachments'] == []
    assert request['workdir'] == 'empty-temporary-directory'

def test_subprocess_has_only_fixed_inputs_and_no_tools(tmp_path):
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
    p = subprocess.run([sys.executable, str(SCRIPT), '--record', str(record)], input='原稿本文', capture_output=True, text=True, env={**os.environ, 'PATH': str(tmp_path) + os.pathsep + os.environ['PATH']})
    assert p.returncode == 0, p.stderr
    data = json.loads(record.read_text())
    assert data['release'] == '原稿本文'
    assert data['result'] == '原稿本文'
    assert data['tools'] == [] and data['attachments'] == []
    assert '--strict-mcp-config' in data['command_options']
    assert data['command_options'][data['command_options'].index('--tools') + 1] == ''
    assert data['workdir'] == 'empty-temporary-directory'
