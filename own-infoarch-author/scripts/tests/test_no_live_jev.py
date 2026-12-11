"""The safety net itself: a test can never reach the live Jev/TypeSafe service, with or without a key file on the machine."""
import json
import subprocess
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))

import claim_judge as cj  # noqa: E402
import classify  # noqa: E402
from conftest import LiveJevCall  # noqa: E402
from test_check import write_repo  # noqa: E402


def test_the_clients_post_is_blocked_in_every_test():
    with pytest.raises(LiveJevCall):
        classify._post({}, 'k', 1)


def test_a_default_key_file_in_home_is_never_read(tmp_path, monkeypatch):
    home = tmp_path / 'home'
    (home / '.config/typesafe').mkdir(parents=True)
    (home / '.config/typesafe/api-key').write_text('canary-not-a-real-key', encoding='utf-8')
    monkeypatch.setenv('HOME', str(home))
    with pytest.raises(classify.ClassificationError, match='auth-unavailable'):
        classify.read_api_key()


def test_a_run_without_a_transport_double_does_not_reach_the_service(tmp_path):
    root = tmp_path / 'repo'
    write_repo(root)
    subprocess.run(['git', 'init', '-q', str(root)], check=True)
    usage = tmp_path / 'usage.json'
    usage.write_text(json.dumps({'schema_version': 1, 'attempted_judgments': 0, 'batches': []}), encoding='utf-8')
    cs = {'schema': 1, 'scope': 's', 'items': [{'id': 'a', 'text': '無料で試せます', 'sources': [{'ref': 'docs/x.md', 'text': '無料で試せます。'}]}]}
    out = cj.run(root, cs, execute=True, usage_path=usage)     # no transport: must stop at the key, never at the network
    assert out['exit_code'] == 2 and 'auth-unavailable' in out['reason']
