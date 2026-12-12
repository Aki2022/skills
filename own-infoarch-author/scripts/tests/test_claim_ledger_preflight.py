"""Jev is asked only after the judgment ledger is known to accept the answers.

History (generic): a live smoke ran claim_gate on a page whose --repo was not a git repository. Each --execute paid Jev for a full step,
then judgment_ledger.py refused to record ("requires valid current policy and matching input evidence"), so every rerun paid again for
the same judgments and the message never named the cause. Now the ledger's own preconditions are checked before any call, and the
stage stops as not-run (exit 2) naming the cause, with no Jev call.
"""
import os
import subprocess
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))

import claim_judge as cj  # noqa: E402
from test_claim_judge import claim_set, item, key, repo, run, source, stub, usage, write_repo  # noqa: E402,F401


def never(*a, **k):
    pytest.fail('Jev was asked although the ledger cannot record the answers')


def test_a_repo_that_is_not_git_stops_before_any_call_and_names_the_cause(tmp_path):
    root = tmp_path / 'plain'
    write_repo(root)                                                    # same files as the git fixture, but no `git init`
    r = run(root, tmp_path, claim_set(item()), transport=never)
    assert r['exit_code'] == 2 and r['status'] == 'not-run', r
    assert 'git' in r['reason'] and 'Jev は呼んでいない' in r['reason'], r['reason']


def test_a_symlinked_ledger_stops_before_any_call(repo, tmp_path):
    import judge
    path = judge.layer_paths.path(repo, 'judgments')
    path.parent.mkdir(parents=True, exist_ok=True)
    target = tmp_path / 'elsewhere.json'
    target.write_text('{}', encoding='utf-8')
    os.symlink(target, path)
    r = run(repo, tmp_path, claim_set(item()), transport=never)
    assert r['exit_code'] == 2 and 'symlink' in r['reason'], r['reason']


def test_without_execute_the_estimate_still_works_outside_git(tmp_path):
    # The free estimate must not demand a git repo: only paying needs a ledger that records.
    root = tmp_path / 'plain'
    write_repo(root)
    r = run(root, tmp_path, claim_set(item()), execute=False, transport=never)
    assert r['exit_code'] == 2 and '台帳に無い判定' in r['reason'], r['reason']


def test_a_git_repo_still_records_and_passes(repo, tmp_path):
    calls = []
    r = run(repo, tmp_path, claim_set(item()), transport=stub(calls=calls, default=0.0))
    assert r['exit_code'] == 0 and calls, r
