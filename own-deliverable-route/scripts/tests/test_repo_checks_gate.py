"""The ship gate needs a fresh `repo-checks` receipt for the current tree; without one the route does not say ready.

`required_runs.mjs repoChecksGate` reads the receipt that `repo_checks.mjs run` wrote and the tree that `git commit` would record now. It is
a ship blocker (like samples and open facts), not part of `required-runs`: the machine gate and the judges come before the page is placed in
the repository, the ship line comes after. Missing, stale, unmeasured, failed and not-checkable are each a different word in the line; only a
receipt for this very tree with every declared check at exit 0 (or an explicit `none` with a reason) is `passed`. All fixtures are invented.
"""
import json
import subprocess
import sys
from pathlib import Path

import pytest

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from test_outline_check import SCRIPTS, failed, mod_eval, node, outline_yaml, page_html, pw_dir, run_check, work  # noqa: F401,E402
from test_repo_checks import CLI, DECL_REL, decl, git, make_repo, plain_git, run_cli  # noqa: F401,E402

TREE, OTHER = 'a' * 40, 'b' * 40
PLAIN_CSS = 'body{margin:0;font:16px sans-serif}'          # no colour literals: the colour-source check needs design tokens, which this repo does not have


def gate(runs, tree=TREE, unstaged=(), why=None):
    ctx = {'tree': tree, 'unstaged': list(unstaged), 'untracked': [], **({'why': why} if why else {})}
    return mod_eval('required_runs.mjs', f'M.repoChecksGate({json.dumps(runs)}, {json.dumps(ctx)})')


def good(**over):
    run = {'exit_code': 0, 'command': 'node repo_checks.mjs run', 'tree': TREE, 'mode': 'checks',
           'checks': [{'id': 'a', 'exit_code': 0, 'log': 'l/a.log'}], 'contexts': {'state': 'not-checked'}}
    run.update(over)
    return {'repo-checks': run}


# ================================================================ pure: every state is its own word

def test_green_a_receipt_for_this_tree_with_every_check_at_zero_passes():
    g = gate(good())
    assert g['state'] == 'passed' and g['blocks'] is False and g['checks'] == [{'id': 'a', 'exit_code': 0, 'log': 'l/a.log'}]


def test_green_an_explicit_none_with_a_reason_passes_and_says_so():
    g = gate(good(mode='none', none_reason='a scratch repo with no CI', checks=[]))
    assert g['state'] == 'passed' and g['mode'] == 'none' and 'a scratch repo with no CI' in g['detail']


@pytest.mark.parametrize('runs, want', [
    ({}, 'missing'),                                                                    # no receipt
    (good(command='true'), 'missing'),                                                  # not written by repo_checks.mjs (a hand-made receipt)
    (good(exit_code=2), 'unmeasured'),                                                  # could not run (nothing declared, no git, ...)
    (good(exit_code=1, checks=[{'id': 'a', 'exit_code': 1, 'log': 'l'}]), 'failed'),
    (good(tree=OTHER), 'stale'),                                                        # a receipt for another tree
    (good(tree=None), 'stale'),
    (good(exit_code=7), 'unmeasured'),                                                  # an exit code nobody defines
    (good(checks=[{'id': 'a', 'exit_code': 1, 'log': 'l'}]), 'unmeasured'),            # exit 0 but a listed check is red: the receipt contradicts itself
    (good(mode='none', none_reason='  ', checks=[]), 'unmeasured'),                    # none without a reason
    (good(mode='checks', checks=[]), 'unmeasured'),                                    # claims checks, lists none
])
def test_red_each_way_the_evidence_can_be_missing_is_a_blocker_with_its_own_state(runs, want):
    g = gate(runs)
    assert g['state'] == want and g['blocks'] is True, g
    assert g['detail']


def test_red_an_edit_to_a_tracked_file_after_staging_makes_the_receipt_stale_even_for_the_same_tree():
    g = gate(good(), unstaged=['site/page.html'])
    assert g['state'] == 'stale' and 'site/page.html' in g['detail']


def test_red_no_tree_to_compare_is_unchecked_never_passed():
    g = gate(good(), tree=None, why='git の作業ツリーではない')
    assert g['state'] == 'unchecked' and g['blocks'] is True and 'git' in g['detail']


# ================================================================ the ship line (outline_check)

def ship_check(pw, work, tmp_path, repo, runs=None, receipts_name='rec.json'):
    rec = tmp_path / receipts_name
    if runs is not None:
        rec.write_text(json.dumps({'schema': 1, 'runs': runs}), encoding='utf-8')
    extra = ['--repo', repo] + (['--receipts', rec] if runs is not None or rec.exists() else [])
    return run_check(pw, work, page_html(css=PLAIN_CSS), outline=outline_yaml(), extra=extra)


def test_red_without_a_receipt_the_ship_line_is_blocked_and_says_why(pw_dir, work, tmp_path):
    repo = make_repo(tmp_path, declaration=decl(none='no CI here'))
    rc, d, out = ship_check(pw_dir, work, tmp_path, repo)
    assert rc == 0, out                                                                  # the page itself is fine: exit code unchanged
    assert d['ship']['state'] == 'blocked' and d['ship']['items'] == ['repo checks missing'], d['ship']
    assert d['blockers']['repo_checks'] == 1 and d['repo_checks']['state'] == 'missing'
    assert out.strip().splitlines()[-1] == 'ship: blocked (repo checks missing)'
    assert 'repo_checks.mjs' in out, 'the report says which command to run'


def test_red_a_repo_that_declared_nothing_is_told_to_declare_in_the_ship_report_not_passed(pw_dir, work, tmp_path):
    repo = make_repo(tmp_path)
    rec = tmp_path / 'rec.json'
    assert run_cli(repo, rec)[0] == 2
    rc, d, out = ship_check(pw_dir, work, tmp_path, repo, runs=json.loads(rec.read_text())['runs'])
    assert d['ship']['state'] == 'blocked' and d['repo_checks']['state'] == 'unmeasured'
    assert DECL_REL in out and '宣言' in out, out


def test_green_after_a_real_run_for_this_tree_the_ship_line_is_ready(pw_dir, work, tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ok', 'run': ['true']}]))
    rec = tmp_path / 'rec.json'
    assert run_cli(repo, rec)[0] == 0
    rc, d, out = ship_check(pw_dir, work, tmp_path, repo, runs=json.loads(rec.read_text())['runs'])
    assert rc == 0, out
    assert d['ship']['state'] == 'ready' and d['ship']['items'] == [] and d['blockers']['repo_checks'] == 0 and d['repo_checks']['state'] == 'passed' and d['repo_checks']['tree'] == git(repo, 'write-tree')
    assert d['repo_checks']['checks'][0]['id'] == 'ok'
    assert len(d['ship']['notes']) == 1 and '突き合わせ未実施' in d['ship']['notes'][0], 'ready, but it says the required status checks were not cross-checked'
    assert out.strip().splitlines()[-1].startswith('ship: ready') and '突き合わせ未実施' in out.strip().splitlines()[-1]


def test_green_with_the_required_status_checks_cross_checked_the_ship_line_is_plain_ready(pw_dir, work, tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ok', 'run': ['true'], 'ci': 'build / ok'}]))
    rec = tmp_path / 'rec.json'
    ctx = tmp_path / 'ctx.json'
    ctx.write_text(json.dumps(['build / ok']), encoding='utf-8')
    assert run_cli(repo, rec, '--contexts', ctx)[0] == 0
    rc, d, out = ship_check(pw_dir, work, tmp_path, repo, runs=json.loads(rec.read_text())['runs'])
    assert d['ship'] == {'state': 'ready', 'line': 'ship: ready', 'items': [], 'notes': []}, d['ship']


def test_red_a_required_status_check_with_no_declaration_blocks_the_ship_line(pw_dir, work, tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ok', 'run': ['true'], 'ci': 'build / ok'}]))
    rec = tmp_path / 'rec.json'
    ctx = tmp_path / 'ctx.json'
    ctx.write_text(json.dumps(['build / ok', 'css / generated-fresh']), encoding='utf-8')
    assert run_cli(repo, rec, '--contexts', ctx)[0] == 1
    rc, d, out = ship_check(pw_dir, work, tmp_path, repo, runs=json.loads(rec.read_text())['runs'])
    assert d['ship']['items'] == ['repo checks failed'] and 'css / generated-fresh' in d['repo_checks']['detail'], d['repo_checks']


def test_red_staging_another_change_after_the_run_makes_the_receipt_stale(pw_dir, work, tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ok', 'run': ['true']}]))
    rec = tmp_path / 'rec.json'
    assert run_cli(repo, rec)[0] == 0
    (repo / 'late.txt').write_text('new page text\n', encoding='utf-8')
    git(repo, 'add', 'late.txt')
    rc, d, out = ship_check(pw_dir, work, tmp_path, repo, runs=json.loads(rec.read_text())['runs'])
    assert d['ship']['items'] == ['repo checks stale'] and d['repo_checks']['state'] == 'stale', d['ship']


def test_red_a_tracked_file_edited_after_the_run_is_stale_too(pw_dir, work, tmp_path):
    repo = make_repo(tmp_path, {'page.txt': 'one\n'}, decl([{'id': 'ok', 'run': ['true']}]))
    rec = tmp_path / 'rec.json'
    assert run_cli(repo, rec)[0] == 0
    (repo / 'page.txt').write_text('two\n', encoding='utf-8')                            # not staged: `commit -a` would ship it untested
    rc, d, out = ship_check(pw_dir, work, tmp_path, repo, runs=json.loads(rec.read_text())['runs'])
    assert d['repo_checks']['state'] == 'stale' and 'page.txt' in d['repo_checks']['detail']


def test_committing_the_tested_tree_keeps_the_receipt_fresh(pw_dir, work, tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ok', 'run': ['true']}]))
    (repo / 'page.txt').write_text('p\n', encoding='utf-8')
    git(repo, 'add', 'page.txt')
    rec = tmp_path / 'rec.json'
    assert run_cli(repo, rec)[0] == 0
    git(repo, 'commit', '-q', '-m', 'ship')                                              # the tree recorded is the tree tested
    rc, d, out = ship_check(pw_dir, work, tmp_path, repo, runs=json.loads(rec.read_text())['runs'])
    assert d['ship']['state'] == 'ready', d['ship']


def test_red_a_failing_repo_check_blocks_the_ship_line_and_names_the_check(pw_dir, work, tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'generated-fresh', 'run': ['false']}]))
    rec = tmp_path / 'rec.json'
    assert run_cli(repo, rec)[0] == 1
    rc, d, out = ship_check(pw_dir, work, tmp_path, repo, runs=json.loads(rec.read_text())['runs'])
    assert d['ship']['items'] == ['repo checks failed'] and 'generated-fresh' in d['repo_checks']['detail'], d['repo_checks']


def test_red_a_hand_made_receipt_is_not_evidence(pw_dir, work, tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ok', 'run': ['true']}]))
    rec = tmp_path / 'rec.json'
    rc = subprocess.run(['node', str(SCRIPTS / 'required_runs.mjs'), 'record', str(rec), 'repo-checks', '--', 'true']).returncode
    assert rc == 0
    rc, d, out = ship_check(pw_dir, work, tmp_path, repo, runs=json.loads(rec.read_text())['runs'])
    assert d['repo_checks']['state'] == 'missing' and d['ship']['state'] == 'blocked'


def test_red_without_repo_the_ship_line_is_not_ready_either(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(css=PLAIN_CSS), outline=outline_yaml())
    assert d['ship']['state'] == 'blocked' and d['ship']['items'] == ['repo checks unchecked'], d['ship']
    assert d['blockers']['repo_checks'] == 1 and '--repo' in d['repo_checks']['detail']


def test_red_a_repo_that_is_not_a_git_work_tree_is_unchecked(pw_dir, work, tmp_path):
    plain = tmp_path / 'plain'
    plain.mkdir()
    rc, d, out = ship_check(pw_dir, work, tmp_path, plain)
    assert d['repo_checks']['state'] == 'unchecked' and d['ship']['state'] == 'blocked'


def test_an_unfinished_run_in_another_sense_does_not_change_the_exit_code_of_the_page_checks(pw_dir, work, tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'generated-fresh', 'run': ['false']}]))
    rec = tmp_path / 'rec.json'
    run_cli(repo, rec)
    rc, d, out = ship_check(pw_dir, work, tmp_path, repo, runs=json.loads(rec.read_text())['runs'])
    assert rc == 0 and d['ok'] is True                                                   # judging is not held by the repo check: it comes later in the route
