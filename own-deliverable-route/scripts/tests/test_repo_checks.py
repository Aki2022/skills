"""repo_checks.mjs: the repository's own required checks run in a clean checkout of the tree to be pushed, and the run leaves a receipt.

Observed (a real product run, generic description): the route declared a page ready after every route check was green; the repository's own
required CI check then failed after merge. The repository commits a generated file and CI checks that it equals a fresh build. New page text
changed what the generator picks up, so the committed file was stale. The route never ran the repository's own gates, and running them in the
work tree was misleading too: the locally built deploy output sat inside the generator's content glob, so a local rebuild differed from CI's
clean checkout.

Decision: the repository declares its checks (a committed file, argv arrays, or an explicit `none` with a reason). `repo_checks.mjs run` makes a
temporary checkout of the exact tree that `git commit` would record (HEAD plus what is staged), with no untracked or ignored file, runs the
declared commands there, and writes a receipt bound to the tree hash: each command's exit code and a log path. Nothing is declared: stop and
say so, never a pass. All fixtures are invented; the "checks" are `true`, `false` and a small script that compares a generated file.
"""
import json
import os
import re
import subprocess
import sys
import threading
from pathlib import Path

import pytest

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from test_outline_check import SCRIPTS, mod_eval, node  # noqa: E402

CLI = SCRIPTS / 'repo_checks.mjs'
LAYOUT = json.loads((SCRIPTS.parents[1] / 'own-design-author/references/layer-paths.json').read_text(encoding='utf-8'))
DECL_REL = LAYOUT['entries']['repo_checks']
GIT_ENV = {'GIT_CONFIG_GLOBAL': os.devnull, 'GIT_CONFIG_SYSTEM': os.devnull, 'GIT_AUTHOR_NAME': 't', 'GIT_AUTHOR_EMAIL': 'tester',
           'GIT_COMMITTER_NAME': 't', 'GIT_COMMITTER_EMAIL': 'tester'}


@pytest.fixture(autouse=True)
def plain_git(monkeypatch):
    for k, v in GIT_ENV.items():
        monkeypatch.setenv(k, v)


def git(repo, *args, check=True):
    r = subprocess.run(['git', '-C', str(repo), *args], capture_output=True, text=True)
    if check:
        assert r.returncode == 0, r.stderr
    return r.stdout.strip()


def decl(checks=None, none=None, **extra):
    doc = {'schema': 1, **extra}
    if checks is not None:
        doc['checks'] = checks
    if none is not None:
        doc['none'] = none
    return json.dumps(doc)


def make_repo(tmp_path, files=None, declaration=None, commit=True, name='repo'):
    """A git repo with `files` committed. `declaration` (a JSON text) is written at the declared place and committed with them."""
    repo = tmp_path / name
    repo.mkdir()
    git(repo, 'init', '-q')
    body = dict(files or {'README': 'x\n'})
    if declaration is not None:
        body[DECL_REL] = declaration
    for rel, text in body.items():
        p = repo / rel
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(text, encoding='utf-8')
    if commit:
        git(repo, 'add', '-A')
        git(repo, 'commit', '-q', '-m', 'init')
    return repo


def run_cli(repo, receipts, *extra, sub='run'):
    r = subprocess.run(['node', str(CLI), sub, '--repo', str(repo), '--receipts', str(receipts), *map(str, extra)], capture_output=True, text=True)
    return r.returncode, r.stdout, r.stderr


def receipt(path):
    return json.loads(Path(path).read_text(encoding='utf-8'))['runs']['repo-checks']


# the reported shape: a committed generated file that CI compares with a fresh build; the generator reads every file under site/
GEN = 'cat $(find site -type f | sort) | tr -s " " "\\n" | sort -u\n'
COMPARE = ['sh', '-c', 'sh gen.sh | cmp -s - generated.out']


def generator_repo(tmp_path, committed_output):
    files = {'site/page.txt': 'alpha beta\n', 'gen.sh': GEN, 'generated.out': committed_output, '.gitignore': 'site/out/\n'}
    return make_repo(tmp_path, files, decl([{'id': 'generated-fresh', 'run': COMPARE, 'ci': 'build / generated-fresh'}]))


def leak_local_build_output(repo):
    """A locally built deploy output inside the generator's glob: ignored by git, present only in this work tree."""
    out = repo / 'site' / 'out'
    out.mkdir()
    (out / 'page.html').write_text('gamma\n', encoding='utf-8')


# ================================================================ nothing declared: stop and say so, never a pass

def test_red_a_repo_that_declares_nothing_stops_with_the_declare_message_and_a_failed_receipt(tmp_path):
    repo = make_repo(tmp_path)
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 2, err
    assert DECL_REL in err and 'none' in err and '宣言' in err, err
    r = receipt(tmp_path / 'r.json')
    assert r['exit_code'] == 2 and not r.get('checks'), r


def test_red_a_declaration_that_is_not_in_the_tree_is_not_a_declaration(tmp_path):
    repo = make_repo(tmp_path)
    (repo / DECL_REL).parent.mkdir(parents=True, exist_ok=True)
    (repo / DECL_REL).write_text(decl(none='no gates here'), encoding='utf-8')          # written, but not staged: CI would not see it
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 2 and 'git add' in err, err
    git(repo, 'add', '-A')
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 0, err


def test_an_explicit_none_with_a_reason_passes_and_the_receipt_keeps_the_reason(tmp_path):
    repo = make_repo(tmp_path, declaration=decl(none='a static scratch repo with no CI'))
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 0, err
    r = receipt(tmp_path / 'r.json')
    assert r['exit_code'] == 0 and r['mode'] == 'none' and r['none_reason'] == 'a static scratch repo with no CI' and r['tree'] == git(repo, 'write-tree')


@pytest.mark.parametrize('text', [
    decl(none=''), decl(none='   '), decl(none=5),                                                      # none needs a reason
    decl(checks=[{'id': 'a', 'run': ['true']}], none='both'),                                           # one or the other
    decl(), decl(checks=[]),                                                                            # neither / empty
    decl(checks=[{'id': 'a', 'run': 'true'}]), decl(checks=[{'id': 'a', 'run': []}]),                  # a shell string, an empty argv
    decl(checks=[{'id': 'a', 'run': ['true', 3]}]), decl(checks=[{'id': 'a'}]), decl(checks=['true']),
    decl(checks=[{'id': 'A b', 'run': ['true']}]),                                                      # id is kebab-case
    decl(checks=[{'id': 'a', 'run': ['true']}, {'id': 'a', 'run': ['true']}]),                          # duplicate id
    decl(checks=[{'id': 'a', 'run': ['true'], 'surprise': 1}]), decl(checks=[{'id': 'a', 'run': ['true']}], extra_key=1),
    decl(checks=[{'id': 'a', 'run': ['true'], 'timeout_seconds': 0}]), decl(checks=[{'id': 'a', 'run': ['true'], 'setup': ['npm ci']}]),
    json.dumps({'checks': [{'id': 'a', 'run': ['true']}]}), '{not json', '[]',                           # no schema, not JSON, not an object
])
def test_red_a_declaration_that_is_not_in_the_documented_shape_is_refused(tmp_path, text):
    repo = make_repo(tmp_path, declaration=text)
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 2, err
    assert receipt(tmp_path / 'r.json')['exit_code'] == 2


# ================================================================ the commands run, and each exit code is kept

def test_every_declared_check_runs_and_each_exit_code_and_log_is_recorded(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([
        {'id': 'ok-one', 'run': ['sh', '-c', 'echo hello-from-ok']}, {'id': 'bad-one', 'run': ['sh', '-c', 'echo boom >&2; exit 7']}, {'id': 'ok-two', 'run': ['true']}]))
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 1, err
    r = receipt(tmp_path / 'r.json')
    assert r['exit_code'] == 1 and [(c['id'], c['exit_code']) for c in r['checks']] == [('ok-one', 0), ('bad-one', 7), ('ok-two', 0)], r
    logs = {c['id']: (tmp_path / c['log']).read_text(encoding='utf-8') for c in r['checks']}
    assert 'hello-from-ok' in logs['ok-one'] and 'boom' in logs['bad-one']
    assert 'bad-one' in err and '7' in err, 'the human report names the red check'


def test_all_green_gives_exit_0_and_a_receipt_bound_to_the_tree_and_the_declaration(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ok', 'run': ['true'], 'ci': 'build / ok'}]))
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 0, err
    r = receipt(tmp_path / 'r.json')
    assert r['exit_code'] == 0 and r['mode'] == 'checks' and r['tree'] == git(repo, 'write-tree') and r['head'] == git(repo, 'rev-parse', 'HEAD')
    assert 'repo_checks.mjs' in r['command'] and r['checks'][0]['ci'] == ['build / ok'] and len(r['declaration_sha256']) == 64


def test_a_command_that_cannot_start_is_red_not_skipped(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ghost', 'run': ['no-such-binary-for-this-test']}]))
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 1, err
    assert receipt(tmp_path / 'r.json')['checks'][0]['exit_code'] != 0


def test_setup_commands_run_first_and_a_failed_setup_makes_the_check_red_without_running_it(tmp_path):
    marker = tmp_path / 'ran'
    repo = make_repo(tmp_path, declaration=decl([
        {'id': 'needs-setup', 'setup': [['sh', '-c', 'exit 3']], 'run': ['sh', '-c', f'touch {marker}']},
        {'id': 'setup-ok', 'setup': [['sh', '-c', 'echo prepared > prepared.txt']], 'run': ['sh', '-c', 'test -f prepared.txt']}]))
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 1, err
    first, second = receipt(tmp_path / 'r.json')['checks']
    assert first['exit_code'] != 0 and first['stage'] == 'setup' and not marker.exists()
    assert second['exit_code'] == 0


def test_a_check_that_runs_longer_than_its_timeout_is_red(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'slow', 'run': ['sleep', '30'], 'timeout_seconds': 1}]))
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 1, err
    c = receipt(tmp_path / 'r.json')['checks'][0]
    assert c['exit_code'] != 0 and c['timed_out'] is True


# ================================================================ clean checkout: what CI would see, not what the work tree holds

def test_the_reported_shape_a_check_that_passes_in_the_dirty_tree_but_fails_in_a_clean_checkout_is_red(tmp_path):
    # the committed generated file was built while a local deploy output sat inside the generator's glob
    repo = generator_repo(tmp_path, 'alpha\nbeta\ngamma\n')
    leak_local_build_output(repo)
    local = subprocess.run(COMPARE, cwd=repo)
    assert local.returncode == 0, 'in the dirty tree the check is green (this is what made the route say ready)'
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 1, err
    assert receipt(tmp_path / 'r.json')['checks'][0]['exit_code'] != 0, 'the route uses the clean result'


def test_the_reverse_a_check_that_fails_in_the_dirty_tree_but_passes_in_a_clean_checkout_is_green(tmp_path):
    repo = generator_repo(tmp_path, 'alpha\nbeta\n')
    leak_local_build_output(repo)
    assert subprocess.run(COMPARE, cwd=repo).returncode != 0, 'a local rebuild differs from CI: the misleading local result'
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 0, err
    assert receipt(tmp_path / 'r.json')['checks'][0]['exit_code'] == 0


def test_untracked_and_ignored_files_are_absent_from_the_checkout(tmp_path):
    repo = make_repo(tmp_path, {'.gitignore': 'built/\n', 'a.txt': 'a\n'}, decl([{'id': 'no-leaks', 'run': ['sh', '-c', 'test ! -e built/x && test ! -e stray.txt && test -f a.txt']}]))
    (repo / 'built').mkdir()
    (repo / 'built' / 'x').write_text('x', encoding='utf-8')
    (repo / 'stray.txt').write_text('x', encoding='utf-8')
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 0, err
    w = receipt(tmp_path / 'r.json')['worktree']
    assert 'stray.txt' in w['untracked'], 'the receipt says what was left out'


def test_what_is_staged_is_in_the_checkout_and_what_is_only_edited_is_not(tmp_path):
    repo = make_repo(tmp_path, {'staged.txt': 'old\n', 'edited.txt': 'old\n'}, decl([{'id': 'sees-index', 'run': ['sh', '-c', 'grep -q new staged.txt && grep -q old edited.txt']}]))
    (repo / 'staged.txt').write_text('new\n', encoding='utf-8')
    git(repo, 'add', 'staged.txt')
    (repo / 'edited.txt').write_text('new\n', encoding='utf-8')                  # edited after staging: would be committed by `commit -a`, but is not what was tested
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 0, err
    r = receipt(tmp_path / 'r.json')
    assert r['tree'] == git(repo, 'write-tree') and r['worktree']['unstaged'] == ['edited.txt']


def test_the_checks_run_in_the_temporary_checkout_with_ci_set_and_it_is_removed_afterwards(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'where', 'run': ['sh', '-c', 'pwd; echo ci=$CI']}]))
    before = (git(repo, 'status', '--porcelain'), git(repo, 'write-tree'))
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 0, err
    c = receipt(tmp_path / 'r.json')['checks'][0]
    log = (tmp_path / c['log']).read_text(encoding='utf-8')
    where = log.splitlines()[0]
    assert os.path.realpath(where) != os.path.realpath(repo) and not os.path.realpath(where).startswith(os.path.realpath(repo) + os.sep), 'not inside the work tree'
    assert 'ci=true' in log
    assert not Path(where).exists(), 'the temporary checkout is removed'
    assert len(git(repo, 'worktree', 'list').splitlines()) == 1
    assert (git(repo, 'status', '--porcelain'), git(repo, 'write-tree')) == before, 'the repo itself is untouched'


def test_a_rerun_that_cannot_run_replaces_an_earlier_green_receipt(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ok', 'run': ['true']}]))
    assert run_cli(repo, tmp_path / 'r.json')[0] == 0
    git(repo, 'rm', '-q', '--cached', DECL_REL)                                   # the declaration leaves the tree
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 2 and receipt(tmp_path / 'r.json')['exit_code'] == 2


def test_not_a_git_work_tree_and_a_repo_without_a_commit_are_not_runs(tmp_path):
    plain = tmp_path / 'plain'
    plain.mkdir()
    rc, out, err = run_cli(plain, tmp_path / 'r1.json')
    assert rc == 2 and 'git' in err
    fresh = make_repo(tmp_path, declaration=decl(none='x'), commit=False, name='fresh')
    git(fresh, 'add', '-A')
    rc, out, err = run_cli(fresh, tmp_path / 'r2.json')
    assert rc == 2 and receipt(tmp_path / 'r2.json')['exit_code'] == 2, err


# ================================================================ the repo's required status checks (branch protection) against the declaration

def contexts_file(tmp_path, names, shape='list'):
    data = names if shape == 'list' else {'contexts': names} if shape == 'object' else {'checks': [{'context': n, 'app_id': None} for n in names]}
    p = tmp_path / 'contexts.json'
    p.write_text(json.dumps(data), encoding='utf-8')
    return p


def test_without_a_contexts_file_the_receipt_says_the_required_checks_were_not_cross_checked(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ok', 'run': ['true']}]))
    assert run_cli(repo, tmp_path / 'r.json')[0] == 0
    assert receipt(tmp_path / 'r.json')['contexts']['state'] == 'not-checked'


@pytest.mark.parametrize('shape', ['list', 'object', 'checks'])
def test_every_required_context_must_be_named_by_a_declared_check_or_excused(tmp_path, shape):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ok', 'run': ['true'], 'ci': 'build / ok'}]))
    rc, out, err = run_cli(repo, tmp_path / 'r.json', '--contexts', contexts_file(tmp_path, ['build / ok'], shape))
    assert rc == 0, err
    assert receipt(tmp_path / 'r.json')['contexts'] == {'state': 'covered', 'contexts': ['build / ok'], 'excused': []}
    rc, out, err = run_cli(repo, tmp_path / 'r.json', '--contexts', contexts_file(tmp_path, ['build / ok', 'e2e / deploy-preview'], shape))
    assert rc == 1 and 'e2e / deploy-preview' in err, err
    assert receipt(tmp_path / 'r.json')['contexts']['state'] == 'uncovered'


def test_a_required_context_the_repo_cannot_run_locally_is_excused_with_a_reason_in_the_declaration(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ok', 'run': ['true'], 'ci': 'build / ok'}], uncovered=[{'context': 'e2e / deploy-preview', 'reason': 'needs the hosted preview'}]))
    rc, out, err = run_cli(repo, tmp_path / 'r.json', '--contexts', contexts_file(tmp_path, ['build / ok', 'e2e / deploy-preview']))
    assert rc == 0, err
    c = receipt(tmp_path / 'r.json')['contexts']
    assert c['state'] == 'covered' and c['excused'] == ['e2e / deploy-preview']
    bad = make_repo(tmp_path, declaration=decl([{'id': 'ok', 'run': ['true']}], uncovered=[{'context': 'e2e', 'reason': ' '}]), name='bad')
    assert run_cli(bad, tmp_path / 'r2.json')[0] == 2, 'an excuse without a reason is refused'


# ================================================================ discover: hints for writing the declaration (reads, never decides)

def test_discover_lists_the_workflow_jobs_and_their_commands_and_reads_the_required_contexts_through_gh(tmp_path):
    wf = ('name: CI\non: [push]\njobs:\n  build:\n    name: Build and compare\n    runs-on: ubuntu-latest\n    steps:\n      - uses: actions/checkout@v4\n'
          '      - run: make deps\n      - name: compare\n        run: |\n          make generated\n          git diff --exit-code\n  lint:\n    runs-on: ubuntu-latest\n    steps:\n      - run: make lint\n')
    repo = make_repo(tmp_path, {'.github/workflows/ci.yml': wf})
    fake = tmp_path / 'bin'
    fake.mkdir()
    (fake / 'gh').write_text('#!/bin/sh\ncase "$*" in\n  *"repo view"*) echo "o/r main";;\n  *protection*) echo \'{"contexts":["Build and compare","lint"]}\';;\n  *) exit 1;;\nesac\n', encoding='utf-8')
    (fake / 'gh').chmod(0o755)
    r = subprocess.run(['node', str(CLI), 'discover', '--repo', str(repo), '--gh'], capture_output=True, text=True, env={**os.environ, 'PATH': f'{fake}{os.pathsep}{os.environ["PATH"]}'})
    assert r.returncode == 0, r.stderr
    d = json.loads(r.stdout)
    jobs = {j['id']: j for w in d['workflows'] for j in w['jobs']}
    assert set(jobs) == {'build', 'lint'} and jobs['build']['name'] == 'Build and compare'
    assert 'make deps' in jobs['build']['runs'] and 'make generated' in jobs['build']['runs'] and jobs['lint']['runs'] == ['make lint']
    assert d['required_contexts']['state'] == 'read' and d['required_contexts']['contexts'] == ['Build and compare', 'lint']


def test_discover_says_when_the_required_contexts_could_not_be_read_instead_of_inventing_an_empty_list(tmp_path):
    repo = make_repo(tmp_path)
    fake = tmp_path / 'bin'
    fake.mkdir()
    (fake / 'gh').write_text('#!/bin/sh\nexit 1\n', encoding='utf-8')
    (fake / 'gh').chmod(0o755)
    r = subprocess.run(['node', str(CLI), 'discover', '--repo', str(repo), '--gh'], capture_output=True, text=True, env={**os.environ, 'PATH': f'{fake}{os.pathsep}{os.environ["PATH"]}'})
    d = json.loads(r.stdout)
    assert d['required_contexts']['state'] == 'unreadable' and d['required_contexts']['contexts'] == [] and d['required_contexts']['why']


def test_the_declare_message_points_at_the_workflow_jobs_it_found(tmp_path):
    repo = make_repo(tmp_path, {'.github/workflows/ci.yml': 'name: CI\njobs:\n  verify:\n    steps:\n      - run: make verify\n'})
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 2 and 'verify' in err and 'make verify' in err, err


# ================================================================ progress on stderr: a long check must not look hung

# Observed (a real repo run, generic description): `run --contexts` was correct and green but each run took about 15 minutes and printed nothing
# until the end. A silent long run looks hung and invites killing it. Decision: stderr gets a start line and an end line (exit code, elapsed
# seconds) per check, plus a heartbeat every N seconds while a check runs. The check's own output stays in its log (its path is in the start
# line) and is not echoed. stdout and the receipt are unchanged.

def lines_with(err, word):
    return [ln for ln in err.splitlines() if word in ln]


def test_stderr_has_a_start_line_with_the_log_path_and_an_end_line_with_the_exit_code_and_elapsed_seconds_per_check(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ok-one', 'run': ['sh', '-c', 'echo hello-from-ok']}, {'id': 'bad-one', 'run': ['sh', '-c', 'echo boom >&2; exit 7']}]))
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 1, err
    r = receipt(tmp_path / 'r.json')
    for c in r['checks']:
        start = lines_with(err, f'開始 {c["id"]}')
        end = lines_with(err, f'終了 {c["id"]}')
        assert len(start) == 1 and len(end) == 1, (c['id'], err)
        assert str((tmp_path / c['log']).resolve()) in start[0] or str(tmp_path / c['log']) in start[0], ('the start line carries the log path', start)
        assert f'終了コード {c["exit_code"]}' in end[0] and re.search(r'\d+(\.\d+)? 秒', end[0]), end
        assert err.index(start[0]) < err.index(end[0])
    first, second = r['checks']
    assert err.index(lines_with(err, f'終了 {first["id"]}')[0]) < err.index(lines_with(err, f'開始 {second["id"]}')[0]), 'checks still run one after another'


def test_the_end_line_marks_a_timeout_and_a_failed_setup(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'slow', 'run': ['sleep', '30'], 'timeout_seconds': 1},
                                                  {'id': 'needs-setup', 'setup': [['sh', '-c', 'exit 3']], 'run': ['true']}]))
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 1, err
    assert '時間切れ' in lines_with(err, '終了 slow')[0] and '終了コード 124' in lines_with(err, '終了 slow')[0]
    assert 'setup' in lines_with(err, '終了 needs-setup')[0] and '終了コード 3' in lines_with(err, '終了 needs-setup')[0]


def test_a_heartbeat_is_printed_on_stderr_every_interval_while_a_check_runs(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'slow-ok', 'run': ['sleep', '1.5']}]))
    rc, out, err = run_cli(repo, tmp_path / 'r.json', '--heartbeat', '0.2')
    assert rc == 0, err
    beats = lines_with(err, '実行中 slow-ok')
    assert len(beats) >= 3, err
    assert err.index(lines_with(err, '開始 slow-ok')[0]) < err.index(beats[0]) < err.index(lines_with(err, '終了 slow-ok')[0])
    assert all('秒' in b for b in beats), beats


def test_progress_appears_while_the_check_is_still_running_not_only_at_the_end(tmp_path):
    release = tmp_path / 'release'
    wait = ['sh', '-c', f'while [ ! -f {release} ]; do sleep 0.1; done']
    repo = make_repo(tmp_path, declaration=decl([{'id': 'waits', 'run': wait, 'timeout_seconds': 60}]))
    p = subprocess.Popen(['node', str(CLI), 'run', '--repo', str(repo), '--receipts', str(tmp_path / 'r.json'), '--heartbeat', '0.2'],
                         stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    watchdog = threading.Timer(40, p.kill)
    watchdog.start()
    try:
        seen = []
        while not any('実行中 waits' in ln for ln in seen):
            ln = p.stderr.readline()
            assert ln, f'stderr closed before a heartbeat: {seen}'
            seen.append(ln)
        assert p.poll() is None, 'the heartbeat arrived while the check was still running'
        assert any('開始 waits' in ln for ln in seen), seen
        release.write_text('go', encoding='utf-8')
        p.wait(timeout=30)
    finally:
        watchdog.cancel()
        if p.poll() is None:
            p.kill()
        p.stdout.close()
        p.stderr.close()
    assert p.returncode == 0


def test_a_quick_check_prints_no_heartbeat_with_the_default_interval(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'quick', 'run': ['true']}]))
    rc, out, err = run_cli(repo, tmp_path / 'r.json')
    assert rc == 0, err
    assert lines_with(err, '開始 quick') and lines_with(err, '終了 quick') and not lines_with(err, '実行中'), err


def test_heartbeat_zero_turns_the_heartbeat_off_and_a_bad_value_is_refused(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'slow-ok', 'run': ['sleep', '0.6']}]))
    rc, out, err = run_cli(repo, tmp_path / 'r.json', '--heartbeat', '0')
    assert rc == 0 and not lines_with(err, '実行中') and lines_with(err, '終了 slow-ok'), err
    for bad in ('abc', '-1', 'NaN', 'Infinity', ''):
        rc, out, err = run_cli(repo, tmp_path / 'r2.json', '--heartbeat', bad)
        assert rc == 2 and '--heartbeat' in err, (bad, err)


def test_the_checks_own_output_is_not_dumped_to_the_terminal_and_the_log_has_no_progress_lines(tmp_path):
    repo = make_repo(tmp_path, declaration=decl([{'id': 'chatty', 'run': ['sh', '-c', 'echo MARK-STDOUT-LINE; echo MARK-STDERR-LINE >&2; sleep 0.8']}]))
    rc, out, err = run_cli(repo, tmp_path / 'r.json', '--heartbeat', '0.2')
    assert rc == 0, err
    assert 'MARK-' not in out + err, 'the check output is summarised by its log, not echoed'
    log = (tmp_path / receipt(tmp_path / 'r.json')['checks'][0]['log']).read_text(encoding='utf-8')
    assert 'MARK-STDOUT-LINE' in log and 'MARK-STDERR-LINE' in log
    assert '実行中' not in log and '開始' not in log and '終了' not in log, 'progress never goes into the check log'


def test_stdout_and_the_receipt_are_byte_for_byte_what_they_were_before_progress_was_added(tmp_path):
    # pinned from the behaviour before this change: stdout is empty, and the receipt's keys, their order and their values are exactly these
    # (`at` is the run's clock, so it is the one value masked)
    repo = make_repo(tmp_path, declaration=decl([{'id': 'ok', 'run': ['sh', '-c', 'echo fine'], 'ci': 'build / ok'}, {'id': 'bad', 'run': ['sh', '-c', 'exit 5']}]))
    rc, out, err = run_cli(repo, tmp_path / 'quiet.json', '--heartbeat', '0')
    rc2, out2, err2 = run_cli(repo, tmp_path / 'noisy.json', '--heartbeat', '0.1')
    assert rc == rc2 == 1, (err, err2)
    assert out == '' and out2 == '', 'stdout stays empty'
    tree, head = git(repo, 'write-tree'), git(repo, 'rev-parse', 'HEAD')
    sha = receipt(tmp_path / 'noisy.json')['declaration_sha256']
    expected = {'schema': 1, 'runs': {'repo-checks': {
        'exit_code': 1, 'command': 'node repo_checks.mjs run', 'at': 'MASKED', 'tree': tree, 'head': head, 'worktree': {'unstaged': [], 'untracked': []},
        'declaration_sha256': sha, 'mode': 'checks',
        'checks': [{'id': 'ok', 'ci': ['build / ok'], 'stage': 'run', 'exit_code': 0, 'timed_out': False, 'log': f'repo-checks-logs/{tree[:12]}/ok.log'},
                   {'id': 'bad', 'ci': [], 'stage': 'run', 'exit_code': 5, 'timed_out': False, 'log': f'repo-checks-logs/{tree[:12]}/bad.log'}],
        'contexts': {'state': 'not-checked'}, 'log_dir': f'repo-checks-logs/{tree[:12]}'}}}
    want = json.dumps(expected, indent=2) + '\n'
    for name in ('quiet', 'noisy'):
        got = re.sub(r'("at": )"[^"]*"', r'\1"MASKED"', (tmp_path / f'{name}.json').read_text(encoding='utf-8'))
        assert got == want, (name, got)
    assert (tmp_path / f'repo-checks-logs/{tree[:12]}/ok.log').read_text(encoding='utf-8') == 'fine\n'


# ================================================================ help

def test_help_names_the_subcommands_the_exit_codes_and_the_declaration_shape(tmp_path):
    for args in (['--help'], ['run', '--help'], ['-h']):
        rc, out, err = node(CLI, *args)
        assert rc == 0 and not err, err
        for needle in ('run', 'discover', '--repo', '--receipts', '--logs', '--contexts', '--heartbeat', '--gh', '終了コード', DECL_REL, 'none', 'argv', 'timeout_seconds', 'setup', 'uncovered'):
            assert needle in out, (args, needle)
    rc, out, err = node(CLI, '--help')
    block = out[out.index('{'):out.index('\n}') + 2]
    read = mod_eval('repo_checks_lib.mjs', f'M.parseDeclaration({json.dumps(block)})')       # the example in --help is accepted by the real reader (it is not run here)
    assert read['problems'] == [] and read['mode'] == 'checks' and read['checks'], read
