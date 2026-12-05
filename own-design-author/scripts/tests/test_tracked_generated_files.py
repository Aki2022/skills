"""A failed L0 never deletes a git-tracked file. Its cleanup of stale generated output removes only what git does not track.

Seen in a product repository: the generated assets manifest and the resolved manifests were committed there, a check
failed, and the cleanup deleted the tracked files (the working tree then showed them as deleted). The cleanup is for
generated, untracked output; a tracked file is the repository's own and stays, with an error that says it is stale.
"""
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_core import project, check, write  # noqa: F401  (the fixture and helpers of the L0 tests)
import layer_paths as lp


def _git(root, *args):
    return subprocess.run(['git', '-C', str(root), *args], capture_output=True, text=True, check=True)


def _generated(root):
    return [lp.path(root, 'assets_index'), lp.path(root, 'resolved', 'web.json'), lp.path(root, 'resolved', 'web.css')]


def _break(root):
    lp.path(root, 'design_config').write_text('{ this is not json')


def test_a_failed_check_keeps_tracked_generated_files_and_says_so(project):
    root, _ = project
    first = check(project)
    assert first['exit_code'] in (0, 1), first['errors']
    files = _generated(root)
    assert all(f.is_file() for f in files), 'the first check should have generated the manifests'
    _git(root, 'add', '-f', '--', *[str(f) for f in files])  # the repository tracks its generated output
    before = {f: f.read_bytes() for f in files}

    _break(root)
    result = check(project)

    assert result['exit_code'] == 2
    gone = [f.name for f in files if not f.exists()]
    assert gone == [], f'a failed check deleted tracked files: {gone}'
    assert {f: f.read_bytes() for f in files} == before
    assert not [l for l in _git(root, 'status', '--porcelain').stdout.splitlines() if len(l) > 1 and l[1] == 'D'], 'the working tree shows a deleted tracked file'
    assert any('tracked' in e and 'stale' in e for e in result['errors']), result['errors']


def test_a_failed_check_still_removes_untracked_generated_files(project):
    root, _ = project
    first = check(project)
    assert first['exit_code'] in (0, 1), first['errors']
    files = _generated(root)
    assert all(f.is_file() for f in files)

    _break(root)
    result = check(project)

    assert result['exit_code'] == 2
    assert [f.name for f in files if f.exists()] == [], 'untracked stale output must not survive a failed check'


def test_mixed_tracked_and_untracked_generated_output(project):
    root, _ = project
    check(project)
    assets, web_json, web_css = _generated(root)
    _git(root, 'add', '-f', '--', str(assets))  # only the assets manifest is tracked
    _break(root)
    result = check(project)
    assert result['exit_code'] == 2
    assert assets.exists() and not web_json.exists() and not web_css.exists()
