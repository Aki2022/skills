"""design-ship --pre-push gates only pushes that touch design, and a missing AFM is a warning (skills#200).

(a) a push that touches no design path skips the design gate (L0/L1/L2/ITEMS/AFM never run) and says why;
(b) when the gate does run and AFM is unavailable, it records a warning with the reason and does not fail;
(c) a repository whose screen sources cannot be decided from its own config runs the full gate, as before.
The design paths are the layer paths (references/layer-paths.json) plus the screen sources the gate itself renders
and checks, read from the repository's validation.json / channels. No repository path is spelled in the code.
"""
import json
import subprocess
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import layer_paths as lp
import ship
import web_check
from afm_judge import AfmUnavailable
from reporting import empty_report
from test_ship_contract import channel

ENV_URL = 'DESIGN_WEB_URL'


def git(root, *args):
    run = subprocess.run(['git', '-C', str(root), '-c', 'user.name=Fixture', '-c', 'user.email=fixture', *args],
                         capture_output=True, text=True)
    assert run.returncode == 0, run.stdout + run.stderr
    return run.stdout.strip()


def put(root, relative, text):
    path = root / relative
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text)


def validation(pages=True):
    config = {'schema_version': 1, 'html': ['apps/landing/index.html'], 'urls': [{'env': ENV_URL}],
              'viewports': [375], 'schemes': ['light']}
    if pages:
        config['pages'] = {'sources': ['apps/web/src/app/**/page.tsx', 'apps/landing/*.html'],
                           'covered': {'apps/web/src/app/page.tsx': [ENV_URL], 'apps/landing/index.html': ['html']},
                           'excluded': {}}
    return json.dumps(config)


@pytest.fixture
def repo(tmp_path):
    root = tmp_path / 'repo'
    root.mkdir()
    git(root, 'init', '-q', '-b', 'main')
    put(root, lp.rel('design_config'), json.dumps({'channels': {'web': channel()}}))
    put(root, lp.rel('validation'), validation())
    put(root, 'apps/web/src/app/page.tsx', 'export default () => null\n')
    put(root, 'apps/landing/index.html', '<html lang="en"></html>\n')
    put(root, 'dist/index.html', '<html lang="en"></html>\n')
    put(root, 'src/server.ts', 'export {}\n')
    put(root, 'docs/readme.md', 'one\n')
    git(root, 'add', '-A')
    git(root, 'commit', '-q', '-m', 'base')
    git(root, 'update-ref', 'refs/remotes/origin/main', 'HEAD')
    return root


class Gate:
    """Stands in for ship.gate: records the calls so a skipped gate is seen as zero calls."""
    def __init__(self):
        self.calls = []

    def __call__(self, root, name, channel, catalogs, **kwargs):
        self.calls.append(name)
        return {'exit_code': 0, 'channel': name}


@pytest.fixture
def gate(monkeypatch):
    fake = Gate()
    monkeypatch.setattr(ship, 'gate', fake)
    return fake


def push(root, tmp_path, edits):
    """Commit `edits` ({path: text or None to delete}) on a branch and run the pre-push step for it."""
    git(root, 'checkout', '-q', '-b', 'topic')
    for relative, text in edits.items():
        if text is None:
            git(root, 'rm', '-q', relative)
        else:
            put(root, relative, text)
    git(root, 'add', '-A')
    git(root, 'commit', '-q', '-m', 'topic')
    sha = git(root, 'rev-parse', 'HEAD')
    refs = tmp_path / 'refs'
    refs.write_text(f'refs/heads/topic {sha} refs/heads/topic {"0" * 40}\n')
    config = json.loads((root / lp.rel('design_config')).read_text())
    return ship.pre_push(root, ship.validate_channels(config), Path('catalogs'), refs, None)


# ---- (a) a push that touches no design path skips the gate and says why -------------------------------------------

def test_a_docs_only_push_skips_the_design_gate_and_names_the_reason(repo, tmp_path, gate):
    result = push(repo, tmp_path, {'docs/readme.md': 'two\n'})
    assert gate.calls == [], 'L0/L1/L2/ITEMS/AFM must not run for a push that touches no design path'
    assert result['exit_code'] == 0
    reason = ' '.join(result['skipped'])
    assert 'design gate skipped' in reason and 'no design path' in reason, result


def test_a_change_to_a_file_that_is_no_screen_source_is_not_design(repo, tmp_path, gate):
    result = push(repo, tmp_path, {'src/server.ts': 'export const x = 1\n'})
    assert gate.calls == [] and result['exit_code'] == 0


def test_the_skip_is_printed_by_the_command_with_its_reason(repo, tmp_path, gate, capsys):
    git(repo, 'checkout', '-q', '-b', 'topic')
    put(repo, 'docs/readme.md', 'two\n')
    git(repo, 'add', '-A')
    git(repo, 'commit', '-q', '-m', 'docs')
    refs = tmp_path / 'refs'
    refs.write_text(f'refs/heads/topic {git(repo, "rev-parse", "HEAD")} refs/heads/topic {"0" * 40}\n')
    code = ship.main(['--repo', str(repo), '--pre-push', '--refs-file', str(refs)])
    captured = capsys.readouterr()
    assert code == 0 and gate.calls == []
    assert 'design gate skipped' in captured.err and 'no design path' in captured.err, captured


# ---- the paths that do count as design ----------------------------------------------------------------------------

@pytest.mark.parametrize('path', [
    lp.rel('design_dir', 'tokens/brand.tokens.json'),   # a layer path
    lp.rel('ledger'),                                    # the approval ledger is a layer path too
    lp.rel('positioning_file'),
    'apps/web/src/app/page.tsx',                         # pages.sources
    'apps/landing/index.html',                           # validation html and pages.sources
    'apps/landing/about.html',                           # matched by a pages.sources glob, new file
    'dist/index.html',                                   # a shipped artifact of the channel
])
def test_a_push_that_touches_a_design_path_runs_the_gate(repo, tmp_path, gate, path):
    result = push(repo, tmp_path, {path: 'changed\n'})
    assert gate.calls == ['web'], (path, result)
    assert result['exit_code'] == 0


def test_deleting_a_screen_source_runs_the_gate(repo, tmp_path, gate):
    push(repo, tmp_path, {'apps/web/src/app/page.tsx': None})
    assert gate.calls == ['web']


def test_a_push_into_a_foreign_layout_root_stops_at_the_layout_guard(repo, tmp_path, gate):
    with pytest.raises(lp.LayerLayoutError):
        push(repo, tmp_path, {lp.FOREIGN_ROOTS[0] + '/design.yaml': 'x\n'})
    assert gate.calls == []


def test_a_repository_already_on_a_foreign_layout_is_never_skipped_even_for_a_docs_push(repo, tmp_path, gate):
    put(repo, lp.FOREIGN_ROOTS[0] + '/design.yaml', 'x\n')
    git(repo, 'add', '-A')
    git(repo, 'commit', '-q', '-m', 'old layout')
    git(repo, 'update-ref', 'refs/remotes/origin/main', 'HEAD')
    with pytest.raises(lp.LayerLayoutError):  # a moved repository stops; skipping would read around it
        push(repo, tmp_path, {'docs/readme.md': 'two\n'})
    assert gate.calls == []


def test_design_paths_are_not_spelled_in_the_scope_code():
    source = Path(ship.__file__).read_text()
    for entry in lp.ENTRIES.values():
        assert f"'{entry}'" not in source and f'"{entry}"' not in source, entry


# ---- (c) screen sources that cannot be decided mechanically run the full gate -------------------------------------

def commit_validation(repo, text):
    put(repo, lp.rel('validation'), text)
    git(repo, 'add', '-A')
    git(repo, 'commit', '-q', '-m', 'validation')
    git(repo, 'update-ref', 'refs/remotes/origin/main', 'HEAD')


def test_no_page_inventory_means_screen_sources_are_unknown_and_the_full_gate_runs(repo, tmp_path, gate):
    commit_validation(repo, validation(pages=False))
    result = push(repo, tmp_path, {'docs/readme.md': 'two\n'})
    assert gate.calls == ['web'], 'a repo that cannot say which files render must keep the full gate'
    assert any('cannot be decided' in line for line in result['notes']), result


def test_an_unreadable_validation_config_runs_the_full_gate(repo, tmp_path, gate):
    commit_validation(repo, '{not json')
    push(repo, tmp_path, {'docs/readme.md': 'two\n'})
    assert gate.calls == ['web']


def test_a_url_no_page_is_attributed_to_runs_the_full_gate(repo, tmp_path, gate):
    config = json.loads(validation())
    config['urls'].append({'env': 'DESIGN_OTHER_URL'})  # rendered by some server; which file feeds it is not declared
    commit_validation(repo, json.dumps(config))
    push(repo, tmp_path, {'docs/readme.md': 'two\n'})
    assert gate.calls == ['web']


def test_a_screen_source_glob_that_leaves_git_pathspec_runs_the_full_gate(repo, tmp_path, gate):
    config = json.loads(validation())
    config['pages']['sources'].append('/absolute/escape/*.tsx')
    commit_validation(repo, json.dumps(config))
    push(repo, tmp_path, {'docs/readme.md': 'two\n'})
    assert gate.calls == ['web']


# ---- (b) an unavailable AFM is a warning with its reason, never a failed push -------------------------------------

def afm_fixture(tmp_path, monkeypatch, error=None):
    root = tmp_path / 'afm'
    digest = 'ab' * 32
    shot = root / lp.rel('resolved', 'screens', digest + '.png')
    shot.parent.mkdir(parents=True)
    shot.write_bytes(b'png')

    def judge(candidates, artifacts):
        raise error or AfmUnavailable('on-device Apple Foundation Model is not available')
    monkeypatch.setattr(web_check, 'judge', judge)
    pages = [{'env': ENV_URL, 'runs': [{'width': 375, 'scheme': 'light', 'render_evidence': {'screenshot_sha256': digest}}]}]
    report = {'exit_code': 0, 'stages': [], 'errors': [], 'report': empty_report()}
    return root, {'afm_candidates': [{'id': 'dads-000001'}]}, {'schemes': ['light'], 'viewports': [375]}, pages, [['dads-000001', ENV_URL]], report


def test_an_unavailable_afm_is_a_warning_with_the_reason_and_the_run_does_not_fail(tmp_path, monkeypatch):
    root, l0, config, pages, pairs, report = afm_fixture(tmp_path, monkeypatch)
    code = web_check.run_afm(root, l0, config, pages, pairs, report)
    assert code == 1, 'a missing AFM is advisory: exit 1 (warning), never 2'
    assert report['errors'] == [] and report['exit_code'] == 0
    warning = ' '.join(report['warnings'])
    assert 'AFM' in warning and 'not run' in warning and 'on-device Apple Foundation Model is not available' in warning
    afm = [s for s in report['stages'] if s['stage'] == 'AFM']
    assert len(afm) == 1 and afm[0]['exit_code'] == 1 and afm[0]['unavailable'] is True and afm[0]['judged'] == 0
    assert not any(row['id'] == 'AFM' for row in report['report']['missing']), 'the unrun AFM is a warning, not a missing stage'
    record = json.loads((root / lp.rel('resolved', 'afm.json')).read_text())
    assert record['unavailable'] == 'on-device Apple Foundation Model is not available' and record['verdicts'] == []


def test_an_afm_that_runs_still_behaves_as_before(tmp_path, monkeypatch):
    root, l0, config, pages, pairs, report = afm_fixture(tmp_path, monkeypatch)
    monkeypatch.setattr(web_check, 'judge', lambda c, a: {'errors': [], 'warnings': ['AFM advisory: x'], 'uncovered': [],
                                                          'screened': [{'id': 'dads-000001'}], 'calls': 1, 'cached': 0, 'shrunk': 0})
    code = web_check.run_afm(root, l0, config, pages, pairs, report)
    afm = [s for s in report['stages'] if s['stage'] == 'AFM'][0]
    assert code == 1 and 'unavailable' not in afm and afm['judged'] == 1 and report['warnings'] == ['AFM advisory: x']


def test_the_old_required_and_not_run_failure_is_gone():
    assert 'AFM judgment is required and was not run' not in Path(web_check.__file__).read_text()
