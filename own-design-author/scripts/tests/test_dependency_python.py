"""The checks find their own dependency interpreter instead of failing on a python3 without PyYAML/jsonschema.

Seen in unattended runs: the Python the checks need exists on the machine (in the documented default place under the data
dir) but the scripts only read DESIGN_AUTHOR_PYTHON, so the pre-build check, the render measurement and the static audit
silently did not run. Lookup order is fixed and documented in references/contract.md:
DESIGN_AUTHOR_PYTHON (used as given) -> <data dir>/own-design-author/venv/bin/python -> <data dir>/own-design-author/design-author-python
-> python3 on PATH, only when it has the dependencies. When nothing is found the error names the one supported way.
"""
import json
import os
import subprocess
import sys
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parents[1]
RESOLVER = SCRIPTS / 'dependency-python'
DESIGN_AUTHOR = SCRIPTS / 'design-author'
BASE_PATH = '/usr/bin:/bin'


def _script(path, body):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text('#!/bin/sh\n' + body + '\n')
    path.chmod(0o755)
    return path


def _env(tmp_path, **extra):
    """A machine whose python3 on PATH has no dependencies and whose HOME is empty."""
    fakebin = tmp_path / 'fakebin'
    _script(fakebin / 'python3', 'exit 1')
    env = {'PATH': f'{fakebin}:{BASE_PATH}', 'HOME': str(tmp_path / 'home')}
    env.update(extra)
    return env


def _real_python(path, log=None):
    """An interpreter that has the dependencies: it runs this test's own (an interpreter with PyYAML and jsonschema)."""
    note = f'echo "$0" >> {log}\n' if log else ''
    return _script(path, f'{note}exec {sys.executable} "$@"')


def _resolve(env, *args):
    return subprocess.run([str(RESOLVER), *args], env=env, capture_output=True, text=True)


def test_default_venv_under_the_data_dir_is_found_without_any_variable(tmp_path):
    env = _env(tmp_path)
    venv = _real_python(tmp_path / 'home/.local/share/own-design-author/venv/bin/python')
    run = _resolve(env)
    assert run.returncode == 0, run.stderr
    assert run.stdout.strip() == str(venv)


def test_xdg_data_home_moves_the_default_place(tmp_path):
    env = _env(tmp_path, XDG_DATA_HOME=str(tmp_path / 'xdg'))
    _real_python(tmp_path / 'home/.local/share/own-design-author/venv/bin/python')  # not where XDG points
    assert _resolve(env).returncode == 2
    venv = _real_python(tmp_path / 'xdg/own-design-author/venv/bin/python')
    assert _resolve(env).stdout.strip() == str(venv)


def test_the_variable_wins_and_is_used_as_given(tmp_path):
    _real_python(tmp_path / 'home/.local/share/own-design-author/venv/bin/python')
    chosen = tmp_path / 'chosen-python'
    env = _env(tmp_path, DESIGN_AUTHOR_PYTHON=str(chosen))
    assert _resolve(env).stdout.strip() == str(chosen)  # not checked, not replaced: a wrong value fails where it is used


def test_the_uv_wrapper_is_the_second_default(tmp_path):
    env = _env(tmp_path)
    wrapper = _real_python(tmp_path / 'home/.local/share/own-design-author/design-author-python')
    assert _resolve(env).stdout.strip() == str(wrapper)


def test_a_default_without_the_dependencies_is_skipped(tmp_path):
    env = _env(tmp_path)
    _script(tmp_path / 'home/.local/share/own-design-author/venv/bin/python', 'exit 1')  # exists but cannot import
    wrapper = _real_python(tmp_path / 'home/.local/share/own-design-author/design-author-python')
    assert _resolve(env).stdout.strip() == str(wrapper)


def test_python3_on_path_is_used_only_when_it_has_the_dependencies(tmp_path):
    env = _env(tmp_path)
    assert _resolve(env).returncode == 2
    _real_python(tmp_path / 'fakebin/python3')
    assert _resolve(env).stdout.strip() == str(tmp_path / 'fakebin/python3')


def test_nothing_found_stops_with_the_one_supported_way(tmp_path):
    run = _resolve(_env(tmp_path))
    assert run.returncode == 2 and run.stdout == ''
    for needed in ('DESIGN_AUTHOR_PYTHON', 'PyYAML', 'jsonschema', 'own-design-author/venv/bin/python'):
        assert needed in run.stderr, run.stderr
    assert 'not installed automatically' in run.stderr or 'never installed' in run.stderr


def test_design_author_runs_under_the_default_interpreter_end_to_end(tmp_path):
    log = tmp_path / 'used.log'
    venv = _real_python(tmp_path / 'home/.local/share/own-design-author/venv/bin/python', log=log)
    run = subprocess.run([str(DESIGN_AUTHOR), '--help'], env=_env(tmp_path), capture_output=True, text=True)
    assert run.returncode == 0, run.stdout + run.stderr
    assert set(log.read_text().split()) == {str(venv)}  # the probe and the real run both went through it, nothing else did


def test_design_author_without_any_interpreter_reports_json_exit_2_naming_the_way(tmp_path):
    run = subprocess.run([str(DESIGN_AUTHOR), 'check', '--repo', str(tmp_path)], env=_env(tmp_path), capture_output=True, text=True)
    assert run.returncode == 2
    result = json.loads(run.stdout)
    assert result['exit_code'] == 2 and 'DESIGN_AUTHOR_PYTHON' in ' '.join(result['errors'])


def test_every_entry_script_goes_through_the_one_resolver(tmp_path):
    for name in ('design-author', 'design-check', 'design-ship'):
        text = (SCRIPTS / name).read_text()
        assert 'dependency-python' in text, f'{name} does not use the shared resolver'
        assert 'python3}' not in text, f'{name} still reads only the variable with a python3 default'
