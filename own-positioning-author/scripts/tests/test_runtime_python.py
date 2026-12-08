"""positioning-author finds the Python with its dependencies by own-design-author's one rule (scripts/dependency-python).

Seen in an LP trial: the interpreter with PyYAML and jsonschema was in own-design-author's documented default place under
the data dir, but the entry script only read DESIGN_AUTHOR_PYTHON and otherwise ran the python3 on PATH, which had neither,
so every command failed unless the variable was set by hand. The lookup order and its error are own-design-author's
(references/contract.md "Runtime"); this skill does not keep a second copy of them.
"""
import json
import subprocess
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
ENTRY = SCRIPTS / 'positioning-author'
BASE_PATH = '/usr/bin:/bin'


def _script(path, body):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text('#!/bin/sh\n' + body + '\n')
    path.chmod(0o755)
    return path


def _env(tmp_path, **extra):
    """A machine whose python3 on PATH lacks the dependencies and whose HOME is empty."""
    fakebin = tmp_path / 'fakebin'
    _script(fakebin / 'python3', 'exit 1')
    env = {'PATH': f'{fakebin}:{BASE_PATH}', 'HOME': str(tmp_path / 'home')}
    env.update(extra)
    return env


def _run(env, *args):
    return subprocess.run([str(ENTRY), *args], env=env, capture_output=True, text=True)


def test_the_default_place_under_the_data_dir_is_used_without_the_variable(tmp_path):
    log = tmp_path / 'used.log'
    venv = _script(tmp_path / 'home/.local/share/own-design-author/venv/bin/python', f'echo "$0" >> {log}\nexec {sys.executable} "$@"')
    run = _run(_env(tmp_path), 'check', '--root', str(tmp_path / 'repo'))
    assert log.is_file() and str(venv) in log.read_text(), run.stdout + run.stderr
    assert 'DependencyMissing' not in run.stdout and 'interpreter not found' not in run.stdout


def test_python3_on_path_is_used_when_it_has_the_dependencies(tmp_path):
    env = _env(tmp_path)
    _script(tmp_path / 'fakebin/python3', f'exec {sys.executable} "$@"')
    run = _run(env, 'check', '--root', str(tmp_path / 'repo'))
    assert 'DependencyMissing' not in run.stdout and 'no Python with' not in run.stdout, run.stdout + run.stderr


def test_when_nothing_has_the_dependencies_it_stops_with_exit_2_and_says_how_to_choose_one(tmp_path):
    run = _run(_env(tmp_path), 'check', '--root', str(tmp_path / 'repo'))
    assert run.returncode == 2, run.stdout + run.stderr
    error = ' '.join(json.loads(run.stdout)['errors'])
    for word in ('DESIGN_AUTHOR_PYTHON', 'PyYAML', 'jsonschema', 'own-design-author/venv/bin/python', 'python3 on PATH'):
        assert word in error, error


def test_a_missing_design_author_sibling_is_named_not_silently_replaced(tmp_path):
    lone = tmp_path / 'skills/own-positioning-author/scripts'
    lone.mkdir(parents=True)
    (lone / 'positioning-author').write_bytes(ENTRY.read_bytes())
    (lone / 'positioning-author').chmod(0o755)
    run = subprocess.run([str(lone / 'positioning-author'), 'check'], env=_env(tmp_path), capture_output=True, text=True)
    assert run.returncode == 2 and 'own-design-author' in json.loads(run.stdout)['errors'][0], run.stdout + run.stderr


@pytest.mark.parametrize('module, reader', [('yaml', 'load_yaml'), ('jsonschema', 'validator_for')])
def test_the_missing_module_error_names_the_interpreter_and_the_variable(tmp_path, monkeypatch, module, reader):
    """DESIGN_AUTHOR_PYTHON is used as given; when it lacks a module, the error says which interpreter ran and which module."""
    import ia_common
    monkeypatch.setitem(sys.modules, module, None)  # this interpreter cannot import it
    source = tmp_path / 'x.yaml'
    source.write_text('a: 1\n')
    with pytest.raises(ia_common.DependencyMissing) as caught:
        getattr(ia_common, reader)(source if reader == 'load_yaml' else 'info_arch.v5.schema.json')
    message = str(caught.value)
    assert sys.executable in message and 'DESIGN_AUTHOR_PYTHON' in message
    assert ('PyYAML' if module == 'yaml' else 'jsonschema') in message
