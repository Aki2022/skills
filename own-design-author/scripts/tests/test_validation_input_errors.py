"""validation.json input errors: an unknown key is named, with the place the key belongs, and is an input error (exit 3).

Observed (a real product run, generic description): the operator put `measurement_hosts` at the top level of validation.json. The
gate ignored nothing, it stopped, but every input problem was folded into one line, "validation input, runtime dependency or
rendering endpoint unavailable", exit 2: the operator went looking at the rendering endpoint. A key belongs in the `urls[]` row.

Decision: the reader rejects unknown keys at the top level and inside `urls[]` rows, names the key and where it was found, says where
a key known elsewhere belongs, and ends with exit 3 and "validation input error" (never the rendering-endpoint line). The accepted
keys are the union of what the reader consumes, what the real validation.json files use and what the fixtures write (inventoried
before this change: top level schema_version html urls viewports schemes pages [parallel]; rows env profile states measurement_hosts;
pages sources covered excluded routes). A key outside that union fails, so a typo is never a silent no-op.
"""
import json
import subprocess
import sys

import pytest

from test_core import SKILL, project, write  # noqa: F401
import layer_paths as lp
import web_check

TOP = {'schema_version': 1, 'html': ['site/index.html'], 'urls': [{'env': 'DESIGN_WEB_URL'}], 'viewports': [375], 'schemes': ['light']}
HOST = 'tags.measure.example'


def config(**top):
    return {**TOP, **top}


def message(cfg):
    with pytest.raises(web_check.ValidationInputError) as error:
        web_check.check_validation_keys(cfg)
    return str(error.value)


# ---------------------------------------------------------------- green: nothing the existing files use is rejected

def test_every_key_the_existing_files_and_fixtures_use_is_accepted():
    row = {'env': 'DESIGN_WEB_URL', 'profile': 'lp', 'states': {'open': [{'click': '#open'}]}, 'measurement_hosts': [HOST]}
    pages = {'sources': ['site/**/*.html'], 'covered': {}, 'excluded': {}, 'routes': {}}
    web_check.check_validation_keys(config(urls=[row], pages=pages, parallel=2))
    web_check.check_validation_keys(config())  # the smallest file the fixtures write


def test_the_accepted_keys_are_the_ones_the_readers_consume():
    # A key added to a reader must be added to the accepted set (and the reverse), or the gate rejects what it reads.
    assert set(web_check.TOP_REQUIRED) == {'schema_version', 'html', 'urls', 'viewports', 'schemes'}
    assert set(web_check.TOP_OPTIONAL) == {'pages', 'parallel'}
    assert set(web_check.ROW_KEYS) == {'env', 'profile', 'states', 'measurement_hosts'}
    import page_inventory
    assert set(page_inventory.PAGES_REQUIRED + page_inventory.PAGES_OPTIONAL) == {'sources', 'covered', 'excluded', 'routes'}
    pages = {'sources': ['a'], 'covered': {}, 'excluded': {}, 'routes': {}}
    assert page_inventory.check_pages(None, {'pages': {**pages, 'extra': 1}})['errors'], 'the reader of pages refuses what the key set refuses'


# ---------------------------------------------------------------- red: a misplaced or unknown key names itself and its place

@pytest.mark.parametrize('key,home', [('measurement_hosts', 'a urls[] row'), ('profile', 'a urls[] row'), ('states', 'a urls[] row'),
                                      ('env', 'a urls[] row'), ('sources', 'pages'), ('covered', 'pages')])
def test_a_key_that_belongs_elsewhere_is_named_with_its_correct_place(key, home):
    text = message(config(**{key: [HOST]}))
    assert f'"{key}"' in text and 'top level' in text, text
    assert f'{key} belongs in {home}' in text, text


def test_an_unknown_top_level_key_is_named_and_the_allowed_keys_are_listed():
    text = message(config(measurement_host=[HOST]))
    assert '"measurement_host"' in text and 'top level' in text and 'allowed:' in text, text
    assert 'belongs' not in text, text
    assert all(k in text for k in ('schema_version', 'html', 'urls', 'viewports', 'schemes', 'pages', 'parallel')), text


def test_an_unknown_row_key_names_the_row_and_the_key():
    text = message(config(urls=[{'env': 'A_URL'}, {'env': 'B_URL', 'hosts': [HOST]}]))
    assert 'urls[1]' in text and '"hosts"' in text and 'allowed:' in text and 'measurement_hosts' in text, text
    assert 'urls[0]' not in text, text


def test_a_top_level_key_written_in_a_row_says_it_belongs_at_the_top_level():
    text = message(config(urls=[{'env': 'A_URL', 'viewports': [375]}]))
    assert 'urls[0]' in text and '"viewports"' in text and 'viewports belongs at the top level' in text, text


@pytest.mark.parametrize('cfg', [config(urls=['DESIGN_WEB_URL']), config(urls=[{'profile': 'lp'}]), config(urls=[{'env': 5}])])
def test_a_row_that_is_not_an_env_row_is_an_input_error_naming_the_row(cfg):
    assert 'urls[0]' in message(cfg)


def test_a_missing_required_key_is_named():
    cfg = config()
    del cfg['viewports']
    text = message(cfg)
    assert '"viewports"' in text and 'missing' in text, text
    assert 'schema_version' in message({**TOP, 'schema_version': 2}), 'an unsupported schema_version is named too'


def test_a_validation_file_that_is_not_an_object_is_an_input_error():
    with pytest.raises(web_check.ValidationInputError):
        web_check.check_validation_keys(['not', 'an', 'object'])


def test_a_malformed_host_in_a_row_names_the_row_and_the_host_not_a_generic_line():
    with pytest.raises(web_check.ValidationInputError) as error:
        web_check.render_targets(config(urls=[{'env': 'A_URL'}, {'env': 'B_URL', 'measurement_hosts': ['https://' + HOST]}]))
    text = str(error.value)
    assert 'urls[1]' in text and 'https://' + HOST in text, text


# ---------------------------------------------------------------- the real entry point: exit code and message

def run_gate(project, cfg):
    root, catalogs = project
    write(lp.path(root, 'validation'), cfg)
    run = subprocess.run([sys.executable, str(SKILL / 'scripts/web_check.py'), '--repo', str(root), '--catalog-dir', str(catalogs)],
                         capture_output=True, text=True)
    return run.returncode, json.loads(run.stdout.strip().splitlines()[-1])


def test_the_real_gate_reports_a_misplaced_measurement_hosts_as_an_input_error(project):
    code, report = run_gate(project, config(measurement_hosts=[HOST]))
    assert code == 3 and report['exit_code'] == 3, report
    errors = ' '.join(report['errors'])
    assert 'validation input error' in errors and '"measurement_hosts"' in errors and 'urls[] row' in errors, report['errors']
    assert 'rendering endpoint' not in errors, report['errors']
    assert {'id': 'validation-input', 'reason': report['errors'][0]} in report['report']['missing'], report['report']['missing']


def test_the_real_gate_reports_an_unknown_row_key_and_a_malformed_host_as_input_errors(project):
    code, report = run_gate(project, config(urls=[{'env': 'DESIGN_WEB_URL', 'hosts': [HOST]}]))
    assert code == 3 and 'urls[0]' in report['errors'][0] and '"hosts"' in report['errors'][0], report
    code, report = run_gate(project, config(urls=[{'env': 'DESIGN_WEB_URL', 'measurement_hosts': ['Tags.Measure.Example']}]))
    assert code == 3 and 'urls[0]' in report['errors'][0] and 'Tags.Measure.Example' in report['errors'][0], report


def test_a_valid_file_with_the_hosts_in_the_row_is_not_an_input_error(project):
    """The control: the same hosts in the right place pass the reader (the gate then goes on to the stages after it)."""
    code, report = run_gate(project, config(urls=[{'env': 'DESIGN_WEB_URL', 'profile': 'lp', 'measurement_hosts': [HOST]}]))
    assert code != 3 and not any('validation input error' in e for e in report['errors']), report


# ---------------------------------------------------------------- the pre-push runner (ship) must not turn exit 3 back into an opaque stop

def test_the_ship_runner_accepts_the_gates_input_error_exit_and_says_its_message(tmp_path):
    import os
    import ship
    fake = tmp_path / 'design-check'
    fake.write_text('#!/bin/sh\necho \'{"exit_code":3,"errors":["validation input error in validation.json: unknown key"]}\'\nexit 3\n')
    fake.chmod(0o755)
    web = ship.json_command([str(fake)], tmp_path, dict(os.environ))  # used to raise 'validation exit status mismatch'
    assert web['exit_code'] == 3
    assert ship.validation_errors(web) == web['errors'], 'the key and its place reach the person who pushed'
    # Any other failure keeps the generic first line, now followed by the cause the check reported (see test_runtime_mismatch_detail).
    assert ship.validation_errors({'exit_code': 2, 'errors': ['L1 failed; rendering was not run']}) == [
        'L0/L1/L2 validation failed', 'L1 failed; rendering was not run']
