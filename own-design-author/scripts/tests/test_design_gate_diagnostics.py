"""The design gate must say why it failed (Aki2022/skills#200, "Also in scope").

1. Every non-zero L0 exit carries a non-empty, specific reason in `reasons`. Exit 1 is reached with an empty `errors`
   list (warnings only), so `errors` alone never explained it.
2. A missing dependency names the interpreter that was used and says DESIGN_AUTHOR_PYTHON selects another one.
"""
import json
import sys

import pytest

from test_core import project, check, approve  # noqa: F401  (project is a fixture; test_core puts scripts/ on the path)
import brand_core
import design_author
import dtcg
import layer_paths as lp


# ---- (a) non-zero L0 exits always carry a reason ---------------------------------------------------------------------

def test_exit_1_with_empty_errors_names_its_cause(project):
    result = check(project)
    assert result['exit_code'] == 1
    assert result['errors'] == []  # the incident shape: exit 1, nothing in `errors`
    reasons = result['reasons']
    assert reasons and all(isinstance(r, str) and r.strip() for r in reasons)
    # the reason is the specific warning that caused the exit, not a generic "failed"
    assert any('proposed' in r for r in reasons)
    assert any(w in reasons for w in result['warnings'] if w.startswith('proposed') or 'proposed' in w)


def test_exit_1_reason_does_not_blame_advisory_warnings(project):
    result = check(project)
    assert result['exit_code'] == 1
    assert not any(r.startswith(design_author.ADVISORY_WARNINGS) for r in result['reasons'])


def test_exit_2_reasons_are_the_errors(project):
    result = check(project, ship=True)
    assert result['exit_code'] == 2
    assert result['errors']
    assert result['reasons'] == result['errors']


def test_exit_0_has_no_reasons(project):
    approve(project)
    result = check(project, ship=True)
    assert result['exit_code'] == 0
    assert result['reasons'] == []


@pytest.mark.parametrize('code', [1, 2])
def test_backstop_never_returns_an_empty_reason(code):
    """An exit the checker cannot attribute still names itself (and says it is a defect), never an empty list."""
    reasons = design_author.exit_reasons(code, [], [], {'items': 3, 'deferred': 95, 'fulfillment': 0.83})
    assert reasons and all(r.strip() for r in reasons)
    assert str(code) in ' '.join(reasons)


def test_backstop_keeps_errors_and_blames_only_non_advisory_warnings():
    warnings = ['brand core not defined: x', 'deferred items: 95']
    assert design_author.exit_reasons(1, [], warnings, {}) == ['deferred items: 95']
    assert design_author.exit_reasons(2, ['boom'], warnings, {}) == ['boom']
    assert design_author.exit_reasons(0, [], warnings, {}) == []


def test_cli_prints_reasons_for_a_non_zero_exit(project, capsys):
    root, catalogs = project
    code = design_author.main(['check', '--repo', str(root), '--catalog-dir', str(catalogs)])
    out = json.loads(capsys.readouterr().out)
    assert code == 1 and out['exit_code'] == 1
    assert out['errors'] == []
    assert out['reasons']


def test_exception_with_empty_message_still_names_itself(project, monkeypatch):
    """str(ValueError('')) is empty; the error list must not be."""
    def boom(root):
        raise ValueError('')
    monkeypatch.setattr(design_author, '_clear_manifests', boom)
    result = check(project)
    assert result['exit_code'] == 2
    assert result['errors'] and all(e.strip() for e in result['errors'])
    assert result['reasons'] and all(r.strip() for r in result['reasons'])


def test_cli_empty_message_exception_names_itself(project, monkeypatch, capsys):
    root, catalogs = project
    def boom(*a, **k):
        raise ValueError('')
    monkeypatch.setattr(design_author, 'check_design', boom)
    code = design_author.main(['check', '--repo', str(root), '--catalog-dir', str(catalogs)])
    out = json.loads(capsys.readouterr().out)
    assert code == 2
    assert out['errors'] and all(e.strip() for e in out['errors'])


# ---- (b) missing dependency messages name the interpreter and DESIGN_AUTHOR_PYTHON ------------------------------------

def _assert_names_interpreter(message, package):
    assert package in message
    assert sys.executable in message
    assert 'DESIGN_AUTHOR_PYTHON' in message


def test_missing_jsonschema_in_dtcg(monkeypatch):
    monkeypatch.setitem(sys.modules, 'jsonschema', None)  # `import jsonschema` raises ImportError
    with pytest.raises(ValueError) as caught:
        dtcg._validate({})
    _assert_names_interpreter(str(caught.value), 'jsonschema')


def test_missing_jsonschema_in_brand_core(monkeypatch):
    monkeypatch.setitem(sys.modules, 'jsonschema', None)
    with pytest.raises(ValueError) as caught:
        brand_core._schema_errors({})
    _assert_names_interpreter(str(caught.value), 'jsonschema')


def test_missing_pyyaml_in_read_data(monkeypatch, tmp_path):
    monkeypatch.setitem(sys.modules, 'yaml', None)
    path = tmp_path / 'x.yaml'
    path.write_text('key: value\n')  # not JSON, so the YAML branch is taken
    with pytest.raises(ValueError) as caught:
        design_author.read_data(path)
    _assert_names_interpreter(str(caught.value), 'PyYAML')


def test_missing_dependency_reaches_l0_errors_with_the_interpreter(project, monkeypatch):
    """End to end: the L0 result's errors carry the interpreter and the variable, not just the package name."""
    root, _ = project
    # force the YAML branch for a config file that is not JSON
    path = lp.path(root, 'design_config')
    path.write_text('schema_version: 1\n')
    monkeypatch.setitem(sys.modules, 'yaml', None)
    result = check(project)
    assert result['exit_code'] == 2
    joined = ' '.join(result['errors'])
    assert sys.executable in joined and 'DESIGN_AUTHOR_PYTHON' in joined
    assert result['reasons'] == result['errors']
