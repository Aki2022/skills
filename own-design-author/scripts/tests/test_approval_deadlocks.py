"""Two ways the approval commands used to leave no way forward (seen in a product repository's LP trial):

1. `approve --prepare` refused while L0 was red, though the only red was the missing approval of a product item a shipped
   screen pulls (IA_BLUEPRINT_ITEM_UNAPPROVED, whose own message says to run `approve --prepare`). Preparing never writes
   an approval: the owner's words are recorded by `approve --request` alone.
2. `retire-approvals` could not retire a ledger row about a screen that is gone: a page exclusion (`ds:web:page:`, the app
   screen left out of the checks) or a product item of the blueprint's screens (`ia:item:`). L0 stopped with the generic
   "approval target absent", and the retire plan listed nothing, so the row could only be removed by hand.
"""
import copy
import json
import os
from pathlib import Path
import subprocess
import sys

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_core import project, write, check, approve, approve_rows, SKILL  # noqa: E402,F401
import layer_paths as lp  # noqa: E402

IA_TESTS = SKILL.parent / 'own-infoarch-author/scripts/tests'
if str(IA_TESTS) not in sys.path:
    sys.path.insert(0, str(IA_TESTS))

PAGE_KEY = 'ds:web:page:app/login/page.tsx'
GONE_ITEM = 'ia:item:pri-0099'


def ledger_rows(root):
    import yaml
    return yaml.safe_load(lp.path(root, 'ledger').read_text()) or []


def add_rows(root, *rows):
    import yaml
    kept = ledger_rows(root)
    lp.path(root, 'ledger').write_text(yaml.safe_dump(kept + [
        {'key': k, 'value_hash': h, 'approver': 'fixture-owner', 'date': '2026-11-19'} for k, h in rows],
        allow_unicode=True, sort_keys=False))


def with_blueprint(project, **kw):
    root, _ = project
    from blueprint_fixtures import SCREENS, write_blueprint
    write_blueprint(root, screens=kw.pop('screens', SCREENS), **kw)
    config = json.loads(lp.path(root, 'design_config').read_text())
    config['modules'] = {'ia': '0.4.0'}
    write(lp.path(root, 'design_config'), config)
    return root


def thin(project):
    root, _ = project
    config = json.loads(lp.path(root, 'design_config').read_text())
    config.pop('items', None)
    config['thin_layer'] = True
    write(lp.path(root, 'design_config'), config)
    return root


def errors_with(result, word):
    return [e for e in result['errors'] if word in e]


# ---- 1. approve --prepare is not blocked by the approval it prepares ----

def test_an_unapproved_item_on_a_shipped_screen_can_be_prepared_and_then_recorded(project):
    from owner_approval import approve_request, prepare
    approve(project)
    root = with_blueprint(project, skip=('pri-0001',))  # the owner has not approved this one item yet
    red = check(project)
    assert red['exit_code'] == 2 and errors_with(red, 'IA_BLUEPRINT_ITEM_UNAPPROVED'), red['errors']
    ledger = lp.path(root, 'ledger').read_bytes()
    request = prepare(root, project[1], targets=['ia:item:pri-0001'])
    assert [r['key'] for r in request['rows']] == ['ia:item:pri-0001']
    assert lp.path(root, 'ledger').read_bytes() == ledger  # preparing never writes an approval
    approve_request(root, project[1], request, 'fixture-owner', owner_words='この項目を承認する',
                    approved_on=request['rows'][0]['date'])
    assert not errors_with(check(project), 'IA_BLUEPRINT_ITEM_UNAPPROVED')


def test_an_item_changed_after_approval_on_a_shipped_screen_can_be_prepared_again(project):
    from blueprint_fixtures import PRODUCT
    from owner_approval import prepare
    approve(project)
    root = with_blueprint(project)
    changed = copy.deepcopy(PRODUCT)
    changed['principles']['pri-0001']['text'] = 'いちばん知りたい状態を、画面の最上部に置く'
    with_blueprint(project, product=changed, confirmed=False)
    red = check(project)
    assert errors_with(red, 'IA_BLUEPRINT_ITEM_UNAPPROVED') and errors_with(red, 'approval hash mismatch: ia:item:pri-0001'), red['errors']
    assert [r['key'] for r in prepare(root, project[1], targets=['ia:item:pri-0001'])['rows']] == ['ia:item:pri-0001']


def test_prepare_still_refuses_when_another_error_is_red_beside_the_approval_gap(project):
    from blueprint_fixtures import SCREENS
    from owner_approval import prepare
    approve(project)
    broken = [copy.deepcopy(s) for s in SCREENS]
    broken[0]['constraints'] = ['con-0099']  # a reference to an item that does not exist: damage, not an approval gap
    root = with_blueprint(project, screens=broken, skip=('pri-0001',))
    red = check(project)
    assert errors_with(red, 'IA_BLUEPRINT_ITEM_UNAPPROVED') and errors_with(red, 'IA_BLUEPRINT_REF_BROKEN'), red['errors']
    ledger = lp.path(root, 'ledger').read_bytes()
    with pytest.raises(ValueError, match='repair structural'):
        prepare(root, project[1], targets=['ia:item:pri-0001'])
    assert lp.path(root, 'ledger').read_bytes() == ledger


def test_prepare_from_the_command_line_with_an_unapproved_item_on_a_shipped_screen(project):
    root, catalogs = project
    approve(project)
    with_blueprint(project, skip=('pri-0001',))
    env = dict(os.environ, DESIGN_AUTHOR_PYTHON=sys.executable)
    run = subprocess.run([str(SKILL / 'scripts/design-author'), 'approve', '--prepare', '--target', 'ia:item:pri-0001',
                          '--repo', str(root), '--catalog-dir', str(catalogs)], env=env, capture_output=True, text=True)
    assert run.returncode == 0, run.stdout + run.stderr
    assert [r['key'] for r in json.loads(run.stdout)['rows']] == ['ia:item:pri-0001']


# ---- 2. retire-approvals retires the rows of screens that are gone ----

def stale_page_row(project, drop):
    """A thin repository whose ledger approves the exclusion of an app screen, after the exclusion went away."""
    from test_page_coverage import web_repo, L0_PAGES
    root = thin(project)
    web_repo(project, L0_PAGES)
    targets = check(project)['approval_targets']
    approve_rows(project, [{'key': k, 'value_hash': v} for k, v in targets.items() if k.endswith('color.primary') or k == PAGE_KEY])
    if drop == 'validation':
        lp.path(root, 'validation').unlink()  # the screen list itself is gone
    else:
        pages = copy.deepcopy(L0_PAGES)
        pages['excluded'] = {}
        pages['covered']['app/login/page.tsx'] = ['html']
        validation = json.loads(lp.path(root, 'validation').read_text())
        validation['pages'] = pages
        validation['html'] = ['index.html', 'app/login/page.tsx']
        write(lp.path(root, 'validation'), validation)
    return root


@pytest.mark.parametrize('drop', ['validation', 'exclusion'])
def test_an_approval_of_a_screen_exclusion_that_is_gone_is_named_not_a_crash(project, drop):
    stale_page_row(project, drop)
    result = check(project)
    assert not errors_with(result, 'absent from catalog'), result['errors']
    assert any('page exclusions no longer in the file: 1' in w for w in result['warnings']), result['warnings']
    assert PAGE_KEY in result['stale_approvals']


@pytest.mark.parametrize('drop', ['validation', 'exclusion'])
def test_retire_approvals_retires_a_screen_exclusion_row_with_the_owners_words(project, drop):
    import thin_migrate
    root = stale_page_row(project, drop)
    plan = thin_migrate.retire_plan(root, project[1])
    assert plan['rows'] == [PAGE_KEY] and plan['other_errors'] == []
    before = lp.path(root, 'ledger').read_bytes()
    with pytest.raises(ValueError):
        thin_migrate.retire_apply(root, project[1], plan_sha256=plan['plan_sha256'])  # no owner words: refused
    with pytest.raises(ValueError, match='plan'):
        thin_migrate.retire_apply(root, project[1], plan_sha256='0' * 64, owner_words='外す', approved_on='2026-12-07')
    assert lp.path(root, 'ledger').read_bytes() == before
    result = thin_migrate.retire_apply(root, project[1], plan_sha256=plan['plan_sha256'], owner_words='外す', approved_on='2026-12-07')
    assert result['retired'] == [PAGE_KEY] and result['commit_trailer'] == 'Owner-Approval: 「外す」 (2026-12-07)'
    assert [r['key'] for r in ledger_rows(root)] == ['ds:web:token:color.primary']
    assert thin_migrate.retire_plan(root, project[1])['rows'] == []


def test_a_current_screen_exclusion_approval_is_never_offered_for_retirement(project):
    import thin_migrate
    from test_page_coverage import web_repo, L0_PAGES
    root = thin(project)
    web_repo(project, L0_PAGES)
    targets = check(project)['approval_targets']
    approve_rows(project, [{'key': k, 'value_hash': v} for k, v in targets.items() if k.endswith('color.primary') or k == PAGE_KEY])
    assert thin_migrate.retire_plan(root, project[1])['rows'] == []
    assert not any('page exclusions no longer' in w for w in check(project)['warnings'])


def test_an_approval_of_a_product_screen_item_that_is_gone_can_be_retired(project):
    import thin_migrate
    approve(project)
    root = with_blueprint(project)
    thin(project)
    add_rows(root, (GONE_ITEM, '1' * 64))  # an item the blueprint's screens no longer have
    result = check(project)
    assert not errors_with(result, 'absent from catalog'), result['errors']
    assert any('product items no longer in the blueprint: 1' in w for w in result['warnings']), result['warnings']
    plan = thin_migrate.retire_plan(root, project[1])
    assert plan['rows'] == [GONE_ITEM], plan
    kept_items = sorted(r['key'] for r in ledger_rows(root) if r['key'].startswith('ia:item:') and r['key'] != GONE_ITEM)
    result = thin_migrate.retire_apply(root, project[1], plan_sha256=plan['plan_sha256'], owner_words='古い項目の承認を外す',
                                       approved_on='2026-12-07')
    assert result['retired'] == [GONE_ITEM]
    assert sorted(r['key'] for r in ledger_rows(root) if r['key'].startswith('ia:item:')) == kept_items  # the live ones stay


def test_item_rows_are_not_offered_for_retirement_while_the_blueprint_cannot_be_read(project):
    """A broken blueprint yields no item hashes; reading that as "every item row is stale" would retire live approvals."""
    import thin_migrate
    approve(project)
    root = with_blueprint(project)
    thin(project)
    (lp.path(root, 'infoarch', 'blueprint') / 'product.yaml').write_text('stories: [unclosed\n')
    result = check(project)
    assert result['exit_code'] == 2 and errors_with(result, 'IA_YAML'), result['errors']
    assert not [k for k in result['stale_approvals'] if k.startswith('ia:item:')]
    assert not [k for k in thin_migrate.retire_plan(root, project[1])['rows'] if k.startswith('ia:item:')]


def test_a_screen_exclusion_approval_is_not_offered_for_retirement_while_the_list_cannot_be_read(project):
    """A malformed exclusion list yields no keys; reading that as "the exclusion is gone" would retire a live approval."""
    import thin_migrate
    root = stale_page_row(project, 'exclusion')
    validation = json.loads(lp.path(root, 'validation').read_text())
    validation['pages']['excluded'] = ['app/login/page.tsx']  # not the {page: reason} object
    write(lp.path(root, 'validation'), validation)
    result = check(project)
    assert result['exit_code'] == 2, result['errors']
    assert PAGE_KEY not in result['stale_approvals']
    assert PAGE_KEY not in thin_migrate.retire_plan(root, project[1])['rows']
