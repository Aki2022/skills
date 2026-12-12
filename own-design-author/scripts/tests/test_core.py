"""Behavioral L0/CLI tests; fixture catalogs are synthetic, never upstream classifications."""
import copy
import json
import os
from pathlib import Path
import subprocess
import sys

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import layer_paths as lp
from layer_testkit import hero_block
from design_author import check_design, init_design, migrate_design, value_hash
from dtcg import resolve_tokens
from classify import load_policy, classify_response

SKILL = Path(__file__).resolve().parents[2]


def write(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + '\n')


def item(ident='dads-000001', grade='must'):
    row = {'id': ident, 'match_key': ident, 'document': 'fixture', 'title': ident,
           'headings': [ident], 'text': 'A synthetic fixture policy.', 'source_url': 'https://example.org/',
           'evidence_types': ['token', 'doc', 'rule']}
    policy = load_policy()
    choice = 'global1-lp0-product0-presentation0' if grade == 'must' else 'global0-lp0-product0-presentation0'
    answer = {'type':'choice', 'choice':choice, 'confidence':1.0,
              'probabilities':{k:float(k == choice) for k in policy['outcomes']}}
    row['classification'] = classify_response(row,answer,policy['model'],policy)
    return row


@pytest.fixture
def project(tmp_path, monkeypatch):
    root = tmp_path / 'repo'
    root.mkdir()
    subprocess.run(['git', 'init', '-q', str(root)], check=True)
    catalogs = tmp_path / 'catalogs'
    write(catalogs / 'test-v1.json', {'schema_version': 1, 'version': 'test-v1', 'items': [item()]})
    write(catalogs / 'id-ledger.json', {'schema_version': 1, 'next_id': 2,
        'entries': [{'id': 'dads-000001', 'match_key': 'dads-000001', 'retired': False}]})
    subprocess.run(['git','-C',str(root),'remote','add','origin','https://example.org/fixture.git'],check=True)
    init_design(root, 'product-ui', 'test-v1', catalog_dir=catalogs)
    config = json.loads(lp.path(root, 'design_config').read_text())
    config['items'] = {'dads-000001': {'state': 'defined', 'evidence': ['token:color.primary']}}
    write(lp.path(root, 'design_config'), config)
    write(lp.path(root, 'design_dir', 'tokens/brand.tokens.json'), {'color': {'$type': 'color', 'primary': {
        '$value': {'colorSpace': 'srgb', 'components': [0, 0, 0], 'hex': '#000000'},
        '$extensions': {'org.own.design': {'origin': 'proposal'}}}}})
    return root, catalogs


def check(project, **kw):
    root, catalogs = project
    return check_design(root, catalog_dir=catalogs, **kw)


def approve_rows(project,rows):
    root,_=project
    write(lp.path(root, 'ledger'),[
        {**row,'approver':'fixture-owner','date':'2026-10-22'} for row in rows])


def approve(project):
    result=check(project)
    value=result['manifest']['web']['tokens']['color.primary']['value_hash']
    approve_rows(project,[{'key':'ds:web:token:color.primary','value_hash':value}])


def test_proposed_warning_and_ship_rejection(project):
    result = check(project)
    assert result['exit_code'] == 1
    assert result['counts']['proposed'] == 1
    assert check(project, ship=True)['exit_code'] == 2
    assert not lp.path(project[0], 'resolved', 'web.json').exists()


def test_approved_green_then_changed_value_is_red(project):
    approve(project)
    assert check(project, ship=True)['exit_code'] == 0
    p = lp.path(project[0], 'design_dir', 'tokens/brand.tokens.json')
    data = json.loads(p.read_text())
    data['color']['primary']['$value']['components'] = [1, 1, 1]
    data['color']['primary']['$value']['hex'] = '#ffffff'
    write(p, data)
    result = check(project)
    assert result['exit_code'] == 2
    assert any('approval' in e for e in result['errors'])


@pytest.mark.parametrize('case', ['must-empty', 'approval-mismatch', 'relaxed-minimum', 'zero-target', 'unknown-id'])
def test_five_required_red_cases(project, case):
    root, catalogs = project
    config = json.loads(lp.path(root, 'design_config').read_text())
    if case == 'must-empty':
        config['items'] = {}
    elif case == 'approval-mismatch':
        write(lp.path(root, 'ledger'), [{'token_path': 'color.primary', 'value_hash': 'bad',
                                               'approver': 'fixture-owner', 'date': '2026-10-21'}])
    elif case == 'relaxed-minimum':
        write(lp.path(root, 'design_dir', 'profiles/web.json'), {'media': 'web', 'minimums': {'text_contrast': 1}})
    elif case == 'zero-target':
        write(catalogs / 'test-v1.json', {'schema_version': 1, 'version': 'test-v1', 'items': []})
    else:
        config['items']['unknown-id'] = {'state': 'n-a', 'reason': 'not applicable'}
    write(lp.path(root, 'design_config'), config)
    result = check(project)
    assert result['exit_code'] == 2, result
    assert result['errors']
    run = subprocess.run([sys.executable, str(SKILL / 'scripts/design_author.py'), 'check',
        '--repo', str(root), '--catalog-dir', str(catalogs)], cwd=root, capture_output=True, text=True)
    assert run.returncode == 2, run.stdout + run.stderr
    assert json.loads(run.stdout)['exit_code'] == 2


def test_cli_real_git_root_and_five_cases(project):
    root, catalogs = project
    cmd = [sys.executable, str(SKILL / 'scripts/design_author.py'), 'check', '--repo', str(root),
           '--catalog-dir', str(catalogs)]
    run = subprocess.run(cmd, cwd=root, capture_output=True, text=True)
    assert run.returncode == 1, run.stderr + run.stdout
    data = json.loads(run.stdout)
    assert data['counts']['items'] == 1
    assert lp.path(root, 'resolved', 'web.json').exists()
    lp.path(root, 'design_config').write_text('{"catalog_version":"missing"}')
    run = subprocess.run(cmd, cwd=root, capture_output=True, text=True)
    assert run.returncode == 2
    assert not lp.path(root, 'resolved', 'web.json').exists()


def test_unknown_version_unclassified_and_unknown_preset_fail(project):
    root, catalogs = project
    p = catalogs / 'test-v1.json'
    data = json.loads(p.read_text())
    data['items'][0]['classification'] = None
    write(p, data)
    result = check(project)
    assert result['exit_code'] == 2
    assert result['counts']['unclassified'] == 1
    with pytest.raises(ValueError):
        init_design(root.parent / 'other', 'unknown', 'test-v1', catalog_dir=catalogs)


def test_defined_requires_real_evidence_and_doc_body(project):
    root, _ = project
    p = lp.path(root, 'design_config')
    config = json.loads(p.read_text())
    config['items']['dads-000001']['evidence'] = ['doc:DESIGN.md#missing']
    write(p, config)
    assert check(project)['exit_code'] == 2
    config['items']['dads-000001']['evidence'] = ['doc:DESIGN.md#dads-000001']
    write(p, config)
    lp.path(root, 'design_dir', 'DESIGN.md').write_text('# Brand\n\n## dads-000001\n\n')
    assert check(project)['exit_code'] == 2
    lp.path(root, 'design_dir', 'DESIGN.md').write_text('# Brand\n\n## dads-000001\nUse token:color.primary for primary actions.\n')
    assert check(project)['exit_code'] == 1


def test_must_na_needs_reason_and_hash_bound_approval(project):
    root, _ = project
    p = lp.path(root, 'design_config')
    config = json.loads(p.read_text())
    config['items']['dads-000001'] = {'state': 'n-a', 'reason': 'No interactive surface.'}
    write(p, config)
    assert check(project)['exit_code'] == 2
    digest=check(project)['manifest']['web']['items']['dads-000001']['value_hash']
    approve_rows(project,[{'key':'ds:web:item:dads-000001','value_hash':digest}])
    assert check(project)['exit_code'] == 1  # remaining token is still proposed
    config['items']['dads-000001']['reason'] = 'Changed reason'
    write(p, config)
    assert check(project)['exit_code'] == 2


def test_origin_reference_requires_notice(project):
    root, _ = project
    p = lp.path(root, 'design_dir', 'tokens/brand.tokens.json')
    data = json.loads(p.read_text())
    data['color']['primary']['$extensions']['org.own.design']['origin'] = 'reference:example'
    write(p, data)
    assert check(project)['exit_code'] == 2
    write(lp.path(root, 'design_dir', 'NOTICE'), {'sources': [{'id': 'example', 'url': 'https://example.org/',
        'commit': 'v1', 'license': 'MIT', 'copyright': 'Example contributors', 'edited': True}]})
    assert check(project)['exit_code'] == 1


def test_rule_uncovered_is_visible_and_ship_fails(project):
    root, _ = project
    config = json.loads(lp.path(root, 'design_config').read_text())
    config['items']['dads-000001']['evidence'] = ['rule:contrast-text']
    write(lp.path(root, 'design_config'), config)
    write(lp.path(root, 'checks', 'web.yaml'), {'rules': [{'id': 'contrast-text', 'kind': 'contrast',
        'targets': ['body'], 'minimum': 4.5}]})
    assert check(project)['counts']['uncovered'] == 1
    approve(project)
    assert check(project, ship=True)['exit_code'] == 2
    write(lp.path(root, 'checks', 'web.yaml'), {'rules': [{'id': 'evil', 'command': 'echo bypass'}]})
    assert check(project)['exit_code'] == 2


def test_duplicate_yaml_key_path_escape_and_duplicate_approval_fail(project):
    root, _ = project
    original = lp.path(root, 'design_config').read_text()
    lp.path(root, 'design_config').write_text('catalog_version: test-v1\ncatalog_version: test-v1\n')
    assert check(project)['exit_code'] == 2
    lp.path(root, 'design_config').write_text(original)
    config = json.loads(original)
    config['items']['dads-000001']['evidence'] = ['doc:../../secret#entry']
    write(lp.path(root, 'design_config'), config)
    assert check(project)['exit_code'] == 2
    write(lp.path(root, 'design_config'), json.loads(original))
    approve(project)
    rows = json.loads(lp.path(root, 'ledger').read_text())
    write(lp.path(root, 'ledger'), rows * 2)
    assert check(project)['exit_code'] == 2


def test_migrate_only_adds_deferred_and_keeps_old_until_command(project):
    root, catalogs = project
    old = lp.path(root, 'design_config').read_text()
    write(catalogs / 'test-v2.json', {'schema_version': 1, 'version': 'test-v2',
        'items': [item(), item('dads-000002')]})
    ledger = json.loads((catalogs / 'id-ledger.json').read_text())
    ledger['entries'].append({'id': 'dads-000002', 'match_key': 'dads-000002', 'retired': False})
    ledger['next_id'] = 3
    write(catalogs / 'id-ledger.json', ledger)
    assert check(project)['exit_code'] == 1
    assert lp.path(root, 'design_config').read_text() == old
    result = migrate_design(root, 'test-v2', catalog_dir=catalogs)
    assert result['added'] == ['dads-000002']
    assert check(project)['exit_code'] == 2
    assert json.loads(lp.path(root, 'design_config').read_text())['items']['dads-000001']['state'] == 'defined'
    with pytest.raises(ValueError):
        init_design(root, 'lp', 'test-v2', catalog_dir=catalogs)


def test_asset_manifest_has_content_hash_and_no_absolute_paths(project):
    root, _ = project
    lp.path(root, 'assets').mkdir(exist_ok=True)
    lp.path(root, 'assets', 'logo.svg').write_text('<svg/>')
    assert check(project)['exit_code'] == 1
    assets = json.loads(lp.path(root, 'assets_index').read_text())
    assert assets['assets'][0]['path'] == 'assets/logo.svg'
    assert len(assets['assets'][0]['sha256']) == 64


def test_dtcg_alias_units_css_and_schema_failure():
    tokens = {'space': {'$type': 'dimension', 'base': {'$value': {'value': 1.5, 'unit': 'rem'}},
                      'alias': {'$value': '{space.base}'}}}
    result = resolve_tokens([tokens])
    assert result['space.alias']['css'] == '1.5rem'
    assert result['space.alias']['value'] == result['space.base']['value']
    with pytest.raises(ValueError):
        resolve_tokens([{'bad': {'$type': 'dimension', '$value': {'value': 'wrong', 'unit': 'px'}}}])
    with pytest.raises(ValueError):
        resolve_tokens([{'a': {'$type': 'number', '$value': '{b}'}, 'b': {'$value': '{a}'}}])
    with pytest.raises(ValueError):
        resolve_tokens([{'a': {'$type': 'color', '$value': {'colorSpace': 'srgb', 'components': [0, 0, 0]}}}])


def test_alias_hash_changes_with_target_and_css_names_do_not_collide():
    data = {'color': {'base': {'$type': 'number', '$value': 1},
                      'alias': {'$type': 'number', '$value': '{color.base}'}}}
    first = resolve_tokens([data])
    data['color']['base']['$value'] = 2
    second = resolve_tokens([data])
    assert first['color.alias']['value_hash'] != second['color.alias']['value_hash']
    with pytest.raises(ValueError):
        resolve_tokens([{'a-b': {'$type': 'number', '$value': 1}, 'a': {'b': {'$type': 'number', '$value': 2}}}])


def test_nice_na_approval_is_still_hash_bound(project):
    root, catalogs = project
    catalog = json.loads((catalogs / 'test-v1.json').read_text())
    catalog['items'][0] = item(grade='nice-to-have')
    write(catalogs / 'test-v1.json', catalog)
    config = json.loads(lp.path(root, 'design_config').read_text())
    config['items']['dads-000001'] = {'state':'n-a','reason':'No such surface.'}
    write(lp.path(root, 'design_config'),config)
    write(lp.path(root, 'ledger'),[{'item_id':'dads-000001','value_hash':'wrong',
        'approver':'fixture-owner','date':'2026-10-21'}])
    assert check(project)['exit_code'] == 2


def test_fake_markdown_anchor_inside_code_fence_is_not_evidence(project):
    root, _ = project
    config = json.loads(lp.path(root, 'design_config').read_text())
    config['items']['dads-000001']['evidence'] = ['doc:DESIGN.md#dads-000001']
    write(lp.path(root, 'design_config'),config)
    lp.path(root, 'design_dir', 'DESIGN.md').write_text('# Brand\n```md\n## dads-000001\nUse token:color.primary.\n```\n')
    assert check(project)['exit_code'] == 2


def test_srgb_fallback_cannot_silently_disagree_with_components():
    with pytest.raises(ValueError):
        resolve_tokens([{'color':{'$type':'color','$value':{'colorSpace':'srgb','components':[0,0,0],'hex':'#ffffff'}}}])


def test_catalog_classification_stale_input_is_rejected(project):
    _, catalogs = project
    p = catalogs / 'test-v1.json'
    data = json.loads(p.read_text())
    data['items'][0]['text'] += ' Materially changed.'
    write(p, data)
    assert check(project)['exit_code'] == 2


def test_generic_font_fallback_remains_a_css_keyword():
    resolved = resolve_tokens([{'font':{'$type':'fontFamily','$value':['Noto Sans JP','sans-serif']}}])
    assert resolved['font']['css'] == '"Noto Sans JP", sans-serif'


def test_removed_unresolved_must_remains_a_gate_after_migration(project):
    root,catalogs=project
    old=json.loads((catalogs/'test-v1.json').read_text())
    old['items'].append(item('dads-000002'))
    write(catalogs/'test-v1.json',old)
    ledger=json.loads((catalogs/'id-ledger.json').read_text())
    ledger['entries'].append({'id':'dads-000002','match_key':'dads-000002','retired':True})
    ledger['next_id']=3
    write(catalogs/'id-ledger.json',ledger)
    assert check(project)['exit_code']==2
    write(catalogs/'test-v2.json',{'schema_version':1,'version':'test-v2','items':[item()]})
    migrate_design(root,'test-v2',catalog_dir=catalogs)
    assert check(project)['exit_code']==2
    config=json.loads(lp.path(root, 'design_config').read_text())
    assert config['retired_items']['dads-000002']['state']=='deferred'
    write(catalogs/'test-v3.json',{'schema_version':1,'version':'test-v3','items':old['items']})
    migrate_design(root,'test-v3',catalog_dir=catalogs)
    restored=json.loads(lp.path(root, 'design_config').read_text())
    assert not restored.get('retired_items')
    assert restored['items']['dads-000002']['state']=='deferred'


def test_failed_check_invalidates_asset_index_and_unlinks_derived_symlink(project):
    root,_=project
    assert check(project)['exit_code']==1
    assert lp.path(root, 'assets_index').exists()
    resolved=lp.path(root, 'resolved')
    old=root/'previous-resolved'
    resolved.rename(old)
    resolved.symlink_to(old,target_is_directory=True)
    result=check(project)
    assert result['exit_code']==2
    assert not lp.path(root, 'assets_index').exists()
    assert not resolved.exists() and not resolved.is_symlink()
    assert (old/'web.json').is_file()  # No deletion through a link to another directory.


def test_export_failure_leaves_no_partial_generated_contract(project,monkeypatch):
    root,_=project
    original=Path.write_text
    def fail_css(path,*args,**kwargs):
        if path.suffix=='.css':
            raise OSError('fixture CSS export failure')
        return original(path,*args,**kwargs)
    monkeypatch.setattr(Path,'write_text',fail_css)
    assert check(project)['exit_code']==2
    assert not lp.path(root, 'assets_index').exists()
    assert not lp.path(root, 'resolved', 'web.json').exists()


def test_fresh_init_reports_empty_must_even_before_first_token(project):
    root,catalogs=project
    import shutil
    shutil.rmtree(lp.path(root, 'design_dir'))
    init_design(root,'product-ui','test-v1',catalog_dir=catalogs)
    result=check(project)
    assert result['exit_code']==2
    assert result['counts']['deferred']==1
    assert any('must item is empty' in e for e in result['errors'])


def test_factory_preflight_preserves_warning_and_failure(project):
    root, catalogs = project
    entry = SKILL.parent / 'own-web-build/scripts/preflight.py'
    env = dict(os.environ, DESIGN_AUTHOR_PYTHON=sys.executable)
    argv = [sys.executable, str(entry), '--repo', str(root), '--catalog-dir', str(catalogs)]
    run = subprocess.run(argv, env=env, capture_output=True, text=True)
    assert run.returncode == 1
    assert json.loads(run.stdout)['counts']['proposed'] == 1
    assert lp.path(root, 'resolved', 'web.json').is_file()
    write(lp.path(root, 'design_config'), {})
    run = subprocess.run(argv, env=env, capture_output=True, text=True)
    assert run.returncode == 2
    assert not lp.path(root, 'resolved', 'web.json').exists()


def test_l0_generates_tailwind_contract_from_resolved_values(project):
    root, _ = project
    result = check(project)
    manifest = result['manifest']['web']
    artifact = manifest['artifacts']['tailwind.config.cjs']
    generated = lp.path(root, 'resolved', 'tailwind.config.cjs')
    assert generated.read_text() == artifact['content']
    assert 'color-primary' in generated.read_text()
    # Generated contracts must not survive failed validation.
    write(lp.path(root, 'design_config'), {})
    assert check(project)['exit_code'] == 2
    assert not generated.exists()


def test_l1_checks_real_generated_config_and_zero_targets(project):
    root, _ = project
    assert check(project)['exit_code'] == 1
    audit = SKILL.parent / 'own-web-build/scripts/audit_html.py'
    html = root / 'index.html'
    html.write_text('<html lang="ja"><meta name="viewport"><main><h1>fixture</h1></main>'
                    '<style>:focus-visible{} @media(min-width:1px){}</style></html>')
    config = root / 'tailwind.config.cjs'
    config.write_bytes(lp.path(root, 'resolved', 'tailwind.config.cjs').read_bytes())
    argv = [sys.executable, str(audit), str(html), '--manifest', str(lp.path(root, 'resolved', 'web.json')),
            '--tailwind', str(config)]
    assert subprocess.run(argv, capture_output=True).returncode == 0
    config.write_text('module.exports = {theme: {colors: {primary: "black"}}}')
    assert subprocess.run(argv, capture_output=True).returncode == 2
    config.write_bytes(lp.path(root, 'resolved', 'tailwind.config.cjs').read_bytes())
    html.write_text('<html><body></body></html>')
    run = subprocess.run(argv, capture_output=True, text=True)
    assert run.returncode == 1 and 'RESULT: FAIL' in run.stdout, run.stdout + run.stderr
    # Change an input outside the validator: a stale generated manifest must fail.
    lp.path(root, 'design_dir', 'DESIGN.md').write_text('changed')
    assert subprocess.run(argv, capture_output=True).returncode == 2


def test_l1_without_declared_configs_checks_only_the_configs_that_govern_the_audited_page(project):
    # With no project Tailwind contract declared, the audit reads the configs above the audited page (the ones its
    # build can use), not every config in the repository: an unrelated app's stale config must not stop the audit of a
    # page that does not use it, and a stale config above the page must still stop it.
    root, _ = project
    assert check(project)['exit_code'] == 1
    audit = SKILL.parent / 'own-web-build/scripts/audit_html.py'
    page_dir = root / 'build/lp'
    page_dir.mkdir(parents=True)
    html = page_dir / 'index.html'
    # The page loads a built stylesheet, so a config on its path can govern it (an inline-only page cannot; see
    # test_l1_self_contained_page.py).
    (page_dir / 'app.css').write_text('body{}')
    html.write_text('<html lang="ja"><meta name="viewport"><link rel="stylesheet" href="app.css"><main><h1>fixture</h1></main>'
                    '<style>:focus-visible{} @media(min-width:1px){}</style></html>')
    other = root / 'apps/web/tailwind.config.js'
    other.parent.mkdir(parents=True)
    other.write_text('module.exports = {theme: {colors: {primary: "black"}}}')
    argv = [sys.executable, str(audit), str(html), '--manifest', str(lp.path(root, 'resolved', 'web.json'))]
    run = subprocess.run(argv, capture_output=True, text=True)
    assert run.returncode == 0, run.stdout + run.stderr
    governing = page_dir / 'tailwind.config.js'
    governing.write_text('module.exports = {theme: {colors: {primary: "black"}}}')
    assert subprocess.run(argv, capture_output=True).returncode == 2
    governing.write_bytes(lp.path(root, 'resolved', 'tailwind.config.cjs').read_bytes())
    assert subprocess.run(argv, capture_output=True).returncode == 0
    (root / 'tailwind.config.cjs').write_text('module.exports = {}')
    assert subprocess.run(argv, capture_output=True).returncode == 2


def test_l1_without_declared_configs_stops_for_a_page_outside_the_repository(project, tmp_path):
    # Above a page outside the repository there is no config the audit can tell governs it, so reading none and
    # passing would look like a checked page. With no contract declared and no --tailwind given, the audit stops.
    root, _ = project
    assert check(project)['exit_code'] == 1
    audit = SKILL.parent / 'own-web-build/scripts/audit_html.py'
    outside = tmp_path / 'elsewhere'
    outside.mkdir()
    html = outside / 'index.html'
    html.write_text('<html lang="ja"><meta name="viewport"><main><h1>fixture</h1></main>'
                    '<style>:focus-visible{} @media(min-width:1px){}</style></html>')
    (outside / 'tailwind.config.js').write_text('module.exports = {}')
    argv = [sys.executable, str(audit), str(html), '--manifest', str(lp.path(root, 'resolved', 'web.json'))]
    run = subprocess.run(argv, capture_output=True, text=True)
    assert run.returncode == 2, run.stdout + run.stderr
    assert 'outside the repository' in run.stdout
    explicit = argv + ['--tailwind', str(lp.path(root, 'resolved', 'tailwind.config.cjs'))]
    assert subprocess.run(explicit, capture_output=True).returncode == 0


@pytest.mark.skipif(os.environ.get('DESIGN_BROWSER_TEST') != '1', reason='explicit browser fixture run required')
def test_real_l2_palette_empty_targets_and_layout_regression(project, tmp_path):
    root, _ = project
    node = os.environ['DESIGN_TEST_NODE']
    tokens = {
        'color': {'$type':'color', 'black':{'$value':{'colorSpace':'srgb','components':[0,0,0],'hex':'#000000'}},
                  'white':{'$value':{'colorSpace':'srgb','components':[1,1,1],'hex':'#ffffff'}},
                  'clear':{'$value':{'colorSpace':'srgb','components':[0,0,0],'hex':'#000000','alpha':0}}},
        'font': {'$type':'fontFamily', '$value':['sans-serif']},
        'radius': {'$type':'dimension', '$value':{'value':0,'unit':'px'}}}
    for group in tokens.values():
        if '$value' in group:
            group['$extensions']={'org.own.design':{'origin':'proposal'}}
        else:
            for name, token in group.items():
                if not name.startswith('$'):
                    token['$extensions']={'org.own.design':{'origin':'proposal'}}
    # Keep fixture catalog evidence valid.
    tokens['color']['primary'] = tokens['color']['black']
    write(lp.path(root, 'design_dir', 'tokens/brand.tokens.json'), tokens)
    assert check(project)['exit_code'] == 1
    manifest = lp.path(root, 'resolved', 'web.json')
    page = root / 'index.html'
    normal = ('<!doctype html><html lang="en"><head><title>Fixture</title>'
              '<style>body{background:white;font:16px/1.5 sans-serif}'
              '*{color:black;border-color:black;outline-color:black;text-decoration-color:black;'
              'background-color:transparent;border-radius:0}body{background-color:white}'
              '</style></head><body><main>' + hero_block('Fixture') + '<p>Readable fixture text.</p>'
              '</main></body></html>')
    script = SKILL.parent / 'own-web-build/scripts/measure_render.mjs'
    def measure(source, html, name):
        page.write_text(html)
        output = tmp_path / (name + '.json')
        run = subprocess.run([node,str(source),page.as_uri(),'--manifest',str(manifest),
                              '--profile','lp','--viewports','375','--schemes','light','--json',str(output)],
                             cwd=SKILL.parent, capture_output=True, text=True)
        assert run.returncode in (0,1), run.stderr
        return json.loads(output.read_text())
    green = measure(script, normal, 'green')
    assert green['runs'][0]['design']['targetCount'] == 5  # 3 elements of the plain page + the hero section and its visual
    assert green['runs'][0]['design']['failures'] == []
    assert not any(f['id'] == 'zero-targets' for f in green['failures'])
    if os.environ.get('AXE_CORE_PATH'):
        assert green['failures'] == [], green['failures']
    bad = measure(script, normal.replace('Readable fixture text.',
                  '<span style="color:rgb(255,0,0)">Outside palette</span>'), 'outside')
    assert any(f['id'] == 'design-palette' for f in bad['failures'])
    empty = measure(script, '<html><head><title>Empty</title></head><body></body></html>', 'empty')
    assert any(f['id'] == 'zero-targets' for f in empty['failures'])
    before = os.environ.get('DESIGN_BASELINE_MEASURE')
    if before:
        import base64
        svg = '<svg xmlns="http://www.w3.org/2000/svg" width="300" height="120"><rect width="300" height="120" fill="white"/></svg>'
        image = 'data:image/svg+xml;base64,' + base64.b64encode(svg.encode()).decode()
        overlap = ('<div style="position:relative;width:300px;height:120px">'
                   '<img alt="fixture" src="' + image + '" width="300" height="120" '
                   'style="position:absolute;top:0;left:0">'
                   '<p style="position:relative;z-index:1">Text over fixture image.</p></div>')
        layout = normal.replace('</main>', overlap + '<div style="width:2000px">Overflow</div></main>')
        old = measure(before, layout, 'before')
        new = measure(script, layout, 'after')
        assert old['runs'][0]['overflow']
        assert old['runs'][0]['imageRegions']
        assert old['runs'][0]['imageLightness']
        for key in ('overflow','horizontalScroll','imageRegions','imageLightness','contrastFails'):
            assert old['runs'][0][key] == new['runs'][0][key]


def test_l0_approval_alone_does_not_satisfy_formal_ship_gate(project):
    root, catalogs = project
    env = dict(os.environ, DESIGN_AUTHOR_PYTHON=sys.executable)
    argv = [str(SKILL / 'scripts/design-ship'), '--repo', str(root), '--catalog-dir', str(catalogs)]
    run = subprocess.run(argv, env=env, capture_output=True, text=True)
    assert run.returncode == 2
    assert json.loads(run.stdout)['errors']
    approve(project)
    run = subprocess.run(argv, env=env, capture_output=True, text=True)
    assert run.returncode == 2,run.stdout+run.stderr
    assert json.loads(run.stdout)['errors']


def test_l0_nice_warning_does_not_bypass_missing_formal_ship_channel(project):
    approve(project)
    root, catalogs = project
    p = lp.path(root, 'design_dir', 'tokens/brand.tokens.json')
    data = json.loads(p.read_text())
    data['color']['optional'] = {'$value':{'colorSpace':'srgb','components':[1,1,1],'hex':'#ffffff'},
                                  '$extensions':{'org.own.design':{'origin':'proposal'}}}
    write(p, data)
    result = check(project, ship=True)
    assert result['exit_code'] == 1
    assert result['counts']['proposed'] == 1
    run = subprocess.run([str(SKILL / 'scripts/design-ship'),'--repo',str(root),'--catalog-dir',str(catalogs)],
                         env=dict(os.environ, DESIGN_AUTHOR_PYTHON=sys.executable),capture_output=True,text=True)
    assert run.returncode == 2
    assert json.loads(run.stdout)['errors']


def test_vanilla_design_without_color_tokens_does_not_require_tailwind(project):
    root, _ = project
    write(lp.path(root, 'design_dir', 'tokens/brand.tokens.json'), {'size':{'$type':'dimension',
          '$value':{'value':1,'unit':'rem'},'$extensions':{'org.own.design':{'origin':'proposal'}}}})
    config = json.loads(lp.path(root, 'design_config').read_text())
    config['items']['dads-000001']['evidence'] = ['token:size']
    write(lp.path(root, 'design_config'), config)
    result = check(project)
    assert result['exit_code'] == 1
    assert result['manifest']['web']['artifacts'] == {}
    assert not lp.path(root, 'resolved', 'tailwind.config.cjs').exists()


def test_project_tailwind_templates_keep_content_and_plugin(project):
    root, _ = project
    write(lp.path(root, 'tailwind'), {'schema_version':1,'configs':[{
        'target':'apps/web/tailwind.config.js','content':['./src/**/*.tsx'],
        'theme':{'extend':{'colors':{'primary':{'$token':'color.primary'}}}},
        'plugins':[{'module':'@tailwindcss/forms','options':{'strategy':'class'}}]}]})
    result = check(project)
    assert result['exit_code'] == 1
    manifest = result['manifest']['web']
    artifact = manifest['artifacts']['apps/web/tailwind.config.js']
    assert './src/**/*.tsx' in artifact['content']
    assert 'require("@tailwindcss/forms")({"strategy": "class"})' in artifact['content']
    assert '"primary": "#000000"' in artifact['content']
    assert (lp.path(root, 'resolved') / artifact['file']).read_text() == artifact['content']
    from resolved_contract import check_tailwind
    config = root / 'apps/web/tailwind.config.js'
    config.parent.mkdir(parents=True)
    config.write_text(artifact['content'])
    check_tailwind(config, manifest, repo=root)
    config.write_text(artifact['content'].replace('#000000','#ffffff'))
    with pytest.raises(ValueError):
        check_tailwind(config, manifest, repo=root)
    write(lp.path(root, 'tailwind'), {'schema_version':1,'configs':[{
        'target':'apps/web/tailwind.config.js','content':['./src/**/*.tsx'],
        'theme':{'colors':{'primary':'#000000'}},'plugins':[]}]})
    assert check(project)['exit_code'] == 2


def test_item_approval_binds_referenced_token_values(project):
    root, _ = project
    result = check(project)
    digest = result['manifest']['web']['items']['dads-000001']['value_hash']
    approve_rows(project,[{'key':'ds:web:item:dads-000001','value_hash':digest}])
    result = check(project, ship=True)
    assert result['exit_code'] == 0
    assert result['counts']['proposed'] == 0
    assert result['manifest']['web']['tokens']['color.primary']['state'] == 'approved'
    data=json.loads(lp.path(root, 'design_dir', 'tokens/brand.tokens.json').read_text())
    data['color']['primary']['$value']={'colorSpace':'srgb','components':[1,1,1],'hex':'#ffffff'}
    write(lp.path(root, 'design_dir', 'tokens/brand.tokens.json'),data)
    assert check(project, ship=True)['exit_code'] == 2


def test_asset_hash_rule_is_measured_and_approval_binds_actual_bytes(project):
    import hashlib
    root, _ = project
    asset = lp.path(root, 'assets', 'logo.png')
    asset.write_bytes(b'fixture-logo-a')
    digest = hashlib.sha256(asset.read_bytes()).hexdigest()
    write(lp.path(root, 'checks', 'assets.yaml'),{'rules':[{'id':'logo-bytes','kind':'source-hash',
          'targets':[lp.rel('assets', 'logo.png')],'allowlist':[digest]}]})
    config=json.loads(lp.path(root, 'design_config').read_text())
    config['items']['dads-000001']['evidence'].append('rule:logo-bytes')
    write(lp.path(root, 'design_config'),config)
    result=check(project)
    assert result['counts']['uncovered'] == 0
    assert check(project,ship=True)['exit_code'] == 2
    item_hash=result['manifest']['web']['items']['dads-000001']['value_hash']
    approve_rows(project,[{'key':'ds:web:item:dads-000001','value_hash':item_hash}])
    assert check(project,ship=True)['exit_code'] == 0
    asset.write_bytes(b'fixture-logo-b')
    result=check(project,ship=True)
    assert result['exit_code'] == 2
    assert any('source hash' in e for e in result['errors'])


def test_asset_rule_evidence_is_hashed_with_the_frozen_prefix_not_the_current_layout(project):
    """An asset rule and its measured files are hashed into the approvals of the items that cite it. They carry the
    prefix the rule file calls `identity.asset_path_prefix` (the form before the layers moved), so moving the files
    does not drop those approvals. The evidence must not follow the layout."""
    import hashlib
    import design_author
    root, _ = project
    asset = lp.path(root, 'assets', 'logo.png')
    asset.write_bytes(b'fixture-logo-a')
    digest = hashlib.sha256(asset.read_bytes()).hexdigest()
    target = lp.rel('assets', 'logo.png')
    rules = {'logo-bytes': {'id': 'logo-bytes', 'kind': 'source-hash', 'targets': [target], 'allowlist': [digest]}}
    errors = []
    measured = design_author._asset_rule_evidence(root, rules, errors)
    frozen = lp.identity('asset_path_prefix') + '/logo.png'
    assert errors == []
    assert measured['logo-bytes']['files'] == {frozen: digest}
    assert measured['logo-bytes']['rule']['targets'] == [frozen]


def test_sync_checks_l0_before_writing_configs_and_asset_copies(project):
    root,catalogs=project
    lp.path(root, 'assets', 'logo.png').write_bytes(b'fixture-logo')
    write(lp.path(root, 'asset_exports'),{'schema_version':1,'exports':[
          {'source':'assets/logo.png','targets':['public/logo.png']}]})
    argv=[sys.executable,str(SKILL / 'scripts/design_author.py'),'sync','--repo',str(root),
          '--catalog-dir',str(catalogs)]
    run=subprocess.run(argv,capture_output=True,text=True)
    assert run.returncode == 1
    assert (root / 'public/logo.png').read_bytes() == b'fixture-logo'
    assert (root / 'tailwind.config.cjs').read_bytes() == lp.path(root, 'resolved', 'tailwind.config.cjs').read_bytes()
    from resolved_contract import load_manifest,check_asset_exports
    manifest=load_manifest(lp.path(root, 'resolved', 'web.json'))
    check_asset_exports(root,manifest)
    (root / 'public/logo.png').write_bytes(b'wrong-logo')
    with pytest.raises(ValueError):check_asset_exports(root,manifest)
    config=json.loads(lp.path(root, 'design_config').read_text());config['items']={}
    write(lp.path(root, 'design_config'),config)
    run=subprocess.run(argv,capture_output=True,text=True)
    assert run.returncode == 2
    assert (root / 'public/logo.png').read_bytes() == b'wrong-logo'


def test_web_check_stops_on_failed_l0_and_empty_validation_targets(project):
    root,catalogs=project
    config=json.loads(lp.path(root, 'design_config').read_text());config['items']={}
    write(lp.path(root, 'design_config'),config)
    argv=[sys.executable,str(SKILL / 'scripts/web_check.py'),'--repo',str(root),'--catalog-dir',str(catalogs)]
    run=subprocess.run(argv,capture_output=True,text=True)
    assert run.returncode==2
    assert [s['stage'] for s in json.loads(run.stdout)['stages']]==['L0']
    config['items']={'dads-000001':{'state':'defined','evidence':['token:color.primary']}}
    write(lp.path(root, 'design_config'),config)
    write(lp.path(root, 'validation'),{'schema_version':1,'html':[],'urls':[],'viewports':[375],'schemes':['light']})
    run=subprocess.run(argv,capture_output=True,text=True)
    assert run.returncode==2
    assert [s['stage'] for s in json.loads(run.stdout)['stages']]==['L0']


@pytest.mark.skipif(os.environ.get('DESIGN_BROWSER_TEST') != '1',reason='explicit browser fixture run required')
def test_web_check_runs_real_l1_and_l2_and_detects_palette_mutation(project):
    from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
    from functools import partial
    from threading import Thread
    from test_fixed_render import pin
    root,catalogs=project
    env=dict(os.environ,DESIGN_AUDIT_NODE=os.environ['DESIGN_TEST_NODE'])
    if os.environ.get('DESIGN_TEST_NODE_MODULES'):env['NODE_PATH']=os.environ['DESIGN_TEST_NODE_MODULES']
    write(lp.path(root, 'render_environment'),pin(root,env))
    tokens=json.loads(lp.path(root, 'design_dir', 'tokens/brand.tokens.json').read_text())
    for name,components,hex_value,alpha in [('white',[1,1,1],'#ffffff',1),('clear',[0,0,0],'#000000',0)]:
        tokens['color'][name]={'$value':{'colorSpace':'srgb','components':components,'hex':hex_value,'alpha':alpha},
                               '$extensions':{'org.own.design':{'origin':'proposal'}}}
    tokens['font']={'$type':'fontFamily','$value':['Inter','sans-serif'],'$extensions':{'org.own.design':{'origin':'proposal'}}}
    tokens['radius']={'$type':'dimension','$value':{'value':0,'unit':'px'},'$extensions':{'org.own.design':{'origin':'proposal'}}}
    write(lp.path(root, 'design_dir', 'tokens/brand.tokens.json'),tokens)
    result=check(project)
    approve(project)
    write(lp.path(root, 'validation'),{'schema_version':1,'html':['index.html'],
          'urls':[{'env':'DESIGN_FIXTURE_URL'}],'viewports':[375],'schemes':['light']})
    normal=('<html lang="en"><head><title>Fixture</title><meta name="viewport" content="width=device-width">'
            '<style>@font-face{font-family:Inter;src:url(/fixture.woff2)}body{font:16px/1.5 Inter,sans-serif;background:white;color:black}'
            '*{border-radius:0;border-color:black;outline-color:black;text-decoration-color:black}'
            ':focus-visible{outline:2px solid black}@media(min-width:1px){}</style></head>'
            '<body><main>' + hero_block('Fixture') + '</main></body></html>')
    (root / 'index.html').write_text(normal)
    class Handler(SimpleHTTPRequestHandler):
        def log_message(self,*args):pass
    server=ThreadingHTTPServer(('127.0.0.1',0),partial(Handler,directory=str(root)))
    thread=Thread(target=server.serve_forever,daemon=True);thread.start()
    env['DESIGN_FIXTURE_URL']='http://127.0.0.1:'+str(server.server_port)
    argv=[sys.executable,str(SKILL / 'scripts/web_check.py'),'--repo',str(root),'--catalog-dir',str(catalogs)]
    try:
        run=subprocess.run(argv,env=env,capture_output=True,text=True)
        result=json.loads(run.stdout)
        assert run.returncode==1,result
        assert [stage['exit_code'] for stage in result['stages']]==[1,0,0,0]
        assert set(result['report'])=={'executed','skipped','missing','uncovered','screened'}
        assert {'L0','L1','L2'}<=set(row['id'] for row in result['report']['executed'])
        assert not {'L1','L2'}&set(row['id'] for row in result['report']['skipped'])
        assert [s['stage'] for s in result['stages']]==['L0','L1','L2','ITEMS']
        assert {'pseudo-elements','shadow-dom','iframe-documents'} <= set(result['uncovered'])
        (root / 'index.html').write_text(normal.replace('<h1>','<h1 style="color:red">'))
        run=subprocess.run(argv,env=env,capture_output=True,text=True)
        result=json.loads(run.stdout)
        assert run.returncode==1,result
        assert result['stages'][-1]=={'stage':'L2','exit_code':1,'target_env':'DESIGN_FIXTURE_URL','profile':'lp'}
        (root/'index.html').write_text(normal)
        fixed=json.loads(lp.path(root, 'render_environment').read_text())
        fixed['runtime']['browser_version']='wrong-version'
        write(lp.path(root, 'render_environment'),fixed)
        stale=lp.path(root, 'resolved', 'l2-0.json');assert stale.exists()
        run=subprocess.run(argv,env=env,capture_output=True,text=True)
        result=json.loads(run.stdout)
        assert run.returncode==2 and not stale.exists(),result
        assert any(row['id']=='L2:DESIGN_FIXTURE_URL' for row in result['report']['missing'])
    finally:
        server.shutdown();server.server_close();thread.join()


def test_l1_rejects_missing_declared_tailwind_target(project):
    root,_=project
    write(lp.path(root, 'tailwind'),{'schema_version':1,'configs':[{
        'target':'app/tailwind.config.cjs','content':['./src/**/*.tsx'],
        'theme':{'colors':{'primary':{'$token':'color.primary'}}},'plugins':[]}]})
    check(project)
    (root/'index.html').write_text('<html lang="en"><meta name="viewport" content="width=device-width">'
        '<style>:focus-visible{outline:auto}@media(min-width:1px){}</style><main><h1>Fixture</h1></main></html>')
    audit=SKILL.parent/'own-web-build/scripts/audit_html.py'
    assert audit.is_file(),'sibling audit_html.py is missing; exit code 2 alone would not prove the tailwind check'
    assert not (root/'app/tailwind.config.cjs').exists()
    run=subprocess.run([sys.executable,str(audit),
        str(root/'index.html'),'--manifest',str(lp.path(root, 'resolved', 'web.json'))],capture_output=True,text=True)
    assert run.returncode==2,run.stdout+run.stderr
    assert json.loads(run.stdout)=={'exit_code':2,'errors':['FileNotFoundError: invalid or unavailable input']},run.stdout+run.stderr


def test_sync_rejects_symlinked_targets_and_rolls_back_partial_failure(project,monkeypatch):
    from design_author import sync_artifacts
    root,_=project
    original=root/'original.cjs';original.write_text('original')
    target=root/'tailwind.config.cjs';target.symlink_to(original)
    manifest=check(project)['manifest']['web']
    with pytest.raises(ValueError):sync_artifacts(root,manifest)
    assert target.is_symlink() and original.read_text()=='original'
    target.unlink();target.write_text('before')
    other=root/'app/tailwind.config.cjs';other.parent.mkdir();other.write_text('other-before')
    manifest['artifacts']['app/tailwind.config.cjs']={'content':'after'}
    replace=Path.replace
    def fail_second(path,dest):
        if dest==other:raise OSError('fixture disk failure')
        return replace(path,dest)
    monkeypatch.setattr(Path,'replace',fail_second)
    with pytest.raises(OSError):sync_artifacts(root,manifest)
    assert target.read_text()=='before' and other.read_text()=='other-before'
    assert list(root.rglob('*.design-tmp'))==[]


def test_unsigned_legacy_approval_is_rejected(project):
    root,_=project
    digest=check(project)['manifest']['web']['tokens']['color.primary']['value_hash']
    write(lp.path(root, 'ledger'),[{'token_path':'color.primary','value_hash':digest,
        'approver':'fixture-owner','date':'2026-10-22'}])
    assert check(project,ship=True)['exit_code']==2


def test_profile_change_invalidates_approval(project):
    approve(project)
    assert check(project,ship=True)['exit_code']==0
    root,_=project
    write(lp.path(root, 'design_dir', 'profiles/web.json'),{'media':'web','minimums':{'text_contrast':7}})
    assert check(project,ship=True)['exit_code']==2


def test_spec_reference_metadata_is_allowed_without_duplicating_the_docs_validator(project):
    root, _ = project
    config = json.loads(lp.path(root, 'design_config').read_text())
    expected = check(project)['approval_targets']
    config['spec'] = 'docs/specs/visual.md'
    write(lp.path(root, 'design_config'), config)
    result = check(project)
    assert result['exit_code'] == 1
    assert not any('unknown design configuration' in error for error in result['errors'])
    assert result['approval_targets'] == expected
