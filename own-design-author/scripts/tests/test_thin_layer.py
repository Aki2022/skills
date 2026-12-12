"""The opt-in thin layer (`thin_layer: true` in ux/design/design.yaml).

A repository that switches it on keeps in ux/design/ only the brand core, the tokens, the per-medium sizes and its own
deviations. It has no per-item state. Every generic check still runs, from a floor the skill supplies (references/
thin-floor.json), so that dropping the items can never become "nothing was measured, so everything passed".

The first group proves the switch is flag-gated: a repository without it gets the manifest it always had. The rest
shows each rule of the mode failing on a fixture that breaks it. Browser cases need DESIGN_BROWSER_TEST=1."""
import copy
import hashlib
import json
import os
from pathlib import Path
import subprocess
import sys

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_core import project, write, check, approve_rows, SKILL  # noqa: E402,F401
from test_measurement_profiles import prepare, measure, NORMAL, BODY, browser  # noqa: E402,F401
import layer_paths as lp  # noqa: E402
import item_checks  # noqa: E402

PIN = json.loads((SKILL / 'references/thin-floor.json').read_text())['checks']
NO_NAV = {'id': 'no-nav', 'kind': 'count', 'targets': ['nav', '[role=navigation]'], 'maximum': 0}
NEW_TAB = {'id': 'new-tab-ok', 'check': 'dom:new-tab-indicator', 'scope': {'selectors': ['footer']},
           'reason': 'フッターの外部リンクは出典の表記で、新しいタブの注記が要らない'}


def config_of(root):
    return json.loads(lp.path(root, 'design_config').read_text())


def thin(project, **extra):
    """Switch the fixture repository to the thin layer (items removed), with any extra keys."""
    root, _ = project
    config = config_of(root)
    config.pop('items', None)
    config.update(thin_layer=True, **extra)
    write(lp.path(root, 'design_config'), config)
    return root


def declare_rules(root, *rules):
    write(lp.path(root, 'checks', 'web.yaml'), {'rules': list(rules)})


def web(project, **kw):
    return check(project, **kw)['manifest']['web']


def digest(project, ident):
    return web(project)['thin_layer']['deviation_hashes'][ident]


def dev_key(ident):
    return 'ds:web:deviation:' + ident


def errors_with(result, word):
    return [e for e in result['errors'] if word in e]


# ---- 1. flag-gated: a repository without the switch is untouched ----

GOLDEN_OFF_MANIFEST = '2fc689abf94dcd562b1afc97b4a2e29bfa349a890bd173b0bbfb7f76934557c0'  # re-taken on purpose when the generated Tailwind content gained its output-folder negations (only the `tailwind.config.cjs` artifact's `content` and `sha256` moved, checked by diffing the whole manifest before and after), and earlier when claim/page prompts joined judgment-policy.json, and again when the merged claim-unsupported-overclaim prompt joined it (only `judgment_policy_sha256` moved, checked by diffing the whole manifest before and after)


def test_without_the_switch_the_manifest_is_the_one_the_skill_always_built(project):
    """Golden hash of the standard fixture's web manifest, taken from the skill before the thin layer existed. A change
    that alters what a non-thin repository gets fails here; regenerate it only on purpose, and say so in the change."""
    manifest = web(project)
    assert 'thin_layer' not in manifest
    assert 'deviations' not in manifest['item_checks']
    text = json.dumps(manifest, sort_keys=True, ensure_ascii=False)
    assert hashlib.sha256(text.encode()).hexdigest() == GOLDEN_OFF_MANIFEST


def test_thin_layer_false_is_the_same_as_absent(project):
    """Only the design.yaml bytes (and so the input hashes) differ; nothing the skill resolves does."""
    root, _ = project
    absent = web(project)
    config = config_of(root)
    config['thin_layer'] = False
    write(lp.path(root, 'design_config'), config)
    explicit = web(project)
    assert 'thin_layer' not in explicit
    drop = lambda m: {k: v for k, v in m.items() if k not in ('input_hashes', 'source_hash')}
    assert drop(explicit) == drop(absent)


@pytest.mark.parametrize('key, value', [('deviations', []), ('adopted_rules', [])])
def test_thin_only_keys_are_refused_without_the_switch(project, key, value):
    root, _ = project
    write(lp.path(root, 'design_config'), {**config_of(root), key: value})
    result = check(project)
    assert result['exit_code'] == 2
    assert errors_with(result, 'THIN_LAYER_OFF'), result['errors']


def test_the_switch_must_be_a_boolean(project):
    root, _ = project
    write(lp.path(root, 'design_config'), {**config_of(root), 'thin_layer': 'yes'})
    result = check(project)
    assert result['exit_code'] == 2 and errors_with(result, 'THIN_LAYER_SWITCH'), result['errors']


# ---- 2. the mode: no per-item state, a floor that is never empty ----

def test_a_thin_repository_passes_l0_with_no_items_and_the_manifest_says_so(project):
    root = thin(project)
    result = check(project)
    assert result['exit_code'] != 2, result['errors']
    manifest = result['manifest']['web']
    assert manifest['items'] == {} and manifest['coverage']['item_routes'] == {}
    assert result['counts']['items'] == 0
    assert manifest['thin_layer']['floor'] == PIN
    assert set(item_checks.COLLECTED) <= set(manifest['item_checks']['collect'])
    assert manifest['item_checks']['applicability'] == {}
    assert result['judgment_candidates'] == [] and result['afm_candidates'] == []
    assert (lp.path(root, 'resolved', 'web.json')).is_file()


def test_the_floor_is_every_collected_check_and_every_machine_route_independent_of_the_repo(project):
    thin(project)
    first = web(project)['thin_layer']['floor']
    assert set(item_checks.COLLECTED) <= set(first)
    mapping = item_checks.load_map()
    routed = {c for row in mapping['routes'] if row['route'] == 'machine' for c in row['checkers']}
    assert set(first) == set(item_checks.COLLECTED) | routed
    assert len(first) == len(PIN) == 53 and sum(c in item_checks.COLLECTED for c in first) == 44


def test_per_item_state_is_refused_in_thin_mode_not_mixed(project):
    root = thin(project)
    write(lp.path(root, 'design_config'), {**config_of(root), 'items': {'dads-000001': {'state': 'n-a', 'reason': 'x'}}})
    result = check(project)
    assert result['exit_code'] == 2 and errors_with(result, 'THIN_LAYER_ITEMS'), result['errors']
    assert 'items' not in result['manifest'] or not result['manifest']


def test_an_empty_items_object_is_the_same_as_none(project):
    root = thin(project)
    write(lp.path(root, 'design_config'), {**config_of(root), 'items': {}})
    assert check(project)['exit_code'] != 2


def test_retired_items_are_per_item_state_too(project):
    root = thin(project)
    write(lp.path(root, 'design_config'), {**config_of(root), 'retired_items': {'dads-000009': {'state': 'deferred', 'catalog_version': 'test-v1'}}})
    result = check(project)
    assert result['exit_code'] == 2 and errors_with(result, 'THIN_LAYER_ITEMS'), result['errors']


def test_a_floor_that_drops_a_check_is_an_l0_error(project, monkeypatch):
    """Mutation: the floor builder loses one check. The pinned list notices; the repository's items are not the reason."""
    thin(project)
    real = item_checks.thin_floor
    monkeypatch.setattr(item_checks, 'thin_floor', lambda *a, **k: {**real(*a, **k), 'checks': real(*a, **k)['checks'][1:]})
    result = check(project)
    assert result['exit_code'] == 2 and errors_with(result, 'THIN_LAYER_FLOOR'), result['errors']


def test_shrinking_the_skills_collected_set_stops_l0(project, monkeypatch):
    """Mutation: a code change removes a collected check. Whatever stops first (the route map no longer names a known
    checker, or the pinned list), a thin repository does not get a green run with a smaller floor."""
    thin(project)
    monkeypatch.setattr(item_checks, 'COLLECTED', set(sorted(item_checks.COLLECTED)[1:]))
    result = check(project)
    assert result['exit_code'] == 2 and result['errors'], result


def test_the_pin_file_and_the_code_agree_today():
    pinned = json.loads((SKILL / 'references/thin-floor.json').read_text())
    derived = item_checks.thin_floor()
    assert pinned['checks'] == derived['checks'] and pinned['collected'] == derived['collected']
    assert len(pinned['checks']) > 0 and len(pinned['collected']) > 0


def test_an_empty_floor_in_a_manifest_is_refused_by_the_shared_guard():
    for floor in ([], PIN[:-1], PIN + ['dom:invented'], None):
        problems = item_checks.verify_thin_floor({'floor': floor, 'collect': PIN})
        assert problems, floor
    assert item_checks.verify_thin_floor({'floor': PIN, 'collect': []})  # nothing collected is not a floor either
    collected = sorted(item_checks.COLLECTED)
    assert item_checks.verify_thin_floor({'floor': PIN, 'collect': collected[:-1]})
    assert item_checks.verify_thin_floor({'floor': PIN, 'collect': collected}) == []


def test_a_thin_manifest_still_collects_the_floor_when_the_repo_declares_rules(project):
    root = thin(project)
    declare_rules(root, NO_NAV)
    write(lp.path(root, 'design_config'), {**config_of(root), 'adopted_rules': ['no-nav']})
    collect = web(project)['item_checks']['collect']
    assert set(item_checks.COLLECTED) <= set(collect) and 'rule:no-nav' in collect


# ---- 3. deviations ----

def with_deviations(project, rows, *rules, **extra):
    root = thin(project, **extra)
    if rules:
        declare_rules(root, *rules)
    write(lp.path(root, 'design_config'), {**config_of(root), 'deviations': rows})
    return root


def test_a_deviation_is_carried_into_the_manifest_for_the_browser_and_hashed(project):
    with_deviations(project, [NEW_TAB])
    manifest = web(project)
    assert manifest['item_checks']['deviations'] == [{'id': 'new-tab-ok', 'check': 'dom:new-tab-indicator',
                                                      'targets': None, 'selectors': ['footer']}]
    assert manifest['thin_layer']['deviations'] == [NEW_TAB]
    assert len(manifest['thin_layer']['deviation_hashes']['new-tab-ok']) == 64


@pytest.mark.parametrize('row, word', [
    ({**NEW_TAB, 'check': 'dom:invented'}, 'unknown check'),
    ({**NEW_TAB, 'check': 'contrast'}, 'gated'),
    ({**NEW_TAB, 'check': 'palette:color'}, 'gated'),
    ({**NEW_TAB, 'reason': ''}, 'reason'),
    ({**NEW_TAB, 'reason': '   '}, 'reason'),
    ({k: v for k, v in NEW_TAB.items() if k != 'reason'}, 'reason'),
    ({k: v for k, v in NEW_TAB.items() if k != 'scope'}, 'scope'),
    ({**NEW_TAB, 'scope': {}}, 'scope'),
    ({**NEW_TAB, 'scope': {'selectors': []}}, 'scope'),
    ({**NEW_TAB, 'scope': {'selectors': [' ']}}, 'scope'),
    ({**NEW_TAB, 'scope': {'targets': []}}, 'scope'),
    ({**NEW_TAB, 'scope': {'pages': ['x']}}, 'scope'),
    ({**NEW_TAB, 'scope': 'footer'}, 'scope'),
    ({**NEW_TAB, 'id': 'Not Kebab'}, 'id'),
    ({**NEW_TAB, 'extra': 1}, 'unknown field'),
    ({**NEW_TAB, 'rule': 'ghost'}, 'unknown rule'),
])
def test_a_malformed_deviation_stops_l0_and_names_the_fault(project, row, word):
    with_deviations(project, [row])
    result = check(project)
    assert result['exit_code'] == 2
    assert any('deviation' in e and word in e for e in result['errors']), result['errors']


def test_duplicate_deviation_ids_and_a_non_list_are_refused(project):
    with_deviations(project, [NEW_TAB, NEW_TAB])
    assert any('duplicate' in e for e in check(project)['errors'])
    with_deviations(project, 'new-tab-ok')
    assert any('deviations must be a list' in e for e in check(project)['errors'])


def test_a_deviation_may_name_the_repo_rule_that_measures_what_it_does_instead(project):
    row = {**NEW_TAB, 'rule': 'no-nav'}
    with_deviations(project, [row], NO_NAV)
    result = check(project)
    assert result['exit_code'] != 2, result['errors']
    assert 'rule:no-nav' in result['manifest']['web']['item_checks']['collect']
    # the rule's definition is part of what the owner approves
    first = digest(project, 'new-tab-ok')
    declare_rules(config_root(project), {**NO_NAV, 'maximum': 5})
    assert digest(project, 'new-tab-ok') != first


def config_root(project):
    return project[0]


def test_a_deviation_rule_must_be_a_page_rule_that_code_measures(project):
    with_deviations(project, [{**NEW_TAB, 'rule': 'j'}], {'id': 'j', 'kind': 'judgment', 'targets': ['p'], 'statement': 's'})
    assert any('deviation' in e and 'page rule' in e for e in check(project)['errors'])


def test_a_deviation_target_that_no_rendered_page_has_is_an_l0_error(project):
    root = with_deviations(project, [{**NEW_TAB, 'scope': {'targets': ['DESIGN_OTHER_URL']}}])
    write(lp.path(root, 'validation'), {'schema_version': 1, 'html': ['x.html'], 'urls': [{'env': 'DESIGN_WEB_URL'}],
                                         'viewports': [375], 'schemes': ['light']})
    result = check(project)
    assert result['exit_code'] == 2 and any('deviation' in e and 'DESIGN_OTHER_URL' in e for e in result['errors']), result['errors']
    write(lp.path(root, 'design_config'), {**config_of(root), 'deviations': [{**NEW_TAB, 'scope': {'targets': ['DESIGN_WEB_URL']}}]})
    assert not [e for e in check(project)['errors'] if 'deviation' in e]
    write(lp.path(root, 'design_config'), {**config_of(root), 'deviations': [{**NEW_TAB, 'scope': {'targets': ['*']}}]})
    assert not [e for e in check(project)['errors'] if 'deviation' in e]


def test_each_deviation_needs_the_owners_approval_by_hash_and_blocks_ship_until_then(project):
    with_deviations(project, [NEW_TAB])
    assert any('unapproved deviations 1' in e for e in check(project, ship=True)['errors'])
    assert any('deviations awaiting owner approval: 1' in w for w in check(project)['warnings'])
    approve_rows(project, [{'key': dev_key('new-tab-ok'), 'value_hash': digest(project, 'new-tab-ok')}])
    assert not errors_with(check(project, ship=True), 'deviations')
    # a widened scope, a changed reason and a changed check are each a new value
    approved = digest(project, 'new-tab-ok')
    for change in ({'scope': {'selectors': ['footer', 'main']}}, {'reason': '別の理由'}, {'check': 'dom:ol'}):
        with_deviations(project, [{**NEW_TAB, **change}])
        assert digest(project, 'new-tab-ok') != approved
        assert any('unapproved deviations 1' in e for e in check(project, ship=True)['errors'])


def test_an_approval_for_a_deviation_that_is_gone_is_a_warning_not_a_crash(project):
    with_deviations(project, [NEW_TAB])
    approve_rows(project, [{'key': dev_key('new-tab-ok'), 'value_hash': digest(project, 'new-tab-ok')}])
    with_deviations(project, [])
    result = check(project)
    assert result['exit_code'] != 2, result['errors']
    assert any('no longer' in w and 'deviation' in w for w in result['warnings'])


def test_the_owner_prepares_and_records_a_deviation_through_the_approval_command(project):
    import owner_approval
    root, catalogs = project
    with_deviations(project, [NEW_TAB])
    request = owner_approval.prepare(root, catalogs, targets=[dev_key('new-tab-ok')])
    assert request['rows'][0]['value_hash'] == digest(project, 'new-tab-ok')
    owner_approval.approve_request(root, catalogs, request, 'fixture-owner', owner_words='この逸脱を承認する',
                                   approved_on=request['rows'][0]['date'])
    assert not errors_with(check(project, ship=True), 'deviations')


# ---- 4. repo rules: measured only when referenced ----

def test_an_unreferenced_rule_file_is_not_measured_and_says_so_with_a_count(project):
    root = thin(project)
    declare_rules(root, NO_NAV, {'id': 'one-cta', 'kind': 'count', 'targets': ['button'], 'maximum': 1})
    result = check(project)
    assert result['exit_code'] != 2, result['errors']
    manifest = result['manifest']['web']
    assert manifest['rules'] == [] and 'rule:no-nav' not in manifest['item_checks']['collect']
    assert any('repository rules not measured' in w and ' 2' in w for w in result['warnings']), result['warnings']
    assert result['counts']['thin_layer']['unreferenced_rules'] == 2


@pytest.mark.parametrize('how', ['adopted', 'prohibition', 'deviation'])
def test_a_referenced_rule_is_measured_and_not_counted_as_unreferenced(project, how):
    root = thin(project)
    declare_rules(root, NO_NAV, {'id': 'one-cta', 'kind': 'count', 'targets': ['button'], 'maximum': 1})
    config = config_of(root)
    if how == 'adopted':
        config['adopted_rules'] = ['no-nav']
    elif how == 'prohibition':
        config['prohibitions'] = [{'id': 'no-nav', 'statement': 'ナビを置かない', 'rule': 'no-nav'}]
    else:
        config['deviations'] = [{**NEW_TAB, 'rule': 'no-nav'}]
    write(lp.path(root, 'design_config'), config)
    result = check(project)
    assert result['exit_code'] != 2, result['errors']
    manifest = result['manifest']['web']
    assert [r['id'] for r in manifest['rules']] == ['no-nav'] and 'rule:no-nav' in manifest['item_checks']['collect']
    assert result['counts']['thin_layer']['unreferenced_rules'] == 1
    assert any('repository rules not measured' in w and ' 1' in w for w in result['warnings'])


def test_when_every_rule_is_referenced_there_is_no_unreferenced_warning(project):
    root = thin(project)
    declare_rules(root, NO_NAV)
    write(lp.path(root, 'design_config'), {**config_of(root), 'adopted_rules': ['no-nav']})
    assert not [w for w in check(project)['warnings'] if 'repository rules not measured' in w]


def test_adopting_a_rule_that_does_not_exist_is_an_error(project):
    root = thin(project, adopted_rules=['ghost'])
    result = check(project)
    assert result['exit_code'] == 2 and any('adopted_rules' in e and 'ghost' in e for e in result['errors']), result['errors']
    write(lp.path(root, 'design_config'), {**config_of(root), 'adopted_rules': 'no-nav'})
    assert any('adopted_rules must be a list' in e for e in check(project)['errors'])


def test_an_unreferenced_unmeasurable_rule_does_not_block_ship_but_an_adopted_one_does(project):
    root = thin(project)
    declare_rules(root, {'id': 'min-contrast', 'kind': 'contrast', 'targets': ['p']})
    assert 'uncovered' not in json.dumps(check(project, ship=True)['errors'])
    write(lp.path(root, 'design_config'), {**config_of(root), 'adopted_rules': ['min-contrast']})
    assert 'min-contrast' in web(project)['coverage']['uncovered']


# ---- 5. approvals at ship: tokens, brand core ----

def test_an_unapproved_token_is_only_a_warning_without_the_switch_and_a_ship_blocker_with_it(project):
    assert not errors_with(check(project, ship=True), 'unapproved tokens')
    thin(project)
    result = check(project, ship=True)
    assert any('ship gate: unapproved tokens 1' in e for e in result['errors']), result['errors']
    assert any('proposed values: 1' in w for w in result['warnings'])


def test_approving_the_tokens_clears_the_thin_ship_blocker_and_the_groups_are_counted(project):
    root = thin(project)
    manifest = web(project)
    assert check(project)['counts']['thin_layer']['tokens'] == {'total': 1, 'approved': 0, 'groups': {'color': {'total': 1, 'approved': 0}}}
    approve_rows(project, [{'key': 'ds:web:token:color.primary', 'value_hash': manifest['tokens']['color.primary']['value_hash']}])
    result = check(project, ship=True)
    assert not errors_with(result, 'unapproved tokens'), result['errors']
    assert result['counts']['thin_layer']['tokens']['approved'] == 1


def test_floor_checks_with_no_tokens_to_compare_against_are_named_in_a_warning(project):
    thin(project)
    result = check(project)
    blind = result['counts']['thin_layer']['blind_checks']
    assert blind == ['palette:fontSize', 'palette:fontWeight', 'palette:shadow', 'palette:spacing']
    assert any('no tokens to compare against will report every use' in w and 'palette:fontSize (dimension)' in w for w in result['warnings'])
    root, _ = project
    tokens = json.loads(lp.path(root, 'design_dir', 'tokens/brand.tokens.json').read_text())
    origin = {'org.own.design': {'origin': 'proposal'}}
    tokens['size'] = {'$type': 'dimension', 'body': {'$value': {'value': 16, 'unit': 'px'}, '$extensions': origin}}
    tokens['weight'] = {'$type': 'fontWeight', 'regular': {'$value': 400, '$extensions': origin}}
    tokens['shadow'] = {'$type': 'shadow', 'card': {'$value': {'color': {'colorSpace': 'srgb', 'components': [0, 0, 0], 'alpha': 0.1, 'hex': '#000000'},
                                                              'offsetX': {'value': 0, 'unit': 'px'}, 'offsetY': {'value': 1, 'unit': 'px'},
                                                              'blur': {'value': 2, 'unit': 'px'}, 'spread': {'value': 0, 'unit': 'px'}}, '$extensions': origin}}
    write(lp.path(root, 'design_dir', 'tokens/brand.tokens.json'), tokens)
    after = check(project)
    assert after['exit_code'] != 2, after['errors']
    assert after['counts']['thin_layer']['blind_checks'] == []
    assert not any('no tokens to compare against' in w for w in after['warnings'])


def test_a_changed_token_value_drops_its_approval_in_thin_mode(project):
    root = thin(project)
    approve_rows(project, [{'key': 'ds:web:token:color.primary', 'value_hash': web(project)['tokens']['color.primary']['value_hash']}])
    tokens = json.loads(lp.path(root, 'design_dir', 'tokens/brand.tokens.json').read_text())
    tokens['color']['primary']['$value'] = {'colorSpace': 'srgb', 'components': [1, 0, 0], 'hex': '#ff0000'}
    write(lp.path(root, 'design_dir', 'tokens/brand.tokens.json'), tokens)
    assert any('approval hash mismatch' in e for e in check(project)['errors'])


def test_the_thin_layer_needs_a_brand_core_to_ship_and_the_off_mode_does_not(project):
    assert not errors_with(check(project, ship=True), 'brand core')
    thin(project)
    result = check(project, ship=True)
    assert any('ship gate: thin layer has no brand core' in e for e in result['errors']), result['errors']
    assert any('brand core not defined' in w for w in result['warnings'])
    assert not any('thin layer has no brand core' in e for e in check(project)['errors'])  # not on a plain check


def test_tokens_are_presented_and_prepared_by_group(project):
    import owner_approval
    root, catalogs = project
    thin(project)
    tokens = json.loads(lp.path(root, 'design_dir', 'tokens/brand.tokens.json').read_text())
    tokens['space'] = {'$type': 'dimension', 's': {'$value': {'value': 8, 'unit': 'px'}, '$extensions': {'org.own.design': {'origin': 'proposal'}}},
                       'm': {'$value': {'value': 16, 'unit': 'px'}, '$extensions': {'org.own.design': {'origin': 'proposal'}}}}
    write(lp.path(root, 'design_dir', 'tokens/brand.tokens.json'), tokens)
    result = check(project)
    assert result['counts']['thin_layer']['tokens']['groups'] == {'color': {'total': 1, 'approved': 0}, 'space': {'total': 2, 'approved': 0}}
    assert any('color 1' in w and 'space 2' in w for w in result['warnings'] if 'unapproved tokens by group' in w), result['warnings']
    only_space = owner_approval.prepare(root, catalogs, token_groups=['space'])
    assert [r['key'] for r in only_space['rows']] == ['ds:web:token:space.m', 'ds:web:token:space.s']
    everything = owner_approval.prepare(root, catalogs, all_must=True)
    assert [r['key'] for r in everything['rows']] == ['ds:web:token:color.primary', 'ds:web:token:space.m', 'ds:web:token:space.s']
    with pytest.raises(ValueError, match='token group'):
        owner_approval.prepare(root, catalogs, token_groups=['nope'])
    with pytest.raises(ValueError, match='either'):
        owner_approval.prepare(root, catalogs, token_groups=['space'], targets=['ds:web:token:color.primary'])


def test_a_whole_token_group_is_recorded_with_one_statement_of_the_owner(project):
    import owner_approval
    root, catalogs = project
    thin(project)
    request = owner_approval.prepare(root, catalogs, all_must=True)
    owner_approval.approve_request(root, catalogs, request, 'fixture-owner', owner_words='トークンを承認する',
                                   approved_on=request['rows'][0]['date'])
    assert not errors_with(check(project, ship=True), 'unapproved tokens')


# ---- 6. the ledger: stale item rows, retiring them ----

def stale_ledger(project, extra=()):
    root, _ = project
    off = web(project)  # item hash while the repo is still in item format
    rows = [{'key': 'ds:web:item:dads-000001', 'value_hash': off['items']['dads-000001']['value_hash']},
            {'key': 'ds:web:token:color.primary', 'value_hash': off['tokens']['color.primary']['value_hash']}, *extra]
    approve_rows(project, rows)
    thin(project)
    return root


def test_item_rows_left_in_the_ledger_stop_a_thin_repository_until_they_are_retired(project):
    root = stale_ledger(project)
    result = check(project)
    assert result['exit_code'] == 2 and errors_with(result, 'THIN_LAYER_STALE_ITEM_APPROVALS'), result['errors']
    assert 'retire-approvals' in ' '.join(result['errors'])
    assert result['stale_approvals'] == ['ds:web:item:dads-000001']
    assert not errors_with(result, 'absent from catalog')  # the specific message, not the generic crash


def test_retire_dry_run_names_the_rows_and_writes_nothing(project):
    import thin_migrate
    root = stale_ledger(project)
    before = lp.path(root, 'ledger').read_bytes()
    plan = thin_migrate.retire_plan(root, project[1])
    assert plan['applied'] is False and plan['rows'] == ['ds:web:item:dads-000001'] and len(plan['plan_sha256']) == 64
    assert lp.path(root, 'ledger').read_bytes() == before


def test_check_never_retires_anything_by_itself(project):
    root = stale_ledger(project)
    before = lp.path(root, 'ledger').read_bytes()
    for ship in (False, True):
        check(project, ship=ship)
    assert lp.path(root, 'ledger').read_bytes() == before


@pytest.mark.parametrize('kwargs', [{}, {'owner_words': ' '}, {'owner_words': 'ok'}, {'owner_words': 'ok', 'approved_on': 'tomorrow'}])
def test_retiring_needs_the_owners_words_and_date_like_an_approval(project, kwargs):
    import thin_migrate
    root = stale_ledger(project)
    plan = thin_migrate.retire_plan(root, project[1])
    before = lp.path(root, 'ledger').read_bytes()
    with pytest.raises(ValueError):
        thin_migrate.retire_apply(root, project[1], plan_sha256=plan['plan_sha256'], **kwargs)
    assert lp.path(root, 'ledger').read_bytes() == before


def test_retiring_is_bound_to_the_plan_that_was_reviewed(project):
    import thin_migrate
    root = stale_ledger(project)
    with pytest.raises(ValueError, match='plan'):
        thin_migrate.retire_apply(root, project[1], plan_sha256='0' * 64, owner_words='退役を承認する', approved_on='2026-12-05')


def test_retiring_removes_only_the_stale_rows_and_the_repository_then_passes(project):
    import thin_migrate
    root = stale_ledger(project)
    plan = thin_migrate.retire_plan(root, project[1])
    result = thin_migrate.retire_apply(root, project[1], plan_sha256=plan['plan_sha256'], owner_words='古い項目の承認を外してよい',
                                       approved_on='2026-12-05')
    assert result['retired'] == ['ds:web:item:dads-000001'] and result['commit_trailer'].startswith('Owner-Approval: 「古い項目')
    rows = json.loads(lp.path(root, 'ledger').read_text())
    assert [r['key'] for r in rows] == ['ds:web:token:color.primary']
    after = check(project, ship=True)
    assert not errors_with(after, 'THIN_LAYER_STALE') and not errors_with(after, 'unapproved tokens'), after['errors']
    assert thin_migrate.retire_plan(root, project[1])['rows'] == []


def test_retire_refuses_a_repository_that_is_not_in_thin_mode(project):
    import thin_migrate
    root, catalogs = project
    with pytest.raises(ValueError, match='thin_layer'):
        thin_migrate.retire_plan(root, catalogs)


def test_the_ledger_row_of_a_deviation_that_is_gone_can_be_retired_too(project):
    import thin_migrate
    root = with_deviations(project, [NEW_TAB])
    approve_rows(project, [{'key': dev_key('new-tab-ok'), 'value_hash': digest(project, 'new-tab-ok')}])
    with_deviations(project, [])
    assert thin_migrate.retire_plan(root, project[1])['rows'] == [dev_key('new-tab-ok')]


# ---- 7. migrate-thin ----

def item_format(project, n_a=None, rules=()):
    root, _ = project
    config = config_of(root)
    config['items']['dads-000001'] = n_a or config['items']['dads-000001']
    write(lp.path(root, 'design_config'), config)
    if rules:
        declare_rules(root, *rules)
    return root


def test_migrate_thin_dry_run_reports_everything_and_writes_nothing(project):
    import thin_migrate
    root = item_format(project, rules=[NO_NAV])
    approve_rows(project, [{'key': 'ds:web:item:dads-000001', 'value_hash': web(project)['items']['dads-000001']['value_hash']}])
    before = {p: p.read_bytes() for p in sorted((root / 'ux').rglob('*')) if p.is_file() and '.resolved' not in p.parts}
    plan = thin_migrate.migrate_plan(root, project[1])
    assert plan['applied'] is False
    assert plan['design_yaml']['thin_layer'] is True and 'items' not in plan['design_yaml']
    assert plan['ledger_rows_to_retire'] == ['ds:web:item:dads-000001']
    assert plan['unreferenced_rules'] == ['no-nav']
    assert plan['must_approve']['tokens'] == 1 and plan['must_approve']['brand_core'] == 'missing'
    assert {p: p.read_bytes() for p in sorted((root / 'ux').rglob('*')) if p.is_file() and '.resolved' not in p.parts} == before


def test_migrate_thin_apply_writes_only_design_yaml_and_makes_no_approval(project):
    import thin_migrate
    root = item_format(project)
    approve_rows(project, [{'key': 'ds:web:item:dads-000001', 'value_hash': web(project)['items']['dads-000001']['value_hash']}])
    ledger = lp.path(root, 'ledger').read_bytes()
    plan = thin_migrate.migrate_apply(root, project[1])
    assert plan['applied'] is True
    written = config_of(root)
    assert written['thin_layer'] is True and 'items' not in written and 'retired_items' not in written
    assert lp.path(root, 'ledger').read_bytes() == ledger  # no approval written, none retired
    result = check(project)
    assert result['exit_code'] == 2 and errors_with(result, 'THIN_LAYER_STALE_ITEM_APPROVALS')  # until the owner retires them


def test_migrate_thin_keeps_what_is_not_per_item_state(project):
    import thin_migrate
    root = item_format(project)
    config = config_of(root)
    config.update(prohibitions=[{'id': 'no-nav', 'statement': 'ナビを置かない', 'rule': 'no-nav'}], maintenance={'within_days': 3},
                  layout_patterns={'disabled': []}, spec='docs/specs/x.md')
    write(lp.path(root, 'design_config'), config)
    declare_rules(root, NO_NAV)
    thin_migrate.migrate_apply(root, project[1])
    written = config_of(root)
    for key in ('prohibitions', 'layout_patterns', 'spec', 'media', 'preset', 'catalog_version', 'skill_version', 'schema_version'):
        assert written[key] == config[key]
    assert written['maintenance'] == {'within_days': 3}


def test_migrate_thin_lists_candidate_deviations_from_genuine_na_on_machine_items_only(project):
    import thin_migrate
    from test_item_coverage import catalog_item
    root, catalogs = project
    mapping = json.loads((SKILL / 'references/item-checks.json').read_text())
    row = next(r for r in mapping['routes'] if r['route'] == 'machine' and 'dom:new-tab-indicator' in r['checkers']
               and not any(p.endswith(' > 参考情報') for p in r['paths']))
    write(catalogs / 'test-v1.json', {'schema_version': 1, 'version': 'test-v1', 'items': [catalog_item(row['document'], row['paths'][0])]})
    item_format(project, n_a={'state': 'n-a', 'reason': '外部リンクは出典の表記で注記が要らない'})
    candidates = thin_migrate.migrate_plan(root, catalogs)['candidate_deviations']
    assert candidates and {c['check'] for c in candidates} <= set(item_checks.COLLECTED)
    first = candidates[0]
    assert first['scope'] == {'targets': ['*']} and first['reason'] == '外部リンクは出典の表記で注記が要らない'
    assert first['id'].startswith('dads-000001-') and set(first) == {'id', 'check', 'scope', 'reason'}  # paste-ready: the deviation shape
    assert 'deviations' not in thin_migrate.migrate_plan(root, catalogs)['design_yaml']  # candidates are for the owner to choose, never written


def test_migrate_thin_does_not_make_a_candidate_of_a_references_sub_item(project):
    """An n-a on a '参考情報' sub-item says "this is a pointer to upstream material", not "this repository deviates"."""
    import thin_migrate
    from test_item_coverage import catalog_item
    root, catalogs = project
    mapping = json.loads((SKILL / 'references/item-checks.json').read_text())
    row = next(r for r in mapping['routes'] if r['route'] == 'machine' and set(r['checkers']) & set(item_checks.COLLECTED)
               and any(p.endswith(' > 参考情報') for p in r['paths']))
    heading = next(p for p in row['paths'] if p.endswith(' > 参考情報'))
    write(catalogs / 'test-v1.json', {'schema_version': 1, 'version': 'test-v1', 'items': [catalog_item(row['document'], heading)]})
    item_format(project, n_a={'state': 'n-a', 'reason': '上流の資料への案内で、この repo の規則ではない'})
    assert thin_migrate.migrate_plan(root, catalogs)['candidate_deviations'] == []


def test_migrate_thin_does_not_turn_a_defined_item_into_a_deviation(project):
    import thin_migrate
    root = item_format(project)
    assert thin_migrate.migrate_plan(root, project[1])['candidate_deviations'] == []


def test_migrate_thin_adopts_the_cited_rules_only_when_asked(project):
    import thin_migrate
    root = item_format(project, n_a=None, rules=[NO_NAV])
    config = config_of(root)
    config['items']['dads-000001'] = {'state': 'defined', 'evidence': ['rule:no-nav']}
    write(lp.path(root, 'design_config'), config)
    plain = thin_migrate.migrate_plan(root, project[1])
    assert plain['unreferenced_rules'] == ['no-nav'] and 'adopted_rules' not in plain['design_yaml']
    kept = thin_migrate.migrate_plan(root, project[1], adopt_rules=True)
    assert kept['design_yaml']['adopted_rules'] == ['no-nav'] and kept['unreferenced_rules'] == []


def test_migrate_thin_refuses_a_repository_already_in_thin_mode_and_a_missing_one(project, tmp_path):
    import thin_migrate
    thin(project)
    with pytest.raises(ValueError, match='already'):
        thin_migrate.migrate_plan(project[0], project[1])
    with pytest.raises(ValueError):
        thin_migrate.migrate_plan(tmp_path / 'nowhere', project[1])


def test_migrate_thin_apply_is_all_or_nothing(project, monkeypatch):
    import thin_migrate
    root = item_format(project)
    original = lp.path(root, 'design_config').read_bytes()
    monkeypatch.setattr(thin_migrate.Path, 'replace', lambda self, target: (_ for _ in ()).throw(OSError('disk')), raising=True)
    with pytest.raises(OSError):
        thin_migrate.migrate_apply(root, project[1])
    monkeypatch.undo()
    assert lp.path(root, 'design_config').read_bytes() == original
    assert not list(lp.path(root, 'design_dir').glob('*.tmp'))


def test_migrate_thin_is_reachable_from_the_command_line_and_defaults_to_a_dry_run(project):
    root, catalogs = project
    item_format(project)
    original = lp.path(root, 'design_config').read_bytes()
    env = dict(os.environ, DESIGN_AUTHOR_PYTHON=sys.executable)
    run = subprocess.run([str(SKILL / 'scripts/design-author'), 'migrate-thin', '--repo', str(root), '--catalog-dir', str(catalogs)],
                         env=env, capture_output=True, text=True)
    assert run.returncode == 0, run.stdout + run.stderr
    assert json.loads(run.stdout)['applied'] is False and lp.path(root, 'design_config').read_bytes() == original
    run = subprocess.run([str(SKILL / 'scripts/design-author'), 'migrate-thin', '--repo', str(root), '--catalog-dir', str(catalogs), '--apply'],
                         env=env, capture_output=True, text=True)
    assert run.returncode == 0, run.stdout + run.stderr
    assert config_of(root)['thin_layer'] is True
    run = subprocess.run([str(SKILL / 'scripts/design-author'), 'retire-approvals', '--repo', str(root), '--catalog-dir', str(catalogs)],
                         env=env, capture_output=True, text=True)
    assert run.returncode == 0 and json.loads(run.stdout)['applied'] is False, run.stdout + run.stderr
    run = subprocess.run([str(SKILL / 'scripts/design-author'), 'retire-approvals', '--repo', str(root), '--catalog-dir', str(catalogs), '--apply'],
                         env=env, capture_output=True, text=True)
    assert run.returncode == 2, 'apply without the plan hash and the owner words must refuse: ' + run.stdout


# ---- 8. the verification against rendered pages (synthetic L2 evidence: no browser) ----

def collect_ids(manifest):
    return [c for c in manifest['item_checks']['collect'] if not c.startswith('rule:')]


def write_l2(root, manifest, index=0, counts=None, drop=(), deviations=None):
    """An l2-<index>.json as measure_render writes it: every collected check measured, at the counts given."""
    counts = counts or {}
    results = {c: {'checked': True, 'count': counts.get(c, 0), 'sample': ['a.x'] if counts.get(c) else []}
               for c in manifest['item_checks']['collect'] if c not in drop}
    presence = {c: 1 for c in manifest['item_checks']['collect'] if c.startswith('rule:')}
    run = {'repeat': 0, 'scheme': 'light', 'width': 375,
           'item_checks': {'presence': presence, 'results': results, **({'deviations': deviations} if deviations is not None else {})}}
    write(lp.path(root, 'resolved', f'l2-{index}.json'), {'runs': [run]})


def verify(project, manifest, **evidence):
    import web_check
    from reporting import empty_report
    root = project[0]
    write_l2(root, manifest, **evidence)
    report = {'exit_code': 2, 'stages': [], 'errors': [], 'report': empty_report()}
    web_check.verify_items(root, {'manifest': {'web': manifest}}, [{'label': 'DESIGN_WEB_URL'}], report)
    record = json.loads(lp.path(root, 'resolved', 'items.json').read_text())
    return report, record


def test_every_floor_check_at_zero_on_every_page_is_a_pass_and_is_recorded(project):
    thin(project)
    manifest = web(project)
    report, record = verify(project, manifest)
    assert report['errors'] == [] and record['failures'] == []
    assert record['thin_layer']['floor'] == sorted(collect_ids(manifest)) and len(record['thin_layer']['floor']) == 44
    assert set(record['thin_layer']['measured']['DESIGN_WEB_URL'].values()) == {0}
    assert report['stages'][-1]['floor_checks'] == 44 and report['stages'][-1]['exit_code'] == 0


@pytest.mark.parametrize('check_id', ['dom:new-tab-indicator', 'palette:fontSize', 'dom:ol'])
def test_a_floor_check_that_finds_something_fails_the_page_though_no_item_names_it(project, check_id):
    thin(project)
    manifest = web(project)
    report, record = verify(project, manifest, counts={check_id: 3})
    assert report['exit_code'] == 2 and any(check_id in e and 'breaks floor checks' in e for e in report['errors']), report['errors']
    assert any(f'floor check DESIGN_WEB_URL: {check_id} 3' in f for f in record['failures'])


def test_a_floor_check_that_was_not_measured_is_a_failure_never_a_pass(project):
    thin(project)
    manifest = web(project)
    report, record = verify(project, manifest, drop=['dom:ol'])
    assert any('dom:ol was not measured' in f for f in record['failures']) and report['exit_code'] == 2
    assert record['thin_layer']['measured']['DESIGN_WEB_URL']['dom:ol'] is None


def test_a_rule_the_repository_adopted_is_judged_on_the_page_and_a_prohibitions_rule_is_left_to_l2(project):
    root = thin(project)
    declare_rules(root, NO_NAV, {'id': 'no-quote', 'kind': 'count', 'targets': ['blockquote'], 'maximum': 0})
    write(lp.path(root, 'design_config'), {**config_of(root), 'adopted_rules': ['no-nav'],
                                           'prohibitions': [{'id': 'no-quote', 'statement': '引用を置かない', 'rule': 'no-quote'}]})
    manifest = web(project)
    assert manifest['thin_layer']['enforced_rules'] == ['no-nav']
    report, record = verify(project, manifest, counts={'rule:no-nav': 1, 'rule:no-quote': 1})
    assert [f for f in record['failures'] if 'rule:no-nav' in f] and not [f for f in record['failures'] if 'rule:no-quote' in f]


def test_a_deviation_that_matched_nothing_or_suppressed_nothing_is_a_visible_warning(project):
    with_deviations(project, [NEW_TAB, {**NEW_TAB, 'id': 'ol-ok', 'check': 'dom:ol'}])
    manifest = web(project)
    report, record = verify(project, manifest, deviations={'new-tab-ok': {'matched': 0, 'suppressed': 0, 'invalid': []},
                                                             'ol-ok': {'matched': 2, 'suppressed': 0, 'invalid': []}})
    assert report['exit_code'] == 2 or record['failures'] == []
    warnings = report.get('warnings', [])
    assert any('deviation new-tab-ok matched no rendered target or element' in w for w in warnings), warnings
    assert any('deviation ol-ok matched but suppressed nothing' in w for w in warnings), warnings
    assert record['thin_layer']['deviations']['new-tab-ok'] == {'matched': 0, 'suppressed': 0, 'invalid': []}


def test_a_deviation_that_matched_and_suppressed_is_silent_and_recorded(project):
    with_deviations(project, [NEW_TAB])
    manifest = web(project)
    report, record = verify(project, manifest, deviations={'new-tab-ok': {'matched': 1, 'suppressed': 2, 'invalid': []}})
    assert report.get('warnings', []) == [] and record['thin_layer']['deviations']['new-tab-ok']['suppressed'] == 2


def test_a_deviation_with_an_invalid_selector_fails_instead_of_silently_suppressing_nothing(project):
    with_deviations(project, [NEW_TAB])
    manifest = web(project)
    report, record = verify(project, manifest, deviations={'new-tab-ok': {'matched': 0, 'suppressed': 0, 'invalid': ['foo[']}})
    assert any('deviation new-tab-ok: invalid selector foo[' in f for f in record['failures']) and report['exit_code'] == 2


def test_the_item_format_records_nothing_about_a_floor(project):
    import web_check
    from reporting import empty_report
    root, _ = project
    manifest = web(project)
    write_l2(root, manifest)
    report = {'exit_code': 2, 'stages': [], 'errors': [], 'report': empty_report()}
    web_check.verify_items(root, {'manifest': {'web': manifest}}, [{'label': 'DESIGN_WEB_URL'}], report)
    record = json.loads(lp.path(root, 'resolved', 'items.json').read_text())
    assert 'thin_layer' not in record and 'floor_checks' not in report['stages'][-1]


# ---- 9. the ship contract: the last line, for a repository with no items ----

def thin_result(project, deviations=None):
    """validate_web_result's input for the thin-layer fixture, with every stage the contract expects."""
    from test_ship_contract import result_fixture
    root = thin(project)
    if deviations is not None:
        write(lp.path(root, 'design_config'), {**config_of(root), 'deviations': deviations})
    l0 = check(project)
    manifest = l0['manifest']['web']
    stage_result = result_fixture(root)
    env_run = json.loads(lp.path(root, 'resolved', 'l2-0.json').read_text())
    for run in env_run['runs']:
        run['item_checks'] = {'presence': {}, 'results': {c: {'checked': True, 'count': 0, 'sample': []} for c in manifest['item_checks']['collect']}}
    write(lp.path(root, 'resolved', 'l2-0.json'), env_run)
    write(lp.path(root, 'resolved', 'web.json'), manifest)
    import web_check
    from reporting import empty_report
    pages = web_check.page_evidence(root, [{'label': 'DESIGN_WEB_URL'}], manifest['item_checks'])
    import thin_layer
    failures, causes, record, _ = thin_layer.verify(manifest, pages)
    assert failures == []
    items = {'schema_version': 1, 'pages': ['DESIGN_WEB_URL'], 'machine': {}, 'afm_pairs': [], 'failures': [], 'thin_layer': record}
    write(lp.path(root, 'resolved', 'items.json'), items)
    stage_result['stages'][0]['counts'] = l0['counts']
    return root, stage_result, manifest, items


URLS = {'DESIGN_WEB_URL': 'http://127.0.0.1:12345/'}


def test_a_thin_layer_repository_with_complete_floor_evidence_is_ship_evidence(project):
    from ship_contract import validate_web_result
    root, result, _, _ = thin_result(project)
    assert validate_web_result(root, result, URLS)


def test_the_ship_runner_counts_ship_targets_as_items_or_as_the_floor_and_never_accepts_zero():
    from ship_contract import l0_target_count
    assert l0_target_count({'items': 3}) == 3 and l0_target_count({'items': 0}) == 0 and l0_target_count({}) == 0
    assert l0_target_count({'items': 0, 'thin_layer': {'floor': 53}}) == 53
    assert l0_target_count({'items': 9, 'thin_layer': {'floor': 0}}) == 0  # a thin repository with no floor has no targets, whatever else counts


def test_ship_py_uses_the_shared_target_count():
    source = (SKILL / 'scripts/ship.py').read_text()
    assert 'l0_target_count(l0.get(' in source and "counts',{}).get('items',0)<=0" not in source


def test_the_item_format_needs_no_floor_evidence_to_be_ship_evidence_and_still_needs_items(project):
    from ship_contract import validate_web_result
    from test_ship_contract import result_fixture
    root, _ = project
    result = result_fixture(root)
    write(lp.path(root, 'design_config'), config_of(root))
    assert validate_web_result(root, result, URLS)
    result['stages'][0]['counts'] = {'items': 0}
    with pytest.raises(ValueError, match='zero or failed L0'):
        validate_web_result(root, result, URLS)


def mutate_json(path, fn):
    data = json.loads(path.read_text())
    fn(data)
    write(path, data)


@pytest.mark.parametrize('name, mutation, word', [
    ('record missing', lambda m, i: i.pop('thin_layer'), 'evidence missing'),
    ('record floor shrunk', lambda m, i: i['thin_layer']['floor'].pop(), 'does not cover'),
    ('record floor empty', lambda m, i: i['thin_layer'].update(floor=[]), 'does not cover'),
    ('a check unmeasured on the page', lambda m, i: i['thin_layer']['measured']['DESIGN_WEB_URL'].update({'dom:ol': None}), 'partial, unmeasured or failing'),
    ('a check failing on the page', lambda m, i: i['thin_layer']['measured']['DESIGN_WEB_URL'].update({'dom:ol': 2}), 'partial, unmeasured or failing'),
    ('a check absent on the page', lambda m, i: i['thin_layer']['measured']['DESIGN_WEB_URL'].pop('dom:ol'), 'partial, unmeasured or failing'),
    ('page missing from the record', lambda m, i: i['thin_layer']['measured'].clear(), 'every rendered target'),
    ('manifest floor shrunk', lambda m, i: m['thin_layer']['floor'].pop(), 'THIN_LAYER_FLOOR'),
    ('manifest floor empty', lambda m, i: m['thin_layer'].update(floor=[]), 'THIN_LAYER_FLOOR'),
    ('manifest collects too little', lambda m, i: m['item_checks'].update(collect=[]), 'THIN_LAYER_FLOOR'),
    ('manifest without the block', lambda m, i: m.pop('thin_layer'), 'records no floor'),
])
def test_the_ship_contract_refuses_a_thin_layer_repository_whose_floor_evidence_is_empty_shrunk_or_partial(project, name, mutation, word):
    from ship_contract import validate_web_result
    root, result, manifest, items = thin_result(project)
    manifest_path, items_path = lp.path(root, 'resolved', 'web.json'), lp.path(root, 'resolved', 'items.json')
    data = {'m': json.loads(manifest_path.read_text()), 'i': json.loads(items_path.read_text())}
    mutation(data['m'], data['i'])
    write(manifest_path, data['m'])
    write(items_path, data['i'])
    with pytest.raises(ValueError, match=word):
        validate_web_result(root, result, URLS)


def test_the_ship_contract_refuses_a_thin_layer_repository_with_no_manifest_or_an_l0_that_counted_no_floor(project):
    from ship_contract import validate_web_result
    root, result, _, _ = thin_result(project)
    result['stages'][0]['counts'].pop('thin_layer')
    with pytest.raises(ValueError, match='floor'):
        validate_web_result(root, result, URLS)
    root, result, _, _ = thin_result(project)
    lp.path(root, 'resolved', 'web.json').unlink()
    with pytest.raises(ValueError, match='manifest'):
        validate_web_result(root, result, URLS)


def test_the_ship_contract_requires_the_record_to_say_what_each_deviation_did(project):
    from ship_contract import validate_web_result
    root, result, manifest, items = thin_result(project, deviations=[NEW_TAB])
    # the record from thin_result has stats only for what the (synthetic) page reported: none
    mutate_json(lp.path(root, 'resolved', 'items.json'), lambda i: i['thin_layer'].update(deviations={}))
    with pytest.raises(ValueError, match='deviation'):
        validate_web_result(root, result, URLS)
    mutate_json(lp.path(root, 'resolved', 'items.json'),
                lambda i: i['thin_layer'].update(deviations={'new-tab-ok': {'matched': 1, 'suppressed': 1, 'invalid': []}}))
    assert validate_web_result(root, result, URLS)


# ---- 10. real browser: the collector and the render tool honour a deviation, and report what it did ----

TWO_LINKS = ('<a href="https://example.org/a" target="_blank">main one（新規タブで開きます）x</a>'
             '<a href="https://example.org/b" target="_blank">outside</a>'
             '<footer><a href="https://example.org/c" target="_blank">inside</a></footer>')


def thin_prepared(project, deviations=()):
    root = prepare(project)
    config = config_of(root)
    config.pop('items', None)
    config.update(thin_layer=True, deviations=list(deviations))
    write(lp.path(root, 'design_config'), config)
    assert check(project)['exit_code'] != 2, check(project)['errors']
    return root


def item_checks_of(report):
    return [run['item_checks'] for run in report['runs'] if run.get('repeat', 0) == 0][0]


@browser
def test_the_floor_finds_what_no_item_asked_about_and_a_deviation_silences_only_its_scope(project):
    root = thin_prepared(project)
    done, report = measure(root, NORMAL.replace('CONTENT', BODY + TWO_LINKS), 'lp')
    assert item_checks_of(report)['results']['dom:new-tab-indicator']['count'] == 2, done.stderr
    root = thin_prepared(project, [NEW_TAB])
    done, report = measure(root, NORMAL.replace('CONTENT', BODY + TWO_LINKS), 'lp')
    found = item_checks_of(report)
    assert found['results']['dom:new-tab-indicator']['count'] == 1, 'only the link outside the footer is left'
    assert found['deviations']['new-tab-ok'] == {'matched': 1, 'suppressed': 1, 'invalid': []}


@browser
def test_a_deviation_scope_that_matches_nothing_suppresses_nothing_and_says_so(project):
    root = thin_prepared(project, [{**NEW_TAB, 'scope': {'selectors': ['aside.nothing-here']}}])
    done, report = measure(root, NORMAL.replace('CONTENT', BODY + TWO_LINKS), 'lp')
    found = item_checks_of(report)
    assert found['results']['dom:new-tab-indicator']['count'] == 2
    assert found['deviations']['new-tab-ok'] == {'matched': 0, 'suppressed': 0, 'invalid': []}


@browser
def test_a_deviation_scoped_to_a_target_applies_only_on_that_target(project):
    root = thin_prepared(project, [{**NEW_TAB, 'scope': {'targets': ['DESIGN_WEB_URL#menu']}}])
    page = NORMAL.replace('CONTENT', BODY + TWO_LINKS)
    _, there = measure(root, page, 'lp', extra=('--target-label', 'DESIGN_WEB_URL#menu'))
    assert item_checks_of(there)['results']['dom:new-tab-indicator']['count'] == 0
    _, elsewhere = measure(root, page, 'lp', extra=('--target-label', 'DESIGN_WEB_URL'))
    assert item_checks_of(elsewhere)['results']['dom:new-tab-indicator']['count'] == 2
    assert item_checks_of(elsewhere)['deviations']['new-tab-ok']['matched'] == 0
    _, unlabelled = measure(root, page, 'lp')
    assert item_checks_of(unlabelled)['results']['dom:new-tab-indicator']['count'] == 2


@browser
def test_an_invalid_deviation_selector_is_reported_and_suppresses_nothing(project):
    root = thin_prepared(project, [{**NEW_TAB, 'scope': {'selectors': ['footer[']}}])
    _, report = measure(root, NORMAL.replace('CONTENT', BODY + TWO_LINKS), 'lp')
    found = item_checks_of(report)
    assert found['deviations']['new-tab-ok']['invalid'] == ['footer['] and found['results']['dom:new-tab-indicator']['count'] == 2


@browser
def test_a_deviation_for_one_check_does_not_silence_another(project):
    root = thin_prepared(project, [{**NEW_TAB, 'check': 'dom:ol', 'scope': {'targets': ['*']}}])
    _, report = measure(root, NORMAL.replace('CONTENT', BODY + TWO_LINKS), 'lp')
    assert item_checks_of(report)['results']['dom:new-tab-indicator']['count'] == 2


@browser
def test_an_axe_floor_check_is_silenced_by_a_deviation_inside_its_selectors_only(project):
    empty_links = '<a href="#a"></a><footer><a href="#b"></a></footer>'
    root = thin_prepared(project)
    _, report = measure(root, NORMAL.replace('CONTENT', BODY + empty_links), 'lp')
    assert item_checks_of(report)['results']['axe:link-name']['count'] == 2, 'axe is part of the floor'
    root = thin_prepared(project, [{**NEW_TAB, 'id': 'footer-links', 'check': 'axe:link-name'}])
    _, report = measure(root, NORMAL.replace('CONTENT', BODY + empty_links), 'lp')
    found = item_checks_of(report)
    assert found['results']['axe:link-name']['count'] == 1
    assert found['deviations']['footer-links'] == {'matched': 1, 'suppressed': 1, 'invalid': []}


@browser
def test_the_item_format_collects_exactly_what_it_collected_before_the_target_label_existed(project):
    root = prepare(project)
    page = NORMAL.replace('CONTENT', BODY + TWO_LINKS)
    _, plain = measure(root, page, 'lp')
    _, labelled = measure(root, page, 'lp', extra=('--target-label', 'DESIGN_WEB_URL'))
    assert item_checks_of(plain) == item_checks_of(labelled) and 'deviations' not in item_checks_of(plain)


# ---- 11. end to end: the gate (web_check) over a served page, in thin mode ----

PAGE = ('<html lang="en"><head><title>Fixture</title><meta name="viewport" content="width=device-width">'
        '<style>@font-face{font-family:Inter;src:url(/fixture.woff2)}body{font:16px/1.5 Inter,sans-serif;background:white;color:black}'
        '*{border-radius:0;border-color:black;outline-color:black;text-decoration-color:black}'
        ':focus-visible{outline:2px solid black}a{color:black;text-decoration:underline}@media(min-width:1px){}</style></head>'
        '<body><main><h1>Fixture</h1>LINKS</main></body></html>')
LINKS = '<p>Read <a href="https://example.org/a" target="_blank">the source</a>.</p>'


def gate(project, deviations, html):
    """Run the real L0 -> L1 -> L2 -> floor verification over a served page of a thin-layer repository."""
    from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
    from functools import partial
    from threading import Thread
    from test_fixed_render import pin
    root, catalogs = project
    env = dict(os.environ, DESIGN_AUDIT_NODE=os.environ.get('DESIGN_TEST_NODE', 'node'))
    if os.environ.get('DESIGN_TEST_NODE_MODULES'):
        env['NODE_PATH'] = os.environ['DESIGN_TEST_NODE_MODULES']
    write(lp.path(root, 'render_environment'), pin(root, env))
    tokens = json.loads(lp.path(root, 'design_dir', 'tokens/brand.tokens.json').read_text())
    for name, components, hex_value, alpha in [('white', [1, 1, 1], '#ffffff', 1), ('clear', [0, 0, 0], '#000000', 0)]:
        tokens['color'][name] = {'$value': {'colorSpace': 'srgb', 'components': components, 'hex': hex_value, 'alpha': alpha},
                                 '$extensions': {'org.own.design': {'origin': 'proposal'}}}
    tokens['font'] = {'$type': 'fontFamily', '$value': ['Inter', 'sans-serif'], '$extensions': {'org.own.design': {'origin': 'proposal'}}}
    tokens['radius'] = {'$type': 'dimension', '$value': {'value': 0, 'unit': 'px'}, '$extensions': {'org.own.design': {'origin': 'proposal'}}}
    origin = {'org.own.design': {'origin': 'proposal'}}
    tokens['size'] = {'$type': 'dimension', 'body': {'$value': {'value': 16, 'unit': 'px'}, '$extensions': origin},
                      'title': {'$value': {'value': 32, 'unit': 'px'}, '$extensions': origin}}
    tokens['weight'] = {'$type': 'fontWeight', 'regular': {'$value': 400, '$extensions': origin}, 'bold': {'$value': 700, '$extensions': origin}}
    write(lp.path(root, 'design_dir', 'tokens/brand.tokens.json'), tokens)
    with_deviations(project, deviations)
    write(lp.path(root, 'validation'), {'schema_version': 1, 'html': ['index.html'], 'urls': [{'env': 'DESIGN_FIXTURE_URL'}],
                                         'viewports': [375], 'schemes': ['light']})
    (root / 'index.html').write_text(html)

    class Handler(SimpleHTTPRequestHandler):
        def log_message(self, *args):
            pass
    server = ThreadingHTTPServer(('127.0.0.1', 0), partial(Handler, directory=str(root)))
    thread = Thread(target=server.serve_forever, daemon=True)
    thread.start()
    env['DESIGN_FIXTURE_URL'] = 'http://127.0.0.1:' + str(server.server_port)
    try:
        run = subprocess.run([sys.executable, str(SKILL / 'scripts/web_check.py'), '--repo', str(root), '--catalog-dir', str(catalogs)],
                             env=env, capture_output=True, text=True)
        return run.returncode, json.loads(run.stdout)
    finally:
        server.shutdown()
        server.server_close()
        thread.join()


@browser
def test_the_gate_stops_a_thin_layer_page_on_a_floor_check_and_a_deviation_for_that_target_lets_it_through(project):
    code, result = gate(project, [], PAGE.replace('LINKS', LINKS))
    assert code == 2 and [s['stage'] for s in result['stages']] == ['L0', 'L1', 'L2', 'ITEMS'], result
    assert any('floor check DESIGN_FIXTURE_URL: dom:new-tab-indicator 1' not in e and 'breaks floor checks dom:new-tab-indicator' in e
               for e in result['errors']), result['errors']
    assert result['stages'][-1]['floor_checks'] >= 44 and result['stages'][-1]['failures'] == 1
    deviation = {**NEW_TAB, 'scope': {'targets': ['DESIGN_FIXTURE_URL'], 'selectors': ['main']}}
    code, result = gate(project, [deviation], PAGE.replace('LINKS', LINKS))
    assert code in (0, 1) and result['errors'] == [], result
    record = json.loads(lp.path(project[0], 'resolved', 'items.json').read_text())
    assert record['thin_layer']['deviations']['new-tab-ok'] == {'matched': 1, 'suppressed': 1, 'invalid': []}
    assert set(record['thin_layer']['measured']['DESIGN_FIXTURE_URL'].values()) == {0}


@browser
def test_the_gate_warns_when_a_thin_layer_deviation_matches_nothing_on_the_served_page(project):
    deviation = {**NEW_TAB, 'scope': {'selectors': ['aside.nothing']}}
    code, result = gate(project, [deviation], PAGE.replace('LINKS', '<p>No links here.</p>'))
    assert code in (0, 1) and result['errors'] == [], result
    assert any('deviation new-tab-ok matched no rendered target or element' in w for w in result.get('warnings', [])), result.get('warnings')
