"""The brand core: one page, owner-approved, that says which brand a repository's design is, in what personality, with
which colours (and which of them may fill wide surfaces), which typeface, what tone of picture and which logo.

It is a record next to design.yaml (`brand_core` in references/layer-paths.json). `design-author check` reads it:
the schema, the counts (3-5 personality words, one action role, one body-text role, a wide-surface colour besides white),
that every colour and typeface is a token that exists (never a literal), and the contrast the record promises
(the action colour against its on-colour; the text colour against each wide surface), computed by the contrast kit.
A repository without one is NOT failed: one warning, counted, and every other result is the one it had before.
The approval is a separate key, `ds:web:brand-core:<brand id>`, so no existing approval is touched.

Every rule below is shown red by its own broken record and green by a record that differs only in that fault."""
import copy
import json
import subprocess
import sys
from pathlib import Path

import pytest
import yaml

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_core import project, write, check, approve_rows, SKILL  # noqa: E402,F401
import layer_paths as lp  # noqa: E402

TEMPLATE = SKILL / 'templates/brand-core.yaml'
KEY = 'ds:web:brand-core:acme'


def color(hexcode, alpha=1):
    rgb = [int(hexcode[i:i + 2], 16) for i in (1, 3, 5)]
    value = {'colorSpace': 'srgb', 'components': [c / 255 for c in rgb], 'hex': hexcode}
    if alpha != 1:
        value['alpha'] = alpha
    return {'$value': value, '$extensions': {'org.own.design': {'origin': 'proposal'}}}


TOKENS = {
    'color': {'$type': 'color',
              'page': color('#f8f3ea'), 'sand': color('#efe7d8'), 'band': color('#efe7d8'), 'ink': color('#2c3e50'),
              'action': color('#1d4ed8'), 'on-action': color('#ffffff'), 'white': color('#ffffff'),
              'pale-yellow': color('#f5d90a'), 'half-ink': color('#2c3e50', 0.5)},
    'font': {'$type': 'fontFamily',
             'family-sans': {'$value': ['Inter', 'Noto Sans JP', 'sans-serif'],
                             '$extensions': {'org.own.design': {'origin': 'proposal'}}}},
}

RECORD = {
    'schema_version': 1,
    'brand': 'acme',
    'personality': ['落ち着いた', '根拠を示す', '正直'],
    'colors': [
        {'role': 'page', 'kind': 'surface', 'use': 'ページの地', 'wide_surface': True, 'token': 'color.page'},
        {'role': 'band', 'kind': 'surface', 'use': '1節おきの帯', 'wide_surface': True, 'token': 'color.sand'},
        {'role': 'ink-band', 'kind': 'surface', 'use': '最後の行動の帯', 'wide_surface': True,
         'token': 'color.ink', 'text_token': 'color.page'},
        {'role': 'text', 'kind': 'text', 'use': '見出しと本文', 'wide_surface': False, 'token': 'color.ink'},
        {'role': 'action', 'kind': 'action', 'use': '主の行動のボタンだけ', 'wide_surface': False,
         'token': 'color.action', 'text_token': 'color.on-action'},
    ],
    'typeface': {'body': 'font.family-sans'},
    'imagery': {'style': ['フラットなイラスト', '写真は使わない'], 'palette': ['page', 'ink-band'],
                'never': ['数字', '画面の中身']},
    'logo': {'status': 'none-yet'},
}


def record_path(root):
    return lp.path(root, 'brand_core')


def put_tokens(project):
    root, _ = project
    write(lp.path(root, 'design_dir', 'tokens/brand-core.tokens.json'), TOKENS)


def put_record(project, record=RECORD, tokens=True):
    root, _ = project
    if tokens:
        put_tokens(project)
    write(record_path(root), record)


def mutated(fn):
    record = copy.deepcopy(RECORD)
    fn(record)
    return record


def codes(result):
    return [e.split(':', 1)[0] for e in result['errors']]


def brand_warnings(result):
    return [w for w in result['warnings'] if w.startswith('brand core')]


# ---- the record's place ----

def test_the_record_has_one_place_in_the_layer_rule_inside_the_design_layer():
    layout = json.loads((SKILL / 'references/layer-paths.json').read_text())
    assert lp.rel('brand_core') == layout['entries']['brand_core']
    assert lp.rel('brand_core').startswith(lp.rel('design_dir') + '/')
    assert lp.rel('brand_core_proposal') == lp.rel('design_dir', 'proposals', 'brand-core.yaml')


# ---- absent record: a warning, a count, and nothing else changes ----

def test_without_a_record_one_visible_warning_and_a_count_and_no_failure(project):
    result = check(project)
    assert result['exit_code'] == 1, result['errors']
    assert result['errors'] == []
    assert len(brand_warnings(result)) == 1
    assert 'brand core not defined' in brand_warnings(result)[0]
    assert result['counts']['brand_core'] == {'defined': 0, 'approved': 0}


def test_without_a_record_the_exit_code_is_the_one_it_was(project):
    """The notice is a warning in the output, not the reason for exit 1: an approved repository that has no brand core
    still exits 0 (so a CI task, hook or factory that reads 0 as green keeps its result), and ship is not stopped."""
    from test_core import approve
    approve(project)
    for ship in (False, True):
        result = check(project, ship=ship)
        assert result['exit_code'] == 0, result
        assert [w for w in result['warnings'] if w.startswith('brand core')] and result['warnings'] == brand_warnings(result)


def test_without_a_record_every_other_result_is_what_it_was(project):
    """Adding the feature changes no approval hash, no manifest key, no other warning of a repository without a record."""
    result = check(project, ship=False)
    others = [w for w in result['warnings'] if not w.startswith('brand core')]
    assert others == ['proposed must items: 1', 'proposed values: 1']
    web = result['manifest']['web']
    assert 'brand_core' not in web
    assert not any('brand-core' in k for k in result['approval_targets'])
    assert {k: v for k, v in result['counts'].items() if k != 'brand_core'} == {
        'items': 1, 'defined': 1, 'na': 0, 'deferred': 0, 'unclassified': 0, 'proposed': 1, 'uncovered': 0,
        'tokens': 1, 'fulfillment': 1.0, 'afm': 0, 'machine': 1, 'decision': 0}


def test_without_a_record_ship_is_not_failed_by_the_brand_core(project):
    approve_rows(project, [])
    result = check(project, ship=True)
    assert not any('brand core' in e for e in result['errors'])


def test_a_record_changes_no_token_or_item_approval_hash(project):
    before = check(project)['manifest']['web']
    put_record(project)
    after = check(project)
    assert after['exit_code'] != 2, after['errors']
    web = after['manifest']['web']
    assert web['tokens']['color.primary']['value_hash'] == before['tokens']['color.primary']['value_hash']
    assert web['items']['dads-000001']['value_hash'] == before['items']['dads-000001']['value_hash']


# ---- a good record ----

def test_a_good_record_passes_and_is_proposed_until_the_owner_approves_it(project):
    put_record(project)
    result = check(project)
    assert result['exit_code'] != 2, result['errors']
    assert result['counts']['brand_core'] == {'defined': 1, 'approved': 0}
    assert any('brand core awaiting owner approval' in w and 'acme' in w for w in brand_warnings(result))
    assert not any('not defined' in w for w in result['warnings'])
    brand = result['manifest']['web']['brand_core']
    assert brand['brand'] == 'acme' and brand['state'] == 'proposed'
    assert brand['colors'][0]['hex'] == '#f8f3ea' and brand['colors'][0]['css_var'] == '--color-page'
    assert KEY in result['approval_targets']


def test_the_record_may_be_json_as_design_yaml_is(project):
    root, _ = project
    put_tokens(project)
    record_path(root).write_text(json.dumps(RECORD, ensure_ascii=False))
    assert check(project)['exit_code'] != 2


def test_yaml_with_comments_is_read(project):
    root, _ = project
    put_tokens(project)
    record_path(root).write_text('# 一枚の記録\n' + yaml.safe_dump(RECORD, allow_unicode=True))
    assert check(project)['exit_code'] != 2


@pytest.mark.parametrize('change', [
    lambda r: r.__setitem__('logo', {'status': 'none-yet'}),
    lambda r: r['typeface'].__setitem__('heading', 'font.family-sans'),
    lambda r: r['personality'].extend(['温かい', '丁寧']),
], ids=['logo-none-yet', 'heading-typeface', 'five-words'])
def test_variations_that_are_allowed_stay_green(project, change):
    put_record(project, mutated(change))
    result = check(project)
    assert result['exit_code'] != 2, result['errors']


def test_a_logo_asset_that_exists_is_green_and_its_bytes_are_in_the_approval_hash(project):
    root, _ = project
    asset = lp.path(root, 'assets', 'logo.svg')
    asset.parent.mkdir(parents=True, exist_ok=True)
    asset.write_text('<svg xmlns="http://www.w3.org/2000/svg"/>')
    put_record(project, mutated(lambda r: r.__setitem__('logo', {'asset': 'assets/logo.svg'})))
    first = check(project)
    assert first['exit_code'] != 2, first['errors']
    digest = first['approval_targets'][KEY]
    asset.write_text('<svg xmlns="http://www.w3.org/2000/svg" width="1"/>')
    assert check(project)['approval_targets'][KEY] != digest


# ---- the rules: each one red by its own broken record ----

def drop(key):
    return lambda r: r.pop(key)


def set_color(index, **fields):
    def apply(r):
        r['colors'][index].update(fields)
    return apply


def only_white_is_wide(r):
    r['colors'] = [c for c in r['colors'] if not c['wide_surface']] + [
        {'role': 'white', 'kind': 'surface', 'use': '白', 'wide_surface': True, 'token': 'color.white'}]
    r['imagery']['palette'] = []


def no_wide_surface(r):
    for c in r['colors']:
        c['wide_surface'] = False
    r['imagery']['palette'] = []


def second_action(r):
    r['colors'].append({'role': 'action-2', 'kind': 'action', 'use': 'もう1つの行動', 'wide_surface': False,
                        'token': 'color.action', 'text_token': 'color.on-action'})


def no_action(r):
    r['colors'] = [c for c in r['colors'] if c['kind'] != 'action']


def second_text(r):
    r['colors'].append({'role': 'text-2', 'kind': 'text', 'use': '補足', 'wide_surface': False, 'token': 'color.ink'})


def no_text(r):
    r['colors'] = [c for c in r['colors'] if c['kind'] != 'text']


def duplicate_role(r):
    r['colors'].append(dict(r['colors'][0]))


RED = [
    # id, record change, error code, a word the message must contain
    ('template-placeholder', lambda r: r['personality'].__setitem__(0, '<性格を表す語 1>'), 'DS_BRAND_CORE_SCHEMA', '<'),
    ('unknown-field', lambda r: r.__setitem__('tagline', 'x'), 'DS_BRAND_CORE_SCHEMA', 'tagline'),
    ('missing-imagery', drop('imagery'), 'DS_BRAND_CORE_SCHEMA', 'imagery'),
    ('missing-logo', drop('logo'), 'DS_BRAND_CORE_SCHEMA', 'logo'),
    ('bad-brand-id', lambda r: r.__setitem__('brand', 'Acme Corp'), 'DS_BRAND_CORE_SCHEMA', 'brand'),
    ('bad-kind', set_color(0, kind='banner'), 'DS_BRAND_CORE_SCHEMA', 'kind'),
    ('action-without-text-token', lambda r: r['colors'][4].pop('text_token'), 'DS_BRAND_CORE_SCHEMA', 'text_token'),
    ('text-on-wide-surface', set_color(3, wide_surface=True), 'DS_BRAND_CORE_SCHEMA', 'wide_surface'),
    ('missing-never', lambda r: r['imagery'].__setitem__('never', []), 'DS_BRAND_CORE_SCHEMA', 'never'),
    ('duplicate-role', duplicate_role, 'DS_BRAND_CORE_SCHEMA', 'page'),
    ('two-words', lambda r: r.__setitem__('personality', ['落ち着いた', '正直']), 'DS_BRAND_CORE_PERSONALITY_COUNT', '3'),
    ('six-words', lambda r: r.__setitem__('personality', list('あいうえおか')), 'DS_BRAND_CORE_PERSONALITY_COUNT', '5'),
    ('only-white-is-wide', only_white_is_wide, 'DS_BRAND_CORE_NO_WIDE_SURFACE', '白'),
    ('no-wide-surface', no_wide_surface, 'DS_BRAND_CORE_NO_WIDE_SURFACE', '広い面'),
    ('no-action-role', no_action, 'DS_BRAND_CORE_ACTION_COUNT', '0'),
    ('two-action-roles', second_action, 'DS_BRAND_CORE_ACTION_COUNT', '2'),
    ('no-text-role', no_text, 'DS_BRAND_CORE_TEXT_COUNT', '0'),
    ('two-text-roles', second_text, 'DS_BRAND_CORE_TEXT_COUNT', '2'),
    ('unknown-color-token', set_color(0, token='color.nowhere'), 'DS_BRAND_CORE_TOKEN_UNRESOLVED', 'color.nowhere'),
    ('unknown-on-token', set_color(4, text_token='color.nowhere'), 'DS_BRAND_CORE_TOKEN_UNRESOLVED', 'color.nowhere'),
    ('unknown-typeface-token', lambda r: r['typeface'].__setitem__('body', 'font.nowhere'), 'DS_BRAND_CORE_TOKEN_UNRESOLVED', 'font.nowhere'),
    ('color-role-points-at-a-font', set_color(0, token='font.family-sans'), 'DS_BRAND_CORE_TOKEN_TYPE', 'font.family-sans'),
    ('typeface-points-at-a-color', lambda r: r['typeface'].__setitem__('body', 'color.ink'), 'DS_BRAND_CORE_TOKEN_TYPE', 'color.ink'),
    ('hex-in-a-token-field', set_color(0, token='#f8f3ea'), 'DS_BRAND_CORE_RAW_COLOR', '#f8f3ea'),
    ('hex-in-prose', set_color(0, use='ページの地（#f8f3ea）'), 'DS_BRAND_CORE_RAW_COLOR', '#f8f3ea'),
    ('rgb-in-imagery', lambda r: r['imagery']['style'].append('背景は rgb(10 20 30)'), 'DS_BRAND_CORE_RAW_COLOR', 'rgb('),
    ('translucent-color', set_color(0, token='color.half-ink'), 'DS_BRAND_CORE_COLOR_ALPHA', 'color.half-ink'),
    ('action-contrast', set_color(4, token='color.pale-yellow'), 'DS_BRAND_CORE_CONTRAST_ACTION', 'action'),
    ('text-on-wide-surface-contrast', set_color(1, token='color.ink'), 'DS_BRAND_CORE_CONTRAST_SURFACE', 'band'),
    ('on-colour-contrast', set_color(2, text_token='color.ink'), 'DS_BRAND_CORE_CONTRAST_SURFACE', 'ink-band'),
    ('missing-logo-asset', lambda r: r.__setitem__('logo', {'asset': 'assets/none.svg'}), 'DS_BRAND_CORE_LOGO_MISSING', 'none.svg'),
    ('logo-escapes-assets', lambda r: r.__setitem__('logo', {'asset': 'assets/../design.yaml'}), 'DS_BRAND_CORE_LOGO_MISSING', 'design.yaml'),
    ('unknown-palette-role', lambda r: r['imagery'].__setitem__('palette', ['page', 'ghost']), 'DS_BRAND_CORE_PALETTE_ROLE', 'ghost'),
]


@pytest.mark.parametrize('change, code, word', [r[1:] for r in RED], ids=[r[0] for r in RED])
def test_a_broken_record_stops_l0_with_its_own_code(project, change, code, word):
    put_record(project, mutated(change))
    result = check(project)
    assert result['exit_code'] == 2, result
    assert code in codes(result), result['errors']
    assert any(e.startswith(code) and word in e for e in result['errors']), result['errors']
    assert not lp.path(project[0], 'resolved', 'web.json').exists()  # a failed L0 leaves no manifest to consume


def test_the_action_colour_is_judged_against_the_minimum_the_profile_sets(project):
    """The threshold is the skill's text_contrast minimum (4.5), or a stricter one the repository's profile sets."""
    root, _ = project
    put_record(project)
    assert check(project)['exit_code'] != 2
    write(lp.path(root, 'design_dir', 'profiles/web.json'), {'media': 'web', 'minimums': {'text_contrast': 12}})
    result = check(project)
    assert 'DS_BRAND_CORE_CONTRAST_ACTION' in codes(result), result['errors']


def test_the_contrast_comes_from_the_one_contrast_kit():
    import brand_core
    ratios = brand_core.contrast_ratios([('#000000', '#ffffff'), ('#ffffff', '#ffffff')])
    assert round(ratios[0], 2) == 21.0 and ratios[1] == 1.0
    source = (SKILL / 'scripts/brand_core.py').read_text() + (SKILL / 'scripts/contrast_pairs.mjs').read_text()
    assert '0.2126' not in source and 'contrast_kit' in source


def test_a_broken_record_is_red_on_the_real_cli_too(project):
    root, catalogs = project
    put_record(project, mutated(no_action))
    run = subprocess.run([sys.executable, str(SKILL / 'scripts/design_author.py'), 'check', '--repo', str(root),
                          '--catalog-dir', str(catalogs)], cwd=root, capture_output=True, text=True)
    assert run.returncode == 2, run.stdout + run.stderr
    assert 'DS_BRAND_CORE_ACTION_COUNT' in json.loads(run.stdout)['errors'][0]


# ---- approval ----

def approved_hash(project):
    return check(project)['approval_targets'][KEY]


def test_an_unapproved_record_stops_ship_and_the_owners_approval_clears_it(project):
    put_record(project)
    assert any('ship gate: unapproved brand core' in e for e in check(project, ship=True)['errors'])
    approve_rows(project, [{'key': KEY, 'value_hash': approved_hash(project)}])
    result = check(project)
    assert result['counts']['brand_core'] == {'defined': 1, 'approved': 1}
    assert brand_warnings(result) == []
    assert result['manifest']['web']['brand_core']['state'] == 'approved'
    assert not any('brand core' in e for e in check(project, ship=True)['errors'])


@pytest.mark.parametrize('change', [
    lambda r: r['personality'].__setitem__(0, '派手な'),
    lambda r: r['colors'][0].__setitem__('use', 'ページの地と帯'),
    lambda r: r['colors'][1].__setitem__('wide_surface', False),
    lambda r: r['imagery']['never'].pop(),
    lambda r: r['imagery']['style'].append('影は使わない'),
], ids=['personality', 'use', 'wide-surface-flag', 'imagery-never', 'imagery-style'])
def test_an_edit_after_approval_drops_the_approval(project, change):
    put_record(project)
    approve_rows(project, [{'key': KEY, 'value_hash': approved_hash(project)}])
    assert brand_warnings(check(project)) == []
    put_record(project, mutated(change), tokens=False)
    result = check(project)
    assert any(w.startswith('brand core') for w in result['warnings']) or result['exit_code'] == 2
    assert any('ship gate' in e or e.startswith('DS_BRAND_CORE') for e in check(project, ship=True)['errors'])


def test_a_changed_token_value_drops_the_brand_core_approval_too(project):
    root, _ = project
    put_record(project)
    approve_rows(project, [{'key': KEY, 'value_hash': approved_hash(project)}])
    changed = copy.deepcopy(TOKENS)
    changed['color']['page'] = color('#f1ece0')
    write(lp.path(root, 'design_dir', 'tokens/brand-core.tokens.json'), changed)
    result = check(project)
    assert any('brand core changed after owner approval' in w for w in result['warnings']), result['warnings']
    assert any('ship gate: unapproved brand core' in e for e in check(project, ship=True)['errors'])


def test_an_approval_for_a_brand_core_that_is_gone_is_a_warning_not_a_crash(project):
    root, _ = project
    put_record(project)
    approve_rows(project, [{'key': KEY, 'value_hash': approved_hash(project)}])
    record_path(root).unlink()
    result = check(project)
    assert result['exit_code'] != 2, result['errors']
    assert any('no longer' in w and 'brand core' in w for w in result['warnings'])
    assert any('brand core not defined' in w for w in result['warnings'])


def test_the_approval_key_namespace_is_known_to_the_ledger_reader(project):
    from approvals import verify_rows
    row = {'key': KEY, 'value_hash': 'a' * 64, 'approver': 'owner', 'date': '2026-12-05'}
    assert verify_rows([row], project[0]) == {KEY: 'a' * 64}


def test_the_owner_can_approve_it_with_the_normal_prepare_and_record_path_and_the_ai_never_writes_a_row_without_words(project):
    from owner_approval import prepare, approve_request
    root, catalogs = project
    put_record(project)
    request = prepare(root, catalogs, [KEY], False, '2026-12-05')
    assert [row['key'] for row in request['rows']] == [KEY]
    with pytest.raises(ValueError):
        approve_request(root, catalogs, request, 'owner')  # no owner words, no date: refused
    assert not lp.path(root, 'ledger').read_text().strip().strip('[]').strip()
    approve_request(root, catalogs, request, 'owner', owner_words='この核で進めてよい', approved_on='2026-12-05')
    assert brand_warnings(check(project)) == []


def test_prepare_is_not_stopped_by_the_gaps_it_exists_to_close(project):
    from owner_approval import prepare
    root, catalogs = project
    put_record(project)
    assert prepare(root, catalogs, [KEY], False, '2026-12-05')['rows'][0]['value_hash'] == approved_hash(project)


# ---- the template ----

def filled_template():
    """The template with every <…> placeholder replaced by a plain value (the first is the brand id)."""
    import re
    count = iter(range(100))
    return re.sub(r'<[^<>]+>', lambda m: 'acme' if (n := next(count)) == 0 else f'言葉{n}', TEMPLATE.read_text())


def test_the_template_as_shipped_is_not_a_passing_record(project):
    """A repository that copies the template and forgets a placeholder is stopped, not passed."""
    root, _ = project
    put_tokens(project)
    record_path(root).write_text(TEMPLATE.read_text())
    result = check(project)
    assert result['exit_code'] == 2
    assert any(e.startswith('DS_BRAND_CORE_SCHEMA') and '<' in e for e in result['errors']), result['errors']


def test_the_filled_template_is_a_record_the_check_accepts_once_its_tokens_exist(project):
    """The template names tokens; a repository that has them (the ones in TOKENS) has a green record."""
    root, _ = project
    put_tokens(project)
    record_path(root).write_text(filled_template())
    result = check(project)
    assert result['exit_code'] != 2, result['errors']
    assert result['counts']['brand_core']['defined'] == 1


def test_the_template_has_no_literal_colour_and_says_the_owner_decides():
    import re
    text = TEMPLATE.read_text()
    assert not re.search(r'#[0-9a-fA-F]{3,8}\b', text)
    assert 'オーナー' in text
