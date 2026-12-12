"""outline (the thin record written before a deliverable: ux/infoarch/directions/<id>.yaml): green fixtures, one red
fixture per rule, the ship gate, and the guards that keep the two lists this check borrows from own-deliverable-route
(the type names and sections, the variant axes) from drifting.

Synthetic, generic fixtures only. Every red case runs the real CLI against a tmp repository and must fail with the
condition's code; the green base is run first, so a red is the mutation's doing and not the fixture's."""
import copy
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

import pytest
import yaml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_check import DATE, SSOT, cli, codes, dump, write_repo  # noqa: E402
from test_ship import TODAY, commit, repo, run_git, ship  # noqa: E402,F401  (repo is a fixture)
from test_ship import cli as ship_cli, codes as gate_codes  # noqa: E402
import layer_paths  # noqa: E402

SKILL = Path(__file__).resolve().parents[2]
ROUTE = SKILL.parent / 'own-deliverable-route'
TABLE = json.loads((SKILL / 'fixtures/direction-red-cases.json').read_text(encoding='utf-8'))
DIR = 'directions'
PROPOSAL = '提案：'
URL = 'https://example.org/survey/2026?lang=ja#results'
# one red fixture per way a proofs URL is refused: the scheme, then the form of an https URL
URL_SCHEME_CASES = {
    'url-http': 'http://example.org/survey',
    'url-http-uppercase': 'HTTP://example.org/survey',
    'url-ftp': 'ftp://example.org/survey.csv',
    'url-file': 'file:///etc/passwd',
    'url-file-uppercase': 'FILE:///etc/passwd',
    'url-javascript': 'javascript:alert(1)',
    'url-data': 'data:text/html,hello',
    'url-scheme-relative': '//example.org/survey',
    'url-scheme-with-repo-uppercase': 'REPO:docs/evidence/measure.md',  # only a lower-case `repo:` marks a path
}
URL_FORM_CASES = {
    'url-credentials': 'https://user:pass@localhost/survey',
    'url-user-only': 'https://user@localhost/survey',
    'url-no-host': 'https:///survey',
    'url-port-only': 'https://:443/survey',
    'url-no-slashes': 'https:example.org/survey',
    'url-space': 'https://example.org/sur vey',
    'url-trailing-space': 'https://example.org/survey ',
    'url-newline': 'https://example.org/survey\nx',
    'url-tab': 'https://example.org/sur\tvey',
    'url-bell': 'https://example.org/sur\x07vey',
    'url-zero-width': 'https://example.org/sur\u200bvey',
    'url-no-break-space': 'https://example.org/sur\u00a0vey',
    'url-backslash': 'https://example.org\\@evil.example/survey',
    'url-backslash-in-path': 'https://example.org/a\\b',  # only the backslash is wrong here
    'url-port-not-a-number': 'https://example.org:port/survey',
    'url-port-out-of-range': 'https://example.org:99999/survey',
    'url-host-underscore': 'https://exa_mple.org/survey',
    'url-host-fullwidth': 'https://ｅｘａｍｐｌｅ.org/survey',
}

DIRECTION = {
    'id': 'lp-municipal', 'type': 'lp', 'brand': 'default', 'target': 'seg-0001',
    'action': {'id': 'act-1', 'label': '資料を請求する'},
    'message': {'id': 'msg-1', 'value': 'val-0001',
                'proofs': ['prf-0001', 'docs/evidence/measure.md', 'repo:docs/evidence/study-1'],
                'compares': ['alt-0001']},
    'tone': '丁寧で落ち着いた調子',
    'sections': [{'omit': 'trust-strip'}, {'move': {'id': 'showcase', 'after': 'hero'}},
                 {'add': {'id': 'x-scene', 'after': 'how', 'role': '使う場面が浮かぶ'}}],
    'variant': {'base': None, 'changes': []},
}
VARIANT = {**copy.deepcopy(DIRECTION), 'id': 'lp-municipal-b',
           'message': {**copy.deepcopy(DIRECTION['message']), 'value': 'val-0003'},
           'variant': {'base': 'lp-municipal', 'changes': ['message.value', 'sections.order', 'action.label']}}


def base_dir(root):
    return layer_paths.path(root, 'infoarch')


def write_evidence(root):
    (root / 'docs/evidence/study-1').mkdir(parents=True, exist_ok=True)
    (root / 'docs/evidence/measure.md').write_text('measured', encoding='utf-8')
    (root / 'docs/evidence/study-1/data.csv').write_text('a,b\n', encoding='utf-8')


BRAND_ID = 'acme'


def write_brand_core(root, record=None):
    """The repository's brand core record. This check reads only its `brand` id (design-author check judges the rest), so
    the fixture is the smallest record that has one."""
    dump(layer_paths.path(root, 'brand_core'), {'schema_version': 1, 'brand': BRAND_ID} if record is None else record)


def write_directions(root, *directions, ssot=None, name=None, brand_core=True):
    kwargs = {'ssot': ssot} if ssot is not None else {}
    write_repo(root, **kwargs)
    write_evidence(root)
    if brand_core:
        write_brand_core(root)
    for d in directions:
        dump(base_dir(root) / DIR / f'{name or d["id"]}.yaml', d)
    return base_dir(root)


def run_check(root):
    return cli('check', '--root', str(root), '--date', DATE)


def entry(report, key, bucket='executed'):
    return next((e for e in report[bucket] if e['id'] == key), None)


# ---- green ---------------------------------------------------------------------------------------------------

def test_plain_outline_and_a_variant_pass_and_are_counted(tmp_path):
    write_directions(tmp_path, DIRECTION, VARIANT)
    rc, report = run_check(tmp_path)
    assert rc == 0, report['findings']
    assert entry(report, 'ia-directions')['targets'] == {'directions': 2, 'proposals': 0, 'external_urls': 0, 'brand_unverified': 0}
    assert entry(report, 'ia-directions', 'skipped') is None


def test_proposals_are_allowed_warned_and_counted(tmp_path):
    d = copy.deepcopy(DIRECTION)
    d['target'] = PROPOSAL + '自治体の担当者（positioning に無い）'
    d['message']['value'] = PROPOSAL + '運用の手間が減る（val-0001 を言い換えた）'
    d['message']['proofs'] = ['prf-0001', PROPOSAL + '導入事例（まだ無い）']
    d['message']['compares'] = [PROPOSAL + 'ほかの手段']
    write_directions(tmp_path, d)
    rc, report = run_check(tmp_path)
    assert rc == 1, report['findings']
    assert not codes(report), codes(report)  # nothing fails
    warns = [f for f in report['findings'] if f['level'] == 'warn' and f['code'] == 'IA_DIRECTION_PROPOSAL']
    assert len(warns) == 4
    assert entry(report, 'ia-directions')['targets'] == {'directions': 1, 'proposals': 4, 'external_urls': 0, 'brand_unverified': 0}


# ---- facts: the decision facts the outline type asks for (own-deliverable-route types/<type>.md `facts=`) ----------

FACTS = {'cost-after-trial': 'docs/evidence/measure.md', 'duration': 'prf-0001', 'stop': '対象外：期間の縛りが無い',
         'operator': URL}


def test_facts_with_grounds_and_a_reason_pass_and_the_url_is_counted(tmp_path):
    d = {**copy.deepcopy(DIRECTION), 'facts': FACTS}
    write_directions(tmp_path, d)
    rc, report = run_check(tmp_path)
    assert rc == 1 and not codes(report), report['findings']          # rc 1: the external URL is warned, never fetched
    assert entry(report, 'ia-directions')['targets'] == {'directions': 1, 'proposals': 0, 'external_urls': 1, 'brand_unverified': 0}


def test_an_open_fact_is_a_proposal_that_is_warned_and_counted(tmp_path):
    d = {**copy.deepcopy(DIRECTION), 'facts': {'cost-after-trial': PROPOSAL + '無料のあとの月額はいくらか', 'duration': 'prf-0001'}}
    write_directions(tmp_path, d)
    rc, report = run_check(tmp_path)
    assert not codes(report), codes(report)
    assert entry(report, 'ia-directions')['targets']['proposals'] == 1
    assert any(f['code'] == 'IA_DIRECTION_PROPOSAL' and 'facts.cost-after-trial' in f['message'] for f in report['findings'])


def test_a_fact_grounded_in_a_missing_path_or_a_wrong_kind_of_id_fails(tmp_path):
    root = tmp_path / 'a'
    root.mkdir()
    write_directions(root, {**copy.deepcopy(DIRECTION), 'facts': {'stop': 'docs/evidence/nothing-here.md'}})
    rc, report = run_check(root)
    assert 'IA_DIRECTION_PATH_MISSING' in codes(report), report['findings']
    root = tmp_path / 'b'
    root.mkdir()
    write_directions(root, {**copy.deepcopy(DIRECTION), 'facts': {'stop': 'val-0001'}})   # a value id is not a proof
    rc, report = run_check(root)
    assert 'IA_DIRECTION_REF_INVALID' in codes(report), report['findings']


def test_a_template_placeholder_as_a_fact_fails_the_schema(tmp_path):
    write_directions(tmp_path, {**copy.deepcopy(DIRECTION), 'facts': {'stop': '<根拠>'}})
    rc, report = run_check(tmp_path)
    assert [f for f in report['findings'] if f['code'] == 'IA_SCHEMA' and 'should not be valid' in f['message'] and '<根拠>' in f['message']], report['findings']


def test_zero_outlines_is_not_an_error_and_says_zero_were_checked(tmp_path):
    write_repo(tmp_path)
    rc, report = run_check(tmp_path)
    assert rc == 0, report['findings']
    skipped = entry(report, 'ia-directions', 'skipped')
    assert skipped and '0 件' in skipped['reason'] and skipped['targets'] == {'directions': 0}
    assert entry(report, 'ia-directions') is None


def test_an_empty_directions_directory_is_zero_not_a_failure(tmp_path):
    base = write_directions(tmp_path)
    (base / DIR).mkdir(exist_ok=True)
    (base / DIR / '.gitkeep').write_text('', encoding='utf-8')
    rc, report = run_check(tmp_path)
    assert rc == 0, report['findings']
    assert entry(report, 'ia-directions', 'skipped')['targets'] == {'directions': 0}


def test_blueprint_command_leaves_outlines_to_check_and_says_so(tmp_path):
    broken = copy.deepcopy(DIRECTION)
    broken['type'] = 'zine'
    write_directions(tmp_path, broken)
    rc, report = cli('blueprint', '--root', str(tmp_path), '--date', DATE)
    assert 'IA_DIRECTION_TYPE_UNKNOWN' not in codes(report)  # the blueprint command reports the blueprint's side only
    assert entry(report, 'ia-directions', 'skipped')['reason']


def test_a_section_added_earlier_can_be_the_anchor_of_a_later_one(tmp_path):
    d = copy.deepcopy(DIRECTION)
    d['sections'] = [{'add': {'id': 'x-one', 'after': 'hero', 'role': 'a'}},
                     {'add': {'id': 'x-two', 'after': 'x-one', 'role': 'b'}},
                     {'omit': 'x-one'}]
    write_directions(tmp_path, d)
    rc, report = run_check(tmp_path)
    assert rc == 0, report['findings']


def test_the_same_outline_may_have_no_sections_and_no_variant(tmp_path):
    d = {k: v for k, v in copy.deepcopy(DIRECTION).items() if k not in ('sections', 'variant', 'tone')}
    write_directions(tmp_path, d)
    rc, report = run_check(tmp_path)
    assert rc == 0, report['findings']


def test_a_poster_type_defined_only_by_a_heading_is_known(tmp_path):
    d = {**copy.deepcopy(DIRECTION), 'type': 'poster', 'sections': [{'omit': 'offer'}]}
    write_directions(tmp_path, d)
    rc, report = run_check(tmp_path)
    assert rc == 0, report['findings']


# ---- red: one fixture per rule ------------------------------------------------------------------------------

UNIT_CASES = {'types-dir-absent', 'types-table-broken'}
SHIP_CONDITIONS = {'ship-proposal'}
FIELD = {'missing-id': 'id', 'missing-type': 'type', 'missing-brand': 'brand', 'missing-target': 'target',
         'missing-action-id': 'action.id', 'missing-action-label': 'action.label',
         'missing-message-id': 'message.id', 'missing-message-value': 'message.value'}


def drop(d, dotted):
    node = d
    *parents, last = dotted.split('.')
    for key in parents:
        node = node[key]
    del node[last]


def mutate(case, root):
    """Write the repository for a red case: the green base with one thing broken."""
    d, v = copy.deepcopy(DIRECTION), copy.deepcopy(VARIANT)
    out = {'directions': [d], 'name': None, 'after': None}
    msg = d['message']
    if case in FIELD:
        drop(d, FIELD[case])
        out['name'] = 'lp-municipal'
    elif case == 'template-placeholder':
        d['action']['label'] = '<取ってほしい行動を 1 つ。ボタンに書く文言>'
    elif case == 'key-misspelt':
        d['varient'] = d.pop('variant')
    elif case == 'name-differs-from-id':
        out['name'] = 'lp-other'
    elif case == 'two-files-one-id':
        out['after'] = lambda base: dump(base / DIR / 'lp-copy.yaml', d)
    elif case == 'type-zine':
        d['type'] = 'zine'
    elif case == 'unknown-target':
        d['target'] = 'seg-0099'
    elif case == 'unknown-value':
        msg['value'] = 'val-0099'
    elif case == 'unknown-proof':
        msg['proofs'] = ['prf-0099']
    elif case == 'unknown-compare':
        msg['compares'] = ['alt-0099']
    elif case == 'empty-value':
        ssot = copy.deepcopy(SSOT)
        ssot['values']['val-0003'] = {'state': 'empty', 'provenance': 'proposal'}
        ssot['edges'] = [e for e in ssot['edges'] if 'val-0003' not in (e['from'], e['to'])]
        out['ssot'] = ssot
        msg['value'] = 'val-0003'
    elif case == 'value-is-a-segment':
        msg['value'] = 'seg-0001'
    elif case == 'target-is-a-value':
        d['target'] = 'val-0001'
    elif case == 'compare-is-a-proof':
        msg['compares'] = ['prf-0001']
    elif case == 'target-free-text':
        d['target'] = '自治体の担当者'
    elif case == 'value-free-text':
        msg['value'] = '運用の手間が減る'
    elif case == 'proof-path-missing':
        msg['proofs'] = ['docs/evidence/none.md']
    elif case == 'proof-path-escapes':
        (root.parent / 'outside.md').write_text('outside the repository', encoding='utf-8')
        msg['proofs'] = ['../outside.md']
    elif case == 'proof-path-absolute':
        outside = root.parent / 'outside-abs.md'
        outside.write_text('outside the repository', encoding='utf-8')
        msg['proofs'] = [str(outside)]
    elif case == 'proof-path-symlink-out':
        outside = root.parent / 'outside-link.md'
        outside.write_text('outside the repository', encoding='utf-8')
        out['after'] = lambda base: (root / 'docs/evidence/link.md').symlink_to(outside)
        msg['proofs'] = ['docs/evidence/link.md']
    elif case == 'base-not-found':
        v['variant']['base'] = 'lp-nowhere'
        out['directions'] = [d, v]
    elif case == 'base-is-self':
        v['variant']['base'] = v['id']
        out['directions'] = [d, v]
    elif case == 'base-cycle':
        d['variant'] = {'base': v['id'], 'changes': ['action.label']}
        out['directions'] = [d, v]
    elif case == 'change-unknown-axis':
        v['variant']['changes'] = ['message.value', 'proofs']
        out['directions'] = [d, v]
    elif case == 'change-tone':
        v['variant']['changes'] = ['tone']
        out['directions'] = [d, v]
    elif case == 'section-omit-unknown':
        d['sections'] = [{'omit': 'nope'}]
    elif case == 'section-move-unknown':
        d['sections'] = [{'move': {'id': 'nope', 'after': 'hero'}}]
    elif case == 'section-move-anchor-unknown':
        d['sections'] = [{'move': {'id': 'showcase', 'after': 'nope'}}]
    elif case == 'section-add-existing':
        d['sections'] = [{'add': {'id': 'hero', 'after': 'how', 'role': 'dup'}}]
    elif case == 'section-add-no-anchor':
        d['sections'] = [{'add': {'id': 'x-new', 'role': 'no place'}}]
    elif case == 'section-op-unknown':
        d['sections'] = [{'swap': {'id': 'hero', 'with': 'how'}}]
    elif case == 'section-op-two-keys':
        d['sections'] = [{'omit': 'faq', 'move': {'id': 'how', 'after': 'hero'}}]
    elif case == 'section-anchor-both':
        d['sections'] = [{'move': {'id': 'how', 'after': 'hero', 'before': 'faq'}}]
    elif case == 'section-omit-after-omit':
        d['sections'] = [{'omit': 'faq'}, {'omit': 'faq'}]
    elif case == 'stray-text-file':
        out['after'] = lambda base: (base / DIR / 'notes.txt').write_text('x', encoding='utf-8')
    elif case == 'stray-directory':
        out['after'] = lambda base: (base / DIR / 'archive').mkdir()
    elif case == 'old-format-in-outlines':
        out['after'] = lambda base: dump(base / 'outlines/lp-municipal.yaml',
                                         {'schema_version': 3, 'id': 'lp-municipal', 'channel': 'web', 'messages': {}})
    elif case == 'new-format-in-outlines':
        out['directions'], out['after'] = [], lambda base: dump(base / 'outlines/lp-municipal.yaml', d)
    elif case == 'old-format-beside-new-dir':
        out['after'] = lambda base: dump(base / 'outlines/lp-old.yaml', {'schema_version': 3, 'id': 'lp-old'})
    elif case in URL_SCHEME_CASES:
        msg['proofs'] = ['prf-0001', URL_SCHEME_CASES[case]]
    elif case in URL_FORM_CASES:
        msg['proofs'] = ['prf-0001', URL_FORM_CASES[case]]
    elif case == 'external-url-proof':
        msg['proofs'] = ['prf-0001', URL]
    elif case == 'external-url-only':
        msg['proofs'] = [URL, 'https://example.org/scale']
    elif case == 'brand-mismatch':
        d['brand'] = 'other-brand'
    elif case == 'no-brand-core':
        out['brand_core'] = False
    elif case == 'brand-core-not-yaml':
        out['brand_core_text'] = ': : [unclosed'
    elif case == 'brand-core-without-id':
        out['brand_core_record'] = {'schema_version': 1}
    elif case == 'brand-core-bad-id':
        out['brand_core_record'] = {'schema_version': 1, 'brand': 'Acme Corp'}
    elif case == 'proposal-target':
        d['target'] = PROPOSAL + '自治体の担当者'
    elif case == 'proposal-value':
        msg['value'] = PROPOSAL + '運用の手間が減る'
    elif case == 'proposal-proof':
        msg['proofs'] = [PROPOSAL + '導入事例']
    elif case == 'proposal-compare':
        msg['compares'] = [PROPOSAL + 'ほかの手段']
    else:
        raise KeyError(case)
    return out


def build(case, root):
    spec = mutate(case, root)
    base = write_directions(root, *spec['directions'], ssot=spec.get('ssot'), name=spec['name'],
                            brand_core=spec.get('brand_core', True) and 'brand_core_record' not in spec and 'brand_core_text' not in spec)
    if 'brand_core_record' in spec:
        write_brand_core(root, spec['brand_core_record'])
    if 'brand_core_text' in spec:
        layer_paths.path(root, 'brand_core').parent.mkdir(parents=True, exist_ok=True)
        layer_paths.path(root, 'brand_core').write_text(spec['brand_core_text'], encoding='utf-8')
    if spec['after']:
        spec['after'](base)


CONDITIONS = {c['id']: c for c in TABLE['conditions']}
CASES = [c for c in TABLE['cases'] if c['id'] not in UNIT_CASES]


def test_every_condition_has_a_red_case_and_every_case_names_a_condition():
    named = {c['condition'] for c in TABLE['cases']}
    assert set(CONDITIONS) - named == SHIP_CONDITIONS, 'a condition with no red case (the ship one is run by the ship tests)'
    assert named <= set(CONDITIONS), named - set(CONDITIONS)
    assert len({c['id'] for c in TABLE['cases']}) == len(TABLE['cases'])
    assert {c['id'] for c in TABLE['cases']} >= UNIT_CASES


def test_the_green_base_is_green(tmp_path):
    write_directions(tmp_path, DIRECTION, VARIANT)
    rc, report = run_check(tmp_path)
    assert rc == 0, report['findings']


@pytest.mark.parametrize('case', CASES, ids=[c['id'] for c in CASES])
def test_red_case_fails_with_its_code(tmp_path, case):
    root = tmp_path / 'repo'
    root.mkdir()
    build(case['id'], root)
    condition = CONDITIONS[case['condition']]
    rc, report = run_check(root)
    found = [f for f in report['findings'] if f['code'] == condition['code']]
    assert found, (case['id'], [(f['level'], f['code']) for f in report['findings']])
    assert all(f['level'] == condition['level'] for f in found), found
    assert rc == (2 if condition['level'] == 'fail' else 1), (rc, report['findings'])


def test_a_new_format_file_in_outlines_is_never_accepted_and_names_the_new_place(tmp_path):
    build('new-format-in-outlines', tmp_path)
    rc, report = run_check(tmp_path)
    retired = [f for f in report['findings'] if f['code'] == 'IA_OUTLINE_RETIRED']
    assert rc == 2 and retired and DIR + '/' in retired[0]['message']
    assert entry(report, 'ia-directions', 'skipped')['targets'] == {'directions': 0}  # it was not read as an outline


def test_a_red_outline_does_not_hide_the_valid_ones_beside_it(tmp_path):
    bad = {**copy.deepcopy(DIRECTION), 'id': 'lp-broken', 'type': 'zine'}
    write_directions(tmp_path, DIRECTION, bad)
    rc, report = run_check(tmp_path)
    assert rc == 2 and 'IA_DIRECTION_TYPE_UNKNOWN' in codes(report)
    assert entry(report, 'ia-directions')['targets']['directions'] == 2  # both were looked at; one failed


def test_findings_name_the_file_and_the_field(tmp_path):
    d = copy.deepcopy(DIRECTION)
    d['message']['value'] = 'val-0099'
    write_directions(tmp_path, d)
    _, report = run_check(tmp_path)
    f = next(f for f in report['findings'] if f['code'] == 'IA_DIRECTION_REF_BROKEN')
    assert f['path'].endswith(f'{DIR}/lp-municipal.yaml') and 'message.value' in f['message'] and 'val-0099' in f['message']


# ---- the outline's brand is the repository's brand core -----------------------------------------------------

def brand_findings(report, code):
    return [f for f in report['findings'] if f['code'] == code]


@pytest.mark.parametrize('brand', ['default', BRAND_ID])
def test_the_outline_brand_is_default_or_the_brand_core_id(tmp_path, brand):
    write_directions(tmp_path, {**copy.deepcopy(DIRECTION), 'brand': brand})
    rc, report = run_check(tmp_path)
    assert rc == 0, report['findings']
    assert not [f for f in report['findings'] if f['code'].startswith('IA_DIRECTION_BRAND')]
    assert entry(report, 'ia-directions')['targets']['brand_unverified'] == 0


def test_a_brand_that_is_not_the_brand_core_id_fails_and_names_both(tmp_path):
    write_directions(tmp_path, {**copy.deepcopy(DIRECTION), 'brand': 'other-brand'})
    rc, report = run_check(tmp_path)
    [f] = brand_findings(report, 'IA_DIRECTION_BRAND_MISMATCH')
    assert rc == 2 and f['level'] == 'fail'
    assert 'other-brand' in f['message'] and BRAND_ID in f['message'] and 'default' in f['message']
    assert f['path'].endswith(f'{DIR}/lp-municipal.yaml')


def test_without_a_brand_core_each_outline_warns_and_is_counted_never_failed(tmp_path):
    write_directions(tmp_path, DIRECTION, VARIANT, brand_core=False)
    rc, report = run_check(tmp_path)
    warns = brand_findings(report, 'IA_DIRECTION_BRAND_UNRESOLVED')
    assert rc == 1 and not codes(report), report['findings']
    assert [w['level'] for w in warns] == ['warn', 'warn'] and 'lp-municipal' in warns[0]['message']
    assert entry(report, 'ia-directions')['targets'] == {'directions': 2, 'proposals': 0, 'external_urls': 0, 'brand_unverified': 2}


def test_the_brand_is_not_checked_when_there_is_no_outline(tmp_path):
    write_repo(tmp_path)
    rc, report = run_check(tmp_path)
    assert rc == 0 and not [f for f in report['findings'] if f['code'].startswith('IA_DIRECTION_BRAND')]


def test_a_brand_core_that_cannot_give_its_id_fails_once_and_names_the_file(tmp_path):
    write_directions(tmp_path, DIRECTION, VARIANT, brand_core=False)
    write_brand_core(tmp_path, {'schema_version': 1})
    rc, report = run_check(tmp_path)
    found = brand_findings(report, 'IA_DIRECTION_BRAND_CORE_UNREADABLE')
    assert rc == 2 and len(found) == 1 and found[0]['path'].endswith('brand-core.yaml'), report['findings']
    assert not brand_findings(report, 'IA_DIRECTION_BRAND_MISMATCH')  # the unreadable record is not read as "another brand"


def test_the_outline_brand_rule_reads_the_one_place_the_layer_rule_gives(tmp_path):
    """The record is found through layer_paths (not a spelled path): moving its entry moves the check with it."""
    write_directions(tmp_path, DIRECTION, brand_core=False)
    elsewhere = layer_paths.path(tmp_path, 'design_dir', 'elsewhere.yaml')
    dump(elsewhere, {'schema_version': 1, 'brand': BRAND_ID})
    rc, report = run_check(tmp_path)
    assert brand_findings(report, 'IA_DIRECTION_BRAND_UNRESOLVED') and rc == 1  # a file at another path is not the record


def test_a_missing_brand_core_warning_does_not_stop_a_shipped_deliverable(repo):
    put(repo, deck_outline())
    layer_paths.path(repo, 'brand_core').unlink()
    commit(repo, 'no brand core')
    code, out, _ = ship(repo)
    assert 'IA_DIRECTION_BRAND_UNRESOLVED' in gate_codes(out)  # the warning is carried to the gate's report ...
    assert code == 1 and out['errors'] == [], out  # ... as a warning: the shipment is not stopped


def test_a_brand_mismatch_stops_the_ship_gate_at_the_check_stage(repo):
    put(repo, deck_outline(brand='other-brand'))
    code, out, _ = ship(repo)
    assert code == 2 and 'IA_DIRECTION_BRAND_MISMATCH' in gate_codes(out), out


# ---- an https URL as a proof: accepted, counted, never fetched ------------------------------------------------

def with_proofs(*proofs):
    d = copy.deepcopy(DIRECTION)
    d['message']['proofs'] = list(proofs)
    return d


def external_warns(report):
    return [f for f in report['findings'] if f['code'] == 'IA_DIRECTION_EXTERNAL_PROOF']


def test_an_https_url_proof_is_accepted_warned_per_entry_and_counted(tmp_path):
    write_directions(tmp_path, with_proofs('prf-0001', URL, 'https://example.org/scale'))
    rc, report = run_check(tmp_path)
    assert rc == 1, report['findings']  # a warning, never a failure
    assert not codes(report), codes(report)
    warns = external_warns(report)
    assert [w['level'] for w in warns] == ['warn', 'warn']
    assert {w['detail']['text'] for w in warns} == {URL, 'https://example.org/scale'}
    assert all('message.proofs[' in w['message'] and '取得しない' in w['message'] for w in warns)
    assert entry(report, 'ia-directions')['targets'] == {'directions': 1, 'proposals': 0, 'external_urls': 2, 'brand_unverified': 0}


def test_an_outline_whose_proofs_are_only_urls_is_allowed_and_the_note_still_appears(tmp_path):
    write_directions(tmp_path, with_proofs(URL))
    rc, report = run_check(tmp_path)
    assert rc == 1 and not codes(report), report['findings']
    assert len(external_warns(report)) == 1
    assert entry(report, 'ia-directions')['targets']['external_urls'] == 1


def test_urls_and_proposals_are_counted_apart(tmp_path):
    write_directions(tmp_path, with_proofs(URL, PROPOSAL + '導入事例'))
    rc, report = run_check(tmp_path)
    assert not codes(report)
    assert entry(report, 'ia-directions')['targets'] == {'directions': 1, 'proposals': 1, 'external_urls': 1, 'brand_unverified': 0}


def test_a_refused_url_is_not_counted_as_an_accepted_external_source(tmp_path):
    write_directions(tmp_path, with_proofs(URL, 'http://example.org/survey'))
    rc, report = run_check(tmp_path)
    assert rc == 2 and 'IA_DIRECTION_URL_SCHEME' in codes(report)
    assert entry(report, 'ia-directions')['targets']['external_urls'] == 1  # only the https one
    assert len(external_warns(report)) == 1


@pytest.mark.parametrize('url', [
    'https://example.org/',
    'HTTPS://Example.ORG/Survey',                       # the scheme and the host are case-insensitive
    'https://example.org',
    'https://example.org:8443/a/b?x=1&y=2#frag',
    'https://sub.example.co.jp/%E8%AA%BF%E6%9F%BB.pdf',  # percent-encoded path
    'https://xn--eckwd4c7c.example/a',                   # a punycode host
    'https://[2001:db8::1]/a',
    'https://example.org/a,b;c=d',                       # commas and semicolons stay part of the URL
    'https://example.org/path:with:colons',
])
def test_these_https_urls_are_accepted(tmp_path, url):
    write_directions(tmp_path, with_proofs(url))
    rc, report = run_check(tmp_path)
    assert rc == 1 and not codes(report), (url, report['findings'])
    assert entry(report, 'ia-directions')['targets']['external_urls'] == 1


def test_the_check_reads_no_network_for_a_url_proof(tmp_path, monkeypatch):
    """No fetch: opening a socket (or resolving a name) while the check runs is a failure of this test."""
    import socket
    import direction
    m, report = _model_with_one_outline(tmp_path)
    m.directions['lp-municipal'][1]['message']['proofs'] = [URL]
    calls = []
    monkeypatch.setattr(socket, 'getaddrinfo', lambda *a, **k: calls.append(('getaddrinfo', a)) or (_ for _ in ()).throw(OSError('no network')))
    monkeypatch.setattr(socket.socket, 'connect', lambda *a, **k: calls.append(('connect', a)) or (_ for _ in ()).throw(OSError('no network')))
    direction.check(m, report)
    assert not calls and 'IA_DIRECTION_EXTERNAL_PROOF' in report.codes('warn'), (calls, report.codes())
    source = (SKILL / 'scripts/direction.py').read_text(encoding='utf-8')
    assert not re.search(r'^\s*(import|from)\s+(urllib\.request|http\.client|socket|requests|httpx|ssl)\b', source, re.M)


def test_a_url_proof_does_not_stop_a_shipped_deliverable_or_its_release(repo):
    """Unlike 「提案：…」, an external source is not held at the gate: the note is a warning and nothing more."""
    d = deck_outline()
    d['message']['proofs'] = ['prf-0002', URL]
    put(repo, d)
    code, out, _ = ship(repo)
    assert code != 2 and 'IA_DIRECTION_PROPOSAL_AT_SHIP' not in gate_codes(out), out
    code, out, _ = ship_cli(repo, 'release', '--root', str(repo), '--date', TODAY)
    row = next(r for r in out['releases'] if r['script'] == 'deck-smb')
    assert row['state'] != 'blocked' and row['hash'], row


# ---- which kind a proofs entry is: one place, one order ---------------------------------------------------------

@pytest.mark.parametrize('text,kind', [
    ('prf-0001', 'id'),
    ('seg-0001', 'id'),                                  # an id of another kind is still an id (the kind rule says it is wrong here)
    (PROPOSAL + '導入事例', 'proposal'),
    (PROPOSAL + 'https://example.org/x', 'proposal'),    # the mark wins
    ('docs/evidence/measure.md', 'path'),
    ('repo:docs/evidence/measure.md', 'path'),
    ('repo:https://example.org/x', 'path'),              # an explicit `repo:` is always a path, whatever follows
    ('repo:docs/a:b.md', 'path'),
    ('docs/http-notes.md', 'path'),                      # `http` inside a path is not a scheme
    ('http/readme.md', 'path'),
    ('httpd.md', 'path'),
    ('https.md', 'path'),
    ('docs/https://x', 'path'),                          # a colon after a slash is inside a path
    ('docs/evidence/study-1', 'path'),
    ('C:\\data\\x.csv', 'path'),                         # a drive letter is not a scheme (it fails as a path outside the repository)
    ('/etc/passwd', 'path'),
    ('../outside.md', 'path'),
    ('https://example.org/x', 'url'),
    ('HTTPS://example.org/x', 'url'),
    ('Https://example.org/x', 'url'),
    ('http://example.org/x', 'url'),
    ('HTTP://example.org/x', 'url'),
    ('ftp://example.org/x', 'url'),
    ('file:///etc/passwd', 'url'),
    ('javascript:alert(1)', 'url'),
    ('data:text/html,x', 'url'),
    ('mailto:someone', 'url'),
    ('REPO:docs/evidence/measure.md', 'url'),            # not the `repo:` prefix: refused as a scheme, with a hint
    ('docs:2026/x.md', 'url'),                           # a first segment with a colon reads as a scheme: write `repo:docs:2026/x.md`
    ('//example.org/x', 'url'),                          # scheme-relative
    ('  https://example.org/x  ', 'url'),                # kind is read after trimming; the spaces then fail the URL's form
])
def test_proof_kind_is_decided_in_one_place_and_in_one_order(text, kind):
    import direction
    assert direction.proof_kind(text) == kind


def test_a_path_that_holds_http_in_its_name_is_still_a_repo_path(tmp_path):
    base = write_directions(tmp_path, with_proofs('docs/evidence/http-notes.md', 'repo:docs/https/readme.md', 'prf-0001'))
    (tmp_path / 'docs/https').mkdir(parents=True)
    (tmp_path / 'docs/evidence/http-notes.md').write_text('x', encoding='utf-8')
    (tmp_path / 'docs/https/readme.md').write_text('x', encoding='utf-8')
    rc, report = run_check(tmp_path)
    assert rc == 0 and not external_warns(report), report['findings']
    assert entry(report, 'ia-directions')['targets']['external_urls'] == 0
    assert base.is_dir()


def test_repo_prefix_keeps_a_url_looking_path_a_path_and_it_fails_as_a_path(tmp_path):
    write_directions(tmp_path, with_proofs('repo:https://example.org/x'))
    rc, report = run_check(tmp_path)
    assert rc == 2 and 'IA_DIRECTION_PATH_MISSING' in codes(report)
    assert not {'IA_DIRECTION_URL_SCHEME', 'IA_DIRECTION_URL_FORM', 'IA_DIRECTION_EXTERNAL_PROOF'} & {f['code'] for f in report['findings']}


def test_a_url_is_only_a_proof_not_a_target_value_or_compare(tmp_path):
    for field in ('target', 'value', 'compare'):
        d = copy.deepcopy(DIRECTION)
        if field == 'target':
            d['target'] = URL
        elif field == 'value':
            d['message']['value'] = URL
        else:
            d['message']['compares'] = [URL]
        root = tmp_path / field
        root.mkdir()
        write_directions(root, d)
        rc, report = run_check(root)
        assert rc == 2 and 'IA_DIRECTION_REF_INVALID' in codes(report), (field, report['findings'])
        assert not external_warns(report)


# ---- the borrowed lists: units ---------------------------------------------------------------------------------

def make_types(path, files):
    path.mkdir(parents=True, exist_ok=True)
    for name, text in files.items():
        (path / name).write_text(text, encoding='utf-8')
    return path


MINI = ('# mini\n\n<!-- outline_check: min_actions=3 -->\n\n## 節\n\n| id | 節 | 役 | 省けるか |\n| --- | --- | --- | --- |\n'
        '| `a-top` | 最初 | 仮 | 省けない |\n| `b-mid` | 中ほど | 仮 | 省ける |\n')


def _types_module():
    import direction_types
    return direction_types


def test_types_reader_reads_names_and_sections_from_the_type_files(tmp_path):
    types = _types_module()
    d = make_types(tmp_path / 'types', {'mini.md': MINI, 'two.md': (
        '## 一つ目（`first`）\n\n| id | 節 |\n| --- | --- |\n| `f-1` | x |\n\n## 二つ目（`second`）\n\n| id | 節 |\n| --- | --- |\n| `s-1` | y |\n'
        '\n## 参考（`not-a-type`）\n\n- 表の無い見出し\n')})
    loaded = types.load(d)
    # a file is a type of its own name (its first table), as the route's JS reader takes it; a heading with a table is one too
    assert sorted(loaded) == ['first', 'mini', 'second', 'two']
    assert loaded['mini'] == ['a-top', 'b-mid'] and loaded['first'] == ['f-1'] and loaded['second'] == ['s-1']
    assert 'not-a-type' not in loaded


def test_types_reader_refuses_a_broken_table_and_a_missing_directory(tmp_path):
    types = _types_module()
    with pytest.raises(types.TypesError):
        types.load(tmp_path / 'absent')
    with pytest.raises(types.TypesError):
        types.load(make_types(tmp_path / 'a', {'x.md': '# x\n\n本文だけで表が無い\n'}))
    with pytest.raises(types.TypesError):
        types.load(make_types(tmp_path / 'b', {'x.md': '## s\n\n| id | 節 |\n| --- | --- |\n| `a` | 1 |\n| `a` | 2 |\n'}))
    with pytest.raises(types.TypesError):
        types.load(make_types(tmp_path / 'c', {'x.md': '## s\n\n| 名前 | 節 |\n| --- | --- |\n| `a` | 1 |\n'}))
    with pytest.raises(types.TypesError):
        types.load(make_types(tmp_path / 'd', {}))  # no type file at all is not "no types"


def _model_with_one_outline(root):
    import check as ia_check
    write_directions(root, DIRECTION)
    report = ia_check.Report('check', DATE)
    return ia_check.load(root, report), report


@pytest.mark.parametrize('case', sorted(UNIT_CASES))
def test_an_unreadable_types_source_fails_loudly_and_never_passes_the_type(tmp_path, case):
    import direction
    m, report = _model_with_one_outline(tmp_path)
    assert m.directions
    if case == 'types-dir-absent':
        types_dir = tmp_path / 'no-such-types'
    else:
        types_dir = make_types(tmp_path / 'types', {'lp.md': '# lp\n\n表が無い\n'})
    direction.check(m, report, types_dir=types_dir)
    fails = [f.code for f in report.findings if f.level == 'fail']
    assert fails.count('IA_DIRECTION_TYPES') == 1 and 'IA_DIRECTION_TYPE_UNKNOWN' not in fails, fails


def test_no_types_are_needed_when_there_is_no_outline(tmp_path):
    import check as ia_check
    import direction
    write_repo(tmp_path)
    report = ia_check.Report('check', DATE)
    m = ia_check.load(tmp_path, report)
    direction.check(m, report, types_dir=tmp_path / 'no-such-types')
    assert report.exit_code == 0 and not [f for f in report.findings if f.code.startswith('IA_DIRECTION')]


# ---- drift guards: what this check borrows from own-deliverable-route -----------------------------------------

NODE = shutil.which('node')


def _js_sections(types_dir, name):
    """The route reader's section ids, or None when it refuses (InputError)."""
    proc = subprocess.run([NODE, '--input-type=module', '-e',
                           'import {loadTypeSections} from "./outline_lib.mjs";'
                           f'const t = loadTypeSections({json.dumps(name)}, {json.dumps(str(types_dir))});'
                           'console.log(JSON.stringify(t.sections.map(s => s.id)));'],
                          capture_output=True, text=True, cwd=str(ROUTE / 'scripts'))
    return json.loads(proc.stdout) if proc.returncode == 0 else None


@pytest.mark.skipif(NODE is None, reason='node is not installed: the Python reader is not compared with the route\'s JS reader')
def test_the_python_types_reader_agrees_with_the_route_js_reader_on_every_type():
    types = _types_module()
    real = types.load(ROUTE / 'references/types')
    assert {'lp', 'flyer', 'poster'} <= set(real)
    for name, ids in real.items():
        assert _js_sections(ROUTE / 'references/types', name) == ids, name


@pytest.mark.skipif(NODE is None, reason='node is not installed: the Python reader is not compared with the route\'s JS reader')
def test_the_python_types_reader_and_the_route_js_reader_accept_and_refuse_the_same_files(tmp_path):
    """The route's own odd fixtures (a table with no id column, a file with no table, ...): one file at a time, both
    readers read it the same way or both refuse it."""
    types = _types_module()
    fixtures = sorted((ROUTE / 'scripts/tests/fixtures/types').glob('*.md'))
    assert len(fixtures) >= 3
    for fixture in fixtures:
        one = make_types(tmp_path / fixture.stem, {fixture.name: fixture.read_text(encoding='utf-8')})
        theirs = _js_sections(one, fixture.stem)
        try:
            mine = types.load(one).get(fixture.stem)
        except types.TypesError:
            mine = None
        assert mine == theirs, (fixture.name, mine, theirs)


def test_variant_axes_are_the_route_check_s_axes():
    import direction
    source = (ROUTE / 'scripts/outline_lib.mjs').read_text(encoding='utf-8')
    block = re.search(r'const AXIS_KEYS = \{(.*?)\n\};', source, re.S).group(1)
    words = set(re.findall(r"'([a-z.]+)'", ' '.join(re.findall(r'\[([^\]]*)\]', block))))
    assert words and set(direction.CHANGE_AXES) == words, (sorted(words), sorted(direction.CHANGE_AXES))


def test_section_operations_are_the_route_check_s_operations():
    import direction
    source = (ROUTE / 'scripts/outline_lib.mjs').read_text(encoding='utf-8')
    assert set(re.findall(r"name === '([a-z]+)'", source)) == set(direction.SECTION_OPS)


def test_the_route_template_is_covered_by_the_schema():
    """A key the template teaches must be one the schema accepts, or a repo that follows the template fails."""
    template = yaml.safe_load((ROUTE / 'assets/outline.template.yaml').read_text(encoding='utf-8'))
    schema = json.loads((SKILL / 'references/schema/direction.v1.schema.json').read_text(encoding='utf-8'))
    props = schema['properties']
    assert set(template) <= set(props), set(template) - set(props)
    for key in ('action', 'message', 'variant'):
        assert set(template[key]) <= set(props[key]['properties']), (key, set(template[key]) - set(props[key]['properties']))
    assert set(schema['required']) <= set(template)


def test_the_schema_accepts_a_proof_scope_and_rejects_a_malformed_one():
    """proof_scope (who, n, when, how per proof) is the route's key; an outline that carries it must not fail the placement check."""
    import jsonschema
    schema = json.loads((SKILL / 'references/schema/direction.v1.schema.json').read_text(encoding='utf-8'))
    sub = {'$defs': schema['$defs'], **schema['properties']['proof_scope']}
    ok = [{'ref': 'prf-1', 'who': '学生', 'n': '30', 'when': '2026-11', 'how': 'アンケート'}]
    jsonschema.validate(ok, sub)
    # a decision or definition is not a study: who decided, when, where it is recorded (kind decides which fields the route asks for)
    jsonschema.validate(ok + [{'ref': 'prf-2', 'kind': 'decision', 'who': '運営責任者', 'when': '2026-11-02', 'where': 'docs/decisions/001.md'}], sub)
    jsonschema.validate([{'ref': 'prf-1', 'kind': 'measurement', 'who': '学生'}], sub)
    for bad in ([{'who': '学生'}], ['prf-1'], [{'ref': 'prf-1', 'n': 30}], [{'ref': 'prf-1', 'kind': 'opinion'}], [{'ref': 'prf-1', 'kind': 'decision', 'where': 5}]):
        try:
            jsonschema.validate(bad, sub)
        except jsonschema.ValidationError:
            continue
        raise AssertionError(f'accepted a malformed proof_scope: {bad}')


def test_the_schema_accepts_the_regulated_decision_and_rejects_a_malformed_one():
    """regulated ({field, why}) is the route's key; an outline that carries it must not fail the placement check.
    Whether the id is on the closed list is the route's outline_check's (assets/regulated-fields.json); here only the shape."""
    import jsonschema
    schema = json.loads((SKILL / 'references/schema/direction.v1.schema.json').read_text(encoding='utf-8'))
    sub = {'$defs': schema['$defs'], **schema['properties']['regulated']}
    for ok in ({'field': 'none', 'why': 'どれにも当たらない'}, {'field': 'medical', 'why': '健康'}, {'field': ['medical', 'sensitive-data'], 'why': '健康状態を集める'}):
        jsonschema.validate(ok, sub)
    for bad in ({'field': 'medical'}, {'why': 'x'}, {'field': '', 'why': 'x'}, {'field': 'medical', 'why': 'x', 'extra': 'y'}, 'medical', {'field': [], 'why': 'x'}):
        try:
            jsonschema.validate(bad, sub)
        except jsonschema.ValidationError:
            continue
        raise AssertionError(f'accepted a malformed regulated: {bad}')


MEASUREMENT = {'hosts': ['tags.measure.example'], 'reason': 'タグマネージャーで計測する（オーナー決定）', 'consent': 'docs/evidence/measure.md'}


def test_an_outline_that_declares_measurement_hosts_passes_the_placement_check_and_a_malformed_one_fails(tmp_path):
    """measurement ({hosts, reason, consent}) is the route's key (outline_check's network check reads it). The placement check must not reject
    it as an unknown key; whether the consent place exists and whether the host is requested is the route's. Here only the shape,
    with the same host rule as own-design-author's measurement_hosts."""
    write_directions(tmp_path, {**copy.deepcopy(DIRECTION), 'measurement': MEASUREMENT})
    rc, report = run_check(tmp_path)
    assert rc != 2 and 'IA_SCHEMA' not in codes(report), report
    for n, bad in enumerate([
        {**MEASUREMENT, 'hosts': ['https://tags.measure.example']}, {**MEASUREMENT, 'hosts': ['*.measure.example']}, {**MEASUREMENT, 'hosts': []},
        {**MEASUREMENT, 'hosts': ['Tags.Measure.Example']}, {k: v for k, v in MEASUREMENT.items() if k != 'reason'},
        {k: v for k, v in MEASUREMENT.items() if k != 'consent'}, {**MEASUREMENT, 'vendor': 'x'}, {**MEASUREMENT, 'reason': '<理由>'},
    ]):
        root = tmp_path / f'bad{n}'
        root.mkdir()
        write_directions(root, {**copy.deepcopy(DIRECTION), 'measurement': bad})
        rc, report = run_check(root)
        assert rc == 2 and 'IA_SCHEMA' in codes(report), (bad, report)


def test_an_outline_that_records_a_raw_contact_reason_passes_the_placement_check(tmp_path):
    """raw_contact ({allowed: <reason>}) is the route's key (persuade-rules 5); the placement check must not reject it either."""
    write_directions(tmp_path, {**copy.deepcopy(DIRECTION), 'raw_contact': {'allowed': 'repo のガードが許している運営者の連絡先'}})
    rc, report = run_check(tmp_path)
    assert rc != 2 and 'IA_SCHEMA' not in codes(report), report


def test_an_outline_with_the_first_view_fields_passes_the_placement_check(tmp_path):
    """hero ({authority, offer, cta_microcopy, ad_keywords}), ad_traffic and trust_strip are the route's keys (lp: hero=required). The placement
    check sees only their shape; whether the ids resolve and the page matches is the route's outline_check (hero-fields and the page checks)."""
    hero = {'authority': 'prf-0001', 'offer': '対象外：特典は無い', 'cta_microcopy': ['duration', 'action-destination'], 'ad_keywords': ['介護 シフト']}
    write_directions(tmp_path, {**copy.deepcopy(DIRECTION), 'hero': hero, 'ad_traffic': 'listing', 'trust_strip': {'cue': 'prf-0002'}})
    rc, report = run_check(tmp_path)
    assert rc != 2 and 'IA_SCHEMA' not in codes(report), codes(report)


@pytest.mark.parametrize('bad', [
    {'hero': 'prf-0001'},                                                   # a string, not a mapping
    {'hero': {'authority': 'prf-0001', 'headline': 'x'}},                   # an unknown key inside hero
    {'hero': {'authority': ''}},                                            # an empty value
    {'hero': {'cta_microcopy': ['']}},                                      # a blank id in the list
    {'hero': {'cta_microcopy': {'a': 'b'}}},                                # neither an id nor a list
    {'hero': {'ad_keywords': [1]}},                                         # keywords are strings
    {'ad_traffic': ''},
    {'trust_strip': {'cue': 'prf-0002', 'extra': 'x'}},
    {'trust_strip': 'prf-0002'},
])
def test_the_schema_rejects_a_malformed_first_view_field(tmp_path, bad):
    write_directions(tmp_path, {**copy.deepcopy(DIRECTION), **bad})
    rc, report = run_check(tmp_path)
    assert rc == 2 and 'IA_SCHEMA' in codes(report), (bad, report)


def test_an_unknown_top_level_key_is_still_refused_after_the_first_view_keys_were_added(tmp_path):
    write_directions(tmp_path, {**copy.deepcopy(DIRECTION), 'headline_text': 'x'})
    rc, report = run_check(tmp_path)
    assert rc == 2 and 'IA_SCHEMA' in codes(report), report


def test_the_template_left_unfilled_fails_the_check(tmp_path):
    text = (ROUTE / 'assets/outline.template.yaml').read_text(encoding='utf-8').replace('id: <成果物の id。例：lp-university>', 'id: lp-template')
    base = write_directions(tmp_path)
    (base / DIR).mkdir(exist_ok=True)
    (base / DIR / 'lp-template.yaml').write_text(text, encoding='utf-8')
    rc, report = run_check(tmp_path)
    assert rc == 2 and 'IA_SCHEMA' in codes(report)


# ---- ship gate -------------------------------------------------------------------------------------------------

def deck_outline(**over):
    d = {**copy.deepcopy(DIRECTION), 'id': 'deck-smb', 'type': 'flyer', 'target': 'seg-0002',
         'message': {'id': 'msg-1', 'value': 'val-0002', 'proofs': ['prf-0002'], 'compares': ['alt-0003']},
         'sections': []}
    d.update(over)
    return d


def put(repo, d):
    if not layer_paths.path(repo, 'brand_core').exists():
        write_brand_core(repo)
    dump(base_dir(repo) / DIR / f'{d["id"]}.yaml', d)
    commit(repo, 'an outline')


def test_an_outline_without_proposals_does_not_stop_a_shipped_deliverable(repo):
    put(repo, deck_outline())
    code, out, _ = ship(repo)
    assert code == 0, out
    assert 'IA_DIRECTION_PROPOSAL_AT_SHIP' not in gate_codes(out)


@pytest.mark.parametrize('where', ['target', 'value', 'proof', 'compare'])
def test_an_outline_with_a_proposal_stops_the_shipped_deliverable_with_the_same_id(repo, where):
    d = deck_outline()
    if where == 'target':
        d['target'] = PROPOSAL + '中小企業の経営者'
    elif where == 'value':
        d['message']['value'] = PROPOSAL + '少人数で回る'
    elif where == 'proof':
        d['message']['proofs'] = ['prf-0002', PROPOSAL + '導入事例']
    else:
        d['message']['compares'] = [PROPOSAL + 'ほかの手段']
    put(repo, d)
    code, out, _ = ship_cli(repo, 'check', '--root', str(repo), '--date', TODAY)
    assert code == 1 and 'IA_DIRECTION_PROPOSAL' in [f['code'] for f in out['findings'] if f['level'] == 'warn'], out
    code, out, _ = ship(repo)
    assert code == 2 and 'IA_DIRECTION_PROPOSAL_AT_SHIP' in gate_codes(out), out
    assert any('deck-smb' in e and PROPOSAL in e for e in out['errors']), out['errors']


def test_such_an_outline_also_leaves_the_release_with_nothing_to_approve(repo):
    """Same as a script with a proposal: the release approval cannot be bound, so `release` reports it blocked (no hash
    for the owner to approve). Nothing here writes an approval."""
    before = layer_paths.path(repo, 'ledger').read_text(encoding='utf-8')
    d = deck_outline()
    d['message']['value'] = PROPOSAL + '少人数で回る'
    put(repo, d)
    code, out, _ = ship_cli(repo, 'release', '--root', str(repo), '--date', TODAY)
    row = next(r for r in out['releases'] if r['script'] == 'deck-smb')
    assert code == 1 and row['state'] == 'blocked' and row['hash'] is None
    assert any(PROPOSAL in p or 'outline' in p for p in row['problems']), row['problems']
    assert layer_paths.path(repo, 'ledger').read_text(encoding='utf-8') == before  # an approval was not written


def test_an_outline_with_a_proposal_does_not_stop_a_deliverable_that_is_not_shipped(repo):
    """The gate reaches the deliverable whose script has the outline's id on a shipping channel. A draft script
    (lp-municipal is on the draft web channel) and an id with no script are not stopped by it."""
    for oid in ('lp-municipal', 'lp-with-no-script'):
        d = deck_outline(id=oid)
        d['message']['value'] = PROPOSAL + '少人数で回る'
        put(repo, d)
    code, out, _ = ship(repo)
    assert code == 1 and 'IA_DIRECTION_PROPOSAL_AT_SHIP' not in gate_codes(out), out  # 1: the check still warns on each proposal


def test_a_failing_outline_stops_the_ship_gate_at_the_check_stage(repo):
    put(repo, deck_outline(type='zine'))
    code, out, _ = ship(repo)
    assert code == 2 and 'IA_DIRECTION_TYPE_UNKNOWN' in gate_codes(out), out
