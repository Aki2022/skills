"""The outline's `measurement.hosts` and the validation.json row's `measurement_hosts` must be the same set (nothing keeps them equal by hand).

Observed (a real product run, generic description): the hosts a page's tag loads from were written twice, once in the outline
(`ux/infoarch/directions/<id>.yaml`, read by the route's checks and the build-time render) and once in the validation.json row of the
URL that renders it (read by the pre-push render). Both lists were kept equal by hand and nothing compared them: a host added to
one side was a tag call the other side did not know (an undeclared request that fails only at the other time, or a declared host
the build never stubbed).

Decision: validation.json keeps its list (the pre-push render stays self-contained and does not read the outline), and this check
compares the two. The outline is the page's declaration (it also carries the reason and the consent place), so an outline with no
`measurement` declares no hosts: a row that lists hosts then differs from it. The pairing is the one the page inventory already
holds: the outline's id is its script's id; the script's HTML outputs are `pages.covered` keys; their URL envs name the `urls[]` rows.
Hosts are invented (`*.example` is reserved); nothing here reaches the network.
"""
import copy
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_check import codes  # noqa: E402
from test_direction import DIRECTION, MEASUREMENT, run_check, write_directions  # noqa: E402
import layer_paths  # noqa: E402  (own-design-author's layer rule: where each layer lives)

SKILL = Path(__file__).resolve().parents[2]
ROUTE = SKILL.parent / 'own-deliverable-route'
A, B, C = 'tags.measure.example', 'cdn.measure.example', 'extra.measure.example'
PAGE = 'site/index.html'  # the fixture script's HTML output (test_check.OUTLINE)


def outline(*hosts, **extra):
    return {**copy.deepcopy(DIRECTION), 'measurement': {**MEASUREMENT, 'hosts': list(hosts)}, **extra} if hosts else copy.deepcopy(DIRECTION)


def validation(root, *rows, covered=None):
    path = layer_paths.path(root, 'validation')
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps({'pages': {'sources': ['site/**/*.html'], 'covered': {PAGE: ['html', 'DESIGN_WEB_URL']} if covered is None else covered,
                                          'excluded': {}}, 'urls': list(rows)}), encoding='utf-8')


def row(*hosts, env='DESIGN_WEB_URL'):
    return {'env': env, 'profile': 'lp', **({'measurement_hosts': list(hosts)} if hosts else {})}


def findings(report, code):
    return [f for f in report['findings'] if f['code'] == code]


def sync(root, o, *rows, **kw):
    write_directions(root, o)
    validation(root, *rows, **kw)
    return run_check(root)


# ---------------------------------------------------------------- green: the same set, in any order, or none on both sides

def test_the_same_hosts_on_both_sides_are_quiet_in_any_order(tmp_path):
    rc, report = sync(tmp_path, outline(A, B), row(B, A))
    assert not [f for f in report['findings'] if f['code'].startswith('IA_MEASUREMENT_HOSTS')], report['findings']


def test_no_declaration_on_either_side_is_quiet(tmp_path):
    rc, report = sync(tmp_path, outline(), row())
    assert not [f for f in report['findings'] if f['code'].startswith('IA_MEASUREMENT_HOSTS')], report['findings']


# ---------------------------------------------------------------- red: a host on one side only, and a malformed host on both

def test_a_host_only_in_the_outline_fails_and_names_it(tmp_path):
    rc, report = sync(tmp_path, outline(A, B), row(A))
    drift = findings(report, 'IA_MEASUREMENT_HOSTS_DRIFT')
    assert rc == 2 and len(drift) == 1 and drift[0]['level'] == 'fail', report['findings']
    text = drift[0]['message']
    assert f'outline のみ: {B}' in text and 'validation.json のみ: (なし)' in text and 'DESIGN_WEB_URL' in text, text


def test_a_host_only_in_validation_json_fails_and_names_it(tmp_path):
    rc, report = sync(tmp_path, outline(A), row(A, C))
    drift = findings(report, 'IA_MEASUREMENT_HOSTS_DRIFT')
    assert rc == 2 and len(drift) == 1, report['findings']
    assert f'validation.json のみ: {C}' in drift[0]['message'] and 'outline のみ: (なし)' in drift[0]['message'], drift[0]['message']


def test_a_row_that_lists_hosts_when_the_outline_declares_none_fails(tmp_path):
    """No `measurement` on the outline means it declares no hosts (and no reason or consent): a row that lists some differs."""
    rc, report = sync(tmp_path, outline(), row(A))
    drift = findings(report, 'IA_MEASUREMENT_HOSTS_DRIFT')
    assert rc == 2 and len(drift) == 1 and f'validation.json のみ: {A}' in drift[0]['message'], report['findings']
    assert 'measurement' in drift[0]['message'], 'the message says where the declaration (with its reason and consent) is written'


def test_an_outline_that_declares_hosts_when_the_row_lists_none_fails(tmp_path):
    rc, report = sync(tmp_path, outline(A), row())
    drift = findings(report, 'IA_MEASUREMENT_HOSTS_DRIFT')
    assert rc == 2 and len(drift) == 1 and f'outline のみ: {A}' in drift[0]['message'], report['findings']


@pytest.mark.parametrize('bad', ['Tags.Measure.Example', 'https://tags.measure.example', '*.measure.example', 'tags.measure.example:443'])
def test_a_malformed_host_present_on_both_sides_fails_it_is_not_equal_and_fine(tmp_path, bad):
    """The sets are equal, so a bare comparison would pass: each side is held to the host rule first."""
    write_directions(tmp_path, {**copy.deepcopy(DIRECTION), 'measurement': {**MEASUREMENT, 'hosts': [bad]}})
    validation(tmp_path, row(bad))
    rc, report = run_check(tmp_path)
    malformed = findings(report, 'IA_MEASUREMENT_HOSTS_MALFORMED')
    assert rc == 2 and malformed and bad in malformed[0]['message'] and 'urls[0]' in malformed[0]['message'], report['findings']
    assert 'IA_SCHEMA' in codes(report), 'the outline side of the same host is the schema pattern: both sides refuse it'
    assert not findings(report, 'IA_MEASUREMENT_HOSTS_DRIFT'), 'a malformed list is not compared'


def test_a_malformed_row_host_fails_even_with_no_outline_declaration_to_pair_it_with(tmp_path):
    write_directions(tmp_path, outline())
    validation(tmp_path, row('Tags.Measure.Example'), covered={})
    rc, report = run_check(tmp_path)
    assert rc == 2 and findings(report, 'IA_MEASUREMENT_HOSTS_MALFORMED'), report['findings']


# ---------------------------------------------------------------- the pairing (what is compared with what)

def test_every_row_that_renders_the_page_is_compared_not_only_the_first(tmp_path):
    covered = {PAGE: ['html', 'DESIGN_WEB_URL', 'DESIGN_WEB_OTHER_URL']}
    rc, report = sync(tmp_path, outline(A), row(A), row(A, B, env='DESIGN_WEB_OTHER_URL'), covered=covered)
    drift = findings(report, 'IA_MEASUREMENT_HOSTS_DRIFT')
    assert len(drift) == 1 and 'DESIGN_WEB_OTHER_URL' in drift[0]['message'] and B in drift[0]['message'], report['findings']


def test_a_row_of_another_page_is_not_compared_with_this_outline(tmp_path):
    covered = {PAGE: ['html', 'DESIGN_WEB_URL'], 'site/other.html': ['html', 'DESIGN_OTHER_URL']}
    rc, report = sync(tmp_path, outline(A), row(A), row(C, env='DESIGN_OTHER_URL'), covered=covered)
    assert not findings(report, 'IA_MEASUREMENT_HOSTS_DRIFT'), report['findings']
    assert [f['message'] for f in findings(report, 'IA_MEASUREMENT_HOSTS_ROW_UNPAIRED')] and 'DESIGN_OTHER_URL' in findings(report, 'IA_MEASUREMENT_HOSTS_ROW_UNPAIRED')[0]['message']


def test_an_outline_with_hosts_that_no_row_renders_warns_that_nothing_compares_them(tmp_path):
    rc, report = sync(tmp_path, outline(A), row(), covered={PAGE: ['html']})
    warn = findings(report, 'IA_MEASUREMENT_HOSTS_NO_ROW')
    assert len(warn) == 1 and warn[0]['level'] == 'warn' and not findings(report, 'IA_MEASUREMENT_HOSTS_DRIFT'), report['findings']


def test_a_row_with_hosts_that_no_outline_pairs_warns(tmp_path):
    write_directions(tmp_path, outline())
    validation(tmp_path, row(A), covered={})
    rc, report = run_check(tmp_path)
    unpaired = findings(report, 'IA_MEASUREMENT_HOSTS_ROW_UNPAIRED')
    assert len(unpaired) == 1 and unpaired[0]['level'] == 'warn' and 'DESIGN_WEB_URL' in unpaired[0]['message'], report['findings']


def test_a_repository_without_validation_json_compares_nothing(tmp_path):
    write_directions(tmp_path, outline(A))
    rc, report = run_check(tmp_path)
    assert not [f for f in report['findings'] if f['code'].startswith('IA_MEASUREMENT_HOSTS')], report['findings']


# ---------------------------------------------------------------- the docs say what the code does

def test_the_docs_no_longer_say_the_two_lists_are_matched_by_hand():
    text = (ROUTE / 'references/outline-check.md').read_text(encoding='utf-8')
    assert '機械で突き合わせていない' not in text, 'the outline-check reference still says nothing compares the two host lists'
    assert 'IA_MEASUREMENT_HOSTS_DRIFT' in text and 'urls[]' in text
    validation_doc = (SKILL.parent / 'own-design-author/references/web-validation.md').read_text(encoding='utf-8')
    assert '`urls[]`の行' in validation_doc and 'IA_MEASUREMENT_HOSTS_DRIFT' in validation_doc
