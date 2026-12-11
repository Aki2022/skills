"""Mechanical number check of the Jev stage (claim_judge.mechanical): the union of cited sources, and rounding.

Both came from a first run on a real page, and both were wrong blocks:
- a sentence cites several sources and a number lives only in the second one, yet it was flagged against the first;
- the page shows 0.81 and 0.89 where the source holds 0.807160 and 0.888123.
No model is asked here. All text and numbers are invented.
"""
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))

import claim_judge as cj  # noqa: E402

SCOPE = 'lp-demo'


def src(text, ref='docs/a.md'):
    return {'ref': ref, 'text': text}


def item(text, *sources, iid='c-1', kind='sentence'):
    return {'id': iid, 'kind': kind, 'text': text, 'sources': list(sources)}


def number_flags(*items):
    return [f for f in cj.mechanical(list(items), SCOPE) if f['code'] == 'number-not-in-source']


# ---- 1. a number passes if ANY cited source holds it ----

def test_a_number_that_only_the_second_source_holds_passes():
    it = item('14日間は無料で、月額は980円です。', src('試用期間は 14 日間です。', 'prf-0003'), src('{"price": 980}', 'repo:docs/dictionary/product.json'))
    assert number_flags(it) == []


def test_each_number_may_come_from_a_different_source():
    it = item('14日間は無料で、月額は980円、定員は50名です。', src('14 日間', 'a'), src('980 円', 'b'), src('50 名', 'c'))
    assert number_flags(it) == []


def test_a_number_in_no_source_is_one_finding_that_lists_every_source_checked():
    it = item('30日間は無料で試せます。', src('14 日間', 'prf-0003'), src('{"price": 980}', 'repo:docs/dictionary/product.json'), src('7 日', 'docs/c.md'))
    flags = number_flags(it)
    assert len(flags) == 1, 'one finding per sentence, not one per cited source'
    f = flags[0]
    assert f['numbers'] == ['30'] and f['refs'] == ['prf-0003', 'repo:docs/dictionary/product.json', 'docs/c.md']
    assert all(ref in f['message'] for ref in f['refs'])


def test_only_the_numbers_no_source_holds_are_reported():
    it = item('14日間は無料、月額は980円、定員は50名です。', src('14 日間', 'a'), src('980 円', 'b'))
    assert number_flags(it)[0]['numbers'] == ['50']


def test_a_single_source_keeps_the_id_and_hash_recorded_dispositions_are_bound_to():
    """Dispositions are keyed by flag id and bound to a hash: a single-source flag must not change either."""
    it = item('30日間は無料で試せます。', src('14 日間', 'docs/a.md'))
    f = number_flags(it)[0]
    assert f['id'] == f'mech:number-not-in-source:{SCOPE}/c-1/{cj._sha("docs/a.md")[:8]}'
    assert f['bound_sha256'] == cj._sha(['30日間は無料で試せます。', 'docs/a.md', '14 日間'])


def test_the_hash_of_a_union_finding_changes_when_any_cited_source_changes():
    a, b = src('14 日間', 'a'), src('980 円', 'b')
    before = number_flags(item('30日間は無料です。', a, b))[0]['bound_sha256']
    after = number_flags(item('30日間は無料です。', a, src('980 円 と 7 日', 'b')))[0]['bound_sha256']
    assert before != after


def test_the_id_of_a_union_finding_does_not_depend_on_the_order_the_sources_are_cited_in():
    a, b = src('14 日間', 'a'), src('980 円', 'b')
    one, two = number_flags(item('30日間は無料です。', a, b))[0], number_flags(item('30日間は無料です。', b, a))[0]
    assert one['id'] == two['id'] and one['bound_sha256'] == two['bound_sha256']


def test_an_unresolved_source_is_still_its_own_finding_and_does_not_hide_the_numbers():
    it = item('30日間は無料です。', src('14 日間', 'a'), {'ref': 'b', 'text': None, 'unresolved': '読めない'})
    codes = sorted(f['code'] for f in cj.mechanical([it], SCOPE))
    assert codes == ['number-not-in-source', 'span-unresolved']


# ---- 2. rounding: the page's own precision, nothing looser ----

@pytest.mark.parametrize('page,source', [
    ('0.81', '0.807160'), ('0.96', '0.961121'), ('0.89', '0.888123'),    # the report's own numbers
    ('0.8', '0.807160'), ('1.0', '1.04'), ('3.14', '3.14159'),
    ('0.13', '0.125'),                                                   # a tie rounds half up
    ('0.5', '0.50'), ('72', '72.0'),                                     # the same value written with other trailing zeros
])
def test_a_page_number_that_a_source_number_rounds_to_passes(page, source):
    assert number_flags(item(f'値は{page}です。', src(f'値 {source}'))) == []


@pytest.mark.parametrize('page,source,why', [
    ('0.82', '0.8149', 'rounds to 0.81'),
    ('0.80', '0.7949', 'rounds to 0.79'),
    ('0.81', '0.8049', 'rounds to 0.80'),
    ('0.96', '0.9549', 'rounds to 0.95'),
    ('0.12', '0.125', 'half up, not half even'),
    ('72', '72.4', 'an integer is exact'),
    ('73', '72.6', 'an integer is exact'),
    ('1', '0.96', 'an integer is exact'),
    ('0.807', '0.81', 'the page claims more digits than the source has'),
    ('0.810', '0.81', 'the page claims more digits than the source has'),
    ('0.8149', '0.81', 'the page claims more digits than the source has'),
    ('0.50', '0.5', 'the page claims more digits than the source has'),
    ('81', '0.81', 'a different number, not a rounding'),
])
def test_a_near_miss_is_still_flagged(page, source, why):
    flags = number_flags(item(f'値は{page}です。', src(f'値 {source}')))
    assert [f['numbers'] for f in flags] == [[page]], why


def test_the_report_page_passes_as_a_whole():
    it = item('スコアは 0.81〜0.96 で、平均は 0.89 です。', src('{"min": 0.807160, "max": 0.961121, "mean": 0.888123}', 'repo:docs/dictionary/score.json'))
    assert number_flags(it) == []


def test_numbers_still_match_across_width_and_thousands_separators():
    assert number_flags(item('年額１２０００円で使えます', src('年額 12,000 円です。'))) == []
    assert number_flags(item('年額12,000円で使えます', src('年額 １２０００ 円です。'))) == []


def test_rounding_does_not_loosen_the_union_a_number_still_needs_a_source_that_rounds_to_it():
    it = item('スコアは0.82です。', src('0.8149', 'a'), src('0.8101', 'b'))
    assert [f['numbers'] for f in number_flags(it)] == [['0.82']]
