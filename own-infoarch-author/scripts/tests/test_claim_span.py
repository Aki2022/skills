"""The span of a source that the model reads (claim_judge.select_span), and what it costs.

A real page needed ~381 uncached judgments, ~1,570 estimated input tokens each (99.6% of the per-run ceiling). Measured on a synthetic page
of the same shape: nearly all of it was claim judgments, each carrying the WHOLE cited source (up to the cap) three times over (one per
kind). The fix is to send the part of the source that the claim is about. The mechanical number and quote checks keep using the whole
text. All text here is invented.
"""
import json
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))

import claim_judge as cj  # noqa: E402
import judge  # noqa: E402


def dictionary(n=40, special=(23, '0.807160')):
    """A pretty-printed JSON dictionary where every entry looks alike (the same words), so only the numbers tell them apart."""
    entries = {}
    for i in range(n):
        value = special[1] if i == special[0] else f'0.{(i * 37) % 100:02d}{i:04d}'
        entries[f'item_{i:02d}'] = {'label': '指標の値', 'unit': '点', 'value': float(value), 'n': 100 + i, 'note': 'この値は集計期間の全体平均です。'}
    return json.dumps(entries, ensure_ascii=False, indent=2)


def test_a_short_source_is_sent_whole():
    assert cj.select_span('短い原文です。', '原文', 4000) == '短い原文です。'


def test_a_long_source_is_cut_to_the_cap():
    text = dictionary()
    assert len(text) > 3000
    assert len(cj.select_span(text, '指標の値は0.81です', 1200)) <= 1200


def test_the_part_that_holds_the_claims_number_is_kept_even_when_the_source_is_rounder():
    """The claim says 0.81, the source entry holds 0.807160: only the number tells this entry from the 39 alike ones."""
    text = dictionary()
    span = cj.select_span(text, '指標の値は0.81です', 1200)
    assert '0.80716' in span


def test_every_number_of_the_claim_pulls_in_its_part():
    text = dictionary(special=(5, '0.807160')).replace('"n": 130', '"n": 777')
    span = cj.select_span(text, '指標の値は0.81で、件数は777件です', 1200)
    assert '0.80716' in span and '777' in span


def test_a_claim_without_numbers_still_gets_the_part_that_shares_its_words():
    text = '\n'.join(f'## 項目{i}\n\n{"共通の説明が続きます。" * 12}\n' for i in range(30)) + '\n## 返金\n\n返金は購入から30日以内に申請できます。\n'
    assert '返金は購入から' in cj.select_span(text, '返金の申請ができます', 800)


def test_the_selection_is_in_source_order_and_marks_the_gaps():
    span = cj.select_span(dictionary(), '指標の値は0.81です', 1200)
    assert '…' in span and span.index('{') < span.rindex('}')


def test_a_claim_judgment_carries_the_selected_span_not_the_whole_source():
    text = dictionary()
    item = {'id': 'c', 'kind': 'claim', 'text': '指標の値は0.81です', 'sources': [{'ref': 'repo:docs/d.json', 'text': text}]}
    jl = judge._jl()
    cfg = {**cj.policy(), 'span_cap_chars': 1200}
    rows = [c for c, _ in cj.candidates([item], 's', jl, jl.load_policy(), cfg)]
    spans = {r['input']['context']['source']['span'] for r in rows}
    assert len(spans) == 1 and len(spans.pop()) <= 1200 and len(rows) == len(cj.CLAIM_KINDS)


def test_the_policy_cap_is_small_enough_that_a_whole_file_is_not_sent():
    """The cost lives in one value, execution-policy.json: raising it back silently re-inflates every page's budget."""
    assert cj.policy()['span_cap_chars'] <= 1500


def test_the_estimate_per_claim_judgment_falls_well_below_sending_the_whole_file():
    text = dictionary()
    item = {'id': 'c', 'kind': 'claim', 'text': '指標の値は0.81です', 'sources': [{'ref': 'repo:docs/d.json', 'text': text}]}
    jl = judge._jl()
    pol, base = jl.load_policy(), cj.policy()

    def per_judgment(cap):
        rows = [c for c, _ in cj.candidates([item], 's', jl, pol, {**base, 'span_cap_chars': cap})]
        return cj._estimate(rows, base) / len(rows)
    whole, trimmed = per_judgment(10**6), per_judgment(cj.policy()['span_cap_chars'])
    assert trimmed <= 0.5 * whole, (whole, trimmed)
