"""The rubric scores the first view's persuasion parts: one concrete sourced authority cue, offer clarity, the line next to the button,
the picture not overloaded, and the match with the words the reader arrived with. The anchors are checkable from the page, not adjectives."""
import json
import re
from pathlib import Path

SKILL = Path(__file__).resolve().parents[2]
RUBRIC = (SKILL / 'references' / 'rubric.md').read_text(encoding='utf-8')
POLICY = json.loads((SKILL / 'assets' / 'judging-policy.json').read_text(encoding='utf-8'))


def row(item):
    for line in RUBRIC.splitlines():
        cells = [c.strip() for c in line.strip().strip('|').split('|')]
        if len(cells) == 7 and cells[0] == item:
            return cells
    raise AssertionError(f'{item} has no row in rubric.md')


def test_the_target_reader_judge_scores_a_seventh_item_for_the_first_view_help():
    assert POLICY['roles']['tg']['items'][-1] == 'T7'
    cells = row('T7')
    assert len(cells) == 7 and len(set(cells[2:])) == 5


def test_t7_anchors_name_each_part_the_owner_asked_to_score():
    text = ' '.join(row('T7')[1:])
    for part in ('権威', '特典', 'ボタンの隣', '広告', '出所', '1 つ'):
        assert part in text, part


def test_t7_does_not_demand_an_offer_that_does_not_exist():
    """The offer is in the hero only if there is one; a page without an offer must be able to reach 4."""
    four = row('T7')[6]
    assert '特典が無' in four or '特典は無' in four, four


def test_t7_does_not_reward_a_made_up_cue():
    zero_one = ' '.join(row('T7')[2:4])
    assert '抽象' in zero_one


def test_a2_scores_a_picture_loaded_with_text_numbers_and_logos_below_the_top():
    a2 = row('A2')
    assert '文字' in ' '.join(a2[2:5]) and '絵' in a2[4], a2
    assert re.search(r'ロゴ', ' '.join(a2[2:])), a2


def test_the_target_reader_prompt_cites_every_item_it_must_score():
    prompt = (SKILL / 'assets' / 'judge-prompts' / 'tg.md').read_text(encoding='utf-8')
    assert 'T1〜T7' in prompt and 'T1〜T6' not in prompt


def test_the_ad_judge_still_sees_only_the_picture_items():
    assert POLICY['roles']['ad']['items'] == ['A1', 'A2', 'A3', 'A4', 'A5', 'A6']


def test_the_rubric_says_message_match_has_a_mechanical_twin_and_the_judge_scores_the_reading():
    """The page's own words for the keywords are checked by outline_check (message-match); the judge scores whether the first view speaks in the words of someone who arrived from an ad or a recommendation."""
    assert 'message-match' in RUBRIC or 'キーワード' in RUBRIC
