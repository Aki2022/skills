"""Second-round holes in the page checks (placeholder content only; no real product or person).

- number-repeat: the doc says "3 or more sections fail"; the constant now says it the same way (FAIL_AT_SECTIONS = 3).
- dead actions: an in-page anchor that loops back to the section it sits in, or lands on a section with no form, no outbound link
  and no input, is dead even when no sentence promises a destination. A promised event (an online talk, a confirmation mail) that
  the outline does not ground in `action-destination` is counted as a shipping blocker.
"""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import (LABEL, SCRIPTS, failed, mod_eval, outline_yaml, pw_dir, run_check, sections_html, work)  # noqa: F401
FACTSMINI = 'factsmini'


def pure(expr):
    return mod_eval('page_checks.mjs', expr)


# ---------------------------------------------------------------- 7: one name, one meaning for "fail at three sections"

def test_the_constant_and_the_doc_say_the_same_thing():
    assert pure('M.FAIL_AT_SECTIONS') == 3
    assert pure('M.MAX_SECTIONS_PER_FACT') is None  # the old name ("more than two") is gone, not kept beside the new one
    doc = (SCRIPTS.parent / 'references' / 'outline-check.md').read_text(encoding='utf-8')
    assert 'FAIL_AT_SECTIONS' in doc and '3 節以上' in doc
    assert 'MAX_SECTIONS_PER_FACT' not in doc
    check = (SCRIPTS / 'outline_check.mjs').read_text(encoding='utf-8')
    assert 'MAX_SECTIONS_PER_FACT' not in check


def test_a_number_fails_at_three_sections_and_passes_at_two():
    two = [{'id': 'a', 'text': '30日'}, {'id': 'b', 'text': '30日'}, {'id': 'c', 'text': '仮'}]
    three = two + [{'id': 'd', 'text': '30日'}]
    assert pure(f'M.repeatedFacts({json.dumps(two)})') == []
    assert [r['fact'] for r in pure(f'M.repeatedFacts({json.dumps(three)})')] == ['30日']


# ---------------------------------------------------------------- 3: dead actions

def act(href, **kw):
    base = {'section': 'a-top', 'tag': 'a', 'href': href, 'label': LABEL, 'context': '', 'targetHasForm': False,
            'targetExists': True, 'targetContainsAction': False, 'targetHasOutbound': False}
    base.update(kw)
    return base


def dead(actions):
    return pure(f'M.deadActions({json.dumps(actions)})')


def test_an_anchor_to_the_section_it_sits_in_is_dead():
    out = dead([act('#a-top', targetContainsAction=True, targetHasForm=True)])  # even a section with a form: the button points at itself
    assert [d['reason'] for d in out] == ['self-loop']


def test_an_anchor_to_a_section_with_no_form_no_link_no_input_is_dead():
    out = dead([act('#cta')])
    assert [d['reason'] for d in out] == ['empty-target']


def test_an_anchor_to_nothing_is_dead():
    assert [d['reason'] for d in dead([act('#nope', targetExists=False)])] == ['missing-target']


def test_anchors_that_land_on_a_form_or_an_outbound_link_are_alive():
    alive = [act('#apply', targetHasForm=True), act('#mail', targetHasOutbound=True), act('https://example.invalid/x'),
             act('#', section=None), act('#cta', section=None),            # the header is not in a section
             act('#cta', tag='button')]                                      # JS wiring cannot be seen
    assert dead(alive) == []


def test_the_old_promise_rule_still_counts_unwired_anchors():
    out = dead([act('#', context='押すと、申し込みフォームが開きます'), act('#', context='資料を見る')])
    assert [d['reason'] for d in out] == ['promise-unwired']


def test_self_loop_page_is_counted_as_a_blocker_in_the_ledger(pw_dir, work):
    # every action button points at the list that contains it (a self-loop) or at a final block that holds only the same button
    html = sections_html({'a-top': '<p>仮</p>', 'b-mid': '<p>仮</p>', 'c-more': '<p>仮</p>', 'd-end': '<p>仮</p>'}, actions=False)
    for sid in ('a-top', 'b-mid', 'c-more', 'd-end'):
        html = html.replace(f'<section data-section="{sid}"><h2>見出し {sid}</h2>', f'<section data-section="{sid}" id="{sid}"><h2>見出し {sid}</h2><a href="#{sid}" data-action="act-1">{LABEL}</a>')
    rc, d, out = run_check(pw_dir, work, html)
    assert rc == 0, out
    assert d['blockers']['dead_action'] == 4 and {x['reason'] for x in d['dead_actions']} == {'self-loop'}


def test_buttons_to_the_form_section_are_not_dead(pw_dir, work):
    html = sections_html({'a-top': '<p>仮</p>', 'b-mid': '<p>仮</p>', 'c-more': '<p>仮</p>', 'd-end': '<form id="apply"><input name="x"></form>'}, actions=False)
    for sid in ('a-top', 'b-mid', 'c-more'):
        html = html.replace(f'<section data-section="{sid}"><h2>見出し {sid}</h2>', f'<section data-section="{sid}"><h2>見出し {sid}</h2><a href="#apply" data-action="act-1">{LABEL}</a>')
    html = html.replace('<form id="apply">', f'<a href="#apply" data-action="act-1">{LABEL}</a><form id="apply">')
    rc, d, out = run_check(pw_dir, work, html)
    assert d['blockers']['dead_action'] == 0, out


# ---------------------------------------------------------------- 3b: a promised event with no grounded fact

PROMISES = ['オンラインで30分ほどご説明します', 'お申し込み後、メールで確認します', '2営業日以内にご連絡します', 'we will email you the details']


def test_event_promises_are_found_near_the_action_and_ordinary_copy_is_not():
    actions = [act('https://example.invalid/x', context=p) for p in PROMISES] + [act('https://example.invalid/x', context='資料を見る。数分で読めます')]
    out = pure(f'M.ungroundedPromises({json.dumps(actions)}, false)')
    assert len(out) == 4, out


def test_a_grounded_destination_covers_the_promise():
    assert pure(f'M.ungroundedPromises({json.dumps([act("#", context=PROMISES[0])])}, true)') == []


def promise_page(text):
    return sections_html({'a-top': f'<p>{text}</p>', 'b-mid': '<p>仮</p>', 'c-more': '<p>仮</p>', 'd-end': '<p>仮</p>'})


FACTS_ALL = 'facts:\n  cost-after-trial: docs/a.md\n  duration: docs/b.md\n  stop: 対象外：試行なし\n'


def test_an_ungrounded_event_promise_is_a_blocker_not_a_failure(pw_dir, work):
    outline = outline_yaml(type_=FACTSMINI, extra=FACTS_ALL + '  action-destination: 提案：どこへつなぐか\n')
    # factsmini decides cost/duration/stop only; the destination fact is read from the outline's facts when present
    rc, d, out = run_check(pw_dir, work, promise_page(PROMISES[0]), outline=outline)
    assert rc == 0, out
    assert d['blockers']['ungrounded_promise'] == 1 and d['ungrounded_promises'][0]['section'] == 'a-top'
    assert '約束' in out


def test_the_same_promise_with_a_grounded_destination_is_not_counted(pw_dir, work):
    outline = outline_yaml(type_=FACTSMINI, extra=FACTS_ALL + '  action-destination: docs/destination.md\n')
    rc, d, out = run_check(pw_dir, work, promise_page(PROMISES[0]), outline=outline)
    assert rc == 0, out
    assert d['blockers']['ungrounded_promise'] == 0
