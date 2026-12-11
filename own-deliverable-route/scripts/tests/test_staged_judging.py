"""Staged review, the LLM stage narrowed: from round 2 on, only the sections that changed may yield new findings.

Observed (one real LP run, generic description): 7 LLM judging rounds. Every edit made the whole page stale; rounds 2-4 found nothing new
in the text that had not changed, because the judges were told "check the fixes, and look for new findings too". `stalled` compared counts,
so a round that fixed one finding and raised another read as stuck. These tests pin the replacement rules. All fixtures are invented.
"""
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, node, mod_eval  # noqa: E402
from test_round5_judge_settings import Case, PAGE_HTML, answer, brief, KIT  # noqa: E402

LIB = 'judging_lib.mjs'
HERO = '小さな店の在庫確認が早くなります。'
PROBLEM_FINDING = {'kind': 'unclear-section', 'section': 'problem', 'note': '何の話か分からない'}
HERO_FINDING = {'kind': 'unclear-section', 'section': 'hero', 'note': '何の話か分からない'}
PROOF_FINDING = {'kind': 'unclear-section', 'section': 'proof', 'note': '何の話か分からない'}


def hashes(html):
    return mod_eval(LIB, f'M.sectionHashes({json.dumps(html, ensure_ascii=False)})')


def write_hashes(case, html=PAGE_HTML):
    (case.pack / 'section-hashes.json').write_text(json.dumps(hashes(html), ensure_ascii=False), encoding='utf-8')


def round_(tmp_path, name, html=PAGE_HTML, findings=(), ruling='upheld', prev=None, scorers=('tg',), verdicts=None):
    """One judging round on a fresh Case whose pack carries the section hashes of `html`. Returns (case, decision, decision path)."""
    c = Case(tmp_path / name)
    write_hashes(c, html)
    c.full(findings_by_role={r: list(findings) for r in scorers})
    extra = ['--prev', prev] if prev else []
    vf = tmp_path / f'{name}-vf'
    rc, so, se = c.candidates(vf, *extra)
    assert rc == 0, so + se
    cands = json.loads((vf / 'vf-1' / 'candidates.json').read_text(encoding='utf-8'))['candidates'] if (vf / 'vf-1' / 'candidates.json').exists() else []
    if cands:
        answer(c, vf, [{'id': x['id'], 'ruling': (verdicts or {}).get(x['section'], ruling), 'rule': 'not-this', 'reason': 'r'} for x in cands])
    out = tmp_path / f'{name}.json'
    rc, d, text = c.decide_with(vf if cands else None, '--out', out, *extra)
    assert d is not None, text
    return c, d, out


# ---- what changed ----

def test_section_hashes_are_stable_under_whitespace_and_move_only_with_the_section_that_changed():
    a = hashes(PAGE_HTML)
    spaced = hashes(PAGE_HTML.replace('><', '>\n  <'))
    assert a['sections'].keys() == {'hero', 'problem', 'proof'} and {k: v['sha'] for k, v in a['sections'].items()} == {k: v['sha'] for k, v in spaced['sections'].items()} and a['shell'] == spaced['shell']
    b = hashes(PAGE_HTML.replace(HERO, '小さな店の在庫確認が毎日の習慣になります。'))
    moved = [k for k in a['sections'] if a['sections'][k]['sha'] != b['sections'][k]['sha']]
    assert moved == ['hero'] and a['shell'] == b['shell']
    assert HERO.replace('。', '') in a['sections']['hero']['text']


def test_a_change_outside_the_sections_moves_the_shell_so_every_section_counts_as_changed():
    a = hashes(PAGE_HTML)
    b = hashes(PAGE_HTML.replace('<title>t</title>', '<title>t</title><style>body{color:red}</style>'))
    assert a['shell'] != b['shell'] and all(a['sections'][k]['sha'] == b['sections'][k]['sha'] for k in a['sections'])


def test_the_decision_records_the_round_and_the_hashes_a_next_round_compares_with(tmp_path):
    c, d, _ = round_(tmp_path, 'r1')
    assert d['round'] == 1 and d['section_hashes']['sections'].keys() == {'hero', 'problem', 'proof'} and d['suppressed_findings'] == []
    assert d['changed_sections'] is None


def test_from_round_2_a_new_finding_in_an_unchanged_section_is_not_raised(tmp_path):
    _, d1, p1 = round_(tmp_path, 'r1')
    edited = PAGE_HTML.replace('無料で試せます。', '無料で 14 日間試せます。')            # only `proof` changed
    _, d2, _ = round_(tmp_path, 'r2', html=edited, findings=[PROBLEM_FINDING, PROOF_FINDING], prev=str(p1))
    assert d2['round'] == 2 and d2['changed_sections'] == ['proof']
    assert [f['section'] for f in d2['confirmed_findings']] == ['proof']
    sup = d2['suppressed_findings']
    assert [(s['section'], s['why']) for s in sup] == [('problem', 'new-in-unchanged-section')]


def test_an_unfixed_confirmed_finding_may_be_raised_again_in_an_unchanged_section(tmp_path):
    _, d1, p1 = round_(tmp_path, 'r1', findings=[PROBLEM_FINDING])
    assert [f['section'] for f in d1['confirmed_findings']] == ['problem']
    _, d2, _ = round_(tmp_path, 'r2', findings=[PROBLEM_FINDING], prev=str(p1))
    assert [f['section'] for f in d2['confirmed_findings']] == ['problem'] and d2['suppressed_findings'] == []


def test_a_refuted_finding_is_not_raised_again_on_the_text_it_was_refuted_on(tmp_path):
    _, d1, p1 = round_(tmp_path, 'r1', findings=[HERO_FINDING], ruling='refuted')
    assert d1['confirmed_findings'] == [] and [r['section'] for r in d1['refuted_records']] == ['hero']
    _, d2, p2 = round_(tmp_path, 'r2', html=PAGE_HTML.replace('無料で試せます。', '無料で 14 日間試せます。'), findings=[HERO_FINDING], prev=str(p1))
    assert d2['counts']['candidates'] == 0 and [s['why'] for s in d2['suppressed_findings']] == ['previously-refuted']
    assert [r['section'] for r in d2['refuted_records']] == ['hero'], 'the record is carried to the next round'


def test_a_refuted_finding_may_be_raised_again_once_its_section_changed(tmp_path):
    _, d1, p1 = round_(tmp_path, 'r1', findings=[HERO_FINDING], ruling='refuted')
    _, d2, _ = round_(tmp_path, 'r2', html=PAGE_HTML.replace(HERO, '小さな店の在庫確認が毎日の習慣になります。'), findings=[HERO_FINDING], prev=str(p1))
    assert d2['counts']['candidates'] == 1 and d2['suppressed_findings'] == [] and d2['refuted_records'] == [] or d2['counts']['refuted'] == 1


# ---- stalled means no confirmed finding was resolved ----

def visual(image):
    return {'kind': 'visual-breakage', 'image': image, 'note': '切れている'}


def test_a_round_that_fixes_one_and_raises_two_is_not_stalled(tmp_path):
    prev = tmp_path / 'p.json'
    prev.write_text(json.dumps({'round': 1, 'confirmed_findings': [{'kind': 'visual-breakage', 'image': 'pc-01.png'}, {'kind': 'visual-breakage', 'image': 'gone.png'}]}), encoding='utf-8')
    c = Case(tmp_path / 'c')
    c.full(findings_by_role={'ad': [visual('pc-01.png'), visual('pc-02.png'), visual('sp-01.png')]})
    rc, d, out = c.decide_with(None, '--prev', prev)
    vs = d['vs_previous']
    assert (vs['confirmed_before'], vs['confirmed_now'], vs['resolved'], vs['new'], vs['remaining']) == (2, 3, 1, 2, 1) and vs['stalled'] is False, out


def test_a_round_that_resolves_nothing_is_stalled_even_if_it_raises_nothing_new(tmp_path):
    prev = tmp_path / 'p.json'
    prev.write_text(json.dumps({'round': 1, 'confirmed_findings': [{'kind': 'visual-breakage', 'image': 'pc-01.png'}]}), encoding='utf-8')
    c = Case(tmp_path / 'c')
    c.full(findings_by_role={'ad': [visual('pc-01.png')]})
    assert c.decide_with(None, '--prev', prev)[1]['vs_previous']['stalled'] is True


# ---- the 3-round cap ----

def test_the_third_round_that_is_not_ready_goes_to_the_owner(tmp_path):
    prev = tmp_path / 'p.json'
    prev.write_text(json.dumps({'round': 2, 'confirmed_findings': [{'kind': 'visual-breakage', 'image': 'pc-01.png'}]}), encoding='utf-8')
    c = Case(tmp_path / 'c')
    c.full(findings_by_role={'ad': [visual('pc-01.png')]})
    d = c.decide_with(None, '--prev', prev)[1]
    assert d['round'] == 3 and d['escalate'] == 'owner' and any('オーナー' in r for r in d['reasons'])
    early = tmp_path / 'e.json'
    early.write_text(json.dumps({'round': 1, 'confirmed_findings': []}), encoding='utf-8')
    c2 = Case(tmp_path / 'c2')
    c2.full(findings_by_role={'ad': [visual('pc-01.png')]})
    assert 'escalate' not in c2.decide_with(None, '--prev', early)[1]


def test_no_fourth_round_is_briefed(tmp_path):
    c = Case(tmp_path / 'c')
    write_hashes(c)
    prev = tmp_path / 'p.json'
    prev.write_text(json.dumps({'round': 3, 'verdict': 'not-ready', 'section_hashes': hashes(PAGE_HTML), 'confirmed_findings': []}), encoding='utf-8')
    rc, so, se = brief(c, tmp_path / 'b', '--prev', prev)
    assert rc == 2 and 'オーナー' in se


# ---- the batch rule: before the next round every confirmed finding is fixed or recorded ----

def prior(tmp_path, findings, html=PAGE_HTML, rnd=1):
    p = tmp_path / 'prior.json'
    p.write_text(json.dumps({'round': rnd, 'verdict': 'not-ready', 'section_hashes': hashes(html), 'confirmed_findings': findings}, ensure_ascii=False), encoding='utf-8')
    return p


def test_a_round_is_not_briefed_while_a_confirmed_finding_is_neither_fixed_nor_recorded(tmp_path):
    c = Case(tmp_path / 'c')
    write_hashes(c)                                                       # nothing changed since the prior round
    rc, so, se = brief(c, tmp_path / 'b', '--prev', prior(tmp_path, [PROBLEM_FINDING]))
    assert rc == 2 and 'problem' in se and '直すか' in se


def test_a_finding_whose_section_changed_counts_as_fixed(tmp_path):
    c = Case(tmp_path / 'c')
    write_hashes(c, PAGE_HTML.replace('無料で試せます。', '無料で 14 日間試せます。'))
    assert brief(c, tmp_path / 'b', '--prev', prior(tmp_path, [PROBLEM_FINDING, PROOF_FINDING]))[0] == 2      # proof changed, problem did not
    c2 = Case(tmp_path / 'c2')
    write_hashes(c2, PAGE_HTML.replace('無料で試せます。', '無料で 14 日間試せます。'))
    assert brief(c2, tmp_path / 'b2', '--prev', prior(tmp_path, [PROOF_FINDING]))[0] == 0


def test_a_recorded_reason_releases_a_finding_and_a_missing_reason_does_not(tmp_path):
    c = Case(tmp_path / 'c')
    write_hashes(c)
    key = mod_eval(LIB, f'M.findingKey({json.dumps(PROBLEM_FINDING)})')
    rec = tmp_path / 'finding-dispositions.json'
    rec.write_text(json.dumps({'schema': 1, 'dispositions': [{'key': key, 'state': 'accepted', 'reason': ' '}]}), encoding='utf-8')
    assert brief(c, tmp_path / 'b', '--prev', prior(tmp_path, [PROBLEM_FINDING]), '--dispositions', rec)[0] == 2
    rec.write_text(json.dumps({'schema': 1, 'dispositions': [{'key': key, 'state': 'accepted', 'reason': '対象の読み手には通じる語と、オーナーが判断した'}]}), encoding='utf-8')
    assert brief(c, tmp_path / 'b2', '--prev', prior(tmp_path, [PROBLEM_FINDING]), '--dispositions', rec)[0] == 0


def test_a_recorded_finding_does_not_block_the_next_decision(tmp_path):
    _, d1, p1 = round_(tmp_path, 'r1', findings=[PROBLEM_FINDING])
    key = mod_eval(LIB, f'M.findingKey({json.dumps(PROBLEM_FINDING)})')
    rec = tmp_path / 'finding-dispositions.json'
    rec.write_text(json.dumps({'schema': 1, 'dispositions': [{'key': key, 'state': 'accepted', 'reason': 'オーナーが判断した'}]}), encoding='utf-8')
    c = Case(tmp_path / 'r2')
    write_hashes(c)
    c.full(findings_by_role={'tg': [PROBLEM_FINDING]})
    vf = tmp_path / 'r2-vf'
    assert c.candidates(vf, '--prev', str(p1))[0] == 0
    cands = json.loads((vf / 'vf-1' / 'candidates.json').read_text(encoding='utf-8'))['candidates']
    answer(c, vf, [{'id': x['id'], 'ruling': 'upheld', 'rule': 'x', 'reason': 'r'} for x in cands])
    rc, d, out = c.decide_with(vf, '--prev', str(p1), '--dispositions', rec)
    assert d['confirmed_findings'] == [] and [f['section'] for f in d['dispositioned_findings']] == ['problem'] and rc == 0, out


# ---- what the judges are told ----

def test_round_2_tells_the_judges_which_sections_changed_and_drops_the_old_instruction(tmp_path):
    c = Case(tmp_path / 'c')
    write_hashes(c, PAGE_HTML.replace('無料で試せます。', '無料で 14 日間試せます。'))
    rc, so, se = brief(c, tmp_path / 'b', '--prev', prior(tmp_path, [PROOF_FINDING]))
    assert rc == 0, se
    for role in ('tg', 'mk', 'ad', 'r1'):
        text = (tmp_path / 'b' / f'{role}-1' / 'prompt.md').read_text(encoding='utf-8')
        assert '変わった節' in text and 'proof' in text and '新しい所見も探す' not in text, role
    assert '直ったかを見る' in (tmp_path / 'b' / 'tg-1' / 'prompt.md').read_text(encoding='utf-8')


def test_round_1_has_no_changed_sections_note(tmp_path):
    c = Case(tmp_path / 'c')
    assert brief(c, tmp_path / 'b')[0] == 0
    assert '変わった節' not in (tmp_path / 'b' / 'tg-1' / 'prompt.md').read_text(encoding='utf-8')


def test_decide_gives_every_confirmed_finding_the_key_a_disposition_is_written_against(tmp_path):
    _, d, _ = round_(tmp_path, 'r1', findings=[PROBLEM_FINDING])
    f = d['confirmed_findings'][0]
    assert f['key'] == mod_eval(LIB, f'M.findingKey({json.dumps(PROBLEM_FINDING)})')


def test_a_change_outside_the_sections_makes_every_section_count_as_changed(tmp_path):
    _, d1, p1 = round_(tmp_path, 'r1')
    edited = PAGE_HTML.replace('<title>t</title>', '<title>t</title><style>body{font-size:18px}</style>')      # head only: no section text moved
    _, d2, _ = round_(tmp_path, 'r2', html=edited, findings=[PROBLEM_FINDING], prev=str(p1))
    assert sorted(d2['changed_sections']) == ['hero', 'problem', 'proof']
    assert [f['section'] for f in d2['confirmed_findings']] == ['problem'] and d2['suppressed_findings'] == []
