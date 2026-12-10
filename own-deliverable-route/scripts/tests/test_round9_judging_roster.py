"""judging_kit.mjs, round 9: a missing judge reply is never dropped silently, and the advisory notes are counted.

Observed (a real run, generic description): one judge wrote its reply to a different path than the one it was given. `decide` read only the
expected folder, so a role was aggregated from fewer scorings and nothing said so. Each round also produced 17-24 advisory notes that do not
count toward the verdict, and nobody read them.

The roster (roles x scorings) is fixed when `brief` makes the folders (briefing/roster.json). `decide` reports every expected reply that is
missing by role and slot, marks the role `incomplete`, and lists reply-shaped JSON found elsewhere under the round's working directory as
`misplaced` (reported, never used). All fixtures are invented and generic.
"""
import json
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, SKILL, node  # noqa: F401,E402
from test_round4_judging_trust import Run, ROLES  # noqa: F401,E402
from test_round5_judge_settings import Case, brief  # noqa: F401,E402

KIT = SCRIPTS / 'judging_kit.mjs'


def standard_roster(base, runs=2):
    """The roster brief writes for judges.json with `runs` scorings per role."""
    expected = [{'id': f'{r}-{n}', 'role': r, 'slot': n, 'file': f'{r}-{n}.json'} for r in ROLES for n in range(1, runs + 1)]
    (Path(base) / 'roster.json').write_text(json.dumps({'schema': 1, 'expected': expected}), encoding='utf-8')
    return expected


def missing_of(d):
    return sorted((m['role'], m['slot']) for m in d['roster']['missing'])


# ================================================================ 1. a missing reply is reported by role and slot

def test_a_reply_missing_from_the_answers_folder_is_named_by_role_and_slot_and_the_role_is_incomplete(tmp_path):
    run = Run(tmp_path / 'run').full()
    (run.dir / 'mk-2.json').unlink()
    rc, d, text = run.decide()
    assert rc == 1 and d['verdict'] == 'incomplete', text
    assert d['roster']['recorded'] is True and missing_of(d) == [('mk', 2)], d['roster']
    assert d['roster']['missing'][0]['file'] == 'mk-2.json'
    assert 'mk' in d['roster']['incomplete_roles']
    assert any('mk' in r and '2' in r and 'mk-2.json' in r for r in d['reasons']), d['reasons']
    assert '返事が足りない' in d['label'], d['label']


def test_a_role_with_a_third_expected_reply_missing_is_incomplete_even_though_two_valid_scorings_exist(tmp_path):
    """The silent case: two valid scorings meet the minimum, so the old count said `ready` while one expected reply never arrived."""
    run = Run(tmp_path / 'run').full()
    expected = standard_roster(run.base)
    expected.append({'id': 'mk-3', 'role': 'mk', 'slot': 3, 'file': 'mk-3.json'})
    (run.base / 'roster.json').write_text(json.dumps({'schema': 1, 'expected': expected}), encoding='utf-8')
    rc, d, text = run.decide()
    assert d['verdict'] == 'incomplete' and rc == 1, text
    assert missing_of(d) == [('mk', 3)]


def test_a_complete_roster_reports_nothing_missing_and_is_ready(tmp_path):
    run = Run(tmp_path / 'run').full()
    rc, d, text = run.decide()
    assert rc == 0 and d['verdict'] == 'ready', text
    assert d['roster'] == {**d['roster'], 'recorded': True, 'missing': [], 'misplaced': [], 'unexpected': [], 'wrong_role': [], 'incomplete_roles': []}
    assert d['roster']['expected'] == 8 and d['roster']['present'] == 8


def test_a_missing_reply_is_reported_even_when_a_confirmed_finding_decides_the_verdict(tmp_path):
    """not-ready must not hide the gap: the report still names the slot."""
    from test_round4_judging_trust import overclaim
    run = Run(tmp_path / 'run').full(findings_by_role={'mk': [overclaim()]})
    (run.dir / 'tg-1.json').unlink()
    vf = run.verified()
    rc, d, text = run.decide('--verify', vf)
    assert d['verdict'] == 'not-ready', text
    assert missing_of(d) == [('tg', 1)] and '返事が足りない' in d['label'], d['label']


def test_without_a_roster_the_run_is_never_ready_and_says_the_roster_is_not_recorded(tmp_path):
    run = Run(tmp_path / 'run').full()
    (run.base / 'roster.json').unlink()
    rc, d, text = run.decide()
    assert rc == 1 and d['verdict'] != 'ready', text
    assert d['roster']['recorded'] is False
    assert any('roster' in r for r in d['reasons']), d['reasons']


# ================================================================ 2. a reply written somewhere else is misplaced, never used

def test_a_reply_written_to_another_path_is_reported_misplaced_and_not_counted(tmp_path):
    run = Run(tmp_path / 'run').full()
    stray = run.base / 'ad-2' / 'reply.json'                      # the judge wrote into its own work folder instead of answers/
    stray.parent.mkdir(parents=True)
    shutil.move(run.dir / 'ad-2.json', stray)
    rc, d, text = run.decide()
    assert rc == 1 and d['verdict'] == 'incomplete', text
    assert missing_of(d) == [('ad', 2)]
    assert [(m['role'], m['path']) for m in d['roster']['misplaced']] == [('ad', 'ad-2/reply.json')], d['roster']['misplaced']
    assert d['roster']['misplaced'][0]['may_fill'] == 'ad-2.json'
    assert d['roster']['incomplete_roles'] == ['ad']
    assert d['roles']['ad']['valid_scorings'] == 1, 'the stray reply must not be counted'
    assert any('misplaced' in r or '別の場所' in r for r in d['reasons']), d['reasons']


def test_a_misplaced_copy_of_a_reply_that_is_also_in_place_is_reported_but_changes_no_count(tmp_path):
    run = Run(tmp_path / 'run').full()
    stray = run.base / 'old' / 'mk-1.json'
    stray.parent.mkdir()
    shutil.copy(run.dir / 'mk-1.json', stray)
    rc, d, text = run.decide()
    assert d['verdict'] == 'ready' and rc == 0, text
    assert [m['path'] for m in d['roster']['misplaced']] == ['old/mk-1.json']
    assert d['roles']['mk']['valid_scorings'] == 2


def test_json_that_is_not_reply_shaped_is_not_reported_as_misplaced(tmp_path):
    run = Run(tmp_path / 'run').full()
    (run.base / 'jobs.json').write_text(json.dumps([{'id': 'ad-1', 'role': 'ad', 'answer': 'x'}]), encoding='utf-8')
    (run.base / 'ad-1').mkdir()
    (run.base / 'ad-1' / 'schema.json').write_text(json.dumps({'type': 'object', 'properties': {'role': {'type': 'string'}}}), encoding='utf-8')
    (run.base / 'ad-1' / 'notes.json').write_text('not json at all', encoding='utf-8')
    rc, d, text = run.decide()
    assert d['roster']['misplaced'] == [] and d['verdict'] == 'ready', text


def test_a_file_in_the_answers_folder_that_the_roster_does_not_expect_is_listed_and_not_counted(tmp_path):
    run = Run(tmp_path / 'run').full()
    (run.dir / 'ad-3.json').write_text((run.dir / 'ad-1.json').read_text(encoding='utf-8'), encoding='utf-8')
    rc, d, text = run.decide()
    assert d['roster']['unexpected'] == ['ad-3.json'], d['roster']
    assert d['roles']['ad']['valid_scorings'] == 2, 'an unexpected file is never aggregated'


def test_a_reply_whose_role_does_not_match_its_slot_is_wrong_role_and_the_slot_stays_missing(tmp_path):
    run = Run(tmp_path / 'run').full()
    doc = json.loads((run.dir / 'mk-2.json').read_text(encoding='utf-8'))
    doc['role'] = 'tg'                                                          # a tg reply under the mk-2 name
    (run.dir / 'mk-2.json').write_text(json.dumps(doc), encoding='utf-8')
    rc, d, text = run.decide()
    assert d['verdict'] == 'incomplete', text
    assert missing_of(d) == [('mk', 2)] and d['roster']['wrong_role'] == [{'file': 'mk-2.json', 'expected_role': 'mk', 'role': 'tg'}], d['roster']


def test_workdir_overrides_where_misplaced_replies_are_searched(tmp_path):
    run = Run(tmp_path / 'run').full()
    elsewhere = tmp_path / 'elsewhere'
    elsewhere.mkdir()
    shutil.move(run.dir / 'r1-1.json', elsewhere / 'r1.json')
    rc, d, text = run.decide()
    assert d['roster']['misplaced'] == [], 'the default search root is the folder that holds answers/'
    rc, d, text = run.decide('--workdir', elsewhere)
    assert [m['path'] for m in d['roster']['misplaced']] == ['r1.json'], text


# ================================================================ 3. brief fixes the roster and states the one path

def test_brief_writes_the_roster_next_to_jobs_and_it_matches_the_jobs(tmp_path):
    c = Case(tmp_path / 'c')
    out = tmp_path / 'brief'
    rc, so, se = brief(c, out)
    assert rc == 0, so + se
    roster = json.loads((out / 'roster.json').read_text(encoding='utf-8'))
    jobs = json.loads((out / 'jobs.json').read_text(encoding='utf-8'))
    assert roster['schema'] == 1 and len(roster['expected']) == len(jobs) == 8
    assert sorted(e['id'] for e in roster['expected']) == sorted(j['id'] for j in jobs)
    for e in roster['expected']:
        job = next(j for j in jobs if j['id'] == e['id'])
        assert job['answer'].endswith(f"/answers/{e['file']}") and e['file'] == f"{e['role']}-{e['slot']}.json"


def test_each_hand_out_folder_and_prompt_state_the_one_exact_answer_path(tmp_path):
    c = Case(tmp_path / 'c')
    out = tmp_path / 'brief'
    rc, so, se = brief(c, out)
    assert rc == 0, so + se
    for j in json.loads((out / 'jobs.json').read_text(encoding='utf-8')):
        prompt = Path(j['prompt']).read_text(encoding='utf-8')
        marker = Path(j['folder']) / 'answer-path.txt'
        assert marker.read_text(encoding='utf-8').strip() == j['answer'], j['id']
        assert prompt.count(j['answer']) >= 1 and '書かない' in prompt, j['id']
        assert f"`{j['answer']}`" in prompt
        assert Path(j['answer']).parent.name == 'answers'


def test_decide_reads_the_roster_brief_wrote_when_the_answers_are_in_place(tmp_path):
    c = Case(tmp_path / 'c')
    out = tmp_path / 'brief'
    rc, so, se = brief(c, out)
    assert rc == 0, so + se
    # the fixture's replies live in c.dir; move them where brief said they go, and decide on that folder
    for f in list(c.dir.glob('*.json')):
        f.unlink()
    c2 = Case(tmp_path / 'c2').full()
    for f in c2.dir.glob('*.json'):
        shutil.copy(f, out / 'answers' / f.name)
    rc, so, se = node(KIT, 'decide', out / 'answers', '--pack', c2.pack, '--repo', c2.repo)
    d = json.loads(so)
    assert d['roster']['recorded'] is True and d['roster']['missing'] == [], se
    (out / 'answers' / 'tg-2.json').unlink()
    rc, so, se = node(KIT, 'decide', out / 'answers', '--pack', c2.pack, '--repo', c2.repo)
    d = json.loads(so)
    assert missing_of(d) == [('tg', 2)], so


def test_verify_names_a_missing_reply_before_any_money_is_spent_on_the_verifier(tmp_path):
    run = Run(tmp_path / 'run').full()
    (run.dir / 'ad-1.json').unlink()
    rc, so, se = node(KIT, 'verify', run.pack, run.dir)
    assert rc == 1 and 'MISSING' in so and 'ad-1.json' in so, so + se


# ================================================================ 4. advisory notes are grouped and counted

def adv(kind='other', quote=None, source=None, section=None, note='メモ'):
    d = {'kind': kind, 'note': note}
    if quote:
        d['quote'] = quote
    if source:
        d['source'] = source
    if section:
        d['section'] = section
    return d


def test_advisories_are_grouped_and_counted_by_kind_and_place(tmp_path):
    run = Run(tmp_path / 'run')
    notes = [adv('proof-gap', quote='導入した店舗では確認時間が半分以下になりました', section='proof'),
             adv('proof-gap', quote='無料で試せます', section='proof'),
             adv('proof-gap', quote='見本 画面の例です', section='hero'),
             adv('unread-source', source='p-002', note='読めない'),
             adv('other', note='全体への覚え書き')]
    for role in ROLES:
        for _ in range(2):
            run.judge(role, extra={'advisories': notes if role == 'mk' else []})
    rc, d, text = run.decide()
    s = d['advisory_summary']
    assert s['total'] == 5 and s['by_kind'] == {'proof-gap': 3, 'unread-source': 1, 'other': 1}, s
    groups = {(g['kind'], g['where']): g['count'] for g in s['groups']}
    assert groups == {('proof-gap', 'proof'): 2, ('proof-gap', 'hero'): 1, ('unread-source', 'p-002'): 1, ('other', '(場所なし)'): 1}, groups
    assert 'proof-gap 3' in text and '覚え書き 5 件' in text, 'the result line says how many notes to read'
    assert len(d['advisories']) == 5, 'the full list stays'
    assert rc == 0 and d['verdict'] == 'ready', 'advisories never change the verdict'


def test_no_advisories_gives_an_empty_summary(tmp_path):
    rc, d, text = Run(tmp_path / 'run').full().decide()
    assert d['advisory_summary'] == {'total': 0, 'by_kind': {}, 'groups': []}
    assert '覚え書き' not in text.split('結果:')[-1]


def test_the_coordinator_step_says_to_read_the_advisory_notes_before_the_next_round():
    text = (SKILL / 'references' / 'judging.md').read_text(encoding='utf-8')
    assert 'advisory_summary' in text and '次の巡の前' in text
