"""judging_kit.mjs: a judge launched with a one-line reference to prompt.md must prove it read that exact file.

Observed (a real run, generic description): the kit said to hand each judge `prompt.md` "as it is" (pasted whole), and a coordinator
launched each judge with one line ("read <folder>/prompt.md and follow it exactly") to avoid mis-copying 7-9 KB. The one-line launch is
the better form, but nothing showed that the judge read the file. `brief` now records the sha256 of every prompt.md it writes
(jobs.json and roster.json), and the judge writes that sha256 in `echo.prompt_sha256`; `decide` and `verify` refuse a reply whose value
is missing or differs. A roster or jobs file written before this (no recorded value) has nothing to compare and is not checked.
All fixtures are invented and generic."""
import hashlib
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, SKILL, node  # noqa: F401,E402
from test_round4_judging_trust import Run, ROLES  # noqa: F401,E402
from test_round5_judge_settings import Case, answer, brief, UPHELD  # noqa: F401,E402
from test_round5_judge_settings import candidates_ready  # noqa: F401,E402

KIT = SCRIPTS / 'judging_kit.mjs'
POLICY = json.loads((SKILL / 'assets' / 'judging-policy.json').read_text(encoding='utf-8'))


def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def briefed(tmp_path):
    c = Case(tmp_path / 'c')
    out = tmp_path / 'brief'
    rc, so, se = brief(c, out)
    assert rc == 0, so + se
    return c, out, json.loads((out / 'jobs.json').read_text(encoding='utf-8')), json.loads((out / 'roster.json').read_text(encoding='utf-8'))


def reply(run, role, name, prompt_sha=None, **echo):
    """One judge reply for the run's folder, as `Run.judge` writes it, plus the echo's prompt hash when given."""
    doc = run.judge(role, name=name)
    if prompt_sha is not None:
        doc['echo']['prompt_sha256'] = prompt_sha
    doc['echo'].update(echo)
    (run.dir / name).write_text(json.dumps(doc, ensure_ascii=False), encoding='utf-8')
    return doc


def voids(d):
    """Every void reply of the run, as [{file, reason}] (the report keeps them per role)."""
    return sorted((v for r in d['roles'].values() for v in r.get('void_scorings', [])), key=lambda v: v['file'])


def with_hashes(run, hashes):
    """Record an expected prompt hash per file in the run's roster, as brief writes it."""
    path = run.base / 'roster.json'
    doc = json.loads(path.read_text(encoding='utf-8'))
    for e in doc['expected']:
        if e['file'] in hashes:
            e['prompt_sha256'] = hashes[e['file']]
    path.write_text(json.dumps(doc), encoding='utf-8')


# ---- what brief records and says ----

def test_brief_records_the_sha256_of_every_prompt_it_writes_in_jobs_and_roster(tmp_path):
    c, out, jobs, roster = briefed(tmp_path)
    assert len(jobs) == len(roster['expected']) == 8
    for job in jobs:
        assert job['prompt_sha256'] == sha(job['prompt']), 'the recorded value is the hash of the file as written'
        assert next(e for e in roster['expected'] if e['id'] == job['id'])['prompt_sha256'] == job['prompt_sha256']
    assert len({j['prompt_sha256'] for j in jobs}) == len(jobs), 'each prompt names its own folder and answer path, so no two are the same'


def test_each_job_carries_the_exact_one_line_launch_text_from_the_policy(tmp_path):
    c, out, jobs, roster = briefed(tmp_path)
    template = POLICY['launch']['template']
    for job in jobs:
        assert job['launch'] == template.replace('{{folder}}', job['folder'])
        assert '\n' not in job['launch'] and f"{job['folder']}/prompt.md" in job['launch'] and 'echo.prompt_sha256' in job['launch']


def test_the_prompt_and_the_schema_tell_the_judge_to_echo_the_hash(tmp_path):
    c, out, jobs, roster = briefed(tmp_path)
    for job in jobs:
        assert 'echo.prompt_sha256' in Path(job['prompt']).read_text(encoding='utf-8')
        schema = json.loads((Path(job['folder']) / 'schema.json').read_text(encoding='utf-8'))
        assert 'prompt_sha256' in schema['properties']['echo']['properties']


def test_candidates_records_the_verifiers_prompt_hash_and_launch_text(tmp_path):
    c, vf = candidates_ready(tmp_path)
    jobs = json.loads((vf / 'jobs.json').read_text(encoding='utf-8'))
    assert jobs[0]['prompt_sha256'] == sha(jobs[0]['prompt']) and 'echo.prompt_sha256' in jobs[0]['launch']


# ---- the collection step ----

def two_of_each(run, hashes_ok=True):
    """Two replies per role. Returns {file: its expected hash}."""
    expected = {}
    for role in ROLES:
        for n in (1, 2):
            name = f'{role}-{n}.json'
            expected[name] = hashlib.sha256(name.encode()).hexdigest()
            reply(run, role, name, prompt_sha=expected[name] if hashes_ok else None)
    with_hashes(run, expected)
    return expected


def test_replies_that_echo_the_recorded_hash_are_counted(tmp_path):
    run = Run(tmp_path / 'run')
    two_of_each(run)
    rc, d, text = run.decide()
    assert d['verdict'] == 'ready' and not voids(d), text


def test_a_reply_without_the_hash_is_void_and_the_role_is_short_of_scorings(tmp_path):
    run = Run(tmp_path / 'run')
    expected = two_of_each(run)
    doc = json.loads((run.dir / 'mk-1.json').read_text(encoding='utf-8'))
    del doc['echo']['prompt_sha256']
    (run.dir / 'mk-1.json').write_text(json.dumps(doc), encoding='utf-8')
    rc, d, text = run.decide()
    assert [v['file'] for v in voids(d)] == ['mk-1.json'] and 'prompt_sha256' in voids(d)[0]['reason'], text
    assert d['verdict'] != 'ready', text


def test_a_reply_with_another_prompts_hash_is_void(tmp_path):
    run = Run(tmp_path / 'run')
    expected = two_of_each(run)
    doc = json.loads((run.dir / 'tg-2.json').read_text(encoding='utf-8'))
    doc['echo']['prompt_sha256'] = expected['tg-1.json']
    (run.dir / 'tg-2.json').write_text(json.dumps(doc), encoding='utf-8')
    rc, d, text = run.decide()
    assert [v['file'] for v in voids(d)] == ['tg-2.json'] and '違う' in voids(d)[0]['reason'], text


def test_the_hash_is_read_without_regard_to_case_or_surrounding_space(tmp_path):
    run = Run(tmp_path / 'run')
    expected = two_of_each(run)
    doc = json.loads((run.dir / 'ad-1.json').read_text(encoding='utf-8'))
    doc['echo']['prompt_sha256'] = '  ' + expected['ad-1.json'].upper() + '\n'
    (run.dir / 'ad-1.json').write_text(json.dumps(doc), encoding='utf-8')
    rc, d, text = run.decide()
    assert not voids(d), text


def test_a_roster_without_recorded_hashes_is_not_checked(tmp_path):
    run = Run(tmp_path / 'run').full()
    rc, d, text = run.decide()
    assert d['verdict'] == 'ready' and not voids(d), text


def test_verify_names_a_reply_that_did_not_read_the_recorded_prompt(tmp_path):
    run = Run(tmp_path / 'run')
    two_of_each(run, hashes_ok=False)
    rc, out, err = node(KIT, 'verify', run.pack, run.dir)
    assert rc == 1 and 'VOID' in out and 'prompt_sha256' in out, out + err


def test_a_verifier_reply_must_echo_the_hash_of_the_prompt_it_was_given(tmp_path):
    c, vf = candidates_ready(tmp_path)
    expected = json.loads((vf / 'jobs.json').read_text(encoding='utf-8'))[0]['prompt_sha256']
    d = vf / 'answers'
    d.mkdir(parents=True, exist_ok=True)

    def write(echo):
        (d / 'vf-1.json').write_text(json.dumps({'role': 'vf', 'echo': {'nonce': c.key['vf']['nonce'], **echo}, 'rulings': [UPHELD]}), encoding='utf-8')
        return c.decide_with(vf)

    rc, data, text = write({})
    assert 'prompt_sha256' in text and data['verdict'] != 'ready', 'a verifier reply without the hash is not counted'
    rc, data, text = write({'prompt_sha256': '0' * 64})
    assert '違う' in text and data['verdict'] != 'ready'
    rc, data, text = write({'prompt_sha256': expected})
    assert 'prompt_sha256' not in text, text
