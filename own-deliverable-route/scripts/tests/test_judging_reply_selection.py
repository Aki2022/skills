"""judging_kit.mjs: only a judge's output is read as one, and a real output with a bad role is never skipped.

Observed (a real run, generic description): `candidates` was pointed at the briefing folder, which also holds the kit's own files
(`jobs.json`, `roster.json`, `candidates-key.json`). Every JSON in the folder was read as a judge output, so the kit's files drew
"role is none of ad, mk, tg, r1" on every run: noise that teaches a coordinator to ignore the warnings that matter.

A file is read as a reply when its name is a reply's (`<role>-<n>.json`), it is a slot of the roster, or its content has a reply's fields
(role, echo, scores, findings...). The kit's files are none of these. A file that looks like a reply and has a bad role still warns.
All fixtures are invented and generic."""
import json
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, SKILL, node  # noqa: F401,E402
from test_round4_judging_trust import Run, ROLES  # noqa: F401,E402

KIT = SCRIPTS / 'judging_kit.mjs'
ROLE_WARNING = 'のどれでもない'


def kit_files(folder):
    """The files brief and candidates write next to the replies (shapes as written by judging_brief.mjs)."""
    folder = Path(folder)
    (folder / 'jobs.json').write_text(json.dumps([{'id': 'ad-1', 'role': 'ad', 'model': 'sonnet', 'answer': 'answers/ad-1.json'}]), encoding='utf-8')
    (folder / 'roster.json').write_text(json.dumps({'schema': 1, 'expected': [{'id': 'ad-1', 'role': 'ad', 'slot': 1, 'file': 'ad-1.json'}]}), encoding='utf-8')
    (folder / 'candidates-key.json').write_text(json.dumps({'c-001': 'overclaim|x'}), encoding='utf-8')


def decide_text(run):
    rc, data, text = run.decide()
    return rc, data, text


def test_the_kits_own_files_in_the_folder_are_not_read_as_judge_outputs_with_a_roster(tmp_path):
    run = Run(tmp_path / 'run').full()
    kit_files(run.dir)
    rc, d, text = decide_text(run)
    assert ROLE_WARNING not in text, text
    assert d['roster']['unexpected'] == [], d['roster']
    assert d['roles']['ad']['valid_scorings'] == 2


def test_the_kits_own_files_in_the_folder_are_not_read_as_judge_outputs_without_a_roster(tmp_path):
    run = Run(tmp_path / 'run').full()
    (run.base / 'roster.json').unlink()
    kit_files(run.dir)
    rc, d, text = decide_text(run)
    assert ROLE_WARNING not in text, text
    assert not any(f'{name}: ' in text for name in ('jobs.json', 'roster.json', 'candidates-key.json')), text    # a note is `<file>: ...`


def test_candidates_pointed_at_the_briefing_folder_does_not_warn_about_the_kits_files(tmp_path):
    run = Run(tmp_path / 'run').full()
    (run.base / 'roster.json').unlink()
    kit_files(run.dir)
    key = json.loads((run.pack / 'echo-key.json').read_text(encoding='utf-8'))
    key['roles'].setdefault('vf', {'nonce': 'VF7K2M9Q'})
    (run.pack / 'echo-key.json').write_text(json.dumps(key), encoding='utf-8')
    out = run.base / 'vf'
    rc, so, se = node(KIT, 'candidates', run.dir, '--pack', run.pack, '--out', out, '--repo', run.repo)
    assert rc == 0, so + se
    assert ROLE_WARNING not in se and not any(f'{name}: ' in se for name in ('jobs.json', 'roster.json', 'candidates-key.json')), se


def test_a_reply_named_like_one_with_a_bad_role_still_warns(tmp_path):
    run = Run(tmp_path / 'run').full()
    (run.base / 'roster.json').unlink()
    doc = json.loads((run.dir / 'ad-1.json').read_text(encoding='utf-8'))
    doc['role'] = 'zz'
    (run.dir / 'ad-9.json').write_text(json.dumps(doc), encoding='utf-8')
    rc, d, text = decide_text(run)
    assert 'ad-9.json' in text and ROLE_WARNING in text, text


def test_a_reply_shaped_file_with_an_odd_name_and_a_bad_role_still_warns(tmp_path):
    run = Run(tmp_path / 'run').full()
    (run.base / 'roster.json').unlink()
    doc = json.loads((run.dir / 'ad-1.json').read_text(encoding='utf-8'))
    doc['role'] = 'zz'
    (run.dir / 'judge-output.json').write_text(json.dumps(doc), encoding='utf-8')
    rc, d, text = decide_text(run)
    assert 'judge-output.json' in text and ROLE_WARNING in text, text


def test_a_reply_without_a_role_but_with_a_replys_fields_still_warns(tmp_path):
    run = Run(tmp_path / 'run').full()
    (run.base / 'roster.json').unlink()
    doc = json.loads((run.dir / 'ad-1.json').read_text(encoding='utf-8'))
    del doc['role']
    (run.dir / 'late-reply.json').write_text(json.dumps(doc), encoding='utf-8')
    rc, d, text = decide_text(run)
    assert 'late-reply.json' in text and ROLE_WARNING in text, text


def test_an_unreadable_json_is_still_reported_whatever_its_name(tmp_path):
    run = Run(tmp_path / 'run').full()
    (run.base / 'roster.json').unlink()
    (run.dir / 'half-written.json').write_text('{"role": "ad", ', encoding='utf-8')
    rc, d, text = decide_text(run)
    assert 'half-written.json' in text and 'JSON として読めない' in text, text


def test_a_slot_of_the_roster_is_always_a_reply_even_when_it_looks_like_nothing(tmp_path):
    run = Run(tmp_path / 'run').full()
    (run.dir / 'mk-2.json').write_text('{}', encoding='utf-8')
    rc, d, text = decide_text(run)
    assert ROLE_WARNING in text and d['roster']['wrong_role'][0]['file'] == 'mk-2.json', text
