"""A ledger that already holds page text must be made committable, also when every row is already cached.

History (generic): the ledger-without-text change redacted only inside the recorder's write path. A page whose every judgment was already
cached never reached that path: the run said "pending 0, cached N", exited 0, and left a ledger that still held the page's text (some of
it contact details) in a file the repository commits. The defect was silent. This file pins the repair:

  - a run with --execute rewrites an old-shape ledger without text even when nothing is pending, and keeps every verdict;
  - `judgment_ledger.py redact` does the same on its own, is idempotent, and refuses (with the reason) when the policy changed;
  - the run says how many rows still hold text (the ship gates are pinned in test_ledger_text_ship_gate.py).

Every Jev answer is a transport double; all text is invented."""
import copy
import json
import subprocess
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))

import claim_judge as cj  # noqa: E402
import judge  # noqa: E402
from test_claim_judge import jl, layer_paths, repo, key, run, stub  # noqa: E402,F401
from test_claim_ledger_no_page_text import (  # noqa: E402
    FOOTER, SENTENCE, SENTINELS, judged_page, ledger_text, old_ledger_with_text, sentence,
)

LEDGER_CLI = judge.DESIGN_SCRIPTS / 'judgment_ledger.py'


def redact_cli(repo, *extra):
    proc = subprocess.run([sys.executable, str(LEDGER_CLI), 'redact', '--repo', str(repo), *extra], capture_output=True, text=True, check=False)
    return proc.returncode, json.loads(proc.stdout)


def scores_of(raw):
    return {r['candidate']['judgment_hash']: r['score'] for r in json.loads(raw)['rows']}


def forbidden(*_):
    pytest.fail('a judged sentence was asked again')


def hold_text(raw):
    return [t for t in (*SENTINELS, FOOTER, SENTENCE) if t in raw]


# ---- the run: pending 0 still leaves a committable ledger ----

def test_an_all_cached_execute_run_rewrites_an_old_ledger_without_text_and_keeps_every_score(repo, tmp_path):
    page = judged_page()
    old = old_ledger_with_text(repo, page)
    before = {r['candidate']['judgment_hash']: r['score'] for r in old['rows']}
    assert hold_text(ledger_text(repo)), 'the fixture is an old ledger that holds page text'
    r = run(repo, tmp_path, page, transport=forbidden)
    assert r['exit_code'] == 0 and r['budget']['pending'] == 0 and r['budget']['cached'] == len(old['rows'])
    raw = ledger_text(repo)
    assert not hold_text(raw), 'the run left page text in the committed ledger'
    assert scores_of(raw) == before, 'a verdict or a score changed'
    n = len(old['rows'])
    assert r['ledger'] == {'rows': n, 'rows_with_text': 0, 'redacted_rows': n, 'redact_proof': f'{n} rows redacted, scores unchanged ({n}/{n})'}
    assert any(f['code'] == 'page-dropped-condition' for f in r['flags']), 'the recorded score still flags'
    jl.validate_ledger(json.loads(raw), jl.load_policy())


def test_the_all_cached_run_leaves_a_ledger_that_is_already_redacted_untouched(repo, tmp_path):
    page = judged_page()
    run(repo, tmp_path, page, transport=stub())
    path = layer_paths.path(repo, 'judgments')
    first, mtime = path.read_bytes(), path.stat().st_mtime_ns
    r = run(repo, tmp_path, page, transport=forbidden)
    assert r['exit_code'] == 0 and r['budget']['pending'] == 0
    assert path.read_bytes() == first and path.stat().st_mtime_ns == mtime, 'a redacted ledger was rewritten'
    assert r['ledger']['rows_with_text'] == 0 and r['ledger']['redacted_rows'] == 0


def test_without_execute_the_ledger_is_not_touched_and_the_rows_with_text_are_reported(repo, tmp_path):
    page = judged_page()
    old = old_ledger_with_text(repo, page)
    path = layer_paths.path(repo, 'judgments')
    before = path.read_bytes()
    r = run(repo, tmp_path, page, execute=False, transport=forbidden)
    assert path.read_bytes() == before, 'a run without --execute wrote the ledger'
    assert r['ledger']['rows_with_text'] == len(old['rows'])
    assert f'ledger has {len(old["rows"])} rows with stored text' in r['ledger_warning']
    assert 'judgment_ledger.py redact' in r['ledger_warning']


def test_a_mixed_ledger_reports_exactly_the_rows_that_still_hold_text(repo, tmp_path):
    page = judged_page()
    old = old_ledger_with_text(repo, page)
    mixed = copy.deepcopy(old)
    keep = 2
    mixed['rows'][keep:] = [{**row, 'candidate': jl.redact_candidate(row['candidate'])} for row in mixed['rows'][keep:]]
    layer_paths.path(repo, 'judgments').write_text(json.dumps(mixed, ensure_ascii=False), encoding='utf-8')
    jl.validate_ledger(mixed, jl.load_policy())
    assert jl.stored_text_rows(mixed) == keep
    r = run(repo, tmp_path, page, execute=False, transport=forbidden)
    assert r['ledger']['rows_with_text'] == keep and f'ledger has {keep} rows with stored text' in r['ledger_warning']
    r = run(repo, tmp_path, page, transport=forbidden)
    n = len(old['rows'])
    assert r['ledger'] == {'rows': n, 'rows_with_text': 0, 'redacted_rows': keep, 'redact_proof': f'{keep} rows redacted, scores unchanged ({n}/{n})'}


def test_a_run_that_pays_for_new_answers_also_leaves_no_text(repo, tmp_path):
    page = judged_page()
    old_ledger_with_text(repo, page)
    grown = {**page, 'items': [*page['items'], sentence('お申し込みは 5 分で終わります。', 's-3')]}
    r = run(repo, tmp_path, grown, transport=stub())
    assert r['exit_code'] == 0 and r['budget']['pending'] > 0
    assert not hold_text(ledger_text(repo)) and r['ledger']['rows_with_text'] == 0


# ---- the redact subcommand ----

def test_redact_rewrites_an_old_ledger_keeps_the_scores_and_reports_the_counts(repo):
    old = old_ledger_with_text(repo, judged_page())
    path = layer_paths.path(repo, 'judgments')
    before = path.read_bytes()
    code, out = redact_cli(repo)    # no --write: a preview, as record is
    assert code == 0 and out['status'] == 'preview' and path.read_bytes() == before
    assert out['stored_text_rows_before'] == len(old['rows']) and out['stored_text_rows_after'] == 0
    code, out = redact_cli(repo, '--write')
    assert code == 0 and out['status'] == 'redacted' and out['rows'] == len(old['rows'])
    n = len(old['rows'])
    assert out['proof'] == f'{n} rows redacted, scores unchanged ({n}/{n})' and out['rows_compared'] == n
    assert out['stored_text_rows_before'] == len(old['rows']) and out['stored_text_rows_after'] == 0
    raw = ledger_text(repo)
    assert not hold_text(raw)
    assert scores_of(raw) == {r['candidate']['judgment_hash']: r['score'] for r in old['rows']}
    jl.validate_ledger(json.loads(raw), jl.load_policy())


def test_redact_is_idempotent_and_does_not_rewrite_a_redacted_ledger(repo):
    old_ledger_with_text(repo, judged_page())
    redact_cli(repo, '--write')
    path = layer_paths.path(repo, 'judgments')
    first, mtime = path.read_bytes(), path.stat().st_mtime_ns
    code, out = redact_cli(repo, '--write')
    assert code == 0 and out['status'] == 'unchanged'
    assert out['stored_text_rows_before'] == 0 and out['stored_text_rows_after'] == 0
    assert path.read_bytes() == first and path.stat().st_mtime_ns == mtime


def test_redact_refuses_with_the_reason_when_the_policy_changed_and_leaves_the_ledger(repo):
    old = old_ledger_with_text(repo, judged_page())
    stale = copy.deepcopy(old)
    stale['policy']['theta'] = 0.123    # a shared value of the policy the ledger was recorded under no longer matches
    path = layer_paths.path(repo, 'judgments')
    path.write_text(json.dumps(stale, ensure_ascii=False), encoding='utf-8')
    before = path.read_bytes()
    code, out = redact_cli(repo, '--write')
    assert code == 2 and out['status'] == 'rejected' and 'policy changed' in out['error'], out
    assert path.read_bytes() == before


def test_redact_without_a_ledger_says_so_and_writes_nothing(repo):
    code, out = redact_cli(repo, '--write')
    assert code == 2 and out['status'] == 'rejected' and 'no judgment ledger' in out['error']
    assert not layer_paths.path(repo, 'judgments').exists()


# ---- counting: the rows that hold text, wherever they are ----

def test_the_count_sees_text_in_rows_and_in_the_transition_evidence_and_a_redacted_ledger_counts_zero(repo, tmp_path):
    page = judged_page()
    old = old_ledger_with_text(repo, page)
    assert jl.stored_text_rows(old) == len(old['rows'])
    assert jl.stored_text_rows(jl.redact_ledger(old)) == 0
    legacy = {'schema_version': 1, 'policy': jl.load_policy(), 'rows': [], 'holdout': {'source': 'unmeasured'}}
    assert jl.stored_text_rows(legacy) == 0
    evidence = copy.deepcopy(old)
    evidence['refresh'] = {'previous_rows': copy.deepcopy(old['rows'])}    # the count reads the shape, not the proof
    assert jl.stored_text_rows(evidence) == 2 * len(old['rows'])


# ---- the proof that no score moved, made before the file is rewritten in place ----

def tamper(how):
    """A redactor that does what `redact_ledger` does and, on top, one more thing a rewrite must never do."""
    real = jl.redact_ledger

    def redact(ledger):
        out = real(ledger)
        how(out)
        return out
    return redact


@pytest.mark.parametrize('how, reason', [
    (lambda out: out['rows'][0].__setitem__('score', 0.5), 'hash or a score'),
    (lambda out: out['rows'][0]['candidate'].__setitem__('judgment_hash', '0' * 64), 'hash or a score|identity mismatch'),    # the ledger's own check may refuse it first
    (lambda out: out['rows'].pop(), 'set of judged rows'),
], ids=['score', 'hash', 'row-gone'])
def test_redact_refuses_to_write_when_a_score_a_hash_or_a_row_would_change(repo, monkeypatch, how, reason):
    from design_author import read_data, write_data
    old_ledger_with_text(repo, judged_page())
    path = layer_paths.path(repo, 'judgments')
    before = path.read_bytes()
    monkeypatch.setattr(jl, 'redact_ledger', tamper(how))
    with pytest.raises(ValueError, match=reason):
        jl.redact_existing(path, jl.load_policy(), True, read_data, write_data, lambda: True)
    assert path.read_bytes() == before, 'the file was rewritten although the proof failed'


def test_the_proof_counts_the_rows_of_the_transition_evidence_too(repo):
    page = judged_page()
    old = old_ledger_with_text(repo, page)
    with_evidence = copy.deepcopy(old)
    with_evidence['refresh'] = {'previous_rows': copy.deepcopy(old['rows'])}
    redacted = jl.redact_ledger(with_evidence)
    assert jl.prove_scores_unchanged(with_evidence, redacted) == 2 * len(old['rows'])
    redacted['refresh']['previous_rows'][0]['score'] = 0.77
    with pytest.raises(ValueError, match='hash or a score'):
        jl.prove_scores_unchanged(with_evidence, redacted)
