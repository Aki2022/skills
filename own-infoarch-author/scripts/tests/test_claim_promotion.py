"""Per-kind promotion: a Jev kind blocks only when the policy lists it AND a recorded precision measurement backs it.

Evidence here is the real output of claim_precision.measure over invented, generic pairs with stubbed Jev answers (no test reaches
the live service). A listed kind without valid evidence is a config error: exit 2, nothing asked, never a silent block or pass.
"""
import json
import sys
import tempfile
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import claim_judge as cj  # noqa: E402
import claim_precision as cp  # noqa: E402
from test_claim_judge import CLAIM, KIND, claim_set, item, jl, key as _key, repo, run, stub, usage  # noqa: E402,F401
from test_claim_precision import api_key, pair, write_key  # noqa: E402,F401
from test_claim_precision import stub as precision_stub  # noqa: E402

CONTRA = 'claim-contradicted'
SPAN = 'プランAの利用料は月額 500 円です。'


def make_key(positives=22, negatives=8, by='person', false_alarms=0):
    pairs = [{**pair(f'pos{n}', 'contradicts', claim=f'月額 {600 + n} 円で使えます', span=SPAN), 'labeled_by': by} for n in range(positives)]
    pairs += [{**pair(f'neg{n}', 'supports', claim=f'月額 {500} 円で使えます（{n}）', span=SPAN), 'labeled_by': by} for n in range(negatives)]
    table = {(CONTRA, p['claim']): 0.9 for p in pairs if p['label'] == 'contradicts'}
    table.update({(CONTRA, p['claim']): 0.9 for p in pairs[positives:positives + false_alarms]})
    return {'schema': 1, 'pairs': pairs}, table


def evidence(tmp_path, **kw):
    doc, table = make_key(**kw)
    work = Path(tempfile.mkdtemp(dir=tmp_path))      # a fresh folder: the answers are cached beside the key
    return cp.measure(write_key(work, doc), execute=True, usage_path=usage(work), transport=precision_stub(table))


def record(tmp_path, doc, kind=CONTRA):
    folder = tmp_path / 'evidence'
    folder.mkdir(exist_ok=True)
    (folder / f'{kind}.json').write_text(json.dumps(doc, ensure_ascii=False), encoding='utf-8')
    return folder


def listed(monkeypatch, folder, *kinds, **promo):
    cfg = cj.policy()
    monkeypatch.setattr(cj, 'policy', lambda: {**cfg, 'blocking_kinds': list(kinds), 'promotion': {**cfg['promotion'], 'evidence_dir': str(folder), **promo}})


def attempt(repo, tmp_path):
    return run(repo, tmp_path, claim_set(item()), transport=lambda *a: pytest.fail('Jev asked although the promotion config is bad'))


def test_the_shipped_policy_lists_no_blocking_kind():
    assert cj.policy()['blocking_kinds'] == [], 'precision is not proven: nothing blocks until a kind is promoted with evidence'
    assert cj.policy()['promotion'] == {**cj.policy()['promotion'], 'min_precision': 0.8, 'min_positives': 20}


def test_valid_evidence_promotes_the_kind_so_its_findings_block(repo, tmp_path, monkeypatch):
    ev = evidence(tmp_path)
    assert ev['kinds'][CONTRA]['precision'] == 1.0 and ev['provisional'] is False, ev['kinds'][CONTRA]
    listed(monkeypatch, record(tmp_path, ev), CONTRA)
    r = run(repo, tmp_path, claim_set(item()), transport=stub({CONTRA: 0.9, KIND: 0.9}))
    by_code = {f['code']: f for f in r['flags']}
    assert r['exit_code'] == 1 and r['open'] == 1 and r['open_advisory'] == 1 and r['blocking_kinds'] == [CONTRA]
    assert by_code[CONTRA]['blocking'] is True and by_code[KIND]['blocking'] is False, 'only the promoted kind blocks'


def test_a_listed_kind_with_no_evidence_file_is_a_config_error_not_a_block_or_a_pass(repo, tmp_path, monkeypatch):
    listed(monkeypatch, tmp_path / 'nowhere', CONTRA)
    r = attempt(repo, tmp_path)
    assert r['exit_code'] == 2 and r['status'] == 'not-run' and CONTRA in r['reason'] and '測定の記録が無い' in r['reason']


@pytest.mark.parametrize('mutate,why', [
    (lambda e: e['kinds'][CONTRA].update(prompt_sha256='0' * 64), '質問文'),
    (lambda e: e.update(question_design=1), '質問の作り'),
    (lambda e: e.update(theta=0.9), 'theta'),
    (lambda e: e.update(model='some-other-model'), 'model'),
    (lambda e: e.update(status='not-run'), 'status'),
    (lambda e: e['labels'].update(person=e['pairs'] - 1, ai=1), '全部 person'),
    (lambda e: e['labels'].update(person=e['pairs'] - 1, unspecified=1), '全部 person'),
    (lambda e: e['kinds'][CONTRA].update(precision=1.0, tp=10, fp=10), '数え直した値'),
    (lambda e: e['labels'].update(ai=1), '全部 person'),
    (lambda e: e['labels'].update(unspecified=1), '全部 person'),
    (lambda e: e['kinds'][CONTRA].update(measurable=False), '測れていない'),
    (lambda e: e['kinds'].pop(CONTRA), 'tp・fp・fn・tn'),
], ids=['prompt', 'design', 'theta', 'model', 'status', 'ai-label', 'unspecified-label', 'edited-precision', 'extra-ai', 'extra-unspecified', 'not-measurable', 'no-row'])
def test_evidence_that_does_not_fit_the_question_asked_now_is_a_config_error(repo, tmp_path, monkeypatch, mutate, why):
    ev = evidence(tmp_path)
    mutate(ev)
    listed(monkeypatch, record(tmp_path, ev), CONTRA)
    r = attempt(repo, tmp_path)
    assert r['exit_code'] == 2 and why in r['reason'], r


def test_provisional_ai_labelled_evidence_can_never_promote(repo, tmp_path, monkeypatch):
    ev = evidence(tmp_path, by='ai')
    assert ev['provisional'] is True and ev['kinds'][CONTRA]['precision'] == 1.0     # a perfect score, still not a reason
    listed(monkeypatch, record(tmp_path, ev), CONTRA)
    r = attempt(repo, tmp_path)
    assert r['exit_code'] == 2 and '全部 person' in r['reason']


def test_the_flag_is_not_trusted_the_labels_are_recounted(repo, tmp_path, monkeypatch):
    ev = evidence(tmp_path, by='ai')
    ev['provisional'] = False                                    # a hand edit: the counts still say 0 person labels
    listed(monkeypatch, record(tmp_path, ev), CONTRA)
    assert attempt(repo, tmp_path)['exit_code'] == 2


def test_precision_below_the_bar_is_a_config_error(repo, tmp_path, monkeypatch):
    ev = evidence(tmp_path, false_alarms=8)                      # 22 true flags, 8 false: precision 0.73
    assert round(ev['kinds'][CONTRA]['precision'], 2) == 0.73
    listed(monkeypatch, record(tmp_path, ev), CONTRA)
    r = attempt(repo, tmp_path)
    assert r['exit_code'] == 2 and 'precision 0.73' in r['reason']


def test_the_bar_is_inclusive(repo, tmp_path, monkeypatch):
    ev = evidence(tmp_path, positives=20, negatives=5, false_alarms=5)        # 20 / 25 = 0.8 exactly
    assert ev['kinds'][CONTRA]['precision'] == 0.8
    listed(monkeypatch, record(tmp_path, ev), CONTRA)
    assert run(repo, tmp_path, claim_set(item()), transport=stub())['exit_code'] == 0


def test_fewer_positives_than_the_policy_asks_is_a_config_error(repo, tmp_path, monkeypatch):
    ev = evidence(tmp_path, positives=19)
    listed(monkeypatch, record(tmp_path, ev), CONTRA)
    r = attempt(repo, tmp_path)
    assert r['exit_code'] == 2 and '正例が 19 件' in r['reason'] and '20 件' in r['reason']


def test_the_bar_and_the_minimum_are_the_policys_not_the_codes(repo, tmp_path, monkeypatch):
    ev = evidence(tmp_path, positives=5)
    listed(monkeypatch, record(tmp_path, ev), CONTRA, min_positives=5)
    assert run(repo, tmp_path, claim_set(item()), transport=stub())['exit_code'] == 0
    listed(monkeypatch, record(tmp_path, evidence(tmp_path, false_alarms=2)), CONTRA, min_precision=0.95)
    assert attempt(repo, tmp_path)['exit_code'] == 2


@pytest.mark.parametrize('kind', ['page-absolute-wording', 'claim-overclaim', 'claim-unsupported', 'claim-nonsense', 'any'])
def test_a_kind_that_cannot_be_measured_cannot_be_listed(repo, tmp_path, monkeypatch, kind):
    folder = record(tmp_path, evidence(tmp_path), kind=kind)
    listed(monkeypatch, folder, kind)
    r = attempt(repo, tmp_path)
    assert r['exit_code'] == 2 and '昇格できない種類' in r['reason'] and kind in r['reason']


def test_a_kind_listed_twice_is_a_config_error(repo, tmp_path, monkeypatch):
    listed(monkeypatch, record(tmp_path, evidence(tmp_path)), CONTRA, CONTRA)
    assert '重なっている' in attempt(repo, tmp_path)['reason']


def test_one_bad_kind_stops_the_run_even_when_another_listed_kind_is_fine(repo, tmp_path, monkeypatch):
    folder = record(tmp_path, evidence(tmp_path))
    listed(monkeypatch, folder, CONTRA, KIND)                    # KIND has no evidence
    r = attempt(repo, tmp_path)
    assert r['exit_code'] == 2 and KIND in r['reason']


def test_a_malformed_promotion_policy_is_a_config_error(repo, tmp_path, monkeypatch):
    cfg = cj.policy()
    bad = {k: v for k, v in cfg.items() if k != 'blocking_kinds'}
    monkeypatch.setattr(cj, 'policy', lambda: bad)
    problems = cj.policy_problems(bad)
    assert any('blocking_kinds' in p for p in problems)
    for broken in ({'promotion': {'min_precision': 1.5, 'min_positives': 20, 'evidence_dir': 'x'}},
                   {'promotion': {'min_precision': 0.8, 'min_positives': 0, 'evidence_dir': 'x'}},
                   {'blocking_kinds': 'claim-contradicted'}):
        assert cj.policy_problems({**cfg, **broken})


def test_the_default_evidence_folder_is_next_to_the_policy(monkeypatch):
    assert not Path(cj.policy()['promotion']['evidence_dir']).is_absolute()
    cfg = {**cj.policy(), 'blocking_kinds': [CONTRA]}
    with pytest.raises(cj.NotRun, match='測定の記録が無い'):
        cj.promoted_kinds(cfg, jl.load_policy(), jl)
