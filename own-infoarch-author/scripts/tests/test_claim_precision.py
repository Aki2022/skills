"""Precision / recall of the Jev claim stage against a labelled answer key (claim_precision.py).

The product session runs this locally with its own labels. Every pair below is invented and generic; every Jev answer is a
stub (a transport double), so no test calls the live service and no real case is committed.
"""
import json
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))

import claim_judge as cj  # noqa: E402
import claim_precision as cp  # noqa: E402
import judge  # noqa: E402

DESIGN = SCRIPTS.parents[1] / 'own-design-author'
sys.path.insert(0, str(DESIGN / 'scripts'))
import judgment_ledger as jl  # noqa: E402

SPAN = 'プランAの利用料は月額 500 円です。解約はいつでもできます。'


def pair(pid, label, claim='月額 500 円で使えます', span=SPAN):
    return {'id': pid, 'claim': claim, 'span': span, 'label': label}


KEY = {'schema': 1, 'pairs': [
    pair('p1', 'supports', claim='月額 500 円で使えます'),
    pair('p2', 'supports', claim='いつでも解約できます'),
    pair('p3', 'contradicts', claim='月額 300 円で使えます'),
    pair('p4', 'says_nothing', claim='サポートは 24 時間です'),
    pair('p5', 'overclaim', claim='どんな場合も永久に月額 500 円です'),
]}


@pytest.fixture(autouse=True)
def api_key(monkeypatch):
    monkeypatch.setenv('TYPESAFE_API_KEY', 'test-key')


def write_key(tmp_path, key=KEY):
    path = tmp_path / 'claim-answer-key.json'
    path.write_text(json.dumps(key, ensure_ascii=False), encoding='utf-8')
    return path


def usage(tmp_path):
    path = tmp_path / 'usage.json'
    path.write_text(json.dumps({'schema_version': 1, 'attempted_judgments': 0, 'batches': []}), encoding='utf-8')
    return path


def stub(table, calls=None, fail_after=None):
    """Score by (kind, claim text): table[(kind, text)], default 0.05. Records every question asked."""
    policy = jl.load_policy()

    def respond(payload, key, timeout):
        if fail_after is not None and len(calls) >= fail_after:
            raise OSError('service down')
        answers, asked = {}, []
        for q in payload['questions']:
            row = payload['state']['items'][q]
            asked.append((row['kind'], row['text']))
            answers[q] = {'type': 'noul', 'noul': table.get((row['kind'], row['text']), 0.05)}
        if calls is not None:
            calls.append(asked)
        return {'model': policy['model'], 'usage': {'input_tokens': 100, 'output_tokens': 1}, 'answers': answers}
    return respond


PERFECT = {('claim-contradicted', '月額 300 円で使えます'): 0.9,
           ('claim-unsupported', 'サポートは 24 時間です'): 0.9,
           ('claim-overclaim', 'どんな場合も永久に月額 500 円です'): 0.9}


def measure(tmp_path, table=PERFECT, calls=None, key=KEY, **kw):
    return cp.measure(write_key(tmp_path, key), execute=kw.pop('execute', True), usage_path=usage(tmp_path), transport=stub(table, calls, kw.pop('fail_after', None)), **kw)


def test_a_perfect_judge_scores_one_per_kind_and_overall(tmp_path):
    out = measure(tmp_path)
    assert out['status'] == 'measured' and out['exit_code'] == 0
    for kind in cj.CLAIM_KINDS + ('any',):
        row = out['kinds'][kind]
        assert (row['tp'], row['fp'], row['fn']) == ((3 if kind == 'any' else 1), 0, 0) and row['precision'] == 1.0 and row['recall'] == 1.0
    assert out['theta'] == jl.load_policy()['theta'] and out['pairs'] == 5


def test_false_positives_and_misses_are_counted_and_named(tmp_path):
    table = dict(PERFECT)
    table[('claim-contradicted', '月額 500 円で使えます')] = 0.7            # a supported claim wrongly flagged -> FP
    table[('claim-overclaim', 'どんな場合も永久に月額 500 円です')] = 0.2       # a real overclaim missed -> FN
    out = measure(tmp_path, table)
    contra, over = out['kinds']['claim-contradicted'], out['kinds']['claim-overclaim']
    assert (contra['tp'], contra['fp'], contra['fn']) == (1, 1, 0) and contra['precision'] == 0.5 and contra['false_positives'] == ['p1']
    assert (over['tp'], over['fp'], over['fn']) == (0, 0, 1) and over['recall'] == 0.0 and over['misses'] == ['p5'] and over['precision'] is None


def test_theta_is_inclusive(tmp_path):
    theta = jl.load_policy()['theta']
    table = {('claim-contradicted', '月額 300 円で使えます'): theta, ('claim-unsupported', 'サポートは 24 時間です'): theta - 0.01}
    out = measure(tmp_path, table)
    assert out['kinds']['claim-contradicted']['tp'] == 1 and out['kinds']['claim-unsupported']['tp'] == 0


def test_a_kind_with_no_positive_or_no_negative_label_is_unmeasurable_never_a_number(tmp_path):
    only_supported = {'schema': 1, 'pairs': [pair('a', 'supports'), pair('b', 'supports', claim='いつでも解約できます')]}
    out = measure(tmp_path, key=only_supported)
    assert out['exit_code'] == 1 and out['status'] == 'unmeasurable'
    assert all(row['recall'] is None and row['precision'] is None and row['measurable'] is False for row in out['kinds'].values())
    no_negative = {'schema': 1, 'pairs': [pair('a', 'contradicts', claim='月額 300 円で使えます')]}
    assert measure(tmp_path, key=no_negative)['kinds']['claim-contradicted']['measurable'] is False


def test_a_second_run_asks_nothing_because_answers_are_cached_beside_the_key(tmp_path):
    calls = []
    first = measure(tmp_path, calls=calls)
    asked = sum(len(c) for c in calls)
    assert asked == 15                                                    # 5 pairs x 3 claim kinds
    calls.clear()
    second = cp.measure(tmp_path / 'claim-answer-key.json', execute=False, usage_path=usage(tmp_path), transport=stub(PERFECT, calls))
    assert calls == [] and second['kinds'] == first['kinds'] and (tmp_path / 'claim-answer-key.judgments.json').exists()


def test_without_execute_uncached_judgments_are_not_run_and_nothing_is_asked(tmp_path):
    calls = []
    out = measure(tmp_path, calls=calls, execute=False)
    assert out['status'] == 'not-run' and out['exit_code'] == 2 and calls == [] and 'kinds' not in out


def test_a_service_failure_is_not_run_and_what_was_already_paid_for_is_kept(tmp_path):
    calls = []
    out = measure(tmp_path, calls=calls, fail_after=1)
    assert out['status'] == 'not-run' and out['exit_code'] == 2 and 'kinds' not in out
    kept = json.loads((tmp_path / 'claim-answer-key.judgments.json').read_text(encoding='utf-8'))['scores']
    assert len(kept) == 10                                                # the first batch (10 judgments) was paid for


def test_a_missing_key_is_not_run(tmp_path, monkeypatch):
    monkeypatch.delenv('TYPESAFE_API_KEY', raising=False)
    monkeypatch.setenv('TYPESAFE_API_KEY_FILE', str(tmp_path / 'no-such-key'))             # the client also reads a key file: point it nowhere
    out = cp.measure(write_key(tmp_path), execute=True, usage_path=usage(tmp_path))
    assert out['status'] == 'not-run' and out['exit_code'] == 2


def test_the_per_run_ceiling_stops_before_any_question(tmp_path, monkeypatch):
    monkeypatch.setattr(cj, 'policy', lambda: {**cj_policy(), 'max_judgments_per_run': 3})
    calls = []
    out = measure(tmp_path, calls=calls)
    assert out['status'] == 'not-run' and calls == [] and '上限' in out['reason']


def cj_policy():
    return json.loads((DESIGN / 'references/execution-policy.json').read_text(encoding='utf-8'))['claim_gate']


@pytest.mark.parametrize('mutate', [
    lambda k: k['pairs'].append(pair('p1', 'supports')),                          # duplicate id
    lambda k: k['pairs'].append(pair('px', 'probably')),                          # unknown label
    lambda k: k['pairs'].append(pair('py', 'supports', span='  ')),               # empty span
    lambda k: k['pairs'].append(pair('pz', 'supports', claim='')),                # empty claim
    lambda k: k.update(schema=2),
    lambda k: k.update(pairs=[]),                                                 # nothing to measure is not a pass
])
def test_a_malformed_answer_key_is_not_run(tmp_path, mutate):
    key = json.loads(json.dumps(KEY))
    mutate(key)
    calls = []
    out = measure(tmp_path, calls=calls, key=key)
    assert out['status'] == 'not-run' and out['exit_code'] == 2 and calls == []


def test_the_measured_questions_are_the_ones_the_gate_asks(tmp_path):
    """What is measured is what ships: same candidate (prompt, context, hash) as claim_judge builds for the same claim and span."""
    calls = []
    measure(tmp_path, calls=calls)
    pol, cfg = jl.load_policy(), cj.policy()
    item = {'id': 'p3', 'text': '月額 300 円で使えます', 'sources': [{'ref': 'p3', 'text': SPAN}]}
    shipped = {c['judgment_hash'] for c, _ in cj.candidates([item], 'precision', jl, pol, cfg)}
    cached = json.loads((tmp_path / 'claim-answer-key.judgments.json').read_text(encoding='utf-8'))['scores']
    assert shipped and shipped <= set(cached)


def test_it_never_writes_a_product_ledger(tmp_path):
    measure(tmp_path)
    assert sorted(p.name for p in tmp_path.iterdir() if not p.name.endswith('.lock')) == ['claim-answer-key.json', 'claim-answer-key.judgments.json', 'usage.json']


def test_the_cli_prints_json_and_returns_the_exit_code(tmp_path, capsys):
    key = write_key(tmp_path)
    rc = cp.main(['--key', str(key)])                                             # no --execute and nothing cached -> not run
    out = json.loads(capsys.readouterr().out)
    assert rc == 2 and out['status'] == 'not-run'


def test_the_published_schema_and_example_agree_with_the_reader(tmp_path):
    schema = json.loads((SCRIPTS.parent / 'references/schema/claim-answer-key.v1.schema.json').read_text(encoding='utf-8'))
    assert tuple(schema['properties']['pairs']['items']['properties']['label']['enum']) == cp.LABELS
    example = schema['examples'][0]
    assert len(cp.read_key(write_key(tmp_path, example))) == len(example['pairs'])
