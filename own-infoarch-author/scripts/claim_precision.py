"""Precision and recall of the Jev claim stage, measured against labelled claim/source pairs.

The product session keeps its own answer key (a file of claim x source-span pairs, each labelled by a person) and runs this
locally; nothing here ships real cases. The questions asked are the ones `claim_judge.candidates` builds for the same claim and
span (same prompt, context and judgment hash), so what is measured is what the gate asks. Answers are cached by judgment hash
in a sidecar file beside the key (`<key>.judgments.json`); this module never reads or writes a product's judgment ledger.

Answer key (schema 1): {"schema": 1, "labeled_by"?, "pairs": [{"id", "claim", "span", "label", "labeled_by"?}]}. `label` is the
truth about the claim against the span: `supports`, `contradicts`, `says_nothing` (the span does not say it) or `overclaim`
(stronger or wider than the span). Per claim kind a pair is positive when its label is that kind's (contradicted <- contradicts,
unsupported-overclaim <- says_nothing or overclaim: the two were one kind in practice, see claim_judge); every other label is
negative. `any` pools the kinds: positive is every label but `supports`, flagged is any kind at or above theta. A kind with no
positive or no negative label is "unmeasurable" (null, never a number), and the exit code says so.

`labeled_by` says who gave the label: `person` or `ai` (a pair's own value wins over the key's; none at all is "unspecified"). A
measurement is provisional unless EVERY pair is labelled by a person: ai-labelled or unsaid labels give numbers that are worth
looking at and never a reason to promote a kind (claim_judge.promoted_kinds recounts the labels and refuses anything else).

The result is also the evidence file that backs a kind in the policy's `blocking_kinds`: save the JSON as
`<evidence_dir>/<kind>.json`. It carries the labels' count, the model, theta, the question design and the kind's prompt hash,
so a measurement of another question cannot be passed off as this one.

Exit codes: 0 measured; 1 at least one kind unmeasurable; 2 not run (bad key file, no API key, service down, over the per-run
ceiling, uncached judgments without --execute). 2 is never a number.
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import tempfile
from pathlib import Path

import claim_judge as cj
import judge

LABELS = ('supports', 'contradicts', 'says_nothing', 'overclaim')
POSITIVE_LABELS = {'claim-contradicted': ('contradicts',), 'claim-unsupported-overclaim': ('says_nothing', 'overclaim')}
LABELLERS = ('person', 'ai')
SCOPE = 'precision'
SIDECAR_SUFFIX = '.judgments.json'


def _not_run(reason, **extra):
    return {'status': 'not-run', 'exit_code': 2, 'reason': reason, **extra}


def read_key(path):
    """-> [pair], each with `labeled_by` resolved to person / ai / unspecified."""
    try:
        doc = json.loads(Path(path).read_text(encoding='utf-8'))
    except (OSError, json.JSONDecodeError) as exc:
        raise cj.NotRun(f'答え合わせの key を読めない: {exc}') from None
    if not isinstance(doc, dict) or doc.get('schema') != 1 or not isinstance(doc.get('pairs'), list) or not doc['pairs']:
        raise cj.NotRun('answer key の形が違う（schema 1 と、1 件以上の pairs が要る。0 件は測れない）')
    if 'labeled_by' in doc and doc['labeled_by'] not in LABELLERS:
        raise cj.NotRun(f'key の labeled_by は {" / ".join(LABELLERS)} のどちらか（{doc["labeled_by"]!r}）。ラベルを付けたのが誰かを偽らない')
    seen = set()
    for p in doc['pairs']:
        if not isinstance(p, dict):
            raise cj.NotRun('pairs の項目がオブジェクトでない')
        pid = p.get('id')
        if not isinstance(pid, str) or not pid.strip() or pid in seen or '/' in pid or ':' in pid:
            raise cj.NotRun(f'pair の id が無い・重複している・"/" や ":" を含む: {pid!r}')
        seen.add(pid)
        if p.get('label') not in LABELS:
            raise cj.NotRun(f'{pid}: label は {" / ".join(LABELS)} のどれか（{p.get("label")!r}）')
        for field in ('claim', 'span'):
            if not isinstance(p.get(field), str) or not p[field].strip():
                raise cj.NotRun(f'{pid}: {field} が空')
        if 'labeled_by' in p and p['labeled_by'] not in LABELLERS:
            raise cj.NotRun(f'{pid}: labeled_by は {" / ".join(LABELLERS)} のどちらか（{p["labeled_by"]!r}）。ラベルを付けたのが誰かを偽らない')
    return [{**p, 'labeled_by': p.get('labeled_by', doc.get('labeled_by', 'unspecified'))} for p in doc['pairs']]


def _read_cache(path):
    if not path.exists():
        return {}
    try:
        doc = json.loads(path.read_text(encoding='utf-8'))
        scores = doc['scores']
        if not isinstance(scores, dict):
            raise TypeError
        return {str(k): float(v) for k, v in scores.items()}
    except (OSError, ValueError, KeyError, TypeError):
        raise cj.NotRun(f'判定の控えが読めない（{path.name}）。消すと問い直す') from None


def _write_cache(path, scores):
    tmp = path.with_suffix(path.suffix + '.tmp')
    tmp.write_text(json.dumps({'schema': 1, 'scores': scores}, ensure_ascii=False, indent=2, sort_keys=True) + '\n', encoding='utf-8')
    os.replace(tmp, path)


def _ask(pending, jl, pol, usage_path, transport):
    """Ask Jev for `pending` candidates through the shared client. -> {judgment_hash: score}; raises NotRun after returning
    what was already paid for through `partial` (the caller keeps it)."""
    jr = judge._jr()
    api = jr.api
    try:
        usage = Path(usage_path) if usage_path else api.default_usage_path()
        api.ensure_ledger(usage)
    except api.ClassificationError as exc:
        return {}, f'Jev を呼べない（{exc}。使用量の台帳を用意できない）'
    got, failure = {}, None
    with tempfile.TemporaryDirectory(prefix='claim-precision-') as tmp:
        work = Path(tmp).resolve()
        source, answers = work / 'candidates.json', work / 'judgment-answers.json'
        source.write_text(json.dumps({'judgment_candidates': pending}, ensure_ascii=False), encoding='utf-8')
        try:
            jr.run(source, answers, len(pending), dry_run=False, _usage_path=usage, _transport=transport)
        except api.ClassificationError as exc:
            failure = f'Jev を呼べない（{exc}。鍵・サービス・予算を確かめる）'
        except Exception as exc:  # noqa: BLE001 - a failed call is "not run", whatever raised it
            failure = f'Jev を呼べない（{type(exc).__name__}）'
        if answers.exists():
            for row in judge.read_answers(answers, pol)['rows']:
                got[row['candidate']['judgment_hash']] = float(jl.probability(row['score']))
    return got, failure


def _rates(tp, fp, fn, tn):
    measurable = (tp + fn) > 0 and (fp + tn) > 0
    flagged = tp + fp
    return {'tp': tp, 'fp': fp, 'fn': fn, 'tn': tn, 'measurable': measurable,
            'precision': (tp / flagged) if measurable and flagged else None,
            'recall': (tp / (tp + fn)) if measurable else None}


def _measure(key_path, execute, usage_path, transport, cache_path):
    pairs = read_key(key_path)
    cfg = {**cj.policy(), 'code_source_extensions': []}   # measure the question for every pair: a key's span is not a code file to skip
    jl = judge._jl()
    pol = jl.load_policy()
    items = [{'id': p['id'], 'text': p['claim'], 'sources': [{'ref': p['id'], 'text': p['span']}]} for p in pairs]
    cands = cj.candidates(items, SCOPE, jl, pol, cfg)
    key_path = Path(key_path)
    cache_path = Path(cache_path) if cache_path else key_path.with_name(key_path.name.removesuffix('.json') + SIDECAR_SUFFIX)
    scores = _read_cache(cache_path)
    pending = [c for c, _ in cands if c['judgment_hash'] not in scores]
    budget = {'pending': len(pending), 'cached': len(cands) - len(pending), 'max_judgments': int(cfg['max_judgments_per_run']),
              'est_input_tokens': cj._estimate(pending, cfg), 'max_input_tokens': int(cfg['max_input_tokens_per_run'])}
    if pending:
        if budget['pending'] > budget['max_judgments'] or budget['est_input_tokens'] > budget['max_input_tokens']:
            raise cj.NotRun(f'新しく問う {budget["pending"]} 件（見積り {budget["est_input_tokens"]} token）が 1 回の上限'
                            f'（{budget["max_judgments"]} 件・{budget["max_input_tokens"]} token）を超える。key を分けて走らせる')
        if not execute:
            raise cj.NotRun(f'控えに無い判定が {budget["pending"]} 件ある（見積り {budget["est_input_tokens"]} token）。--execute で Jev に問う')
        got, failure = _ask(pending, jl, pol, usage_path, transport)
        if got:
            scores.update(got)
            _write_cache(cache_path, scores)
        if failure:
            raise cj.NotRun(failure)
        missing = [c for c in pending if c['judgment_hash'] not in scores]
        if missing:
            raise cj.NotRun(f'{len(missing)} 件の答えが足りない。数字にしない')
    theta = pol['theta']
    flagged = {kind: set() for kind in cj.CLAIM_KINDS}
    for c, _ in cands:
        kind = c['input']['kind']
        pid = c['id'].split(':', 1)[1].split('/')[1]
        if scores[c['judgment_hash']] >= theta:
            flagged[kind].add(pid)
    label = {p['id']: p['label'] for p in pairs}
    out_kinds = {}
    for kind in cj.CLAIM_KINDS:
        pos = {i for i, lab in label.items() if lab in POSITIVE_LABELS[kind]}
        neg = set(label) - pos
        row = _rates(len(pos & flagged[kind]), len(neg & flagged[kind]), len(pos - flagged[kind]), len(neg - flagged[kind]))
        row['positives'] = len(pos)
        row['prompt_sha256'] = jl.prompt_digest(pol, kind)
        row['false_positives'] = sorted(neg & flagged[kind])
        row['misses'] = sorted(pos - flagged[kind])
        out_kinds[kind] = row
    any_flag = set().union(*flagged.values())
    pos = {i for i, lab in label.items() if lab != 'supports'}
    neg = set(label) - pos
    row = _rates(len(pos & any_flag), len(neg & any_flag), len(pos - any_flag), len(neg - any_flag))
    row['false_positives'], row['misses'] = sorted(neg & any_flag), sorted(pos - any_flag)
    out_kinds['any'] = row
    row['positives'] = len(pos)
    measurable = all(r['measurable'] for r in out_kinds.values())
    labels = {who: sum(p['labeled_by'] == who for p in pairs) for who in (*LABELLERS, 'unspecified')}
    provisional = labels['person'] != len(pairs)
    out = {'status': 'measured' if measurable else 'unmeasurable', 'exit_code': 0 if measurable else 1, 'theta': theta,
           'model': pol['model'], 'question_design': cj.QUESTION_DESIGN, 'pairs': len(pairs), 'labels': labels, 'provisional': provisional,
           'budget': budget, 'kinds': out_kinds, 'cache': cache_path.name}
    if provisional:
        out['provisional_reason'] = (f'ラベルのうち person が付けたのは {labels["person"]}/{len(pairs)} 件（AI {labels["ai"]}・不明 {labels["unspecified"]}）。'
                                     'この数は参考で、種類を昇格する根拠にならない（全部の pair を人が付けた key で測り直す）')
    return out


def measure(key_path, *, execute=False, usage_path=None, transport=None, cache_path=None):
    """-> result dict with `exit_code`. A run that could not ask Jev is status not-run (2), never a number."""
    try:
        return _measure(key_path, execute, usage_path, transport, cache_path)
    except cj.NotRun as exc:
        return _not_run(str(exc))
    except (ValueError, KeyError, TypeError, OSError) as exc:
        return _not_run(f'入力が読めない: {type(exc).__name__}: {str(exc)[:160]}')


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__.split('\n')[0])
    p.add_argument('--key', required=True, help='answer key JSON (schema 1): labelled claim x span pairs, written by the product session')
    p.add_argument('--execute', action='store_true', help='ask Jev for judgments the cache lacks (otherwise: not run)')
    p.add_argument('--usage-ledger', help='usage ledger path (default: per-machine state outside the skills tree, ${XDG_STATE_HOME:-~/.local/state}/own-design-author/jev-usage.json; JEV_USAGE_LEDGER overrides). The cap is per calendar month (UTC), set in execution-policy.json')
    p.add_argument('--cache', help='judgment cache path (default: <key>.judgments.json beside the key)')
    args = p.parse_args(argv)
    out = measure(args.key, execute=args.execute, usage_path=args.usage_ledger, cache_path=args.cache)
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return out['exit_code']


if __name__ == '__main__':
    sys.exit(main())
