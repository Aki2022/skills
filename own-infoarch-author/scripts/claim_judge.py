"""Staged review, the Jev stage: claims against the source they cite (stage 0, before building) and the rendered
page's sentences (stage 2, after the mechanical gate, before the LLM judges).

Input is a claim set (schema 1) that a collector wrote: `own-deliverable-route/scripts/claim_gate.mjs` reads the outline's
`claims.json` or the built page's `data-proof` marks and resolves each cited source to its text. This module never reads the
page or the repository's sources itself; it only decides, in this order:

1. Mechanical, no model: every cited source resolves to text; an exact `quote`, when given, occurs in it; every number in
   the claim occurs in it. A claim that fails is flagged and Jev is not asked (the staged order: mechanical, then Jev).
2. Jev, through own-design-author's existing client (`judgment_run`), policy (`judgment-policy.json`: model pin, theta,
   prompts) and ledger (`ux/judgments.json`). One Noul per claim x source and kind (contradicted / unsupported /
   overclaim) and, on a page, one per sentence and page kind (unmarked sample / dropped condition / absolute wording).
   The ledger key is the content hash of the claim and its context, so an unchanged sentence is never asked twice.
3. A flag (mechanical, or a score at or above theta) blocks until it is fixed or a disposition records why it stays
   (`jev-dispositions.json`, the shape of the audit's `audit-dispositions.json`, bound to the flagged text by hash so editing
   the sentence reopens it).

Exit codes: 0 every flag is gone or recorded; 1 an open flag; 2 not run (no key, service down, over the budget ceiling,
nothing to judge, uncached judgments without --execute, bad input). 2 is never a pass: required_runs.mjs reads it as unmeasured.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import subprocess
import sys
import tempfile
import unicodedata
from pathlib import Path

import judge

CLAIM_KINDS = ('claim-contradicted', 'claim-unsupported', 'claim-overclaim')
PAGE_KINDS = ('page-unmarked-sample', 'page-dropped-condition', 'page-absolute-wording')
STATES = ('accepted', 'deferred')
NUMBER = re.compile(r'\d+(?:\.\d+)?')


class NotRun(Exception):
    """The stage could not run. Reported as exit 2, never as a pass."""


def _sha(value):
    raw = value if isinstance(value, str) else json.dumps(value, ensure_ascii=False, sort_keys=True)
    return hashlib.sha256(raw.encode('utf-8')).hexdigest()


def _flat(text):
    return re.sub(r'\s+', '', unicodedata.normalize('NFKC', text or ''))


def _title_key(text):
    return re.sub(r'[\W_]+', '', unicodedata.normalize('NFKC', text or '')).lower()


def numbers(text):
    t = unicodedata.normalize('NFKC', text or '')
    return set(NUMBER.findall(re.sub(r'(?<=\d),(?=\d{3})', '', t)))


def policy():
    path = judge.DESIGN_SCRIPTS.parent / 'references/execution-policy.json'
    block = json.loads(path.read_text(encoding='utf-8')).get('claim_gate')
    keys = ('max_judgments_per_run', 'max_input_tokens_per_run', 'chars_per_token', 'overhead_tokens_per_judgment',
            'span_cap_chars', 'section_context_chars', 'min_sentence_chars')
    if not isinstance(block, dict) or any(not isinstance(block.get(k), (int, float)) or block[k] <= 0 for k in keys):
        raise NotRun(f'execution-policy.json の claim_gate が読めない（{", ".join(keys)} が要る）')
    return block


def select_span(text, claim, cap):
    """The source text the model reads. A long source is cut at paragraph breaks and the chunks that share the most
    characters with the claim are kept (in source order), so the question stays inside the model's window. The mechanical
    number and quote checks use the whole text, never this selection."""
    if len(text) <= cap:
        return text
    chunks, cur = [], ''
    for para in re.split(r'(?<=\n)', text):
        if cur and len(cur) + len(para) > cap // 2:
            chunks.append(cur)
            cur = ''
        cur += para
    if cur:
        chunks.append(cur)
    grams = {claim[i:i + 2] for i in range(len(claim) - 1)}
    scored = sorted(range(len(chunks)), key=lambda i: (-sum(g in chunks[i] for g in grams), i))
    keep, size = [], 0
    for i in scored:
        if size + len(chunks[i]) <= cap:
            keep.append(i)
            size += len(chunks[i])
    return '\n…\n'.join(chunks[i] for i in sorted(keep))[:cap]


def _flag(fid, kind, code, text, bound, message, **extra):
    return {'id': fid, 'kind': kind, 'code': code, 'text': text[:80], 'bound_sha256': bound, 'message': message, **extra}


def mechanical(items, scope):
    """-> [flag]. No model. A flag is a fact about the claim and its cited sources."""
    flags = []
    for item in items:
        text, sources = item['text'], item.get('sources') or []
        if not sources and item.get('kind') != 'sentence':
            flags.append(_flag(f'mech:no-proof:{scope}/{item["id"]}', 'mechanical', 'no-proof', text, _sha([text, 'no-proof']),
                               '根拠（proofs）が無い主張。根拠を付けるか、主張の一覧から外す（事実でない文は一覧に入れない）'))
        for src in sources:
            base = f'{scope}/{item["id"]}/{_sha(src["ref"])[:8]}'
            span = src.get('text')
            if span is None:
                flags.append(_flag(f'mech:span-unresolved:{base}', 'mechanical', 'span-unresolved', text,
                                   _sha([text, src['ref'], src.get('unresolved')]),
                                   f'{src["ref"]} の中身を読めない（{src.get("unresolved") or "理由なし"}）。根拠の無い文として扱う',
                                   ref=src['ref']))
                continue
            bound = _sha([text, src['ref'], span])
            quote = src.get('quote')
            if quote and _flat(quote) not in _flat(span):
                flags.append(_flag(f'mech:quote-not-in-source:{base}', 'mechanical', 'quote-not-in-source', text, bound,
                                   f'引用「{quote[:30]}」が {src["ref"]} に無い（作った引用）', ref=src['ref']))
            missing = sorted(numbers(text) - numbers(span), key=float)
            if missing:
                flags.append(_flag(f'mech:number-not-in-source:{base}', 'mechanical', 'number-not-in-source', text, bound,
                                   f'数 {", ".join(missing)} が {src["ref"]} に無い', ref=src['ref'], numbers=missing))
    return flags


def candidates(items, scope, jl, pol, cfg):
    """-> [(candidate, flag fields)]. Ids are stable per place (so a changed sentence supersedes its old row)."""
    out = []
    for item in items:
        text = item['text']
        for src in item.get('sources') or []:
            if src.get('text') is None:
                continue
            ctx = {'source': {'ref': src['ref'], 'span': select_span(src['text'], text, int(cfg['span_cap_chars']))}}
            if src.get('scope'):
                ctx['proof_scope'] = src['scope']
            for kind in CLAIM_KINDS:
                ident = f'{scope}/{item["id"]}/{_sha(src["ref"])[:8]}'
                out.append((jl.candidate(kind, ident, text, ctx, policy=pol),
                            {'ref': src['ref'], 'bound': _sha([text, src['ref'], src['text']])}))
        if item.get('kind') == 'sentence':
            marks = item.get('marks') or {}
            section = item.get('section_text') or ''
            ctxs = {'page-unmarked-sample': {'marks': {'proof': bool(marks.get('proof')), 'sample': bool(marks.get('sample'))}},
                    'page-dropped-condition': {'section': item.get('section'), 'section_text': section[:int(cfg['section_context_chars'])]},
                    'page-absolute-wording': {}}
            for kind in PAGE_KINDS:
                out.append((jl.candidate(kind, f'{scope}/{item["id"]}', text, ctxs[kind], policy=pol),
                            {'ref': None, 'bound': _sha([text, ctxs[kind]])}))
    return out


def read_dispositions(path):
    if not path or not Path(path).exists():
        return {}
    try:
        doc = json.loads(Path(path).read_text(encoding='utf-8'))
    except json.JSONDecodeError as exc:
        raise NotRun(f'{Path(path).name} を JSON として読めない: {exc}') from None
    if not isinstance(doc, dict) or doc.get('schema') != 1 or not isinstance(doc.get('dispositions'), list):
        raise NotRun(f'{Path(path).name} は {{"schema": 1, "dispositions": [...]}} の形')
    out = {}
    for d in doc['dispositions']:
        if not isinstance(d, dict) or not isinstance(d.get('id'), str) or not d['id'].strip():
            raise NotRun(f'{Path(path).name} の項目に id が要る')
        if d.get('state') not in STATES:
            raise NotRun(f'{d["id"]} の state が「{d.get("state")}」。{" か ".join(STATES)} のどちらか（直した所見は記録せず、直す）')
        if not isinstance(d.get('title'), str) or not d['title'].strip():
            raise NotRun(f'{d["id"]} に title が要る（どの文への記録かを照らすため）')
        out[d['id']] = d
    return out


def disposition_state(flag, dispositions):
    """-> (state, why). open unless a disposition for this id matches the flagged text (title and hash) and gives a reason."""
    d = dispositions.get(flag['id'])
    if d is None:
        return 'open', '記録が無い'
    if not isinstance(d.get('reason'), str) or not d['reason'].strip():
        return 'open', '記録に理由が無い'
    if d.get('bound_sha256') != flag['bound_sha256']:
        return 'open', '記録の bound_sha256 が今の文・根拠と違う（文か根拠が変わった。記録し直す）'
    if _title_key(d['title']) not in _title_key(flag['text']) and _title_key(flag['text']) not in _title_key(d['title']):
        return 'open', '記録の title が、今の文と違う'
    return d['state'], d['reason']


def _estimate(rows, cfg):
    chars = sum(len(json.dumps(c['input'], ensure_ascii=False)) for c in rows)
    return int(chars / cfg['chars_per_token']) + int(cfg['overhead_tokens_per_judgment']) * len(rows)


def _replacement(ledger, cands, answers, pol, jl, scope):
    """The shared ledger with this run's answers added. A claim/page row of this scope that the run no longer produces
    (the text changed or was removed) is dropped; every other row stays."""
    kinds = set(CLAIM_KINDS) | set(PAGE_KINDS)
    current = {c['id']: c['judgment_hash'] for c in cands}
    answered = {}
    for a in answers['rows']:
        c = a['candidate']
        if current.get(c['id']) == c['judgment_hash']:
            answered[c['judgment_hash']] = {'candidate': c, 'score': jl.probability(a['score'])}
    kept = []
    for r in (ledger or {}).get('rows', []):
        c = r['candidate']
        if c['judgment_hash'] in answered:
            continue
        if c['input']['kind'] in kinds and c['id'].split(':', 1)[1].startswith(scope + '/') and current.get(c['id']) != c['judgment_hash']:
            continue
        kept.append(r)
    out = {'schema_version': jl.CURRENT_SCHEME, 'policy': pol, 'rows': kept + list(answered.values()),
           'holdout': (ledger or {}).get('holdout', {'source': 'unmeasured'})}
    jl.validate_ledger(out, pol)
    return out


def _ledger_cli(root, command, replacement):
    """Write the shared ledger through own-design-author's recorder (its lock and checks), never directly."""
    proc = subprocess.run([sys.executable, str(judge.DESIGN_SCRIPTS / 'judgment_ledger.py'), command, '--repo', str(root),
                           '--replacement', str(replacement), '--write'], capture_output=True, text=True, check=False)
    if proc.returncode != 0:
        raise NotRun(f'判定台帳に書けない（judgment_ledger.py {command}: {proc.stdout.strip()[:200]}）')


def _record_answers(root, work, answers_path, cands, pol, jl, scope):
    if not answers_path.exists():
        return 0
    answers = judge.read_answers(answers_path, pol)
    if not answers['rows']:
        return 0
    ledger = judge.read_ledger(root)
    work = Path(work)
    if ledger is not None and jl.policy_digest(ledger['policy']) != jl.policy_digest(pol):
        # A ledger recorded before these kinds joined the policy: carry its rows over to the current policy (same inputs, no
        # rescoring), then add the new rows. `refresh` alone refuses a policy change.
        moved = {'schema_version': jl.CURRENT_SCHEME, 'policy': pol, 'holdout': ledger['holdout'],
                 'rows': [r for r in ledger['rows'] if r['candidate']['input']['kind'] in pol['prompts']
                          and pol['prompts'][r['candidate']['input']['kind']] == ledger['policy']['prompts'].get(r['candidate']['input']['kind'])]}
        if len(moved['rows']) != len(ledger['rows']):
            raise NotRun('既存の判定台帳に、今の policy と合わない行がある。judgment_ledger.py migrate で先に移す')
        target = work / 'migrated.json'
        judge.write_new(target, json.dumps(moved, ensure_ascii=False, indent=2) + '\n')
        _ledger_cli(root, 'migrate', target)
        ledger = judge.read_ledger(root)
    out = _replacement(ledger, cands, answers, pol, jl, scope)
    target = work / 'replacement.json'
    judge.write_new(target, json.dumps(out, ensure_ascii=False, indent=2) + '\n')
    _ledger_cli(root, 'refresh' if ledger is not None else 'record', target)
    return len(answers['rows'])


def _not_run(reason, **extra):
    return {'status': 'not-run', 'exit_code': 2, 'reason': reason, 'flags': [], **extra}


def run(root, claim_set, *, dispositions=None, execute=False, usage_path=None, transport=None):
    """-> result dict with `exit_code`. Never raises for a stage that could not run: that is status not-run, exit 2."""
    try:
        return _run(Path(root), claim_set, dispositions, execute, usage_path, transport)
    except NotRun as exc:
        return _not_run(str(exc))
    except (ValueError, KeyError, TypeError, OSError) as exc:
        return _not_run(f'入力が読めない・台帳が使えない: {type(exc).__name__}: {str(exc)[:160]}')


def _run(root, cs, dispositions_path, execute, usage_path, transport):
    if not isinstance(cs, dict) or cs.get('schema') != 1 or not isinstance(cs.get('items'), list) or not cs.get('scope'):
        raise NotRun('claim set の形が違う（schema 1・scope・items）')
    scope, items = str(cs['scope']), cs['items']
    cfg = policy()
    jl = judge._jl()
    pol = jl.load_policy()
    dispositions = read_dispositions(dispositions_path)
    counts = {'items': len(items), 'sources': sum(len(i.get('sources') or []) for i in items)}

    def finish(flags, **extra):
        for f in flags:
            f['state'], f['why'] = disposition_state(f, dispositions)
        open_flags = [f for f in flags if f['state'] == 'open']
        return {'status': 'open-flags' if open_flags else 'clean', 'exit_code': 1 if open_flags else 0, 'scope': scope,
                'mode': cs.get('mode'), 'counts': counts, 'flags': flags, 'open': len(open_flags), **extra}

    mech = mechanical(items, scope)
    if any(disposition_state(f, dispositions)[0] == 'open' for f in mech):
        return finish(mech, jev='skipped: 機械の検査に open の所見がある（先に直す。Jev はその後）')

    cands = candidates(items, scope, jl, pol, cfg)
    if not cands:
        raise NotRun('Jev に問う対象が 0 件（根拠のある主張も、判定する文も無い）。0 件は合格にしない')
    by_hash = {c['judgment_hash']: meta for c, meta in cands}
    rows = [c for c, _ in cands]
    ledger = judge.read_ledger(root)
    result = jl.evaluate(rows, ledger, policy=pol)
    pending = [c for c in rows if c['judgment_hash'] in {u['judgment_hash'] for u in result['uncovered']}]
    budget = {'pending': len(pending), 'cached': len(rows) - len(pending), 'max_judgments': int(cfg['max_judgments_per_run']),
              'est_input_tokens': _estimate(pending, cfg), 'max_input_tokens': int(cfg['max_input_tokens_per_run'])}
    if pending:
        if budget['pending'] > budget['max_judgments'] or budget['est_input_tokens'] > budget['max_input_tokens']:
            raise NotRun(f'新しく問う {budget["pending"]} 件（見積り {budget["est_input_tokens"]} token）が 1 回の上限'
                         f'（{budget["max_judgments"]} 件・{budget["max_input_tokens"]} token）を超える。分けて走らせる')
        if not execute:
            raise NotRun(f'台帳に無い判定が {budget["pending"]} 件ある（見積り {budget["est_input_tokens"]} token）。--execute で Jev に問う。問わずに合格にはしない')
        _acquire(root, rows, pending, pol, jl, scope, usage_path, transport)
        ledger = judge.read_ledger(root)
        result = jl.evaluate(rows, ledger, policy=pol)
        if result['uncovered']:
            raise NotRun(f'{len(result["uncovered"])} 件の判定が台帳に無いまま（Jev の答えが足りない）。合格にしない')
    flags = list(mech)
    for w in result['warnings']:
        meta = by_hash[w['judgment_hash']]
        kind = w['id'].split(':', 1)[0]
        text = next(c['input']['text'] for c in rows if c['judgment_hash'] == w['judgment_hash'])
        flags.append(_flag(w['id'], 'jev', kind, text, meta['bound'], f'Jev: {kind} の score {w["score"]} が θ {w["theta"]} 以上',
                           ref=meta['ref'], score=w['score'], theta=w['theta']))
    return finish(flags, budget=budget, model=pol['model'])


def _acquire(root, rows, pending, pol, jl, scope, usage_path, transport):
    jr = judge._jr()
    api = jr.api
    usage = Path(usage_path) if usage_path else Path(jr.USAGE)
    if not usage.exists():
        usage.parent.mkdir(parents=True, exist_ok=True)
        usage.write_text(json.dumps({'schema_version': 1, 'attempted_judgments': 0, 'batches': []}), encoding='utf-8')
    with tempfile.TemporaryDirectory(prefix='claim-judge-') as tmp:
        work = Path(tmp).resolve()
        source, answers = work / 'candidates.json', work / 'judgment-answers.json'
        source.write_text(json.dumps({'judgment_candidates': pending}, ensure_ascii=False), encoding='utf-8')
        failure = None
        try:
            jr.run(source, answers, len(pending), dry_run=False, _usage_path=usage, _transport=transport)
        except api.ClassificationError as exc:
            failure = f'Jev を呼べない（{exc}。鍵・サービス・予算を確かめる）'
        except Exception as exc:  # noqa: BLE001 - a failed call is "not run", whatever raised it
            failure = f'Jev を呼べない（{type(exc).__name__}）'
        # Answers already paid for are cached even when a later batch failed.
        _record_answers(root, work, answers, rows, pol, jl, scope)
        if failure:
            raise NotRun(failure)


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__.split('\n')[0])
    p.add_argument('--repo', required=True)
    p.add_argument('--set', required=True, dest='claim_set', help='claim set JSON (schema 1)')
    p.add_argument('--dispositions')
    p.add_argument('--execute', action='store_true', help='ask Jev for judgments the ledger lacks (otherwise: not run)')
    p.add_argument('--usage-ledger', help='usage ledger path (default: own-design-author catalog/classification-usage.json)')
    args = p.parse_args(argv)
    try:
        cs = json.loads(Path(args.claim_set).read_text(encoding='utf-8'))
    except (OSError, json.JSONDecodeError) as exc:
        out = _not_run(f'claim set を読めない: {exc}')
    else:
        out = run(args.repo, cs, dispositions=args.dispositions, execute=args.execute, usage_path=args.usage_ledger)
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return out['exit_code']


if __name__ == '__main__':
    sys.exit(main())
