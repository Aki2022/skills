"""Staged review, the Jev stage: claims against the source they cite (stage 0, before building) and the rendered
page's sentences (stage 2, after the mechanical gate, before the LLM judges).

Input is a claim set (schema 1) that a collector wrote: `own-deliverable-route/scripts/claim_gate.mjs` reads the outline's
`claims.json` or the built page's `data-proof` marks and resolves each cited source to its text. This module never reads the
page or the repository's sources itself; it only decides, in this order:

1. Mechanical, no model: every cited source resolves to text; an exact `quote`, when given, occurs in it; every number in
   the claim occurs in at least one cited source (see number_supported: rounding at the page's own precision, nothing looser). A claim that fails is flagged and Jev is not asked (the staged order: mechanical, then Jev).
2. Jev, through own-design-author's existing client (`judgment_run`), policy (`judgment-policy.json`: model pin, theta,
   prompts) and ledger (`ux/judgments.json`). One Noul per claim x source and kind (contradicted / unsupported /
   overclaim) and, on a page, one per sentence and page kind (unmarked sample / dropped condition / absolute wording).
   The ledger key is the content hash of the claim and its context, so an unchanged sentence is never asked twice.
3. A flag (mechanical, or a score at or above theta) blocks until it is fixed or a disposition records why it stays
   (`jev-dispositions.json`, the shape of the audit's `audit-dispositions.json`, bound to the flagged text by hash so editing
   the sentence reopens it).

Exit codes: 0 every flag is gone or recorded; 1 an open flag; 2 not run (no key, service down, nothing to judge, uncached
judgments without --execute, bad input, or partial). 2 is never a pass: required_runs.mjs reads it as unmeasured.

A long page is judged in steps. A run asks at most the per-run ceiling (judgments and estimated input tokens; never more), records every
answer in the hash-keyed ledger, and stops as `partial: N of M judged` (exit 2). A rerun asks only what the ledger still lacks. Only when
every judgment exists can the result be clean.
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
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation, localcontext
from pathlib import Path

import judge

CLAIM_KINDS = ('claim-contradicted', 'claim-unsupported', 'claim-overclaim')
PAGE_KINDS = ('page-unmarked-sample', 'page-dropped-condition', 'page-absolute-wording')
STATES = ('accepted', 'deferred')
NUMBER = re.compile(r'\d+(?:\.\d+)?')


class NotRun(Exception):
    """The stage could not run. Reported as exit 2, never as a pass. `extra` fields (progress, budget) are added to the result."""

    def __init__(self, reason, **extra):
        super().__init__(reason)
        self.extra = extra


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


def _decimals(token):
    return len(token.partition('.')[2])


def number_supported(page_number, source_numbers):
    """True when the page's number is in the sources, at the page's own precision. The rule, in full:

    - An integer on the page (no decimal point) must equal a source number in value: 72 matches 72 and 72.0, never 72.4.
    - A decimal on the page, with d decimal places, matches a source number that has at least d decimal places and rounds to it
      (round half up) at d places: 0.81 matches 0.807160; 0.82 does not match 0.8149 (that rounds to 0.81); 0.12 does not match
      0.125 (half up gives 0.13).
    - A page number with more decimal places than the source number never matches it: 0.810 and 0.807 do not match 0.81.
    There is no other tolerance: a rounding is the only way a different-looking number passes."""
    try:
        with localcontext() as ctx:
            ctx.prec = 200
            page = Decimal(page_number)
            if '.' not in page_number:
                return any(Decimal(s) == page for s in source_numbers)
            places = _decimals(page_number)
            quantum = Decimal(1).scaleb(-places)
            return any(_decimals(s) >= places and Decimal(s).quantize(quantum, rounding=ROUND_HALF_UP) == page for s in source_numbers)
    except InvalidOperation:
        return False    # a number too long to compare is not accepted: the safe side of a check


def policy():
    path = judge.DESIGN_SCRIPTS.parent / 'references/execution-policy.json'
    block = json.loads(path.read_text(encoding='utf-8')).get('claim_gate')
    keys = ('max_judgments_per_run', 'max_input_tokens_per_run', 'chars_per_token', 'overhead_tokens_per_judgment',
            'span_cap_chars', 'section_context_chars', 'min_sentence_chars')
    if not isinstance(block, dict) or any(not isinstance(block.get(k), (int, float)) or block[k] <= 0 for k in keys):
        raise NotRun(f'execution-policy.json の claim_gate が読めない（{", ".join(keys)} が要る）')
    return block


def select_span(text, claim, cap):
    """The source text the model reads: the part of the source the claim is about, not the whole file. A source longer than `cap` is cut
    at line breaks into small chunks (about a third of the cap). A chunk ranks first by how many of the claim's numbers it supports
    (`number_supported`, so a page's 0.81 finds the chunk that holds 0.807160), then by the characters it shares with the claim; the
    best are kept, in source order, up to the cap. A cap on the text, not on the question: the model's cost follows what is sent.
    The mechanical number and quote checks use the whole text, never this selection."""
    if len(text) <= cap:
        return text
    size, chunks, cur = max(cap // 3, 1), [], ''
    for para in re.split(r'(?<=\n)', text):
        if cur and len(cur) + len(para) > size:
            chunks.append(cur)
            cur = ''
        cur += para
    if cur:
        chunks.append(cur)
    grams = {claim[i:i + 2] for i in range(len(claim) - 1)}
    wanted = numbers(claim)
    held = [numbers(c) for c in chunks]
    rank = sorted(range(len(chunks)),
                  key=lambda i: (-sum(number_supported(n, held[i]) for n in wanted), -sum(g in chunks[i] for g in grams), i))
    keep, used = [], 0
    for i in rank:
        if used + len(chunks[i]) + 3 <= cap:
            keep.append(i)
            used += len(chunks[i]) + 3
    return '\n…\n'.join(chunks[i] for i in sorted(keep))[:cap]


def _flag(fid, kind, code, text, bound, message, **extra):
    return {'id': fid, 'kind': kind, 'code': code, 'text': text[:80], 'bound_sha256': bound, 'message': message, **extra}


def _number_flags(item, scope, resolved):
    """A number on the page passes when ANY cited source holds it (see number_supported). A number that none holds is one finding
    for the sentence that names every source checked, not one near-duplicate finding per source."""
    if not resolved:
        return []
    text = item['text']
    have = set().union(*(numbers(src['text']) for src in resolved))
    missing = sorted((n for n in numbers(text) if not number_supported(n, have)), key=float)
    if not missing:
        return []
    refs = [src['ref'] for src in resolved]
    ident = _sha('\n'.join(sorted(refs)))[:8]    # one source: the same id as before, so recorded dispositions keep applying
    bound = _sha([text, refs[0], resolved[0]['text']]) if len(resolved) == 1 \
        else _sha([text, sorted([src['ref'], src['text']] for src in resolved)])
    where = refs[0] + ' に' if len(refs) == 1 else f'{" ・ ".join(refs)} のどれにも'
    return [_flag(f'mech:number-not-in-source:{scope}/{item["id"]}/{ident}', 'mechanical', 'number-not-in-source', text, bound,
                  f'数 {", ".join(missing)} が {where}無い' + (f'（引き先 {len(refs)} 件をすべて確かめた）' if len(refs) > 1 else ''),
                  ref=refs[0] if len(refs) == 1 else None, refs=refs, numbers=missing)]


def mechanical(items, scope):
    """-> [flag]. No model. A flag is a fact about the claim and its cited sources."""
    flags = []
    for item in items:
        text, sources = item['text'], item.get('sources') or []
        if not sources and item.get('kind') != 'sentence':
            flags.append(_flag(f'mech:no-proof:{scope}/{item["id"]}', 'mechanical', 'no-proof', text, _sha([text, 'no-proof']),
                               '根拠（proofs）が無い主張。根拠を付けるか、主張の一覧から外す（事実でない文は一覧に入れない）'))
        resolved = []
        for src in sources:
            base = f'{scope}/{item["id"]}/{_sha(src["ref"])[:8]}'
            span = src.get('text')
            if span is None:
                flags.append(_flag(f'mech:span-unresolved:{base}', 'mechanical', 'span-unresolved', text,
                                   _sha([text, src['ref'], src.get('unresolved')]),
                                   f'{src["ref"]} の中身を読めない（{src.get("unresolved") or "理由なし"}）。根拠の無い文として扱う',
                                   ref=src['ref']))
                continue
            resolved.append(src)
            quote = src.get('quote')
            if quote and _flat(quote) not in _flat(span):
                flags.append(_flag(f'mech:quote-not-in-source:{base}', 'mechanical', 'quote-not-in-source', text, _sha([text, src['ref'], span]),
                                   f'引用「{quote[:30]}」が {src["ref"]} に無い（作った引用）', ref=src['ref']))
        flags.extend(_number_flags(item, scope, resolved))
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


DISPOSITIONS_SHAPE = """期待する形（jev-dispositions.json）:
{
  "schema": 1,
  "dispositions": [
    {
      "id": "<所見の id（出力の flags[].id）>",
      "title": "<所見の文。今の文と照らすので、全文でも一部でもよい>",
      "state": "accepted | deferred",
      "reason": "<残す理由。空だと所見は open のまま>",
      "bound_sha256": "<所見の bound_sha256。文か根拠が変わると記録は外れる>"
    }
  ]
}
直した所見は記録せず、直す。"""


def dispositions_problems(doc):
    """-> [problem text]. Every way the file's shape is wrong, so it is fixed in one pass (not learned one error at a time).
    A record without a reason or a hash is not a shape problem: it loads and leaves its flag open (see disposition_state)."""
    if isinstance(doc, list):
        return ['配列だけが書かれている。{"schema": 1, "dispositions": [...]} で包む']
    if not isinstance(doc, dict):
        return ['最上位が object ではない。{"schema": 1, "dispositions": [...]} の形']
    out = []
    if doc.get('schema') != 1:
        out.append(f'schema が {json.dumps(doc.get("schema"), ensure_ascii=False)}。1 を書く')
    entries = doc.get('dispositions')
    if not isinstance(entries, list):
        out.append('dispositions が配列ではない（無いか、別の型）')
        return out
    seen = {}
    for n, d in enumerate(entries, 1):
        if not isinstance(d, dict):
            out.append(f'{n} 件目が object ではない')
            continue
        name = d['id'] if isinstance(d.get('id'), str) and d['id'].strip() else None
        who = f'{n} 件目' + (f'（{name}）' if name else '')
        if name is None:
            out.append(f'{who} に id が要る')
        elif name in seen:
            out.append(f'{who} の id が {seen[name]} 件目と重なっている（後のものが前のものを黙って置き換えてしまう）')
        else:
            seen[name] = n
        if d.get('state') not in STATES:
            out.append(f'{who} の state が「{d.get("state")}」。{" か ".join(STATES)} のどちらか')
        if not isinstance(d.get('title'), str) or not d['title'].strip():
            out.append(f'{who} に title が要る（どの文への記録かを照らすため）')
    return out


def read_dispositions(path):
    if not path or not Path(path).exists():
        return {}
    name = Path(path).name
    try:
        doc = json.loads(Path(path).read_text(encoding='utf-8'))
    except json.JSONDecodeError as exc:
        raise NotRun(f'{name} を JSON として読めない: {exc}\n{DISPOSITIONS_SHAPE}') from None
    problems = dispositions_problems(doc)
    if problems:
        raise NotRun(f'{name} に直すところが {len(problems)} 件ある:\n  - ' + '\n  - '.join(problems) + f'\n{DISPOSITIONS_SHAPE}')
    return {d['id']: d for d in doc['dispositions']}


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


def _step(pending, cfg):
    """The judgments one run may ask: a prefix of `pending`, in order, within both per-run ceilings. The ceilings are never exceeded:
    the step is measured the way `_estimate` measures (the result reports `_estimate(step)`), so what is reported is what was checked."""
    step, chars = [], 0
    for row in pending:
        size = len(json.dumps(row['input'], ensure_ascii=False))
        tokens = int((chars + size) / cfg['chars_per_token']) + int(cfg['overhead_tokens_per_judgment']) * (len(step) + 1)
        if len(step) + 1 > int(cfg['max_judgments_per_run']) or tokens > int(cfg['max_input_tokens_per_run']):
            break
        step.append(row)
        chars += size
    return step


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
        return _not_run(str(exc), **exc.extra)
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
        step = _step(pending, cfg)
        budget['est_input_tokens_this_run'] = _estimate(step, cfg)
        if not execute:
            plan = '' if len(step) == len(pending) else \
                f'（1 回の上限は {budget["max_judgments"]} 件・{budget["max_input_tokens"]} token。--execute は 1 回に {len(step)} 件ずつ問い、途中は partial で止まる。走らせ直すと続きから）'
            raise NotRun(f'台帳に無い判定が {budget["pending"]} 件ある（見積り {budget["est_input_tokens"]} token）{plan}。--execute で Jev に問う。問わずに合格にはしない')
        if not step:
            raise NotRun(f'1 件の判定（見積り {_estimate(pending[:1], cfg)} token）が 1 回の上限（{budget["max_input_tokens"]} token）を超える。'
                         f'問う文を短くするか、上限（execution-policy.json の claim_gate）を見直す。分けられない')
        _ledger_preflight(root)
        _acquire(root, rows, step, pol, jl, scope, usage_path, transport)
        ledger = judge.read_ledger(root)
        result = jl.evaluate(rows, ledger, policy=pol)
        left = len(result['uncovered'])
        if left and len(step) < len(pending):
            # A deliberate stop at the ceiling, not a failure: every answer is in the ledger and the rerun asks only what is left.
            progress = {'judged': len(rows) - left, 'total': len(rows), 'asked_now': len(step), 'remaining': left}
            raise NotRun(f'partial: {progress["judged"]} of {progress["total"]} judged（今回 {len(step)} 件・残り {left} 件）。'
                         f'--execute で走らせ直すと、残りだけを問う。全部の判定がそろうまで合格にしない', progress=progress, budget=budget)
        if left:
            raise NotRun(f'{left} 件の判定が台帳に無いまま（Jev の答えが足りない）。合格にしない')
    flags = list(mech)
    for w in result['warnings']:
        meta = by_hash[w['judgment_hash']]
        kind = w['id'].split(':', 1)[0]
        text = next(c['input']['text'] for c in rows if c['judgment_hash'] == w['judgment_hash'])
        flags.append(_flag(w['id'], 'jev', kind, text, meta['bound'], f'Jev: {kind} の score {w["score"]} が θ {w["theta"]} 以上',
                           ref=meta['ref'], score=w['score'], theta=w['theta']))
    return finish(flags, budget=budget, model=pol['model'])


def _ledger_preflight(root):
    """Check the ledger writer's own preconditions (judgment_ledger.py record/refresh) before paying for answers it would refuse."""
    judge._design_path()
    from design_author import design_dir, git_root
    layer_paths = judge.layer_paths
    try:
        top = git_root(str(root))
        design_dir(top)
        paths = [layer_paths.path(top, 'judgments'), layer_paths.path(top, 'resolved')]
    except (ValueError, OSError, layer_paths.LayerLayoutError) as exc:
        raise NotRun(f'判定台帳に書けない（{str(exc)[:160]}）。--repo は git の repo の root を渡す。Jev は呼んでいない') from None
    if any(p.is_symlink() for p in paths):
        raise NotRun('判定台帳か resolved のフォルダが symlink（台帳は書かない）。Jev は呼んでいない')


def _acquire(root, rows, pending, pol, jl, scope, usage_path, transport):
    jr = judge._jr()
    api = jr.api
    try:
        usage = Path(usage_path) if usage_path else api.default_usage_path()
        api.ensure_ledger(usage)
    except api.ClassificationError as exc:
        raise NotRun(f'Jev を呼べない（{exc}。使用量の台帳を用意できない）') from None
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
    p.add_argument('--usage-ledger', help='usage ledger path (default: per-machine state outside the skills tree, ${XDG_STATE_HOME:-~/.local/state}/own-design-author/jev-usage.json; JEV_USAGE_LEDGER overrides). The cap is per calendar month (UTC), set in execution-policy.json')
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
