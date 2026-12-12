"""Staged review, the Jev stage: claims against the source they cite (stage 0, before building) and the rendered
page's sentences (stage 2, after the mechanical gate, before the LLM judges).

Input is a claim set (schema 1) that a collector wrote: `own-deliverable-route/scripts/claim_gate.mjs` reads the outline's
`claims.json` or the built page's `data-proof` marks and resolves each cited source to its text. This module never reads the
page or the repository's sources itself; it only decides, in this order:

1. Mechanical, no model: every cited source resolves to text; an exact `quote`, when given, occurs in it; every number in
   the claim occurs in at least one cited source (see number_supported: rounding at the page's own precision, nothing looser). A claim that fails is flagged and Jev is not asked (the staged order: mechanical, then Jev).
2. Jev, through own-design-author's existing client (`judgment_run`), policy (`judgment-policy.json`: model pin, theta,
   prompts) and ledger (`ux/judgments.json`). One Noul per claim and kind (contradicted / unsupported-overclaim), asked over the
   UNION of the claim's cited sources (their spans concatenated within span_cap_chars, each labelled by its ref), and, on a page,
   one per sentence and page kind (unmarked sample / dropped condition / absolute wording). A claim that cites a code file is not
   sent to Jev (the extensions are policy: `code_source_extensions`): only the mechanical checks cover it, and the result says so
   (`jev_skipped`). The dropped-condition and absolute-wording questions are asked only of a sentence that makes an offer or a
   claim and is not an interactive label (policy: `offer_or_claim`, `interactive_*`). The ledger key is the content hash of the
   claim and its context, so an unchanged sentence is never asked twice. The ledger is committed, so it keeps hashes, never the
   page's, the sources' or the section's text (see judgment_ledger.redact_ledger). A ledger written by an earlier version still holds
   text, and a run in which every judgment is already cached never reaches a write: with --execute the run first rewrites it through
   `judgment_ledger.py redact` (verdicts and scores proven unchanged), and the result says how many rows hold text (`ledger`).
3. Advisory until proven. A mechanical flag blocks until it is fixed or a disposition records why it stays
   (`jev-dispositions.json`, the shape of the audit's `audit-dispositions.json`, bound to the flagged text by hash so editing
   the sentence reopens it). A Jev flag (a score at or above theta) blocks only when its kind is in the policy's `blocking_kinds`,
   and a kind may be listed only with a recorded precision measurement (see `promoted_kinds`); every other Jev flag is advisory:
   listed, never exit 1, handed to the judges as a place to look. A listed kind without valid evidence is a config error (exit 2).

Exit codes: 0 no open blocking flag (open advisory flags may remain: `open_advisory`); 1 an open blocking flag; 2 not run (no
key, service down, nothing to judge, uncached judgments without --execute, bad input, bad promotion config, or partial). 2 is never
a pass: required_runs.mjs reads it as "Jev 未実行" and says so.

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
from pathlib import Path, PurePosixPath

import judge

CLAIM_KINDS = ('claim-contradicted', 'claim-unsupported-overclaim')
# Asked per claim x source until the union redesign; their ledger rows for a scope are dropped, never asked again.
RETIRED_CLAIM_KINDS = ('claim-unsupported', 'claim-overclaim')
# The shape of the question asked (context layout and what is judged). Precision evidence is bound to it: change what a question
# is made of and the measurement no longer describes it.
QUESTION_DESIGN = 2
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


POLICY_PATH = judge.DESIGN_SCRIPTS.parent / 'references/execution-policy.json'


def _strings(value):
    return isinstance(value, list) and all(isinstance(v, str) and v.strip() for v in value)


def policy():
    block = json.loads(POLICY_PATH.read_text(encoding='utf-8')).get('claim_gate')
    keys = ('max_judgments_per_run', 'max_input_tokens_per_run', 'chars_per_token', 'overhead_tokens_per_judgment',
            'span_cap_chars', 'section_context_chars', 'min_sentence_chars')
    if not isinstance(block, dict) or any(not isinstance(block.get(k), (int, float)) or block[k] <= 0 for k in keys):
        raise NotRun(f'execution-policy.json の claim_gate が読めない（{", ".join(keys)} が要る）')
    problems = policy_problems(block)
    if problems:
        raise NotRun('execution-policy.json の claim_gate に直すところがある: ' + ' ／ '.join(problems))
    return block


def policy_problems(block):
    """-> [problem]. The shape of the keys the redesign added; a missing or malformed one stops the run (exit 2) instead of
    turning a rule off quietly (an empty code-extension list would send code to the model, a missing term list would ask nothing)."""
    out = []
    exts = block.get('code_source_extensions')
    if not _strings(exts) or any(not e.startswith('.') for e in exts):
        out.append('code_source_extensions は "." で始まる拡張子の配列')
    rule = block.get('offer_or_claim')
    if not isinstance(rule, dict) or not isinstance(rule.get('digit'), bool) or not _strings(rule.get('terms')):
        out.append('offer_or_claim は {"digit": bool, "terms": [文字列…]}')
    for key in ('interactive_tags', 'interactive_roles', 'interactive_attrs'):
        if not _strings(block.get(key)):
            out.append(f'{key} は文字列の配列')
    adv = block.get('advisory')
    if not isinstance(adv, dict) or any(not isinstance(adv.get(k), int) or isinstance(adv.get(k), bool) or adv[k] <= 0
                                        for k in ('handoff_max_pointers', 'handoff_text_chars')):
        out.append('advisory に handoff_max_pointers と handoff_text_chars（正の整数）が要る')
    if not _strings(block.get('blocking_kinds')) :
        out.append('blocking_kinds は種類の名前の配列（既定は空）')
    promo = block.get('promotion')
    if (not isinstance(promo, dict) or not isinstance(promo.get('min_precision'), (int, float)) or not 0 < promo['min_precision'] <= 1
            or not isinstance(promo.get('min_positives'), int) or isinstance(promo.get('min_positives'), bool) or promo['min_positives'] <= 0
            or not isinstance(promo.get('evidence_dir'), str) or not promo['evidence_dir'].strip()):
        out.append('promotion に min_precision（0 より大きく 1 以下）・min_positives（正の整数）・evidence_dir が要る')
    return out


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


def _ref_path(ref):
    r = (ref or '').strip()
    if r.startswith('repo:'):
        r = r[len('repo:'):]
    return re.split(r'[#?]', r, maxsplit=1)[0]


def code_like(ref, cfg):
    """True when a cited source is code, by the extension of its path (a `#item` or `?query` is not part of it). The list is the
    policy's (`code_source_extensions`), never this module's."""
    ext = PurePosixPath(_ref_path(ref)).suffix.lower()
    return bool(ext) and ext in {e.lower() for e in cfg['code_source_extensions']}


def makes_offer_or_claim(text, cfg):
    """True when a sentence holds a digit or one of the policy's offer / claim terms (`offer_or_claim`). A call-to-action label
    and an audience line have neither: the dropped-condition and absolute-wording questions are not asked of them."""
    rule = cfg['offer_or_claim']
    flat = unicodedata.normalize('NFKC', text or '').lower()
    if rule['digit'] and re.search(r'\d', flat):
        return True
    return any(unicodedata.normalize('NFKC', term).lower() in flat for term in rule['terms'])


def _shares(sizes, avail):
    """Split `avail` characters among sources of the given sizes: a source that fits its fair share keeps all of it, and what it
    leaves unused goes to the longer ones (so a short source is never cut to make room for a long one)."""
    budgets = [0] * len(sizes)
    left = avail
    order = sorted(range(len(sizes)), key=lambda i: sizes[i])
    for n, i in enumerate(order):
        take = min(sizes[i], left // (len(order) - n))
        budgets[i] = take
        left -= take
    return budgets


def union_context(item, srcs, cfg):
    """The one source the model reads for a claim: the cited sources' spans (see select_span) concatenated, each labelled by its
    ref, within span_cap_chars in all. The model is told to read them together: a fact that one source lacks and another has is
    stated."""
    cap = int(cfg['span_cap_chars'])
    labels = [f'[{src["ref"]}]\n' for src in srcs]
    sep = '\n\n'
    avail = max(cap - sum(map(len, labels)) - len(sep) * (len(srcs) - 1), len(srcs))
    budgets = _shares([len(src['text']) for src in srcs], avail)
    parts = [label + select_span(src['text'], item['text'], max(b, 1)) for label, src, b in zip(labels, srcs, budgets)]
    ctx = {'source': {'refs': [src['ref'] for src in srcs], 'span': sep.join(parts)[:cap]}}
    scopes = {src['ref']: src['scope'] for src in srcs if src.get('scope')}
    if scopes:
        ctx['proof_scope'] = scopes
    return ctx


def _flag(fid, kind, code, text, bound, message, **extra):
    return {'id': fid, 'kind': kind, 'code': code, 'text': text[:80], 'bound_sha256': bound, 'message': message, **extra}


def _bound(text, resolved):
    """What a recorded disposition is bound to: the sentence and the text of every source it was checked against. One source keeps
    the formula recorded dispositions were bound with before the union."""
    if len(resolved) == 1:
        return _sha([text, resolved[0]['ref'], resolved[0]['text']])
    return _sha([text, sorted([src['ref'], src['text']] for src in resolved)])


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
    bound = _bound(text, resolved)
    where = refs[0] + ' に' if len(refs) == 1 else f'{" ・ ".join(refs)} のどれにも'
    return [_flag(f'mech:number-not-in-source:{scope}/{item["id"]}/{ident}', 'mechanical', 'number-not-in-source', text, bound,
                  f'数 {", ".join(missing)} が {where}無い' + (f'（引き先 {len(refs)} 件をすべて確かめた）' if len(refs) > 1 else ''),
                  ref=refs[0] if len(refs) == 1 else None, refs=refs, numbers=missing)]


def _is_url(ref):
    return bool(re.match(r'https?://', (ref or '').strip(), re.IGNORECASE))


def mechanical_detail(items, scope):
    """-> ([flag], [cleared]). No model. A flag is a fact about the claim and its cited sources.

    An unresolved URL is not a finding when the claim's other cited sources resolve the claim (the union, like the number check):
    at least one source has text, every number is held by them together, and no resolved source fails its quote. Not when the URL
    itself carries a quote (nothing could check it), and never for a repo path that cannot be read (that is a broken reference, not
    a page that was not fetched). What was cleared is returned, so the report can name it."""
    flags, cleared = [], []
    for item in items:
        text, sources = item['text'], item.get('sources') or []
        if not sources and item.get('kind') != 'sentence':
            flags.append(_flag(f'mech:no-proof:{scope}/{item["id"]}', 'mechanical', 'no-proof', text, _sha([text, 'no-proof']),
                               '根拠（proofs）が無い主張。根拠を付けるか、主張の一覧から外す（事実でない文は一覧に入れない）'))
        resolved, per_source, url_flags = [], [], []
        for src in sources:
            base = f'{scope}/{item["id"]}/{_sha(src["ref"])[:8]}'
            span = src.get('text')
            if span is None:
                flag = _flag(f'mech:span-unresolved:{base}', 'mechanical', 'span-unresolved', text,
                             _sha([text, src['ref'], src.get('unresolved')]),
                             f'{src["ref"]} の中身を読めない（{src.get("unresolved") or "理由なし"}）。根拠の無い文として扱う',
                             ref=src['ref'])
                per_source.append(flag)
                if _is_url(src['ref']) and not src.get('quote'):
                    url_flags.append(flag)
                continue
            resolved.append(src)
            quote = src.get('quote')
            if quote and _flat(quote) not in _flat(span):
                per_source.append(_flag(f'mech:quote-not-in-source:{base}', 'mechanical', 'quote-not-in-source', text,
                                        _sha([text, src['ref'], span]), f'引用「{quote[:30]}」が {src["ref"]} に無い（作った引用）', ref=src['ref']))
        number_flags = _number_flags(item, scope, resolved)
        if url_flags and resolved and not number_flags and not any(f['code'] == 'quote-not-in-source' for f in per_source):
            cleared.append({'id': item['id'], 'refs': [f['ref'] for f in url_flags], 'by': [src['ref'] for src in resolved]})
            per_source = [f for f in per_source if f not in url_flags]
        flags.extend(per_source)
        flags.extend(number_flags)
    return flags, cleared


def mechanical(items, scope):
    """-> [flag]. See mechanical_detail."""
    return mechanical_detail(items, scope)[0]


def plan(items, scope, jl, pol, cfg):
    """-> ([(candidate, flag fields)], skipped). Ids are stable per place (so a changed sentence supersedes its old row).

    A claim is asked once per kind over the union of its cited sources. A claim with any code-like source is not asked at all (the
    union would lack the code's half, and a verdict on it is the per-source mistake again); it is listed in `skipped`. A page
    sentence is asked the dropped-condition and absolute-wording questions only when it makes an offer or a claim and is not an
    interactive label; the unmarked-sample question is asked of every sentence."""
    out = []
    skipped = {'code_source': [], 'interactive_label': 0, 'no_offer_or_claim': 0}
    for item in items:
        text = item['text']
        sources = item.get('sources') or []
        resolved = [src for src in sources if src.get('text') is not None]
        codes = [src['ref'] for src in sources if code_like(src['ref'], cfg)]
        if codes and sources:
            skipped['code_source'].append({'id': item['id'], 'text': text[:80], 'refs': codes,
                                           'why': 'コードの引き先は Jev に送らない（機械の検査だけで確かめる）'})
        elif resolved:
            ctx = union_context(item, resolved, cfg)
            for kind in CLAIM_KINDS:
                out.append((jl.candidate(kind, f'{scope}/{item["id"]}', text, ctx, policy=pol),
                            {'ref': resolved[0]['ref'] if len(resolved) == 1 else None, 'refs': [src['ref'] for src in resolved],
                             'bound': _bound(text, resolved)}))
        if item.get('kind') == 'sentence':
            marks = item.get('marks') or {}
            section = item.get('section_text') or ''
            ctxs = {'page-unmarked-sample': {'marks': {'proof': bool(marks.get('proof')), 'sample': bool(marks.get('sample'))}},
                    'page-dropped-condition': {'section': item.get('section'), 'section_text': section[:int(cfg['section_context_chars'])]},
                    'page-absolute-wording': {}}
            asked = list(PAGE_KINDS)
            if item.get('interactive'):
                skipped['interactive_label'] += 1
                asked = ['page-unmarked-sample']
            elif not makes_offer_or_claim(item.get('text_outside_controls', text), cfg):    # a control's words never make an offer
                skipped['no_offer_or_claim'] += 1
                asked = ['page-unmarked-sample']
            for kind in asked:
                out.append((jl.candidate(kind, f'{scope}/{item["id"]}', text, ctxs[kind], policy=pol),
                            {'ref': None, 'refs': [], 'bound': _sha([text, ctxs[kind]])}))
    return out, skipped


def candidates(items, scope, jl, pol, cfg):
    """-> [(candidate, flag fields)]. See plan."""
    return plan(items, scope, jl, pol, cfg)[0]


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


def _read_evidence(path):
    try:
        return json.loads(Path(path).read_text(encoding='utf-8')), None
    except FileNotFoundError:
        return None, '測定の記録が無い'
    except (OSError, json.JSONDecodeError) as exc:
        return None, f'測定の記録を読めない（{type(exc).__name__}）'


def evidence_problems(kind, doc, promo, pol, jl):
    """-> [problem]. Everything the gate checks about a precision measurement before a kind may block. The numbers are recomputed
    from the counts, never taken from the file's own `precision`; the labels, the model, theta, the question's shape and the
    kind's prompt must be the ones asked now (a measurement of another question says nothing about this one)."""
    if not isinstance(doc, dict):
        return ['測定の記録が object ではない']
    out = []
    if doc.get('status') not in ('measured', 'unmeasurable'):
        out.append(f'status が {doc.get("status")!r}（測れた記録だけ。この種類が測れたかは下で見る）')
    if doc.get('question_design') != QUESTION_DESIGN:
        out.append(f'質問の作りが違う（記録は {doc.get("question_design")!r}、今は {QUESTION_DESIGN}。今の質問で測り直す）')
    if doc.get('model') != pol['model'] or doc.get('theta') != pol['theta']:
        out.append(f'model・theta が今と違う（記録 {doc.get("model")!r}・{doc.get("theta")!r}、今 {pol["model"]!r}・{pol["theta"]!r}）')
    labels = doc.get('labels')
    if (not isinstance(labels, dict) or not isinstance(doc.get('pairs'), int) or doc['pairs'] <= 0
            or labels.get('person') != doc['pairs'] or labels.get('ai') or labels.get('unspecified')):
        out.append(f'ラベルが全部 person のものではない（記録 {labels!r}。AI の付けたラベル・書き手の分からないラベルは昇格の根拠にならない）')
    row = (doc.get('kinds') or {}).get(kind)
    if not isinstance(row, dict) or not all(isinstance(row.get(k), int) and not isinstance(row.get(k), bool) for k in ('tp', 'fp', 'fn', 'tn')):
        out.append(f'{kind} の tp・fp・fn・tn が無い')
        return out
    tp, fp, fn = row['tp'], row['fp'], row['fn']
    if row.get('measurable') is not True:
        out.append(f'{kind} は測れていない（正例か負例が 0 件）')
    positives = tp + fn
    if positives < promo['min_positives']:
        out.append(f'正例が {positives} 件（{promo["min_positives"]} 件以上が要る）')
    if tp + fp == 0:
        out.append('1 件も flag していない（precision が出ない）')
    else:
        precision = tp / (tp + fp)
        if precision < promo['min_precision']:
            out.append(f'precision {precision:.2f}（{promo["min_precision"]} 以上が要る）')
        if isinstance(row.get('precision'), (int, float)) and abs(row['precision'] - precision) > 1e-9:
            out.append(f'記録の precision {row["precision"]} が数え直した値 {precision:.4f} と合わない（手で書き換えた記録は使わない）')
    if row.get('prompt_sha256') != jl.prompt_digest(pol, kind):
        out.append('この種類の質問文（prompt）が、測ったときと違う（今の質問で測り直す）')
    return out


def promoted_kinds(cfg, pol, jl):
    """The Jev kinds whose findings block: the policy's `blocking_kinds`, each backed by a valid precision measurement
    (`<evidence_dir>/<kind>.json`, claim_precision.py output). Any listed kind without valid evidence raises NotRun (exit 2): a
    config error is never a silent block and never a silent pass."""
    listed = list(cfg['blocking_kinds'])
    if not listed:
        return frozenset()
    promo = cfg['promotion']
    base = Path(promo['evidence_dir'])
    if not base.is_absolute():
        base = POLICY_PATH.parent / base
    problems = []
    if len(set(listed)) != len(listed):
        problems.append('blocking_kinds に同じ種類が重なっている')
    for kind in dict.fromkeys(listed):
        if kind not in CLAIM_KINDS:
            problems.append(f'{kind}: 昇格できない種類（測る道具があるのは {", ".join(CLAIM_KINDS)}）')
            continue
        doc, why = _read_evidence(base / f'{kind}.json')
        found = [why] if why else evidence_problems(kind, doc, promo, pol, jl)
        problems.extend(f'{kind}: {p}' for p in found)
    if problems:
        raise NotRun('blocking_kinds の設定に、測定の証拠が足りない・合わないものがある（設定の誤りなので止める。黙って止めにも通しにもしない）: '
                     + ' ／ '.join(problems))
    return frozenset(listed)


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
    kinds = set(CLAIM_KINDS) | set(RETIRED_CLAIM_KINDS) | set(PAGE_KINDS)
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


def _text_rows(root):
    """-> (ledger rows, rows that still hold the text they judged) of the shared ledger; None when there is no ledger or it cannot be read.
    Read only: a ledger that cannot be read is the business of the stage that needs it, not of this count."""
    try:
        jl = judge._jl()
        ledger = judge.read_ledger(root)
        if ledger is None:
            return None
        return len(ledger['rows']), jl.stored_text_rows(ledger)
    except (ValueError, KeyError, TypeError, OSError, RuntimeError):
        return None


def _redact_stored_text(root):
    """Rewrite the shared ledger without the text its rows hold, through own-design-author's recorder (its lock and checks): the verdicts and
    scores stay, and the recorder proves it before it writes. -> (None, the proof line) when done, else (the reason it was refused, None):
    the run goes on, because a write of its own may still clear the text."""
    proc = subprocess.run([sys.executable, str(judge.DESIGN_SCRIPTS / 'judgment_ledger.py'), 'redact', '--repo', str(root), '--write'],
                          capture_output=True, text=True, check=False)
    try:
        out = json.loads(proc.stdout)
    except json.JSONDecodeError:
        return 'judgment_ledger.py redact が JSON を返さない', None
    if proc.returncode != 0:
        return str(out.get('error') or 'refused')[:200], None
    return None, out.get('proof')


def run(root, claim_set, *, dispositions=None, execute=False, usage_path=None, transport=None):
    """-> result dict with `exit_code`. Never raises for a stage that could not run: that is status not-run, exit 2.

    The ledger is committed, so it must hold no page text. Every result carries `ledger` ({rows, rows_with_text, redacted_rows}) and, while
    rows still hold text, `ledger_warning`. With `execute` the run first rewrites a ledger that holds text without it, also when every
    judgment is already cached (nothing pending reaches a write of its own); a ledger that still holds text at the end is a not-run, never a pass."""
    root = Path(root)
    before = _text_rows(root)
    refused, proof = _redact_stored_text(root) if execute and before and before[1] else (None, None)
    try:
        out = _run(root, claim_set, dispositions, execute, usage_path, transport)
    except NotRun as exc:
        out = _not_run(str(exc), **exc.extra)
    except (ValueError, KeyError, TypeError, OSError) as exc:
        out = _not_run(f'入力が読めない・台帳が使えない: {type(exc).__name__}: {str(exc)[:160]}')
    after = _text_rows(root)
    if after is None:
        return out
    rows, left = after
    out['ledger'] = {'rows': rows, 'rows_with_text': left, 'redacted_rows': max(0, before[1] - left) if execute and before else 0,
                     **({'redact_proof': proof} if proof else {})}
    if left:
        jl = judge._jl()
        out['ledger_warning'] = jl.stored_text_message(left) + (f'（redact を試みたが断られた: {refused}）' if refused else '')
        if execute:
            out = _not_run(out['ledger_warning'], **{k: v for k, v in out.items() if k not in ('status', 'exit_code', 'reason')})
    return out


def _run(root, cs, dispositions_path, execute, usage_path, transport):
    if not isinstance(cs, dict) or cs.get('schema') != 1 or not isinstance(cs.get('items'), list) or not cs.get('scope'):
        raise NotRun('claim set の形が違う（schema 1・scope・items）')
    scope, items = str(cs['scope']), cs['items']
    cfg = policy()
    jl = judge._jl()
    pol = jl.load_policy()
    blocking = promoted_kinds(cfg, pol, jl)    # a bad promotion config stops here, before anything is judged or paid for
    dispositions = read_dispositions(dispositions_path)
    counts = {'items': len(items), 'sources': sum(len(i.get('sources') or []) for i in items)}

    def finish(flags, **extra):
        # A mechanical flag, and a Jev flag of a promoted kind, block. Any other Jev flag is advisory: listed, never exit 1.
        for f in flags:
            f['state'], f['why'] = disposition_state(f, dispositions)
            f['blocking'] = f['kind'] == 'mechanical' or f['code'] in blocking
        blocked = [f for f in flags if f['state'] == 'open' and f['blocking']]
        advisory = [f for f in flags if f['state'] == 'open' and not f['blocking']]
        return {'status': 'open-flags' if blocked else 'advisory' if advisory else 'clean', 'exit_code': 1 if blocked else 0,
                'scope': scope, 'mode': cs.get('mode'), 'counts': counts, 'flags': flags, 'open': len(blocked),
                'open_advisory': len(advisory), 'blocking_kinds': sorted(blocking), **extra}

    mech, cleared = mechanical_detail(items, scope)
    if any(disposition_state(f, dispositions)[0] == 'open' for f in mech):
        return finish(mech, jev='skipped: 機械の検査に open の所見がある（先に直す。Jev はその後）', cleared_unresolved=cleared)

    cands, skipped = plan(items, scope, jl, pol, cfg)
    if not cands:
        raise NotRun('Jev に問う対象が 0 件（根拠のある主張も、判定する文も無い。コードの引き先の主張は Jev に送らない）。0 件は合格にしない',
                     jev_skipped=skipped, cleared_unresolved=cleared)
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
            rerun = '' if len(step) == len(pending) else \
                f'（1 回の上限は {budget["max_judgments"]} 件・{budget["max_input_tokens"]} token。--execute は 1 回に {len(step)} 件ずつ問い、途中は partial で止まる。走らせ直すと続きから）'
            raise NotRun(f'台帳に無い判定が {budget["pending"]} 件ある（見積り {budget["est_input_tokens"]} token）{rerun}。--execute で Jev に問う。問わずに合格にはしない')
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
                           ref=meta['ref'], refs=meta['refs'], score=w['score'], theta=w['theta']))
    return finish(flags, budget=budget, model=pol['model'], jev_skipped=skipped, cleared_unresolved=cleared)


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
