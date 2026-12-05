"""outline: the thin record written before a deliverable (`ux/infoarch/directions/<id>.yaml`), checked here (token 0).

Its format is own-deliverable-route's (`assets/outline.template.yaml`). The page-against-outline comparison stays
there (`scripts/outline_check.mjs`: sections on the page, the action button, overflow, proofs on the page); this module
checks the file itself and what it points at, so that an outline placed in a repository is verified:

- the file: readable, the required fields, the file name is the `id`, ids are unique, no stray files;
- `type` is a type of own-deliverable-route (`direction_types` reads its `references/types/`), `sections` operate on that
  type's section ids (omit, move, add), `variant.base` is an outline of this repository, `variant.changes` names only
  the axes that route compares;
- `target`, `message.value`, `message.proofs`, `message.compares` that are ids exist in the positioning and are of the
  right kind; a proof may be a path inside the repository, which must exist; an entry written 「提案：…」 is allowed
  (the positioning does not have it yet, by design), counted and warned, and stops shipping (`proposal_entries`).

The name `outline` in the rest of this skill is the script's (v6 name kept: `m.outlines`, IA_OUTLINE_*); this one is
`direction` in code (`m.directions`, IA_DIRECTION_*) and `directions/` on disk. The retired v6 `outlines/` is never read
and a file left there still fails (check.py, IA_OUTLINE_RETIRED), whatever format it is in.
"""
from __future__ import annotations

import re
from pathlib import Path, PurePosixPath

import common  # noqa: F401  (puts the sibling skills' scripts on sys.path)
import layer_paths
import positioning_model as pm
import direction_types
from common import YamlError, load_yaml, validator_for

DIRECTORY = 'directions'
SCHEMA = 'direction.v1.schema.json'
PROPOSAL_MARKS = ('提案：', '提案:')
# The axes `variant.changes` may name: the exact vocabulary of own-deliverable-route's `diffLedgers` (AXIS_KEYS in
# scripts/outline_lib.mjs). Kept in step by test_direction.py, which reads that file.
CHANGE_AXES = ('message', 'message.value', 'message.id', 'sections', 'sections.order', 'sections.presence', 'action',
               'action.label')
SECTION_OPS = ('omit', 'move', 'add')  # the operations outline_lib.mjs `expectedSections` applies, in the order written
KIND = {'target': 'seg', 'value': 'val', 'proofs': 'prf', 'compares': 'alt'}
KIND_NAME = {'seg': 'セグメント', 'val': '提供価値', 'prf': '証拠', 'alt': '代替'}


def is_proposal(text):
    return isinstance(text, str) and text.strip().startswith(PROPOSAL_MARKS)


def fields(d):
    """[(where, kind, text)] of every reference an outline writes: target, message.value, proofs[i], compares[i]."""
    msg = d.get('message') or {}
    out = [('target', 'target', d.get('target')), ('message.value', 'value', msg.get('value'))]
    out += [(f'message.proofs[{i}]', 'proofs', p) for i, p in enumerate(msg.get('proofs') or [])]
    out += [(f'message.compares[{i}]', 'compares', c) for i, c in enumerate(msg.get('compares') or [])]
    return out


def proposal_entries(d):
    """[(where, text)] of the entries that are still written 「提案：…」. They are counted and warned while producing,
    and a deliverable whose outline has any does not ship (ia_ship, release)."""
    return [(where, text.strip()) for where, _, text in fields(d) if is_proposal(text)]


def summary(m):
    """{'directions': files read, 'proposals': proposal entries in the outlines that read}: what `check` reports as done."""
    return {'directions': len(m.direction_files), 'proposals': sum(len(proposal_entries(d)) for _, d in m.directions.values())}


# ---- loading ---------------------------------------------------------------------------------------------

def load(root, base, report):
    """-> ({id: (rel path, data)} of the outlines that passed the schema and are named by their id, [every file read]).

    A stray file or directory in directions/ fails (never silently ignored); editor and OS dotfiles are not declarations."""
    root, found, files, by_id = Path(root), {}, [], {}
    d = Path(base) / DIRECTORY
    validator = validator_for(SCHEMA)
    for f in sorted(d.iterdir()) if d.is_dir() else []:
        rel = f.relative_to(root)
        if f.name.startswith('.') and f.is_file():
            continue
        if f.is_dir() or f.suffix != '.yaml':
            report.add('fail', 'IA_DIRECTION_FILE', f'{f.name} は読まれない（{DIRECTORY}/<成果物 id>.yaml だけ。黙って無視しない）', rel)
            continue
        files.append(rel)
        try:
            data = load_yaml(f)
        except YamlError as exc:
            report.add('fail', 'IA_YAML', f'YAML として読めない: {exc}', rel)
            continue
        errs = pm.errors_of(validator, data)
        for e in errs:
            report.add('fail', 'IA_SCHEMA', e.message, rel, pointer='/' + '/'.join(map(str, e.absolute_path)))
        if errs:
            continue
        by_id.setdefault(data['id'], []).append(rel)
        if data['id'] != f.stem:
            report.add('fail', 'IA_DIRECTION_ID', f'{data["id"]!r} がファイル名 {f.stem!r} と違う', rel)
            continue
        found[data['id']] = (rel, data)
    for ident, rels in sorted(by_id.items()):
        if len(rels) > 1:
            report.add('fail', 'IA_DIRECTION_ID_DUPLICATE', f'id {ident!r} の outline が {len(rels)} つある: {[r.name for r in rels]}（1 成果物に 1 つ）',
                       rels[0])
    return found, files


# ---- checks -----------------------------------------------------------------------------------------------

def _repo_path(root, text):
    """-> None when `text` (a repo path, with an optional `repo:`) names something inside the repository, else why not."""
    raw = text.strip().removeprefix('repo:').strip()
    if not raw:
        return 'パスが空'
    if raw.startswith(('/', '~')) or PurePosixPath(raw).is_absolute() or re.match(r'[A-Za-z]:[\\/]', raw) or '\\' in raw:
        return f'repo の外を指す書き方（絶対パス・~・\\）: {raw}'
    if '..' in PurePosixPath(raw).parts:
        return f'repo の外へ出る .. を含む: {raw}'
    target = Path(root) / raw
    if not target.resolve().is_relative_to(Path(root).resolve()):
        return f'symlink が repo の外を指している: {raw}'
    if not target.exists():
        return f'repo に無い: {raw}'
    return None


def _check_reference(m, report, did, rel, where, kind, text):
    if is_proposal(text):
        report.add('warn', 'IA_DIRECTION_PROPOSAL',
                   f'{did}.{where} が提案の印のまま（positioning に無い。オーナーに positioning への追加を提案するか、決めて印を外す。印が残る間は出荷しない）',
                   rel, text=text.strip())
        return
    prefix = KIND[kind]
    matched = pm.ID_RE.fullmatch(text.strip())
    if matched:
        if matched.group(1) != prefix:
            report.add('fail', 'IA_DIRECTION_REF_INVALID',
                       f'{did}.{where} は {text.strip()} だが、ここに書けるのは{KIND_NAME[prefix]}の id（{prefix}-）', rel)
            return
        pm.check_reference(m, report, f'{did}.{where}', text.strip(), rel, from_proposed=True,
                           broken_code='IA_DIRECTION_REF_BROKEN', empty_code='IA_DIRECTION_REF_EMPTY')
        return
    if kind == 'proofs':
        why = _repo_path(m.root, text)
        if why:
            report.add('fail', 'IA_DIRECTION_PATH_MISSING', f'{did}.{where}: {why}（証拠の id（prf-）か repo のパスで書く）', rel)
        return
    report.add('fail', 'IA_DIRECTION_REF_INVALID',
               f'{did}.{where} は {text.strip()!r}。{KIND_NAME[prefix]}の id（{prefix}-）か、「提案：…」で書く', rel)


def _check_variant(m, report, did, rel, d):
    variant = d.get('variant') or {}
    for axis in variant.get('changes') or []:
        if axis not in CHANGE_AXES:
            report.add('fail', 'IA_DIRECTION_VARIANT_CHANGE',
                       f'{did}.variant.changes の「{axis}」は比べる軸でない（{", ".join(CHANGE_AXES)}）', rel)
    base = variant.get('base')
    if not base:
        return
    if base == did:
        report.add('fail', 'IA_DIRECTION_VARIANT_BASE', f'{did}.variant.base が自分自身', rel)
    elif base not in {p.stem for p in m.direction_files}:
        report.add('fail', 'IA_DIRECTION_VARIANT_BASE', f'{did}.variant.base の {base!r} という outline が {DIRECTORY}/ に無い', rel)
    else:
        seen, cur = {did}, base
        while cur:
            if cur in seen:
                report.add('fail', 'IA_DIRECTION_VARIANT_BASE', f'{did}.variant.base をたどると {cur!r} で輪になる（もとの版が決まらない）', rel)
                break
            seen.add(cur)
            cur = ((m.directions.get(cur) or (None, {}))[1].get('variant') or {}).get('base')


def _check_sections(report, did, rel, d, type_ids):
    """Apply omit / move / add in the order written to the type's section ids, as own-deliverable-route does; the first
    operation that cannot be applied is the finding (the rest would only cascade)."""
    order = list(type_ids)

    def fail(n, why):
        report.add('fail', 'IA_DIRECTION_SECTIONS', f'{did}.sections の {n} 番目: {why}（ここで止めた。型の節: {", ".join(type_ids)}）', rel)
        return False

    def place(n, arg):
        anchors = [k for k in ('after', 'before') if k in arg]
        if len(anchors) != 1:
            return fail(n, 'after か before のどちらか 1 つだけが要る')
        anchor = arg[anchors[0]]
        if anchor not in order:
            return fail(n, f'位置の基準 {anchor!r} が、ここまでの並びに無い')
        order.insert(order.index(anchor) + (anchors[0] == 'after'), arg['id'])
        return True

    for n, op in enumerate(d.get('sections') or [], 1):
        if not isinstance(op, dict) or len(op) != 1:
            return fail(n, f'「{" / ".join(SECTION_OPS)}」のどれか 1 つだけを書く')
        (name, arg), = op.items()
        if name not in SECTION_OPS:
            return fail(n, f'操作「{name}」は読めない（{" / ".join(SECTION_OPS)} だけ）')
        if name == 'omit':
            if not isinstance(arg, str) or arg not in order:
                return fail(n, f'omit する節 {arg!r} が、ここまでの並びに無い')
            order.remove(arg)
            continue
        if not isinstance(arg, dict) or not isinstance(arg.get('id'), str):
            return fail(n, f'{name} は {{id, after か before}} の形で書く')
        if name == 'move':
            if arg['id'] not in order:
                return fail(n, f'move する節 {arg["id"]!r} が、ここまでの並びに無い')
            order.remove(arg['id'])
        elif arg['id'] in order:
            return fail(n, f'add する節 {arg["id"]!r} は、ここまでの並びに既にある（新しい id にする）')
        if not place(n, arg):
            return


def check(m, report, *, types_dir=None):
    """Every outline of the repository (m.directions). Zero outlines is not an error and reads no type file."""
    if not m.directions:
        return
    where = layer_paths.rel('infoarch', DIRECTORY)
    try:
        types = direction_types.load(types_dir)
    except direction_types.TypesError as exc:
        types = None
        report.add('fail', 'IA_DIRECTION_TYPES', f'outline の type を確かめられない: {exc}', where)
    for did, (rel, d) in sorted(m.directions.items()):
        if types is not None:
            if d['type'] not in types:
                report.add('fail', 'IA_DIRECTION_TYPE_UNKNOWN',
                           f'{did}.type の {d["type"]!r} は型にない（own-deliverable-route の型: {", ".join(sorted(types))}）', rel)
            else:
                _check_sections(report, did, rel, d, types[d['type']])
        for field, kind, text in fields(d):
            _check_reference(m, report, did, rel, field, kind, text)
        _check_variant(m, report, did, rel, d)
