"""The opt-in thin layer: `thin_layer: true` in ux/design/design.yaml.

A thin-layer repository keeps in ux/design/ the brand core, the tokens, the per-medium sizes and its own deviations, and
nothing per item. Every generic check still runs, from the floor the skill supplies (item_checks.thin_floor, pinned in
references/thin-floor.json). A repository writes only where it deviates from the floor:

- `deviations`: [{id, check, scope, reason, rule?}]. One deviation suppresses one collected check inside its scope
  ({targets?: [rendered target labels or "*"], selectors?: [CSS selectors; the element or anything inside it]}). It is an
  approval target (`ds:web:deviation:<id>`), and blocks `--ship` until the owner approves it. `rule` names the repository
  rule (a count/text/style rule in checks/*.yaml) that measures what the repository does instead; the rule's definition is
  part of the approved hash.
- `adopted_rules`: repository rules from checks/*.yaml that are measured on every page. A rule file that no deviation,
  prohibition or adoption names is not measured, and L0 says how many.

This module holds the pure parts (validation, the manifest block, per-page verification). check_design in
design_author.py wires them in; web_check.verify_items runs `verify` on the rendered pages."""
import re

import item_checks
from dtcg import value_hash

SWITCH_KEYS = ('deviations', 'adopted_rules')
DEVIATION_FIELDS = {'id', 'check', 'scope', 'reason', 'rule'}
SCOPE_FIELDS = {'targets', 'selectors'}
KEBAB = re.compile(r'[a-z0-9][a-z0-9-]*')
DEVIATION_KEY = 'ds:web:deviation:'


def enabled(config):
    """True when the repository opted in. Absent and `false` are the same: the item format, untouched."""
    value = config.get('thin_layer', False)
    if not isinstance(value, bool):
        raise ValueError('THIN_LAYER_SWITCH: thin_layer must be true or false (leave it out to stay in the item format)')
    if not value and set(config) & set(SWITCH_KEYS):
        raise ValueError('THIN_LAYER_OFF: deviations and adopted_rules exist only with thin_layer: true')
    return value


def reject_items(config):
    """No mixed mode: a thin-layer repository has no per-item state at all."""
    for key in ('items', 'retired_items'):
        value = config.get(key)
        if value:
            raise ValueError(f'THIN_LAYER_ITEMS: {key} must be absent or empty in thin-layer mode '
                             f'({len(value) if hasattr(value, "__len__") else "some"} entries); per-item state is not read. '
                             'design-author migrate-thin writes the thin design.yaml')


def adopted_rules(config, rules):
    value = config.get('adopted_rules', [])
    if not isinstance(value, list) or any(not isinstance(v, str) or not v for v in value):
        raise ValueError('adopted_rules must be a list of rule ids')
    if len(set(value)) != len(value):
        raise ValueError('adopted_rules: duplicate rule id')
    for ident in value:
        if ident not in rules:
            raise ValueError(f'adopted_rules: unknown rule {ident} (declare it in checks/*.yaml)')
        if rules[ident]['kind'] == 'judgment':
            raise ValueError(f'adopted_rules: rule {ident} is a judgment statement; only rules that code measures can be adopted')
    return list(value)


def _scope(ident, scope):
    if not isinstance(scope, dict) or not scope or set(scope) - SCOPE_FIELDS:
        raise ValueError(f'deviation {ident}: scope must be {{targets?, selectors?}} with at least one of them (no scope means no deviation)')
    for key in scope:
        value = scope[key]
        if not isinstance(value, list) or not value or any(not isinstance(v, str) or not v.strip() for v in value):
            raise ValueError(f'deviation {ident}: scope {key} must be a non-empty list of non-empty strings')
    return {key: list(scope[key]) for key in sorted(scope)}


def deviations(config, rules, labels=None):
    """Validate the repository's deviations. -> (rows as written, {id: approval hash}, rows for the browser).
    `labels`: the rendered targets validation.json declares (None when there is no validation.json yet)."""
    rows = config.get('deviations', [])
    if not isinstance(rows, list):
        raise ValueError('deviations must be a list')
    floor = item_checks.thin_floor()
    collected = set(floor['collected'])
    seen, out, hashes, flat = set(), [], {}, []
    for row in rows:
        if not isinstance(row, dict) or set(row) - DEVIATION_FIELDS:
            raise ValueError(f'deviation: unknown field (allowed: {", ".join(sorted(DEVIATION_FIELDS))})')
        ident = row.get('id')
        if not isinstance(ident, str) or not KEBAB.fullmatch(ident):
            raise ValueError('deviation: id must be lower-case kebab-case')
        if ident in seen:
            raise ValueError(f'deviation: duplicate id {ident}')
        seen.add(ident)
        check = row.get('check')
        if check not in floor['checks']:
            raise ValueError(f'deviation {ident}: unknown check {check!r} (it must be a floor check; see references/thin-floor.json)')
        if check not in collected:
            raise ValueError(f'deviation {ident}: check {check} is gated by L2 (its failure stops the render itself); '
                             'deviations apply to the collected checks only')
        if not isinstance(row.get('reason'), str) or not row['reason'].strip():
            raise ValueError(f'deviation {ident}: reason is required (say why this repository deviates)')
        if 'scope' not in row:
            raise ValueError(f'deviation {ident}: scope is required')
        scope = _scope(ident, row['scope'])
        rule = row.get('rule')
        if rule is not None:
            if rule not in rules:
                raise ValueError(f'deviation {ident}: unknown rule {rule}')
            if rules[rule]['kind'] not in item_checks.PAGE_KINDS - {'judgment'}:
                raise ValueError(f'deviation {ident}: rule {rule} must be a page rule (count, text or style) that code measures')
        if labels is not None:
            unknown = sorted(t for t in scope.get('targets', []) if t != '*' and t not in labels)
            if unknown:
                raise ValueError(f'deviation {ident}: scope target {unknown[0]} is not a rendered target '
                                 f'(validation.json renders: {", ".join(sorted(labels))}; "*" means every target)')
        out.append(dict(row))
        hashes[ident] = value_hash({'id': ident, 'check': check, 'scope': scope, 'reason': row['reason'], 'rule': rule,
                                    'definition': rules[rule] if rule else None})
        flat.append({'id': ident, 'check': check, 'targets': scope.get('targets'), 'selectors': scope.get('selectors')})
    return out, hashes, flat


def referenced_rules(adopted, prohibition_rows, deviation_rows):
    """The rule ids a thin-layer repository has chosen to measure: adopted, prohibited or named by a deviation."""
    return set(adopted) | {r['rule'] for r in prohibition_rows if r['rule']} | {r['rule'] for r in deviation_rows if r.get('rule')}


def token_groups(tokens, approved):
    """{group: {total, approved}} where a group is the first segment of the token path (color, space, ...)."""
    groups = {}
    for path in sorted(tokens):
        row = groups.setdefault(path.split('.')[0], {'total': 0, 'approved': 0})
        row['total'] += 1
        row['approved'] += int(path in approved)
    return groups


def manifest_block(floor, deviation_rows, hashes, adopted, enforced):
    return {'floor': floor['checks'], 'deviations': deviation_rows, 'deviation_hashes': hashes,
            'adopted_rules': adopted, 'enforced_rules': enforced}


def measured_checks(manifest):
    """The checks every page is verified against: the collected floor, plus the rules the repository adopted or named in a
    deviation (a prohibition's rule is failed by L2 itself)."""
    spec = manifest['item_checks']['collect']
    return sorted(c for c in spec if not c.startswith('rule:')) + ['rule:' + r for r in manifest['thin_layer']['enforced_rules']
                                                                   if 'rule:' + r in spec]


def verify(manifest, pages):
    """Judge every rendered page against the floor. -> (failures, causes, record, warnings).

    A check that was not measured is a failure, never a pass. The record is what the ship contract reads back: for every
    page, every floor check and its count, and what each deviation matched and suppressed."""
    checks = measured_checks(manifest)
    failures, causes, measured = [], {}, {}
    for page in pages:
        row = measured.setdefault(page['env'], {})
        for checker in checks:
            found = page['results'].get(checker)
            if found is None:
                cause = f"{page['env']}: {checker} was not measured"
                row[checker] = None
            elif found['count']:
                cause = f"{page['env']}: {checker} {found['count']} ({'; '.join(found['sample'])})"
                row[checker] = found['count']
            else:
                row[checker] = 0
                continue
            failures.append(f'floor check {cause}')
            causes.setdefault(cause, []).append(checker)
    stats, warnings = {}, []
    for dev in manifest['item_checks'].get('deviations', []):
        total = {'matched': 0, 'suppressed': 0, 'invalid': []}
        for page in pages:
            seen = page.get('deviations', {}).get(dev['id'])
            if seen:
                total['matched'] += seen['matched']
                total['suppressed'] += seen['suppressed']
                total['invalid'] += seen.get('invalid', [])
        stats[dev['id']] = total
        if total['invalid']:
            failures.append(f"deviation {dev['id']}: invalid selector {total['invalid'][0]}")
            causes.setdefault(f"deviation {dev['id']} has an invalid selector", []).append(dev['check'])
        elif not total['matched']:
            warnings.append(f"deviation {dev['id']} matched no rendered target or element; its scope is wrong or it is not needed")
        elif not total['suppressed']:
            warnings.append(f"deviation {dev['id']} matched but suppressed nothing: {dev['check']} found nothing in its scope (remove it?)")
    record = {'floor': sorted(c for c in checks if not c.startswith('rule:')), 'rules': sorted(c for c in checks if c.startswith('rule:')),
              'measured': measured, 'deviations': stats}
    return failures, causes, record, warnings
