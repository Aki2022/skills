"""Route every adopted catalog item to one way of verifying it: code, an approved design decision, or AFM.

The map lives in the skill (references/item-checks.json), not in each repository: every repository uses the
same catalog, so one reviewed map serves all of them. Every catalog item has exactly one route there.

- machine: code checks the item on each rendered page. A checker is either gated by L2 (its failure already
  stops the render stage) or collected by L2 per page and enforced per adopted item after rendering.
- decision: the item is a choice each repository makes (which variant, when to use a component, what the text
  says), so the skill cannot ship a check for it. The repository declares one in ux/design/checks (a page rule:
  count, text or style, run on every rendered page; or a judgment statement for AFM) and cites it as rule:<id>.
  Writing the choice in DESIGN.md and approving it is not verification: a decision without a declared check is
  uncovered. The owner still approves the item, and the approval hash covers the cited rule.
- judgment: only items that need a visual judgment code cannot make go to the on-device model (AFM).
An item the map does not route, or a machine item whose tokens the design system lacks, is uncovered.
"""
import json
from pathlib import Path

import layer_paths

MAP = Path(__file__).resolve().parents[1] / 'references/item-checks.json'
ROUTES = ('machine', 'decision', 'judgment')
# Failures of these already stop L2; reaching item verification means they passed on the page.
L2_GATED = {'palette:color', 'palette:fontFamily', 'palette:radius', 'contrast', 'tap-target',
            'heading-order', 'layout-overflow', 'body-line-height', 'line-length'}
# L2 measures these per page without failing; item verification enforces them for adopted items only.
COLLECTED = {'palette:fontSize', 'palette:fontWeight', 'palette:shadow', 'palette:spacing',
             'contrast-nontext', 'contrast-icon',
             'dom:placeholder', 'dom:readonly-input', 'dom:disabled-input', 'dom:maxlength', 'dom:ol',
             'dom:positive-tabindex', 'dom:date-input', 'dom:table-span', 'dom:vague-link-text', 'dom:text-justify',
             'dom:link-cursor', 'dom:disabled-button', 'dom:text-overflow', 'dom:control-height',
             'dom:disclosure-semantics', 'dom:table-headers', 'dom:table-align', 'dom:label-above',
             'dom:input-pattern', 'dom:paste-blocked', 'dom:form-live-region', 'dom:fake-list', 'dom:h1-title',
             'dom:icon-only', 'dom:icon-hidden', 'dom:new-tab-indicator', 'dom:link-distinct',
             'dom:space-alignment', 'dom:long-italic', 'dom:explicit-bg', 'dom:dialog-border', 'dom:file-button',
             'dom:carousel-slides', 'dom:focus-order',
             'axe:button-name', 'axe:list', 'axe:label', 'axe:link-name'}
# A palette checker is active only when the design system defines tokens to compare against.
TOKEN_NEEDS = {'palette:color': 'color', 'palette:fontFamily': 'fontFamily', 'palette:radius': 'dimension',
               'palette:fontSize': 'dimension', 'palette:spacing': 'dimension',
               'palette:fontWeight': 'fontWeight', 'palette:shadow': 'shadow'}
EVIDENCE_TOKENS = {'color': 'palette:color', 'fontFamily': 'palette:fontFamily'}
# Rule kinds a repository declares that run on every rendered page; 'judgment' sends its statement to AFM.
PAGE_KINDS = {'count', 'text', 'style', 'judgment'}


def document_key(item):
    return str(item.get('document', '')).removesuffix('/index.md')


def heading_path(item):
    """The exact heading path of a catalog item; a sub-heading never inherits its parent's mapping."""
    return ' > '.join(item.get('headings') or [item.get('title', '')])


def load_map(path=MAP):
    data = json.loads(Path(path).read_text())
    if not isinstance(data, dict) or data.get('schema_version') != 2 or set(data) - {'schema_version', 'comment', 'applicability', 'routes'}:
        raise ValueError('invalid item check map')
    applicability = data.get('applicability')
    if not isinstance(applicability, dict) or any(
            not isinstance(v, list) or not v or any(not isinstance(s, str) or not s.strip() for s in v)
            for v in applicability.values()):
        raise ValueError('invalid applicability selectors')
    routes = data.get('routes')
    if not isinstance(routes, list):
        raise ValueError('invalid item routes')
    index = {}
    for row in routes:
        if not isinstance(row, dict) or row.get('route') not in ROUTES or not isinstance(row.get('paths'), list) or not row['paths']:
            raise ValueError('malformed item route row')
        expected = {'document', 'route', 'paths'} | ({'checkers'} if row['route'] == 'machine' else set())
        if set(row) != expected or (row['route'] == 'machine' and (not row['checkers'] or set(row['checkers']) - L2_GATED - COLLECTED)):
            raise ValueError('unknown checker or malformed item route row')
        for path in row['paths']:
            key = (row['document'], path)
            if key in index:
                raise ValueError('item routed twice: ' + ' | '.join(key))
            index[key] = row
    data['_index'] = index
    return data


def active_checkers(tokens):
    types = {token['type'] for token in tokens.values()}
    return {c for c in L2_GATED | COLLECTED if c not in TOKEN_NEEDS or TOKEN_NEEDS[c] in types}


def mapped_route(item, mapping):
    row = mapping['_index'].get((document_key(item), heading_path(item)))
    return row['route'] if row else None


def route(item, evidence, tokens, rules, mapping, active):
    """Return (route, checkers, reason): route is machine, afm or uncovered."""
    page_checks, judged = [], []
    for ref in evidence:
        kind, _, target = ref.partition(':')
        if kind == 'rule' and target in rules:
            if rules[target]['kind'] == 'judgment':
                judged.append('rule:' + target)
            else:
                page_checks.append('rule:' + target)
    if page_checks:
        return 'machine', sorted(page_checks), ''
    row = mapping['_index'].get((document_key(item), heading_path(item)))
    for ref in evidence:
        kind, _, target = ref.partition(':')
        if kind == 'rule' and target in rules and rules[target]['kind'] not in PAGE_KINDS:
            return 'machine', ['rule:' + target], ''
        # A cited token proves only that the value exists; it verifies an item the map does not route, nothing more.
        if row is None and kind == 'token' and target in tokens and EVIDENCE_TOKENS.get(tokens[target]['type']) in active:
            return 'machine', [EVIDENCE_TOKENS[tokens[target]['type']]], ''
    if judged:
        return 'afm', [], ''
    if row is None:
        return 'uncovered', [], 'the skill map does not route this catalog item'
    if row['route'] == 'decision':
        return 'uncovered', [], ('design decision has no declared check: declare a count/text/style rule '
                                 f"(or a judgment statement) in {layer_paths.rel('checks')} and cite it as rule:<id>")
    if row['route'] == 'judgment':
        return 'afm', [], ''
    missing = sorted(TOKEN_NEEDS[c] for c in row['checkers'] if c not in active)
    if missing:
        return 'uncovered', sorted(row['checkers']), 'design system has no ' + '/'.join(missing) + ' tokens to compare against'
    return 'machine', sorted(row['checkers']), ''


# ---- the thin-layer floor -------------------------------------------------------------------------------------------
# A repository that sets `thin_layer: true` has no items, so no item says which checks apply. The floor is the answer the
# skill gives instead: every check it knows, for every deliverable. It is pinned in references/thin-floor.json so that a
# floor that shrinks (or grows without a decision) is a loud error in L0 and in the ship contract, never a green run
# that measured less.
THIN_FLOOR_FILE = Path(__file__).resolve().parents[1] / 'references/thin-floor.json'


def thin_floor(mapping=None):
    """The floor the code defines: every COLLECTED check plus the checkers of every machine route in the map."""
    mapping = mapping if mapping is not None else load_map()
    routed = {c for row in mapping['routes'] if row['route'] == 'machine' for c in row['checkers']}
    return {'checks': sorted(COLLECTED | routed), 'collected': sorted(COLLECTED)}


def pinned_thin_floor():
    data = json.loads(THIN_FLOOR_FILE.read_text())
    if (not isinstance(data, dict) or data.get('schema_version') != 1 or not isinstance(data.get('checks'), list)
            or not isinstance(data.get('collected'), list) or not data['checks'] or not data['collected']
            or not set(data['collected']) <= set(data['checks'])):
        raise ValueError('THIN_LAYER_FLOOR: the pinned floor (references/thin-floor.json) is empty or malformed')
    return data


def verify_thin_floor(block):
    """Problems (a list of messages; empty = fine) with a manifest's floor. `block` is {'floor': [...], 'collect': [...]}:
    the floor the manifest records and the checks it asks L2 to collect. Used by L0 and by the ship contract."""
    try:
        pinned = pinned_thin_floor()
    except (OSError, ValueError) as exc:
        return [str(exc)]
    problems = []
    floor = block.get('floor') if isinstance(block, dict) else None
    if not isinstance(floor, list) or not floor:
        problems.append('THIN_LAYER_FLOOR: the manifest has an empty floor; a thin-layer repository must be measured by the skill\'s floor')
    elif sorted(floor) != sorted(pinned['checks']):
        missing = sorted(set(pinned['checks']) - set(floor))
        extra = sorted(set(floor) - set(pinned['checks']))
        problems.append(f'THIN_LAYER_FLOOR: the manifest floor differs from the pinned floor (missing {missing[:5]}, unexpected {extra[:5]})')
    collect = block.get('collect') if isinstance(block, dict) else None
    if not isinstance(collect, list) or not set(pinned['collected']) <= set(collect):
        lost = sorted(set(pinned['collected']) - set(collect if isinstance(collect, list) else []))
        problems.append(f'THIN_LAYER_FLOOR: the manifest does not collect every floor check on every page (missing {lost[:5]}, {len(lost)} in all)')
    return problems
