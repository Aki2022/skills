"""`design-author migrate-thin` and `design-author retire-approvals`: the two commands that move a repository from the item
format to the thin layer (thin_layer.py). Neither runs by itself; both are a dry run until `--apply`.

migrate-thin reads the item-format design.yaml and prints what the thin layer would be: the thin design.yaml, the ledger rows
that name items (to retire), the deviations that genuine n-a states hint at (candidates only: they are never written), the
repository rules nothing references any more, and what the owner will have to approve. It writes no approval. `--apply`
writes the one file, design.yaml, atomically (all or nothing).

retire-approvals removes ledger rows whose targets no longer exist (the item rows of a thin-layer repository, and rows of a
deviation, prohibition or brand core that is gone, of a page (screen) exclusion that is gone, and of a blueprint product
item that no screen has any more). Like an approval it needs the owner's words and date, and it is bound to
the plan that was reviewed (`plan_sha256`), so rows that appeared after the dry run are not retired unseen."""
import copy
import fcntl
import hashlib
import json
import os
from pathlib import Path
import re
import tempfile

import item_checks
import layer_paths
import thin_layer
from approvals import verify_rows

REFERENCE_SUFFIX = ' > 参考情報'
ITEM_ROW = re.compile(r'ds:[a-z][a-z0-9-]*:item:.+')
TOKEN_ROW = re.compile(r'ds:[a-z][a-z0-9-]*:token:.+')


def _design():
    import design_author  # deferred: design_author does not import this module
    return design_author


def _config(root):
    da = _design()
    layer_paths.guard(root)
    path = layer_paths.path(root, 'design_config')
    if not path.is_file():
        raise ValueError(f"no design configuration to read: {layer_paths.rel('design_config')}")
    return path, da.read_data(path)


def _ledger_keys(root):
    da = _design()
    path = layer_paths.path(root, 'ledger')
    rows = (da.read_data(path) or []) if path.is_file() else []
    return [row['key'] for row in rows if isinstance(row, dict) and isinstance(row.get('key'), str)]


def _atomic_write(path, text):
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', dir=path.parent, prefix=path.name + '.', suffix='.tmp', delete=False) as stream:
            temporary = Path(stream.name)
            stream.write(text)
            stream.flush()
            os.fsync(stream.fileno())
        temporary.replace(path)
    finally:
        if temporary is not None and temporary.exists():
            temporary.unlink()


def _thin_config(config):
    """The item-format configuration without per-item state, switched on. Everything else is kept as it was."""
    thin = {k: copy.deepcopy(v) for k, v in config.items() if k not in ('items', 'retired_items')}
    thin['thin_layer'] = True
    maintenance = thin.get('maintenance')
    if isinstance(maintenance, dict) and 'review_due_dates' in maintenance:
        thin['maintenance'] = {k: v for k, v in maintenance.items() if k != 'review_due_dates'}
        if not thin['maintenance']:
            thin.pop('maintenance')
    return thin


def _candidates(config, catalog_dir):
    """Deviations a genuine n-a hints at: an item the repository set n-a with a reason, on a route code checks, naming checks
    the thin layer collects. They are proposals for the owner to choose from (scope '*' is as wide as it gets), never written."""
    da = _design()
    catalog = {row['id']: row for row in da.load_catalog(config['catalog_version'], catalog_dir)['items']}
    mapping = item_checks.load_map()
    collected = set(item_checks.COLLECTED)
    rows = []
    for ident, state in sorted((config.get('items') or {}).items()):
        reason = state.get('reason') if isinstance(state, dict) else None
        item = catalog.get(ident)
        if not (isinstance(state, dict) and state.get('state') == 'n-a' and isinstance(reason, str) and reason.strip() and item):
            continue
        route = mapping['_index'].get((item_checks.document_key(item), item_checks.heading_path(item)))
        if not route or route['route'] != 'machine':
            continue
        if item_checks.heading_path(item).endswith(REFERENCE_SUFFIX):
            continue  # a references sub-item follows its parent (item-checks.json): its n-a says "this is a pointer", not "we deviate"
        for checker in sorted(set(route['checkers']) & collected):
            rows.append({'id': f"{ident}-{checker.replace(':', '-')}", 'check': checker, 'scope': {'targets': ['*']}, 'reason': reason.strip()})
    return rows


def migrate_plan(root, catalog_dir, *, adopt_rules=False):
    """What the thin layer would be for this repository. Writes nothing."""
    root = Path(root)
    da = _design()
    path, config = _config(root)
    if thin_layer.enabled(config):
        raise ValueError('this repository is already in thin-layer mode (thin_layer: true)')
    items = config.get('items') or {}
    declared = da._rules(root)
    prohibition_rules = {row.get('rule') for row in config.get('prohibitions', []) if isinstance(row, dict) and row.get('rule')}
    cited = sorted({ref[5:] for state in items.values() if isinstance(state, dict) and state.get('state') == 'defined'
                    for ref in state.get('evidence', []) if isinstance(ref, str) and ref.startswith('rule:') and ref[5:] in declared})
    adopted = [i for i in cited if declared[i]['kind'] != 'judgment'] if adopt_rules else []
    thin = _thin_config(config)
    if adopted:
        thin['adopted_rules'] = adopted
    unreferenced = sorted(set(declared) - prohibition_rules - set(adopted))
    keys = _ledger_keys(root)
    documents = [da.read_data(p) for p in sorted(layer_paths.path(root, 'design_dir', 'tokens').glob('*.tokens.json'))]
    tokens = da.resolve_tokens(documents) if documents else {}
    groups = {}
    for token in tokens:
        groups[token.split('.')[0]] = groups.get(token.split('.')[0], 0) + 1
    states = [s.get('state') for s in items.values() if isinstance(s, dict)]
    after = json.dumps(thin, ensure_ascii=False, sort_keys=True, indent=2, allow_nan=False) + '\n'
    return {
        'applied': False, 'exit_code': 0,
        'design_yaml': thin,
        'design_yaml_bytes': {'before': path.stat().st_size, 'after': len(after.encode())},
        'ledger_rows_to_retire': sorted(k for k in keys if ITEM_ROW.fullmatch(k)),
        'candidate_deviations': _candidates(config, catalog_dir),
        'unreferenced_rules': unreferenced,
        'adopted_rules': adopted,
        'dropped': {'items': len(items), 'defined': states.count('defined'), 'n_a': states.count('n-a'), 'deferred': states.count('deferred'),
                    'review_due_dates': len((config.get('maintenance') or {}).get('review_due_dates', {})) if isinstance(config.get('maintenance'), dict) else 0},
        'must_approve': {
            'brand_core': 'present' if layer_paths.path(root, 'brand_core').is_file() else 'missing',
            'tokens': len(tokens), 'token_groups': dict(sorted(groups.items())),
            'token_rows_in_ledger_today': sum(bool(TOKEN_ROW.fullmatch(k)) for k in keys),
            'deviations': 0, 'prohibitions': len(config.get('prohibitions', [])) if isinstance(config.get('prohibitions'), list) else 0,
            'media': config.get('media')},
        'next': ['design-author migrate-thin --apply (writes design.yaml only; no approval is written)',
                 'design-author retire-approvals (dry run, then --apply with the owner\'s words and the plan hash)',
                 'design-author check --repo . [--ship]; then approve the brand core, the tokens (by group) and any deviation'],
    }


def migrate_apply(root, catalog_dir, *, adopt_rules=False):
    """Write the thin design.yaml. One file, replaced atomically: it is the new file or the old one, never half of each."""
    root = Path(root)
    plan = migrate_plan(root, catalog_dir, adopt_rules=adopt_rules)
    path, _ = _config(root)
    thin = plan['design_yaml']
    thin_layer.enabled(thin)
    thin_layer.reject_items(thin)
    _atomic_write(path, json.dumps(thin, ensure_ascii=False, sort_keys=True, indent=2, allow_nan=False) + '\n')
    return {**plan, 'applied': True}


# ---- retire-approvals ----

def retire_plan(root, catalog_dir):
    """The ledger rows that name nothing now, from L0's own reading of the repository. Writes nothing to the ledger."""
    root = Path(root)
    da = _design()
    _, config = _config(root)
    if not thin_layer.enabled(config):
        raise ValueError('retire-approvals applies to thin-layer repositories only (thin_layer: true in design.yaml)')
    result = da.check_design(root, catalog_dir=catalog_dir)
    rows = sorted(set(result.get('stale_approvals', [])))
    return {'applied': False, 'exit_code': 0, 'rows': rows, 'plan_sha256': hashlib.sha256('\n'.join(rows).encode()).hexdigest(),
            'other_errors': [e for e in result['errors'] if not e.startswith('THIN_LAYER_STALE_ITEM_APPROVALS')]}


def retire_apply(root, catalog_dir, *, plan_sha256=None, owner_words=None, approved_on=None):
    from owner_approval import _owner_approval
    root = Path(root)
    owner = _owner_approval(owner_words, approved_on)
    layer_paths.guard(root)
    plan = retire_plan(root, catalog_dir)
    if not plan['rows']:
        raise ValueError('nothing to retire')
    if plan_sha256 != plan['plan_sha256']:
        raise ValueError('the reviewed plan changed or was not given (--plan-sha256 from the dry run); run the dry run again')
    ledger_path = layer_paths.path(root, 'ledger')
    if ledger_path.is_symlink():
        raise ValueError('symlinked ledger is unsupported')
    directory = layer_paths.path(root, 'resolved')
    if directory.is_symlink():
        raise ValueError('symlinked output directory is unsupported')
    directory.mkdir(parents=True, exist_ok=True)
    with (directory / 'approval.lock').open('a') as lock:
        try:
            fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError as exc:
            raise ValueError('another approval command is active') from exc
        da = _design()
        ledger = da.read_data(ledger_path) or []
        retired = set(plan['rows'])
        kept = [row for row in ledger if row['key'] not in retired]
        verify_rows(kept, root)
        _atomic_write(ledger_path, json.dumps(kept, ensure_ascii=False, indent=2, allow_nan=False) + '\n')
    after = da.check_design(root, catalog_dir=catalog_dir)
    return {'applied': True, 'exit_code': after['exit_code'], 'retired': plan['rows'], 'remaining': len(kept),
            'errors': after['errors'], 'owner_approval': owner,
            'commit_trailer': f"Owner-Approval: 「{owner['words']}」 ({owner['date']})"}
