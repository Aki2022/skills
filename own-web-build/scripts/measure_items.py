#!/usr/bin/env python3
"""Measure a page with measure_render.mjs, then judge its item checks the way the pre-push ITEMS stage does.

measure_render.mjs collects every item check (dom:*, axe:*, palette:*, the repository's rules) but does not fail on
them; at push time design-check (web_check.py) judges them. This runs the same measurement and the same judgment
(web_check.page_of and judge_items), so the build-time gate fails a page exactly where pre-push would.

    python3 measure_items.py <the measure_render.mjs arguments, unchanged>

--manifest is required. Pass --target-label <env> (validation.json `urls[].env`) when the repository scopes a deviation
to a target. Items routed to AFM are not judged here (pre-push judges them on device); their count is printed.

Exit: 0 = no L2 failure and no item failure / 1 = either failed / 2 = could not measure or judge (never a pass).
"""
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[1] / 'own-design-author/scripts'))
import web_check  # noqa: E402  (the pre-push judgment itself; nothing is re-implemented here)
from resolved_contract import load_manifest  # noqa: E402


def option(args, name):
    if name not in args:return None
    i = args.index(name)
    return args[i + 1] if i + 1 < len(args) else None


def page_argument(args):
    """The page is the first argument that is neither an option nor an option's value (as measure_render.mjs reads it)."""
    i = 0
    while i < len(args):
        if args[i].startswith('--'):i += 2;continue
        return args[i]
    return None


def main(argv=None):
    args = list(sys.argv[1:] if argv is None else argv)
    manifest_path, page = option(args, '--manifest'), page_argument(args)
    if not manifest_path or not page:
        print('使い方: python3 measure_items.py <measure_render.mjs と同じ引数（--manifest は必須）>', file=sys.stderr)
        return 2
    try:manifest = load_manifest(manifest_path)
    except (ValueError, OSError) as exc:
        print('resolved manifest unavailable, invalid or stale; rerun L0 (' + str(exc)[:200] + ')', file=sys.stderr)
        return 2
    with tempfile.TemporaryDirectory(prefix='measure-items-') as tmp:
        out = option(args, '--json')
        if out is None:
            out = str(Path(tmp) / 'measure.json')
            args += ['--json', out]
        Path(out).unlink(missing_ok=True)  # an older report must never be judged as this run's
        measured = subprocess.run([os.environ.get('DESIGN_AUDIT_NODE', 'node'), str(HERE / 'measure_render.mjs'), *args])
        if measured.returncode not in (0, 1):return 2
        try:
            report = json.loads(Path(out).read_text())
            label = option(args, '--target-label') or page
            pages = [web_check.page_of(label, 0, report, manifest['item_checks'])]
            _, afm_pairs, failures, _, _, _, warnings = web_check.judge_items(manifest, pages)
        except (ValueError, OSError, KeyError, TypeError) as exc:
            print('item check evidence unavailable; the items were not judged (' + type(exc).__name__ + ': ' + str(exc)[:200] + ')', file=sys.stderr)
            return 2
    print('■ ITEMS（push 前の ITEMS と同じ判定）: ' + ('失格 ' + str(len(failures)) + ' 件' if failures else '失格なし'))
    for failure in failures:print('  ✗ ' + failure)
    for warning in warnings:print('  ! ' + warning)
    if afm_pairs:print('  AFM で判定する項目 ' + str(len(afm_pairs)) + ' 件はここでは判定しない（push 前に判定する）')
    return 1 if failures or measured.returncode == 1 else 0


if __name__ == '__main__':
    raise SystemExit(main())
