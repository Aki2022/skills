"""Build a fictional positioning fixture using only stdlib and the real positioning CLI."""
import ast
import copy
import json
import subprocess
import sys
from pathlib import Path

SKILLS = Path(__file__).resolve().parents[3]

def setup(root):
    source = SKILLS / 'own-positioning-author/scripts/tests/ia_fixtures.py'
    tree = ast.parse(source.read_text(encoding='utf-8'))
    selected = []
    for node in tree.body:
        if isinstance(node, ast.FunctionDef) and node.name in ('_a', '_e'): selected.append(node)
        if isinstance(node, ast.Assign) and any(isinstance(t, ast.Name) and t.id in ('EDGES', 'SSOT') for t in node.targets): selected.append(node)
    context = {}
    exec(compile(ast.Module(body=selected, type_ignores=[]), str(source), 'exec'), context)
    data = copy.deepcopy(context['SSOT'])
    data['values']['val-0003']['text'] = '未承認の特別な文言'
    target = root / 'ux/positioning/positioning.yaml'
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    command = SKILLS / 'own-positioning-author/scripts/positioning-author'
    p = subprocess.run([str(command), 'targets', '--root', str(root)], text=True, capture_output=True)
    if p.returncode: raise RuntimeError('positioning targets failed: ' + p.stdout + p.stderr)
    hashes = json.loads(p.stdout)['approval_hashes']
    rows = [{'key': key, 'value_hash': digest, 'approver': 'fixture-owner', 'date': '2026-12-12'} for key, digest in hashes.items() if key.endswith(('val-0001', 'val-0002'))]
    (root / 'ux/approvals.yaml').write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding='utf-8')
    data['values']['val-0002']['text'] = '承認切れの特別な文言'
    target.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    p = subprocess.run([str(command), 'positioning', '--root', str(root)], text=True, capture_output=True)
    if p.returncode: raise RuntimeError('positioning failed: ' + p.stdout + p.stderr)
    paths = json.loads(p.stdout)['paths']
    assert paths['val-0001']['approved'] and not paths['val-0002']['approved'] and not paths['val-0003']['approved'], paths
    return [target, root / 'ux/approvals.yaml']

if __name__ == '__main__': setup(Path(sys.argv[1]))
