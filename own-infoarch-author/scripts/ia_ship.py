"""IA ship gate and maintenance (ISSUE-05): the shipped SHA, never the working tree, is what gets checked.

- gate: one commit, read from git objects through a detached worktree of it (tracked files only). `tree` refuses
  symlinked IA inputs and shipped outputs that are not regular files in the commit (HTML or not); then the
  deterministic `check` (every ship:true channel needs at least one script, and no shipped script may still carry a
  proposal: IA_SCRIPT_PROPOSAL_AT_SHIP), `dom` on every shipped HTML output,
  and `judge` (read-only against the shared judgment ledger). No judgment stops the gate: an uncovered one or a
  score at or above theta goes to a human (warning), until the accuracy of copy x value is measured
  (requirement 11, ADR-20261123-ia-skill-completion-judgments-and-measurement).
- channel: `ship_command` is the formal entry. It runs only after a green gate on the same commit.
- pre-push: every pushed commit itself, its predicted merge into each channel `merge_base`, and its predicted
  merge into the commit this same push sets that base branch to. Deleted refs ship nothing.
- doctor: a configuration diagnostic. A shipping channel without ship_command or merge_base, a missing or
  invalid marker, a missing scanner-preserving dispatcher or IA extension, and a dispatcher that does not
  propagate an extension's failing exit are failures.
- maintain: the IA trigger of own-session-close Step 2.5. One line; skips when ux/infoarch/ is absent.

Git plumbing is reused from own-design-author's ship gate (hook-free environment, clean-commit binding).
Nothing here calls a model or installs a dependency.
"""
from __future__ import annotations

from contextlib import contextmanager
import datetime as dt
import json
import os
from pathlib import Path
import shlex
import subprocess
import sys
import tempfile

import check
import dictionary
import direction
import dom
import judge
import outline as ol
import release
from common import SKILL, YamlError, load_ref, load_yaml
import layer_paths  # on sys.path through common

EXTENSION = 'pre-push.d/61-infoarch-ship'
MARKER = Path('.vibe-guard/infoarch-ship.enabled')
HTML_SUFFIXES = ('.html', '.htm')
FILE_MODES = ('100644', '100755')
SYMLINK_MODE = '120000'
TREE_MODE = '040000'


def _design_ship():
    judge._jl()  # puts own-design-author/scripts on sys.path (the judgment ledger is shared there too)
    import ship
    return ship


def _git(root, *args, input=None):
    return _design_ship().git(root, *args, input=input)


def _clean_commit(root):
    return _design_ship().clean_commit(root)


def _stage(name, report, **extra):
    data = report.to_dict()
    return {'stage': name, 'exit_code': data['exit_code'], 'counts': data['counts'], 'targets': data['targets'],
            'findings': data['findings'], **extra}


def _messages(stage, level):
    return [f['code'] + ': ' + f['message'] for f in stage['findings'] if f['level'] == level]


def shipped_outlines(m):
    return sorted(oid for oid, (_, o) in m.outlines.items()
                  if (ch := m.channels.get(o['channel'])) and ch[1]['ship'])


def _outline_of(judgment_id):
    ident = judgment_id.split(':', 1)[1]
    return ident.split('/', 1)[0].split('@', 1)[0]


# ---- what the commit holds (git objects, not the working tree) ------------------------------------

def _kind(root, commit, path):
    """'file' | 'symlink' | 'tree' | 'other' | 'missing' for `path` in `commit`, read from git objects.

    Every parent is walked, so a path under a symlinked directory reads as 'symlink', never as the link's target.
    """
    parts, mode = path.split('/'), None
    for i, name in enumerate(parts):
        parent = '/'.join(parts[:i])
        try:
            rows = _git_raw(root, 'ls-tree', '-z', commit + ':' + parent if parent else commit)
        except ValueError:
            return 'missing'
        mode = next((meta.split()[0] for meta, _, entry in (row.partition('\t') for row in rows.split('\0'))
                     if entry == name and meta), None)
        if mode is None:
            return 'missing'
        if mode == SYMLINK_MODE:
            return 'symlink'
        if i < len(parts) - 1 and mode != TREE_MODE:
            return 'missing'
    return {TREE_MODE: 'tree', SYMLINK_MODE: 'symlink'}.get(mode, 'file' if mode in FILE_MODES else 'other')


def _input_findings(root, commit):
    """The IA inputs the gate reads must be committed as files: a symlink would make the check read elsewhere."""
    out = []
    for base in dict.fromkeys([layer_paths.rel('infoarch'), layer_paths.rel('positioning_dir')]):
        kind = _kind(root, commit, base)
        if kind == 'symlink':
            out.append(('IA_SHIP_SYMLINK', f'{base} はシンボリックリンク（出荷する木の中身として読めない）', base))
        elif kind == 'tree':
            for row in _git_raw(root, 'ls-tree', '-r', '-z', commit + ':' + base).split('\0'):
                meta, _, entry = row.partition('\t')
                if meta and meta.split()[0] == SYMLINK_MODE:
                    out.append(('IA_SHIP_SYMLINK', f'{base}/{entry} はシンボリックリンク（出荷する木の中身として読めない）', f'{base}/{entry}'))
    if _kind(root, commit, judge.LEDGER.as_posix()) == 'symlink':
        out.append(('IA_SHIP_SYMLINK', f'{judge.LEDGER.as_posix()} はシンボリックリンク', judge.LEDGER.as_posix()))
    return out


def _output_findings(root, commit, m, shipped):
    """Every output of a shipped outline, HTML or not, must be a regular file in the shipped commit."""
    out = []
    for oid in shipped:
        for path in m.outlines[oid][1]['outputs']:
            kind = _kind(root, commit, path)
            if kind == 'symlink':
                out.append(('IA_SHIP_SYMLINK', f'{oid}: 成果物 {path} はシンボリックリンク（出荷する木の中身として読めない）', path))
            elif kind != 'file':
                out.append(('IA_SHIP_OUTPUT_MISSING', f'{oid}: 成果物 {path} が出荷するコミットに通常ファイルとして無い', path))
    return out


def _proposal_findings(m, shipped):
    """IA_SCRIPT_PROPOSAL_AT_SHIP for every shipped script that still has a copy with the proposal mark, and
    IA_DIRECTION_PROPOSAL_AT_SHIP for every shipped script whose outline (directions/<same id>.yaml) still has an entry
    written 「提案：…」. An outline whose id no shipped script has stops nothing here: it ships nothing through this gate."""
    out = []
    for oid in shipped:
        if oid in m.directions:
            drel, d = m.directions[oid]
            held = direction.proposal_entries(d)
            if held:
                out.append(('IA_DIRECTION_PROPOSAL_AT_SHIP',
                            f'{oid}: 提案の印が残る outline（{drel}）の項目 {[f"{where}「{text[:30]}」" for where, text in held]} がある成果物は出荷しない'
                            '（positioning に足してオーナーの承認を受けるか、決めて印を外す）', str(drel)))
        rel, o = m.outlines[oid]
        left = ol.proposals(o)
        if left:
            out.append(('IA_SCRIPT_PROPOSAL_AT_SHIP',
                        f'{oid}: 提案の印が残る文案 {left} がある台本は出荷しない（証拠を positioning に足すか、文を消す）', str(rel)))
    return out


def _tree_stage(stage, rows):
    stage['findings'] += [{'level': 'fail', 'code': code, 'message': msg, 'path': path} for code, msg, path in rows]
    stage['counts'] = {k: sum(f['level'] == k for f in stage['findings']) for k in ('fail', 'warn', 'info')}
    stage['exit_code'] = 2 if stage['counts']['fail'] else 0


@contextmanager
def checkout(root, commit):
    """A detached worktree of `commit`: tracked content only, so ignored files and later edits are never read."""
    with tempfile.TemporaryDirectory(prefix='infoarch-ship-') as temporary:
        snapshot = Path(temporary) / 'checkout'
        _git(root, 'worktree', 'add', '--detach', str(snapshot), commit)
        try:
            yield snapshot.resolve()
        finally:
            _git(root, 'worktree', 'remove', '--force', str(snapshot))


# ---- gate ----------------------------------------------------------------------------------------

def gate(root, date, *, commit=None, source=None, predicted=False):
    """-> (result, model). Check, render and judge one commit read from git objects; never deploys.

    Without `commit` the clean HEAD of `root` is gated (and must still be the same commit afterwards).
    """
    root = Path(root).resolve()
    layer_paths.guard(root)
    bound = commit is None
    if bound:
        commit, tree = _clean_commit(root)
    else:
        commit = _git(root, 'rev-parse', '--verify', commit + '^{commit}')
        tree = _git(root, 'rev-parse', commit + '^{tree}')
    # The snapshot has no node_modules: rendering resolves Playwright from this checkout unless told otherwise.
    os.environ.setdefault('INFOARCH_PLAYWRIGHT_DIR', str(root))
    with checkout(root, commit) as snapshot:
        result, m = _evaluate(snapshot, commit, tree, date, source, predicted)
    if bound and _clean_commit(root) != (commit, tree):
        raise ValueError('source changed during the IA ship gate')
    return result, m


def _evaluate(root, commit, tree, date, source, predicted):
    result = {'exit_code': 0, 'commit': commit, 'tree': tree, 'source_commit': source or commit,
              'predicted_merge': predicted, 'evaluated_on': date, 'stages': [], 'errors': [], 'warnings': [],
              'shipped_outlines': [], 'deployment': 'not-requested'}
    m = None
    # Inputs are read before check (so check never reads through a link); outputs are added once outlines are known.
    files = {'stage': 'tree', 'exit_code': 0, 'counts': {}, 'targets': {'commit': commit}, 'findings': []}
    result['stages'].append(files)
    _tree_stage(files, _input_findings(root, commit))

    def finish(error=None):
        if error:
            result['errors'].append(error)
        for stage in result['stages']:
            result['errors'] += _messages(stage, 'fail')
            result['warnings'] += _messages(stage, 'warn')
        result['exit_code'] = 2 if result['errors'] else max([s['exit_code'] for s in result['stages']], default=0)
        if _clean_commit(root) != (commit, tree):
            raise ValueError('the IA ship gate changed the checked snapshot')
        return result, m

    if files['exit_code'] == 2:
        return finish('IA ship inputs are not committed files')
    report, m = check.check(root, date)
    result['stages'].append(_stage('check', report))
    # Requirement 15: adoption, semantic fit and customer validation are reported apart, never as one word.
    adopted = not any(f.code == 'IA_POSITIONING_UNAPPROVED' and f.level == 'fail' for f in report.findings)
    result['positioning'] = {'owner_adopted': 'approved' if adopted else 'unapproved',
                          'semantic_fit': 'not-judged', 'customer_validation': 'not-judged-by-ia'}
    if report.exit_code == 2:
        return finish('IA check failed')
    channels = sorted(name for name, (_, row) in m.channels.items() if row['ship'])
    if not channels:
        return finish('no ship:true IA channel declared; nothing ships through the IA gate')
    shipped = shipped_outlines(m)
    result['shipped_outlines'] = shipped
    per_channel = {name: [oid for oid in shipped if m.outlines[oid][1]['channel'] == name] for name in channels}
    result['channels'] = per_channel
    empty = [name for name, oids in per_channel.items() if not oids]
    if empty:
        return finish('ship:true IA channel with zero outlines (an empty gate is not a pass): ' + ', '.join(empty))
    # Requirement 15 / SPEC-deliverable-production-layers requirement 17: a proposal (a copy with no reference) only warns
    # while producing; a shipped script that still carries one does not ship.
    held = _proposal_findings(m, shipped)
    if held:
        check_stage = result['stages'][-1]
        check_stage['findings'] += [{'level': 'fail', 'code': code, 'message': msg, 'path': path} for code, msg, path in held]
        check_stage['counts'] = {k: sum(f['level'] == k for f in check_stage['findings']) for k in ('fail', 'warn', 'info')}
        check_stage['exit_code'] = 2
        return finish('shipped IA scripts still carry proposals')
    _tree_stage(files, _output_findings(root, commit, m, shipped))
    files['targets'] = {'commit': commit, 'outputs': sum(len(m.outlines[oid][1]['outputs']) for oid in shipped)}
    if files['exit_code'] == 2:
        return finish('shipped IA outputs are not committed files')
    # Production layers requirements 17 and 19: the owner's release approval binds each shipped script, its layout plan and
    # its files; one character changed after the approval, or no approval, and the script does not ship.
    ledger_report = check.Report('release', date)
    rows = check.read_approvals(root, ledger_report)
    _tree_stage(files, [(f.code, f.message, f.path) for f in ledger_report.findings if f.level == 'fail']
                + release.findings(m, rows))
    if files['exit_code'] == 2:
        return finish('shipped IA scripts have no current release approval')

    rendered, skipped, findings, screens = [], [], [], 0
    worst = 0
    for oid in shipped:
        outputs = m.outlines[oid][1]['outputs']
        if not any(Path(o).suffix.lower() in HTML_SUFFIXES for o in outputs):
            skipped.append({'outline': oid, 'reason': 'no HTML output; the rendered DOM check covers HTML only'})
            continue
        rep = dom.run(root, oid, date)
        data = dom.report_dict(rep)
        rendered.append(oid)
        findings += data['findings']
        screens += len(data['first_screens'])
        worst = max(worst, data['exit_code'])
    counts = {k: sum(f['level'] == k for f in findings) for k in ('fail', 'warn', 'info')}
    result['stages'].append({'stage': 'dom', 'exit_code': worst, 'counts': counts, 'targets': {'outlines': len(rendered)},
                             'rendered': rendered, 'skipped': skipped, 'first_screens': screens, 'findings': findings})
    if worst == 2:
        return finish('IA rendered DOM check failed')
    # ia-value-fit is advisory until the owner's answer key has measured it (requirement 11): reported, never blocking.
    report, _, _ = judge_stage_report(root, date)
    result['stages'].append(_stage('judge', report, uncovered=report.uncovered, screened=len(report.screened)))
    fit = [r for r in report.screened if r['id'].startswith('ia-value-fit:') and _outline_of(r['id']) in shipped]
    uncovered_fit = [u for u in report.uncovered if u['id'].startswith('ia-value-fit:') and _outline_of(u['id']) in shipped]
    if fit and not uncovered_fit:
        result['positioning']['semantic_fit'] = 'needs-review' if any(r['flagged_advisory'] for r in fit) else 'judged'
    return finish('IA judgment gate failed' if report.exit_code == 2 else None)


def judge_stage_report(root, date):
    """The one judge call a ship makes: strict, so that a ledger that still holds stored page text (not committable) fails the stage."""
    return judge.run(root, date, ship=True)


def ship_channel(root, name, date):
    root = Path(root).resolve()
    layer_paths.guard(root)
    _, m = check.check(root, date)
    row = (m.channels.get(name) or (None, {}))[1]
    if not row.get('ship'):
        raise ValueError('unknown or nonshipping IA channel: ' + name)
    result, m = gate(root, date)
    if result['exit_code'] == 2:
        return result
    row = m.channels[name][1]
    env = _design_ship().hook_free_env()
    env.update(INFOARCH_SHIP_COMMIT=result['commit'], INFOARCH_SHIP_TREE=result['tree'], INFOARCH_SHIP_CHANNEL=name)
    run = subprocess.run(shlex.split(row['ship_command']), cwd=root, env=env)
    if run.returncode:
        raise ValueError('configured ship_command failed (exit ' + str(run.returncode) + ')')
    if _clean_commit(root) != (result['commit'], result['tree']):
        raise ValueError('ship_command changed the checked source')
    result['deployment'] = 'command-completed'
    result['channel'] = name
    return result


# ---- predicted merge ------------------------------------------------------------------------

def _channels_at(root, commit):
    """Shipping channels as committed in `commit` (the pushed tree decides its own merge base)."""
    names = _git(root, 'ls-tree', '--name-only', commit, layer_paths.rel('infoarch', 'channels') + '/').splitlines()
    rows = {}
    for path in names:
        if not path.endswith('.yaml'):
            continue
        try:
            data = load_yaml_text(_git_raw(root, 'show', commit + ':' + path))
        except YamlError as exc:
            raise ValueError(f'{path}: unreadable channel in the pushed commit') from exc
        if isinstance(data, dict) and data.get('ship') is True:
            rows[Path(path).stem] = data
    return rows


def _git_raw(root, *args):
    run = subprocess.run(['git', '-C', str(root), *args], env=_design_ship().hook_free_env(), capture_output=True)
    if run.returncode:
        raise ValueError('git ' + args[0] + ' failed')
    return run.stdout.decode('utf-8')


def load_yaml_text(text):
    from common import safe_load_text
    return safe_load_text(text)


def _is_zero(sha):
    return set(sha) == {'0'}


def _commit_or_none(root, sha):
    try:
        return _git(root, 'rev-parse', '--verify', '--quiet', sha + '^{commit}')
    except ValueError:
        return None


def _base():
    _design_ship()  # puts own-design-author/scripts on sys.path
    import ship_base
    return ship_base


def predicted_commit(root, base, source):
    """A synthetic merge of `source` into `base`; never referenced or pushed (shared base, ADR-20261115)."""
    # It takes the pushing user's configured email; a checkout with no identity fails here, which stops the push.
    return _base().predicted_commit(root, base, source, name='IA Gate', message='IA predicted merge validation')


def _marker_enabled(root, rev):
    """Whether `rev` commits a valid marker. A committed marker that is not a one-line "1" file stops the push."""
    kind = _kind(root, rev, MARKER.as_posix())
    if kind == 'missing':
        return False
    if kind != 'file' or _git_raw(root, 'show', rev + ':' + MARKER.as_posix()).strip() != '1':
        raise ValueError('invalid IA ship marker committed in ' + rev[:12] + '; shipment stopped')
    return True


def _bases(root, base_ref, pushed):
    """The merge base as it is now, plus what this same push sets the branch behind it to (shared base)."""
    return _base().merge_bases(root, base_ref, pushed)


def pre_push(root, refs_file, date):
    root = Path(root).resolve()
    layer_paths.guard(root)
    if refs_file is None:
        raise ValueError('pre-push requires the preserved refs file')
    updates, pushed = _base().read_push_refs(root, refs_file)  # deleted refs ship nothing
    # The extension decides whether this repository's gate is on; once called, every pushed commit is gated.
    checks, warnings, seen = [], [], set()

    def run(target, source, base_ref=None, base=None):
        tree = _git(root, 'rev-parse', target + '^{tree}')
        if tree in seen:
            return None  # the same tree was already gated in this push
        seen.add(tree)
        result, _ = gate(root, date, commit=target, source=source, predicted=base is not None)
        if base is not None:
            result.update(merge_base=base_ref, merge_base_commit=base)
        checks.append(result)
        return result if result['exit_code'] == 2 else None

    for sha, remote_ref, remote_sha in updates:
        channels = _channels_at(root, sha)
        if not _marker_enabled(root, sha):
            # Removing the committed marker does not switch the gate off for the push that removes it: say so.
            before = [] if _is_zero(remote_sha) else [_commit_or_none(root, remote_sha)]
            before += [_commit_or_none(root, row['merge_base']) for row in channels.values() if isinstance(row.get('merge_base'), str)]
            if any(rev and _marker_enabled(root, rev) for rev in before):
                note = (f'{remote_ref}: this push removes {MARKER.as_posix()}; the IA ship gate still checks it '
                        'while the remote branch or the merge base keeps the marker')
                warnings.append(note)
                print('warning: ' + note, file=sys.stderr)
        if not channels:
            raise ValueError('no ship:true IA channel in the pushed commit; the enabled IA gate cannot pass it')
        missing = sorted(name for name, row in channels.items() if not isinstance(row.get('merge_base'), str) or not row['merge_base'])
        if missing:
            raise ValueError('ship:true IA channel without merge_base (no predicted merge): ' + ', '.join(missing))
        # The pushed commit itself: an old red commit pushed to a new branch can be green once merged.
        failed = run(sha, sha)
        for base_ref in sorted({row['merge_base'] for row in channels.values()}):
            if failed:
                break
            for base in _bases(root, base_ref, pushed):
                synthetic = predicted_commit(root, base, sha)
                predicted = _channels_at(root, synthetic)
                if set(predicted) != set(channels) or any(predicted[n].get('merge_base') != channels[n].get('merge_base') for n in channels):
                    raise ValueError('predicted tree changed IA ship coverage or merge base')
                failed = run(synthetic, sha, base_ref, base)
                if failed:
                    break
        if failed:
            what = 'predicted merge IA ship gate failed' if failed['predicted_merge'] else 'pushed commit IA ship gate failed'
            return {'exit_code': 2, 'errors': [what], 'checks': checks, 'warnings': warnings}
    # The pre-push dispatcher stops on any nonzero exit: warnings travel in the body, only failures exit 2.
    return {'exit_code': 0, 'checks': checks, 'warnings': warnings + [w for c in checks for w in c['warnings']],
            'skipped': [] if updates else ['deleted refs only; no shipment']}


# ---- doctor ------------------------------------------------------------------------------------

def _dispatcher_propagates(text):
    """Run a copy of the dispatcher against probe extensions (shared base): a failing one must fail the hook."""
    _base().dispatcher_propagates(text)


def doctor(root):
    root = Path(root).resolve()
    errors, shipping = [], []
    base = layer_paths.path(root, 'infoarch', 'channels')  # a repository that moved stops here
    if not base.is_dir():
        errors.append(f'{layer_paths.rel("infoarch", "channels")}/ absent; no IA ship channel to protect')
    for path in sorted(base.glob('*.yaml')) if base.is_dir() else []:
        try:
            row = load_yaml(path)
        except YamlError:
            errors.append(f'{path.stem}: unreadable channel')
            continue
        if not isinstance(row, dict) or row.get('ship') is not True:
            continue
        shipping.append(path.stem)
        if not isinstance(row.get('ship_command'), str) or not row['ship_command'].strip():
            errors.append(f'{path.stem}: ship:true channel has no ship_command (no formal shipping entry)')
        if not isinstance(row.get('merge_base'), str) or not row['merge_base'].strip():
            errors.append(f'{path.stem}: ship:true channel has no merge_base (pre-push cannot build the predicted merge)')
    if base.is_dir() and not shipping:
        errors.append('no ship:true IA channel declared')
    marker = root / MARKER
    if marker.is_symlink() or not marker.is_file() or marker.read_text().strip() != '1':
        errors.append('IA ship marker missing or invalid (' + MARKER.as_posix() + ')')
    try:
        hook = Path(_git(root, 'rev-parse', '--git-path', 'hooks/pre-push'))
        if not hook.is_absolute():
            hook = root / hook
        extension = hook.parent / EXTENSION
        if not hook.is_file() or not os.access(hook, os.X_OK):
            raise ValueError('pre-push hook missing')
        text = hook.read_text()
        if 'pre-push.d' not in text or '"$ext"' not in text or 'scan-push' not in text:
            raise ValueError('scanner-preserving pre-push dispatcher missing')
        _dispatcher_propagates(text)
        if (not extension.is_file() or not os.access(extension, os.X_OK)
                or extension.read_bytes() != (SKILL / 'hooks' / EXTENSION).read_bytes()):
            raise ValueError('current IA pre-push extension missing (' + EXTENSION + ')')
    except (OSError, ValueError, subprocess.SubprocessError) as exc:
        errors.append(str(exc))
    return {'exit_code': 2 if errors else 0, 'errors': errors, 'channels': shipping,
            'production_protected': False, 'scope': 'configuration-diagnostic'}


# ---- maintenance (own-session-close Step 2.5) ------------------------------------------------

def _dirty(root):
    rows = _git_raw(root, 'status', '--porcelain=v1', '-z', '--untracked-files=all').split('\0')
    paths, i = [], 0
    while i < len(rows):
        row = rows[i]
        i += 1
        if not row:
            continue
        paths.append(row[3:])
        if row[:1] in ('R', 'C') or row[1:2] in ('R', 'C'):
            paths.append(rows[i])
            i += 1
    return paths


def _atoms(ssot, legacy=False):
    """The positioning elements of an SSOT as written in its file. A schema 4 file also writes its facts and entities
    there (`legacy`); a loaded model's injected dictionary view is not the file's, so it is never compared."""
    if not isinstance(ssot, dict):
        return {}
    out = {aid: atom for block in list(check.BLOCKS) + (['facts', 'entities'] if legacy else [])
           for aid, atom in (ssot.get(block) or {}).items()}
    # Arrows are positioning elements too: a changed degree or a new `supports` moves the outlines standing on it.
    out.update({f'{e.get("kind")}:{e.get("from")}:{e.get("to")}': e for e in ssot.get('edges') or [] if isinstance(e, dict)})
    return out


def maintain(root, date, within_days=None):
    root = Path(root).resolve()
    result = {'exit_code': 0, 'status': 'skipped', 'errors': [], 'warnings': [], 'due': [], 'changed_paths': [],
              'impacted_outlines': [], 'uncovered_judgments': 0}
    # A skip is only for a repository that never had the layer: a moved one raises here (never a skip, never "0 found").
    if not layer_paths.has_ia(root):
        return {'exit_code': 0, 'status': 'skipped', 'reason': f'{layer_paths.rel("infoarch")}/ and {layer_paths.rel("positioning_dir")}/ absent'}
    today = dt.date.fromisoformat(date)
    expiry = load_ref('expiry.json')
    within = expiry['due_within_days'] if within_days is None else within_days
    if type(within) is not int or within < 0:
        raise ValueError('due window must be a nonnegative integer')
    report, m = check.check(root, date)
    result.update(status='checked', errors=[f.code + ': ' + f.message for f in report.findings if f.level == 'fail'],
                  warnings=[f.code + ': ' + f.message for f in report.findings if f.level == 'warn'])
    if m.ssot is None:
        result['exit_code'] = 2
        return result
    shipped = set(shipped_outlines(m))
    refs = {oid: check.outline_dependencies(m, o) for oid, (_, o) in m.outlines.items()}
    days = {**expiry['expiry_days'], **((m.ssot.get('policy') or {}).get('expiry_days') or {})}
    for block, kind in (('proofs', 'proof'), ('facts', 'fact')):
        for aid, atom in sorted(m.ssot[block].items()):
            exp = check._expiry(atom, days[kind]) if atom['state'] == 'proposed' else None
            if exp is None or not today <= exp <= today + dt.timedelta(days=within):
                continue
            users = sorted(oid for oid, ids in refs.items() if aid in ids)
            result['due'].append({'id': aid, 'expires': exp.isoformat(), 'outlines': users, 'shipped': bool(shipped & set(users))})

    # What changed since the shipping merge base (committed) and in the working tree (uncommitted).
    prefix = layer_paths.rel('infoarch') + '/'
    prefixes = (prefix, layer_paths.rel('positioning_dir') + '/')
    dict_prefix = dictionary.DICTIONARY_DIR.as_posix() + '/'  # the values and names an outline copies live here
    changed, old_ref = set(p for p in _dirty(root) if p.startswith((*prefixes, dict_prefix))), 'HEAD'
    bases = sorted({row.get('merge_base') for _, row in m.channels.values() if row['ship'] and row.get('merge_base')})
    for ref in bases:
        try:
            fork = _git(root, 'merge-base', ref, 'HEAD')
        except ValueError:
            result['warnings'].append(f'merge_base {ref} is not resolvable here; committed IA changes are not listed')
            continue
        changed |= set(p for p in _git(root, 'diff', '--name-only', fork, 'HEAD', '--', *prefixes, dict_prefix).splitlines() if p)
        old_ref = fork
    result['changed_paths'] = sorted(changed)
    impacted = set()
    for path in changed:
        stem = Path(path).stem
        if path.startswith(prefix + check.SCRIPTS_DIR + '/') and stem in m.outlines:
            impacted.add(stem)
        elif path.startswith(dict_prefix):
            impacted |= set(m.outlines)  # official names and fixed values apply to every outline
        elif path == check.SSOT_PATH.as_posix():
            try:
                before = load_yaml_text(_git_raw(root, 'show', old_ref + ':' + path))
            except (ValueError, YamlError):
                before = None
            legacy = isinstance(before, dict) and before.get('schema_version') == 4
            old, new = _atoms(before, legacy), _atoms(m.ssot, legacy)
            moved = {aid for aid in set(old) | set(new) if old.get(aid) != new.get(aid)}
            if before is None or any(aid.startswith('ent-') for aid in moved):
                impacted |= set(m.outlines)  # a schema 4 tree's official names apply to every outline
            impacted |= {oid for oid, ids in refs.items() if ids & moved}
    result['impacted_outlines'] = sorted(impacted)

    if report.exit_code < 2:
        jrep, _, _ = judge.run(root, date)
        result['uncovered_judgments'] = len(jrep.uncovered)
        for f in jrep.findings:
            if f.level in ('fail', 'warn'):
                result['errors' if f.level == 'fail' else 'warnings'].append(f.code + ': ' + f.message)
    if result['due']:
        result['warnings'].append(f'{len(result["due"])} 件の証拠・固定値の期限が {within} 日以内に来る')
    result['exit_code'] = 2 if result['errors'] else (1 if result['warnings'] else 0)
    return result
