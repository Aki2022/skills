"""Declarative ship channels and strict evidence binding; never deploys by itself."""
import hashlib
import json
from pathlib import Path, PurePosixPath
import re

import item_checks
import layer_paths
import measurement_profiles
import thin_layer


def _relative(value):
    if not isinstance(value,str) or not value or '\\' in value or value.startswith('/') or any(p in ('','.','..') for p in value.split('/')):
        raise ValueError('ship artifact must be a repository-relative path')
    if PurePosixPath(value).parts[0]=='.git':
        raise ValueError('git metadata is not a ship artifact')
    return value


def _argv(value, *, port=False):
    if not isinstance(value,list) or not value or any(not isinstance(v,str) or not v or '\0' in v for v in value):
        raise ValueError('ship commands require a nonempty argv array')
    if port and not any('{port}' in v for v in value):
        raise ValueError('render server command must bind the assigned {port}')
    return value


def _merge_base(value):
    if not isinstance(value,str) or not value or value.startswith('-') or any(c.isspace() for c in value):
        raise ValueError('gate requires an explicit merge_base ref')


def _render_servers(servers):
    if not isinstance(servers,dict) or not servers:raise ValueError('gate requires bound render servers')
    for env,server in servers.items():
        # A row either starts its own server or renders another path of a server another row starts.
        if not isinstance(env,str) or not re.fullmatch(r'[A-Z][A-Z0-9_]*',env) or not isinstance(server,dict) or set(server) not in ({'command','path'},{'same_as','path'}):
            raise ValueError('invalid render server')
        if 'same_as' in server:
            owner=servers.get(server['same_as'])
            if not isinstance(owner,dict) or 'command' not in owner:
                raise ValueError('render server same_as must name a row that starts its own server')
        else:
            _argv(server['command'],port=True)
        path=server['path']
        if not isinstance(path,str) or not path.startswith('/') or path.startswith('//') or any(c in path for c in ('#','\\','\0','\n','\r')):
            raise ValueError('render server path must be local to the assigned origin')


def validate_integration_gate(config):
    """An explicit local PR gate is never a production shipment declaration."""
    if 'integration_gate' not in config:return None
    row=config['integration_gate']
    if not isinstance(row,dict) or set(row)-{'media','merge_base','prepare_command','render_servers'}:
        raise ValueError('invalid local integration gate')
    if row.get('media')!='web':raise ValueError('only web local integration gates are implemented')
    _merge_base(row.get('merge_base'))
    _render_servers(row.get('render_servers'))
    if 'prepare_command' in row:_argv(row['prepare_command'])
    return row


def validate_channels(config):
    """Validate config's optional channels, returning only explicitly shipped channels."""
    rows=config.get('channels',{})
    if not isinstance(rows,dict):raise ValueError('channels must be an object')
    selected={}
    fields={'ship','media','ship_command','artifacts','merge_base','build_command','render_servers'}
    for name,row in rows.items():
        if not isinstance(name,str) or not re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9_-]*',name) or not isinstance(row,dict) or set(row)-fields or type(row.get('ship')) is not bool:
            raise ValueError('invalid ship channel')
        if not row['ship']:continue
        if row.get('media')!='web':raise ValueError('only web ship channels are implemented')
        _argv(row.get('ship_command'))
        if 'build_command' in row:_argv(row['build_command'])
        _merge_base(row.get('merge_base'))
        artifacts=row.get('artifacts')
        if not isinstance(artifacts,list) or not artifacts or len(set(artifacts))!=len(artifacts):
            raise ValueError('ship channel requires nonempty unique artifact paths')
        for path in artifacts:_relative(path)
        _render_servers(row.get('render_servers'))
        selected[name]=row
    return selected


def safe_path(root,relative):
    _relative(relative)
    root=Path(root).resolve();path=root/relative
    if not path.resolve().is_relative_to(root):raise ValueError('ship artifact escapes repository')
    cursor=path
    while cursor!=root:
        if cursor.is_symlink():raise ValueError('symlinked ship artifacts are unsupported')
        cursor=cursor.parent
    return path


def artifact_hashes(root,paths):
    """Expand configured output directories into the exact nonempty file/hash set."""
    root=Path(root).resolve()
    files={}
    for name in paths:
        path=safe_path(root,name)
        if not path.exists():raise ValueError('ship artifact missing: '+name)
        candidates=[path] if path.is_file() else sorted(path.rglob('*'))
        found=0
        for candidate in candidates:
            rel=candidate.relative_to(root).as_posix();safe_path(root,rel)
            if candidate.is_dir():continue
            if not candidate.is_file():raise ValueError('unsupported artifact type')
            content=candidate.read_bytes()
            files[rel]=hashlib.sha256(content).hexdigest();found+=1
        if not found:raise ValueError('zero ship artifact files: '+name)
    if not files:raise ValueError('zero ship artifact files')
    return dict(sorted(files.items()))


def read_json(path):
    return json.loads(Path(path).read_text())


def l0_target_count(counts):
    """What L0 counted as ship targets: the items, or (a thin-layer repository has none) the checks of its floor. Zero is
    never a pass, in either form."""
    thin=counts.get('thin_layer')
    return thin.get('floor',0) if isinstance(thin,dict) else counts.get('items',0)


def validate_thin_layer(root,items,expected,l0_counts):
    """The last line for a thin-layer repository: with no items there is nothing for the usual evidence to say, so the floor is
    what proves anything was measured. -> False for a repository in the item format (nothing is read for it beyond the switch).

    Fails closed: a thin-layer repository whose manifest has no floor, a shrunk floor, a page without every floor check
    measured at zero, or no record of what its deviations did, is not ship evidence. L0 guards the same list; this is the
    guard that still stands if L0's output was not what produced the evidence."""
    from design_author import read_data  # deferred: design_author does not import this module
    config_path=layer_paths.path(root,'design_config')
    if not config_path.exists():return False
    config=read_data(config_path)
    if not isinstance(config,dict) or config.get('thin_layer') is not True:return False
    manifest_path=layer_paths.path(root,'resolved','web.json')
    if not manifest_path.is_file():raise ValueError('thin-layer repository without a resolved manifest; rerun L0')
    manifest=read_json(manifest_path)
    block=manifest.get('thin_layer')
    if not isinstance(block,dict):raise ValueError('thin-layer repository whose manifest records no floor; rerun L0')
    collect=(manifest.get('item_checks') or {}).get('collect')
    problems=item_checks.verify_thin_floor({'floor':block.get('floor'),'collect':collect})
    if problems:raise ValueError('; '.join(problems))
    if (l0_counts.get('thin_layer') or {}).get('floor')!=len(block['floor']):
        raise ValueError('L0 stage does not report the floor the manifest records')
    record=items.get('thin_layer')
    if not isinstance(record,dict):raise ValueError('thin-layer floor evidence missing from the item verification record')
    checks=thin_layer.measured_checks(manifest)
    if record.get('floor')!=sorted(c for c in checks if not c.startswith('rule:')) or record.get('rules')!=sorted(c for c in checks if c.startswith('rule:')):
        raise ValueError('thin-layer floor evidence does not cover the checks the manifest asks for')
    measured=record.get('measured')
    if not isinstance(measured,dict) or sorted(measured)!=sorted(expected):
        raise ValueError('thin-layer floor evidence does not cover every rendered target')
    for label in expected:
        row=measured[label]
        if not isinstance(row,dict) or sorted(row)!=sorted(checks) or any(row[c]!=0 for c in checks):
            raise ValueError('thin-layer floor evidence is partial, unmeasured or failing on '+label)
    declared=sorted(d['id'] for d in manifest['item_checks'].get('deviations',[]))
    if sorted(record.get('deviations') or {})!=declared:
        raise ValueError('thin-layer record does not say what each declared deviation did')
    return True


def validate_web_result(root,result,urls):
    """Reject a zero/partial result even when an orchestrator exits successfully."""
    root=Path(root)
    layer_paths.guard(root)  # a repository this version does not read is never ship evidence
    if result.get('exit_code') not in (0,1) or result.get('errors'):
        raise ValueError('L0/L1/L2 result failed')
    if 'mode' in result:raise ValueError('a diagnostic report-all run is not ship evidence')
    config=read_json(layer_paths.path(root,'validation'))
    from web_check import render_targets  # deferred: web_check imports the L0 checker
    targets=render_targets(config)
    expected=[t['label'] for t in targets]
    servers=[row['env'] for row in config['urls']]
    if not servers or len(set(servers))!=len(servers) or set(servers)!=set(urls):
        raise ValueError('render servers must cover exactly all validation endpoints')
    stages=result.get('stages',[])
    items=read_json(layer_paths.path(root,'resolved','items.json'))
    pairs=items.get('afm_pairs')
    if not isinstance(pairs,list) or items.get('failures') or items.get('pages')!=expected or 'mode' in items:
        raise ValueError('missing or failed adopted item verification')
    if [r.get('stage') for r in stages]!=['L0','L1']+['L2']*len(expected)+['ITEMS']+(['AFM'] if pairs else []):
        raise ValueError('incomplete L0/L1/L2/ITEMS/AFM stage evidence')
    checked=stages[len(expected)+2]
    if checked.get('exit_code')!=0 or checked.get('afm_pairs')!=len(pairs) or checked.get('failures'):
        raise ValueError('partial or failed adopted item verification')
    if pairs:
        afm=stages[-1];record=read_json(layer_paths.path(root,'resolved','afm.json'))
        if 'unavailable' in afm or 'unavailable' in record:
            # The on-device model could not run. AFM findings are advisory, so this ships with a warning, but only in
            # the exact shape web_check writes: a stage marked unavailable, fewer pages judged than pairs, a reason.
            judged=afm.get('judged')
            if (afm.get('unavailable') is not True or afm.get('exit_code')!=1 or type(judged) is not int
                    or not 0<=judged<len(pairs) or len(record.get('verdicts',[]))!=judged
                    or record.get('pairs')!=pairs or record.get('uncovered')
                    or not isinstance(record.get('unavailable'),str) or not record['unavailable'].strip()):
                raise ValueError('partial or failed AFM stage')
        elif (afm.get('exit_code') not in (0,1) or record.get('pairs')!=pairs or record.get('uncovered')
                or afm.get('judged')!=len(pairs) or len(record.get('verdicts',[]))!=len(pairs)):
            raise ValueError('partial or failed AFM stage')
    thin=validate_thin_layer(root,items,expected,stages[0].get('counts',{}))
    # items are what L0 counts; a thin-layer repository has none, and its floor (checked just above) is the count that matters
    if stages[0].get('exit_code') not in (0,1) or (not thin and stages[0].get('counts',{}).get('items',0)<=0):
        raise ValueError('zero or failed L0 stage')
    if stages[1].get('exit_code')!=0 or stages[1].get('targets')!=len(config['html']) or not config['html']:
        raise ValueError('zero, partial or failed L1 stage')
    environment=layer_paths.path(root,'render_environment');fixed=read_json(environment)
    environment_hash=hashlib.sha256(environment.read_bytes()).hexdigest()
    evidence={}
    for i,target in enumerate(targets):
        stage=stages[i+2];env=target['env']
        if stage.get('exit_code')!=0 or stage.get('target_env')!=target['label']:
            raise ValueError('partial or failed L2 stage')
        l2_rel=layer_paths.rel('resolved','l2-'+str(i)+'.json')
        path=safe_path(root,l2_rel);measured=read_json(path)
        if measured.get('state')!=target['state']:
            raise ValueError('interaction state evidence does not match the declared steps')
        profile=target['profile']
        default=measurement_profiles.load()['endpoint_default']
        if profile not in measurement_profiles.profile_ids() or stage.get('profile',default)!=profile or measured.get('profile',default)!=profile:
            raise ValueError('rendering profile evidence mismatch')
        actual=measured.get('environment',{})
        if measured.get('url')!=urls[env] or actual.get('repeat_equal') is not True or actual.get('runtime')!=fixed['runtime'] or actual.get('config_sha256')!=environment_hash or measured.get('failures'):
            raise ValueError('unbound or failed fixed rendering evidence')
        runs=measured.get('runs',[])
        # The measurement runs in the fixed environment's own order (the flags may list the same set in any order), so the runs are
        # expected in that order. The validation config must still name the same set as the environment.
        env_widths=[v['width'] for v in fixed['viewports']]
        expected_runs=[(repeat,scheme,width) for repeat in (0,1) for scheme in fixed['schemes'] for width in env_widths]
        if sorted(config['viewports'])!=sorted(env_widths) or sorted(config['schemes'])!=sorted(fixed['schemes']):
            raise ValueError('zero or partial fixed rendering runs')
        if not expected_runs or [(r.get('repeat'),r.get('scheme'),r.get('width')) for r in runs]!=expected_runs:
            raise ValueError('zero or partial fixed rendering runs')
        half=len(runs)//2
        for first,second in zip(runs[:half],runs[half:]):
            a={k:v for k,v in first.items() if k!='repeat'};b={k:v for k,v in second.items() if k!='repeat'}
            if a!=b or not re.fullmatch(r'[a-f0-9]{64}',a.get('render_evidence',{}).get('screenshot_sha256','')):
                raise ValueError('fixed rendering repeats differ')
        evidence[l2_rel]=hashlib.sha256(path.read_bytes()).hexdigest()
    return evidence
