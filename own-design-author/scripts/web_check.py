#!/usr/bin/env python3
"""Run real L0 -> L1 -> L2. Rendering requires caller authorization before invocation. Exit 3: validation.json is an input error (named, not a rendering failure)."""
import argparse
import copy
import json
import os
import re
from pathlib import Path, PurePosixPath
import signal
import subprocess
import sys
import layer_paths
import measurement_hosts
import measurement_profiles
import thin_layer
from design_author import check_design, git_root, inside, read_data, CATALOG
from reporting import empty_report,stage,skip
from page_inventory import check_pages, PAGES_REQUIRED, PAGES_OPTIONAL
from afm_judge import judge, AfmUnavailable
from item_checks import L2_GATED


def layer_file(root,key):
    """A layer file the rule names, kept inside the layers root (a symlink may not lead out of it)."""
    layers=layer_paths.path(root,'layers')
    return inside(layers,PurePosixPath(layer_paths.rel(key)).relative_to(layer_paths.LAYERS_ROOT))


class RenderUnavailableError(ValueError):
    """A measurement stopped before it wrote its report. The message is the measurement's own last stderr line (or says it printed
    none), so the person who pushed reads the cause, never the rendering-endpoint line that names no cause."""


class ValidationInputError(ValueError):
    """validation.json cannot be read as written: a key in the wrong place, an unusable row or host. An input error (exit 3),
    never the rendering-endpoint line: the message names the key or row and where the fix goes."""


# The keys validation.json may carry: what the readers consume, what the real files use and what the fixtures write.
TOP_REQUIRED=('schema_version','html','urls','viewports','schemes')
TOP_OPTIONAL=('pages','parallel')
ROW_KEYS=('env','profile','states','measurement_hosts')


def key_home(key):
    """Where a key that validation.json knows belongs ('in a urls[] row'), or None for a key it does not know."""
    if key in ROW_KEYS:return 'in a urls[] row'
    if key in TOP_REQUIRED+TOP_OPTIONAL:return 'at the top level'
    if key in PAGES_REQUIRED+PAGES_OPTIONAL:return 'in pages'
    return None


def unknown_key(key,place,allowed):
    home=key_home(key)
    return f'unknown key "{key}" {place}; '+(f'{key} belongs {home}' if home else 'allowed: '+', '.join(allowed))


def check_row(row,ref):
    """One `urls[]` row: an object of known keys that names its environment variable. `ref` says which row (urls[2])."""
    if not isinstance(row,dict):raise ValidationInputError(f'{ref}: a row is an object such as {{"env": "DESIGN_WEB_URL"}}')
    for key in row:
        if key not in ROW_KEYS:raise ValidationInputError(unknown_key(key,'in '+ref,ROW_KEYS))
    if not isinstance(row.get('env'),str):raise ValidationInputError(f'{ref}: "env" must name an environment variable (a string)')


def check_validation_keys(config):
    """The reader of validation.json: unknown keys (top level and rows), missing keys and unusable rows are input errors that say what and where."""
    if not isinstance(config,dict):raise ValidationInputError('the file must be a JSON object')
    for key in config:
        if key not in TOP_REQUIRED+TOP_OPTIONAL:raise ValidationInputError(unknown_key(key,'at the top level',TOP_REQUIRED+TOP_OPTIONAL))
    missing=[k for k in TOP_REQUIRED if k not in config]
    if missing:raise ValidationInputError('missing key '+', '.join(f'"{k}"' for k in missing)+' at the top level')
    if config['schema_version']!=1:raise ValidationInputError('schema_version must be 1')
    if isinstance(config['urls'],list):
        for index,row in enumerate(config['urls']):check_row(row,f'urls[{index}]')


def validation_endpoint(row,ref='urls[]'):
    check_row(row,ref)
    # A row without a profile means the registry's endpoint default (kept so older validation files still read); the
    # profile ids themselves are the registry's, never spelled here.
    profile=row.get('profile',measurement_profiles.load()['endpoint_default'])
    measurement_profiles.profile(profile)
    return row['env'],profile


def validation_hosts(row,ref='urls[]'):
    """The measurement hosts a rendering URL declares (the page's tag hosts; the outline's `measurement.hosts` must equal them: own-infoarch-author's check), or None.
    An unusable list is an error: a declared host that is silently dropped would send the tag to the network at push time."""
    if 'measurement_hosts' not in row:return None
    try:return measurement_hosts.parse_host_list(row['measurement_hosts'])
    except ValueError as error:raise ValidationInputError(f'{ref}: {error}') from error


def host_field(hosts):
    """A target carries `measurement_hosts` only when its URL declares some, so a target without them is exactly what it always was."""
    return {'measurement_hosts':hosts} if hosts else {}


def host_args(target):
    """The renderer's flag for a target's declared hosts (none for a target without any)."""
    return ['--measurement-hosts',','.join(target['measurement_hosts'])] if target.get('measurement_hosts') else []


CAUSE_LIMIT=640  # room for a runtime mismatch line that names every differing key


def stderr_detail(path,limit=240):
    """The last non-empty line a measurement printed to stderr, absolute paths blanked and cut to `limit`; None if nothing."""
    try:lines=[l.strip() for l in Path(path).read_text(errors='replace').splitlines() if l.strip()]
    except OSError:return None
    if not lines:return None
    return re.sub(r'(?<![\w<])/(?:[^\s/:"\']+/)*[^\s/:"\']*','<path>',lines[-1])[:limit]


STATE_NAME=re.compile(r'[a-z0-9][a-z0-9-]{0,39}')
STEP_ACTIONS=('click','focus','fill','submit')
MAX_STEPS=20


def state_steps(steps):
    """Declarative steps only: one action naming a CSS selector, plus `value` for fill. No code."""
    if not isinstance(steps,list) or not 0<len(steps)<=MAX_STEPS:
        raise ValueError(f'a state needs 1 to {MAX_STEPS} steps')
    for step in steps:
        actions=[k for k in STEP_ACTIONS if isinstance(step,dict) and k in step]
        allowed={actions[0],'value'} if actions==['fill'] else set(actions)
        if (len(actions)!=1 or set(step)!=allowed or not isinstance(step[actions[0]],str) or not step[actions[0]].strip()
                or (actions==['fill'] and not isinstance(step.get('value'),str))):
            raise ValueError('a state step is one of click/focus/submit: <selector> or fill: <selector> with value')
    return steps


def render_targets(config):
    """Every render the gate runs: each URL as declared, then each of its named states as `<env>#<state>`."""
    targets=[]
    for index,row in enumerate(config['urls']):
        ref=f'urls[{index}]'
        env,profile=validation_endpoint(row,ref)
        hosts=validation_hosts(row,ref)
        targets.append({'label':env,'env':env,'profile':profile,'state':None,**host_field(hosts)})
        states=row.get('states')
        if states is None:continue
        if not isinstance(states,dict) or not states:
            raise ValidationInputError(f'{ref}: states must name at least one state')
        for name,steps in states.items():
            if not isinstance(name,str) or not STATE_NAME.fullmatch(name):
                raise ValidationInputError(f'{ref}: state names use lowercase letters, digits and hyphens')
            try:steps=state_steps(steps)
            except ValueError as error:raise ValidationInputError(f'{ref}: state "{name}": {error}') from error
            targets.append({'label':env+'#'+name,'env':env,'profile':profile,'state':{'name':name,'steps':steps},**host_field(hosts)})
    return targets


def page_evidence(root,targets,spec):
    """Per rendered page or state: which components are present and what each collected checker found (all runs)."""
    pages=[]
    for index,target in enumerate(targets):
        index=target.get('l2_index',index)  # report-all skips unrendered targets
        measured=read_data(inside(layer_paths.path(root,'resolved'),'l2-'+str(index)+'.json'))
        pages.append(page_of(target['label'],index,measured,spec))
    return pages


def page_of(env,index,measured,spec):
    """One rendered page from its measure_render report. The build-time gate (own-web-build measure_items.py) reads it too."""
    runs=[r for r in measured.get('runs',[]) if r.get('repeat',0)==0]
    if not runs or any(not isinstance(r.get('item_checks'),dict) for r in runs):
        raise ValueError('L2 item check evidence missing')
    keys=list(spec['applicability'])+[c for c in spec['collect'] if c.startswith('rule:')]
    presence={key:max(int(r['item_checks']['presence'].get(key,0)) for r in runs) for key in keys}
    results={}
    for checker in spec['collect']:
        rows=[r['item_checks']['results'].get(checker) for r in runs]
        if any(not isinstance(row,dict) or row.get('checked') is not True for row in rows):
            results[checker]=None
        else:
            results[checker]={'count':sum(row['count'] for row in rows),
                              'sample':[x for row in rows for x in row.get('sample',[])][:4]}
    # What each declared deviation matched and suppressed on this page (a thin-layer repository only; the widest run counts).
    deviations={}
    for r in runs:
        for ident,row in (r['item_checks'].get('deviations') or {}).items():
            seen=deviations.setdefault(ident,{'matched':0,'suppressed':0,'invalid':[]})
            seen['matched']=max(seen['matched'],int(row.get('matched',0)))
            seen['suppressed']=max(seen['suppressed'],int(row.get('suppressed',0)))
            seen['invalid']=sorted(set(seen['invalid'])|set(row.get('invalid',[])))
    return {'env':env,'index':index,'runs':runs,'presence':presence,'results':results,'deviations':deviations}


SHOWN_PAIRS,SHOWN_PATHS=3,3
HEX64=re.compile(r'[a-f0-9]{64}')


def _plain(value,limit):
    """A report field as one short printable run: the report is data, so nothing in it may add a line or a long text."""
    return re.sub(r'[^\x21-\x7e]+','',str(value))[:limit]


def repeat_diff_detail(failure):
    """Which (scheme, width) pair and which key paths differed between the two renders, from a non-deterministic-render
    failure: the cause the gate line keeps after the per-target report is deleted. Empty for an old bare failure."""
    parts=[]
    rows=failure.get('rows')
    if isinstance(rows,dict) and type(rows.get('first')) is int and type(rows.get('second')) is int:
        parts.append('rows '+str(rows['first'])+' vs '+str(rows['second']))
    pairs=[p for p in failure.get('pairs') if isinstance(p,dict)] if isinstance(failure.get('pairs'),list) else []
    for pair in pairs[:SHOWN_PAIRS]:
        raw=pair.get('paths') if isinstance(pair.get('paths'),list) else []
        paths=[x for x in (_plain(p.get('path') if isinstance(p,dict) else None,60) for p in raw) if x]
        rest=max(0,len(paths)-SHOWN_PATHS)+(pair['more'] if type(pair.get('more')) is int and pair['more']>0 else 0)
        text=_plain(pair.get('scheme'),12)+'/'+_plain(pair.get('width'),6)+': '+', '.join(paths[:SHOWN_PATHS])+(f', +{rest} more' if rest else '')
        shots=pair.get('screenshots')
        if isinstance(shots,list) and len(shots)==2 and all(isinstance(x,str) and HEX64.fullmatch(x) for x in shots):
            text+='; screenshots '+shots[0][:12]+' vs '+shots[1][:12]
        parts.append(text)
    hidden=max(0,len(pairs)-SHOWN_PAIRS)+(failure['more_pairs'] if type(failure.get('more_pairs')) is int and failure['more_pairs']>0 else 0)
    if hidden:parts.append(f'+{hidden} more pairs')
    return ' | '.join(parts)


def found_checks(env,measured):
    """The fixed check ids a rendered page failed with, and how many each: the reason a plain L2 failure must show.
    A non-deterministic-render also names the differing pair(s), the first paths and both screenshot hashes."""
    found={};detail={}
    for failure in measured.get('failures',[]):
        if isinstance(failure,dict) and isinstance(failure.get('id'),str):
            found[failure['id']]=found.get(failure['id'],0)+1
            if failure['id']=='non-deterministic-render' and 'non-deterministic-render' not in detail:
                detail['non-deterministic-render']=repeat_diff_detail(failure)
    return 'L2 '+env+' found: '+', '.join(f'{k} {v}'+(f' ({detail[k]})' if detail.get(k) else '') for k,v in sorted(found.items()))


def judge_items(manifest,pages):
    """The ITEMS judgment of rendered pages -> (machine, afm_pairs, failures, not_applicable, causes, thin_record, thin_warnings).

    Shared by the pre-push gate (verify_items) and the build-time gate (own-web-build measure_items.py), so both fail
    the same page on the same checks."""
    routes=manifest['coverage']['item_routes'];spec=manifest['item_checks']
    machine,afm_pairs,failures,not_applicable,causes={},[],[],0,{}
    for ident,row in sorted(routes.items()):
        if row['route'] not in ('machine','afm'):continue  # uncovered items already stop ship in L0
        # Declared page rules apply only where their selectors match; other rules were verified in L0.
        rule_checks=[c for c in row['checkers'] if c.startswith('rule:') and c in spec['collect']]
        gate=rule_checks if row['route']=='machine' else [c for c in row.get('presence',[]) if c in spec['collect']]
        only_rules=row['route']=='afm' or len(rule_checks)==len(row['checkers'])
        for page in pages:
            # A row checked only by declared rules applies where those rules' selectors match, not by the component.
            absent=(all(page['presence'][c]==0 for c in gate) if gate and only_rules else
                    row['document'] in spec['applicability'] and page['presence'][row['document']]==0)
            if absent:
                not_applicable+=1
                machine.setdefault(ident,{})[page['env']]='n/a' if row['route']=='machine' else None
                continue
            if row['route']=='afm':
                afm_pairs.append([ident,page['env']]);continue
            status='pass'
            for checker in row['checkers']:
                if checker in L2_GATED or (checker.startswith('rule:') and checker not in spec['collect']):continue
                if checker in rule_checks and page['presence'][checker]==0:continue
                found=page['results'].get(checker)
                if found is None:
                    cause=f"{page['env']}: {checker} was not measured"
                elif found['count']:
                    cause=f"{page['env']}: {checker} {found['count']} ({'; '.join(found['sample'])})"
                else:continue
                status='fail';failures.append(f"{ident} on {cause}");causes.setdefault(cause,[]).append(ident)
            machine.setdefault(ident,{})[page['env']]=status
    thin=manifest.get('thin_layer')
    thin_record,thin_warnings=None,[]
    if thin:
        # No item says which checks apply: every floor check (and every rule the repository named) is judged on every page.
        floor_failures,floor_causes,thin_record,thin_warnings=thin_layer.verify(manifest,pages)
        failures.extend(floor_failures)
        for cause,names in floor_causes.items():causes.setdefault(cause,[]).extend(names)
    return machine,afm_pairs,failures,not_applicable,causes,thin_record,thin_warnings


def verify_items(root,l0,targets,report,final=True,mode=None,unrendered=()):
    """Machine items are checked by code on every page where they apply; AFM gets only applicable leftovers.

    Called after each rendered page with the pages so far (final=False): a failure is recorded and stops the
    run before the next page renders; a pass records nothing until the last page (final=True).
    """
    manifest=l0['manifest']['web'];routes=manifest['coverage']['item_routes'];spec=manifest['item_checks']
    pages=page_evidence(root,targets,spec)
    machine,afm_pairs,failures,not_applicable,causes,thin_record,thin_warnings=judge_items(manifest,pages)
    thin=manifest.get('thin_layer')
    if not final and not failures:
        return pages,afm_pairs,0
    machine={k:{e:v for e,v in pages_.items() if v} for k,pages_ in machine.items()}
    # A declared rule whose selectors match nothing on any page checked nothing: often a typo, never a pass.
    # A prohibition that finds nothing on every page is the good outcome, not a typo: only decision rules are warned about.
    prohibited={'rule:'+p['rule'] for p in manifest.get('prohibitions',[]) if p.get('rule')}
    for checker in sorted(c for c in spec['collect'] if c.startswith('rule:') and c not in prohibited) if final else ():
        if all(page['presence'][checker]==0 for page in pages):
            report.setdefault('warnings',[]).append(f"rule {checker[5:]} never applied on any rendered page; check its selectors")
    record=inside(layer_paths.path(root,'resolved'),'items.json')
    row={'schema_version':1,'pages':[p['env'] for p in pages],'machine':machine,'afm_pairs':afm_pairs,'failures':failures}
    if thin_record is not None:
        row['thin_layer']=thin_record
        if final:report.setdefault('warnings',[]).extend(thin_warnings)
    if mode:row.update(mode=mode,unrendered=list(unrendered))  # a diagnostic record, never ship evidence
    record.write_text(json.dumps(row,ensure_ascii=False,indent=1))
    code=2 if failures else 0
    report['stages'].append({'stage':'ITEMS','exit_code':code,'machine_items':sum(1 for r in routes.values() if r['route']=='machine'),
        'afm_pairs':len(afm_pairs),'not_applicable':not_applicable,'failures':len(failures),
        **({'floor_checks':len(thin_record['floor'])+len(thin_record['rules'])} if thin_record is not None else {})})
    stage(report['report'],'ITEMS',code,len(pages))
    if failures:
        report['exit_code']=2
        # One line per cause, naming every adopted item it breaks; per-item rows stay in items.json.
        report['errors'].extend((f"{cause} — breaks floor checks {', '.join(ids)}" if thin else f"{cause} — breaks adopted items {', '.join(ids)}")
                                for cause,ids in causes.items())
    return pages,afm_pairs,code


def run_afm(root,l0,config,pages,afm_pairs,report):
    if not afm_pairs:
        skip(report['report'],'AFM','no applicable adopted item needs AFM judgment')
        return 0
    candidates={row['id']:row for row in l0.get('afm_candidates',[])}
    scheme=config['schemes'][0];width=max(config['viewports'])
    merged={'errors':[],'warnings':[],'uncovered':[],'screened':[],'calls':0,'cached':0,'shrunk':0}
    artifacts=[]
    unavailable=None  # why the on-device model could not judge; AFM findings are advisory, so this is a warning, never a failure
    for page in pages:
        wanted=[candidates[i] for i,env in afm_pairs if env==page['env']]
        if not wanted:continue
        chosen=[r for r in page['runs'] if r.get('width')==width and r.get('scheme')==scheme]
        if len(chosen)!=1:raise ValueError('L2 capture for AFM missing')
        digest=chosen[0].get('render_evidence',{}).get('screenshot_sha256','')
        path=inside(layer_paths.path(root,'resolved'),'screens/'+digest+'.png')
        if not path.is_file():raise ValueError('L2 screenshot for AFM missing')
        artifact={'id':f"L2:{page['env']}:{width}:{scheme}",'kind':'image','path':str(path)}
        artifacts.append(artifact['id'])
        for run in page['runs']:
            if run is not chosen[0]:
                report['report']['skipped'].append({'id':f"AFM:{page['env']}:{run.get('width')}:{run.get('scheme')}",
                    'reason':'AFM judges the widest viewport in the first scheme'})
        try:result=judge(wanted,[artifact])
        except AfmUnavailable as error:
            unavailable=str(error).strip() or type(error).__name__;break
        for key in ('errors','warnings','uncovered','screened'):merged[key].extend(result[key])
        for key in ('calls','cached','shrunk'):merged[key]+=result.get(key,0)
    code=2 if merged['errors'] or merged['uncovered'] else (1 if merged['warnings'] or unavailable else 0)
    report['stages'].append({'stage':'AFM','exit_code':code,'pairs':len(afm_pairs),'artifacts':len(artifacts),
                             'judged':len(merged['screened']),'calls':merged['calls'],'cached':merged['cached'],
                             'shrunk':merged['shrunk'],**({'unavailable':True} if unavailable else {})})
    stage(report['report'],'AFM',code,len(artifacts))
    inside(layer_paths.path(root,'resolved'),'afm.json').write_text(json.dumps({'schema_version':1,'pairs':afm_pairs,
        'artifacts':artifacts,'verdicts':merged['screened'],'uncovered':merged['uncovered'],
        **({'unavailable':unavailable} if unavailable else {})},ensure_ascii=False,indent=1))
    if unavailable:
        # Named, not silent: the unjudged pairs and the reason stay in the report and the warnings.
        report['report']['skipped'].append({'id':'AFM:unjudged','reason':'on-device model unavailable: '+unavailable})
        report.setdefault('warnings',[]).append('AFM judgment was not run ('+unavailable+'); AFM findings are advisory, so this is a warning and does not fail the run')
    report['report']['uncovered'].extend({'id':'AFM:'+r['id']+'@'+str(r['artifact']),'reason':r['reason']} for r in merged['uncovered'])
    report['report']['screened'].append({'id':'AFM','judged':len(merged['screened']),'advisory_violations':len(merged['warnings'])})
    report.setdefault('warnings',[]).extend(merged['warnings'])
    if code==2:
        report['exit_code']=2
        report['errors'].extend(merged['errors'] or [f"AFM left {len(merged['uncovered'])} item/page pairs unjudged"])
    return code


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--repo',default='.')
    parser.add_argument('--catalog-dir',type=Path,default=CATALOG)
    parser.add_argument('--report-all',action='store_true',
        help='render and judge every page and state, listing every failure; exits like the gate (2 when a page is unrendered, '
             'items fail or AFM is unjudged; 1 when the worst is an L2 finding or a warning); never ship evidence')
    args=parser.parse_args()
    report={'exit_code':2,'stages':[],'errors':[],'report':empty_report()}
    if args.report_all:report['mode']='report-all'
    unrendered=[]
    try:
        root=git_root(args.repo)
        layer_paths.guard(root)  # before L0: a moved repository stops, it is never reported as 0 targets
        l0=check_design(root,catalog_dir=args.catalog_dir)
        report['report']=copy.deepcopy(l0['report'])
        skip(report['report'],'L1','not reached after L0 or unavailable validation inputs')
        skip(report['report'],'L2','not reached after L0/L1 or unavailable rendering inputs')
        report['stages'].append({'stage':'L0','exit_code':l0['exit_code'],'counts':l0['counts']})
        if l0['exit_code']==2:
            report['errors']=l0['errors']
            print(json.dumps(report,ensure_ascii=False));return 2
        config=read_data(layer_file(root,'validation'))
        check_validation_keys(config)
        parallel=config.get('parallel',1)
        if type(parallel) is not int or parallel<1:raise ValueError('validation parallel must be a positive integer')
        inventory=check_pages(root,config)
        report['pages']=inventory['pages']
        if inventory['errors']:
            report['errors']=inventory['errors']
            report['report']['missing'].append({'id':'pages','reason':'page inventory incomplete or invalid'})
            print(json.dumps(report,ensure_ascii=False));return 2
        report['warnings']=list(inventory['warnings'])
        for warning in inventory['warnings']:
            report['report']['uncovered'].append({'id':'pages','reason':warning})
        html=config['html'];urls=config['urls']
        if not isinstance(html,list) or not html or not isinstance(urls,list) or not urls:
            raise ValueError('zero L1/L2 targets')
        targets=render_targets(config)
        files=[inside(root,path) for path in html]
        resolved=layer_paths.path(root,'resolved','web.json')
        skills=Path(__file__).resolve().parents[2]
        l1=subprocess.run([sys.executable,str(skills/'own-web-build/scripts/audit_html.py'),
                           *map(str,files),'--manifest',str(resolved)],cwd=root,capture_output=True,text=True)
        report['stages'].append({'stage':'L1','exit_code':l1.returncode,'targets':len(files)})
        stage(report['report'],'L1',l1.returncode,len(files))
        if l1.returncode:
            report['exit_code']=l1.returncode
            report['errors'].append('L1 failed; rendering was not run')
            print(json.dumps(report,ensure_ascii=False));return report['exit_code']
        if not isinstance(config['viewports'],list) or not config['viewports'] or any(type(v)!=int or v<=0 for v in config['viewports']):
            raise ValueError('zero or invalid viewport targets')
        if not isinstance(config['schemes'],list) or not config['schemes'] or any(v not in ('light','dark') for v in config['schemes']):
            raise ValueError('zero or invalid scheme targets')
        environment=layer_file(root,'render_environment')
        if not environment.is_file():raise ValueError('fixed rendering environment missing')
        uncovered=set(l0['manifest']['web']['coverage']['uncovered'])
        screens=layer_paths.path(root,'resolved','screens')
        for target in targets:
            if not os.environ.get(target['env'],'').startswith(('http://','https://')):
                raise ValueError('missing or invalid rendering URL: '+target['env'])

        def launch(index):
            target=targets[index]
            output=inside(layer_paths.path(root,'resolved'),'l2-'+str(index)+'.json')
            output.unlink(missing_ok=True)
            state=['--state',json.dumps(target['state'],ensure_ascii=False)] if target['state'] else []
            # stderr stays beside the report: a run that stops before writing one is explained by its last line.
            log=inside(layer_paths.path(root,'resolved'),'l2-'+str(index)+'.stderr')
            handle=open(log,'w')
            try:
              return subprocess.Popen([os.environ.get('DESIGN_AUDIT_NODE','node'),
                str(skills/'own-web-build/scripts/measure_render.mjs'),os.environ[target['env']],'--manifest',str(resolved),
                '--environment',str(environment),'--profile',target['profile'],'--target-label',target['label'],*state,*host_args(target),
                '--viewports',','.join(map(str,config['viewports'])),'--schemes',','.join(config['schemes']),
                '--json',str(output)],cwd=root,stdout=subprocess.DEVNULL,stderr=handle,
                env={**os.environ,'DESIGN_SCREENSHOT_DIR':str(screens)},start_new_session=True)
            finally:handle.close()
        # Up to `parallel` pages render at once; results are judged in declared order, and a failure stops the rest.
        running={}
        try:
          for index,target in enumerate(targets):
            target_env,profile=target['label'],target['profile']
            for ahead in range(index,min(index+parallel,len(targets))):
                if ahead not in running:running[ahead]=launch(ahead)
            row={'env':target_env}
            output=inside(layer_paths.path(root,'resolved'),'l2-'+str(index)+'.json')
            l2=running.pop(index);l2.wait()
            if not output.is_file():
                # A runtime mismatch line names every differing key and the fix, so it gets room to arrive whole.
                why=stderr_detail(inside(layer_paths.path(root,'resolved'),'l2-'+str(index)+'.stderr'),limit=CAUSE_LIMIT)
                report['report']['missing'].append({'id':'L2:'+row['env'],'reason':'no fresh fixed rendering report'+(': '+why if why else '')})
                raise RenderUnavailableError('L2 '+row['env']+' wrote no report: '+(why or 'the measurement printed nothing to stderr'))
            measured=read_data(output)
            if measured.get('profile')!=profile:raise ValueError('rendering profile evidence mismatch')
            if measured.get('state')!=target['state']:raise ValueError('rendering state evidence mismatch')
            for skipped in measured.get('skipped',[]):
                report['report']['skipped'].append({'id':'L2:'+target_env+':'+skipped['id'],'reason':skipped['reason']})
            fixed=measured.get('environment')
            if not isinstance(fixed,dict) or type(fixed.get('repeat_equal')) is not bool:
                raise ValueError('missing fixed rendering evidence')
            if l2.returncode==0 and not fixed['repeat_equal']:raise ValueError('inconsistent rendering result')
            if not isinstance(measured.get('uncovered'),list):
                raise ValueError('missing L2 coverage report')
            uncovered.update(measured['uncovered'])
            report['uncovered']=sorted(uncovered)
            report['report']['uncovered'].extend({'id':'L2:'+row['env']+':'+ident,'reason':'rendering scope not covered'} for ident in measured['uncovered'])
            stage(report['report'],'L2',l2.returncode,index+1)
            report['stages'].append({'stage':'L2','exit_code':l2.returncode,'target_env':row['env'],'profile':profile})
            if l2.returncode:
                report['exit_code']=max(report['exit_code'],l2.returncode) if args.report_all else l2.returncode
                reason=next((f for f in measured.get('failures',[]) if isinstance(f,dict) and f.get('id')=='render-execution-failed'),None)
                if reason and reason.get('stage')=='state':
                    # The report carries only the step number; the step itself comes from the repo's own declaration.
                    step=reason.get('state_step')
                    steps=target['state']['steps'] if target['state'] else []
                    shown=json.dumps(steps[step-1],ensure_ascii=False) if type(step) is int and 0<step<=len(steps) else 'unknown step'
                    report['errors'].append(f"could not reach state {row['env']}: step {step} {shown} matched no unique element or could not run")
                if reason:
                    report['errors'].append('L2 '+row['env']+' failed at '+str(reason.get('stage'))+': '
                        +str(reason.get('error'))+' ('+str(reason.get('detail',''))[:200]+')')
                if not args.report_all:
                    if not reason and l2.returncode==1:report['errors'].append(found_checks(row['env'],measured))
                    report['errors'].append('L2 failed; inspect the generated report or rerun the measurement command')
                    print(json.dumps(report,ensure_ascii=False));return report['exit_code']
                if reason or l2.returncode!=1:
                    # Report-all judges every page that rendered; one that could not render is never judged.
                    report['errors'].append('L2 '+row['env']+' could not render; inspect l2-'+str(index)+'.json')
                    unrendered.append(row['env']);continue
                # The page rendered and L2 found problems: name them (fixed check ids) and still judge its items.
                report['errors'].append(found_checks(row['env'],measured))
            if args.report_all:continue  # every page renders first; ITEMS judges them all at the end
            # Code checks for this page run now: a failure stops before the next page is rendered.
            pages,afm_pairs,items_code=verify_items(root,l0,targets[:index+1],report,final=index==len(targets)-1)
            if items_code:break
          if args.report_all:
            # Judge every page that rendered; an unrendered page is never judged or recorded as passing.
            rendered=[{**t,'l2_index':i} for i,t in enumerate(targets) if t['label'] not in unrendered]
            pages,afm_pairs,items_code=(verify_items(root,l0,rendered,report,final=True,mode='report-all',unrendered=unrendered)
                                        if rendered else ([],[],0))
        finally:
            # Pages rendered ahead of a failure are stopped with their browsers (own process group).
            for process in running.values():
                try:os.killpg(process.pid,signal.SIGKILL)
                except ProcessLookupError:pass
                process.wait()
        if items_code==2 and not args.report_all:
            print(json.dumps(report,ensure_ascii=False));return 2
        # Report-all still runs AFM on what rendered, so the judgment stage is seen on a site that is not clean yet.
        afm_code=run_afm(root,l0,config,pages,afm_pairs,report)
        if afm_code==2 and not args.report_all:
            print(json.dumps(report,ensure_ascii=False));return 2
        failed=2 if (unrendered or items_code==2 or afm_code==2) else 0
        # Report-all keeps going past an L2 that found problems; its code must survive into the final result.
        l2_code=max((s['exit_code'] for s in report['stages'] if s['stage']=='L2'),default=0)
        report['exit_code']=max(l0['exit_code'],afm_code,failed,l2_code,1 if report.get('warnings') else 0)
        report['uncovered']=sorted(uncovered)
    except layer_paths.LayerLayoutError as error:  # a ValueError: named before the catch-all below swallows it
        report['exit_code']=2
        report['errors'].append(str(error))
        report['report']['missing'].append({'id':'layout','reason':'repository layout not readable by this version'})
    except RenderUnavailableError as error:  # named before the catch-all: it has a cause, and the endpoint line would hide it
        report['exit_code']=2
        report['errors'].append(str(error))
    except ValidationInputError as error:  # an input error, named before the catch-all below folds it into the rendering-endpoint line
        report['exit_code']=3
        report['errors'].append('validation input error in validation.json: '+str(error))
        report['report']['missing'].append({'id':'validation-input','reason':report['errors'][-1]})
    except (ValueError,OSError,KeyError,TypeError):
        report['errors'].append('validation input, runtime dependency or rendering endpoint unavailable')
        report['report']['missing'].append({'id':'validation','reason':'input, runtime dependency or rendering endpoint unavailable'})
    print(json.dumps(report,ensure_ascii=False))
    return report['exit_code']


if __name__=='__main__':
    raise SystemExit(main())
