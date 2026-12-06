"""Ship contract rejects partial checks, unbound endpoints and changing artifacts."""
import copy
import hashlib
import json
import os
from pathlib import Path
import subprocess
import sys

import pytest
from test_core import project, approve, write, SKILL
import layer_paths as lp
from ship_contract import validate_channels, artifact_hashes, validate_web_result


def channel():
    return {'ship':True,'media':'web','ship_command':['true'], 'artifacts':['dist'],
            'merge_base':'origin/main','render_servers':{
                'DESIGN_WEB_URL':{'command':['python3','-m','http.server','{port}','--bind','127.0.0.1','--directory','dist'],'path':'/'}}}


def test_channels_require_explicit_command_and_bound_server():
    row=channel()
    assert validate_channels({'channels':{'web':row}})['web']==row
    for key in ['ship_command','render_servers','artifacts','merge_base']:
        broken=copy.deepcopy(row);broken.pop(key)
        with pytest.raises(ValueError):validate_channels({'channels':{'web':broken}})
    for bad in [[],{},[''], 'deploy --prod']:
        broken=copy.deepcopy(row);broken['ship_command']=bad
        with pytest.raises(ValueError):validate_channels({'channels':{'web':broken}})


def test_channel_rejects_escape_and_inherited_url():
    for path in ['/outside','../outside','dist/../private']:
        row=channel();row['artifacts']=[path]
        with pytest.raises(ValueError):validate_channels({'channels':{'web':row}})
    row=channel();row['render_servers']['DESIGN_WEB_URL']['path']='https://example.org/'
    with pytest.raises(ValueError):validate_channels({'channels':{'web':row}})
    row=channel();row['render_servers']['DESIGN_WEB_URL']['command']=['already-running']
    with pytest.raises(ValueError):validate_channels({'channels':{'web':row}})


def test_artifacts_nonempty_exact_and_no_symlinks(tmp_path):
    (tmp_path/'dist').mkdir();(tmp_path/'dist/index.html').write_text('first')
    assert artifact_hashes(tmp_path,['dist'])=={'dist/index.html':hashlib.sha256(b'first').hexdigest()}
    (tmp_path/'dist/alias').symlink_to(tmp_path/'dist/index.html')
    with pytest.raises(ValueError):artifact_hashes(tmp_path,['dist'])
    with pytest.raises(ValueError):artifact_hashes(tmp_path,['missing'])


def test_artifact_root_alias_is_canonicalized(tmp_path):
    root=tmp_path/'real';root.mkdir();(root/'output').write_text('built artifact')
    alias=tmp_path/'alias';alias.symlink_to(root,target_is_directory=True)
    assert artifact_hashes(alias,['output'])==artifact_hashes(root,['output'])


def result_fixture(tmp_path):
    write(lp.path(tmp_path, 'validation'),{'schema_version':1,'html':['dist/index.html'],
        'urls':[{'env':'DESIGN_WEB_URL'}], 'viewports':[375],'schemes':['light']})
    env={'runtime':{'browser':'fixture'},'viewports':[{'width':375,'height':812}], 'schemes':['light']}
    write(lp.path(tmp_path, 'render_environment'),env)
    digest=hashlib.sha256((lp.path(tmp_path, 'render_environment')).read_bytes()).hexdigest()
    row={'scheme':'light','width':375,'render_evidence':{'screenshot_sha256':'a'*64}}
    write(lp.path(tmp_path, 'resolved', 'l2-0.json'),{'url':'http://127.0.0.1:12345/',
        'environment':{'runtime':env['runtime'],'config_sha256':digest,'repeat_equal':True},
        'runs':[{**row,'repeat':0},{**row,'repeat':1}], 'failures':[], 'uncovered':[]})
    write(lp.path(tmp_path, 'resolved', 'items.json'),{'schema_version':1,'pages':['DESIGN_WEB_URL'],
        'machine':{'dads-000001':{'DESIGN_WEB_URL':'pass'}},'afm_pairs':[],'failures':[]})
    result={'exit_code':0,'errors':[],'stages':[{'stage':'L0','exit_code':0,'counts':{'items':1}},
        {'stage':'L1','exit_code':0,'targets':1},{'stage':'L2','exit_code':0,'target_env':'DESIGN_WEB_URL'},
        {'stage':'ITEMS','exit_code':0,'afm_pairs':0,'failures':0}]}
    return result


def test_full_check_requires_every_stage_and_exact_render_evidence(tmp_path):
    result=result_fixture(tmp_path)
    assert validate_web_result(tmp_path,result,{'DESIGN_WEB_URL':'http://127.0.0.1:12345/'})
    for stage in ['L0','L1','L2']:
        broken=copy.deepcopy(result);broken['stages']=[s for s in broken['stages'] if s['stage']!=stage]
        with pytest.raises(ValueError):validate_web_result(tmp_path,broken,{'DESIGN_WEB_URL':'http://127.0.0.1:12345/'})
    with pytest.raises(ValueError):validate_web_result(tmp_path,result,{'DESIGN_WEB_URL':'http://127.0.0.1:9999/'})
    evidence=lp.path(tmp_path, 'resolved', 'l2-0.json');data=json.loads(evidence.read_text())
    data['runs'][1]['render_evidence']['screenshot_sha256']='b'*64;write(evidence,data)
    with pytest.raises(ValueError):validate_web_result(tmp_path,result,{'DESIGN_WEB_URL':'http://127.0.0.1:12345/'})


def test_item_and_afm_evidence_is_required(tmp_path):
    result=result_fixture(tmp_path)
    urls={'DESIGN_WEB_URL':'http://127.0.0.1:12345/'}
    for broken in ({'failures':1},{'exit_code':2}):
        bad=copy.deepcopy(result);bad['stages'][-1].update(broken)
        with pytest.raises(ValueError):validate_web_result(tmp_path,bad,urls)
    items=json.loads((lp.path(tmp_path, 'resolved', 'items.json')).read_text())
    write(lp.path(tmp_path, 'resolved', 'items.json'),{**items,'afm_pairs':[['dads-000002','DESIGN_WEB_URL']]})
    result['stages'][-1]['afm_pairs']=1
    with pytest.raises(ValueError,match='AFM'):validate_web_result(tmp_path,result,urls)
    record={'schema_version':1,'pairs':[['dads-000002','DESIGN_WEB_URL']],'artifacts':['L2:DESIGN_WEB_URL:375:light'],
            'verdicts':[{'id':'dads-000002'}],'uncovered':[]}
    write(lp.path(tmp_path, 'resolved', 'afm.json'),record)
    result['stages'].append({'stage':'AFM','exit_code':1,'judged':1})
    assert validate_web_result(tmp_path,result,urls)
    for broken in ({'judged':0},{'exit_code':2}):
        bad=copy.deepcopy(result);bad['stages'][-1].update(broken)
        with pytest.raises(ValueError):validate_web_result(tmp_path,bad,urls)
    write(lp.path(tmp_path, 'resolved', 'afm.json'),{**record,'uncovered':[{'id':'dads-000002'}]})
    with pytest.raises(ValueError):validate_web_result(tmp_path,result,urls)
    write(lp.path(tmp_path, 'resolved', 'afm.json'),record)
    assert validate_web_result(tmp_path,result,urls)
    write(lp.path(tmp_path, 'resolved', 'items.json'),{**items,'afm_pairs':record['pairs'],'failures':['dads-000001 on DESIGN_WEB_URL: x']})
    with pytest.raises(ValueError,match='adopted item'):validate_web_result(tmp_path,result,urls)


def test_ship_stops_l0_before_server_or_deploy(project):
    root,catalogs=project
    config=json.loads((lp.path(root, 'design_config')).read_text());config['channels']={'web':channel()}
    config['channels']['web']['ship_command']=[sys.executable,'-c','open("DEPLOYED","w").write("bad")']
    write(lp.path(root, 'design_config'),config)
    run=subprocess.run([str(SKILL/'scripts/design-ship'),'--repo',str(root),'--channel','web',
        '--catalog-dir',str(catalogs)],env=dict(os.environ,DESIGN_AUTHOR_PYTHON=sys.executable),capture_output=True,text=True)
    assert run.returncode==2
    assert not (root/'DEPLOYED').exists()


def test_unavailable_afm_is_accepted_only_in_the_exact_advisory_shape(tmp_path):
    # ADR-20261205 (biz_ops): AFM findings are advisory, so an on-device model that could not run is a warning.
    # web_check records it as stage {'unavailable': True, 'exit_code': 1, 'judged': <n before it went away>} and
    # afm.json {'unavailable': '<reason>'}; the contract accepts exactly that shape and nothing looser.
    result=result_fixture(tmp_path)
    urls={'DESIGN_WEB_URL':'http://127.0.0.1:12345/'}
    items=json.loads((lp.path(tmp_path, 'resolved', 'items.json')).read_text())
    pairs=[['dads-000002','DESIGN_WEB_URL']]
    write(lp.path(tmp_path, 'resolved', 'items.json'),{**items,'afm_pairs':pairs})
    result['stages'][-1]['afm_pairs']=1
    record={'schema_version':1,'pairs':pairs,'artifacts':['L2:DESIGN_WEB_URL:375:light'],'verdicts':[],'uncovered':[],
            'unavailable':'modelNotReady'}
    write(lp.path(tmp_path, 'resolved', 'afm.json'),record)
    result['stages'].append({'stage':'AFM','exit_code':1,'judged':0,'unavailable':True})
    assert validate_web_result(tmp_path,result,urls)
    for broken in ({'exit_code':2},{'exit_code':0},{'judged':1},{'judged':'0'},{'unavailable':'yes'}):
        bad=copy.deepcopy(result);bad['stages'][-1].update(broken)
        with pytest.raises(ValueError,match='AFM'):validate_web_result(tmp_path,bad,urls)
    for broken in ({'unavailable':None},{'uncovered':[{'id':'dads-000002'}]},{'pairs':[]},{'verdicts':[{'id':'dads-000002'}]}):
        write(lp.path(tmp_path, 'resolved', 'afm.json'),{**record,**broken})
        with pytest.raises(ValueError,match='AFM'):validate_web_result(tmp_path,result,urls)
