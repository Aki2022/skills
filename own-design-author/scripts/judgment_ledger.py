"""Offline judgment reader. Model execution is deliberately outside validation."""
import argparse
import copy
import fcntl
import hashlib
import json
import math
from pathlib import Path

POLICY = Path(__file__).resolve().parents[1]/'references/judgment-policy.json'
# One shared policy for design and IA (ADR-20261111-ia-judgments-share-design-policy-and-ledger, biz_ops).
# ia-strategy-fit (v5) is still read so that existing ledgers stay valid; IA v6 generates ia-value-fit instead.
KINDS = frozenset({'doc-relevance','na-rationale',
    'ia-name-variant','ia-emphasis','ia-unregistered-claim','ia-audience-fit','ia-strategy-fit','ia-value-fit',
    # Staged review (claim_judge.py in own-infoarch-author): a claim against the sources it cites, and a page sentence.
    # claim-unsupported and claim-overclaim are retired (asked per source, and the two never separated in practice): they stay
    # here with their prompts unchanged so that ledgers which hold them stay valid, and are no longer asked. claim-unsupported-overclaim
    # is their merged successor, asked once over the union of a claim's sources.
    'claim-contradicted','claim-unsupported','claim-overclaim','claim-unsupported-overclaim',
    'page-unmarked-sample','page-dropped-condition','page-absolute-wording'})
# Ledger schema 3 keys each judgment by its own kind's prompt, so adding a kind or
# rewording another kind's prompt leaves it valid (SPEC-information-architecture-
# standardization v5 requirement 19, biz_ops). Schemas 1 and 2 keyed by all prompts.
CURRENT_SCHEME=3
SHARED=('schema_version','model','theta','prompt_version')


def digest(value):
    return hashlib.sha256(json.dumps(value,ensure_ascii=False,sort_keys=True,
        separators=(',',':'),allow_nan=False).encode()).hexdigest()


def probability(value):
    if type(value) not in (int,float) or not math.isfinite(value) or not 0<=value<=1:
        raise ValueError('invalid judgment probability')
    return value


def validate_policy(policy):
    if not isinstance(policy,dict) or set(policy)!={'schema_version','model','theta','prompt_version','prompts'}:
        raise ValueError('invalid judgment policy')
    if type(policy['schema_version']) is not int or policy['schema_version']!=1 or not all(isinstance(policy[k],str) and policy[k].strip() for k in ('model','prompt_version')):
        raise ValueError('invalid judgment policy version/model')
    probability(policy['theta'])
    # A ledger pinned before a kind joined the shared policy names a subset of the
    # known kinds; it is stale (digest differs -> migrate), not malformed.
    if (not isinstance(policy['prompts'],dict) or not policy['prompts'] or not set(policy['prompts'])<=KINDS
            or any(not isinstance(v,str) or not v.strip() for v in policy['prompts'].values())):
        raise ValueError('invalid judgment prompts')
    return policy


def read_policy():
    raw=POLICY.read_bytes();policy=validate_policy(json.loads(raw))
    # The central policy itself must cover every kind design and IA judge.
    if set(policy['prompts'])!=KINDS:raise ValueError('invalid judgment prompts')
    return policy,hashlib.sha256(raw).hexdigest()


def load_policy():
    return read_policy()[0]


def policy_digest(policy):
    return digest(validate_policy(policy))


def shared_digest(policy):
    policy=validate_policy(policy)
    return digest({k:policy[k] for k in SHARED})


def prompt_digest(policy,kind,scheme=CURRENT_SCHEME):
    return digest(policy['prompts'][kind]) if scheme>=3 else digest(policy['prompts'])


def candidate(kind,ident,text,context,*,policy=None,scheme=CURRENT_SCHEME):
    policy=validate_policy(load_policy() if policy is None else policy)
    if kind not in policy['prompts'] or not isinstance(text,str) or not text.strip():
        raise ValueError('invalid judgment candidate')
    text=' '.join(text.split())
    span_hash=hashlib.sha256(text.encode()).hexdigest()
    # Context matters: identical prose for a different catalog item must not reuse a judgment.
    inputs={'span_hash':span_hash,'context_hash':digest({'kind':kind,'id':ident,'context':context}),
        'model_digest':digest({'provider':'typesafe','model':policy['model']}),
        'prompt_version':policy['prompt_version'],'prompt_digest':prompt_digest(policy,kind,scheme),
        'theta':policy['theta']}
    return {'id':kind+':'+ident,'judgment_hash':digest(inputs),**inputs,
        'input':{'kind':kind,'catalog_id':ident,'text':text,'context':context}}


# The ledger is committed with the repository, so a stored row keeps no text of the page, source or document it judged. A row holds
# the hashes of that text and of its context (span_hash, context_hash), the ids, the kind, the score and what it was asked under
# (model, prompt, theta); `input_hash` is the hash of the whole input (kind, id, text, context), so that a migration or refresh can
# still tell that two ledgers judged the same inputs. A row that still carries its full input (written by an earlier version) is read
# as before, and the recorder writes it back without the text.
REDACTED_INPUT=frozenset({'kind','catalog_id','input_hash'})
REDACTED_CANDIDATE=frozenset({'id','judgment_hash','span_hash','context_hash','model_digest','prompt_version','prompt_digest','theta','input'})


def is_redacted(target):
    return isinstance(target.get('input'),dict) and 'text' not in target['input'] and 'context' not in target['input']


def input_identity(target):
    """The identity of what a row judged, the same for the full and the redacted form of one row."""
    data=target['input']
    return data['input_hash'] if is_redacted(target) else digest(data)


def redact_candidate(target):
    if is_redacted(target):return target
    data=target['input']
    return {**{k:v for k,v in target.items() if k!='input'},
        'input':{'kind':data['kind'],'catalog_id':data['catalog_id'],'input_hash':digest(data)}}


def redact_rows(rows):
    return [{**row,'candidate':redact_candidate(row['candidate'])} for row in rows]


def redact_ledger(ledger):
    """-> a copy of `ledger` whose rows (and the rows its migration / refresh evidence carries) hold no text."""
    out=copy.deepcopy(ledger)
    if out['schema_version']<2:return out
    out['rows']=redact_rows(out['rows'])
    for key in ('migration','refresh'):
        proof=out.get(key)
        if isinstance(proof,dict) and isinstance(proof.get('previous_rows'),list) and proof.get('previous_schema_version',out['schema_version'])>=2:
            proof['previous_rows']=redact_rows(proof['previous_rows'])
    return out


def stored_text_rows(ledger):
    """-> how many rows of `ledger` still hold the text they judged: its rows, and the rows its migration / refresh evidence carries
    (`previous_rows`). 0 for a ledger that is redacted all through, and for schema 1 (which never held text)."""
    if not isinstance(ledger,dict) or type(ledger.get('schema_version')) is not int or ledger['schema_version']<2:return 0
    def count(rows):
        return sum(1 for row in rows if isinstance(row,dict) and isinstance(row.get('candidate'),dict) and not is_redacted(row['candidate']))
    total=count(ledger['rows']) if isinstance(ledger.get('rows'),list) else 0
    for key in ('migration','refresh'):
        proof=ledger.get(key)
        if isinstance(proof,dict) and isinstance(proof.get('previous_rows'),list) and proof.get('previous_schema_version',ledger['schema_version'])>=2:
            total+=count(proof['previous_rows'])
    return total


def _scored_rows(ledger):
    """{(where, id, input identity): (judgment_hash, score)} for the rows of a ledger and of the rows its transition evidence carries."""
    out={}
    if not isinstance(ledger,dict) or type(ledger.get('schema_version')) is not int or ledger['schema_version']<2:return out
    groups=[('rows',ledger['rows'])]
    for key in ('migration','refresh'):
        proof=ledger.get(key)
        if isinstance(proof,dict) and isinstance(proof.get('previous_rows'),list) and proof.get('previous_schema_version',ledger['schema_version'])>=2:
            groups.append((key,proof['previous_rows']))
    for where,rows in groups:
        for row in rows:
            candidate_=row['candidate']
            key=(where,candidate_['id'],input_identity(candidate_))
            if key in out:raise ValueError('duplicate judgment input identity')
            out[key]=(candidate_['judgment_hash'],row['score'])
    return out


def prove_scores_unchanged(before,after):
    """Prove that rewriting `before` as `after` changed no verdict: every row (keyed by its id and the identity of the input it judged, in the
    ledger and in its transition evidence) is still there, with the same judgment_hash and the same score. -> the number of rows compared.
    Raises ValueError (the write must not happen) when a row went, came, or changed its hash or score."""
    old,new=_scored_rows(before),_scored_rows(after)
    if set(old)!=set(new):raise ValueError('redaction changed the set of judged rows')
    if any(old[key][0]!=new[key][0] or digest(old[key][1])!=digest(new[key][1]) for key in old):
        raise ValueError('redaction changed a judgment hash or a score')
    return len(old)


REDACT_COMMAND='judgment_ledger.py redact --repo <repo> --write'


def stored_text_message(count):
    """The one sentence every reader of the ledger uses when `count` rows still hold text: what is wrong and the command that ends it."""
    return (f'ledger has {count} rows with stored text (the ledger is committed, and page text must not be). '
            f'Run once, in this repository: {REDACT_COMMAND}. Verdicts and scores stay the same')


def _hex64(value):
    return isinstance(value,str) and len(value)==64 and all(c in '0123456789abcdef' for c in value)


def _redacted_row(target,policy,scheme):
    """Check a row without text against the policy it was recorded under: everything the key is made of, except the text, is
    recomputed, so a changed score-bearing field, hash, model, prompt or theta is refused as a full row's would be."""
    data=target['input']
    if (set(target)!=REDACTED_CANDIDATE or set(data)!=REDACTED_INPUT or not isinstance(data['catalog_id'],str)
            or not data['catalog_id'].strip() or data['kind'] not in policy['prompts']
            or not all(_hex64(target[k]) for k in ('judgment_hash','span_hash','context_hash','prompt_digest','model_digest'))
            or not _hex64(data['input_hash'])):
        raise ValueError('invalid judgment candidate')
    inputs={'span_hash':target['span_hash'],'context_hash':target['context_hash'],
        'model_digest':digest({'provider':'typesafe','model':policy['model']}),
        'prompt_version':policy['prompt_version'],'prompt_digest':prompt_digest(policy,data['kind'],scheme),
        'theta':policy['theta']}
    expected={'id':data['kind']+':'+data['catalog_id'],'judgment_hash':digest(inputs),**inputs,'input':data}
    if digest(target)!=digest(expected):raise ValueError('judgment candidate identity mismatch')
    return target


def holdout_metrics(holdout,theta):
    if not isinstance(holdout,dict) or set(holdout)!={'source','cases'} or holdout['source']!='owner':
        raise ValueError('owner-labeled holdout is required')
    cases=holdout['cases']
    if not isinstance(cases,list) or not cases:raise ValueError('empty holdout')
    seen=set();positives=tp=fp=0
    for row in cases:
        if not isinstance(row,dict) or set(row)!={'id','positive','score'} or type(row['positive']) is not bool:
            raise ValueError('invalid holdout case')
        if not isinstance(row['id'],str) or not row['id'].strip() or row['id'] in seen:
            raise ValueError('duplicate/invalid holdout identity')
        seen.add(row['id']);flag=probability(row['score'])>=theta
        positives+=row['positive'];tp+=flag and row['positive'];fp+=flag and not row['positive']
    if positives==0 or positives==len(cases):raise ValueError('holdout needs positive and negative cases')
    return {'total':len(cases),'positives':positives,'true_positives':tp,
        'false_negatives':positives-tp,'false_positives':fp,'recall':tp/positives}


def evaluation_metrics(holdout,theta):
    """An explicit absence of labels is not a measured zero or a synthetic recall."""
    if holdout=={'source':'unmeasured'}:
        return {'status':'unmeasured'}
    return {'status':'owner-labeled',**holdout_metrics(holdout,theta)}


def _candidate_row(row,policy,scheme=CURRENT_SCHEME):
    if not isinstance(row,dict) or set(row)!={'candidate','score'}:
        raise ValueError('invalid judgment candidate row')
    target=row['candidate']
    try:
        if is_redacted(target):return _redacted_row(target,policy,scheme),probability(row['score'])
        data=target['input']
        if (not isinstance(data['catalog_id'],str) or not data['catalog_id'].strip()
                or not isinstance(data['context'],dict)):
            raise ValueError('invalid candidate identity/context')
        expected=candidate(data['kind'],data['catalog_id'],data['text'],data['context'],policy=policy,scheme=scheme)
        if digest(target)!=digest(expected):raise ValueError('judgment candidate identity mismatch')
    except (KeyError,TypeError,AttributeError):
        raise ValueError('invalid judgment candidate') from None
    return target,probability(row['score'])


def _ledger_rows(ledger,policy):
    if (not isinstance(ledger,dict) or set(ledger)-{'schema_version','policy','rows','holdout','migration','refresh'}
            or not {'schema_version','policy','rows','holdout'}<=set(ledger)):
        raise ValueError('invalid judgment ledger')
    version=ledger['schema_version']
    if type(version) is not int or version not in (1,2,3):raise ValueError('invalid judgment ledger version')
    if version<3 and policy_digest(ledger['policy'])!=policy_digest(policy):
        raise ValueError('judgment policy changed; migrate with a same input comparison')
    if version==3 and shared_digest(ledger['policy'])!=shared_digest(policy):
        raise ValueError('shared judgment policy changed; migrate with a same input comparison')
    # Schema 1 retains its original owner-labeled contract. Schema 2 permits an
    # explicit unmeasured evaluation and binds each score to its full input.
    metrics=({'status':'owner-labeled',**holdout_metrics(ledger['holdout'],policy['theta'])}
        if version==1 else evaluation_metrics(ledger['holdout'],policy['theta']))
    if not isinstance(ledger['rows'],list):raise ValueError('invalid judgment rows')
    rows={};identities=set()
    for row in ledger['rows']:
        if version==1:
            if (not isinstance(row,dict) or set(row)!={'judgment_hash','score'}
                    or not isinstance(row['judgment_hash'],str) or len(row['judgment_hash'])!=64
                    or any(c not in '0123456789abcdef' for c in row['judgment_hash'])):
                raise ValueError('invalid judgment key/row')
            hashed=row['judgment_hash'];score=probability(row['score'])
        else:
            # Schema 3 checks each row against the policy it was recorded under; a
            # mismatch there is tampering. A row whose kind's prompt has since been
            # reworded or removed is stale: it covers nothing and is not an error.
            recorded=policy if version==2 else ledger['policy']
            target,score=_candidate_row(row,recorded,scheme=version);hashed=target['judgment_hash']
            ident=(target['id'],input_identity(target))
            if ident in identities:raise ValueError('duplicate judgment input identity')
            identities.add(ident)
            kind=target['input']['kind']
            if version==3 and (kind not in policy['prompts'] or policy['prompts'][kind]!=ledger['policy']['prompts'][kind]):
                continue
        if hashed in rows:raise ValueError('duplicate judgment key')
        rows[hashed]=score
    return rows,metrics


def _comparison_rows(ledger,other):
    if ledger['schema_version']>=2:
        return {(r['candidate']['id'],input_identity(r['candidate'])):
            {'judgment_hash':r['candidate']['judgment_hash'],'score':r['score']} for r in ledger['rows']}
    # Legacy rows lack input identities. They may be upgraded under the same
    # policy using replacement candidates that reproduce the exact old hashes.
    # A policy migration needs that upgrade first; guessing identities is unsafe.
    if other['schema_version']>=2:
        if policy_digest(ledger['policy'])!=policy_digest(other['policy']):
            raise ValueError('same input proof requires upgrading legacy rows before policy changes')
        by_hash={r['candidate']['judgment_hash']:r['candidate'] for r in other['rows']}
        if set(by_hash)!={r['judgment_hash'] for r in ledger['rows']}:
            raise ValueError('migration must compare the same input set')
        return {(by_hash[r['judgment_hash']]['id'],input_identity(by_hash[r['judgment_hash']])):r
            for r in ledger['rows']}
    if policy_digest(ledger['policy'])!=policy_digest(other['policy']):
        raise ValueError('same input proof requires upgrading legacy rows before policy changes')
    return {(r['judgment_hash'],r['judgment_hash']):r for r in ledger['rows']}


def migration_evidence(before,after):
    _,before_metrics=_ledger_rows(before,before['policy'])
    _,after_metrics=_ledger_rows(after,after['policy'])
    old=_comparison_rows(before,after);new=_comparison_rows(after,before)
    if set(old)!=set(new):raise ValueError('migration must compare the same input set')
    if policy_digest(before['policy'])==policy_digest(after['policy']):
        if any(digest(old[key]['score'])!=digest(new[key]['score']) for key in old):
            raise ValueError('same policy migration must retain unchanged judgment scores')
        if digest(before['holdout'])!=digest(after['holdout']):
            raise ValueError('same policy migration must retain unchanged holdout')
    inputs=[]
    for ident,input_hash in sorted(old):
        a=old[(ident,input_hash)];b=new[(ident,input_hash)]
        inputs.append({'id':ident,'input_hash':input_hash,
            'before_judgment_hash':a['judgment_hash'],'after_judgment_hash':b['judgment_hash'],
            'before_score':a['score'],'after_score':b['score'],
            'before_flag':a['score']>=before['policy']['theta'],
            'after_flag':b['score']>=after['policy']['theta']})
    # Existing real owner labels remain comparable. Never manufacture labels or
    # metrics when either side is explicitly unmeasured.
    changed=[]
    if before['holdout'].get('source')=='owner' and after['holdout'].get('source')!='owner':
        raise ValueError('migration must retain existing owner-labeled holdout')
    if before['holdout'].get('source')=='owner' and after['holdout'].get('source')=='owner':
        old_labels={r['id']:r for r in before['holdout']['cases']}
        new_labels={r['id']:r for r in after['holdout']['cases']}
        if set(old_labels)!=set(new_labels) or any(old_labels[k]['positive']!=new_labels[k]['positive'] for k in old_labels):
            raise ValueError('migration must compare the same labeled holdout')
        changed=sorted(k for k in old_labels if (old_labels[k]['score']>=before['policy']['theta'])!=(new_labels[k]['score']>=after['policy']['theta']))
    return {'previous_schema_version':before['schema_version'],'previous_policy':before['policy'],
        'previous_rows':before['rows'],'previous_holdout':before['holdout'],
        'before':before_metrics,'after':after_metrics,'inputs':inputs,
        'changed_inputs':[{'id':r['id'],'input_hash':r['input_hash']} for r in inputs if r['before_flag']!=r['after_flag']],
        'changed':changed}


def _legacy_migration_evidence(proof,ledger):
    """Verify an already recorded schema-1 proof under its original contract.

    This compatibility path is read-only: new migrations use input-bound proof.
    Legacy proofs never contained the old candidate rows and therefore cannot
    claim that the old/new current input sets were compared.
    """
    previous_policy=validate_policy(proof['previous_policy'])
    before=holdout_metrics(proof['previous_holdout'],previous_policy['theta'])
    after=holdout_metrics(ledger['holdout'],ledger['policy']['theta'])
    old={r['id']:r for r in proof['previous_holdout']['cases']}
    new={r['id']:r for r in ledger['holdout']['cases']}
    if set(old)!=set(new) or any(old[k]['positive']!=new[k]['positive'] for k in old):
        raise ValueError('migration must compare the same labeled holdout')
    return {'previous_policy':previous_policy,'previous_holdout':proof['previous_holdout'],
        'before':before,'after':after,'changed':sorted(k for k in old if
            (old[k]['score']>=previous_policy['theta'])!=(new[k]['score']>=ledger['policy']['theta']))}


def refresh_evidence(before,after):
    old,_=_ledger_rows(before,before['policy']);new,_=_ledger_rows(after,after['policy'])
    if before['schema_version']<2 or before['schema_version']!=after['schema_version']:
        raise ValueError('refresh requires schema 2+ input identities of one schema')
    if policy_digest(before['policy'])!=policy_digest(after['policy']):
        raise ValueError('refresh cannot change judgment policy; use migrate')
    retained=sorted(set(old)&set(new))
    if any(digest(old[key])!=digest(new[key]) for key in retained):
        raise ValueError('refresh cannot rescore unchanged judgment inputs')
    if digest(before['holdout'])!=digest(after['holdout']):
        raise ValueError('refresh must retain the existing holdout unchanged')
    return {'previous_policy':before['policy'],'previous_rows':before['rows'],
        'previous_holdout':before['holdout'],'retained':retained,
        'added':sorted(set(new)-set(old)),'removed':sorted(set(old)-set(new))}


def validate_ledger(ledger,policy):
    rows,metrics=_ledger_rows(ledger,policy)
    if 'migration' in ledger and 'refresh' in ledger:
        raise ValueError('ambiguous judgment transition evidence')
    if 'migration' in ledger:
        proof=ledger['migration']
        required={'previous_schema_version','previous_policy','previous_rows','previous_holdout',
            'before','after','inputs','changed_inputs','changed'}
        legacy={'previous_policy','previous_holdout','before','after','changed'}
        if isinstance(proof,dict) and ledger['schema_version']==1 and set(proof)==legacy:
            expected=_legacy_migration_evidence(proof,ledger)
        else:
            if not isinstance(proof,dict) or set(proof)!=required:
                raise ValueError('invalid judgment migration evidence')
            previous={'schema_version':proof['previous_schema_version'],'policy':proof['previous_policy'],
                'rows':proof['previous_rows'],'holdout':proof['previous_holdout']}
            expected=migration_evidence(previous,ledger)
        if digest(proof)!=digest(expected):raise ValueError('judgment migration evidence mismatch')
    if 'refresh' in ledger:
        proof=ledger['refresh']
        required={'previous_policy','previous_rows','previous_holdout','retained','added','removed'}
        if not isinstance(proof,dict) or set(proof)!=required:
            raise ValueError('invalid judgment refresh evidence')
        previous={'schema_version':ledger['schema_version'],'policy':proof['previous_policy'],
            'rows':proof['previous_rows'],'holdout':proof['previous_holdout']}
        if digest(proof)!=digest(refresh_evidence(previous,ledger)):
            raise ValueError('judgment refresh evidence mismatch')
    return rows,metrics


def evaluate(candidates,ledger,*,policy=None):
    policy=validate_policy(load_policy() if policy is None else policy)
    rows,metrics=validate_ledger(ledger,policy) if ledger is not None else ({},{'status':'unmeasured'})
    result={'errors':[],'warnings':[],'uncovered':[],'screened':[]}
    for row in candidates:
        if row['judgment_hash'] not in rows:
            result['uncovered'].append({'id':row['id'],'judgment_hash':row['judgment_hash'],'reason':'judgment not recorded for current input/policy'})
        else:
            score=rows[row['judgment_hash']];flagged=score>=policy['theta']
            screened={'id':row['id'],'judgment_hash':row['judgment_hash'],'status':'screened',
                'score':score,'theta':policy['theta'],'flagged_advisory':flagged,
                'semantic_guarantee':False,'evaluation':metrics}
            if metrics['status']=='owner-labeled':
                screened['holdout']={k:v for k,v in metrics.items() if k!='status'}
            result['screened'].append(screened)
            if flagged:result['warnings'].append({'id':row['id'],'judgment_hash':row['judgment_hash'],
                'score':score,'theta':policy['theta'],'reason':'semantic evidence requires source review; advisory only'})
    return result


def migrate_ledger(previous,replacement,policy):
    validate_ledger(previous,previous['policy'])
    validate_ledger(replacement,policy)
    updated=copy.deepcopy(replacement)
    updated.pop('refresh',None)
    updated['migration']=migration_evidence(previous,replacement)
    validate_ledger(updated,policy)
    return updated


def rekey_ledger(previous,policy):
    """Move a schema-2 ledger to per-kind keys once, keeping every score.

    No model is called: each row's input is re-keyed under the current policy.
    It refuses when a shared value or the prompt of a recorded kind changed,
    because those judgments need a real re-judgment, not a new key.
    """
    validate_ledger(previous,previous['policy'])
    if previous['schema_version']!=2:raise ValueError('rekey moves schema 2 ledgers only')
    policy=validate_policy(policy)
    if shared_digest(previous['policy'])!=shared_digest(policy):
        raise ValueError('rekey requires an unchanged shared policy')
    rows=[]
    for row in previous['rows']:
        data=row['candidate']['input'];kind=data['kind']
        if policy['prompts'].get(kind)!=previous['policy']['prompts'][kind]:
            raise ValueError('rekey requires unchanged prompts for recorded kinds')
        rows.append({'candidate':candidate(kind,data['catalog_id'],data['text'],data['context'],policy=policy),
            'score':row['score']})
    replacement={'schema_version':3,'policy':policy,'rows':rows,'holdout':copy.deepcopy(previous['holdout'])}
    migrated=migrate_ledger(previous,replacement,policy)
    if [r['score'] for r in migrated['rows']]!=[r['score'] for r in previous['rows']]:
        raise ValueError('rekey must keep every score')
    return migrated


def refresh_ledger(previous,replacement,policy):
    validate_ledger(previous,previous['policy'])
    validate_ledger(replacement,policy)
    updated=copy.deepcopy(replacement)
    updated.pop('migration',None)
    updated['refresh']=refresh_evidence(previous,replacement)
    validate_ledger(updated,policy)
    return updated


def redact_existing(path,policy,write,read_data,write_data,policy_unchanged):
    """Rewrite an existing ledger without the text its rows hold: the same rows, scores, holdout and transition evidence, no text.

    Refuses (ValueError with the reason) when there is no ledger, when it cannot be read, or when it does not validate under the current
    policy (a policy change needs migrate first: redacting must not hide it). Idempotent: a ledger that holds no text is not rewritten.
    -> the report: before / after counts of the rows that hold text, and whether the file was written."""
    if not path.exists():raise ValueError('no judgment ledger to redact')
    try:current=read_data(path)
    except (OSError,ValueError):raise ValueError('judgment ledger cannot be read') from None
    validate_ledger(current,policy)
    before=stored_text_rows(current)
    updated=redact_ledger(current) if before else current
    after=stored_text_rows(updated)
    if before:
        validate_ledger(updated,policy)
        if after:raise ValueError('redaction left rows with stored text')
    compared=prove_scores_unchanged(current,updated)    # before anything is written: the file is rewritten in place, so nobody could check it afterwards
    if not policy_unchanged():raise ValueError('judgment policy changed during recording')
    if before and write:write_data(path,updated)
    status='unchanged' if not before else 'redacted' if write else 'preview'
    return {'status':status,'rows':len(updated['rows']),'stored_text_rows_before':before,'stored_text_rows_after':after,
        'rows_compared':compared,'proof':f'{before} rows redacted, scores unchanged ({compared}/{compared})'}


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('command',choices=['record','migrate','refresh','rekey','redact'])
    parser.add_argument('--repo',default='.')
    parser.add_argument('--replacement',type=Path)
    parser.add_argument('--write',action='store_true')
    args=parser.parse_args()
    if (args.command in ('rekey','redact'))==(args.replacement is not None):
        parser.error('rekey and redact take no --replacement; record, migrate and refresh require one')
    from design_author import design_dir,git_root,inside,read_data,write_data
    import layer_paths
    try:
        root=git_root(args.repo)
        design=design_dir(root);path=layer_paths.path(root,'judgments')
        directory=layer_paths.path(root,'resolved')
        if design.is_symlink() or path.is_symlink() or directory.is_symlink():
            raise ValueError('symlinked judgment input/output')
        directory.mkdir(parents=True,exist_ok=True)
        with (directory/'judgments.lock').open('a') as lock:
            try:fcntl.flock(lock,fcntl.LOCK_EX|fcntl.LOCK_NB)
            except BlockingIOError as exc:raise ValueError('judgment writer is active') from exc
            policy,policy_sha256=read_policy()
            if args.command=='redact':
                report=redact_existing(path,policy,args.write,read_data,write_data,lambda:hashlib.sha256(POLICY.read_bytes()).hexdigest()==policy_sha256)
            else:
                if args.command=='rekey':updated=rekey_ledger(read_data(path),policy)
                elif args.command=='migrate':updated=migrate_ledger(read_data(path),read_data(args.replacement),policy)
                elif args.command=='refresh':updated=refresh_ledger(read_data(path),read_data(args.replacement),policy)
                else:
                    updated=read_data(args.replacement)
                    if path.exists():raise ValueError('existing ledger requires refresh or migrate')
                    validate_ledger(updated,policy)
                if hashlib.sha256(POLICY.read_bytes()).hexdigest()!=policy_sha256:
                    raise ValueError('judgment policy changed during recording')
                unredacted=updated;updated=redact_ledger(updated);validate_ledger(updated,policy)    # the file is committed: it keeps hashes, never text
                prove_scores_unchanged(unredacted,updated)
                if args.write:write_data(path,updated)
        if args.command!='redact':
            report={'status':'recorded' if args.write else 'preview','rows':len(updated['rows']),
                'evaluation':evaluation_metrics(updated['holdout'],policy['theta'])}
            if 'migration' in updated:report['migration']=updated['migration']
            if 'refresh' in updated:report['refresh']=updated['refresh']
        print(json.dumps(report,ensure_ascii=False))
        return 0
    except layer_paths.LayerLayoutError as exc:
        print(json.dumps({'status':'rejected','error':str(exc)},ensure_ascii=False))
        return 2
    except (OSError,ValueError,KeyError,TypeError) as exc:
        # `redact` says why it refused (every reason it raises is a fixed sentence, never a piece of the ledger); the other commands keep their one line.
        error=str(exc) if args.command=='redact' and isinstance(exc,ValueError) else 'judgment record/refresh/migration/rekey requires valid current policy and matching input evidence'
        print(json.dumps({'status':'rejected','error':error},ensure_ascii=False))
        return 2


if __name__=='__main__':raise SystemExit(main())
