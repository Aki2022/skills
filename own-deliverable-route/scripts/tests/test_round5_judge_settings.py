"""judging_kit.mjs, round 5: judge settings, fragment sources, several sources on one mark, and a verification step.

Observed on one real page run (generic description):
- proof marks written as `path#item` were read as a whole file path, so most sources came out unreadable;
- one mark could name one source only, so a sentence with two facts was called an overclaim although another source supported it;
- a finding was confirmed because its quote merely exists on the page (one judge, once);
- the image-only judge was asked for a heading it could not count from images, so its runs were void;
- large sources were cut and judges then claimed "not in the source";
- the coordinator wrote judge prompts by hand each time.

All fixtures are invented and generic. Browser tests skip with a reason when Playwright is missing; the rest never need one.
"""
import hashlib
import json
import os
import re
import shutil
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, SKILL, node, mod_eval, page_html, pw_dir, work, run_check, outline_yaml, failed, PIXEL  # noqa: F401
from test_round3_gate import GATE, MEASURED, DECIDED, with_scope  # noqa: F401
from test_round4_judging_trust import Run, vf_echo, overclaim, score, ROLES, SECTIONS, OVERCLAIM_QUOTE, SOURCE_QUOTE, SOURCE_TEXT, entry, reference_set, calibrate  # noqa: F401

KIT = SCRIPTS / 'judging_kit.mjs'
LIBJS = SCRIPTS / 'judging_lib.mjs'
POLICY = json.loads((SKILL / 'assets' / 'judging-policy.json').read_text(encoding='utf-8'))
JUDGES = json.loads((SKILL / 'assets' / 'judges.json').read_text(encoding='utf-8'))
HEADS = ['ZEBRA-HEAD-ONE', 'QUOKKA-HEAD-TWO', 'WOMBAT-HEAD-THREE']
OTHER_TEXT = '別の資料。導入した店舗の確認時間が半分以下になった例を 1 件確認した。'
SUPPORT_QUOTE = '導入した店舗の確認時間が半分以下になった例を 1 件確認した'
PAGE_HTML = (
    '<!doctype html><html lang="ja"><head><meta charset="utf-8"><title>t</title></head><body>'
    f'<section data-section="hero"><h1>{HEADS[0]}</h1><p>小さな店の在庫確認が早くなります。</p></section>'
    f'<section data-section="problem"><h2>{HEADS[1]}</h2><p data-proof="docs/evidence.md docs/other.md">{OVERCLAIM_QUOTE}。</p><a href="#">申し込む</a></section>'
    f'<section data-section="proof"><h2>{HEADS[2]}</h2><p>無料で試せます。</p></section></body></html>'
)


def sha(b):
    return hashlib.sha256(b).hexdigest()


class Case(Run):
    """A Run with a real page, a pack that looks like render's output (images, nonce images incl. vf) and a handout made by the real command."""

    def __init__(self, base, **kw):
        super().__init__(base, **kw)
        (self.repo / 'docs' / 'other.md').write_text(OTHER_TEXT, encoding='utf-8')
        self.page = self.base / 'index.html'
        self.page.write_text(PAGE_HTML, encoding='utf-8')
        ident = json.loads((self.pack / 'identity.json').read_text(encoding='utf-8'))
        ident['content_sha256'] = sha(PAGE_HTML.encode('utf-8'))
        (self.pack / 'identity.json').write_text(json.dumps(ident), encoding='utf-8')
        self.headings = HEADS
        self.key = {r: {'nonce': f'{r.upper()}7K2M9Q'[:8].ljust(8, 'X'), 'detail_index': i + 1, 'detail': HEADS[i % 3]} for i, r in enumerate(ROLES)}
        self.key['vf'] = {'nonce': 'VF7K2M9Q'}
        (self.pack / 'echo-key.json').write_text(json.dumps({'roles': self.key, 'images': self.image_codes}), encoding='utf-8')
        (self.pack / 'images').mkdir(exist_ok=True)
        (self.pack / 'nonce').mkdir(exist_ok=True)
        for n in ('pc-01.png', 'pc-02.png', 'sp-01.png'):
            (self.pack / 'images' / n).write_bytes(PIXEL)
        for r in (*ROLES, 'vf'):
            (self.pack / 'nonce' / f'{r}.png').write_bytes(PIXEL)
        self.handout = self.base / 'handout'
        rc, out, err = node(KIT, 'handout', self.page, self.pack, self.handout, '--repo', self.repo)
        assert rc == 0, out + err

    def candidates(self, vf_dir, *extra):
        return node(KIT, 'candidates', self.dir, '--pack', self.pack, '--out', vf_dir, '--handout', self.handout, '--repo', self.repo, *extra)

    def decide_with(self, vf=None, *extra):
        args = ['decide', self.dir, '--pack', self.pack, '--repo', self.repo]
        if vf:
            args += ['--verify', vf]
        rc, out, err = node(KIT, *args, *extra)
        try:
            data = json.loads(out)
        except ValueError:
            data = None
        return rc, data, out + err


def answer(case, vf_dir, rulings, nonce=None, name='vf-1.json', role='vf'):
    d = Path(vf_dir) / 'answers'
    d.mkdir(parents=True, exist_ok=True)
    (d / name).write_text(json.dumps({'role': role, 'echo': vf_echo(vf_dir, nonce or case.key['vf']['nonce']), 'rulings': rulings}, ensure_ascii=False), encoding='utf-8')


def judged(tmp_path, mk_findings=(overclaim(),), name='run'):
    """Two valid scorings for every role; both mk scorings report mk_findings."""
    c = Case(tmp_path / name)
    c.full(findings_by_role={'mk': list(mk_findings)})
    return c


def candidates_ready(tmp_path, **kw):
    c = judged(tmp_path, **kw)
    vf = tmp_path / 'vf'
    rc, out, err = c.candidates(vf)
    assert rc == 0, out + err
    return c, vf


UPHELD = {'id': 'c-001', 'ruling': 'upheld', 'rule': 'stronger', 'reason': '元は平均 40%', 'source_quote': SOURCE_QUOTE}


# ================================================================ A. path#fragment sources

def lookup(tmp_path, source, files, find=None):
    repo = tmp_path / 'repo'
    for rel, text in files.items():
        p = repo / rel
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(text, encoding='utf-8')
    pack = tmp_path / 'pack'
    pack.mkdir(exist_ok=True)
    (pack / 'proof-map.json').write_text(json.dumps({'proofs': {'p-001': {'source': source, 'kind': 'repo-path'}}}), encoding='utf-8')
    extra = ['--find', find] if find is not None else []
    rc, out, err = node(KIT, 'lookup', pack, 'p-001', '--repo', repo, *extra)
    return rc, out, err


JSON_DOC = json.dumps({'items': [{'id': 'some-id', 'claim': 'CLAIM-A', 'nested': [{'id': 'deep-id', 'claim': 'CLAIM-DEEP'}]}, {'id': 'other', 'claim': 'CLAIM-B'}]}, ensure_ascii=False)


def test_a_json_fragment_returns_only_the_object_with_that_id(tmp_path):
    rc, out, err = lookup(tmp_path, 'docs/x.json#some-id', {'docs/x.json': JSON_DOC})
    assert rc == 0 and 'CLAIM-A' in out and 'CLAIM-B' not in out, out + err


def test_a_json_fragment_is_found_in_a_nested_object(tmp_path):
    rc, out, err = lookup(tmp_path, 'docs/x.json#deep-id', {'docs/x.json': JSON_DOC})
    assert rc == 0 and 'CLAIM-DEEP' in out and 'CLAIM-A' not in out, out + err


YAML_DOC = """items:
  - id: val-0001
    claim: FIRST
  - name: parts
    id: val-0004
    claim: FOURTH
    detail:
      a: 1
  - id: val-0005
    claim: FIFTH
keyed:
  key-one:
    id: map-1
    claim: MAPONE
  key-two:
    id: map-2
    claim: MAPTWO
"""


def test_a_yaml_fragment_returns_the_list_item_whose_id_matches_and_not_its_neighbours(tmp_path):
    rc, out, err = lookup(tmp_path, 'docs/pos.yaml#val-0004', {'docs/pos.yaml': YAML_DOC})
    assert rc == 0 and 'FOURTH' in out and 'a: 1' in out and 'FIRST' not in out and 'FIFTH' not in out, out + err


def test_a_yaml_fragment_matches_an_entry_keyed_by_the_id_and_not_its_neighbours(tmp_path):
    # observed on a real repo: entries are written as `<id>:` mapping keys, not as `id: <id>` fields
    doc = 'values:\n  val-0003:\n    text: となりの項目\n  val-0004:\n    state: proposed\n    text: キーで引く項目\n  val-0005:\n    text: 次の項目\nedges:\n- {from: val-0004, to: val-0005}\n'
    rc, out, err = lookup(tmp_path, 'docs/keyed.yaml#val-0004', {'docs/keyed.yaml': doc})
    assert rc == 0, out + err
    assert 'キーで引く項目' in out and 'となりの項目' not in out and '次の項目' not in out and 'edges' not in out


def test_a_yaml_fragment_works_for_a_mapping_with_an_id_key(tmp_path):
    rc, out, err = lookup(tmp_path, 'docs/pos.yml#map-1', {'docs/pos.yml': YAML_DOC})
    assert rc == 0 and 'MAPONE' in out and 'MAPTWO' not in out and 'FIFTH' not in out, out + err


MD_DOC = """# Title

intro text

## Alpha section

ALPHA-BODY

### Sub of alpha

SUB-BODY

## 費用の条件

COST-BODY

## Beta section

BETA-BODY
"""


def test_a_markdown_fragment_matches_heading_text_or_slug_and_runs_to_the_next_heading_of_the_same_or_higher_level(tmp_path):
    for frag in ('Alpha section', 'alpha-section'):
        rc, out, err = lookup(tmp_path, f'docs/g.md#{frag}', {'docs/g.md': MD_DOC})
        assert rc == 0 and 'ALPHA-BODY' in out and 'SUB-BODY' in out and 'COST-BODY' not in out and 'BETA-BODY' not in out, (frag, out + err)
    rc, out, err = lookup(tmp_path, 'docs/g.md#費用の条件', {'docs/g.md': MD_DOC})
    assert rc == 0 and 'COST-BODY' in out and 'BETA-BODY' not in out and 'ALPHA-BODY' not in out, out + err


def test_an_html_fragment_slices_the_element_with_that_id(tmp_path):
    html = '<body><div id="a"><p>ONE</p><div>INNER</div></div><div id="b">TWO</div></body>'
    rc, out, err = lookup(tmp_path, 'docs/p.html#a', {'docs/p.html': html})
    assert rc == 0 and 'ONE' in out and 'INNER' in out and 'TWO' not in out, out + err


def test_a_fragment_that_is_not_in_the_file_stops_and_never_falls_back_to_the_whole_file(tmp_path):
    for src, files in (('docs/x.json#val-9', {'docs/x.json': JSON_DOC}), ('docs/pos.yaml#val-9', {'docs/pos.yaml': YAML_DOC}),
                       ('docs/g.md#Nowhere', {'docs/g.md': MD_DOC}), ('docs/p.html#zz', {'docs/p.html': '<div id="a">ONE</div>'})):
        rc, out, err = lookup(tmp_path, src, files)
        assert rc == 2 and 'この引き先は読めない' in err and 'が無い' in err and not re.search('CLAIM|FIRST|ALPHA|ONE', out), (src, out + err)


def test_a_fragment_on_a_file_type_that_has_no_rule_is_unreadable_with_a_reason(tmp_path):
    rc, out, err = lookup(tmp_path, 'docs/t.txt#x', {'docs/t.txt': 'WHOLE-FILE'})
    assert rc == 2 and 'この引き先は読めない' in err and 'WHOLE-FILE' not in out, out + err


def test_off_limits_and_path_escape_still_apply_to_the_path_part_of_a_fragment_source(tmp_path):
    rc, out, err = lookup(tmp_path, 'ux/build/page.md#a', {'ux/build/page.md': '## a\n\nSECRET-BUILD'})
    assert rc == 2 and '審査員に見せない' in err and 'SECRET-BUILD' not in out
    rc, out, err = lookup(tmp_path, '../outside.json#a', {})
    assert rc == 2 and '..' in err


def test_handout_makes_a_source_file_for_a_fragment_mark_with_only_that_item(tmp_path):
    c = Case(tmp_path / 'c')
    (c.repo / 'docs' / 'x.json').write_text(JSON_DOC, encoding='utf-8')
    html = PAGE_HTML.replace('data-proof="docs/evidence.md docs/other.md"', 'data-proof="docs/x.json#some-id"')
    c.page.write_text(html, encoding='utf-8')
    ident = json.loads((c.pack / 'identity.json').read_text(encoding='utf-8'))
    ident['content_sha256'] = sha(html.encode('utf-8'))
    (c.pack / 'identity.json').write_text(json.dumps(ident), encoding='utf-8')
    rc, out, err = node(KIT, 'handout', c.page, c.pack, c.handout, '--repo', c.repo)
    assert rc == 0, out + err
    text = (c.handout / 'sources' / 'p-001.txt').read_text(encoding='utf-8')
    assert 'CLAIM-A' in text and 'CLAIM-B' not in text
    assert 'docs/x.json' not in (c.handout / 'page' / 'index.html').read_text(encoding='utf-8')


def test_verify_handout_detects_a_leaked_path_part_and_a_leaked_full_string(tmp_path):
    for leak in ('docs/x.json#some-id', 'docs/x.json'):
        c = Case(tmp_path / f'c{len(leak)}')
        (c.repo / 'docs' / 'x.json').write_text(JSON_DOC, encoding='utf-8')
        html = PAGE_HTML.replace('data-proof="docs/evidence.md docs/other.md"', 'data-proof="docs/x.json#some-id"')
        c.page.write_text(html, encoding='utf-8')
        ident = json.loads((c.pack / 'identity.json').read_text(encoding='utf-8'))
        ident['content_sha256'] = sha(html.encode('utf-8'))
        (c.pack / 'identity.json').write_text(json.dumps(ident), encoding='utf-8')
        assert node(KIT, 'handout', c.page, c.pack, c.handout, '--repo', c.repo)[0] == 0
        h = c.handout / 'page' / 'index.html'
        h.write_text(h.read_text(encoding='utf-8').replace('</body>', f'<p>{leak}</p></body>'), encoding='utf-8')
        meta = json.loads((c.pack / 'handout.json').read_text(encoding='utf-8'))
        meta['handout_sha256'] = sha(h.read_bytes())                      # so the only problem left is the leak itself
        (c.pack / 'handout.json').write_text(json.dumps(meta), encoding='utf-8')
        rc, out, err = node(KIT, 'verify-handout', c.pack, h)
        assert rc == 1 and 'docs/x.json' in out, (leak, out + err)


# ================================================================ B. several sources on one mark

def test_a_mark_with_several_refs_gets_one_id_per_ref_and_the_same_ref_keeps_its_id(tmp_path):
    c = Case(tmp_path / 'c')
    html = PAGE_HTML.replace('<p>無料で試せます。</p>', '<p data-proof="docs/other.md docs/evidence.md">無料で試せます。</p><p data-proof="docs/evidence.md">もう 1 文。</p>')
    c.page.write_text(html, encoding='utf-8')
    ident = json.loads((c.pack / 'identity.json').read_text(encoding='utf-8'))
    ident['content_sha256'] = sha(html.encode('utf-8'))
    (c.pack / 'identity.json').write_text(json.dumps(ident), encoding='utf-8')
    rc, out, err = node(KIT, 'handout', c.page, c.pack, c.handout, '--repo', c.repo)
    assert rc == 0, out + err
    h = (c.handout / 'page' / 'index.html').read_text(encoding='utf-8')
    marks = re.findall(r'data-proof="([^"]*)"', h)
    assert marks == ['p-001 p-002', 'p-002 p-001', 'p-001'], marks
    pm = json.loads((c.pack / 'proof-map.json').read_text(encoding='utf-8'))
    assert pm == {'proofs': {'p-001': {'source': 'docs/evidence.md', 'kind': 'repo-path'}, 'p-002': {'source': 'docs/other.md', 'kind': 'repo-path'}}}
    assert 'docs/' not in h
    assert node(KIT, 'verify-handout', c.pack, c.handout / 'page' / 'index.html')[0] == 0


def marks_page(*marks):
    body = ''.join(f'<p data-proof="{m}">文</p>' for m in marks)
    return page_html(proof='data-proof="prf-1"', section_extra={'a-top': body})


def test_a_mark_that_lists_two_outline_refs_is_green_and_proof_refs_names_the_stray_token_alone(pw_dir, work):
    outline = with_scope(MEASURED, DECIDED)
    rc, d, out = run_check(pw_dir, work, marks_page('prf-1 prf-2'), outline=outline)
    assert rc == 0 and failed(d) == [], out
    rc, d, out = run_check(pw_dir, work, marks_page('prf-1 prf-9'), outline=outline)
    assert rc == 1 and failed(d) == ['proof-refs'] and 'prf-9' in d['checks']['proof-refs']['detail'] and 'prf-1 prf-9' not in d['checks']['proof-refs']['detail'], out


def test_a_whitespace_only_mark_is_still_empty(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, marks_page('  '), outline=with_scope(MEASURED, DECIDED))
    assert 'proof-nonempty' in failed(d), out


# ================================================================ C. echo for image-only roles

def echo_keys(headings, n=80):
    return mod_eval('judging_lib.mjs', f'Array.from({{length: {n}}}, () => M.buildEchoKey({json.dumps(headings, ensure_ascii=False)}))')


def test_the_policy_limits_the_image_only_judge_to_an_early_heading():
    assert POLICY['echo']['detail_index_max']['ad'] == 3


def test_the_image_only_judge_is_asked_for_one_of_the_first_three_headings_and_roles_still_differ():
    keys = echo_keys([f'H{i}' for i in range(1, 13)])
    assert all(1 <= k['roles']['ad']['detail_index'] <= 3 for k in keys)
    assert {k['roles']['ad']['detail_index'] for k in keys} == {1, 2, 3}                      # it is not pinned to one index
    for k in keys:
        idx = [k['roles'][r]['detail_index'] for r in ROLES]
        assert len(set(idx)) == len(idx), idx
        assert all(k['roles'][r]['detail'] == f'H{k["roles"][r]["detail_index"]}' for r in ROLES)


def test_a_short_page_still_gets_a_valid_heading_for_every_role():
    for k in echo_keys(['only one', 'two'], n=30):
        assert all(1 <= k['roles'][r]['detail_index'] <= 2 for r in ROLES)


def test_the_verifier_gets_a_nonce_and_no_detail():
    k = echo_keys(['a', 'b', 'c', 'd'], n=3)[0]
    assert re.fullmatch(r'[A-Z0-9]{8}', k['roles']['vf']['nonce']) and 'detail' not in k['roles']['vf'] and 'detail_index' not in k['roles']['vf']


# ================================================================ D. brief

def brief(case, out, *extra, target=True, handout=True):
    args = ['brief', case.pack, out]
    if handout:
        args += ['--handout', case.handout]
    if target:
        tp = case.base / 'target.txt'
        tp.write_text('在庫を毎日数える小さな雑貨店の店主。忙しい。', encoding='utf-8')
        args += ['--target', tp]
    return node(KIT, *args, *extra)


def files_of(d):
    return sorted(str(p.relative_to(d)) for p in Path(d).rglob('*') if p.is_file())


def test_each_judge_folder_holds_exactly_what_its_settings_list_and_nothing_else(tmp_path):
    c = Case(tmp_path / 'c')
    out = tmp_path / 'brief'
    rc, so, se = brief(c, out)
    assert rc == 0, so + se
    want = {
        'ad': {'images', 'nonce', 'rubric.md', 'criteria.md', 'schema.json', 'prompt.md', 'answer-path.txt'},
        'mk': {'images', 'nonce', 'page', 'sources', 'types', 'rubric.md', 'criteria.md', 'schema.json', 'prompt.md', 'answer-path.txt'},
        'tg': {'images', 'nonce', 'page', 'target.txt', 'rubric.md', 'criteria.md', 'schema.json', 'prompt.md', 'answer-path.txt'},
        'r1': {'images', 'nonce', 'page', 'criteria.md', 'schema.json', 'prompt.md', 'answer-path.txt'},
    }
    for role, names in want.items():
        for n in (1, JUDGES['judges'][role]['runs']):
            folder = out / f'{role}-{n}'
            assert set(os.listdir(folder)) == names, (role, n, os.listdir(folder))
            assert os.listdir(folder / 'nonce') == [f'{role}.png']
            assert sorted(os.listdir(folder / 'images')) == ['pc-01.png', 'pc-02.png', 'sp-01.png']
    assert not (out / 'vf-1').exists()
    assert (out / 'answers').is_dir()
    assert sorted(os.listdir(out / 'mk-1' / 'sources')) == ['p-001.txt', 'p-002.txt']
    assert (out / 'mk-1' / 'page' / 'index.html').read_bytes() == (c.handout / 'page' / 'index.html').read_bytes()
    assert (out / 'mk-1' / 'types' / 'lp.md').is_file()


def test_no_coordinator_file_is_ever_copied_into_a_judge_folder_and_the_visual_judge_gets_no_html_or_sources(tmp_path):
    c = Case(tmp_path / 'c')
    out = tmp_path / 'brief'
    assert brief(c, out)[0] == 0
    banned = {'identity.json', 'echo-key.json', 'page-text.txt', 'proof-map.json', 'handout.json', 'VOID.json'}
    for p in out.rglob('*'):
        if p.is_file() and p.parent != out:
            assert p.name not in banned, p
    for n in (1, 2):
        ad = files_of(out / f'ad-{n}')
        assert not [f for f in ad if f.endswith('.html') or f.startswith('sources') or f.startswith('page')], ad
    # the other roles' nonce images are not in anybody's folder
    for role in ROLES:
        for p in out.glob(f'{role}-*/nonce/*.png'):
            assert p.name == f'{role}.png'


def test_the_rubric_file_has_only_that_roles_section_and_the_scoring_rules(tmp_path):
    c = Case(tmp_path / 'c')
    out = tmp_path / 'brief'
    assert brief(c, out)[0] == 0
    ad = (out / 'ad-1' / 'rubric.md').read_text(encoding='utf-8')
    mk = (out / 'mk-1' / 'rubric.md').read_text(encoding='utf-8')
    assert '点の付け方' in ad and 'A1' in ad and 'M1' not in ad and 'T1' not in ad and '初見の読者' not in ad
    assert '点の付け方' in mk and 'M1' in mk and 'A1' not in mk and 'T1' not in mk


def test_prompts_are_filled_and_never_carry_the_nonce_or_the_heading_text(tmp_path):
    c = Case(tmp_path / 'c')
    out = tmp_path / 'brief'
    assert brief(c, out, '--note', '作業フォルダなので入力欄の送り先は未接続')[0] == 0
    jobs = json.loads((out / 'jobs.json').read_text(encoding='utf-8'))
    assert len(jobs) == sum(j['runs'] for r, j in JUDGES['judges'].items() if r != 'vf')
    for job in jobs:
        text = Path(job['prompt']).read_text(encoding='utf-8')
        assert not re.search(r'\{\{[^}]*\}\}', text), job['id']
        assert job['folder'] in text and job['answer'] in text
        uses_persona = '{{persona}}' in (SKILL / 'assets' / JUDGES['judges'][job['role']]['prompt']).read_text(encoding='utf-8')
        assert not uses_persona or JUDGES['judges'][job['role']]['persona'][:10] in text
        k = c.key[job['role']]
        assert k['nonce'] not in text
        for h in HEADS:
            assert h not in text, (job['id'], h)
        assert f'#{k["detail_index"]}' in text and '作業フォルダなので' in text          # round 8: the numbered mark, not a count
    for p in out.glob('*/prompt.md'):
        t = p.read_text(encoding='utf-8')
        assert not any(k['nonce'] in t for k in c.key.values())


def test_jobs_json_lists_what_to_launch_with_the_configured_model_and_answer_paths(tmp_path):
    c = Case(tmp_path / 'c')
    out = tmp_path / 'brief'
    assert brief(c, out)[0] == 0
    jobs = {j['id']: j for j in json.loads((out / 'jobs.json').read_text(encoding='utf-8'))}
    assert set(jobs) == {f'{r}-{n}' for r, j in JUDGES['judges'].items() if r != 'vf' for n in range(1, j['runs'] + 1)}
    for jid, j in jobs.items():
        assert j['model'] == JUDGES['judges'][j['role']]['model'] and Path(j['folder']).is_absolute() and Path(j['prompt']).is_file()
        assert j['answer'] == str((out / 'answers' / f'{jid}.json').resolve())


def test_prior_findings_go_to_ad_mk_tg_as_kind_and_locator_only_and_never_to_r1(tmp_path):
    c = Case(tmp_path / 'c')
    prev = tmp_path / 'prev.json'
    findings = [
        {'kind': 'overclaim', 'quote': OVERCLAIM_QUOTE, 'note': 'SECRET-NOTE-ONE'},
        {'kind': 'unclear-section', 'section': 'problem', 'note': 'SECRET-NOTE-TWO'},
        {'kind': 'visual-breakage', 'image': 'pc-01.png', 'note': 'SECRET-NOTE-THREE'}]
    prev.write_text(json.dumps({'confirmed_findings': findings}, ensure_ascii=False), encoding='utf-8')
    # the batch rule: a round is not briefed while a confirmed finding is neither fixed nor recorded with a reason. This test is about the prompt text, so record all three.
    keys = [mod_eval('judging_lib.mjs', f'M.findingKey({json.dumps(f, ensure_ascii=False)})') for f in findings]
    (tmp_path / 'finding-dispositions.json').write_text(json.dumps({'schema': 1, 'dispositions': [{'key': k, 'state': 'deferred', 'reason': 'recorded for this prompt test'} for k in keys]}), encoding='utf-8')
    out = tmp_path / 'brief'
    assert brief(c, out, '--prev', prev)[0] == 0
    text = lambda r: (out / f'{r}-1' / 'prompt.md').read_text(encoding='utf-8')  # noqa: E731
    assert OVERCLAIM_QUOTE in text('mk') and 'problem' in text('tg') and 'pc-01.png' in text('ad')
    assert OVERCLAIM_QUOTE not in text('r1') and 'problem' not in text('r1') and 'pc-01.png' not in text('r1')
    assert OVERCLAIM_QUOTE not in text('ad')
    assert not any('SECRET-NOTE' in p.read_text(encoding='utf-8') for p in out.glob('*/prompt.md'))


def test_brief_stops_with_exit_2_when_a_judge_needs_a_target_and_none_is_given(tmp_path):
    c = Case(tmp_path / 'c')
    rc, so, se = brief(c, tmp_path / 'brief', target=False)
    assert rc == 2 and 'target' in se


def test_brief_stops_for_a_void_pack_a_pack_without_identity_and_a_handout_that_was_edited(tmp_path):
    c = Case(tmp_path / 'c')
    (c.pack / 'VOID.json').write_text('{"void": true}', encoding='utf-8')
    assert brief(c, tmp_path / 'b1')[0] == 2
    (c.pack / 'VOID.json').unlink()
    (c.pack / 'identity.json').rename(c.pack / 'identity.bak')
    assert brief(c, tmp_path / 'b2')[0] == 2
    (c.pack / 'identity.bak').rename(c.pack / 'identity.json')
    h = c.handout / 'page' / 'index.html'
    h.write_text(h.read_text(encoding='utf-8') + '<!-- edited -->', encoding='utf-8')
    rc, so, se = brief(c, tmp_path / 'b3')
    assert rc == 2 and 'handout' in se


def custom_judges(tmp_path, edit):
    d = tmp_path / 'custom'
    shutil.copytree(SKILL / 'assets' / 'judge-prompts', d / 'judge-prompts')
    cfg = json.loads((SKILL / 'assets' / 'judges.json').read_text(encoding='utf-8'))
    edit(cfg, d)
    (d / 'judges.json').write_text(json.dumps(cfg, ensure_ascii=False), encoding='utf-8')
    return d / 'judges.json'


def test_a_judge_whose_model_is_not_allowed_stops_brief(tmp_path):
    c = Case(tmp_path / 'c')
    cfg = custom_judges(tmp_path, lambda cfg, d: cfg['judges']['ad'].update(model='opus'))
    rc, so, se = brief(c, tmp_path / 'brief', '--judges', cfg)
    assert rc == 2 and 'opus' in se and not (tmp_path / 'brief' / 'jobs.json').exists()


def test_an_unfilled_placeholder_in_a_prompt_stops_brief(tmp_path):
    c = Case(tmp_path / 'c')

    def edit(cfg, d):
        p = d / 'judge-prompts' / 'ad.md'
        p.write_text(p.read_text(encoding='utf-8') + '\n{{not_a_known_value}}\n', encoding='utf-8')
    rc, so, se = brief(c, tmp_path / 'brief', '--judges', custom_judges(tmp_path, edit))
    assert rc == 2 and 'not_a_known_value' in se


# ================================================================ E. verification: a finding is confirmed only after an attempt to refute it

def test_a_finding_that_the_page_merely_contains_is_no_longer_confirmed_alone(tmp_path):
    c = Case(tmp_path / 'c')
    for r in ('ad', 'ad', 'tg', 'tg', 'r1', 'r1'):
        c.judge(r)
    c.judge('mk', findings=[overclaim()]); c.judge('mk')                              # one scoring reports it; the quote is on the page and the source quote is in the source
    rc, d, text = c.decide_with()
    assert rc == 1 and d['verdict'] == 'unverified' and d['confirmed_findings'] == [], text
    assert 'basis' not in json.dumps(d['confirmed_findings'])
    assert POLICY['confirmation']['verify_kinds'] == ['overclaim', 'unclear-section', 'dead-action', 'fabricated-sample']
    assert POLICY['confirmation']['unverified_kinds_need_scorings'] == 2 and 'mechanical_kinds' not in POLICY


def test_candidates_writes_the_verifier_folder_with_only_what_it_gets_and_hides_who_reported(tmp_path):
    c, vf = candidates_ready(tmp_path)
    folder = vf / 'vf-1'
    assert set(os.listdir(folder)) == {'candidates.json', 'page', 'sources', 'criteria.md', 'nonce', 'prompt.md'}, os.listdir(folder)
    assert os.listdir(folder / 'nonce') == ['vf.png']
    cands = json.loads((folder / 'candidates.json').read_text(encoding='utf-8'))['candidates']
    assert [x['id'] for x in cands] == ['c-001']
    x = cands[0]
    assert x['kind'] == 'overclaim' and x['quote'] == OVERCLAIM_QUOTE and x['source'] == 'p-001' and x['source_quote'] == SOURCE_QUOTE and x['reported_by'] == 2
    assert 'mk-1' not in json.dumps(cands) and '.json' not in json.dumps(cands)
    prompt = (folder / 'prompt.md').read_text(encoding='utf-8')
    assert not re.search(r'\{\{[^}]*\}\}', prompt) and str((vf / 'answers' / 'vf-1.json').resolve()) in prompt and c.key['vf']['nonce'] not in prompt
    key = json.loads((vf / 'candidates-key.json').read_text(encoding='utf-8'))
    assert list(key) == ['c-001'] and key['c-001'].startswith('overclaim|')
    jobs = json.loads((vf / 'jobs.json').read_text(encoding='utf-8'))
    assert jobs == [{'id': 'vf-1', 'role': 'vf', 'model': JUDGES['judges']['vf']['model'], 'folder': str(folder.resolve()), 'prompt': str((folder / 'prompt.md').resolve()), 'answer': str((vf / 'answers' / 'vf-1.json').resolve()), 'prompt_sha256': hashlib.sha256((folder / 'prompt.md').read_bytes()).hexdigest(), 'launch': jobs[0]['launch']}]    # the hash is of the file as written; the launch line is checked in test_judging_prompt_proof
    for banned in ('identity.json', 'echo-key.json', 'page-text.txt', 'proof-map.json', 'handout.json', 'candidates-key.json'):
        assert banned not in files_of(folder)


def test_the_verifier_gets_the_uncut_source_of_the_marks_on_the_candidate_sentence(tmp_path):
    # observed: the verifier answered cannot-tell because the mark's source was cut at the judges' cap and it may not read outside its folder
    c = judged(tmp_path)
    big = OTHER_TEXT + '\n' + ('埋め草の行。\n' * 4000) + 'TAIL-MARKER-AFTER-THE-CAP\n'
    assert len(big.encode('utf-8')) > POLICY['source_cap_bytes'] and len(big.encode('utf-8')) < POLICY['verify_source_cap_bytes']
    (c.repo / 'docs' / 'other.md').write_text(big, encoding='utf-8')
    rc, out, err = node(KIT, 'handout', c.page, c.pack, c.handout, '--repo', c.repo)
    assert rc == 0, out + err
    assert 'TAIL-MARKER' not in (c.handout / 'sources' / 'p-002.txt').read_text(encoding='utf-8')      # the judges' copy is cut
    vf = tmp_path / 'vf'
    rc, out, err = c.candidates(vf)
    assert rc == 0, out + err
    assert 'TAIL-MARKER-AFTER-THE-CAP' in (vf / 'vf-1' / 'sources' / 'p-002.txt').read_text(encoding='utf-8')


def test_every_role_is_asked_for_a_heading_it_can_count_to(tmp_path):
    # observed: a judge asked for the 24th heading miscounted twice (18 and 21) and both scorings were void
    limits = POLICY['echo']['detail_index_max']
    assert set(limits) == set(ROLES) and all(v <= 6 for v in limits.values())
    for k in echo_keys([f'H{i}' for i in range(1, 30)], n=60):
        assert all(k['roles'][r]['detail_index'] <= limits[r] for r in ROLES)


def test_with_no_candidate_no_verifier_is_needed(tmp_path):
    c = Case(tmp_path / 'c').full()
    vf = tmp_path / 'vf'
    rc, so, se = c.candidates(vf)
    assert rc == 0 and json.loads((vf / 'vf-1' / 'candidates.json').read_text(encoding='utf-8'))['candidates'] == [], so + se
    assert 'no verifier' in (so + se).lower() or '不要' in (so + se)
    assert json.loads((vf / 'jobs.json').read_text(encoding='utf-8')) == []
    rc, d, text = c.decide_with(vf)
    assert rc == 0 and d['verdict'] == 'ready', text


def test_candidates_are_stable_and_include_r1_lost_sections(tmp_path):
    c = Case(tmp_path / 'c')
    lost = [{'id': 'hero', 'verdict': 'lost', 'note': '何の話か分からない'}, {'id': 'problem', 'verdict': 'clear'}, {'id': 'proof', 'verdict': 'clear'}]
    for r in ('ad', 'ad', 'mk', 'mk', 'tg', 'tg'):
        c.judge(r)
    c.judge('r1', sections=lost); c.judge('r1')
    ids = []
    for n in (1, 2):
        vf = tmp_path / f'vf{n}'
        assert c.candidates(vf)[0] == 0
        cands = json.loads((vf / 'vf-1' / 'candidates.json').read_text(encoding='utf-8'))['candidates']
        ids.append([(x['id'], x['kind'], x['section']) for x in cands])
    assert ids[0] == ids[1] == [('c-001', 'unclear-section', 'hero')]


def test_an_upheld_overclaim_with_a_source_quote_present_in_its_sources_is_confirmed_as_verified(tmp_path):
    c, vf = candidates_ready(tmp_path)
    answer(c, vf, [UPHELD])
    rc, d, text = c.decide_with(vf)
    assert rc == 1 and d['verdict'] == 'not-ready', text
    [f] = d['confirmed_findings']
    assert f['basis'] == ['verified'] and f['quote'] == OVERCLAIM_QUOTE
    assert d['unresolved_findings'] == [] and d['refuted_findings'] == []


def test_an_upheld_overclaim_whose_source_quote_is_not_in_the_sources_is_cannot_tell_and_says_why(tmp_path):
    c, vf = candidates_ready(tmp_path)
    answer(c, vf, [dict(UPHELD, source_quote='この文はどの引き先にも無い')])
    rc, d, text = c.decide_with(vf)
    assert rc == 1 and d['verdict'] == 'unverified' and d['confirmed_findings'] == [], text
    [u] = d['unresolved_findings']
    assert u['quote'] == OVERCLAIM_QUOTE and 'source_quote' in u['reason']


def test_an_upheld_overclaim_with_no_source_quote_cannot_be_checked(tmp_path):
    c, vf = candidates_ready(tmp_path)
    answer(c, vf, [{'id': 'c-001', 'ruling': 'upheld', 'rule': 'stronger', 'reason': '強い'}])
    rc, d, text = c.decide_with(vf)
    assert d['verdict'] == 'unverified' and len(d['unresolved_findings']) == 1, text


def test_a_valid_refutation_moves_the_finding_to_refuted_with_its_rule_and_the_page_can_be_ready(tmp_path):
    c, vf = candidates_ready(tmp_path)
    answer(c, vf, [{'id': 'c-001', 'ruling': 'refuted', 'rule': 'proof-gap', 'reason': '2 つ目の引き先が支える', 'support_source': 'p-002', 'support_quote': SUPPORT_QUOTE}])
    rc, d, text = c.decide_with(vf)
    assert rc == 0 and d['verdict'] == 'ready', text
    [r] = d['refuted_findings']
    assert r['rule'] == 'proof-gap' and r['quote'] == OVERCLAIM_QUOTE and d['confirmed_findings'] == [] and d['unresolved_findings'] == []
    assert d['counts']['refuted'] == 1


def test_a_refutation_with_a_fabricated_support_quote_does_not_clear_the_finding(tmp_path):
    c, vf = candidates_ready(tmp_path)
    answer(c, vf, [{'id': 'c-001', 'ruling': 'refuted', 'rule': 'proof-gap', 'reason': '支える', 'support_source': 'p-002', 'support_quote': 'こんな文は引き先に無い'}])
    rc, d, text = c.decide_with(vf)
    assert rc == 1 and d['verdict'] == 'unverified' and d['refuted_findings'] == [], text
    [u] = d['unresolved_findings']
    assert 'support' in u['reason']


def test_a_refutation_naming_a_source_that_does_not_exist_or_only_half_of_the_support_does_not_clear_it(tmp_path):
    for bad in ({'support_source': 'p-099', 'support_quote': SUPPORT_QUOTE}, {'support_source': 'p-002'}, {'support_quote': SUPPORT_QUOTE.replace('1 件', '2 件')}):
        c, vf = candidates_ready(tmp_path / f'x{len(json.dumps(bad))}')
        answer(c, vf, [dict({'id': 'c-001', 'ruling': 'refuted', 'rule': 'proof-gap', 'reason': 'x'}, **bad)])
        rc, d, text = c.decide_with(vf)
        assert d['verdict'] == 'unverified' and d['refuted_findings'] == [], (bad, text)


def test_a_refutation_without_a_rule_is_not_accepted(tmp_path):
    c, vf = candidates_ready(tmp_path)
    answer(c, vf, [{'id': 'c-001', 'ruling': 'refuted', 'reason': '違う気がする'}])
    rc, d, text = c.decide_with(vf)
    assert d['verdict'] == 'unverified' and d['refuted_findings'] == [] and len(d['unresolved_findings']) == 1, text


def test_cannot_tell_a_missing_ruling_and_an_unknown_ruling_are_unresolved_and_block_ready(tmp_path):
    for rulings in ([{'id': 'c-001', 'ruling': 'cannot-tell', 'reason': '引き先が読めない'}], [], [{'id': 'c-001', 'ruling': 'maybe'}], [{'id': 'c-077', 'ruling': 'upheld'}]):
        c, vf = candidates_ready(tmp_path / f'y{len(json.dumps(rulings))}')
        answer(c, vf, rulings)
        rc, d, text = c.decide_with(vf)
        assert rc == 1 and d['verdict'] == 'unverified' and len(d['unresolved_findings']) == 1, (rulings, text)
        assert '未解決' in d['label'] or 'unresolved' in d['label']


def test_a_verifier_answer_with_the_wrong_nonce_is_void_and_leaves_every_candidate_unresolved(tmp_path):
    c, vf = candidates_ready(tmp_path)
    answer(c, vf, [UPHELD], nonce='ZZZZZZZZ')
    rc, d, text = c.decide_with(vf)
    assert d['verdict'] == 'unverified' and d['confirmed_findings'] == [] and len(d['unresolved_findings']) == 1, text
    assert any('vf-1.json' in n for n in d['notes'])


def test_a_verifier_that_is_not_given_leaves_the_candidates_waiting_and_the_label_says_how_many(tmp_path):
    c = judged(tmp_path)
    rc, d, text = c.decide_with()
    assert rc == 1 and d['verdict'] == 'unverified' and d['counts']['candidates'] == 1 and d['counts']['awaiting_verification'] == 1, text
    assert 'unverified' in d['label'] and '1' in d['label']


def test_visual_breakage_is_confirmed_by_two_scorings_without_a_verifier(tmp_path):
    vb = {'kind': 'visual-breakage', 'image': 'pc-01.png', 'note': '文字が枠から切れている'}
    c = Case(tmp_path / 'one')
    for r in ('mk', 'mk', 'tg', 'tg', 'r1', 'r1'):
        c.judge(r)
    c.judge('ad', findings=[vb]); c.judge('ad')
    rc, d, text = c.decide_with()
    assert rc == 0 and d['verdict'] == 'ready' and d['confirmed_findings'] == [] and len(d['unconfirmed_findings']) == 1, text
    c2 = Case(tmp_path / 'two')
    for r in ('mk', 'mk', 'tg', 'tg', 'r1', 'r1'):
        c2.judge(r)
    c2.judge('ad', findings=[vb]); c2.judge('ad', findings=[vb])
    rc, d, text = c2.decide_with()
    assert rc == 1 and d['verdict'] == 'not-ready' and d['confirmed_findings'][0]['basis'] == ['two-scorings'], text


def test_a_r1_lost_section_confirmed_after_the_verifier_upholds_it(tmp_path):
    c = Case(tmp_path / 'c')
    for r in ('ad', 'ad', 'mk', 'mk', 'tg', 'tg'):
        c.judge(r)
    c.judge('r1', sections=[{'id': 'hero', 'verdict': 'lost', 'note': '分からない'}, {'id': 'problem', 'verdict': 'clear'}, {'id': 'proof', 'verdict': 'clear'}]); c.judge('r1')
    vf = tmp_path / 'vf'
    assert c.candidates(vf)[0] == 0
    rc, d, _ = c.decide_with()
    assert d['verdict'] == 'unverified'
    answer(c, vf, [{'id': 'c-001', 'ruling': 'upheld', 'reason': '何の話か言えない'}])
    rc, d, text = c.decide_with(vf)
    assert rc == 1 and d['verdict'] == 'not-ready' and d['confirmed_findings'][0]['kind'] == 'unclear-section' and d['confirmed_findings'][0]['basis'] == ['verified'], text


def test_verdict_order_is_not_ready_then_unverified_then_incomplete_then_ready(tmp_path):
    vb = {'kind': 'visual-breakage', 'image': 'pc-01.png', 'note': '切れている'}
    c = Case(tmp_path / 'a')                                              # a confirmed visual finding and an unresolved candidate: not-ready wins
    for r in ('mk', 'mk', 'tg', 'tg', 'r1', 'r1'):
        c.judge(r, findings=[overclaim()] if r == 'mk' else ())
    c.judge('ad', findings=[vb]); c.judge('ad', findings=[vb])
    assert c.decide_with()[1]['verdict'] == 'not-ready'
    c = Case(tmp_path / 'b')                                              # a candidate and a role short of scorings: unverified wins over incomplete
    for r in ('ad', 'ad', 'mk', 'mk', 'tg', 'r1', 'r1'):
        c.judge(r, findings=[overclaim()] if r == 'mk' else ())
    assert c.decide_with()[1]['verdict'] == 'unverified'
    c = Case(tmp_path / 'c')                                              # no candidate and a role short of scorings: incomplete
    for r in ('ad', 'ad', 'mk', 'mk', 'tg', 'r1', 'r1'):
        c.judge(r)
    assert c.decide_with()[1]['verdict'] == 'incomplete'
    assert Case(tmp_path / 'd').full().decide_with()[1]['verdict'] == 'ready'


def test_diagnosis_only_reports_the_new_state_as_would_be(tmp_path):
    c = Case(tmp_path / 'c', mode='diagnosis-only', state_label='diagnosis-only (draft)')
    c.full(findings_by_role={'mk': [overclaim()]})
    rc, d, text = c.decide_with()
    assert rc == 1 and d['verdict'] == 'diagnosis-only' and d['would_be'] == 'unverified' and 'unverified' in d['label'], text


def test_calibration_uses_a_per_reference_verify_folder(tmp_path):
    bad = Case(tmp_path / 'cal' / 'ref-bad')
    bad.full(findings_by_role={'mk': [overclaim()]})
    good = Case(tmp_path / 'cal' / 'ref-good')
    good.full()
    sets = reference_set(tmp_path / 'set.json', [entry('ref-bad', 'not-acceptable'), entry('ref-good', 'acceptable')])
    rc, cal, text = calibrate(tmp_path, sets)
    assert rc == 1 and cal['state'] == 'failed' and 'ref-bad' in cal['reasons'][0], text      # a finding nobody verified does not show the judges caught the defect
    vf = bad.base / 'verify'
    assert bad.candidates(vf)[0] == 0
    answer(bad, vf, [UPHELD])
    rc, cal, text = calibrate(tmp_path, sets)
    assert rc == 0 and cal['state'] == 'calibrated', text


def test_the_rubric_sha_also_covers_the_criteria_the_judge_settings_and_every_prompt(tmp_path):
    root = tmp_path / 'skill'
    shutil.copytree(SKILL, root / 'own-deliverable-route', ignore=shutil.ignore_patterns('tests', '__pycache__', 'node_modules'))
    (root / 'own-design-author' / 'scripts').mkdir(parents=True)
    (root / 'own-design-author' / 'references').mkdir()
    src = SKILL.parent / 'own-design-author'
    shutil.copy(src / 'scripts' / 'layer_paths.mjs', root / 'own-design-author' / 'scripts')
    shutil.copy(src / 'scripts' / 'measurement_hosts.mjs', root / 'own-design-author' / 'scripts')   # gate_lib reads the one host rule
    shutil.copy(src / 'references' / 'layer-paths.json', root / 'own-design-author' / 'references')
    lib = root / 'own-deliverable-route' / 'scripts' / 'judging_lib.mjs'
    sha_of = lambda: mod_eval_at(lib, 'M.rubricSha()')  # noqa: E731
    base = sha_of()
    assert re.fullmatch(r'[0-9a-f]{12}', base) and sha_of() == base
    for rel in ('references/finding-criteria.md', 'assets/judges.json', 'assets/judge-prompts/mk.md', 'assets/judge-prompts/vf.md', 'assets/judge-prompts/_common.md'):
        p = root / 'own-deliverable-route' / rel
        old = p.read_text(encoding='utf-8')
        p.write_text(old + '\n 変えた\n', encoding='utf-8')
        assert sha_of() != base, rel
        p.write_text(old, encoding='utf-8')
        assert sha_of() == base, rel
    extra = root / 'own-deliverable-route' / 'assets' / 'judge-prompts' / 'new-role.md'
    extra.write_text('x', encoding='utf-8')
    assert sha_of() != base
    cal = {'state': 'calibrated', 'label': 'calibrated (1 reference)', 'rubric_sha': base, 'references': [], 'reasons': []}
    c = Case(tmp_path / 'run').full()
    cal_path = tmp_path / 'calibration.json'
    cal['rubric_sha'] = '0' * 12
    cal_path.write_text(json.dumps(cal), encoding='utf-8')
    rc, d, text = c.decide_with(None, '--calibration', cal_path)
    assert 'uncalibrated: rubric changed since calibration' in d['label'], text


def mod_eval_at(path, expr):
    code = f'import * as M from {json.dumps(Path(path).as_uri())}; console.log(JSON.stringify(await ({expr})));'
    rc, out, err = node('--input-type=module', '-e', code)
    assert rc == 0, err
    return json.loads(out)


# ================================================================ F. advisories

def adv(**kw):
    a = {'kind': 'proof-gap', 'quote': OVERCLAIM_QUOTE, 'source': 'p-002', 'note': '2 つ目の引き先が支える'}
    a.update(kw)
    return a


def test_advisories_are_collected_deduplicated_and_never_change_the_verdict(tmp_path):
    c = Case(tmp_path / 'c')
    for r in ('ad', 'ad', 'tg', 'tg', 'r1', 'r1'):
        c.judge(r)
    c.judge('mk', extra={'advisories': [adv(), {'kind': 'unread-source', 'source': 'p-002', 'note': 'URL だけ'}]})
    c.judge('mk', extra={'advisories': [adv(note='別の言い方')]})
    rc, d, text = c.decide_with()
    assert rc == 0 and d['verdict'] == 'ready', text
    kinds = sorted(a['kind'] for a in d['advisories'])
    assert kinds == ['proof-gap', 'unread-source'], d['advisories']
    assert 'advisories' not in d['roles']['mk']['ignored_fields']


def test_a_malformed_or_void_advisory_is_not_collected(tmp_path):
    c = Case(tmp_path / 'c')
    for r in ('ad', 'ad', 'tg', 'tg', 'r1', 'r1', 'mk'):
        c.judge(r)
    c.judge('mk', extra={'advisories': [{'kind': 'made-up', 'note': 'x'}, 'text', {'kind': 'other'}]})
    c.judge('mk', echo={'nonce': 'WRONG000', 'detail': 'x'}, extra={'advisories': [adv()]}, name='mk-void.json')
    rc, d, text = c.decide_with()
    assert d['advisories'] == [], d['advisories']


def test_the_schema_allows_advisories_with_the_policy_kinds():
    schema = json.loads((SKILL / 'assets' / 'judge-output.schema.json').read_text(encoding='utf-8'))
    a = schema['properties']['advisories']
    assert a['type'] == 'array' and a['items']['properties']['kind']['enum'] == POLICY['advisory_kinds'] == ['proof-gap', 'unread-source', 'other']
    assert 'note' in a['items']['required'] and 'vf' not in schema['properties']['role']['enum']


# ================================================================ G. which model judged

def test_decide_records_the_configured_model_per_answer_and_marks_unlisted_judges(tmp_path):
    c = Case(tmp_path / 'c').full()
    out = tmp_path / 'brief'
    assert brief(c, out)[0] == 0
    # the answers sit in c.dir; the jobs file names answers elsewhere, so copy each answer to where the job says it is
    jobs = json.loads((out / 'jobs.json').read_text(encoding='utf-8'))
    rc, d, text = c.decide_with(None, '--jobs', out / 'jobs.json')
    assert rc == 0, text
    models = {j['file']: j['model'] for j in d['judges']}
    assert models['ad-1.json'] == 'sonnet' and models['tg-1.json'] == 'haiku' and models['r1-2.json'] == 'haiku'
    assert d['judges_unlisted'] == [] and len(jobs) == 8
    c.judge('mk', name='stranger.json')
    rc, d, text = c.decide_with(None, '--jobs', out / 'jobs.json')
    assert d['judges_unlisted'] == ['stranger.json'] and any('stranger.json' in n for n in d['notes'])


def test_a_job_with_a_model_outside_the_allowed_list_is_marked_and_comma_separated_and_repeated_jobs_files_both_work(tmp_path):
    c = Case(tmp_path / 'c').full()
    j1 = tmp_path / 'j1.json'
    j2 = tmp_path / 'j2.json'
    mk = [{'id': f'{r}-{n}', 'role': r, 'model': 'sonnet', 'folder': 'x', 'prompt': 'x', 'answer': f'/a/{r}-{n}.json'} for r in ('ad', 'mk', 'tg') for n in (1, 2)]
    rest = [{'id': f'r1-{n}', 'role': 'r1', 'model': 'opus', 'folder': 'x', 'prompt': 'x', 'answer': f'/a/r1-{n}.json'} for n in (1, 2)]
    j1.write_text(json.dumps(mk), encoding='utf-8')
    j2.write_text(json.dumps(rest), encoding='utf-8')
    for args in (['--jobs', f'{j1},{j2}'], ['--jobs', j1, '--jobs', j2]):
        rc, d, text = c.decide_with(None, *args)
        assert d['judges_unlisted'] == ['r1-1.json', 'r1-2.json'] and any('opus' in n for n in d['notes']), (args, text)


def test_without_a_jobs_file_the_model_is_not_recorded_and_the_output_says_so(tmp_path):
    rc, d, text = Case(tmp_path / 'c').full().decide_with()
    assert d['judges'] == [] and d['judges_recorded'] is False


# ================================================================ H. lookup --find and cut sources

BIG = ('前置き。' * 8000) + 'ここに 保証 の 条件 が 書いてある。' + ('後書き。' * 100)


def test_lookup_find_searches_the_full_uncapped_source_whitespace_insensitively_with_context(tmp_path):
    rc, out, err = lookup(tmp_path, 'docs/big.md', {'docs/big.md': BIG}, find='保証の条件が書いてある')
    assert rc == 0 and '保証 の 条件 が 書いてある' in out and '前置き' in out and '後書き' in out and '無い' not in out, out + err
    rc, out, err = lookup(tmp_path, 'docs/big.md', {'docs/big.md': BIG}, find='この文はどこにも無い')
    assert rc == 0 and '無い（全文' in out and f'{len(BIG.encode("utf-8"))} バイト' in out, out + err


def test_plain_lookup_still_cuts_at_the_cap_and_find_sees_what_the_cut_hid(tmp_path):
    rc, out, err = lookup(tmp_path, 'docs/big.md', {'docs/big.md': BIG})
    assert rc == 0 and 'バイトで切った' in out and '保証' not in out


def test_find_keeps_the_refusal_rules_of_lookup(tmp_path):
    rc, out, err = lookup(tmp_path, 'ux/build/x.md', {'ux/build/x.md': 'SECRET'}, find='SECRET')
    assert rc == 2 and 'SECRET' not in out


def test_find_works_inside_a_fragment_source(tmp_path):
    rc, out, err = lookup(tmp_path, 'docs/g.md#費用の条件', {'docs/g.md': MD_DOC}, find='COST-BODY')
    assert rc == 0 and 'COST-BODY' in out
    rc, out, err = lookup(tmp_path, 'docs/g.md#費用の条件', {'docs/g.md': MD_DOC}, find='BETA-BODY')
    assert '無い（全文' in out


def test_a_large_source_in_a_handout_is_not_cut_and_says_where_it_continues(tmp_path):
    # round 7: the judges' copy used to be cut at the cap (and said so); it is now split into parts that hold all of it
    c = Case(tmp_path / 'c')
    (c.repo / 'docs' / 'evidence.md').write_text(BIG, encoding='utf-8')
    rc, so, se = node(KIT, 'handout', c.page, c.pack, c.handout, '--repo', c.repo)
    assert rc == 0
    text = (c.handout / 'sources' / 'p-001.txt').read_text(encoding='utf-8')
    assert 'バイトで切った' not in text and 'p-001.2.txt' in text and '全部を読む' in text
    assert '保証 の 条件' in ''.join(p.read_text(encoding='utf-8') for p in (c.handout / 'sources').glob('p-001*.txt'))


# ================================================================ I. settings consistency and docs

def test_every_judge_but_the_verifier_is_a_policy_role_and_every_prompt_and_input_exists():
    judges = JUDGES['judges']
    assert set(judges) - {'vf'} == set(POLICY['roles'])
    assert 'vf' in judges and 'vf' not in POLICY['roles']
    known_gets = {'images', 'nonce', 'page', 'sources', 'types', 'target', 'rubric', 'criteria', 'candidates'}
    for role, j in judges.items():
        assert j['model'] in JUDGES['allowed_models'] and isinstance(j['runs'], int) and j['runs'] >= 1 and j['persona'].strip()
        assert (SKILL / 'assets' / j['prompt']).is_file(), role
        assert set(j['gets']) <= known_gets, role
    assert (SKILL / 'assets' / 'judge-prompts' / '_common.md').is_file()
    assert set(JUDGES['allowed_models']) == {'sonnet', 'haiku'}
    for role in POLICY['roles']:
        assert judges[role]['runs'] >= POLICY['min_scorings_per_role'], role
    assert (SKILL / 'references' / 'finding-criteria.md').is_file() and '確かめ役' in (SKILL / 'references' / 'finding-criteria.md').read_text(encoding='utf-8')


def test_every_placeholder_in_the_prompts_is_one_the_kit_fills():
    known = {'persona', 'folder', 'answer_path', 'role', 'common', 'detail_instruction', 'build_note', 'prior_findings', 'slice_note'}
    for p in (SKILL / 'assets' / 'judge-prompts').glob('*.md'):
        assert set(re.findall(r'\{\{(\w+)\}\}', p.read_text(encoding='utf-8'))) <= known, p.name


def test_docs_describe_the_new_commands_and_the_persuade_playbook_allows_several_refs():
    judging = (SKILL / 'references' / 'judging.md').read_text(encoding='utf-8')
    kit = (SKILL / 'references' / 'judging-kit.md').read_text(encoding='utf-8')
    persuade = (SKILL / 'playbooks' / 'persuade.md').read_text(encoding='utf-8')
    outline_check = (SKILL / 'references' / 'outline-check.md').read_text(encoding='utf-8')
    for needle in ('審査員の設定', 'assets/judges.json', 'judging_kit.mjs brief', 'candidates', 'finding-criteria.md', '`vf`', '--verify', '--jobs'):
        assert needle in judging, needle
    for needle in ('brief', 'candidates', '--verify', '--jobs', '--find', 'unverified', 'refuted_findings', 'unresolved_findings', 'advisories', 'judges_unlisted', '#', 'どのモデルで実際に動いたかは確かめられない'):
        assert needle in kit, needle
    assert '1 つの `data-proof` の引き先は 1 つ' not in persuade and '空白' in persuade and 'brief' in persuade and 'candidates' in persuade
    assert '空白' in outline_check


def test_no_local_path_or_user_name_in_the_new_files():
    import getpass
    names = {n for n in (getpass.getuser(), Path.home().name, os.environ.get('USER', '')) if len(n) >= 4}
    banned = re.compile('|'.join(['/'.join(['', 'Users', '']), '/'.join(['', 'home', '']), '/'.join(['', 'private', '']), r'[\w.+-]+@[\w-]+\.[\w.]+', *map(re.escape, sorted(names))]), re.I)
    files = ['assets/judges.json', 'references/finding-criteria.md', 'references/judging.md', 'references/judging-kit.md', 'playbooks/persuade.md', 'references/outline-check.md',
             'scripts/judging_kit.mjs', 'scripts/judging_lib.mjs', 'assets/judging-policy.json', 'assets/judge-output.schema.json',
             *[f'assets/judge-prompts/{p.name}' for p in (SKILL / 'assets' / 'judge-prompts').glob('*.md')]]
    for f in files:
        assert not banned.search((SKILL / f).read_text(encoding='utf-8')), f


# ================================================================ below-standard: two scorings at or under the line make a counted finding
# 実物で見つけた見逃し：オーナーが出さないと言ったページで、審査員は低い点を付けたのに所見が 0 件だった。

def low_run(tmp_path, first, second, name='low'):
    run = Run(tmp_path / name)
    for r in ('mk', 'mk', 'tg', 'tg', 'r1', 'r1'):
        run.judge(r)
    run.judge('ad', scores=first); run.judge('ad', scores=second)
    return run.decide()


def test_an_item_two_scorings_put_at_or_under_the_line_is_a_confirmed_finding(tmp_path):
    line = POLICY['below_standard']['items']['A1']
    rc, d, text = low_run(tmp_path, [line, 4, 4, 4, 4, 4], [line - 1, 4, 4, 4, 4, 4])
    assert d['verdict'] == 'not-ready' and rc == 1
    f = d['confirmed_findings'][0]
    assert f['kind'] == 'below-standard' and f['item'] == 'A1' and f['role'] == 'ad' and f['basis'] == ['two-scorings']
    assert sorted(f['scores']) == [line - 1, line] and len(f['reported_by']) == 2 and len(f['evidence']) == 2


def test_one_low_scoring_alone_is_not_confirmed_and_a_score_above_the_line_never_counts(tmp_path):
    line = POLICY['below_standard']['items']['A1']
    rc, d, text = low_run(tmp_path, [line, 4, 4, 4, 4, 4], [line + 1, 4, 4, 4, 4, 4])
    assert d['verdict'] == 'ready' and [f['item'] for f in d['unconfirmed_findings']] == ['A1']
    rc, d, text = low_run(tmp_path, [line + 1] * 6, [line + 1] * 6, name='ok')
    assert d['verdict'] == 'ready' and not d['confirmed_findings'] and not d['unconfirmed_findings']


def test_a_void_scoring_does_not_count_toward_below_standard(tmp_path):
    line = POLICY['below_standard']['items']['A1']
    run = Run(tmp_path / 'run')
    for r in ('mk', 'mk', 'tg', 'tg', 'r1', 'r1'):
        run.judge(r)
    run.judge('ad', scores=[line, 4, 4, 4, 4, 4]); run.judge('ad')
    run.judge('ad', scores=[line, 4, 4, 4, 4, 4], echo={'nonce': 'WRONG000', 'detail': 'x'})
    rc, d, text = run.decide()
    assert d['verdict'] == 'ready' and len(d['unconfirmed_findings']) == 1


def test_an_owner_rejected_reference_with_only_low_scores_calibrates(tmp_path):
    line = POLICY['below_standard']['items']['A1']
    rc, d, text = low_run(tmp_path, [line] * 6, [line] * 6)                                   # low on every item: only the gate item counts
    assert [(f['kind'], f['item']) for f in d['confirmed_findings']] == [('below-standard', 'A1')] and not d['unconfirmed_findings']


def test_every_gate_item_is_a_scored_item_and_its_line_is_inside_the_score_range():
    items = {i for r in POLICY['roles'].values() for i in r.get('items', [])}
    lo, hi = POLICY['score_range']
    for item, line in POLICY['below_standard']['items'].items():
        assert item in items and lo <= line < hi


def test_the_rubric_a_judge_reads_does_not_say_which_items_are_counted(tmp_path):
    c = Case(tmp_path / 'c')
    out = tmp_path / 'brief'
    assert brief(c, out)[0] == 0
    for job in ('ad-1', 'mk-1', 'tg-1'):
        text = ''.join(p.read_text(encoding='utf-8') for p in (out / job).glob('*.md'))
        assert 'below-standard' not in text and '水準に届かない' not in text
