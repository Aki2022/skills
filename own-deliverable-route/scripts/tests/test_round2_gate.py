"""Second-round holes in the gate (placeholder content only).

1  required runs that never ran: a ledger without receipts for the pre-build check, the static audit, the render measurement and the Jev text check
   says `unmeasured` (never pass), exit 3, and blocks judging.
4  the data section is omitted only when the outline's data facts are all "not applicable" with a reason; the third-party fact is asked first.
5  open decision facts (cost, operator or destination; or three or more in all) make the build a draft: the verdict reads draft.
6  a proof carries the population and conditions of its source (who, n, when, how) in the outline.
8  a web font the design names must be self-hosted in the build folder, or be a recorded deviation plus an owner question.
9  the proposal-core colour check says where the proposal's tokens live and who writes them.
"""
import json
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import (CHECK, FIXTURE_TYPES, MINI, REAL_TYPES, SCRIPTS, failed, lib_eval, make_design, mod_eval, node,  # noqa: F401
                                outline_yaml, pw_dir, run_check, work, CORE)
from test_outline_check import page_html as _page_html


def page_html(*args, **kwargs):
    """The gate type asks for proof scopes, so a page's `data-proof` marks must name the outline's proof (`proof-refs`): prf-1."""
    kwargs.setdefault('proof', 'data-proof="prf-1"')
    return _page_html(*args, **kwargs)

GATE = 'gatemini'
REQUIRED = ['pre-build', 'static-audit', 'render-measure', 'jev-text']
HARD = [n for n in REQUIRED if n != 'jev-text']      # jev-text is advisory (see test_jev_receipt.py): a missing one is `advisory_not_run`, not `unmeasured`


def facts_block(**kw):
    base = {'cost-after-trial': 'docs/a.md', 'duration': 'docs/b.md', 'operator': 'docs/c.md', 'action-destination': 'docs/d.md',
            'data': '対象外：個人情報を預からない', 'third-party-data': '対象外：他人の情報を扱わない', 'fonts': '対象外：システム書体'}
    base.update({k.replace('_', '-'): v for k, v in kw.items()})
    return 'facts:\n' + ''.join(f'  {k}: {v}\n' for k, v in base.items())


SCOPE = {'who': '大学の学生', 'n': '30', 'when': '2026-11', 'how': 'アンケート'}


def scope_block(ref='prf-1', **over):
    fields = dict(SCOPE, **over)
    return 'proof_scope:\n  - {' + ', '.join([f'ref: {ref}'] + [f'{k}: {v}' for k, v in fields.items() if v is not None]) + '}\n'


def gate_outline(facts=None, scope=True, sections='', proofs='[prf-1]'):
    return outline_yaml(type_=GATE, sections=sections, proofs=proofs, extra=(facts if facts is not None else facts_block()) + (scope_block() if scope is True else (scope or '')))


def pure(module, expr):
    return mod_eval(module, expr)


# ---------------------------------------------------------------- 4: the data section

OMIT_DATA = '  - omit: b-mid\n'
GATE_NEEDS = json.dumps({'b-mid': ['data', 'third-party-data']})


def omit_problems(ids, facts):
    return pure('gate_lib.mjs', f'M.omitNeedsProblems({GATE_NEEDS}, {json.dumps(ids)}, {json.dumps(facts)})')


def test_data_section_may_be_dropped_only_when_every_data_fact_is_not_applicable_with_a_reason():
    na = {'data': '対象外：何も集めない', 'third-party-data': '対象外：他人の情報を扱わない'}
    assert omit_problems(['a-top', 'c-more'], na) == []
    assert omit_problems(['a-top', 'b-mid', 'c-more'], {'data': '提案：何を集めるか', 'third-party-data': '提案：誰に知らせるか'}) == []  # section kept: nothing to say
    assert len(omit_problems(['a-top', 'c-more'], dict(na, **{'third-party-data': '提案：他人の健康状態を渡す。同意をどう取るか'}))) == 1
    assert len(omit_problems(['a-top', 'c-more'], dict(na, **{'third-party-data': 'docs/consent.md'}))) == 1       # grounded = it exists = section needed
    assert len(omit_problems(['a-top', 'c-more'], dict(na, data='docs/data.md'))) == 1
    assert len(omit_problems(['a-top', 'c-more'], {'data': '対象外：何も集めない'})) == 1                          # missing fact is not "not applicable"
    assert len(omit_problems(['a-top', 'c-more'], dict(na, data='対象外：'))) == 1                                  # a reason is required


def test_dropping_the_data_section_with_a_third_party_fact_goes_red_alone(pw_dir, work):
    html = page_html(order=['a-top', 'c-more', 'd-end'], buttons=['a-top', 'c-more', 'd-end'])
    outline = gate_outline(facts=facts_block(third_party_data='提案：他人の健康状態を渡す。その人の同意をどう取るか'), sections=OMIT_DATA)
    rc, d, out = run_check(pw_dir, work, html, outline=outline)
    assert rc == 1 and failed(d) == ['decision-facts'], out
    assert 'data' in d['checks']['decision-facts']['detail'] and 'third-party-data' in d['checks']['decision-facts']['detail']


def test_dropping_the_data_section_with_both_facts_not_applicable_is_green(pw_dir, work):
    html = page_html(order=['a-top', 'c-more', 'd-end'], buttons=['a-top', 'c-more', 'd-end'])
    rc, d, out = run_check(pw_dir, work, html, outline=gate_outline(sections=OMIT_DATA))
    assert rc == 0 and failed(d) == [], out


def test_the_third_party_question_is_asked_first(pw_dir, work):
    facts = facts_block(cost_after_trial='提案：無料のあとの月額は', third_party_data='提案：同意をどう取るか')
    rc, d, out = run_check(pw_dir, work, page_html(), outline=gate_outline(facts=facts))
    assert d['facts']['open_ids'][0] == 'third-party-data' and d['facts']['open_ids'][1:] == ['cost-after-trial']


# ---------------------------------------------------------------- 5: draft


def draft(facts):
    spec = json.dumps({'draftOpen': ['cost-after-trial', 'operator', 'action-destination'], 'draftTotal': 3})
    return pure('gate_lib.mjs', f'M.draftState({spec}, {json.dumps(facts)})')


GROUNDED = {'cost-after-trial': 'docs/a.md', 'duration': 'docs/b.md', 'operator': 'docs/c.md', 'action-destination': 'docs/d.md', 'data': 'docs/e.md'}


def test_draft_rules_pure_logic():
    assert draft(GROUNDED)['draft'] is False
    for core in ('cost-after-trial', 'operator', 'action-destination'):
        assert draft(dict(GROUNDED, **{core: '提案：質問'}))['draft'] is True, core
    assert draft(dict(GROUNDED, duration='提案：x', data='提案：y'))['draft'] is False              # two open, none of the core
    assert draft(dict(GROUNDED, duration='提案：x', data='提案：y', stop='提案：z'))['draft'] is True  # three in all
    assert draft({k: v for k, v in GROUNDED.items() if k != 'operator'})['draft'] is True          # a fact nobody stated counts as open
    none = pure('gate_lib.mjs', f'M.draftState({{draftOpen: [], draftTotal: null}}, {json.dumps({"x": "提案：y"})})')
    assert none['draft'] is False                                                                    # a type that states no threshold has no draft


def test_a_page_with_an_open_core_fact_is_a_draft_and_its_verdict_says_draft(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=gate_outline(facts=facts_block(operator='提案：運営者の連絡先は')))
    assert rc == 0, out                                              # the page checks themselves still pass
    assert d['build_status'] == 'draft' and d['verdict'] == 'draft' and d['judging'] == 'diagnosis-only'
    assert 'operator' in ' '.join(d['draft_reasons'])
    assert '結果: draft' in out and '合格' not in out.splitlines()[-1]


def test_a_page_with_every_fact_stated_is_final_and_passes(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=gate_outline())
    assert rc == 0 and d['build_status'] == 'final' and d['verdict'] == 'pass' and d['judging'] == 'allowed', out


# ---------------------------------------------------------------- 6: a proof carries its scope


def scope_problems(proofs, scopes, fields=('who', 'n', 'when', 'how')):
    return pure('gate_lib.mjs', f'M.proofScopeProblems({json.dumps(list(fields))}, {json.dumps(proofs)}, {json.dumps(scopes)})')


def test_proof_scope_pure_logic():
    ok = [dict(SCOPE, ref='prf-1')]
    assert scope_problems(['prf-1'], ok) == []
    assert len(scope_problems(['prf-1', 'prf-2'], ok)) == 1                                       # prf-2 has no scope at all
    assert len(scope_problems(['prf-1'], [dict(SCOPE, ref='prf-1', n='')])) == 1               # one field empty
    missing = scope_problems(['prf-1'], [{'ref': 'prf-1', 'who': '学生'}])                      # three fields missing, named in one line
    assert len(missing) == 1 and 'n・when・how' in missing[0]
    assert len(scope_problems(['prf-1'], [dict(SCOPE, ref='prf-1', how='<どう測ったか>')])) == 1  # template left as is
    assert scope_problems(['prf-1'], [], fields=()) == []                                         # a type that asks for nothing


def test_a_proof_without_its_scope_goes_red_alone(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=gate_outline(scope=False))
    assert rc == 1 and failed(d) == ['proof-scope'], out
    assert 'prf-1' in d['checks']['proof-scope']['detail']
    rc, d, out = run_check(pw_dir, work, page_html(), outline=gate_outline(scope=scope_block(n=None)))
    assert rc == 1 and failed(d) == ['proof-scope'] and 'n' in d['checks']['proof-scope']['detail'], out


def test_a_proof_with_its_scope_is_green(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=gate_outline())
    assert rc == 0 and d['checks']['proof-scope']['ok'] is True, out


def test_a_type_that_does_not_ask_for_a_scope_is_not_held_to_it(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html())
    assert 'proof-scope' not in d['checks']


# ---------------------------------------------------------------- 1: required runs and receipts

def receipts(path, runs, page_sha=None):
    # The command a real record keeps (its first three basenames); render-measure must come from measure_items.py.
    command = {'render-measure': 'python3 measure_items.py index.html', 'jev-text': 'node claim_gate.mjs page'}
    data = {'schema': 1, 'runs': {name: {'exit_code': code, 'command': command.get(name, 'x'), **({'page_sha256': page_sha} if page_sha else {})} for name, code in runs.items()}}
    Path(path).write_text(json.dumps(data), encoding='utf-8')
    return path


def gate(runs, page_sha='abc'):
    return pure('required_runs.mjs', f'M.gateOf({json.dumps(REQUIRED)}, {json.dumps(runs)}, {json.dumps(page_sha)})')


def run(code, sha='abc'):
    return {'exit_code': code, 'page_sha256': sha}


def test_gate_pure_logic():
    g = gate({'pre-build': run(0), 'static-audit': run(0), 'render-measure': run(0), 'jev-text': run(0)})
    assert g['status'] == 'passed' and g['unmeasured'] == [] and g['failed'] == []
    assert gate({'pre-build': run(1), 'static-audit': run(0), 'render-measure': run(0), 'jev-text': run(0)})['status'] == 'passed'      # L0 exit 1 = warnings, it ran
    none = gate({})
    assert none['status'] == 'unmeasured' and none['unmeasured'] == HARD and none['advisory_not_run'] == ['jev-text']
    could_not = gate({'pre-build': run(2), 'static-audit': run(0), 'render-measure': run(0), 'jev-text': run(0)})
    assert could_not['status'] == 'unmeasured' and could_not['unmeasured'] == ['pre-build']
    red = gate({'pre-build': run(0), 'static-audit': run(0), 'render-measure': run(1), 'jev-text': run(0)})
    assert red['status'] == 'failed' and red['failed'] == ['render-measure']
    stale = gate({'pre-build': run(0), 'static-audit': run(0, 'old'), 'render-measure': run(0), 'jev-text': run(0)})
    assert stale['status'] == 'unmeasured' and stale['unmeasured'] == ['static-audit']                              # measured an older page
    assert gate({'pre-build': {'exit_code': None}, 'static-audit': run(0), 'render-measure': run(0), 'jev-text': run(0)})['unmeasured'] == ['pre-build']


def test_recorder_runs_the_command_keeps_its_exit_code_and_writes_the_receipt(tmp_path):
    page = tmp_path / 'index.html'
    page.write_text('<p>x</p>', encoding='utf-8')
    rec = tmp_path / 'receipts.json'
    rc, out, err = node(SCRIPTS / 'required_runs.mjs', 'record', rec, 'static-audit', '--page', page, '--', sys.executable, '-c', 'import sys; sys.exit(1)')
    assert rc == 1, err
    data = json.loads(rec.read_text(encoding='utf-8'))
    assert data['runs']['static-audit']['exit_code'] == 1 and len(data['runs']['static-audit']['page_sha256']) == 64
    rc, out, err = node(SCRIPTS / 'required_runs.mjs', 'record', rec, 'static-audit', '--page', page, '--', sys.executable, '-c', 'pass')
    assert rc == 0 and json.loads(rec.read_text(encoding='utf-8'))['runs']['static-audit']['exit_code'] == 0   # the last run wins


def test_recorder_records_a_command_that_cannot_start_as_could_not_run(tmp_path):
    rec = tmp_path / 'receipts.json'
    rc, out, err = node(SCRIPTS / 'required_runs.mjs', 'record', rec, 'pre-build', '--', str(tmp_path / 'no-such-command'))
    assert rc == 2
    assert json.loads(rec.read_text(encoding='utf-8'))['runs']['pre-build']['exit_code'] == 2


def run_gated(pw, work, tmp_path, html, rec=None, outline=None, extra=()):
    design = make_design(tmp_path / 'repo', record=True)
    ex = ['--repo', design, *extra] + (['--receipts', rec] if rec else [])
    return run_check(pw, work, html, outline=outline, extra=ex)


def test_a_design_repo_without_receipts_is_unmeasured_never_pass(pw_dir, work, tmp_path):
    rc, d, out = run_gated(pw_dir, work, tmp_path, page_html())
    assert rc == 3, out                                          # nothing failed; the required runs just are not there
    assert d['machine_gate']['status'] == 'unmeasured' and d['machine_gate']['unmeasured'] == HARD and d['machine_gate']['advisory_not_run'] == ['jev-text']
    assert d['verdict'] == 'unmeasured' and d['judging'] == 'blocked' and d['ok'] is False
    assert 'unmeasured' in out and 'pre-build' in out and 'render-measure' in out and 'static-audit' in out


def test_receipts_for_every_required_run_make_the_gate_pass(pw_dir, work, tmp_path):
    html = page_html()
    (work / 'index.html').write_text(html, encoding='utf-8')
    import hashlib
    sha = hashlib.sha256(html.encode('utf-8')).hexdigest()
    rec = receipts(tmp_path / 'r.json', {'pre-build': 0, 'static-audit': 0, 'render-measure': 0, 'jev-text': 0}, page_sha=sha)
    rc, d, out = run_gated(pw_dir, work, tmp_path, html, rec=rec)
    assert rc == 0 and d['machine_gate']['status'] == 'passed' and d['verdict'] == 'pass', out


def test_one_required_run_missing_is_unmeasured_and_names_it(pw_dir, work, tmp_path):
    html = page_html()
    import hashlib
    sha = hashlib.sha256(html.encode('utf-8')).hexdigest()
    rec = receipts(tmp_path / 'r.json', {'pre-build': 2, 'static-audit': 0, 'render-measure': 0, 'jev-text': 0}, page_sha=sha)   # L0 stopped: interpreter not found
    rc, d, out = run_gated(pw_dir, work, tmp_path, html, rec=rec)
    assert rc == 3 and d['machine_gate']['unmeasured'] == ['pre-build'] and d['judging'] == 'blocked', out


def test_a_red_required_run_fails_the_gate(pw_dir, work, tmp_path):
    html = page_html()
    import hashlib
    sha = hashlib.sha256(html.encode('utf-8')).hexdigest()
    rec = receipts(tmp_path / 'r.json', {'pre-build': 0, 'static-audit': 0, 'render-measure': 1, 'jev-text': 0}, page_sha=sha)
    rc, d, out = run_gated(pw_dir, work, tmp_path, html, rec=rec)
    assert rc == 1 and failed(d) == ['required-runs'] and d['machine_gate']['failed'] == ['render-measure'], out


def test_a_repo_without_a_design_layer_requires_nothing_and_says_so(pw_dir, work, tmp_path):
    (tmp_path / 'bare').mkdir()
    rc, d, out = run_check(pw_dir, work, page_html(css='body{margin:0}'), extra=('--repo', tmp_path / 'bare'))
    assert d['machine_gate']['status'] == 'not_required' and rc == 0, out


# ---------------------------------------------------------------- 8: fonts

def write_env(design, families, local=()):
    env = {'schema_version': 1, 'fonts': [{'path': p, 'url_path': '/' + Path(p).name, 'family': f, 'sha256': '0' * 64} for f, p in local],
           'remote_fonts': {'origins': ['https://fonts.example'], 'families': [f for f in families if f not in [x for x, _ in local]], 'files': {}}}
    (design / 'ux' / 'design' / 'render-environment.json').write_text(json.dumps(env), encoding='utf-8')


FACE = '@font-face{font-family:"Brand Sans";src:url("fonts/brand.woff2") format("woff2")}'


def font_page(face=FACE):
    return page_html(css=f'{face}\n' + 'body{font-family:"Brand Sans",sans-serif}')


def test_a_hosted_only_font_with_no_local_file_and_no_recorded_deviation_goes_red_alone(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', record=True)
    write_env(design, ['Brand Sans'])
    rc, d, out = run_check(pw_dir, work, page_html(), outline=gate_outline(), extra=('--repo', design, '--receipts', receipts(tmp_path / 'r.json', {n: 0 for n in REQUIRED})))
    assert 'fonts' in failed(d) and 'Brand Sans' in d['checks']['fonts']['detail'], out


def test_a_hosted_only_font_recorded_as_a_deviation_and_an_owner_question_passes_and_is_listed(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', record=True)
    write_env(design, ['Brand Sans'])
    outline = gate_outline(facts=facts_block(fonts='提案：デザインの書体 Brand Sans は外部ホスト指定。自前の配布ファイルをどこに置くか'))
    (work / 'index.html').write_text(page_html(), encoding='utf-8')
    rc, d, out = run_check(pw_dir, work, page_html(), outline=outline, extra=('--repo', design))
    assert 'fonts' not in failed(d), out
    assert d['fonts']['deviations'] == ['Brand Sans'] and 'fonts' in d['facts']['open_ids']


def test_a_font_with_a_local_file_in_the_repo_must_be_copied_into_the_build_folder(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', record=True)
    (design / 'assets').mkdir()
    (design / 'assets' / 'brand.woff2').write_bytes(b'wOF2' + b'\0' * 20)
    write_env(design, ['Brand Sans'], local=[('Brand Sans', 'assets/brand.woff2')])
    rc, d, out = run_check(pw_dir, work, page_html(), outline=gate_outline(), extra=('--repo', design))
    assert 'fonts' in failed(d) and 'assets/brand.woff2' in d['checks']['fonts']['detail'], out        # tells where to copy it from
    (work / 'fonts').mkdir()
    (work / 'fonts' / 'brand.woff2').write_bytes(b'wOF2' + b'\0' * 20)
    rc, d, out = run_check(pw_dir, work, font_page(), outline=gate_outline(), extra=('--repo', design))
    assert 'fonts' not in failed(d), out
    assert d['fonts']['self_hosted'] == ['Brand Sans']


def test_the_face_may_use_another_family_name_when_the_file_is_the_design_s_file(pw_dir, work, tmp_path):
    # the design's environment names the real font family; the page's @font-face may call it something else
    design = make_design(tmp_path / 'repo', record=True)
    (design / 'assets').mkdir()
    data = b'wOF2' + b'\x01' * 20
    (design / 'assets' / 'brand.woff2').write_bytes(data)
    write_env(design, ['Brand Sans Thin'], local=[('Brand Sans Thin', 'assets/brand.woff2')])
    (work / 'fonts').mkdir()
    (work / 'fonts' / 'copy.woff2').write_bytes(data)
    face = '@font-face{font-family:"Brand";src:url("fonts/copy.woff2") format("woff2")}'
    rc, d, out = run_check(pw_dir, work, font_page(face), outline=gate_outline(), extra=('--repo', design))
    assert 'fonts' not in failed(d), out
    (work / 'fonts' / 'copy.woff2').write_bytes(b'wOF2' + b'\x02' * 20)          # a different file under the same name is not the design's font
    rc, d, out = run_check(pw_dir, work, font_page(face), outline=gate_outline(), extra=('--repo', design))
    assert 'fonts' in failed(d), out


def test_a_face_that_points_at_a_file_that_is_not_there_still_goes_red(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', record=True)
    (design / 'assets').mkdir()
    (design / 'assets' / 'brand.woff2').write_bytes(b'wOF2')
    write_env(design, ['Brand Sans'], local=[('Brand Sans', 'assets/brand.woff2')])
    rc, d, out = run_check(pw_dir, work, font_page(), outline=gate_outline(), extra=('--repo', design))     # fonts/brand.woff2 was never copied
    assert 'fonts' in failed(d), out


def test_a_design_without_web_fonts_passes_the_fonts_check(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', record=True)
    rc, d, out = run_check(pw_dir, work, page_html(), outline=gate_outline(), extra=('--repo', design))
    assert 'fonts' not in failed(d) and d['fonts']['required'] == [], out


# ---------------------------------------------------------------- 9: the proposal's tokens


def test_colour_source_error_says_where_a_proposals_tokens_live_and_who_writes_them(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', proposal=True)                                    # a proposal, no token file beside it
    css = 'body{margin:0} :root{--c-invented:#7a3b9c}'
    rc, d, out = run_check(pw_dir, work, page_html(css=css), extra=('--repo', design))
    assert 'colour-source' in failed(d), out
    detail = d['checks']['colour-source']['detail']
    assert 'proposals/brand-core.tokens.json' in detail and 'own-design-author' in detail and 'ページ側で作らない' in detail


def test_the_hint_is_not_shown_when_the_repo_has_no_proposal(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', record=True)
    css = 'body{margin:0} :root{--c-invented:#7a3b9c}'
    rc, d, out = run_check(pw_dir, work, page_html(css=css), extra=('--repo', design))
    assert 'proposals/brand-core.tokens.json' not in d['checks']['colour-source']['detail']


# ---------------------------------------------------------------- 4/5/6/8: the real lp type states them


def test_the_real_lp_type_states_the_thresholds_and_the_new_facts():
    t = lib_eval(f'L.loadTypeSections("lp", {json.dumps(str(REAL_TYPES))})')
    assert {'third-party-data', 'fonts'} <= set(t['facts'])
    assert t['omitNeeds'] == {'data': ['data', 'third-party-data']}
    assert set(t['draftOpen']) == {'cost-after-trial', 'operator', 'action-destination'} and t['draftTotal'] == 3
    assert t['askFirst'] == ['third-party-data'] and t['proofScope'] == ['who', 'n', 'when', 'how']
    lp = (REAL_TYPES / 'lp.md').read_text(encoding='utf-8')
    assert all(f'`{g}`' in lp for g in t['facts'])
