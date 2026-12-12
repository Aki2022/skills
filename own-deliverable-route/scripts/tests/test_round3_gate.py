"""Third-round holes in the gate (placeholder content only).

3   a fact that cites a repository location must resolve to a path that exists (`decision-facts`): any non-empty string used to
    count as grounded.
4   a proof is either a measurement (who, n, when, how) or a decision/definition (who decided, when, where it is recorded); a
    page's `data-proof` mark must name a ref the outline holds (`proof-refs`).
7   the colours a proposal uses resolve from the repository's tokens or the proposal's own token file; the ledger says which.
8   the ledger and the result line state the shipment (`ship`) apart from the build status: `final` is never read as ready.
"""
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import (REAL_TYPES, ROOT_CSS, failed, lib_eval, make_design, outline_yaml, page_html, pw_dir, run_check, work)  # noqa: F401
from test_round2_gate import GATE, facts_block, gate_outline, pure, receipts, scope_block


def state(raw, repo=None):
    opts = json.dumps({'repoDir': str(repo)}) if repo else 'undefined'
    return pure('gate_lib.mjs', f'M.factState({json.dumps(raw)}, {opts})')


def check_with_repo(pw, work, tmp_path, html, outline, files=(), **design):
    repo = make_design(tmp_path / 'repo', record=design.pop('record', True), **design)
    for name in files:
        path = repo / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text('x', encoding='utf-8')
    return run_check(pw, work, html, outline=outline, extra=('--repo', repo)), repo


# ---------------------------------------------------------------- 3: a fact's reference must resolve

def test_fact_state_resolves_repository_references_only_when_a_repo_is_given(tmp_path):
    (tmp_path / 'docs').mkdir()
    (tmp_path / 'docs' / 'a.md').write_text('x', encoding='utf-8')
    assert state('repo:docs/a.md', tmp_path) == 'grounded'
    assert state('docs/a.md', tmp_path) == 'grounded'                               # a bare path is a path, as in the placement check
    assert state('repo:docs/none.md', tmp_path) == 'unresolved'
    assert state('docs/none.md', tmp_path) == 'unresolved'
    assert state('公式サイトに書いてある', tmp_path) == 'unresolved'                  # prose is not a reference
    assert state('prf-0001', tmp_path) == 'grounded'                                # a positioning id: the placement check resolves it
    assert state('https://example.org/terms', tmp_path) == 'grounded'              # an external URL is never fetched
    assert state('http://example.org/terms', tmp_path) == 'unresolved'              # only https is a URL
    assert state('提案：質問', tmp_path) == 'open' and state('対象外：理由', tmp_path) == 'na'
    assert state('', tmp_path) == 'missing' and state('<根拠>', tmp_path) == 'missing'
    assert state('docs/none.md') == 'grounded' and state('公式サイトに書いてある') == 'grounded'   # no repo given: unchanged


@pytest.mark.parametrize('ref', ['/etc/hosts', '~/x', '../outside.md', 'docs/../../outside.md', 'docs\\a.md', 'repo:'])
def test_fact_references_that_leave_the_repository_do_not_resolve(tmp_path, ref):
    (tmp_path.parent / 'outside.md').write_text('x', encoding='utf-8')
    assert state(ref, tmp_path) == 'unresolved'


def test_a_symlink_that_leaves_the_repository_does_not_resolve(tmp_path):
    repo = tmp_path / 'repo'
    repo.mkdir()
    (tmp_path / 'outside.md').write_text('x', encoding='utf-8')
    (repo / 'link.md').symlink_to(tmp_path / 'outside.md')
    assert state('link.md', repo) == 'unresolved'


def test_a_fact_pointing_at_a_file_that_is_not_there_goes_red_alone(pw_dir, work, tmp_path):
    outline = gate_outline(facts=facts_block(operator='repo:docs/operator.md', cost_after_trial='https://example.org/a',
                                             duration='https://example.org/b', action_destination='https://example.org/d'))
    (rc, d, out), repo = check_with_repo(pw_dir, work, tmp_path, page_html(), outline)
    assert 'decision-facts' in failed(d), out
    assert 'operator' in d['checks']['decision-facts']['detail'] and 'docs/operator.md' in d['checks']['decision-facts']['detail']
    # the same fact once the file exists: that check is green
    (repo / 'docs').mkdir()
    (repo / 'docs' / 'operator.md').write_text('x', encoding='utf-8')
    rc, d, out = run_check(pw_dir, work, page_html(), outline=outline, extra=('--repo', repo))
    assert 'decision-facts' not in failed(d), out


def test_an_unresolvable_destination_is_not_a_grounded_destination(pw_dir, work, tmp_path):
    promise = '<p>申し込みフォームが開きます</p>'
    html = page_html(section_extra={'a-top': promise})
    outline = gate_outline(facts=facts_block(action_destination='repo:docs/none.md'))
    (rc, d, out), _ = check_with_repo(pw_dir, work, tmp_path, html, outline)
    assert 'decision-facts' in failed(d), out


# ---------------------------------------------------------------- 4: a proof is a measurement or a decision

def scope_problems(fields, proofs, scopes):
    return pure('gate_lib.mjs', f'M.proofScopeProblems({json.dumps(fields)}, {json.dumps(proofs)}, {json.dumps(scopes)})')


KINDS = {'measurement': ['who', 'n', 'when', 'how'], 'decision': ['who', 'when', 'where']}
MEASURED = {'ref': 'prf-1', 'who': '学生', 'n': '30', 'when': '2026-11', 'how': 'アンケート'}
DECIDED = {'ref': 'prf-2', 'kind': 'decision', 'who': '運営責任者', 'when': '2026-11-02', 'where': 'docs/decisions/001.md'}


def test_proof_scope_pure_logic_by_kind():
    assert scope_problems(KINDS, ['prf-1', 'prf-2'], [MEASURED, DECIDED]) == []
    assert scope_problems(KINDS, ['prf-1'], [dict(MEASURED, kind='measurement')]) == []             # explicit measurement is the same
    bad = scope_problems(KINDS, ['prf-2'], [{k: v for k, v in DECIDED.items() if k != 'where'}])    # a decision with no place it is recorded
    assert len(bad) == 1 and 'where' in bad[0]
    assert len(scope_problems(KINDS, ['prf-2'], [dict(DECIDED, who='')])) == 1
    assert len(scope_problems(KINDS, ['prf-2'], [dict(DECIDED, kind='opinion')])) == 1               # an unknown kind is refused
    assert len(scope_problems(KINDS, ['prf-1'], [{'ref': 'prf-1', 'who': '学生', 'when': '2026-11', 'where': 'x'}])) == 1   # no kind = measurement: n and how missing
    assert len(scope_problems(['who', 'n', 'when', 'how'], ['prf-2'], [DECIDED])) == 1               # a type with no decision kind refuses it
    assert scope_problems({}, ['prf-1'], []) == [] and scope_problems([], ['prf-1'], []) == []


def scope_yaml(*entries):
    lines = []
    for e in entries:
        lines.append('  - {' + ', '.join(f'{k}: {v}' for k, v in e.items()) + '}')
    return 'proof_scope:\n' + '\n'.join(lines) + '\n'


GATE_FACTS = facts_block()


def with_scope(*entries, proofs='[prf-1, prf-2]'):
    return outline_yaml(type_=GATE, proofs=proofs, extra=GATE_FACTS + scope_yaml(*entries))


def page_with_proofs(*marks):
    body = ''.join(f'<p data-proof="{m}">文</p>' for m in marks)
    return page_html(proof='data-proof="prf-1"', section_extra={'a-top': body})


def test_a_decision_with_who_when_where_is_green_and_a_missing_place_goes_red_alone(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(proof='data-proof="prf-1"'), outline=with_scope(MEASURED, DECIDED))
    assert rc == 0 and failed(d) == [], out
    no_place = {k: v for k, v in DECIDED.items() if k != 'where'}
    rc, d, out = run_check(pw_dir, work, page_html(proof='data-proof="prf-1"'), outline=with_scope(MEASURED, no_place))
    assert rc == 1 and failed(d) == ['proof-scope'] and 'where' in d['checks']['proof-scope']['detail'], out


def test_a_measurement_still_needs_who_n_when_how(pw_dir, work):
    cut = {k: v for k, v in MEASURED.items() if k != 'n'}
    rc, d, out = run_check(pw_dir, work, page_html(proof='data-proof="prf-1"'), outline=with_scope(cut, DECIDED))
    assert rc == 1 and failed(d) == ['proof-scope'] and 'n' in d['checks']['proof-scope']['detail'], out


def test_a_mark_that_names_a_ref_the_outline_does_not_hold_goes_red_alone(pw_dir, work):
    html = page_with_proofs('prf-1', 'prf-9')
    rc, d, out = run_check(pw_dir, work, html, outline=with_scope(MEASURED, DECIDED))
    assert rc == 1 and failed(d) == ['proof-refs'] and 'prf-9' in d['checks']['proof-refs']['detail'], out


def test_marks_that_name_the_outline_s_proofs_or_fact_sources_are_green(pw_dir, work):
    facts = facts_block(operator='https://example.org/operator', cost_after_trial='https://example.org/c')
    outline = outline_yaml(type_=GATE, proofs='[prf-1, prf-2]', extra=facts + scope_yaml(MEASURED, DECIDED))
    html = page_with_proofs('prf-1', 'prf-2', 'https://example.org/operator')
    rc, d, out = run_check(pw_dir, work, html, outline=outline)
    assert rc == 0 and failed(d) == [], out


def test_a_type_without_a_proof_scope_does_not_tie_marks_to_the_outline(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=outline_yaml())      # the mini type: marks are free
    assert rc == 0 and 'proof-refs' not in d['checks'], out


def test_the_real_lp_type_states_both_kinds():
    t = lib_eval(f'L.loadTypeSections("lp", {json.dumps(str(REAL_TYPES))})')
    assert t['proofScope'] == ['who', 'n', 'when', 'how'] and t['proofScopeDecision'] == ['who', 'when', 'where']
    text = (REAL_TYPES / 'lp.md').read_text(encoding='utf-8')
    assert 'kind: decision' in text and 'proof-refs' in (REAL_TYPES.parent / 'outline-check.md').read_text(encoding='utf-8')


# ---------------------------------------------------------------- 7: where a proposal's colours come from

PROPOSAL_COLOUR = {'color': {'$type': 'color', 'leaf': {'$value': '#7a3b9c'}}}
LEAF_CSS = ROOT_CSS.replace('--c-main:#123456', '--c-main:#123456;--c-leaf:#7a3b9c')


def run_design(pw, work, html, design):
    path = work / 'receipts.json'
    path.write_text(json.dumps({'schema': 1, 'runs': {n: {'exit_code': 0} for n in ('pre-build', 'static-audit', 'render-measure', 'jev-text')}}), encoding='utf-8')
    return run_check(pw, work, html, extra=('--repo', design, '--receipts', path))


def test_a_proposal_colour_that_is_already_a_repo_token_resolves_from_the_repo_and_the_ledger_says_so(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', proposal=True)                                       # no proposals/brand-core.tokens.json
    rc, d, out = run_design(pw_dir, work, page_html(), design)
    assert rc == 0 and failed(d) == [], out
    places = d['brand_core']['colour_places']
    assert places['repo_tokens'] >= 1 and places['core_tokens_file'] == 0 and places['unresolved'] == 0
    assert d['brand_core']['source'] == 'proposal' and d['brand_core']['proposal_tokens_file'] is False


def test_a_proposal_colour_in_the_proposals_own_token_file_resolves_from_there_and_the_ledger_says_so(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', proposal=True, proposal_tokens=PROPOSAL_COLOUR)
    rc, d, out = run_design(pw_dir, work, page_html(css=LEAF_CSS), design)
    assert rc == 0 and failed(d) == [], out
    places = d['brand_core']['colour_places']
    assert places['core_tokens_file'] == 1 and places['repo_tokens'] >= 1 and d['brand_core']['proposal_tokens_file'] is True


def test_a_colour_in_neither_place_names_both_places(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', proposal=True)
    rc, d, out = run_design(pw_dir, work, page_html(css=LEAF_CSS), design)
    assert rc == 1 and failed(d) == ['colour-source'], out
    detail = d['checks']['colour-source']['detail']
    assert 'ux/design/tokens' in detail and 'proposals/brand-core.tokens.json' in detail and 'ページ側で作らない' in detail
    assert d['brand_core']['colour_places']['unresolved'] == 1


# ---------------------------------------------------------------- 8: the shipment state

def ship(blockers, verdict='pass'):
    return pure('gate_lib.mjs', f'M.shipState({json.dumps(blockers)}, {json.dumps(verdict)})')


ZERO = {'sample': 0, 'proposal': 0, 'core': 0, 'dead_action': 0, 'ungrounded_promise': 0, 'open_facts': 0}


def test_ship_state_pure_logic():
    assert ship(ZERO)['line'] == 'ship: ready' and ship(ZERO)['state'] == 'ready'
    got = ship(dict(ZERO, core=1, proposal=2, sample=1, open_facts=1))
    assert got['state'] == 'blocked' and got['line'] == 'ship: blocked (unapproved core 1, proposals 2, samples 1, open facts 1)'
    assert ship(dict(ZERO, dead_action=2, ungrounded_promise=1))['line'] == 'ship: blocked (dead actions 2, ungrounded promises 1)'
    assert ship(ZERO, 'fail')['line'] == 'ship: blocked (verdict fail)'                            # a failing build is not ready either
    assert ship(dict(ZERO, sample=1), 'draft')['line'] == 'ship: blocked (samples 1, verdict draft)'


def test_a_final_build_with_blockers_says_blocked_in_the_ledger_and_the_result(pw_dir, work, tmp_path):
    html = page_html(section_extra={'b-mid': '<p data-sample="true">見本</p><p data-proposal="true">提案</p>'})
    design = make_design(tmp_path / 'repo', proposal=True)
    rc, d, out = run_design(pw_dir, work, html, design)
    assert rc == 0 and d['build_status'] == 'final', out                                           # "final" ...
    assert d['ship']['state'] == 'blocked' and d['ship']['line'] == 'ship: blocked (unapproved core 1, proposals 1, samples 1, repo checks unchecked)'
    assert out.splitlines()[-1] == d['ship']['line'], out                                          # ... and the last line says it is not shippable


def test_a_clean_build_says_ready(pw_dir, work, tmp_path):
    design = make_design(tmp_path / 'repo', record=True)
    # ready needs the repo's own checks tied to the tree about to be committed: a real git repo, a declaration, and a real run of repo_checks.mjs
    from test_repo_checks import DECL_REL, decl, git, run_cli
    (design / DECL_REL).parent.mkdir(parents=True, exist_ok=True)
    (design / DECL_REL).write_text(decl(none='the design fixture has no CI'), encoding='utf-8')
    git(design, 'init', '-q')
    git(design, 'add', '-A')
    git(design, 'commit', '-q', '-m', 'init')
    rec = work / 'receipts.json'
    rec.write_text(json.dumps({'schema': 1, 'runs': {n: {'exit_code': 0} for n in ('pre-build', 'static-audit', 'render-measure', 'jev-text')}}), encoding='utf-8')
    ctx = work / 'ctx.json'
    ctx.write_text('[]', encoding='utf-8')                                                          # no required status checks: affirmed, not skipped
    assert run_cli(design, rec, '--contexts', ctx)[0] == 0
    rc, d, out = run_check(pw_dir, work, page_html(), extra=('--repo', design, '--receipts', rec))
    assert rc == 0 and d['ship'] == {'state': 'ready', 'line': 'ship: ready', 'items': [], 'notes': []}, out
    assert out.splitlines()[-1] == 'ship: ready'
