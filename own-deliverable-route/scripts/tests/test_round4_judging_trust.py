"""judging_kit.mjs, round 4: the verdict rests on evidenced findings, not on score lines.

Observed (three rounds, seven pages, generic description):
- one judge gave the same advisory total to five of seven different pages ("3 with two 2s" lands just under the 70% line);
- the owner accepted a page that every score line rejected; the judges' real value was four sentences that claimed more than their source;
- the kit could not diagnose a failed ledger, summed one finding twice, had a weak identity echo, missed unloaded fonts,
  put identity.json in the visual judge's folder and gave no way to hand out the HTML or look up a proof mark's source.

All fixtures are invented and generic. Browser tests skip with a reason when Playwright is missing; the rest never need one.
"""
import hashlib
import json
import os
import re
import statistics
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, SKILL, node, mod_eval, page_html, pw_dir, work, MINI  # noqa: F401

KIT = SCRIPTS / 'judging_kit.mjs'
POLICY = json.loads((SKILL / 'assets' / 'judging-policy.json').read_text(encoding='utf-8')) if (SKILL / 'assets' / 'judging-policy.json').exists() else {}
ROLES = ('ad', 'mk', 'tg', 'r1')
ITEMS = {'ad': [f'A{i}' for i in range(1, 7)], 'mk': [f'M{i}' for i in range(1, 10)], 'tg': [f'T{i}' for i in range(1, 8)]}
SECTIONS = ['hero', 'problem', 'proof']
PAGE_TEXT = '仮の見出し 小さな店の在庫確認が早くなります。 導入した店舗では確認時間が半分以下になりました。 無料で試せます。 見本 画面の例です。 申し込む'
OVERCLAIM_QUOTE = '導入した店舗では確認時間が半分以下になりました'
SOURCE_TEXT = '2 店舗で 1 か月試した。確認時間は平均 40% 短くなった。対象は小規模の雑貨店に限る。'
SOURCE_QUOTE = '確認時間は平均 40% 短くなった'


# ---------------------------------------------------------------- fixture builders (no browser)


def vf_echo(vf, nonce):
    """The echo a verifier writes: its nonce, and the sha256 of its prompt.md (candidates records it in jobs.json; a verifier reads it off the file)."""
    jobs = json.loads((Path(vf) / 'jobs.json').read_text(encoding='utf-8')) if (Path(vf) / 'jobs.json').exists() else []
    return {'nonce': nonce, **({'prompt_sha256': jobs[0]['prompt_sha256']} if jobs and jobs[0].get('prompt_sha256') else {})}


class Run:
    """One judging run on disk: base/pack (coordinator files) and base/judging (judge files), plus a tiny repo."""

    def __init__(self, base, mode='allowed', state_label=None, repo=None):
        self.base = Path(base)
        self.pack = self.base / 'pack'
        self.dir = self.base / 'judging'
        self.pack.mkdir(parents=True, exist_ok=True)
        self.dir.mkdir(parents=True, exist_ok=True)
        self.repo = Path(repo) if repo else self.base / 'repo'
        (self.repo / 'docs').mkdir(parents=True, exist_ok=True)
        (self.repo / 'docs' / 'evidence.md').write_text(SOURCE_TEXT, encoding='utf-8')
        self.headings = ['仮の見出し', '困りごと', '証拠']
        self.key = {r: {'nonce': f'{r.upper()}7K2M9Q'[:8].ljust(8, 'X'), 'detail_index': i + 1, 'detail': self.headings[i % 3]} for i, r in enumerate(ROLES)}
        ident = {'void': False, 'page': 'index.html', 'title': '仮', 'h1': '仮の見出し', 'content_sha256': hashlib.sha256(b'page').hexdigest(),
                 'sections': SECTIONS, 'images': ['pc-01.png', 'pc-02.png', 'sp-01.png'], 'mode': mode,
                 'slice': {'height_px': 1500, 'overlap_px': 150, 'code_band_px': 40},
                 'heading_marks': {'gutter_px': 48, 'images': {'pc-01.png': [{'n': 1, 'y': 10}, {'n': 2, 'y': 600}], 'pc-02.png': [{'n': 3, 'y': 300}, {'n': 4, 'y': 900}],
                                                               'sp-01.png': [{'n': 1, 'y': 10}, {'n': 2, 'y': 900}, {'n': 3, 'y': 1300}, {'n': 4, 'y': 1400}]}}}   # round 8: numbered marks beside the headings
        self.marks = ident['heading_marks']
        if state_label:
            ident['state_label'] = state_label
        (self.pack / 'identity.json').write_text(json.dumps(ident), encoding='utf-8')
        self.image_codes = {n: f'C{i}Q{i}' for i, n in enumerate(ident['images'], 2)}       # round 7: a code drawn into each image
        (self.pack / 'echo-key.json').write_text(json.dumps({'roles': self.key, 'images': self.image_codes}), encoding='utf-8')
        (self.pack / 'page-text.txt').write_text(PAGE_TEXT, encoding='utf-8')
        (self.pack / 'proof-map.json').write_text(json.dumps({'proofs': {'p-001': {'source': 'docs/evidence.md', 'kind': 'repo-path'}, 'p-002': {'source': 'https://example.invalid/study', 'kind': 'https'}}}), encoding='utf-8')
        self.n = {}
        self.expected = []                                                                    # round 9: the roster of replies the run expects (brief writes it for real)

    def expect(self, role, fname):
        """Register one expected reply in base/roster.json (the file brief writes next to the answers folder). Every judge() call registers its own file,
        so a fixture's roster is exactly the replies it writes; a test that wants a reply missing deletes the file afterwards."""
        slot = 1 + sum(1 for e in self.expected if e['role'] == role)
        self.expected.append({'id': f'{role}-{slot}', 'role': role, 'slot': slot, 'file': fname})
        (self.base / 'roster.json').write_text(json.dumps({'schema': 1, 'expected': self.expected}), encoding='utf-8')

    def judge(self, role, scores=None, findings=(), sections=None, echo=None, extra=None, name=None, items=None):
        """Write one judge file. scores: a list of ints (one per item, in order) or None for all 4s."""
        self.n[role] = self.n.get(role, 0) + 1
        doc = {'role': role, 'echo': echo if echo is not None else {'nonce': self.key[role]['nonce'], 'detail': self.key[role]['detail'], 'images': dict(self.image_codes)}, 'findings': list(findings)}
        if role == 'r1':
            doc['sections'] = sections if sections is not None else [{'id': s, 'verdict': 'clear', 'note': ''} for s in SECTIONS]
        else:
            ids = items or ITEMS[role]
            vals = scores if scores is not None else [4] * len(ids)
            doc['scores'] = [score(i, v) for i, v in zip(ids, vals)]
        doc.update(extra or {})
        fname = name or f'{role}-{self.n[role]}.json'
        (self.dir / fname).write_text(json.dumps(doc, ensure_ascii=False), encoding='utf-8')
        self.expect(role, fname)
        return doc

    def full(self, pattern=None, findings_by_role=None, **kw):
        """Two scorings for each of the four roles. pattern: role -> list of ints."""
        for role in ROLES:
            for _ in range(2):
                self.judge(role, scores=(pattern or {}).get(role), findings=(findings_by_role or {}).get(role, ()), **kw)
        return self

    def verified(self, out=None, ruling='upheld'):
        """Round 5: a finding is confirmed only after a verifier tried to refute it. Run the real `handout` and `candidates` commands on a tiny
        page, then answer every candidate with `ruling` the way a verifier would (an overclaim cites the judge's own source quote). Returns the verifier dir."""
        page = self.base / 'page-src.html'
        page.write_bytes(b'<p data-proof="docs/evidence.md">page</p>')                       # a tiny page whose one mark makes the handout copy the evidence source
        ident = json.loads((self.pack / 'identity.json').read_text(encoding='utf-8'))
        ident['content_sha256'] = hashlib.sha256(page.read_bytes()).hexdigest()
        (self.pack / 'identity.json').write_text(json.dumps(ident), encoding='utf-8')
        proofs = (self.pack / 'proof-map.json').read_text(encoding='utf-8')
        key = json.loads((self.pack / 'echo-key.json').read_text(encoding='utf-8'))
        key['roles'].setdefault('vf', {'nonce': 'VF7K2M9Q'})
        (self.pack / 'echo-key.json').write_text(json.dumps(key), encoding='utf-8')
        (self.pack / 'nonce').mkdir(exist_ok=True)
        (self.pack / 'nonce' / 'vf.png').write_bytes(b'x')
        handout = self.base / 'handout'
        rc, so, se = node(KIT, 'handout', page, self.pack, handout, '--repo', self.repo)
        assert rc == 0, so + se
        (self.pack / 'proof-map.json').write_text(proofs, encoding='utf-8')                  # handout rewrote it from the tiny page (one mark)
        vf = Path(out) if out else self.base / 'vf'
        rc, so, se = node(KIT, 'candidates', self.dir, '--pack', self.pack, '--out', vf, '--handout', handout, '--repo', self.repo)
        assert rc == 0, so + se
        cands = json.loads((vf / 'vf-1' / 'candidates.json').read_text(encoding='utf-8'))['candidates']
        rulings = [dict({'id': c['id'], 'ruling': ruling, 'rule': 'stronger', 'reason': 'x'}, **({'source_quote': c['source_quote']} if c['source_quote'] else {})) for c in cands]
        (vf / 'answers').mkdir(parents=True, exist_ok=True)
        (vf / 'answers' / 'vf-1.json').write_text(json.dumps({'role': 'vf', 'echo': vf_echo(vf, key['roles']['vf']['nonce']), 'rulings': rulings}, ensure_ascii=False), encoding='utf-8')
        return vf

    def decide(self, *extra, check=None):
        rc, out, err = node(KIT, 'decide', self.dir, '--pack', self.pack, '--repo', self.repo, *extra)
        try:
            data = json.loads(out)
        except ValueError:
            data = None
        return rc, data, out + err


def score(item, value, **kw):
    d = {'item': item, 'score': value, 'reason': f'{item} の根拠'}
    if value == 3:
        d['missing_for_4'] = f'{item} で 4 に足りないもの'
    if value <= 2:
        d['evidence'] = f'{item} の根拠の場所'
    d.update(kw)
    return d


def overclaim(**kw):
    f = {'kind': 'overclaim', 'quote': OVERCLAIM_QUOTE, 'source': 'p-001', 'source_quote': SOURCE_QUOTE, 'note': '元は 2 店舗・平均 40% 短縮。ページは「半分以下」と言う'}
    f.update(kw)
    return f


THREE_WITH_TWO_2S = {'ad': [3, 3, 3, 3, 2, 2], 'mk': [3, 3, 3, 3, 3, 3, 3, 2, 2], 'tg': [3, 3, 3, 3, 3, 2, 2]}   # the observed profile (T7 was added 2026-12-12: a 3 here): the low two stay two


def reference_set(path, entries):
    Path(path).write_text(json.dumps({'schema': 1, 'references': entries}, ensure_ascii=False), encoding='utf-8')
    return path


def entry(id_, judgement, **kw):
    e = {'id': id_, 'page': f'ux/judging/references/{id_}.html', 'judgement': judgement, 'owner_words': '公開してよい' if judgement == 'acceptable' else '出せない', 'judged_on': '2026-12-05'}
    e.update(kw)
    return e


def calibrate(tmp_path, set_path, *, repo=None):
    out = tmp_path / 'calibration.json'
    args = ['calibrate', set_path, tmp_path / 'cal', '--out', out]
    if repo:
        args += ['--repo', repo]
    rc, so, err = node(KIT, *args)
    return rc, (json.loads(out.read_text(encoding='utf-8')) if out.exists() else None), so + err


def cal_ref(tmp_path, id_, **run_kw):
    r = Run(tmp_path / 'cal' / id_, **run_kw)
    return r


# ================================================================ 1. the verdict rests on findings, not on score lines

def test_scenario_i_an_owner_accepted_page_with_3s_and_two_2s_and_no_findings_is_ready_and_calibrated(tmp_path):
    ref = cal_ref(tmp_path, 'ref-a').full(THREE_WITH_TWO_2S)
    sets = reference_set(tmp_path / 'set.json', [entry('ref-a', 'acceptable')])
    rc, cal, text = calibrate(tmp_path, sets)
    assert rc == 0 and cal['state'] == 'calibrated', text
    page = Run(tmp_path / 'run').full(THREE_WITH_TWO_2S)
    rc, d, text = page.decide('--calibration', tmp_path / 'calibration.json')
    assert rc == 0 and d['verdict'] == 'ready' and d['confirmed_findings'] == [], text
    assert d['calibration']['state'] == 'calibrated' and 'calibrated' in d['label']
    prof = d['roles']['mk']['profile']
    assert prof['total'] == 25 and prof['max'] == 36 and round(prof['percent'], 1) == 69.4      # the advisory profile is still reported
    assert prof['below_advisory'], 'under the advisory line is shown, not hidden'


def test_scenario_ii_the_same_page_with_one_claim_broader_than_its_source_is_not_ready_and_lists_quote_and_source(tmp_path):
    cal_ref(tmp_path, 'ref-a').full(THREE_WITH_TWO_2S)
    calibrate(tmp_path, reference_set(tmp_path / 'set.json', [entry('ref-a', 'acceptable')]))
    page = Run(tmp_path / 'run').full(THREE_WITH_TWO_2S, findings_by_role={'mk': [overclaim()]})
    rc, d, text = page.decide('--calibration', tmp_path / 'calibration.json', '--verify', page.verified())      # confirmed only after a verifier upheld it
    assert rc == 1 and d['verdict'] == 'not-ready', text
    [f] = d['confirmed_findings']
    assert f['kind'] == 'overclaim' and f['quote'] == OVERCLAIM_QUOTE and f['source'] == 'p-001' and f['source_quote'] == SOURCE_QUOTE
    assert f['basis'] == ['verified'] and sorted(f['reported_by']) == ['mk-1.json', 'mk-2.json']
    assert 'not ready' in d['label'] and OVERCLAIM_QUOTE[:10] in ' '.join(d['reasons'])


def test_high_scores_do_not_make_a_page_with_a_confirmed_finding_ready(tmp_path):
    run = Run(tmp_path / 'run').full(findings_by_role={'mk': [overclaim()]})                # every item 4
    rc, d, text = run.decide('--verify', run.verified())
    assert rc == 1 and d['verdict'] == 'not-ready', text


def test_low_scores_alone_do_not_decide_a_pass_or_a_fail(tmp_path):
    # ordinary items only: the gate items (policy below_standard.items: A1, M8) are covered in test_round5
    run = Run(tmp_path / 'run').full({'ad': [3] + [1] * 5, 'mk': [2] * 9, 'tg': [2] * 7})   # the advisory profile is poor; no evidenced finding
    rc, d, text = run.decide()
    assert d['verdict'] == 'ready' and rc == 0, text
    assert all(d['roles'][r]['profile']['below_advisory'] for r in ('ad', 'mk', 'tg'))


def test_a_judge_that_writes_its_own_verdict_or_totals_is_ignored_and_reported(tmp_path):
    run = Run(tmp_path / 'run').full(findings_by_role={'mk': [overclaim()]})
    run.judge('mk', findings=[overclaim()], extra={'verdict': 'pass', 'total_score': 99, 'total_max': 100, 'round': 7, 'must_fix': []}, name='mk-extra.json')
    rc, d, text = run.decide('--verify', run.verified())
    assert d['verdict'] == 'not-ready'
    assert set(d['roles']['mk']['ignored_fields']) >= {'verdict', 'total_score', 'total_max', 'round', 'must_fix'}


# ================================================================ 2. findings: evidence, dedup, confirmation

def test_one_report_with_a_quote_on_the_page_and_a_source_quote_in_the_source_is_only_a_candidate_until_a_verifier_upholds_it(tmp_path):
    run = Run(tmp_path / 'run')
    for r in ('ad', 'ad', 'tg', 'tg', 'r1', 'r1'):
        run.judge(r)
    run.judge('mk', findings=[overclaim()]); run.judge('mk')                                # one scoring of two reports it
    rc, d, text = run.decide()
    assert rc == 1 and d['verdict'] == 'unverified' and d['confirmed_findings'] == [] and d['counts']['candidates'] == 1, text      # round 5: the quote merely existing is not a confirmation
    rc, d, text = run.decide('--verify', run.verified())
    [f] = d['confirmed_findings']
    assert rc == 1 and f['basis'] == ['verified'] and f['reported_by'] == ['mk-1.json']


def test_findings_are_deduplicated_across_scorings_by_kind_and_quote(tmp_path):
    longer = OVERCLAIM_QUOTE + '。 無料で試せます'
    run = Run(tmp_path / 'run')
    run.judge('ad'); run.judge('ad')
    run.judge('mk', findings=[overclaim()]); run.judge('mk', findings=[overclaim(quote=longer)])
    run.judge('tg'); run.judge('tg'); run.judge('r1'); run.judge('r1')
    rc, d, text = run.decide('--verify', run.verified())
    assert len(d['confirmed_findings']) == 1 and sorted(d['confirmed_findings'][0]['reported_by']) == ['mk-1.json', 'mk-2.json']
    assert d['counts']['confirmed'] == 1


def test_the_same_finding_twice_in_one_scoring_counts_as_one_report(tmp_path):
    bad = overclaim(source_quote='この文は元に無い')                                          # source quote not in the source
    run = Run(tmp_path / 'run')
    for r in ('ad', 'ad', 'tg', 'tg', 'r1', 'r1'):
        run.judge(r)
    run.judge('mk', findings=[bad, bad]); run.judge('mk')
    rc, d, text = run.decide()
    assert d['confirmed_findings'] == [] and d['counts']['candidates'] == 1 and len(d['awaiting_verification_findings']) == 1 and d['verdict'] == 'unverified', text
    assert d['awaiting_verification_findings'][0]['reported_by'] == ['mk-1.json']                 # one report, however often it is written


def test_a_finding_reported_by_two_scorings_is_still_unconfirmed_until_verified_and_a_made_up_source_quote_stays_unresolved(tmp_path):
    weak = overclaim(source_quote='この文は元に無い')
    run = Run(tmp_path / 'run')
    for r in ('ad', 'ad', 'tg', 'tg', 'r1', 'r1'):
        run.judge(r)
    run.judge('mk', findings=[weak]); run.judge('mk', findings=[weak])
    rc, d, text = run.decide()
    assert d['verdict'] == 'unverified' and d['confirmed_findings'] == [], text                  # two scorings are no longer enough for a text finding
    rc, d, text = run.decide('--verify', run.verified())                                          # the verifier can only cite the judge's own quote, which is not in the source
    assert d['verdict'] == 'unverified' and d['confirmed_findings'] == [] and len(d['unresolved_findings']) == 1, text


def test_two_different_roles_reporting_the_same_kind_and_quote_confirm_it(tmp_path):
    f = {'kind': 'fabricated-sample', 'quote': '見本 画面の例です', 'note': '見本の注記はあるが数字が実在の顧客に見える'}
    run = Run(tmp_path / 'run')
    for r in ('ad', 'ad', 'r1', 'r1'):
        run.judge(r)
    run.judge('mk', findings=[dict(f, quote='見本 画面の例です 申し込む')]); run.judge('mk')
    run.judge('tg', findings=[f]); run.judge('tg')
    rc, d, text = run.decide('--verify', run.verified())
    assert d['verdict'] == 'not-ready' and len(d['confirmed_findings']) == 1 and len(d['confirmed_findings'][0]['reported_by']) == 2


def test_a_quote_that_is_not_on_the_page_is_rejected_and_reported_not_counted(tmp_path):
    run = Run(tmp_path / 'run').full(findings_by_role={'mk': [overclaim(quote='ページに無い文'), overclaim(quote='ページに無い文')]})
    rc, d, text = run.decide()
    assert d['verdict'] == 'ready' and d['confirmed_findings'] == [] and any('ページに無い' in r['reason'] for r in d['rejected_findings']), text


def test_an_unknown_proof_id_or_section_or_image_or_missing_locator_is_rejected(tmp_path):
    run = Run(tmp_path / 'run')
    for r in ('ad', 'tg', 'r1', 'r1', 'mk'):
        run.judge(r)
    run.judge('mk', findings=[overclaim(source='p-999'), {'kind': 'dead-action', 'note': '場所が無い'}])
    run.judge('tg', findings=[{'kind': 'unclear-section', 'section': 'nope', 'note': 'x'}])
    run.judge('ad', findings=[{'kind': 'visual-breakage', 'image': 'pc-99.png', 'note': 'x'}])
    rc, d, text = run.decide()
    reasons = ' '.join(r['reason'] for r in d['rejected_findings'])
    assert len(d['rejected_findings']) == 4 and 'p-999' in reasons and 'nope' in reasons and 'pc-99.png' in reasons and 'locator' in reasons, text
    assert d['verdict'] == 'ready'


def test_a_role_cannot_report_a_kind_it_cannot_evidence(tmp_path):
    run = Run(tmp_path / 'run')                                                              # ad sees images only: it cannot cite a source
    for r in ('tg', 'tg', 'r1', 'r1', 'mk', 'mk'):
        run.judge(r)
    run.judge('ad', findings=[overclaim()]); run.judge('ad', findings=[overclaim()])
    rc, d, text = run.decide()
    assert d['verdict'] == 'ready' and len(d['rejected_findings']) == 2 and 'ad' in d['rejected_findings'][0]['reason']


def test_visual_breakage_is_never_confirmed_by_one_report(tmp_path):
    f = {'kind': 'visual-breakage', 'image': 'pc-02.png', 'note': '見出しが画像に重なる'}
    run = Run(tmp_path / 'run')
    for r in ('tg', 'tg', 'r1', 'r1', 'mk', 'mk'):
        run.judge(r)
    run.judge('ad', findings=[f]); run.judge('ad')
    rc, d, text = run.decide()
    assert d['verdict'] == 'ready' and len(d['unconfirmed_findings']) == 1
    run.judge('ad', findings=[f])                                                            # a second report from another scoring
    rc, d, text = run.decide()
    assert d['verdict'] == 'not-ready' and d['confirmed_findings'][0]['basis'] == ['two-scorings']


def test_without_a_repo_the_source_cannot_be_checked_mechanically(tmp_path):
    run = Run(tmp_path / 'run').full(findings_by_role={'mk': [overclaim()]})
    rc, out, err = node(KIT, 'decide', run.dir, '--pack', run.pack, '--verify', run.verified())
    d = json.loads(out)
    assert d['verdict'] == 'not-ready' and d['confirmed_findings'][0]['basis'] == ['verified'] and 'repo' in ' '.join(d['notes'])      # the verifier's copy of the sources is used
    only_one = Run(tmp_path / 'run2')
    for r in ('ad', 'ad', 'tg', 'tg', 'r1', 'r1'):
        only_one.judge(r)
    only_one.judge('mk', findings=[overclaim()]); only_one.judge('mk')
    rc, out, err = node(KIT, 'decide', only_one.dir, '--pack', only_one.pack)
    d = json.loads(out)
    assert d['verdict'] == 'unverified' and 'repo' in ' '.join(d['notes'])


# ================================================================ 3. scale: explicit anchors, explained scores

def test_a_3_must_name_what_is_missing_for_4_and_a_2_or_lower_must_name_evidence(tmp_path):
    run = Run(tmp_path / 'run')
    for r in ('ad', 'ad', 'tg', 'tg', 'r1', 'r1', 'mk'):
        run.judge(r)
    doc = run.judge('mk', scores=[3, 4, 4, 4, 2, 4, 4, 4, 4])
    doc['scores'][0].pop('missing_for_4')
    doc['scores'][4].pop('evidence')
    (run.dir / 'mk-2.json').write_text(json.dumps(doc, ensure_ascii=False), encoding='utf-8')
    rc, d, text = run.decide()
    inv = d['roles']['mk']['invalid_scorings']
    assert inv and 'M1' in ' '.join(inv[0]['reasons']) and 'M5' in ' '.join(inv[0]['reasons']), text
    assert d['verdict'] == 'incomplete' and 'mk' in ' '.join(d['reasons'])


def test_a_zero_needs_a_finding_and_a_score_outside_0_to_4_or_an_unknown_or_missing_item_is_invalid(tmp_path):
    run = Run(tmp_path / 'run')
    for r in ('ad', 'ad', 'tg', 'tg', 'r1', 'r1', 'mk'):
        run.judge(r)
    run.judge('mk', scores=[0, 4, 4, 4, 4, 4, 4, 4, 4])
    rc, d, text = run.decide()
    assert 'finding' in ' '.join(d['roles']['mk']['invalid_scorings'][0]['reasons'])
    run2 = Run(tmp_path / 'run2')
    for r in ('ad', 'ad', 'tg', 'tg', 'r1', 'r1', 'mk'):
        run2.judge(r)
    doc = run2.judge('mk')
    doc['scores'][0]['score'] = 5; doc['scores'][1]['item'] = 'M99'; doc['scores'].pop()
    (run2.dir / 'mk-2.json').write_text(json.dumps(doc, ensure_ascii=False), encoding='utf-8')
    rc, d, text = run2.decide()
    why = ' '.join(d['roles']['mk']['invalid_scorings'][0]['reasons'])
    assert '0〜4' in why and 'M99' in why and 'M9' in why, text


def test_the_profile_uses_item_medians_so_the_total_and_the_lowest_item_agree(tmp_path):
    run = Run(tmp_path / 'run')
    for r in ('ad', 'ad', 'tg', 'tg', 'r1', 'r1'):
        run.judge(r)
    run.judge('mk', scores=[4, 4, 4, 4, 4, 4, 4, 4, 1])
    run.judge('mk', scores=[4, 4, 4, 4, 4, 4, 4, 4, 3])
    run.judge('mk', scores=[4, 4, 4, 4, 4, 4, 4, 4, 3])
    rc, d, text = run.decide()
    prof = d['roles']['mk']['profile']
    assert prof['items']['M9'] == 3 and prof['min_item'] == 3 and prof['total'] == 35         # not min over all scorings (1), not a sum over scorings
    assert prof['scorings'] == 3 and prof['spread'] == 2


def test_each_rubric_item_has_observable_anchors_for_0_1_2_3_and_4_and_policy_and_rubric_agree():
    text = (SKILL / 'references' / 'rubric.md').read_text(encoding='utf-8')
    rows = {}
    for line in text.splitlines():
        cells = [c.strip() for c in line.strip().strip('|').split('|')]
        if len(cells) == 7 and re.fullmatch(r'[AMT]\d', cells[0]):
            rows[cells[0]] = cells[2:]
    want = [i for r in ('ad', 'mk', 'tg') for i in POLICY['roles'][r]['items']]
    assert sorted(rows) == sorted(want) == sorted(sum(ITEMS.values(), []))
    for item, anchors in rows.items():
        assert all(len(a) >= 6 for a in anchors), f'{item}: an anchor is empty or a bare word'
        assert len(set(anchors)) == 5, f'{item}: two anchors say the same thing'


def test_one_rubric_one_source_of_truth_for_this_skill():
    for f in ('references/judging.md', 'references/practice.md', 'references/rubric.md'):
        assert 'marketing-rubric' not in (SKILL / f).read_text(encoding='utf-8'), f'{f} still points into the other skill\'s rubric'
    judging = (SKILL / 'references' / 'judging.md').read_text(encoding='utf-8')
    assert 'rubric.md' in judging
    rubric = (SKILL / 'references' / 'rubric.md').read_text(encoding='utf-8')
    assert '中央値' in rubric and ('合計' in rubric)                                           # states its own aggregation, so no other document's collides


# ================================================================ 4. the first-time reader (r1) on a web page: sections, two readings

def r1_sections(**verdicts):
    return [{'id': s, 'verdict': verdicts.get(s, 'clear'), 'note': 'x' if verdicts.get(s, 'clear') != 'clear' else ''} for s in SECTIONS]


def r1_run(tmp_path, first, second, name='run'):
    run = Run(tmp_path / name)
    for r in ('ad', 'ad', 'mk', 'mk', 'tg', 'tg'):
        run.judge(r)
    run.judge('r1', sections=first); run.judge('r1', sections=second)
    return run


def test_a_section_one_reading_cannot_follow_is_a_finding_even_if_the_other_reading_got_it(tmp_path):
    run = r1_run(tmp_path, r1_sections(problem='lost'), r1_sections())
    rc, d, text = run.decide('--verify', run.verified())
    assert rc == 1 and d['verdict'] == 'not-ready' and d['reader']['lost'] == ['problem']
    assert d['reader']['sections']['problem']['readings'] == ['lost', 'clear'] and d['reader']['sections']['problem']['split'] is True
    assert d['confirmed_findings'][0]['kind'] == 'unclear-section' and d['confirmed_findings'][0]['section'] == 'problem'


def test_snags_alone_are_advisory_and_both_readings_clear_is_ready(tmp_path):
    rc, d, text = r1_run(tmp_path, r1_sections(proof='snag'), r1_sections(proof='snag')).decide()
    assert d['verdict'] == 'ready' and d['reader']['snags'] == ['proof'] and d['reader']['lost'] == []


def test_a_reading_must_cover_every_section_of_the_page_and_use_known_ids(tmp_path):
    run = r1_run(tmp_path, r1_sections()[:2], r1_sections())
    rc, d, text = run.decide()
    assert d['verdict'] == 'incomplete' and 'proof' in ' '.join(d['reader']['invalid_scorings'][0]['reasons'])
    run = r1_run(tmp_path, r1_sections() + [{'id': 'ghost', 'verdict': 'lost', 'note': 'x'}], r1_sections(), name='run2')
    rc, d, text = run.decide()
    assert 'ghost' in ' '.join(d['reader']['invalid_scorings'][0]['reasons'])


def test_the_schema_has_sections_for_the_reader_and_no_ambiguous_fields():
    schema = json.loads((SKILL / 'assets' / 'judge-output.schema.json').read_text(encoding='utf-8'))
    text = json.dumps(schema)
    for gone in ('per_slide', 'total_max', 'total_score', 'must_fix', '"verdict": {"enum": ["pass'):
        assert gone not in text, gone
    props = schema['properties']
    assert {'role', 'echo', 'findings'} <= set(props) and 'sections' in props and 'scores' in props
    assert set(props['findings']['items']['properties']['kind']['enum']) == set(POLICY['kinds'])
    assert set(props['role']['enum']) == set(ROLES)


# ================================================================ 5. completeness and the integrity echo

def test_a_role_with_fewer_than_two_valid_scorings_is_incomplete_not_ready(tmp_path):
    run = Run(tmp_path / 'run')
    for r in ('ad', 'ad', 'mk', 'mk', 'tg', 'tg', 'r1'):
        run.judge(r)
    rc, d, text = run.decide()
    assert rc == 1 and d['verdict'] == 'incomplete' and 'r1' in ' '.join(d['reasons'])


def test_an_echo_that_copies_the_old_identity_line_or_another_roles_nonce_voids_that_scoring(tmp_path):
    run = Run(tmp_path / 'run').full()
    run.judge('ad', echo={'identity_line': '仮 | 仮の見出し | 0123456789ab'}, name='ad-copy.json')
    run.judge('tg', echo={'nonce': run.key['mk']['nonce'], 'detail': run.key['tg']['detail']}, name='tg-other.json')
    run.judge('mk', echo={'nonce': run.key['mk']['nonce'], 'detail': '見出しと関係のない文'}, name='mk-detail.json')
    rc, d, text = run.decide()
    void = {v['file'] for role in ('ad', 'tg', 'mk') for v in d['roles'][role]['void_scorings']}
    assert void == {'ad-copy.json', 'tg-other.json', 'mk-detail.json'}
    assert d['verdict'] == 'ready' and d['roles']['ad']['valid_scorings'] == 2                    # the two good scorings per role still stand


def test_findings_from_a_void_scoring_are_not_counted(tmp_path):
    run = Run(tmp_path / 'run').full()
    run.judge('mk', findings=[overclaim()], echo={'nonce': 'WRONG000', 'detail': 'x'}, name='mk-void.json')
    rc, d, text = run.decide()
    assert d['verdict'] == 'ready' and d['confirmed_findings'] == [] and d['unconfirmed_findings'] == []


def test_the_detail_is_compared_leniently_for_a_reading_from_an_image_but_the_nonce_exactly(tmp_path):
    run = Run(tmp_path / 'run').full()
    run.judge('tg', echo={'nonce': run.key['tg']['nonce'].lower(), 'detail': ' ' + run.key['tg']['detail'] + '。', 'images': run.image_codes}, name='tg-ok.json')   # case, spaces, a full stop
    run.judge('r1', echo={'nonce': run.key['r1']['nonce'][:-1] + 'Z', 'detail': run.key['r1']['detail'], 'images': run.image_codes}, name='r1-near.json')
    rc, d, text = run.decide()
    assert 'tg-ok.json' not in {v['file'] for v in d['roles']['tg']['void_scorings']}
    assert 'r1-near.json' in {v['file'] for v in d['reader']['void_scorings']}


def test_verify_lists_each_scoring_and_exits_1_when_any_echo_is_void(tmp_path):
    run = Run(tmp_path / 'run').full()
    rc, out, err = node(KIT, 'verify', run.pack, run.dir)
    assert rc == 0 and 'OK' in out + err
    run.judge('ad', echo={'nonce': 'NOPE0000', 'detail': 'x'}, name='ad-bad.json')
    rc, out, err = node(KIT, 'verify', run.pack, run.dir)
    assert rc == 1 and 'VOID ad-bad.json' in out + err


# ================================================================ 6. diagnosis: a blocked, failed or draft ledger without editing it

def test_a_diagnosis_run_says_exactly_which_state_it_was_and_is_never_ready(tmp_path):
    run = Run(tmp_path / 'run', mode='diagnosis-only', state_label='diagnosis-only (machine gate red: render-measure)').full(findings_by_role={'mk': [overclaim()]})
    rc, d, text = run.decide('--verify', run.verified())
    assert rc == 1 and d['verdict'] == 'diagnosis-only' and d['label'].startswith('diagnosis-only (machine gate red: render-measure)'), text
    assert d['would_be'] == 'not-ready' and d['reasons'] and 'render-measure' in ' '.join(d['reasons'])        # top-level reasons are filled
    assert d['diagnosis']['confirmed_findings'], 'the findings are still listed for the repair'
    clean = Run(tmp_path / 'run2', mode='diagnosis-only', state_label='diagnosis-only (draft)').full()
    rc, d, text = clean.decide()
    assert rc == 1 and d['verdict'] == 'diagnosis-only' and d['label'].startswith('diagnosis-only (draft)') and d['would_be'] == 'ready'


def test_decide_exits_non_zero_for_every_state_that_is_not_ready(tmp_path):
    ready = Run(tmp_path / 'a').full()
    assert ready.decide()[0] == 0
    not_ready = Run(tmp_path / 'b').full(findings_by_role={'mk': [overclaim()]})
    assert not_ready.decide()[0] == 1
    incomplete = Run(tmp_path / 'c')
    incomplete.judge('ad')
    assert incomplete.decide()[0] == 1
    rc, out, err = node(KIT, 'decide', tmp_path / 'nope', '--pack', ready.pack)
    assert rc == 2


def test_the_advisory_profile_is_compared_across_rounds_and_a_stalled_round_is_named(tmp_path):
    before = Run(tmp_path / 'a').full({'ad': [3] * 6}, findings_by_role={'mk': [overclaim()]})
    rc, d1, _ = before.decide('--out', tmp_path / 'd1.json', '--verify', before.verified())
    assert (tmp_path / 'd1.json').is_file()
    fixed = Run(tmp_path / 'b').full({'ad': [4] * 6})
    rc, d2, _ = fixed.decide('--prev', tmp_path / 'd1.json')
    vs = d2['vs_previous']
    assert (vs['confirmed_before'], vs['confirmed_now'], vs['resolved'], vs['new'], vs['remaining'], vs['stalled']) == (1, 0, 1, 0, 0, False)
    assert vs['role_percent_delta']['ad'] == 25.0
    same = Run(tmp_path / 'c').full(findings_by_role={'mk': [overclaim()]})
    rc, d3, _ = same.decide('--prev', tmp_path / 'd1.json', '--verify', same.verified())
    assert d3['vs_previous']['stalled'] is True and d3['vs_previous']['remaining'] == 1


# ================================================================ 7. calibration against the owner's judgement

def test_with_no_reference_set_the_result_line_says_uncalibrated_no_owner_reference(tmp_path):
    rc, cal, text = calibrate(tmp_path, tmp_path / 'absent-set.json')
    assert rc == 0 and cal['state'] == 'no-reference' and cal['label'] == 'uncalibrated: no owner reference'
    run = Run(tmp_path / 'run').full()
    rc, d, text = run.decide('--calibration', tmp_path / 'calibration.json')
    assert rc == 0 and d['verdict'] == 'ready' and 'uncalibrated: no owner reference' in d['label']
    rc, d, text = run.decide()                                                               # calibration never run
    assert 'uncalibrated: calibration not run' in d['label']


def test_an_owner_rejected_reference_that_comes_out_ready_voids_the_verdict(tmp_path):
    cal_ref(tmp_path, 'ref-bad').full()                                                      # judges found nothing wrong with a page the owner rejected
    rc, cal, text = calibrate(tmp_path, reference_set(tmp_path / 'set.json', [entry('ref-bad', 'not-acceptable')]))
    assert rc == 1 and cal['state'] == 'failed' and 'ref-bad' in ' '.join(cal['reasons']), text
    page = Run(tmp_path / 'run').full()
    rc, d, text = page.decide('--calibration', tmp_path / 'calibration.json')
    assert rc == 1 and d['verdict'] == 'void' and d['would_be'] == 'ready' and 'void' in d['label'] and 'uncalibrated' in d['label'], text


def test_an_owner_rejected_reference_that_comes_out_not_ready_is_calibrated(tmp_path):
    bad = cal_ref(tmp_path, 'ref-bad').full(findings_by_role={'mk': [overclaim()]})
    bad.verified(out=bad.base / 'verify')                                                    # the finding on the rejected page was verified
    rc, cal, text = calibrate(tmp_path, reference_set(tmp_path / 'set.json', [entry('ref-bad', 'not-acceptable')]))
    assert rc == 0 and cal['state'] == 'calibrated' and cal['coverage'] == 'rejected-only' and 'rejected-only' in cal['label'], text


def test_an_owner_accepted_reference_that_is_not_ready_for_a_reason_other_than_findings_fails_calibration(tmp_path):
    r = cal_ref(tmp_path, 'ref-a')
    for role in ('ad', 'mk', 'tg', 'r1'):
        r.judge(role)                                                                        # one scoring per role: incomplete, not an evidenced finding
    rc, cal, text = calibrate(tmp_path, reference_set(tmp_path / 'set.json', [entry('ref-a', 'acceptable')]))
    assert rc == 1 and cal['state'] == 'failed' and 'incomplete' in ' '.join(cal['reasons'])


def test_an_owner_accepted_reference_with_evidenced_findings_still_calibrates_and_the_findings_are_noted(tmp_path):
    acc = cal_ref(tmp_path, 'ref-a').full(findings_by_role={'mk': [overclaim()]})            # the owner accepted it after correcting such sentences
    acc.verified(out=acc.base / 'verify')
    rc, cal, text = calibrate(tmp_path, reference_set(tmp_path / 'set.json', [entry('ref-a', 'acceptable')]))
    assert rc == 0 and cal['state'] == 'calibrated' and cal['references'][0]['confirmed_findings'] == 1


def test_a_reference_that_was_never_judged_fails_calibration_and_both_sides_are_reported(tmp_path):
    cal_ref(tmp_path, 'ref-a').full()
    bad = cal_ref(tmp_path, 'ref-bad').full(findings_by_role={'mk': [overclaim()]})
    bad.verified(out=bad.base / 'verify')
    sets = reference_set(tmp_path / 'set.json', [entry('ref-a', 'acceptable'), entry('ref-bad', 'not-acceptable'), entry('ref-missing', 'acceptable')])
    rc, cal, text = calibrate(tmp_path, sets)
    assert rc == 1 and 'ref-missing' in ' '.join(cal['reasons']) and 'not judged' in ' '.join(cal['reasons'])
    sets = reference_set(tmp_path / 'set.json', [entry('ref-a', 'acceptable'), entry('ref-bad', 'not-acceptable')])
    rc, cal, text = calibrate(tmp_path, sets)
    assert rc == 0 and cal['coverage'] == 'both' and len(cal['references']) == 2


def test_a_calibration_made_with_another_rubric_is_stale_and_says_so(tmp_path):
    cal_ref(tmp_path, 'ref-a').full()
    calibrate(tmp_path, reference_set(tmp_path / 'set.json', [entry('ref-a', 'acceptable')]))
    cal = json.loads((tmp_path / 'calibration.json').read_text(encoding='utf-8'))
    cal['rubric_sha'] = '0' * 12
    (tmp_path / 'calibration.json').write_text(json.dumps(cal), encoding='utf-8')
    rc, d, text = Run(tmp_path / 'run').full().decide('--calibration', tmp_path / 'calibration.json')
    assert d['verdict'] == 'ready' and 'uncalibrated: rubric changed since calibration' in d['label']


def test_references_are_read_from_the_place_the_skill_defines_when_a_repo_is_given(tmp_path):
    repo = tmp_path / 'repo'
    (repo / 'ux' / 'judging').mkdir(parents=True)
    reference_set(repo / 'ux' / 'judging' / 'reference-set.json', [entry('ref-a', 'acceptable')])
    cal_ref(tmp_path, 'ref-a').full()
    rc, so, err = node(KIT, 'calibrate', '--repo', repo, tmp_path / 'cal', '--out', tmp_path / 'c.json')
    assert rc == 0 and json.loads((tmp_path / 'c.json').read_text(encoding='utf-8'))['state'] == 'calibrated', so + err


# ---- recording the owner's judgement: the AI records only what the owner said, when asked

def add(tmp_path, *args):
    return node(KIT, 'reference', 'add', tmp_path / 'set.json', *args)


def test_reference_add_records_the_owner_words_and_date_and_refuses_without_them(tmp_path):
    ok = ['--id', 'ref-a', '--page', 'ux/judging/references/ref-a.html', '--judgement', 'acceptable', '--owner-words', '4 文を直せば出してよい', '--judged-on', '2026-12-05']
    rc, out, err = add(tmp_path, *ok)
    assert rc == 0, out + err
    data = json.loads((tmp_path / 'set.json').read_text(encoding='utf-8'))
    assert data['references'][0]['owner_words'] == '4 文を直せば出してよい' and data['references'][0]['judged_on'] == '2026-12-05' and data['references'][0]['judgement'] == 'acceptable'
    assert 'ref-a' in out + err
    for drop in ('--owner-words', '--judged-on', '--judgement'):
        args = list(ok)
        args[1] = 'ref-z'
        i = args.index(drop)
        del args[i:i + 2]
        assert add(tmp_path, *args)[0] == 2, drop
    rc, out, err = add(tmp_path, *ok)
    assert rc == 2 and 'ref-a' in out + err                                                  # an id is recorded once; a changed mind is a new record
    bad = [a if a != '2026-12-05' else '12/05' for a in ok]
    bad[1] = 'ref-b'
    assert add(tmp_path, *bad)[0] == 2
    empty = [a if a != '4 文を直せば出してよい' else '  ' for a in ok]
    empty[1] = 'ref-c'
    assert add(tmp_path, *empty)[0] == 2
    wrong = [a if a != 'acceptable' else 'pass' for a in ok]
    wrong[1] = 'ref-d'
    assert add(tmp_path, *wrong)[0] == 2


# ================================================================ 8. hand-out of the HTML, and looking a source up

HANDOUT_PAGE = ('<!doctype html><html lang="ja"><head><meta charset="utf-8"><title>仮</title></head><body>'
                '<!-- build note: docs/secret-plan.md -->'
                '<section data-section="hero"><h1>仮の見出し</h1>'
                f'<p data-proof="repo:docs/evidence.md">{OVERCLAIM_QUOTE}。</p>'
                '<p data-proof="https://example.invalid/study">別の文。</p>'
                '<p data-proof="repo:docs/evidence.md">もう一つの文。</p>'
                '<p data-sample="true">見本です</p></section></body></html>')


def make_handout(tmp_path, html=HANDOUT_PAGE):
    run = Run(tmp_path / 'run')
    page = tmp_path / 'index.html'
    page.write_text(html, encoding='utf-8')
    ident = json.loads((run.pack / 'identity.json').read_text(encoding='utf-8'))
    ident['content_sha256'] = hashlib.sha256(html.encode('utf-8')).hexdigest()
    ident['h1'] = '仮の見出し'
    (run.pack / 'identity.json').write_text(json.dumps(ident), encoding='utf-8')
    out = tmp_path / 'handout'
    rc, so, err = node(KIT, 'handout', page, run.pack, out, '--repo', run.repo)
    return run, page, out, rc, so + err


def test_the_handout_strips_source_paths_keeps_marks_and_writes_a_proof_map(tmp_path):
    run, page, out, rc, text = make_handout(tmp_path)
    assert rc == 0, text
    html = (out / 'page' / 'index.html').read_text(encoding='utf-8')
    assert 'docs/evidence.md' not in html and 'docs/secret-plan.md' not in html and 'build note' not in html
    assert re.findall(r'data-proof="(p-\d{3})"', html) == ['p-001', 'p-002', 'p-001']       # one id per distinct source, in order of first use
    assert 'data-section="hero"' in html and 'data-sample="true"' in html and OVERCLAIM_QUOTE in html
    pm = json.loads((run.pack / 'proof-map.json').read_text(encoding='utf-8'))['proofs']
    assert pm['p-001']['source'] == 'docs/evidence.md' and pm['p-002']['source'] == 'https://example.invalid/study'
    assert not (out / 'page' / 'proof-map.json').exists() and not (out / 'page' / 'handout.json').exists()


def test_the_source_folder_for_the_fact_checking_role_holds_the_sources_by_proof_id(tmp_path):
    run, page, out, rc, text = make_handout(tmp_path)
    assert (out / 'sources' / 'p-001.txt').read_text(encoding='utf-8') == SOURCE_TEXT
    assert 'example.invalid' in (out / 'sources' / 'p-002.txt').read_text(encoding='utf-8')     # a URL is named, never fetched
    assert not any(p.name == 'index.html' for p in (out / 'sources').iterdir())


def test_verify_handout_accepts_the_real_one_and_refuses_a_leak_a_tamper_or_another_page(tmp_path):
    run, page, out, rc, text = make_handout(tmp_path)
    rc, so, err = node(KIT, 'verify-handout', run.pack, out / 'page' / 'index.html')
    assert rc == 0, so + err
    html = (out / 'page' / 'index.html').read_text(encoding='utf-8')
    leaked = out / 'leak.html'
    leaked.write_text(html.replace('もう一つの文。', 'もう一つの文。 <img alt="docs/evidence.md">'), encoding='utf-8')
    rc, so, err = node(KIT, 'verify-handout', run.pack, leaked)
    assert rc == 1 and 'docs/evidence.md' in so + err
    edited = out / 'edited.html'
    edited.write_text(html.replace('別の文', '書き換えた文'), encoding='utf-8')
    rc, so, err = node(KIT, 'verify-handout', run.pack, edited)
    assert rc == 1 and 'sha256' in so + err
    run2, page2, out2, rc2, text2 = make_handout(tmp_path / 'other', HANDOUT_PAGE.replace('仮', '別'))
    rc, so, err = node(KIT, 'verify-handout', run.pack, out2 / 'page' / 'index.html')
    assert rc == 1


def test_a_handout_of_a_page_that_is_not_the_one_in_the_identity_is_refused(tmp_path):
    run = Run(tmp_path / 'run')
    page = tmp_path / 'index.html'
    page.write_text(HANDOUT_PAGE, encoding='utf-8')                                          # identity.json still holds another sha
    rc, so, err = node(KIT, 'handout', page, run.pack, tmp_path / 'handout')
    assert rc == 2 and 'identity' in so + err and not (tmp_path / 'handout' / 'page' / 'index.html').exists()


def test_lookup_prints_a_source_by_proof_id_and_refuses_what_a_judge_must_not_read(tmp_path):
    run = Run(tmp_path / 'run')
    rc, so, err = node(KIT, 'lookup', run.pack, 'p-001', '--repo', run.repo)
    assert rc == 0 and SOURCE_TEXT in so
    rc, so, err = node(KIT, 'lookup', run.pack, 'p-002', '--repo', run.repo)
    assert rc == 0 and 'example.invalid' in so and 'not fetched' in so + err
    rc, so, err = node(KIT, 'lookup', run.pack, 'p-404', '--repo', run.repo)
    assert rc == 2
    (run.repo.parent / 'outside.md').write_text('秘密', encoding='utf-8')                 # a real file just above the repo: only the guards keep it unread
    forbidden = {'ux/build/page/inventory.md': 'build folder', 'ux/infoarch/directions/page.yaml': 'outline', '../outside.md': 'outside', '/etc/hosts': 'outside'}
    for rel, why in forbidden.items():
        p = run.repo / rel
        if not rel.startswith(('..', '/')):
            p.parent.mkdir(parents=True, exist_ok=True)
            p.write_text('秘密', encoding='utf-8')
        (run.pack / 'proof-map.json').write_text(json.dumps({'proofs': {'p-009': {'source': rel, 'kind': 'repo-path'}}}), encoding='utf-8')
        rc, so, err = node(KIT, 'lookup', run.pack, 'p-009', '--repo', run.repo)
        assert rc == 2 and '秘密' not in so, f'{rel} ({why}) must be refused'
    link = run.repo / 'docs' / 'link.md'
    outside = tmp_path / 'outside.md'
    outside.write_text('外', encoding='utf-8')
    link.symlink_to(outside)
    (run.pack / 'proof-map.json').write_text(json.dumps({'proofs': {'p-009': {'source': 'docs/link.md', 'kind': 'repo-path'}}}), encoding='utf-8')
    rc, so, err = node(KIT, 'lookup', run.pack, 'p-009', '--repo', run.repo)
    assert rc == 2 and '外' not in so


def test_lookup_resolves_a_positioning_id_to_its_entry(tmp_path):
    run = Run(tmp_path / 'run')
    pos = run.repo / 'ux' / 'positioning'
    pos.mkdir(parents=True)
    (pos / 'positioning.yaml').write_text('evidence:\n  - id: ev-0001\n    claim: 2 店舗で試した\n    n: 2\n  - id: ev-0002\n    claim: 別の証拠\n', encoding='utf-8')
    (run.pack / 'proof-map.json').write_text(json.dumps({'proofs': {'p-001': {'source': 'ev-0001', 'kind': 'id'}}}), encoding='utf-8')
    rc, so, err = node(KIT, 'lookup', run.pack, 'p-001', '--repo', run.repo)
    assert rc == 0 and '2 店舗で試した' in so and '別の証拠' not in so


# ================================================================ 9. the roles, what each receives, and the stale text

def test_the_roles_table_names_what_each_role_receives_and_which_repo_paths_it_may_read():
    doc = (SKILL / 'references' / 'judging.md').read_text(encoding='utf-8')
    for role in ROLES:
        row = next((l for l in doc.splitlines() if l.startswith(f'| `{role}`')), None)
        assert row, f'no table row for {role}'
        assert row.count('|') >= 7, f'the {role} row lacks the receives / repo / lookup columns'
    assert 'ux/build' in doc and 'ux/infoarch/directions' in doc
    assert set(POLICY['roles']) == set(ROLES)
    assert [p for p in POLICY['off_limits']] and all('entry' in p for p in POLICY['off_limits'])


def test_stale_text_about_the_number_of_judges_is_gone():
    for f in ('references/judging.md', 'playbooks/persuade.md', 'SKILL.md', 'references/practice.md'):
        text = (SKILL / f).read_text(encoding='utf-8')
        assert 'AI の審査員 3 つ' not in text and '審査員 3 人と初見' not in text and '3 人の平均' not in text, f
    assert '4 つの役' in (SKILL / 'references' / 'judging.md').read_text(encoding='utf-8')


def test_judging_md_states_the_verdict_rule_and_why_without_naming_a_product():
    doc = (SKILL / 'references' / 'judging.md').read_text(encoding='utf-8')
    for needle in ('所見', '参考値', '基準ページ', 'uncalibrated', '--diagnose'):
        assert needle in doc, needle
    assert 'ux/judging/reference-set.json' in doc


def test_no_local_path_or_user_name_in_the_files_this_change_touches():
    import getpass
    names = {n for n in (getpass.getuser(), Path.home().name, os.environ.get('USER', '')) if len(n) >= 4}   # the running user's name, never written in this file
    banned = re.compile('|'.join(['/'.join(['', 'Users', '']), '/'.join(['', 'home', '']), '/'.join(['', 'private', '']), r'[\w.+-]+@[\w-]+\.[\w.]+', *map(re.escape, sorted(names))]), re.I)
    for f in ('references/judging.md', 'references/rubric.md', 'references/judging-kit.md', 'assets/judging-policy.json', 'assets/judge-output.schema.json',
              'scripts/judging_kit.mjs', 'scripts/judging_lib.mjs'):
        p = SKILL / f
        assert p.exists(), f
        assert not banned.search(p.read_text(encoding='utf-8')), f


# ================================================================ 10. browser: the pack, the nonce images, diagnosis, fonts

TALL = '<div style="height:3200px;background:#ddd"></div>'


def render(pw, work, html, out=None, extra=()):
    (work / 'index.html').write_text(html, encoding='utf-8')
    out = out or work / 'pack'
    rc, so, se = node(KIT, 'render', pw, work / 'index.html', out, *extra)
    return rc, out, so + se


def test_the_visual_judges_folder_holds_images_only_and_the_coordinator_files_sit_beside_it(pw_dir, work):
    rc, out, text = render(pw_dir, work, page_html(body=TALL))
    assert rc == 0, text
    imgs = sorted(p.name for p in (out / 'images').iterdir())
    assert imgs and all(re.fullmatch(r'(pc|sp)-\d\d\.png', n) for n in imgs), imgs
    for coordinator_only in ('identity.json', 'echo-key.json', 'page-text.txt'):
        assert (out / coordinator_only).is_file() and not (out / 'images' / coordinator_only).exists()
    ident = json.loads((out / 'identity.json').read_text(encoding='utf-8'))
    assert ident['sections'] == MINI and sorted(ident['images']) == imgs


def test_each_role_gets_its_own_nonce_image_and_a_detail_only_the_material_shows(pw_dir, work):
    rc, out, text = render(pw_dir, work, page_html())
    assert rc == 0, text
    key = json.loads((out / 'echo-key.json').read_text(encoding='utf-8'))['roles']
    assert set(key) == set(ROLES) | {'vf'}                                                    # round 5: the verifier has a nonce too (and no heading)
    assert len({k['nonce'] for k in key.values()}) == 5 and all(len(k['nonce']) == 8 for k in key.values()) and 'detail' not in key['vf']
    for role in (*ROLES, 'vf'):
        png = (out / 'nonce' / f'{role}.png').read_bytes()
        assert png[:8] == b'\x89PNG\r\n\x1a\n' and len(png) > 500
    headings = [f'見出し {s}' for s in MINI]
    judges = {r: key[r] for r in ROLES}
    assert sorted(k['detail'] for k in judges.values()) == sorted(headings)                   # four headings, four roles, none shared
    assert all(headings[k['detail_index'] - 1] == k['detail'] for k in judges.values()) and judges['ad']['detail_index'] <= 3
    ident = (out / 'identity.json').read_text(encoding='utf-8')
    assert not any(k['nonce'] in ident for k in key.values()) and not any(k['nonce'] in (out / 'page-text.txt').read_text(encoding='utf-8') for k in key.values())


def test_a_declared_but_unused_font_face_with_a_missing_file_voids_the_render(pw_dir, work):
    css = '@font-face{font-family:"Spare";src:url("spare.woff2")} body{font-family:sans-serif}'      # no text uses it, so the browser never tries to load it
    rc, out, text = render(pw_dir, work, page_html(css=css))
    assert rc == 2 and 'VOID' in text and 'spare.woff2' in text


def test_a_blocked_ledger_refuses_without_the_flag_and_diagnoses_with_it(pw_dir, work):
    led = work / 'ledger.json'
    led.write_text(json.dumps({'judging': 'blocked', 'verdict': 'unmeasured', 'machine_gate': {'failed': [], 'unmeasured': ['render-measure']}}), encoding='utf-8')
    before = led.read_text(encoding='utf-8')
    rc, out, text = render(pw_dir, work, page_html(), extra=('--ledger', led))
    assert rc == 2 and '--diagnose' in text and 'render-measure' in text
    rc, out, text = render(pw_dir, work, page_html(), extra=('--ledger', led, '--diagnose'))
    assert rc == 0, text
    ident = json.loads((out / 'identity.json').read_text(encoding='utf-8'))
    assert ident['mode'] == 'diagnosis-only' and ident['state_label'] == 'diagnosis-only (machine gate red: render-measure)'
    assert led.read_text(encoding='utf-8') == before, 'the ledger is never edited'


@pytest.mark.parametrize('ledger,label', [
    ({'judging': 'blocked', 'verdict': 'fail', 'machine_gate': {'failed': ['static-audit'], 'unmeasured': []}}, 'diagnosis-only (machine gate red: static-audit)'),
    ({'judging': 'blocked', 'verdict': 'fail', 'machine_gate': {'failed': [], 'unmeasured': []}, 'checks': {'section-order': {'ok': False}, 'proof-marks': {'ok': True}}}, 'diagnosis-only (machine gate red: section-order)'),
    ({'judging': 'diagnosis-only', 'verdict': 'draft'}, 'diagnosis-only (draft)'),
    ({'judging': 'blocked', 'verdict': 'draft', 'machine_gate': {'failed': ['render-measure'], 'unmeasured': []}}, 'diagnosis-only (draft; machine gate red: render-measure)'),
])
def test_the_state_label_names_the_ledger_state(pw_dir, work, ledger, label):
    led = work / 'ledger.json'
    led.write_text(json.dumps(ledger), encoding='utf-8')
    rc, out, text = render(pw_dir, work, page_html(), extra=('--ledger', led, '--diagnose'))
    assert rc == 0, text
    assert json.loads((out / 'identity.json').read_text(encoding='utf-8'))['state_label'] == label


def test_an_allowed_ledger_renders_as_allowed_with_no_state_label(pw_dir, work):
    led = work / 'ledger.json'
    led.write_text(json.dumps({'judging': 'allowed', 'verdict': 'pass'}), encoding='utf-8')
    rc, out, text = render(pw_dir, work, page_html(), extra=('--ledger', led))
    ident = json.loads((out / 'identity.json').read_text(encoding='utf-8'))
    assert rc == 0 and ident['mode'] == 'allowed' and 'state_label' not in ident


# ================================================================ 11. the ledger says passed_with_warnings

def test_a_required_run_that_exited_with_warnings_is_listed_apart_from_clean_passes():
    runs = {'pre-build': {'exit_code': 1}, 'static-audit': {'exit_code': 0}, 'render-measure': {'exit_code': 0}}
    g = mod_eval('required_runs.mjs', f'M.gateOf(["pre-build","static-audit","render-measure"], {json.dumps(runs)}, "x")')
    assert g['status'] == 'passed' and g['passed'] == ['static-audit', 'render-measure'] and g['passed_with_warnings'] == ['pre-build']
    assert 'warning' in g['detail']['pre-build'] or '警告' in g['detail']['pre-build']
    clean = {k: {'exit_code': 0} for k in runs}
    g = mod_eval('required_runs.mjs', f'M.gateOf(["pre-build","static-audit","render-measure"], {json.dumps(clean)}, "x")')
    assert g['passed_with_warnings'] == [] and len(g['passed']) == 3


# ================================================================ 12. the whole road on a real render (no proxy: the pack decide reads is the pack render wrote)

def adopt_run(base, pack, repo):
    r = Run.__new__(Run)
    r.base, r.pack, r.dir, r.repo, r.n, r.expected = Path(base), Path(pack), Path(base) / 'judging', Path(repo), {}, []
    r.dir.mkdir(parents=True, exist_ok=True)
    key = json.loads((Path(pack) / 'echo-key.json').read_text(encoding='utf-8'))
    r.key, r.image_codes = key['roles'], key.get('images', {})
    return r


def real_road(pw_dir, work, findings):
    repo = work / 'repo'
    (repo / 'docs').mkdir(parents=True)
    (repo / 'docs' / 'evidence.md').write_text(SOURCE_TEXT, encoding='utf-8')
    html = page_html(proof='data-proof="repo:docs/evidence.md"')
    rc, pack, text = render(pw_dir, work, html)
    assert rc == 0, text
    rc, so, err = node(KIT, 'handout', work / 'index.html', pack, work / 'handout', '--repo', repo)
    assert rc == 0, so + err
    rc, so, err = node(KIT, 'verify-handout', pack, work / 'handout' / 'page' / 'index.html')
    assert rc == 0, so + err
    run = adopt_run(work, pack, repo)
    sections = [{'id': s, 'verdict': 'clear', 'note': ''} for s in MINI]
    for role in ROLES:
        for i in range(2):
            run.judge(role, sections=sections, findings=findings if role == 'mk' and i == 0 else ())
    rc, so, err = node(KIT, 'verify', pack, run.dir)
    assert rc == 0, so + err
    return run


def test_a_real_render_a_real_handout_and_judge_files_built_from_the_echo_key_decide_ready(pw_dir, work):
    run = real_road(pw_dir, work, [])
    rc, d, text = run.decide()
    assert rc == 0 and d['verdict'] == 'ready', text
    assert (work / 'handout' / 'sources' / 'p-001.txt').read_text(encoding='utf-8') == SOURCE_TEXT
    assert 'docs/evidence.md' not in (work / 'handout' / 'page' / 'index.html').read_text(encoding='utf-8')


def test_a_real_render_with_one_claim_wider_than_its_source_decides_not_ready_with_quote_and_source(pw_dir, work):
    f = {'kind': 'overclaim', 'quote': '見出し a-top 仮の文', 'source': 'p-001', 'source_quote': SOURCE_QUOTE, 'note': '元は 2 店舗。ページは広く言う'}
    run = real_road(pw_dir, work, [f])
    vf = work / 'vf'
    rc, so, se = node(KIT, 'candidates', run.dir, '--pack', run.pack, '--out', vf, '--handout', work / 'handout', '--repo', run.repo)
    assert rc == 0, so + se
    nonce = json.loads((run.pack / 'echo-key.json').read_text(encoding='utf-8'))['roles']['vf']['nonce']
    (vf / 'answers').mkdir(exist_ok=True)
    (vf / 'answers' / 'vf-1.json').write_text(json.dumps({'role': 'vf', 'echo': vf_echo(vf, nonce), 'rulings': [{'id': 'c-001', 'ruling': 'upheld', 'rule': 'wider', 'reason': 'x', 'source_quote': SOURCE_QUOTE}]}, ensure_ascii=False), encoding='utf-8')
    rc, d, text = run.decide('--verify', vf)
    assert rc == 1 and d['verdict'] == 'not-ready' and d['confirmed_findings'][0]['basis'] == ['verified'], text
    assert d['confirmed_findings'][0]['quote'] == '見出し a-top 仮の文' and d['confirmed_findings'][0]['source'] == 'p-001'


def test_diagnosis_reads_a_real_ledger_written_by_outline_check_not_a_hand_made_one(pw_dir, work):
    from test_outline_check import run_check, failed
    wrong_order = ['b-mid', 'a-top', 'c-more', 'd-end']                                         # the sections are not in the outline's order
    rc, ledger, text = run_check(pw_dir, work, page_html(order=wrong_order, section_extra={'a-top': '<img src="p.png" alt="" width="40" height="40">'}))
    assert rc != 0 and ledger['judging'] == 'blocked' and failed(ledger), text
    rc, out, text = render(pw_dir, work, page_html(), extra=('--ledger', work / 'ledger.json'))
    assert rc == 2 and '--diagnose' in text                                                      # refused without the flag
    rc, out, text = render(pw_dir, work, page_html(), extra=('--ledger', work / 'ledger.json', '--diagnose'))
    label = json.loads((out / 'identity.json').read_text(encoding='utf-8'))['state_label']
    assert rc == 0 and label.startswith('diagnosis-only (') and all(name in label for name in failed(ledger)), label


def test_a_visual_finding_is_located_by_its_image_even_when_the_image_only_judge_adds_a_heading_as_section(tmp_path):
    # observed: one visual judge wrote the heading text into `section` (it never sees section ids); the report was rejected
    # and two judges' reports of the same breakage on the same image did not add up
    run = Run(tmp_path / 'run')
    for r in ('tg', 'tg', 'r1', 'r1', 'mk', 'mk'):
        run.judge(r)
    run.judge('ad', findings=[{'kind': 'visual-breakage', 'image': 'pc-02.png', 'section': '画像で見た見出しの文字', 'note': '番号と見出しの縦の位置がずれている'}])
    run.judge('ad', findings=[{'kind': 'visual-breakage', 'image': 'pc-02.png', 'note': '4 段の見出しの高さがそろっていない'}])
    rc, d, text = run.decide()
    assert d['rejected_findings'] == [] and d['verdict'] == 'not-ready' and len(d['confirmed_findings']) == 1, text
