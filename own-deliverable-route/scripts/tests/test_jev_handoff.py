"""Hand-off of the Jev findings to the LLM judges (C of the advisory change).

Jev's precision is not proven, so its findings reach the judges only as unverified "places to look", never as findings: judging_kit
`render` carries the report claim_gate wrote (under the repository's build entry, never beside the page) into the pack (when it describes this very page), and `brief` puts the
open ones, bounded, into every judge's prompt. All text is invented and generic.
"""
import hashlib
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, node, pw_dir, work  # noqa: E402,F401
from test_round5_judge_settings import KIT, PAGE_HTML, Case, brief, sha  # noqa: E402

PAGE_SHA = sha(PAGE_HTML.encode('utf-8'))
POLICY = json.loads((SCRIPTS.parents[1] / 'own-design-author/references/execution-policy.json').read_text(encoding='utf-8'))['claim_gate']['advisory']


def finding(n, code='claim-unsupported-overclaim', score=0.7, state='open', kind='jev', text=None, blocking=False):
    return {'id': f'{code}:page/s-{n}', 'kind': kind, 'code': code, 'text': text or f'在庫確認は 1 日 {n} 回で済みます', 'score': score,
            'state': state, 'blocking': blocking, 'message': 'm'}


def report(findings=(), sha_=PAGE_SHA, status='advisory', exit_code=0, **extra):
    return {'schema': 1, 'mode': 'page', 'scope': 'page', 'page_sha256': sha_, 'status': status, 'exit_code': exit_code,
            'blocking_kinds': [], 'findings': list(findings), **extra}


def put(case, rep):
    (case.pack / 'jev-report.json').write_text(json.dumps(rep, ensure_ascii=False), encoding='utf-8')


def prompts(tmp_path, case, *extra):
    out = tmp_path / 'brief'
    rc, so, se = brief(case, out, *extra)
    assert rc == 0, so + se
    jobs = json.loads((out / 'jobs.json').read_text(encoding='utf-8'))
    return [Path(j['prompt']).read_text(encoding='utf-8') for j in jobs], so + se


def test_the_open_findings_reach_every_judge_as_places_to_look_not_findings(tmp_path):
    c = Case(tmp_path / 'c')
    put(c, report([finding(1), finding(2, code='page-absolute-wording', score=0.9)]))
    texts, err = prompts(tmp_path, c)
    assert texts and all('在庫確認は 1 日 1 回で済みます' in t and '在庫確認は 1 日 2 回で済みます' in t for t in texts)
    for t in texts:
        assert 'Jev の参考（未検証）' in t and '精度' in t and '所見として扱わない' in t
    assert 'Jev の参考 2 件' in err


def test_the_pointers_are_ordered_by_score_and_carry_no_score_and_no_source(tmp_path):
    c = Case(tmp_path / 'c')
    put(c, report([finding(1, score=0.55), finding(2, score=0.95), finding(3, score=0.75)], ))
    text = prompts(tmp_path, c)[0][0]
    assert text.index('1 日 2 回') < text.index('1 日 3 回') < text.index('1 日 1 回')
    assert '0.95' not in text and '0.55' not in text, 'a number would anchor the judge'


def test_a_recorded_finding_and_a_mechanical_one_are_not_handed_over(tmp_path):
    c = Case(tmp_path / 'c')
    put(c, report([finding(1, state='accepted'), finding(2, kind='mechanical', code='number-not-in-source'), finding(3)]))
    text = prompts(tmp_path, c)[0][0]
    assert '1 日 3 回' in text and '1 日 1 回' not in text and '1 日 2 回' not in text


def test_the_list_is_bounded_and_says_how_many_were_left_out(tmp_path):
    cap = POLICY['handoff_max_pointers']
    c = Case(tmp_path / 'c')
    put(c, report([finding(n, score=0.5 + n / 1000) for n in range(1, cap + 8)]))
    text, err = prompts(tmp_path, c)[0][0], prompts(tmp_path, c)[1]
    assert text.count('\n- 「') == cap and f'ほか 7 件は省いた' in text and f'上限 {cap} 件' in text
    assert f'7 件を省いた' in err


def test_a_long_sentence_is_cut_to_the_policys_length(tmp_path):
    n = POLICY['handoff_text_chars']
    c = Case(tmp_path / 'c')
    put(c, report([finding(1, text='あ' * (n + 50))]))
    text = prompts(tmp_path, c)[0][0]
    assert 'あ' * n in text and 'あ' * (n + 1) not in text


def test_the_kind_is_named_in_plain_words_from_the_policy(tmp_path):
    labels = POLICY['kind_labels']
    c = Case(tmp_path / 'c')
    put(c, report([finding(1, code='claim-contradicted'), finding(2, code='page-dropped-condition')]))
    text = prompts(tmp_path, c)[0][0]
    assert labels['claim-contradicted'] in text and labels['page-dropped-condition'] in text


def test_it_is_added_to_the_note_not_in_place_of_it(tmp_path):
    c = Case(tmp_path / 'c')
    put(c, report([finding(1)]))
    text = prompts(tmp_path, c, '--note', '組んでいる間の決まりの例')[0][0]
    assert '組んでいる間の決まりの例' in text and '在庫確認は 1 日 1 回で済みます' in text
    assert text.index('組んでいる間の決まりの例') < text.index('Jev の参考（未検証）')


def test_without_a_report_nothing_is_added_and_the_brief_says_jev_was_not_run(tmp_path):
    c = Case(tmp_path / 'c')
    text, err = prompts(tmp_path, c)[0][0], prompts(tmp_path, c)[1]
    assert 'Jev の参考（未検証）' not in text and 'Jev 未実行' in err and 'jev-report.json' in err


def test_a_not_run_report_adds_nothing_and_names_the_reason(tmp_path):
    c = Case(tmp_path / 'c')
    put(c, report(status='not-run', exit_code=2, reason='partial: 3 of 8 judged'))
    text, err = prompts(tmp_path, c)[0][0], prompts(tmp_path, c)[1]
    assert 'Jev の参考（未検証）' not in text and 'Jev 未実行' in err and 'partial: 3 of 8 judged' in err


def test_a_report_for_another_version_of_the_page_is_not_used(tmp_path):
    c = Case(tmp_path / 'c')
    put(c, report([finding(1)], sha_='0' * 64))
    text, err = prompts(tmp_path, c)[0][0], prompts(tmp_path, c)[1]
    assert 'Jev の参考（未検証）' not in text and '古い' in err and 'Jev 未実行' in err


def test_a_report_that_is_not_json_or_has_no_findings_list_is_not_run_not_empty(tmp_path):
    c = Case(tmp_path / 'c')
    (c.pack / 'jev-report.json').write_text('{not json', encoding='utf-8')
    assert 'Jev 未実行' in prompts(tmp_path, c)[1]
    (c.pack / 'jev-report.json').write_text(json.dumps({'schema': 1, 'page_sha256': PAGE_SHA, 'status': 'advisory', 'exit_code': 0}), encoding='utf-8')
    assert 'Jev 未実行' in prompts(tmp_path, c)[1]


def test_a_clean_report_says_nothing_to_look_at_and_adds_no_block(tmp_path):
    c = Case(tmp_path / 'c')
    put(c, report([], status='clean'))
    text, err = prompts(tmp_path, c)[0][0], prompts(tmp_path, c)[1]
    assert 'Jev の参考（未検証）' not in text and 'Jev の参考 0 件' in err and 'Jev 未実行' not in err


def test_the_prompt_template_is_filled_once_so_a_pointer_text_with_braces_is_left_alone(tmp_path):
    c = Case(tmp_path / 'c')
    put(c, report([finding(1, text='料金は {{role}} 円です')]))
    assert '料金は {{role}} 円です' in prompts(tmp_path, c)[0][0]


# ---- render carries the report into the pack, only when it is this page's ----

def render(pw, work, out):
    return node(KIT, 'render', pw, work / 'index.html', out)


def test_render_copies_the_report_that_describes_this_page_into_the_pack(pw_dir, work, tmp_path):
    from test_outline_check import page_html
    html = page_html()
    (work / 'index.html').write_text(html, encoding='utf-8')
    (work / 'jev-report.json').write_text(json.dumps(report([finding(1)], sha_=hashlib.sha256(html.encode('utf-8')).hexdigest())), encoding='utf-8')
    rc, so, se = render(pw_dir, work, tmp_path / 'pack')
    assert rc == 0, so + se
    assert json.loads((tmp_path / 'pack/jev-report.json').read_text(encoding='utf-8'))['findings'][0]['id'].startswith('claim-unsupported-overclaim')


def test_render_leaves_a_report_of_another_version_behind_and_clears_an_old_one_from_the_pack(pw_dir, work, tmp_path):
    from test_outline_check import page_html
    html = page_html()
    (work / 'index.html').write_text(html, encoding='utf-8')
    pack = tmp_path / 'pack'
    pack.mkdir()
    (pack / 'jev-report.json').write_text('{"stale": true}', encoding='utf-8')
    (work / 'jev-report.json').write_text(json.dumps(report([finding(1)], sha_='0' * 64)), encoding='utf-8')
    rc, so, se = render(pw_dir, work, pack)
    assert rc == 0 and not (pack / 'jev-report.json').exists() and 'Jev' in se and '古い' in se


# ---- where render looks: the report claim_gate keeps under the repository's build entry (never beside the page) ----

def test_render_finds_the_report_under_the_repository_build_entry(pw_dir, work, tmp_path):
    from test_outline_check import page_html
    html = page_html()
    (work / 'index.html').write_text(html, encoding='utf-8')
    repo = tmp_path / 'repo'
    repo.mkdir()
    key = hashlib.sha256(str((work / 'index.html').resolve()).encode()).hexdigest()[:16]
    kept = repo / 'ux/build/jev-reports' / f'page-{key}.json'
    kept.parent.mkdir(parents=True)
    kept.write_text(json.dumps(report([finding(1)], sha_=hashlib.sha256(html.encode('utf-8')).hexdigest())), encoding='utf-8')
    rc, so, se = node(KIT, 'render', pw_dir, work / 'index.html', tmp_path / 'pack', '--repo', repo)
    assert rc == 0, so + se
    assert json.loads((tmp_path / 'pack/jev-report.json').read_text(encoding='utf-8'))['findings'][0]['id'].startswith('claim-unsupported-overclaim')
    assert not (work / 'jev-report.json').exists(), 'render wrote a report beside the page'


def test_render_takes_the_report_it_is_told_about_and_still_checks_it_is_this_page(pw_dir, work, tmp_path):
    from test_outline_check import page_html
    html = page_html()
    (work / 'index.html').write_text(html, encoding='utf-8')
    told = tmp_path / 'kept' / 'r.json'
    told.parent.mkdir()
    told.write_text(json.dumps(report([finding(1)], sha_=hashlib.sha256(html.encode('utf-8')).hexdigest())), encoding='utf-8')
    rc, so, se = node(KIT, 'render', pw_dir, work / 'index.html', tmp_path / 'pack', '--jev-report', told)
    assert rc == 0 and (tmp_path / 'pack/jev-report.json').exists(), so + se
    told.write_text(json.dumps(report([finding(1)], sha_='0' * 64)), encoding='utf-8')
    rc, so, se = node(KIT, 'render', pw_dir, work / 'index.html', tmp_path / 'pack2', '--jev-report', told)
    assert rc == 0 and not (tmp_path / 'pack2/jev-report.json').exists() and '古い' in se
