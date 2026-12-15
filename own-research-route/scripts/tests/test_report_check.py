"""report_check.py: the report in the work folder is validated before publish. A 確認済み claim counts only if its quote occurs
verbatim (surrounding whitespace trimmed, nothing else) in the mapped source's text; the source id must exist in the publish
map and must not be a generated report. Zero claim rows fail; zero confirmed rows fail unless explicitly allowed."""

import json
import os
import subprocess
import sys

import pytest

from conftest import A_BODY, B_TXT, SCRIPTS, TOPIC, make_data_root, report_md, standard_work
import report_check

CLI = SCRIPTS / "report_check.py"


def entries(**over):
    base = [
        {"file": f"{TOPIC}.md", "vault_path": f"{TOPIC}.md", "kind": "調査報告書", "source_id": None, "status": "planned"},
        {"file": "sources/a.md", "vault_path": "sources/a.md", "kind": "原文", "source_id": f"{TOPIC}#1", "status": "planned"},
        {"file": "sources/b.txt", "vault_path": "sources/b.pdf-text.md", "kind": "PDF の本文", "source_id": f"{TOPIC}#2", "status": "planned"},
        {"file": "sources/gemini-report-x.md", "vault_path": "sources/gemini-report-x.md", "kind": "生成レポート", "source_id": f"{TOPIC}#3", "status": "planned"},
    ]
    return base


@pytest.fixture
def work(tmp_path):
    return standard_work(tmp_path, make_data_root(tmp_path))


def check(work, text=None, ents=None, **kw):
    return report_check.check_report(text if text is not None else report_md(), TOPIC, ents if ents is not None else entries(), work, **kw)


def problems_of(work, **kw):
    with pytest.raises(report_check.ReportCheckError) as ei:
        check(work, **kw)
    return "\n".join(ei.value.problems)


def test_valid_report_passes_and_counts_confirmed(work):
    assert check(work).confirmed == 1


def test_confirmed_quote_found_in_pdf_text_source(work):
    ok = report_md(claims=[("b", "確認済み", f"{TOPIC}#2", "pdf text about beta")])
    assert check(work, text=ok).confirmed == 1


def test_quote_not_in_the_source_fails_and_names_the_row(work):
    p = problems_of(work, text=report_md(claims=[("fox は犬", "確認済み", f"{TOPIC}#1", "the lazy dog")]))
    assert "引用" in p and "fox は犬" in p


def test_quote_is_matched_verbatim_not_loosely(work):
    p = problems_of(work, text=report_md(claims=[("x", "確認済み", f"{TOPIC}#1", "quick  brown fox")]))  # double space
    assert "引用" in p


def test_surrounding_whitespace_of_the_quote_is_trimmed(work):
    assert check(work, text=report_md(claims=[("x", "確認済み", f"{TOPIC}#1", "   quick brown fox   ")])).confirmed == 1


def test_escaped_pipe_in_a_quote_is_unescaped(tmp_path):
    root = make_data_root(tmp_path)
    w = standard_work(tmp_path, root, extra_files={"a.md": b"left | right\n"})
    # a.md was replaced after the rows were written; the check reads the file text, not the ledger
    ok = report_md(claims=[("x", "確認済み", f"{TOPIC}#1", "left \\| right")])
    assert check(w, text=ok).confirmed == 1


def test_empty_quote_for_a_confirmed_claim_fails(work):
    assert "引用" in problems_of(work, text=report_md(claims=[("x", "確認済み", f"{TOPIC}#1", " ")]))


def test_source_id_not_in_the_map_fails(work):
    assert "根拠" in problems_of(work, text=report_md(claims=[("x", "確認済み", f"{TOPIC}#9", "quick brown fox")]))


def test_source_id_of_another_topic_fails(work):
    assert "根拠" in problems_of(work, text=report_md(claims=[("x", "確認済み", "20990101_other#1", "quick brown fox")]))


def test_generated_report_cannot_be_the_evidence(work):
    p = problems_of(work, text=report_md(claims=[("x", "確認済み", f"{TOPIC}#3", "generated text")]))
    assert "生成レポート" in p


def test_withheld_source_cannot_be_the_evidence(work):
    ents = entries()
    ents[1]["status"] = "withheld"
    p = problems_of(work, ents=ents, text=report_md(claims=[("x", "確認済み", f"{TOPIC}#1", "quick brown fox")], extra="- a.md は vault に出していない\n"))
    assert "vault に出ていない" in p


def test_unconfirmed_rows_need_no_evidence(work):
    t = report_md(claims=[("a", "確認済み", f"{TOPIC}#1", "quick brown fox"), ("b", "未確認", "—", "")])
    assert check(work, text=t).confirmed == 1


def test_unknown_state_fails(work):
    assert "状態" in problems_of(work, text=report_md(claims=[("x", "たぶん", f"{TOPIC}#1", "quick brown fox")]))


def test_zero_claim_rows_fail(work):
    assert "0 件" in problems_of(work, text=report_md(claims=[]))


def test_zero_confirmed_rows_fail_unless_allowed(work):
    t = report_md(claims=[("x", "未確認", "—", "")])
    assert "確認済み" in problems_of(work, text=t)
    res = check(work, text=t, allow_no_confirmed=True)
    assert res.confirmed == 0 and "確認済みの主張は 0 件" in res.notice


@pytest.mark.parametrize(
    "mutate,needle",
    [
        (lambda t: t.replace("title: デモ\n", ""), "title"),
        (lambda t: t.replace("kind: research-report", "kind: summary"), "kind"),
        (lambda t: t.replace("question: 何を調べたか\n", ""), "question"),
        (lambda t: t.replace("date: 2026-12-12\n", ""), "date"),
        (lambda t: t.replace("methods: [imozuru]\n", ""), "methods"),
        (lambda t: t.replace("status: complete\n", ""), "status"),
        (lambda t: t.replace("repos: []\n", "repos: nothing\n"), "repos"),
        (lambda t: t.replace("repos: []\n", ""), "repos"),
        (lambda t: t.replace("## 使い方の注意", "## 注意"), "使い方の注意"),
        (lambda t: t.replace("## 実行の記録", "## 記録"), "実行の記録"),
        (lambda t: t.replace("## 主張の表", "## 表"), "主張の表"),
        (lambda t: t.replace("| 主張 | 状態 | 根拠 | 引用 |", "| 主張 | 状態 | 根拠 | メモ |"), "列"),
    ],
)
def test_structure_requirements(work, mutate, needle):
    assert needle in problems_of(work, text=mutate(report_md()))


def test_no_front_matter_fails(work):
    assert "front matter" in problems_of(work, text="# 題\n\n本文\n")


def test_run_table_needs_a_row(work):
    t = report_md().replace("| 1 | 2026-12-12 | 2026-12-12 | imozuru | 完了 | — |\n", "")
    assert "実行の記録" in problems_of(work, text=t)


def test_block_list_repos_is_accepted(work):
    t = report_md(repos="\n  - biz_ops\n  - other")
    assert check(work, text=t).confirmed == 1


def test_withheld_files_must_be_named_in_the_report(work):
    ents = entries()
    ents[2]["status"] = "withheld"
    p = problems_of(work, ents=ents)
    assert "b.txt" in p
    ok = report_md(extra="- sources/b.txt は vault に出していない\n")
    assert check(work, text=ok, ents=ents).confirmed == 1


def test_withheld_mention_needs_the_phrase_too(work):
    ents = entries()
    ents[2]["status"] = "withheld"
    p = problems_of(work, ents=ents, text=report_md(extra="- b.txt のこと\n"))
    assert "vault に出していない" in p


# --- CLI (uses the publish map in the work folder) --------------------------------------------------------

def _plan(tmp_path, work, root):
    from conftest import fake_scanner
    import locations
    import publish

    publish.run(TOPIC, locations.validate_root(root), scanner=fake_scanner(tmp_path), plan=True)


def run_cli(root, *args):
    return subprocess.run(
        [sys.executable, str(CLI), TOPIC, *map(str, args)], capture_output=True, text=True, env={**os.environ, "OBSIDIAN_DATA_ROOT": str(root)}
    )


def test_cli_ok_and_failures(tmp_path):
    root = make_data_root(tmp_path)
    w = standard_work(tmp_path, root)
    _plan(tmp_path, w, root)
    assert run_cli(root).returncode == 0
    (w / "report.draft.md").write_text(report_md(claims=[("fox は犬", "確認済み", f"{TOPIC}#1", "the lazy dog")]), encoding="utf-8")
    bad = run_cli(root)
    assert bad.returncode == 1 and "fox は犬" in bad.stderr
    (w / "report.draft.md").write_text(report_md(claims=[("x", "未確認", "—", "")]), encoding="utf-8")
    assert run_cli(root).returncode == 1
    ok = run_cli(root, "--allow-no-confirmed")
    assert ok.returncode == 0 and "確認済みの主張は 0 件" in ok.stdout


def test_cli_without_a_publish_map_fails(tmp_path):
    root = make_data_root(tmp_path)
    standard_work(tmp_path, root)
    r = run_cli(root)
    assert r.returncode == 1 and "publish-map.json" in r.stderr


def _publish_then(tmp_path, root):
    from conftest import fake_scanner
    import locations
    import publish

    publish.run(TOPIC, locations.validate_root(root), scanner=fake_scanner(tmp_path))


def test_cli_checks_the_draft_when_present_and_says_so(tmp_path):
    root = make_data_root(tmp_path)
    w = standard_work(tmp_path, root)
    _plan(tmp_path, w, root)
    r = run_cli(root)
    assert r.returncode == 0 and "ドラフト" in r.stdout


def test_cli_checks_the_vault_report_when_there_is_no_draft_and_says_so(tmp_path):
    root = make_data_root(tmp_path)
    w = standard_work(tmp_path, root)
    _publish_then(tmp_path, root)
    assert not (w / "report.draft.md").exists()
    r = run_cli(root)
    assert r.returncode == 0 and "vault の調査報告書" in r.stdout
    vault_report = root / "vault" / "research" / TOPIC / f"{TOPIC}.md"
    vault_report.write_text(report_md(claims=[("fox は犬", "確認済み", f"{TOPIC}#1", "the lazy dog")]), encoding="utf-8")
    bad = run_cli(root)
    assert bad.returncode == 1 and "fox は犬" in bad.stderr  # the vault report really is what gets checked


def test_cli_ignores_a_legacy_report_md_and_warns(tmp_path):
    root = make_data_root(tmp_path)
    w = standard_work(tmp_path, root)
    _plan(tmp_path, w, root)
    (w / "report.md").write_text("not a report at all\n", encoding="utf-8")
    r = run_cli(root)
    assert r.returncode == 0 and "WARN" in r.stdout and "report.md" in r.stdout and "無視" in r.stdout


def test_cli_without_draft_or_vault_report_fails(tmp_path):
    root = make_data_root(tmp_path)
    w = standard_work(tmp_path, root)
    _plan(tmp_path, w, root)
    (w / "report.draft.md").unlink()
    r = run_cli(root)
    assert r.returncode == 1 and "調査報告書" in r.stderr


def test_cli_checks_the_draft_body_ignoring_the_checkout_marker(tmp_path):
    from _common import draft_bytes

    root = make_data_root(tmp_path)
    w = standard_work(tmp_path, root)
    _plan(tmp_path, w, root)
    (w / "report.draft.md").write_bytes(draft_bytes("a" * 64, report_md().encode("utf-8")))
    r = run_cli(root)
    assert r.returncode == 0 and "ドラフト" in r.stdout  # front matter is found after the marker line


def test_cli_fails_on_a_malformed_marker(tmp_path):
    root = make_data_root(tmp_path)
    w = standard_work(tmp_path, root)
    _plan(tmp_path, w, root)
    (w / "report.draft.md").write_text("<!-- own-research-route:draft base=zz -->\n" + report_md(), encoding="utf-8")
    r = run_cli(root)
    assert r.returncode == 1 and "マーカー" in r.stderr


# --- 使った手順（報告の冒頭の決まった欄。2026-12-15 以降の報告書で必須） ---------------------------------------------

PROC_HEAD = "## 使った手順\n\n| 手順 | 実施 | 本数・モデル・エフォート | 省略・変更の理由 |\n|---|---|---|---|\n"


def with_procedure(rows, date="2026-12-15"):
    body = PROC_HEAD + "".join(f"| {' | '.join(r)} |\n" for r in rows) + "\n"
    return report_md(front={"date": date}).replace("## 使い方の注意", body + "## 使い方の注意", 1)


def test_a_new_report_without_the_procedure_section_fails(work):
    assert "使った手順" in problems_of(work, text=report_md(front={"date": "2026-12-15"}))


def test_an_older_report_is_not_required_to_have_it(work):
    assert check(work, text=report_md(front={"date": "2026-12-14"})).confirmed == 1


def test_a_report_with_an_unreadable_date_is_held_to_the_new_rule(work):
    assert "使った手順" in problems_of(work, text=report_md(front={"date": "someday"}))


def test_the_procedure_section_with_rows_passes(work):
    text = with_procedure([("imozuru 検索役", "実施", "4 本・model-x・low", "—"), ("原文の読解", "実施", "本体・model-y・high", "—")])
    assert check(work, text=text).confirmed == 1


def test_the_procedure_section_needs_at_least_one_row(work):
    assert "使った手順" in problems_of(work, text=with_procedure([]))


@pytest.mark.parametrize("state", ["省略", "変更"])
@pytest.mark.parametrize("reason", ["", "—", "-"])
def test_a_skipped_or_changed_step_needs_a_reason(work, state, reason):
    text = with_procedure([("imozuru 検索役", state, "0 本", reason)])
    assert "imozuru 検索役" in problems_of(work, text=text)


def test_a_skipped_step_with_a_reason_passes(work):
    text = with_procedure([("imozuru 検索役", "省略", "0 本", "論点が 1 つで、検索は本体で足りた")])
    assert check(work, text=text).confirmed == 1


def test_an_unknown_state_in_the_procedure_fails(work):
    assert "実施" in problems_of(work, text=with_procedure([("imozuru 検索役", "たぶん", "4 本", "—")]))
