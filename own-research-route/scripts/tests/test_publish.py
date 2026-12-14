"""publish.py: publish from the work folder to the topic folder in the vault.

Properties: only the allowlisted kinds are published; every published source has an OK ledger row whose sha256 equals its
bytes; a file that fails preflight is withheld (never published) and listed with its reason; a scanner that is missing stops
the run (fail closed); a failure in the middle never leaves a partial set reported as success; re-running changes nothing;
a human-edited vault report is never overwritten; source ids are stable across reruns."""

import json
import os
import subprocess
import sys

import pytest

from _common import draft_bytes, split_draft
from conftest import A_BODY, B_TXT, G_BODY, SCRIPTS, TOPIC, fake_scanner, make_data_root, ok_row, report_md, sha, standard_work
import locations
import publish
import topic_lock

CLI = SCRIPTS / "publish.py"


@pytest.fixture
def env(tmp_path):
    root = make_data_root(tmp_path)
    work = standard_work(tmp_path, root)
    loc = locations.validate_root(root)
    return {"root": root, "work": work, "loc": loc, "vault": loc.vault_root / TOPIC, "scanner": fake_scanner(tmp_path), "tmp": tmp_path}


def go(env, **kw):
    kw.setdefault("scanner", env["scanner"])
    return publish.run(TOPIC, env["loc"], **kw)


def vault_files(env):
    base = env["vault"]
    return sorted(str(p.relative_to(base)) for p in base.rglob("*") if p.is_file()) if base.exists() else []


def load_map(env):
    return json.loads((env["work"] / "publish-map.json").read_text(encoding="utf-8"))


def redraft(env, text):
    """the documented way to edit after a publish: checkout (copy the vault report to the draft), then change the draft."""
    publish.checkout(TOPIC, env["loc"])
    base, _ = split_draft((env["work"] / "report.draft.md").read_bytes())
    (env["work"] / "report.draft.md").write_bytes(draft_bytes(base, text.encode("utf-8")))  # keep the marker, change the body


def entry(env, file):
    return next(e for e in load_map(env)["entries"] if e["file"] == file)


# --- what is published --------------------------------------------------------------------------

def test_publishes_the_allowlisted_kinds_byte_for_byte(env):
    go(env)
    assert vault_files(env) == sorted([f"{TOPIC}.md", "sources/a.md", "sources/b.pdf-text.md", "sources/gemini-report-x.md"])
    assert (env["vault"] / "sources" / "a.md").read_bytes() == A_BODY
    assert (env["vault"] / "sources" / "b.pdf-text.md").read_bytes() == B_TXT  # promoted from .txt without changing a byte
    assert (env["vault"] / "sources" / "gemini-report-x.md").read_bytes() == G_BODY
    assert (env["vault"] / f"{TOPIC}.md").read_bytes() == report_md().encode("utf-8")  # the draft, byte for byte


def test_never_publishes_intermediate_or_non_text_files(env):
    work = env["work"]
    for name in ["map.md", "log.md", "article.md", "insight.md", "index.html", "x.json", "fetch-log.jsonl.bak", "x.lock", ".run-state.json"]:
        (work / name).write_text("x", encoding="utf-8")
    (work / "sources" / "page.html").write_text("<p>x</p>", encoding="utf-8")
    (work / "sources" / "data.json").write_text("{}", encoding="utf-8")
    (work / "sources" / "pages.jsonl").write_text("{}", encoding="utf-8")
    go(env)
    assert vault_files(env) == sorted([f"{TOPIC}.md", "sources/a.md", "sources/b.pdf-text.md", "sources/gemini-report-x.md"])


def test_txt_without_a_sibling_pdf_is_not_published(env):
    body = b"plain text original\n"
    (env["work"] / "sources" / "c.txt").write_bytes(body)
    with (env["work"] / "fetch-log.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(ok_row("c", "c.txt", body)) + "\n")
    (env["work"] / "report.draft.md").write_text(report_md(extra="- sources/c.txt は vault に出していない\n"), encoding="utf-8")
    go(env)
    assert "sources/c.pdf-text.md" not in vault_files(env) and "sources/c.txt" not in vault_files(env)
    e = entry(env, "sources/c.txt")
    assert e["status"] == "withheld" and e["reason"] == "not-allowlisted" and e["vault_path"] is None


def test_pdf_text_name_collision_fails_and_publishes_nothing(env):
    clash = b"an original that happens to carry the promoted name\n"
    (env["work"] / "sources" / "b.pdf-text.md").write_bytes(clash)
    with (env["work"] / "fetch-log.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(ok_row("clash", "b.pdf-text.md", clash)) + "\n")
    with pytest.raises(publish.PublishError, match="b.pdf-text.md"):
        go(env)
    assert vault_files(env) == []


# --- ledger ---------------------------------------------------------------------------------------

def test_hash_mismatch_blocks_the_whole_publish(env):
    (env["work"] / "sources" / "a.md").write_bytes(b"tampered after the ledger row\n")
    with pytest.raises(publish.PublishError, match="sha256"):
        go(env)
    assert vault_files(env) == [] and not env["vault"].exists()


def test_source_without_an_ok_row_blocks_the_publish(env):
    (env["work"] / "sources" / "d.md").write_bytes(b"orphan\n")
    with pytest.raises(publish.PublishError, match="d.md"):
        go(env)
    assert vault_files(env) == []


# --- preflight: scanner -------------------------------------------------------------------------

def test_scanner_hit_is_withheld_and_listed_not_published(env):
    env["scanner"] = fake_scanner(env["tmp"], deny=["alpha body"])
    (env["work"] / "report.draft.md").write_text(
        report_md(claims=[("b の主張", "確認済み", f"{TOPIC}#2", "pdf text about beta")], extra="- a.md は vault に出していない\n"), encoding="utf-8"
    )
    res = go(env)
    assert "sources/a.md" not in vault_files(env)
    e = entry(env, "sources/a.md")
    assert e["status"] == "withheld" and e["reason"] == "scanner" and e["vault_path"] is None
    assert any(w["file"] == "sources/a.md" for w in res.withheld)
    assert "sources/b.pdf-text.md" in vault_files(env)  # the rest is published


def test_scanner_is_called_with_the_vault_relative_path_and_data_root(env):
    go(env)
    calls = (env["tmp"] / "scanner.log").read_text(encoding="utf-8").splitlines()
    assert f"vault/research/{TOPIC}/sources/a.md|{env['root']}" in calls
    assert f"vault/research/{TOPIC}/sources/b.pdf-text.md|{env['root']}" in calls
    assert f"vault/research/{TOPIC}/{TOPIC}.md|{env['root']}" in calls


def test_missing_scanner_stops_everything_fail_closed(env):
    with pytest.raises(publish.PublishError, match="検査器"):
        go(env, scanner="definitely-not-installed-scanner-xyz")
    assert vault_files(env) == [] and not env["vault"].exists()


def test_scanner_hit_in_the_report_stops_the_run(env):
    env["scanner"] = fake_scanner(env["tmp"], deny=["まとめ。"])
    with pytest.raises(publish.PublishError, match="調査報告書"):
        go(env)
    assert vault_files(env) == []


# --- preflight: vault-wide nightly checks ---------------------------------------------------------

def test_first_line_triple_dash_is_withheld(env):
    body = b"---\ntitle: x\n---\nbody\n"
    (env["work"] / "sources" / "fm.md").write_bytes(body)
    with (env["work"] / "fetch-log.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(ok_row("fm", "fm.md", body)) + "\n")
    (env["work"] / "report.draft.md").write_text(report_md(extra="- fm.md は vault に出していない\n"), encoding="utf-8")
    go(env)
    e = entry(env, "sources/fm.md")
    assert e["status"] == "withheld" and e["reason"] == "frontmatter-start"
    assert "sources/fm.md" not in vault_files(env)


def test_leading_frontmatter_with_project_key_is_withheld_with_its_own_reason(env):
    body = b"---\nproject : [[x]]\n---\nbody\n"
    (env["work"] / "sources" / "pj.md").write_bytes(body)
    with (env["work"] / "fetch-log.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(ok_row("pj", "pj.md", body)) + "\n")
    (env["work"] / "report.draft.md").write_text(report_md(extra="- pj.md は vault に出していない\n"), encoding="utf-8")
    go(env)
    assert entry(env, "sources/pj.md")["reason"] == "frontmatter-project"


def test_two_triple_dash_lines_is_a_warning_not_a_withhold(env):
    body = b"intro text before the rule\n\n---\n\nsecond part\n\n---\n\nthird part\n"
    (env["work"] / "sources" / "rules.md").write_bytes(body)
    with (env["work"] / "fetch-log.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(ok_row("rules", "rules.md", body)) + "\n")
    go(env)
    e = entry(env, "sources/rules.md")
    assert e["status"] == "published" and e["warnings"] == ["index-may-drop-leading-text"]
    assert (env["vault"] / "sources" / "rules.md").read_bytes() == body


@pytest.mark.parametrize("body", [
    b"intro\n\n| a | b |\n| --- | --- |\n| 1 | 2 |\n",  # a table separator is two "---" for the indexer
    b"intro\n\nDEPLOY DIR\n---------\nrest\n",  # a long rule holds three "---"
    b"checks run with --- ci --- and more\n",  # inline dashes inside a sentence
])
def test_the_index_warning_counts_triple_dashes_the_way_the_indexer_splits(env, body):
    # the vault indexer drops everything before the 2nd "---" substring (str.split("---", 2)), not before the 2nd line
    if body.count(b"---") < 2:
        body += b"\n---\n"
    (env["work"] / "sources" / "dash.md").write_bytes(body)
    with (env["work"] / "fetch-log.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(ok_row("dash", "dash.md", body)) + "\n")
    go(env)
    assert entry(env, "sources/dash.md")["warnings"] == ["index-may-drop-leading-text"]


def test_a_single_horizontal_rule_is_not_even_a_warning(env):
    body = b"intro\n\n---\n\nrest\n"
    (env["work"] / "sources" / "one.md").write_bytes(body)
    with (env["work"] / "fetch-log.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(ok_row("one", "one.md", body)) + "\n")
    go(env)
    assert entry(env, "sources/one.md")["warnings"] == []


def test_report_with_a_project_frontmatter_key_stops_the_run(env):
    (env["work"] / "report.draft.md").write_text(report_md(front={"project": "[[x]]"}), encoding="utf-8")
    with pytest.raises(publish.PublishError, match="project"):
        go(env)
    assert vault_files(env) == []


# --- preflight: ask-first -------------------------------------------------------------------------

def _add_user_browser_source(env, name="ub.md", body=b"user supplied page\n"):
    (env["work"] / "sources" / name).write_bytes(body)
    with (env["work"] / "fetch-log.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(ok_row("ub", name, body, via="user-browser")) + "\n")


def test_user_browser_source_is_withheld_ask_first_but_generated_report_is_not(env):
    _add_user_browser_source(env)
    (env["work"] / "report.draft.md").write_text(report_md(extra="- ub.md は vault に出していない\n"), encoding="utf-8")
    go(env)
    e = entry(env, "sources/ub.md")
    assert e["status"] == "withheld" and e["reason"] == "ask-first"
    assert entry(env, "sources/gemini-report-x.md")["status"] == "published"  # it was ingested via user-browser too


def test_release_publishes_an_ask_first_source(env):
    _add_user_browser_source(env)
    go(env, release=["ub.md"])
    assert "sources/ub.md" in vault_files(env)


def test_hold_withholds_a_named_file_and_release_lifts_it(env):
    (env["work"] / "report.draft.md").write_text(report_md(extra="- a.md は vault に出していない\n", claims=[("b", "確認済み", f"{TOPIC}#2", "pdf text about beta")]), encoding="utf-8")
    go(env, hold=["a.md"])
    assert entry(env, "sources/a.md")["reason"] == "ask-first" and "sources/a.md" not in vault_files(env)
    redraft(env, report_md())
    go(env, hold=["a.md"], release=["a.md"])
    assert "sources/a.md" in vault_files(env)


def test_hold_or_release_naming_no_file_is_an_error(env):
    with pytest.raises(publish.PublishError, match="nope.md"):
        go(env, hold=["nope.md"])
    with pytest.raises(publish.PublishError, match="nope.md"):
        go(env, release=["nope.md"])
    assert vault_files(env) == []


# --- publish map ----------------------------------------------------------------------------------

def test_publish_map_describes_every_candidate(env):
    go(env)
    m = load_map(env)
    by_file = {e["file"]: e for e in m["entries"]}
    a = by_file["sources/a.md"]
    assert a == {
        "file": "sources/a.md", "vault_path": "sources/a.md", "sha256": sha(A_BODY), "kind": "原文",
        "original_url": "https://example.com/a", "source_id": f"{TOPIC}#1", "status": "published", "reason": None, "warnings": [],
    }
    b = by_file["sources/b.txt"]
    assert b["kind"] == "PDF の本文" and b["vault_path"] == "sources/b.pdf-text.md" and b["original_url"] == "https://example.com/b.pdf"
    assert by_file["sources/gemini-report-x.md"]["kind"] == "生成レポート"
    r = by_file[f"{TOPIC}.md"]
    assert r["kind"] == "調査報告書" and r["vault_path"] == f"{TOPIC}.md" and r["source_id"] is None and r["status"] == "published"
    assert m["report_digest"] == sha((env["vault"] / f"{TOPIC}.md").read_bytes())


def test_source_ids_are_stable_across_reruns_and_new_files_are_appended(env):
    go(env)
    first = {e["file"]: e["source_id"] for e in load_map(env)["entries"]}
    body = b"# Aaa new\n"  # sorts before a.md; must still get the next number, not shift the others
    (env["work"] / "sources" / "0new.md").write_bytes(body)
    with (env["work"] / "fetch-log.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(ok_row("new", "0new.md", body)) + "\n")
    go(env)
    second = {e["file"]: e["source_id"] for e in load_map(env)["entries"]}
    for k, v in first.items():
        assert second[k] == v
    assert second["sources/0new.md"] == f"{TOPIC}#4"


def test_a_vanished_files_id_is_never_reused(env):
    go(env)
    (env["work"] / "sources" / "gemini-report-x.md").unlink()
    rows = [json.loads(l) for l in (env["work"] / "fetch-log.jsonl").read_text(encoding="utf-8").splitlines()]
    rows = [r for r in rows if r["file"] != "gemini-report-x.md"]
    (env["work"] / "fetch-log.jsonl").write_text("".join(json.dumps(r) + "\n" for r in rows), encoding="utf-8")
    body = b"# later\n"
    (env["work"] / "sources" / "z.md").write_bytes(body)
    with (env["work"] / "fetch-log.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(ok_row("z", "z.md", body)) + "\n")
    go(env)
    assert entry(env, "sources/z.md")["source_id"] == f"{TOPIC}#4"


# --- atomicity ------------------------------------------------------------------------------------

def test_failure_in_the_middle_leaves_no_partial_set_and_is_not_success(env, monkeypatch):
    real = publish._place_file
    n = {"calls": 0}

    def flaky(staged, dest):
        n["calls"] += 1
        if n["calls"] == 3:
            raise OSError("disk full (injected)")
        return real(staged, dest)

    monkeypatch.setattr(publish, "_place_file", flaky)
    with pytest.raises(publish.PublishError, match="injected"):
        go(env)
    assert n["calls"] == 3
    assert vault_files(env) == []  # what this run had placed was taken back
    assert not env["vault"].exists()  # and the directories it created
    assert not (env["work"] / publish.INCOMPLETE_MARKER).exists()
    assert not (env["work"] / "publish-map.json").exists()  # no success record


def test_failure_that_cannot_be_rolled_back_leaves_an_incomplete_marker(env, monkeypatch):
    real = publish._place_file
    n = {"calls": 0}

    def flaky(staged, dest):
        n["calls"] += 1
        if n["calls"] == 3:
            raise OSError("disk full (injected)")
        return real(staged, dest)

    def broken_remove(path):
        raise OSError("cannot remove (injected)")

    monkeypatch.setattr(publish, "_place_file", flaky)
    monkeypatch.setattr(publish, "_remove_file", broken_remove)
    with pytest.raises(publish.PublishError, match="未完了"):
        go(env)
    marker = env["work"] / publish.INCOMPLETE_MARKER
    assert marker.is_file()
    assert not str(marker).startswith(str(env["root"] / "vault"))  # the marker lives in the work folder


def test_a_rerun_after_an_incomplete_run_completes_and_clears_the_marker(env):
    (env["work"] / publish.INCOMPLETE_MARKER).write_text("left by a failed run\n", encoding="utf-8")
    go(env)
    assert not (env["work"] / publish.INCOMPLETE_MARKER).exists()
    assert len(vault_files(env)) == 4


def test_staging_is_outside_the_vault_and_removed_afterwards(env, monkeypatch):
    seen = []
    real = publish._place_file

    def spy(staged, dest):
        seen.append(staged)
        return real(staged, dest)

    monkeypatch.setattr(publish, "_place_file", spy)
    go(env)
    assert seen and all(str(env["work"]) in str(s) and str(env["root"] / "vault") not in str(s) for s in seen)
    assert not (env["work"] / publish.STAGING_NAME).exists()


def test_a_conflicting_vault_source_stops_before_placing_anything(env):
    env["vault"].joinpath("sources").mkdir(parents=True)
    (env["vault"] / "sources" / "a.md").write_bytes(b"someone edited this in the vault\n")
    with pytest.raises(publish.PublishError, match="a.md"):
        go(env)
    assert vault_files(env) == ["sources/a.md"]  # untouched, and nothing else was added


# --- idempotence and report protection -----------------------------------------------------------

def test_rerun_with_unchanged_inputs_changes_nothing(env):
    go(env)
    snap = {p: (p.stat().st_mtime_ns, p.read_bytes()) for p in list(env["vault"].rglob("*")) if p.is_file()}
    snap[env["work"] / "publish-map.json"] = ((env["work"] / "publish-map.json").stat().st_mtime_ns, (env["work"] / "publish-map.json").read_bytes())
    res = go(env)
    after = {p: (p.stat().st_mtime_ns, p.read_bytes()) for p in snap}
    assert after == snap
    assert res.placed == []


# --- one persistent report: the vault copy. The work folder only holds a transient draft ----------------

DRAFT = "report.draft.md"


def vault_report(env):
    return env["vault"] / f"{TOPIC}.md"


def draft(env):
    return env["work"] / DRAFT


def human_edit_vault(env, old="まとめ。", new="人が Obsidian で直したまとめ。"):
    vault_report(env).write_text(vault_report(env).read_text(encoding="utf-8").replace(old, new), encoding="utf-8")


def test_a_successful_publish_removes_the_draft_and_forgets_its_base(env):
    assert draft(env).is_file()
    go(env)
    assert not draft(env).exists()
    assert "draft_base" not in load_map(env)
    assert DRAFT not in vault_files(env) and not any(DRAFT in f for f in vault_files(env))


def draft_parts(env):
    return split_draft(draft(env).read_bytes())


def test_checkout_writes_a_marker_line_with_the_vault_digest_then_the_vault_report_unchanged(env):
    go(env)
    res = publish.checkout(TOPIC, env["loc"])
    assert res.created
    raw = draft(env).read_bytes()
    first, rest = raw.split(b"\n", 1)
    assert first == f"<!-- own-research-route:draft base={sha(vault_report(env).read_bytes())} -->".encode()
    assert rest == vault_report(env).read_bytes()
    assert draft_parts(env) == (sha(vault_report(env).read_bytes()), vault_report(env).read_bytes())
    assert "draft_base" not in load_map(env)  # the base lives in the draft, not in the map


def test_checkout_without_a_vault_report_stops_and_creates_no_draft(env):
    draft(env).unlink()
    with pytest.raises(publish.PublishError, match="テンプレート|report-template"):
        publish.checkout(TOPIC, env["loc"])
    assert not draft(env).exists()


def test_checkout_with_an_identical_draft_says_so_and_succeeds(env):
    go(env)
    publish.checkout(TOPIC, env["loc"])
    before = draft(env).read_bytes()
    res = publish.checkout(TOPIC, env["loc"])
    assert not res.created and "同じ" in res.message
    assert draft(env).read_bytes() == before


def test_checkout_never_overwrites_a_different_draft(env):
    go(env)
    publish.checkout(TOPIC, env["loc"])
    draft(env).write_text(draft(env).read_text(encoding="utf-8").replace("まとめ。", "書きかけのまとめ。"), encoding="utf-8")
    mine = draft(env).read_bytes()
    with pytest.raises(publish.PublishError, match="ドラフト"):
        publish.checkout(TOPIC, env["loc"])
    assert draft(env).read_bytes() == mine


def test_edit_cycle_checkout_edit_publish_updates_the_vault_report_and_removes_the_draft(env):
    go(env)
    new = report_md().replace("まとめ。", "まとめを直した。")
    redraft(env, new)
    go(env)
    assert vault_report(env).read_text(encoding="utf-8") == new
    assert not draft(env).exists()


def test_a_human_edit_made_before_checkout_is_the_starting_point_and_publishes_fine(env):
    go(env)
    human_edit_vault(env)
    publish.checkout(TOPIC, env["loc"])
    assert "人が Obsidian で直したまとめ。" in draft(env).read_text(encoding="utf-8")
    draft(env).write_text(draft(env).read_text(encoding="utf-8").replace("結果。", "結果を足した。"), encoding="utf-8")
    go(env)
    text = vault_report(env).read_text(encoding="utf-8")
    assert "人が Obsidian で直したまとめ。" in text and "結果を足した。" in text


def test_a_human_edit_made_after_checkout_stops_the_publish_and_keeps_both_files(env):
    go(env)
    publish.checkout(TOPIC, env["loc"])
    draft(env).write_text(draft(env).read_text(encoding="utf-8").replace("結果。", "ドラフトの結果。"), encoding="utf-8")
    human_edit_vault(env)
    edited, mine = vault_report(env).read_bytes(), draft(env).read_bytes()
    with pytest.raises(publish.PublishError, match="checkout"):
        go(env)
    assert vault_report(env).read_bytes() == edited and draft(env).read_bytes() == mine


def test_a_draft_written_by_hand_while_a_vault_report_exists_stops(env):
    go(env)
    draft(env).write_text(report_md().replace("まとめ。", "手で書いたまとめ。"), encoding="utf-8")
    before = vault_report(env).read_bytes()
    with pytest.raises(publish.PublishError, match="checkout"):
        go(env)
    assert vault_report(env).read_bytes() == before and draft(env).exists()


def test_a_first_draft_without_a_marker_and_without_a_vault_report_is_published(env):
    go(env, plan=True)
    assert "draft_base" not in load_map(env)
    assert not env["vault"].exists()
    go(env)
    assert vault_report(env).is_file() and not draft(env).exists()


def test_a_vault_report_that_appears_after_a_first_draft_was_seen_stops_the_publish(env):
    go(env, plan=True)
    env["vault"].mkdir(parents=True)
    vault_report(env).write_text("someone created the report meanwhile\n", encoding="utf-8")
    with pytest.raises(publish.PublishError, match="checkout"):
        go(env)
    assert vault_report(env).read_text(encoding="utf-8") == "someone created the report meanwhile\n"


def test_a_failed_publish_keeps_the_draft_and_leaves_the_vault_report_unchanged(env, monkeypatch):
    go(env)
    redraft(env, report_md().replace("まとめ。", "失敗するはずのまとめ。"))
    before, mine = vault_report(env).read_bytes(), draft(env).read_bytes()
    real, n = publish._place_file, {"calls": 0}

    def flaky(staged, dest):
        n["calls"] += 1
        raise OSError("disk full (injected)")

    monkeypatch.setattr(publish, "_place_file", flaky)
    with pytest.raises(publish.PublishError, match="injected"):
        go(env)
    assert vault_report(env).read_bytes() == before and draft(env).read_bytes() == mine


def test_a_report_check_failure_keeps_the_draft_and_leaves_the_vault_report_unchanged(env):
    go(env)
    redraft(env, report_md(claims=[("x", "確認済み", f"{TOPIC}#1", "text that is nowhere")]))
    before, mine = vault_report(env).read_bytes(), draft(env).read_bytes()
    with pytest.raises(publish.PublishError, match="引用"):
        go(env)
    assert vault_report(env).read_bytes() == before and draft(env).read_bytes() == mine


# --- the base is bound to the draft itself (first-line marker) ------------------------------------------------

MARK = "<!-- own-research-route:draft base={} -->"


def test_regression_a_rewritten_draft_without_the_marker_cannot_overwrite_the_vault_report(env):
    """the hole: checkout, delete the draft by hand, write a new one from scratch, publish -> must stop."""
    go(env)
    publish.checkout(TOPIC, env["loc"])
    draft(env).unlink()
    draft(env).write_text(report_md().replace("まとめ。", "ゼロから書き直したまとめ。"), encoding="utf-8")
    before = vault_report(env).read_bytes()
    with pytest.raises(publish.PublishError, match="checkout"):
        go(env)
    assert vault_report(env).read_bytes() == before and draft(env).exists()


def test_a_marker_whose_base_matches_the_current_vault_report_publishes_and_the_marker_never_reaches_the_vault(env):
    go(env)
    redraft(env, report_md().replace("まとめ。", "マーカー付きのまとめ。"))
    go(env)
    out = vault_report(env).read_bytes()
    assert b"own-research-route:draft" not in out
    assert out == report_md().replace("まとめ。", "マーカー付きのまとめ。").encode("utf-8")
    assert not draft(env).exists()


def test_a_marker_with_a_stale_base_stops(env):
    go(env)
    publish.checkout(TOPIC, env["loc"])
    human_edit_vault(env)
    before = vault_report(env).read_bytes()
    with pytest.raises(publish.PublishError, match="変わった"):
        go(env)
    assert vault_report(env).read_bytes() == before


def test_a_marker_but_the_vault_report_is_gone_stops(env):
    go(env)
    publish.checkout(TOPIC, env["loc"])
    vault_report(env).unlink()
    with pytest.raises(publish.PublishError, match="vault の調査報告書が無い|無くなった"):
        go(env)
    assert not vault_report(env).exists() and draft(env).exists()


@pytest.mark.parametrize(
    "first_line",
    [
        "<!-- own-research-route:draft base=abc -->",  # bad hex (too short)
        "<!-- own-research-route:draft base=" + "G" * 64 + " -->",  # not hex
        "<!-- own-research-route:draft base=" + "A" * 64 + " -->",  # upper case
        "<!-- own-research-route:draft base=" + "a" * 64 + " --> trailing",  # wrong shape
        "<!-- own-research-route:draft -->",  # no base
        "<!--own-research-route:draft base=" + "a" * 64 + " -->",  # wrong spacing
    ],
)
def test_a_malformed_marker_stops_and_is_never_published_as_text(env, first_line):
    draft(env).write_text(first_line + "\n" + report_md(), encoding="utf-8")
    with pytest.raises(publish.PublishError, match="マーカー"):
        go(env)
    assert vault_files(env) == [] and draft(env).exists()


def test_a_marker_that_is_not_on_line_one_stops(env):
    draft(env).write_text(report_md() + "\n" + MARK.format("a" * 64) + "\n", encoding="utf-8")
    with pytest.raises(publish.PublishError, match="マーカー"):
        go(env)
    assert vault_files(env) == []


def test_a_marker_after_a_blank_first_line_stops(env):
    draft(env).write_text("\n" + MARK.format("a" * 64) + "\n" + report_md(), encoding="utf-8")
    with pytest.raises(publish.PublishError, match="マーカー"):
        go(env)
    assert vault_files(env) == []


def test_a_second_marker_line_below_a_valid_one_stops(env):
    go(env)
    publish.checkout(TOPIC, env["loc"])
    draft(env).write_bytes(draft(env).read_bytes() + b"\n" + MARK.format("b" * 64).encode() + b"\n")
    before = vault_report(env).read_bytes()
    with pytest.raises(publish.PublishError, match="マーカー"):
        go(env)
    assert vault_report(env).read_bytes() == before


def test_plan_stops_on_a_malformed_marker_too(env):
    draft(env).write_text("<!-- own-research-route:draft base=zz -->\n" + report_md(), encoding="utf-8")
    with pytest.raises(publish.PublishError, match="マーカー"):
        go(env, plan=True)


def test_plan_and_checks_use_the_draft_body_without_the_marker(env):
    go(env)
    redraft(env, report_md())
    go(env, plan=True)
    assert entry(env, f"{TOPIC}.md")["sha256"] == sha(report_md().encode("utf-8"))  # the body, not marker+body
    assert not (env["vault"] / "report.draft.md").exists()


def test_checkout_stops_on_a_draft_with_a_malformed_marker_and_does_not_overwrite_it(env):
    go(env)
    draft(env).write_text("<!-- own-research-route:draft base=zz -->\n" + report_md(), encoding="utf-8")
    mine = draft(env).read_bytes()
    with pytest.raises(publish.PublishError, match="マーカー"):
        publish.checkout(TOPIC, env["loc"])
    assert draft(env).read_bytes() == mine


def test_checkout_of_a_same_body_draft_with_a_stale_marker_stops_without_overwriting(env):
    go(env)
    publish.checkout(TOPIC, env["loc"])
    draft(env).write_bytes(draft_bytes("f" * 64, vault_report(env).read_bytes()))  # same body, wrong base
    mine = draft(env).read_bytes()
    with pytest.raises(publish.PublishError, match="ドラフト"):
        publish.checkout(TOPIC, env["loc"])
    assert draft(env).read_bytes() == mine


def test_checkout_of_a_same_body_draft_without_a_marker_stops_without_overwriting(env):
    go(env)
    draft(env).write_bytes(vault_report(env).read_bytes())
    mine = draft(env).read_bytes()
    with pytest.raises(publish.PublishError, match="ドラフト"):
        publish.checkout(TOPIC, env["loc"])
    assert draft(env).read_bytes() == mine


# --- no draft: a sources-only publish -------------------------------------------------------------------

def test_without_a_draft_the_vault_report_is_left_byte_identical_and_the_output_says_so(env):
    go(env)
    before = vault_report(env).read_bytes()
    body = b"# Gamma\n\nanother source\n"
    (env["work"] / "sources" / "g.md").write_bytes(body)
    with (env["work"] / "fetch-log.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(ok_row("g", "g.md", body)) + "\n")
    res = go(env)
    assert vault_report(env).read_bytes() == before
    assert "sources/g.md" in res.placed and f"{TOPIC}.md" not in res.placed
    assert res.report_source == "vault" and "そのまま" in res.report_note


def test_a_human_edited_vault_report_is_simply_the_truth_for_a_sources_only_publish(env):
    go(env)
    human_edit_vault(env)
    edited = vault_report(env).read_bytes()
    go(env)  # must not stop
    assert vault_report(env).read_bytes() == edited
    assert load_map(env)["report_digest"] == sha(edited)


def test_a_sources_only_publish_runs_the_report_checks_against_the_vault_report(env):
    go(env)
    vault_report(env).write_text(report_md(claims=[("x", "確認済み", f"{TOPIC}#1", "text that is nowhere")]), encoding="utf-8")
    broken = vault_report(env).read_bytes()
    with pytest.raises(publish.PublishError, match="引用"):
        go(env)
    assert vault_report(env).read_bytes() == broken


def test_no_draft_and_no_vault_report_stops_a_real_run(env):
    draft(env).unlink()
    with pytest.raises(publish.PublishError, match="調査報告書"):
        go(env)
    assert vault_files(env) == []


# --- plan / legacy ----------------------------------------------------------------------------------------------

def test_plan_reads_the_draft_when_present_and_otherwise_the_vault_report_and_never_writes_the_vault(env):
    go(env, plan=True)
    assert not env["vault"].exists()
    assert entry(env, f"{TOPIC}.md")["status"] == "planned" and draft(env).exists()
    go(env)
    go(env, plan=True)
    e = entry(env, f"{TOPIC}.md")
    assert e["status"] == "published" and e["sha256"] == sha(vault_report(env).read_bytes())
    assert "draft_base" not in load_map(env)


def test_an_old_map_that_still_has_draft_base_is_read_without_using_it_and_the_key_disappears(env):
    go(env)
    m = load_map(env)
    m["draft_base"] = "0" * 64  # a stale key from the previous layout
    (env["work"] / "publish-map.json").write_text(json.dumps(m), encoding="utf-8")
    redraft(env, report_md().replace("まとめ。", "新しいまとめ。"))
    go(env)  # the marker in the draft decides, not the map
    assert "新しいまとめ。" in vault_report(env).read_text(encoding="utf-8")
    assert "draft_base" not in load_map(env)


def test_a_legacy_report_md_is_never_read_warned_about_and_not_deleted(env):
    legacy = env["work"] / "report.md"
    legacy.write_text("old layout, not a valid report\n", encoding="utf-8")
    res = go(env)  # the draft is published; the legacy file plays no part
    assert vault_report(env).read_bytes() == report_md().encode("utf-8")
    assert any("report.md" in w and "無視" in w for w in res.warnings)
    assert legacy.read_text(encoding="utf-8") == "old layout, not a valid report\n"
    res = go(env, plan=True)  # sources-only world: still ignored, still warned once
    assert sum("report.md" in w for w in res.warnings) == 1


def test_a_legacy_report_md_alone_is_not_a_report(env):
    draft(env).unlink()
    (env["work"] / "report.md").write_text(report_md(), encoding="utf-8")
    with pytest.raises(publish.PublishError, match="調査報告書"):
        go(env)
    assert vault_files(env) == []


def test_a_previously_published_file_that_is_now_withheld_stops_the_publish_and_is_not_deleted(env):
    # the report would say "not in the vault" while the vault still holds it: stop instead of a warning lost among others
    go(env)
    redraft(env, report_md(extra="- a.md は vault に出していない\n", claims=[("b", "確認済み", f"{TOPIC}#2", "pdf text about beta")]))
    before = (env["vault"] / f"{TOPIC}.md").read_bytes()
    with pytest.raises(publish.PublishError, match="sources/a.md"):
        go(env, hold=["a.md"])
    assert (env["vault"] / "sources" / "a.md").exists()  # never deleted by the skill
    assert (env["vault"] / f"{TOPIC}.md").read_bytes() == before  # nothing written
    assert (env["work"] / "report.draft.md").exists()  # the draft is kept for the retry


def test_a_scanner_verdict_that_flips_to_withheld_stops_when_the_vault_already_has_the_file(env):
    # vibe-guard's judge can clear a hit on one run and keep it on the next
    go(env)
    env["scanner"] = fake_scanner(env["tmp"], deny=["alpha body"])
    redraft(env, report_md(extra="- a.md は vault に出していない\n", claims=[("b", "確認済み", f"{TOPIC}#2", "pdf text about beta")]))
    with pytest.raises(publish.PublishError, match="vault に既にある"):
        go(env)
    assert (env["vault"] / "sources" / "a.md").exists()


def test_once_the_human_removes_it_from_the_vault_the_publish_goes_through(env):
    go(env)
    env["scanner"] = fake_scanner(env["tmp"], deny=["alpha body"])
    redraft(env, report_md(extra="- a.md は vault に出していない\n", claims=[("b", "確認済み", f"{TOPIC}#2", "pdf text about beta")]))
    (env["vault"] / "sources" / "a.md").unlink()
    go(env)
    assert "sources/a.md" not in vault_files(env)


def test_a_scanner_hit_stays_withheld_on_later_runs_even_if_the_scanner_then_passes(env):
    # vibe-guard's judge can clear a hit on a later run; the file must not slip into the vault on that run
    env["scanner"] = fake_scanner(env["tmp"], deny=["alpha body"])
    (env["work"] / "report.draft.md").write_text(
        report_md(claims=[("b", "確認済み", f"{TOPIC}#2", "pdf text about beta")], extra="- a.md は vault に出していない\n"), encoding="utf-8"
    )
    go(env)
    env["scanner"] = fake_scanner(env["tmp"])  # now passes everything
    go(env)  # no draft: originals only
    assert "sources/a.md" not in vault_files(env)
    e = entry(env, "sources/a.md")
    assert e["status"] == "withheld" and e["reason"] == "scanner"
    go(env, plan=True)
    assert entry(env, "sources/a.md")["reason"] == "scanner"


def test_release_lifts_the_carried_over_hit_but_the_scan_still_runs(env):
    env["scanner"] = fake_scanner(env["tmp"], deny=["alpha body"])
    (env["work"] / "report.draft.md").write_text(
        report_md(claims=[("b", "確認済み", f"{TOPIC}#2", "pdf text about beta")], extra="- a.md は vault に出していない\n"), encoding="utf-8"
    )
    go(env)
    go(env, release=["a.md"])  # the scanner still hits: still withheld
    assert "sources/a.md" not in vault_files(env)
    env["scanner"] = fake_scanner(env["tmp"])
    redraft(env, report_md(claims=[("b", "確認済み", f"{TOPIC}#2", "pdf text about beta")]))
    go(env, release=["a.md"])  # the human decided, and the scan passes now
    assert "sources/a.md" in vault_files(env)


def test_a_report_that_says_a_published_file_is_not_in_the_vault_stops(env):
    (env["work"] / "report.draft.md").write_text(
        report_md(claims=[("b", "確認済み", f"{TOPIC}#2", "pdf text about beta")], extra="- a.md は vault に出していない\n"), encoding="utf-8"
    )
    with pytest.raises(publish.PublishError, match="a.md"):
        go(env)
    assert vault_files(env) == []


def test_plan_only_warns_about_a_withheld_file_already_in_the_vault(env):
    go(env)
    env["scanner"] = fake_scanner(env["tmp"], deny=["alpha body"])
    res = go(env, plan=True)
    assert any("sources/a.md" in w and "vault に既にある" in w for w in res.warnings)


# --- report check is part of publish -------------------------------------------------------------

def test_a_confirmed_claim_whose_quote_is_not_in_the_source_blocks_the_publish(env):
    (env["work"] / "report.draft.md").write_text(report_md(claims=[("x", "確認済み", f"{TOPIC}#1", "text that is nowhere")]), encoding="utf-8")
    with pytest.raises(publish.PublishError, match="引用"):
        go(env)
    assert vault_files(env) == []


def test_a_withheld_file_the_report_does_not_mention_blocks_the_publish(env):
    env["scanner"] = fake_scanner(env["tmp"], deny=["alpha body"])
    (env["work"] / "report.draft.md").write_text(report_md(claims=[("b", "確認済み", f"{TOPIC}#2", "pdf text about beta")]), encoding="utf-8")
    with pytest.raises(publish.PublishError, match="a.md"):
        go(env)
    assert vault_files(env) == []




# --- plan mode ----------------------------------------------------------------------------------------

def test_plan_writes_the_map_and_touches_nothing_in_the_vault(env):
    (env["work"] / "report.draft.md").unlink()  # the report is written after the plan
    res = go(env, plan=True)
    assert not env["vault"].exists()
    m = load_map(env)
    assert {e["status"] for e in m["entries"]} == {"planned"}
    assert {e["file"]: e["source_id"] for e in m["entries"]}["sources/a.md"] == f"{TOPIC}#1"
    assert res.placed == []


def test_plan_after_publish_keeps_published_status(env):
    go(env)
    go(env, plan=True)
    assert {e["status"] for e in load_map(env)["entries"]} == {"published"}


# --- lock and CLI --------------------------------------------------------------------------------------

def test_a_second_writer_on_the_same_topic_is_stopped(env):
    with topic_lock.TopicLock(env["work"]):
        with pytest.raises(topic_lock.LockError, match="書き込み中"):
            go(env)
    assert vault_files(env) == []


def run_cli(env, *args, scanner=True):
    e = {**os.environ, "OBSIDIAN_DATA_ROOT": str(env["root"])}
    cmd = [sys.executable, str(CLI), TOPIC, *map(str, args)]
    if scanner:
        cmd += ["--scanner", env["scanner"]]
    return subprocess.run(cmd, capture_output=True, text=True, env=e)


def test_cli_happy_path_exit_zero_and_prints_withheld(env):
    _add_user_browser_source(env)
    (env["work"] / "report.draft.md").write_text(report_md(extra="- ub.md は vault に出していない\n"), encoding="utf-8")
    r = run_cli(env)
    assert r.returncode == 0, r.stderr
    assert "ub.md" in r.stdout and "ask-first" in r.stdout


def test_cli_failure_exits_one_with_a_message(env):
    (env["work"] / "sources" / "a.md").write_bytes(b"tampered\n")
    r = run_cli(env)
    assert r.returncode == 1 and "sha256" in r.stderr


def test_cli_missing_scanner_exits_nonzero(env):
    r = subprocess.run(
        [sys.executable, str(CLI), TOPIC, "--scanner", "no-such-scanner-binary"],
        capture_output=True, text=True, env={**os.environ, "OBSIDIAN_DATA_ROOT": str(env["root"])},
    )
    assert r.returncode == 1 and "検査器" in r.stderr
    assert vault_files(env) == []


def test_cli_scanner_comes_from_the_environment_too(env):
    r = subprocess.run(
        [sys.executable, str(CLI), TOPIC],
        capture_output=True, text=True, env={**os.environ, "OBSIDIAN_DATA_ROOT": str(env["root"]), "RESEARCH_ROUTE_SCANNER": env["scanner"]},
    )
    assert r.returncode == 0, r.stderr


def test_cli_unresolvable_root_exits_nonzero(env):
    e = {k: v for k, v in os.environ.items() if k != "OBSIDIAN_DATA_ROOT"}
    e["HOME"] = str(env["tmp"] / "emptyhome")
    (env["tmp"] / "emptyhome").mkdir()
    r = subprocess.run([sys.executable, str(CLI), TOPIC, "--scanner", env["scanner"]], capture_output=True, text=True, env=e)
    assert r.returncode == 1 and "解決できない" in r.stderr


def test_cli_checkout_then_publish_cycle_and_exit_codes(env):
    assert run_cli(env).returncode == 0
    assert not draft(env).exists()
    r = run_cli(env, "--checkout", scanner=False)
    assert r.returncode == 0, r.stderr
    assert draft_parts(env)[1] == vault_report(env).read_bytes()
    r = run_cli(env, "--checkout", scanner=False)  # identical draft: say so, exit 0
    assert r.returncode == 0 and "同じ" in r.stdout
    draft(env).write_text(draft(env).read_text(encoding="utf-8").replace("結果。", "結果を足した。"), encoding="utf-8")
    r = run_cli(env, "--checkout", scanner=False)  # differing draft: stop
    assert r.returncode == 1 and "ドラフト" in r.stderr
    assert run_cli(env).returncode == 0 and not draft(env).exists()


def test_cli_checkout_without_a_vault_report_exits_nonzero(env):
    draft(env).unlink()
    r = run_cli(env, "--checkout", scanner=False)
    assert r.returncode == 1 and "report-template" in r.stderr


def test_cli_sources_only_publish_says_the_report_was_left_as_is_and_a_legacy_file_warns(env):
    assert run_cli(env).returncode == 0
    (env["work"] / "report.md").write_text("legacy\n", encoding="utf-8")
    r = run_cli(env)
    assert r.returncode == 0, r.stderr
    assert "そのまま" in r.stdout and "WARN" in r.stdout and "report.md" in r.stdout
