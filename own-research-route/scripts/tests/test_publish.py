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


def entry(env, file):
    return next(e for e in load_map(env)["entries"] if e["file"] == file)


# --- what is published --------------------------------------------------------------------------

def test_publishes_the_allowlisted_kinds_byte_for_byte(env):
    go(env)
    assert vault_files(env) == sorted([f"{TOPIC}.md", "sources/a.md", "sources/b.pdf-text.md", "sources/gemini-report-x.md"])
    assert (env["vault"] / "sources" / "a.md").read_bytes() == A_BODY
    assert (env["vault"] / "sources" / "b.pdf-text.md").read_bytes() == B_TXT  # promoted from .txt without changing a byte
    assert (env["vault"] / "sources" / "gemini-report-x.md").read_bytes() == G_BODY
    assert (env["vault"] / f"{TOPIC}.md").read_bytes() == (env["work"] / "report.md").read_bytes()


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
    (env["work"] / "report.md").write_text(report_md(extra="- sources/c.txt は vault に出していない\n"), encoding="utf-8")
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
    (env["work"] / "report.md").write_text(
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
    (env["work"] / "report.md").write_text(report_md(extra="- fm.md は vault に出していない\n"), encoding="utf-8")
    go(env)
    e = entry(env, "sources/fm.md")
    assert e["status"] == "withheld" and e["reason"] == "frontmatter-start"
    assert "sources/fm.md" not in vault_files(env)


def test_leading_frontmatter_with_project_key_is_withheld_with_its_own_reason(env):
    body = b"---\nproject : [[x]]\n---\nbody\n"
    (env["work"] / "sources" / "pj.md").write_bytes(body)
    with (env["work"] / "fetch-log.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(ok_row("pj", "pj.md", body)) + "\n")
    (env["work"] / "report.md").write_text(report_md(extra="- pj.md は vault に出していない\n"), encoding="utf-8")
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


def test_a_single_horizontal_rule_is_not_even_a_warning(env):
    body = b"intro\n\n---\n\nrest\n"
    (env["work"] / "sources" / "one.md").write_bytes(body)
    with (env["work"] / "fetch-log.jsonl").open("a", encoding="utf-8") as f:
        f.write(json.dumps(ok_row("one", "one.md", body)) + "\n")
    go(env)
    assert entry(env, "sources/one.md")["warnings"] == []


def test_report_with_a_project_frontmatter_key_stops_the_run(env):
    (env["work"] / "report.md").write_text(report_md(front={"project": "[[x]]"}), encoding="utf-8")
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
    (env["work"] / "report.md").write_text(report_md(extra="- ub.md は vault に出していない\n"), encoding="utf-8")
    go(env)
    e = entry(env, "sources/ub.md")
    assert e["status"] == "withheld" and e["reason"] == "ask-first"
    assert entry(env, "sources/gemini-report-x.md")["status"] == "published"  # it was ingested via user-browser too


def test_release_publishes_an_ask_first_source(env):
    _add_user_browser_source(env)
    go(env, release=["ub.md"])
    assert "sources/ub.md" in vault_files(env)


def test_hold_withholds_a_named_file_and_release_lifts_it(env):
    (env["work"] / "report.md").write_text(report_md(extra="- a.md は vault に出していない\n", claims=[("b", "確認済み", f"{TOPIC}#2", "pdf text about beta")]), encoding="utf-8")
    go(env, hold=["a.md"])
    assert entry(env, "sources/a.md")["reason"] == "ask-first" and "sources/a.md" not in vault_files(env)
    (env["work"] / "report.md").write_text(report_md(), encoding="utf-8")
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
    r = by_file["report.md"]
    assert r["kind"] == "調査報告書" and r["vault_path"] == f"{TOPIC}.md" and r["source_id"] is None and r["status"] == "published"
    assert m["report_digest"] == sha((env["work"] / "report.md").read_bytes())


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


def test_changed_work_report_updates_the_vault_report_when_the_vault_copy_is_untouched(env):
    go(env)
    new = report_md().replace("まとめ。", "まとめを直した。")
    (env["work"] / "report.md").write_text(new, encoding="utf-8")
    go(env)
    assert (env["vault"] / f"{TOPIC}.md").read_text(encoding="utf-8") == new


def test_human_edited_vault_report_is_never_overwritten(env):
    go(env)
    vault_report = env["vault"] / f"{TOPIC}.md"
    vault_report.write_text(vault_report.read_text(encoding="utf-8") + "\n人が Obsidian で足した一文。\n", encoding="utf-8")
    edited = vault_report.read_bytes()
    (env["work"] / "report.md").write_text(report_md().replace("まとめ。", "別のまとめ。"), encoding="utf-8")
    with pytest.raises(publish.PublishError, match="人が直した"):
        go(env)
    assert vault_report.read_bytes() == edited


def test_an_unknown_vault_report_without_a_record_is_not_overwritten(env):
    env["vault"].mkdir(parents=True)
    (env["vault"] / f"{TOPIC}.md").write_text("not written by this skill\n", encoding="utf-8")
    with pytest.raises(publish.PublishError, match="人が直した"):
        go(env)
    assert (env["vault"] / f"{TOPIC}.md").read_text(encoding="utf-8") == "not written by this skill\n"


def test_a_previously_published_file_that_is_now_withheld_is_warned_about_not_deleted(env):
    go(env)
    (env["work"] / "report.md").write_text(report_md(extra="- a.md は vault に出していない\n", claims=[("b", "確認済み", f"{TOPIC}#2", "pdf text about beta")]), encoding="utf-8")
    res = go(env, hold=["a.md"])
    assert (env["vault"] / "sources" / "a.md").exists()
    assert any("a.md" in w for w in res.warnings)


# --- report check is part of publish -------------------------------------------------------------

def test_a_confirmed_claim_whose_quote_is_not_in_the_source_blocks_the_publish(env):
    (env["work"] / "report.md").write_text(report_md(claims=[("x", "確認済み", f"{TOPIC}#1", "text that is nowhere")]), encoding="utf-8")
    with pytest.raises(publish.PublishError, match="引用"):
        go(env)
    assert vault_files(env) == []


def test_a_withheld_file_the_report_does_not_mention_blocks_the_publish(env):
    env["scanner"] = fake_scanner(env["tmp"], deny=["alpha body"])
    (env["work"] / "report.md").write_text(report_md(claims=[("b", "確認済み", f"{TOPIC}#2", "pdf text about beta")]), encoding="utf-8")
    with pytest.raises(publish.PublishError, match="a.md"):
        go(env)
    assert vault_files(env) == []


def test_missing_report_stops_a_real_run(env):
    (env["work"] / "report.md").unlink()
    with pytest.raises(publish.PublishError, match="report.md"):
        go(env)


# --- plan mode ----------------------------------------------------------------------------------------

def test_plan_writes_the_map_and_touches_nothing_in_the_vault(env):
    (env["work"] / "report.md").unlink()  # the report is written after the plan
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
    (env["work"] / "report.md").write_text(report_md(extra="- ub.md は vault に出していない\n"), encoding="utf-8")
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
