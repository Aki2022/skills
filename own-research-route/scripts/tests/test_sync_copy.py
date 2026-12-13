"""sync_copy.py: the repo copy (写し) is a defined transform of the vault report. Each state is fixed by a test:
no copy -> create; unchanged copy and source -> no write; changed source -> rewrite and say it was stale; copy edited in the
repo -> stop, never overwrite; same-name file without the envelope -> stop; the copy never contains a Gemini conversation URL
or a vault-relative source link. Public / unknown / collaborator repos ask first unless the approval equals the push destination."""

import hashlib
import json
import os
import re
import stat
import subprocess
import sys

import pytest

from _common import split_draft
from conftest import SCRIPTS, TOPIC, fake_scanner, make_data_root, report_md, standard_work
import locations
import publish
import repo_policy
import sync_copy
import topic_lock

CLI = SCRIPTS / "sync_copy.py"
DEST = "github.com/o/r"
EXTRA = (
    "- 根拠は [alpha](sources/a.md) と [[sources/b.pdf-text|beta]]、生成レポート [gen](sources/gemini-report-x.md)\n"
    "- 会話 https://gemini.google.com/app/abc123 と [会話](https://gemini.google.com/app/xyz789) は載せない\n"
)


def sha(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


def private_ok(repo_dir, **kw):
    return ("private", False)


def dest_ok(repo_dir, **kw):
    return DEST


@pytest.fixture
def env(tmp_path):
    root = make_data_root(tmp_path)
    work = standard_work(tmp_path, root, draft=report_md(extra=EXTRA))
    loc = locations.validate_root(root)
    publish.run(TOPIC, loc, scanner=fake_scanner(tmp_path))
    repo = tmp_path / "repo"
    repo.mkdir()
    subprocess.run(["git", "init", "-q", str(repo)], check=True)
    return {"root": root, "work": work, "loc": loc, "vault": loc.vault_root / TOPIC, "repo": repo, "copy": repo / "research" / f"{TOPIC}.md", "tmp": tmp_path}


def sync(env, **kw):
    kw.setdefault("lookup", private_ok)
    kw.setdefault("destination", dest_ok)
    return sync_copy.run(TOPIC, env["loc"], env["repo"], **kw)


def vault_report(env):
    return env["vault"] / f"{TOPIC}.md"


# --- create -------------------------------------------------------------------------------------

def test_creates_the_copy_with_an_envelope(env):
    res = sync(env)
    assert res.code == sync_copy.OK and "作った" in res.message
    text = env["copy"].read_text(encoding="utf-8")
    env_info = sync_copy.parse_copy(text)
    assert env_info.source == f"vault/research/{TOPIC}/{TOPIC}.md"
    assert env_info.source_sha256 == sha(vault_report(env).read_bytes())
    assert env_info.copy_body_sha256 == sha(env_info.body.encode("utf-8"))
    assert text.startswith(sync_copy.MARKER)
    assert "写し" in text.split("\n\n", 1)[0]


def test_source_links_become_id_and_original_url_and_no_vault_link_remains(env):
    sync(env)
    body = env["copy"].read_text(encoding="utf-8")
    assert f"[{TOPIC}#1](https://example.com/a)" in body
    assert f"[{TOPIC}#2](https://example.com/b.pdf)" in body  # the wikilink form too
    assert "sources/a.md" not in body.split("## 未解決の点", 1)[1].split("##", 1)[0]
    assert not re.search(r"\]\(\s*<?sources/|\[\[sources/", body)


def test_generated_report_link_carries_no_url(env):
    sync(env)
    body = env["copy"].read_text(encoding="utf-8")
    assert f"{TOPIC}#3（生成レポート）" in body
    assert "gemini-report" not in body.split("\n\n", 1)[1].split("## 未解決の点")[1].split("##")[0]


def test_gemini_conversation_url_is_replaced_everywhere(env):
    sync(env)
    body = env["copy"].read_text(encoding="utf-8")
    assert "gemini.google.com" not in body
    assert body.count("（vault の調査報告書を参照）") == 2


def test_link_to_a_source_not_in_the_map_stops_and_writes_nothing(env):
    vault_report(env).write_text(vault_report(env).read_text(encoding="utf-8") + "\n[x](sources/unknown.md)\n", encoding="utf-8")
    res = sync(env)
    assert res.code == sync_copy.ERROR and "unknown.md" in res.message
    assert not env["copy"].exists()


def test_link_to_a_withheld_source_stops(env):
    m = json.loads((env["work"] / "publish-map.json").read_text(encoding="utf-8"))
    for e in m["entries"]:
        if e["file"] == "sources/a.md":
            e["status"], e["vault_path"], e["reason"] = "withheld", None, "scanner"
    (env["work"] / "publish-map.json").write_text(json.dumps(m), encoding="utf-8")
    res = sync(env)
    assert res.code == sync_copy.ERROR and not env["copy"].exists()


# --- unchanged / stale ----------------------------------------------------------------------------

def test_unchanged_copy_and_source_means_no_write(env):
    sync(env)
    before = (env["copy"].stat().st_mtime_ns, env["copy"].read_bytes())
    res = sync(env)
    assert res.code == sync_copy.OK and "最新" in res.message
    assert (env["copy"].stat().st_mtime_ns, env["copy"].read_bytes()) == before


def test_changed_vault_report_rewrites_and_says_it_was_stale(env):
    sync(env)
    vault_report(env).write_text(vault_report(env).read_text(encoding="utf-8").replace("まとめ。", "人が直したまとめ。"), encoding="utf-8")
    res = sync(env)
    assert res.code == sync_copy.OK and "古かった" in res.message
    text = env["copy"].read_text(encoding="utf-8")
    assert "人が直したまとめ。" in text
    assert sync_copy.parse_copy(text).source_sha256 == sha(vault_report(env).read_bytes())


# --- edited / foreign -------------------------------------------------------------------------------

def test_a_copy_edited_in_the_repo_is_not_overwritten(env):
    sync(env)
    env["copy"].write_text(env["copy"].read_text(encoding="utf-8") + "\n repo で足した行\n", encoding="utf-8")
    edited = env["copy"].read_bytes()
    res = sync(env)
    assert res.code == sync_copy.EDITED and "直接直され" in res.message
    assert env["copy"].read_bytes() == edited


def test_edited_copy_wins_over_a_changed_source(env):
    sync(env)
    env["copy"].write_text(env["copy"].read_text(encoding="utf-8") + "x\n", encoding="utf-8")
    vault_report(env).write_text(vault_report(env).read_text(encoding="utf-8") + "\n更新\n", encoding="utf-8")
    edited = env["copy"].read_bytes()
    assert sync(env).code == sync_copy.EDITED
    assert env["copy"].read_bytes() == edited


def test_a_damaged_envelope_counts_as_edited(env):
    sync(env)
    env["copy"].write_text(env["copy"].read_text(encoding="utf-8").replace("source_sha256", "source_sha"), encoding="utf-8")
    assert sync(env).code == sync_copy.EDITED


def test_a_same_name_file_without_the_envelope_is_not_overwritten(env):
    env["copy"].parent.mkdir(parents=True)
    env["copy"].write_text("# my own notes\n", encoding="utf-8")
    res = sync(env)
    assert res.code == sync_copy.FOREIGN and "印" in res.message
    assert env["copy"].read_text(encoding="utf-8") == "# my own notes\n"


def test_a_symlink_at_the_copy_path_is_foreign(env):
    env["copy"].parent.mkdir(parents=True)
    target = env["tmp"] / "elsewhere.md"
    target.write_text("x", encoding="utf-8")
    env["copy"].symlink_to(target)
    assert sync(env).code == sync_copy.FOREIGN
    assert target.read_text(encoding="utf-8") == "x"


# --- destination policy ---------------------------------------------------------------------------------

@pytest.mark.parametrize("state", [("public", False), ("public", True), ("private", True), ("private", None), ("unknown", None)])
def test_public_unknown_or_shared_repos_ask_first_and_write_nothing(env, state):
    res = sync(env, lookup=lambda d, **k: state)
    assert res.code == sync_copy.ASK_FIRST and DEST in res.message
    assert not env["copy"].exists()


def test_unknown_push_destination_asks_first(env):
    assert sync(env, destination=lambda d, **k: None).code == sync_copy.ASK_FIRST
    assert not env["copy"].exists()


def test_exact_approval_lets_a_public_repo_through(env):
    assert sync(env, lookup=lambda d, **k: ("public", None), approved=DEST).code == sync_copy.OK
    assert env["copy"].exists()


def test_a_different_approval_still_asks(env):
    assert sync(env, lookup=lambda d, **k: ("public", None), approved="github.com/o/other").code == sync_copy.ASK_FIRST


def test_the_lookup_targets_the_push_destination(env):
    seen = {}

    def lookup(d, **k):
        seen.update(k)
        return ("private", False)

    sync(env, lookup=lookup)
    assert seen.get("slug") == "o/r"


# --- check mode ---------------------------------------------------------------------------------------------

def never(*a, **k):
    raise AssertionError("check mode must not consult gh/git")


def test_check_reports_each_state_with_its_own_exit_code_and_writes_nothing(env):
    kw = dict(check=True, lookup=never, destination=never)
    assert sync(env, **kw).code == sync_copy.MISSING
    assert not env["copy"].exists()
    sync(env)
    assert sync(env, **kw).code == sync_copy.OK
    vault_report(env).write_text(vault_report(env).read_text(encoding="utf-8") + "\n更新\n", encoding="utf-8")
    assert sync(env, **kw).code == sync_copy.STALE
    sync(env)
    env["copy"].write_text(env["copy"].read_text(encoding="utf-8") + "x\n", encoding="utf-8")
    assert sync(env, **kw).code == sync_copy.EDITED
    env["copy"].write_text("plain\n", encoding="utf-8")
    assert sync(env, **kw).code == sync_copy.FOREIGN
    assert len({sync_copy.OK, sync_copy.STALE, sync_copy.EDITED, sync_copy.MISSING, sync_copy.FOREIGN, sync_copy.ASK_FIRST, sync_copy.ERROR}) == 7


# --- preconditions --------------------------------------------------------------------------------------------

def test_vault_report_missing_stops(env):
    vault_report(env).unlink()
    assert sync(env).code == sync_copy.ERROR


def test_sync_waits_for_publish_to_finish(env):
    (env["work"] / publish.INCOMPLETE_MARKER).write_text("x", encoding="utf-8")
    res = sync(env)
    assert res.code == sync_copy.ERROR and "未完了" in res.message
    (env["work"] / publish.INCOMPLETE_MARKER).unlink()
    (env["work"] / "publish-map.json").unlink()
    assert sync(env).code == sync_copy.ERROR
    assert not env["copy"].exists()


def test_a_repo_inside_the_data_root_is_refused(env):
    inner = env["root"] / "vault" / "somerepo"
    inner.mkdir()
    subprocess.run(["git", "init", "-q", str(inner)], check=True)
    res = sync_copy.run(TOPIC, env["loc"], inner, lookup=private_ok, destination=dest_ok)
    assert res.code == sync_copy.ERROR and "データの根" in res.message


def test_a_second_writer_is_stopped_by_the_topic_lock(env):
    with topic_lock.TopicLock(env["work"]):
        with pytest.raises(topic_lock.LockError):
            sync(env)


def test_the_vault_report_is_never_modified_by_sync(env):
    before = vault_report(env).read_bytes()
    sync(env)
    sync(env, add_repo=True)
    assert vault_report(env).read_bytes() == before


# --- add-repo ---------------------------------------------------------------------------------------------------------

def draft(env):
    return env["work"] / "report.draft.md"


def test_add_repo_without_a_draft_checks_out_and_edits_the_draft_only_and_demands_a_republish(env):
    assert not draft(env).exists()
    res = sync(env, add_repo=True)
    assert res.code == sync_copy.REPUBLISH and f"publish.py {TOPIC}" in res.message
    assert "repos: [repo]" in draft(env).read_text(encoding="utf-8")
    assert "repos: []" in vault_report(env).read_text(encoding="utf-8")  # the vault report is untouched
    assert not env["copy"].exists()  # no sync happens in this step
    base, body = split_draft(draft(env).read_bytes())
    assert base == sha(vault_report(env).read_bytes())  # the base is the marker in the draft
    assert body.startswith(b"---\n") and b"own-research-route:draft" not in body
    assert "draft_base" not in json.loads((env["work"] / "publish-map.json").read_text(encoding="utf-8"))


def test_add_repo_then_publish_then_sync_closes_the_loop(env):
    sync(env, add_repo=True)
    publish.run(TOPIC, env["loc"], scanner=fake_scanner(env["tmp"]))
    assert not draft(env).exists() and "repos: [repo]" in vault_report(env).read_text(encoding="utf-8")
    assert sync(env).code == sync_copy.OK and env["copy"].exists()


def test_add_repo_when_the_vault_report_already_lists_the_repo_creates_no_draft(env):
    sync(env, add_repo=True)
    publish.run(TOPIC, env["loc"], scanner=fake_scanner(env["tmp"]))
    before = vault_report(env).read_bytes()
    res = sync(env, add_repo=True)
    assert res.code == sync_copy.OK and "既に" in res.message
    assert not draft(env).exists() and vault_report(env).read_bytes() == before


def test_add_repo_twice_changes_nothing_the_second_time(env):
    sync(env, add_repo=True)
    before = draft(env).read_bytes()
    res = sync(env, add_repo=True)
    assert res.code == sync_copy.OK and "既に" in res.message
    assert draft(env).read_bytes() == before


def test_add_repo_keeps_existing_repos_in_an_existing_draft(env):
    draft(env).write_text(report_md(extra=EXTRA, repos="[other]"), encoding="utf-8")
    sync(env, add_repo=True)
    assert "repos: [other, repo]" in draft(env).read_text(encoding="utf-8")


def test_add_repo_edits_an_existing_in_progress_draft_in_place(env):
    """an existing draft is edited in place (not re-checked-out): the user's in-progress text survives."""
    draft(env).write_text(report_md(extra=EXTRA).replace("まとめ。", "書きかけ。"), encoding="utf-8")
    sync(env, add_repo=True)
    assert "書きかけ。" in draft(env).read_text(encoding="utf-8")


def test_add_repo_without_a_vault_report_and_without_a_draft_is_an_error(env):
    vault_report(env).unlink()
    res = sync(env, add_repo=True)
    assert res.code == sync_copy.ERROR and not draft(env).exists()


def test_add_repo_from_a_git_worktree_records_the_repository_name_not_the_worktree_folder(env):
    """found in the first real run: inside a linked worktree the top-level folder is the worktree's name."""
    wt = env["tmp"] / "some-worktree-folder"
    subprocess.run(["git", "-C", str(env["repo"]), "worktree", "add", "-q", "--orphan", "-b", "topic", str(wt)], check=True)
    sync_copy.run(TOPIC, env["loc"], wt, add_repo=True, lookup=private_ok, destination=dest_ok)
    text = draft(env).read_text(encoding="utf-8")
    assert "repos: [repo]" in text and "some-worktree-folder" not in text


def test_sync_warns_when_the_vault_report_does_not_list_the_repo(env):
    res = sync(env)
    assert any("repos" in w for w in res.warnings)


# --- CLI (fake gh on PATH, real git) --------------------------------------------------------------------------------------

@pytest.fixture
def cli_env(env):
    subprocess.run(["git", "-C", str(env["repo"]), "remote", "add", "origin", "https://github.com/o/r.git"], check=True)
    bindir = env["tmp"] / "bin"
    bindir.mkdir()
    gh = bindir / "gh"
    gh.write_text(
        f"#!{sys.executable}\nimport sys, json\n"
        "a = sys.argv[1:]\n"
        "if a[:2] == ['repo', 'view']:\n"
        "    print(json.dumps({'visibility': 'PUBLIC', 'nameWithOwner': 'o/r'}))\n"
        "elif a[0] == 'api':\n    print('1')\n"
        "else:\n    sys.exit(1)\n",
        encoding="utf-8",
    )
    gh.chmod(gh.stat().st_mode | stat.S_IXUSR)
    env["env"] = {**os.environ, "OBSIDIAN_DATA_ROOT": str(env["root"]), "PATH": f"{bindir}{os.pathsep}{os.environ['PATH']}"}
    return env


def run_cli(env, *args):
    return subprocess.run([sys.executable, str(CLI), TOPIC, "--repo", str(env["repo"]), *map(str, args)], capture_output=True, text=True, env=env["env"])


def test_cli_public_repo_exits_3_ask_first_then_exact_approval_writes(cli_env):
    r = run_cli(cli_env)
    assert r.returncode == 3 and "github.com/o/r" in r.stdout + r.stderr
    assert not cli_env["copy"].exists()
    r = run_cli(cli_env, "--approved", "github.com/o/other")
    assert r.returncode == 3
    r = run_cli(cli_env, "--approved", "github.com/o/r")
    assert r.returncode == 0, r.stderr
    assert cli_env["copy"].exists()


def test_cli_check_mode_exit_codes(cli_env):
    assert run_cli(cli_env, "--check").returncode == sync_copy.MISSING
    assert run_cli(cli_env, "--approved", "github.com/o/r").returncode == 0
    assert run_cli(cli_env, "--check").returncode == sync_copy.OK


def test_cli_add_repo_exit_code(cli_env):
    assert run_cli(cli_env, "--add-repo").returncode == sync_copy.REPUBLISH


def test_cli_not_a_git_repo_is_an_error(cli_env, tmp_path):
    plain = tmp_path / "plain"
    plain.mkdir()
    r = subprocess.run(
        [sys.executable, str(CLI), TOPIC, "--repo", str(plain), "--check"], capture_output=True, text=True,
        env={**cli_env["env"], "GIT_CEILING_DIRECTORIES": str(tmp_path)},
    )
    assert r.returncode == 1


def test_add_repo_keeps_the_marker_line_first_and_edits_only_the_body(env):
    sync(env, add_repo=True)
    raw = draft(env).read_bytes()
    base, body = split_draft(raw)
    assert raw.startswith(b"<!-- own-research-route:draft base=") and base is not None
    assert b"repos: [repo]" in body
    publish.run(TOPIC, env["loc"], scanner=fake_scanner(env["tmp"]))  # the marker survived the edit: base still matches
    assert "repos: [repo]" in vault_report(env).read_text(encoding="utf-8")


def test_add_repo_on_a_draft_with_a_malformed_marker_is_an_error_and_leaves_it_alone(env):
    draft(env).write_text("<!-- own-research-route:draft base=zz -->\n" + report_md(extra=EXTRA), encoding="utf-8")
    mine = draft(env).read_bytes()
    res = sync(env, add_repo=True)
    assert res.code == sync_copy.ERROR and draft(env).read_bytes() == mine
