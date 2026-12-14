"""run_check.py: before a run is marked 完了, every acquisition in the run's manifest (runs/<run-id>.json: url, file, sha256)
must exist in sources/ and be matched by an OK ledger row with the same file, url and sha256 written since the run started.
A successful fetch command is not evidence (upstream only warns when the ledger write fails), and a row from another run with
the same file name must not satisfy this run. --since is an additional filter."""

import json
import os
import subprocess
import sys

import pytest

from conftest import SCRIPTS, TOPIC, fail_row, make_data_root, make_topic, ok_row, sha
import run_check

CLI = SCRIPTS / "run_check.py"
A, B = b"aaa\n", b"bbb\n"
UA, UB = "https://example.com/a", "https://example.com/b"
START = "2026-12-12T12:00:00+00:00"
AT = "2026-12-12T13:00:00+00:00"


def manifest(work, acq, run_id="r1", started=START):
    d = work / "runs"
    d.mkdir(exist_ok=True)
    (d / f"{run_id}.json").write_text(
        json.dumps({"run_id": run_id, "started_at": started, "acquisitions": [{"url": u, "file": f, "sha256": sha(b)} for u, f, b in acq]}), encoding="utf-8"
    )


def topic_with(tmp_path, files, rows):
    return make_topic(tmp_path, files=files, rows=rows)


def test_all_acquisitions_matched_passes(tmp_path):
    work = topic_with(tmp_path, {"a.md": A, "b.md": B}, [ok_row("a", "a.md", A, url=UA), ok_row("b", "b.md", B, url=UB)])
    manifest(work, [(UA, "a.md", A), (UB, "b.md", B)])
    assert run_check.verify_run(work, "r1") == 2


def test_file_saved_but_no_ledger_row_fails(tmp_path):
    """the silent case: the file exists but the ledger write failed with only a warning."""
    work = topic_with(tmp_path, {"a.md": A, "b.md": B}, [ok_row("a", "a.md", A, url=UA)])
    manifest(work, [(UA, "a.md", A), (UB, "b.md", B)])
    with pytest.raises(run_check.RunCheckError, match="b.md"):
        run_check.verify_run(work, "r1")


def test_a_row_from_another_run_with_the_same_file_name_does_not_satisfy_this_run(tmp_path):
    """run 1 fetched a.md from URL U1; this run (manifest) says it fetched a.md from U2 but the ledger only has run 1's row."""
    work = topic_with(tmp_path, {"a.md": A}, [ok_row("a", "a.md", A, url="https://example.com/old")])
    manifest(work, [(UA, "a.md", A)])
    with pytest.raises(run_check.RunCheckError, match="a.md"):
        run_check.verify_run(work, "r1")


def test_a_row_from_before_the_run_started_does_not_satisfy_it_even_with_identical_url_and_hash(tmp_path):
    work = topic_with(tmp_path, {"a.md": A}, [ok_row("a", "a.md", A, url=UA, at="2026-12-11T09:00:00+00:00")])
    manifest(work, [(UA, "a.md", A)])
    with pytest.raises(run_check.RunCheckError, match="a.md"):
        run_check.verify_run(work, "r1")


def test_a_row_with_a_different_hash_does_not_satisfy_it(tmp_path):
    work = topic_with(tmp_path, {"a.md": A}, [ok_row("a", "a.md", b"other\n", url=UA)])
    manifest(work, [(UA, "a.md", A)])
    with pytest.raises(run_check.RunCheckError, match="a.md"):
        run_check.verify_run(work, "r1")


def test_ledger_row_but_file_missing_fails(tmp_path):
    work = topic_with(tmp_path, {}, [ok_row("a", "a.md", A, url=UA)])
    manifest(work, [(UA, "a.md", A)])
    with pytest.raises(run_check.RunCheckError, match="実在しない"):
        run_check.verify_run(work, "r1")


def test_only_a_fail_row_for_the_file_fails(tmp_path):
    row = fail_row("a")
    row["file"], row["url"] = "a.md", UA
    work = topic_with(tmp_path, {"a.md": A}, [row])
    manifest(work, [(UA, "a.md", A)])
    with pytest.raises(run_check.RunCheckError, match="a.md"):
        run_check.verify_run(work, "r1")


def test_file_changed_after_the_manifest_was_written_fails(tmp_path):
    work = topic_with(tmp_path, {"a.md": b"changed\n"}, [ok_row("a", "a.md", A, url=UA)])
    manifest(work, [(UA, "a.md", A)])
    with pytest.raises(run_check.RunCheckError, match="sha256"):
        run_check.verify_run(work, "r1")


def test_empty_manifest_fails(tmp_path):
    work = topic_with(tmp_path, {"a.md": A}, [ok_row("a", "a.md", A, url=UA)])
    manifest(work, [])
    with pytest.raises(run_check.RunCheckError, match="0 件"):
        run_check.verify_run(work, "r1")


def test_missing_manifest_fails(tmp_path):
    work = topic_with(tmp_path, {"a.md": A}, [ok_row("a", "a.md", A, url=UA)])
    with pytest.raises(run_check.RunCheckError, match="r1"):
        run_check.verify_run(work, "r1")


def test_missing_ledger_fails(tmp_path):
    work = make_topic(tmp_path, files={"a.md": A})
    manifest(work, [(UA, "a.md", A)])
    with pytest.raises(run_check.RunCheckError, match="fetch-log.jsonl"):
        run_check.verify_run(work, "r1")


@pytest.mark.parametrize("bad", ["../a.md", "sub/a.md", "/abs/a.md"])
def test_file_names_in_the_manifest_must_be_plain_names(tmp_path, bad):
    work = topic_with(tmp_path, {"a.md": A}, [ok_row("a", "a.md", A, url=UA)])
    manifest(work, [(UA, bad, A)])
    with pytest.raises(run_check.RunCheckError):
        run_check.verify_run(work, "r1")


@pytest.mark.parametrize("run_id", ["../x", "a/b", "", "a b"])
def test_run_ids_must_be_plain(tmp_path, run_id):
    work = topic_with(tmp_path, {"a.md": A}, [ok_row("a", "a.md", A, url=UA)])
    with pytest.raises(run_check.RunCheckError, match="run"):
        run_check.verify_run(work, run_id)


def test_since_is_an_additional_filter(tmp_path):
    work = topic_with(tmp_path, {"a.md": A}, [ok_row("a", "a.md", A, url=UA, at=AT)])
    manifest(work, [(UA, "a.md", A)])
    assert run_check.verify_run(work, "r1", since="2026-12-12T12:30:00+00:00") == 1
    with pytest.raises(run_check.RunCheckError, match="a.md"):
        run_check.verify_run(work, "r1", since="2026-12-12T14:00:00+00:00")


@pytest.mark.parametrize("since", ["yesterday", "2026-12-12", "2026-12-12T12:00:00"])
def test_since_must_be_a_timezone_aware_timestamp(tmp_path, since):
    work = topic_with(tmp_path, {"a.md": A}, [ok_row("a", "a.md", A, url=UA)])
    manifest(work, [(UA, "a.md", A)])
    with pytest.raises(run_check.RunCheckError, match="since"):
        run_check.verify_run(work, "r1", since=since)


def test_z_suffix_is_accepted(tmp_path):
    work = topic_with(tmp_path, {"a.md": A}, [ok_row("a", "a.md", A, url=UA)])
    manifest(work, [(UA, "a.md", A)])
    run_check.verify_run(work, "r1", since="2026-12-12T12:00:00Z")


# --- manifest writing (begin / add) ----------------------------------------------------------------------------

CHOICE = {"model": "subagents: model-x", "effort": "medium", "estimate": "4 agents, about 30 min"}


def test_begin_and_add_build_a_manifest_with_the_file_hash(tmp_path):
    work = topic_with(tmp_path, {"a.md": A}, [ok_row("a", "a.md", A, url=UA, at="2099-01-01T00:00:00+00:00")])  # written after begin
    run_check.begin_run(work, "r2", **CHOICE)
    run_check.add_acquisition(work, "r2", file="a.md", url=UA)
    doc = json.loads((work / "runs" / "r2.json").read_text(encoding="utf-8"))
    assert doc["acquisitions"] == [{"url": UA, "file": "a.md", "sha256": sha(A)}]
    assert doc["started_at"].endswith("+00:00")
    assert {k: doc[k] for k in CHOICE} == CHOICE
    assert run_check.verify_run(work, "r2") == 1


@pytest.mark.parametrize("missing", ["model", "effort", "estimate"])
@pytest.mark.parametrize("blank", [None, "", "   "])
def test_begin_refuses_without_the_requesters_model_effort_and_estimate(tmp_path, missing, blank):
    work = topic_with(tmp_path, {}, [])
    with pytest.raises(run_check.RunCheckError, match=missing):
        run_check.begin_run(work, "r2", **{**CHOICE, missing: blank})
    assert not (work / "runs" / "r2.json").exists()


def test_begin_refuses_to_overwrite_an_existing_run(tmp_path):
    work = topic_with(tmp_path, {}, [])
    run_check.begin_run(work, "r2", **CHOICE)
    with pytest.raises(run_check.RunCheckError, match="既にある"):
        run_check.begin_run(work, "r2", **CHOICE)


def test_add_for_a_file_that_does_not_exist_or_an_unknown_run_fails(tmp_path):
    work = topic_with(tmp_path, {}, [])
    with pytest.raises(run_check.RunCheckError):
        run_check.add_acquisition(work, "nope", file="a.md", url=UA)
    run_check.begin_run(work, "r2", **CHOICE)
    with pytest.raises(run_check.RunCheckError, match="a.md"):
        run_check.add_acquisition(work, "r2", file="a.md", url=UA)


# --- CLI ----------------------------------------------------------------------------------------------------------

def test_cli_flow_and_exit_codes(tmp_path):
    root = make_data_root(tmp_path)
    work = root / "attachments" / "research" / TOPIC
    (work / "sources").mkdir(parents=True)
    (work / "sources" / "a.md").write_bytes(A)
    env = {**os.environ, "OBSIDIAN_DATA_ROOT": str(root)}

    def cli(*args):
        return subprocess.run([sys.executable, str(CLI), TOPIC, *map(str, args)], capture_output=True, text=True, env=env)

    unasked = cli("--run", "r1", "--begin")
    assert unasked.returncode == 1 and "--model" in unasked.stderr and not (work / "runs" / "r1.json").exists()
    assert cli("--run", "r1", "--begin", "--model", CHOICE["model"], "--effort", CHOICE["effort"], "--estimate", CHOICE["estimate"]).returncode == 0
    assert cli("--run", "r1", "--add", "a.md", "--url", UA).returncode == 0
    bad = cli("--run", "r1")  # no ledger row yet
    assert bad.returncode == 1 and "fetch-log.jsonl" in bad.stderr
    (work / "fetch-log.jsonl").write_text(json.dumps(ok_row("a", "a.md", A, url=UA, at="2099-01-01T00:00:00+00:00")) + "\n", encoding="utf-8")
    good = cli("--run", "r1")
    assert good.returncode == 0 and "1 件" in good.stdout
