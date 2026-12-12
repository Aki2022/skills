"""run_check.py: before a run is marked 完了, every file saved in this run must exist in sources/ and have an OK ledger row
written since the run started. A successful fetch command is not evidence (upstream only warns when the ledger write fails)."""

import subprocess
import sys

import pytest

from conftest import SCRIPTS, fail_row, make_topic, ok_row
import run_check

CLI = SCRIPTS / "run_check.py"
A, B = b"aaa\n", b"bbb\n"
SINCE = "2026-12-12T12:00:00+00:00"


def run_cli(*args):
    return subprocess.run([sys.executable, str(CLI), *map(str, args)], capture_output=True, text=True)


def test_all_files_present_with_ok_rows_passes(tmp_path):
    topic = make_topic(tmp_path, files={"a.md": A, "b.md": B}, rows=[ok_row("a", "a.md", A), ok_row("b", "b.md", B)])
    run_check.verify_run(topic, ["a.md", "b.md"], since=SINCE)  # no exception


def test_file_saved_but_no_ledger_row_fails(tmp_path):
    """the silent case: the file exists but the ledger write failed with only a warning."""
    topic = make_topic(tmp_path, files={"a.md": A, "b.md": B}, rows=[ok_row("a", "a.md", A)])
    with pytest.raises(run_check.RunCheckError, match="b.md"):
        run_check.verify_run(topic, ["a.md", "b.md"], since=SINCE)


def test_ledger_row_but_file_missing_fails(tmp_path):
    topic = make_topic(tmp_path, files={}, rows=[ok_row("a", "a.md", A)])
    with pytest.raises(run_check.RunCheckError, match="a.md"):
        run_check.verify_run(topic, ["a.md"], since=SINCE)


def test_only_a_fail_row_for_the_file_fails(tmp_path):
    row = fail_row("a")
    row["file"] = "a.md"
    topic = make_topic(tmp_path, files={"a.md": A}, rows=[row])
    with pytest.raises(run_check.RunCheckError, match="a.md"):
        run_check.verify_run(topic, ["a.md"], since=SINCE)


def test_row_from_an_earlier_run_does_not_count(tmp_path):
    old = ok_row("a", "a.md", A, at="2026-12-11T09:00:00+00:00")
    topic = make_topic(tmp_path, files={"a.md": A}, rows=[old])
    with pytest.raises(run_check.RunCheckError, match="a.md"):
        run_check.verify_run(topic, ["a.md"], since=SINCE)


def test_file_changed_after_the_row_was_written_fails(tmp_path):
    topic = make_topic(tmp_path, files={"a.md": b"changed\n"}, rows=[ok_row("a", "a.md", A)])
    with pytest.raises(run_check.RunCheckError, match="sha256"):
        run_check.verify_run(topic, ["a.md"], since=SINCE)


def test_empty_file_list_fails(tmp_path):
    topic = make_topic(tmp_path, files={"a.md": A}, rows=[ok_row("a", "a.md", A)])
    with pytest.raises(run_check.RunCheckError, match="0 件"):
        run_check.verify_run(topic, [], since=SINCE)


def test_missing_ledger_fails(tmp_path):
    topic = make_topic(tmp_path, files={"a.md": A})
    with pytest.raises(run_check.RunCheckError, match="fetch-log.jsonl"):
        run_check.verify_run(topic, ["a.md"], since=SINCE)


@pytest.mark.parametrize("bad", ["../a.md", "sub/a.md", "/abs/a.md"])
def test_file_names_must_be_plain_names(tmp_path, bad):
    topic = make_topic(tmp_path, files={"a.md": A}, rows=[ok_row("a", "a.md", A)])
    with pytest.raises(run_check.RunCheckError):
        run_check.verify_run(topic, [bad], since=SINCE)


@pytest.mark.parametrize("since", ["yesterday", "2026-12-12", "2026-12-12T12:00:00"])
def test_since_must_be_a_timezone_aware_timestamp(tmp_path, since):
    topic = make_topic(tmp_path, files={"a.md": A}, rows=[ok_row("a", "a.md", A)])
    with pytest.raises(run_check.RunCheckError, match="since"):
        run_check.verify_run(topic, ["a.md"], since=since)


def test_z_suffix_is_accepted(tmp_path):
    topic = make_topic(tmp_path, files={"a.md": A}, rows=[ok_row("a", "a.md", A)])
    run_check.verify_run(topic, ["a.md"], since="2026-12-12T12:00:00Z")


def test_cli_exit_codes(tmp_path):
    topic = make_topic(tmp_path, files={"a.md": A, "b.md": B}, rows=[ok_row("a", "a.md", A)])
    good = run_cli(topic, "--since", SINCE, "a.md")
    assert good.returncode == 0
    bad = run_cli(topic, "--since", SINCE, "a.md", "b.md")
    assert bad.returncode != 0
    assert "b.md" in bad.stderr
