"""summary_table.py: the 参照と資料パス table is built from fetch-log.jsonl (source of truth) and map.md (annotation).

Every guard has a red test: ledger missing/unparseable, a row missing a field, a listed file absent,
zero OK rows, two different hashes on one file name. On every failure no output is written.
"""

import json
import subprocess
import sys

import pytest

from conftest import SCRIPTS, fail_row, make_topic, ok_row, sha
import summary_table

CLI = SCRIPTS / "summary_table.py"

BODY_A = b"alpha body\n"
BODY_B = b"beta body\n"
BODY_G = b"generated report body\n"


def run_cli(*args):
    return subprocess.run([sys.executable, str(CLI), *map(str, args)], capture_output=True, text=True)


# --- happy path -----------------------------------------------------------------------------

def test_only_ok_rows_become_table_rows(tmp_path):
    topic = make_topic(
        tmp_path,
        files={"alpha.md": BODY_A},
        rows=[ok_row("alpha", "alpha.md", BODY_A, published="2026-01-02", origin="https://origin.example/a"), fail_row()],
    )
    table = summary_table.build_table(topic)
    lines = table.splitlines()
    assert lines[0].startswith("| 資料 | ファイル | 元の URL | 一次出典 | 公開日 | 種別 |")
    assert len(lines) == 3  # header, separator, one OK row (the FAIL row is not listed)
    assert "sources/alpha.md" in lines[2]
    assert "https://example.com/alpha" in lines[2]
    assert "https://origin.example/a" in lines[2]
    assert "2026-01-02" in lines[2]
    assert lines[2].rstrip().endswith("原文 |")
    assert "bad" not in table


def test_missing_origin_and_published_render_as_dash(tmp_path):
    topic = make_topic(tmp_path, files={"alpha.md": BODY_A}, rows=[ok_row("alpha", "alpha.md", BODY_A)])
    row = summary_table.build_table(topic).splitlines()[2]
    cells = [c.strip() for c in row.strip("|").split("|")]
    assert cells[3] == "—" and cells[4] == "—"


def test_gemini_report_is_marked_generated_and_other_files_are_source(tmp_path):
    topic = make_topic(
        tmp_path,
        files={"gemini-report-market.md": BODY_G, "alpha.md": BODY_A},
        rows=[ok_row("gemini-report-market", "gemini-report-market.md", BODY_G, url=""), ok_row("alpha", "alpha.md", BODY_A)],
    )
    lines = summary_table.build_table(topic).splitlines()
    gen = next(l for l in lines if "gemini-report-market.md" in l)
    src = next(l for l in lines if "alpha.md" in l)
    assert gen.rstrip().endswith("生成レポート |")
    assert src.rstrip().endswith("原文 |")


def test_generated_report_never_prints_a_conversation_url_by_default(tmp_path):
    conv = "https://gemini.google.com/app/abc123"
    topic = make_topic(
        tmp_path,
        files={"gemini-report-x.md": BODY_G},
        rows=[ok_row("gemini-report-x", "gemini-report-x.md", BODY_G, url=conv)],
    )
    assert conv not in summary_table.build_table(topic)
    assert conv in summary_table.build_table(topic, include_conversation_url=True)


def test_map_md_gives_the_title_but_ledger_stays_the_source_of_truth(tmp_path):
    map_md = (
        "# map: demo\n\n## 原文（sources/）\n"
        "| 論文・資料 | ファイル | 元の URL | どこから来たか |\n|---|---|---|---|\n"
        "| 〔公式〕Alpha 公式発表 | alpha.md | https://example.com/alpha | 1周目 |\n"
        "| 〔論文〕ledger に無い資料 | ghost.md | https://example.com/ghost | 1周目 |\n\n## 次の手がかり\n- x\n"
    )
    topic = make_topic(tmp_path, files={"alpha.md": BODY_A}, rows=[ok_row("alpha", "alpha.md", BODY_A)], map_md=map_md)
    table = summary_table.build_table(topic)
    assert "〔公式〕Alpha 公式発表" in table
    assert "ghost" not in table  # a map.md-only entry is not a reference


def test_missing_map_md_falls_back_to_ledger_name(tmp_path):
    topic = make_topic(tmp_path, files={"alpha.md": BODY_A}, rows=[ok_row("alpha", "alpha.md", BODY_A)])
    assert "| alpha |" in summary_table.build_table(topic)


def test_same_file_same_hash_twice_is_listed_once(tmp_path):
    topic = make_topic(
        tmp_path,
        files={"alpha.md": BODY_A},
        rows=[ok_row("alpha", "alpha.md", BODY_A), ok_row("alpha", "alpha.md", BODY_A, at="2026-12-12T14:00:00+00:00")],
    )
    assert summary_table.build_table(topic).count("(sources/alpha.md)") == 1


def test_pipe_in_title_does_not_break_the_row(tmp_path):
    topic = make_topic(tmp_path, files={"alpha.md": BODY_A}, rows=[ok_row("a|b", "alpha.md", BODY_A)])
    row = summary_table.build_table(topic).splitlines()[2]
    assert row.count("|") - row.count("\\|") == 7  # 6 cells -> 7 unescaped bars


def test_real_sample_shape_roundtrip_ledger(tmp_path):
    """The shape seen in the real research/20261212_mirror-roundtrip ledger: 1 OK + 2 FAIL rows."""
    body = b"roundtrip\n"
    rows = [
        ok_row("roundtrip", "roundtrip.md", body, url="https://example.com/roundtrip", via="user-browser", published="2026-12-12"),
        fail_row("example", "https://example.com"),
        fail_row("example2", "https://example.com"),
    ]
    topic = make_topic(tmp_path, files={"roundtrip.md": body}, rows=rows)
    assert summary_table.build_table(topic).count("\n") == 3  # header, separator, 1 row


# --- every guard stops the build ---------------------------------------------------------------

def test_ledger_missing_raises(tmp_path):
    topic = make_topic(tmp_path, files={"alpha.md": BODY_A})
    with pytest.raises(summary_table.TableError, match="fetch-log.jsonl"):
        summary_table.build_table(topic)


@pytest.mark.parametrize("text", ["{not json}\n", '{"status": "OK"\n', "[1, 2]\n", '"str"\n'])
def test_unparseable_or_non_object_ledger_raises(tmp_path, text):
    topic = make_topic(tmp_path, files={"alpha.md": BODY_A}, ledger_text=text)
    with pytest.raises(summary_table.TableError):
        summary_table.build_table(topic)


def test_one_bad_line_among_good_lines_still_raises(tmp_path):
    good = json.dumps(ok_row("alpha", "alpha.md", BODY_A))
    topic = make_topic(tmp_path, files={"alpha.md": BODY_A}, ledger_text=good + "\n{broken\n")
    with pytest.raises(summary_table.TableError):
        summary_table.build_table(topic)


@pytest.mark.parametrize("missing", ["url", "name", "status", "at", "file", "sha256"])
def test_ok_row_missing_a_required_field_raises(tmp_path, missing):
    row = ok_row("alpha", "alpha.md", BODY_A)
    del row[missing]
    topic = make_topic(tmp_path, files={"alpha.md": BODY_A}, rows=[row])
    with pytest.raises(summary_table.TableError, match=missing):
        summary_table.build_table(topic)


def test_row_without_status_raises_even_if_it_looks_like_a_failure(tmp_path):
    topic = make_topic(tmp_path, files={"alpha.md": BODY_A}, rows=[{"url": "https://example.com", "name": "x"}])
    with pytest.raises(summary_table.TableError, match="status"):
        summary_table.build_table(topic)


def test_unknown_status_raises(tmp_path):
    row = ok_row("alpha", "alpha.md", BODY_A)
    row["status"] = "PARTIAL"
    topic = make_topic(tmp_path, files={"alpha.md": BODY_A}, rows=[row])
    with pytest.raises(summary_table.TableError, match="PARTIAL"):
        summary_table.build_table(topic)


def test_listed_file_missing_in_sources_raises(tmp_path):
    topic = make_topic(tmp_path, files={}, rows=[ok_row("alpha", "alpha.md", BODY_A)])
    with pytest.raises(summary_table.TableError, match="alpha.md"):
        summary_table.build_table(topic)


@pytest.mark.parametrize("bad", ["../escape.md", "sub/alpha.md", "/etc/passwd", ""])
def test_file_field_must_be_a_plain_name_inside_sources(tmp_path, bad):
    (tmp_path / "escape.md").write_bytes(BODY_A)
    row = ok_row("alpha", bad or "x", BODY_A)
    row["file"] = bad
    topic = make_topic(tmp_path, files={"alpha.md": BODY_A}, rows=[row])
    with pytest.raises(summary_table.TableError):
        summary_table.build_table(topic)


def test_zero_ok_rows_raises(tmp_path):
    topic = make_topic(tmp_path, files={}, rows=[fail_row(), fail_row("b")])
    with pytest.raises(summary_table.TableError, match="OK"):
        summary_table.build_table(topic)


def test_empty_ledger_raises(tmp_path):
    topic = make_topic(tmp_path, files={}, ledger_text="")
    with pytest.raises(summary_table.TableError):
        summary_table.build_table(topic)


def test_same_file_name_with_different_hashes_raises(tmp_path):
    topic = make_topic(
        tmp_path,
        files={"alpha.md": BODY_B},
        rows=[ok_row("alpha", "alpha.md", BODY_A), ok_row("other", "alpha.md", BODY_B, url="https://example.com/other")],
    )
    with pytest.raises(summary_table.TableError, match="alpha.md"):
        summary_table.build_table(topic)


def test_file_content_not_matching_ledger_hash_raises(tmp_path):
    topic = make_topic(tmp_path, files={"alpha.md": b"tampered\n"}, rows=[ok_row("alpha", "alpha.md", BODY_A)])
    with pytest.raises(summary_table.TableError, match="sha256"):
        summary_table.build_table(topic)


# --- CLI: exit code and "no output written" -----------------------------------------------------

def test_cli_prints_table_and_exits_zero(tmp_path):
    topic = make_topic(tmp_path, files={"alpha.md": BODY_A}, rows=[ok_row("alpha", "alpha.md", BODY_A)])
    r = run_cli(topic)
    assert r.returncode == 0
    assert r.stdout.startswith("| 資料 |")


def test_cli_out_file_is_written_on_success(tmp_path):
    topic = make_topic(tmp_path, files={"alpha.md": BODY_A}, rows=[ok_row("alpha", "alpha.md", BODY_A)])
    out = tmp_path / "table.md"
    r = run_cli(topic, "--out", out)
    assert r.returncode == 0
    assert out.read_text(encoding="utf-8").startswith("| 資料 |")


@pytest.mark.parametrize("scenario", ["no_ledger", "zero_ok", "missing_file", "bad_json", "hash_collision"])
def test_cli_fails_nonzero_and_writes_nothing(tmp_path, scenario):
    if scenario == "no_ledger":
        topic = make_topic(tmp_path, files={"alpha.md": BODY_A})
    elif scenario == "zero_ok":
        topic = make_topic(tmp_path, rows=[fail_row()])
    elif scenario == "missing_file":
        topic = make_topic(tmp_path, rows=[ok_row("alpha", "alpha.md", BODY_A)])
    elif scenario == "bad_json":
        topic = make_topic(tmp_path, files={"alpha.md": BODY_A}, ledger_text="{oops\n")
    else:
        topic = make_topic(
            tmp_path,
            files={"alpha.md": BODY_B},
            rows=[ok_row("alpha", "alpha.md", BODY_A), ok_row("o", "alpha.md", BODY_B)],
        )
    out = tmp_path / "table.md"
    r = run_cli(topic, "--out", out)
    assert r.returncode != 0
    assert r.stdout == ""
    assert not out.exists()
    assert r.stderr.strip() != ""


def test_cli_failure_keeps_a_previous_output_file_untouched(tmp_path):
    topic = make_topic(tmp_path, rows=[fail_row()])
    out = tmp_path / "table.md"
    out.write_text("previous\n", encoding="utf-8")
    assert run_cli(topic, "--out", out).returncode != 0
    assert out.read_text(encoding="utf-8") == "previous\n"
