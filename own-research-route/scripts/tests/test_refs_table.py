"""refs_table.py: the 参照と資料パス table is generated from publish-map.json (never typed by hand).
Columns: 番号 | 種別 | 話題フォルダの中のパス or 「vault に出していない（理由）」 | 元の URL | メモ. Memo comes from the optional
source-notes.json. Fail closed: an unreadable map, a missing file, a hash that no longer matches, or zero source rows stop the
run and write nothing."""

import json
import os
import subprocess
import sys

import pytest

from conftest import A_BODY, SCRIPTS, TOPIC, fake_scanner, make_data_root, report_md, standard_work
import locations
import publish
import refs_table

CLI = SCRIPTS / "refs_table.py"


@pytest.fixture
def env(tmp_path):
    root = make_data_root(tmp_path)
    work = standard_work(tmp_path, root)
    loc = locations.validate_root(root)
    publish.run(TOPIC, loc, scanner=fake_scanner(tmp_path))
    return {"root": root, "work": work, "tmp": tmp_path, "loc": loc}


def rows(text):
    import re

    lines = text.splitlines()
    return [[c.strip() for c in re.split(r"(?<!\\)\|", l.strip().strip("|"))] for l in lines[2:]]


def test_table_has_the_agreed_columns_and_one_row_per_source_not_the_report(env):
    t = refs_table.build_table(env["work"])
    assert t.splitlines()[0] == "| 番号 | 種別 | 話題フォルダの中のパス | 元の URL | メモ |"
    r = rows(t)
    assert [x[0] for x in r] == [f"{TOPIC}#1", f"{TOPIC}#2", f"{TOPIC}#3"]
    assert r[0][1:] == ["原文", "sources/a.md", "https://example.com/a", "—"]
    assert r[1][1:3] == ["PDF の本文", "sources/b.pdf-text.md"]


def test_generated_report_never_prints_a_url(env):
    r = rows(refs_table.build_table(env["work"]))
    assert r[2][1] == "生成レポート" and r[2][3] == "—"


def test_memo_comes_from_source_notes_json_by_file_name(env):
    (env["work"] / "source-notes.json").write_text(json.dumps({"a.md": "alpha の説明 | 1 行", "b.txt": "beta"}, ensure_ascii=False), encoding="utf-8")
    r = rows(refs_table.build_table(env["work"]))
    assert r[0][4] == "alpha の説明 \\| 1 行" and r[1][4] == "beta" and r[2][4] == "—"


def test_withheld_source_shows_the_reason_instead_of_a_path(env):
    m = json.loads((env["work"] / "publish-map.json").read_text(encoding="utf-8"))
    for e in m["entries"]:
        if e["file"] == "sources/a.md":
            e.update(status="withheld", vault_path=None, reason="scanner")
    (env["work"] / "publish-map.json").write_text(json.dumps(m), encoding="utf-8")
    assert rows(refs_table.build_table(env["work"]))[0][2] == "vault に出していない（scanner）"


def test_an_original_without_a_url_shows_a_dash(env):
    m = json.loads((env["work"] / "publish-map.json").read_text(encoding="utf-8"))
    for e in m["entries"]:
        if e["file"] == "sources/a.md":
            e["original_url"] = None
    (env["work"] / "publish-map.json").write_text(json.dumps(m), encoding="utf-8")
    assert rows(refs_table.build_table(env["work"]))[0][3] == "—"


def test_unknown_memo_keys_are_warned_about_not_silently_dropped(env):
    (env["work"] / "source-notes.json").write_text(json.dumps({"zzz.md": "x"}), encoding="utf-8")
    t, warnings = refs_table.build_table_with_warnings(env["work"])
    assert any("zzz.md" in w for w in warnings)


# --- fail closed -------------------------------------------------------------------------------------------

def test_missing_map_raises(env):
    (env["work"] / "publish-map.json").unlink()
    with pytest.raises(refs_table.TableError, match="publish-map.json"):
        refs_table.build_table(env["work"])


@pytest.mark.parametrize("text", ["{oops", "[]", '{"entries": 3}', '{"entries": [{"file": "x"}]}'])
def test_unreadable_or_malformed_map_raises(env, text):
    (env["work"] / "publish-map.json").write_text(text, encoding="utf-8")
    with pytest.raises(refs_table.TableError):
        refs_table.build_table(env["work"])


def test_listed_file_missing_in_the_work_folder_raises(env):
    (env["work"] / "sources" / "a.md").unlink()
    with pytest.raises(refs_table.TableError, match="a.md"):
        refs_table.build_table(env["work"])


def test_file_content_no_longer_matching_the_map_raises(env):
    (env["work"] / "sources" / "a.md").write_bytes(b"changed after publish\n")
    with pytest.raises(refs_table.TableError, match="sha256"):
        refs_table.build_table(env["work"])


def test_zero_source_rows_raises(env):
    m = json.loads((env["work"] / "publish-map.json").read_text(encoding="utf-8"))
    m["entries"] = [e for e in m["entries"] if e["file"] == "report.md"]
    (env["work"] / "publish-map.json").write_text(json.dumps(m), encoding="utf-8")
    with pytest.raises(refs_table.TableError, match="0 件"):
        refs_table.build_table(env["work"])


def test_bad_source_notes_json_raises(env):
    (env["work"] / "source-notes.json").write_text("{nope", encoding="utf-8")
    with pytest.raises(refs_table.TableError, match="source-notes.json"):
        refs_table.build_table(env["work"])


# --- CLI -----------------------------------------------------------------------------------------------------

def run_cli(env, *args):
    return subprocess.run(
        [sys.executable, str(CLI), TOPIC, *map(str, args)], capture_output=True, text=True, env={**os.environ, "OBSIDIAN_DATA_ROOT": str(env["root"])}
    )


def test_cli_prints_and_writes_out_file(env):
    r = run_cli(env)
    assert r.returncode == 0 and r.stdout.startswith("| 番号 |")
    out = env["tmp"] / "t.md"
    assert run_cli(env, "--out", out).returncode == 0
    assert out.read_text(encoding="utf-8").startswith("| 番号 |")


def test_cli_failure_writes_nothing_and_keeps_a_previous_out_file(env):
    out = env["tmp"] / "t.md"
    out.write_text("previous\n", encoding="utf-8")
    (env["work"] / "publish-map.json").write_text("{oops", encoding="utf-8")
    r = run_cli(env, "--out", out)
    assert r.returncode == 1 and r.stdout == "" and r.stderr.strip()
    assert out.read_text(encoding="utf-8") == "previous\n"
