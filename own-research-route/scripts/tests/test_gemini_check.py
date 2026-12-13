"""gemini_check.py: an extraction from the Gemini screen counts as success only when the saved report ends where the
screen's report ends, the saved reference count equals the screen's count (never 0), and the conversation is the one
that was submitted. Each silent failure (cut tail, closed source list, another conversation) must stop."""

import json
import subprocess
import sys

import pytest

from conftest import SCRIPTS
import gemini_check

CLI = SCRIPTS / "gemini_check.py"
URL = "https://gemini.example/app/abc123"
REPORT = "# 題\n\n最初の段落。\n\n## 途中\n\n途中の段落。\n\n## 最後の見出し\n\n最後の段落は\nここで終わる。\n"
SCREEN = {
    "conversation_url": URL,
    "last_heading": "最後の見出し",
    "last_paragraph_tail": "最後の段落はここで終わる。",
    "source_count": 2,
    "sources_expanded": True,
}
SOURCES = ["https://example.com/a", "https://example.com/b"]


def check(report=REPORT, sources=SOURCES, screen=SCREEN, expected=URL):
    gemini_check.verify_extraction(report, sources, screen, expected_url=expected)


def test_matching_extraction_passes():
    check()


def test_cut_tail_fails():
    with pytest.raises(gemini_check.GeminiCheckError, match="最後の段落"):
        check(report=REPORT.replace("ここで終わる。", ""))


def test_missing_last_section_fails():
    with pytest.raises(gemini_check.GeminiCheckError, match="最後の見出し"):
        check(report=REPORT.split("## 最後の見出し")[0])


def test_closed_source_list_fails():
    with pytest.raises(gemini_check.GeminiCheckError, match="開いていない"):
        check(screen={**SCREEN, "sources_expanded": False})


def test_zero_sources_fails_even_when_the_screen_also_shows_zero():
    with pytest.raises(gemini_check.GeminiCheckError, match="0 件"):
        check(sources=[], screen={**SCREEN, "source_count": 0})


def test_source_count_mismatch_fails():
    with pytest.raises(gemini_check.GeminiCheckError, match="件数"):
        check(sources=SOURCES[:1])


def test_duplicate_sources_do_not_fill_the_count():
    with pytest.raises(gemini_check.GeminiCheckError, match="件数"):
        check(sources=[SOURCES[0], SOURCES[0]])


def test_another_conversation_fails():
    with pytest.raises(gemini_check.GeminiCheckError, match="会話"):
        check(screen={**SCREEN, "conversation_url": "https://gemini.example/app/zzz999"})


@pytest.mark.parametrize("key", sorted(SCREEN))
def test_missing_screen_field_fails(key):
    broken = {k: v for k, v in SCREEN.items() if k != key}
    with pytest.raises(gemini_check.GeminiCheckError, match=key):
        check(screen=broken)


def test_empty_screen_tail_fails():
    with pytest.raises(gemini_check.GeminiCheckError, match="last_paragraph_tail"):
        check(screen={**SCREEN, "last_paragraph_tail": " "})


def _write(tmp_path, report=REPORT, sources=SOURCES, screen=SCREEN):
    r, s, c = tmp_path / "r.md", tmp_path / "s.json", tmp_path / "c.json"
    r.write_text(report, encoding="utf-8")
    s.write_text(json.dumps(sources), encoding="utf-8")
    c.write_text(json.dumps(screen, ensure_ascii=False), encoding="utf-8")
    return ["--report", r, "--sources", s, "--screen", c, "--expected-url", URL]


def run_cli(args):
    return subprocess.run([sys.executable, str(CLI), *map(str, args)], capture_output=True, text=True)


def test_cli_exit_codes(tmp_path):
    assert run_cli(_write(tmp_path)).returncode == 0
    bad = run_cli(_write(tmp_path, sources=[]))
    assert bad.returncode == 1 and "0 件" in bad.stderr


def test_cli_unreadable_input_fails(tmp_path):
    args = _write(tmp_path)
    (tmp_path / "c.json").write_text("{not json", encoding="utf-8")
    assert run_cli(args).returncode == 1
