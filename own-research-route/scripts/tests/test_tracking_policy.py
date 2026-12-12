"""tracking_policy.py: the pure decision (no network) in the four states the spec cares about:
public, private, unknown, and already-tracked files that must be ignored. The gh lookup is a separate function, faked here."""

import json
import subprocess
import sys

import pytest

from conftest import SCRIPTS
import tracking_policy as tp

CLI = SCRIPTS / "tracking_policy.py"
ALWAYS = ["summary.md", "map.md", "log.md", "fetch-log.jsonl"]


def classes(decision, key):
    return set(decision[key])


def test_private_without_collaborators_tracks_source_text_and_allows_conversation_url():
    d = tp.decide("private", False, [])
    assert d["public_like"] is False
    assert "sources_text" in classes(d, "tracked")
    assert d["conversation_url_in_summary"] is True
    assert d["violations"] == []


@pytest.mark.parametrize(
    "visibility,collab",
    [("public", False), ("public", True), ("unknown", False), ("unknown", None), ("private", True), ("private", None)],
)
def test_public_like_states_ignore_source_text_and_keep_conversation_url_out(visibility, collab):
    d = tp.decide(visibility, collab, [])
    assert d["public_like"] is True
    assert "sources_text" in classes(d, "ignored")
    assert "sources_text" not in classes(d, "tracked")
    assert d["conversation_url_in_summary"] is False


@pytest.mark.parametrize("visibility,collab", [("public", False), ("private", False), ("unknown", None), ("private", True)])
def test_the_four_record_files_are_tracked_everywhere(visibility, collab):
    d = tp.decide(visibility, collab, [])
    for name in ("summary", "map", "log", "fetch_log"):
        assert name in classes(d, "tracked")


@pytest.mark.parametrize("visibility,collab", [("public", False), ("private", False), ("unknown", None)])
def test_pdf_generated_html_and_state_record_are_ignored_everywhere(visibility, collab):
    d = tp.decide(visibility, collab, [])
    for name in ("sources_pdf", "generated_html", "state_record"):
        assert name in classes(d, "ignored")
        assert name not in classes(d, "tracked")


def test_unknown_visibility_string_is_treated_as_unknown_not_private():
    d = tp.decide("weird", False, [])
    assert d["public_like"] is True


def test_collaborators_flag_must_not_be_silently_defaulted():
    """None means 'could not tell' and is treated as collaborators present (public-like), never as 'none'."""
    assert tp.decide("private", None, [])["public_like"] is True


def test_already_tracked_pdf_is_a_violation_in_every_state():
    paths = ["research/20261212_demo/sources/paper.pdf"]
    for vis, collab in (("private", False), ("public", False), ("unknown", None)):
        d = tp.decide(vis, collab, paths)
        assert d["violations"] == paths, (vis, collab)


def test_already_tracked_generated_html_and_state_record_are_violations():
    paths = [
        "research/20261212_demo/report.html",
        "research/20261212_demo/digest.html",
        "research/20261212_demo/.run-state.json",
        "research/20261212_demo/.fetch-log.jsonl.lock",
    ]
    d = tp.decide("private", False, paths)
    assert sorted(d["violations"]) == sorted(paths)


def test_tracked_source_text_is_ok_when_private_but_a_violation_when_public_like():
    path = "research/20261212_demo/sources/a.md"
    assert tp.decide("private", False, [path])["violations"] == []
    assert tp.decide("public", False, [path])["violations"] == [path]
    assert tp.decide("unknown", None, [path])["violations"] == [path]


def test_tracked_record_files_are_never_violations():
    paths = [f"research/20261212_demo/{n}" for n in ALWAYS]
    for vis, collab in (("private", False), ("public", False), ("unknown", None)):
        assert tp.decide(vis, collab, paths)["violations"] == []


def test_paths_outside_research_are_not_judged():
    assert tp.decide("public", False, ["docs/readme.html", "src/a.pdf"])["violations"] == []


def test_gitignore_lines_follow_the_decision():
    private = tp.decide("private", False, [])["gitignore_lines"]
    public = tp.decide("public", False, [])["gitignore_lines"]
    assert any(l.endswith(".pdf") for l in private)
    assert any(l.endswith(".html") for l in private)
    assert any("run-state" in l for l in private)
    assert not any(l.rstrip("/").endswith("sources") or l.endswith("sources/*") for l in private)
    assert any(l.endswith("sources/*") for l in public)


def test_classify_examples():
    c = tp.classify_path
    assert c("research/t/summary.md") == "summary"
    assert c("research/t/map.md") == "map"
    assert c("research/t/log.md") == "log"
    assert c("research/t/fetch-log.jsonl") == "fetch_log"
    assert c("research/t/sources/a.md") == "sources_text"
    assert c("research/t/sources/a.pdf") == "sources_pdf"
    assert c("research/t/sources/A.PDF") == "sources_pdf"
    assert c("research/t/report.html") == "generated_html"
    assert c("research/t/.run-state.json") == "state_record"
    assert c("research/t/.frontier.lock") == "state_record"
    assert c("research/t/frontier.json") == "unspecified"
    assert c("other/x.pdf") is None


# --- lookup (gh) is separate and tested with a fake runner, no network -----------------------------------

class Fake:
    def __init__(self, mapping):
        self.mapping = mapping
        self.calls = []

    def __call__(self, cmd, **kw):
        self.calls.append(cmd)
        for key, (rc, out) in self.mapping.items():
            if key in " ".join(cmd):
                return subprocess.CompletedProcess(cmd, rc, out, "")
        return subprocess.CompletedProcess(cmd, 1, "", "boom")


def test_lookup_private_with_only_the_owner():
    fake = Fake({"repo view": (0, json.dumps({"visibility": "PRIVATE", "nameWithOwner": "o/r"})), "collaborators": (0, "1\n")})
    assert tp.lookup_repo_state(".", runner=fake) == ("private", False)


def test_lookup_public():
    fake = Fake({"repo view": (0, json.dumps({"visibility": "PUBLIC", "nameWithOwner": "o/r"})), "collaborators": (0, "1\n")})
    assert tp.lookup_repo_state(".", runner=fake)[0] == "public"


def test_lookup_more_than_one_collaborator():
    fake = Fake({"repo view": (0, json.dumps({"visibility": "PRIVATE", "nameWithOwner": "o/r"})), "collaborators": (0, "3\n")})
    assert tp.lookup_repo_state(".", runner=fake) == ("private", True)


def test_lookup_gh_failure_is_unknown():
    assert tp.lookup_repo_state(".", runner=Fake({})) == ("unknown", None)


def test_lookup_collaborator_call_failure_is_unknown_collaborators():
    fake = Fake({"repo view": (0, json.dumps({"visibility": "PRIVATE", "nameWithOwner": "o/r"}))})
    assert tp.lookup_repo_state(".", runner=fake) == ("private", None)


def test_lookup_unparseable_output_is_unknown():
    assert tp.lookup_repo_state(".", runner=Fake({"repo view": (0, "not json")})) == ("unknown", None)


def test_lookup_internal_is_not_private():
    fake = Fake({"repo view": (0, json.dumps({"visibility": "INTERNAL", "nameWithOwner": "o/r"})), "collaborators": (0, "1\n")})
    assert tp.lookup_repo_state(".", runner=fake)[0] == "unknown"


def test_lookup_gh_missing_is_unknown():
    def boom(cmd, **kw):
        raise FileNotFoundError("gh")

    assert tp.lookup_repo_state(".", runner=boom) == ("unknown", None)


# --- CLI: explicit state flags make it network-free; violations -> non-zero ---------------------------------

def test_cli_json_output_and_exit_zero_without_violations():
    r = subprocess.run(
        [sys.executable, str(CLI), "--visibility", "private", "--collaborators", "no", "--tracked-from-stdin", "--json"],
        input="", capture_output=True, text=True,
    )
    assert r.returncode == 0
    assert json.loads(r.stdout)["public_like"] is False


def test_cli_exits_nonzero_when_a_must_ignore_file_is_tracked():
    r = subprocess.run(
        [sys.executable, str(CLI), "--visibility", "private", "--collaborators", "no", "--tracked-from-stdin", "--json"],
        input="research/t/sources/x.pdf\nresearch/t/summary.md\n", capture_output=True, text=True,
    )
    assert r.returncode == 1
    assert json.loads(r.stdout)["violations"] == ["research/t/sources/x.pdf"]
