"""repo_policy.py: the visibility / collaborator determination for the destination repo of a 写し (copy).

Fail closed: anything that is not a confirmed private repo without other collaborators (public, internal, unknown, gh failing,
collaborator count unknown) means "ask first". An approval is accepted only when it equals the resolved push destination
(host/owner/repo) exactly. The gh lookup is faked here; no network."""

import json
import subprocess

import pytest

import repo_policy as rp

AT = chr(64)  # keeps e-mail-shaped literals out of the file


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
    assert rp.lookup_repo_state(".", runner=fake) == ("private", False)


def test_lookup_public():
    fake = Fake({"repo view": (0, json.dumps({"visibility": "PUBLIC", "nameWithOwner": "o/r"})), "collaborators": (0, "1\n")})
    assert rp.lookup_repo_state(".", runner=fake)[0] == "public"


def test_lookup_more_than_one_collaborator():
    fake = Fake({"repo view": (0, json.dumps({"visibility": "PRIVATE", "nameWithOwner": "o/r"})), "collaborators": (0, "3\n")})
    assert rp.lookup_repo_state(".", runner=fake) == ("private", True)


def test_lookup_gh_failure_is_unknown():
    assert rp.lookup_repo_state(".", runner=Fake({})) == ("unknown", None)


def test_lookup_collaborator_call_failure_is_unknown_collaborators():
    fake = Fake({"repo view": (0, json.dumps({"visibility": "PRIVATE", "nameWithOwner": "o/r"}))})
    assert rp.lookup_repo_state(".", runner=fake) == ("private", None)


def test_lookup_unparseable_output_is_unknown():
    assert rp.lookup_repo_state(".", runner=Fake({"repo view": (0, "not json")})) == ("unknown", None)


def test_lookup_internal_is_not_private():
    fake = Fake({"repo view": (0, json.dumps({"visibility": "INTERNAL", "nameWithOwner": "o/r"})), "collaborators": (0, "1\n")})
    assert rp.lookup_repo_state(".", runner=fake)[0] == "unknown"


def test_lookup_gh_missing_is_unknown():
    def boom(cmd, **kw):
        raise FileNotFoundError("gh")

    assert rp.lookup_repo_state(".", runner=boom) == ("unknown", None)


def test_lookup_uses_the_destination_slug_when_given_and_rejects_a_mismatching_answer():
    fake = Fake({"repo view": (0, json.dumps({"visibility": "PRIVATE", "nameWithOwner": "o/r"})), "collaborators": (0, "1\n")})
    assert rp.lookup_repo_state(".", runner=fake, slug="o/r") == ("private", False)
    assert "o/r" in fake.calls[0]
    other = Fake({"repo view": (0, json.dumps({"visibility": "PRIVATE", "nameWithOwner": "x/y"})), "collaborators": (0, "1\n")})
    assert rp.lookup_repo_state(".", runner=other, slug="o/r") == ("unknown", None)


# --- push destination ----------------------------------------------------------------------------------

@pytest.mark.parametrize(
    "url,expected",
    [
        ("https://github.com/Owner/Repo.git", "github.com/Owner/Repo"),
        ("https://github.com/Owner/Repo", "github.com/Owner/Repo"),
        ("https://user" + AT + "github.com/Owner/Repo.git", "github.com/Owner/Repo"),
        ("git" + AT + "github.com:Owner/Repo.git", "github.com/Owner/Repo"),
        ("ssh://git" + AT + "github.com/Owner/Repo.git", "github.com/Owner/Repo"),
        ("ssh://git" + AT + "git.example.com:2222/Owner/Repo.git", "git.example.com/Owner/Repo"),
    ],
)
def test_parse_remote_url(url, expected):
    assert rp.parse_remote(url) == expected


@pytest.mark.parametrize("url", ["", "/local/path/repo.git", "https://github.com/onlyowner", "file:///x/y"])
def test_parse_remote_unreadable_is_none(url):
    assert rp.parse_remote(url) is None


def test_push_destination_reads_the_push_url_of_origin(tmp_path):
    def fake(cmd, **kw):
        assert cmd[:2] == ["git", "-C"] and "get-url" in cmd and "--push" in cmd
        return subprocess.CompletedProcess(cmd, 0, "git" + AT + "github.com:o/r.git\n", "")

    assert rp.push_destination(str(tmp_path), runner=fake) == "github.com/o/r"


def test_push_destination_none_when_git_fails_or_missing(tmp_path):
    assert rp.push_destination(str(tmp_path), runner=lambda c, **k: subprocess.CompletedProcess(c, 1, "", "no remote")) is None

    def boom(*a, **k):
        raise FileNotFoundError("git")

    assert rp.push_destination(str(tmp_path), runner=boom) is None


# --- decision ----------------------------------------------------------------------------------------------

DEST = "github.com/o/r"


def test_private_without_collaborators_is_allowed():
    d = rp.decide_sync("private", False, DEST, approved=None)
    assert d.allowed is True and d.ask is False


@pytest.mark.parametrize(
    "visibility,collab",
    [("public", False), ("public", True), ("private", True), ("private", None), ("unknown", None), ("unknown", False), ("internal", False)],
)
def test_everything_else_asks_first(visibility, collab):
    d = rp.decide_sync(visibility, collab, DEST, approved=None)
    assert d.allowed is False and d.ask is True and DEST in d.message


def test_unknown_destination_asks_first_even_for_a_private_clean_repo():
    d = rp.decide_sync("private", False, None, approved=None)
    assert d.allowed is False and d.ask is True


@pytest.mark.parametrize("approved", [DEST])
def test_exact_approval_allows(approved):
    assert rp.decide_sync("public", None, DEST, approved=approved).allowed is True


@pytest.mark.parametrize("approved", ["github.com/o/other", "github.com/other/r", "gitlab.com/o/r", "o/r", "github.com/O/r", "github.com/o/r/", "github.com/o/r.git", ""])
def test_a_non_matching_approval_still_asks(approved):
    d = rp.decide_sync("public", None, DEST, approved=approved)
    assert d.allowed is False and d.ask is True


def test_approval_cannot_stand_in_for_an_unknown_destination():
    assert rp.decide_sync("public", None, None, approved="github.com/o/r").allowed is False
