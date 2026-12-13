"""locations.py: the data root is resolved from OBSIDIAN_DATA_ROOT or the obsidian_code checkout (via mise), never from a
hard-coded path. Unresolvable, or resolvable but without the vault marker, must stop and create nothing. The work folder
must be outside the vault and the topic folder inside it (symlink escapes are rejected)."""

import os
import subprocess
import sys

import pytest

from conftest import SCRIPTS, TOPIC, make_data_root
import locations

CLI = SCRIPTS / "locations.py"


def clean_env(tmp_path, **extra):
    """OBSIDIAN_DATA_ROOT を持たず、HOME を空の tmp にした環境（既定の obsidian_code checkout も無い）。"""
    env = {k: v for k, v in os.environ.items() if k != "OBSIDIAN_DATA_ROOT"}
    home = tmp_path / "home"
    home.mkdir(exist_ok=True)
    env["HOME"] = str(home)
    env.update(extra)
    return env


def run_cli(tmp_path, *args, **env_extra):
    return subprocess.run(
        [sys.executable, str(CLI), *map(str, args)], capture_output=True, text=True, env=clean_env(tmp_path, **env_extra)
    )


# --- resolution order ---------------------------------------------------------------------------

def test_env_var_wins_and_mise_is_not_called(tmp_path):
    root = make_data_root(tmp_path)

    def boom(*a, **k):
        raise AssertionError("mise must not be called when the env var is set")

    assert locations.resolve_data_root(env={"OBSIDIAN_DATA_ROOT": str(root)}, runner=boom, home=tmp_path / "h") == root


def test_falls_back_to_mise_exec_in_the_obsidian_code_checkout(tmp_path):
    root = make_data_root(tmp_path)
    home = tmp_path / "home"
    checkout = home / "code" / "obsidian_code"
    checkout.mkdir(parents=True)
    calls = []

    def fake(cmd, **kw):
        calls.append((cmd, kw.get("cwd")))
        return subprocess.CompletedProcess(cmd, 0, f"{root}\n", "")

    got = locations.resolve_data_root(env={}, runner=fake, home=home)
    assert got == root
    assert calls == [(["mise", "exec", "--", "printenv", "OBSIDIAN_DATA_ROOT"], str(checkout))]


def test_code_path_local_overrides_the_default_checkout(tmp_path):
    root = make_data_root(tmp_path)
    home = tmp_path / "home"
    other = tmp_path / "elsewhere"
    other.mkdir()
    marker = tmp_path / "code_path.local"
    marker.write_text(f"{other}\n", encoding="utf-8")
    seen = []

    def fake(cmd, **kw):
        seen.append(kw.get("cwd"))
        return subprocess.CompletedProcess(cmd, 0, f"{root}\n", "")

    locations.resolve_data_root(env={}, runner=fake, home=home, code_path_file=marker)
    assert seen == [str(other)]


@pytest.mark.parametrize("scenario", ["no_checkout", "mise_fails", "mise_empty", "mise_missing"])
def test_unresolvable_root_raises(tmp_path, scenario):
    home = tmp_path / "home"
    home.mkdir()
    if scenario != "no_checkout":
        (home / "code" / "obsidian_code").mkdir(parents=True)

    def fake(cmd, **kw):
        if scenario == "mise_fails":
            return subprocess.CompletedProcess(cmd, 1, "", "no such var")
        if scenario == "mise_missing":
            raise FileNotFoundError("mise")
        return subprocess.CompletedProcess(cmd, 0, "\n", "")

    with pytest.raises(locations.LocationError, match="解決できない"):
        locations.resolve_data_root(env={}, runner=fake, home=home)


# --- validation ---------------------------------------------------------------------------------

def test_valid_root_gives_work_and_vault_research_roots(tmp_path):
    root = make_data_root(tmp_path)
    loc = locations.validate_root(root)
    assert loc.work_root == root / "attachments" / "research"
    assert loc.vault_root == root / "vault" / "research"


@pytest.mark.parametrize("missing", ["root", "vault", "marker", "attachments"])
def test_missing_marker_or_directory_raises(tmp_path, missing):
    if missing == "root":
        root = tmp_path / "nope"
    else:
        root = make_data_root(tmp_path, vault=missing != "vault", marker=missing != "marker", attachments=missing != "attachments")
    with pytest.raises(locations.LocationError):
        locations.validate_root(root)


def test_vault_marker_must_be_a_directory(tmp_path):
    root = make_data_root(tmp_path, marker=False)
    (root / "vault" / ".obsidian").write_text("not a dir", encoding="utf-8")
    with pytest.raises(locations.LocationError, match=".obsidian"):
        locations.validate_root(root)


# --- topic names and containment ----------------------------------------------------------------

@pytest.mark.parametrize("name", ["20261212_ok", "20261212_a-b-1", "20261212_" + "a" * 111])
def test_valid_topic_names(name):
    assert len(name) <= 120
    assert locations.check_topic_name(name) == name


@pytest.mark.parametrize(
    "name",
    ["demo", "2026121_x", "20261212-x", "20261212_Upper", "20261212_日本語", "20261212_a/b", "../20261212_x", "20261212_", "20261212_" + "a" * 112, "20261212_a_b"],
)
def test_invalid_topic_names(name):
    with pytest.raises(locations.LocationError, match="話題"):
        locations.check_topic_name(name)


def test_topic_paths_are_on_their_own_side(tmp_path):
    loc = locations.validate_root(make_data_root(tmp_path))
    work, vault = locations.topic_paths(loc, TOPIC)
    assert work == loc.work_root / TOPIC and vault == loc.vault_root / TOPIC


def test_symlinked_vault_research_escaping_the_vault_is_rejected(tmp_path):
    root = make_data_root(tmp_path)
    outside = tmp_path / "outside"
    outside.mkdir()
    (root / "vault" / "research").symlink_to(outside)
    loc = locations.validate_root(root)
    with pytest.raises(locations.LocationError, match="外"):
        locations.topic_paths(loc, TOPIC)


def test_symlinked_topic_folder_escaping_is_rejected(tmp_path):
    root = make_data_root(tmp_path)
    (root / "attachments" / "research").mkdir()
    (root / "vault" / "research").mkdir()
    outside = tmp_path / "outside"
    outside.mkdir()
    (root / "attachments" / "research" / TOPIC).symlink_to(outside)
    loc = locations.validate_root(root)
    with pytest.raises(locations.LocationError, match="外"):
        locations.topic_paths(loc, TOPIC)


def test_attachments_inside_the_vault_is_rejected(tmp_path):
    """the work folder must be outside the vault: an attachments dir that is a symlink into the vault is a mix-up."""
    root = make_data_root(tmp_path, attachments=False)
    (root / "vault" / "inner").mkdir()
    (root / "attachments").symlink_to(root / "vault" / "inner")
    with pytest.raises(locations.LocationError, match="vault"):
        locations.validate_root(root)


# --- CLI ----------------------------------------------------------------------------------------

def test_cli_prints_resolved_paths(tmp_path):
    root = make_data_root(tmp_path)
    r = run_cli(tmp_path, TOPIC, OBSIDIAN_DATA_ROOT=str(root))
    assert r.returncode == 0, r.stderr
    kv = dict(line.split("=", 1) for line in r.stdout.splitlines())
    assert kv["work"] == str(root / "attachments" / "research" / TOPIC)
    assert kv["vault"] == str(root / "vault" / "research" / TOPIC)
    assert kv["work_root"] == str(root / "attachments" / "research")
    assert kv["vault_root"] == str(root / "vault" / "research")
    assert not (root / "attachments" / "research").exists()  # printing creates nothing


def test_cli_unresolvable_root_exits_nonzero_and_creates_nothing(tmp_path):
    r = run_cli(tmp_path, TOPIC, "--create-work")
    assert r.returncode != 0
    assert "解決できない" in r.stderr
    assert list((tmp_path / "home").iterdir()) == []


def test_cli_missing_vault_marker_exits_nonzero_and_creates_nothing(tmp_path):
    root = make_data_root(tmp_path, marker=False)
    r = run_cli(tmp_path, TOPIC, "--create-work", OBSIDIAN_DATA_ROOT=str(root))
    assert r.returncode != 0
    assert ".obsidian" in r.stderr
    assert not (root / "attachments" / "research").exists()


def test_cli_create_work_creates_only_the_work_folder(tmp_path):
    root = make_data_root(tmp_path)
    r = run_cli(tmp_path, TOPIC, "--create-work", OBSIDIAN_DATA_ROOT=str(root))
    assert r.returncode == 0, r.stderr
    assert (root / "attachments" / "research" / TOPIC / "sources").is_dir()
    assert not (root / "vault" / "research").exists()


def test_cli_bad_topic_name_exits_nonzero(tmp_path):
    root = make_data_root(tmp_path)
    r = run_cli(tmp_path, "Bad_Name", "--create-work", OBSIDIAN_DATA_ROOT=str(root))
    assert r.returncode != 0
    assert not (root / "attachments" / "research").exists()
