"""Safety net for this suite: no test may call the live Jev/TypeSafe service, even when a key file exists on the machine.

The Jev client reads TYPESAFE_API_KEY, else the file TYPESAFE_API_KEY_FILE, else a default key file in the home directory. A test that
starts the gate with `--execute` and strips the TYPESAFE_* variables would fall back to that default file and make live calls. So every
test process gets (1) a key-file path that is never created, (2) no key variable, and (3) urllib pointed at a closed local port.
`gate_env()` in test_claim_gate.py builds the same environment for the node subprocess.
"""
import pytest

BLACKHOLE = 'http://127.0.0.1:9'    # nothing listens here: a call that tries to leave the machine fails locally


@pytest.fixture(autouse=True)
def no_live_jev(monkeypatch, tmp_path_factory):
    monkeypatch.delenv('TYPESAFE_API_KEY', raising=False)
    monkeypatch.setenv('TYPESAFE_API_KEY_FILE', str(tmp_path_factory.getbasetemp() / 'no-typesafe-key'))
    for name in ('HTTPS_PROXY', 'https_proxy', 'HTTP_PROXY', 'http_proxy', 'ALL_PROXY', 'all_proxy'):
        monkeypatch.setenv(name, BLACKHOLE)
    for name in ('NO_PROXY', 'no_proxy'):
        monkeypatch.delenv(name, raising=False)


@pytest.fixture(autouse=True)
def jev_usage_ledger_in_tmp(monkeypatch, tmp_path):
    """The usage ledger defaults to per-machine state outside the repo (JEV_USAGE_LEDGER overrides). A test that reached that default would
    spend the real monthly budget, so every test gets a ledger path inside its own temporary directory unless it passes one itself."""
    monkeypatch.setenv('JEV_USAGE_LEDGER', str(tmp_path / 'machine-state' / 'jev-usage.json'))
