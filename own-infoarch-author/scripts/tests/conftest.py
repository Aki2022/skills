"""Test import paths: this skill's scripts, and its siblings' (the positioning layer and the docs dictionary reader)."""
import sys
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parents[1]
ROOT = SCRIPTS.parents[1]
for path in (ROOT / 'own-doc-update/scripts', ROOT / 'own-design-author/scripts', ROOT / 'own-positioning-author/scripts',
             ROOT / 'own-positioning-author/scripts/tests', SCRIPTS):
    if str(path) not in sys.path:
        sys.path.insert(0, str(path))


import pytest  # noqa: E402

# A closed local port: if anything ever tries to leave the machine through urllib, it fails here instead of reaching the service.
BLACKHOLE = 'http://127.0.0.1:9'


class LiveJevCall(AssertionError):
    """A test tried to call the live Jev/TypeSafe service. Tests pass a transport double instead."""


@pytest.fixture(autouse=True)
def no_live_jev(monkeypatch, tmp_path_factory):
    """No test in this suite may call the live Jev/TypeSafe service, even when a key file exists on the machine.

    1. The client's default key file is pointed at a file that is never created (a real key file is never read).
    2. The client's `_post` (the only function that opens a connection) raises, so a call without a transport double fails loudly.
    3. urllib is sent to a closed local port, so even if (2) were bypassed nothing leaves the machine.
    """
    monkeypatch.delenv('TYPESAFE_API_KEY', raising=False)
    monkeypatch.setenv('TYPESAFE_API_KEY_FILE', str(tmp_path_factory.getbasetemp() / 'no-typesafe-key'))
    for name in ('HTTPS_PROXY', 'https_proxy', 'HTTP_PROXY', 'http_proxy', 'ALL_PROXY', 'all_proxy'):
        monkeypatch.setenv(name, BLACKHOLE)
    for name in ('NO_PROXY', 'no_proxy'):
        monkeypatch.delenv(name, raising=False)
    import classify

    def refuse(payload, key, timeout):
        raise LiveJevCall('a test called the live Jev service (pass a transport double)')
    monkeypatch.setattr(classify, '_post', refuse)


@pytest.fixture(autouse=True)
def jev_usage_ledger_in_tmp(monkeypatch, tmp_path):
    """The usage ledger defaults to per-machine state outside the repo (JEV_USAGE_LEDGER overrides). A test that reached that default would
    spend the real monthly budget, so every test gets a ledger path inside its own temporary directory unless it passes one itself."""
    monkeypatch.setenv('JEV_USAGE_LEDGER', str(tmp_path / 'machine-state' / 'jev-usage.json'))
