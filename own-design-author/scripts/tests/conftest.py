"""Keep every test off the real machine state.

The Jev/TypeSafe usage ledger lives in per-machine state outside any repository (`JEV_USAGE_LEDGER` overrides where). A test that
reached the default would read and write the real ledger and spend the real monthly budget, so every test gets a ledger path inside
its own temporary directory unless it sets one itself.
"""
import pytest


@pytest.fixture(autouse=True)
def jev_usage_ledger_in_tmp(monkeypatch, tmp_path):
    monkeypatch.setenv('JEV_USAGE_LEDGER', str(tmp_path / 'machine-state' / 'jev-usage.json'))
