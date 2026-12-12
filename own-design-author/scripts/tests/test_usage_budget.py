"""The Jev/TypeSafe budget is a per-calendar-month cap on attempted judgments, kept in a per-machine ledger outside the skills tree.

Every test uses a transport double and a temporary ledger; none calls the service or touches the real home.
Time is injected (`_now`) so month rollover is tested without waiting for one.
"""
import copy
import datetime as dt
import hashlib
import json
from pathlib import Path
import re

import pytest

from test_core import SKILL  # noqa: F401  (puts scripts/ on sys.path)
import classify as api
import judgment_run as jr
from judgment_ledger import candidate

SKILLS_ROOT = Path(__file__).resolve().parents[3]
OLD_LEDGER = SKILLS_ROOT / 'own-design-author/catalog/classification-usage.json'
UTC = dt.timezone.utc
JST = dt.timezone(dt.timedelta(hours=9))
DEC = dt.datetime(2026, 12, 12, 3, 0, tzinfo=UTC)
CAP = 10


@pytest.fixture
def cap10(monkeypatch, tmp_path):
    """A policy file whose monthly cap is small enough to hit; the code must read the cap from the policy, nowhere else."""
    policy = json.loads((SKILL / 'references/execution-policy.json').read_text(encoding='utf-8'))
    policy['jev_usage']['max_judgments_per_month'] = CAP
    path = tmp_path / 'execution-policy.json'
    path.write_text(json.dumps(policy), encoding='utf-8')
    monkeypatch.setattr(api, 'EXECUTION_POLICY', path)
    return path


def batch(questions, at=None):
    entry = {'model': 'jev-1.13.0', 'questions': questions, 'status': 'succeeded', 'duration_seconds': 0.1,
             'input_tokens': 1, 'output_tokens': 1, 'usage_derived_usd': 0.0}
    if at is not None:
        entry['at'] = at
    return entry


def write_ledger(path, batches, attempted=None):
    attempted = sum(b['questions'] for b in batches) if attempted is None else attempted
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps({'schema_version': 1, 'attempted_judgments': attempted, 'batches': batches}), encoding='utf-8')
    return path


def catalog_file(tmp_path, count):
    from test_classify import item
    path = tmp_path / 'catalog.json'
    path.write_text(json.dumps({'schema_version': 1, 'version': 't', 'items': [item(n + 1) for n in range(count)]}), encoding='utf-8')
    return path


def answering(calls):
    from test_classify import answer

    def respond(payload, key, timeout):
        calls.append(copy.deepcopy(payload))
        policy = api.load_policy()
        return {'model': payload['model'], 'answers': {q: answer(policy) for q in payload['questions']},
                'usage': {'input_tokens': 10, 'output_tokens': 2}}
    return respond


@pytest.fixture(autouse=True)
def key(monkeypatch):
    monkeypatch.setenv('TYPESAFE_API_KEY', 'test-secret')


# --- the cap has one source -------------------------------------------------------------------------------------------------------

def test_the_monthly_cap_lives_only_in_execution_policy():
    policy = json.loads((SKILL / 'references/execution-policy.json').read_text(encoding='utf-8'))
    assert type(policy['jev_usage']['max_judgments_per_month']) is int and policy['jev_usage']['max_judgments_per_month'] > 0
    assert 'max_judgments' not in policy['classify'], 'the old lifetime number must not survive beside the monthly one'
    assert api.monthly_cap() == policy['jev_usage']['max_judgments_per_month']
    assert not hasattr(api, 'MAX_JUDGMENTS')
    for name in ('classify.py', 'judgment_run.py'):
        source = (SKILL / 'scripts' / name).read_text(encoding='utf-8')
        assert not re.search(r'\b(2000|5000|20000)\b', source), f'{name} hardcodes a judgment cap'


def test_a_policy_without_a_usable_cap_stops_instead_of_guessing(monkeypatch, tmp_path):
    for body in ('{}', '{"jev_usage": {}}', '{"jev_usage": {"max_judgments_per_month": 0}}',
                 '{"jev_usage": {"max_judgments_per_month": true}}', '{"jev_usage": {"max_judgments_per_month": "20000"}}'):
        bad = tmp_path / 'p.json'
        bad.write_text(body, encoding='utf-8')
        monkeypatch.setattr(api, 'EXECUTION_POLICY', bad)
        with pytest.raises(api.ClassificationError, match='invalid-policy'):
            api.monthly_cap()


# --- the month cap is checked before paying ---------------------------------------------------------------------------------------

def test_classify_stops_before_any_call_when_the_month_would_exceed_the_cap(tmp_path, cap10, monkeypatch):
    ledger = write_ledger(tmp_path / 'usage.json', [batch(8, '2026-12-03T00:00:00Z')])
    before = ledger.read_bytes()
    monkeypatch.setattr(api, 'read_api_key', lambda: pytest.fail('auth read although the month is over budget'))
    with pytest.raises(api.ClassificationError, match='budget-exceeded'):
        api.run(catalog_file(tmp_path, 3), ledger, limit=3, _now=lambda: DEC, _transport=lambda *a: pytest.fail('paid over the cap'))
    assert ledger.read_bytes() == before


def test_the_cap_is_inclusive_and_counts_this_runs_selection(tmp_path, cap10):
    ledger = write_ledger(tmp_path / 'usage.json', [batch(7, '2026-12-03T00:00:00Z')])
    calls = []
    result = api.run(catalog_file(tmp_path, 3), ledger, limit=3, _now=lambda: DEC, _transport=answering(calls))
    assert result['classified'] == 3 and result['month_attempted_judgments'] == CAP
    more = tmp_path / 'more'
    more.mkdir()
    with pytest.raises(api.ClassificationError, match='budget-exceeded'):
        api.run(catalog_file(more, 1), ledger, limit=1, _now=lambda: DEC, _transport=lambda *a: pytest.fail('paid over the cap'))


def test_judgment_run_stops_before_any_call_when_the_month_would_exceed_the_cap(tmp_path, cap10, monkeypatch):
    source, output = tmp_path / 'candidates.json', tmp_path / 'judgment-answers.json'
    rows = [candidate('doc-relevance', f'dads-{i:06d}', f'Policy {i}', {'title': 'Brand'}) for i in range(4)]
    source.write_text(json.dumps({'judgment_candidates': rows}), encoding='utf-8')
    ledger = write_ledger(tmp_path / 'usage.json', [batch(8, '2026-12-03T00:00:00Z')])
    before = ledger.read_bytes()
    monkeypatch.setattr(api, 'read_api_key', lambda: pytest.fail('auth read although the month is over budget'))
    with pytest.raises(api.ClassificationError, match='budget-exceeded'):
        jr.run(source, output, 4, _usage_path=ledger, _now=lambda: DEC, _transport=lambda *a: pytest.fail('paid over the cap'))
    assert ledger.read_bytes() == before and not output.exists()


def test_the_dry_run_also_refuses_an_over_budget_month(tmp_path, cap10):
    ledger = write_ledger(tmp_path / 'usage.json', [batch(10, '2026-12-03T00:00:00Z')])
    with pytest.raises(api.ClassificationError, match='budget-exceeded'):
        api.run(catalog_file(tmp_path, 1), ledger, limit=1, dry_run=True, _now=lambda: DEC)


def test_a_per_call_override_can_only_lower_the_cap(tmp_path, cap10):
    ledger = write_ledger(tmp_path / 'usage.json', [batch(1, '2026-12-03T00:00:00Z')])
    with pytest.raises(api.ClassificationError, match='budget-exceeded'):      # lowered to 2: 1 + 3 > 2
        api.run(catalog_file(tmp_path, 3), ledger, limit=3, max_judgments=2, _now=lambda: DEC, _transport=lambda *a: pytest.fail('paid'))
    ledger = write_ledger(tmp_path / 'usage.json', [batch(8, '2026-12-03T00:00:00Z')])
    with pytest.raises(api.ClassificationError, match='budget-exceeded'):      # "raised" to 1000: the policy cap still holds
        api.run(catalog_file(tmp_path, 3), ledger, limit=3, max_judgments=1000, _now=lambda: DEC, _transport=lambda *a: pytest.fail('paid'))


# --- rollover ---------------------------------------------------------------------------------------------------------------------

def test_a_new_calendar_month_starts_the_count_from_zero(tmp_path, cap10):
    ledger = write_ledger(tmp_path / 'usage.json', [batch(10, '2026-12-03T00:00:00Z')])
    december_end = dt.datetime(2026, 12, 31, 23, 59, 59, tzinfo=UTC)
    with pytest.raises(api.ClassificationError, match='budget-exceeded'):
        api.run(catalog_file(tmp_path, 3), ledger, limit=3, _now=lambda: december_end, _transport=lambda *a: pytest.fail('paid'))
    january = dt.datetime(2027, 1, 1, 0, 0, 0, tzinfo=UTC)
    calls = []
    result = api.run(catalog_file(tmp_path, 3), ledger, limit=3, _now=lambda: january, _transport=answering(calls))
    assert result['month'] == '2027-01' and result['month_attempted_judgments'] == 3 and result['attempted_judgments'] == 13
    saved = json.loads(ledger.read_text(encoding='utf-8'))
    assert saved['batches'][-1]['at'] == '2027-01-01T00:00:00Z' and saved['batches'][0]['at'] == '2026-12-03T00:00:00Z'


def test_the_month_is_utc_whatever_the_machine_zone(tmp_path, cap10):
    ledger = write_ledger(tmp_path / 'usage.json', [batch(10, '2026-12-03T00:00:00Z')])
    # 2027-01-01 08:59:59 in Tokyo is still 2026-12-31 23:59:59 UTC: December's budget applies.
    tokyo_new_year_morning = dt.datetime(2027, 1, 1, 8, 59, 59, tzinfo=JST)
    with pytest.raises(api.ClassificationError, match='budget-exceeded'):
        api.run(catalog_file(tmp_path, 1), ledger, limit=1, _now=lambda: tokyo_new_year_morning, _transport=lambda *a: pytest.fail('paid'))
    assert api.run(catalog_file(tmp_path, 1), ledger, limit=1, dry_run=True,
                   _now=lambda: dt.datetime(2027, 1, 1, 9, 0, 0, tzinfo=JST))['month'] == '2027-01'


# --- legacy ledgers: undated counts are shown, never charged, never lost ------------------------------------------------------------

def test_undated_legacy_counts_are_reported_not_charged_to_the_month(tmp_path, cap10):
    legacy = write_ledger(tmp_path / 'usage.json', [batch(100), batch(50)], attempted=4000)   # 4000 attempts, 150 itemised, none dated
    calls = []
    result = api.run(catalog_file(tmp_path, 3), legacy, limit=3, dry_run=True, _now=lambda: DEC)
    assert result['month_attempted_judgments'] == 0
    assert result['undated_attempted_judgments'] == 4000, 'legacy counts must be reported, not vanish into zero'
    assert result['attempted_judgments'] == 4000        # the old lifetime total, shown for information
    result = api.run(catalog_file(tmp_path, 3), legacy, limit=3, _now=lambda: DEC, _transport=answering(calls))
    assert result['classified'] == 3 and result['month_attempted_judgments'] == 3 and result['undated_attempted_judgments'] == 4000
    saved = json.loads(legacy.read_text(encoding='utf-8'))
    assert saved['attempted_judgments'] == 4003 and [b.get('at') for b in saved['batches'][:2]] == [None, None]
    assert saved['batches'][-1]['at'] == '2026-12-12T03:00:00Z'


def test_a_malformed_date_is_refused_not_treated_as_undated(tmp_path, cap10):
    for bad in ('yesterday', '2026-13-01T00:00:00Z', '2026-12-03', 20261203, None):
        entry = batch(9)
        entry['at'] = bad
        ledger = write_ledger(tmp_path / 'usage.json', [entry])
        with pytest.raises(api.ClassificationError, match='invalid-usage-ledger'):
            api.run(catalog_file(tmp_path, 1), ledger, limit=1, dry_run=True, _now=lambda: DEC)


# --- where the ledger lives -------------------------------------------------------------------------------------------------------

@pytest.mark.parametrize('env', [
    {}, {'XDG_STATE_HOME': 'STATE'}, {'XDG_STATE_HOME': 'relative/is/ignored'}, {'JEV_USAGE_LEDGER': 'OVERRIDE'}])
def test_the_default_ledger_is_never_inside_the_skills_tree(tmp_path, env):
    environ = {'HOME': str(tmp_path / 'home')}
    for name, value in env.items():
        environ[name] = str(tmp_path / value.lower()) if value in ('STATE', 'OVERRIDE') else value
    path = api.default_usage_path(environ)
    assert path.is_absolute() and ('JEV_USAGE_LEDGER' in env or path.name == 'jev-usage.json')
    assert SKILLS_ROOT not in (path, *path.parents), path
    assert path != OLD_LEDGER


def test_the_default_follows_the_xdg_state_dir_then_home(tmp_path):
    assert api.default_usage_path({'HOME': str(tmp_path / 'h'), 'XDG_STATE_HOME': str(tmp_path / 's')}) == tmp_path / 's/own-design-author/jev-usage.json'
    assert api.default_usage_path({'HOME': str(tmp_path / 'h')}) == tmp_path / 'h/.local/state/own-design-author/jev-usage.json'
    explicit = tmp_path / 'elsewhere/ledger.json'
    assert api.default_usage_path({'HOME': str(tmp_path / 'h'), 'JEV_USAGE_LEDGER': str(explicit)}) == explicit


def test_an_override_that_points_into_the_skills_tree_is_refused(tmp_path):
    for inside in (OLD_LEDGER, SKILLS_ROOT / 'own-design-author/catalog/new-usage.json', SKILLS_ROOT / 'jev-usage.json'):
        with pytest.raises(api.ClassificationError, match='usage-ledger-in-skills'):
            api.default_usage_path({'HOME': str(tmp_path), 'JEV_USAGE_LEDGER': str(inside)})
    with pytest.raises(api.ClassificationError, match='usage-ledger-in-skills'):
        api.default_usage_path({'HOME': str(SKILLS_ROOT)})       # a home that would put the state dir inside the tree


def test_the_default_run_creates_its_directory_and_dates_the_batch(tmp_path, monkeypatch):
    target = tmp_path / 'not/yet/there/jev-usage.json'
    monkeypatch.setenv('JEV_USAGE_LEDGER', str(target))
    calls = []
    old = hashlib.sha256(OLD_LEDGER.read_bytes()).hexdigest()
    result = api.run(catalog_file(tmp_path, 2), None, limit=2, _now=lambda: DEC, _transport=answering(calls))
    assert result['classified'] == 2 and target.is_file()
    saved = json.loads(target.read_text(encoding='utf-8'))
    assert saved['attempted_judgments'] == 2 and saved['batches'][0]['at'] == '2026-12-12T03:00:00Z'
    assert hashlib.sha256(OLD_LEDGER.read_bytes()).hexdigest() == old, 'the old in-tree ledger must not be written any more'


def test_a_dry_run_creates_nothing_even_on_the_default_path(tmp_path, monkeypatch):
    target = tmp_path / 'fresh/jev-usage.json'
    monkeypatch.setenv('JEV_USAGE_LEDGER', str(target))
    result = api.run(catalog_file(tmp_path, 2), None, limit=2, dry_run=True, _now=lambda: DEC)
    assert result['selected'] == 2 and not target.parent.exists()


def test_judgment_run_uses_the_default_ledger_and_creates_it(tmp_path, monkeypatch):
    target = tmp_path / 'state/jev-usage.json'
    monkeypatch.setenv('JEV_USAGE_LEDGER', str(target))
    source, output = tmp_path / 'candidates.json', tmp_path / 'judgment-answers.json'
    rows = [candidate('doc-relevance', f'dads-{i:06d}', f'Policy {i}', {'title': 'Brand'}) for i in range(2)]
    source.write_text(json.dumps({'judgment_candidates': rows}), encoding='utf-8')
    assert jr.run(source, output, 2, dry_run=True, _now=lambda: DEC)['selected'] == 2 and not target.exists()
    transport = lambda payload, key, timeout: {'model': payload['model'], 'usage': {'input_tokens': 5, 'output_tokens': 1},  # noqa: E731
        'answers': {q: {'type': 'noul', 'noul': 0.1} for q in payload['questions']}}
    result = jr.run(source, output, 2, _now=lambda: DEC, _transport=transport)
    assert result['answered'] == 2 and result['month_attempted_judgments'] == 2
    assert json.loads(target.read_text(encoding='utf-8'))['batches'][0]['at'] == '2026-12-12T03:00:00Z'
    assert not hasattr(jr, 'USAGE')


def test_an_explicit_missing_ledger_is_still_refused_by_judgment_run(tmp_path):
    source, output = tmp_path / 'candidates.json', tmp_path / 'judgment-answers.json'
    source.write_text(json.dumps({'judgment_candidates': [candidate('doc-relevance', 'dads-000001', 'Policy', {'title': 'Brand'})]}), encoding='utf-8')
    with pytest.raises(api.ClassificationError, match='usage-ledger-required'):
        jr.run(source, output, 1, dry_run=True, _usage_path=tmp_path / 'typo.json')


def test_the_cli_needs_no_ledger_argument_and_reports_the_month(tmp_path, monkeypatch, capsys):
    target = tmp_path / 'cli/jev-usage.json'
    monkeypatch.setenv('JEV_USAGE_LEDGER', str(target))
    assert api.main(['--catalog', str(catalog_file(tmp_path, 1)), '--limit', '1', '--dry-run']) == 0
    out = json.loads(capsys.readouterr().out)
    assert out['month'] and out['month_attempted_judgments'] == 0 and out['undated_attempted_judgments'] == 0 and not target.exists()
    other = tmp_path / 'other.json'
    write_ledger(other, [batch(3, dt.datetime.now(UTC).strftime('%Y-%m-%dT%H:%M:%SZ'))])
    assert api.main(['--catalog', str(catalog_file(tmp_path, 1)), '--usage-ledger', str(other), '--limit', '1', '--dry-run']) == 0
    assert json.loads(capsys.readouterr().out)['month_attempted_judgments'] == 3


def test_no_script_names_the_old_in_tree_ledger():
    offenders = []
    for skill in SKILLS_ROOT.glob('own-*'):
        for path in list((skill / 'scripts').rglob('*.py')) + list((skill / 'scripts').rglob('*.mjs')):
            if 'tests' in path.parts:
                continue
            if 'classification-usage' in path.read_text(encoding='utf-8', errors='replace'):
                offenders.append(str(path.relative_to(SKILLS_ROOT)))
    assert not offenders, offenders
