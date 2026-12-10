"""A page that carries a measurement tag can declare its hosts in the outline; the network check then fails only on the rest.

Observed (a real product run, generic description): the owner decided to add a tag manager (a script and a noscript iframe from a
third-party host). `outline_check`'s `network` check failed on any external request and the reference called measurement wiring out of
scope, so a page with measurement was red forever and the outline had nowhere to say "this host is intentional".

Decision: the outline declares `measurement: {hosts: [<bare hostname>], reason: <why>, consent: <where consent / the notice is stated>}`.
`network` then fails only on (a) a request to a host that is not declared, (b) a declaration that is incomplete (no reason or no consent
place, a host that is not a bare hostname), (c) a declared host the page never requests (a stale declaration). Declared hosts are never
sent to the network during the check: the request is answered with an empty stub, and its count per host is recorded in the ledger.
Hosts are invented (`*.example` is reserved); nothing here reaches the network.
"""
import json
import subprocess
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, failed, mod_eval, outline_yaml, page_html, pw_dir, run_check, work  # noqa: F401,E402

HOST = 'tags.measure.example'
OTHER = 'cdn.other.example'
REASON = 'タグマネージャーで計測する（オーナー決定）'
CONSENT = '公開済みのプライバシーポリシー（計測の記載）'


def declaration(hosts=(HOST,), reason=REASON, consent=CONSENT):
    lines = ['measurement:', f'  hosts: [{", ".join(hosts)}]']
    if reason is not None:
        lines.append(f'  reason: {reason}')
    if consent is not None:
        lines.append(f'  consent: {consent}')
    return '\n'.join(lines) + '\n'


def tag_page(*hosts, **kw):
    """A page whose head loads one script from each host (the tag manager pattern); a noscript iframe sits in the body."""
    head = ''.join(f'<script async src="https://{h}/gtm.js?id=X-1"></script>' for h in hosts)
    noscript = ''.join(f'<noscript><iframe src="https://{h}/ns.html?id=X-1" height="0" width="0"></iframe></noscript>' for h in hosts)
    return page_html(head=head, body=noscript, **kw)


def decision(raw, repo=None):
    arg = json.dumps(raw)
    opts = '{repoDir: ' + json.dumps(str(repo)) + '}' if repo else '{}'
    return mod_eval('gate_lib.mjs', f'M.measurementDecision({arg}, {opts})')


# ================================================================ the declaration (no browser)

def test_no_measurement_key_is_state_none_and_declares_nothing():
    d = decision(None)
    assert d['state'] == 'none' and d['hosts'] == [] and d['problems'] == []


def test_a_complete_declaration_is_declared():
    d = decision({'hosts': [HOST, OTHER], 'reason': REASON, 'consent': CONSENT})
    assert d['state'] == 'declared' and d['hosts'] == [HOST, OTHER] and d['problems'] == []
    assert d['reason'] == REASON and d['consent'] == CONSENT


@pytest.mark.parametrize('raw,needle', [
    ({'hosts': [HOST], 'consent': CONSENT}, 'reason'),
    ({'hosts': [HOST], 'reason': '', 'consent': CONSENT}, 'reason'),
    ({'hosts': [HOST], 'reason': '<理由>', 'consent': CONSENT}, 'reason'),
    ({'hosts': [HOST], 'reason': REASON}, 'consent'),
    ({'hosts': [HOST], 'reason': REASON, 'consent': '提案：どこに書くか決める'}, 'consent'),
    ({'hosts': [HOST], 'reason': REASON, 'consent': '対象外：使わない'}, 'consent'),
    ({'reason': REASON, 'consent': CONSENT}, 'hosts'),
    ({'hosts': [], 'reason': REASON, 'consent': CONSENT}, 'hosts'),
    ({'hosts': [HOST, HOST], 'reason': REASON, 'consent': CONSENT}, '重複'),
    ({'hosts': [HOST], 'reason': REASON, 'consent': CONSENT, 'vendor': 'x'}, '知らないキー'),
    ('tags.measure.example', 'measurement'),
])
def test_an_incomplete_declaration_is_invalid_and_names_what_is_missing(raw, needle):
    d = decision(raw)
    assert d['state'] == 'invalid' and d['problems'], d
    assert any(needle in p for p in d['problems']), d


@pytest.mark.parametrize('bad', [
    'https://tags.measure.example', 'tags.measure.example/path', '*.measure.example', 'tags.measure.example:443', 'Tags.Measure.Example',
    '192.0.2.1', 'localhost', 'tags..measure.example', 'tags.measure.example.', ' tags.measure.example', 'tags_measure.example', '',
])
def test_a_host_that_is_not_a_bare_lowercase_hostname_is_invalid(bad):
    d = decision({'hosts': [bad], 'reason': REASON, 'consent': CONSENT})
    assert d['state'] == 'invalid' and any('hosts' in p for p in d['problems']), d


def test_an_empty_measurement_key_is_not_silently_ignored(tmp_path):
    """`measurement:` with nothing under it is a declaration with nothing in it, not "no declaration"."""
    (tmp_path / 'o.yaml').write_text(outline_yaml(extra='measurement:\n'), encoding='utf-8')
    code = (f'import {{loadOutline}} from {json.dumps((SCRIPTS / "outline_lib.mjs").as_uri())}; import {{measurementDecision}} from {json.dumps((SCRIPTS / "gate_lib.mjs").as_uri())};'
            f'const o = loadOutline({json.dumps(str(tmp_path / "o.yaml"))}); console.log(JSON.stringify(measurementDecision(o.measurement)))')
    r = subprocess.run(['node', '--input-type=module', '-e', code], capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    d = json.loads(r.stdout)
    assert d['state'] == 'invalid' and any('hosts' in p for p in d['problems']), d


def test_consent_must_point_at_a_place_that_exists_when_a_repo_is_given(tmp_path):
    (tmp_path / 'docs').mkdir()
    (tmp_path / 'docs' / 'privacy.md').write_text('第 5 条 計測\n', encoding='utf-8')
    ok = decision({'hosts': [HOST], 'reason': REASON, 'consent': 'repo:docs/privacy.md'}, repo=tmp_path)
    assert ok['state'] == 'declared', ok
    gone = decision({'hosts': [HOST], 'reason': REASON, 'consent': 'repo:docs/missing.md'}, repo=tmp_path)
    assert gone['state'] == 'invalid' and any('consent' in p for p in gone['problems']), gone


def test_the_outline_loader_carries_measurement_through_and_does_not_warn_it_as_unknown(tmp_path):
    (tmp_path / 'o.yaml').write_text(outline_yaml(extra=declaration()), encoding='utf-8')
    code = f'import {{loadOutline}} from {json.dumps((SCRIPTS / "outline_lib.mjs").as_uri())}; const o = loadOutline({json.dumps(str(tmp_path / "o.yaml"))}); console.log(JSON.stringify({{m: o.measurement, w: o.warnings}}))'
    r = subprocess.run(['node', '--input-type=module', '-e', code], capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    out = json.loads(r.stdout)
    assert out['m']['hosts'] == [HOST] and not any('measurement' in w for w in out['w']), out


# ================================================================ the network check (browser)

def test_green_only_declared_hosts_are_requested_and_each_count_is_recorded(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, tag_page(HOST), outline=outline_yaml(extra=declaration()))
    assert rc == 0 and failed(d) == [], out
    assert d['checks']['network']['ok'] is True
    assert d['measurement']['state'] == 'declared' and d['measurement']['reason'] == REASON and d['measurement']['consent'] == CONSENT
    assert d['measurement']['hosts'] == {HOST: {'wide': 1, 'narrow': 1}}, d['measurement']
    assert HOST in d['checks']['network']['detail'], 'the receipt line names the declared host and its count'
    assert d['measurement']['undeclared'] == []


def test_red_an_undeclared_host_is_still_a_failure_next_to_a_declared_one(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, tag_page(HOST, OTHER), outline=outline_yaml(extra=declaration()))
    assert rc == 1 and failed(d) == ['network'], out
    assert OTHER in d['checks']['network']['detail'] and d['measurement']['undeclared'], d['checks']['network']
    assert d['measurement']['hosts'][HOST] == {'wide': 1, 'narrow': 1}


def test_red_without_any_declaration_an_external_request_is_still_a_failure(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, tag_page(HOST), outline=outline_yaml())
    assert rc == 1 and failed(d) == ['network'] and HOST in d['checks']['network']['detail'], out
    assert d['measurement']['state'] == 'none'


@pytest.mark.parametrize('kw,needle', [({'reason': None}, 'reason'), ({'consent': None}, 'consent'), ({'hosts': ('https://tags.measure.example',)}, 'hosts')])
def test_red_an_incomplete_declaration_fails_network_and_does_not_declare_the_host(pw_dir, work, kw, needle):
    rc, d, out = run_check(pw_dir, work, tag_page(HOST), outline=outline_yaml(extra=declaration(**kw)))
    assert rc == 1 and failed(d) == ['network'], out
    assert needle in d['checks']['network']['detail'], d['checks']['network']
    assert d['measurement']['state'] == 'invalid'
    assert d['measurement']['hosts'] == {} and any(HOST in u for u in d['measurement']['undeclared']), 'an incomplete declaration declares nothing: the request still counts as undeclared'


def test_red_a_declared_host_the_page_never_requests_is_a_stale_declaration(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=outline_yaml(extra=declaration()))
    assert rc == 1 and failed(d) == ['network'], out
    assert '使われていない' in d['checks']['network']['detail'] and HOST in d['checks']['network']['detail']
    assert d['measurement']['stale'] == [HOST]


def test_a_declared_host_gets_a_valid_image_stub_so_a_tracking_pixel_does_not_break_the_images_check(pw_dir, work):
    html = page_html(body=f'<img src="https://{HOST}/pixel.gif" width="1" height="1" alt="">')
    rc, d, out = run_check(pw_dir, work, html, outline=outline_yaml(extra=declaration()))
    assert rc == 0 and failed(d) == [], out
    assert d['measurement']['hosts'][HOST]['wide'] == 1
