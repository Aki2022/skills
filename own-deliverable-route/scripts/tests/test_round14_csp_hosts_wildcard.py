"""csp-hosts must not pass a declared measurement host only because connect-src / img-src hold a wildcard.

Observed (a product session testing on a real page, generic description): `script-src 'self' https://tagmanager.example;
img-src 'self' data: https:` let ANY host pass, even an invented one, because the broad `img-src https:` counted as "listed". The host's
script is blocked; the wildcard says nothing about that host. The documented fallback ("connect-src / img-src name the host") was
not what the code did.

Decision: `measurement.hosts` does not say which kind (script / connect / img) a host serves, so a host that passes ONLY through a
wildcard (`*`, a scheme source such as `https:`) in connect/img while its script is blocked is UNCHECKED (exit 3), not ok. Naming the
host (or `*.parent`) in connect-src / img-src, or any way of allowing the script, still passes. A legitimate pattern (script-src names
the tag manager, connect-src is `https:` for the send-only collect host) is resolved by declaring the kind: the outline's optional
`measurement.host_kinds` is passed as `--measurement-host-kinds host=kind[+kind],…`, and then exactly that kind's directive chain is
read (a wildcard in it counts as allowed). All hosts are invented (`*.example` / `.invalid` are reserved); nothing reaches the network.
"""
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import mod_eval, node  # noqa: F401,E402
from test_round10_deploy_layout import FILES, build, run  # noqa: E402
from test_round12_deploy_mechanical import csp_page, only_red, with_files  # noqa: E402

TAG = 'tagmanager.example'
COLLECT = 'collect.example.net'
REPORTER_CSP = "script-src 'self' https://tagmanager.example; img-src 'self' data: https:"


def csp_run(tmp_path, policy, hosts, kinds=None, **extra):
    out = build(tmp_path, with_files(**{'index.html': csp_page(policy)}, **extra))
    argv = ['--measurement-hosts', hosts] if hosts is not None else []
    if kinds is not None:
        argv += ['--measurement-host-kinds', kinds]
    return run(tmp_path, out, *argv)


def why(d):
    return d['unchecked_why']['csp-hosts']


# ================================================================ 1. a wildcard alone is not a pass (kind not declared)

def test_red_the_reported_case_an_invented_host_no_longer_passes_on_a_wildcard_img_src(tmp_path):
    rc, d, err = csp_run(tmp_path, REPORTER_CSP, 'tracker.invalid')
    assert rc == 3, (rc, err)
    assert 'csp-hosts' in d['unchecked'] and 'csp-hosts' not in d['checks']
    assert 'tracker.invalid' in why(d) and 'img-src' in why(d) and 'https:' in why(d)
    assert '確かめていない（合格にしない）' in why(d)


@pytest.mark.parametrize('policy,directive,wildcard', [
    ("script-src 'self' https://x.example; connect-src https:", 'connect-src', 'https:'),
    ("script-src 'self' https://x.example; connect-src *", 'connect-src', '*'),
    ("script-src 'self'; img-src http: data:", 'img-src', 'http:'),
    ("script-src 'self'; default-src https:", 'default-src', 'https:'),
])
def test_a_host_allowed_only_by_a_wildcard_in_connect_or_img_is_unchecked_and_names_the_host_and_the_wildcard(tmp_path, policy, directive, wildcard):
    rc, d, err = csp_run(tmp_path, policy, COLLECT)
    assert rc == 3, (rc, err)
    assert COLLECT in why(d) and directive in why(d) and f'「{wildcard}」' in why(d), why(d)
    assert '--measurement-host-kinds' in why(d), 'the way out is named'


@pytest.mark.parametrize('policy', [
    "script-src 'self'; connect-src https://collect.example.net",
    "script-src 'self'; img-src https://*.example.net",
    "script-src 'self'; connect-src https: https://collect.example.net",     # named next to a wildcard: named wins
    "script-src 'self'; img-src https:; connect-src https://collect.example.net:443/",
])
def test_green_naming_the_host_or_its_parent_in_connect_or_img_still_passes(tmp_path, policy):
    rc, d, err = csp_run(tmp_path, policy, COLLECT)
    assert rc == 0 and d['checks']['csp-hosts']['ok'], (rc, err, d['checks']['csp-hosts'])


@pytest.mark.parametrize('policy', [
    "script-src https: ", "script-src 'self' *", "script-src-elem http:; script-src 'self'", "default-src 'self' https://collect.example.net",
    "script-src 'self' https://collect.example.net; img-src https:",
])
def test_green_a_script_src_that_allows_the_host_passes_whatever_img_and_connect_say(tmp_path, policy):
    rc, d, err = csp_run(tmp_path, policy, COLLECT)
    assert rc == 0 and d['checks']['csp-hosts']['ok'], (rc, err, d['checks']['csp-hosts'])


def test_red_a_host_blocked_everywhere_still_fails_and_beats_an_unchecked_one(tmp_path):
    # tags.example.com (kind script) is blocked outright (exit 1); the undeclared collect host passes only by `connect-src https:` (unchecked).
    # A failure is not downgraded to unchecked.
    rc, d, err = csp_run(tmp_path, "script-src 'self'; connect-src https:", 'tags.example.com,collect.example.net', 'tags.example.com=script')
    assert rc == 1, (rc, err)
    only_red(d, 'csp-hosts')
    assert 'tags.example.com' in d['checks']['csp-hosts']['detail']


def test_a_wildcard_only_pass_in_one_policy_makes_the_whole_check_unchecked(tmp_path):
    # the page's meta passes the host by name; the output's _headers lets it through only by a wildcard
    page = csp_page("script-src 'self'; connect-src https://collect.example.net")
    out = build(tmp_path, with_files(**{'index.html': page, '_headers': "/*\n  Content-Security-Policy: script-src 'self'; img-src https:\n"}))
    rc, d, err = run(tmp_path, out, '--measurement-hosts', COLLECT)
    assert rc == 3 and COLLECT in why(d) and '_headers' in why(d), (rc, err)


# ================================================================ 2. declaring the kind resolves it

def test_green_script_names_the_tag_manager_and_connect_is_a_wildcard_for_the_collect_host_once_kinds_are_declared(tmp_path):
    policy = "script-src 'self' https://tagmanager.example; connect-src https:"
    rc, d, err = csp_run(tmp_path, policy, f'{TAG},{COLLECT}')
    assert rc == 3, 'without the kinds the collect host is only a wildcard'
    rc, d, err = csp_run(tmp_path, policy, f'{TAG},{COLLECT}', f'{TAG}=script,{COLLECT}=connect')
    assert rc == 0 and d['checks']['csp-hosts']['ok'], (rc, err)
    assert 'connect' in d['checks']['csp-hosts']['detail'] and d['csp']['host_kinds'] == {TAG: ['script'], COLLECT: ['connect']}


def test_the_reporters_case_with_the_kind_declared_img_passes_and_script_fails(tmp_path):
    rc, d, err = csp_run(tmp_path, REPORTER_CSP, 'tracker.invalid', 'tracker.invalid=img')
    assert rc == 0, (rc, err)
    rc, d, err = csp_run(tmp_path, REPORTER_CSP, 'tracker.invalid', 'tracker.invalid=script')
    assert rc == 1 and 'tracker.invalid' in d['checks']['csp-hosts']['detail'], (rc, err)


def test_red_a_declared_kind_reads_exactly_that_chain_a_script_host_is_not_rescued_by_img(tmp_path):
    rc, d, err = csp_run(tmp_path, "script-src 'self'; img-src https://collect.example.net", COLLECT, f'{COLLECT}=script')
    assert rc == 1 and COLLECT in d['checks']['csp-hosts']['detail'], (rc, err)


def test_red_a_connect_host_is_not_rescued_by_script_src(tmp_path):
    rc, d, err = csp_run(tmp_path, "script-src 'self' https://collect.example.net; connect-src 'self'", COLLECT, f'{COLLECT}=connect')
    assert rc == 1 and COLLECT in d['checks']['csp-hosts']['detail'], (rc, err)


@pytest.mark.parametrize('kind,policy', [
    ('script', "script-src-elem https:; script-src 'self'"),     # script-src-elem comes first in the script chain
    ('script', "default-src *"),
    ('connect', "connect-src *; default-src 'none'"),
    ('connect', "default-src https:"),
    ('img', "img-src http: https:; default-src 'none'"),
    ('img', "frame-ancestors 'none'"),                            # no directive in the chain at all = no restriction
])
def test_green_a_wildcard_or_no_rule_in_the_declared_kinds_own_chain_allows_the_host(tmp_path, kind, policy):
    rc, d, err = csp_run(tmp_path, policy, COLLECT, f'{COLLECT}={kind}')
    assert rc == 0 and d['checks']['csp-hosts']['ok'], (rc, err, d['checks']['csp-hosts'])


@pytest.mark.parametrize('kind,policy', [
    ('script', "script-src-elem 'self'; script-src https:"),     # script-src-elem wins over script-src
    ('connect', "connect-src 'self'; default-src https:"),
    ('connect', "connect-src 'none'"),
    ('img', "img-src 'self' data:"),
])
def test_red_a_declared_kind_whose_own_chain_does_not_allow_the_host_fails(tmp_path, kind, policy):
    rc, d, err = csp_run(tmp_path, policy, COLLECT, f'{COLLECT}={kind}')
    assert rc == 1, (rc, err)
    only_red(d, 'csp-hosts')


def test_a_host_with_two_kinds_must_be_allowed_for_both(tmp_path):
    policy = "script-src https://collect.example.net; connect-src 'self'"
    rc, d, err = csp_run(tmp_path, policy, COLLECT, f'{COLLECT}=script+connect')
    assert rc == 1, (rc, err)
    rc, d, err = csp_run(tmp_path, "script-src https://collect.example.net; connect-src https:", COLLECT, f'{COLLECT}=script+connect')
    assert rc == 0 and d['csp']['host_kinds'] == {COLLECT: ['script', 'connect']}, (rc, err)


def test_hosts_without_a_declared_kind_keep_the_wildcard_rule_next_to_declared_ones(tmp_path):
    policy = "script-src 'self'; connect-src https:"
    rc, d, err = csp_run(tmp_path, policy, f'{TAG},{COLLECT}', f'{COLLECT}=connect')
    assert rc == 3 and TAG in why(d) and COLLECT not in why(d), (rc, err)


def test_kinds_with_no_csp_declared_change_nothing(tmp_path):
    out = build(tmp_path, with_files())
    rc, d, err = run(tmp_path, out, '--measurement-hosts', COLLECT, '--measurement-host-kinds', f'{COLLECT}=img')
    assert rc == 0 and d['checks']['csp-hosts']['ok'], (rc, err)


# ================================================================ 3. input errors (never a quiet pass)

@pytest.mark.parametrize('kinds,hosts,needle', [
    (f'{COLLECT}=video', COLLECT, 'video'),                 # unknown kind
    (f'{COLLECT}', COLLECT, '='),                           # no kind
    (f'{COLLECT}=', COLLECT, 'kind'),                       # empty kind
    (f'other.example.net=img', COLLECT, 'other.example.net'),   # not a declared host
    (f'{COLLECT}=img,{COLLECT}=connect', COLLECT, '重複'),   # twice
    (f'{COLLECT}=img+img', COLLECT, '重複'),
    ('https://collect.example.net=img', COLLECT, 'スキーム'),   # the host rule
    (f'{COLLECT}=img', 'none', 'none'),                      # kinds for no hosts
    (f'{COLLECT}=img', None, '--measurement-hosts'),         # kinds without the host list
])
def test_malformed_kinds_are_an_input_error_naming_the_problem(tmp_path, kinds, hosts, needle):
    rc, d, err = csp_run(tmp_path, REPORTER_CSP, hosts, kinds)
    assert rc == 2 and needle in err, (rc, err)


# ================================================================ 4. the outline declares the kinds (single source)

HOST = 'tags.measure.example'
OTHER = 'cdn.other.example'
REASON = 'タグマネージャーで計測する（オーナー決定）'
CONSENT = '公開済みのプライバシーポリシー（計測の記載）'


def decision(raw):
    return mod_eval('gate_lib.mjs', f'M.measurementDecision({json.dumps(raw)}, {{}})')


def declared(**kinds):
    return {'hosts': [HOST, OTHER], 'reason': REASON, 'consent': CONSENT, **kinds}


def test_the_outline_may_declare_one_kind_or_several_per_host_and_carries_them_in_the_decision():
    d = decision(declared(host_kinds={HOST: 'script', OTHER: ['connect', 'img']}))
    assert d['state'] == 'declared' and d['problems'] == [], d
    assert d['hostKinds'] == {HOST: ['script'], OTHER: ['connect', 'img']}


def test_host_kinds_is_optional():
    d = decision(declared())
    assert d['state'] == 'declared' and d['hostKinds'] == {}


@pytest.mark.parametrize('kinds,needle', [
    ({'elsewhere.example': 'script'}, 'elsewhere.example'),     # not in hosts
    ({HOST: 'video'}, 'video'),
    ({HOST: []}, HOST),
    ({HOST: ['img', 'img']}, '重複'),
    ({HOST: 3}, HOST),
    (['script'], 'host_kinds'),
    ('script', 'host_kinds'),
])
def test_a_malformed_host_kinds_makes_the_declaration_invalid_and_names_the_problem(kinds, needle):
    d = decision(declared(host_kinds=kinds))
    assert d['state'] == 'invalid' and any(needle in p for p in d['problems']), d


def test_the_outline_loader_does_not_warn_host_kinds_as_unknown_and_carries_it(tmp_path):
    import subprocess
    from test_outline_check import SCRIPTS, outline_yaml
    extra = f'measurement:\n  hosts: [{HOST}]\n  host_kinds: {{{HOST}: script}}\n  reason: {REASON}\n  consent: {CONSENT}\n'
    (tmp_path / 'o.yaml').write_text(outline_yaml(extra=extra), encoding='utf-8')
    code = f'import {{loadOutline}} from {json.dumps((SCRIPTS / "outline_lib.mjs").as_uri())}; const o = loadOutline({json.dumps(str(tmp_path / "o.yaml"))}); console.log(JSON.stringify({{m: o.measurement, w: o.warnings}}))'
    r = subprocess.run(['node', '--input-type=module', '-e', code], capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    out = json.loads(r.stdout)
    assert out['m']['host_kinds'] == {HOST: 'script'} and not any('measurement' in w for w in out['w']), out


def test_the_kind_vocabulary_has_one_source_the_outline_and_the_csp_chains_agree():
    kinds = mod_eval('gate_lib.mjs', 'M.MEASUREMENT_HOST_KINDS')
    chains = mod_eval('deploy_lib.mjs', 'Object.fromEntries(["script", "connect", "img"].map((k) => [k, M.policyAllowsHost("default-src *", "a.example", [k]).checked.length]))')
    assert kinds == ['script', 'connect', 'img'] and all(n == 1 for n in chains.values()), (kinds, chains)
    # a kind the outline accepts must be one the CSP reader can follow: ask it for each
    for k in kinds:
        assert mod_eval('deploy_lib.mjs', f'M.policyAllowsHost("img-src *; connect-src *; script-src *", "a.example", ["{k}"]).status') == 'ok'
