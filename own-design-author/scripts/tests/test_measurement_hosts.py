"""Declared measurement hosts: one host rule, and a fixed render that never sends them to the network.

Observed (a real product run, generic description): a page carried a tag manager (a script from a third-party host). The fixed render
continued every non-font remote request to the real network, so the measurement depended on the tag and the network, and the route's
`network` check had no way to be told that the host was intended.

Decision: a declared host is answered with an empty stub of the right type and counted; an undeclared remote host is aborted, counted and
fails the render (only when hosts are declared: a run without the flag keeps its earlier behaviour exactly). The host rule has one
statement per language (measurement_hosts.mjs / .py) and the schema's pattern; these tests keep the three equal.
Hosts are invented (`*.example` is reserved); nothing here reaches the network.
"""
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

from test_core import SKILL  # noqa: F401
import measurement_hosts as py_hosts

NODE = os.environ.get('DESIGN_TEST_NODE', 'node')
MJS = SKILL / 'scripts/measurement_hosts.mjs'
FIXED = SKILL / 'scripts/fixed_render.mjs'
SCHEMA = SKILL.parent / 'own-infoarch-author/references/schema/direction.v1.schema.json'
HOST = 'tags.measure.example'
OTHER = 'cdn.other.example'
PW_HOME = Path(os.environ.get('OWN_PLAYWRIGHT_HOME') or Path.home() / '.cache' / 'own-playwright')

GOOD = ['tags.measure.example', 'a.bc', 'www.tags.example', 'xn--r8jz45g.example', 'a-b.c-d.example', 'x1.y2.z3.io']
BAD = ['https://tags.measure.example', 'tags.measure.example/path', 'tags.measure.example?x=1', '*.measure.example', 'tags.measure.example:443',
       'Tags.Measure.Example', '192.0.2.1', '1.2.3', 'localhost', 'tags..measure.example', 'tags.measure.example.', ' tags.measure.example',
       'tags.measure.example ', 'tags_measure.example', '-a.example', 'a-.example', '', 'tags.measure.123', '.example', 'a.b' + 'c' * 70 + '.example', 'a.b']


def node_json(code, *args):
    run = subprocess.run([NODE, '--input-type=module', '-e', code, *map(str, args)], capture_output=True, text=True)
    assert run.returncode == 0, run.stderr
    return json.loads(run.stdout)


# ================================================================ one host rule in three places

def test_the_mjs_and_py_host_rules_agree_on_every_case():
    code = f'import {{isBareHost, hostProblem}} from {json.dumps(MJS.as_uri())}; const c = JSON.parse(process.argv.at(-1)); console.log(JSON.stringify(c.map(h => [isBareHost(h), hostProblem(h)])))'
    got = node_json(code, json.dumps(GOOD + BAD))
    for host, (ok, why) in zip(GOOD + BAD, got):
        assert ok == py_hosts.is_bare_host(host), host
        assert (why is None) == ok, (host, why)
        assert (py_hosts.host_problem(host) is None) == ok, host
    assert [h for h, (ok, _) in zip(GOOD + BAD, got) if ok] == GOOD


def test_the_direction_schema_pattern_is_the_same_rule():
    pattern = json.loads(SCHEMA.read_text(encoding='utf-8'))['properties']['measurement']['properties']['hosts']['items']['pattern']
    assert pattern == py_hosts.HOST_PATTERN, 'the schema carries the host rule verbatim'
    for host in GOOD:
        assert re.search(pattern, host), host
    for host in BAD:
        assert not re.search(pattern, host), host


def test_python_splits_and_validates_a_comma_list_for_the_validation_row():
    assert py_hosts.parse_hosts('tags.measure.example,cdn.other.example') == ['tags.measure.example', 'cdn.other.example']
    for bad in ['', 'a.bc,,c.de', 'a.bc,a.bc', 'a.bc,*.c.de', 'https://a.bc']:
        with pytest.raises(ValueError):
            py_hosts.parse_hosts(bad)


# ================================================================ classify and stub (no browser)

def test_classify_separates_local_declared_and_undeclared_requests():
    code = (f'import {{classify}} from {json.dumps(MJS.as_uri())}; const d = new Set(["{HOST}"]);'
            'console.log(JSON.stringify(process.argv.slice(1).map(u => classify(u, d))))')
    urls = ['file:///x/index.html', 'data:text/plain,hi', 'blob:abc', 'about:blank', f'https://{HOST}/gtm.js?id=1', f'HTTPS://{HOST.upper()}/x', f'https://{OTHER}/a.js', f'wss://{OTHER}/s', f'https://sub.{HOST}/a.js', 'not a url']
    got = node_json(code, *urls)
    assert [g['kind'] for g in got] == ['local', 'local', 'local', 'local', 'declared', 'declared', 'undeclared', 'undeclared', 'undeclared', 'local']
    assert got[4]['host'] == HOST and got[6]['host'] == OTHER, got


def test_a_subdomain_of_a_declared_host_is_not_declared():
    code = f'import {{classify}} from {json.dumps(MJS.as_uri())}; console.log(JSON.stringify(classify("https://evil.{HOST}/a.js", new Set(["{HOST}"]))))'
    assert node_json(code)['kind'] == 'undeclared'


def test_the_stub_is_typed_by_resource_and_never_empty_for_an_image():
    code = f'import {{stubFor}} from {json.dumps(MJS.as_uri())}; console.log(JSON.stringify(["script","document","stylesheet","image","fetch"].map(t => {{ const s = stubFor(t); return [s.status, s.contentType, s.body.length]; }})))'
    got = node_json(code)
    assert got[0][:2] == [200, 'application/javascript'] and got[0][2] == 0
    assert got[1][:2] == [200, 'text/html'] and got[2][:2] == [200, 'text/css']
    assert got[3][:2] == [200, 'image/gif'] and got[3][2] > 0, 'a pixel must decode, or the images check fails for a reason that is not the page'
    assert got[4][0] == 200


# ================================================================ the fixed render's request routing (browser)

@pytest.fixture(scope='module')
def pw_dir():
    if shutil.which(NODE) is None:
        pytest.skip('node is not installed')
    versions = sorted(p.name for p in PW_HOME.iterdir() if (p / 'node_modules/playwright').is_dir()) if PW_HOME.is_dir() else []
    if not versions:
        pytest.skip(f'no Playwright is installed under {PW_HOME}')
    return PW_HOME / versions[-1]


def route(pw_dir, hosts, html, fetch_host=''):
    """configureFonts over a real Chromium context; the page is set from a string, so nothing listens on any port."""
    code = f'''
import {{createRequire}} from "node:module";
import {{configureFonts}} from {json.dumps(FIXED.as_uri())};
const req = createRequire({json.dumps(str(pw_dir / 'node_modules') + '/')});
const {{chromium}} = req("playwright");
const browser = await chromium.launch();
const context = await browser.newContext();
const hosts = JSON.parse(process.argv[1]);
const requests = await configureFonts(context, {{fonts: [], remote: null}}, "http://127.0.0.1:9/", null, hosts === null ? undefined : hosts);
const page = await context.newPage();
const errors = [];
page.on("console", (m) => m.type() === "error" && errors.push(m.text()));
await page.setContent(process.argv[2], {{waitUntil: "load"}});
await page.waitForTimeout(300);
const fetched = await page.evaluate(async (h) => {{ if (!h) return null; try {{ const r = await fetch('https://' + h + '/collect'); return [r.status, (await r.text()).length]; }} catch (e) {{ return String(e).slice(0, 40); }} }}, process.argv[3] || '');
const imgOk = await page.evaluate(() => [...document.images].map((i) => i.complete && i.naturalWidth > 0));
await browser.close();
console.log(JSON.stringify({{measurement: requests.measurement ?? null, fetched, imgOk, errors}}));
'''
    return node_json(code, json.dumps(hosts), html, fetch_host)


TAG = f'<script src="https://{HOST}/gtm.js?id=X-1"></script><img src="https://{HOST}/p.gif" width="1" height="1" alt="">'


def test_a_declared_host_is_counted_answered_with_a_stub_and_never_sent_to_the_network(pw_dir):
    out = route(pw_dir, [HOST], TAG)
    assert out['measurement']['declared'] == {HOST: 2}, out
    assert out['measurement']['undeclared'] == {}, out
    assert out['imgOk'] == [True], 'the image stub decodes'
    assert out['errors'] == [], out


def test_an_undeclared_remote_host_is_aborted_and_counted_when_hosts_are_declared(pw_dir):
    out = route(pw_dir, [HOST], TAG + f'<script src="https://{OTHER}/a.js"></script>')
    assert out['measurement']['declared'] == {HOST: 2} and out['measurement']['undeclared'] == {OTHER: 1}, out


def test_without_declared_hosts_the_earlier_routing_is_untouched(pw_dir):
    """No measurement list: nothing is stubbed and nothing is counted (a remote request goes where it always went)."""
    out = route(pw_dir, None, '<p>local only</p>')
    assert out['measurement'] is None, out


def test_a_declared_host_answers_from_the_stub_not_from_the_network(pw_dir):
    """`.example` never resolves: a 200 with an empty body can only have come from the stub."""
    out = route(pw_dir, [HOST], '<p>x</p>', fetch_host=HOST)
    assert out['fetched'] == [200, 0] and out['measurement']['declared'] == {HOST: 1}, out


# ================================================================ pre-push: the validation URL row carries the hosts to the same render

def test_a_validation_row_may_declare_measurement_hosts_and_every_target_of_it_carries_them():
    import web_check
    row = {'env': 'DESIGN_WEB_URL', 'profile': 'lp', 'measurement_hosts': [HOST, OTHER], 'states': {'open': [{'click': '#open'}]}}
    targets = web_check.render_targets({'urls': [row, {'env': 'OTHER_URL', 'profile': 'lp'}]})
    assert [t['label'] for t in targets] == ['DESIGN_WEB_URL', 'DESIGN_WEB_URL#open', 'OTHER_URL']
    assert targets[0]['measurement_hosts'] == [HOST, OTHER] and targets[1]['measurement_hosts'] == [HOST, OTHER], 'a named state renders the same page'
    assert 'measurement_hosts' not in targets[2], 'a row without hosts keeps its earlier shape exactly'
    assert web_check.host_args(targets[0]) == ['--measurement-hosts', f'{HOST},{OTHER}'] and web_check.host_args(targets[2]) == []


@pytest.mark.parametrize('bad', [[], [HOST, HOST], ['https://' + HOST], ['*.measure.example'], HOST, [5], None])
def test_a_validation_row_with_unusable_measurement_hosts_is_an_error_not_a_silent_skip(bad):
    import web_check
    with pytest.raises(ValueError):
        web_check.render_targets({'urls': [{'env': 'DESIGN_WEB_URL', 'profile': 'lp', 'measurement_hosts': bad}]})


def test_the_launcher_adds_the_hosts_to_the_render_command():
    text = (SKILL / 'scripts/web_check.py').read_text(encoding='utf-8')
    assert '*host_args(target)' in text, 'the pre-push render must get the same declared hosts as the build-time render'
