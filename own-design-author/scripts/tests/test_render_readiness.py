"""Visible resource readiness must not wait forever for background fetch streams."""
import json
import os
import re
import subprocess
from functools import partial
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from threading import Event, Thread

import pytest
from test_core import SKILL, project, check
import web_check
import layer_paths as lp
from test_ship_integration import browser_project, browser_env

# Backstop for a hung run only, never the readiness discriminator. Measured on macOS: Chromium
# launch 0.2-1.1 s warm but up to 10.4 s cold, and the graceful browser.close of the fixed
# runtime (the full Chrome for Testing build) 0.3-5.8 s with or without the stream, so one run
# legitimately takes about 2 s to about 20 s. The former 12 s cap failed on launch/close alone.
# What this test guards is held by the stream itself: it stays open until the test tears down,
# so a run that waited for it would never return, whatever this budget is.
RUN_BUDGET_SECONDS = 45


@pytest.mark.skipif(os.environ.get('DESIGN_BROWSER_TEST') != '1', reason='explicit real browser run required')
def test_background_stream_does_not_replace_visible_resource_readiness(project):
    env = browser_env(); root = browser_project(project, env)
    page = root / 'index.html'
    page.write_text(page.read_text().replace('</body>', '<script>fetch("/background").then(r=>r.text()).catch(()=>{})</script></body>'))
    assert check(project)['exit_code'] != 2
    stop = Event(); requested = Event(); released = Event()
    class Handler(SimpleHTTPRequestHandler):
        def log_message(self, *args): pass
        def do_GET(self):
            if self.path == '/background':
                requested.set(); self.send_response(200); self.send_header('Content-Length','999999'); self.end_headers()
                self.wfile.write(b'x'); self.wfile.flush(); stop.wait(); released.set()
            else: super().do_GET()
    server = ThreadingHTTPServer(('127.0.0.1',0),partial(Handler,directory=str(root)))
    thread = Thread(target=server.serve_forever,daemon=True); thread.start()
    output = lp.path(root, 'resolved', 'readiness.json')
    argv = [os.environ.get('DESIGN_TEST_NODE','node'),str(SKILL.parent/'own-web-build/scripts/measure_render.mjs'),
        'http://127.0.0.1:'+str(server.server_port),'--manifest',str(lp.path(root, 'resolved', 'web.json')),
        '--environment',str(lp.path(root, 'render_environment')),'--viewports','375','--schemes','light',
        '--profile','product-ui','--json',str(output)]
    try:
        run = subprocess.run(argv,cwd=root,env=env,capture_output=True,text=True,timeout=RUN_BUDGET_SECONDS)
        assert run.returncode == 0, run.stdout+run.stderr
        result = json.loads(output.read_text())
        assert requested.is_set() and not released.is_set(), 'readiness must finish while the background stream is still open'
        assert len(result['runs']) == 2
        assert result['environment']['repeat_equal'] is True and result['failures'] == []
        page.write_text(page.read_text().replace('<p>Stable text.</p>', '<img src="/missing.png" alt="Required image"><p>Stable text.</p>'))
        run = subprocess.run(argv,cwd=root,env=env,capture_output=True,text=True,timeout=RUN_BUDGET_SECONDS)
        assert run.returncode != 0
        assert output.is_file(), 'failed rendering must leave a fresh failed diagnostic report'
        failed = json.loads(output.read_text())
        assert failed['execution_error'] == 'asset-decode'
        assert failed['environment']['repeat_equal'] is False
        assert any(row['id'] == 'render-execution-failed' for row in failed['failures'])
    finally:
        stop.set(); server.shutdown(); server.server_close(); thread.join()


@pytest.mark.skipif(os.environ.get('DESIGN_BROWSER_TEST') != '1', reason='explicit real browser run required')
def test_a_forced_repeat_mismatch_leaves_the_pair_the_paths_and_the_screenshots_in_the_report_and_the_gate_line(project):
    env = browser_env(); root = browser_project(project, env)
    page = root / 'index.html'
    # the paragraph text changes on every load, so the two renders of the one pair cannot be equal
    page.write_text(page.read_text().replace('</body>', '<script>document.querySelector("p").textContent=crypto.randomUUID()</script></body>'))
    assert check(project)['exit_code'] != 2
    class Quiet(SimpleHTTPRequestHandler):
        def log_message(self, *args): pass
    server = ThreadingHTTPServer(('127.0.0.1',0),partial(Quiet,directory=str(root)))
    thread = Thread(target=server.serve_forever,daemon=True); thread.start()
    output = lp.path(root, 'resolved', 'forced-mismatch.json')
    try:
        run = subprocess.run([os.environ.get('DESIGN_TEST_NODE','node'),str(SKILL.parent/'own-web-build/scripts/measure_render.mjs'),
            'http://127.0.0.1:'+str(server.server_port),'--manifest',str(lp.path(root, 'resolved', 'web.json')),
            '--environment',str(lp.path(root, 'render_environment')),'--viewports','375','--schemes','light',
            '--profile','product-ui','--json',str(output)],cwd=root,env=env,capture_output=True,text=True,timeout=RUN_BUDGET_SECONDS)
    finally:
        server.shutdown(); server.server_close(); thread.join()
    assert run.returncode == 1, run.stdout+run.stderr
    data = json.loads(output.read_text())
    assert data['environment']['repeat_equal'] is False
    entry = next(f for f in data['failures'] if f['id'] == 'non-deterministic-render')
    assert [(p['scheme'],p['width']) for p in entry['pairs']] == [('light',375)] and 'rows' not in entry
    pair = entry['pairs'][0]
    assert pair['paths'] and all(set(p) == {'path','first','second'} for p in pair['paths']) and pair['more'] == 0
    assert len(pair['screenshots']) == 2 and pair['screenshots'][0] != pair['screenshots'][1]
    assert not re.search(r'[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-',json.dumps(entry)), 'raw page text reached the diff'
    # the gate line keeps the cause after the per-target report is gone
    line = web_check.found_checks('ENV',data)
    assert line.startswith('L2 ENV found: non-deterministic-render 1 (light/375: ')
    assert pair['screenshots'][0][:12] in line and pair['screenshots'][1][:12] in line
