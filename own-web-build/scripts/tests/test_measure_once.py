"""Each (scheme, viewport) pair is judged and reported once.

With a fixed render environment, measure_render.mjs renders every pair twice on purpose: the second render only proves
the first is reproducible (compareRepeats, and ship_contract requires both repeats in `runs`). Before 2026-12-08 the
judging loop, `measured` and the log also walked the second render, so a real LP printed 8 measurements for 4 pairs and
every failure twice (`font-fallback (8)` for one missing glyph)."""
import json
import os
from pathlib import Path
import subprocess

SKILLS = Path(__file__).resolve().parents[3]
HELPER = SKILLS / 'own-web-build/scripts/render_runs.mjs'
MEASURE = SKILLS / 'own-web-build/scripts/measure_render.mjs'
NODE = os.environ.get('DESIGN_TEST_NODE', 'node')

PAIRS = [('light', 375), ('light', 1280), ('dark', 375), ('dark', 1280)]


def fixed_report(equal=True):
    runs = [{'repeat': repeat, 'scheme': s, 'width': w, 'design': {'targetCount': 10}} for repeat in (0, 1) for s, w in PAIRS]
    return {'runs': runs, 'environment': {'repeat_equal': equal}}


def call(report):
    js = ('import {judgedRuns, measuredCounts, measuredLine} from ' + json.dumps(HELPER.as_uri()) + ';'
          'const report = JSON.parse(process.argv.at(-1));'
          'console.log(JSON.stringify({judged: judgedRuns(report.runs).map(r => [r.scheme, r.width, r.repeat ?? null]),'
          ' measured: measuredCounts(report.runs), line: measuredLine(report)}));')
    run = subprocess.run([NODE, '--input-type=module', '-e', js, json.dumps(report)], capture_output=True, text=True)
    assert run.returncode == 0, run.stderr
    return json.loads(run.stdout)


def test_a_fixed_run_judges_each_pair_once():
    out = call(fixed_report())
    assert out['judged'] == [[s, w, 0] for s, w in PAIRS]
    assert out['measured'] == {'runs': 4, 'targets': 40}


def test_the_log_names_each_pair_once_and_says_the_second_render_only_checks_reproducibility():
    out = call(fixed_report())
    line = out['line']
    for s, w in PAIRS:
        assert line.count(f'{s}/{w}') == 1, line
    assert '再現' in line and '一致' in line, line
    assert '不一致' in call(fixed_report(equal=False))['line']


def test_an_unfixed_run_has_no_repeat_and_is_judged_as_is():
    runs = [{'scheme': s, 'width': w, 'design': {'targetCount': 3}} for s, w in PAIRS]
    out = call({'runs': runs, 'environment': None})
    assert out['judged'] == [[s, w, None] for s, w in PAIRS]
    assert out['measured'] == {'runs': 4, 'targets': 12}
    assert '再現' not in out['line']


def test_measure_render_judges_counts_and_logs_through_the_helper():
    # A source guard, not a render: the real path is measured with a browser (see the PR). It fails when the judging
    # loop, the counts or the log walk report.runs (both repeats) directly again.
    text = MEASURE.read_text()
    assert 'render_runs.mjs' in text
    assert 'for (const r of judgedRuns(report.runs))' in text
    assert 'for (const r of report.runs)' not in text
    assert text.count('measuredCounts(report.runs)') == 2
    assert 'measuredLine(report)' in text and 'report.runs.map((r) => `${r.scheme}/${r.width}`)' not in text
