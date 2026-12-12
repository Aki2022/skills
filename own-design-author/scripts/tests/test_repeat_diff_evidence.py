"""A `non-deterministic-render` failure used to be a bare id: after one random red the report folder was cleaned on the
next run and nobody could tell which (scheme, width) pair or which field differed. The failure now carries a bounded,
machine-readable diff, and the gate's own error line repeats the cause so it survives the cleanup."""
import json
import subprocess

from test_fixed_render import HELPER, NODE  # puts scripts/ on sys.path
import web_check

SHOT_A = 'a' * 64
SHOT_B = 'b' * 64
RAW_TEXT = 'Visible page sentence that must never be copied into a report'


def compare(runs):
    """Run compareRepeats on synthetic rows (no browser) and return the report it edited."""
    js = ('import {compareRepeats} from ' + json.dumps(HELPER.as_uri()) + ';'
          'const report={runs:JSON.parse(process.argv[1]),environment:{},uncovered:[],failures:[]};'
          'const equal=compareRepeats(report);console.log(JSON.stringify({equal,report}));')
    run = subprocess.run([NODE, '--input-type=module', '-e', js, json.dumps(runs)], capture_output=True, text=True)
    assert run.returncode == 0, run.stderr
    return json.loads(run.stdout)


def row(repeat, scheme='light', width=390, shot=SHOT_A, **design):
    return {'scheme': scheme, 'width': width, 'repeat': repeat,
            'design': {'targetCount': 3, **design}, 'render_evidence': {'screenshot_sha256': shot, 'stable_capture': True}}


def failure(result):
    found = [f for f in result['report']['failures'] if f['id'] == 'non-deterministic-render']
    assert len(found) == 1, result['report']['failures']
    return found[0]


def test_equal_repeats_add_no_diff_and_no_failure():
    result = compare([row(0), row(1), row(0, 'dark', 390), row(1, 'dark', 390)])
    assert result['equal'] is True and result['report']['environment']['repeat_equal'] is True
    assert result['report']['failures'] == [] and result['report']['uncovered'] == []
    assert 'pairs' not in json.dumps(result['report'])


def test_a_forced_mismatch_names_the_pair_the_paths_and_both_screenshots():
    second = row(1, 'light', 390, shot=SHOT_B)
    second['design']['targetCount'] = 4
    # light/390 differs between the two renders; dark/390 is equal and must not appear
    result = compare([row(0, 'light', 390), row(0, 'dark', 390), second, row(1, 'dark', 390)])
    assert result['equal'] is False and result['report']['environment']['repeat_equal'] is False
    assert 'render-repeat-mismatch' in result['report']['uncovered']
    entry = failure(result)
    assert [(p['scheme'], p['width']) for p in entry['pairs']] == [('light', 390)]
    pair = entry['pairs'][0]
    by_path = {p['path']: p for p in pair['paths']}
    assert set(by_path) == {'design.targetCount', 'render_evidence.screenshot_sha256'}
    # a screenshot hash is shown as it is; any other leaf only as a short digest of its value
    assert (by_path['render_evidence.screenshot_sha256']['first'], by_path['render_evidence.screenshot_sha256']['second']) == (SHOT_A, SHOT_B)
    count = by_path['design.targetCount']
    assert count['first'] != count['second'] and len(count['first']) == 12 and len(count['second']) == 12
    assert pair['screenshots'] == [SHOT_A, SHOT_B] and pair['more'] == 0
    assert 'rows' not in entry


def test_no_raw_page_text_reaches_the_diff():
    first, second = row(0, text=RAW_TEXT), row(1, text=RAW_TEXT + ' changed')
    first['design']['items'] = [{'label': RAW_TEXT}]
    second['design']['items'] = [{'label': RAW_TEXT + ' again'}]
    entry = failure(compare([first, second]))
    text = json.dumps(entry)
    assert 'Visible page' not in text and 'changed' not in text and 'again' not in text
    paths = [p['path'] for p in entry['pairs'][0]['paths']]
    assert 'design.text' in paths and 'design.items[0].label' in paths


def test_a_key_that_holds_page_text_is_cut_and_stripped_in_the_path():
    first, second = row(0), row(1)
    first['design']['by_label'] = {'x' * 90 + '\n\u0007tail': 1}
    second['design']['by_label'] = {'x' * 90 + '\n\u0007tail': 2}
    path = failure(compare([first, second]))['pairs'][0]['paths'][0]['path']
    assert len(path) <= 120 and '\n' not in path and '\u0007' not in path and 'tail' not in path


def test_a_key_present_in_only_one_render_and_a_length_change_are_paths():
    first, second = row(0), row(1)
    second['design']['extra'] = 'x'
    first['design']['items'] = [1, 2]
    second['design']['items'] = [1, 2, 3]
    paths = {p['path'] for p in failure(compare([first, second]))['pairs'][0]['paths']}
    assert {'design.extra', 'design.items.length'} <= paths


def test_the_diff_is_bounded_and_the_rest_is_counted():
    first, second = row(0), row(1)
    for i in range(50):
        first['design']['k%02d' % i] = 0
        second['design']['k%02d' % i] = 1
    pair = failure(compare([first, second]))['pairs'][0]
    assert len(pair['paths']) == 20 and pair['more'] == 30
    assert [p['path'] for p in pair['paths']] == sorted(p['path'] for p in pair['paths'])


def test_the_number_of_pairs_is_bounded_too():
    runs = [row(0, 'light', 100 + i) for i in range(30)] + [row(1, 'light', 100 + i, shot=SHOT_B) for i in range(30)]
    entry = failure(compare(runs))
    assert len(entry['pairs']) == 20 and entry['more_pairs'] == 10


def test_a_row_count_mismatch_is_reported_as_such():
    entry = failure(compare([row(0, 'light', 390), row(0, 'dark', 390), row(1, 'light', 390)]))
    assert entry['rows'] == {'first': 2, 'second': 1}
    assert entry['pairs'] == []
    entry = failure(compare([row(0)]))
    assert entry['rows'] == {'first': 1, 'second': 0}


def test_the_gate_line_keeps_the_pair_the_paths_and_both_hashes_after_the_report_is_gone():
    first, second = row(0), row(1, shot=SHOT_B)
    second['design']['targetCount'] = 4
    measured = compare([first, second])['report']
    line = web_check.found_checks('ENV', measured)
    assert line.startswith('L2 ENV found: non-deterministic-render 1 (light/390: ')
    assert 'render_evidence.screenshot_sha256' in line and 'design.targetCount' in line
    assert SHOT_A[:12] in line and SHOT_B[:12] in line
    assert SHOT_A not in line and len(line) < 300


def test_the_gate_line_shows_only_the_first_paths_and_counts_the_rest():
    first, second = row(0), row(1)
    for i in range(50):
        first['design']['k%02d' % i] = 0
        second['design']['k%02d' % i] = 1
    line = web_check.found_checks('ENV', compare([first, second])['report'])
    assert 'design.k00' in line and 'design.k02' in line and 'design.k03' not in line
    assert '+47 more' in line


def test_the_gate_line_names_a_row_count_mismatch_and_other_checks_stay_as_before():
    measured = compare([row(0), row(0, 'dark'), row(1)])['report']
    measured['failures'].append({'id': 'font-fallback'})
    line = web_check.found_checks('ENV', measured)
    assert 'font-fallback 1, non-deterministic-render 1 (rows 2 vs 1)' in line
    assert web_check.found_checks('ENV', {'failures': [{'id': 'font-fallback'}, {'id': 'font-fallback'}]}) == 'L2 ENV found: font-fallback 2'


def test_an_old_bare_failure_or_a_malformed_diff_still_gives_a_plain_line():
    assert web_check.found_checks('ENV', {'failures': [{'id': 'non-deterministic-render'}]}) == 'L2 ENV found: non-deterministic-render 1'
    hostile = {'failures': [{'id': 'non-deterministic-render', 'pairs': [
        'x', {'scheme': {'a': 1}, 'width': 'wide', 'paths': 7}, {'scheme': 'light\nforged', 'width': 390, 'paths': [{'path': 'a\nb' * 80}, 5],
                                                                 'screenshots': ['zz', SHOT_A]}]}]}
    line = web_check.found_checks('ENV', hostile)
    assert '\n' not in line and line.startswith('L2 ENV found: non-deterministic-render 1') and len(line) < 400
