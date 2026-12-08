"""Sixth round: the scripts run when reached through a link, and the comp step keeps a quality floor.

1  `required_runs.mjs` and `judging_kit.mjs` are reached through skill links (an account's `skills` directory links to the
   canonical one). Started through such a link, a script must still run: silently doing nothing and exiting 0 reads as
   "measured" or "go on" while nothing ran.
2  the comp request carries tone, not bans: the brand core's `imagery.never` and layout values (corners, shadows) stay out of
   the comp request and apply when the page's pictures are chosen. reference images go to `own-image-gen`'s `--anchor` from
   approved images within their rights. The first screen and the showcase are not filled with plain SVG shapes.
"""
import json
import os
import subprocess
from pathlib import Path

ROUTE = Path(__file__).resolve().parents[2]
SCRIPTS = ROUTE / 'scripts'
PERSUADE = (ROUTE / 'playbooks' / 'persuade.md').read_text(encoding='utf-8')
TEMPLATE = json.loads((ROUTE / 'assets' / 'comp-fields.template.json').read_text(encoding='utf-8'))


def linked_scripts(tmp_path):
    link = tmp_path / 'skills-link'
    link.symlink_to(SCRIPTS, target_is_directory=True)
    return link


def node(*args, cwd=None):
    return subprocess.run(['node', *map(str, args)], capture_output=True, text=True, cwd=cwd)


def test_required_runs_records_a_receipt_when_started_through_a_directory_link(tmp_path):
    link = linked_scripts(tmp_path)
    receipts = tmp_path / 'receipts.json'
    r = node(link / 'required_runs.mjs', 'record', receipts, 'static-audit', '--', 'node', '-e', 'process.exit(3)')
    assert r.returncode == 3, r.stderr
    assert json.loads(receipts.read_text())['runs']['static-audit']['exit_code'] == 3


def test_required_runs_without_a_subcommand_is_an_input_error_through_a_file_link(tmp_path):
    file_link = tmp_path / 'required_runs.mjs'
    file_link.symlink_to(SCRIPTS / 'required_runs.mjs')
    r = node(file_link)
    assert r.returncode == 2 and '使い方' in r.stderr


def test_judging_kit_started_through_a_link_answers_and_never_exits_0_on_nothing(tmp_path):
    link = linked_scripts(tmp_path)
    r = node(link / 'judging_kit.mjs')
    assert r.returncode == 2 and '使い方' in r.stderr
    r = node(link / 'judging_kit.mjs', 'decide', tmp_path / 'missing')
    assert r.returncode != 0


def test_a_relative_start_still_runs(tmp_path):
    r = node(Path('required_runs.mjs'), cwd=SCRIPTS)
    assert r.returncode == 2 and '使い方' in r.stderr


def test_imported_as_a_module_the_scripts_do_not_run_their_command(tmp_path):
    code = f"await import({json.dumps((SCRIPTS / 'required_runs.mjs').as_uri())}); console.log('imported')"
    r = node('--input-type=module', '-e', code)
    assert r.returncode == 0 and r.stdout.strip() == 'imported' and r.stderr == ''


def test_reference_images_go_through_the_anchor_so_the_template_field_stays_empty():
    """own-image-gen fills `Style references` itself when `--anchor` is given (caller-contract.md A-3)."""
    assert TEMPLATE['Style references'] == ''


def test_the_comp_step_keeps_bans_and_layout_values_out_of_style_and_fills_references():
    step4 = PERSUADE.split('4. **カンプを描く。**', 1)[1].split('5. **カンプを読む。**', 1)[0]
    assert '`imagery.never`' in step4 and '組み方の値' in step4
    assert '`--anchor`' in step4 and '権利' in step4 and '生成した画像は渡さない' in step4


def test_the_build_step_does_not_fill_the_first_screen_or_showcase_with_plain_svg_shapes():
    step6 = PERSUADE.split('6. **ページを組む。**', 1)[1].split('\n7. ', 1)[0]
    assert '`hero` と `showcase` の絵は' in step6 and '図形だけの SVG で埋めない' in step6
