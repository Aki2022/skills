"""The measure_render.mjs commands in web-validation.md follow the CLI contract.

With --environment, measure_render.mjs requires --viewports and --schemes to name the same set as the fixed environment's
`viewports` widths and `schemes`, in any order (fixed_render.loadEnvironment; the run follows the environment's order), else exit 2
with the cause. Without the flags it falls back to the profile's values (lp: dark,light), which a fixed environment pinned with
another set rejects. A copied example with a literal order (2026-12-08: `--schemes dark,light` and no --environment) stopped a real
LP run, and an environment listing `light,dark` rejected the doc's `dark,light` (2026-12-10); the examples now tell the reader to
copy the environment's values and assume no order."""
import re
from pathlib import Path

SKILLS = Path(__file__).resolve().parents[3]
DOC = SKILLS / 'own-design-author/references/web-validation.md'
MEASURE = SKILLS / 'own-web-build/scripts/measure_render.mjs'
FIXED = SKILLS / 'own-design-author/scripts/fixed_render.mjs'


def commands():
    text = DOC.read_text()
    blocks = re.findall(r'```sh\n(.*?)```', text, re.S)
    return [line for block in blocks for line in block.replace('\\\n', ' ').splitlines() if 'measure_render.mjs' in line]


def test_the_contract_the_examples_follow_is_still_the_code():
    # If the code starts requiring an order again, this test and the doc must change together.
    fixed = FIXED.read_text()
    assert "config.schemes.join(',')!==schemes.join(',')" not in fixed
    assert "config.viewports.map(v=>v.width).join(',')!==widths.join(',')" not in fixed
    assert 'viewports-mismatch' in fixed and 'schemes-mismatch' in fixed
    measure = MEASURE.read_text()
    assert 'profileDef.schemes.join(",")' in measure and 'profileDef.viewports.join(",")' in measure


def test_every_measure_render_example_pins_the_environment_and_takes_its_order_from_it():
    found = commands()
    assert len(found) >= 2, found
    for line in found:
        for option in ('--profile', '--manifest', '--environment', '--viewports', '--schemes'):
            assert option in line, (option, line)
        viewports = re.search(r'--viewports\s+(\S+)', line).group(1)
        schemes = re.search(r'--schemes\s+(\S+)', line).group(1)
        # A literal order is right for one repository only; the example names where the order comes from.
        assert not re.fullmatch(r'[\d,]+', viewports), line
        assert not re.fullmatch(r'(light|dark)(,(light|dark))*', schemes), line
        assert 'render-environment.json' in viewports + schemes, line
        assert '順' not in viewports + schemes, line          # the doc no longer says the order matters: copy the environment's values, any order
