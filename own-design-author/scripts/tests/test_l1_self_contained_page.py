"""L1 (audit_html.py) without a declared Tailwind contract: a page that loads no stylesheet and no Tailwind script
cannot use a Tailwind build, so a config on its path is not that page's contract. The audit does not check it, names
it as not checked, and still checks it for a page that does load a stylesheet."""
import subprocess
import sys

from test_core import SKILL, check, project  # noqa: F401  (pytest fixture; also puts the scripts on sys.path)
import layer_paths as lp  # noqa: E402

AUDIT = SKILL.parent / 'own-web-build/scripts/audit_html.py'
STALE = 'module.exports = {content: ["./**/*.html"], theme: {colors: {primary: "black"}}}'


def page(root, head=''):
    d = root / 'apps/landing-page'
    d.mkdir(parents=True, exist_ok=True)
    (d / 'tailwind.config.js').write_text(STALE)
    html = d / 'program-office.html'
    html.write_text(f'<html lang="ja"><head><meta name="viewport">{head}</head><main><h1>fixture</h1></main>'
                    '<style>:focus-visible{} @media(min-width:1px){}</style></html>')
    return html


def run(root, html):
    argv = [sys.executable, str(AUDIT), str(html), '--manifest', str(lp.path(root, 'resolved', 'web.json'))]
    return subprocess.run(argv, capture_output=True, text=True)


def test_an_inline_css_page_does_not_check_a_config_on_its_path_and_names_it(project):
    root, _ = project
    assert check(project)['exit_code'] == 1
    r = run(root, page(root))
    assert r.returncode == 0, r.stdout + r.stderr
    assert 'apps/landing-page/tailwind.config.js' in r.stdout and 'not checked' in r.stdout


def test_a_page_that_links_a_stylesheet_still_checks_the_config(project):
    root, _ = project
    assert check(project)['exit_code'] == 1
    html = page(root, '<link rel="stylesheet" href="css/styles.css">')
    (html.parent / 'css').mkdir()
    (html.parent / 'css/styles.css').write_text('body{}')
    assert run(root, html).returncode == 2


def test_a_page_that_loads_a_tailwind_script_still_checks_the_config(project):
    root, _ = project
    assert check(project)['exit_code'] == 1
    assert run(root, page(root, '<script src="https://cdn.tailwindcss.com"></script>')).returncode == 2
