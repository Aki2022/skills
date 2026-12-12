"""The generated Tailwind config must not scan build output.

A locally built output folder (dist/, build/, ...) inside the content root made a local CSS rebuild pick up classes from built
HTML, so the committed CSS differed from CI's clean build. The config is generated ("Do not edit"), so the fix is in the
generator: it emits negated content globs for the output folders and refuses a content glob that targets one.

The matcher below emulates fast-glob (the library Tailwind 3 hands `content` to) for the grammar this generator emits and
accepts: `**` = zero or more directories, `*`/`?` never cross `/` and never match a leading dot, `{a,b}` alternation, and a
`!` pattern that removes what the positive patterns matched. It is checked against the real Tailwind 3 / fast-glob in the
change record, not here; the tests here need no node install.
"""
import json
import re
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import tailwind_contract as tc
from test_core import project, check, write  # noqa: F401  (the L0 fixture and helpers)
import layer_paths as lp

SKILL = Path(__file__).resolve().parents[2]
TOKENS = {'color.primary': {'type': 'color', 'css': '#000000', 'value': '#000000'}}
UNIQUE = 'w-[7351px]'  # a class that exists only in the synthetic built page


def _expand(glob):
    m = re.search(r'\{([^{}]*)\}', glob)
    if not m:
        return [glob]
    return [x for opt in m.group(1).split(',') for x in _expand(glob[:m.start()] + opt + glob[m.end():])]


def _segment_re(seg):
    out = ''
    for ch in seg:
        out += '[^/]*' if ch == '*' else '[^/]' if ch == '?' else re.escape(ch)
    return out


def _matches(glob, path):
    """fast-glob (dot: false) for one brace-free positive pattern."""
    pat = glob[2:] if glob.startswith('./') else glob
    segs, parts = pat.split('/'), path.split('/')

    def go(i, j):
        if i == len(segs):
            return j == len(parts)
        if segs[i] == '**':
            return any(go(i + 1, k) for k in range(j, len(parts) + 1)
                       if all(not p.startswith('.') for p in parts[j:k]))
        if j == len(parts):
            return False
        if parts[j].startswith('.') and not segs[i].startswith('.') and re.search(r'[*?]', segs[i][:1]):
            return False
        return re.fullmatch(_segment_re(segs[i]), parts[j]) is not None and go(i + 1, j + 1)
    return go(0, 0)


def scanned(content, path):
    """Whether Tailwind would read `path` (relative to the content root) given the emitted `content` list."""
    pos = [g for c in content if not c.startswith('!') for g in _expand(c)]
    neg = [g for c in content if c.startswith('!') for g in _expand(c[1:])]
    return any(_matches(g, path) for g in pos) and not any(_matches(g, path) for g in neg)


def emitted_content(artifact):
    text = artifact['content']
    return json.loads(text.split('module.exports = ', 1)[1].rsplit(';', 1)[0])['content']


def template(content, **extra):
    return {'schema_version': 1, 'configs': [dict(
        {'target': 'tailwind.config.js', 'content': content, 'theme': {'colors': {'primary': {'$token': 'color.primary'}}},
         'plugins': []}, **extra)]}


def build(content, **extra):
    return tc.build_artifacts(TOKENS, template(content, **extra))['tailwind.config.js']


def synthetic_repo(tmp_path):
    """A repo with a built page that carries a class found nowhere else."""
    files = {'src/index.html': 'w-[1px]', 'dist/index.html': UNIQUE, 'build/index.html': UNIQUE, 'out/index.html': UNIQUE,
             'apps/web/dist/index.html': UNIQUE, 'apps/web/build/page.html': UNIQUE, 'node_modules/x/index.html': UNIQUE,
             'apps/web/src/index.html': 'w-[2px]'}
    for rel, text in files.items():
        p = tmp_path / rel
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(f'<div class="{text}"></div>')
    return sorted(str(p.relative_to(tmp_path)) for p in tmp_path.rglob('*.html'))


# --- the matcher itself (a vacuous matcher would make every test below pass) ---

def test_the_matcher_follows_fast_glob_on_known_cases():
    assert scanned(['./**/*.html'], 'a/b/c.html')
    assert not scanned(['./**/*.html'], '.next/index.html')            # dot: false, verified against real Tailwind 3.4.19
    assert not scanned(['./**/*.html', '!./**/dist/**'], 'apps/web/dist/index.html')
    assert scanned(['./**/*.html', '!./dist/**'], 'apps/web/dist/index.html')   # a root-anchored negation misses nested output
    assert scanned(['./**/*.{html,tsx}', '!./**/dist/**'], 'src/a.tsx')
    assert not scanned(['./dist/**/*.html', '!./**/dist/**'], 'dist/index.html')  # the negation wins over an explicit include


# --- the default config (no tailwind.json) ---

def test_default_config_does_not_scan_conventional_output_folders(tmp_path):
    html = synthetic_repo(tmp_path)
    content = emitted_content(tc.build_artifacts(TOKENS)['tailwind.config.cjs'])
    hit = [p for p in html if scanned(content, p)]
    assert hit == ['apps/web/src/index.html', 'src/index.html'], hit
    assert not any(UNIQUE in (tmp_path / p).read_text() for p in hit)


# --- a declared tailwind.json target ---

def test_declared_content_does_not_reach_the_unique_built_class(tmp_path):
    html = synthetic_repo(tmp_path)
    content = emitted_content(build(['./**/*.html']))
    hit = [p for p in html if scanned(content, p)]
    assert hit == ['apps/web/src/index.html', 'src/index.html'], hit
    assert all(UNIQUE not in (tmp_path / p).read_text() for p in hit)


def test_a_declared_output_folder_is_excluded(tmp_path):
    (tmp_path / 'site/_deploy').mkdir(parents=True)
    (tmp_path / 'site/_deploy/index.html').write_text(UNIQUE)
    (tmp_path / 'site/index.html').write_text('x')
    content = emitted_content(build(['./site/**/*.html'], exclude=['./site/_deploy/']))
    assert scanned(content, 'site/index.html')
    assert not scanned(content, 'site/_deploy/index.html')
    # without the declaration the same content glob does reach the folder: the field is what excludes it
    plain = emitted_content(build(['./site/**/*.html']))
    assert scanned(plain, 'site/_deploy/index.html')


def test_declared_exclusions_are_normalised_deduplicated_and_ordered_stably():
    a = build(['./**/*.html'], exclude=['./gen/', 'gen', 'a/b'])
    b = build(['./**/*.html'], exclude=['a/b', 'gen'])
    assert a['content'] == b['content'] and a['sha256'] == b['sha256']
    content = emitted_content(a)
    assert content.count('!./gen/**') == 1 and '!./a/b/**' in content
    assert content[0] == './**/*.html'  # the declared globs come first, unchanged


def test_user_negations_in_content_are_kept():
    content = emitted_content(build(['./**/*.html', '!./**/legacy/**']))
    assert '!./**/legacy/**' in content


# --- refusal: a content glob that targets an output folder ---

@pytest.mark.parametrize('glob', ['./dist/**/*.html', './apps/web/build/*.html', './{src,dist}/**/*.html',
                                  './dist/index.html', './node_modules/pkg/**/*.js'])
def test_content_glob_inside_a_conventional_output_folder_is_refused(glob):
    with pytest.raises(ValueError, match='output folder'):
        build([glob])


def test_content_glob_inside_a_declared_output_folder_is_refused():
    with pytest.raises(ValueError, match=r'output folder.*site/_deploy'):
        build(['./site/_deploy/**/*.html'], exclude=['site/_deploy'])


def test_refusal_names_the_way_out():
    with pytest.raises(ValueError, match='exclude_conventional'):
        build(['./out/**/*.html'])


def test_a_repo_whose_sources_live_in_a_conventional_name_can_opt_out():
    artifact = build(['./build/**/*.tsx'], exclude_conventional=False)
    content = emitted_content(artifact)
    assert content == ['./build/**/*.tsx']
    assert scanned(content, 'build/App.tsx')


def test_opting_out_still_applies_declared_exclusions():
    content = emitted_content(build(['./**/*.html'], exclude=['dist'], exclude_conventional=False))
    assert content == ['./**/*.html', '!./dist/**']


# --- the new fields are validated, not trusted ---

@pytest.mark.parametrize('bad', [['..'], ['../x'], ['/abs'], ['a/../b'], ['*'], ['a/**'], ['{a,b}'], ['!x'], ['.'], ['./'],
                                 [''], [' '], ['a\\b'], 'dist', [1], [['dist']]])
def test_invalid_exclude_entries_are_refused(bad):
    with pytest.raises(ValueError):
        build(['./**/*.html'], exclude=bad)


@pytest.mark.parametrize('bad', ['no', 0, None, [], 'false'])
def test_exclude_conventional_must_be_a_boolean(bad):
    with pytest.raises(ValueError):
        build(['./**/*.html'], exclude_conventional=bad)


def test_unknown_config_fields_are_still_rejected():
    with pytest.raises(ValueError, match='unknown Tailwind config fields'):
        build(['./**/*.html'], excluded=['dist'])


# --- drift and pinning: the L0 manifest, the written file and L1's check all move together ---

def test_l0_manifest_pins_the_exclusion_and_l1_rejects_a_config_without_it(project):
    root, _ = project
    write(lp.path(root, 'tailwind'), template(['./src/**/*.tsx'], exclude=['site/_deploy']))
    result = check(project)
    assert result['exit_code'] == 1, result['errors']
    manifest = result['manifest']['web']
    artifact = manifest['artifacts']['tailwind.config.js']
    assert '!./site/_deploy/**' in artifact['content']
    assert '!./**/dist/**' in artifact['content']
    from resolved_contract import check_tailwind
    config = root / 'tailwind.config.js'
    config.write_text(artifact['content'])
    check_tailwind(config, manifest, repo=root)
    # a config an older generator wrote (no negations) is stale: L1 stops until `design-author sync` rewrites it
    old = tc.build_artifacts(manifest['tokens'], template(['./src/**/*.tsx'], exclude_conventional=False))
    stale = old['tailwind.config.js']['content']
    assert stale != artifact['content'] and '!./' not in stale
    config.write_text(stale)
    with pytest.raises(ValueError, match='differs from generated contract'):
        check_tailwind(config, manifest, repo=root)


def test_l0_refuses_a_content_glob_that_targets_an_output_folder(project):
    root, _ = project
    write(lp.path(root, 'tailwind'), template(['./dist/**/*.html']))
    result = check(project)
    assert result['exit_code'] == 2
    assert any('output folder' in e for e in result['errors']), result['errors']


def test_changing_the_exclusion_changes_the_manifest_input_hash(project):
    root, _ = project
    write(lp.path(root, 'tailwind'), template(['./src/**/*.tsx']))
    first = check(project)['manifest']['web']
    write(lp.path(root, 'tailwind'), template(['./src/**/*.tsx'], exclude=['gen']))
    second = check(project)['manifest']['web']
    assert first['source_hash'] != second['source_hash']
    assert first['artifacts']['tailwind.config.js']['sha256'] != second['artifacts']['tailwind.config.js']['sha256']


# --- the documented set is the implemented set ---

def test_the_docs_name_every_conventional_output_folder():
    docs = (SKILL / 'references/web-validation.md').read_text()
    for name in tc.CONVENTIONAL_OUTPUT:
        assert f'`{name}`' in docs, name
    assert '`exclude`' in docs and '`exclude_conventional`' in docs
