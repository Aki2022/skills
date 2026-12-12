"""Two wrong passes of `deploy_check.mjs` that a first real LP run found, and the rules that close them. All fixtures are invented.

1. csp-hosts said "no CSP declared" while the project's hosting config declared one. The check read only the page's meta tag and the
   output's `_headers`. Now it also reads the hosting config `firebase.json` (`hosting` may be one object or an array of targets; each
   header `source` is a glob matched against the page's path). The check may say "no CSP declared" only after every KNOWN source has been
   looked at. A hosting config that is present but not parsed (vercel.json, netlify.toml, …) and might carry a CSP makes the check
   unchecked (exit 3), never a pass. The project root (where those configs live) is found from the output folder, nearest ancestor with
   a hosting config up to the repository root, or given with `--project-root` (the explicit value wins).
2. links counted "0 local links" on a page that links to its own privacy and terms pages by ABSOLUTE same-origin URLs, because every
   absolute URL was treated as external. Now an absolute URL on the page's own origin (the canonical's, or `--site-origin`) is a local
   link and is checked. 0 local links beside external ones is a loud warning (exit stays 0: a page may legitimately link only out); an
   origin that is unknown while absolute links exist is unchecked (exit 3): the check cannot tell local from external.
"""
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SKILL, node  # noqa: F401,E402
from test_round10_deploy_layout import CHECK, FILES, build, run  # noqa: E402
from test_round12_deploy_mechanical import CANON, OG_IMAGE, csp_meta, only_red, page_with, with_files  # noqa: E402

BLOCKING = "default-src 'self'; script-src 'self'"
HOST = 'tags.example.com'


def firebase(tmp_path, hosting, name='firebase.json'):
    (tmp_path / name).write_text(json.dumps({'hosting': hosting}), encoding='utf-8')


def csp_header(source, policy=BLOCKING):
    return {'source': source, 'headers': [{'key': 'Content-Security-Policy', 'value': policy}]}


def deploy(tmp_path, *extra, files=None, hosts=HOST, root=True, **build_kw):
    out = build(tmp_path, files if files is not None else FILES, **build_kw)
    argv = list(extra)
    if hosts is not None:
        argv += ['--measurement-hosts', hosts]
    if root:
        argv += ['--project-root', str(tmp_path)]
    return run(tmp_path, out, *argv)


# ================================================================ 1. csp-hosts reads firebase.json

def test_red_a_firebase_json_csp_that_blocks_the_measurement_host_is_found_where_the_page_and_headers_file_show_none(tmp_path):
    firebase(tmp_path, {'public': 'dist', 'headers': [csp_header('**/*.html')]})
    rc, d, err = deploy(tmp_path)
    assert rc == 1, err
    only_red(d, 'csp-hosts')
    detail = d['checks']['csp-hosts']['detail']
    assert HOST in detail and 'firebase.json' in detail, detail
    assert '宣言されていない' not in detail


@pytest.mark.parametrize('source', ['**/*.html', '**', '/**', '/index.html', 'index.html', '/*.html', '**/*.@(html|htm)', '{index,home}.html', '/*.+(html)', '**/index.?tml'])
def test_red_each_glob_that_covers_the_page_applies_the_header(tmp_path, source):
    firebase(tmp_path, {'public': 'dist', 'headers': [csp_header(source)]})
    rc, d, err = deploy(tmp_path)
    assert rc == 1 and 'firebase.json' in d['checks']['csp-hosts']['detail'], (source, err)


@pytest.mark.parametrize('source', ['**/*.css', '/admin/**', '/lp/*.html', '/other.html', '**/*.@(png|jpg)', '{a,b}.html'])
def test_green_a_glob_that_does_not_cover_the_page_does_not_apply(tmp_path, source):
    firebase(tmp_path, {'public': 'dist', 'headers': [csp_header(source)]})
    rc, d, err = deploy(tmp_path)
    assert rc == 0 and d['checks']['csp-hosts']['ok'], (source, err)


def test_a_header_that_is_not_a_csp_is_not_a_policy(tmp_path):
    firebase(tmp_path, {'public': 'dist', 'headers': [{'source': '**', 'headers': [{'key': 'X-Frame-Options', 'value': 'DENY'}, {'key': 'Content-Security-Policy-Report-Only', 'value': BLOCKING}]}]})
    rc, d, err = deploy(tmp_path)
    assert rc == 0 and d['checks']['csp-hosts']['ok'], err


def test_green_a_firebase_csp_that_allows_every_declared_host_passes(tmp_path):
    firebase(tmp_path, {'public': 'dist', 'headers': [csp_header('**', "script-src 'self' https://tags.example.com")]})
    rc, d, err = deploy(tmp_path)
    assert rc == 0 and 'firebase.json' in d['checks']['csp-hosts']['detail'], err


def test_the_header_key_is_read_without_regard_to_case(tmp_path):
    firebase(tmp_path, {'public': 'dist', 'headers': [{'source': '**', 'headers': [{'key': 'content-security-policy', 'value': BLOCKING}]}]})
    assert deploy(tmp_path)[0] == 1


def test_a_firebase_csp_and_a_page_meta_csp_must_both_allow_the_host(tmp_path):
    firebase(tmp_path, {'public': 'dist', 'headers': [csp_header('**', "script-src https://tags.example.com")]})
    page = page_with(CANON, CANON + csp_meta("script-src 'self'"))
    rc, d, err = deploy(tmp_path, files=with_files(**{'index.html': page}))
    assert rc == 1 and 'ページの meta' in d['checks']['csp-hosts']['detail'], err


# ---------------------------------------------------------------- an array of targets: only the target that serves this output

def test_an_array_of_targets_uses_the_one_whose_public_folder_is_this_output(tmp_path):
    firebase(tmp_path, [{'target': 'app', 'public': 'other', 'headers': [csp_header('**')]},
                        {'target': 'lp', 'public': 'dist', 'headers': [csp_header('**', "script-src https://tags.example.com")]}])
    rc, d, err = deploy(tmp_path)
    assert rc == 0, err        # the blocking policy belongs to the other site's output


def test_an_array_of_targets_goes_red_on_the_target_that_serves_this_output(tmp_path):
    firebase(tmp_path, [{'target': 'app', 'public': 'other', 'headers': [csp_header('**', "script-src https://tags.example.com")]},
                        {'target': 'lp', 'public': 'dist', 'headers': [csp_header('**')]}])
    rc, d, err = deploy(tmp_path)
    assert rc == 1 and 'firebase.json' in d['checks']['csp-hosts']['detail'], err


def test_when_no_target_names_this_output_every_target_applies_the_safe_side(tmp_path):
    firebase(tmp_path, [{'public': 'elsewhere', 'headers': [csp_header('**')]}, {'public': 'another', 'headers': []}])
    rc, d, err = deploy(tmp_path)
    assert rc == 1 and 'firebase.json' in d['checks']['csp-hosts']['detail'], err


def test_a_single_object_target_with_a_public_folder_elsewhere_still_applies(tmp_path):
    firebase(tmp_path, {'public': 'build', 'headers': [csp_header('**')]})
    assert deploy(tmp_path)[0] == 1


def test_hosting_may_be_absent_or_have_no_headers(tmp_path):
    (tmp_path / 'firebase.json').write_text(json.dumps({'functions': {'source': 'f'}}), encoding='utf-8')
    rc, d, err = deploy(tmp_path)
    assert rc == 0 and d['checks']['csp-hosts']['ok'], err


# ---------------------------------------------------------------- "no CSP declared" only after every known source was looked at

def test_the_no_csp_answer_names_every_source_that_was_looked_at(tmp_path):
    firebase(tmp_path, {'public': 'dist', 'headers': [csp_header('/admin/**')]})
    rc, d, err = deploy(tmp_path)
    detail = d['checks']['csp-hosts']['detail']
    assert rc == 0 and 'ページの meta' in detail and '_headers' in detail and 'firebase.json' in detail, detail


@pytest.mark.parametrize('name', ['vercel.json', 'netlify.toml'])
def test_unchecked_a_hosting_config_that_is_present_and_names_a_csp_but_is_not_parsed_is_never_a_pass(tmp_path, name):
    (tmp_path / name).write_text('{"headers": [{"source": "/(.*)", "headers": [{"key": "Content-Security-Policy", "value": "default-src none"}]}]}' if name.endswith('json')
                                 else '[[headers]]\n  for = "/*"\n  [headers.values]\n    Content-Security-Policy = "default-src none"\n', encoding='utf-8')
    rc, d, err = deploy(tmp_path)
    assert rc == 3 and 'csp-hosts' in d['unchecked'], (rc, err)
    assert name in d['unchecked_why']['csp-hosts'] and 'csp-hosts' not in d['checks'], d['unchecked_why']


@pytest.mark.parametrize('name', ['vercel.json', 'netlify.toml', 'staticwebapp.config.json'])
def test_unchecked_each_known_hosting_config_is_noticed_and_names_itself(tmp_path, name):
    (tmp_path / name).write_text('Content-Security-Policy', encoding='utf-8')
    rc, d, err = deploy(tmp_path)
    assert rc == 3 and name in d['unchecked_why']['csp-hosts'], (rc, err)


def test_a_hosting_config_that_does_not_even_contain_the_header_name_declares_no_csp_so_it_does_not_make_the_check_yellow_forever(tmp_path):
    (tmp_path / 'vercel.json').write_text('{"rewrites": [{"source": "/a", "destination": "/b"}]}', encoding='utf-8')
    rc, d, err = deploy(tmp_path)
    assert rc == 0 and 'vercel.json' in d['checks']['csp-hosts']['detail'], err


def test_a_red_policy_wins_over_an_unparsed_config_a_proven_block_is_not_downgraded_to_unchecked(tmp_path):
    firebase(tmp_path, {'public': 'dist', 'headers': [csp_header('**')]})
    (tmp_path / 'netlify.toml').write_text('Content-Security-Policy', encoding='utf-8')
    rc, d, err = deploy(tmp_path)
    assert rc == 1 and not d['unchecked'], (rc, d['unchecked'], err)


def test_with_no_measurement_host_declared_there_is_nothing_to_allow_even_beside_an_unparsed_config(tmp_path):
    (tmp_path / 'vercel.json').write_text('Content-Security-Policy', encoding='utf-8')
    rc, d, err = deploy(tmp_path, hosts='none')
    assert rc == 0 and d['checks']['csp-hosts']['ok'], err


def test_unchecked_when_no_host_list_was_passed_and_a_firebase_csp_exists_it_names_firebase(tmp_path):
    firebase(tmp_path, {'public': 'dist', 'headers': [csp_header('**')]})
    rc, d, err = deploy(tmp_path, hosts=None)
    assert rc == 3 and 'csp-hosts' in d['unchecked'] and 'firebase.json' in d['unchecked_why']['csp-hosts'], (rc, err)


def test_unchecked_a_firebase_json_that_cannot_be_read_is_not_a_declaration_of_nothing(tmp_path):
    (tmp_path / 'firebase.json').write_text('{ not json', encoding='utf-8')
    rc, d, err = deploy(tmp_path)
    assert rc == 3 and 'firebase.json' in d['unchecked_why']['csp-hosts'], (rc, err)


def test_unchecked_a_glob_this_check_cannot_read_on_a_csp_header_is_not_guessed(tmp_path):
    firebase(tmp_path, {'public': 'dist', 'headers': [csp_header('!(admin)/**')]})
    rc, d, err = deploy(tmp_path)
    assert rc == 3 and 'csp-hosts' in d['unchecked'] and '!(admin)/**' in d['unchecked_why']['csp-hosts'], (rc, err)


# ---------------------------------------------------------------- where the project root comes from

def test_the_project_root_is_found_from_the_output_folder_when_no_option_is_given(tmp_path):
    # the output folder is a build product ignored by the repository whose root holds firebase.json
    firebase(tmp_path, {'public': 'dist', 'headers': [csp_header('**/*.html')]})
    rc, d, err = deploy(tmp_path, root=False, ignored=True)
    assert rc == 1 and 'firebase.json' in d['checks']['csp-hosts']['detail'], err


def test_the_explicit_project_root_wins_over_what_the_output_folder_would_find(tmp_path):
    (tmp_path / 'proj').mkdir()
    firebase(tmp_path / 'proj', {'public': 'dist', 'headers': [csp_header('**')]})
    firebase(tmp_path, {'public': 'dist', 'headers': []})
    out = build(tmp_path, FILES, ignored=True)
    rc, d, err = run(tmp_path, out, '--measurement-hosts', HOST, '--project-root', str(tmp_path / 'proj'))
    assert rc == 1, err
    rc, d, err = run(tmp_path, out, '--measurement-hosts', HOST)
    assert rc == 0, err


def test_the_search_for_a_project_root_stops_at_the_repository_root(tmp_path):
    outer = tmp_path / 'outer'
    inner = outer / 'repo'
    inner.mkdir(parents=True)
    firebase(outer, {'public': 'dist', 'headers': [csp_header('**')]})        # above the repository: not this project's
    out = build(inner, FILES, ignored=True)
    rc, d, err = run(inner, out, '--measurement-hosts', HOST)
    assert rc == 0, err


def test_a_project_root_that_is_not_a_folder_is_an_input_error(tmp_path):
    rc, d, err = deploy(tmp_path, '--project-root', str(tmp_path / 'nope'), root=False)
    assert rc == 2 and '--project-root' in err, err


# ================================================================ 2. links: an absolute URL on the page's own origin is a local link

def links_page(*anchors):
    return page_with('<a href="other.html">別のページ（配信の対象は別に見る）</a>', ''.join(anchors))


def link_run(tmp_path, anchors, *extra, files=None, **kw):
    base = files if files is not None else with_files()
    return deploy(tmp_path, *extra, files={**base, 'index.html': links_page(*anchors)}, hosts='none', **kw)


@pytest.mark.parametrize('href', ['https://site.example/privacy.html', 'https://site.example/terms.html?src=lp#top', '//site.example/terms.html', 'https://site.example/missing/'])
def test_red_an_absolute_same_origin_link_to_a_page_that_is_not_in_the_output_is_named(tmp_path, href):
    rc, d, err = link_run(tmp_path, [f'<a href="{href}">x</a>'])
    assert rc == 1, err
    only_red(d, 'links')
    assert d['links']['missing'] and d['links']['total'] == 1, d['links']


def test_green_an_absolute_same_origin_link_to_a_page_that_is_in_the_output_is_counted_not_skipped(tmp_path):
    files = with_files(**{'privacy.html': '<p>p</p>', 'terms.html': '<p>t</p>', 'faq/index.html': '<p>f</p>'})
    anchors = ['<a href="https://site.example/privacy.html">p</a>', '<a href="https://site.example/terms?x=1#y">t</a>', '<a href="https://site.example/faq/">f</a>', '<a href="https://site.example">top</a>']
    rc, d, err = link_run(tmp_path, anchors, files=files)
    assert rc == 0, err
    assert d['links']['total'] == 4, d['links']
    assert d['checks']['links']['ok'] and d['warnings'] == [], d


def test_an_absolute_link_on_another_origin_is_still_external_and_not_checked(tmp_path):
    rc, d, err = link_run(tmp_path, ['<a href="https://other.example/privacy.html">x</a>', '<a href="http://site.example:8080/x.html">y</a>'])
    assert rc == 0 and d['links']['total'] == 0, err


def test_the_explicit_site_origin_is_a_second_own_origin_beside_the_canonical(tmp_path):
    rc, d, err = link_run(tmp_path, ['<a href="https://staging.example/privacy.html">x</a>'], '--site-origin', 'https://staging.example')
    assert rc == 1 and 'privacy.html' in d['checks']['links']['detail'], err
    rc, d, err = link_run(tmp_path, ['<a href="https://site.example/privacy.html">x</a>'], '--site-origin', 'https://staging.example')
    assert rc == 1 and 'privacy.html' in d['checks']['links']['detail'], 'the canonical origin stays local'


def test_the_explicit_site_origin_gives_an_origin_when_the_page_has_no_canonical(tmp_path):
    page = page_with(CANON, '')
    files = with_files(**{'index.html': page_with('<a href="other.html">別のページ（配信の対象は別に見る）</a>', '<a href="https://site.example/privacy.html">x</a>', base=page)})
    rc, d, err = deploy(tmp_path, '--site-origin', 'https://site.example', files=files, hosts='none')
    assert 'links' in [k for k, c in d['checks'].items() if not c['ok']], d['checks']
    assert d['links']['total'] == 1 and 'links' not in d['unchecked']


@pytest.mark.parametrize('value', ['site.example', 'https://site.example/lp/', 'ftp://site.example', ''])
def test_a_site_origin_that_is_not_an_origin_is_an_input_error(tmp_path, value):
    rc, d, err = link_run(tmp_path, [], '--site-origin', value)
    assert rc == 2 and '--site-origin' in err, (value, err)


def test_a_site_origin_with_a_trailing_slash_and_other_case_is_the_same_origin(tmp_path):
    rc, d, err = link_run(tmp_path, ['<a href="https://SITE.example/privacy.html">x</a>'], '--site-origin', 'https://site.example/')
    assert rc == 1 and d['links']['total'] == 1, err


# ---------------------------------------------------------------- the blind case is loud

def test_unchecked_absolute_links_with_no_known_own_origin_cannot_be_told_local_from_external(tmp_path):
    page = page_with(CANON, '')
    files = with_files(**{'index.html': page_with('<a href="other.html">別のページ（配信の対象は別に見る）</a>', '<a href="https://site.example/privacy.html">x</a>', base=page)})
    rc, d, err = deploy(tmp_path, files=files, hosts='none')
    assert 'links' in d['unchecked'] and 'links' not in d['checks'], d
    assert '--site-origin' in d['unchecked_why']['links'] and '--site-origin' in err


def test_warning_zero_local_links_beside_external_links_is_said_loudly_but_does_not_fail(tmp_path):
    rc, d, err = link_run(tmp_path, ['<a href="https://other.example/privacy.html">x</a>', '<a href="https://third.example/">y</a>'])
    assert rc == 0 and d['links']['total'] == 0, err
    assert len(d['warnings']) == 1 and 'links' in d['warnings'][0], d['warnings']
    assert '警告' in err and '0' in d['checks']['links']['detail'] and '外' in d['checks']['links']['detail'], (err, d['checks']['links'])


def test_a_page_with_local_links_has_no_warning(tmp_path):
    rc, d, err = deploy(tmp_path, hosts='none')
    assert rc == 0 and d['warnings'] == [] and d['links']['total'] == 1, d


def test_a_page_with_no_links_at_all_has_no_warning(tmp_path):
    rc, d, err = link_run(tmp_path, [])
    assert rc == 0 and d['warnings'] == [] and d['links']['total'] == 0, d


def test_a_page_with_only_non_navigating_links_has_no_warning(tmp_path):
    page = page_with('<a href="other.html">別のページ（配信の対象は別に見る）</a>', '<a href="mailto:?subject=x">m</a><a href="tel:+000000">t</a><a href="#top">h</a>')
    rc, d, err = deploy(tmp_path, files={**FILES, 'index.html': page}, hosts='none')
    assert rc == 0 and d['warnings'] == [] and d['links']['total'] == 0, d


# ================================================================ the help and the reference teach the new options

def test_the_help_teaches_the_project_root_the_site_origin_the_unparsed_configs_and_the_warning():
    rc, out, err = node(CHECK, '--help')
    assert rc == 0, err
    for needle in ('--project-root', '--site-origin', 'firebase.json', 'vercel.json', 'netlify.toml', '警告', '未確認'):
        assert needle in out, needle


def test_the_reference_names_the_options_the_warning_and_the_hosting_configs():
    text = (SKILL / 'references' / 'outline-check.md').read_text(encoding='utf-8')
    for needle in ('--project-root', '--site-origin', 'firebase.json', 'vercel.json', 'netlify.toml', 'warnings'):
        assert needle in text, needle
