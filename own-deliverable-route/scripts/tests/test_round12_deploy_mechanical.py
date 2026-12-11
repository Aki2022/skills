"""Four cheap checks that a real LP run only found through reviews, now run by `deploy_check.mjs` before any review.

Observed (a real run, generic description): external audits and judging rounds raised, one by one, things a script can see. The share
card (OGP) and canonical were missing or pointed outside the site; a link went to a `.html` page that was never built; the page's
Content-Security-Policy did not allow the measurement hosts the page declared; and the share-card image existed on disk but was not
tracked by git, so a clean checkout would have shipped without it.

Where each lives (decided by what the check needs): all four need the deploy OUTPUT (the served form) and, for two, the git index, so
they live in `deploy_check.mjs` / `deploy_lib.mjs` next to the reference walk that already resolves files there.
  links      every local `<a href>` target resolves in the output (a file, `dir/index.html`, or a clean URL `name.html`)
  head-meta  one absolute canonical; og:title, og:url, og:image present; canonical, og:url and og:image on one origin; the og:image
             file is in the output
  csp-hosts  a declared Content-Security-Policy (page meta or the output's `_headers`) allows each declared measurement host
  tracked    every file the page references (and the og:image, and the page) is in the git index
Each is shown red on its own broken fixture and green on the complete one. None of them can be a quiet pass: what cannot be known
(not a git work tree; a CSP is declared but no measurement hosts were passed) exits 3, never 0. All fixtures are invented and generic.
"""
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import node  # noqa: F401,E402
from test_round10_deploy_layout import FILES, PAGE, PNG, build, git, run  # noqa: E402


def with_files(**changes):
    return {**FILES, **changes}


def page_with(old, new, base=PAGE):
    assert old in base, old
    return base.replace(old, new)


def only_red(d, *names):
    assert sorted(k for k, c in d['checks'].items() if not c['ok']) == sorted(names), d['checks']


# ================================================================ links: a local <a href> target that is not in the output

@pytest.mark.parametrize('href', ['pricing.html', '/pricing.html', 'sub/missing.html', '../up.html', 'faq/', '/terms', 'docs/guide.pdf'])
def test_red_a_local_link_whose_target_is_not_in_the_output_is_named(tmp_path, href):
    files = with_files(**{'index.html': page_with('<a href="#top">上</a>', f'<a href="{href}">先</a><a href="#top">上</a>')})
    rc, d, err = run(tmp_path, build(tmp_path, files))
    assert rc == 1, err
    only_red(d, 'links')
    assert href.lstrip('/') in d['checks']['links']['detail'] or href.strip('./') in d['checks']['links']['detail'], d['checks']['links']
    assert d['links']['missing'], d['links']


def test_green_a_link_may_name_a_file_a_directory_with_an_index_or_a_clean_url_and_may_carry_a_query_or_a_fragment(tmp_path):
    links = '<a href="other.html#faq">a</a><a href="/other.html?x=1">b</a><a href="faq/">c</a><a href="/privacy">d</a><a href="/">e</a><a href="">f</a>'
    files = with_files(**{'index.html': page_with('<a href="#top">上</a>', links + '<a href="#top">上</a>'), 'faq/index.html': '<p>faq</p>', 'privacy.html': '<p>p</p>'})
    rc, d, err = run(tmp_path, build(tmp_path, files))
    assert rc == 0 and d['checks']['links']['ok'], err


def test_green_links_that_are_not_files_of_the_site_are_not_checked(tmp_path):
    links = ('<a href="https://elsewhere.example/x.html">r</a><a href="//cdn.example/y.html">r2</a><a href="mailto:?subject=contact">m</a>'
             '<a href="tel:+000000">t</a><a href="javascript:void(0)">j</a><a href="#nowhere">h</a>')
    files = with_files(**{'index.html': page_with('<a href="#top">上</a>', links)})
    rc, d, err = run(tmp_path, build(tmp_path, files))
    assert rc == 0 and d['checks']['links']['ok'], err


def test_a_link_inside_a_comment_is_not_a_link(tmp_path):
    files = with_files(**{'index.html': page_with('<a href="#top">上</a>', '<!-- <a href="gone.html">x</a> --><a href="#top">上</a>')})
    assert run(tmp_path, build(tmp_path, files))[0] == 0


# ================================================================ head-meta: canonical and OGP present, on one origin, with the image in the output

CANON = '<link rel="canonical" href="https://site.example/lp/">'
OG_TITLE = '<meta property="og:title" content="見出し">'
OG_URL = '<meta property="og:url" content="https://site.example/lp/">'
OG_IMAGE = '<meta property="og:image" content="https://site.example/img/og.png">'


def head_case(tmp_path, page, **extra):
    return run(tmp_path, build(tmp_path, with_files(**{'index.html': page}, **extra)))


@pytest.mark.parametrize('piece,word', [(CANON, 'canonical'), (OG_TITLE, 'og:title'), (OG_URL, 'og:url'), (OG_IMAGE, 'og:image')])
def test_red_each_missing_head_tag_is_named(tmp_path, piece, word):
    rc, d, err = head_case(tmp_path, page_with(piece, ''))
    assert rc == 1, err
    only_red(d, 'head-meta')
    assert word in d['checks']['head-meta']['detail'], d['checks']['head-meta']


def test_red_the_canonical_pointing_to_another_site_is_not_inside_the_site(tmp_path):
    rc, d, err = head_case(tmp_path, page_with(CANON, '<link rel="canonical" href="https://other.example/lp/">'))
    assert rc == 1
    only_red(d, 'head-meta')
    assert 'other.example' in d['checks']['head-meta']['detail'] and 'site.example' in d['checks']['head-meta']['detail']


def test_red_an_og_image_on_another_origin_is_not_inside_the_site(tmp_path):
    rc, d, err = head_case(tmp_path, page_with(OG_IMAGE, '<meta property="og:image" content="https://cdn.example/img/og.png">'))
    assert rc == 1
    only_red(d, 'head-meta')
    assert 'cdn.example' in d['checks']['head-meta']['detail']


def test_red_an_og_image_file_that_is_not_in_the_output_is_named(tmp_path):
    out = build(tmp_path, drop=('img/og.png',))
    rc, d, err = run(tmp_path, out)
    assert rc == 1
    only_red(d, 'head-meta')
    assert 'img/og.png' in d['checks']['head-meta']['detail']


@pytest.mark.parametrize('old,new,word', [(CANON, '<link rel="canonical" href="/lp/">', 'canonical'), (OG_IMAGE, '<meta property="og:image" content="/img/og.png">', 'og:image')])
def test_red_a_relative_canonical_or_og_image_is_not_a_url_a_crawler_can_use(tmp_path, old, new, word):
    rc, d, err = head_case(tmp_path, page_with(old, new))
    assert rc == 1 and word in d['checks']['head-meta']['detail'] and '絶対' in d['checks']['head-meta']['detail'], d['checks']['head-meta']


def test_red_two_canonicals_or_an_og_url_on_another_origin(tmp_path):
    rc, d, err = head_case(tmp_path, page_with(CANON, CANON + '<link rel="canonical" href="https://site.example/other/">'))
    assert rc == 1 and 'canonical' in d['checks']['head-meta']['detail'] and '2' in d['checks']['head-meta']['detail']


def test_red_an_og_url_on_another_origin(tmp_path):
    rc, d, err = head_case(tmp_path, page_with(OG_URL, '<meta property="og:url" content="https://other.example/lp/">'))
    assert rc == 1 and 'og:url' in d['checks']['head-meta']['detail']


def test_green_the_twitter_image_is_held_to_the_same_rule_only_when_present(tmp_path):
    ok = page_with(OG_IMAGE, OG_IMAGE + '<meta name="twitter:image" content="https://site.example/img/og.png">')
    assert head_case(tmp_path, ok)[0] == 0


def test_red_a_twitter_image_on_another_origin(tmp_path):
    bad = page_with(OG_IMAGE, OG_IMAGE + '<meta name="twitter:image" content="https://cdn.example/x.png">')
    rc, d, err = head_case(tmp_path, bad)
    assert rc == 1 and 'twitter:image' in d['checks']['head-meta']['detail']


def test_the_og_image_is_found_through_a_query_string_and_a_root_path(tmp_path):
    page = page_with(OG_IMAGE, '<meta property="og:image" content="https://site.example/img/og.png?v=3">')
    assert head_case(tmp_path, page)[0] == 0


# ================================================================ csp-hosts: a declared CSP allows the declared measurement hosts

HOSTS = ['tags.example.com', 'collect.example.net']


def csp_meta(policy):
    return f'<meta http-equiv="Content-Security-Policy" content="{policy}">'


def csp_page(policy):
    return page_with(CANON, CANON + csp_meta(policy))


def csp_run(tmp_path, page=None, hosts='tags.example.com,collect.example.net', **extra):
    files = with_files(**({'index.html': page} if page else {}), **extra)
    out = build(tmp_path, files)
    argv = ['--measurement-hosts', hosts] if hosts is not None else []
    return run(tmp_path, out, *argv)


def test_red_a_csp_that_does_not_name_a_declared_host_is_named(tmp_path):
    rc, d, err = csp_run(tmp_path, csp_page("default-src 'self'; script-src 'self' https://tags.example.com"))
    assert rc == 1
    only_red(d, 'csp-hosts')
    assert 'collect.example.net' in d['checks']['csp-hosts']['detail'] and 'tags.example.com' not in d['checks']['csp-hosts']['detail']


@pytest.mark.parametrize('policy', [
    "default-src 'self'; script-src https://tags.example.com https://collect.example.net",
    "default-src 'self'; script-src https://*.example.com https://*.example.net:443/",
    "default-src 'self'; script-src https: ",
    "script-src 'self' *",
    "default-src 'self' https://tags.example.com https://collect.example.net",
])
def test_green_each_host_allowed_by_exact_name_wildcard_scheme_or_star(tmp_path, policy):
    rc, d, err = csp_run(tmp_path, csp_page(policy))
    assert rc == 0 and d['checks']['csp-hosts']['ok'], d['checks']['csp-hosts']


def test_a_wildcard_does_not_allow_the_bare_domain_and_none_allows_nothing(tmp_path):
    rc, d, err = csp_run(tmp_path, csp_page("script-src https://*.tags.example.com 'self'"), hosts='tags.example.com')
    assert rc == 1 and 'tags.example.com' in d['checks']['csp-hosts']['detail']


def test_red_script_src_none_blocks_every_host(tmp_path):
    rc, d, err = csp_run(tmp_path, csp_page("default-src 'self'; script-src 'none'; connect-src 'none'; img-src 'none'"))
    assert rc == 1 and 'tags.example.com' in d['checks']['csp-hosts']['detail']


def test_red_script_src_alone_blocks_the_tag_even_though_connect_and_img_have_no_rule(tmp_path):
    # the commonest way a CSP blocks a tag: it restricts scripts only. "No rule" for the other types must not read as "allowed".
    rc, d, err = csp_run(tmp_path, csp_page("script-src 'self'"), hosts='tags.example.com')
    assert rc == 1 and 'tags.example.com' in d['checks']['csp-hosts']['detail']


def test_a_policy_that_restricts_nothing_a_tag_uses_blocks_nothing(tmp_path):
    rc, d, err = csp_run(tmp_path, csp_page("frame-ancestors 'none'"))
    assert rc == 0, d['checks']['csp-hosts']


def test_a_host_named_only_for_connect_or_img_is_a_destination_not_a_blocked_tag(tmp_path):
    # which resource type each host serves is not known here (said in the report): a host the policy names for connect or img passes
    rc, d, err = csp_run(tmp_path, csp_page("default-src 'self'; connect-src https://tags.example.com; img-src https://collect.example.net"))
    assert rc == 0, d['checks']['csp-hosts']


def test_the_output_headers_file_declares_a_csp_too(tmp_path):
    headers = "/*\n  X-Frame-Options: DENY\n  Content-Security-Policy: default-src 'self'; script-src 'self'\n"
    rc, d, err = csp_run(tmp_path, **{'_headers': headers})
    assert rc == 1 and 'collect.example.net' in d['checks']['csp-hosts']['detail']
    assert '_headers' in d['checks']['csp-hosts']['detail']


def test_a_headers_policy_for_another_path_does_not_apply_to_this_page(tmp_path):
    headers = "/admin/*\n  Content-Security-Policy: default-src 'none'\n"
    rc, d, err = csp_run(tmp_path, **{'_headers': headers})
    assert rc == 0 and d['checks']['csp-hosts']['ok'], d['checks']['csp-hosts']


def test_two_policies_must_both_allow_the_host(tmp_path):
    page = page_with(CANON, CANON + csp_meta("script-src https://tags.example.com https://collect.example.net"))
    rc, d, err = csp_run(tmp_path, page, **{'_headers': "/*\n  Content-Security-Policy: script-src 'self'\n"})
    assert rc == 1 and 'tags.example.com' in d['checks']['csp-hosts']['detail']


def test_no_csp_declared_means_nothing_to_allow_and_a_declared_host_list_is_fine(tmp_path):
    rc, d, err = csp_run(tmp_path)
    assert rc == 0 and d['checks']['csp-hosts']['ok']


def test_never_a_quiet_pass_a_declared_csp_with_no_measurement_hosts_passed_is_unchecked_exit_3(tmp_path):
    rc, d, err = csp_run(tmp_path, csp_page("default-src 'self'"), hosts=None)
    assert rc == 3 and 'csp-hosts' in d['unchecked'], (rc, err)
    assert '--measurement-hosts' in err


def test_none_says_the_page_declares_no_measurement_hosts(tmp_path):
    rc, d, err = csp_run(tmp_path, csp_page("default-src 'self'"), hosts='none')
    assert rc == 0 and d['checks']['csp-hosts']['ok'] and 'csp-hosts' not in d['unchecked']


def test_a_malformed_host_list_is_an_input_error(tmp_path):
    rc, d, err = csp_run(tmp_path, hosts='https://tags.example.com/x')
    assert rc == 2, err


# ================================================================ tracked: referenced files must be in the git index, not only on disk

@pytest.mark.parametrize('rel', ['img/og.png', 'img/a.png', 'css/app.css', 'fonts/f.woff2', 'js/app.js', 'index.html'])
def test_red_a_referenced_file_that_is_on_disk_but_not_tracked_is_named(tmp_path, rel):
    out = build(tmp_path, untracked=(rel,))
    rc, d, err = run(tmp_path, out)
    assert rc == 1, (rel, err)
    only_red(d, 'tracked')
    assert rel in d['checks']['tracked']['detail'] and rel in json_text(d['tracked']['untracked']), d['tracked']


def json_text(x):
    return json.dumps(x, ensure_ascii=False)


def test_the_incident_the_share_card_image_untracked_is_named_with_the_fix(tmp_path):
    out = build(tmp_path, untracked=('img/og.png',))
    rc, d, err = run(tmp_path, out)
    assert rc == 1 and 'git add' in d['checks']['tracked']['detail'] and 'og.png' in err


def test_a_file_the_page_does_not_reference_may_stay_untracked(tmp_path):
    out = build(tmp_path, with_files(**{'notes.txt': 'scratch'}), untracked=('notes.txt',))
    rc, d, err = run(tmp_path, out)
    assert rc == 0 and d['checks']['tracked']['ok'], err


def test_a_file_that_is_listed_by_a_glob_looking_name_is_matched_literally(tmp_path):
    files = with_files(**{'index.html': page_with('<img src="img/a.png"', '<img src="img/[a]*.png"'), 'img/[a]*.png': PNG})
    out = build(tmp_path, files, untracked=('img/[a]*.png',))
    rc, d, err = run(tmp_path, out)
    assert rc == 1 and 'img/[a]*.png' in d['checks']['tracked']['detail'], err


def test_never_a_quiet_pass_outside_a_git_work_tree_it_is_unchecked_exit_3(tmp_path):
    out = build(tmp_path, tracked=False)
    rc, d, err = run(tmp_path, out)
    assert rc == 3 and 'tracked' in d['unchecked'] and not d['ok'], err
    assert 'git' in err


def test_a_gitignored_build_product_is_not_a_tracked_deliverable_and_the_report_says_so(tmp_path):
    out = build(tmp_path, ignored=True)
    rc, d, err = run(tmp_path, out)
    assert rc == 0, err
    assert d['checks']['tracked']['ok'] and d['tracked']['not_applicable'] and '.gitignore' in d['checks']['tracked']['detail'] or 'gitignore' in d['checks']['tracked']['detail']


def test_staged_counts_as_tracked_but_removing_it_from_the_index_is_red_again(tmp_path):
    out = build(tmp_path)
    assert run(tmp_path, out)[0] == 0
    git(out, 'rm', '--cached', '-q', '--', 'img/og.png')
    rc, d, err = run(tmp_path, out)
    assert rc == 1 and 'img/og.png' in d['checks']['tracked']['detail']


# ================================================================ the checks are named in the docs the operator reads

def test_the_reference_names_the_four_checks_and_the_flag():
    text = (Path(__file__).resolve().parents[2] / 'references' / 'outline-check.md').read_text(encoding='utf-8')
    for needle in ('links', 'head-meta', 'csp-hosts', 'tracked', '--measurement-hosts', 'git add'):
        assert needle in text, needle
