"""deploy_check.mjs warns when the deploy output sits inside the repository's work tree but is not part of the committed tree.

Observed (a real product run, generic description): the route needs a built deploy output folder for `deploy_check`. It was built inside the
repository (git-ignored). A local tool that scans the tree for what it generates from (a content glob does not read .gitignore) picked the
folder up, so a local rebuild of a committed generated file differed from CI's clean checkout, and local runs of the repo's checks misled.

Decision: a WARNING, not a failure and not nothing. Not a failure: an output folder in the tree is legitimate (a committed static site is the
common case), and the real guard is the clean-checkout run (`repo_checks.mjs`), which this does not replace. Not nothing: "ignored" does not
mean "not scanned", and without the sentence the next person debugs a local-versus-CI difference blind. It fires only when the folder is
inside the work tree AND holds files git does not track (ignored or untracked): a fully tracked output is in CI's checkout too, so local and
CI agree. A folder that is the checkout root itself, or outside any work tree, does not fire. All fixtures are invented.
"""
import json
import subprocess
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import node  # noqa: F401,E402
from test_round10_deploy_layout import FILES, build, git, run  # noqa: E402


def in_tree_warnings(d):
    return [w for w in d['warnings'] if w.startswith('output-in-tree')]


def test_warns_when_the_output_is_a_git_ignored_folder_inside_the_work_tree(tmp_path):
    out = build(tmp_path, ignored=True)                         # repo = tmp_path, dist/ is ignored
    rc, d, err = run(tmp_path, out)
    assert rc == 0, err                                         # a warning: the exit code and the checks do not change
    w = in_tree_warnings(d)
    assert len(w) == 1 and 'dist' in w[0], d['warnings']
    assert 'repo_checks.mjs' in w[0] and '作業ツリー' in w[0], 'it says what to do: build outside the tree or run the repo checks in the clean checkout'
    assert any('output-in-tree' in line for line in err.splitlines()), 'and the human report shows it'


def test_warns_for_an_untracked_but_not_ignored_output_folder_too(tmp_path):
    out = build(tmp_path, ignored=True)
    (tmp_path / '.gitignore').write_text('', encoding='utf-8')
    git(tmp_path, 'add', '.gitignore')
    rc, d, err = run(tmp_path, out)
    assert len(in_tree_warnings(d)) == 1, d['warnings']


def test_no_warning_when_every_file_of_the_output_is_tracked_because_CI_sees_the_same_folder(tmp_path):
    out = build(tmp_path, ignored=True)
    git(tmp_path, 'add', '-f', 'dist')
    rc, d, err = run(tmp_path, out)
    assert in_tree_warnings(d) == [], d['warnings']


def test_no_warning_when_the_output_is_outside_any_work_tree(tmp_path):
    out = build(tmp_path, tracked=False)
    rc, d, err = run(tmp_path, out)
    assert in_tree_warnings(d) == [], d['warnings']


def test_no_warning_when_the_output_folder_is_the_checkout_root_itself(tmp_path):
    out = build(tmp_path)                                      # dist/ is its own repository: nothing around it scans it
    rc, d, err = run(tmp_path, out)
    assert in_tree_warnings(d) == [], d['warnings']


def test_no_in_tree_warning_for_the_checkout_root_even_with_an_untracked_file_in_it(tmp_path):
    out = build(tmp_path, untracked=('img/og.png',))           # the untracked file is the `tracked` check's business, not this warning's
    rc, d, err = run(tmp_path, out)
    assert in_tree_warnings(d) == [], d['warnings']


def test_the_warning_does_not_hide_a_real_failure(tmp_path):
    out = build(tmp_path, ignored=True, drop=('fonts/f.woff2', 'fonts/f.woff'))
    rc, d, err = run(tmp_path, out)
    assert rc == 1 and len(in_tree_warnings(d)) == 1
