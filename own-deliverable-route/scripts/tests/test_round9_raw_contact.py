"""A raw email address on a page is warned about unless the outline records that it is allowed.

Observed (a real run, generic description): a page put the operator's contact email in the footer. The repository's personal-identifier
guard blocked the commit, and the session had to choose between an allowlist exception and changing an already-judged page. The rule
(`persuade-rules.md` 5): contact details link to the product's already-published contact place; a raw email address, phone number or
personal name is written only when the repository's guards already allow it, and the skill never adds an allowlist exception itself.
`outline_check` warns (it does not fail) when the page holds a raw email address and the outline has no `raw_contact.allowed` reason.

Addresses in these fixtures are invented and assembled at run time (the source holds no complete address).
All fixtures are generic.
"""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_outline_check import SCRIPTS, SKILL, failed, lib_eval, mod_eval, outline_yaml, page_html, pw_dir, run_check, work, TEMPLATE  # noqa: F401,E402

AT = '@'
EMAIL = 'hello' + AT + 'acme-sample.co.jp'
OTHER = 'info' + AT + 'widget-sample.example.jp'
RESERVED = ['you' + AT + 'example.com', 'a' + AT + 'b.test', 'x' + AT + 'y.invalid', 'name' + AT + 'localhost', 'z' + AT + 'sub.example.org']


def raw(html):
    return mod_eval('page_checks.mjs', f'M.rawEmails({json.dumps(html)})')


# ================================================================ the detector (no browser)

def test_a_plain_address_in_the_text_is_found_and_masked():
    r = raw(f'<footer><p>お問い合わせ：{EMAIL}</p></footer>')
    assert r['count'] == 1 and EMAIL not in json.dumps(r), 'the report never repeats an address in full'
    assert r['masked'] == ['h***@acme-sample.co.jp']


def test_a_mailto_link_and_a_text_address_are_both_found_and_the_same_address_counts_once():
    r = raw(f'<a href="mailto:{EMAIL}?subject=x">連絡</a><p>{OTHER}</p><p>{EMAIL}</p>')
    assert r['count'] == 2


def test_addresses_in_comments_and_structured_data_are_found_too_because_the_source_is_published():
    r = raw(f'<!-- {EMAIL} --><script type="application/ld+json">{{"email":"{OTHER}"}}</script>')
    assert r['count'] == 2


def test_reserved_example_domains_are_placeholders_not_contact_details():
    assert raw('<input placeholder="' + RESERVED[0] + '">' + ''.join(f'<p>{a}</p>' for a in RESERVED[1:]))['count'] == 0


def test_text_without_an_address_finds_none():
    assert raw('<p>お問い合わせは問い合わせページから。 a at b dot c は検査しない</p>')['count'] == 0


# ================================================================ the check on a built page (browser)

REASON = 'repo のガードが許している運営者の連絡先'


def contact_outline(allowed=None):
    extra = f'raw_contact: {{allowed: {allowed}}}\n' if allowed is not None else ''
    return outline_yaml(extra=extra)


def page_with_email(email=EMAIL):
    return page_html(body=f'<footer><p>連絡先：{email}</p></footer>')


def test_a_page_with_a_raw_email_and_no_record_warns_and_still_passes(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_with_email(), outline=contact_outline())
    assert rc == 0 and failed(d) == [], out
    assert d['raw_contact'] == {'emails': 1, 'masked': ['h***@acme-sample.co.jp'], 'allowed': False, 'reason': None}
    assert any('raw-contact' in w for w in out.splitlines()) and 'persuade-rules.md' in out, out
    assert EMAIL not in out and EMAIL not in json.dumps(d), 'the address is never copied into the report or the ledger'


def test_the_same_page_with_a_recorded_reason_does_not_warn(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_with_email(), outline=contact_outline(REASON))
    assert rc == 0, out
    assert d['raw_contact']['emails'] == 1 and d['raw_contact']['allowed'] is True and d['raw_contact']['reason']
    assert 'raw-contact' not in out


def test_an_empty_or_template_reason_is_not_a_record(pw_dir, work):
    for allowed in ('""', '<repo のガードが許している根拠>'):
        rc, d, out = run_check(pw_dir, work, page_with_email(), outline=contact_outline(allowed))
        assert d['raw_contact']['allowed'] is False, (allowed, out)
        assert 'raw-contact' in out


def test_a_page_without_an_address_has_nothing_to_warn_about(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(body='<footer><a href="#">お問い合わせ</a></footer>'), outline=contact_outline())
    assert rc == 0 and d['raw_contact'] == {'emails': 0, 'masked': [], 'allowed': False, 'reason': None}
    assert 'raw-contact' not in out


def test_the_raw_contact_key_is_not_reported_as_an_unknown_key(pw_dir, work):
    rc, d, out = run_check(pw_dir, work, page_html(), outline=contact_outline('理由'))
    assert '知らないキー' not in out, out


# ================================================================ the rule is written once and pointed to

def test_the_rule_is_in_persuade_rules_and_the_lp_type_points_to_it():
    rules = (SKILL / 'references' / 'persuade-rules.md').read_text(encoding='utf-8')
    assert '## 5.' in rules and 'raw_contact' in rules and 'allowlist' in rules
    assert '連絡ページ' in rules and 'プライバシーポリシー' in rules
    lp = (SKILL / 'references' / 'types' / 'lp.md').read_text(encoding='utf-8')
    assert 'persuade-rules.md の 5' in lp
    assert 'raw_contact' in TEMPLATE.read_text(encoding='utf-8')
