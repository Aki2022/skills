"""The judgment ledger (`ux/judgments.json`) is committed with the repository, so it must hold no page text.

History (generic): the ledger stored every judged sentence and its section's text. On a real page the section was the footer, whose
text held a contact address, and the repository's local-info pre-commit check (rightly) refused the file: the ledger could not be
committed. The ledger now keeps only what is needed to reuse a verdict: hashes of the text and of its context, the ids, the kind, the
score and the model/theta/prompt it was asked under. An older ledger that still holds text is read, and its text goes at the next write.
The property proved is "no page text at all", not "no address": the page carries distinctive sentinel strings (footer, a contact-like line,
a path-like string, the sentence itself, a source span), and the test also collects every text and context the stubbed judge was sent, then
asserts that none of them is in the written file. Every Jev answer is a transport double; all text is invented."""
import copy
import json
import subprocess
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))

import claim_judge as cj  # noqa: E402
import judge  # noqa: E402
from test_claim_judge import claim_set, item, key, repo, run, source, stub, usage  # noqa: E402,F401
from test_claim_judge import jl, layer_paths  # noqa: E402


SENT_FOOTER = 'SENTINEL-FOOTER-7f3a'
SENT_CONTACT = 'SENTINEL-CONTACT-4b8e'
SENT_PATH = '/sentinel-path-91c2'
SENT_CLAIM = 'SENTINEL-CLAIM-2d60'
SENT_SPAN = 'SENTINEL-SPAN-c5e1'
FOOTER = f'お問い合わせ窓口は {SENT_CONTACT} です。{SENT_FOOTER} 取り扱いは {SENT_PATH} をご覧ください。'
SENTENCE = f'今なら無料でお試しいただけます。{SENT_CLAIM}'
SENTINELS = (SENT_FOOTER, SENT_CONTACT, SENT_PATH, SENT_CLAIM, SENT_SPAN)


def sentence(text, iid, section='footer', section_text=FOOTER):
    return {'id': f'{section}/{iid}', 'kind': 'sentence', 'text': text, 'section': section, 'section_text': section_text,
            'marks': {'proof': False, 'sample': False}, 'interactive': False, 'sources': []}


def page(*sentences):
    return {'schema': 1, 'scope': 'page-demo', 'mode': 'page', 'items': list(sentences)}


def ledger_text(repo):
    return layer_paths.path(repo, 'judgments').read_text(encoding='utf-8')


def judged_page():
    claim = item(f'14日間は無料で試せます {SENT_CLAIM}', 'c-1', [source(f'無料の試用期間は 14 日間です。{SENT_SPAN} {SENT_CLAIM}', 'docs/trial.md#terms')])
    return page(sentence(SENTENCE, 's-1'), sentence(FOOTER, 's-2'), claim)


def strings_in(value):
    """Every string inside a JSON-like value."""
    if isinstance(value, str):
        yield value
    elif isinstance(value, dict):
        for v in value.values():
            yield from strings_in(v)
    elif isinstance(value, list):
        for v in value:
            yield from strings_in(v)


def recording(seen, scores=None, default=0.1):
    """A transport double that keeps everything the judge was sent: each row's text and its whole context (section text, source span)."""
    policy = jl.load_policy()
    scores = scores or {}

    def respond(payload, key, timeout):
        answers = {}
        for q in payload['questions']:
            row = payload['state']['items'][q]
            seen.extend(strings_in([row['text'], row['context']]))    # the ids and the kind are kept on purpose
            answers[q] = {'type': 'noul', 'noul': scores.get(row['kind'], default)}
        return {'model': policy['model'], 'usage': {'input_tokens': 100, 'output_tokens': 1}, 'answers': answers}
    return respond


def assert_no_page_text(raw, seen):
    sent = [t for t in seen if len(t) >= 8 and t not in {'page-dropped-condition', 'page-absolute-wording', 'page-unmarked-sample'}]
    assert any(SENT_SPAN in t for t in sent) and any(SENT_FOOTER in t for t in sent), 'the judge was not sent the page text this test is about'
    for text in (*SENTINELS, *sent):
        assert text not in raw, f'the ledger holds text the judge was sent: {text[:60]!r}'


def test_a_ledger_written_from_a_page_holds_none_of_its_text(repo, tmp_path):
    seen = []
    r = run(repo, tmp_path, judged_page(), transport=recording(seen))
    assert r['exit_code'] == 0, r
    raw = ledger_text(repo)
    assert len(json.loads(raw)['rows']) >= 6
    assert_no_page_text(raw, seen)


def test_a_recorded_verdict_is_reused_from_the_hashes_alone(repo, tmp_path):
    run(repo, tmp_path, judged_page(), transport=stub(scores={'page-dropped-condition': 0.9}))
    again = run(repo, tmp_path, judged_page(), transport=lambda *a: pytest.fail('a judged sentence was asked again'))
    assert again['exit_code'] == 0 and again['budget']['pending'] == 0 and again['budget']['cached'] > 0
    assert any(f['code'] == 'page-dropped-condition' for f in again['flags']), 'the recorded score still flags'


def old_ledger_with_text(repo, cs):
    """A ledger as the previous version wrote it: every row carries its full input (text and context)."""
    pol = jl.load_policy()
    cfg = cj.policy()
    rows = [{'candidate': c, 'score': 0.9 if c['input']['kind'] == 'page-dropped-condition' else 0.1}
            for c, _ in cj.plan(cs['items'], cs['scope'], jl, pol, cfg)[0]]
    ledger = {'schema_version': jl.CURRENT_SCHEME, 'policy': pol, 'rows': rows, 'holdout': {'source': 'unmeasured'}}
    jl.validate_ledger(ledger, pol)
    path = layer_paths.path(repo, 'judgments')
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(ledger, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    return ledger


def test_an_older_ledger_that_holds_text_is_read_and_its_text_goes_at_the_next_write_without_losing_a_verdict(repo, tmp_path):
    first = judged_page()
    old = old_ledger_with_text(repo, first)
    assert SENT_FOOTER in ledger_text(repo), 'the fixture is an older ledger that holds text'
    scores_before = {r['candidate']['judgment_hash']: r['score'] for r in old['rows']}
    # The page gains a sentence: the run asks only that one, and the write that follows drops the text of the old rows too.
    extra = 'お申し込みは 5 分で終わります。'
    grown = {**first, 'items': [*first['items'], sentence(extra, 's-3')]}
    calls, seen = [], []
    inner = recording(seen)

    def transport(payload, key, timeout):
        calls.extend(row['text'] for row in payload['state']['items'].values())
        return inner(payload, key, timeout)

    r = run(repo, tmp_path, grown, transport=transport)
    assert r['exit_code'] == 0 and set(calls) == {extra}, calls
    raw = ledger_text(repo)
    for text in (*SENTINELS, FOOTER, SENTENCE, extra):
        assert text not in raw, f'text survived the migration: {text[:60]!r}'
    after = json.loads(raw)
    assert {r['candidate']['judgment_hash']: r['score'] for r in after['rows']}.items() >= scores_before.items(), 'a verdict was lost'
    assert 'refresh' in after and not any(t in json.dumps(after['refresh']) for t in SENTINELS), 'the transition evidence keeps no text either'


def redacted_rows(repo):
    return json.loads(ledger_text(repo))['rows']


def test_a_redacted_row_is_still_checked_against_the_policy_it_was_recorded_under(repo, tmp_path):
    run(repo, tmp_path, judged_page(), transport=stub())
    pol = jl.load_policy()
    ledger = json.loads(ledger_text(repo))
    jl.validate_ledger(ledger, pol)
    for field, value in (('span_hash', '0' * 64), ('theta', 0.123), ('prompt_digest', '1' * 64), ('id', 'page-dropped-condition:other/x')):
        bad = copy.deepcopy(ledger)
        bad['rows'][0]['candidate'][field] = value
        with pytest.raises(ValueError):
            jl.validate_ledger(bad, pol)
    bad = copy.deepcopy(ledger)
    bad['rows'][0]['candidate']['input']['text'] = 'text slipped back'    # text slipped back into a redacted row is refused, not carried
    with pytest.raises(ValueError):
        jl.validate_ledger(bad, pol)


def test_the_written_ledger_is_one_the_recorder_still_accepts_for_the_next_refresh(repo, tmp_path):
    run(repo, tmp_path, judged_page(), transport=stub())
    run(repo, tmp_path, page(sentence('もう一つ別の文です。', 's-9')), transport=stub())
    jl.validate_ledger(json.loads(ledger_text(repo)), jl.load_policy())
