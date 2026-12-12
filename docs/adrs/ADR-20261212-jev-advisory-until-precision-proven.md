---
id: ADR-20261212-jev-advisory-until-precision-proven
status: accepted
scope: development
created_at: 2026-12-12
updated_at: 2026-12-12
source_workstreams: []
source_issues: []
related_specs: []
related_guides: []
supersedes: ""
superseded_by: ""
---

# Decision: The Jev stage only informs until a kind's precision is proven on a person-labelled answer key

## Context

The Jev stage of the staged review (mechanical → Jev → LLM judges) blocked ship on every open Jev finding. The first real run on a
full landing page returned 95 findings; measured against a person's reading, precision was 0.36 for `contradicted` and 0.25 for
`unsupported` and `overclaim`. Seven causes were named (questions asked per source instead of over their union, code files sent as
claim sources, `unsupported` and `overclaim` indistinguishable, offers asked about on every sentence, interactive labels asked
about, a repo source ignored once a URL did not resolve, and the θ margin). A gate that is wrong three times in four teaches people
to dismiss it.

## Decision

- Jev findings do not block. `claim_gate.mjs` exits 0 (`status: advisory`) for them and writes `jev-report.json`. Mechanical
  findings (number, quote, unresolved source) still block: they compare characters, not judgments, so they have no precision problem.
- A Jev run that did not happen (no key, service down, budget, partial) is an `advisory_not_run` receipt: ship is not blocked, and
  `outline_check`/ship print "Jev 未実行". It is never read as "Jev found nothing".
- Open Jev findings reach the LLM judges as a bounded list of unverified pointers ("places to look"), by `render` carrying a
  sha-matched `jev-report.json` into the pack and `brief` appending it to the build note. The list is capped by policy and the omitted
  count is stated.
- A kind blocks again only when listed in `execution-policy.json` `claim_gate.blocking_kinds` (empty by default) with a saved
  `claim_precision.py` output at `jev-precision/<kind>.json` that shows precision ≥ 0.8 and ≥ 20 positives, every pair labelled by a
  person (`labeled_by: person`), measured at the current model, θ, prompt and question design. The gate recomputes the counts rather
  than trusting the file's own summary. A listed kind without valid evidence is a config error (exit 2): never silently blocking,
  never silently passing. AI-labelled results are provisional and cannot promote. Page kinds have no measurement tool, so they cannot
  be promoted yet.
- Questions are redesigned (`question_design` 2): one support question per claim over the union of its sources, labelled by ref;
  `unsupported` and `overclaim` merged into `claim-unsupported-overclaim`; `contradicted` kept; code-like sources not sent to Jev;
  dropped-condition and absolute-wording asked only of offering/claiming sentences that are not interactive labels; an unresolved URL
  cleared when a co-cited repo source resolves the claim. Cause 6 (θ margin) is deliberately left alone.

## Consequences

- Judgment hashes change: the first run after this change re-asks every judgment, at the cost of one pass of Jev usage within the
  monthly cap. Retired kinds stay in the ledger vocabulary (so old ledgers remain valid) and their rows are dropped, never reused.
- Until a kind is promoted, Jev cannot stop a bad sentence; the LLM judges and the mechanical checks carry that weight, and the
  judges are told the pointers are unverified so they are not anchored on them.
- Promotion needs people-labelled data at scale (≥ 20 positives per kind); that labelling effort is the price of a blocking Jev.
- Decisions the owner may overturn: mechanical findings keep blocking; 0.8 / 20 as thresholds; evidence must be saved in the repo
  folder named by policy; a partial run counts as not-run, not as advisory-clean.
