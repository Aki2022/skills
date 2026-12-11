# Report format

How `own-website-audit` writes its report. The route gate (`own-deliverable-route/scripts/required_runs.mjs audit-report`) reads this form, so every line below is exact.

## Template

```markdown
# Website Audit Report

## Summary
- Target: <URL/files/pages>
- page_sha256: <sha256 of the audited html: shasum -a 256 index.html>
- Mode: <route | standalone>
- Site type: <LP/corporate/service/article/recruiting/form flow/unknown>
- Primary goal: <goal or assumption>
- Overall status: <Ready / Ready with fixes / Not ready>
- Top risks: <3-5 concise bullets>

## Findings
### [P0|P1|P2|P3] <short title>
- Id: <stable id within this report, e.g. F-1>
- Blocks-ship: <yes | no>
- Fix-in: <page | site-config | product | legal>
- Category: <Compliance / SEO / Accessibility / Technical Measurement; standalone also Marketing / Design UX>
- Rule: <the statute, platform rule or standard the finding rests on; the same wording on every re-audit>
- Quote: <the text at issue, verbatim; for a missing element, where it is required>
- Evidence: <specific page, element, screenshot, source file, or observed behavior>
- Impact: <first say whether the deliverable is silently wrong (looks fine, misleads a reader, a regulator or the measurement) or visibly broken; then why it matters>
- Recommendation: <specific fix>
- Verification: <how to confirm the fix>

## Positive Notes
- <Only concrete strengths that affect trust, conversion, accessibility, SEO, or reliability.>

## Assumptions and Review Needed
- <Missing context, legal-review items, policy uncertainty, or data that could not be verified.>

## Suggested Next Checks
- <Browser/device tests, Lighthouse, Search Console, Ads preview, GTM debug, legal review, etc.>
```

A caller that gates on the audit reads `page_sha256`, `Mode`, `Overall status`, and per finding the heading tag and `Id`, `Blocks-ship`, `Fix-in`, `Rule`, `Quote`, `Category`. A missing or unknown value stops the caller (not run): it is never read as a pass. Keep the heading tag bare (`[P2]`); put "continuing" or "deferred by owner" in the title or Evidence. A note inside the brackets is tolerated; an unreadable heading stops the caller. `Overall status: Not ready` needs at least one finding that blocks.

## Severity

Severity is the harm if **this deliverable ships as it is**. An issue whose fix lives outside the deliverable, and which the deliverable neither causes nor worsens, is P2 or P3.

- `P0` Launch/ad-blocking: likely ad disapproval, serious legal/privacy risk, measurement without consent or broken measurement, severe accessibility blocker, or site unavailable.
- `P1` High impact: materially hurts SEO indexability, trust, measurement accuracy, or core mobile accessibility.
- `P2` Medium impact: weakens clarity, performance, accessibility or maintainability but does not block launch.
- `P3` Low impact: polish, minor consistency, optional SEO enhancement, or future optimization.

P0 and P1 always say `Blocks-ship: yes`; a P0/P1 with `no` is a contradiction and stops the caller.

## Blocks-ship

- `yes`: shipping the deliverable as it is would break a rule it must meet (law, ad-platform policy, privacy and consent, an accessibility blocker), or leave it silently wrong (it looks fine but misleads a reader, a regulator or the measurement), or would be unavailable or unusable. Always `yes` for P0 and P1; `yes` for a P2 or P3 only when a cited rule makes the shipped deliverable non-compliant.
- `no`: the finding is true, but the deliverable's own text and behaviour are correct without the fix, or the fix lives outside it and the deliverable neither causes nor worsens it. Example: a product API returns more personal data than it needs, while the page's wording about it is correct: `Fix-in: product`, `Blocks-ship: no`.
- Test: could the owner ship this page tomorrow and be right? If yes, `no`. When two causes sit in one finding, split it so each part has one answer.

## Fix-in

Where the fix is made. One value per finding.

- `page`: the deliverable's own files (text, markup, images, its head tags). What its author edits.
- `site-config`: hosting or site settings outside the file: response headers and CSP, redirects, robots and sitemap, favicon and site-wide canonical rules, the analytics container, DNS.
- `product`: the application, API or data model behind the page.
- `legal`: needs a legal or compliance decision or document (policy, terms, operator notice, licence), made by the owner or counsel, not by an engineer.

## Modes

- **route** (called from `own-deliverable-route`; write `- Mode: route`): external rules only. Law and ad review (cite the statute or platform rule per finding in `Rule`), operator identity, privacy and terms, accessibility beyond the render-measure profile, SEO, measurement and consent, technical issues. `Category` is one of Compliance / SEO / Accessibility / Technical Measurement. Do **not** score marketing or comprehension, judge CTA wording or visual breakage, or judge overclaim against proof: those belong to the Jev stage and the LLM judges, and this audit has no access to the proof sources, so its overclaim calls would be guesses. Wording prohibited whatever the evidence says (absolute or "No.1" claims, guarantees) may still be flagged under Compliance, with the rule cited. Run once, on settled text. A re-run after a fix is given the previous report and the diff of the page: re-check the previous blocking findings, look for new ones only in the changed text, and copy `Rule` and `Quote` unchanged for a finding that continues.
- **standalone** (any other caller): the general audit in `SKILL.md`, including Marketing and Design UX. Write `Mode: standalone`; the route gate does not take it.
