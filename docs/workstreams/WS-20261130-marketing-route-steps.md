---
schema_version: 2
id: WS-20261130-marketing-route-steps
status: active
priority: low
due: none
created_at: 2026-11-30
updated_at: 2026-11-30
branch: ""
pr: ""
human_boundary_confirmed_at: 2026-11-30
next_human_gate: 正典の決定（skill を guide に合わせるか、guide を skill に合わせるか）と、skill の変更を own-skill-commonize で入れるかの判断
related_specs: []
related_guides: []
---

# own-marketing-route の手順を core の案内と突き合わせ、正典を決める

## Goal

## Success Criteria

## Authorization Envelope

- Approved scope: own-marketing-route（この skill repo）の手順と、marketing-automation-core の consumer-adoption-menu の案内が食い違う箇所を洗い、どちらを正典にするかを決めて揃える。2026-11-29 の triage は『skill の 4 段は古く、guide の 3 段に合わせる』と書いたが、現行の guide 本文に 3 段の記述は見つからなかった。前提を確かめ直すところから始める。
- Autonomous actions allowed: core の consumer-adoption-menu.md と adoption-menu.json、own-marketing-route の SKILL.md を読み、手順の段・順序・参照先の違いを表にして WS に書く。core の checkout は書き換えず、読むだけにする（必要なら worktree で読む）。
- Confirm first: skill 本文の変更（own-skill-commonize の手順で行う）、core repo への書き込みや issue 起票、skill の symlink 変更、この repo の既存の未コミット差分（docs/00_index.md の unfinished-work-parking など）への操作。
- Merge policy: CD (default) — a PR whose recorded quality gates are green merges autonomously
- Cost or usage ceiling:
- Out of scope:

## Human Gates

- Start gate: confirmed on 2026-11-30
- Next gate: 正典の決定（skill を guide に合わせるか、guide を skill に合わせるか）と、skill の変更を own-skill-commonize で入れるかの判断
  <!-- a named human checkpoint, or `none-workstream-complete` when nothing gates completion -->
- Stop conditions:

## Issue Queue

| Issue               | Status  | Depends on | Outcome            |
| ------------------- | ------- | ---------- | ------------------ |
| ISSUE-01-align-route-to-guide | pending | none       | align route to guide |

### ISSUE-01-align-route-to-guide

- status: pending
- depends_on: []
- runnability: ready
  <!-- `ready`, or `gated on <the human decision / missing input>` — executors treat a missing value as gated and stop -->
- guide_impact: none
- related_guides: []
- guide_impact_reason: "skill と WS だけを扱う。core の guide は変えない（core 側の問題なら core に伝える）。"

#### Goal

#### Acceptance

- verify: human-review — オーナーが差分表を読み、どちらを正典にするかを決める。agent は決めない。
  <!-- `machine — <command and expected result>`, or `human-review — <who reviews what>` -->

#### Current Status

#### Next Actions

## Split Issues

Issue files in docs/issues/ that declare `workstream: <this id>`. Generated from their front matter
(create_issue.py, docs_hygiene.py --fix); do not edit between the markers.

<!-- own-doc-update:generated split-issues begin -->
<!-- own-doc-update:generated split-issues end -->

## Decisions

Record only decisions that are difficult to reverse or surprising without context.

## Completion

- [ ] Every issue meets its acceptance criteria
- [ ] Every issue records guide impact as required or none
- [ ] Required guides describe current implemented behavior
- [ ] Specs reflect any changed direction or requirements
- [ ] Next human gate reached or the workstream intentionally stopped
- [ ] 00_index.md updated
- [ ] Workstream archived when complete
