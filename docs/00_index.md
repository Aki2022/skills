---
updated_at: 2026-12-05
current_focus: []
---

# 00 Index

## Read Policy

Read this file first. Do not scan all docs unless needed. Read the active workstream or issue, then only related specs and guides.

## Current Focus


## Active Workstreams

<!-- own-doc-update:generated active-workstreams begin -->
- [WS-20261130-marketing-route-steps](workstreams/WS-20261130-marketing-route-steps.md) — own-marketing-route の手順を core の案内と突き合わせ、正典を決める · low · due none
<!-- own-doc-update:generated active-workstreams end -->


## Specs

- [third-party-skill-mirror-update](specs/third-party-skill-mirror-update.md) — 第三者 skill を plugin の導入版から正典へ同期し、全 AI で共有する方針
- [pptx-content-eval-loop](specs/pptx-content-eval-loop.md) — own-pptx-build の段階別コンテンツ評価における承認・評価者・対象・合格条件の方針
- [unfinished-work-parking](specs/unfinished-work-parking.md) — 【draft】未完成の作業の残し方と、移植・継続・削除の処分基準。作り忘れの検出は closeout の警告


## ADRs

- [ADR-20260921-separate-historical-analysis-from-response-status](adrs/ADR-20260921-separate-historical-analysis-from-response-status.md) — 履歴の候補索引と正式statusを分離
- [ADR-20261104-skill-test-deps-and-wiring-shelf-rule](adrs/ADR-20261104-skill-test-deps-and-wiring-shelf-rule.md) — skill のテスト依存の宣言方式と、配線の棚判定・CLI 報告の分離
- [ADR-20261212-jev-advisory-until-precision-proven](adrs/ADR-20261212-jev-advisory-until-precision-proven.md) — Jev の段は、種類ごとに人のラベルで precision 0.8 以上と測れるまで止めない参考にする
- [ADR-20261212-jev-usage-monthly-cap-machine-ledger](adrs/ADR-20261212-jev-usage-monthly-cap-machine-ledger.md) — Jev 使用量の上限を暦月（UTC）単位にし、台帳を machine 専用の置き場へ

## Active Issues

<!-- own-doc-update:generated active-issues begin -->
<!-- own-doc-update:generated active-issues end -->



## Guides

（スキルの現行挙動は各 skill の SKILL.md / references が正典であり、docs/guides は使わない）

- [GUIDE-skill-usage-metrics](guides/GUIDE-skill-usage-metrics.md) — Codex/Claude の明示 skill 使用量を集計する手順

## Archive Policy

Completed workstreams and issues are stored in their respective archive directories. Archive files are historical context, not current truth.
