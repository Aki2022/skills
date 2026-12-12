---
id: ADR-20261212-jev-usage-monthly-cap-machine-ledger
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

# Decision: Cap Jev/TypeSafe usage per calendar month; keep the usage ledger in per-machine state

## Context

The budget for Jev/TypeSafe judgments was a lifetime cumulative count in a ledger file tracked inside the skills repository. A
code constant and `execution-policy.json` disagreed on the number, and every run by any session dirtied the shared checkout with
uncommitted appends, which blocked fast-forwards. A lifetime cap also ends all use for good once reached, however long ago the
spending happened.

## Decision

- The cap is a count of attempted judgments (failures included) per calendar month, UTC. It is set once, in
  `own-design-author/references/execution-policy.json` (`jev_usage.max_judgments_per_month`); no code holds a number. Per-run
  ceilings (`--limit`, claim gate `max_judgments_per_run` / `max_input_tokens_per_run`) are unchanged.
- The check runs before any call: this month's attempts plus the run's selection must fit, else `budget-exceeded` (not run, exit 2).
- Each new ledger batch records a UTC timestamp (`at`). A batch without one (a legacy ledger) is reported as undated and never charged
  to a month; the lifetime total stays visible for information. A malformed `at` is refused rather than read as undated.
- The ledger lives outside any repository: `JEV_USAGE_LEDGER`, else `${XDG_STATE_HOME:-$HOME/.local/state}/own-design-author/jev-usage.json`,
  created on first use under the existing file lock. A path inside the skills tree is refused. `--usage-ledger` still overrides.
- The old in-tree ledger file is no longer written or read; it stays in history as a record only.

## Consequences

- The budget is per machine, not global: two machines each have their own month. The cap is a guard against runaway runs, not an
  invoice limit.
- UTC month boundaries differ from a local calendar by up to the zone offset; chosen for determinism over local convenience.
- Raising the cap is a one-line policy change that goes through review; no CLI flag can raise it.
