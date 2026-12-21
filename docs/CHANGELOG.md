# Change history

Curated starting point; use Git for the complete history. One entry per user-visible change with profile, impact, compatibility and verification. No job data.

## 1.8.290 — INTEC Excel Review

- Reject Pin 7.5in on Secondary and Neutral as well as Primary. No other profile or saved data changes. Covered by tests/excel-review-wire-checks.test.js.

## 1.8.291 — Export destination

- AutoExisting and AutoProposed can write beside the saved calculator job after the user selects that folder once. Confirm before replacing a same-named export; preserve browser-download fallback where direct access is unsupported or fails.

## Unreleased — repository tooling

- Added project memory, profile and plugin references, module map, release version automation and review procedure. No application behavior or JSON schema change.
- Deferred by request: new example jobs and a permanent Playwright suite.

## 1.8.289 — c6d710d

- Calculator: hold the edited position during Comm Moves, HOA and MS refreshes. Prevent duplicate Enter commits. No saved job migration.

## Earlier milestones

- 44622dd and bd53d6c: APS anchor note ownership and PCO suppression.
- b3b0fa1: shared undo history, profile modules and Pages deployment gated by checks.
- 53bd19d: use entered wind speed to select the PLA Existing 250C case.
