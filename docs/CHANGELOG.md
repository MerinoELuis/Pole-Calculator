# Change history

## Unreleased — Attachment Type

Separate Position from New/Overlash settings, resolve existing cables per physical span and generate independent attachment instructions. Legacy Overlash settings migrate on load.

Curated starting point; use Git for the complete history. One entry per user-visible change with profile, impact, compatibility and verification. No job data.

## Unreleased — Excel Review collapse

- Collapse closes every open pole, including manually opened PASS rows and ignored findings, even when no active issues remain. Expand still targets active findings.

## Unreleased — INTEC Fiber Assignment

- The tab between Pole Type Check and PLA Existing is named `Fiber Assignment`; its existing proposal action is named `Export PLA Proposed`. The list is limited to Excel Collection poles, natural-sorted, and omits Unknown endpoints. Group assignment creates one route per actual span at each selected pole. Added eligible-pole Invert Selection, a bulk New/Overlash action, and an Apply Global Diameters button so diameter edits are committed explicitly. Removed the group-add panel for outside-Collection routes while preserving saved PXX assignments. Messenger size is per pole. `Export MR` AutoMR v3 includes direction-aware fiber attachment text, global diameter maps, and the generated MR text for every Collection pole, without changing AutoProposed. The external Make Ready plugin must support v3.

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
