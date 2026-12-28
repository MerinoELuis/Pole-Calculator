# Open questions and resolved regressions

## Resolved — PCO attachment errors

Stored proposals caused false errors for empty PCO attachment fields.

## Resolved — Combined attachment MS

The pole Id could be mistaken for a missing Span Id. Combined directions now follow the pole-level MS priority with a matched cable fallback.

## Resolved — INTEC Overlash MS review

Excel Review reported a missing comparison on reciprocal rows with a calculated cable MS. Coverage includes shared heights and conflicting directions.

## Pole Index — delayed card layout

Selecting a distant pole could leave an earlier card visible. The local fix rechecks alignment after lazy rendering. Regression coverage simulates a layout shift and user interruption.

## Resolved — INTEC Low Comm under global Overlash

Global Overlash suppressed spacing on explicit New rows. The mixed installation regression is covered in attachment-resolution.test.js.

## Open — APS anchor note scope

`generateAnchorGroundlineViolationMR` in js/rules/mr-logic.js checks resolution and power ownership, not the project directly. Do not assume that all other profiles suppress the note. Before changing behavior confirm the desired project scope and trace project-specific callers. This is not a confirmed non-INTEC incident.

## Open — AutoMR plugin consumer

The calculator now defines and exports INTEC `AutoMR` version 3, including generated MR text for every Collection pole plus per-pole fiber attachments, routes, and global component diameters. The Make Ready plugin source is not part of this repository, so its ability to consume version 3 and apply the text/routes/diameters remains unverified. Do not treat a downloaded file as proof that the plugin has applied it.

## Resolved / guard against recurrence

| Symptom | Cause or safeguard | Reference |
|---|---|---|
| Cannot collapse manually opened PASS rows | Allow collapse without active issues; clear all open rows | tests/e2e/excel-review.spec.js |
| View jumps during HOA / MS or Comm Moves | Replacing cards loses offscreen height estimates; preserve control and viewport, guard nested change on Enter | c6d710d · tests/pole-viewport.test.js |
| APS anchor note on PCO | Check resolved pole mode before generating note | 44622dd · tests/mr-logic.test.js |
| APS note for a communications anchor | Require ownership and violation on the same anchor | bd53d6c · tests/mr-logic.test.js |
| 95 mph rejected for modern pole | Choose the 250C bucket by positive entered wind, not year alone | 53bd19d · tests/autoexisting-export.test.js |

For new entries: status, profile, minimal anonymized trigger, expected vs observed, confirmed cause or open question, affected module, fix reference and remaining verification. Do not present hypotheses as confirmed causes.
