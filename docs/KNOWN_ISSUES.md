# Open questions and resolved regressions

## Open — APS anchor note scope

`generateAnchorGroundlineViolationMR` in js/rules/mr-logic.js checks resolution and power ownership, not the project directly. Do not assume that all other profiles suppress the note. Before changing behavior confirm the desired project scope and trace project-specific callers. This is not a confirmed non-INTEC incident.

## Resolved / guard against recurrence

| Symptom | Cause or safeguard | Reference |
|---|---|---|
| View jumps during HOA / MS or Comm Moves | Replacing cards loses offscreen height estimates; preserve control and viewport, guard nested change on Enter | c6d710d · tests/pole-viewport.test.js |
| APS anchor note on PCO | Check resolved pole mode before generating note | 44622dd · tests/mr-logic.test.js |
| APS note for a communications anchor | Require ownership and violation on the same anchor | bd53d6c · tests/mr-logic.test.js |
| 95 mph rejected for modern pole | Choose the 250C bucket by positive entered wind, not year alone | 53bd19d · tests/autoexisting-export.test.js |

For new entries: status, profile, minimal anonymized trigger, expected vs observed, confirmed cause or open question, affected module, fix reference and remaining verification. Do not present hypotheses as confirmed causes.
