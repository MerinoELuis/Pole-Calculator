# Open questions and resolved regressions

## 1.8.337 — Job file

An unassigned Make Ready direction could block AutoMR even when a manual fiber route covered the same direction, installation and fiber at that pole. The Fiber Assignment regression covers a manual route to an Unknown endpoint and a different installation. An unnamed endpoint still needs an explicit destination to identify the external pole.

The compiled writer and the browser were checked with a temporary job and a file handle backed by disk. Live O-Calc and IKE application checks remain pending.

## Calculator fixes in development — 1.8.321 audit

The following observations used disposable browser contexts, in-memory file handles and synthetic jobs. No live IKE or O-Calc write was attempted. The table preserves the original failures. Calculator regressions are covered by the import, attachment, AutoMR, Excel Review and browser tests. Shared UI cases were exercised with INTEC.

| Trigger | Observed behavior and expected safeguard | Module and follow-up checks |
|---|---|---|
| Update Data on a loaded job with a workbook containing only Notes | The error left the old cards visible but Save serialized zero poles. A failed import must preserve the original model, review and destination. | `js/import/excel-import.js`, `js/ui/app.js`. Repeat for raw import and failures during merge. |
| Load A, select invalid JSON B, then Save. Also load valid B and undo the load. | Both paths wrote A to the simulated B handle. Keep the destination consistent with the active job. | `js/core/persistence.js`, `js/core/history.js`. Check persisted handles and redo. |
| Edit Proposed HOA from 22 ft to 21 ft and press Ctrl+S before blur | Save wrote 22 ft. An edit made while a delayed write was pending also lost its dirty indicator. A completed save must reflect the committed revision. | `js/ui/app.js`, `js/core/persistence.js`. Test focus, pending writes and downloads. |
| Edit Job Name with focus retained, then Ctrl+Z | The loaded job was undone while draft text remained. Check local text undo before applying job history. | `js/ui/app.js`. Verify text inputs and MR editors. |
| Load an unrelated JSON with empty array values for poles and spans | The loader accepted it as a blank job. Validate state structure while preserving compatible legacy saves. | `js/import/excel-import.js`. Check saved-state and plugin formats separately. |
| Import a basic CSV with an Id and Sequence column | The CSV sheet name matched no raw sheet. Decide which single-sheet imports to support and test quoted cells. | `js/import/excel-import.js`, `js/import/import-normalizers.js`. |
| Update a job with a workbook sharing no pole IDs | Both sets of poles were combined. Check whether a preview should require acknowledgement for zero overlap while retaining partial updates. | `js/import/update-data-reconciler.js`. Test renames and aliases. |
| Profile token between underscores with no other evidence | A filename with an isolated Unitil token selected Unitil but the same token between underscores selected INTEC. Confirm filename boundaries for all profiles. | `js/core/project-config.js`. Test ambiguous evidence before changing detection. |
| External link P10 with P1 present and P10 absent | Excel Review asked for a reciprocal span from P1. External links should not resolve by a substring alone. | `js/import/excel-review.js` resolvePole. Check canonical aliases and linked Collection IDs. |
| INTEC mixed installation with proposed Cable One and only Cox messenger at both ends, or vice versa | The resolver chose Overlash across providers through the CATV token. Verify approved company aliases and preserve ambiguous matches for review. | `js/domain/clearance-rules.js` resolveAttachment. Test exact company, generic category and multiple wires. |
| INTEC New east and west attachments sharing a 20 ft HOA with an explicit west Span Id in Excel | East first produced direction and MS mismatches. Reversing side order cleared both. A unique route should give the same comparison in either order. | `js/import/excel-final-checks.js`. Retest combined rows, Overlash and shared heights. |
| Edit HOA after review or undo import back to an empty job | Review showed old findings until rerun. Undo left two review cards with zero poles. Invalidate old results and clear them when the source is absent. | `js/core/history.js`, `js/ui/app.js`. Verify badges, Ignore and Restore. |
| INTEC PCO with fiber and retained HOA and MS | The Excel Review exclusion works. AutoMR v3 still emitted 240 and 204 inches for a stored 20 ft and 17 ft pair. The local AsisMR parser accepted them. Preserve fiber and notes while avoiding aerial heights on PCO. | `js/export/auto-mr-export.js`. Verify missing-field handling in the receiving extension and in a disposable IKE job. |
| Midspans record with Spans but no source Pole | The plan reported source records without an assignment or rejection reason. Account for each invalid source span. | `js/import/midspan-json-import.js`. Test mixed valid and malformed rows. |
| Excel Review with 200 Collection rows, two spans and one MR row | Rebuilding Collection entries per pole took a median 1795 ms. A temporary per-run cache reduced it to 28 ms with identical results except reviewedAt. | `js/import/excel-review.js`. Check dense jobs, aliases, duplicates and isolation between runs before adoption. |

### Verification in development

- The browser suite exercises rollback, focused Save, delayed writes, per-job history, native text undo, updates without common IDs, CSV import, review refresh, warning counts and a failed solver run. An invalid XLSX followed by a valid update was also checked in Chrome.
- A synthetic 200-pole review with 398 spans and 796 wires took a median 58 ms versus 11,104 ms using the previous review module. The sparse case took 6 ms versus 2,024 ms. These are three-run local medians of the review call alone. Per-pole and workbook findings matched on the benchmark inputs.
- AsisMR readiness describes required attachment and notes fields. The receiving UI may still request HOA on PCO. The calculator cannot verify which records were applied or remove old heights in IKE. A disposable end-to-end IKE check remains open.

### Open — consumer compatibility

The inspected local AutoExisting source models loadings without the optional insulator properties. The inspected local AutoProposed validator limits the project list to INTEC while the calculator also offers eligible Olsson exports. Verify the targeted plugin builds before relying on either feature. These observations concern source snapshots only.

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

## Resolved — APS anchor note scope

The note was generated in Olsson OPPD and MetroNet although it names the INTEC utility. The user confirmed INTEC only. Covered by tests/mr-logic.test.js.

## Open — AutoMR plugin consumer

The calculator exports INTEC `AutoMR` version 3. The separate AsisMR reader at revision `0a2038c` accepted a synthetic export and joined notes to attachments by ID. It flagged entries with missing size, type or notes, including a note-only UG pole. An accepted export can therefore include records that the batch will skip. Application to IKE and handling of existing fields remain unverified.

## Resolved / guard against recurrence

| Symptom | Cause or safeguard | Reference |
|---|---|---|
| Cannot collapse manually opened PASS rows | Allow collapse without active issues; clear all open rows | tests/e2e/excel-review.spec.js |
| View jumps during HOA / MS or Comm Moves | Replacing cards loses offscreen height estimates; preserve control and viewport, guard nested change on Enter | c6d710d · tests/pole-viewport.test.js |
| APS anchor note on PCO | Check resolved pole mode before generating note | 44622dd · tests/mr-logic.test.js |
| APS note for a communications anchor | Require ownership and violation on the same anchor | bd53d6c · tests/mr-logic.test.js |
| 95 mph rejected for modern pole | Choose the 250C bucket by positive entered wind, not year alone | 53bd19d · tests/autoexisting-export.test.js |

For new entries: status, profile, minimal anonymized trigger, expected vs observed, confirmed cause or open question, affected module, fix reference and remaining verification. Do not present hypotheses as confirmed causes.
