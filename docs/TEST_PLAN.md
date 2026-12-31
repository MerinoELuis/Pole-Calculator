# Test Plan

This document defines regression coverage for the current behavior. Dependency-free Node tests cover domain rules, the best-available Auto Calculate solver, compact export, fixtures, schema contracts, UI helper modules, runtime ordering, the floating calculator, Excel Review, Update Data merging, canonical pole identities, and equipment actions. Playwright covers browser startup, view navigation, theme state, synthetic saved-job Load, and browser-download Save fallback. Real Excel import/update and plugin application still require representative workbook/plugin validation.

Use Node 18 or later for dependency-free tests and Node 20 or later for the locked Playwright browser suite. The browser regressions cover transactional Load and Update Data, focused inputs, delayed Save, per-job undo, quoted CSV, solver failure and Excel Review refresh and counters.

The 200-pole Excel Review regression limits Collection reads per pole instead of using machine-specific timing thresholds. For local benchmarks compare three review runs with identical state, checking per-pole results and workbook issues separately from timestamps and summary metadata.

## Run the complete suite

```powershell
npm test
```

The command:

1. Runs `node --check` for every file under `js/`.
2. Parses `package.json`, schemas, fixtures, and golden JSON files.
3. Runs every `tests/**/*.test.js` regression test.
4. Returns a non-zero exit code when any check fails.

For syntax and JSON checks without regression tests:

```powershell
npm run test:syntax
```

For browser smoke tests (install Chromium once with `npx playwright install chromium`):

```powershell
npm run test:e2e
```

For repeatable large-job local recalculation checks, run an 80-pole and a 200-pole synthetic chain:

```powershell
npm run test:perf
```

For a private real-job Excel Review check, run the local-only Playwright harness with a supplied workbook and matching saved calculator JSON:

```powershell
npm run test:job-local -- "<path-to-workbook.xlsx>" "<path-to-Pole_Calculator.json>"
```

The harness imports each source in a separate disposable browser context, checks imported/reviewed row counts, compares Collection pole identities in memory, measures Ignore/Restore interactions, and writes only aggregate results (counts, check codes, timings) under `%LOCALAPPDATA%/PoleCalculator/LocalJobTests`. Both input paths and the output directory must stay outside the Git repository. It never copies job inputs or calculator state into the repository and does not include pole IDs or review message text in its report.

To additionally capture a private, unapproved calculator candidate from the raw workbook, run `node tests/local-job-review-check.js --excel "<workbook.xlsx>" --calculator "<Pole_Calculator.json>" --capture-candidate`. The candidate may contain customer data; inspect it locally before treating it as an expected result. It is written only to the external local test directory, never to Git.

After reviewing a local report, use `--baseline "<review-run.json>"` with the same Node command to check subsequent aggregate Review summaries against it. Timings are measured but not compared as exact values. Baselines must also remain outside the repository.

Node is optional development tooling only. It is not a runtime requirement and does not add a GitHub Pages build step.

## Verification Levels

1. Syntax: every file in `js/` passes `node --check`.
2. Contract: schemas, fixtures, and expected JSON obey documented field restrictions.
3. State tests: domain modules load with a controlled `window` and call calculations/exporters directly.
4. Solver tests: TOP/LOW candidate generation, ranking, partial retention, and source locking are checked independently.
5. UI module tests: DOM identities, table-column removal, per-pole colors, and refresh order are verified without a browser framework.
6. Browser smoke tests: view navigation, theme, synthetic saved-job Load, and Save fallback through the real UI; add other flows as stable fixtures become available.
7. Synthetic profile matrix: exercise profile switching/defaults and rules without customer data. Excel structure/import edge cases remain supplemental fixtures when sanitized workbooks become available.

Recent UI/domain extractions retain their contracts through dedicated source-level tests: `ExcelReviewRenderer` preserves escaping and empty-review state, `PoleNavigation` preserves hidden/unknown-pole selection, `PoleInsetCalculationModule` retains selected physical-span behavior, and `AppStoreIdentity` retains canonical identity/key formats. Excel Review wire-policy checks are exercised independently and through the complete review regression suite.

## Automated Files

The runner discovers every file ending in `.test.js`. Important groups include:

- `auto-calculate-solver.test.js`
- `auto-calculate-solver-integration.test.js`
- `excel-review.test.js`
- `excel-review-renderer.test.js`
- `excel-review-wire-checks.test.js`
- `update-merge.test.js`
- `pole-identity.test.js`
- `pole-navigation.test.js`
- `equipment-actions.test.js`
- `power-wire-movement.test.js`
- `compact-autoproposed.test.js`
- `compact-autoproposed-blocked-poles.test.js`
- `compact-autoproposed-golden.test.js`
- `auto-mr-export.test.js`
- `fiber-tab.test.js` (natural all-pole order, one/many per-pole assignment, preserved rows, global sizes, and UG filtering with PCO kept)
- `schema-contract.test.js`
- `store-identity.test.js`
- `floating-calculator-input.test.js`
- `floating-calculator-ui.test.js`
- `ui-dom-contract.test.js`
- `ui-comm-table.test.js`
- `ui-span-colors.test.js`
- `ui-runtime.test.js`
- `index-runtime-order.test.js`

## Synthetic data policy

No customer workbook is required for the baseline suite. The saved-job browser test wraps `tests/fixtures/compact-normal-state.json` as a synthetic calculator save. Project-profile defaults and isolation are covered by `tests/project-config.test.js`; domain tests construct synthetic poles/spans and include profile-specific cases. Do not fabricate Excel worksheet layouts as if they were verified against customer templates. Add sanitized workbook fixtures only after the actual sheet/header shape is available.

Exact input and expected-output data belong in `tests/fixtures/` and `tests/expected/`.

## Required Calculation Cases

### Heights

| Input | Expected |
| --- | --- |
| `20` | `20'` |
| `20'` | `20'` |
| `20'6"` | `20'6"` |
| `20.5` | `20'6"` |
| invalid text | rejected/blank derived value |

### Existing Comm Midspan

1. No endpoint movement: calculated midspan equals imported midspan.
2. Local pole lowers 12 inches: midspan lowers 6 inches.
3. Remote pole raises 12 inches: local displayed midspan rises 6 inches.
4. Both endpoint movements are applied once.
5. Same owner on two spans: only the physical matching span affects the row.
6. Same owner with two Wire IDs: exact Wire ID wins remote matching.
7. REF row without a measured value on either direction: calculated midspan and Other Pole HOA remain blank.
8. MidAm reciprocal REF row uses the measured midspan from the same physical pole pair and its own cable movements; a neighboring span never supplies the baseline.
9. Other with its own midspan calculates normally.
10. Match Cables pairs only exact-compatible cable types; one-sided Midspans rank against opposite-end Existing HOA, equal-height/equal-movement ties are interchangeable, and only outcome-changing ambiguity blocks Midspan/clearance.
11. Manually paired rows apply only their confirmed opposite-end HOA movement; a remote cable cannot be assigned twice.
12. Manual cable matches survive Save/Load and Update Data reconciliation when the rows are matched again.

### Comm Flagging

1. Comm above Max Height on Pole.
2. Comm above Max Height at MS.
3. Comm below Environment minimum.
4. Different owners closer than Pole Comm-comm.
5. Same owner closer than Pole Bolt-bolt.
6. A same-owner Service Drop at zero or nonzero separation does not flag Bolt-bolt; a DG-only row still flags.
7. New bolt too close to a previous Existing HOA point.
8. Same-owner Service Drop at the exact same bolt is allowed.
9. Two comms on the same span closer than Midspan Comm-comm.
10. Similar comms on different spans are not compared for Comm-comm MS.
11. Reversed pole/midspan order produces crossing flagging.

### Proposed

1. Proposed above Max Height on Pole flags.
2. TOP COMM Proposed below Top Comm flags.
3. LOW COMM Proposed above Low Comm flags.
4. Proposed too close to an effective comm flags Comm-comm.
5. Proposed too close to an old attachment point flags Bolt-bolt.
6. Proposed can reuse an exact HOA only after that comm moves away.
7. Two Proposed attachments keep Bolt-bolt spacing.
8. Proposed MS references only the same physical pole pair.
9. A Service Drop at `16'` does not push a Proposed MS of `15'10"` to `16'4"`; a regular communication at `16'` still does.
10. INTEC low-power adjustment/reminder follows profile settings.
11. Metronet leaves low-power violation visible without the INTEC reminder.

### End Drop

1. Connected pole forward Proposed populates Next Pole Proposed.
2. Several Proposed rows: first non-additional row is used.
3. Connected terminal pole standalone Proposed is used.
4. No connected Proposed leaves Next Pole Proposed and End Drop blank.
5. Manual Next Pole Proposed remains local.

### Best-available Auto Calculate

1. The button is available in TOP COMM and LOW COMM when poles are loaded.
2. TOP COMM includes `Top Comm + Pole Comm-comm` as the ideal candidate.
3. Healthy TOP COMM tries the ideal direct candidate first; a TOP COMM arrangement with an existing Midspan violation tries Max Height first.
4. A direct SAFE TOP COMM result stops after one candidate without moving comms.
5. LOW COMM includes `Low Comm - Pole Comm-comm` as the ideal candidate.
6. Healthy TOP COMM with space above proposes at the ideal without moving comms.
7. When TOP COMM does not fit, the smallest permitted downward stack is evaluated.
8. When LOW COMM needs room, the smallest permitted upward stack is evaluated.
9. Different owners use Comm-comm spacing; same owners use Bolt-bolt.
10. User-entered HOA Change remains fixed.
11. User-entered Proposed remains fixed; AUTO Proposed may be replaced later.
12. Candidate heights include one-inch positions around the ideal and important boundaries.
13. `SAFE` outranks all partial arrangements.
14. `BEST_AVAILABLE` means pole rules pass while Midspan remains in violation.
15. Any pole-compliant result outranks a result where Midspan passes but the pole fails.
16. Within the same category, smaller pole/Midspan violation count and shortfall outrank movement cost.
17. After violations tie, fewer moved comm groups and fewer total inches win.
18. `CRITICAL` retains the best evaluated arrangement when no pole-compliant candidate exists.
19. A reciprocal span's Midspan issue affects the arrangement, but a remote endpoint's independent pole issue is scored on that endpoint.
20. Existing UG/PCO poles are skipped.
21. Non-SAFE INTEC results recommend UG/PCO review but never activate either option.
22. Every pole receives one initial evaluation; only affected poles with remaining violations or removable automatic movements are retried, with a three-attempt cap.
23. Streetlight Ground/Raise, Transformer Secure, Power Riser Raise/Secure, Re-sag, and Transfer remain user-controlled but active values participate in validation.
24. Midspan recovery stacks comms downward from the highest legal positions while reusing or clearing every existing bolt point.
25. P15 recovery retains Proposed at `20'10"` when the same residual Midspan issues remain, and P16 recovery uses `23'2"` while reducing the real debug case from three Midspan issues to one without adding a pole violation.
26. A pole-compliant result reached within the direct progressive candidates stops before the broad fallback height scan.
27. A stale automatic P17-style plan at `2'4"` is discarded before retry; recovery evaluates `20'4"` and the nearest legal `20'2"` rather than treating the old AUTO value as progressive.
28. With Proposed `20'2"`, P17 stacks at `19'2"`, `18'`, and `17'8"`; a zero-only propagated floor is never generated when no comm has a real Midspan minimum.
29. The latest Auto Calculate run exposes a Debug-only trace containing each evaluated candidate, its comm plan, analysis, ranking decision, stop reason, and selected plan.

### Make Ready Controls

1. Transfer to New Pole appears once per grouped comm and includes `with DG` when appropriate.
2. INTEC and Olsson OPPD Re-sag Service Drop raise the effective low drop midspan to its target (INTEC: the span's Environment Clearance; Olsson: `15'6"`) without overwriting the imported baseline; Metronet-family profiles keep the action unavailable.
3. Service Drop relocation text and compact movement payloads never include `with DG`/`DG`.
4. Transfer without HOA Change uses Existing HOA; multiple heights are ordered and joined correctly.
5. Adjacent UG relation reason/direction and riser precedence remain correct.
6. Multiple span-level UG selections use plus/minus controls beneath the UG action, share one editable Make Ready box with one directed line per span, retain each span's reason, refresh connected Make Ready blocks, and leave the selected pole aerial with ANC/Riser available; `ALL` restores full-pole UG.
7. Partial Update Data keeps omitted poles in Excel Review and Pole Type Check.
8. Active INTEC UG replaces normal MR with the six-line editable template.
9. MidAm Streetlight Ground remains mandatory and locked.
10. Transformer Secure and Power Riser Raise update effective Low Power when limiting; Power Riser Secure generates a drip-loop instruction independently.
11. Disabling optional equipment work restores imported baseline.
10. Update Data preserves equipment actions and refreshes baseline values.
11. INTEC and Metronet MidAm Streetlight Raise accept at most 12 inches above Attachment Height and generate their profile-specific MR wording.

## Compact AutoProposed Cases

1. Normal poles keep local movements and aerial proposals.
2. Normal-to-PCO remains aerial from the normal pole.
3. Normal-to-UG exports the connection as UG without aerial attachment fields.
4. PCO removes local movements/terminal/proposal fields while retaining geometry.
5. PCO local span is not converted to UG.
6. Fully UG removes local movements/terminal/proposal fields and retains geometry with `ug: true`.
7. UG takes priority over PCO.
8. Blocked pole with no remaining geometry is omitted.
9. UG/PCO replacement MR does not regain regular movement lines.
10. Normal fixture matches golden compact JSON exactly.
11. Fixtures obey integer-inch schema constraints.

## PLA Existing / AutoExisting Cases

1. INTEC tab order is Pole Type Check → Fiber Assignment → PLA Existing; both INTEC-specific tabs are disabled outside INTEC.
2. Fiber Assignment and PLA Existing tabs and panels are hidden outside INTEC; leaving one open resets the view to Calculator.
3. PLA Existing includes only Collection poles. Pole Type Check retains its prior columns; Year Installed and its warning appear only in PLA Existing.
4. A 2018+ year has the existing warning icon without changing Pole Type Check status.
5. A missing year selects no loading and can be entered per pole; export remains blocked while any Collection pole year is missing.
6. Pre-2018 uses 250C Grade C at 90 mph.
7. 2018+ uses one job-wide Loading Principal selector, default Medium, with Light applying to every 2018+ Collection pole.
8. Medium adds 250C and Grade C 250D at 30 mph / 0.25-inch ice; Light adds only 250C.
9. Check 95 and 100 mph select 250C <=100, 100.5 selects >100, and each retains the input. Reject blank or nonpositive speeds.
10. AutoExisting carries year and loading cases on each pole and travels in its own block, separate from AutoProposed.
11. Update Data preserves the job-wide principal loading and manually entered per-pole year/wind speed.

## Job file cases

Automated: `job-exports`, `job-file`, `job-autosave`, `job-versions` and `ocalc-runs` in tests/. By hand, in Chrome or Edge:

1. Save chooses the file; an edit then reaches it in about two seconds and the header returns to Saved.
2. Reload: Continue opens the job after one click.
3. Open the same file in two tabs and edit both: the second one asks which version to keep.
4. Run AutoProposed with the page open and return to it: the MS appear without any button, and one entered by hand stays until the next run.
5. Import another Excel: the former file does not change.

## INTEC Fiber Assignment / AutoMR

1. The selectable pole list contains only Excel Collection poles, in natural order; generated Unknown endpoints and poles outside Collection never appear.
2. Group-selecting one pole with two actual spans creates two rows at that pole with the correct endpoint-specific compass directions.
3. Applying a fiber type to selected poles preserves existing different fiber types and creates one route per actual physical span; it never assumes an unmodeled connection.
4. Messenger choice is stored per pole, while global diameter inputs appear only for messenger and fiber types currently used.
5. With job poles and no fiber plan, the assignment table lists every pole; `+` adds a route to that pole and the others stay listed. No poles means no table.
6. Same-type W/E rows preview and export as `6.6M 144CT Fiber (W/E)`; different types export as separate components, for example `6.6M 144CT Fiber (W) / 6.6M 24CT Fiber (E)`.
7. AutoMR version 3 includes per-pole messenger and fiber attachment text plus positive global used-type diameters; incomplete routes or diameters block export. Check optional aerial HOA and Midspan in inches and verify their absence for PCO and full UG.
8. Invert Selection toggles eligible poles only and never selects full-pole UG poles.
9. The global New/Overlash action updates current Collection routes, saves a default for new routes, preserves individual editing, and keeps messenger-only routes New.
10. Diameter edits are not saved until Apply Global Diameters; applying multiple diameters is one undoable change.
11. The external-destination group-add panel is absent, while existing saved PXX routes remain editable and included in AutoMR previews/exports.
12. AutoMR `makeReady` includes the exact generated MR text for every real Collection pole in natural order, including UG/PCO and poles without fiber; missing MR is an empty string. Generated Unknown and outside-Collection poles are omitted. Existing fiber `poles` and the requirement of at least one fiber remain unchanged.

## UI Runtime Cases

1. Every pole card receives stable `data-pole-id` and `data-component`.
2. Proposed/communication rows receive `data-span-id`.
3. Table headers/cells receive normalized `data-column`.
4. Other Pole HOA is found by stable key before label fallback.
5. Removing Other Pole HOA does not delete state/calculation fields.
6. Visible span colors restart at turquesa for each pole.
7. Hidden spans do not consume visible color positions.
8. Synthetic Proposed resolves to physical `sourceSpanId`.
9. Blank/REF Midspan uses the paired span color.
10. Refresh order is DOM contract, comm cleanup, optional re-annotation, then colors.
11. Only the unified UI runtime observes the workspace.
12. `index.html` loads the solver before `app.js`, the color module before runtime, and no superseded patch scripts.

## Import Cases

1. Flexible Low Power header matching.
2. Span links through title and Linked Collection ID.
3. Missing linked pole creates stable Unknown pole.
4. Bearing maps to correct direction.
5. Environment defaults to configured clearance.
6. Power wires do not become comm rows.
7. Owner comes from Span.Wire Owner.
8. Communication Drop marks Service Drop.
9. Anchor.Guys matches pole, owner, and exact attachment height for DG; a utility-owned DG may fall back to the only non-service communication at that HOA, while ambiguous same-height stacks remain manual.
10. INTEC Self-Supporting Fiber remains visible as POF.
11. Metronet markers select Metronet profile.
12. Metronet exposes WI and applies MidAm.
13. `UTILITY > MidAm` applies MidAm defaults.
14. MidAm measured Back Span responds to both endpoints even with different IDs.
15. INTEC Proposed MS stays blank without O-CALC; MidAm uses same-span comm MS or sag fallback.
16. Fore/Back records keep their own imported midspans.
17. Equipment imports supported Utility/Power rows and excludes communication risers.
18. Supported Equipment can lower Max Height on Pole.
19. INTEC Streetlight Ground selects the editable grounded bracket clearance (`12"` by default), while the ungrounded bracket uses its separate `40"` value and the drip loop keeps normal Power clearance.
20. Power HOA Change preserves imported attachment and Midspan values, adjusts Midspan by half of each matching endpoint movement on the exact physical span, and recalculates maximum pole/Midspan clearances.

## Persistence Cases

1. Save/AutoProposed names remove `EXCEL_` and trailing date.
2. Save/Load round trip preserves user-owned fields.
3. Reload/new Excel asks for a new Save destination.
4. Load always opens picker and uses prior handle only as a location hint.
5. Update Data preserves matching movements and manual Proposed rows.
6. Update Data removes stale duplicates and recalculates.
7. Empty replacement cells retain prior values only on matched entities.
8. Ctrl+Z restores the previous state-changing action.
9. Unsaved changes activate the browser leave warning.
10. AUTO source metadata survives normal state serialization and is replaced by later solver runs; user edits clear source markers.
11. Update Data keeps Environment (unless the workbook has a different one), one-span UG, OHG, Comm Moves off, POF, deleted Proposed spans and the manual Proposed mark.
12. A typed height that is negative or above 150' is not saved and stays marked as invalid.

## Excel Review Cases

Excel Review coverage continues to require Collection identity and populated Drivable Access in Mid Span for INTEC only, owner-matched Telco/CATV drop sizes and Telco bundle combinations for Century Link and MCI Metro (including full hierarchical catalog paths), Fore/Back relationships, Environment, Anchor completeness, INTEC wire rules, HOA-only workbooks, Proposed/final Midspan comparison, UG resolution, structured transfers, ignored findings, natural order, supplemental model instructions, and tab badge counts. Blank values and a missing Drivable Access in Mid Span column must produce per-pole HOA errors for INTEC; they must not create that error for Metronet/MidAm or Olsson OPPD.

## Browser Layout Smoke Tests

Verify at wide desktop, narrow desktop, and mobile widths:

- Configuration controls wrap without overlap.
- Proposed and comm tables remain horizontally scrollable.
- Horizontal table position survives checkbox changes.
- Span labels remain on one line.
- Other Pole HOA is not visible.
- Each pole begins visible colors at turquesa.
- Midspan colors match paired spans, including blank/REF.
- Auto Calculate follows the configured availability rules after import.
- UG/PCO is never selected automatically.
- Pole index, floating calculator, dialogs, and Excel Review remain usable.

## Definition of Done

A business-rule or architecture change is complete when:

1. Rules are updated in `BUSINESS_RULES.md` or `DECISIONS.md`.
2. Data fields are updated in `DATA_MODEL.md` when necessary.
3. Import/export contracts and schema are updated when payload changes.
4. Relevant fixtures/golden outputs are updated only for approved behavior.
5. `npm test` passes.
6. Save/Load round trip is not broken.
7. INTEC and Metronet behavior is checked separately when profile rules are involved.
8. A browser smoke test is completed for DOM, import, solver, or persistence changes.

## Automation Still Needed

The remaining highest-priority automation is browser-level testing for critical import/edit/Auto Calculate/save workflows using representative INTEC and Metronet workbooks. Future browser automation must not add a runtime build requirement to the GitHub Pages application.
