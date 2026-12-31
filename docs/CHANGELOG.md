# Change history

## 1.8.338

- Keep Collection poles with an Unknown suffix eligible for fiber on their actual spans, including Back Spans.
- Export the span relation from the selected pole's perspective.

- AutoMR includes individual communication transfers and their effective heights for INTEC.

- The version history icon now sits beside Auto Proposed in Calculator.

## 1.8.337 — One JSON per job

- Fiber Assignment skips an unresolved Make Ready row when a manual route already covers the same pole, fiber, installation and direction.

- The job file `<job>_Pole_Calculator.json` now carries everything the plugins need: the AutoExisting, AutoProposed and AutoMR outputs and the O-Calc results. [Contract](integrations/JobFile.md).
- The page saves by itself about two seconds after the last change. Save chooses the file the first time and still forces a save. The header shows Saved, Saving or Not saved, and what is needed when it cannot save. Firefox and Safari have no automatic saving.
- If the file was saved somewhere else, saving pauses and the operator chooses which version to keep.
- Versions restores one of the last ten versions of the job kept in the browser. After a reload, Continue opens the last job of the tab again.
- O-Calc MS appear by themselves after AutoProposed runs. A value entered by hand stays until the next run on that pole. `Outdated` marks an MS when a height changed after its run.
- Export PLA Proposed, Export MR, Export AutoExisting and Update O-CALC MS were removed. In their place the page shows `Ready` or what is missing for each output.
- Former job files still open and are saved in the new format. A file from a newer version or from another program is refused.

## 1.8.336 — Fiber saved on UG poles

- Import Fiber Plan accepts routes on a full UG pole and toward it. The table shows them as `UG · not exported`, and they stay out of Export PLA Proposed and Export MR while the pole is UG. Removing UG brings them back without importing the plan again.
- A route toward a pole that is changed to UG no longer asks for another span.

## 1.8.335 — Fiber Assignment lists every pole

- Fiber Assignment shows the table with every pole of the job before a fiber plan is imported. A pole without fiber has blank columns and a + button to add its first route; a full UG pole has no button.

## 1.8.334 — Insulator Sides by line

- A shared Inline or Keep choice for an insulator type can be changed again from the line selector.

- Insulator Sides includes connected Deadend and Single Bolt poles in the line display. Group side edits preserve individual Inline and Keep selections.

- Insulator Sides groups connected poles along each physical line and lists junctions once. A side selection applies only to the matching insulators in that group.

- Insulator Sides places the set controls below the table, separate from the side selectors.

## 1.8.333 — Bolt spacing on reciprocal rows

- A pole's own checks (bolt-bolt, comm-comm and max comm height) now also report on a reciprocal comm row. Before, a moved bolt 2 inches from another existing bolt could show OK when its midspan came from the other end's measurement. Midspan violations still report once, on the measured row.

## 1.8.332 — Fiber Assignment

- Fiber Assignment displays pole IDs on one line and hides the MR Attachment preview.

- Fiber Assignment adds one + button per pole to the right of the individual remove actions. It opens an editable route with the span left for the operator to select.

## 1.8.331 — Span selector in Fiber Assignment

- The Span selector offers every aerial span of the pole, including one that ends at an Unknown point, and also appears on routes that go outside the job (for example P12). The direction follows the chosen span.
- The outside destination is remembered for Export MR and can be selected again. Importing the plan again does not duplicate the route.
- Selecting a span that the same fiber already uses on that pole shows a warning. Before, the edited route disappeared from the table.

## 1.8.330 — Transfer to AutoProposed

- AutoProposed export carries the moved DG in `dgTransfers`, with its owner, HOA and ANC number. The plugin must read it; until then the DG stays where it is.

## 1.8.329 — Transfer an existing DG to the new ANC

- INTEC: each DG in ANC / Guys has a `Transfer` button. It is enabled when the pole has a new ANC in the same direction and adds `Transfer <owners> DG to new comm ANC <distance> <direction>.` directly above the Attach line. AutoProposed does not receive this transfer yet. Covered by tests/guy-transfer.test.js.
- The plus and minus buttons of ANC and UG spans are centered.

## 1.8.328 — Height limits and Update Data choices

- A typed height that is negative or above 150' shows a warning, stays marked in red and keeps the previous value.
- Update Data keeps the chosen Environment when the workbook has none, one-span UG, OHG, Comm Moves turned off, POF, deleted Proposed spans and the manual Proposed mark.
- Every application script in index.html carries the release version, so browsers do not mix old and new files.

## 1.8.327 — APS anchor note only in INTEC

The `APS replacing the anchor due to it being set improperly.` note no longer appears in Olsson OPPD or MetroNet projects. INTEC is unchanged. Covered by tests/mr-logic.test.js.

## 1.8.326 — Several ANCs in AutoProposed

The AutoProposed export includes every additional ANC in `additionalAncs`, with its own distance, direction and DG HOA. Previously only the first ANC was exported. Requires the AutoProposed plugin that reads this field.

## 1.8.325 — INTEC Re-sag height

Re-sag Service Drop uses the Environment Clearance of the span in the Midspan, its checks and the MR, for example `ensure 9'6" at midspan` for Pedestrian. Same-owner drops with different targets get separate lines. Olsson OPPD keeps 15'6". Covered by tests/resag-environment.test.js.

## 1.8.324 — Audit follow-up

- Excel Review indexes each workbook once per run, refreshes after edits and clears stale findings on undo. The summary counts active findings, including warnings on poles with errors.
- INTEC checks physical spans on equal-height New attachments and requires a named CATV provider for automatic Overlash. AutoMR preserves PCO notes and fiber without aerial heights. Fiber Assignment previews incomplete AsisMR records.
- Load and Update Data protect the current job on failure. Load starts a separate history. Save commits the focused field and keeps later edits pending. Update Data asks before combining unrelated jobs. Auto Proposed restores the previous job on failure.
- Import accepts quoted Collection CSV, detects ambiguous headers and recognizes profile tokens separated by underscores. Midspans reports records without a source pole. Height fields accept decimal commas and feet/inch units.
- Import buttons support keyboard activation. Form controls have accessible names and action colors have stronger contrast.

## 1.8.323 — Update Data messenger

Update Data keeps the messenger size of each pole set by Import Fiber Plan or in Fiber Assignment. Covered by tests/update-merge.test.js.

## 1.8.322 — Update Data anchors

Update Data keeps every existing anchor and guy that the new workbook omits, including unedited ones and poles present only as a span endpoint. It also keeps additional proposed ANCs and the proposed ANC size. Matching anchors are still refreshed. Covered by tests/update-merge.test.js.

## 1.8.321 — Excel Review

Remove the INTEC Load Cases warning for poles installed in 2018 or later. Missing Year Installed still warns.

## 1.8.320 — Excel Review

Skip attachment comparisons for PCO poles.

## 1.8.319 — Existing insulator sides

INTEC `PLA Existing` adds Insulator Sides, one table with the sets of poles, their map and the side of each insulator type. Sets are proposed from the connected spans and can be edited: add, remove or join. Sides are exported in the same AutoExisting file as the loadings and are kept by Update Data. Requires the matching AutoExisting plugin; older plugins ignore the new fields. Other profiles are unchanged. Covered by tests/existing-insulators.test.js.

## 1.8.318 — INTEC Excel Review

Combined Make Ready attachments use the pole's Fore-first MS priority. The Fiber Assignment notice clarifies when Calculator uses global Overlash settings.

## 1.8.317 — Pole Index and Excel Review

INTEC Excel Review compares Overlash midspans with the matched cable, including calculated values on reciprocal rows.

The Pole Index is available only in Calculator and closes when switching to Fiber Assignment.

## 1.8.316 — INTEC MR Attachment and Pole Index

The Fiber Assignment preview and AutoMR attachment text now list Fore Span, Back Span, then Other from the current pole.

Calculator jumps now keep the selected pole aligned as nearby cards load.

## 1.8.315 — INTEC Low Comm

Explicit New spans now apply Low Comm spacing under a global Overlash setting. Adjusted Final MS displays the adjusted height alongside the original MS Proposed.

## Unreleased — Attachment Type

Overlash no longer displays or calculates End Drop or Next Pole Proposed, and no longer displays Adjusted Final MS because MS Proposed is the value used. Pole clearance recognizes the matching owner's existing attachment on the same physical span even if the remote cable needs review; unrelated attachments still require clearance. A Service Drop of the Proposed Owner no longer raises a pole clearance problem against Proposed.

Separate Position from New/Overlash settings, resolve existing cables per physical span and generate independent attachment instructions. Legacy Overlash settings migrate on load.

Curated starting point; use Git for the complete history. One entry per user-visible change with profile, impact, compatibility and verification. No job data.

## 1.8.314 — Unknown endpoints and parallel Overlash in Export PLA Proposed

- INTEC Export PLA Proposed includes fiber on spans that end at an Unknown point when both poles measured the same span, or when a pole stands between them; in that case each side exports only up to that pole. Mismatched or ambiguous measurements are not guessed. With two parallel messengers of the same owner, the cable chosen in Match Overlash cable sets the exported height. A notice lists the fiber routes that were left out. Saved jobs do not change. Covered by tests/compact-autoproposed.test.js.

## 1.8.313 — Strand without fiber in Export PLA Proposed

- INTEC Export PLA Proposed includes strands without fiber that have their own size, such as 10M, with their height, `strand` and `sizes.strand`. A span without its own Proposed height uses the one on the same pole. PCO and UG poles, and strands toward outside poles, stay out and do not block the export. A job with such a strand requires the AutoProposed plugin that supports `strand`; older versions reject the file. Other jobs export as before. Covered by tests/compact-autoproposed.test.js.

## 1.8.312 — Unitil profile

- New Unitil project with its own clearances, Low Comm Proposed for i3 Broadband, MR App wording in uppercase, extra Make Ready notes and separate Review Notes in Pole Actions. A workbook with Unitil Anchor owners or Ids selects it automatically. Repeated Ids such as `NT` stay separate poles. INTEC, MetroNet and Olsson OPPD keep their calculations, notes and import rules. Auto Proposed and Export MR are not available for Unitil. Covered by tests/unitil-project.test.js.

## 1.8.311 — Proposed height and Midspan in Export MR

- INTEC Export MR adds each fiber pole's Proposed height (`hoa`) and final Midspan (`midspan`) in inches, taken from the Fore Span and falling back to another aerial span. Poles without those values export as before. Used by AsisMR to fill Attachment Height and Proposed Mid Span in IKE Office. AutoProposed is unchanged. Covered by tests/auto-mr-export.test.js.

## 1.8.297 — ANC direction

- The ANC / Guys panel shows each existing anchor as a cardinal direction (N, NE, E, SE, S, SW, W, NW) selected from a list instead of an angle, in every profile. Saved jobs keep the imported bearing until a direction is chosen. Covered by tests/anchor-editing.test.js.

## Unreleased — Excel Review collapse

- Collapse closes every open pole, including manually opened PASS rows and ignored findings, even when no active issues remain. Expand still targets active findings.

## Unreleased — INTEC Fiber Assignment

- The tab between Pole Type Check and PLA Existing is named `Fiber Assignment`; its existing proposal action is named `Export PLA Proposed`. The list is limited to loaded job poles, natural-sorted, and omits Unknown endpoints. Group assignment creates one route per actual span at each selected pole, fills missing directions from the modeled spans, deduplicates identical routes, and marks same-direction fiber conflicts for review. New fiber requires a `6M` or `6.6M` messenger; Overlash adds fiber only and does not create a new messenger. The messenger catalog now includes `6M`, `6.6M`, `10M`, `12.5M`, `20M`, and `25M` with catalog-backed diameters. `Export MR` AutoMR v3 supports Overlash-only poles without a new messenger and includes direction-aware fiber attachment text, global diameter maps, and generated MR text, without changing AutoProposed. The external Make Ready plugin must support v3.
- Fiber Assignment shows the messenger selector only on New routes, and MR attachment text no longer adds a messenger to Overlash fiber on mixed poles. Fiber plans can carry global diameters and MST ports, and the import message warns when either is still missing. Pole cards show the full pole ID without clipping.
- Global diameters uses the same table style as the assignments below: a title for each group (messenger, fiber, MST ports), one column per value (double-click or Enter to edit, Escape to cancel) and a single Apply for the diameters and the MST port count. The port count is no longer saved until Apply, and `No change` keeps the count of each route.
- The Pole Index no longer has a search field, in any profile. The filter stays in Calculator. A search text saved in an older job is ignored, so it never hides poles.
- Choose poles, with its add and Apply to All Routes controls, is hidden in Fiber Assignment for now. Routes come from Import Fiber Plan and can still be edited or removed in the table. No saved data changes.
- The Pole Index is available in Fiber Assignment. There it lists every Collection pole, without status badges or filter, and goes to the pole's routes, or to its button in Choose poles when it has none, without leaving the tab.
- The MR attachment text names `MST` without its port count, for example `24CT Fiber (N) / MST (S)`. The count is still required on each route and exported in the route assignments.
- Strand without fiber: Import Fiber Plan accepts rows such as `10MM Strand`, and Fiber Assignment accepts `Messenger only` with any messenger size instead of asking for 6M or 6.6M. The size belongs to the route, so one pole can have 6.6M with fiber and a 10M strand, and the MR attachment names both. Since 1.8.313, Export PLA Proposed includes them.
- Import Fiber Plan sets Attachment Type to New in Calculator on spans that the plan marks New and that have no type of their own. An Attachment Type chosen by the operator is never replaced. The New/Overlash notice now honors a choice made on either record of the same span. Those spans then follow the existing New rules for heights and Make Ready; a span without a Proposed height still needs one.
- Direction can be edited on every Fiber Assignment route. The edit changes the MR attachment and Export MR, is saved with the job, and resets when another span is selected. Span bearings and Export PLA Proposed do not change.
- PCO poles now keep and accept fiber in Fiber Assignment, Import Fiber Plan and Export MR, and so do their neighbors toward them. Only full-pole UG blocks fiber. The local entry of a PCO pole in Export PLA Proposed is unchanged.
- Fiber Assignment lists every plan route that was not imported, grouped by reason, until it is dismissed or another plan or job is loaded. It also names New routes that the Calculator resolves as Overlash, so both can be matched before exporting. Neither notice blocks an export.
- Layout fixes for every profile: floating buttons and the Poles tab have their own space instead of covering fields, Adjustments wraps on narrow windows, phone tabs and Fiber Assignment buttons fit the screen, and the ANSI reference title is readable in the dark theme. No saved data changes.
- Added a compact `Import Fiber Plan` action using the versioned `pole-calculator-fiber-plan` JSON contract. Imported rows resolve job poles and modeled spans, support explicit external destinations, retain backspan assignments, skip invalid or contradictory rows, and avoid duplicate routes. Fiber Assignment controls now use natural-width actions instead of stretched desktop buttons.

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
