# Excel Review

Excel Review audits the currently imported workbook against the calculator state. It is a reporting layer: it does not edit poles, recalculate PLA, or replace Calculator flagging.

## Execution

The review runs after a successful raw Excel import and after Update Data has reconciled user work. It does not change the active tab. `Re-run Review` first recalculates the complete calculator and then replaces all prior review results.

Committed edits mark the review pending. The next review runs after 400 ms of inactivity or immediately on opening the tab. Undo and redo rebuild results when a source exists and clear them otherwise. Each run builds fresh indexes for pole identities, sheet rows and span connections.

Results remain in memory. The saved job retains the original review source rows, so a loaded job can be reviewed again without storing stale review outcomes.

## Status Model

Each Collection row has:

- `HOA Review`: always runs.
- `Final Review`: runs only when the imported workbook contains Make Ready or Comm Transfer data; otherwise it displays `N/A` because the workbook is HOA-only.
- `Overall`: `ERROR`, then `WARNING`, then `PASS`. Final Review `N/A` does not lower Overall status.

Pole results follow natural Sequence or Id order regardless of severity. A missing Collection `Id` uses its source row as a visible temporary label so the problem is not lost.

## HOA Review

Collection checks require Id, matching Sequence, and a non-empty Low Power display value. `Lowest Power.display` is preferred for MidAm and `Low Power Attachment.display` remains supported for older workbooks. Low Power format is not interpreted. INTEC warns when Year Installed is missing. Load Cases are not reviewed here; they are assigned in `PLA Existing`. INTEC also raises an error when an Equipment row whose Type is a Riser has an empty Riser Type.

For MidAm, the first Collection Id block is the authoritative Sequence and must use `000` or `000A`. The Sequence cell is normalized to the same format and must equal the ID-derived value exactly. This prevents `058` from failing when the workbook reader exposes Sequence as numeric `58`, while still rejecting `058` versus `058A`. MidAm Collection Owner must equal `UTILITY > MidAm`; empty produces an error and another populated owner produces a warning.

Span checks operate on original rows:

- Exactly one Fore Span per pole.
- One Back Span passes, zero produces a warning, and more than one is an error.
- Zero or more Other rows; Other never satisfies Fore or Back.
- Reciprocal Fore/Back relationships are warnings when inconsistent.
- Missing or unknown Linked Collection.Title is a low-level warning.
- Environment differs between reciprocal representations of one physical connection is an error.

For INTEC, Span.Wire also checks DAVIT construction, permitted communication owners, APS ownership for Primary/Secondary/Neutral, and the configured insulator lists. Registered communication owners include Century Link Communications, Eagle West LLC, Cablevision of Flagstaff, Cablevision of Sedona, Wecom Inc, MCI Metro, Cox Communications, Cable One, Commnet, 3J Communications, and Zayo (including the catalog label `Zayo Group.2`); unregistered owners produce a warning. Communication wires normally require Single Bolt, Three Bolt, or J-Hook; Self-Supporting Fiber additionally permits Suspension APS. Neutral permits the Secondary insulator family plus Pin 8.38 APS. Duplicate wire detection is intentionally excluded.

For Metronet/MidAm, Span.Wire checks `UTILITY > MidAm`, the configured Primary/Secondary/Neutral sizes, communication versus power insulator families, and Anchor.Guys sizes (`1/2\"` utility, `3/8\"` communication). Existing communication owners must use `3/8\"`; the proposed communication owner `COMMUNICATION > Proposed MNT` is excluded from that existing-owner size audit. The accepted Neutral sizes include `Neutral > AAC 477.0 kcm 19 strand Cosmos > Static` and `Neutral > AAAC 2 AWG 7 STRAND Ames`. Communication wires are restricted to Single Bolt, Three Bolt, or J-Hook. Primary/Secondary/Neutral wires may use the approved power catalog: Pin 7.5/8.5/9.5/10.5/11.5, Post 11.5/13/13.5/16.75/19.75/22.88/25.38/28, Spool 2.5/3/4/5.5, Deadend 12.75/17.13/19.63, Suspension 11.50/13.00/13.50/16.75/19.75/22.88/25.38/28.00, or Davit 42/48/54/60. Thus, Primary may use any approved Pin; communication hardware cannot be used on power rows and power hardware cannot be used on communication rows. MidAm Streetlight rows require `UTILITY > MidAm` and exactly one physical height: `Attachment Height`. A populated `Bottom Height` or `Drip Loop Height` is an error. The workbook does not expose a reliable completed-grounding field, so the grounding requirement is retained as project metadata rather than reported as a false pass.
For ComEd, each Collection row must use `UTILITY > Power` as the pole owner. A different owner, such as `UTILITY > MidAm` on later poles in a mixed job, is reported as an error; the imported value is not silently overwritten.

For Olsson OPPD, the review does not apply INTEC owner, year, sequence, or insulator rules. Collection sequence compares the numeric route value, so `P1` and `1` are equivalent. Power rows use `UTILITY > OPPD`; communication rows remain limited to Single Bolt, Three Bolt, and J-Hook. Power rows accept the OPPD power catalog: Pin 7.5/8.5/9.5/10.5/11.5, Post 11.5/13/13.5/16.75/19.75/22.88/25.38/28, Spool 2.5/3/4/5.5, Deadend 12.75/17.13/19.63, Suspension 11.50/13.00/13.50/16.75/19.75/22.88/25.38/28.00, or Davit 42/48/54/60. Year Installed is informational for Olsson and is not required for review.

The `Anchor` worksheet is audited independently from `Anchor.Guys`. Each existing Anchor row must contain Collection Id, Id, Anchor Index, Anchor Id, Type, Lead Length, Lead Length provider, bearing, pitch, Owner, and Guys. The audit emits one error per incomplete row and lists all missing fields. Rows without an Id remain visible as global findings instead of being silently dropped. `Anchor.Guys` continues to drive DG matching and the MidAm utility/communication guy-size checks.

## Final Readiness

The workbook enters Final Review only when it contains populated Make Ready fields or rows in Make Ready.Comm Transfers. Calculator-derived values cannot promote an HOA-only workbook into Final Review. Once the workbook is in the final stage, Calculator work includes HOA changes, Proposed/Next Pole values, O-CALC or final midspan values, End Drop, terminal Proposed, UG, or generated Make Ready instructions.

| Workbook final data | Calculator pole | Excel pole | Result |
| --- | --- | --- | --- |
| None | Any | Empty | `N/A`; HOA only |
| Present elsewhere | Has work | Empty | `ERROR` |
| Present | Empty | Has work | `WARNING` |
| Present | Has work | Has work | Full Final comparison |

When Final Review applies, PLA STATUS must be non-empty. MRE Construction Type must be Aerial or Underground and must agree with the Calculator solution.

## Final Comparison

Height comparisons use `HeightUtils.parseHeight`, so feet/inches and decimal feet are equivalent after conversion to integer inches.

A full PCO does not require Attachment Height or Proposed Mid Span. INTEC Overlash uses the final value, then the calculated proposal, then the matched existing cable on that physical span when available.

For other aerial work, Proposed HOA is compared with Attachment Height and the latest applicable Proposed midspan is compared with Proposed Mid Span using this priority:

1. `finalMidspan`
2. `msProposed`
3. `proposedMidspan`
4. `ocalcMS`

For INTEC routes sharing an attachment height, compare the supplied Span Id, then the exact endpoint when available, then direction. An unmatched explicit span cannot use the other side’s Midspan. A combined multi-direction row without a specific connection follows the AutoMR Fore-first rule among matching proposals.

Make Ready Notes are compared as instructions rather than as exact strings. Action, owner aliases, heights, direction, DG, slack, anchor, and riser markers are normalized. Punctuation, case, whitespace, and line breaks are ignored.

Duplicate source instructions are collapsed before comparison, and an exact normalized instruction is consumed before semantic fallback matching. PLA/model-owned instructions such as Proposed slack spans, new anchors/down guys, transfers to a new comm anchor, and split power anchors are accepted as supplemental model work instead of producing an unmatched Calculator warning.

When Calculator and Excel contain the same kind of instruction but differ in direction, height, owner, or a required modifier, the review reports one paired mismatch. It does not also report the Excel line as an additional warning.

UG, riser, anchor and slack directions remain significant during Make Ready comparison. A populated Linked Collection may point to a pole in another job and is not required to match this workbook's Collection. Empty Fore/Back links remain reviewable; empty Other links are ignored.

For UG work, the audit requires Underground construction and a UG instruction. Aerial attachment height and midspan are not required.

Structured comm transfers compare Make Ready.Comm Transfers Owner and Height against Calculator transfer groups. Century Link, CTL and TELCO are treated as the same owner.

Review cards remain in natural Collection sequence/pole order regardless of severity. Only the pole-name text navigates to the matching Calculator card; clicking elsewhere on the summary row expands or collapses its checks. An `Other` span with no linked pole is allowed and does not create a Linked Collection warning.

Each pole-level non-PASS finding has an `Ignore` control. Ignored findings remain visible in gray inside the expanded pole, but they do not affect HOA, Final, Overall, or summary counts. `Restore` activates the finding again. These job-specific decisions are saved in Calculator JSON and preserved by Update Data.

The `Excel Review` view tab shows the number of poles with active Error or Warning status. Ignored findings do not contribute to this badge. Errors and Warnings count individual active findings including workbook issues. A pole with both contributes to both counters. Poles passed counts poles with no active problems.

## Not Applicable

Attachment Size exact matching is marked Not applicable when Calculator does not contain a reliable per-Proposed fiber/messenger identity. Comm Transfers is Not applicable when no transfer is expected or the structured sheet is unavailable.

Excel Review intentionally excludes clearances, Pole Type Check, loading cases, PCO rules, AutoQC, O-Calc access, duplicate wire checks, and Low Power formatting.
