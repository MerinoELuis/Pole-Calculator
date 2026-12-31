# Data Model

`AppStore` is the single source of truth. The saved JSON stores this complete state under `state` of the [job file](integrations/JobFile.md) so a job can resume without rebuilding user work from display tables.

## AppState

| Field | Type | Purpose |
| --- | --- | --- |
| `version` | string | State format version. |
| `jobName` | string | User-editable job label used for Save and Debug filenames. |
| `importedFileName` | string | Original source filename retained for traceability. |
| `importedAt` | ISO string | Last raw import time. |
| `settings` | object | Editable clearance values and project-profile behavior. |
| `poles` | object map | Poles keyed by `poleId`. |
| `spans` | object map | Span records keyed by `spanId`. |
| `spanSides` | object map | Proposed data keyed by `spanId__poleId`. |
| `spanComms` | object map | Physical comm rows keyed by span, pole, owner, and Wire ID. |
| `spanPower` | object map | Imported power wires and user HOA changes used to derive Midspan and maximum comm heights. |
| `makeReadyReferences` | array | Imported Make Ready attachment references. |
| `fiberAssignments` | array | Per-reference or manual fiber assignments for type, MST ports, New/Overlash mode, selected physical span or explicit outside-Collection destination, and optional `directionOverride` (compass direction edited by the operator on a span route). Diameter stays global per fiber type in `settings.fiberSizes`. |
| `excelReviewSource` | object | Original headers and rows from Collection, Span, Span.Wire, Equipment, Anchor, Anchor.Guys, Make Ready, and Make Ready.Comm Transfers. |
| `excelReviewIgnoredChecks` | object map | Stable review finding keys explicitly ignored by the user for this job. |
| `poleClassChecks` | array | Pole height/class comparison data. |
| `mr` | array | Generated Make Ready blocks. |
| `warnings` | array | Broad validation and data-integrity warnings. |
| `ocalcApplied` | object | O-Calc runs already applied (`runs`: pole ID in uppercase → `runId`) and the heights behind each MS (`sides`). Not part of Undo. |
| `updateDiagnostics` | object | Latest Update Data reconciliation summary when available. |

`excelReviewSource` is separate from normalized graph entities because empty Collection IDs, duplicate Span rows, unused Span.Wire rows, and incomplete Anchor rows still matter during auditing. Its `anchors` and `anchorGuys` snapshots stay separate because Anchor completeness and guy/DG rules have different purposes. Review results and timestamps are regenerated from this source and current calculator work. Only the user's ignored-finding keys are saved so accepted exceptions remain inactive after Save, Load, Undo, and Update Data.

Imported Anchor and Anchor.Guys rows are also normalized under each pole's `metadata.anchors`. Each anchor keeps its imported ID/index, owner, lead length, bearing, editable groundline-violation value, and associated Guy rows. Guy rows keep size, owner, and attachment HOA. `transferToNewAnc` marks a DG the operator moves to the new ANC. `manualFields` records which visible fields were explicitly changed so Update Data can refresh the other imported values without overwriting operator edits. The imported bearing is stored unchanged and displayed as an eight-point cardinal direction; choosing a direction stores that cardinal value. Type and pitch remain available in the raw Excel Review snapshot but are not displayed in the ANC panel.

Additional operator-proposed anchors are stored separately under `metadata.proposedANCs`; each row has its own distance, direction, DG HOA, and (outside INTEC) ANC size. The first proposed ANC continues to use the legacy pole-level fields for compatibility. Each complete additional row contributes its own Make Ready instruction; the compact AutoProposed format carries the first one in `anc`/`dgHoa` and the rest in `additionalAncs`.

## Canonical accessors and compatibility fields

Business logic reads identity and relationship values through `AppStore` accessors:

| Accessor | Canonical value | Legacy fields retained for Save/Load and export |
| --- | --- | --- |
| `getOwnerCanonical(row)` | Matching owner identity | `ownerBase`, `owner` |
| `getOwnerImported(row)` | Original imported owner text | `rawOwner`, `ownerBase`, `owner` |
| `getOwnerDisplay(row)` | User-facing owner label | `owner`, `ownerBase`, `rawOwner` |
| `getSpanRelation(span)` | Normalized Fore/Back/Other relation | `type`, `rawType` |
| `getImportedSpanRelation(span)` | Original imported relation spelling | `rawType`, `type` |

The canonical names are exposed as non-enumerable aliases on normalized entities, so existing JSON files and workbook exports retain their established schema. Constructors and `upsert*` methods accept canonical fields first and materialize the legacy fields at the state boundary. Modules should not introduce new direct dependencies on the legacy names.

## Settings

Important settings and defaults:

| Field | Default | Meaning |
| --- | --- | --- |
| `projectProfile` | `INTEC` | Active project behavior. |
| `plaExistingSingleBoltInline` | `true` | INTEC job-wide option: AutoExisting sets existing Single Bolts to Inline, facing their span, and splits one that holds several directions. |
| `plaExistingLoadingProfile` | `MEDIUM` | INTEC job-wide principal loading selector; applies Medium or Light to every 2018+ Collection pole. |
| `position` | `TOP_COMM` | Proposed is placed above or below the comm stack. Auto Calculate supports both values. |
| `polePowerCommsClearance` | `40"` | Low Power to comm clearance on the pole. |
| `primaryPowerCommsClearance` | `43"` | Primary-to-communication clearance on the pole when a Primary row is present. |
| `commClearance` | `12"` | Different-owner comm spacing on the pole. |
| `boltClearance` | `4"` | Same-owner and bolt-point spacing on the pole. |
| `midspanPowerCommClearance` | `30"` | Low-power-to-comm spacing at midspan. |
| `midspanPrimaryPowerCommClearance` | `33"` INTEC, `30"` other profiles | Primary-to-comm spacing at midspan where the project requires it. |
| `midspanCommCommClearance` | `4"` | Comm-to-comm spacing at midspan. |
| `proposedOwner` | `Wecom` | Proposed owner; INTEC exposes its supported owner selector, while Metronet exposes it through WI with `MidAM`. |
| `calculateBackspanMidspan` | `true` | Allows a Back Span row with its own measured midspan to participate in endpoint movement calculations. INTEC also raises an HOA Review warning for this unusual input. |
| `environmentClearances` | `{}` | Optional project-specific environment-to-clearance map. |
| `streetlightBracketCommClearance` | profile default | MidAm spacing below the streetlight bottom/bracket. |
| `streetlightGroundedBracketCommClearance` | `12"` INTEC | Grounded INTEC Streetlight bracket-to-comm clearance, selected by the existing Ground checkbox. |
| `streetlightDripLoopCommClearance` | profile default | MidAm spacing below an uncovered drip loop. |
| `allowLowPowerMidspanAdjustment` | `true` | Whether Proposed MS may be capped at Max Height at MS. |
| `showServiceDrop` | `true` | Whether the Service Drop control is displayed and used. |
| `showResagServiceDrop` | profile default | Whether the active profile exposes the Re-sag Service Drop control; enabled for INTEC and Olsson OPPD. |
| `attachmentMessengerSize` | blank | Messenger diameter exported to AutoProposed. Defaults to `0.25` for Cox 96CT and `0.242` for detected 144CT when empty. |
| `fiberSizes` | `{}` | Global fiber diameter by detected count or `MST`. Cox 96CT defaults to `0.53`; detected 144CT defaults to `0.51`. User-entered values are preserved. |
| `fiberPlanDefaults` | `{ mstPorts: "", messengerDiameters: {}, installType: "" }` | Optional MST port default, the catalog-backed per-messenger-size diameter map (`6M`, `6.6M`, `10M`, `12.5M`, `20M`, `25M`), and New/Overlash default for newly added routes. The global install action also writes editable per-route overrides for current job routes. Messenger selection itself is stored per pole at `metadata.fiberAssignment.messengerSize`; Overlash routes do not create a new messenger, and fiber diameters remain global in `fiberSizes`. |

The hidden `COMED` work instruction uses the MetroNet calculation profile with its WI-specific clearance set: 48 inches pole Low Power-comm, 12 inches Comm-comm, 4 inches Bolt-bolt, 30 inches Midspan Power-comm, 4 inches Midspan Comm-comm, 4 inches below a low streetlight bracket, and 12 inches below a streetlight drip loop. ComEd does not use separate Primary-comm or Midspan Primary-comm clearances.

## Pole

Imported, editable, and derived values live together but have different ownership.

| Field | Ownership | Meaning |
| --- | --- | --- |
| `poleId` | imported/editable/key | Visible pole name and graph node ID. Double-clicking the pole heading renames the ID throughout the normalized project graph. |
| `collectionId` | imported | Collection identity used while linking Span rows. |
| `poleHeight` | imported/editable | Pole height/type reference. |
| `tipHeight` | imported | Above-ground tip measurement used by Pole Type Check. |
| `metadata.plaExisting` | editable | Per-pole Year Installed override (only when Excel has no year) and positive wind speed (mph) for 2018+ poles, `insulatorSides` (chosen side per type and line direction) and `insulatorSets` (only for sets the operator edited). Preserved by Save/Load and Update Data. |
| `metadata.fiberAssignment.messengerSize` | editable | INTEC Fiber Assignment's per-pole messenger selection (`6M`, `6.6M`, `10M`, `12.5M`, `20M`, or `25M`), preserved by Save/Load and Update Data. New fiber routes require `6M` or `6.6M`; Overlash routes reuse any existing messenger and do not create one. Diameter remains global in `settings.fiberPlanDefaults.messengerDiameters`. |
| `lowPower` | imported/editable/derived from equipment action | Effective lowest power attachment on the pole. |
| `maxCommHeight` | derived | Lowest applicable Low Power and project-specific equipment ceiling. |
| `topComm`, `lowComm` | derived | Highest and lowest effective comm HOA, excluding INTEC POF rows. |

`canonicalPoleIdentity(poleId)` is used only for matching. It removes trailing `STEEL`, `RECOLLECT`, `T`, `UG`, and `PCO` descriptors (in any combination/order) and compares case-insensitively. Collection revisions that differ only by these descriptors resolve to one normalized pole; the newest Collection row supplies its visible ID and current imported facts. The original rows remain in the preserved Excel source snapshot, and the normalized `poleId` is used by the current graph and exports.

An operator rename updates normalized pole, span endpoint, SpanSide, communication,
Power, Make Ready, warning, movement, and pole-class references as one operation.
The original `excelReviewSource` snapshot remains unchanged for auditability.
The persistent `poleIdAliases` map keeps original and prior IDs linked to the
latest name so Update Data and Excel Review continue matching workbook rows
after a rename.

| Field | Ownership | Meaning |
| --- | --- | --- |
| `standaloneProposedHOA` | editable | Proposed height on a terminal pole with no outgoing Proposed span. |
| `ugActive`, `pcoActive` | editable | Mutually exclusive Make Ready resolution modes. |
| `ugReason` | editable | Specific INTEC UG reason reused by connected span instructions. |
| `ugMRText` | editable | Full multiline INTEC UG template; its first line supplies the adjacent-span reason. |
| `pcoMRText` | editable | Full multiline PCO replacement template used exactly as edited by the operator. |
| `poleInsetActive` | editable | Adds the Pole Inset Make Ready action on a normal pole. UG/PCO takes priority over this action. |
| `poleInsetReason` | editable | `OVERLOADED` or `FAILING_CLEARANCES`; selects the Pole Inset wording. |
| `poleInsetHeight` | editable | Manually selected Pole Inset HOA. The Pole Actions panel derives the local and next-pole End Drops from this value. |
| `ugRiserDirection` | editable | Optional INTEC riser-direction override; otherwise imported Make Ready/IO wins, followed by the UG span direction for Fore or Back. |
| `riserActive` | editable tri-state | `null` keeps automatic Fore/Back adjacent-UG behavior; `true` adds and `false` suppresses riser MR on a normal pole. UG/PCO disables the action. |
| `ancActive`, `ancSize`, `ancDistance`, `ancDistanceManual`, `ancDirection`, `ancDirectionManual`, `dgHoa` | editable/derived | ANC action and its size, anchor distance, direction, and DG attachment HOA. When `ancDistanceManual` is false, distance defaults to one-third of Proposed rounded up to the next whole foot. An active ANC uses a populated direction field; if blank, it waits for selection. An automatically inferred ANC otherwise follows the connected UG span. When `dgHoa` is blank, it defaults to Proposed. |
| `ohgActive`, `ohgHoa`, `ohgDirection` | editable | MidAm OHG action and its attachment HOA/direction. |
| `notes` | editable | User-owned pole notes. |
| `metadata` | mixed | Source notes, project constraints, Power Equipment actions and the latest Auto Calculate result. |

`metadata.lowPowerBaseline` preserves the latest imported or manually edited Low Power before equipment work is applied. Each `metadata.powerEquipment` item preserves `equipmentId`, `equipmentIndex`, `category`, raw `type`, owner, orientation, quantity, attachment height, bottom height, and drip-loop height. `actionActive` and `actionHeight` are user-owned fields for Streetlight Ground, Transformer Secure, and Power Riser Raise work. `secureActive` separately preserves the Power Riser Secure action; its drip-loop target is the effective riser HOA minus `8"`. `raiseActive` and `raiseHeight` separately preserve the optional INTEC or Metronet MidAm Streetlight Raise action.

Each `spanPower` row keeps imported `attachmentHeight` and `midspan` separate from the user-entered `attachmentHeightChange` target and derived `calculatedMidspan`. The local and matching remote endpoint HOA deltas each contribute one-half to that exact physical span's Midspan. A remote row must match the same physical pole pair and wire identity (or a unique conductor identity when Wire ID is absent); nearby spans never lend movement data. Update Data preserves a nonblank HOA Change when the refreshed workbook leaves it empty.

`metadata.autoCalculateResult` stores the latest per-pole solver explanation:

| Field | Meaning |
| --- | --- |
| `status` | `SAFE`, `BEST_AVAILABLE`, `CRITICAL`, `MANUAL`, or `SKIPPED`. |
| `mode` | `TOP_COMM` or `LOW_COMM`. |
| `message`, `recommendation` | Human-readable result and operator guidance. |
| `poleViolationCount`, `poleViolationInches` | Remaining pole issue count and estimated total shortfall. |
| `midspanViolationCount`, `midspanViolationInches` | Remaining Midspan issue count and estimated total shortfall. |
| `movedCommCount`, `totalMovementInches` | Movement cost of the selected arrangement. |
| `idealProposed` | Rule-based TOP/LOW COMM Proposed target. |
| `candidateCount`, `updatedAt` | Search diagnostics. |

`Export Debug` also includes a top-level `autoCalculateTrace`. It is not part
of saved project state or the compact AutoProposed contract. The trace records
each pole attempt and evaluated candidate from the latest Auto Calculate run,
including its Proposed, comm targets, validation analysis, ranking decision,
stop reason, and final selected plan.

The Debug export also includes a top-level `undoTrace`. It records each
`Ctrl+Z`, `Ctrl+Y`, or `Ctrl+Shift+Z` operation without committing the active
input first. Each entry identifies the keyboard action, timestamp, history
depths, and the state paths changed between the current snapshot and the
restored snapshot.

Generated poles use stable `Unknown-<spanId>`-style IDs and remain editable.

A `fiberAssignments` row that moved from an outside destination to a span keeps that destination in `plannedTo`.

## Span

| Field | Ownership | Meaning |
| --- | --- | --- |
| `spanId` | imported/key | Internal edge identity. |
| `fromPole`, `toPole` | imported/editable relationship | Directed endpoints. |
| `type`, `rawType` | imported | Fore Span, Back Span, Other, or source spelling. |
| `direction` | derived from bearing/imported | N, NE, E, SE, S, SW, W, or NW. |
| `bearingDegrees` | imported | Numeric bearing used by downstream geometry. |
| `length`, `lengthDisplay` | imported | Raw length and feet/inches display length. |
| `environment` | imported/editable | Span environment category. |
| `environmentClearance` | defaulted/editable | Minimum comm height for the environment. |
| `midspanLowPower` | derived | Lowest valid power midspan on this span. |
| `midspanMaxCommHeight` | derived | `midspanLowPower - Midspan Power-comm clearance`. |
| `ugActive` | editable tri-state | Independent span-level UG decision. Multiple connected spans may be `true` while their pole remains aerial; each exports as geometry-only underground. `null` means no span-level decision. This is separate from pole-level `ugActive`; `ALL` on the pole takes precedence and clears span-only selections. |
| `ugReason` | editable | Case 2 reason parsed from the shared span-level UG Make Ready box for this physical span. |
| `ugSourcePoleId` | editable workflow | Pole where the operator selected this span for UG; controls which pole owns the shared editable Make Ready box. |
| `sourceSpanId` | internal relationship | Physical span supplying geometry and power data to an additional Proposed row. |
| `isManualProposed` | internal/editable workflow | Marks a user-created Proposed connection. |

Two spans describe the same physical connection when their sorted endpoint pairs are equal. They can still have different `spanId` values because Excel may contain Fore and Back records.

## SpanSide

`SpanSide` contains Proposed data for one pole side of a span.

| Field | Ownership | Meaning |
| --- | --- | --- |
| `spanId`, `poleId` | key | Links the Proposed row to a span and pole. |
| `proposedHOA` | editable/auto | Proposed attachment height on the current pole. |
| `autoCalcProposedStatus` | derived source metadata | `AUTO` when the solver produced the current Proposed; blank after a user edit. |
| `autoCalcProposedMode` | derived source metadata | TOP/LOW COMM mode that generated the current automatic Proposed. |
| `proposedHOAChange` | auto/editable | Next Pole Proposed used to calculate End Drop. |
| `nextPoleProposedAuto` | derived | Indicates that Next Pole Proposed came from the connected pole. |
| `ocalcMS` | editable | Decimal-feet O-Calc midspan input. |
| `proposedMidspan` | imported/legacy | Alternate Proposed midspan source. |
| `msProposed` | derived | Parsed and formatted Proposed MS base. |
| `finalMidspan` | derived | Adjusted Final MS after comm, Environment, and power checks. |
| `endDrop` | derived | `Next Pole Proposed - Proposed`. |
| `clearanceMSStatus`, `clearanceMSMessage` | derived | MS Flagging status and explanation. |
| `proposedFlaggingStatus`, `proposedFlaggingMessage` | derived | Pole-side Proposed Flagging status and explanation. |
| `notes` | editable | User notes for this proposal. |

An imported or legacy additional Proposed uses its own SpanSide and may point to a physical span through `sourceSpanId`. The UI allows at most one new Proposed per pole-to-target pair.

## SpanComm

`SpanComm` is the central entity for existing communication movements.

| Field | Ownership | Meaning |
| --- | --- | --- |
| `spanId`, `poleId`, `owner`, `wireId` | key/imported | Row identity and cable relationship. |
| `ownerBase`, `rawOwner` | imported | Matching and original display owner values. |
| `existingHOA` | imported/editable | Baseline attachment height. |
| `existingHOAChange` | editable/auto | New attachment height. Blank means no movement. |
| `otherHOA` | editable | Optional per-span attachment height override. When populated, this is the height used for comm movement calculations, clearance, and MR generation instead of `existingHOAChange`. |
| `otherHOAActive` | legacy/editable | Legacy toggle retained for old saved files that used the former per-span HOA Change mode. |
| `commMovementsActive` | editable | Pole-level calculation toggle. HOA Change values remain stored and visible while disabled. |
| `autoCalcStatus` | derived source metadata | `AUTO` when the current HOA Change came from Auto Calculate; blank after a user edit. |
| `autoCalcMessage` | derived source metadata | Reserved solver message field. |
| `midspan` | imported/editable before movement | Baseline midspan from Span.Wire. |
| `ocalcMS` | imported/legacy | Fallback baseline for older states. |
| `calculatedMidspan` | derived | Baseline plus half-movements at both endpoints. |
| `msProposed`, `finalMidspan` | derived | Current display and clearance result for the comm. |
| `remotePoleId`, `remoteHOA` | derived | Selected opposite endpoint and effective height. |
| `manualRemoteMatch` | editable | Reciprocal, one-to-one link to the manually confirmed opposite-end cable when Wire IDs do not identify the physical cable. |
| `midspanMatchStatus` | derived | `AMBIGUOUS` blocks calculated Midspan and clearance use until the cable pair is confirmed. |
| `flaggingStatus`, `flaggingMessage` | derived | Combined pole and midspan issues. |
| `serviceDrop`, `downGuy` | imported/editable | Make Ready modifiers. |
| `transferToNewPole` | editable | Comm-level transfer flag synchronized across the comm's `SpanComm` rows; generates one transfer instruction. |
| `resagServiceDrop` | editable | For INTEC and Olsson OPPD, treats an opted-in low service-drop midspan as its Re-sag target: the span's Environment Clearance in INTEC, 15'6" in Olsson OPPD. |
| `pofActive` | editable | INTEC-only manual POF classification; Self-Supporting Fiber is eligible but is not activated automatically. |
| `size`, `construction`, `insulator` | imported reference | Source wire details. |
| `isEndpointPlaceholder` | normalized | Marks an owner-only helper copied to an otherwise empty endpoint; it is not a Span.Wire measurement. |

Cable matching is limited to the same physical pole pair, normalized owner,
and exact cable type/size. A unique shared Wire ID takes priority. If only one
endpoint has measured Midspans, those values rank against the other endpoint's
original Existing HOA; equal-height targets with equal movement are
interchangeable. When both endpoints have Midspans, the duplicate values are
not used as a second ranking signal. If neither endpoint has a Midspan source,
matching uses a stable one-to-one order and does not block calculation. A Match
Cables warning is shown only when an unresolved choice could change a Midspan.
Manual links are stored reciprocally, are one-to-one and type-safe, and survive
Save/Load and Update Data reconciliation. The pole-header Match icon opens the
same span-switchable dialog at any time; an endpoint without a Midspan source
has no Midspan column in that dialog.

## REF Semantics

REF is a display/calculation state, not a different entity type.

- Back Span rows are always treated as REF for calculations on the current row.
- Other rows are REF when they do not own a valid imported midspan.
- Other rows with their own midspan calculate normally.
- Fore Span rows are calculation rows; a missing midspan can be entered manually.
- A REF row never borrows a baseline midspan from a previous or next span.

A Back Span row that contains an imported midspan may display the source value for inspection, but it remains reference-only in the current calculation path.

A Back Span row without its own imported midspan may still retain a derived value
from the reciprocal physical span for calculations; the UI displays it as `REF`
without a duplicate Midspan at the receiving pole.

## SpanPower

Power rows come from Span.Wire records classified as Primary, Secondary, Neutral, Power, or similar utility wires.

| Field | Meaning |
| --- | --- |
| `spanId`, `poleId`, `wireId` | Relationship identity. |
| `label` | Simplified Primary/Secondary/Neutral/Power type. |
| `attachmentHeight` | Imported power attachment height on the pole. |
| `attachmentHeightChange` | Editable target HOA for moving this power wire at the current pole. |
| `midspan` | Imported power Midspan baseline. |
| `calculatedMidspan` | Derived Midspan after local and exact-span remote HOA changes. |
| `owner`, `size` | Imported reference values. |

## Height Representation

All arithmetic uses integer inches. Display strings are produced only at input/output boundaries.

Accepted examples:

| Input | Internal value | Display |
| --- | ---: | --- |
| `20` | 240 | `20'` |
| `20'` | 240 | `20'` |
| `20'6"` | 246 | `20'6"` |
| `20.5` | 246 | `20'6"` |
| `6"` | 6 | `6"` |

## Minimal Saved-State Example

```json
{
  "version": "1.3.0",
  "importedFileName": "EXCEL_JOB_2026-07-13.xlsx",
  "settings": {
    "projectProfile": "INTEC",
    "position": "TOP_COMM"
  },
  "poles": {
    "P01": {
      "poleId": "P01",
      "lowPower": "28'8\"",
      "maxCommHeight": "25'4\""
    }
  },
  "spans": {},
  "spanSides": {},
  "spanComms": {},
  "spanPower": {}
}
```

Constructors in `state.js` fill missing fields during `normalizeState()`. Consumers should not assume this abbreviated example is the complete serialized shape.
