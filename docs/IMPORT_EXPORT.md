# Import and Export

## Supported Inputs

The primary input is `.xlsx`. CSV supports one comma-delimited Collection table with a pole identifier, quoted commas, escaped quotes and multiline cells. Use XLSX for multiple sheets. Duplicate normalized headers stop the import with both column positions. Full saved jobs use `.json`.

Load accepts saved or Debug JSON with pole and span record maps. The current model, history and save destination survive a failed import. Loading another JSON clears the undo history on success. Update Data keeps the current save destination and asks before combining jobs that share no pole IDs or recognized aliases.

Header matching is case-insensitive and punctuation-tolerant. Some fields also support contains matching so minor export header changes do not break imports.

## Collection

| Purpose | Accepted headers or matching rule |
| --- | --- |
| Pole ID | `Id`, `Pole ID`, `PoleId`, `PoleName`, `Structure Number`, `Pole` |
| Collection identity | `collectionId`, `Collection ID` |
| Sequence | `Sequence`, `Seq` |
| Pole type | `Type`, `Pole Type` |
| Pole height | Parsed from Type, then `Pole Height.display`, `Height.display`, `Length.display` |
| Tip | `Tip.display`, `Tip Display`, or a header containing `Tip` |
| Low Power | `Low Power Attachment.display`, related display names, or any header containing `Low Power Attachment`, `Lowest Power`, or `Low Power` |
| Owner | `Owner` |
| Location reference | headers containing `Location.latitude` and `Location.longitude` |
| Excel Review fields | exact `Year Installed`, `MRE Construction Type`, `PLA STATUS`, and `Drivable Access in Mid Span` values are preserved in the raw review source |

Excel Review requires a non-empty `Drivable Access in Mid Span` value on every INTEC Collection row. A blank value or missing column creates a per-pole HOA error; both `yes` and `no` are valid filled values. This is an INTEC-only requirement; it does not apply to Metronet/MidAm or Olsson OPPD.

Collection supplies the preferred visible Pole ID. During relationship matching, trailing `STEEL`, `UG`, and `PCO` tokens are ignored. This normalization applies to Collection aliases, Span endpoints, Span.Wire rows, Anchor.Guys, Make Ready references, and Update Data reconciliation.

For Metronet/MidAm, the first block of `Id` is the source of truth for Sequence. It must be `000` or `000A`. The imported `Sequence` cell is normalized to the same shape and audited against that ID-derived value.

Endpoint owner placeholders are marked separately from measured `Span.Wire` rows. During Update Data, a blank inverse-span placeholder is discarded when the previous state already contains the same owner on the same physical connection. Existing HOA and midspan baselines are retained when a later workbook omits them, so a partial update cannot silently change calculations.

Source notes are stored under pole metadata and do not replace user-owned notes.

## Span

| Purpose | Accepted headers or matching rule |
| --- | --- |
| Span ID | `Span Id`, `Span ID`, `spanId`, `Wire Span ID` |
| Current pole | `Id`, `Pole ID`, `Pole`, `From Pole`, or Collection lookup |
| Linked pole | `Linked Collection.Title`, `Linked Collection Title`, `Other Pole`, `To Pole`, `Remote Pole` |
| Linked collection ID | header containing `Linked Collection.ID` or `Linked Collection ID` |
| Type | `Type` |
| Length | `Span Length`, `Span Length.display` |
| Bearing | header containing `Span Length.bearing.display` or `bearing.display` |
| Environment | `Environment` |

Bearing is normalized to one of eight cardinal directions. A missing linked pole creates an editable `Unknown-<spanId>` pole.

Excel Review checks reciprocal Fore/Back connections by endpoint. A Back Span may be reciprocated by exactly one reverse `Other` row when the connected pole's single Fore Span continues to a different pole. This avoids requiring a second Fore Span; missing or duplicate reverse rows still warn.

## Span.Wire

| Purpose | Accepted headers or matching rule |
| --- | --- |
| Span | `Span Id`, `Span ID`, `spanId`, `Wire Span ID` |
| Pole | `Id`, `Pole ID`, `Pole`, `CollectionId`, `Structure Number` |
| Owner | `Owner`, `owner` |
| Existing HOA | `Attachment Height.display`, `Attachment Height Display`, `Existing HOA`, `HOA`, or matching height fallbacks |
| Other HOA movement target | `otherHOA` or `Other HOA Height` in saved Excel state exports |
| Midspan | `Mid Span Height.display`, `Midspan.display`, `Midspan` |
| Wire ID | `Wire Id`, `Wire ID`, `wireId` |
| Wire index | `Wire Index` |
| Size | `Size`, `Size.display`, `Wire Size` |
| Construction | `Construction` |
| Insulator | `Insulator` |

Power classification is evaluated before comm creation. Communication owners come from the `Owner` column; missing owners receive stable UNKNOWN labels instead of being discarded.

The internal Excel state export's `SpanPower` sheet includes `attachmentHeightChange` and `calculatedMidspan` alongside the imported attachment and midspan. Reimporting an internal export therefore retains the user's Power movement and its derived result; external Span.Wire imports continue to supply only source values.

`Size` values containing Communication Drop/Service Drop mark that span relationship as a Service Drop. In INTEC, Self-Supporting Fiber is eligible for manual POF activation from the comm table; the `POF` state is preserved in JSON and Excel exports.

Excel Review checks communication drop sizes against their owner category. Century Link/CTL and MCI Metro accept only `0.25in Telco`, `0.5in Telco`, `0.75in Telco`, or `1in Telco`; Cable One, Prescott, Cable One, Show Low, and Cox Communications require the corresponding CATV sizes. Century Link and MCI Metro bundles must match one of these size/messenger pairs: `0.5"/0.242"`, `1"/0.242"`, `1.5"/0.242"`, `2"/0.306"`, `2.5"/0.306"`, `3"/0.386"`, or `3.5"/0.386"`. Mismatches are per-pole HOA errors.

## Anchor

The `Anchor` worksheet is captured as an independent raw review source and normalized under each pole's `metadata.anchors` for the collapsed, editable ANC / Guys panel below Equipment. That panel shows Owner, Lead Length, Direction (the imported bearing shown as N, NE, E, SE, S, SW, W or NW), the editable groundline-violation toggle, and associated Guys Size, Owner, and Attachment HOA; it intentionally omits Anchor Type, Pitch, and redundant row counts. Excel Review still checks every existing Anchor row for Collection Id, Id, Anchor Index, Anchor Id, Type, Lead Length, Lead Length provider, bearing, pitch, Owner, and Guys. A populated display value may satisfy its corresponding raw Lead Length, bearing, or pitch field. `Anchor` rows do not set the comm `DG` control.

## Anchor.Guys

The importer checks `Id`, `Owner`, and `Attachment Height.display`. A comm receives `downGuy: true` when pole, normalized owner, and attachment height match. If a workbook records a utility-owned DG but omits the communication owner, the importer keeps the DG only when there is exactly one non-service communication at that same HOA; ambiguous same-height stacks remain unchecked for manual selection.

## Make Ready

The importer reads attachment references, not final Make Ready:

- Pole ID
- `Attachment Size`
- Attachment type
- Attachment height
- Proposed midspan
- Reference notes
- `Comm Transfers`

`Make Ready.Comm Transfers` is also preserved for Excel Review using `Id`, `Owner`, and `Height.display`.

For Excel Review, original headers and row values from Collection, Span, Span.Wire, Make Ready, and Make Ready.Comm Transfers are retained alongside normalized entities. This is required to distinguish a missing column from an empty value and to review duplicate or otherwise non-graphable source rows. Review cards collapse Collection revisions by Collection ID and then by canonical pole identity (trailing `STEEL`, `UG`, and `PCO` do not create a second pole); the newest Collection revision supplies the displayed pole ID. Make Ready rows sharing the same Collection ID and Make Ready ID are treated as revisions of one record, preferring the row for the current Collection ID/name so stale revisions do not create duplicate attachment warnings.

An attachment such as `6.6M 24CT Fiber (E/W)` is preserved raw and parsed into messenger, fiber, and direction tokens for AutoProposed export.

Fiber Assignment keeps the routes saved on poles explicitly resolved as full-pole UG, and those toward them, but leaves them out of every export while the pole is UG. PCO poles keep their fiber assignments. UG rows are not required for export or Midspan import, and full-pole UG poles cannot be selected for a manual fiber assignment. The separate AutoProposed export still processes UG and PCO actions under its pole-level safety rules. Aerial poles with only span-level UG work remain available; assignments on their other spans are not hidden.

The INTEC-only `Fiber Assignment` view lists only poles present in Excel `Collection`, in natural numeric order, including poles without fiber; generated `Unknown-*` endpoints and poles outside Collection are omitted. Full-pole UG poles remain visible but cannot be selected for aerial fiber. Select All, Select None, and Invert Selection act only on eligible poles. The operator selects one or several poles, then a per-pole messenger (`6.6M`, `6M`, or `10M`) and fiber type. Applying the selection creates a separate row for each real physical span connected to each selected pole, with direction computed at that endpoint. No missing or Unknown connection is inferred. The operator can apply another fiber type later, edit individual route/install rows, and retain mixed direction-specific assignments. Messenger choice is stored per pole; global diameter edits are staged until Apply is pressed, together with the optional MST port count for every MST route. A global New/Overlash action writes route-level overrides to current Collection routes and saves the default for new routes; individual rows remain editable. Existing outside-Collection routes remain readable/editable, but the group-add UI does not create them. Existing assignments and saved data are preserved.

The `autoMR` block of the job file is the separate version 3 [AutoMR contract](integrations/AutoMR.md). Its `makeReady` array includes the generated MR text for every real Collection pole, including UG/PCO and poles with no fiber; text is blank where no MR was generated. Its existing `poles` array remains the aerial fiber plan: selected messenger, synthesized fiber attachment string, one install type, and direction-specific assignments to actual spans. The `sizes` maps include each used messenger/fiber type's positive global diameter once. For example, same-type West/East routes serialize as `6.6M 144CT Fiber (W/E)`; different types serialize separately, such as `6.6M 144CT Fiber (W) / 6.6M 24CT Fiber (E)`. Each aerial pole also carries the Fore Span's Proposed height (`hoa`) and final Midspan (`midspan`) in inches when they exist. Full PCO poles keep fiber and notes without heights. AutoMR does not change AutoProposed.

Excel Review reads every valid compass direction in `Attachment Size`, not only the final parenthetical group. For example, `6.6M 24CT Fiber (N) / 6.6M 72CT Fiber (S)` includes both `N` and `S` when checking the proposed span direction.

When an attachment direction is entered approximately, AutoProposed associates it with the nearest span bearing within 45 degrees (one adjacent compass sector). This keeps a proposed forespan from becoming geometry-only when, for example, a visual `SE` reference is physically closer to an `E` span.

## Project Detection

The raw filename and Span.Wire owners are inspected:

- Text containing `metronet`, `Proposed MNT`, or `MNT` selects Metronet.
- All other files default to INTEC.

The selected profile remains editable in the UI.

## Save JSON

Save writes the complete state:

```json
{
  "app": "pole-calculator",
  "exportedAt": "2026-07-13T18:00:00.000Z",
  "version": "1.4.0",
  "sourceFile": "EXCEL_JOB_2026-07-13.xlsx",
  "state": {}
}
```

The suggested filename removes a leading `EXCEL_`, a trailing `YYYY-MM-DD`, and old calculator/export suffixes:

```text
EXCEL_Wecom-SUPRAZ1.1_2026-07-13.xlsx
-> Wecom-SUPRAZ1.1_Pole_Calculator.json
```

Load restores `state`, normalizes missing fields from older saves, recalculates derived data, and makes the selected file the active Save destination for the current session.

## Fiber Assignment plan JSON

The `Fiber Assignment` tab accepts a separate, versioned plan contract. It is intentionally not a full Pole Calculator save file or an AutoProposed payload. Use `Import Fiber Plan` to load a plan generated from a Staking Sheet.

```json
{
  "format": "pole-calculator-fiber-plan",
  "version": 1,
  "project": "INTEC",
  "job": "EXAMPLE-JOB",
  "fiberSizes": { "24CT Fiber": 0.44, "MST": 0.25 },
  "messengerDiameters": { "6.6M": 0.25 },
  "rows": [
    {
      "poleNumber": "1",
      "poleId": "P1-F000001 STEEL",
      "structureId": "F000001",
      "installType": "OVERLASH",
      "messengerSize": "",
      "fiberType": "24CT Fiber",
      "mstPorts": "",
      "direction": "W",
      "neighborPoleId": "P2",
      "externalTo": "",
      "spanId": "",
      "sourceRow": 12,
      "sourcePage": 1
    }
  ]
}
```

Each row is one fiber instruction. `poleNumber` resolves `1` to the job's P1 pole when the full ID is different; `poleId` and `structureId` provide stronger identity when available. A `neighborPoleId` selects the matching physical span, while `externalTo` supports a destination outside the loaded job such as `PXX`. If no neighbor or direction is supplied, the importer uses every compatible physical span at that pole. Routes on a full-pole UG pole, or toward it, are saved and stay out of the exports while it is UG. The importer skips unresolved poles, invalid installation types, New rows without `6M` or `6.6M`, and directions that contradict modeled geometry. A strand without fiber uses `"fiberType": "Messenger only"` (or a text such as `10MM Strand`), `installType` `NEW` and any catalog `messengerSize`; `10MM` is read as `10M`. Its size is saved on that route and exported in the MR attachment, for example `6.6M 24CT Fiber (W) / 10M (E)`. Export PLA Proposed sends that size in the span's `strand` field and its diameter in `sizes.strand`; it needs an AutoProposed plugin that supports them. Identical routes are not duplicated. Overlash rows never write a new messenger size. For New rows, the import also sets the span's `attachmentTypeOverride` to `NEW` at that pole when the operator has not chosen one. Rows that were not imported stay listed in Fiber Assignment, grouped by reason, until they are dismissed or another plan or job is loaded.

Optional `fiberSizes` and `messengerDiameters` fill the global diameters, and `mstPorts` (`8` or `16`) fills each MST route. A diameter already set in the job is kept and reported as a warning when the plan differs. Importing a more complete plan again fills missing diameters and ports without duplicating routes. Plans without these fields still import, and the import message names the missing diameters or MST ports.

## Update Data

Update Data is intended for a newer Excel from the same job. It does not simply replace AppState.

Preserved user work includes matching:

- HOA changes
- Proposed values and Next Pole Proposed overrides
- Manually overridden ANC Distance values (the manual value wins over a refreshed automatic/default distance)
- Every existing Anchor and Guy: matching rows are refreshed, explicitly edited fields override Excel, and rows missing from the workbook stay because it may update a single pole
- Additional proposed ANCs and the proposed ANC size
- Notes
- Service Drop and DG edits
- Transfer to New Pole and INTEC/Olsson OPPD Re-sag Service Drop edits
- Manual/additional Proposed rows
- Fiber-tab assignments and their New/Overlash, span, fiber-type, and MST-port edits, plus the messenger size of each pole
- UG/PCO pole state, including one-span UG
- OHG, Comm Moves turned off, POF, deleted Proposed spans and the manual Proposed mark
- The chosen Environment and its clearance when the workbook has no Environment or the same one; a different workbook Environment replaces both
- attachment diameter settings
- ignored Excel Review findings

Fresh non-empty imported geometry, owners, wires, power, Environment, and source references replace their previous imported equivalents. Empty replacement cells retain the prior known calculator value only after the old and new entities match. Rows omitted by the update are not recreated unless they contain manual user work or calculation data. Fiber-bearing Make Ready references are an exception: an unmatched old fiber reference is retained for an existing pole because a partial update is not evidence of removal. A matching updated Make Ready ID or index with no fiber explicitly clears the old fiber fields. This prevents adding poles in an update from silently removing fibers on other poles while still honoring an explicit Excel removal. This also prevents removed spans from generating empty endpoint comm rows. For comms, only confirmed duplicate physical identities (same Wire ID or stable Wire Index after pole aliasing) are collapsed. A same-owner/same-span match alone is not enough to discard a cable: logical matching requires a stable Wire Index or a complete one-to-one owner/span group; ambiguous rows and omitted comms with known source data are retained, with ambiguous cases counted in `ambiguousCommRowsPreserved`. Derived values are cleared and recalculated.

`excelReviewSource` is the exception: it always stores the newly selected workbook exactly as imported, including Collection, Span, Span.Wire, Equipment, Anchor, Anchor.Guys, Make Ready, and Make Ready.Comm Transfers. This lets Excel Review report a blank or missing value even when the calculator retains an older value to avoid destructive data loss.

Every update writes a collapsed `[PoleCalc Update Data]` group to the browser console. It includes entity counts, reconciliation diagnostics, and a field-level before/after table for poles, spans, Proposed rows, comms, and power.

## Compact AutoProposed JSON

The `autoProposed` block of the [job file](integrations/JobFile.md) is the compact Web-to-plugin contract defined by `schemas/autoproposed.schema.json` and `AUTOPROPOSED_CONTRACT.md`. The page rebuilds it on every save, together with `autoExisting` and `autoMR`. Fiber Assignment and PLA Existing show `Ready` or what is missing.

AutoProposed is enabled for INTEC and Olsson OPPD. MetroNet-family profiles remain disabled until their plugin support is available. It requires at least one proposed aerial fiber, except in Olsson OPPD `OVERLASH` mode, which can be ready without adding a new fiber attachment.

All height and span-length values are whole inches. Bearings are decimal degrees.

Example:

```json
{
  "project": "INTEC",
  "sizes": {
    "messenger": 0.242,
    "fiber": {
      "144": 0.51
    }
  },
  "owner": "Wecom",
  "poles": [
    {
      "id": "P01",
      "spans": [
        {
          "to": "P02",
          "kind": "F",
          "bearing": 90,
          "length": 1500,
          "hoa": 264,
          "fiber": 144,
          "endDrop": -12,
          "nextHoa": 252
        },
        {
          "to": "P03 UG",
          "kind": "O",
          "bearing": 0,
          "length": 960,
          "ug": true
        }
      ],
      "moves": [
        {
          "owner": "CTL",
          "from": 216,
          "to": 228,
          "dg": true
        }
      ]
    }
  ]
}
```

### Sizes

- `sizes.messenger`: positive decimal messenger diameter, or `null` when the payload has no aerial fiber requiring it.
- `sizes.fiber`: map from CT count or `MST` to positive decimal diameter. Diameter is global by fiber type and is not repeated on each span.
- Only aerial spans that actually export a `fiber` count create a required size entry.

### Proposal context

- `project`: active calculator project name, such as `INTEC`, `METRONET`, or `OLSSON OPPD`.
- `workInstruction`: included for MetroNet and identifies `MIDAM`, `CSU`, or `COMED`.
- Top-level `owner`: the selected owner for the proposed fiber. It is not inferred from existing comm owners.

### Pole fields

- `id`: calculator pole identity.
- `terminalHoa`: terminal standalone Proposed height in inches.
- `spans`: outgoing geometry/proposal entries owned by that pole.
- `moves`: local communication movements.
- `anc`: enabled ANC placement instruction. `distance` is the effective reach in whole inches; `direction` is included when selected. A blank direction remains omitted instead of being guessed.
- `dgHoa`: effective down-guy attachment HOA in whole inches. When the DG HOA field is blank, the export uses Proposed, matching Make Ready.
- `riser`: actionable riser work found in the pole Make Ready. `action` is
  `place` or `raise`. A Proposed `place` carries `hoa` and `direction`; a
  Power Riser `raise` carries `fromHoa`, `hoa`, `owner`, and optional `angle`.
  Secure-only drip-loop work is not exported because it does not change riser
  placement.

When imported Make Ready Notes contain an explicit ANC placement, their distance
and direction are exported (distance converted to integer inches) unless the
operator has manually overridden either ANC field. DG HOA continues to come
from the effective ANC/DG value.

### Span fields

- `to`: linked pole identity.
- `kind`: `F`, `B`, or `O`.
- `bearing`: degrees in `[0, 360)` when known.
- `length`: whole inches when known.
- `hoa` and `fiber`: explicit aerial proposal. `fiber` is a positive CT count or `"MST"`; MST additionally exports its selected `ports` (`8` or `16`). Its diameter is read from `sizes.fiber.MST`.
- `overlash: true`: the row is marked Overlash in Excel/Fiber planning and
  reuses the selected owner's existing messenger instead of creating another.
  Its `hoa` is taken from that messenger's existing on-pole HOA, so Overlash
  does not need a separate Proposed HOA. If the selected owner has no unique
  existing messenger HOA on that pole/span, the span is not exported as a fiber
  proposal. New or blank classifications do not trigger the older fiber-only
  heuristic.
- `slack: true`: this physical span is marked Slack; the flag is exported from both endpoints so the AutoProposed plugin can apply the Slack instruction to the physical span.
- `endDrop` and `nextHoa`: optional endpoint proposal values. A Back Span must not export `endDrop`; `nextHoa` remains independent.
- `ug: true`: geometry-only underground relation; it cannot include aerial proposal fields.
- Geometry without `ug`, `hoa`, or `fiber` is a reference-only span and creates no proposed attachment.

### Movement fields

- `owner`: normalized display owner, including `CTL` abbreviation.
- `from` and `to`: whole-inch attachment heights.
- `service: true`: service/drop movement.
- `dg: true`: move matching down guy.

### UG and PCO safety

The safety policy is applied inside `compact-autoproposed.js`:

- A normal pole may export local spans, movements and terminal HOA.
- A PCO pole removes local movements, terminal HOA and local aerial proposal fields while retaining geometry-only spans without `ug`.
- A fully UG pole removes local movements, terminal HOA and local aerial proposal fields while retaining geometry-only spans with `ug: true`.
- UG takes priority when UG and PCO are both active.
- A blocked pole with no remaining geometry is omitted.
- A neighboring normal pole may still keep its own aerial proposal toward a PCO pole.

## AutoExisting JSON

The INTEC-only `PLA Existing` tab prepares the separate `autoExisting` block of the job file; it does not add loading cases to AutoProposed. It lists only poles from Excel's Collection sheet. The contract is defined by `schemas/autoexisting.schema.json`. The job-wide principal profile is recorded once at the top level; each pole entry carries its own installed year, wind speed, status, and exact case list.

- No case is selected for a pole whose year is unknown. The operator can enter the missing year in PLA Existing.
- It is not ready until every pole has a year. For 2018+ poles it also requires a pole-specific wind speed above 0 mph.
- A year before 2018 gets only the 250C Grade C case at 90 mph.
- A year from 2018 gets the job-wide Medium or Light Grade C base. Medium adds 250C (<=100 or >100 mph according to the entered speed) and 250D Grade C (30 mph, 0.25-inch radial ice); Light adds only the 250C case.
- The Grade C 250D definition is explicit in the export because the supplied PPLU/PPLE preset is Grade B or unconfigured and must not be substituted.

## Job file and automatic saving

Save chooses `<job>_Pole_Calculator.json` the first time. After that the page writes it about two seconds after the last change, and at once when the window loses the focus. It does not write while Auto Proposed or an import runs, nor text that is still being typed. A failed write is tried again after 5, 15, 30 and 60 seconds.

- Before writing, the page reads the file. If another tab or computer saved it, or it holds another job, saving pauses and the operator chooses the version. The other version stays in Versions.
- Importing a new Excel releases the file, so the new job never replaces the former one. Update Data keeps it.
- After a reload, Continue opens the last job of that tab. The browser may ask for permission after the click.
- Without the File System Access API there is no automatic saving. Save downloads the file.
- Former files without `fileVersion` open and are saved in the new format.

## O-Calc midspans

AutoProposed writes its results in `ocalc` of the job file. The page reads them when it opens the job, when the window or tab is used again and before each save, and applies only runs it has not applied. Each `Pole` → `To` pair is matched to one physical span and `MsFeet` (rounded to three decimal feet) goes to the O-CALC MS of the source pole. If `MsFeet` is absent, it converts `Ms` to decimal feet. The field remains editable; a manual value stays until a new run on that pole.

- It never creates a span, infers a connection, or fills a value for a pair not present in both.
- `Available: false`, invalid values, unmatched pairs and ambiguous matches are skipped and included in the message. The current value stays.
- A renamed pole is found through its former names. A pole that is not found is reported once.
- `Outdated` appears when the Proposed height, the next pole height or the messenger height changed after the run.
- The app's current physical span orientation may be reversed; an unambiguous reversed endpoint pair still matches, while the value remains attached to the pole named by the result.
- A span present in the calculator but absent from the results remains unchanged.

## Debug JSON

Export Debug is intentionally verbose and is available only in the local app
copy (it is hidden and blocked on the public GitHub Pages build). It contains:

- Latest Save attempt: status, timestamp, filename, save method, known location,
  stage, failure reason, fallback reason, and any warning while remembering the
  destination. A browser-selected file's full path is not exposed to the app;
  browser-download completion and its final disk location cannot be confirmed.
- Latest Load attempt: status, selected filename, picker method, failure reason,
  compatibility fallback result, and any picker/handle warning. The browser
  does not expose the full local path to the app.
- Full current state
- Entity counts
- Multiple-wire groups for the same owner identity
- Latest Update Data diagnostics
- One trace per SpanComm
- Selected remote comm
- Local and remote half-movements
- Imported, expected, stored, and displayed midspans
- Current flagging status and message
- Latest in-memory Auto Calculate trace, including the prior automatic plan,
  baseline groups, candidate order, Proposed/comm plan for every evaluated
  candidate, validation result, ranking decision, stop reason, and selected
  distribution

Use Debug JSON when a visible midspan does not match the expected endpoint movements or when duplicate/stale imported data is suspected.
