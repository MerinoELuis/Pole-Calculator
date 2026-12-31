# Pole Span MR Calculator

Pole Span MR Calculator is a static web app for reviewing poles, spans, communications, midspans, clearances and make ready from field Excel exports. It runs directly on GitHub Pages with plain HTML, CSS and JavaScript.

The calculator imports raw pole data, lets users edit existing comm heights, proposes new attachment heights by span, recalculates midspans affected by changes at either end of a span, and generates one Make Ready block per pole.

## Documentation

Start with [project context and profile matrix](docs/PROJECT_CONTEXT.md), [module dependencies](docs/DEPENDENCIES.md) and [agent workflow](AGENTS.md). See [release and independent review](docs/RELEASE.md) before publishing.

- [Architecture](docs/ARCHITECTURE.md): runtime modules, data flow, recalculation lifecycle, and extension points.
- [Data Model](docs/DATA_MODEL.md): AppState, entity ownership, identities, physical spans, and REF semantics.
- [Business Rules](docs/BUSINESS_RULES.md): formulas, matching priorities, clearances, Proposed, Auto Calculate, and Make Ready.
- [Import and Export](docs/IMPORT_EXPORT.md): accepted Excel fields, Save/Load, Update Data, AutoProposed, and Debug JSON.
- [Error Handling](docs/ERROR_HANDLING.md): error categories, warning codes, recovery, and diagnostic workflow.
- [Public API Reference](docs/API_REFERENCE.md): supported global modules and cross-module methods.
- [Test Plan](docs/TEST_PLAN.md): regression matrix, browser smoke tests, and automation still needed.
- [Excel Review](docs/EXCEL_REVIEW.md): HOA and Final PLA / MR audit stages, statuses, matching rules, and exclusions.

## Main Features

- Imports poles from the `Collection` sheet.
- Imports pole-to-pole relationships from the `Span` sheet.
- Imports wires, owners, attachment heights and midspans from `Span.Wire`.
- Imports `Attachment Size` references from the `Make Ready` sheet for proposed export data.
- Shows all poles in one editable workspace.
- Each pole can also be hidden from the workspace and restored from the Pole Index, or deleted with its connected graph data. Deleted identities remain suppressed during Update Data; both actions support `Ctrl+Z`.
- Generated `Unknown-*` poles start hidden from the workspace and remain available in the Pole Index; opening one records the user's visibility choice for Save/Load.
- Provides a collapsible left-side pole index for quick navigation without occupying workspace width.
- Calculates max heights against Low Power.
- Recalculates midspans when comms move up or down on either connected pole.
- Runs Auto Calculate in repeated passes until proposed and HOA changes stop moving.
- Separates real midspan comms from `REF` comms that only reference a connected span.
- Validates power-comm, comm-comm and bolt-bolt clearances.
- Adjusts each Proposed midspan only against comms on the same physical pole-to-pole connection.
- Generates Make Ready by pole from comm movements and proposed attachments.
- Saves and loads complete JSON job files.
- Exports a proposed JSON package intended for a future O-Calc plugin.
- Audits the imported workbook in an `Excel Review` tab after raw import or Update Data.

## Saving Work

`Save` writes a full calculator JSON named from the job, for example `JOB_Pole_Calculator.json`. The leading `EXCEL_` label and a trailing import date such as `_2026-07-13` are removed from the suggested name. In browsers that support the File System Access API, the first save asks for a file path; after that the page saves by itself in that same file. After a reload, `Continue` opens it again. Importing a new raw Excel clears the save destination, so the next `Save` asks for a new path instead of overwriting the previous job. This file is also the only one that the O-Calc plugins and AutoMR read: see [Job file](docs/integrations/JobFile.md).

`Load` always opens the `.json` file picker and restores the complete calculator state. When supported by the browser, it starts from the location of the last loaded or saved JSON. A loaded JSON becomes the active destination for later saves during that session.

`Update Data` imports a newer raw Excel file for the same job and merges it over the current workspace. A populated value from the new workbook refreshes the calculator; an empty replacement keeps the prior known value when the imported entity matches. Omitted comm rows remain when they contain imported HOA/midspan baselines or manual work, while blank endpoint helpers are discarded when the physical connection already exists. Matching HOA changes, proposed values, notes, service-drop/DG checks and manually added proposed spans are preserved. DevTools logs a reconciliation summary and field-level change table for every update.

During an update, comm rows are matched first by their complete imported identity and then by span, pole and owner. This allows a saved HOA movement to follow the same physical comm when a newer Excel changes its `Wire Id`, while stale duplicate rows are discarded before midspans are recalculated.

Pole identity uses the Collection name as the visible ID. Trailing `STEEL`, `UG`, and `PCO` tokens are ignored only while matching, so variants such as `P01-LX339927`, `P01-LX339927 STEEL`, and `P01-LX339927 STEEL UG` resolve to one physical pole instead of creating duplicate cards.

If there are unsaved changes and the page is closed, the browser shows its native leave-page warning. Browsers do not allow custom Save/Cancel buttons during tab close, so the app keeps `Ctrl+S` and the visible `Save` button as the supported save path.

## Workflow

1. Import the raw field Excel file.
2. Review imported poles, spans, power and comms.
3. Edit `Low Power`, existing comm heights, or proposed heights by span.
4. Review recalculated midspans, flagging and clearances.
5. Review the generated Make Ready for each pole.
6. Use `Save` once to choose the job file. AutoExisting, AutoProposed and AutoMR read that file.
7. Use `Load` later to continue from the saved JSON.

## Excel Review

`Excel Review` is a read-only workbook audit built from the imported source rows and the current calculated state. It runs automatically after `Import Raw Excel` and `Update Data` without changing the active tab. A partial Update Data replaces matching source rows and retains other poles in Excel Review and Pole Type Check. `Re-run Review` recalculates the job and replaces the previous review results.

Every Collection row receives an HOA Review. Final PLA / MR Review runs only when the imported workbook contains Make Ready or Comm Transfer data; a workbook without those deliverables is identified as HOA-only and shows Final Review as `N/A`. HOA Review requires exactly one Fore Span. One Back Span passes, zero produces a warning, and more than one is an error. It also checks reciprocal span relationships, Linked Collection, Environment, and INTEC wire rules. Final Review compares PLA/MRE fields, Proposed heights, final Proposed midspans, generated Make Ready structure, and structured comm transfers. It does not rerun calculator clearances or Pole Type Check.

Review results stay in natural pole/sequence order. The pole name itself is the navigation link back to its Calculator card; the rest of the review row only expands or collapses review details.

Make Ready comparison removes duplicate source instructions, recognizes CenturyLink, CTL and TELCO as the same owner, and accepts PLA/model-only slack, anchor and split-anchor instructions as supplemental work. Those model instructions are not required to have a Calculator equivalent.

Known job exceptions can be marked `Ignore` from an expanded pole review. They remain visible in gray for traceability but stop affecting review badges and summary totals; `Restore` turns the finding back on. Ignored findings are retained in the saved job JSON and through Update Data.

A terminal pole can keep a Proposed attachment even when it has no outgoing span or midspan. Its Span cell remains empty, and that Proposed is available to the preceding pole as `Next Pole Proposed` for End Drop calculation.

When `Add Proposed Span` targets an imported connection, the first Proposed reuses that physical span and its Power, length, bearing and environment data. Additional attachments remain separate Proposed rows but reference the same physical span instead of creating an unrelated blank connection.

## Excel Sheets Used

### Collection

Used to create poles and read general pole data:

- Pole ID or pole name.
- Pole height / type.
- Low Power.
- Tip and Circumference for the Pole Type Check tab.
- Critical height discrepancies are highlighted on the Pole Type Check tab and beside the affected pole in the calculator index.

Low Power is matched flexibly. The app accepts headers containing `Low Power Attachment`, plus fallbacks such as `Lowest Power` or `Low Power`.

For Metronet/MidAm, the first block of Collection `Id` is the authoritative sequence and must contain three digits plus one optional letter (`058` or `051B`). Collection `Sequence` is normalized to that format (`58` becomes `058`, and `51b` becomes `051B`) and must equal the value derived from `Id` exactly. Collection `Owner` must be `UTILITY > MidAm`: an empty value is an error, while a different populated owner is a warning.

### Span

Used to create graph connections between poles:

- Span ID.
- Source pole.
- Connected pole.
- Span length.
- Bearing angle.
- Span type.
- Environment.

Bearing is converted to a cardinal direction so span relationships are easier to read.

### Span.Wire

Used to create comm and power rows by span:

- `Owner`.
- `Attachment Height.display`.
- `Mid Span Height.display`.
- `Wire Id`.
- `Size`.
- `Construction`.
- `Insulator`.

The visible Owner/Comm value comes from the `Owner` column.

For INTEC, Self-Supporting Fiber can be marked manually with the `POF` control in the Existing Comm Movements table (normally after applying Re-sag). Marked POF rows remain visible with a `POF` badge, but they do not define the Top Comm reference and are not moved by Auto Calculate. Each pole also has a `Comm Moves ON/OFF` control: turning it off temporarily removes all stored HOA Changes from calculations without deleting them.

### Equipment

Imported as a Power Equipment section on each pole. The calculator includes power-owned:

- Streetlights.
- Transformers.
- Risers.

Communication-owned risers are excluded. Equipment heights can lower `Max Height on Pole`. INTEC keeps 40 inches below Low Power, Transformer bottoms, Streetlight drip loops and ungrounded Streetlight brackets; a grounded Streetlight bracket uses 12 inches while its drip loop remains at 40 inches. MidAm applies its dedicated streetlight bracket and uncovered drip-loop rules, while transformers and power risers use Pole Power-comms clearance.

The Equipment table also stores actions: Ground for Streetlights, Redress plus a new HOA for Transformer drip loops, and Raise plus a new HOA for Power Risers. INTEC Streetlights may also be raised independently of Ground, with a maximum increase of one foot from the imported Attachment Height; this moves their bracket and drip-loop clearance references and generates `Raise streetlight from HOA <old> to <new>.` MidAm requires every Streetlight Ground action, so it is enabled automatically and cannot be turned off; its physical bracket and drip-loop clearances still apply. Transformer and Riser work recalculates Low Power when the moved equipment was the limiting power point. Generated equipment instructions use project-specific INTEC or Metronet wording, are included in the pole Make Ready, and survive Save/Load and Update Data.

### Anchor

The `Anchor` worksheet is preserved separately for Excel Review. Each existing row is checked for non-empty Collection Id, Id, Anchor Index, Anchor Id, Type, Lead Length, Lead Length provider, bearing, pitch, Owner, and Guys. Display and raw Lead Length values are treated as alternatives for the same measurement. One review error lists every required field missing from a row.

### Anchor.Guys

Used to pre-check the `DG` box on existing comm movements. The importer matches:

- `Id` with the pole ID.
- `Owner` with the comm owner.
- `Attachment Height.display` with the comm `Existing HOA`.

When all three match, Make Ready movement lines can include `with DG`. For workbooks that label the guy as utility-owned instead of repeating the communication owner, the importer also accepts the DG when exactly one non-service communication is present at that same HOA; multiple same-height candidates remain manual to avoid assigning the guy to the wrong wire.

For `Metronet > MidAm`, utility guys must be `1/2\"` and communication guys must be `3/8\"`. Guy sizes are audited, but guy attachment heights do not impose a comm clearance rule.

`Service Drop` is shown for INTEC projects and hidden for Metronet projects. Wecom remains an INTEC proposed owner, not a separate project profile. `DG` remains available for every profile because it depends on the imported anchor/guy relationship, not on the service-drop workflow.

`Transfer to New Pole` is one manual option per physical comm at a pole, even when that comm is related to several spans. It changes the normal movement into one transfer instruction at the entered HOA Change. The previous pole's Existing HOA is not retained as a Bolt-bolt obstacle after transfer because that bolt belongs to the prior pole. For normal movements, an old HOA may be left by the moved cable but remains a historical bolt point when validating other cables. The effective transfer height still follows Comm-comm and the remaining clearances. INTEC also provides `Re-sag Service Drop` per span: for a checked service drop below `15'6"`, the calculator validates that span at `15'6"` and adds the corresponding re-sag instruction without changing the imported midspan baseline.

Communication rows use one shared `HOA Change` by default. Enable `Other HOA` in the table to expose a separate HOA Change for every span in that owner/height group; disabling it collapses the group back to one shared value.

INTEC UG replaces the pole MR with the standard six-line decision block. Pole Actions provides a large `UG Make Ready` editor already populated with that template. Connected Fore/Back/Other Span instructions extract only the reason from its `Unable to attach due to ...` line and format it as `due to on adj pole <reason>`. Fore Span and Back Span connections toward an adjacent UG pole enable their riser automatically. On a normal pole, the `Riser` action beside UG/PCO can also add or remove riser MR manually without requiring an adjacent UG pole. The control is disabled when that same pole is UG or PCO, and no riser is added to its replacement block. A generated riser is placed one foot below the primary Proposed and remains the final Make Ready instruction. Its direction uses the saved user selection first, then imported Make Ready/IO, and finally the primary Proposed/UG span direction for both Fore Span and Back Span. `Riser Direction` remains editable.

### Make Ready

Used as imported reference data, not as the final generated Make Ready. The app reads:

- `Attachment Size`, such as `6.6M 24CT Fiber (E/W)`.
- Attachment type.
- Attachment height.
- Proposed midspan.
- Reference notes.

The AutoProposed data preserves the raw attachment size and also breaks it into messenger, fiber and direction fields.

For INTEC jobs, detected fiber counts such as `12CT`, `24CT`, `72CT` and `144CT` create a `Fiber` configuration section. The user can enter one messenger diameter and a separate fiber diameter for every detected fiber count. These values are saved with the job and exported in the top-level `attachmentSizes` object of the AutoProposed JSON.

## Calculation Rules

### Existing Comm Movements

Each existing comm can have a `HOA Change`. When a height changes at one end of a span, the span midspan is recalculated with half of that movement.

Example:

- If a comm moves from `20'` to `19'`, the movement is `-12"` and the midspan drops `6"`.
- If the comm on the other pole moves from `20'` to `21'`, the movement is `+12"` and the midspan rises `6"`.
- If both ends move, both effects are applied to the midspan.

Comms without their own imported midspan can show as `REF`. That means they belong to the connected span, while the real midspan comes from the other end.

MidAm is an explicit exception for Back Span rows that contain their own measured `Span.Wire` midspan. The row remains labeled `REF` so it is not proposed twice, but its displayed midspan is recalculated from movements at both physical endpoints. Reciprocal Fore/Back rows are matched by their pole pair even when their Span IDs and Wire IDs differ.

### Proposed by Span

`Proposed by Span` is only used for spans that have real midspan data or manually added proposed spans. Imported Power midspan counts as real data even when that span has no communication wire rows. This keeps valid power-only Fore Spans available while avoiding backspans, truly empty spans, and duplicate physical connections.

End Drop is calculated from the local Proposed value and the Next Pole Proposed value when available.

### Clearances

Editable clearance values control these checks:

- `Pole · Power-comms`.
- `Pole · Comm-comm`.
- `Pole · Bolt-bolt`.
- `Midspan · Power-comm`.
- `Midspan · Comm-comm`.

`Metronet > MidAm` also exposes:

- `Pole · Streetlight bracket-comm` (`20\"`).
- `Pole · Streetlight drip loop-comm` (`12\"`, treating drip loops as uncovered).

The pole maximum is the lowest ceiling produced by Low Power and supported Power Equipment. MidAm crossing defaults are `23'6\"` for railroad, `15'6\"` for truck/vehicular areas, `9'6\"` for pedestrian areas, and `14'` over water not suitable for sailboats.

INTEC/Wecom requires `O-CALC MS` to be entered manually; span length and imported comm midspans never populate it automatically. Metronet/MidAm can derive a blank Proposed midspan base: if that physical span has comm midspans on either directed side of the same pole pair, the calculator uses the highest comm midspan plus `12\"`. If it has none, it subtracts estimated sag from Proposed HOA using `1 ft` per `100 ft` of span after rounding length to the nearest `50 ft` (`100 ft -> 12\"`, `150 ft -> 18\"`, `200 ft -> 24\"`, `250 ft -> 30\"`). A manually entered O-CALC MS remains authoritative in both profiles.

Between comms on the pole:

- Different owners use `Pole · Comm-comm`.
- The same owner uses `Pole · Bolt-bolt`.

Proposed attachments also check against existing attachment points. A proposed height may reuse an exact existing HOA only when that existing comm was moved away. It cannot land inside the bolt-bolt restricted zone around existing attachment points.

### Low Power at Midspan

The app calculates `Max Height at MS` from the lowest power midspan on the span minus `Midspan · Power-comm`.

For INTEC, when a proposed adjustment is specifically required by Low Power at midspan, the Make Ready can include:

`Ensure min 30" to low power at midspan.`

For Metronet, the proposed midspan is not automatically adjusted down for this rule and that Make Ready line is not generated. The clearance violation remains visible so it can be solved by lowering the affected comms.

## Rule Table

| Rule | Default | Applies To | Result |
| --- | --- | --- | --- |
| `Pole · Power-comms` | `40"` | comms and proposed on the pole | Defines `Max Height on Pole`. |
| `Pole · Comm-comm` | `12"` | different-owner comms on the pole | Prevents comms from being too close on the pole. |
| `Pole · Bolt-bolt` | `4"` | same-owner comms, proposed-to-proposed, and existing bolt points | Prevents bolts from being too close. |
| `Midspan · Power-comm` | `30"` | comms and proposed at midspan | Defines `Max Height at MS`. |
| `Midspan · Comm-comm` | `4"` | comms and proposed at midspan | Keeps vertical separation between cables. |
| `Environment` | by span | comms and proposed at midspan | Prevents values below the environment minimum. |
| Comm order | by heights | existing comms on the same span | Prevents cables from crossing between pole and midspan. |
| `Top Comm` / `Low Comm` | configurable | proposed on pole and midspan | Forces proposed to stay on the configured side of existing comms. |

For `Proposed` on the pole:

- It must always keep `Pole · Comm-comm` from existing comms.
- It may share the exact same height as an existing attachment only when that comm has been moved away.
- Separate proposed attachments on the same pole use `Pole · Bolt-bolt`.

## Proposed JSON Export

The `Export Proposed` button creates a `.json` package for downstream O-Calc automation. It includes:

- A compact `poles[]` list grouped by Pole ID.
- A top-level `attachmentSizes` catalog with the configured messenger size and one size per detected fiber count.
- For each pole, sibling `proposed[]`, `attachments[]` and `spans[]` collections.
- Proposed, End Drop and Next Pole Proposed values grouped under the pole that owns the proposal.
- Outgoing spans with usable length, bearing or direction data.
- Comm-only Make Ready lines grouped under the same pole.
- Make Ready `Attachment Size` data needed by O-Calc, including messenger, fiber and direction.

The proposed export intentionally omits internal app IDs such as `spanId` and avoids repeating environment or Low Power clearance fields that O-Calc does not need for placing the proposal.

`Export Debug` creates a separate diagnostic JSON when the app is running locally. It contains the full calculator state, multiple-wire groups for the same owner, the result of the latest Excel reconciliation and one midspan trace per comm showing the imported value, local half-movement, selected remote comm, remote half-movement, expected result and displayed result. The diagnostic export is hidden on the public GitHub Pages build.

## Main Files

- `index.html`
- `css/styles.css`
- `js/core/` — state, compatibility, history, persistence, profiles and deployment metadata
- `js/domain/` — height math, pole resolution, span/comm calculations and graph helpers
- `js/rules/` — Auto Calculate search, Make Ready and validation rules
- `js/import/` — workbook normalization, import, review and Update Data reconciliation
- `js/export/` — Excel, JSON and compact AutoProposed exports
- `js/ui/` — app coordinator, rendering, controls, dialogs, theme and post-render behavior
- `libs/xlsx.full.min.js`
- `docs/ARCHITECTURE.md`
- `docs/DATA_MODEL.md`
- `docs/BUSINESS_RULES.md`
- `docs/IMPORT_EXPORT.md`
- `docs/ERROR_HANDLING.md`
- `docs/API_REFERENCE.md`
- `docs/TEST_PLAN.md`
