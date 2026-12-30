# Business Rules

Start with the [project matrix](PROJECT_CONTEXT.md) for scope. Shared calculations live in `js/domain/clearance-rules.js`, solver logic in `js/rules/auto-calculate-solver.js`, and wording in `js/rules/mr-logic.js`. Project defaults are distinct from the active job's settings.

## Height Arithmetic

All heights are parsed to integer inches before calculations. Decimal feet are rounded to the nearest inch. Final half-movement results are also rounded with `Math.round()` before display.

A typed height that is negative or above 150' is rejected with a warning and the previous value stays. Stored and imported values are not changed.

## Derived Pole Limits

```text
Max Height on Pole = Low Power on Pole - Pole Power-comms clearance
```

When a Primary power row is present, every communication must also remain
`43"` below the lowest Primary attachment. The resulting Primary ceiling is
combined with the normal Low Power and Equipment ceilings, and the lowest
ceiling controls `Max Height on Pole` in either Top Comm or Low Comm mode.

For Metronet/MidAm, the final maximum is the lowest available ceiling:

```text
Low Power ceiling        = Low Power - 40"
Streetlight bracket      = Bottom Height - 20"
Uncovered drip-loop      = Drip Loop Height - 12"
Max Height on Pole       = minimum available ceiling
```

Unitil evaluates every transformer and streetlight height with its own clearance; see [Unitil](projects/UNITIL.md).

MidAm comms and Proposed must also remain at least `3"` from imported MidAm utility guy attachment heights.

The highest and lowest effective comm heights use per-span `Other HOA` when present; otherwise they use `HOA Change`, then `Existing HOA`. An `Other HOA` value is the direct target height for that communication and drives midspan movement, clearance, and MR text. Each pole has one Comm Moves toggle: when off, stored HOA Change values remain visible but calculations use the imported Existing HOA values; an explicit `Other HOA` remains an override. Entering a change turns the toggle on; clearing the last change turns it off. In INTEC, Self-Supporting Fiber is eligible for the manually activated `POF` control (normally after Re-sag). A marked POF stays visible but does not define Top Comm or Low Comm for Proposed placement.

## Derived Midspan Power Limit

The calculator selects the lowest valid power midspan on a span.

```text
Low Power at MS = minimum effective power midspan on the span
Max Height at MS = Low Power at MS - Midspan Power-comm clearance
```

The imported power Midspan remains the baseline. A Power HOA Change moves that
wire's calculated Midspan by half of the local attachment delta and half of a
matching remote endpoint delta on the same physical span.

For INTEC, a Primary power midspan uses the separate `33"` Primary-to-comm
clearance. When a span has a Primary midspan, its resulting ceiling is also
considered and the lower of the applicable power ceilings controls.

If no power midspan exists, `Max Height at MS` remains blank and the status reports missing power data rather than inventing a limit.

## Pole Type Check Severity

An active Birthmark is authoritative for Pole Type Check in every project when the row has a valid Tip. It makes the row `OK` despite missing Circumference or a mismatching/missing imported type, class, or height. A missing or invalid Tip remains an issue even when Birthmark is active. Without an active Birthmark, pole height issues are critical when the imported row has a missing Tip, a calculated height without a reference-table row, or a calculated height that differs from the imported pole type. Class-only differences remain review warnings. Critical height issues appear on the `Pole Type Check` tab and beside the affected pole in the calculator index; they are also included by the `Flagged only` filter.

The `Fiber Assignment` and `PLA Existing` tabs are visible only for INTEC, in that order after `Pole Type Check`. Fiber Assignment contains Make Ready and fiber proposal tools; `PLA Existing` lists only poles present in the Excel `Collection` sheet. A warning icon appears next to years 2018 or later. This reminder does not affect Height/Class calculations, row status, severity, or their counts. If Excel has no year, the operator enters it in `PLA Existing`; no loading is selected until the year is known. Export is blocked until every listed pole has a year and each required wind speed is supplied.

Fiber Assignment lists the poles present in the loaded job, in natural numeric order; generated `Unknown-*` endpoints and external PXX destinations are not selectable job poles. The assignment table lists every job pole before a fiber plan is imported: a pole without routes shows a blank line with its `+` button, and a full-pole UG pole shows no button. These lines are display only; they are not counted, saved or exported. Full-pole UG poles remain visible but cannot be selected for aerial fiber. `Import Fiber Plan` does save the plan's routes on a full-pole UG pole and toward it: the table lists them as `UG · not exported`, they are not counted, and no export carries their fiber while the pole is UG; they become normal routes when UG is removed. PCO poles take fiber like any other pole; span-only UG work does not hide other aerial spans. Select All, Select None, and Invert Selection operate only on eligible aerial poles. The operator selects one or several poles, an install type, a messenger when the install type is New, and a fiber type. The messenger catalog is `6M` (0.242), `6.6M` (0.25), `10M` (0.306), `12.5M` (0.343), `20M` (0.444), and `25M` (0.519). New fiber is allowed only with `6M` or `6.6M`; a strand without fiber (`Messenger only`) accepts any catalog size, is always New, and keeps its size on its own route so the pole can use another messenger for its New fiber; Overlash adds fiber only and does not create a new messenger. Each selected pole receives a separate route for every real modeled physical span connected to it, with direction derived at that pole; when a source row has no direction, all real connected spans receive their calculated directions. No assumed or Unknown connection is created automatically. The Span selector of each route offers every aerial span connected to the pole, including one that ends at an `Unknown-*` point, also when the plan sends the route outside the job (such as `P12`); the direction follows the chosen span. The outside destination is remembered: it can be selected again, `Export MR` keeps it as `to`, and importing the plan again does not duplicate the route. A span already used by the same fiber on that pole is refused with a warning. The operator may add another fiber type later, then edit the type/install row-by-row, which supports mixed assignments such as `6.6M 144CT Fiber (W) / 6.6M 24CT Fiber (E)`. Identical pole/span/direction/fiber routes are deduplicated. Different fiber types on the same pole/span/direction are marked for review and cannot export until resolved. Backspan assignments remain on their physical backspan and are never moved to another direction. Messenger choice is per pole; diameters for the messenger sizes and fiber types actually used are staged and committed by Apply Global Diameters. A global New/Overlash action applies route overrides to current job routes and saves the default for newly created routes; row-level edits remain available. Messenger-only routes must remain New. Saved outside-Collection PXX routes remain supported and editable, but no group-add panel creates new ones. `Export MR` is separate from AutoProposed and carries per-pole messenger when needed, a synthesized direction-aware attachment string, global diameter maps, route/install data, generated notes and optional aerial HOA and Midspan in integer inches. Full PCO and UG omit both heights. On each pole, Overlash takes precedence over New; otherwise the pole exports as New when all its routes are marked New. A New route whose span the Calculator resolves as Overlash is listed in a notice at the top of the tab; it is a warning and does not change either value or block an export. `Import Fiber Plan` prevents it: it sets `Attachment Type` to New on every New span without a type of its own, and never replaces a type chosen by the operator.

### INTEC PLA Existing Load Cases

`AutoExisting` is a separate export from `AutoProposed`; each loading record is attached to a pole and its `Year Installed`.

- Before 2018: use `NESC 23 Ext Wind (250C) Grade C (<= 100 mph)` at 90 mph.
- 2018 or later: use the job-wide `Loading Principal` setting, which defaults to `NESC Medium (250B) Grade C` and may be switched once for the whole job to Light. Medium adds both 250C and the 250D Ext Wind & Ice case; Light adds only 250C.
- For 2018+, use the positive wind speed entered per pole: 250C Grade C <=100 mph through 100 inclusive, otherwise >100 mph.
- The 250D case is explicitly Grade C with 30 mph wind and 0.25-inch radial ice. Do not substitute the available Grade B preset.
- The Medium/Light principal is global to the job; year and wind speed remain associated with each pole.

### INTEC Existing Insulator Sides

`PLA Existing` groups existing insulators into sets of poles, from the Excel `Span` and `Span.Wire` sheets. The operator checks the photos and chooses one physical side per insulator type for each set; AutoExisting converts it on each pole.

- A set joins poles connected by a span that carries the same insulator type (and the same owner for Three Bolt) with directions within 30 degrees. Every type on that line shares the set. Crossing lines on one pole stay separate, and a line that turns is split at 60 degrees.
- The operator can add, remove or join poles and sets in compatible directions. An edited set keeps its poles until Reset sets. A pole that needs another side is removed to its own set.
- Center Pin: only for a normal crossarm with three conductors on Pin insulators. It moves 18 in toward the chosen side; outer pins and extensions stay.
- Suspension and Spool: the chosen side becomes Street or Field for each rotation. Inline is available for taps.
- Three Bolt: one side for all owners of the set. Proposes the side already chosen for Suspension or Spool, marked `Same as power`; if those disagree nothing is proposed. A chosen side replaces it.
- A pole opposite to both of its neighbors is marked `Check`. Nothing is corrected automatically.
- Single Bolt: one job-wide option, on by default, sets it to Inline facing its span. One that holds spans in several directions is split, one per direction.
- Deadend and J-Hook are not listed or changed. A line without a side does not block the export.

## Existing Comm Midspan

The baseline belongs to the current SpanComm row:

1. Use its imported `midspan`.
2. Use its `ocalcMS` only as a compatibility fallback.
3. Never borrow a baseline from an unrelated span or another pole.

The movement formula is:

```text
local movement  = effective local HOA - local Existing HOA
remote movement = effective remote HOA - remote Existing HOA

calculated midspan = imported midspan
                   + local movement / 2
                   + remote movement / 2
```

Wire IDs are preferred when they uniquely identify opposite ends. Otherwise,
only exact-compatible cable types may match. A measured Midspan on one endpoint
ranks against original Existing HOA at the other; tied rows with equal movement
are interchangeable. The calculator shows Match Cables only when an unresolved
tie or count mismatch could change a Midspan, and blocks that result until the
operator confirms reciprocal, one-to-one pairs. With no Midspan source on
either endpoint, it uses a stable order and does not block. Confirmed links are
saved with the job and reused after Update Data when their rows are reconciled.

For CSU, when an imported communication Midspan exists on the Fore Span, that
calculation remains active after either endpoint is raised or lowered. The
Proposed Midspan is placed 12 inches below the lowest resulting communication
Midspan; a Back Span Midspan is not borrowed for this decision. If the Fore Span
has no communication Midspan, CSU estimates sag at one foot per 100 feet of span
(rounded to the nearest 50-foot bucket) and permits the environmental floor to be
9'6".

Example:

- Imported midspan: `18'`
- Local movement: `20'` to `19'` = `-12"`, contributes `-6"`
- Remote movement: `20'` to `20'8"` = `+8"`, contributes `+4"`
- Result: `17'10"`

## Remote Comm Selection

The opposite endpoint is resolved only on the same physical pole pair and the
opposite Fore/Back representation when one exists. A cable can match only the
same normalized owner and exact cable type/size; Telco, CATV, service drops,
bundles, and fiber are never interchangeable. A unique shared `wireId` is the
strongest identity. If IDs are unavailable or differ, the remaining compatible
cables are ranked one-to-one:

1. If exactly one endpoint has imported Midspans, sort that endpoint's
   measured Midspans highest-to-lowest and the other endpoint's original
   `Existing HOA` highest-to-lowest.
2. If both endpoints have Midspan values, do not use the duplicate Midspans as
   a second ranking signal; pair by original `Existing HOA` instead.
3. If neither endpoint has a Midspan baseline, use a stable one-to-one order
   by original `Existing HOA` and row identity; there is no Midspan calculation
   to block.

Equal-height attachments are interchangeable when their movement effect is
also equal. A Match Cables warning is reserved for a tie or count mismatch that
could change a calculated Midspan. The matching dialog can also be opened at
any time from the pole header; it defaults to the Fore Span, allows span
switching, and omits a Midspan column for an endpoint with no source value.
Manual links remain reciprocal, one-to-one, type-safe, and preserved by
Save/Load and Update Data reconciliation.

## Midspan Display and Validation Source

For a non-REF comm, the UI and Comm-comm MS validation select the first valid value in this order:

1. Fresh `calculatedMidspan` from the current recalculation.
2. Stored `finalMidspan`.
3. Stored `msProposed`.
4. Stored `calculatedMidspan`.
5. Imported `midspan`.
6. Legacy `ocalcMS`.

Using the same priority prevents the table from displaying one value while flagging another stale value.

## REF Rules

| Span type | Own midspan | Behavior |
| --- | --- | --- |
| Back Span, INTEC | missing or present | REF for current calculations. An imported value can remain visible for inspection. |
| Back Span, MidAm | missing, reciprocal physical span measured | Calculates from the measured row on that same pole pair for endpoint/proposed math, but remains a REF row and does not display a duplicate Midspan at the receiving pole. |
| Back Span, MidAm | missing on both directions | REF with no calculated midspan. |
| Back Span, MidAm | present | Remains labeled REF, but its own imported baseline is recalculated from both endpoint movements. |
| Other | missing | REF. No calculated midspan or Other Pole HOA. |
| Other | present | Real midspan row; calculations and flagging apply. |
| Fore Span | missing | Editable so the user can create the midspan. |
| Fore Span | present | Real midspan row; calculations and flagging apply. |

For INTEC, Excel Review warns when either a communication or power `Span.Wire` row contains a Back Span Midspan. The expected workbook input is an empty Back Span Midspan; the warning does not apply to Metronet.

For `Proposed by Span`, a valid imported Power midspan also counts as real midspan data. This allows a Fore Span to be proposed when it contains Power clearance data but no communication rows in `Span.Wire`.

Only a `Fore Span` directed from the current pole is eligible automatically
for `Proposed by Span`. `Other`, `Back Span`, and generated `Unknown-*`
relationships remain reference/manual. The user can still create a manual
Proposed row when an exception is required.

Deleting an imported Fore Span from `Proposed by Span` suppresses only its
proposal row. The physical span, comms, power, and graph relationship remain
in state. Adding the same Proposed span manually removes that suppression.

## Comm Flagging

One compact comm flagging field combines these checks:

1. Midspan is not below Environment clearance.
2. Midspan does not exceed Max Height at MS.
3. Regular comms on the same `spanId` keep Midspan Comm-comm clearance, including separate wires from the same owner. Service Drops are excluded from this 4-inch spacing and crossing-order check; their Midspan still must satisfy Environment and Low Power limits.
4. When the Proposed Midspan is auto-adjusted to preserve 4 inches from a communication Midspan, Service Drops are not used as the reference. For example, a Service Drop at `16'` does not push a manually entered Proposed Midspan of `15'10"` up to `16'4"`.
5. Comm order at the pole and midspan does not reverse, preventing cable crossings.
6. Top Comm mode leaves room above the highest comm midspan for Proposed.
7. Effective HOA does not exceed Max Height on Pole.
8. Different owners keep Pole Comm-comm clearance.
9. Same owners keep Pole Bolt-bolt clearance.
10. New movement bolts keep Bolt-bolt clearance from previous Existing HOA points.

MidAm environment defaults are profile-specific: railroad `23'6"`; truck traffic, parking lots, alleys, farms and along-road spans `15'6"`; pedestrian-only areas `9'6"`; and water without sailboats `14'`.

## Power Equipment and Pole Maximum

The `Equipment` sheet contributes only rows owned by Utility/Power and categorized as Streetlight, Transformer, or Riser. Communication risers do not participate.

1. INTEC keeps `40"` below Low Power, Transformer Bottom Height, Streetlight drip loops, and ungrounded Streetlight brackets. The configurable `Streetlight bracket-comm` value defaults to `40"`.
2. An INTEC grounded Streetlight bracket uses the separate configurable `Streetlight bracket-comm (Grounding)` value, defaulting to `12"` to comm. The existing Ground checkbox selects this rule; grounding changes only the bracket rule, while its drip loop still keeps the normal `40"` Power clearance.
3. MidAm Streetlights use only `Attachment Height - Streetlight bracket-comm`; Bottom Height and Drip Loop Height are invalid MidAm fields and are reported by Excel Review.
4. MidAm Transformers and Power Risers subtract Pole Power-comms clearance from their lowest imported physical height.
5. `Max Height on Pole` is the lowest result from Low Power and every applicable Power Equipment row.

### Power Equipment Actions

1. Every MidAm Streetlight has mandatory `Ground`: import and recalculation activate it automatically, the UI cannot disable it, and MR adds `MNT GROUND STREETLIGHT`.
2. Grounding does not invent a vertical height or remove physical clearances. MidAm applies the Attachment Height clearance; Bottom Height and Drip Loop Height are not used.
3. Transformer `Secure` requires a manually entered New HOA. INTEC adds `Secure transformer drip loop to HOA <height>.`; Metronet adds `POWER REDRESS TRANSFORMER DRIP LOOP TO HOA <height>.`
4. Streetlight `Ground` adds `Install flex conduit to STLT circuit. bond STLT housing to pole GRND/NEUT.` for INTEC, `MNT GROUND STREETLIGHT` for Metronet, and `OPPD GROUND STREETLIGHT` for Olsson OPPD.
5. ComEd Streetlight `Ground` is optional and does not generate an MR until the operator activates it manually.
6. Power Riser has independent `Raise` and `Secure` actions. `Raise` requires a New HOA above the imported attachment and adds the riser movement (`Raise APS riser from HOA <old> to HOA <new>.` for INTEC, or `AT HOA <old> RAISE POWER RISER TO HOA <new> DUE TO CLEARANCES.` for Metronet). `Secure` adds `Secure riser drip loop to HOA <effective riser HOA - 8\">.`; when Raise is inactive or invalid, the imported attachment HOA is used. Transformer uses a `Secure` action with a manually entered New HOA.
7. INTEC Streetlight `Raise` is independent of `Ground`. New HOA must be above Attachment Height and no more than `12"` higher. The bracket, bottom, and drip-loop references move by the same delta, and MR adds `Raise streetlight from HOA <old> to <new>.`
8. Metronet MidAm Streetlight `Raise` is also independent of mandatory `Ground`. New HOA may be up to `12"` above Attachment Height, and MR adds `AT HOA <old> RAISE STREETLIGHT TO HOA <new> DUE TO CLEARANCE VIOLATIONS.`
9. A valid Transformer/Riser/Streetlight target replaces that equipment height in its pole-clearance calculation.
10. When the moved equipment supplied the imported Low Power, the target becomes effective Low Power. If several equipment rows share that limiting height, all must be moved before a higher Low Power can replace it.
11. Power wire `Attachment Height` and imported `Midspan` remain source values. A per-wire `HOA Change` is a target height; the local and uniquely matching remote endpoint movements each adjust that exact wire's Midspan by half their height delta. `Max Height at MS` recalculates from the adjusted power Midspan, and Primary attachment changes also update the pole Primary ceiling. Unrelated spans never contribute movement.
12. Disabling an optional action restores calculation from `metadata.lowPowerBaseline`. Updating Excel refreshes that baseline but preserves matching user actions.

## MidAm Collection Identity

1. Sequence contains three digits and may end with one letter.
2. Numeric Excel values are left-padded before validation, so `58` is treated as `058`.
3. Letter suffixes are case-insensitive and normalized to uppercase, so `51b` is treated as `051B`.
4. The first block of Collection `Id` must independently use the same `000` or `000A` format.
5. The normalized Sequence and first Id block must be exactly equal; `058` does not match `058A`.
6. Collection Owner must be `UTILITY > MidAm`; empty is an error and another populated owner is a warning.

A Service Drop does not create or receive Pole Bolt-bolt violations. For the same owner it may reuse the same bolt or sit within the normal Bolt-bolt clearance zone. Its Existing HOA also does not reserve a Bolt-bolt exclusion point for Proposed. Proposed, New or Overlash, also needs no Pole Comm-comm clearance from a Service Drop of the selected Proposed Owner and may share its HOA; another owner's Service Drop still requires Comm-comm clearance. This exception is exclusive to rows marked `Service Drop`; `DG` alone does not qualify. Service Drops are also excluded from the 4-inch Midspan comm-comm and crossing-order checks; their Midspan remains subject to Low Power and Environment limits.

When `Transfer to New Pole` is active, the old `Existing HOA` bolt belongs to the prior pole and is excluded from Bolt-bolt checks on the destination pole. The transferred comm's effective HOA remains subject to Comm-comm and every other applicable clearance.

### Transfer and Re-sag Controls

`Transfer to New Pole` is available for every project profile and is controlled once per physical comm at a pole. The value is synchronized across that comm's span relationships for persistence, but it generates only one Make Ready instruction. When the comm has an HOA movement, it replaces the normal raise/lower or relocate instruction with:

```text
Transfer <owner> to new pole at HOA <HOA Change> [with DG].
```

`Re-sag Service Drop` is available for INTEC and Olsson OPPD and only applies to a row marked `Service Drop`. The target is the span's Environment Clearance in INTEC (for example `9'6"` for Pedestrian or `18'` for Highway) and `15'6"` in Olsson OPPD, or in INTEC when the environment has no fixed clearance. If its original calculated midspan is below the target, the effective midspan used by display and validation becomes the target without overwriting the imported baseline. Other Power, Comm-comm, and crossing checks still apply at the adjusted height. The generated Make Ready line is:

```text
Re-sag <owner> comm drop <direction>, ensure <target> at midspan.
```

Drops of the same owner share a line only when their target is the same.

Automatic `Overlash <owner> at HOA ...` Make Ready lines are temporarily suppressed while pole/span matching and target-height resolution are corrected. Imported Overlash references and proposal calculations remain available.

Service Drop relocations never include `with DG`, and compact AutoProposed movement payloads never set `DG` for a service drop, even if imported data has a down-guy flag on that row.

Comm-comm MS comparisons are restricted to the same `spanId`. The message includes the physical span label, both owners, both midspans, calculated separation, and required minimum.

## Proposed on the Pole

Proposed Flagging checks:

- Proposed must not exceed Max Height on Pole.
- Top Comm mode cannot place Proposed below Top Comm.
- Low Comm mode cannot place Proposed above Low Comm.
- Proposed keeps Pole Comm-comm clearance from effective comm heights.
- Proposed keeps Pole Bolt-bolt clearance from every Existing HOA point.
- Proposed attachments on the same pole keep Bolt-bolt clearance from one another.
- An exact occupied HOA is allowed only after the existing comm at that height has moved away.

## Proposed Midspan

The Proposed MS base is `O-CALC MS`, with imported `proposedMidspan` as fallback. The value is evaluated only against comm midspans from the same physical pole-to-pole connection. Unrelated spans on the same pole are excluded.

For INTEC/Wecom, both fields remaining blank means MS Proposed and Adjusted Final MS remain blank until the user enters `O-CALC MS`.

For Metronet/MidAm, when both fields are blank the base is calculated automatically:

1. If the physical span contains one or more comm midspans, use the highest comm midspan plus `12"`. MidAm checks both directed rows of the same pole pair because the measured value may live on the reciprocal Back/Other span.
2. Otherwise, subtract estimated sag from Proposed HOA.
3. Round span length to the nearest `50 ft` before estimating sag at `1 ft` per `100 ft`: `100 ft -> 12"`, `150 ft -> 18"`, `200 ft -> 24"`, and `250 ft -> 30"`.
4. Existing MS adjustment and flagging rules run after this base is obtained.

The imported communication Midspan field remains blank when the workbook does not provide a measured Midspan; the fallback above is only a calculator Proposed-MS result.

In Top Comm mode:

```text
minimum Proposed MS = highest applicable comm MS + Midspan Comm-comm clearance
```

In Low Comm mode:

```text
maximum Proposed MS = lowest applicable comm MS - Midspan Comm-comm clearance
```

The Max Height at MS is then checked. The Environment minimum is checked as a
validation floor, but it is not used as an automatic Proposed MS target. A
Proposed value below the environment minimum remains at its calculated height
and is reported as a visible clearance issue.

- INTEC can cap Adjusted Final MS to Max Height at MS and generates the low-power Make Ready reminder when applicable.
- Metronet does not silently cap this value. The violation stays visible and must be solved by lowering comms.

`MS Flagging` reports the Proposed midspan adjustment/result. `Proposed Flagging` reports pole-side Proposed placement rules.

## End Drop and Next Pole Proposed

```text
End Drop = Next Pole Proposed - local Proposed
```

Next Pole Proposed selection:

1. Keep a manually edited value when `nextPoleProposedAuto` is false.
2. Otherwise find the first non-additional forward Proposed owned by the connected pole.
3. If none exists, use that pole's `standaloneProposedHOA`.
4. If no value exists, leave Next Pole Proposed and End Drop blank.

Overlash spans use neither value: both are cleared, and their columns are hidden when every span shown at the pole is Overlash. New spans at the same pole keep them. `Adjusted Final MS` follows the same display rule, because Overlash uses `MS Proposed` without adjustment; clearance violations at midspan are still reported in Flagging.

Editing Next Pole Proposed locally does not change the Proposed value on the connected pole.

## Multiple Proposed Attachments

Only one Proposed may be added from a pole to a given connected pole. The first proposal on an imported connection reuses the physical span, regardless of which endpoint is stored as `fromPole`; attempting to add a second proposal to the same pole pair is blocked, and a pole cannot be proposed to itself. The opposite endpoint may have its own pole-side proposal. Existing or imported additional Proposed rows retain `sourceSpanId` so geometry, Environment, and power limits come from the same physical span.

Only the first non-additional Proposed at the next pole is used automatically for the preceding pole's End Drop.
AutoProposed must not export `endDrop` on a Back Span, even if a stale or manual End Drop value remains in that span's calculator state. `nextHoa` remains independent and may still be exported.

## Auto Calculate

Auto Calculate supports both `TOP_COMM` and `LOW_COMM`.

The ideal Proposed height is:

```text
TOP_COMM: Proposed = Top Comm + Pole Comm-comm
LOW_COMM: Proposed = Low Comm - Pole Comm-comm
```

For TOP COMM, the ideal is the first operational candidate. If the direct
position does not fit the pole, the solver lowers only the automatic comms that
occupy the required stack space; Midspan and Environment findings remain visible
but do not reject this pole-first arrangement.

During one Auto Calculate run the solver:

1. Recalculates the current state.
2. Visits each eligible aerial pole.
3. Groups duplicate span relationships representing the same physical comm.
4. For TOP COMM, first tries the direct height above Top Comm. If that height does not fit the pole, it uses the highest legal Proposed position and lowers only the automatic comms needed to make room.
5. Builds a clearance-aware stack for TOP COMM or LOW COMM.
6. Preserves user-entered HOA Change and Proposed values.
7. Applies each candidate to a clean state copy and runs the existing pole and Proposed validations. TOP COMM keeps Midspan calculations for display and trace information, not as a rejection condition.
8. Accepts the first TOP COMM candidate that satisfies the pole-side rules.
9. Processes every pole once. A later connected change retries only a previously processed pole that now has a violation or may remove an automatic movement, with at most three evaluations per pole.

Before a retry, the pole's previous `AUTO` Proposed and HOA Change values are
removed from its baseline. Candidate geometry starts from imported Existing
HOA values, while manual changes remain locked. TOP COMM does not create an
automatic Midspan-driven minimum stack.

Environment and Power MS shortfalls are not converted into automatic comm
movements by the TOP COMM pole-first solver. They remain visible for review
after the pole-side arrangement is accepted.

Candidate priority is strict and lexicographic:

1. Result category.
2. Number and total shortfall of pole violations.
3. Number of comm groups moved.
4. Total movement in inches.
5. Distance from the ideal Proposed height.

Result categories:

- `SAFE`: the pole-side rules comply. TOP COMM may still show Midspan findings for review.
- `BEST_AVAILABLE`: a pole-compliant partial result used by LOW COMM or legacy analysis.
- `CRITICAL`: no pole-compliant aerial arrangement was found; the best evaluated arrangement is retained.
- `MANUAL`: required pole data is missing.
- `SKIPPED`: no eligible Proposed span exists or the pole is already UG/PCO.

A pole-compliant TOP COMM arrangement is accepted even when Midspan findings
remain visible. The solver never accepts a height when it creates a pole,
power, bolt, or communication-spacing violation.

UG and PCO remain operator decisions. For INTEC, a non-SAFE result recommends review for UG or PCO but never activates either option automatically. Existing Streetlight Ground/Raise, Transformer Secure, Power Riser Raise/Secure, Re-sag and Transfer actions remain user-controlled; when active, their effects participate in normal recalculation and candidate validation.

## Make Ready

Generated Make Ready is one block per pole. Imported Make Ready is reference data only.

Normal ordering:

1. In INTEC only, on a pole without UG All or PCO, if any power-owned Anchor (Utility, Power or APS; never communication or unknown owner) has `Groundline Violation (<6" or >18")` set to Yes: `APS replacing the anchor due to it being set improperly.` This pole-level instruction appears once even when several Anchors are marked Yes, and precedes every other MR line. Do not add it to the UG All or PCO replacement block.
2. Connected UG instruction.
3. Power section when applicable.
4. Regular comm movements, ordered from highest effective HOA to lowest.
5. Service Drop relocations.
6. Attach/proposed/anchor/riser instructions.
7. Low-power midspan reminder.

UG or PCO mode replaces the normal Make Ready block with the profile-specific replacement template. Both replacement blocks are editable and persist with Save/Load and Update Data. UG and PCO are mutually exclusive.

There are two independent underground scopes under the existing `UG` action. The Pole Actions section uses a dropdown: `ALL` marks the entire pole UG, colors the pole orange, and uses its replacement Make Ready block. Selecting one or more physical spans marks only those spans UG: the pole remains aerial (not orange), and ANC/Riser actions stay available. A plus button reveals another span selector and a minus button removes only its span. All locally selected spans share one editable Make Ready text box; it starts with one relation/direction line per span, such as `Forespan to go UG W due to [insert reason].`, and retains each span's separately edited reason when spans are added or removed. `ALL` clears span-only selections and returns to full-pole behavior. MidAm also emits the transfer riser for each affected span. Span-only selections export as geometry-only `ug: true` and never remove HOA/fiber from other spans on that pole.

For INTEC, an `ALL` UG pole replaces its normal block with the editable six-line UG decision template headed by `Unable to attach due to <reason>.` The UG controls list the connected physical spans; selecting specific spans creates span-level UG work instead of converting the whole pole. All selected spans at that pole share one editable Make Ready box with one relation/direction line per span and `[insert reason]` as the initial reason placeholder. The reason from each line is stored with its physical span and used to create the reciprocal instruction at the far pole. When an adjacent pole is fully UG, the current pole extracts only the first-line reason for its relation-specific instruction, such as `Backspan to go UG SE due to on adj pole proposed pole overloaded.` If no specific reason has been entered for that adjacent fully-UG pole, that relation line is omitted until the operator supplies one. Editing the shared UG box regenerates the pole and every directly connected pole. Fore Span and Back Span toward an adjacent fully-UG pole each enable one riser automatically. On an aerial pole, the `Riser` action beside UG/PCO can explicitly add or remove riser MR without an adjacent UG pole; manual work uses the primary Proposed span. The control is disabled only when the pole itself is UG or PCO, not when only one or more spans are UG. A generated riser is 12 inches below the current pole's primary Proposed. Direction precedence is saved user selection, imported Make Ready/IO, then the selected span direction; Fore Span and Back Span both keep that direction. Other Span remains blank unless a direction is imported or selected. The separate riser instruction is always the final line in the pole Make Ready.

For INTEC and METRONET/MidAm, the Pole Actions panel exposes `ANC`. ANC stores size, anchor distance, direction, and DG HOA and generates the detailed `PL NEW 8" ANC 15' E AND PL NEW DG AT HOA 23'.` format. When ANC distance is not manually entered, it defaults to one-third of the Proposed HOA, rounded up to the next whole foot (for example, Proposed `30'` produces `10'` and Proposed `28'10"` produces `10'`); an edited distance is preserved. When ANC direction is not manually entered, it follows the direction from the aerial pole toward the connected UG span (for example, a pole remaining aerial at the east end of a westbound UG transfer anchors W); an edited direction is preserved. When DG HOA is blank, it defaults to the Proposed HOA. INTEC uses the manually enabled ANC action on the normal pole MR; Metronet retains its connected-UG auto-enable behavior. Metronet/MidAm also exposes `OHG`, which stores direction and HOA and generates `PL NEW OHG W AT HOA 24' AND PL DG ON W POLE.`. An editable Fore Span or Back Span UG line is preserved as the relation-specific instruction. A connected pole reports it as `Forespan/Backspan going UG <direction> due to on adj pole <reason>.` The ANC line uses the detailed format (with the imported or edited size, distance, direction and proposed HOA when available), followed by `PL NEW RISER FOR UG TRANSFER <direction>.` as separate Make Ready lines. When the UG decision is on the current MidAm pole, the same ANC and riser lines are added to its replacement block; the riser direction follows the saved/imported direction and then the Fore/Back physical span direction. If no specific adjacent UG reason is available, a manually enabled Riser keeps the normal height-based Riser instruction.

On a normal pole, `Pole Inset` is an independent Make Ready action beside UG, PCO, and Riser. It defaults to `Failing clearances`; the operator can select either `Overloaded` or `Failing clearances`, and the generated line is `Pole <reason> unless comm inset pole placed at midspan to reduce span length.` UG/PCO replacement Make Ready takes priority over Pole Inset. The Pole Actions panel shows the lowest connected Power Midspan ceiling using 40 inches for Neutral/Secondary and 43 inches for Primary, accepts an editable `poleInsetHeight`, and shows two derived End Drops: `poleInsetHeight - local Proposed HOA` and `poleInsetHeight - next Pole Proposed HOA` (the second is viewed from the next pole toward the inset). If the selected physical span has no local Proposed HOA, Pole Inset looks for a matching additional Proposed row through `sourceSpanId` on the current pole side. The selected physical span's next-pole Proposed remains preferred; the matching additional row is a fallback. If the required Power Midspan or Proposed value is missing, that individual value remains blank.

`Transfer to New Pole` uses HOA Change when populated and otherwise uses Existing HOA. Transfer rows for the same normalized owner are combined into one instruction, their unique heights are ordered from lowest to highest, and `with DG` is appended when any related transfer has DG. Two heights use `A and B`; three or more use commas and a final `and`, for example `Transfer CTL to new pole at HOA 19'10", 20'2" and 20'6".` Owner groups themselves follow the physical pole stack from highest to lowest comm. CenturyLink, CTL and TELCO resolve to the same MR owner.

For INTEC, `Transfer` on an existing DG adds `Transfer <owners> DG to new comm ANC <distance> <direction>.` immediately before the Attach line. The destination is the enabled new ANC closest to the existing Anchor's direction, within one compass point (45°); with none, the button is disabled and no line is generated. DGs with the same destination share one line: communications from highest to lowest attachment, then `UTILITY`.

Excel Review treats the UG replacement reasons as alternatives, not cumulative instructions. One explicit underground instruction or one `Unable to attach due to <specific reason>` statement is valid. A missing or unresolved UG reason produces one consolidated Make Ready error.

For INTEC, when more than one span is proposed and Low Power requires the `Ensure min 30" to low power at midspan.` reminder on one or more of them, the generated line includes only the affected span directions, such as `Ensure min 30" to low power at midspan N.` or `N and S` / `N, S, E and W`. With only one proposed span, the shorter reminder is kept. Slack spans are selected with the Proposed-table Slack checkbox. When active, the pole Make Ready includes `Proposed slack span <direction>.` for INTEC, `PROPOSED SLACK SPAN <direction>.` for Olsson OPPD, and `PL NEW SLACK SPAN <direction>.` for Metronet MidAm; the direction comes from the selected physical span. CSU and ComEd do not receive a Slack MR line until their work instructions define one. Clearing the checkbox removes the generated line. Slack is never inferred from free-form notes; Excel Review also accepts the instruction as supplemental model work.

INTEC and Metronet wording is selected by `mrTemplate`/`projectProfile`; case is applied after text generation. A Slack selection belongs to the physical span, so both endpoint poles receive the Slack MR; the second endpoint uses the opposite direction of the stored span bearing.
