# Implementation decisions

- The Fiber Assignment table always lists the job's poles. Poles without fiber are blank display lines, not assignments, so they never reach the saved job or an export.

- Include connected poles with only Deadend or Single Bolt hardware in the line display without generating a per-pole side adjustment. Preserve the global Single Bolt setting. Group side changes preserve individual Inline and Keep exceptions. When all elements of a type share one such choice, the line selector can replace it.

- INTEC Insulator Sides groups poles by connected span geometry, even when hardware types differ. A junction belongs to one line. Prefer a manual set, then saved sides, then the through axis. Apply a side only to the matching hardware on the selected line.

- In INTEC a communication DG should not stay on a power Anchor, where it also crosses the new DG. `Transfer` moves a chosen DG only to a new ANC in the same direction (the closest one, never on another side of the pole). A utility DG is written `UTILITY`, after the communication owners. The comm movement keeps `with DG`. The app shows no 3' ANC spacing warning.

- The `APS replacing the anchor…` MR note is generated only in INTEC. Other projects have no replacement wording.

- INTEC Re-sag Service Drop targets the span's Environment Clearance instead of a fixed 15'6". Olsson OPPD keeps 15'6".

- A successful JSON Load starts a new undo history and owns the selected file. Preserve work, results and destination on failed loads. Update Data keeps the current destination. Require explicit confirmation for a workbook with no common pole identities.
- Keep Excel Review indexes local to one synchronous review. Match a supplied span ID before an endpoint or direction. Never select a route based on the Excel Midspan itself.
- INTEC Overlash requires evidence for the same named CATV provider at both endpoints. A generic category alone needs review. Full-pole PCO retains fiber and notes in AutoMR v3 and omits both aerial height fields.

- Update Data never deletes an existing Anchor or Guy because the workbook omits it. A workbook may update a single pole, so an absent row is not evidence of removal.

- Excel Review does not warn about Load Cases for INTEC poles installed in 2018 or later. The missing Year Installed warning and the `PLA Existing` load cases are unchanged.

- PCO poles require no Attachment Height or Proposed Midspan comparison in Excel Review.

- For a single INTEC Make Ready row with multiple directions and an installation type, use AutoMR's pole priority when Span Id is absent. Review may use the matched cable for a blank reciprocal display.

- INTEC Excel Review uses the Overlash route's MS or the matched cable's calculated MS, including REF. For shared heights, prefer the Excel span ID, then direction. Conflicting values remain unresolved.

- Limit the Pole Index to Calculator. Fiber Assignment retains its own pole selection controls.

- Order INTEC MR Attachment components and grouped directions by the current pole's Fore, Back, Other sequence. A reciprocal span reverses Fore and Back at its destination. Use the existing index and direction tie breakers within each group. Proposed height and Midspan selection retain their independent priority.

- In INTEC Low Comm, explicit New spans take precedence over global Overlash for pole and midspan checks. Use the actual proposal row for installation type and the physical span for clearance references.

- Position is Top Comm or Low Comm; Attachment Type separately defaults to New and supports Overlash and New/Overlash. Resolve Overlash on the physical span using the proposed owner; ambiguous matches require review. Preserve manual New heights and emit independent Attach and Overlash MR lines.

These decisions record approved behavior so future changes do not need to rediscover it from conversation history.

## DEC-001 — UG has priority over PCO

When a pole is both UG and PCO, UG controls local export and Make Ready behavior. Every local exported span is geometry-only with `ug: true`.

## DEC-002 — Block local actions on UG and PCO poles

A completely UG or PCO pole does not export local `moves` or `terminalHoa`. Local proposal fields (`hoa`, `fiber`, `endDrop`, `nextHoa`) are removed. A PCO span remains geometry-only without `ug`; a UG span includes `ug: true`.

A neighboring normal pole may still export its own aerial proposal toward a PCO destination. Only the PCO pole's local entry is blocked.

## DEC-003 — Keep Other Pole HOA internal

`Other Pole HOA` is calculation data used by the midspan logic. It is hidden from the Existing Comm Movements table but is not deleted from AppState or calculation results.

## DEC-004 — Restart span colors per pole

Every pole starts its visible span sequence at:

1. `span-color-0` — turquesa
2. `span-color-1` — naranja
3. `span-color-2` — azul oscuro
4. `span-color-3` — rosa
5. `span-color-4` — verde
6. `span-color-5` — rojo
7. `span-color-6` — verde oscuro
8. `span-color-7` — azul claro
9. `span-color-8` — salmón
10. `span-color-9` — amarillo

Hidden spans do not consume a visible color position. The sequence follows the
natural imported Span Index order and repeats only after ten visible physical
spans. Midspan rows, including blank or `REF` rows, use their explicit
`spanId` and must always have the same color as their paired span.

## DEC-005 — Stable DOM identities

Rendered tables are annotated with stable attributes such as `data-pole-id`, `data-span-id`, `data-column` and `data-component`. UI behavior should prefer these identifiers over visible English labels or row-position inference. Position matching remains only as a fallback for legacy markup.

## DEC-006 — Feet and inches input

The floating calculator displays `Feet' Inches"`. A single apostrophe represents feet. Two consecutive apostrophes entered manually are normalized to a double quote for inches without moving the cursor unexpectedly.

## DEC-007 — One UI refresh coordinator

Post-render UI behavior is coordinated by `js/ui/runtime.js`. New table or annotation modules should expose a synchronous `refresh(root)` method and should not create their own MutationObserver.

## DEC-008 — One test command

`npm test` is the required local and CI command. Runtime remains plain HTML/CSS/JavaScript; Node is development tooling only and does not add a GitHub Pages build step.

## DEC-009 — Pole compliance has priority over Midspan

Auto Calculate compares candidate arrangements by result category before movement cost. `SAFE` is best. When no SAFE arrangement exists, a pole-compliant `BEST_AVAILABLE` arrangement with Midspan violations is always preferred over an arrangement that fixes Midspan but leaves any pole violation.

## DEC-010 — Retain the best partial aerial arrangement

A candidate is no longer discarded only because one or more violations remain. The solver retains the best evaluated arrangement as `BEST_AVAILABLE` or `CRITICAL`, reports the remaining issue count/shortfall, and lets the operator decide the final construction resolution.

## DEC-011 — Auto Calculate supports TOP COMM and LOW COMM

TOP COMM targets `Top Comm + Comm-comm`; LOW COMM targets `Low Comm - Comm-comm`. The rule defines the ideal Proposed position, while the solver minimizes remaining violations, moved comm groups, total movement and distance from that ideal.

## DEC-012 — UG and PCO remain operator decisions

Auto Calculate may recommend manual UG/PCO review for INTEC, but it never activates either option. Poles already marked UG or PCO are skipped by the aerial solver.

## DEC-013 — TOP COMM uses progressive search and selective retries

TOP COMM tries the direct Proposed position first, the pole ceiling when direct space is unavailable, and exact Midspan-driven movement boundaries before opening the wider fallback search. The first SAFE result is final. A pole-compliant BEST_AVAILABLE result after all direct progressive candidates is also final, so the wider scan is reserved for cases that still violate the pole. Connected poles are not processed in unconditional global passes; a pole is retried only when a later connected change creates an opportunity to remove automatic movements or improve a remaining violation.

## DEC-014 — TOP COMM Midspan recovery starts at the pole ceiling

When the current TOP COMM arrangement has a Midspan violation, the first recovery candidate places Proposed at Max Height on Pole and arranges comms downward from their highest legal positions. The stack may reuse an existing bolt height but avoids the clearance exclusion around every other existing bolt point. Pole and upper-clearance compliance remain mandatory; if the remaining Midspan profile cannot improve, the highest equally safe Proposed is retained.

## DEC-015 — Automatic retries rebuild from imported geometry

A previous automatic arrangement is replaceable output, not the geometric baseline for the next retry. The solver clears local `AUTO` Proposed and HOA Change values before generating candidates, preserves manual values, and creates a propagated Midspan floor only when a real minimum or lock exists. This prevents automatic results from recursively lowering Top Comm toward zero.

## DEC-016 — Export effective ANC, DG and physical-span Slack

Compact AutoProposed exports enabled ANC distance/direction and the effective DG HOA as structured pole fields. The values match the effective Make Ready values, including defaults; an unselected ANC direction remains omitted. A Slack mark is a physical-span instruction, so `slack: true` is included on the matching exported span at either endpoint. UG and PCO pole-level action suppression still applies.

## DEC-017 — Preserve the Midspan compatibility alias

`MidspanLogic` remains an alias of `MidspanEngine` because it is part of the documented browser-global compatibility surface. Internal helpers with matching names are not consolidated solely by name; extraction requires equivalent inputs, semantics, and regression coverage.

## DEC-018 — INTEC AutoExisting

Existing NESC load cases use a separate `AutoExisting.json` contract, with every case attached to the specific pole and installed year. The Medium/Light principal loading is selected once for the job, while Year Installed and wind speed remain per pole. Year Installed is displayed in the INTEC-only `PLA Existing` tab rather than Pole Type Check. A missing year is manually entered there and selects no case until filled; export waits for every year and required positive wind speed. The 250D Ext Wind & Ice case is explicitly Grade C at 30 mph and 0.25-inch radial ice; the supplied Grade B/unconfigured preset is not interchangeable.

## DEC-019 — INTEC insulator restriction

INTEC does not accept Pin 7.5in on any cable. This does not change the shared power catalog for MidAm, ComEd or Olsson OPPD.

## DEC-020 — Write plugin exports to a selected job directory

Superseded by DEC-028: there are no separate export files anymore.

The calculator's saved FileSystemFileHandle does not grant access to its parent directory. AutoExisting and AutoProposed therefore ask once for the directory; when a current saved-file handle exists, require the chosen directory to contain that file. Remember the directory handle in IndexedDB and write exports with an explicit replacement confirmation. Do not silently fall back to Downloads after a user cancels the directory picker; use browser download only when folder access is unsupported or fails, and explain the fallback.

## DEC-021 — Separate INTEC AutoMR from AutoProposed

Fiber Assignment exports a separate `AutoMR` payload. Its pole list uses loaded job poles, natural-sorted, and excludes generated Unknown endpoints. Selecting poles and applying a messenger/fiber type creates one route for each real connected physical span at each selected pole; missing directions use the modeled span direction, no missing connection is invented, and identical routes are deduplicated. Select All, Select None, and Invert Selection operate only on eligible aerial poles. New fiber may use only `6M` or `6.6M`; Overlash adds fiber only and does not create a new messenger. The catalog-backed messenger choices are `6M` 0.242, `6.6M` 0.25, `10M` 0.306, `12.5M` 0.343, `20M` 0.444, and `25M` 0.519. Messenger and fiber diameters are exported once in global type-indexed size maps. A global New/Overlash action writes route-level overrides for current job routes, saves the default for new routes, and leaves individual route editing available; messenger-only routes remain New. Existing outside-Collection PXX routes remain readable/editable, but the group-add panel does not create new external routes. Each fiber pole includes synthesized MR attachment text, combining same-type route directions and separating different fiber types with `/`. Different fiber types on the same pole/span/direction are marked for review and block export. AutoMR v3 also carries generated MR text for every Collection pole and, since DEC-024, one Proposed height and Midspan per pole. Overlash wins when a pole has both New and Overlash routes. This contract does not change AutoProposed.

## DEC-022 — AutoMR v3 carries full Collection Make Ready

Keep the aerial fiber plan in `poles` unchanged and add a separate root `makeReady` array of `{ id, text }` for every real Excel Collection pole in natural order, including UG/PCO and poles with no fiber. Copy the currently generated, visible `state.mr` text exactly; use an empty string when no MR exists. Do not regenerate MR inside the export inspector, because it is called while rendering button state. The existing requirement of at least one fiber assignment remains. This changes only AutoMR to version 3; AutoProposed and AutoExisting remain unchanged, and the external plugin must explicitly support version 3.

## DEC-023 — Fiber Assignment plan is a separate import contract

`Fiber Assignment` imports `pole-calculator-fiber-plan` version 1 as flat, row-level instructions. The plan is separate from a full saved job and from AutoProposed. Pole number is a valid fallback identity (`1` resolves to the job's P1), while exact pole and structure IDs are used when supplied. Physical routes are resolved only through an exact modeled neighbor/span or direction; an outside destination must be explicit and directional. The importer skips unresolved or contradictory rows, deduplicates identical fiber routes, preserves existing assignments, and writes a new messenger only for New rows. Overlash remains fiber-only.

Since 1.8.336 the importer also saves routes on a full UG pole and toward it, instead of skipping them. UG decides what is exported, not what is saved: those routes stay out of every export while the pole is UG.

## DEC-024 — AutoMR carries one Proposed height and Midspan per pole

IKE Office stores one attachment per pole. When a pole has several proposed spans, Export MR uses the Fore Span as seen from that pole; the Back Span is already the previous pole's Fore Span. A value missing on the Fore Span comes from another aerial span. Values are optional integer inches, so the AutoMR version stays 3.

## DEC-025 — Unitil shares the INTEC flow through explicit exceptions

`isIntecMR()` means "neither MetroNet nor Olsson", so Unitil follows the INTEC flow. `isUnitilMR()` in js/rules/mr-logic.js guards each wording or action that differs; a new INTEC-only instruction must check it. Notes with no equivalent in another project live in js/projects/unitil/notes.js and are saved in `pole.metadata.unitilNotes`. Repeated Ids are separated by Collection ID and not by row order, so Update Data finds the same pole.

## DEC-026 — A sized strand travels by name in AutoProposed

`sizes.messenger` stays the single messenger for New fiber. A strand without fiber names its size in `span.strand` and its diameter in `sizes.strand`, because one diameter can belong to two sizes: 0.306 is both 10M and the CenturyLink 72 messenger in the plugin catalog.

## DEC-027 — Insulator sides travel with AutoExisting

The operator chooses one physical side per insulator type for each set of poles in `PLA Existing`; it is exported in the AutoExisting JSON and applied in the same plugin run as the loadings, not through a separate adjustments file. The calculator stores compass directions only, because Street, Field and the crossarm offset depend on each element's rotation in O-Calc. A Single Bolt that holds spans in several directions is split by the plugin, one per direction. Crossarm merging, bracing and Face are outside this decision.

## DEC-028 — One JSON per job

The job file is the only file between the page, O-Calc and AsistHOA. The page calculates and the plugins only read its `exports`; AutoProposed writes only `ocalc`. [Contract](integrations/JobFile.md).

- Every save rebuilds the three outputs. An output that is not ready has no data, so a plugin can never use an old one.
- `saveId` identifies the last page save. Before writing, the page reads the file again: an unknown `saveId` or another job name pauses automatic saving and asks. The file is read once more just before it is replaced, so an O-Calc run that ends during a save is kept. The browser offers no lock against other programs; a gap of milliseconds remains between that read and the replacement, and the check after writing finds another page's save.
- Automatic saving never opens a picker, asks for permission or downloads. Those need a click on Save or Continue.
- The applied `runId` values are saved in the job but stay out of Undo. Otherwise Undo would remove an MS and the page would apply the same run again.
- `Outdated` compares the heights in the file that held the run with the current ones. It is calculated, not saved, and does not change the MS.
- The ten versions live in the browser, not in the job file. Automatic saves within three minutes share one version, so ten versions cover real work and not twenty seconds.
