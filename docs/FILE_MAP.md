# File map

This is the quick ownership map for code changes. Detailed behavior remains in the architecture, business-rule, data-model, and import/export documents.

## Runtime and core

| File | Global API | Responsibility |
| --- | --- | --- |
| `index.html` | — | Loads the static application in dependency order. |
| `css/styles.css` | — | Application layout, tables, status and span colors. |
| `libs/xlsx.full.min.js` | `MiniXLSX` | Third-party browser Excel parser; do not edit for application behavior. |
| `js/core/deployment-version.js` | `AppDeploymentVersion` | Local version; Pages injects deployment metadata. See `scripts/version.js`. |
| `js/core/performance-debug.js` | `PoleCalcPerformance` | Opt-in timing samples for calculation and UI render performance. |
| `js/projects/intec/rules.js` | `IntecProject` | INTEC profile, proposed owners, clearance defaults and Back Span review. |
| `js/projects/metronet/rules.js` | `MetronetProject` | MetroNet, CSU and ComEd profiles; MidAm and ComEd workbook checks. |
| `js/projects/olsson-oppd/rules.js` | `OlssonProject` | OPPD defaults and wire checks. |
| `js/projects/unitil/rules.js` | `UnitilProject` | Unitil defaults, repeated-Id separation on import and Id review. |
| `js/projects/unitil/notes.js` | `UnitilNotes` | Unitil-only Make Ready and Review Notes: definitions, text and Pole Actions fields. |
| `js/core/project-config.js` | `ProjectProfiles` | Common clearance baseline, profile registry, workbook detection and switching. |
| `js/core/store.js` | `AppStore` | Normalized application state, mutations and graph accessors. |
| `js/core/store-records.js` | `StoreRecords` | Constructors and compatibility aliases exposed via AppStore. |
| `js/core/state-compat.js` | `StateCompatibility` | Compatibility adapters for older JSON/imported state. |
| `js/core/store-identity.js` | `AppStoreIdentity` | Canonical pole identity and stable span-side/comm keys. |
| `js/core/history.js` | `AppHistory` | Up to 100 undo steps with shared unchanged branches. Restore into a detached working copy. Debug traces are independent. |
| `js/core/persistence.js` | `AppPersistence` | Save/load of the open job, its file, revision and dirty state. |
| `js/core/job-file.js` | `JobFile` | Format of the job file, version checks and the safe read/compare/write cycle. |
| `js/core/job-handles.js` | `JobHandles` | Remember which file each browser tab uses. |
| `js/core/job-versions.js` | `JobVersions` | Last ten versions of each job in IndexedDB. |
| `js/core/autosave.js` | `Autosave` | When to save, retry, pause on conflict and look at the file again. |
| `js/core/job-file-name.js` | `JobFileName` | Normalize job names into safe filenames for saved jobs and exports. |

## Domain and rules

Cable matching lives in `js/domain/cable-matching.js` (CableMatching), including reciprocal Match Cables selection, ranking, and ambiguity checks. Calculations owns the public API.

| File | Global API | Responsibility |
| --- | --- | --- |
| `js/domain/height-math.js` | `HeightUtils` | Parse and format heights using integer inches. |
| `js/domain/pole-resolution.js` | `PoleResolution` | Normalize AERIAL/UG/PCO mode and its priority rules. |
| `js/domain/comm-movements.js` | `CalculationAutoMovementModule` | Plan and apply Auto Calculate communication movements through injected calculation helpers. |
| `js/domain/pole-inset-calculation.js` | `PoleInsetCalculationModule` | Pole Inset span choices, selected-span power ceilings, and End Drop values. |
| `js/domain/clearance-rules.js` | `Calculations` | Integrated calculation orchestrator: pole/span limits, Midspan, Proposed, End Drop, recalculation, and flagging. |
| `js/domain/clearance/power-clearance.js` | `PowerClearanceModule` | Equipment clearance ceilings, valid equipment actions, and effective Low Power calculations. |
| `js/domain/midspan-engine.js` | `MidspanEngine` (`MidspanLogic` alias) | Midspan baseline-plus-endpoint-movements calculation and span-oriented APIs. |
| `js/domain/graph.js` | `PoleGraph` | Graph utilities; not currently loaded in the browser script sequence. |
| `js/rules/mr-logic.js` | `MRLogic` | Ordered Make Ready generation. |
| `js/rules/auto-calculate-solver.js` | `AutoCalculateSolver` | TOP/LOW COMM candidate search and result ranking. |
| `js/rules/auto-calculate/candidate-analysis.js` | `AutoCalculateCandidateAnalysis` | Candidate violation/movement evaluation and deterministic result ranking. |
| `js/rules/auto-calculate/candidate-generation.js` | `AutoCalculateCandidateGeneration` | Proposed candidate-height generation and communication stack planning. |
| `js/rules/validations.js` | `Validations` | Broad data-integrity warnings outside table-level calculation flagging. |

## Import and export

`js/import/excel-final-checks.js` (ExcelFinalChecks) handles final attachment, transfer, and MR comparisons. ExcelReview coordinates the shared workbook readers and project checks.

| File | Global API | Responsibility |
| --- | --- | --- |
| `js/import/import-normalizers.js` | `ImportNormalizers` | Reusable worksheet/header/identifier/cell/height normalization. |
| `js/import/midspan-json-import.js` | `MidspanJsonImport` | Plan O-CALC MS assignments by physical span and source endpoint, select new O-Calc runs and detect outdated MS. |
| `js/import/excel-import.js` | `ExcelImport` | Convert Excel worksheets and saved JSON into normalized state. |
| `js/import/excel-review.js` | `ExcelReview` | Read-only workbook audit against calculated state and Make Ready. |
| `js/import/excel-review-wire-checks.js` | `ExcelReviewWireChecks` | Project-specific wire construction, insulator, and owner/size checks. |
| `js/import/update-data-reconciler.js` | `UpdateDataReconciler` | Non-destructive merge of refreshed workbook data with operator work. |
| `js/export/excel-export.js` | `ExcelExport` | Produce workbook downloads. |
| `js/export/json-export.js` | `ProjectExport` | Diagnostic JSON and browser download. |
| `js/export/compact-autoproposed.js` | `CompactAutoProposed` | Produce compact plugin data and apply UG/PCO export safety. |
| `js/domain/existing-insulators.js` | `ExistingInsulators` | Group INTEC existing insulators into sets of poles, hold their physical side decisions and lay out their map. |
| `js/export/autoexisting-export.js` | `AutoExistingExport` | Build separate INTEC per-pole/year NESC loading JSON. |
| `js/export/job-exports.js` | `JobExports` | Build the `exports` of the job file, each one ready or with its reason. |
| `js/export/auto-mr-export.js` | `AutoMRExport` | Build INTEC AutoMR v3 with generated MR text for all Collection poles, plus aerial messenger/fiber routes, direction-aware attachment text, global diameters, and New/Overlash; no separate HOA or length fields. |

## UI

`js/ui/poles/action-renderer.js` (PoleActionRenderer) renders actions and ANC controls; `js/ui/poles/class-renderer.js` (PoleClassRenderer) owns Pole Type Check and ANSI reference markup.

| File | Global API | Responsibility |
| --- | --- | --- |
| `js/ui/app.js` | browser coordinator | Initialize modules and coordinate events, history, persistence, dialogs, and refreshes. |
| `js/ui/job-sync.js` | `JobSync` | Save status, O-Calc results, version choice, Versions and Continue. |
| `js/ui/export-status.js` | `ExportStatus` | Show `Ready` or what is missing for each output. |
| `js/ui/auto-calculate-progress.js` | `AutoCalculateProgress` | Render Auto Calculate progress/cancel state independently of the app coordinator. |
| `js/ui/pole-renderer.js` | `PoleWorkspaceRenderer` | Render pole cards, communications, Proposed tables, review panels, and targeted refreshes. |
| `js/ui/pole-viewport.js` | `PoleViewport` | Preserve field position, focus, disclosures and table scroll during card replacement. |
| `js/ui/settings-renderer.js` | `PoleSettingsRenderer` | Render clearance/project settings and update Auto Proposed/export button state. |
| `js/ui/controls.js` | `PoleActions` | Handle action buttons, comm edits, and Proposed span controls. |
| `js/ui/dialogs.js` | `AppDialogs` | Shared confirmation, prompt, and message dialogs. |
| `js/ui/theme.js` | `ThemeControl` | Resolve and persist light/dark theme. |
| `js/ui/mobile-keyboard.js` | `MobileKeyboardControl` | Mobile viewport and keyboard-related input behavior. |
| `js/ui/floating-calculator.js` | `FloatingCalculator` | Feet/inches expression calculator and quote normalization. |
| `js/ui/excel-review-renderer.js` | `ExcelReviewRenderer` | Excel Review result rendering, warning controls, and per-pole actions. |
| `js/ui/fiber-tab-renderer.js` | `FiberTabRenderer` | Collection-only Fiber Assignment UI: per-pole messenger, one route per real span, saved outside-Collection destinations, staged global diameters, MST ports, and New/Overlash. |
| `js/ui/pla-existing-renderer.js` | `PlaExistingRenderer` | INTEC-only pole year, job-wide principal loading selector, and per-pole wind speeds/loadings table. |
| `js/ui/pole-navigation.js` | `PoleNavigation` | Pole-index drawer, selection, visibility, and scroll navigation. |
| `js/ui/comm-pairing-dialog.js` | `CommPairingDialogModule` | Cable matching dialog, selectable span/table rendering, and temporary match selections. |
| `js/ui/poles/power-equipment-renderer.js` | `PowerEquipmentRenderer` | Render power wires, power equipment actions, and disclosure icon markup. |
| `js/ui/poles/anchor-renderer.js` | `AnchorRenderer` | Render editable imported Anchor and associated Guys data in the pole workspace. |
| `js/ui/dom-contract.js` | `UiDomContract` | Add stable component, pole, span, and column identities after render. |
| `js/ui/comm-table.js` | `CommTableUI` | Hide visual Other Pole HOA while preserving calculation data. |
| `js/ui/span-colors.js` | `SpanColorUI` | Restart visible span colors per pole and pair each Midspan with its span. |
| `js/ui/runtime.js` | `PoleCalculatorUI` | Coordinate post-render behavior with one queued refresh and one workspace observer. |

## Contracts and tests

| Path | Responsibility |
| --- | --- |
| `schemas/autoproposed.schema.json` | Formal structural contract shared by Web and the O-Calc plugin. |
| `schemas/autoexisting.schema.json` | Formal structural contract for the separate per-pole INTEC load-case export. |
| `schemas/automr.schema.json` | Formal structural contract for the separate INTEC per-pole fiber Make Ready export. |
| `tests/run-all-tests.js` | Dependency-free syntax, JSON, and regression-test runner. |
| `tests/fixtures/` | Reusable normalized states and exported payload examples. |
| `tests/expected/` | Golden expected outputs. |
| `.github/workflows/tests.yml` | Runs `npm test` for pushes and pull requests. |
