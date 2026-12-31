# Dependency and responsibility map

Run `npm run project:map` from the repository root for the current browser order, line counts and direct references to globals published by loaded modules. This is a navigation aid, not a complete dependency graph: injected helpers, aliases and dynamic access require inspection. A function can call a later module after initialization. Do not reorder scripts from the report.

| Change | Start here (under js/) | Follow through |
|---|---|---|
| Profile / work instruction | projects/*/rules.js → core/project-config.js | import/excel-review.js, ui/settings-renderer.js |
| Excel import or update | import/import-normalizers.js → import/excel-import.js → import/update-data-reconciler.js | core/store-identity.js, core/store-records.js, core/store.js |
| Midspan and moves | domain/cable-matching.js → domain/midspan-engine.js → domain/clearance-rules.js | rules/mr-logic.js, ui/pole-renderer.js |
| Auto Calculate | rules/auto-calculate/candidate-generation.js and candidate-analysis.js → rules/auto-calculate-solver.js | [ranking](AUTO_CALCULATE_SOLVER.md) |
| Edit / scroll | ui/app.js or ui/controls.js → ui/pole-renderer.js → ui/pole-viewport.js | ui/runtime.js and ui/dom-contract.js after replacement |
| Save / restore | core/persistence.js, core/job-file.js, core/autosave.js, ui/job-sync.js, core/state-compat.js | core/history.js is undo, not a job file |
| Plugin | ui/fiber-tab-renderer.js or ui/pla-existing-renderer.js | export/compact-autoproposed.js, export/autoexisting-export.js, export/auto-mr-export.js, joined by export/job-exports.js; inbound import/midspan-json-import.js |

## Size policy for first-party JS

Aim for one responsibility and ≤400 lines for new modules. At >800 lines the report flags review, not build failure. For existing large coordinators keep public APIs, add new independent behavior to a focused module, and document an exception when extraction would split a cohesive rule. Never split solely to meet a number. Keep dependency order, update [ownership](FILE_MAP.md), then verify existing callers. No new framework or runtime dependency required.
