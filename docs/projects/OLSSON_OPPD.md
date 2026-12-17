# Olsson OPPD

[Profile and review](../../js/projects/olsson-oppd/rules.js) · [matrix](../PROJECT_CONTEXT.md)

- Internal key OLSSON_OPPD; compact JSON project label OLSSON OPPD. Power owner check uses UTILITY > OPPD. Do not infer the proposed owner from the utility.
- Re-sag is available subject to js/rules/mr-logic.js eligibility. Streetlight grounding uses OPPD wording. Do not require INTEC Drivable Access or PLA tabs.
- Only the combination OLSSON_OPPD and position OVERLASH permits export without proposed fiber. See allowsOverlashExportWithoutProposedFiber in js/export/compact-autoproposed.js. Do not extend that exception to all profiles.
- Evidence: tests/olsson-midspan-power.test.js, tests/oppd-pole-class.test.js, tests/mr-logic.test.js, tests/ui-proposed-export-gating.test.js.
