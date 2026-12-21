# INTEC

[Defaults and review](../../js/projects/intec/rules.js) · [rules](../BUSINESS_RULES.md) · [matrix](../PROJECT_CONTEXT.md)

- Pin 7.5in is not permitted on any INTEC wire. Do not inherit the MidAm power catalog.
- Default Wecom, TOP_COMM. Read proposedOwners from the profile; this is not the list of valid existing wire owners. Check existing owners and sizes separately in js/import/excel-review-wire-checks.js.
- Require Drivable Access in Mid Span. A measured Back Span MS is unusual but usable; don't erase it just to clear a warning.
- Grounding affects bracket clearance. Do not apply another profile's drip-loop defaults. For anchor replacement check ownership, violation and resolution, not the number of anchors.
- PLA Existing uses Collection poles. PLA Proposed is the UI name for the internal fiber view. Check physical span, installation mode, component, diameter and MST ports where applicable; an Overlash segment need not have a new attachment.
- Evidence: tests/excel-review.test.js, tests/excel-review-wire-checks.test.js, tests/mr-logic.test.js, tests/fiber-tab.test.js, tests/autoexisting-export.test.js.
