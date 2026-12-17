# MetroNet

[Profiles and review](../../js/projects/metronet/rules.js) · [matrix](../PROJECT_CONTEXT.md)

- Identify the WI before changing logic. MidAm, CSU and ComEd settings are not interchangeable. Keep internal profile keys when reading saved jobs; see js/core/project-config.js.
- MidAm distinguishes utility owner from the proposed communications attachment. Use the WI-specific equipment, guy and insulator checks; do not reuse INTEC's owner list.
- No INTEC Drivable Access requirement or PLA tabs. A recognized workbook profile does not imply AutoProposed export support.
- Evidence: tests/project-config.test.js, tests/midam-backspan.test.js, tests/midam-pre-move-violations.test.js, tests/excel-review-wire-checks.test.js.
