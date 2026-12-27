# AutoExisting · calculator → plugin

[Schema](../../schemas/autoexisting.schema.json) · [producer](../../js/export/autoexisting-export.js) · [checks](../../tests/autoexisting-export.test.js)

INTEC, separate from AutoProposed. Match by pole ID, not row position. Only Collection poles, excluding generated and Unknown placeholders. Read the actual loadings array per pole, not the reduced UI list.

No year → wait for manual input. Before 2018 only the 90 mph case applies. From 2018 the principal is job-wide, wind is positive and pole-specific; exactly 100 belongs to the lower bucket. Medium adds the ice case; Light does not. See [load cases](../BUSINESS_RULES.md#intec-pla-existing-load-cases). Coordinate any schema change with the plugin owner.
