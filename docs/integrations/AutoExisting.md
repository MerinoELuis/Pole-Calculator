# AutoExisting · calculator → plugin

[Schema](../../schemas/autoexisting.schema.json) · [producer](../../js/export/autoexisting-export.js) · [checks](../../tests/autoexisting-export.test.js)

It travels in `exports.autoExisting` of the [job file](JobFile.md), not in its own file.

INTEC, separate from AutoProposed. Match by pole ID, not row position. Only Collection poles, excluding generated and Unknown placeholders. Read the actual loadings array per pole, not the reduced UI list.

No year → wait for manual input. Before 2018 only the 90 mph case applies. From 2018 the principal is job-wide, wind is positive and pole-specific; exactly 100 belongs to the lower bucket. Medium adds the ice case; Light does not. See [load cases](../BUSINESS_RULES.md#intec-pla-existing-load-cases). Coordinate any schema change with the plugin owner.

## Insulator sides

Optional since 1.8.319; the version stays 1 and older plugins ignore the fields. [Rules](../BUSINESS_RULES.md#intec-existing-insulator-sides) · [producer](../../js/domain/existing-insulators.js) · [checks](../../tests/existing-insulators.test.js)

- `singleBoltInline` is job-wide. The plugin also splits a Single Bolt that holds spans in several directions, one per direction.
- `poles[].insulators[]` carries `layer`, `owner` (Three Bolt only), `axisDegrees` (line direction, 0 up to 180), `action` and, for `SIDE`, `sideDegrees` (compass direction of the chosen side). A line without a decision, or set to Keep as is, is omitted.
- The calculator never sends Street, Field or a crossarm offset. The plugin derives them from each element's own rotation, reports what it cannot match and leaves it unchanged.
