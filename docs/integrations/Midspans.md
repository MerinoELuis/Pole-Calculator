# Midspans · plugin → calculator

[Reader](../../js/import/midspan-json-import.js) · [checks](../../tests/midspan-json-import.test.js)

Update O-CALC MS reads Poles → Pole, Spans → To, Available, MsFeet or Ms. Prefer positive decimal MsFeet, otherwise parse Ms as a height and convert to decimal feet. An unavailable measurement is not zero.

Resolve canonical endpoint pairs, preferring a unique same-direction span, otherwise a unique reverse match. Assign to the source pole's side. Report invalid, unavailable, unmatched and ambiguous records separately. Conflicting values on the same side must not overwrite one another. Do not create spans or replace existing communication baselines.
