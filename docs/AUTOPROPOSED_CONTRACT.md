# Compact AutoProposed contract

The formal structural contract is `schemas/autoproposed.schema.json`. This document records business rules that JSON Schema cannot fully express.

## Units

- Heights: whole inches.
- Span lengths: whole inches.
- Bearings: decimal degrees from `0` inclusive to `360` exclusive.
- Messenger and fiber sizes: positive decimal values.
- Fiber size entries are global per type: CT counts use numeric-string keys (for example, `24`); MST uses the `MST` key.

## Proposal context

- `project` identifies the active project profile whose rules produced this proposal.
- For `METRONET`, `workInstruction` identifies the selected WI: `MIDAM`, `CSU`, or `COMED`.
- Top-level `owner` is the owner selected for the proposed fiber. Preserve it as the proposed owner; do not infer a different owner from pole communications.

## Processing safety

1. Recalculate the complete calculator state before export.
2. Build compact spans and movement candidates.
3. Apply the pole-level UG/PCO safety policy.
4. Validate required messenger and fiber sizes only for aerial spans that actually use fiber.
5. Download the compact payload.

## Pole rules

- Normal pole: may contain `terminalHoa`, `spans`, `moves`, an actionable `riser`, `anc`, `dgHoa` and `additionalAncs`.
- `anc.distance` and `dgHoa` use the effective Make Ready values, including defaults; `anc.direction` is omitted if the operator has not selected a direction.
- `dgTransfers` (optional) lists existing DGs the operator moved to a new ANC: `owner`, `hoa` (current attachment HOA) and `anc` (1 for the first ANC, 2 for `additionalAncs[0]`, and so on). The plugin moves the DG at that owner and HOA to the named ANC. It is omitted when there are none, and dropped on PCO and UG poles.
- `additionalAncs` lists the ANCs after the first, each with `distance`, optional `direction` and its own `dgHoa`, using the same effective values as their Make Ready lines. It is omitted when there are none. The plugin must support this field; an older one places only `anc`.
- A Slack-marked physical span exports `slack: true` from either endpoint, even if its own proposed HOA or fiber is not yet populated.
- PCO pole: remove local `moves`, `terminalHoa`, `riser`, `anc`, `dgHoa` and `additionalAncs`; retain geometry-only local spans without `ug`.
- Completely UG pole: remove local `moves`, `terminalHoa`, `riser`, `anc`, `dgHoa` and `additionalAncs`; retain geometry-only local spans with `ug: true`.
- UG takes priority when UG and PCO are both active.
- A blocked pole that has no remaining geometry is omitted from `poles`.
- A neighboring normal pole may keep its own aerial proposal toward a PCO pole.

## Span rules

- `ug: true`: do not include `hoa`, `fiber`, `endDrop` or `nextHoa`.
- `hoa` plus `fiber`: explicit aerial proposal for New fiber. For Overlash,
  `hoa` is the selected owner's existing messenger HOA at that pole, so no
  separate Proposed HOA is required.
- Messenger-only exception: a new messenger with no carried fiber exports its
  proposed `hoa` without a `fiber` property and uses the global
  `sizes.messenger`. It is not counted as a proposed fiber for the whole-job
  export gate. This relies on the plugin interpreting an HOA-only span as a
  messenger installation; verify this against the plugin before production use.
- `strand`: size name (`10M`, for example) of a new messenger without fiber that
  has its own size. It requires `hoa`, excludes `fiber` and `overlash`, and its
  diameter is in `sizes.strand`. Without a height of its own it uses the one
  proposed on the same pole, like New fiber. An AutoProposed plugin older than
  this field rejects the whole file.
- `fiber`: a positive CT count or the string `MST`. MST spans also require `ports` set to `8` or `16`; its diameter is read from the global `sizes.fiber.MST` value, not repeated per span.
- `overlash: true`: reuse the selected owner's existing messenger and its
  current on-pole HOA; do not require a separately proposed HOA or create a new
  messenger. The Fiber plan takes New/Overlash from Excel or the operator's
  per-row edit. If the selected owner has no unique existing messenger HOA on
  that pole/span, the span is not exported as a fiber proposal. With parallel
  messengers, `Match Overlash cable` in Calculator selects one. `hoa` is always
  the height before the moves in the same file; the plugin uses it to identify
  the messenger.
- A plan route whose next pole was recorded as `Unknown` uses the pole's own
  `Unknown-*` span when the lengths and directions measured at both poles agree
  and leave one option. With a pole in between, each side exports only up to it.
  Fiber routes that stay out are listed in a notice after the export.
- Geometry without `ug`, `hoa` or `fiber`: reference only; create no proposed attachment.
- `kind` is `F`, `B` or `O`.
- Back Spans (`kind: "B"`) must not include `endDrop`, even if the calculator state contains one. `nextHoa` remains an independent optional field.

## Movement rules

- Every movement requires `owner`, `from` and `to`.
- `service: true` identifies a service/drop movement.
- `dg: true` requests matching down-guy movement.
- Transfer-only internal state is normalized into the movement destination and is not exported as a separate `transfer` property.

## Riser fields

- `riser.action: "place"` represents `Pl riser ... at HOA ...` from Make Ready.
- `riser.action: "raise"` represents a Power Riser Raise; `fromHoa` is the
  imported attachment and `hoa` is the new attachment height. A raise also
  carries the Power Riser `owner` and its imported `angle` when available.
- Secure drip-loop instructions are intentionally not exported because they do
  not change the riser placement model.
- A Proposed placement carries only its target `hoa` and compass `direction`;
  its owner is the top-level Proposed owner.
- All riser heights are whole inches.

## Fixtures

Reusable examples are under `tests/fixtures/`, and exact expected Web output is under `tests/expected/`.
