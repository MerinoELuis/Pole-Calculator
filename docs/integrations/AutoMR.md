# AutoMR · Fiber Assignment → Make Ready plugin

[Schema](../../schemas/automr.schema.json) · [producer](../../js/export/auto-mr-export.js) · [checks](../../tests/auto-mr-export.test.js)

It travels in `exports.autoMR` of the [job file](JobFile.md), not in its own file.

`AutoMR` version 3 is the separate INTEC output for the generated Make Ready text of every Collection pole plus per-pole messenger/fiber routes and New/Overlash installation. It is not AutoProposed. It adds no span lengths. Each pole in `poles` may carry its Proposed height and Midspan (see below). The AutoProposed payload and its eligibility rules are unchanged.

The root `makeReady` array contains `{ id, text }` for every real Excel `Collection` pole in natural pole order, including poles with no fiber and poles resolved UG or PCO. `text` is exactly the currently generated Make Ready block shown in the calculator (`state.mr`); it is an empty string if no MR was generated. Generated Unknown endpoints and poles outside Collection are omitted. The exporter does not regenerate or reinterpret MR text.

An INTEC record may also contain `commTransfers`, an array of `{ owner, height }` objects. Height is the effective communication HOA in integer inches. Transfers follow the existing Transfer to New Pole grouping and omit full UG poles. Known CATV and TELCO owners use those IKE categories, and other owners retain their display name. Records without transfers omit the array. AsisMR can process these records after Make Ready and its heights.

The separate `poles` array retains the fiber plan and contains only job poles with assigned aerial fiber routes. Each such pole carries its selected messenger size (`6M`, `6.6M`, `10M`, `12.5M`, `20M`, or `25M`) when a New route needs one; an Overlash-only pole may carry an empty messenger size because Overlash adds fiber only. `attachmentSize` remains readable with or without the messenger prefix, one installation type, and assignments to actual physical spans. One route is created per modeled span at a selected pole, with its compass direction calculated from that endpoint. There is no assumed connection to an Unknown or outside-Collection pole. Existing saved manual assignments may include an outside-Collection destination; the Fiber Assignment group-add UI does not create new external routes.

Only New components carry the messenger prefix. On a pole that mixes New and Overlash, the Overlash fiber is written without it, for example `6.6M 48CT Fiber (NW) / 24CT Fiber (S)`; an Overlash-only pole exports an empty `messengerSize`.

The preview and `attachmentSize` use Fore Span, Back Span, then Other from the current pole. The first route in each group determines its position. Same-type routes with the same installation combine directions in that order, for example:

```text
6.6M 144CT Fiber (W/E)
```

Different fiber types remain separate components:

```text
6.6M 144CT Fiber (W) / 6.6M 24CT Fiber (E)
```

The root `sizes` object contains positive diameters once per used type. `sizes.messenger` is keyed by messenger size and `sizes.fiber` by fiber type (such as `144CT Fiber` or `MST`). Route assignments contain `to`, `direction`, physical span kind (`F`, `B`, or `O`), and fiber count; MST adds `ports` (8 or 16), while the attachment text says only `MST`. A strand without fiber uses `MESSENGER_ONLY` as its fiber and shows its own size, such as `10M (E)`. An explicitly entered destination outside the imported job uses `external: true`.

Installation is summarized once per fiber pole. If any assigned fiber route at that pole is Overlash, `installType` is `OVERLASH`; otherwise every route must be New for the pole to export as `NEW`. New fiber routes require a `6M` or `6.6M` messenger; Overlash-only routes do not require a new messenger. Export still requires at least one fiber assignment and waits until each fiber row has a destination, direction, fiber, installation value, and every used component has a positive diameter. Full-pole UG poles are omitted from aerial assignments but remain in `makeReady`; PCO poles keep their assignments.

A full-pole PCO keeps its assignments and notes. Omit both `hoa` and `midspan` for full PCO and UG even if a previous proposal is stored. Missing fields do not instruct the consumer to clear existing data.

Fiber Assignment reports which Collection records lack Attachment Size, Attachment Type or Make Ready Notes before export. This check mirrors the AsisMR parser. It does not change the payload or confirm a write in IKE.

IKE Office stores one attachment per pole, so each pole carries at most one `hoa` (Proposed attachment height) and one `midspan` (Proposed Midspan), both integer inches. The Fore Span supplies them, seen from that pole. When the Fore Span lacks one of the values, that value comes from another aerial span of the pole; a terminal pole uses its standalone Proposed. The Midspan is the same final value that Excel Review expects in `Proposed Mid Span`. Underground spans are ignored. The Midspan of an existing cable is not used when the span has no Proposed, or when the pole is only New and that span is calculated as Overlash. A value that does not exist is omitted, never exported as zero, and does not block Export MR. AsisMR writes them to `Attachment Height` and `Proposed Mid Span`.

Example:

```json
{
  "format": "AutoMR",
  "version": 3,
  "project": "INTEC",
  "job": "Example",
  "owner": "Wecom",
  "sizes": {
    "messenger": { "6.6M": 0.25 },
    "fiber": { "144CT Fiber": 0.5 }
  },
  "makeReady": [
    { "id": "P2", "text": "" },
    { "id": "P3", "text": "Attach Wecom at HOA 20'4\"." },
    { "id": "P4", "text": "Replace pole due to PCO." }
  ],
  "poles": [
    {
      "id": "P3",
      "messengerSize": "6.6M",
      "attachmentSize": "6.6M 144CT Fiber (W/E)",
      "installType": "NEW",
      "hoa": 244,
      "midspan": 206,
      "assignments": [
        { "to": "P2", "direction": "W", "kind": "B", "fiber": 144 },
        { "to": "P4", "direction": "E", "kind": "F", "fiber": 144 }
      ]
    }
  ]
}
```

The separate Make Ready plugin must implement this version 3 schema before consuming the new `makeReady` field. Defining the calculator export does not change plugin behavior by itself.
