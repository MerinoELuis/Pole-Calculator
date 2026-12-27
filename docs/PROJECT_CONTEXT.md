# Project memory

Static browser calculator. Operators import or update a workbook, check pole types, edit heights and moves, review Make Ready (MR), and exchange JSON with a separate plugin. The workbook, saved job, diagnostic export and plugin payloads serve different purposes.

Start with the active `projectProfile`, work instruction (WI), proposed owner and pole/span IDs. Distinguish imported vs manual vs calculated values. Check [identities](DATA_MODEL.md) before matching endpoints, [rules](BUSINESS_RULES.md) before changing behavior and [decisions](DECISIONS.md) for rationale. If these disagree with the reported job, document the mismatch and ask before inventing a new rule.

## Scope matrix

| Behavior | [INTEC](projects/INTEC.md) | [MetroNet](projects/METRONET.md) | [Olsson OPPD](projects/OLSSON_OPPD.md) | [Unitil](projects/UNITIL.md) | Existing evidence under tests/ |
|---|---|---|---|---|---|
| Require Drivable Access in Mid Span | Yes | No | No | No | excel-review.test.js |
| Fiber Assignment / PLA Existing tabs | Yes | No | No | No | fiber-tab.test.js, autoexisting-export.test.js |
| AutoMR Collection Make Ready plus per-pole fiber/install export | Yes | No | No | No | auto-mr-export.test.js |
| AutoProposed export eligibility by profile | Yes | No | Yes, separate Overlash exception | No | ui-proposed-export-gating.test.js, compact-autoproposed.test.js |
| Re-sag Service Drop MR | Conditional | Suppressed for MetroNet | Conditional | No | mr-logic.test.js |
| APS anchor replacement MR | Power violation only, not UG All or PCO | Scope unconfirmed | Scope unconfirmed | No | [Open question](KNOWN_ISSUES.md) |
| Birthmark with valid Tip | OK | OK | OK | OK | birthmark-pole-class.test.js |

Profile eligibility is not sufficient for export. Inspect the actual job and payload validator. For exports use [AutoExisting](integrations/AutoExisting.md), [AutoProposed](integrations/AutoProposed.md), [AutoMR](integrations/AutoMR.md) or [Midspans](integrations/Midspans.md).

## Handoff

Record confirmed changes in [changelog](CHANGELOG.md), unresolved behavior in [known issues](KNOWN_ISSUES.md) and reusable decisions in DECISIONS. Link to the authoritative rule instead of duplicating numeric settings here. Use [dependencies](DEPENDENCIES.md) and [release](RELEASE.md) to plan edits and publication. Never log identifiable jobs here.
