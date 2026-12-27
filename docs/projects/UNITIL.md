# Unitil

[Defaults, import and review](../../js/projects/unitil/rules.js) · [notes](../../js/projects/unitil/notes.js) · [rules](../BUSINESS_RULES.md) · [matrix](../PROJECT_CONTEXT.md)

- Internal key UNITIL. Default i3 Broadband, LOW_COMM, New. Clearances follow SOP007.1 NESC Basics; bolt-to-bolt 4in is a confirmed project value, not part of the SOP.
- Transformer: 40in from the drip loop, 40in from the attachment, 30in from the canister bottom; the lowest ceiling governs. Streetlight: 40in ungrounded bracket, 4in grounded, 12in drip loop. Parallel-to-road stays 15'6"; the SOP exception for unlikely traffic is not applied automatically. Highway keeps the general 18' default because the SOP gives no separate value.
- Midspans are not collected. A Fore Span accepts a Proposed without one, nothing is estimated, and the missing value is not a clearance problem.
- MR wording comes from the USS MR App, uppercase with a final period. The Proposed attachment adds no note. Review Notes are a separate field and never enter the Make Ready text. `GROUND STREETLIGHT.` is provisional: the MR App has no equivalent.
- Not offered: Re-sag, UG, raising a Power Riser, Pole Inset, Transfer. The APS anchor note never applies.
- Ids are `Sequence Id` (`16 NT`) without a Sequence column or fixed width, so numeric padding is skipped. When an Id repeats on several Collections, each gets the last four characters of its Collection ID (`NT [ab12]`). Different spellings with only a status suffix (`16 NT`, `16 NT RECOLLECT`) remain one pole.
- Open: wire-sheet owners and insulators have not been checked against a finished workbook. Auto Proposed, Export PLA Proposed and Export MR are not enabled.
- Evidence: tests/unitil-project.test.js.
