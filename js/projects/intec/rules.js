(function (global) {
  "use strict";

  const profiles = {
    INTEC: {
      id: "INTEC",
      label: "INTEC",
      settings: {
        position: "TOP_COMM",
        mrCase: "LOWER",
        proposedOwner: "Wecom",
        proposedOwners: ["Wecom", "CenturyLink", "Cable One", "Cox", "Fatbeam", "Vexus", "MCI Metro", "Zayo", "Zona Wyyerd"],
        primaryPowerCommsClearance: "43\"",
        // INTEC requires 33 inches from a Primary midspan to communications.
        midspanPrimaryPowerCommClearance: "33\"",
        // INTEC Back Span midspans are unusual, but when the workbook really
        // supplies one it must follow endpoint HOA movements and remain
        // visible for review instead of being treated as an empty reference.
        calculateBackspanMidspan: true,
        borrowMidspanFromPhysicalSpan: false,
        proposeForeSpanWithoutMidspan: false,
        allowLowPowerMidspanAdjustment: true,
        showServiceDrop: true,
        showResagServiceDrop: true,
        hideProposedOwner: false,
        environmentClearances: {},
        streetlightBracketCommClearance: "40\"",
        streetlightGroundedBracketCommClearance: "12\"",
        streetlightDripLoopCommClearance: "",
        powerGuyCommClearance: "",
        streetlightGroundingRequired: false,
        mrTemplate: "INTEC"
      }
    }
  };

  function createReview({
    S, I, spanRelationOf, text, normalizedText, add, pick, spanDescription, rowsForPole, heightValue
  }) {
    // INTEC normally stores the physical midspan on the forward/owning side.
    // A measured Back Span value on either a communication or power row is
    // still valid calculator input, but HOA Review calls it out so the analyst
    // can confirm that the workbook intended to place the measurement on this
    // directed span.
    function addIntecBackspanMidspanChecks(result, poleId, poleSpans) {
      if (text(S().getState().settings?.projectProfile).toUpperCase() !== "INTEC") return;
      const backSpans = poleSpans.filter(span => spanRelationOf(span) === "BACK" && span.spanId);
      if (!backSpans.length) return;
      const wireRows = rowsForPole("spanWires", poleId);

      backSpans.forEach(span => {
        const measured = wireRows.map(row => ({
          row,
          spanId: text(pick(row, ["Span Id", "Span ID", "spanId", "Wire Span ID"])),
          owner: text(pick(row, ["Owner", "owner"])),
          midspan: heightValue(
            row,
            ["Mid Span Height.display", "Midspan.display"],
            ["Mid Span Height", "Midspan"]
          ),
          isPower: I().isPowerWire ? I().isPowerWire(row) : /^utility\s*>/i.test(text(pick(row, ["Owner", "owner"]))),
          isCommunication: I().isCommunicationWire
            ? I().isCommunicationWire(row)
            : !/^utility\s*>/i.test(text(pick(row, ["Owner", "owner"])))
        })).filter(item => (
          normalizedText(item.spanId) === normalizedText(span.spanId)
          && text(item.midspan)
          && (item.isCommunication || item.isPower)
        ));
        if (!measured.length) return;

        const values = measured.map(item => `${item.owner || "Communication"}: ${item.midspan}`);
        add(result, {
          phase: "HOA", section: "Span.Wire", code: "INTEC_BACKSPAN_MIDSPAN", status: "WARNING",
          title: "Back Span Midspan",
          message: `${spanDescription(span)} contains an imported communication or power midspan. It will be calculated, but INTEC normally leaves Back Span midspan empty.`,
          expected: "Empty Back Span communication and power midspan",
          actual: values.join("; "),
          details: [span.details]
        });
      });
    }

    return { addIntecBackspanMidspanChecks };
  }

  global.IntecProject = Object.freeze({ profiles, createReview });
})(window);
