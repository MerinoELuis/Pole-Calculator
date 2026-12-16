(function (global) {
  "use strict";

  const profiles = {
    OLSSON_OPPD: {
      id: "OLSSON_OPPD",
      label: "Olsson OPPD",
      settings: {
        position: "TOP_COMM",
        mrCase: "UPPER",
        proposedOwner: "Cox",
        primaryPowerCommsClearance: "72\"",
        polePowerCommsClearance: "40\"",
        clearanceToPower: "40\"",
        commClearance: "12\"",
        boltClearance: "6\"",
        midspanPowerCommClearance: "30\"",
        midspanPrimaryPowerCommClearance: "60\"",
        midspanCommCommClearance: "12\"",
        calculateBackspanMidspan: true,
        borrowMidspanFromPhysicalSpan: false,
        proposeForeSpanWithoutMidspan: false,
        allowLowPowerMidspanAdjustment: true,
        // Olsson workbooks can contain Communication Drop / Service Drop
        // rows. Expose both normal movement and the optional Re-sag action.
        showServiceDrop: true,
        showResagServiceDrop: true,
        hideProposedOwner: false,
        streetlightBracketCommClearance: "40\"",
        streetlightDripLoopCommClearance: "12\"",
        powerGuyCommClearance: "12\"",
        streetlightGroundingRequired: false,
        environmentClearances: {
          NONE: "15'6\"",
          STREET: "15'6\"",
          HIGHWAY: "18'",
          PEDESTRIAN: "9'6\"",
          PARALLEL_TO_STREET: "15'6\"",
          OBSTRUCTED_PARALLEL_TO_STREET: "15'6\"",
          UNLIKELY_PARALLEL_TO_STREET: "15'6\"",
          RESIDENTIAL_DRIVEWAY: "15'6\"",
          COMMERCIAL_DRIVEWAY: "15'6\"",
          PARKING_LOT: "15'6\"",
          ALLEY: "15'6\"",
          RAILROAD: "23'6\"",
          RURAL: "15'6\"",
          FARM: "15'6\"",
          WATER_WITHOUT_SAILBOATS: "14'",
          WATER_WITH_SAILBOATS: "Variable"
        },
        mrTemplate: "OLSSON_OPPD"
      }
    }
  };

  function createReview({
    I, MIDAM_COMM_INSULATORS, MIDAM_POWER_INSULATORS,
    text, normalizedText, add, pick, isOlssonProject, rowsForPole, normalizedInsulator
  }) {
    function olssonInsulatorKey(value) {
      return normalizedInsulator(value).replace(/["']/g, "").replace(/\s+/g, " ");
    }

    function addOlssonWireChecks(result, poleId) {
      if (!isOlssonProject()) return;
      const powerInsulators = MIDAM_POWER_INSULATORS.map(olssonInsulatorKey);
      rowsForPole("spanWires", poleId).forEach((row, index) => {
        const ownerRaw = text(pick(row, ["Owner", "owner"]));
        const owner = normalizedText(ownerRaw);
        const sizeRaw = text(pick(row, ["Size", "Size.display", "Wire Size"]));
        const insulatorRaw = text(pick(row, ["Insulator"]));
        const insulator = normalizedInsulator(insulatorRaw);
        const descriptor = `${ownerRaw || "No owner"} / ${sizeRaw || `row ${index + 2}`}`;
        const power = I().isPowerWire ? I().isPowerWire(row) : /^utility\s*>/i.test(ownerRaw);
        const communication = I().isCommunicationWire ? I().isCommunicationWire(row) : !power;

        if (communication && !MIDAM_COMM_INSULATORS.includes(insulator)) {
          add(result, {
            phase: "HOA", section: "Span.Wire", code: "INVALID_OLSSON_COMM_INSULATOR", status: "ERROR",
            title: "Communication Insulator", message: `Invalid Olsson communication insulator for ${descriptor}.`,
            expected: MIDAM_COMM_INSULATORS.join(", "), actual: insulatorRaw || "Empty"
          });
        }

        if (!power) return;
        if (owner !== "utility > oppd") {
          add(result, {
            phase: "HOA", section: "Span.Wire", code: "INVALID_OLSSON_POWER_OWNER", status: "ERROR",
            title: "Power Owner", message: "Olsson power owner must be UTILITY > OPPD.",
            expected: "UTILITY > OPPD", actual: ownerRaw || "Empty"
          });
        }
        if (!powerInsulators.includes(olssonInsulatorKey(insulatorRaw))) {
          add(result, {
            phase: "HOA", section: "Span.Wire", code: "INVALID_OLSSON_POWER_INSULATOR", status: "ERROR",
            title: "Power Insulator", message: `Invalid Olsson power insulator for ${descriptor}.`,
            expected: MIDAM_POWER_INSULATORS.join(", "), actual: insulatorRaw || "Empty"
          });
        }
      });
    }

    return { addOlssonWireChecks };
  }

  global.OlssonProject = Object.freeze({ profiles, createReview });
})(window);
