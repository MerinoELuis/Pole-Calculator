(function (global) {
  "use strict";

  const profiles = {
    METRONET: {
      id: "METRONET",
      label: "Metronet",
      settings: {
        position: "TOP_COMM",
        mrCase: "UPPER",
        // Metronet uses a separate WI selector. MidAm is the currently
        // supported work issuer and is exported as the Proposed owner.
        metronetWI: "MIDAM",
        proposedOwner: "MidAm",
        primaryPowerCommsClearance: "43\"",
        midspanPrimaryPowerCommClearance: "30\"",
        // MidAm records the measured midspan on some Back Span rows. Its value
        // follows movements made at either physical endpoint of the connection.
        calculateBackspanMidspan: true,
        borrowMidspanFromPhysicalSpan: false,
        proposeForeSpanWithoutMidspan: true,
        allowLowPowerMidspanAdjustment: false,
        showServiceDrop: false,
        showResagServiceDrop: false,
        hideProposedOwner: true,
        polePowerCommsClearance: "40\"",
        clearanceToPower: "40\"",
        commClearance: "12\"",
        boltClearance: "6\"",
        midspanCommCommClearance: "4\"",
        streetlightBracketCommClearance: "20\"",
        streetlightDripLoopCommClearance: "12\"",
        powerGuyCommClearance: "",
        streetlightGroundingRequired: true,
        environmentClearances: {
          NONE: "15'6\"",
          STREET: "15'6\"",
          HIGHWAY: "15'6\"",
          PEDESTRIAN: "9'6\"",
          PARALLEL_TO_STREET: "15'6\"",
          OBSTRUCTED_PARALLEL_TO_STREET: "15'6\"",
          UNLIKELY_PARALLEL_TO_STREET: "15'6\"",
          RESIDENTIAL_DRIVEWAY: "15'6\"",
          COMMERCIAL_DRIVEWAY: "15'6\"",
          PARKING_LOT: "15'6\"",
          ALLEY: "15'6\"",
          RAILROAD: "23'6\"",
          RURAL: "9'6\"",
          FARM: "15'6\"",
          WATER_WITHOUT_SAILBOATS: "14'",
          WATER_WITH_SAILBOATS: "Variable"
        },
        mrTemplate: "METRONET"
      }
    },
    CSU: {
      // CSU is a MetroNet WI, not a third top-level project. Keep this
      // profile key for Excel detection and settings, but let the UI expose
      // it through Project=Metronet / WI=CSU.
      id: "METRONET",
      label: "CSU",
      visible: false,
      settings: {
        // CSU is the Colorado Springs MetroNet work instruction. It follows
        // the MetroNet low-communication workflow, but has its own owner,
        // clearances, equipment rules, and ground-clearance table.
        position: "LOW_COMM",
        mrCase: "UPPER",
        metronetWI: "CSU",
        proposedOwner: "MNT",
        calculateBackspanMidspan: true,
        borrowMidspanFromPhysicalSpan: false,
        proposeForeSpanWithoutMidspan: true,
        allowLowPowerMidspanAdjustment: false,
        showServiceDrop: false,
        showResagServiceDrop: false,
        hideProposedOwner: true,
        polePowerCommsClearance: "52\"",
        clearanceToPower: "52\"",
        // The CSU WI does not provide a separate primary-to-comm value. Use
        // the stated low-power-to-top-comm value instead of inventing 43 in.
        primaryPowerCommsClearance: "52\"",
        midspanPrimaryPowerCommClearance: "30\"",
        commClearance: "12\"",
        boltClearance: "4\"",
        midspanCommCommClearance: "12\"",
        transformerCommClearance: "42\"",
        streetlightBracketCommClearance: "16\"",
        streetlightUngroundedBracketCommClearance: "52\"",
        streetlightDripLoopCommClearance: "24\"",
        powerGuyCommClearance: "",
        streetlightGroundingRequired: false,
        environmentClearances: {
          NONE: "15'6\"",
          STREET: "15'6\"",
          HIGHWAY: "15'6\"",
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
        // Reuse the MetroNet MR wording, while keeping CSU as the WI so Excel
        // review does not apply the MidAm-only checks.
        mrTemplate: "METRONET"
      }
    },
    COMED: {
      // COMED is a MetroNet work instruction. Keep it as a hidden profile so
      // workbook detection and the WI selector can apply its owner/conductor
      // rules without creating a second top-level project in the UI.
      id: "METRONET",
      label: "ComEd",
      visible: false,
      settings: {
        metronetWI: "COMED",
        proposedOwner: "Power",
        // ComEd has its own explicit clearance set. Keep these values here
        // instead of relying on the generic MetroNet/empty-state defaults so
        // the selected WI is visible and recalculation uses the right rules.
        polePowerCommsClearance: "48\"",
        clearanceToPower: "48\"",
        primaryPowerCommsClearance: "",
        commClearance: "12\"",
        boltClearance: "4\"",
        midspanPowerCommClearance: "30\"",
        midspanPrimaryPowerCommClearance: "",
        midspanCommCommClearance: "4\"",
        streetlightBracketCommClearance: "4\"",
        streetlightDripLoopCommClearance: "12\""
      }
    }
  };

  const MIDAM_POWER_SIZES = {
    PRIMARY: ["primary > aac 477.0 kcm 19 strand cosmos > static"],
    SECONDARY: ["secondary > triplex 2 awg > static"],
    NEUTRAL: [
      "neutral > aac 477.0 kcm 19 strand cosmos > static",
      "neutral > aaac 2 awg 7 strand ames",
      "neutral > aaac 2 awg 7 strand ames > static"
    ]
  };
  const COMED_POWER_SIZES = {
    PRIMARY: ["primary > acsr 1/0 awg 6/1 raven > static"],
    NEUTRAL: ["neutral > acsr 1/0 awg 6/1 raven > static"]
  };

  function createReview({
    S, normalizedText, I, MIDAM_COMM_INSULATORS, MIDAM_POWER_INSULATORS,
    text, add, pick, isComedProject, rowsForPole, normalizedInsulator
  }) {
    function isProposedCommunicationOwner(value) {
      const normalized = normalizedText(value);
      if (!normalized.startsWith("communication >")) return false;
      const owner = normalized.replace(/^communication\s*>\s*/, "").trim();
      const settings = S().getState().settings || {};
      const configured = normalizedText(settings.proposedCommunicationOwner || settings.proposedCommOwner);
      if (configured && owner === configured.replace(/^communication\s*>\s*/, "").trim()) return true;
      // MidAm keeps the WI (MidAm) as the utility proposed owner, while the
      // proposed communication is Proposed MNT. Its communication ANC/guy is
      // not an existing comm-owner attachment and is therefore not subject to
      // the imported 3/8-inch communication-guy audit.
      return owner === "proposed mnt";
    }

    function addMidAmChecks(result, poleId) {
      const settings = S().getState().settings || {};
      if (text(settings.projectProfile).toUpperCase() !== "METRONET"
        || text(settings.proposedOwner || "MidAm").toUpperCase() !== "MIDAM") return;

      rowsForPole("spanWires", poleId).forEach((row, index) => {
        const ownerRaw = text(pick(row, ["Owner", "owner"]));
        const owner = normalizedText(ownerRaw);
        const sizeRaw = text(pick(row, ["Size", "Size.display", "Wire Size"]));
        const size = normalizedText(sizeRaw);
        const insulatorRaw = text(pick(row, ["Insulator"]));
        const insulator = normalizedInsulator(insulatorRaw);
        const descriptor = `${ownerRaw || "No owner"} / ${sizeRaw || `row ${index + 2}`}`;
        const power = I().isPowerWire ? I().isPowerWire(row) : /^utility\s*>/i.test(ownerRaw);
        const communication = I().isCommunicationWire ? I().isCommunicationWire(row) : !power;

        if (communication && !MIDAM_COMM_INSULATORS.includes(insulator)) {
          add(result, {
            phase: "HOA", section: "Span.Wire", code: "INVALID_MIDAM_COMM_INSULATOR", status: "ERROR",
            title: "Communication Insulator", message: `Invalid MidAm communication insulator for ${descriptor}.`,
            expected: MIDAM_COMM_INSULATORS.join(", "), actual: insulatorRaw || "Empty"
          });
        }

        if (!power) return;
        const powerType = /primary/i.test(sizeRaw) ? "PRIMARY" : /secondary/i.test(sizeRaw) ? "SECONDARY" : /neutral/i.test(sizeRaw) ? "NEUTRAL" : "";
        if (!powerType) return;
        if (owner !== "utility > midam") {
          add(result, {
            phase: "HOA", section: "Span.Wire", code: "INVALID_MIDAM_POWER_OWNER", status: "ERROR",
            title: `${powerType} Owner`, message: `${powerType} owner must be UTILITY > MidAm.`,
            expected: "UTILITY > MidAm", actual: ownerRaw || "Empty"
          });
        }
        const allowedSizes = MIDAM_POWER_SIZES[powerType] || [];
        if (!allowedSizes.includes(size)) {
          add(result, {
            phase: "HOA", section: "Span.Wire", code: `INVALID_MIDAM_${powerType}_SIZE`, status: "ERROR",
            title: `${powerType} Size`, message: `Invalid MidAm ${powerType.toLowerCase()} size.`,
            expected: allowedSizes.join(" or "), actual: sizeRaw || "Empty"
          });
        }
        if (!MIDAM_POWER_INSULATORS.includes(insulator)) {
          add(result, {
            phase: "HOA", section: "Span.Wire", code: `INVALID_MIDAM_${powerType}_INSULATOR`, status: "ERROR",
            title: `${powerType} Insulator`, message: `Invalid MidAm ${powerType.toLowerCase()} insulator for ${descriptor}.`,
            expected: MIDAM_POWER_INSULATORS.join(", "), actual: insulatorRaw || "Empty"
          });
        }
      });

      rowsForPole("anchorGuys", poleId).forEach(row => {
        const ownerRaw = text(pick(row, ["Owner", "owner"]));
        const owner = normalizedText(ownerRaw);
        const size = text(pick(row, ["Size"]));
        if (isProposedCommunicationOwner(ownerRaw)) return;
        const utility = owner === "utility > midam";
        const communication = owner.startsWith("communication >");
        const valid = utility
          ? /(?:ehs\s*)?1\s*\/\s*2|0\.500/i.test(size)
          : communication ? /(?:ehs\s*)?3\s*\/\s*8|0\.375/i.test(size) : true;
        if (valid) return;
        add(result, {
          phase: "HOA", section: "Anchor.Guys", code: utility ? "INVALID_MIDAM_POWER_GUY_SIZE" : "INVALID_MIDAM_COMM_GUY_SIZE", status: "ERROR",
          title: utility ? "Power Guy Size" : "Communication Guy Size",
          message: `${utility ? "Power" : "Communication"} ANC/guy has an invalid MidAm size.`,
          expected: utility ? "1/2\" (0.500\")" : "3/8\" (0.375\")", actual: size || "Empty"
        });
      });

      rowsForPole("equipment", poleId)
        .filter(row => /street\s*light|streetlight/i.test(text(pick(row, ["Type"]))))
        .forEach(row => {
          const owner = text(pick(row, ["Owner"]));
          if (normalizedText(owner) !== "utility > midam") {
            add(result, {
              phase: "HOA", section: "Equipment", code: "INVALID_MIDAM_STREETLIGHT_OWNER", status: "ERROR",
              title: "Streetlight Owner", message: "MidAm streetlights must use UTILITY > MidAm.",
              expected: "UTILITY > MidAm", actual: owner || "Empty"
            });
          }
          const attachment = text(pick(row, ["Attachment Height.display", "Attachment Height Display"]));
          const bottom = text(pick(row, ["Bottom Height.display", "Bottom Height Display"]));
          const dripLoop = text(pick(row, ["Drip Loop Height.display", "Drip Loop Height Display"]));
          if (!attachment) {
            add(result, {
              phase: "HOA", section: "Equipment", code: "MISSING_MIDAM_STREETLIGHT_ATTACHMENT", status: "ERROR",
              title: "Streetlight Attachment Height",
              message: "MidAm streetlights must provide Attachment Height.",
              expected: "Attachment Height.display", actual: "Empty"
            });
          }
          if (bottom || dripLoop) {
            add(result, {
              phase: "HOA", section: "Equipment", code: "INVALID_MIDAM_STREETLIGHT_HEIGHT", status: "ERROR",
              title: "Streetlight Height Fields",
              message: "MidAm streetlights may only contain Attachment Height; Bottom Height and Drip Loop Height must be empty.",
              expected: "Attachment Height.display only", actual: `Attachment ${attachment || "Empty"}; Bottom ${bottom || "Empty"}; Drip loop ${dripLoop || "Empty"}`
            });
          }
        });
    }

    function addComedChecks(result, poleId) {
      if (!isComedProject()) return;

      rowsForPole("spanWires", poleId).forEach((row, index) => {
        const ownerRaw = text(pick(row, ["Owner", "owner"]));
        const owner = normalizedText(ownerRaw);
        const sizeRaw = text(pick(row, ["Size", "Size.display", "Wire Size"]));
        const size = normalizedText(sizeRaw);
        const power = I().isPowerWire ? I().isPowerWire(row) : /^utility\s*>/i.test(ownerRaw);
        const insulatorRaw = text(pick(row, ["Insulator"]));
        const insulator = normalizedInsulator(insulatorRaw);
        const descriptor = `${ownerRaw || "No owner"} / ${sizeRaw || `row ${index + 2}`}`;
        if (!power) {
          if (!MIDAM_COMM_INSULATORS.includes(insulator)) {
            add(result, {
              phase: "HOA", section: "Span.Wire", code: "INVALID_COMED_COMM_INSULATOR", status: "ERROR",
              title: "Communication Insulator", message: `Invalid ComEd communication insulator for ${descriptor}.`,
              expected: MIDAM_COMM_INSULATORS.join(", "), actual: insulatorRaw || "Empty"
            });
          }
          return;
        }

        const powerType = /primary/i.test(sizeRaw) ? "PRIMARY" : /neutral/i.test(sizeRaw) ? "NEUTRAL" : "";
        if (!powerType) return;
        if (owner !== "utility > power") {
          add(result, {
            phase: "HOA", section: "Span.Wire", code: "INVALID_COMED_POWER_OWNER", status: "ERROR",
            title: `${powerType} Owner`, message: `${powerType} owner must be UTILITY > Power.`,
            expected: "UTILITY > Power", actual: ownerRaw || "Empty"
          });
        }
        const allowedSizes = COMED_POWER_SIZES[powerType] || [];
        if (!allowedSizes.includes(size)) {
          add(result, {
            phase: "HOA", section: "Span.Wire", code: `INVALID_COMED_${powerType}_SIZE`, status: "ERROR",
            title: `${powerType} Cable`, message: `Invalid ComEd ${powerType.toLowerCase()} cable for ${descriptor}.`,
            expected: allowedSizes.join(" or "), actual: sizeRaw || "Empty"
          });
        }
        if (!MIDAM_POWER_INSULATORS.includes(insulator)) {
          add(result, {
            phase: "HOA", section: "Span.Wire", code: `INVALID_COMED_${powerType}_INSULATOR`, status: "ERROR",
            title: `${powerType} Insulator`, message: `Invalid ComEd ${powerType.toLowerCase()} insulator for ${descriptor}.`,
            expected: MIDAM_POWER_INSULATORS.join(", "), actual: insulatorRaw || "Empty"
          });
        }
      });
    }

    return { addMidAmChecks, addComedChecks };
  }

  global.MetronetProject = Object.freeze({ profiles, createReview });
})(window);
