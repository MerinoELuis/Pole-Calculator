(function (global) {
  "use strict";

  const profiles = {
    UNITIL: {
      id: "UNITIL",
      label: "Unitil",
      settings: {
        position: "LOW_COMM",
        mrCase: "UPPER",
        proposedOwner: "i3 Broadband",
        proposedOwners: ["i3 Broadband"],
        // SOP007.1 NESC Basics. Bolt-to-bolt is not in the SOP; 4" is the
        // confirmed project value.
        polePowerCommsClearance: "40\"",
        clearanceToPower: "40\"",
        primaryPowerCommsClearance: "43\"",
        commClearance: "12\"",
        boltClearance: "4\"",
        midspanPowerCommClearance: "30\"",
        midspanPrimaryPowerCommClearance: "33\"",
        midspanCommCommClearance: "4\"",
        // Drip loop and bottom bolt use 40"; the canister bottom uses 30".
        transformerCommClearance: "40\"",
        transformerBottomCommClearance: "30\"",
        streetlightBracketCommClearance: "40\"",
        streetlightGroundedBracketCommClearance: "4\"",
        streetlightDripLoopCommClearance: "12\"",
        powerGuyCommClearance: "",
        streetlightGroundingRequired: false,
        // Field crews do not collect midspans, so a Fore Span must accept a
        // Proposed without one.
        calculateBackspanMidspan: true,
        borrowMidspanFromPhysicalSpan: false,
        proposeForeSpanWithoutMidspan: true,
        allowLowPowerMidspanAdjustment: false,
        showServiceDrop: true,
        showResagServiceDrop: false,
        hideProposedOwner: false,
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
        mrTemplate: "UNITIL"
      }
    }
  };

  // Raw exports leave a pole tag such as "NT" (no tag) on several poles until
  // the Sequence is typed in front of it. Collection ID is the only identity
  // those rows have, so add its last characters to every repeated Id and to
  // the rows of the other sheets that point to the same pole. The suffix does
  // not depend on row order, so Update Data finds the same pole again.
  function separateRepeatedPoleIds({ collectionRows = [], linkedSheets = [] } = {}, pick) {
    const ID_NAMES = ["Id", "Pole ID", "PoleId"];
    const COLLECTION_NAMES = ["collectionId", "Collection ID"];
    const exact = { contains: false };
    const clean = value => String(value ?? "").replace(/\s+/g, " ").trim();
    const collectionIdOf = row => clean(pick(row, COLLECTION_NAMES, exact));
    const poleIdOf = row => clean(pick(row, ID_NAMES, exact));

    const collectionsByPole = new Map();
    collectionRows.forEach(row => {
      const key = poleIdOf(row).toUpperCase();
      if (!key) return;
      if (!collectionsByPole.has(key)) collectionsByPole.set(key, new Set());
      collectionsByPole.get(key).add(collectionIdOf(row));
    });

    const renamed = new Map();
    collectionRows.forEach(row => {
      const poleId = poleIdOf(row);
      const collectionId = collectionIdOf(row);
      if (!collectionId || (collectionsByPole.get(poleId.toUpperCase())?.size || 0) < 2) return;
      renamed.set(collectionId, `${poleId} [${collectionId.slice(-4)}]`);
    });
    if (!renamed.size) return renamed;

    const setField = (row, names, value) => {
      const wanted = names.map(name => name.toLowerCase().replace(/[^a-z0-9]/g, ""));
      const key = Object.keys(row).find(candidate => wanted.includes(candidate.toLowerCase().replace(/[^a-z0-9]/g, "")));
      if (key) row[key] = value;
    };
    [collectionRows, ...linkedSheets].forEach(rows => rows.forEach(row => {
      const own = renamed.get(collectionIdOf(row));
      if (own) setField(row, ID_NAMES, own);
      const linked = renamed.get(clean(pick(row, ["Linked Collection.ID", "Linked Collection ID"], exact)));
      if (linked) setField(row, ["Linked Collection.Title", "Linked Collection Title"], linked);
    }));
    return renamed;
  }

  function createReview({ S, text, add }) {
    // Unitil has no Sequence column. The Sequence is typed in front of the
    // pole tag: "16 NT". Tag numbers joined with "/" are not a Sequence.
    function addUnitilCollectionChecks(result, entry) {
      if (text(S().getState().settings?.projectProfile).toUpperCase() !== "UNITIL") return;
      if (!entry.poleId || /^\d+[A-Z]?\s+(?!\/)\S/i.test(entry.poleId)) return;
      add(result, {
        phase: "HOA", section: "Collection", code: "MISSING_UNITIL_SEQUENCE", status: "WARNING",
        title: "Id / Sequence", message: `Id ${entry.poleId} does not start with a Sequence.`,
        expected: "Sequence, one space and the Id (for example 16 NT)", actual: entry.poleId
      });
    }

    return { addUnitilCollectionChecks };
  }

  global.UnitilProject = Object.freeze({ profiles, separateRepeatedPoleIds, createReview });
})(window);
