(function (global) {
  "use strict";

  function create({
    normalizePoleInsetReason, trim, normalizedHeightOrEmpty, firstNormalizedHeight,
    defaultEnvironmentClearance
  }) {
    /**
     * Normalizes a pole from an imported object or individual values.
     * @param {string|Object} poleId Pole ID or pole-shaped source object.
     * @param {string} [poleHeight]
     * @param {string} [notes]
     * @param {Object} [extra]
     * @returns {Pole}
     */
    // `poleResolution` is the internal name for the mutually exclusive UG/PCO
    // pole mode. It is deliberately non-enumerable so old JSON exports keep
    // their established `ugActive`/`pcoActive` fields while new code can use a
    // single, explicit value.
    function attachPoleResolutionAlias(record) {
      Object.defineProperty(record, "poleResolution", {
        configurable: true,
        get: () => global.PoleResolution.forPole(record),
        set: value => global.PoleResolution.apply(record, value)
      });
      return record;
    }

    function getPoleResolution(pole) {
      return global.PoleResolution.forPole(pole);
    }

    function createPole(poleId, poleHeight = "", notes = "", extra = {}) {
      // Constructors normalize all incoming data so later code can assume each
      // entity has the same shape, whether it came from Excel, JSON, or the UI.
      if (typeof poleId === "object" && poleId !== null) {
        const data = global.StateCompatibility.normalizePoleInput(poleId);
        return attachPoleResolutionAlias({
          poleId: trim(data.poleId || data.id || ""),
          collectionId: trim(data.collectionId || ""),
          sequence: trim(data.sequence || ""),
          poleHeight: trim(data.poleHeight || ""),
          tipHeight: trim(data.tipHeight || ""),
          lowPower: trim(data.lowPower || ""),
          maxCommHeight: trim(data.maxCommHeight || ""),
          topComm: trim(data.topComm || ""),
          lowComm: trim(data.lowComm || ""),
          standaloneProposedHOA: trim(data.standaloneProposedHOA || ""),
          owner: trim(data.owner || ""),
          poleType: trim(data.poleType || ""),
          isGenerated: Boolean(data.isGenerated),
          ugActive: data.ugActive,
          ugSpanId: trim(data.ugSpanId || "ALL") || "ALL",
          ugSpanMRSpanId: trim(data.ugSpanMRSpanId || ""),
          ugSpanMRText: trim(data.ugSpanMRText || ""),
          ugReason: trim(data.ugReason || ""),
          ugMRText: trim(data.ugMRText || ""),
          ugRiserDirection: trim(data.ugRiserDirection || "").toUpperCase(),
          riserActive: data.riserActive === true ? true : data.riserActive === false ? false : null,
          secondaryDripLoopActive: Boolean(data.secondaryDripLoopActive),
          secondaryDripLoopHoa: trim(data.secondaryDripLoopHoa || ""),
          ancActive: data.ancActive === true ? true : data.ancActive === false ? false : null,
          ancSize: trim(data.ancSize || "8\""),
          ancDistance: trim(data.ancDistance || ""),
          ancDistanceManual: data.ancDistanceManual === true,
          ancDirection: trim(data.ancDirection || "").toUpperCase(),
          ancDirectionManual: data.ancDirectionManual === true || Boolean(String(data.ancDirection || "").trim()),
          dgHoa: trim(data.dgHoa || ""),
          ohgActive: Boolean(data.ohgActive),
          ohgHoa: trim(data.ohgHoa || ""),
          ohgDirection: trim(data.ohgDirection || "").toUpperCase(),
          lessThan12CommClearanceActive: Boolean(data.lessThan12CommClearanceActive),
          redTagActive: Boolean(data.redTagActive),
          redTagMinHeight: trim(data.redTagMinHeight || ""),
          redTagClass: trim(data.redTagClass || ""),
          redTagReason: trim(data.redTagReason || ""),
          pcoActive: data.pcoActive,
          commMovementsActive: data.commMovementsActive !== false,
          pcoMRText: trim(data.pcoMRText || ""),
          poleInsetActive: Boolean(data.poleInsetActive),
          poleInsetReason: normalizePoleInsetReason(data.poleInsetReason),
          poleInsetSpanId: trim(data.poleInsetSpanId || ""),
          poleInsetHeight: trim(data.poleInsetHeight || ""),
          pcoScope: trim(data.pcoScope || ""),
          pcoType: trim(data.pcoType || ""),
          pcoDetail: trim(data.pcoDetail || ""),
          notes: trim(data.notes || ""),
          comms: Array.isArray(data.comms) ? data.comms : [],
          metadata: data.metadata || {}
        });
      }

      extra = global.StateCompatibility.normalizePoleInput(extra);
      return attachPoleResolutionAlias({
        poleId: trim(poleId),
        collectionId: trim(extra.collectionId || ""),
        sequence: trim(extra.sequence || ""),
        poleHeight: trim(poleHeight),
        tipHeight: trim(extra.tipHeight || ""),
        lowPower: trim(extra.lowPower || ""),
        maxCommHeight: trim(extra.maxCommHeight || ""),
        topComm: trim(extra.topComm || ""),
        lowComm: trim(extra.lowComm || ""),
        standaloneProposedHOA: trim(extra.standaloneProposedHOA || ""),
        owner: trim(extra.owner || ""),
        poleType: trim(extra.poleType || ""),
        isGenerated: Boolean(extra.isGenerated),
        ugActive: extra.ugActive,
        ugSpanId: trim(extra.ugSpanId || "ALL") || "ALL",
        ugSpanMRSpanId: trim(extra.ugSpanMRSpanId || ""),
        ugSpanMRText: trim(extra.ugSpanMRText || ""),
        ugReason: trim(extra.ugReason || ""),
        ugMRText: trim(extra.ugMRText || ""),
        ugRiserDirection: trim(extra.ugRiserDirection || "").toUpperCase(),
        riserActive: extra.riserActive === true ? true : extra.riserActive === false ? false : null,
        secondaryDripLoopActive: Boolean(extra.secondaryDripLoopActive),
        secondaryDripLoopHoa: trim(extra.secondaryDripLoopHoa || ""),
        ancActive: extra.ancActive === true ? true : extra.ancActive === false ? false : null,
        ancSize: trim(extra.ancSize || "8\""),
        ancDistance: trim(extra.ancDistance || ""),
        ancDistanceManual: extra.ancDistanceManual === true,
        ancDirection: trim(extra.ancDirection || "").toUpperCase(),
        ancDirectionManual: extra.ancDirectionManual === true || Boolean(String(extra.ancDirection || "").trim()),
        dgHoa: trim(extra.dgHoa || ""),
        ohgActive: Boolean(extra.ohgActive),
        ohgHoa: trim(extra.ohgHoa || ""),
        ohgDirection: trim(extra.ohgDirection || "").toUpperCase(),
        lessThan12CommClearanceActive: Boolean(extra.lessThan12CommClearanceActive),
        redTagActive: Boolean(extra.redTagActive),
        redTagMinHeight: trim(extra.redTagMinHeight || ""),
        redTagClass: trim(extra.redTagClass || ""),
        redTagReason: trim(extra.redTagReason || ""),
        pcoActive: extra.pcoActive,
        commMovementsActive: extra.commMovementsActive !== false,
        pcoMRText: trim(extra.pcoMRText || ""),
        poleInsetActive: Boolean(extra.poleInsetActive),
        poleInsetReason: normalizePoleInsetReason(extra.poleInsetReason),
        poleInsetSpanId: trim(extra.poleInsetSpanId || ""),
        poleInsetHeight: trim(extra.poleInsetHeight || ""),
        pcoScope: trim(extra.pcoScope || ""),
        pcoType: trim(extra.pcoType || ""),
        pcoDetail: trim(extra.pcoDetail || ""),
        notes: trim(notes),
        comms: [],
        metadata: extra.metadata || {}
      });
    }

    // Canonical owner names are exposed internally without changing the saved
    // JSON contract.  The legacy enumerable fields remain the import/export
    // adapter, while these aliases give calculations a clearer vocabulary.
    function attachOwnerAliases(record) {
      Object.defineProperties(record, {
        ownerCanonical: {
          configurable: true,
          get: () => trim(record.ownerBase || record.owner || ""),
          set: value => { record.ownerBase = trim(value); }
        },
        ownerImported: {
          configurable: true,
          get: () => trim(record.rawOwner || record.ownerBase || record.owner || ""),
          set: value => { record.rawOwner = trim(value); }
        },
        ownerDisplay: {
          configurable: true,
          get: () => trim(record.owner || record.ownerBase || record.rawOwner || ""),
          set: value => { record.owner = trim(value); }
        }
      });
      return record;
    }

    // Canonical accessors keep business modules independent from the legacy
    // field names that are still required by saved JSON and workbook exports.
    function getOwnerCanonical(record) {
      return trim(record?.ownerCanonical || record?.ownerBase || record?.owner || "");
    }

    function getOwnerImported(record) {
      return trim(record?.ownerImported || record?.rawOwner || getOwnerCanonical(record) || "");
    }

    function getOwnerDisplay(record) {
      return trim(record?.ownerDisplay || record?.owner || getOwnerCanonical(record) || getOwnerImported(record) || "");
    }

    function createComm(owner, existingHOA = "", notes = "", extra = {}) {
      const ownerDisplay = trim(extra.ownerDisplay || owner);
      const ownerCanonical = trim(extra.ownerCanonical || extra.ownerBase || ownerDisplay);
      const ownerImported = trim(extra.ownerImported || extra.rawOwner || "");
      return attachOwnerAliases({
        owner: ownerDisplay,
        ownerBase: ownerCanonical,
        existingHOA: trim(existingHOA),
        existingHOAChange: trim(extra.existingHOAChange || ""),
        otherHOA: trim(extra.otherHOA || ""),
        pofActive: Boolean(extra.pofActive),
        notes: trim(notes),
        rawOwner: ownerImported,
        unknownOwner: Boolean(extra.unknownOwner),
        size: trim(extra.size || ""),
        wireId: trim(extra.wireId || "")
      });
    }

    /**
     * Creates a normalized graph edge and a stable Unknown endpoint when needed.
     * @param {string} spanId
     * @param {string} fromPole
     * @param {string} [toPole]
     * @param {string} [direction]
     * @param {string} [notes]
     * @param {Object} [extra]
     * @returns {Span}
     */
    function attachSpanRelationAliases(record) {
      Object.defineProperties(record, {
        spanRelation: {
          configurable: true,
          get: () => trim(record.type || ""),
          set: value => { record.type = trim(value); }
        },
        importedRelation: {
          configurable: true,
          get: () => trim(record.rawType || record.type || ""),
          set: value => { record.rawType = trim(value); }
        }
      });
      return record;
    }

    function getSpanRelation(span) {
      return trim(span?.spanRelation || span?.type || span?.importedRelation || span?.rawType || "");
    }

    function getImportedSpanRelation(span) {
      return trim(span?.importedRelation || span?.rawType || getSpanRelation(span) || "");
    }

    function createSpan(spanId, fromPole, toPole = "", direction = "", notes = "", extra = {}) {
      const id = trim(spanId);
      const fallbackToPole = trim(toPole) || `Unknown-${id || Math.random().toString(36).slice(2, 8)}`;
      return attachSpanRelationAliases({
        spanId: id,
        fromPole: trim(fromPole),
        toPole: fallbackToPole,
        direction: trim(direction),
        bearingDegrees: extra.bearingDegrees === null || extra.bearingDegrees === undefined ? "" : extra.bearingDegrees,
        notes: trim(notes),
        type: trim(extra.spanRelation || extra.type || ""),
        spanIndex: trim(extra.spanIndex || ""),
        length: trim(extra.length || ""),
        lengthDisplay: trim(extra.lengthDisplay || ""),
        environment: trim(extra.environment || "NONE"),
        environmentClearance: trim(extra.environmentClearance || defaultEnvironmentClearance(extra.environment || "NONE")),
        midspanLowPower: trim(extra.midspanLowPower || ""),
        sourceMidspanLowPower: trim(extra.sourceMidspanLowPower || ""),
        midspanMaxCommHeight: trim(extra.midspanMaxCommHeight || ""),
        // A span-level UG decision is separate from the pole-level UG action.
        // null means the operator has not selected Case 2 for this span.
        ugActive: extra.ugActive === true ? true : extra.ugActive === false ? false : null,
        ugReason: trim(extra.ugReason || ""),
        ugSourcePoleId: trim(extra.ugSourcePoleId || ""),
        rawSpanIds: Array.isArray(extra.rawSpanIds) ? extra.rawSpanIds : (extra.rawSpanId ? [extra.rawSpanId] : []),
        rawType: trim(extra.importedRelation || extra.rawType || extra.spanRelation || extra.type || ""),
        linkedCollectionId: trim(extra.linkedCollectionId || ""),
        linkedCollectionTitle: trim(extra.linkedCollectionTitle || ""),
        sourceCollectionId: trim(extra.sourceCollectionId || ""),
        sourceSpanId: trim(extra.sourceSpanId || ""),
        isManualProposed: Boolean(extra.isManualProposed),
        isGeneratedOtherPole: Boolean(extra.isGeneratedOtherPole)
      });
    }

    /**
     * @param {Object} [data]
     * @returns {SpanSide}
     */
    function createSpanSide(data = {}) {
      return {
        attachmentTypeOverride: ["NEW", "OVERLASH"].includes(data.attachmentTypeOverride) ? data.attachmentTypeOverride : "",
        attachmentWireKey: trim(data.attachmentWireKey || ""),
        proposedHOAManual: Boolean(data.proposedHOAManual),
        attachmentHeightSource: ["OVERLASH", "TRANSITION"].includes(data.attachmentHeightSource) ? data.attachmentHeightSource : "",
        spanId: trim(data.spanId || ""),
        poleId: trim(data.poleId || ""),
        isManualProposed: Boolean(data.isManualProposed),
        isAdditionalProposed: Boolean(data.isAdditionalProposed),
        isProposedExcluded: Boolean(data.isProposedExcluded),
        isSlack: Boolean(data.isSlack),
        proposedHOA: trim(data.proposedHOA || ""),
        autoCalcProposedStatus: trim(data.autoCalcProposedStatus || ""),
        autoCalcProposedMode: trim(data.autoCalcProposedMode || ""),
        proposedHOAChange: trim(data.proposedHOAChange || ""),
        nextPoleProposedAuto: Boolean(data.nextPoleProposedAuto),
        proposedMidspan: normalizedHeightOrEmpty(data.proposedMidspan),
        ocalcMS: normalizedHeightOrEmpty(data.ocalcMS || data["O-CALC MS"]),
        msProposed: firstNormalizedHeight(data.msProposed, data.proposedMidspan),
        finalMidspan: normalizedHeightOrEmpty(data.finalMidspan),
        clearanceMSStatus: trim(data.clearanceMSStatus || ""),
        clearanceMSMessage: trim(data.clearanceMSMessage || ""),
        clearanceMSReason: trim(data.clearanceMSReason || ""),
        clearanceMSIssue: Boolean(data.clearanceMSIssue),
        proposedFlaggingStatus: trim(data.proposedFlaggingStatus || ""),
        proposedFlaggingMessage: trim(data.proposedFlaggingMessage || ""),
        pendingMidspanFinal: trim(data.pendingMidspanFinal || ""),
        clearanceFixReadyAt: Number(data.clearanceFixReadyAt || 0),
        endDrop: trim(data.endDrop || ""),
        clearanceReference: trim(data.clearanceReference || "LOW_POWER"),
        maxCommHeight: trim(data.maxCommHeight || ""),
        topComm: trim(data.topComm || ""),
        lowComm: trim(data.lowComm || ""),
        notes: trim(data.notes || ""),
        lockedEndDrop: Boolean(data.lockedEndDrop),
        updatedAt: data.updatedAt || ""
      };
    }

    /**
     * @param {Object} [data]
     * @returns {SpanComm}
     */
    function createSpanComm(data = {}) {
      const ownerDisplay = trim(data.ownerDisplay || data.owner || "");
      const ownerCanonical = trim(data.ownerCanonical || data.ownerBase || ownerDisplay);
      const ownerImported = trim(data.ownerImported || data.rawOwner || "");
      return attachOwnerAliases({
        spanId: trim(data.spanId || ""),
        poleId: trim(data.poleId || ""),
        owner: ownerDisplay,
        ownerBase: ownerCanonical,
        existingHOA: trim(data.existingHOA || ""),
        existingHOAChange: trim(data.existingHOAChange || ""),
        otherHOA: trim(data.otherHOA || ""),
        otherHOAActive: Boolean(data.otherHOAActive),
        serviceDrop: Boolean(data.serviceDrop),
        downGuy: Boolean(data.downGuy),
        transferToNewPole: Boolean(data.transferToNewPole),
        resagServiceDrop: Boolean(data.resagServiceDrop),
        pofActive: Boolean(data.pofActive),
        difference: trim(data.difference || ""),
        remotePoleId: trim(data.remotePoleId || ""),
        remoteHOA: trim(data.remoteHOA || ""),
        ocalcMS: normalizedHeightOrEmpty(data.ocalcMS),
        midspan: normalizedHeightOrEmpty(data.midspan),
        calculatedMidspan: normalizedHeightOrEmpty(data.calculatedMidspan),
        msProposed: firstNormalizedHeight(data.msProposed, data.calculatedMidspan, data.midspan),
        finalMidspan: normalizedHeightOrEmpty(data.finalMidspan),
        clearanceMSStatus: trim(data.clearanceMSStatus || ""),
        clearanceMSMessage: trim(data.clearanceMSMessage || ""),
        clearanceMSIssue: Boolean(data.clearanceMSIssue),
        pendingMidspanFinal: trim(data.pendingMidspanFinal || ""),
        clearanceFixReadyAt: Number(data.clearanceFixReadyAt || 0),
        flaggingStatus: trim(data.flaggingStatus || ""),
        flaggingMessage: trim(data.flaggingMessage || ""),
        autoCalcStatus: trim(data.autoCalcStatus || ""),
        autoCalcMessage: trim(data.autoCalcMessage || ""),
        mr: trim(data.mr || ""),
        notes: trim(data.notes || ""),
        rawOwner: ownerImported,
        unknownOwner: Boolean(data.unknownOwner),
        size: trim(data.size || ""),
        construction: trim(data.construction || ""),
        insulator: trim(data.insulator || ""),
        wireId: trim(data.wireId || ""),
        wireIndex: trim(data.wireIndex || ""),
        manualRemoteMatch: data.manualRemoteMatch && typeof data.manualRemoteMatch === "object"
          ? {
              spanId: trim(data.manualRemoteMatch.spanId || ""),
              poleId: trim(data.manualRemoteMatch.poleId || ""),
              ownerCanonical: trim(data.manualRemoteMatch.ownerCanonical || ""),
              wireId: trim(data.manualRemoteMatch.wireId || "")
            }
          : null,
        midspanMatchStatus: trim(data.midspanMatchStatus || ""),
        isEndpointPlaceholder: Boolean(data.isEndpointPlaceholder),
        updatedAt: data.updatedAt || ""
      });
    }

    function createSpanPower(data = {}) {
      return {
        spanId: trim(data.spanId || ""),
        poleId: trim(data.poleId || ""),
        label: trim(data.label || ""),
        attachmentHeight: trim(data.attachmentHeight || ""),
        attachmentHeightChange: normalizedHeightOrEmpty(data.attachmentHeightChange),
        midspan: normalizedHeightOrEmpty(data.midspan),
        calculatedMidspan: normalizedHeightOrEmpty(data.calculatedMidspan),
        size: trim(data.size || ""),
        owner: trim(data.owner || ""),
        wireId: trim(data.wireId || "")
      };
    }

    function createMakeReadyReference(data = {}) {
      return {
        poleId: trim(data.poleId || data.id || ""),
        collectionId: trim(data.collectionId || ""),
        makeReadyIndex: trim(data.makeReadyIndex || data.index || ""),
        makeReadyId: trim(data.makeReadyId || ""),
        attachmentSizeRaw: trim(data.attachmentSizeRaw || data.attachmentSize || ""),
        attachmentMessenger: trim(data.attachmentMessenger || ""),
        attachmentFiber: trim(data.attachmentFiber || ""),
        attachmentDirection: trim(data.attachmentDirection || ""),
        attachmentDirectionTokens: Array.isArray(data.attachmentDirectionTokens) ? data.attachmentDirectionTokens.map(trim).filter(Boolean) : [],
        attachmentType: trim(data.attachmentType || ""),
        attachmentHeight: trim(data.attachmentHeight || ""),
        proposedMidspan: trim(data.proposedMidspan || ""),
        makeReadyNotes: trim(data.makeReadyNotes || data.notes || ""),
        commTransfers: trim(data.commTransfers || ""),
        raw: data.raw || {}
      };
    }

    return {
      attachPoleResolutionAlias, getPoleResolution, createPole, attachOwnerAliases,
      getOwnerCanonical, getOwnerImported, getOwnerDisplay, createComm,
      attachSpanRelationAliases, getSpanRelation, getImportedSpanRelation, createSpan,
      createSpanSide, createSpanComm, createSpanPower, createMakeReadyReference
    };
  }

  global.StoreRecords = Object.freeze({ create });
})(window);
