(function (global) {
  "use strict";

  function create(context = {}) {
    const S = context.S || global.AppStore;
    const ownerCanonicalOf = context.ownerCanonicalOf;
    const safeJobFilePart = context.safeJobFilePart;
  function spanSideHasUserWork(side) {
    return Boolean(side?.proposedHOA || side?.proposedHOAChange || side?.proposedMidspan || side?.ocalcMS || side?.notes || side?.isManualProposed || side?.isSlack || side?.isProposedExcluded);
  }

  function spanCommHasUserWork(row) {
    return Boolean(
      row?.existingHOAChange ||
      row?.otherHOA ||
      row?.otherHOAActive ||
      row?.notes ||
      row?.mr ||
      row?.serviceDrop ||
      row?.downGuy ||
      row?.transferToNewPole ||
      row?.resagServiceDrop ||
      row?.pofActive ||
      row?.manualRemoteMatch ||
      String(row?.wireId || "").startsWith("manual-")
    );
  }

  // Imported HOA and midspan values remain calculation inputs even when the
  // user has not edited the row. A real imported comm remains useful source
  // data even when it has no HOA yet; an endpoint placeholder is not a cable.
  function spanCommHasCalculationData(row) {
    if (!row || row.isEndpointPlaceholder) return false;
    return Boolean(
      row.owner ||
      row.ownerCanonical ||
      row.ownerBase ||
      row.rawOwner ||
      row.wireId ||
      row.wireIndex ||
      row.size ||
      row.construction ||
      row.insulator ||
      row?.existingHOA ||
      row?.midspan ||
      row?.ocalcMS ||
      row?.calculatedMidspan ||
      row?.msProposed ||
      row?.finalMidspan
    );
  }

  function normalizedCommOwner(value) {
    return String(value || "")
      .replace(/^communication\s*>\s*/i, "")
      .replace(/century\s*link/g, "centurylink")
      .trim()
      .toLowerCase();
  }

  function commLogicalGroupKey(row, ownerCanonicalOf) {
    return [row?.spanId || "", row?.poleId || "", normalizedCommOwner(ownerCanonicalOf(row))].join("__");
  }

  // Excel updates can change Wire Id while describing the same physical comm.
  // Match exact identities first, then use stable Wire Index. A complete
  // same-owner/span group can be refreshed only when no exact sibling already
  // accounts for one of the imported wires and cable attributes identify a
  // unique pairing. Ambiguous wires are retained, never guessed away.
  function findImportedCommMatch(spanComms, oldKey, oldRow, claimedKeys, oldGroupSizes, newGroupSizes, groupsWithExactMatches, ownerCanonicalOf, previousRows) {
    if (oldRow.wireId && spanComms[oldKey] && !claimedKeys.has(oldKey)) {
      return { key: oldKey, row: spanComms[oldKey], hadCandidates: true, matchType: "exact" };
    }

    // Manual rows (including Copy Comm) do not represent an imported cable
    // identity. Do not let one consume an imported row by owner/span alone;
    // otherwise the real imported comm can be discarded as a stale duplicate.
    if (String(oldRow?.wireId || "").startsWith("manual-")) {
      return { key: "", row: null, hadCandidates: false, matchType: "" };
    }

    const owner = normalizedCommOwner(ownerCanonicalOf(oldRow));
    const logicalCandidates = Object.entries(spanComms).filter(([, row]) =>
      row.spanId === oldRow.spanId &&
      row.poleId === oldRow.poleId &&
      normalizedCommOwner(ownerCanonicalOf(row)) === owner
    );
    const candidates = logicalCandidates.filter(([key]) => !claimedKeys.has(key));
    if (!candidates.length) {
      return {
        key: "",
        row: null,
        hadCandidates: logicalCandidates.length > 0,
        matchType: logicalCandidates.length ? "claimed" : ""
      };
    }

    const sameId = oldRow.wireId && !String(oldRow.wireId).startsWith("local-comm-")
      ? candidates.filter(([, row]) => row.wireId === oldRow.wireId)
      : [];
    if (sameId.length === 1) {
      return { key: sameId[0][0], row: sameId[0][1], hadCandidates: true, matchType: "exact" };
    }

    // Row indexes can be renumbered after a transfer. Require a unique,
    // corroborated physical fingerprint; owner, count or index alone is not
    // enough to move operator actions to another cable.
    const groupKey = commLogicalGroupKey(oldRow, ownerCanonicalOf);
    const sameFingerprint = row =>
      oldRow.size && row.size === oldRow.size &&
      oldRow.existingHOA && row.existingHOA === oldRow.existingHOA &&
      oldRow.midspan && row.midspan === oldRow.midspan;
    const matches = candidates.filter(([, row]) => sameFingerprint(row));
    const oldFingerprintCount = previousRows.filter(row =>
      commLogicalGroupKey(row, ownerCanonicalOf) === groupKey && sameFingerprint(row)
    ).length;
    if (!groupsWithExactMatches.has(groupKey)
      && oldGroupSizes.get(groupKey) === newGroupSizes.get(groupKey)
      && matches.length === 1 && oldFingerprintCount === 1) {
      return { key: matches[0][0], row: matches[0][1], hadCandidates: true, matchType: "logical" };
    }
    return { key: "", row: null, hadCandidates: true, matchType: "ambiguous" };
  }

  function mergeCommUserWork(importedRow, oldRow) {
    // Service Drop is an imported physical-wire classification. Do not carry
    // a stale flag from an older row when the refreshed Span.Wire size says
    // that the cable is a regular CATV/Telco bundle (or vice versa).
    const importedSize = String(importedRow.size || "").trim();
    const importedServiceDrop = importedSize
      ? /communication\s*drops?|service\s*drop|\bdrop\b/i.test(importedSize)
      : null;
    return {
      ...importedRow,
      existingHOAChange: oldRow.existingHOAChange || importedRow.existingHOAChange || "",
      otherHOA: oldRow.otherHOA || importedRow.otherHOA || "",
      otherHOAActive: Boolean(oldRow.otherHOAActive || importedRow.otherHOAActive),
      serviceDrop: importedServiceDrop === null
        ? Boolean(oldRow.serviceDrop || importedRow.serviceDrop)
        : importedServiceDrop,
      downGuy: Boolean(oldRow.downGuy || importedRow.downGuy),
      transferToNewPole: Boolean(oldRow.transferToNewPole),
      resagServiceDrop: Boolean(oldRow.resagServiceDrop),
      pofActive: Boolean(oldRow.pofActive || importedRow.pofActive),
      manualRemoteMatch: oldRow.manualRemoteMatch || importedRow.manualRemoteMatch || null,
      notes: oldRow.notes || importedRow.notes || "",
      mr: oldRow.mr || importedRow.mr || "",
      // These fields are calculated again from the newly imported base data.
      remotePoleId: "",
      remoteHOA: "",
      calculatedMidspan: "",
      difference: "",
      msProposed: "",
      finalMidspan: "",
      clearanceMSStatus: "",
      clearanceMSMessage: "",
      clearanceMSIssue: false,
      flaggingStatus: "",
      flaggingMessage: ""
    };
  }

  function isBlankUpdatedValue(value) {
    return value === undefined || value === null || (typeof value === "string" && !value.trim());
  }

  function hasStoredValue(value) {
    if (isBlankUpdatedValue(value)) return false;
    if (Array.isArray(value)) return value.length > 0;
    if (value && typeof value === "object") return Object.keys(value).length > 0;
    return true;
  }

  // Update Data is additive. A populated cell from the new workbook replaces
  // the old value, while an empty imported cell keeps the last known value.
  // The raw Excel Review snapshot is intentionally excluded and always
  // describes the newly selected workbook exactly as it arrived.
  function preserveValuesMissingFromUpdate(importedEntity, oldEntity, reconciliation) {
    const next = { ...(importedEntity || {}) };
    Object.entries(oldEntity || {}).forEach(([field, oldValue]) => {
      if (!isBlankUpdatedValue(next[field]) || !hasStoredValue(oldValue)) return;
      next[field] = oldValue && typeof oldValue === "object"
        ? JSON.parse(JSON.stringify(oldValue))
        : oldValue;
      reconciliation.blankValuesPreserved += 1;
    });
    return next;
  }

  // The import writes NONE when the workbook has no Environment, so that value
  // is not a change. A workbook with a different Environment still wins.
  function preserveSpanEnvironment(span, oldSpan) {
    const known = value => {
      const environment = String(value || "").trim().toUpperCase();
      return environment === "NONE" ? "" : environment;
    };
    const imported = known(span.environment);
    if (imported && imported !== known(oldSpan.environment)) return span;
    return {
      ...span,
      environment: oldSpan.environment || span.environment,
      environmentClearance: oldSpan.environmentClearance || span.environmentClearance
    };
  }

  function savedUGSpan(pole) {
    const spanId = String(pole?.ugSpanId || "").trim();
    return spanId.toUpperCase() === "ALL" ? "" : spanId;
  }

  function normalizeReviewHeader(value) {
    return String(value || "")
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/[^a-z0-9]/g, "");
  }

  function reviewCell(row, names) {
    const wanted = names.map(normalizeReviewHeader);
    const key = Object.keys(row || {}).find(candidate => wanted.includes(normalizeReviewHeader(candidate)));
    return key ? String(row[key] ?? "").trim() : "";
  }

  // Raw review sheets need their own stable identities because Update Data
  // may contain only one pole. These keys replace matching source rows while
  // retaining every unrelated row from the previously loaded job workbook.
  function reviewRowIdentity(sheetName, row) {
    const poleId = reviewCell(row, ["Id", "Pole ID", "PoleId", "Pole", "Structure Number"]);
    const poleKey = S.canonicalPoleIdentity(poleId) || poleId.toUpperCase();
    const collectionId = reviewCell(row, ["collectionId", "Collection ID"]);
    const spanId = reviewCell(row, ["Span Id", "Span ID", "spanId", "Wire Span ID"]);
    const spanIndex = reviewCell(row, ["Span Index"]);
    const wireId = reviewCell(row, ["Wire Id", "Wire ID", "wireId"]);
    const wireIndex = reviewCell(row, ["Wire Index"]);
    const owner = reviewCell(row, ["Owner"]);
    const type = reviewCell(row, ["Type", "Equipment Type", "Attachment Type"]);
    const attachment = reviewCell(row, ["Attachment Height.display", "Attachment Height Display", "Attachment Height"]);
    const orientation = reviewCell(row, ["Orientation", "Direction"]);
    const genericId = reviewCell(row, ["Make Ready Id", "Make Ready ID", "MR ID", "Equipment Id", "Equipment ID", "Anchor Id", "Anchor ID", "Guy Id", "Guy ID"]);
    const genericIndex = reviewCell(row, ["Make Ready Index", "MR Index", "Equipment Index", "Anchor Index", "Guy Index"]);

    if (sheetName === "collection") return poleKey || collectionId;
    if (sheetName === "spans") return spanId || [collectionId, spanIndex, poleKey].join("|");
    if (sheetName === "spanWires") return [spanId, poleKey, wireId || wireIndex || `${owner}|${type}|${attachment}`].join("|");
    return [poleKey || collectionId, genericId || genericIndex || `${type}|${owner}|${attachment}|${orientation}`].join("|");
  }

  function mergeReviewSheetSnapshot(sheetName, previousSnapshot, importedSnapshot, reconciliation) {
    const rows = (importedSnapshot?.rows || []).map(row => ({ ...row }));
    const importedByIdentity = new Map();
    rows.forEach((row, index) => {
      const identity = reviewRowIdentity(sheetName, row) || JSON.stringify(row);
      if (!importedByIdentity.has(identity)) importedByIdentity.set(identity, []);
      importedByIdentity.get(identity).push(index);
    });
    const oldOccurrences = new Map();
    (previousSnapshot?.rows || []).forEach(oldRow => {
      const identity = reviewRowIdentity(sheetName, oldRow) || JSON.stringify(oldRow);
      const occurrence = oldOccurrences.get(identity) || 0;
      oldOccurrences.set(identity, occurrence + 1);
      const importedIndex = importedByIdentity.get(identity)?.[occurrence];
      if (importedIndex !== undefined) {
        rows[importedIndex] = preserveValuesMissingFromUpdate(rows[importedIndex], oldRow, reconciliation);
        return;
      }
      rows.push({ ...oldRow });
      reconciliation.reviewRowsPreserved += 1;
    });
    return {
      headers: Array.from(new Set([...(importedSnapshot?.headers || []), ...(previousSnapshot?.headers || [])])),
      rows
    };
  }

  function mergeExcelReviewSources(previousSource, importedSource, reconciliation) {
    const sheetNames = ["collection", "spans", "spanWires", "equipment", "anchors", "anchorGuys", "makeReady", "commTransfers"];
    return Object.fromEntries(sheetNames.map(sheetName => [
      sheetName,
      mergeReviewSheetSnapshot(sheetName, previousSource?.[sheetName], importedSource?.[sheetName], reconciliation)
    ]));
  }

  function findImportedPowerMatch(spanPower, oldKey, oldRow, claimedKeys) {
    if (spanPower[oldKey] && !claimedKeys.has(oldKey)) return { key: oldKey, row: spanPower[oldKey] };
    const oldOwner = normalizedCommOwner(oldRow.owner);
    const oldSize = String(oldRow.size || "").trim().toLowerCase();
    if (!oldOwner && !oldSize) return { key: "", row: null };
    const candidates = Object.entries(spanPower).filter(([key, row]) => (
      !claimedKeys.has(key)
      && row.spanId === oldRow.spanId
      && row.poleId === oldRow.poleId
      && normalizedCommOwner(row.owner) === oldOwner
      && String(row.size || "").trim().toLowerCase() === oldSize
    ));
    return candidates.length ? { key: candidates[0][0], row: candidates[0][1] } : { key: "", row: null };
  }

  function referenceMatchScore(importedRef, oldRef) {
    if (String(importedRef.poleId || "").trim() !== String(oldRef.poleId || "").trim()) return -1;
    let score = 0;
    if (oldRef.makeReadyId && importedRef.makeReadyId === oldRef.makeReadyId) score += 100;
    if (oldRef.makeReadyIndex && importedRef.makeReadyIndex === oldRef.makeReadyIndex) score += 80;
    if (oldRef.attachmentSizeRaw && importedRef.attachmentSizeRaw === oldRef.attachmentSizeRaw) score += 40;
    if (oldRef.attachmentDirection && importedRef.attachmentDirection === oldRef.attachmentDirection) score += 20;
    if (oldRef.attachmentHeight && importedRef.attachmentHeight === oldRef.attachmentHeight) score += 10;
    return score;
  }

  function makeReadyReferenceHasFiber(reference) {
    return /\bMST\b|\b\d+\s*CT\b/i.test(
      `${reference?.attachmentFiber || ""} ${reference?.attachmentSizeRaw || ""}`
    );
  }

  function sameMakeReadyReferenceIdentity(first, second) {
    const firstId = String(first?.makeReadyId || "").trim();
    const secondId = String(second?.makeReadyId || "").trim();
    if (firstId && secondId && firstId === secondId) return true;
    const firstIndex = String(first?.makeReadyIndex || "").trim();
    const secondIndex = String(second?.makeReadyIndex || "").trim();
    return Boolean(firstIndex && secondIndex && firstIndex === secondIndex);
  }

  function mergeMakeReadyReferences(previousRows, importedRows, reconciliation, poles = {}) {
    const mergedRows = Array.isArray(importedRows) ? importedRows.map(row => ({ ...row })) : [];
    const claimed = new Set();
    (previousRows || []).forEach(oldRef => {
      const candidates = mergedRows
        .map((row, index) => ({ row, index, score: claimed.has(index) ? -1 : referenceMatchScore(row, oldRef) }))
        .filter(item => item.score >= 0)
        .sort((a, b) => b.score - a.score);
      const selected = candidates.find(item => item.score > 0) || (candidates.length === 1 ? candidates[0] : null);
      if (selected) {
        claimed.add(selected.index);
        const mergedReference = preserveValuesMissingFromUpdate(selected.row, oldRef, reconciliation);
        if (makeReadyReferenceHasFiber(oldRef)
          && !makeReadyReferenceHasFiber(selected.row)
          && sameMakeReadyReferenceIdentity(oldRef, selected.row)) {
          // A matched Excel row with no fiber is an explicit removal. The
          // generic blank-cell preservation rule must not resurrect its old
          // fiber fields, while other Make Ready data on the row is retained.
          mergedReference.attachmentFiber = selected.row.attachmentFiber || "";
          mergedReference.attachmentSizeRaw = selected.row.attachmentSizeRaw || "";
          mergedReference.attachmentDirection = selected.row.attachmentDirection || "";
          mergedReference.attachmentDirectionTokens = Array.isArray(selected.row.attachmentDirectionTokens)
            ? [...selected.row.attachmentDirectionTokens]
            : [];
          reconciliation.fiberMakeReadyReferencesRemoved += 1;
        }
        mergedRows[selected.index] = mergedReference;
        return;
      }

      // Update Data can be partial. An unmatched imported Make Ready list is
      // not evidence that a previously imported fiber was removed. Preserve
      // that fiber reference for poles still in the job; an explicit matching
      // Excel row with an empty/non-fiber attachment replaces it above.
      if (poles[oldRef.poleId] && makeReadyReferenceHasFiber(oldRef)) {
        mergedRows.push({ ...oldRef });
        reconciliation.fiberMakeReadyReferencesPreserved += 1;
      }
    });
    return mergedRows;
  }

  function applyImportedPoleIdAliases(state, aliases) {
    const importedPoles = state?.poles || {};
    const importedIds = Object.keys(importedPoles);
    const aliasByCanonical = new Map();
    Object.entries(aliases || {}).forEach(([sourceId, targetId]) => {
      const canonical = S.canonicalPoleIdentity(sourceId);
      if (!canonical) return;
      if (!aliasByCanonical.has(canonical)) aliasByCanonical.set(canonical, new Set());
      aliasByCanonical.get(canonical).add(targetId);
    });

    const remappedIds = new Map();
    importedIds.forEach(sourceId => {
      let targetId = aliases?.[sourceId] || "";
      if (!targetId) {
        const targets = aliasByCanonical.get(S.canonicalPoleIdentity(sourceId));
        if (targets?.size === 1) targetId = Array.from(targets)[0];
      }
      if (!targetId || targetId === sourceId || importedPoles[targetId]) return;
      remappedIds.set(sourceId, targetId);
    });
    if (!remappedIds.size) return state;

    const remap = value => remappedIds.get(value) || value;
    const remapRow = source => {
      const row = { ...source };
      ["poleId", "remotePoleId", "fromPole", "toPole", "sourcePoleId", "targetPoleId"].forEach(field => {
        if (typeof row[field] === "string") row[field] = remap(row[field]);
      });
      return row;
    };

    const poles = {};
    Object.entries(importedPoles).forEach(([sourceId, source]) => {
      const poleId = remap(sourceId);
      const pole = remapRow({ ...source, poleId });
      if (Array.isArray(pole.comms)) pole.comms = pole.comms.map(remapRow);
      poles[poleId] = pole;
    });
    state.poles = poles;
    Object.values(state.spans || {}).forEach(span => {
      span.fromPole = remap(span.fromPole);
      span.toPole = remap(span.toPole);
    });

    const spanSides = {};
    Object.values(state.spanSides || {}).forEach(source => {
      const row = remapRow(source);
      spanSides[S.keyForSpanSide(row.spanId, row.poleId)] = row;
    });
    state.spanSides = spanSides;

    const spanComms = {};
    Object.values(state.spanComms || {}).forEach(source => {
      const row = remapRow(source);
      const key = S.keyForSpanComm(row.spanId, row.poleId, ownerCanonicalOf(row), row.wireId || "");
      spanComms[key] = row;
    });
    state.spanComms = spanComms;

    const spanPower = {};
    Object.values(state.spanPower || {}).forEach((source, index) => {
      const row = remapRow(source);
      spanPower[[row.spanId, row.poleId, row.wireId || row.label || index].join("__")] = row;
    });
    state.spanPower = spanPower;

    ["makeReadyReferences", "poleClassChecks", "movements", "mr", "warnings"].forEach(field => {
      if (Array.isArray(state[field])) state[field] = state[field].map(remapRow);
    });
    if (state.selectedPoleId) state.selectedPoleId = remap(state.selectedPoleId);
    if (state.ui) {
      state.ui.hiddenPoleIds = (state.ui.hiddenPoleIds || []).map(remap);
      state.ui.revealedUnknownPoleIds = (state.ui.revealedUnknownPoleIds || []).map(remap);
      state.ui.excelReviewExpandedPoleIds = (state.ui.excelReviewExpandedPoleIds || []).map(remap);
    }
    return state;
  }

  function buildPoleAliasMap(previousPoles, importedPoles) {
    const importedByCanonical = new Map();
    Object.keys(importedPoles || {}).forEach(poleId => {
      const canonical = S.canonicalPoleIdentity(poleId);
      if (!importedByCanonical.has(canonical)) importedByCanonical.set(canonical, []);
      importedByCanonical.get(canonical).push(poleId);
    });
    const aliases = new Map();
    Object.keys(previousPoles || {}).forEach(oldPoleId => {
      if (importedPoles?.[oldPoleId]) {
        aliases.set(oldPoleId, oldPoleId);
        return;
      }
      const candidates = importedByCanonical.get(S.canonicalPoleIdentity(oldPoleId)) || [];
      if (candidates.length === 1) aliases.set(oldPoleId, candidates[0]);
    });
    return aliases;
  }

  function remapPoleId(poleId, aliases) {
    return aliases.get(poleId) || poleId;
  }

  function remapSpanEndpoints(span, aliases) {
    return {
      ...span,
      fromPole: remapPoleId(span.fromPole, aliases),
      toPole: remapPoleId(span.toPole, aliases),
      ugSourcePoleId: remapPoleId(span.ugSourcePoleId, aliases)
    };
  }

  function physicalSpanKey(span, aliases) {
    if (!span) return "";
    const endpoints = [
      remapPoleId(span.fromPole, aliases),
      remapPoleId(span.toPole, aliases)
    ].filter(Boolean).map(value => S.canonicalPoleIdentity(value)).sort();
    return endpoints.length === 2 ? endpoints.join("<->") : "";
  }

  function endpointPlaceholderGroupKey(row, spans, aliases) {
    const spanKey = physicalSpanKey(spans?.[row.spanId], aliases);
    const poleKey = S.canonicalPoleIdentity(remapPoleId(row.poleId, aliases));
    const ownerKey = normalizedCommOwner(ownerCanonicalOf(row));
    return spanKey && poleKey && ownerKey ? `${poleKey}|${spanKey}|${ownerKey}` : "";
  }

  // normalizeState() creates owner-only rows at a completely empty endpoint.
  // During Update Data those helpers must not become new blank cables when the
  // previous state already owns the same physical connection. Match exact wire
  // IDs first, then reconcile remaining rows one-for-one within the same pole,
  // physical span and owner. Extra new wires remain available to import.
  function discardSupersededEndpointPlaceholders(previous, merged, aliases, reconciliation) {
    const oldGroups = new Map();
    Object.values(previous.spanComms || {}).forEach(source => {
      if (source.isEndpointPlaceholder && !spanCommHasCalculationData(source) && !spanCommHasUserWork(source)) return;
      const row = { ...source, poleId: remapPoleId(source.poleId, aliases) };
      const groupKey = endpointPlaceholderGroupKey(row, previous.spans || {}, aliases);
      if (!groupKey) return;
      if (!oldGroups.has(groupKey)) oldGroups.set(groupKey, []);
      oldGroups.get(groupKey).push(row);
    });

    const placeholderGroups = new Map();
    Object.entries(merged.spanComms || {}).forEach(([key, row]) => {
      if (!row.isEndpointPlaceholder) return;
      const groupKey = endpointPlaceholderGroupKey(row, merged.spans || {}, aliases);
      if (!groupKey) return;
      if (!placeholderGroups.has(groupKey)) placeholderGroups.set(groupKey, []);
      placeholderGroups.get(groupKey).push({ key, row });
    });

    placeholderGroups.forEach((placeholders, groupKey) => {
      const oldRows = [...(oldGroups.get(groupKey) || [])];
      if (!oldRows.length) return;
      placeholders.forEach(placeholder => {
        if (!oldRows.length) return;
        const exactIndex = placeholder.row.wireId
          ? oldRows.findIndex(row => row.wireId && row.wireId === placeholder.row.wireId)
          : -1;
        oldRows.splice(exactIndex >= 0 ? exactIndex : 0, 1);
        delete merged.spanComms[placeholder.key];
        reconciliation.endpointPlaceholdersDiscarded += 1;
      });
    });
  }

  function equipmentMatchScore(importedRow, oldRow) {
    if (!importedRow || !oldRow) return -1;
    const clean = value => String(value || "").trim().toLowerCase();
    if (clean(oldRow.equipmentId) && clean(importedRow.equipmentId) === clean(oldRow.equipmentId)) return 100;
    const samePhysicalRow = ["category", "type", "owner", "orientation", "attachmentHeight", "bottomHeight", "dripLoopHeight"]
      .every(field => clean(importedRow[field]) === clean(oldRow[field]));
    if (samePhysicalRow) return 80;
    if (clean(oldRow.equipmentIndex) && clean(importedRow.equipmentIndex) === clean(oldRow.equipmentIndex)) return 60;
    return -1;
  }

  // Equipment actions are user work. Reimport fresh physical data, then put
  // each saved action back on its matching row. If Excel temporarily omits an
  // acted-on row, keep it so Update Data cannot silently delete that work.
  function mergePowerEquipmentUserWork(importedRows, oldRows, reconciliation) {
    const rows = Array.isArray(importedRows) ? importedRows.map(row => ({ ...row })) : [];
    // A partial Update Data file often has no Equipment sheet at all. In that
    // case the empty imported list means "not supplied", not "delete power".
    if (!rows.length && (oldRows || []).length) return oldRows.map(row => ({ ...row }));
    const claimed = new Set();
    (oldRows || []).filter(row => row.actionActive || row.actionHeight || row.raiseActive || row.secureActive || row.raiseHeight).forEach(oldRow => {
      const match = rows
        .map((row, index) => ({ index, score: claimed.has(index) ? -1 : equipmentMatchScore(row, oldRow) }))
        .filter(item => item.score >= 0)
        .sort((a, b) => b.score - a.score)[0];
      if (match) {
        claimed.add(match.index);
        rows[match.index] = {
          ...rows[match.index],
          actionActive: Boolean(oldRow.actionActive),
          actionHeight: oldRow.actionHeight || "",
          raiseActive: Boolean(oldRow.raiseActive),
          secureActive: Boolean(oldRow.secureActive),
          raiseHeight: oldRow.raiseHeight || ""
        };
        reconciliation.equipmentActionsPreserved += 1;
      } else {
        rows.push({ ...oldRow });
        reconciliation.missingEquipmentActionsPreserved += 1;
      }
    });
    return rows;
  }

  function manualFieldsOf(row) {
    return Array.isArray(row?.manualFields) ? row.manualFields.filter(field => typeof field === "string") : [];
  }

  // Pair every stored row with its updated one. IDs are settled first, so a
  // renumbered row cannot take the match of the row that had its index.
  function pairStoredRows(rows, oldRows, idField, indexField) {
    const clean = value => String(value || "").trim().toLowerCase();
    const claimed = new Set();
    const matches = new Map();
    [idField, indexField].forEach(field => {
      (oldRows || []).forEach(oldRow => {
        const key = clean(oldRow?.[field]);
        if (!key || matches.has(oldRow)) return;
        const index = rows.findIndex((row, position) => !claimed.has(position) && clean(row?.[field]) === key);
        if (index < 0) return;
        claimed.add(index);
        matches.set(oldRow, index);
      });
    });
    return matches;
  }

  // Refresh imported Anchor/Guys facts and keep the fields the operator edited.
  // Update Data may carry a single pole, so a stored row missing from the
  // workbook always stays: its absence is not evidence of removal.
  function mergeStoredRows(importedRows, oldRows, idField, indexField, reconciliation, mergeChildren) {
    const rows = Array.isArray(importedRows) ? importedRows.map(row => ({ ...row })) : [];
    const matches = pairStoredRows(rows, oldRows, idField, indexField);
    (oldRows || []).forEach(oldRow => {
      const edited = manualFieldsOf(oldRow);
      if (!matches.has(oldRow)) {
        rows.push(JSON.parse(JSON.stringify(oldRow)));
        reconciliation[edited.length ? "anchorEditsPreserved" : "missingRowsPreserved"] += 1;
        return;
      }
      const index = matches.get(oldRow);
      const row = preserveValuesMissingFromUpdate(rows[index], oldRow, reconciliation);
      edited.forEach(field => { row[field] = oldRow[field]; });
      row.manualFields = Array.from(new Set([...manualFieldsOf(row), ...edited]));
      mergeChildren?.(row, oldRow);
      rows[index] = row;
      if (edited.length) reconciliation.anchorEditsPreserved += 1;
    });
    return rows;
  }

  function mergeAnchors(importedAnchors, oldAnchors, reconciliation) {
    return mergeStoredRows(importedAnchors, oldAnchors, "anchorId", "anchorIndex", reconciliation, (row, oldRow) => {
      row.guys = mergeStoredRows(row.guys, oldRow.guys, "guyId", "guyIndex", reconciliation);
    });
  }

  // A deleted pole is job-level user intent. Apply its canonical tombstone to
  // the freshly imported graph so Update Data cannot restore it as a renamed
  // Collection row (for example, with STEEL newly appended).
  function suppressDeletedPoles(merged, deletedPoleIds) {
    const deleted = new Set((deletedPoleIds || []).map(S.canonicalPoleIdentity).filter(Boolean));
    if (!deleted.size) return 0;
    const removedPoleIds = Object.keys(merged.poles || {}).filter(id => deleted.has(S.canonicalPoleIdentity(id)));
    if (!removedPoleIds.length) return 0;
    const removed = new Set(removedPoleIds);
    const spanIds = new Set(Object.values(merged.spans || {})
      .filter(span => removed.has(span.fromPole) || removed.has(span.toPole))
      .map(span => span.spanId));
    let foundDependent = true;
    while (foundDependent) {
      foundDependent = false;
      Object.values(merged.spans || {}).forEach(span => {
        if (spanIds.has(span.spanId) || !span.sourceSpanId || !spanIds.has(span.sourceSpanId)) return;
        spanIds.add(span.spanId);
        foundDependent = true;
      });
    }
    removedPoleIds.forEach(id => delete merged.poles[id]);
    spanIds.forEach(id => delete merged.spans[id]);
    ["spanSides", "spanComms", "spanPower"].forEach(mapName => {
      Object.keys(merged[mapName] || {}).forEach(key => {
        const row = merged[mapName][key];
        if (removed.has(row.poleId) || spanIds.has(row.spanId)) delete merged[mapName][key];
      });
    });
    merged.makeReadyReferences = (merged.makeReadyReferences || []).filter(row => !removed.has(row.poleId));
    merged.poleClassChecks = (merged.poleClassChecks || []).filter(row => !removed.has(row.poleId));
    merged.movements = (merged.movements || []).filter(row => !removed.has(row.poleId));
    merged.mr = (merged.mr || []).filter(row => !removed.has(row.poleId));
    merged.warnings = (merged.warnings || []).filter(row => !removed.has(row.poleId) && !spanIds.has(row.spanId));
    return removedPoleIds.length;
  }

  function mergeImportedUpdate(previous, imported) {
    const merged = JSON.parse(JSON.stringify(imported));
    merged.poleIdAliases = { ...(previous.poleIdAliases || {}) };
    // Without this, the last O-Calc run would replace MS edited by hand.
    if (previous.ocalcApplied) merged.ocalcApplied = JSON.parse(JSON.stringify(previous.ocalcApplied));
    applyImportedPoleIdAliases(merged, merged.poleIdAliases);
    // Update Data refreshes workbook facts, but the operator-owned job label
    // remains stable for subsequent Save and export operations.
    merged.jobName = previous.jobName || merged.jobName
      || (S.jobNameFromFileName ? S.jobNameFromFileName(merged.importedFileName) : safeJobFilePart(merged.importedFileName));
    merged.poles = merged.poles || {};
    merged.spans = merged.spans || {};
    merged.spanSides = merged.spanSides || {};
    merged.spanComms = merged.spanComms || {};
    merged.spanPower = merged.spanPower || {};
    const reconciliation = {
      exactCommMatches: 0,
      logicalCommMatches: 0,
      staleDuplicateCommsDiscarded: 0,
      ambiguousCommRowsPreserved: 0,
      endpointPlaceholdersDiscarded: 0,
      unmatchedUserCommsPreserved: 0,
      baselineCommRowsPreserved: 0,
      equipmentActionsPreserved: 0,
      missingEquipmentActionsPreserved: 0,
      anchorEditsPreserved: 0,
      fiberMakeReadyReferencesPreserved: 0,
      fiberMakeReadyReferencesRemoved: 0,
      reviewRowsPreserved: 0,
      blankValuesPreserved: 0,
      missingRowsPreserved: 0,
      deletedPolesSuppressed: 0
    };
    const poleAliases = buildPoleAliasMap(previous.poles || {}, merged.poles);
    discardSupersededEndpointPlaceholders(previous, merged, poleAliases, reconciliation);

    Object.entries(previous.spans || {}).forEach(([spanId, oldSpan]) => {
      const mappedOldSpan = remapSpanEndpoints(oldSpan, poleAliases);
      if (merged.spans?.[spanId]) {
        merged.spans[spanId] = preserveSpanEnvironment(
          preserveValuesMissingFromUpdate(merged.spans[spanId], mappedOldSpan, reconciliation),
          mappedOldSpan
        );
      }
    });

    Object.values(previous.spanSides || {}).forEach(oldSideSource => {
      const oldSide = { ...oldSideSource, poleId: remapPoleId(oldSideSource.poleId, poleAliases) };
      const key = S.keyForSpanSide(oldSide.spanId, oldSide.poleId);
      const newSide = merged.spanSides?.[key];
      if (newSide) {
        const preservedSide = preserveValuesMissingFromUpdate(newSide, oldSide, reconciliation);
        merged.spanSides[key] = {
          ...preservedSide,
          proposedHOA: oldSide.proposedHOA || preservedSide.proposedHOA || "",
          proposedHOAChange: oldSide.proposedHOAChange || preservedSide.proposedHOAChange || "",
          nextPoleProposedAuto: oldSide.proposedHOAChange ? oldSide.nextPoleProposedAuto : preservedSide.nextPoleProposedAuto,
          proposedMidspan: oldSide.proposedMidspan || preservedSide.proposedMidspan || "",
          ocalcMS: oldSide.ocalcMS || preservedSide.ocalcMS || "",
          notes: oldSide.notes || preservedSide.notes || "",
          proposedHOAManual: Boolean(oldSide.proposedHOAManual || preservedSide.proposedHOAManual),
          isProposedExcluded: Boolean(oldSide.isProposedExcluded || preservedSide.isProposedExcluded),
          isSlack: Boolean(oldSide.isSlack || preservedSide.isSlack),
          isManualProposed: Boolean(oldSide.isManualProposed || preservedSide.isManualProposed),
          isAdditionalProposed: Boolean(oldSide.isAdditionalProposed || preservedSide.isAdditionalProposed)
        };
        return;
      }
      if (!spanSideHasUserWork(oldSide)) return;
      merged.spanSides[key] = oldSide;
      reconciliation.missingRowsPreserved += 1;
      if (!merged.spans[oldSide.spanId] && previous.spans?.[oldSide.spanId]) {
        merged.spans[oldSide.spanId] = remapSpanEndpoints(previous.spans[oldSide.spanId], poleAliases);
      }
    });

    const claimedImportedCommKeys = new Set();
    const reconciledCommIdentities = new Map();
    const commIdentity = row => ({
      spanId: String(row?.spanId || ""),
      poleId: String(row?.poleId || ""),
      ownerCanonical: String(S.getOwnerCanonical(row) || row?.ownerCanonical || row?.ownerBase || row?.owner || ""),
      wireId: String(row?.wireId || ""),
      wireIndex: String(row?.wireIndex || "")
    });
    const commIdentityKey = identity => {
      const physicalWireId = identity.wireId
        ? `wire:${identity.wireId}`
        : identity.wireIndex ? `index:${identity.wireIndex}` : "";
      return [
        String(identity.spanId || ""),
        String(identity.poleId || ""),
        normalizedCommOwner(identity.ownerCanonical),
        physicalWireId
      ].join("__");
    };
    const previousCommRows = Object.values(previous.spanComms || {}).map(oldRowSource => ({
        ...oldRowSource,
        poleId: remapPoleId(oldRowSource.poleId, poleAliases),
        remotePoleId: remapPoleId(oldRowSource.remotePoleId, poleAliases),
        manualRemoteMatch: oldRowSource.manualRemoteMatch
          ? { ...oldRowSource.manualRemoteMatch, poleId: remapPoleId(oldRowSource.manualRemoteMatch.poleId, poleAliases) }
          : null
      }));
    const oldCommGroupMembers = new Map();
    previousCommRows.forEach((row, index) => {
      const groupKey = commLogicalGroupKey(row, ownerCanonicalOf);
      if (!oldCommGroupMembers.has(groupKey)) oldCommGroupMembers.set(groupKey, new Set());
      const identity = row.wireId
        ? `wire:${row.wireId}`
        : row.wireIndex ? `index:${row.wireIndex}` : `row:${index}`;
      oldCommGroupMembers.get(groupKey).add(identity);
    });
    const oldCommGroupSizes = new Map(Array.from(oldCommGroupMembers, ([key, members]) => [key, members.size]));
    const newCommGroupSizes = new Map();
    Object.values(merged.spanComms || {}).forEach(row => {
      const groupKey = commLogicalGroupKey(row, ownerCanonicalOf);
      newCommGroupSizes.set(groupKey, (newCommGroupSizes.get(groupKey) || 0) + 1);
    });
    const importedCommKeyFor = row => S.keyForSpanComm(
      row.spanId,
      row.poleId,
      ownerCanonicalOf(row),
      row.wireId || ""
    );
    const groupsWithExactMatches = new Set();
    previousCommRows.forEach(row => {
      if (merged.spanComms[importedCommKeyFor(row)]) {
        groupsWithExactMatches.add(commLogicalGroupKey(row, ownerCanonicalOf));
      }
    });
    // Match rows with the same imported Wire ID before considering any
    // logical fallback. This prevents a transferred row that is now absent
    // from claiming a sibling Telco's remaining imported row.
    previousCommRows.sort((a, b) => {
      const aExact = Boolean(merged.spanComms[importedCommKeyFor(a)]);
      const bExact = Boolean(merged.spanComms[importedCommKeyFor(b)]);
      if (aExact !== bExact) return Number(bExact) - Number(aExact);
      return Number(spanCommHasUserWork(b)) - Number(spanCommHasUserWork(a));
    });
    const processedOldCommIdentities = new Set();
    previousCommRows.forEach(oldRow => {
      const identity = commIdentity(oldRow);
      const identityKey = commIdentityKey(identity);
      const hasStableWireIdentity = Boolean(identity.wireId || identity.wireIndex);
      if (hasStableWireIdentity && processedOldCommIdentities.has(identityKey)) {
        // Canonical pole-ID remapping can expose the same imported wire more
        // than once from old Collection revisions. Only these confirmed same-
        // wire duplicates are safe to collapse.
        reconciliation.staleDuplicateCommsDiscarded += 1;
        return;
      }
      if (hasStableWireIdentity) processedOldCommIdentities.add(identityKey);

      const key = importedCommKeyFor(oldRow);
      const match = findImportedCommMatch(
        merged.spanComms || {},
        key,
        oldRow,
        claimedImportedCommKeys,
        oldCommGroupSizes,
        newCommGroupSizes,
        groupsWithExactMatches,
        ownerCanonicalOf,
        previousCommRows
      );
      if (match.row) {
        if (match.matchType === "exact") reconciliation.exactCommMatches += 1;
        else reconciliation.logicalCommMatches += 1;
        claimedImportedCommKeys.add(match.key);
        const preservedRow = preserveValuesMissingFromUpdate(match.row, oldRow, reconciliation);
        merged.spanComms[match.key] = spanCommHasUserWork(oldRow)
          ? mergeCommUserWork(preservedRow, oldRow)
          : preservedRow;
        reconciledCommIdentities.set(commIdentityKey(commIdentity(oldRow)), commIdentity(merged.spanComms[match.key]));
        return;
      }
      if (match.matchType === "ambiguous") reconciliation.ambiguousCommRowsPreserved += 1;
      const hasUserWork = spanCommHasUserWork(oldRow);
      const hasCalculationData = spanCommHasCalculationData(oldRow);
      if (!hasUserWork && !hasCalculationData) return;
      if (hasUserWork) reconciliation.unmatchedUserCommsPreserved += 1;
      else reconciliation.baselineCommRowsPreserved += 1;
      merged.spanComms[key] = oldRow;
      reconciledCommIdentities.set(commIdentityKey(commIdentity(oldRow)), commIdentity(oldRow));
      reconciliation.missingRowsPreserved += 1;
      if (!merged.spans[oldRow.spanId] && previous.spans?.[oldRow.spanId]) {
        merged.spans[oldRow.spanId] = remapSpanEndpoints(previous.spans[oldRow.spanId], poleAliases);
      }
    });

    Object.values(merged.spanComms || {}).forEach(row => {
      const target = row.manualRemoteMatch;
      if (!target) return;
      const oldTargetKey = commIdentityKey({
        ...target,
        poleId: remapPoleId(target.poleId, poleAliases)
      });
      row.manualRemoteMatch = reconciledCommIdentities.get(oldTargetKey) || null;
    });

    const claimedImportedPowerKeys = new Set();
    Object.entries(previous.spanPower || {}).forEach(([key, oldRowSource]) => {
      const oldRow = { ...oldRowSource, poleId: remapPoleId(oldRowSource.poleId, poleAliases) };
      const match = findImportedPowerMatch(merged.spanPower, key, oldRow, claimedImportedPowerKeys);
      if (match.row) {
        claimedImportedPowerKeys.add(match.key);
        merged.spanPower[match.key] = preserveValuesMissingFromUpdate(match.row, oldRow, reconciliation);
        return;
      }
      // Update Data can be a partial workbook. If its Power sheet omits a
      // different pole, keep that imported power row instead of deleting it.
      // This mirrors the non-destructive merge used for comms and review rows.
      let preservedKey = key;
      if (oldRow.poleId !== oldRowSource.poleId) {
        preservedKey = [oldRow.spanId, oldRow.poleId, oldRow.wireId || oldRow.label || "preserved"].join("__");
      }
      while (merged.spanPower[preservedKey]) preservedKey = `${preservedKey}__preserved`;
      merged.spanPower[preservedKey] = oldRow;
      reconciliation.missingRowsPreserved += 1;
    });

    Object.entries(previous.poles || {}).forEach(([poleId, oldPole]) => {
      const targetPoleId = remapPoleId(poleId, poleAliases);
      const mappedOldPole = { ...oldPole, poleId: targetPoleId };
      if (!merged.poles[targetPoleId]) {
        merged.poles[targetPoleId] = mappedOldPole;
        reconciliation.missingRowsPreserved += 1;
        return;
      }
      const importedPole = merged.poles[targetPoleId];
      const preservedPole = preserveValuesMissingFromUpdate(importedPole, mappedOldPole, reconciliation);
      const preserveManualAncDistance = mappedOldPole.ancDistanceManual === true
        && String(mappedOldPole.ancDistance || "").trim();
      const importedEquipment = importedPole.metadata?.powerEquipment || [];
      const oldEquipment = mappedOldPole.metadata?.powerEquipment || [];
      const powerEquipment = mergePowerEquipmentUserWork(importedEquipment, oldEquipment, reconciliation);
      const importedMetadata = importedPole.metadata || {};
      const oldMetadata = mappedOldPole.metadata || {};
      const hasImportedAnchors = Object.prototype.hasOwnProperty.call(importedMetadata, "anchors");
      const anchors = hasImportedAnchors
        ? mergeAnchors(importedMetadata.anchors, oldMetadata.anchors || [], reconciliation)
        : (oldMetadata.anchors || importedMetadata.anchors);
      const ugSpanId = savedUGSpan(mappedOldPole);
      if (ugSpanId && !merged.spans[ugSpanId] && previous.spans?.[ugSpanId]) {
        merged.spans[ugSpanId] = remapSpanEndpoints(previous.spans[ugSpanId], poleAliases);
      }
      const lowPowerBaseline = importedPole.lowPower
        || mappedOldPole.metadata?.lowPowerBaseline
        || preservedPole.lowPower
        || "";
      merged.poles[targetPoleId] = {
        ...preservedPole,
        poleId: targetPoleId,
        ugActive: Boolean(mappedOldPole.ugActive || preservedPole.ugActive),
        // The import has no one-span UG choice and defaults to every span.
        ugSpanId: savedUGSpan(mappedOldPole) || preservedPole.ugSpanId || "ALL",
        ohgActive: Boolean(mappedOldPole.ohgActive || preservedPole.ohgActive),
        commMovementsActive: mappedOldPole.commMovementsActive !== false && preservedPole.commMovementsActive !== false,
        pcoActive: Boolean(mappedOldPole.pcoActive || preservedPole.pcoActive),
        poleInsetActive: Boolean(mappedOldPole.poleInsetActive || preservedPole.poleInsetActive),
        poleInsetReason: mappedOldPole.poleInsetReason || preservedPole.poleInsetReason || "FAILING_CLEARANCES",
        poleInsetSpanId: mappedOldPole.poleInsetSpanId || preservedPole.poleInsetSpanId || "",
        redTagActive: Boolean(mappedOldPole.redTagActive || preservedPole.redTagActive),
        redTagMinHeight: mappedOldPole.redTagMinHeight || preservedPole.redTagMinHeight || "",
        redTagClass: mappedOldPole.redTagClass || preservedPole.redTagClass || "",
        redTagReason: mappedOldPole.redTagReason || preservedPole.redTagReason || "",
        lessThan12CommClearanceActive: Boolean(mappedOldPole.lessThan12CommClearanceActive || preservedPole.lessThan12CommClearanceActive),
        riserActive: mappedOldPole.riserActive === true || mappedOldPole.riserActive === false
          ? mappedOldPole.riserActive
          : preservedPole.riserActive,
        // The workbook has no proposed ANC size; the import only sets a default.
        ancSize: mappedOldPole.ancSize || preservedPole.ancSize || "",
        ancDistance: preserveManualAncDistance ? mappedOldPole.ancDistance : (preservedPole.ancDistance || ""),
        ancDistanceManual: Boolean(preserveManualAncDistance || preservedPole.ancDistanceManual),
        secondaryDripLoopActive: Boolean(mappedOldPole.secondaryDripLoopActive || preservedPole.secondaryDripLoopActive),
        secondaryDripLoopHoa: mappedOldPole.secondaryDripLoopHoa || preservedPole.secondaryDripLoopHoa || "",
        standaloneProposedHOA: mappedOldPole.standaloneProposedHOA || preservedPole.standaloneProposedHOA || "",
        notes: mappedOldPole.notes || preservedPole.notes || "",
        metadata: {
          ...(preservedPole.metadata || {}),
          lowPowerBaseline,
          powerEquipment,
          ...((oldMetadata.plaExisting || importedMetadata.plaExisting) ? {
            plaExisting: {
              ...(importedMetadata.plaExisting || {}),
              ...(oldMetadata.plaExisting || {})
            }
          } : {}),
          ...(anchors ? { anchors } : {}),
          ...(oldMetadata.proposedANCs ? { proposedANCs: oldMetadata.proposedANCs } : {}),
          ...(oldMetadata.fiberAssignment ? { fiberAssignment: oldMetadata.fiberAssignment } : {}),
          ...(oldMetadata.unitilNotes ? { unitilNotes: oldMetadata.unitilNotes } : {})
        }
      };
    });

    merged.makeReadyReferences = mergeMakeReadyReferences(
      (previous.makeReadyReferences || []).map(row => ({ ...row, poleId: remapPoleId(row.poleId, poleAliases) })),
      merged.makeReadyReferences || [],
      reconciliation,
      merged.poles
    );

    const importedPoleClassById = new Map((merged.poleClassChecks || []).map(row => [S.canonicalPoleIdentity(row.poleId), row]));
    (previous.poleClassChecks || []).forEach(oldRowSource => {
      const oldRow = { ...oldRowSource, poleId: remapPoleId(oldRowSource.poleId, poleAliases) };
      const identity = S.canonicalPoleIdentity(oldRow.poleId);
      const importedRow = importedPoleClassById.get(identity);
      if (!importedRow) {
        importedPoleClassById.set(identity, oldRow);
        reconciliation.missingRowsPreserved += 1;
        return;
      }
      const preserved = preserveValuesMissingFromUpdate(importedRow, oldRow, reconciliation);
      // Birthmark activation is an operator choice, not a workbook fact. Keep
      // an explicit manual on/off value when Update Data refreshes Collection.
      if (Object.prototype.hasOwnProperty.call(oldRow, "birthmarkActive")) {
        preserved.birthmarkActive = Boolean(oldRow.birthmarkActive);
      }
      importedPoleClassById.set(
        identity,
        global.ExcelImport?.recalculatePoleClassCheck
          ? global.ExcelImport.recalculatePoleClassCheck(preserved)
          : preserved
      );
    });
    merged.poleClassChecks = Array.from(importedPoleClassById.values());
    merged.excelReviewSource = mergeExcelReviewSources(
      previous.excelReviewSource || {},
      merged.excelReviewSource || {},
      reconciliation
    );

    merged.settings = {
      ...(merged.settings || {}),
      ...(previous.settings || {}),
      fiberSizes: {
        ...(merged.settings?.fiberSizes || {}),
        ...(previous.settings?.fiberSizes || {})
      }
    };
    // Fiber-tab row edits belong to the operator's job plan, not to an
    // individual Excel snapshot. Keep them through Update Data and follow any
    // pole-ID aliases applied above.
    merged.fiberAssignments = (previous.fiberAssignments || []).map(row => ({
      ...row,
      poleId: remapPoleId(row.poleId, poleAliases)
    })).filter(row => merged.poles?.[row.poleId]);
    // Review decisions belong to the job, not to one workbook snapshot.
    merged.excelReviewIgnoredChecks = { ...(previous.excelReviewIgnoredChecks || {}) };
    merged.deletedPoleIds = Array.from(new Set(previous.deletedPoleIds || []));
    reconciliation.deletedPolesSuppressed = suppressDeletedPoles(merged, merged.deletedPoleIds);
    merged.updateDiagnostics = {
      updatedAt: new Date().toISOString(),
      ...reconciliation
    };
    merged.ui = {
      ...(merged.ui || {}),
      ...(previous.ui || {}),
      hiddenPoleIds: (previous.ui?.hiddenPoleIds || []).map(id => remapPoleId(id, poleAliases)),
      revealedUnknownPoleIds: (previous.ui?.revealedUnknownPoleIds || []).map(id => remapPoleId(id, poleAliases))
    };
    return merged;
  }

  function updateLogValue(value) {
    if (value === undefined) return "(missing)";
    if (value === null) return "null";
    if (typeof value === "object") return JSON.stringify(value);
    return String(value);
  }

  function collectUpdateMapChanges(previousMap, finalMap, entity, fields) {
    const changes = [];
    const keys = new Set([...Object.keys(previousMap || {}), ...Object.keys(finalMap || {})]);
    keys.forEach(key => {
      const before = previousMap?.[key];
      const after = finalMap?.[key];
      if (!before && after) {
        changes.push({ entity, key, action: "Added", field: "(row)", before: "", after: "Present" });
        return;
      }
      if (before && !after) {
        changes.push({ entity, key, action: "Removed", field: "(row)", before: "Present", after: "" });
        return;
      }
      fields.forEach(field => {
        const beforeValue = updateLogValue(before?.[field]);
        const afterValue = updateLogValue(after?.[field]);
        if (beforeValue === afterValue) return;
        changes.push({ entity, key, action: "Changed", field, before: beforeValue, after: afterValue });
      });
    });
    return changes;
  }

  // Update Data is intentionally observable in DevTools. The summary explains
  // reconciliation decisions; the table lists final field-level state changes
  // after aliases, preserved baselines and recalculated values are applied.
  function logExcelUpdateChanges(fileName, previous, finalState) {
    const specs = [
      ["Pole", "poles", ["poleHeight", "lowPower", "poleType", "standaloneProposedHOA", "ugActive", "ugSpanId", "ugSpanMRSpanId", "ugSpanMRText", "ugReason", "ugMRText", "pcoActive", "pcoMRText", "riserActive", "secondaryDripLoopActive", "secondaryDripLoopHoa", "ugRiserDirection", "ancActive", "ancSize", "ancDistance", "ancDistanceManual", "ancDirection", "ancDirectionManual", "dgHoa", "ohgActive", "ohgHoa", "ohgDirection", "redTagActive", "redTagMinHeight", "redTagClass", "redTagReason"]],
      ["Span", "spans", ["fromPole", "toPole", "type", "direction", "bearingDegrees", "lengthDisplay", "environment", "ugActive", "ugReason", "ugSourcePoleId"]],
      ["Proposed", "spanSides", ["proposedHOA", "proposedHOAChange", "isSlack", "endDrop", "ocalcMS", "msProposed", "finalMidspan", "clearanceMSStatus", "proposedFlaggingStatus"]],
      ["Comm", "spanComms", ["owner", "existingHOA", "existingHOAChange", "otherHOA", "otherHOAActive", "remoteHOA", "midspan", "calculatedMidspan", "finalMidspan", "flaggingStatus", "serviceDrop", "downGuy", "transferToNewPole", "resagServiceDrop", "isEndpointPlaceholder"]],
      ["Power", "spanPower", ["attachmentHeight", "attachmentHeightChange", "midspan", "calculatedMidspan", "owner", "size"]]
    ];
    const changes = specs.flatMap(([entity, mapName, fields]) =>
      collectUpdateMapChanges(previous?.[mapName], finalState?.[mapName], entity, fields)
    );
    const counts = mapName => ({
      before: Object.keys(previous?.[mapName] || {}).length,
      after: Object.keys(finalState?.[mapName] || {}).length
    });

    console.groupCollapsed(`[PoleCalc Update Data] ${fileName || "Excel update"}`);
    console.info("Reconciliation summary", finalState.updateDiagnostics || {});
    console.table({
      Poles: counts("poles"),
      Spans: counts("spans"),
      Proposed: counts("spanSides"),
      Comms: counts("spanComms"),
      Power: counts("spanPower")
    });
    if (changes.length) console.table(changes);
    else console.info("No final state fields changed.");
    console.groupEnd();
  }

    return { mergeImportedUpdate, logExcelUpdateChanges };
  }

  global.UpdateDataReconciler = { create };
})(window);
