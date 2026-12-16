(function (global) {
  "use strict";

  function create({
    S, ownerCanonicalOf, spanRelationOf, getEffectiveCommHOA, ownerDisplayOf,
    normalizeOwnerForMatch, normalizeCommOwnerIdentity, ownerTokens, parseMidspanValue,
    ownMidspanValue, isReferenceSpanComm, getImportedMidspanInchesForComm,
    physicalCommCandidates, samePhysicalSpan
  }) {
    function getLocalCommCandidate(spanId, poleId, ownerBase = "", preferredWireId = "") {
      const target = normalizeOwnerForMatch(ownerBase);
      const candidates = S().getSpanCommsForSpan(spanId).filter(row => row.poleId === poleId);
      const exactWire = candidates.find(row => preferredWireId && row.wireId && row.wireId === preferredWireId);
      if (exactWire) return exactWire;
      return candidates.find(row => target && ownerTokens(row).has(target)) || candidates[0] || null;
    }

    function commMatchIdentity(row) {
      if (!row) return null;
      return {
        spanId: String(row.spanId || ""),
        poleId: String(row.poleId || ""),
        ownerCanonical: String(ownerCanonicalOf(row) || row.owner || ""),
        wireId: String(row.wireId || "")
      };
    }

    function sameCommMatchIdentity(row, identity) {
      return Boolean(row && identity
        && String(row.spanId || "") === String(identity.spanId || "")
        && String(row.poleId || "") === String(identity.poleId || "")
        && normalizeCommOwnerIdentity(ownerCanonicalOf(row) || row.owner || "") === normalizeCommOwnerIdentity(identity.ownerCanonical || "")
        && String(row.wireId || "") === String(identity.wireId || ""));
    }

    function normalizeCableMatchText(value) {
      return String(value || "")
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .toLowerCase()
        .replace(/(\d+(?:\.\d+)?)\s*(?:inches|inch|in)\b/g, "$1")
        .replace(/\b(inches|inch|in)\b/g, " ")
        .replace(/[^a-z0-9.]+/g, " ")
        .replace(/\s+/g, " ")
        .trim();
    }

    function commCableMatchDescriptor(row) {
      if (!row) return "";
      const typeText = row.size || row.cableType || row.wireType || row.type || row.attachmentSizeRaw || "";
      const cableType = normalizeCableMatchText(typeText);
      const fallback = cableType ? "" : [row.construction, row.insulator]
        .map(normalizeCableMatchText).filter(Boolean).join("|");
      return cableType || fallback;
    }

    function commCableMatchToken(row) {
      if (!row) return "";
      const owner = normalizeCommOwnerIdentity(ownerCanonicalOf(row) || row.owner || "");
      return JSON.stringify([owner, Boolean(row.serviceDrop), commCableMatchDescriptor(row) || "unknown"]);
    }

    function sameCommCableType(a, b) {
      if (!a || !b) return false;
      const ownerA = normalizeCommOwnerIdentity(ownerCanonicalOf(a) || a.owner || "");
      const ownerB = normalizeCommOwnerIdentity(ownerCanonicalOf(b) || b.owner || "");
      return ownerA === ownerB
        && Boolean(a.serviceDrop) === Boolean(b.serviceDrop)
        && commCableMatchDescriptor(a) === commCableMatchDescriptor(b);
    }

    function canPairCommCableRows(a, b) {
      if (!a || !b) return false;
      const ownerA = normalizeCommOwnerIdentity(ownerCanonicalOf(a) || a.owner || "");
      const ownerB = normalizeCommOwnerIdentity(ownerCanonicalOf(b) || b.owner || "");
      if (ownerA !== ownerB || Boolean(a.serviceDrop) !== Boolean(b.serviceDrop)) return false;
      const typeA = commCableMatchDescriptor(a);
      const typeB = commCableMatchDescriptor(b);
      // Some imports omit cable size/type on one endpoint. Treat that as
      // unknown—not as a different cable—but only auto-pair it when the
      // physical span has one unambiguous candidate at each end.
      return !typeA || !typeB || typeA === typeB;
    }

    function commOnPoleInches(row) {
      return parseMidspanValue(row?.existingHOA || "");
    }

    function commImportedMatchMidspan(row) {
      if (!row || isReferenceSpanComm(row)) return null;
      return parseMidspanValue(ownMidspanValue(row));
    }

    function stableCommRowKey(row) {
      return [row?.wireId || "", row?.spanId || "", row?.owner || "", row?.size || ""]
        .map(value => String(value).toLowerCase()).join("|");
    }

    function compareCommMatchRows(a, b, valueForRow) {
      const left = valueForRow(a);
      const right = valueForRow(b);
      if (left !== null && right !== null && left !== right) return right - left;
      if (left !== null && right === null) return -1;
      if (left === null && right !== null) return 1;
      return stableCommRowKey(a).localeCompare(stableCommRowKey(b));
    }

    function uniqueExactWireRemote(local, localRows, remoteRows) {
      if (!local?.wireId) return null;
      const sameWireLocals = localRows.filter(row => row.wireId === local.wireId && canPairCommCableRows(row, local));
      const matches = remoteRows.filter(row => row.wireId === local.wireId && canPairCommCableRows(row, local));
      return sameWireLocals.length === 1 && matches.length === 1 ? matches[0] : null;
    }

    function rankedCommMatchRows(local, localRows, remoteRows) {
      const usableLocal = localRows.filter(row => !findManualRemoteComm(row)
        && !uniqueExactWireRemote(row, localRows, remoteRows));
      const usableRemote = remoteRows.filter(row => {
        const linked = findManualRemoteComm(row);
        if (linked) return false;
        return !uniqueExactWireRemote(row, remoteRows, localRows);
      });
      const hasLocalMidspan = usableLocal.some(row => commImportedMatchMidspan(row) !== null);
      const hasRemoteMidspan = usableRemote.some(row => commImportedMatchMidspan(row) !== null);
      let localValue;
      let remoteValue;
      if (hasLocalMidspan && !hasRemoteMidspan) {
        localValue = commImportedMatchMidspan;
        remoteValue = commOnPoleInches;
      } else if (hasRemoteMidspan && !hasLocalMidspan) {
        localValue = commOnPoleInches;
        remoteValue = commImportedMatchMidspan;
      } else {
        // If both ends contain a Midspan, it is duplicate information for this
        // physical wire, not a second ranking signal. If neither does, the
        // pairing cannot affect a Midspan calculation, so use a stable order.
        localValue = commOnPoleInches;
        remoteValue = commOnPoleInches;
      }
      return {
        localRows: usableLocal.slice().sort((a, b) => compareCommMatchRows(a, b, localValue)),
        remoteRows: usableRemote.slice().sort((a, b) => compareCommMatchRows(a, b, remoteValue)),
        hasAnyMidspan: hasLocalMidspan || hasRemoteMidspan,
        hasLocalMidspan,
        hasRemoteMidspan,
        localValue,
        remoteValue
      };
    }

    function commMatchOutcomeInches(local, remote) {
      const remoteDelta = remoteMovementDelta(remote);
      const localBaseline = commImportedMatchMidspan(local);
      if (localBaseline === null) {
        // When only the opposite endpoint has the measured Midspan, that value
        // is used as the source baseline. Same-height attachments with the same
        // movement are interchangeable, even if those source Midspans differ.
        return commImportedMatchMidspan(remote) === null ? null : remoteDelta;
      }
      const localDelta = remoteMovementDelta(local);
      if (localDelta === null || remoteDelta === null) return null;
      return localBaseline + Math.round((localDelta + remoteDelta) / 2);
    }

    function getCommMatchRankCandidates(local, ranked) {
      const { localRows, remoteRows, localValue, remoteValue } = ranked;
      const index = localRows.indexOf(local);
      if (index < 0 || !remoteRows.length) return [];
      const indices = new Set([index]);
      const expandTie = (rows, valueForRow, row, includeIndices) => {
        const value = valueForRow(row);
        rows.forEach((candidate, candidateIndex) => {
          const candidateValue = valueForRow(candidate);
          if (candidateValue === value) includeIndices.add(candidateIndex);
        });
      };
      expandTie(localRows, localValue, local, indices);
      const assignedRemote = remoteRows[index];
      if (assignedRemote) expandTie(remoteRows, remoteValue, assignedRemote, indices);
      return Array.from(indices)
        .filter(candidateIndex => candidateIndex < remoteRows.length)
        .map(candidateIndex => remoteRows[candidateIndex]);
    }

    function findManualRemoteComm(spanComm) {
      const identity = spanComm?.manualRemoteMatch;
      if (!identity) return null;
      const span = S().getSpan(spanComm.spanId || "");
      const expectedPole = span ? S().getOtherPoleId(span, spanComm.poleId) : "";
      if (!expectedPole) return null;
      const rows = Object.values(S().getState().spanComms || {});
      const target = rows.find(row => sameCommMatchIdentity(row, identity));
      if (!target || target.poleId !== expectedPole || !canPairCommCableRows(target, spanComm)
        || !samePhysicalSpan(S().getSpan(target.spanId), span)) return null;
      // A valid manual match is a reciprocal, one-to-one relationship. Ignore
      // stale or half-written references rather than allowing a reused cable.
      return sameCommMatchIdentity(spanComm, target.manualRemoteMatch) ? target : null;
    }

    function remoteMovementDelta(row) {
      const existing = parseMidspanValue(row?.existingHOA || "");
      const current = parseMidspanValue(getEffectiveCommHOA(row));
      return existing === null || current === null ? null : current - existing;
    }

    function getRemoteCommMatchResult(spanId, poleId, ownerBase = "", preferredWireId = "", referenceComm = null) {
      const span = S().getSpan(spanId);
      if (!span) return { row: null, status: "MISSING", candidates: [] };
      const otherPole = S().getOtherPoleId(span, poleId);
      if (!otherPole) return { row: null, status: "MISSING", candidates: [] };
      const local = referenceComm?.spanId === spanId && referenceComm?.poleId === poleId
        ? referenceComm
        : getLocalCommCandidate(spanId, poleId, ownerBase, preferredWireId) || {
        spanId,
        poleId,
        owner: ownerBase,
        ownerBase,
        wireId: preferredWireId
        };
      if (preferredWireId && !local.wireId) local.wireId = preferredWireId;
      const manuallyMatched = findManualRemoteComm(local);
      if (manuallyMatched) return { row: manuallyMatched, status: "MANUAL", candidates: [manuallyMatched] };

      const { localRows: spanLocalRows, remoteRows: spanRemoteRows } = commRowsForPhysicalMatch(spanId, poleId);
      const localRows = spanLocalRows.filter(row => canPairCommCableRows(row, local));
      const remoteRows = spanRemoteRows.filter(row => canPairCommCableRows(row, local));
      const exact = uniqueExactWireRemote(local, localRows, remoteRows);
      if (exact) return { row: exact, status: "EXACT", candidates: [exact] };
      const ranked = rankedCommMatchRows(local, localRows, remoteRows);
      const hasUnknownCableType = [...ranked.localRows, ...ranked.remoteRows]
        .some(row => !commCableMatchDescriptor(row));
      if (hasUnknownCableType && ranked.localRows.length && ranked.remoteRows.length
        && (ranked.localRows.length !== 1 || ranked.remoteRows.length !== 1)) {
        return { row: null, status: "AMBIGUOUS", candidates: ranked.remoteRows };
      }
      const localRank = ranked.localRows.indexOf(local);
      const candidates = ranked.remoteRows;
      if (!candidates.length) return { row: null, status: "MISSING", candidates: [] };
      if (localRank < 0) return { row: null, status: "MISSING", candidates };

      const row = candidates[localRank] || null;
      const equivalentRows = getCommMatchRankCandidates(local, ranked);
      const outcomes = new Set(equivalentRows.map(candidate => {
        const outcome = commMatchOutcomeInches(local, candidate);
        return outcome === null ? "unknown" : String(outcome);
      }));
      const unmatchedRows = ranked.localRows.length !== ranked.remoteRows.length;
      if (ranked.hasAnyMidspan && (outcomes.size > 1
        || (unmatchedRows && candidates.some(candidate => remoteMovementDelta(candidate) !== 0)))) {
        return { row: null, status: "AMBIGUOUS", candidates: equivalentRows.length ? equivalentRows : candidates };
      }
      return {
        row,
        status: candidates.length > 1 || equivalentRows.length > 1 ? "EQUIVALENT" : "UNIQUE",
        candidates: equivalentRows.length ? equivalentRows : [row].filter(Boolean)
      };
    }

    function findRemoteComm(spanId, poleId, ownerBase = "", preferredWireId = "", referenceComm = null) {
      return getRemoteCommMatchResult(spanId, poleId, ownerBase, preferredWireId, referenceComm).row;
    }

    function reciprocalMidspanSourceResult(spanComm) {
      if (!spanComm) return { row: null, status: "MISSING", candidates: [] };
      const span = S().getSpan(spanComm.spanId || "");
      if (!span) return { row: null, status: "MISSING", candidates: [] };
      const manuallyMatched = findManualRemoteComm(spanComm);
      if (manuallyMatched && parseMidspanValue(ownMidspanValue(manuallyMatched)) !== null) {
        return { row: manuallyMatched, status: "MANUAL", candidates: [manuallyMatched] };
      }
      const candidates = physicalCommCandidates(span)
        .filter(candidate => candidate !== spanComm)
        .filter(candidate => {
          const candidateSpan = S().getSpan(candidate.spanId || "");
          return samePhysicalSpan(candidateSpan, span);
        })
        .filter(candidate => sameCommCableType(candidate, spanComm))
        .filter(candidate => parseMidspanValue(ownMidspanValue(candidate)) !== null);
      if (!candidates.length) return { row: null, status: "MISSING", candidates: [] };
      const exactWireMatches = spanComm.wireId
        ? candidates.filter(candidate => candidate.wireId && candidate.wireId === spanComm.wireId)
        : [];
      if (exactWireMatches.length === 1) return { row: exactWireMatches[0], status: "EXACT", candidates: exactWireMatches };
      const importedMidspans = new Set(candidates.map(candidate => String(parseMidspanValue(ownMidspanValue(candidate)))));
      if (candidates.length > 1 && importedMidspans.size > 1) {
        return { row: null, status: "AMBIGUOUS", candidates };
      }

      const ranked = candidates.sort((a, b) => {
        const aSpan = S().getSpan(a.spanId || "");
        const bSpan = S().getSpan(b.spanId || "");
        const aExactWire = Boolean(spanComm.wireId && a.wireId && spanComm.wireId === a.wireId);
        const bExactWire = Boolean(spanComm.wireId && b.wireId && spanComm.wireId === b.wireId);
        const aSamePole = a.poleId === spanComm.poleId;
        const bSamePole = b.poleId === spanComm.poleId;
        const aFore = /fore\s*span|forespan/.test(spanRelationOf(aSpan).toLowerCase());
        const bFore = /fore\s*span|forespan/.test(spanRelationOf(bSpan).toLowerCase());
        const aScore = (aExactWire ? 100 : 0) + (aSamePole ? 20 : 0) + (aFore ? 10 : 0);
        const bScore = (bExactWire ? 100 : 0) + (bSamePole ? 20 : 0) + (bFore ? 10 : 0);
        return bScore - aScore || `${a.owner}${a.wireId || ""}`.localeCompare(`${b.owner}${b.wireId || ""}`);
      });
      return { row: ranked[0] || null, status: candidates.length > 1 ? "EQUIVALENT" : "UNIQUE", candidates };
    }

    function findReciprocalMidspanSourceComm(spanComm) {
      return reciprocalMidspanSourceResult(spanComm).row;
    }

    function findMidspanSourceComm(spanComm) {
      if (!spanComm) return null;
      const ownMidspan = getImportedMidspanInchesForComm(spanComm);
      if (ownMidspan !== null) return spanComm;
      // A reciprocal REF row can use the measured value from the same physical
      // pole pair. Do not borrow from the previous/next span or another route.
      return findReciprocalMidspanSourceComm(spanComm);
    }

    function commMidspanMatchIssue(spanComm) {
      if (!spanComm) return "";
      const remoteResult = getRemoteCommMatchResult(
        spanComm.spanId,
        spanComm.poleId,
        ownerCanonicalOf(spanComm),
        spanComm.wireId || "",
        spanComm
      );
      if (remoteResult.status === "AMBIGUOUS") return "AMBIGUOUS_REMOTE";
      if (getImportedMidspanInchesForComm(spanComm) === null
        && reciprocalMidspanSourceResult(spanComm).status === "AMBIGUOUS") return "AMBIGUOUS_BASELINE";
      return "";
    }

    function commRowsForPhysicalMatch(spanId, poleId) {
      const span = S().getSpan(spanId);
      if (!span) return { localRows: [], remoteRows: [] };
      const otherPoleId = S().getOtherPoleId(span, poleId);
      if (!otherPoleId) return { localRows: [], remoteRows: [] };
      const localRows = S().getSpanCommsForPole(poleId).filter(row => row.spanId === spanId);
      const physicalRemoteRows = S().getSpanCommsForPole(otherPoleId).filter(row =>
        samePhysicalSpan(S().getSpan(row.spanId), span)
      );
      const relation = spanRelationOf(span).toLowerCase();
      const preferredRelation = /fore\s*span|forespan/.test(relation)
        ? /back\s*span|backspan/
        : /back\s*span|backspan/.test(relation) ? /fore\s*span|forespan/ : null;
      const preferredRemoteRows = preferredRelation
        ? physicalRemoteRows.filter(row => preferredRelation.test(spanRelationOf(S().getSpan(row.spanId)).toLowerCase()))
        : [];
      const sameIdRemoteRows = physicalRemoteRows.filter(row => row.spanId === spanId);
      const remoteRows = preferredRemoteRows.length
        ? preferredRemoteRows
        : sameIdRemoteRows.length ? sameIdRemoteRows : physicalRemoteRows;
      return { localRows, remoteRows };
    }

    function pairingGroupRows(poleId, otherPoleId, ownerToken = "", cableToken = "", spanId = "") {
      const sourceSpanId = spanId || S().getConnectedSpans(poleId)
        .find(span => S().getOtherPoleId(span, poleId) === otherPoleId)?.spanId || "";
      const { localRows: allLocalRows, remoteRows: allRemoteRows } = commRowsForPhysicalMatch(sourceSpanId, poleId);
      const localRows = allLocalRows.filter(row => {
        const token = normalizeCommOwnerIdentity(ownerCanonicalOf(row));
        return (!ownerToken || token === ownerToken)
          && (!cableToken || commCableMatchToken(row) === cableToken);
      });
      const remoteRows = allRemoteRows.filter(row => localRows.some(local => canPairCommCableRows(local, row)));
      return { localRows, remoteRows };
    }

    function getCommPairingWarnings(poleId) {
      const groups = new Map();
      S().getSpanCommsForPole(poleId).forEach(row => {
        const span = S().getSpan(row.spanId);
        if (!span || span.fromPole !== poleId || /back\s*span|backspan/i.test(spanRelationOf(span))) return;
        const otherPoleId = span ? S().getOtherPoleId(span, poleId) : "";
        const ownerToken = normalizeCommOwnerIdentity(ownerCanonicalOf(row));
        if (!otherPoleId || !ownerToken) return;
        const cableToken = commCableMatchToken(row);
        const key = JSON.stringify([poleId, otherPoleId, row.spanId, cableToken]);
        if (!groups.has(key)) groups.set(key, {
          key, poleId, otherPoleId, ownerToken, cableToken,
          owner: ownerDisplayOf(row) || row.owner || ownerCanonicalOf(row),
          cableLabel: [ownerDisplayOf(row) || row.owner || "Comm", row.size || row.cableType || row.type || "Cable"]
            .filter(Boolean).join(" · "),
          spanId: row.spanId
        });
      });

      return Array.from(groups.values()).filter(group => {
        const { localRows, remoteRows } = pairingGroupRows(
          group.poleId, group.otherPoleId, group.ownerToken, group.cableToken, group.spanId
        );
        if (!localRows.length || !remoteRows.length) return false;
        const hasAnyMidspan = [...localRows, ...remoteRows]
          .some(row => commImportedMatchMidspan(row) !== null);
        if (!hasAnyMidspan) return false;
        const unmatched = localRows.filter(local => {
          if (findManualRemoteComm(local)) return false;
          return !uniqueExactWireRemote(local, localRows, remoteRows);
        });
        if (!unmatched.length) return false;
        const reserved = new Set();
        remoteRows.forEach(remote => {
          const linked = findManualRemoteComm(remote);
          if (linked && linked.poleId === group.poleId) reserved.add(JSON.stringify(commMatchIdentity(linked)));
        });
        localRows.forEach(local => {
          const exact = uniqueExactWireRemote(local, localRows, remoteRows);
          if (exact) reserved.add(JSON.stringify(commMatchIdentity(exact)));
        });
        const candidates = remoteRows.filter(remote => !reserved.has(JSON.stringify(commMatchIdentity(remote))));
        if (!candidates.length) return false;
        const ambiguousRows = unmatched.filter(local => getRemoteCommMatchResult(
          local.spanId, local.poleId, ownerCanonicalOf(local), local.wireId || "", local
        ).status === "AMBIGUOUS");
        const countMismatch = unmatched.length !== candidates.length;
        const movedEndpoint = [...localRows, ...remoteRows].some(row => remoteMovementDelta(row) !== 0);
        if (!ambiguousRows.length && !(countMismatch && movedEndpoint)) return false;
        group.localRows = localRows;
        group.remoteRows = remoteRows;
        group.unmatchedRows = unmatched;
        group.candidateRows = candidates;
        group.affectedRows = [...unmatched, ...candidates].map(commMatchIdentity);
        group.spanId = localRows[0]?.spanId || group.spanId;
        group.reason = "Cable matches need review before Midspan can be calculated.";
        return true;
      });
    }

    function setCommRemoteMatchPairs(poleId, otherPoleId, ownerToken, pairs = [], cableToken = "", spanId = "") {
      const { localRows, remoteRows } = pairingGroupRows(poleId, otherPoleId, ownerToken, cableToken, spanId);
      if (!localRows.length || !remoteRows.length) return { ok: false, reason: "The cable rows for this span are no longer available." };
      const resolvedPairs = [];
      const claimedRemote = new Set();
      for (const pair of pairs) {
        const local = localRows.find(row => sameCommMatchIdentity(row, pair?.local));
        const remote = pair?.remote ? remoteRows.find(row => sameCommMatchIdentity(row, pair.remote)) : null;
        if (!local || (pair?.remote && !remote)) return { ok: false, reason: "One of the selected cable rows changed. Reopen Match Cables and try again." };
        if (remote) {
          const remoteKey = JSON.stringify(commMatchIdentity(remote));
          if (claimedRemote.has(remoteKey)) return { ok: false, reason: "Each cable at the other pole can be matched only once." };
          if (!canPairCommCableRows(local, remote)) return { ok: false, reason: "Only cables with the same owner and compatible cable type can be paired." };
          const localSpan = S().getSpan(local.spanId);
          if (!samePhysicalSpan(localSpan, S().getSpan(remote.spanId))
            || S().getOtherPoleId(localSpan, local.poleId) !== remote.poleId) {
            return { ok: false, reason: "The selected cables must be opposite ends of the same physical span." };
          }
          claimedRemote.add(remoteKey);
          resolvedPairs.push({ local, remote });
        } else {
          resolvedPairs.push({ local, remote: null });
        }
      }

      const selectedLocals = new Set(resolvedPairs.map(pair => JSON.stringify(commMatchIdentity(pair.local))));
      if (selectedLocals.size !== localRows.length) return { ok: false, reason: "Include every cable row in the matching table." };

      [...localRows, ...remoteRows].forEach(row => {
        if (row.manualRemoteMatch) S().upsertSpanComm({ ...row, manualRemoteMatch: null });
      });
      resolvedPairs.forEach(({ local, remote }) => {
        if (!remote) return;
        S().upsertSpanComm({ ...local, manualRemoteMatch: commMatchIdentity(remote), midspanMatchStatus: "" });
        S().upsertSpanComm({ ...remote, manualRemoteMatch: commMatchIdentity(local), midspanMatchStatus: "" });
      });
      return { ok: true, affectedPoleIds: [poleId, otherPoleId], changed: true };
    }

    return {
      canPairCommCableRows, getRemoteCommMatchResult, findRemoteComm,
      findReciprocalMidspanSourceComm, findMidspanSourceComm, commMidspanMatchIssue,
      commRowsForPhysicalMatch, getCommPairingWarnings, setCommRemoteMatchPairs
    };
  }

  global.CableMatching = Object.freeze({ create });
})(window);
