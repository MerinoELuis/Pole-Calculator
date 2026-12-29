(function (global) {
  "use strict";

  function text(value) {
    return String(value ?? "").trim();
  }

  function canonicalPoleId(value, state) {
    let id = text(value);
    const aliases = state?.poleIdAliases || {};
    const visited = new Set();
    while (aliases[id] && !visited.has(id)) {
      visited.add(id);
      id = text(aliases[id]);
    }
    return global.AppStore?.canonicalPoleIdentity?.(id)
      || id.toUpperCase().replace(/\s+(STEEL|RECOLLECT|T|UG|PCO)(?:\s+(STEEL|RECOLLECT|T|UG|PCO))*$/i, "").trim();
  }

  function pairKey(left, right, state) {
    const a = canonicalPoleId(left, state);
    const b = canonicalPoleId(right, state);
    return a && b && a !== b ? [a, b].sort().join("\u0000") : "";
  }

  function decimalFeet(span) {
    const feetValue = span?.MsFeet ?? span?.msFeet;
    if (feetValue !== null && feetValue !== undefined && text(feetValue)) {
      const parsed = Number(feetValue);
      if (Number.isFinite(parsed) && parsed > 0) return String(Number(parsed.toFixed(3)));
    }

    const inches = global.HeightUtils?.parseHeight?.(span?.Ms ?? span?.ms);
    if (Number.isFinite(inches) && inches > 0) return String(Number((inches / 12).toFixed(3)));
    return "";
  }

  function buildPlan(payload, state = global.AppStore?.getState?.() || {}) {
    const poleRows = payload?.Poles ?? payload?.poles;
    if (!Array.isArray(poleRows)) {
      return { ok: false, reason: "This is not a Midspans JSON file: Poles must be an array.", assignments: [] };
    }

    const spans = Object.values(state?.spans || {}).filter(span => span?.fromPole && span?.toPole);
    const spansByPair = new Map();
    spans.forEach(span => {
      const key = pairKey(span.fromPole, span.toPole, state);
      if (!key) return;
      if (!spansByPair.has(key)) spansByPair.set(key, []);
      spansByPair.get(key).push(span);
    });

    const assignmentsBySide = new Map();
    const conflictedSides = new Set();
    const unmatched = [];
    const unavailable = [];
    const invalid = [];
    const ambiguous = [];
    let sourceSpanRecordCount = 0;

    poleRows.forEach(poleRow => {
      const sourcePoleId = text(poleRow?.Pole ?? poleRow?.pole);
      const sourceSpans = poleRow?.Spans ?? poleRow?.spans;
      if (Array.isArray(sourceSpans)) sourceSpanRecordCount += sourceSpans.length;
      if (!Array.isArray(sourceSpans)) return;
      if (!sourcePoleId) {
        sourceSpans.forEach(span => invalid.push("(missing source pole) → " + (text(span?.To ?? span?.to) || "(missing endpoint)")));
        return;
      }

      sourceSpans.forEach(sourceSpan => {
        const toPoleId = text(sourceSpan?.To ?? sourceSpan?.to);
        const label = `${sourcePoleId} → ${toPoleId || "(missing endpoint)"}`;
        if (!toPoleId) {
          invalid.push(label);
          return;
        }
        if (sourceSpan?.Available === false || sourceSpan?.available === false) {
          unavailable.push(label);
          return;
        }

        const value = decimalFeet(sourceSpan);
        if (!value) {
          invalid.push(label);
          return;
        }

        const candidates = spansByPair.get(pairKey(sourcePoleId, toPoleId, state)) || [];
        if (!candidates.length) {
          unmatched.push(label);
          return;
        }

        const fromId = canonicalPoleId(sourcePoleId, state);
        const toId = canonicalPoleId(toPoleId, state);
        const sameDirection = candidates.filter(span =>
          canonicalPoleId(span.fromPole, state) === fromId
          && canonicalPoleId(span.toPole, state) === toId
        );
        const selected = sameDirection.length === 1
          ? sameDirection[0]
          : sameDirection.length > 1
            ? null
            : candidates.length === 1 ? candidates[0] : null;
        if (!selected) {
          ambiguous.push(label);
          return;
        }

        const actualPoleId = [selected.fromPole, selected.toPole]
          .find(id => canonicalPoleId(id, state) === fromId);
        if (!actualPoleId) {
          unmatched.push(label);
          return;
        }

        const key = `${selected.spanId}\u0000${actualPoleId}`;
        if (conflictedSides.has(key)) {
          ambiguous.push(label);
          return;
        }
        const previous = assignmentsBySide.get(key);
        if (previous && previous.value !== value) {
          assignmentsBySide.delete(key);
          conflictedSides.add(key);
          ambiguous.push(label);
          return;
        }
        if (!previous) assignmentsBySide.set(key, {
          spanId: selected.spanId,
          poleId: actualPoleId,
          value,
          source: label
        });
      });
    });

    return {
      ok: true,
      hasSourceSpanRecords: sourceSpanRecordCount > 0,
      assignments: Array.from(assignmentsBySide.values()),
      unmatched,
      unavailable,
      invalid,
      ambiguous
    };
  }

  global.MidspanJsonImport = Object.freeze({ buildPlan, decimalFeet });
})(window);
