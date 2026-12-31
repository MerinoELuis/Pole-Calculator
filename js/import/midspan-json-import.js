(function (global) {
  "use strict";

  function text(value) {
    return String(value ?? "").trim();
  }

  function aliasIgnoringCase(aliases, id) {
    const key = Object.keys(aliases).find(name => name.toUpperCase() === id.toUpperCase());
    return key ? aliases[key] : "";
  }

  function canonicalPoleId(value, state) {
    let id = text(value);
    const aliases = state?.poleIdAliases || {};
    const visited = new Set();
    // A former name can belong to another pole now; the current pole wins.
    while (!state?.poles?.[id] && !visited.has(id)) {
      const next = aliases[id] || aliasIgnoringCase(aliases, id);
      if (!next) break;
      visited.add(id);
      id = text(next);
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

  function inches(value) {
    const parsed = global.HeightUtils?.parseHeight?.(value ?? "");
    return Number.isFinite(parsed) ? Math.round(parsed) : null;
  }

  // The run key is the pole id as the file writes it, without case.
  function runKey(id) {
    return text(id).toUpperCase();
  }

  // A span keeps its ends when a pole is renamed, so records use the end.
  function sideKey(span, poleId) {
    return `${span.spanId}|${text(span.fromPole) === text(poleId) ? "from" : "to"}`;
  }

  // The heights O-Calc used for this MS: Proposed at both ends, the next pole
  // height, and for Overlash the messenger that carries the fiber.
  function heightBasis(state, spanId, end) {
    const span = state?.spans?.[spanId];
    if (!span) return null;
    const near = end === "from" ? span.fromPole : span.toPole;
    const far = end === "from" ? span.toPole : span.fromPole;
    const pair = pairKey(near, far, state);
    const connected = state === global.AppStore?.getState?.() && global.AppStore.getConnectedSpans
      ? global.AppStore.getConnectedSpans(near)
      : Object.values(state.spans);
    const parallel = connected.filter(other => pairKey(other?.fromPole, other?.toPole, state) === pair);
    const heightsAt = poleId => {
      const sides = parallel
        .map(other => state.spanSides?.[global.AppStore.keyForSpanSide(other.spanId, poleId)])
        .filter(Boolean);
      return [
        sides.map(side => inches(side.proposedHOA)).filter(value => value !== null).sort((a, b) => a - b),
        inches(state.poles?.[poleId]?.standaloneProposedHOA),
        global.CompactAutoProposed?.existingJobMessengerHoa?.(state, span, poleId, state.settings?.proposedOwner || "") ?? null
      ];
    };
    const own = state.spanSides?.[global.AppStore.keyForSpanSide(spanId, near)];
    return JSON.stringify([heightsAt(near), heightsAt(far), inches(own?.proposedHOAChange)]);
  }

  /**
   * Plans the O-Calc runs that this job has not applied yet.
   * runState is the state in the file that holds the run: its heights are the
   * ones the run used, even if this tab changed them since.
   */
  function planRuns(ocalc, state = global.AppStore?.getState?.() || {}, runState = state) {
    const applied = state.ocalcApplied?.runs || {};
    const entries = Object.entries(ocalc?.poles || {})
      .filter(([, entry]) => entry && typeof entry === "object" && text(entry.runId))
      .map(([id, entry]) => ({ id, entry, runId: text(entry.runId), isNew: applied[runKey(id)] !== text(entry.runId) }));
    if (!entries.some(item => item.isNew)) return null;

    const known = new Set(Object.keys(state.poles || {}).map(id => canonicalPoleId(id, state)));
    const missing = [];
    const latest = new Map();
    const runs = {};
    entries.forEach(item => {
      const poleId = canonicalPoleId(item.id, state);
      if (!known.has(poleId)) {
        if (item.isNew) missing.push({ poleId: item.id, runId: item.runId });
        return;
      }
      if (item.isNew) runs[runKey(item.id)] = item.runId;
      // A renamed pole can have a run under each name. Only the last counts.
      const time = Date.parse(item.entry.writtenAt) || 0;
      const previous = latest.get(poleId);
      if (!previous || time > previous.time || time === previous.time && canonicalPoleId(item.id, {}) === poleId) {
        latest.set(poleId, { ...item, time });
      }
    });

    const chosen = Array.from(latest.values()).filter(item => item.isNew);
    const plan = buildPlan({ Poles: chosen.map(item => ({ Pole: item.id, Spans: item.entry.spans })) }, state);
    const sides = {};
    plan.assignments.forEach(assignment => {
      const span = state.spans[assignment.spanId];
      const key = sideKey(span, assignment.poleId);
      const end = key.slice(key.lastIndexOf("|") + 1);
      sides[key] = {
        value: assignment.value,
        basis: heightBasis(runState, assignment.spanId, end) ?? heightBasis(state, assignment.spanId, end)
      };
    });
    return { ...plan, runs, sides, missing, poles: chosen.map(item => item.id) };
  }

  /** Remembers the applied runs in the job. History keeps this out of Undo. */
  function recordRuns(state, plan) {
    state.ocalcApplied = {
      runs: { ...(state.ocalcApplied?.runs || {}), ...plan.runs },
      sides: { ...(state.ocalcApplied?.sides || {}), ...plan.sides }
    };
  }

  /** True when the MS comes from O-Calc and a height changed after that run. */
  function isOutdated(side, state = global.AppStore?.getState?.()) {
    const span = state?.spans?.[side?.spanId];
    if (!span || !text(side.ocalcMS)) return false;
    const key = sideKey(span, side.poleId);
    const record = state.ocalcApplied?.sides?.[key];
    if (!record) return false;
    const value = inches(side.ocalcMS);
    // An MS entered by hand is the operator's own value.
    if (value === null || Math.abs(value - inches(record.value)) > 1) return false;
    return record.basis !== heightBasis(state, side.spanId, key.slice(key.lastIndexOf("|") + 1));
  }

  global.MidspanJsonImport = Object.freeze({ buildPlan, decimalFeet, heightBasis, isOutdated, planRuns, recordRuns });
})(window);
