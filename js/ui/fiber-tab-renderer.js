(function (global) {
  "use strict";

  const FIBER_TYPES = ["24CT Fiber", "48CT Fiber", "72CT Fiber", "96CT Fiber", "144CT Fiber", "MST"];
  const MESSENGER_ONLY = "Messenger only";
  const MESSENGER_SIZES = ["6.6M", "6M", "10M", "12.5M", "20M", "25M"];
  const MESSENGER_DIAMETERS = Object.freeze({
    "6M": "0.242",
    "6.6M": "0.25",
    "10M": "0.306",
    "12.5M": "0.343",
    "20M": "0.444",
    "25M": "0.519"
  });
  // Choose poles is hidden at the operator's request while routes come from an
  // imported plan. Set to true to show it again.
  const SHOW_POLE_SELECTION = false;
  // Selector value that returns a route to its destination outside the job.
  const OUTSIDE_JOB = "outside-job";
  const DIRECTIONS = ["N", "NE", "E", "SE", "S", "SW", "W", "NW"];
  const OPPOSITE = { N: "S", NE: "SW", E: "W", SE: "NW", S: "N", SW: "NE", W: "E", NW: "SE" };
  const DIRECTION_BEARING = { N: 0, NE: 45, E: 90, SE: 135, S: 180, SW: 225, W: 270, NW: 315 };

  function text(value) {
    return String(value ?? "").trim();
  }

  function comparePoleIds(left, right) {
    const first = text(left);
    const second = text(right);
    return first.localeCompare(second, undefined, { numeric: true, sensitivity: "base" })
      || first.localeCompare(second);
  }

  function canonicalPoleId(value) {
    return global.AppStore?.canonicalPoleIdentity?.(value)
      || text(value).toUpperCase().replace(/\s+(STEEL|RECOLLECT|T|UG|PCO)(?:\s+(STEEL|RECOLLECT|T|UG|PCO))*$/i, "").trim();
  }

  function collectionPoleIds(state) {
    const aliases = state?.poleIdAliases || {};
    const pick = global.ExcelImport?.pick;
    const collectionRows = state?.excelReviewSource?.collection?.rows || [];
    const ids = new Set();
    collectionRows.forEach(row => {
      const value = typeof pick === "function"
        ? pick(row, ["Id", "Pole ID", "PoleId", "PoleName", "Structure Number", "Pole"], { contains: false })
        : Object.entries(row || {}).find(([key]) => ["id", "poleid", "polename", "structurenumber", "pole"].includes(String(key).toLowerCase().replace(/[^a-z0-9]/g, "")))?.[1];
      const id = text(value);
      if (id) ids.add(canonicalPoleId(aliases[id] || id));
    });
    // Older saved jobs may not retain raw Collection rows. Pole Type Check is
    // built exclusively from Collection, so it is a safe compatibility source.
    if (!ids.size) {
      (state?.poleClassChecks || []).forEach(row => {
        const id = text(aliases[text(row?.poleId)] || row?.poleId);
        if (id) ids.add(canonicalPoleId(id));
      });
    }
    return ids;
  }

  function isCollectionPole(state, poleId) {
    return collectionPoleIds(state).has(canonicalPoleId(poleId));
  }

  function poleRecord(state, poleId) {
    const exact = state?.poles?.[poleId];
    if (exact) return exact;
    const canonical = canonicalPoleId(poleId);
    return Object.values(state?.poles || {}).find(pole => canonicalPoleId(pole?.poleId) === canonical) || null;
  }

  function normalizedMessengerSize(value) {
    const match = text(value).match(/\b(12\.5|25|20|10|6\.6|6)\s*MM?\b/i);
    return match ? `${match[1]}M` : "";
  }

  function messengerDiameterFor(value, settings = {}) {
    const size = normalizedMessengerSize(value);
    if (!size) return "";
    return text(settings?.fiberPlanDefaults?.messengerDiameters?.[size])
      || (size === "6.6M" ? text(settings?.attachmentMessengerSize) : "")
      || MESSENGER_DIAMETERS[size]
      || "";
  }

  function isNewMessengerAllowed(value) {
    const size = normalizedMessengerSize(value);
    return size === "6M" || size === "6.6M";
  }

  function requiresNewMessenger(row) {
    return installType(row?.installType) === "NEW" && row?.fiberType !== MESSENGER_ONLY;
  }

  // Overlash adds only fiber to the existing cable, so it never uses a messenger.
  function usesMessenger(row) {
    return installType(row?.installType) !== "OVERLASH";
  }

  function poleMessengerSize(state, poleId, reference = null, raw = "") {
    const saved = normalizedMessengerSize(poleRecord(state, poleId)?.metadata?.fiberAssignment?.messengerSize);
    if (saved) return saved;
    return normalizedMessengerSize(reference?.attachmentMessenger) || normalizedMessengerSize(raw);
  }

  function escapeHtml(value) {
    return String(value ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#039;");
  }

  function splitFiberComponents(value) {
    const source = text(value);
    if (!source) return [];
    const parts = [];
    let depth = 0;
    let start = 0;
    for (let index = 0; index < source.length; index += 1) {
      const character = source[index];
      if (character === "(") depth += 1;
      else if (character === ")") depth = Math.max(0, depth - 1);
      else if ((character === "/" || character === "+") && depth === 0) {
        const part = source.slice(start, index).trim();
        if (part) parts.push(part);
        start = index + 1;
      }
    }
    const last = source.slice(start).trim();
    if (last) parts.push(last);
    return parts;
  }

  function parseFiberComponent(value) {
    const raw = text(value);
    if (!raw) return null;
    const isMst = /\bMST\b/i.test(raw);
    const countMatch = raw.match(/\b(\d+)\s*CT\b/i);
    if (!isMst && !countMatch) return null;
    const directionGroup = Array.from(raw.matchAll(/\(([^)]+)\)/g))
      .map(match => text(match[1]).toUpperCase())
      .find(group => group.split(/[\/,;\s]+/).some(token => DIRECTIONS.includes(token))) || "";
    const directions = directionGroup
      .split(/[\/,;\s]+/)
      .filter(token => DIRECTIONS.includes(token))
      .filter((token, index, tokens) => tokens.indexOf(token) === index);
    const portsMatch = isMst ? raw.match(/\b(8|16)\s*[- ]?PORTS?\b/i) : null;
    return {
      raw,
      fiberType: isMst ? "MST" : `${Number(countMatch[1])}CT Fiber`,
      directions,
      mstPorts: portsMatch ? portsMatch[1] : ""
    };
  }

  function messengerOnlyComponent(reference, raw) {
    const source = text(raw || reference?.attachmentMessenger);
    const messenger = text(reference?.attachmentMessenger)
      || source.match(/\b\d+(?:\.\d+)?\s*M\b/i)?.[0]
      || "";
    if (!messenger || /\b(?:fiber|\d+\s*CT|MST)\b/i.test(source)) return null;
    return { raw: source || messenger, fiberType: MESSENGER_ONLY, directions: [], mstPorts: "" };
  }

  function normalizedDirection(value) {
    const direction = text(value).toUpperCase();
    return DIRECTIONS.includes(direction) ? direction : "";
  }

  function directionFromBearing(value) {
    const bearing = Number(value);
    if (!Number.isFinite(bearing)) return "";
    const normalized = ((bearing % 360) + 360) % 360;
    return DIRECTIONS[Math.round(normalized / 45) % 8];
  }

  function directionAtPole(span, poleId) {
    const bearing = Number(span?.bearingDegrees);
    if (Number.isFinite(bearing)) {
      return directionFromBearing(bearing + (span.fromPole === poleId ? 0 : 180));
    }
    const imported = normalizedDirection(span?.direction);
    return span?.fromPole === poleId ? imported : (OPPOSITE[imported] || "");
  }

  function bearingAtPole(span, poleId) {
    const bearing = Number(span?.bearingDegrees);
    if (!Number.isFinite(bearing)) return null;
    return ((bearing + (span.fromPole === poleId ? 0 : 180)) % 360 + 360) % 360;
  }

  function angularDistance(first, second) {
    if (!Number.isFinite(first) || !Number.isFinite(second)) return null;
    const difference = Math.abs(first - second) % 360;
    return Math.min(difference, 360 - difference);
  }

  function relationOf(span) {
    return text(span?.spanRelation || span?.type || span?.rawType || "Other");
  }

  function relationRank(span) {
    const relation = relationOf(span).toLowerCase();
    if (relation.includes("fore")) return 0;
    if (relation.includes("other")) return 1;
    if (relation.includes("back")) return 2;
    return 3;
  }

  function connectedPhysicalSpans(state, poleId, { includeUgPoles = false } = {}) {
    const grouped = new Map();
    Object.values(state?.spans || {}).forEach(span => {
      if (span?.fromPole !== poleId && span?.toPole !== poleId) return;
      if (span?.ugActive === true) return;
      if (!includeUgPoles && spanTouchesUgPole(state, span)) return;
      if (span.sourceSpanId || /^(manual|additional)-proposed-/i.test(text(span.spanId))) return;
      const otherPoleId = span.fromPole === poleId ? span.toPole : span.fromPole;
      if (!otherPoleId) return;
      const key = [poleId.toUpperCase(), otherPoleId.toUpperCase()].sort().join("|");
      const existing = grouped.get(key);
      if (!existing || relationRank(span) < relationRank(existing)
        || (relationRank(span) === relationRank(existing) && text(span.spanIndex).localeCompare(text(existing.spanIndex), undefined, { numeric: true }) < 0)) {
        grouped.set(key, span);
      }
    });
    return Array.from(grouped.values()).sort((left, right) => {
      const rankDiff = relationRank(left) - relationRank(right);
      if (rankDiff) return rankDiff;
      return text(left.spanIndex).localeCompare(text(right.spanIndex), undefined, { numeric: true })
        || text(left.spanId).localeCompare(text(right.spanId));
    });
  }

  function referenceKey(reference, index) {
    const makeReadyId = text(reference?.makeReadyId);
    const sourceId = makeReadyId || text(reference?.collectionId) || "row";
    return `mr:${sourceId}:${index}`;
  }

  function sizeSettingKey(settings, fiberType) {
    const configured = settings?.fiberSizes && typeof settings.fiberSizes === "object"
      ? settings.fiberSizes
      : {};
    if (fiberType === "MST") {
      return Object.keys(configured).find(key => /^MST(?:\s|$)/i.test(key)) || "MST";
    }
    const count = String(fiberType).match(/\b(\d+)\s*CT\b/i)?.[1] || "";
    return Object.keys(configured).find(key => {
      const keyCount = String(key).match(/\b(\d+)\s*CT\b/i)?.[1] || "";
      return keyCount && Number(keyCount) === Number(count);
    }) || `${Number(count)}CT Fiber`;
  }

  // Only a full UG pole takes no aerial fiber. A PCO pole is still planned:
  // the fiber goes on the replacement pole.
  function isBlockedPole(state, poleId) {
    const id = text(poleId);
    if (!id) return false;
    const poles = state?.poles || {};
    const pole = poles[id] || Object.values(poles).find(candidate =>
      text(candidate?.poleId).toLocaleLowerCase() === id.toLocaleLowerCase());
    if (!pole) return false;
    const resolution = text(global.PoleResolution?.forPole?.(pole) || pole.poleResolution).toUpperCase();
    if (resolution) return resolution === "UG";
    return pole.ugActive === true;
  }

  function spanTouchesUgPole(state, span) {
    return isBlockedPole(state, span?.fromPole) || isBlockedPole(state, span?.toPole);
  }

  function isUnknownPole(state, poleId) {
    const id = text(poleId);
    if (!id) return false;
    return global.AppStoreIdentity?.isAddressableUnknownPoleId?.(id) === true
      || /^unknown(?:-|\b)|-unknown(?:-|\b)/i.test(id);
  }

  function selectablePoleIds(state) {
    const collection = collectionPoleIds(state);
    return Object.keys(state?.poles || {})
      .filter(poleId => !isUnknownPole(state, poleId) && collection.has(canonicalPoleId(poleId)))
      .sort(comparePoleIds);
  }

  function collectMessengerSizes(state) {
    const used = new Set(buildRows(state, { collectionOnly: true })
      .filter(usesMessenger)
      .map(row => normalizedMessengerSize(row.messengerSize)).filter(Boolean));
    return MESSENGER_SIZES.filter(value => used.has(value));
  }

  // Spans that a route receives automatically. The operator can also select one
  // that ends at an Unknown point, so selectors use connectedPhysicalSpans.
  function assignablePhysicalSpans(state, poleId, options) {
    return connectedPhysicalSpans(state, poleId, options).filter(span =>
      !isUnknownPole(state, span.fromPole) && !isUnknownPole(state, span.toPole));
  }

  function collectFiberTypes(state) {
    // Build the effective rows so a per-row type override replaces, rather
    // than supplements, the type from the original Excel reference.
    const values = new Set(buildRows(state, { collectionOnly: true })
      .map(row => text(row?.fiberType))
      .filter(isFiberType));
    return Array.from(values).sort((left, right) => {
      if (left === "MST") return 1;
      if (right === "MST") return -1;
      const leftCount = Number((left.match(/\d+/) || [0])[0]);
      const rightCount = Number((right.match(/\d+/) || [0])[0]);
      return leftCount - rightCount || left.localeCompare(right);
    });
  }

  function installType(value) {
    const normalized = text(value).toUpperCase();
    if (normalized.includes("OVERLASH")) return "OVERLASH";
    if (/\bNEW\b/.test(normalized)) return "NEW";
    return "";
  }

  function defaultInstallType(state, fiberType = "") {
    const value = installType(state?.settings?.fiberPlanDefaults?.installType);
    return value === "OVERLASH" && fiberType === MESSENGER_ONLY ? "NEW" : value;
  }

  // A strand placed without fiber, such as "10MM Strand" on a staking sheet.
  function plannedCableType(value) {
    const raw = text(value);
    return normalizedFiberType(raw)
      || (/\bstrand\b/i.test(raw) || raw.toLowerCase() === MESSENGER_ONLY.toLowerCase() ? MESSENGER_ONLY : "");
  }

  // A strand can differ from the messenger that the pole's New fiber uses, so
  // its size belongs to the route. Rows without one keep the pole's messenger.
  function strandSizing(state, assignment, poleSize) {
    const own = normalizedMessengerSize(assignment?.messengerSize);
    return {
      hasOwnSize: Boolean(own),
      messengerSize: own || poleSize,
      diameter: own ? messengerDiameterFor(own, state?.settings) : text(state?.settings?.attachmentMessengerSize)
    };
  }

  function isFiberType(value) {
    const fiberType = text(value);
    return fiberType === "MST" || /^\d+\s*CT Fiber$/i.test(fiberType);
  }

  function normalizedFiberType(value) {
    const raw = text(value);
    if (/\bMST\b/i.test(raw)) return "MST";
    const count = raw.match(/\b(\d+)\s*CT\b/i);
    return count ? `${Number(count[1])}CT Fiber` : "";
  }

  function poleNumber(value) {
    const match = text(value).match(/^P\s*0*(\d+)(?:\D|$)/i);
    return match ? String(Number(match[1])) : "";
  }

  function normalizedIdentityPart(value) {
    return text(value).toUpperCase().replace(/[^A-Z0-9]/g, "");
  }

  function structureMatchesPole(poleId, pole, structureId) {
    const expected = normalizedIdentityPart(structureId);
    if (!expected) return true;
    return [poleId, pole?.poleId, pole?.structureId, pole?.collectionId]
      .some(value => normalizedIdentityPart(value).includes(expected));
  }

  function resolvePoleReference(state, value, structureId = "") {
    const reference = text(value);
    const aliases = state?.poleIdAliases || {};
    const exactCandidates = [reference, aliases[reference]]
      .filter(Boolean)
      .flatMap(candidate => {
        const exact = state?.poles?.[candidate];
        if (exact) return [candidate];
        const canonical = canonicalPoleId(candidate);
        return Object.keys(state?.poles || {}).filter(poleId => canonicalPoleId(poleId) === canonical);
      });
    const exact = Array.from(new Set(exactCandidates));
    if (exact.length === 1) return { poleId: exact[0], ambiguous: false };
    if (exact.length > 1) {
      const filtered = exact.filter(poleId => structureMatchesPole(poleId, poleRecord(state, poleId), structureId));
      if (filtered.length === 1) return { poleId: filtered[0], ambiguous: false };
      return { poleId: "", ambiguous: true };
    }

    const number = poleNumber(reference);
    if (!number) return { poleId: "", ambiguous: false };
    let candidates = Object.keys(state?.poles || {}).filter(poleId => poleNumber(poleId) === number);
    if (structureId) {
      const structured = candidates.filter(poleId => structureMatchesPole(poleId, poleRecord(state, poleId), structureId));
      if (structured.length) candidates = structured;
    }
    if (candidates.length === 1) return { poleId: candidates[0], ambiguous: false };
    return { poleId: "", ambiguous: candidates.length > 1 };
  }

  function normalizeFiberPlan(plan) {
    if (!plan || typeof plan !== "object" || Array.isArray(plan)) {
      throw new Error("Fiber plan must be a JSON object.");
    }
    const format = text(plan.format).toLowerCase();
    if (format !== "pole-calculator-fiber-plan" && format !== "fiberassignmentplan") {
      throw new Error("Unsupported Fiber Assignment plan format.");
    }
    if (Number(plan.version) !== 1) throw new Error("Unsupported Fiber Assignment plan version.");
    const rows = Array.isArray(plan.rows)
      ? plan.rows
      : Array.isArray(plan.assignments)
        ? plan.assignments
        : null;
    if (!rows) throw new Error("Fiber Assignment plan must contain a rows array.");
    return { ...plan, rows };
  }

  // The operator's direction wins over the one modeled from the span bearing.
  function directionForSpan(assignment, span, poleId) {
    return normalizedDirection(assignment?.directionOverride) || directionAtPole(span, poleId);
  }

  function fiberPlanRowKey(row) {
    return [
      canonicalPoleId(row?.poleId),
      text(row?.spanId),
      text(row?.externalTo).toUpperCase(),
      // The span already identifies the route, so an edited direction must not
      // make the same plan row look new.
      text(row?.spanId) ? "" : text(row?.spanDirection || row?.direction).toUpperCase(),
      text(row?.fiberType).toUpperCase()
    ].join("|");
  }

  function normalizedMstPorts(value) {
    const ports = text(value).match(/^(8|16)\b/)?.[1];
    return ports || "";
  }

  // Fill diameters from the plan. A value already set in the job wins, so an
  // import never silently replaces what the operator entered.
  function applyFiberPlanSizes(state, plan, report) {
    const positive = value => {
      const size = Number(text(value));
      return Number.isFinite(size) && size > 0 ? String(size) : "";
    };
    const fill = (target, key, label, value) => {
      const current = text(target[key]);
      if (!current) {
        target[key] = value;
        report.sizes += 1;
        report.changed = true;
      } else if (Number(current) !== Number(value)) {
        report.warnings.push({ row: "", reason: `${label} diameter stays ${current}; the plan has ${value}.` });
      }
    };
    const entries = value => value && typeof value === "object" && !Array.isArray(value) ? Object.entries(value) : [];
    entries(plan.fiberSizes).forEach(([name, raw]) => {
      const fiberType = normalizedFiberType(name);
      const value = positive(raw);
      if (!fiberType || !value) return;
      state.settings = state.settings || {};
      state.settings.fiberSizes = state.settings.fiberSizes || {};
      fill(state.settings.fiberSizes, sizeSettingKey(state.settings, fiberType), fiberType, value);
    });
    entries(plan.messengerDiameters).forEach(([name, raw]) => {
      const size = normalizedMessengerSize(name);
      const value = positive(raw);
      if (!size || !value) return;
      state.settings = state.settings || {};
      state.settings.fiberPlanDefaults = state.settings.fiberPlanDefaults || {};
      const defaults = state.settings.fiberPlanDefaults;
      defaults.messengerDiameters = defaults.messengerDiameters || {};
      const usedLegacy = size === "6.6M" && !text(defaults.messengerDiameters[size]) && text(state.settings.attachmentMessengerSize);
      if (usedLegacy) defaults.messengerDiameters[size] = usedLegacy;
      fill(defaults.messengerDiameters, size, `${size} messenger`, value);
      if (size === "6.6M" && !text(state.settings.attachmentMessengerSize)) {
        state.settings.attachmentMessengerSize = defaults.messengerDiameters[size];
      }
    });
  }

  // Name what the job still lacks after an import, so a plan without sizes or
  // port counts never looks complete.
  function missingFiberPlanData(state) {
    const rows = buildRows(state, { collectionOnly: true });
    return [
      rows.some(row => !text(row.diameter)) ? "diameters" : "",
      rows.some(row => row.fiberType === "MST" && !text(row.mstPorts)) ? "MST ports" : ""
    ].filter(Boolean);
  }

  // Calculator can hold one record per end of a physical span, plus added
  // Proposed rows, and shows only some of them. Read them all for one pole.
  function calculatorSidesForRoute(state, row) {
    const planned = state?.spans?.[row?.spanId];
    if (!planned) return [];
    const ends = span => [canonicalPoleId(span?.fromPole), canonicalPoleId(span?.toPole)].sort().join("|");
    return Object.values(state.spans)
      .filter(span => ends(span) === ends(planned))
      .map(span => global.AppStore?.getSpanSide?.(span.spanId, row.poleId))
      .filter(side => side && !side.isProposedExcluded);
  }

  // The import asks Calculator to follow its New routes. An Overlash chosen by
  // the operator on that span stays, and the notice keeps naming the route.
  function applyNewInstallToCalculator(state) {
    let updated = 0;
    installTypeMismatches(state).forEach(row => {
      const sides = calculatorSidesForRoute(state, row);
      if (sides.some(side => text(side.attachmentTypeOverride))) return;
      sides.forEach(side => global.AppStore.upsertSpanSide({ ...side, attachmentTypeOverride: "NEW" }));
      updated += 1;
    });
    return updated;
  }

  // Routes planned as New whose span the Calculator resolves as Overlash. The
  // MR and the proposed heights would follow different installations.
  function installTypeMismatches(state, rows = buildRows(state, { collectionOnly: true })) {
    const seen = new Set();
    return rows.filter(row => {
      const key = `${row.poleId}|${row.spanId}`;
      if (!row.spanId || row.installType !== "NEW" || seen.has(key)) return false;
      const sides = calculatorSidesForRoute(state, row);
      const chosen = sides.filter(side => text(side.attachmentTypeOverride));
      if (!(chosen.length ? chosen : sides).some(side => global.Calculations?.isOverlashSide?.(side) === true)) return false;
      seen.add(key);
      return true;
    });
  }

  function groupSkippedRows(skipped) {
    const groups = new Map();
    (skipped || []).forEach(item => {
      const label = item.route || `Row ${item.row}`;
      if (!groups.has(item.reason)) groups.set(item.reason, []);
      groups.get(item.reason).push(label);
    });
    return Array.from(groups, ([reason, routes]) => ({ reason, routes }));
  }

  function applyFiberPlan(state, inputPlan) {
    const plan = normalizeFiberPlan(inputPlan);
    const assignments = Array.isArray(state.fiberAssignments) ? [...state.fiberAssignments] : [];
    const existingRows = buildRows(state, { collectionOnly: false, includeUg: true });
    const plannedRows = existingRows.map(row => ({
      id: row.id,
      mstPorts: row.mstPorts,
      poleId: row.poleId,
      spanId: row.spanId,
      externalTo: row.externalTo,
      plannedTo: row.plannedTo,
      spanDirection: row.spanDirection,
      direction: row.direction,
      fiberType: row.fiberType
    }));
    const report = {
      imported: 0,
      ug: 0,
      duplicates: 0,
      sizes: 0,
      skipped: [],
      warnings: [],
      changed: false
    };
    const plannedMessenger = new Map();
    let sequence = 0;
    applyFiberPlanSizes(state, plan, report);

    plan.rows.forEach((raw, rowIndex) => {
      if (!raw || typeof raw !== "object") {
        report.skipped.push({ row: rowIndex + 1, reason: "Row is not an object." });
        return;
      }
      const sourceRow = text(raw.sourceRow || raw.row || rowIndex + 1);
      const structureId = text(raw.structureId || raw.structure || raw.collectionId);
      const poleReference = text(raw.poleId || raw.pole || raw.poleNumber || raw.number);
      const normalizedPoleReference = /^\d+$/.test(poleReference) ? `P${poleReference}` : poleReference;
      const plannedDestination = text(raw.externalTo || raw.externalPoleId || raw.neighborPoleId
        || raw.connectedPoleId || raw.toPoleId || raw.neighbor || raw.direction || raw.poleDirection || raw.spanId);
      const route = [poleReference || structureId, plannedDestination].filter(Boolean).join(" → ");
      const skip = reason => report.skipped.push({ row: sourceRow, reason, route });
      const resolved = resolvePoleReference(state, normalizedPoleReference, structureId);
      if (resolved.ambiguous) {
        skip("Pole reference matches more than one job pole.");
        return;
      }
      const poleId = resolved.poleId;
      const pole = poleId ? poleRecord(state, poleId) : null;
      if (!poleId || !pole) {
        skip(`Pole ${poleReference || "(blank)"} was not found in the job.`);
        return;
      }
      if (!isCollectionPole(state, poleId)) {
        skip(`${poleId} is not a loaded Collection pole.`);
        return;
      }
      if (structureId && !structureMatchesPole(poleId, pole, structureId)) {
        report.warnings.push({ row: sourceRow, reason: `Structure ID ${structureId} did not match ${poleId}; pole number was used.` });
      }

      const cable = raw.fiberType || raw.fiber || raw.wireType;
      const fiberType = plannedCableType(cable);
      const messengerOnly = fiberType === MESSENGER_ONLY;
      const install = installType(raw.installType || raw.installation || raw.type);
      const mstPorts = fiberType === "MST" ? normalizedMstPorts(raw.mstPorts || raw.ports) : "";
      const messengerSize = normalizedMessengerSize(raw.messengerSize || raw.messenger)
        || (messengerOnly ? normalizedMessengerSize(cable) : "");
      const requestedDirection = normalizedDirection(raw.direction || raw.poleDirection);
      const neighborReference = text(raw.neighborPoleId || raw.connectedPoleId || raw.toPoleId || raw.neighbor);
      const directSpanId = text(raw.spanId);
      if (!fiberType) {
        skip("Fiber type is missing or invalid.");
        return;
      }
      if (!install) {
        skip("Install type must be New or Overlash.");
        return;
      }
      if (messengerOnly && install !== "NEW") {
        skip("A strand without fiber must be New.");
        return;
      }
      if (messengerOnly && !messengerSize) {
        skip("A strand without fiber requires a messenger size.");
        return;
      }
      if (install === "NEW" && !messengerOnly && !isNewMessengerAllowed(messengerSize)) {
        skip("New fiber requires a 6M or 6.6M messenger.");
        return;
      }
      if (install === "NEW" && !messengerOnly) {
        const previousMessenger = plannedMessenger.get(poleId);
        if (previousMessenger && previousMessenger !== messengerSize) {
          skip(`${poleId} has two different New messenger sizes in the plan.`);
          return;
        }
      }

      // A route on a full UG pole is saved, but it stays out of every export
      // while the pole is UG. See the ug flag in buildRows.
      const spans = assignablePhysicalSpans(state, poleId, { includeUgPoles: true });
      const neighbor = neighborReference ? resolvePoleReference(state, neighborReference) : { poleId: "", ambiguous: false };
      const explicitExternal = text(raw.externalTo || raw.externalPoleId);
      const externalTo = explicitExternal || (!neighbor.poleId && neighborReference ? neighborReference : "");
      let routeSpans = [];
      if (externalTo) {
        if (!requestedDirection) {
          skip(`External destination ${externalTo} requires a direction.`);
          return;
        }
      } else if (directSpanId) {
        const direct = state?.spans?.[directSpanId];
        if (!direct || (direct.fromPole !== poleId && direct.toPole !== poleId)) {
          skip(`Span ${directSpanId} was not found at ${poleId}.`);
          return;
        }
        routeSpans = spans.filter(span => text(span.spanId) === directSpanId);
      } else if (neighbor.ambiguous) {
        skip(`Neighbor ${neighborReference} matches more than one job pole.`);
        return;
      } else if (neighbor.poleId) {
        routeSpans = spans.filter(span => {
          const other = span.fromPole === poleId ? span.toPole : span.fromPole;
          return canonicalPoleId(other) === canonicalPoleId(neighbor.poleId)
            || poleNumber(other) === poleNumber(neighbor.poleId);
        });
      } else if (requestedDirection) {
        routeSpans = spans.filter(span => directionAtPole(span, poleId) === requestedDirection);
      } else {
        routeSpans = spans;
      }
      if (!externalTo && !routeSpans.length) {
        skip(`No compatible physical span was found at ${poleId}.`);
        return;
      }

      const routes = externalTo ? [{ span: null, direction: requestedDirection }] : routeSpans.map(span => ({
        span,
        direction: directionAtPole(span, poleId)
      }));
      let acceptedRoute = false;
      routes.forEach(({ span, direction }) => {
        if (requestedDirection && direction && requestedDirection !== direction) {
          skip(`${poleId} direction ${requestedDirection} contradicts the modeled ${direction} span.`);
          return;
        }
        acceptedRoute = true;
        const row = {
          poleId,
          spanId: text(span?.spanId),
          externalTo,
          spanDirection: direction,
          direction,
          fiberType
        };
        const duplicate = plannedRows.find(existing => fiberPlanRowKey(existing) === fiberPlanRowKey(row)
          // The operator already placed this outside route on a span.
          || (externalTo && text(existing.plannedTo).toUpperCase() === externalTo.toUpperCase()
            && canonicalPoleId(existing.poleId) === canonicalPoleId(poleId) && existing.fiberType === fiberType));
        if (duplicate) {
          // Importing a more complete plan again fills the missing port count.
          if (mstPorts && !text(duplicate.mstPorts)) {
            const index = assignments.findIndex(item => item?.id === duplicate.id);
            if (index >= 0) assignments[index] = { ...assignments[index], mstPorts };
            else assignments.push({ id: duplicate.id, poleId, mstPorts });
            duplicate.mstPorts = mstPorts;
            report.changed = true;
          }
          report.duplicates += 1;
          return;
        }
        const id = `fiber-plan:${Date.now()}:${rowIndex}:${++sequence}`;
        assignments.push({
          id,
          manual: true,
          poleId,
          spanId: row.spanId,
          externalTo,
          direction,
          fiberType,
          ...(mstPorts ? { mstPorts } : {}),
          ...(messengerOnly ? { messengerSize } : {}),
          installType: install,
          sourceLabel: `Fiber plan row ${sourceRow}`,
          sourceRow,
          sourcePage: text(raw.sourcePage || raw.page)
        });
        plannedRows.push({ ...row, id, mstPorts });
        report.imported += 1;
        if (isBlockedPole(state, poleId) || spanTouchesUgPole(state, span)) report.ug += 1;
        report.changed = true;
      });

      if (install === "NEW" && !messengerOnly && acceptedRoute) {
        plannedMessenger.set(poleId, messengerSize);
        pole.metadata = pole.metadata && typeof pole.metadata === "object" ? pole.metadata : {};
        pole.metadata.fiberAssignment = {
          ...(pole.metadata.fiberAssignment || {}),
          messengerSize: plannedMessenger.get(poleId)
        };
        report.changed = true;
      }
    });
    if (report.changed) state.fiberAssignments = assignments;
    return report;
  }

  function isFiberRowAssigned(row) {
    return isFiberType(row?.fiberType)
      && Boolean(text(row?.poleId))
      && Boolean(text(row?.spanId));
  }

  // Saved routes on a full UG pole, or toward one, are left out unless includeUg
  // is set. Only the import and the table read them; exports never do.
  function buildRows(state, options = {}) {
    const collectionOnly = options.collectionOnly === true;
    const includeUg = options.includeUg === true;
    const assignments = Array.isArray(state?.fiberAssignments) ? state.fiberAssignments : [];
    const overrides = new Map(assignments
      .filter(row => row && row.id)
      .map(row => [String(row.id), row]));
    const rows = [];
    (state?.makeReadyReferences || []).forEach((reference, referenceIndex) => {
      const poleId = text(reference?.poleId);
      if (!poleId || (collectionOnly && !isCollectionPole(state, poleId)) || isBlockedPole(state, poleId)) return;
      const raw = text(reference?.attachmentSizeRaw || reference?.attachmentFiber);
      const parsedComponents = splitFiberComponents(raw).map(parseFiberComponent).filter(Boolean);
      const components = parsedComponents.length
        ? parsedComponents
        : [messengerOnlyComponent(reference, raw)].filter(Boolean);
      if (!components.length) return;
      const spans = assignablePhysicalSpans(state, poleId);
      const selectableSpans = connectedPhysicalSpans(state, poleId);
      const messengerSize = poleMessengerSize(state, poleId, reference, raw);
      const sourceKey = referenceKey(reference, referenceIndex);
      const importedDirections = [
        ...(Array.isArray(reference.attachmentDirectionTokens) ? reference.attachmentDirectionTokens : []),
        reference.attachmentDirection
      ].flatMap(value => String(value || "").toUpperCase().match(/\b(?:NE|NW|SE|SW|N|E|S|W)\b/g) || [])
        .filter((direction, index, values) => DIRECTIONS.includes(direction) && values.indexOf(direction) === index);

      components.forEach((component, componentIndex) => {
        const componentDirections = component.directions.length ? component.directions : importedDirections;
        const slots = componentDirections.length
          ? componentDirections.flatMap(direction => {
            const matching = spans.filter(span => directionAtPole(span, poleId) === direction);
            if (matching.length) return matching.map((span, matchIndex) => ({ direction, span, matchIndex }));
            const nearest = spans.map(span => ({ span, distance: angularDistance(bearingAtPole(span, poleId), DIRECTION_BEARING[direction]) }))
              .filter(item => item.distance !== null && item.distance <= 45)
              .sort((left, right) => left.distance - right.distance)[0];
            return nearest
              ? [{ direction, span: nearest.span, matchIndex: 0 }]
              : [{ direction, span: null, matchIndex: 0 }];
          })
          : spans.length
            ? spans.map((span, matchIndex) => ({ direction: directionAtPole(span, poleId), span, matchIndex }))
            : [{ direction: "", span: null, matchIndex: 0 }];

        slots.forEach(slot => {
          const baseSpanId = text(slot.span?.spanId);
          // Keep row identity independent from the selected span so changing
          // the destination does not detach the operator's other overrides.
          const id = `${sourceKey}|${componentIndex}|${slot.direction || "any"}|${slot.matchIndex}`;
          const override = overrides.get(id) || {};
          const fiberType = text(override.fiberType || component.fiberType);
          const messengerOnly = fiberType === MESSENGER_ONLY;
          const key = messengerOnly ? "" : sizeSettingKey(state?.settings, fiberType);
          const portDefault = text(state?.settings?.fiberPlanDefaults?.mstPorts);
          const selectedSpanId = Object.prototype.hasOwnProperty.call(override, "spanId")
            ? text(override.spanId)
            : baseSpanId;
          const selectedSpan = selectableSpans.find(span => text(span.spanId) === selectedSpanId) || null;
          const externalTo = text(override.externalTo);
          const strand = messengerOnly ? strandSizing(state, override, messengerSize) : null;
          rows.push({
            id,
            poleId,
            makeReadyId: text(reference.makeReadyId),
            sourceKey,
            sourceLabel: component.raw,
            componentIndex,
            sourceInstallType: text(reference.attachmentType),
            messengerSize: strand ? strand.messengerSize : messengerSize,
            strandWithOwnSize: strand?.hasOwnSize === true,
            direction: slot.direction,
            fiberType,
            // Fiber size is configured once per fiber type and exported in
            // sizes.fiber. Do not keep a per-span diameter override.
            diameter: strand
              ? strand.diameter
              : text(state?.settings?.fiberSizes?.[key]),
            mstPorts: Object.prototype.hasOwnProperty.call(override, "mstPorts")
              ? text(override.mstPorts)
              : (component.mstPorts || portDefault),
            installType: Object.prototype.hasOwnProperty.call(override, "installType")
              ? installType(override.installType)
              : (installType(reference.attachmentType) || defaultInstallType(state, fiberType)),
            spanId: externalTo ? "" : selectedSpan ? selectedSpanId : "",
            spanDirection: externalTo
              ? normalizedDirection(override.direction)
              : selectedSpan ? directionForSpan(override, selectedSpan, poleId) : "",
            externalTo,
            plannedTo: text(override.plannedTo),
            spans: selectableSpans
          });
        });
      });
    });
    assignments.filter(row => row?.manual === true && row.id).forEach(assignment => {
      const poleId = text(assignment.poleId);
      if (!poleId || (collectionOnly && !isCollectionPole(state, poleId))) return;
      const selectedSpanId = text(assignment.spanId);
      const externalTo = text(assignment.externalTo);
      const selectedSpan = externalTo ? null : connectedPhysicalSpans(state, poleId, { includeUgPoles: true })
        .find(span => text(span.spanId) === selectedSpanId) || null;
      const ug = isBlockedPole(state, poleId) || Boolean(selectedSpan && spanTouchesUgPole(state, selectedSpan));
      if (ug && !includeUg) return;
      const spans = connectedPhysicalSpans(state, poleId);
      const assignmentType = text(assignment.fiberType);
      const fiberType = assignmentType === MESSENGER_ONLY || isFiberType(assignmentType)
        ? assignmentType
        : FIBER_TYPES[0];
      const messengerOnly = fiberType === MESSENGER_ONLY;
      const sizeKey = messengerOnly ? "" : sizeSettingKey(state?.settings, fiberType);
      const poleSize = poleMessengerSize(state, poleId);
      const strand = messengerOnly ? strandSizing(state, assignment, poleSize) : null;
      rows.push({
        id: text(assignment.id),
        poleId,
        sourceKey: "manual",
        sourceLabel: text(assignment.sourceLabel)
          || (externalTo ? `External destination ${externalTo}` : "Manual assignment"),
        componentIndex: Number.MAX_SAFE_INTEGER,
        sourceInstallType: "",
        messengerSize: strand ? strand.messengerSize : poleSize,
        strandWithOwnSize: strand?.hasOwnSize === true,
        direction: "",
        fiberType,
        diameter: strand
          ? strand.diameter
          : text(state?.settings?.fiberSizes?.[sizeKey]),
        mstPorts: Object.prototype.hasOwnProperty.call(assignment, "mstPorts")
          ? text(assignment.mstPorts)
          : text(state?.settings?.fiberPlanDefaults?.mstPorts),
        installType: installType(assignment.installType) || defaultInstallType(state, fiberType),
        spanId: selectedSpan ? selectedSpanId : "",
        spanDirection: externalTo
          ? normalizedDirection(assignment.direction)
          : selectedSpan ? directionForSpan(assignment, selectedSpan, poleId) : normalizedDirection(assignment.direction),
        externalTo,
        plannedTo: text(assignment.plannedTo),
        spans,
        ug,
        manual: true
      });
    });
    const uniqueRows = [];
    const seen = new Set();
    rows.forEach(row => {
      const key = [
        canonicalPoleId(row.poleId),
        text(row.spanId),
        text(row.externalTo).toUpperCase(),
        text(row.spanDirection || row.direction).toUpperCase(),
        text(row.fiberType).toUpperCase()
      ].join("|");
      if (seen.has(key)) return;
      seen.add(key);
      uniqueRows.push(row);
    });
    const conflictGroups = new Map();
    uniqueRows.forEach(row => {
      const key = [
        canonicalPoleId(row.poleId),
        text(row.spanId),
        text(row.externalTo).toUpperCase(),
        text(row.spanDirection || row.direction).toUpperCase()
      ].join("|");
      const fibers = conflictGroups.get(key) || new Set();
      fibers.add(text(row.fiberType).toUpperCase());
      conflictGroups.set(key, fibers);
    });
    uniqueRows.forEach(row => {
      const key = [
        canonicalPoleId(row.poleId),
        text(row.spanId),
        text(row.externalTo).toUpperCase(),
        text(row.spanDirection || row.direction).toUpperCase()
      ].join("|");
      row.conflict = (conflictGroups.get(key)?.size || 0) > 1;
    });
    return uniqueRows.sort((left, right) => {
      const leftSpanIndex = Number(state?.spans?.[left.spanId]?.spanIndex);
      const rightSpanIndex = Number(state?.spans?.[right.spanId]?.spanIndex);
      const spanOrder = Number.isFinite(leftSpanIndex) && Number.isFinite(rightSpanIndex)
        ? leftSpanIndex - rightSpanIndex
        : 0;
      return comparePoleIds(left.poleId, right.poleId)
        || spanOrder
        || left.componentIndex - right.componentIndex
        || left.direction.localeCompare(right.direction)
        || text(left.spanId).localeCompare(text(right.spanId));
    });
  }

  function spanLabel(state, poleId, span) {
    const otherPoleId = span.fromPole === poleId ? span.toPole : span.fromPole;
    const arrow = span.fromPole === poleId ? "→" : "←";
    const direction = directionAtPole(span, poleId);
    const length = text(span.lengthDisplay || span.length);
    return [
      `${poleId} ${arrow} ${otherPoleId}`,
      relationOf(span),
      direction,
      length
    ].filter(Boolean).join(" · ");
  }

  function create(context) {
    const { els, recordUndoSnapshot, markDirty, S, toast } = context;
    const container = els.fiberPlanResults;
    if (!container) return { render() {} };
    const draft = {
      fiberType: FIBER_TYPES[0],
      messengerSize: MESSENGER_SIZES[0],
      globalInstallType: "",
      diameters: {},
      mstPorts: ""
    };
    const selectedPoleIds = new Set();
    let selectionAnchor = "";
    let manualRowSequence = 0;
    let lastStateRef = null;
    let skippedPlanRows = [];
    let skippedPlanState = null;

    function assignmentId() {
      return `manual-fiber:${Date.now()}:${++manualRowSequence}`;
    }

    function togglePoleSelection(poleId, event) {
      const state = S.getState();
      const available = selectablePoleIds(state).filter(id => !isBlockedPole(state, id));
      const index = available.indexOf(poleId);
      if (index < 0) return;
      const selected = !selectedPoleIds.has(poleId);
      const anchorIndex = available.indexOf(selectionAnchor);
      if (event?.shiftKey && anchorIndex >= 0) {
        const start = Math.min(anchorIndex, index);
        const end = Math.max(anchorIndex, index);
        for (let cursor = start; cursor <= end; cursor += 1) {
          if (selected) selectedPoleIds.add(available[cursor]);
          else selectedPoleIds.delete(available[cursor]);
        }
      } else if (selected) {
        selectedPoleIds.add(poleId);
      } else {
        selectedPoleIds.delete(poleId);
      }
      if (!event?.shiftKey) selectionAnchor = poleId;
      render();
    }

    function addFiberToSelectedPoles() {
      const state = S.getState();
      const selected = selectablePoleIds(state).filter(poleId =>
        selectedPoleIds.has(poleId) && !isBlockedPole(state, poleId));
      if (!selected.length) {
        toast?.("Select one or more eligible poles first.", "warning");
        return;
      }
      const fiberType = draft.fiberType;
      const messengerSize = normalizedMessengerSize(draft.messengerSize);
      const requestedInstallType = installType(draft.globalInstallType) || defaultInstallType(state, fiberType);
      const routeInstallType = requestedInstallType === "OVERLASH" && fiberType === MESSENGER_ONLY
        ? "NEW"
        : requestedInstallType;
      if (!routeInstallType) {
        toast?.("Select New or Overlash first.", "warning");
        return;
      }
      const messengerOnly = fiberType === MESSENGER_ONLY;
      if (messengerOnly && !messengerSize) {
        toast?.("Select a messenger size first.", "warning");
        return;
      }
      if (routeInstallType === "NEW" && !messengerOnly && !isNewMessengerAllowed(messengerSize)) {
        toast?.("New fiber requires a 6M or 6.6M messenger.", "warning");
        return;
      }
      const assignments = Array.isArray(state.fiberAssignments) ? [...state.fiberAssignments] : [];
      const plannedRows = buildRows(state, { collectionOnly: true });
      const poleMessengerUpdates = [];
      let addedRoutes = 0;
      selected.forEach(poleId => {
        const spans = assignablePhysicalSpans(state, poleId);
        const connectedSpans = connectedPhysicalSpans(state, poleId);
        const pole = poleRecord(state, poleId);
        if (pole && routeInstallType === "NEW" && !messengerOnly && messengerSize && poleMessengerSize(state, poleId) !== messengerSize) {
          poleMessengerUpdates.push({ pole, messengerSize });
        }
        const slots = spans.length ? spans : connectedSpans.length ? [] : [null];
        slots.forEach(span => {
          const spanId = text(span?.spanId);
          const duplicate = plannedRows.some(row => row.poleId === poleId && row.fiberType === fiberType
            && !row.externalTo && text(row.spanId) === spanId);
          if (duplicate) return;
          const pendingRow = span && plannedRows.find(row => row.poleId === poleId && row.fiberType === fiberType
            && !row.spanId && !row.externalTo && !text(row.direction));
          if (pendingRow) {
            const currentIndex = assignments.findIndex(row => row?.id === pendingRow.id);
            const existing = currentIndex >= 0 ? assignments[currentIndex] : { id: pendingRow.id };
            const next = {
              ...existing,
              id: pendingRow.id,
              poleId,
              fiberType,
              spanId,
              mstPorts: fiberType === "MST" ? text(existing.mstPorts || state.settings?.fiberPlanDefaults?.mstPorts) : "",
              ...(messengerOnly ? { messengerSize } : {}),
              installType: routeInstallType
            };
            if (currentIndex >= 0) assignments[currentIndex] = next;
            else assignments.push(next);
            pendingRow.spanId = spanId;
            pendingRow.spanDirection = directionAtPole(span, poleId);
            pendingRow.spans = spans;
            addedRoutes += 1;
            return;
          }
          assignments.push({
            id: assignmentId(),
            manual: true,
            poleId,
            spanId,
            fiberType,
            mstPorts: fiberType === "MST" ? text(state.settings?.fiberPlanDefaults?.mstPorts) : "",
            ...(messengerOnly ? { messengerSize } : {}),
            installType: routeInstallType
          });
          plannedRows.push({ poleId, spanId, fiberType, externalTo: "" });
          addedRoutes += 1;
        });
      });
      if (!addedRoutes && !poleMessengerUpdates.length) {
        const hasUncollectedEndpoints = selected.some(poleId => assignablePhysicalSpans(state, poleId).length === 0
          && connectedPhysicalSpans(state, poleId).length > 0);
        toast?.(hasUncollectedEndpoints
          ? "No route was added because this pole only connects to an Unknown endpoint. Resolve or import its destination before assigning fiber."
          : "Those poles already have this fiber assignment and messenger size.", "warning");
        return;
      }
      recordUndoSnapshot();
      poleMessengerUpdates.forEach(({ pole, messengerSize }) => {
        pole.metadata = pole.metadata && typeof pole.metadata === "object" ? pole.metadata : {};
        pole.metadata.fiberAssignment = { ...(pole.metadata.fiberAssignment || {}), messengerSize };
      });
      state.fiberAssignments = assignments;
      markDirty();
      render();
      const poleCount = selected.length;
      toast?.(`Updated ${messengerSize} messenger and added ${addedRoutes} ${fiberType} route${addedRoutes === 1 ? "" : "s"} across ${poleCount} selected pole${poleCount === 1 ? "" : "s"}.`, "success");
    }

    function saveDefault(target) {
      const state = S.getState();
      const field = target.dataset.fiberDefault;
      const value = text(target.value);
      state.settings = state.settings || {};
      if (field === "mstPorts") {
        state.settings.fiberPlanDefaults = state.settings.fiberPlanDefaults || {};
        state.settings.fiberPlanDefaults[field] = value === "8" || value === "16" ? value : "";
      } else if (field.startsWith("messengerDiameter:")) {
        const messengerSize = normalizedMessengerSize(field.slice("messengerDiameter:".length));
        if (!messengerSize) return;
        state.settings.fiberPlanDefaults = state.settings.fiberPlanDefaults || {};
        state.settings.fiberPlanDefaults.messengerDiameters = state.settings.fiberPlanDefaults.messengerDiameters || {};
        state.settings.fiberPlanDefaults.messengerDiameters[messengerSize] = value;
        if (messengerSize === "6.6M") state.settings.attachmentMessengerSize = value;
      } else if (field.startsWith("size:")) {
        const fiberType = field.slice("size:".length);
        const key = sizeSettingKey(state.settings, fiberType);
        state.settings.fiberSizes = state.settings.fiberSizes || {};
        state.settings.fiberSizes[key] = value;
      }
    }

    function applyGlobalInstallType() {
      const state = S.getState();
      const desired = installType(draft.globalInstallType);
      if (!desired) {
        toast?.("Choose New or Overlash first.", "warning");
        return;
      }
      const rows = buildRows(state, { collectionOnly: true });
      const assignments = Array.isArray(state.fiberAssignments) ? state.fiberAssignments : [];
      const byId = new Map(assignments.filter(row => row?.id).map(row => [row.id, row]));
      let updatedRows = 0;
      let messengerOnlyKeptNew = 0;
      rows.forEach(row => {
        const rowInstall = desired === "OVERLASH" && row.fiberType === MESSENGER_ONLY ? "NEW" : desired;
        if (desired === "OVERLASH" && row.fiberType === MESSENGER_ONLY) messengerOnlyKeptNew += 1;
        const next = {
          ...(byId.get(row.id) || {}),
          id: row.id,
          poleId: row.poleId,
          installType: rowInstall
        };
        byId.set(row.id, next);
        updatedRows += 1;
      });
      recordUndoSnapshot();
      state.settings = state.settings || {};
      state.settings.fiberPlanDefaults = state.settings.fiberPlanDefaults || {};
      state.settings.fiberPlanDefaults.installType = desired;
      state.fiberAssignments = Array.from(byId.values());
      draft.globalInstallType = desired;
      markDirty();
      render();
      toast?.(updatedRows
        ? `Applied ${desired === "NEW" ? "New" : "Overlash"} to ${updatedRows} route${updatedRows === 1 ? "" : "s"}${messengerOnlyKeptNew ? `; ${messengerOnlyKeptNew} messenger-only route${messengerOnlyKeptNew === 1 ? " remains" : "s remain"} New` : ""}. Row-level changes are still available.`
        : `Saved ${desired === "NEW" ? "New" : "Overlash"} as the default for new routes.`, "success");
    }

    // One action applies every staged change: diameters, and the MST port count
    // on all MST routes.
    function applyGlobalDiameters() {
      const entries = Object.entries(draft.diameters);
      const ports = draft.mstPorts;
      if (!entries.length && !ports) {
        toast?.("Change a diameter or the MST ports before applying.", "warning");
        return;
      }
      recordUndoSnapshot();
      entries.forEach(([field, value]) => saveDefault({ dataset: { fiberDefault: field }, value }));
      const portRoutes = ports ? applyMstPorts(ports) : 0;
      draft.diameters = {};
      draft.mstPorts = "";
      markDirty();
      render();
      const applied = [
        entries.length ? `${entries.length} diameter${entries.length === 1 ? "" : "s"}` : "",
        ports ? `${ports} ports on ${portRoutes} MST route${portRoutes === 1 ? "" : "s"}` : ""
      ].filter(Boolean);
      toast?.(`Applied ${applied.join(" and ")}.`, "success");
    }

    function stageGlobalDiameter(target) {
      const field = target?.dataset?.fiberDefault || "";
      if (field === "mstPorts") draft.mstPorts = normalizedMstPorts(target.value);
      else if (field.startsWith("size:") || field.startsWith("messengerDiameter:")) draft.diameters[field] = text(target.value);
      else return false;
      const applyButton = container.querySelector?.('[data-fiber-action="apply-global-diameters"]');
      if (applyButton) applyButton.disabled = !hasStagedGlobals();
      return true;
    }

    function hasStagedGlobals() {
      return Object.keys(draft.diameters).length > 0 || Boolean(draft.mstPorts);
    }

    function updateAssignment(target) {
      const state = S.getState();
      const id = target.dataset.fiberAssignment || "";
      const field = target.dataset.fiberField || "";
      if (!id || !field) return;
      const rows = Array.isArray(state.fiberAssignments) ? state.fiberAssignments : [];
      const index = rows.findIndex(row => row?.id === id);
      const existing = index >= 0 ? rows[index] : { id };
      const next = { ...existing, id };
      const value = text(target.value);
      if (field === "fiberType") {
        next.fiberType = value;
        delete next.diameter;
        if (value !== "MST") delete next.mstPorts;
        if (value !== MESSENGER_ONLY) delete next.messengerSize;
      } else if (field === "messengerSize") {
        next.messengerSize = normalizedMessengerSize(value);
      } else if (field === "mstPorts") {
        next.mstPorts = value === "8" || value === "16" ? value : "";
      } else if (field === "installType") {
        next.installType = value === "NEW" || value === "OVERLASH" ? value : "";
      } else if (field === "spanId" && value === OUTSIDE_JOB) {
        next.direction = buildRows(state).find(row => row.id === id)?.spanDirection || "";
        next.externalTo = text(existing.plannedTo);
        next.spanId = "";
        delete next.plannedTo;
        delete next.directionOverride;
      } else if (field === "spanId") {
        next.spanId = value;
        if (text(existing.externalTo)) next.plannedTo = text(existing.externalTo);
        delete next.externalTo;
        delete next.direction;
        delete next.directionOverride;
      } else if (field === "externalTo") {
        next.externalTo = value;
        next.spanId = "";
        delete next.directionOverride;
      } else if (field === "direction") {
        next.direction = normalizedDirection(value);
      } else if (field === "directionOverride") {
        next.directionOverride = normalizedDirection(value);
      } else {
        return;
      }
      if (index >= 0) rows[index] = next;
      else rows.push(next);
      state.fiberAssignments = rows;
    }

    // Two routes with the same fiber on one span collapse into one, so the edited
    // route would disappear from the table.
    function spanTakenBySameFiber(target) {
      const value = text(target.value);
      const field = target.dataset.fiberField;
      if (!["spanId", "fiberType"].includes(field) || !value || value === OUTSIDE_JOB) return null;
      const rows = buildRows(S.getState());
      const edited = rows.find(row => row.id === target.dataset.fiberAssignment);
      if (!edited) return null;
      const spanId = field === "spanId" ? value : edited.spanId;
      const fiberType = field === "fiberType" ? value : edited.fiberType;
      if (!spanId) return null;
      return rows.find(row => row.id !== edited.id && row.poleId === edited.poleId
        && row.fiberType === fiberType && row.spanId === spanId);
    }

    function applyMstPorts(ports) {
      const state = S.getState();
      saveDefault({ dataset: { fiberDefault: "mstPorts" }, value: ports });
      const rows = buildRows(state, { collectionOnly: true }).filter(row => row.fiberType === "MST");
      const byId = new Map((Array.isArray(state.fiberAssignments) ? state.fiberAssignments : [])
        .filter(row => row?.id).map(row => [row.id, row]));
      rows.forEach(row => byId.set(row.id, {
        ...(byId.get(row.id) || {}), id: row.id, poleId: row.poleId, spanId: row.spanId, fiberType: row.fiberType, mstPorts: ports
      }));
      state.fiberAssignments = Array.from(byId.values());
      return rows.length;
    }

    async function importPlanFile(file) {
      if (!file) return;
      try {
        const rawText = await file.text();
        const plan = normalizeFiberPlan(JSON.parse(rawText));
        recordUndoSnapshot();
        const report = applyFiberPlan(S.getState(), plan);
        const setToNew = applyNewInstallToCalculator(S.getState());
        if (report.changed || setToNew) markDirty();
        skippedPlanRows = report.skipped;
        skippedPlanState = S.getState();
        // Attachment Type changes the MR and clearances, so refresh the whole job.
        if (setToNew && typeof context.render === "function") context.render();
        render();
        const skipped = report.skipped.length;
        const missing = missingFiberPlanData(S.getState());
        const missingNote = missing.length ? ` This file does not include all ${missing.join(" or ")}; use a newer plan or set them here.` : "";
        const details = [
          report.sizes ? `${report.sizes} diameter${report.sizes === 1 ? "" : "s"} set` : "",
          report.ug ? `${report.ug} on a UG pole, saved but not exported` : "",
          setToNew ? `${setToNew} set to New in Calculator` : "",
          report.duplicates ? `${report.duplicates} duplicate${report.duplicates === 1 ? "" : "s"}` : "",
          skipped ? `${skipped} not imported (see the list in Fiber Assignment)` : "",
          report.warnings.length ? `${report.warnings.length} warning${report.warnings.length === 1 ? "" : "s"}` : ""
        ].filter(Boolean);
        toast?.(`Fiber plan: ${report.imported} route${report.imported === 1 ? "" : "s"} imported${details.length ? ` · ${details.join(" · ")}` : ""}.${missingNote}`, skipped || missing.length ? "warning" : "success");
      } catch (error) {
        console.error(error);
        toast?.(`Fiber plan could not be imported: ${error.message}`, "error");
      }
    }

    container.addEventListener("input", event => {
      stageGlobalDiameter(event.target);
    });

    // Global diameters read as plain values until a double-click (or Enter).
    let diameterEdit = null;
    function beginDiameterEdit(input) {
      if (!input?.readOnly) return;
      const field = input.dataset.fiberDefault;
      diameterEdit = { value: input.value, staged: Object.prototype.hasOwnProperty.call(draft.diameters, field) };
      input.readOnly = false;
      input.focus?.();
      input.select?.();
    }

    function endDiameterEdit(input, { cancel = false } = {}) {
      if (!diameterEdit || !input || input.readOnly) return;
      if (cancel) {
        input.value = diameterEdit.value;
        stageGlobalDiameter(input);
        if (!diameterEdit.staged) {
          delete draft.diameters[input.dataset.fiberDefault];
          const applyButton = container.querySelector?.('[data-fiber-action="apply-global-diameters"]');
          if (applyButton) applyButton.disabled = !hasStagedGlobals();
        }
      }
      diameterEdit = null;
      input.readOnly = true;
    }

    const diameterInput = target => target?.matches?.("input[data-fiber-default]") ? target : null;
    container.addEventListener("dblclick", event => {
      beginDiameterEdit(diameterInput(event.target) || event.target?.closest?.(".fiber-defaults-table td")?.querySelector("input[data-fiber-default]"));
    });
    container.addEventListener("focusout", event => endDiameterEdit(diameterInput(event.target)));
    container.addEventListener("keydown", event => {
      const input = diameterInput(event.target);
      if (!input || !["Enter", "Escape"].includes(event.key)) return;
      event.preventDefault();
      if (input.readOnly) {
        if (event.key === "Enter") beginDiameterEdit(input);
      } else endDiameterEdit(input, { cancel: event.key === "Escape" });
    });

    container.addEventListener("change", event => {
      const target = event.target;
      if (target?.dataset && Object.prototype.hasOwnProperty.call(target.dataset, "fiberGroupType")) {
        draft.fiberType = text(target.value);
        if (draft.globalInstallType === "OVERLASH") render();
        return;
      }
      if (target?.dataset && Object.prototype.hasOwnProperty.call(target.dataset, "fiberGroupMessenger")) {
        draft.messengerSize = normalizedMessengerSize(target.value) || MESSENGER_SIZES[0];
        return;
      }
      if (target?.dataset && Object.prototype.hasOwnProperty.call(target.dataset, "fiberGlobalInstall")) {
        draft.globalInstallType = installType(target.value);
        render();
        return;
      }
      if (target?.dataset?.fiberDefault) {
        stageGlobalDiameter(target);
        return;
      }
      if (target?.dataset && Object.prototype.hasOwnProperty.call(target.dataset, "fiberPoleMessenger")) {
        const state = S.getState();
        const pole = poleRecord(state, target.dataset.fiberPoleMessenger);
        if (!pole) return;
        recordUndoSnapshot();
        pole.metadata = pole.metadata && typeof pole.metadata === "object" ? pole.metadata : {};
        const messengerSize = normalizedMessengerSize(target.value);
        if (messengerSize) {
          pole.metadata.fiberAssignment = { ...(pole.metadata.fiberAssignment || {}), messengerSize };
        } else if (pole.metadata.fiberAssignment) {
          delete pole.metadata.fiberAssignment.messengerSize;
        }
        markDirty();
        render();
        return;
      }
      if (!target?.dataset?.fiberAssignment) return;
      const taken = spanTakenBySameFiber(target);
      if (taken) {
        toast?.(`${taken.poleId} already has ${taken.fiberType} on that span. Change or remove that route first.`, "warning");
        render();
        return;
      }
      recordUndoSnapshot();
      updateAssignment(target);
      markDirty();
      render();
    });

    container.addEventListener("click", event => {
      const poleOption = event.target?.closest?.("[data-fiber-pole-option]");
      if (poleOption) {
        togglePoleSelection(poleOption.dataset.fiberPoleOption || "", event);
        return;
      }
      const button = event.target?.closest?.("[data-fiber-action]");
      if (!button) return;
      const action = button.dataset.fiberAction;
      if (action === "select-all-poles") {
        const state = S.getState();
        selectablePoleIds(state).filter(poleId => !isBlockedPole(state, poleId)).forEach(poleId => selectedPoleIds.add(poleId));
        render();
        return;
      }
      if (action === "select-no-poles") {
        selectedPoleIds.clear();
        selectionAnchor = "";
        render();
        return;
      }
      if (action === "invert-pole-selection") {
        const state = S.getState();
        const available = selectablePoleIds(state).filter(poleId => !isBlockedPole(state, poleId));
        const previouslySelected = new Set(selectedPoleIds);
        selectedPoleIds.clear();
        available.forEach(poleId => {
          if (!previouslySelected.has(poleId)) selectedPoleIds.add(poleId);
        });
        selectionAnchor = "";
        render();
        return;
      }
      if (action === "add-selected-poles") {
        addFiberToSelectedPoles();
        return;
      }
      if (action === "dismiss-skipped-rows") {
        skippedPlanRows = [];
        render();
        return;
      }
      if (action === "apply-global-install") {
        applyGlobalInstallType();
        return;
      }
      if (action === "apply-global-diameters") {
        applyGlobalDiameters();
        return;
      }
      if (action === "add-fiber") {
        const state = S.getState();
        const rows = buildRows(state, { collectionOnly: true });
        const poleId = text(button.dataset.fiberPole);
        const source = rows.find(row => row.poleId === poleId)
          || (selectablePoleIds(state).includes(poleId)
            ? { poleId, fiberType: draft.fiberType, installType: draft.globalInstallType }
            : null);
        if (!source || isBlockedPole(state, source.poleId)) return;
        const pending = rows.find(row => row.poleId === source.poleId && !row.spanId && !row.externalTo);
        const id = pending?.id || assignmentId();
        const scrollLeft = container.querySelector?.(".fiber-plan-table-wrap")?.scrollLeft || 0;
        if (!pending) {
          const strand = source.fiberType === MESSENGER_ONLY;
          const fiberType = strand ? draft.fiberType : source.fiberType;
          recordUndoSnapshot();
          state.fiberAssignments = [...(state.fiberAssignments || []), {
            id, manual: true, poleId: source.poleId, spanId: "",
            fiberType,
            ...(fiberType === MESSENGER_ONLY ? { messengerSize: source.messengerSize } : {}),
            installType: source.installType || "NEW"
          }];
          markDirty();
          render();
          const wrap = container.querySelector?.(".fiber-plan-table-wrap");
          if (wrap) wrap.scrollLeft = scrollLeft;
        }
        const field = pending ? "spanId" : "fiberType";
        const control = container.querySelector?.(`[data-fiber-assignment="${id}"][data-fiber-field="${field}"]`);
        control?.focus?.();
        return;
      }
      if (action === "remove") {
        const id = button.dataset.fiberAssignment;
        const state = S.getState();
        if (!id) return;
        recordUndoSnapshot();
        state.fiberAssignments = (state.fiberAssignments || []).filter(row => row.id !== id || row.manual !== true);
        markDirty();
        render();
        toast?.("Manual fiber assignment removed.", "success");
      }
    });

    function render() {
      const state = S.getState();
      if (lastStateRef !== state) {
        draft.diameters = {};
        draft.mstPorts = "";
        draft.globalInstallType = defaultInstallType(state);
        lastStateRef = state;
      }
      if (skippedPlanState !== state) skippedPlanRows = [];
      const settings = state.settings || {};
      const defaults = settings.fiberPlanDefaults || {};
      const types = collectFiberTypes(state);
      const rowTypes = Array.from(new Set([...FIBER_TYPES, ...types, MESSENGER_ONLY]));
      if (!rowTypes.includes(draft.fiberType)) draft.fiberType = rowTypes[0];
      const rows = buildRows(state, { collectionOnly: true });
      const unassignedCount = rows.filter(row => !row.spanId && !row.externalTo).length;
      const hasMst = rows.some(row => row.fiberType === "MST");
      const allPoleIds = selectablePoleIds(state);
      const availablePoleIds = allPoleIds.filter(poleId => !isBlockedPole(state, poleId));
      const selectedAvailable = availablePoleIds.filter(poleId => selectedPoleIds.has(poleId));
      Array.from(selectedPoleIds).forEach(poleId => {
        if (!availablePoleIds.includes(poleId)) selectedPoleIds.delete(poleId);
      });
      if (!availablePoleIds.includes(selectionAnchor)) selectionAnchor = "";
      const emptyRowsMessage = allPoleIds.length > 0 && availablePoleIds.length === 0
        ? "All poles are fully UG; no fiber assignment rows are needed."
        : availablePoleIds.length
          ? "No fiber rows yet."
          : allPoleIds.length
            ? "No imported aerial poles are available for fiber assignment."
            : "Import Collection poles to list them here.";
      const usedMessengerTypes = collectMessengerSizes(state);
      const diameterColumn = (group, label, field, value) => ({
        label,
        control: `<input class="input" type="number" min="0" step="0.001" readonly title="Double-click to edit" aria-label="${escapeHtml(`${group} ${label} diameter`)}" data-fiber-default="${escapeHtml(field)}" value="${escapeHtml(Object.prototype.hasOwnProperty.call(draft.diameters, field) ? draft.diameters[field] : value)}" />`
      });
      // Same table as the assignments below: one column per value, under its group title.
      const defaultGroups = [
        { title: "MESSENGER DIAMETER", columns: usedMessengerTypes.map(size => diameterColumn("Messenger", size, `messengerDiameter:${size}`, messengerDiameterFor(size, settings))) },
        { title: "FIBER DIAMETER", columns: types.map(type => diameterColumn("Fiber", type.replace(/ Fiber$/, ""), `size:${type}`, settings.fiberSizes?.[sizeSettingKey(settings, type)] || "")) }
      ].filter(group => group.columns.length);
      if (defaultGroups.length && hasMst) {
        defaultGroups.push({ title: "MST PORTS", columns: [{
          label: "ALL ROUTES",
          control: `<select class="input" aria-label="MST ports for every MST route" data-fiber-default="mstPorts"><option value="">No change</option>${["8", "16"].map(ports => `<option value="${ports}" ${draft.mstPorts === ports ? "selected" : ""}>${ports} Port</option>`).join("")}</select>`
        }] });
      }
      const defaultCells = (tag, field) => defaultGroups.map(group => group.columns.map(column =>
        `<${tag}>${tag === "th" ? escapeHtml(column[field]) : column[field]}</${tag}>`).join("")).join("");
      const defaultsPanel = defaultGroups.length ? `<section class="fiber-defaults-panel" aria-labelledby="fiberDefaultsTitle">
          <div class="fiber-section-heading"><h3 id="fiberDefaultsTitle">Global diameters</h3><button class="btn btn-primary fiber-apply-diameters-btn" type="button" data-fiber-action="apply-global-diameters" ${hasStagedGlobals() ? "" : "disabled"}>Apply</button></div>
          <div class="table-wrap"><table class="fiber-defaults-table">
            <thead><tr>${defaultGroups.map(group => `<th colspan="${group.columns.length}">${group.title}</th>`).join("")}</tr><tr>${defaultCells("th", "label")}</tr></thead>
            <tbody><tr>${defaultCells("td", "control")}</tr></tbody>
          </table></div>
        </section>` : "";
      const poleAssignmentCounts = new Map();
      rows.forEach(row => poleAssignmentCounts.set(row.poleId, (poleAssignmentCounts.get(row.poleId) || 0) + 1));
      // The table also lists the routes saved on UG poles. They are not counted.
      const listedRows = buildRows(state, { collectionOnly: true, includeUg: true });
      const ugCount = listedRows.filter(row => row.ug).length;
      const listedCounts = new Map();
      listedRows.forEach(row => listedCounts.set(row.poleId, (listedCounts.get(row.poleId) || 0) + 1));
      const poleSelection = allPoleIds.length ? `<div class="fiber-pole-selection${SHOW_POLE_SELECTION ? "" : " hidden"}">
        <div class="fiber-pole-selection-heading"><div><strong>Choose poles</strong><span>${selectedAvailable.length} selected · select one or several poles. Shift-click selects a range.</span></div><div class="fiber-pole-selection-actions"><button class="btn btn-secondary" type="button" data-fiber-action="select-all-poles">Select All</button><button class="btn btn-secondary" type="button" data-fiber-action="invert-pole-selection">Invert Selection</button><button class="btn btn-secondary" type="button" data-fiber-action="select-no-poles">Select None</button></div></div>
        <div class="fiber-pole-selection-grid">${allPoleIds.map(poleId => {
          const blocked = isBlockedPole(state, poleId);
          const count = poleAssignmentCounts.get(poleId) || 0;
          const messengerSize = poleMessengerSize(state, poleId);
          const summary = [messengerSize, count ? `${count} fiber${count === 1 ? "" : "s"}` : "No fiber"].filter(Boolean).join(" · ");
          const [, shortId, structureLabel] = poleId.match(/^([^-]+)-(.+)$/) || [null, poleId, ""];
          return `<button class="fiber-pole-option${selectedPoleIds.has(poleId) ? " selected" : ""}${blocked ? " disabled" : ""}" type="button" data-fiber-pole-option="${escapeHtml(poleId)}" aria-pressed="${selectedPoleIds.has(poleId) ? "true" : "false"}" ${blocked ? "disabled title=\"Fully UG pole; aerial fiber cannot be assigned\"" : ""}><span class="fiber-pole-option-top"><strong>${escapeHtml(shortId)}</strong><small>${blocked ? "UG" : summary}</small></span>${structureLabel ? `<span class="fiber-pole-option-id">${escapeHtml(structureLabel)}</span>` : ""}</button>`;
        }).join("")}</div>
        <div class="fiber-group-add-controls"><label class="fiber-default-field"><span>Install type</span><select class="input" data-fiber-global-install><option value="">Select install type</option><option value="NEW" ${draft.globalInstallType === "NEW" ? "selected" : ""}>New</option><option value="OVERLASH" ${draft.globalInstallType === "OVERLASH" ? "selected" : ""}>Overlash</option></select></label>${draft.globalInstallType === "OVERLASH" && draft.fiberType !== MESSENGER_ONLY ? "" : `<label class="fiber-default-field"><span>Messenger (New only)</span><select class="input" data-fiber-group-messenger><option value="">Select messenger for New</option>${MESSENGER_SIZES.map(size => `<option value="${size}" ${draft.messengerSize === size ? "selected" : ""}>${size} (${MESSENGER_DIAMETERS[size]}")</option>`).join("")}</select></label>`}<label class="fiber-default-field"><span>Fiber</span><select class="input" data-fiber-group-type>${rowTypes.map(type => `<option value="${escapeHtml(type)}" ${draft.fiberType === type ? "selected" : ""}>${escapeHtml(type === "MST" ? "MST" : type.replace(/ Fiber$/, ""))}</option>`).join("")}</select></label><button class="btn btn-primary" type="button" data-fiber-action="add-selected-poles" ${selectedAvailable.length ? "" : "disabled"}>Add to Selected Poles</button></div>
        <div class="fiber-global-install-controls"><button class="btn btn-secondary" type="button" data-fiber-action="apply-global-install" ${draft.globalInstallType ? "" : "disabled"}>Apply to All Routes</button><span>${draft.globalInstallType ? `Current choice: ${draft.globalInstallType === "NEW" ? "New" : "Overlash"}. ` : ""}Overlash adds fiber only; New requires a 6M or 6.6M messenger.</span></div>
      </div>` : `<div class="detail-placeholder">Import or load a job to list its poles.</div>`;
      // Poles without fiber keep a blank line, so the job's poles are listed
      // before any plan is imported. These lines are not routes or saved data.
      const polesWithRows = new Set(listedRows.map(row => canonicalPoleId(row.poleId)));
      const tableRows = availablePoleIds.length || rows.length
        ? [...listedRows, ...allPoleIds.filter(poleId => !polesWithRows.has(canonicalPoleId(poleId)))
          .map(poleId => ({ poleId, blank: true, blocked: isBlockedPole(state, poleId) }))]
          .sort((left, right) => comparePoleIds(left.poleId, right.poleId))
        : [];
      const blankCell = className => `<td class="${className}"><span class="fiber-not-applicable">—</span></td>`;
      const addCell = (poleId, rowspan = 0) => `<td class="fiber-add-cell"${rowspan ? ` rowspan="${rowspan}"` : ""}>
              <button class="btn fiber-add-btn" type="button" title="Add fiber" aria-label="Add fiber on ${escapeHtml(poleId)}" data-fiber-action="add-fiber" data-fiber-pole="${escapeHtml(poleId)}">+</button>
            </td>`;
      const blankPoleRow = ({ poleId, blocked }) => `<tr>
            <td class="fiber-pole-cell"><strong>${escapeHtml(poleId)}</strong></td>
            ${["fiber-messenger-cell", "fiber-type-cell", "fiber-diameter-cell", ...(hasMst ? ["fiber-ports-cell"] : []), "fiber-install-cell", "fiber-direction-cell", "fiber-span-cell"].map(blankCell).join("")}
            <td class="fiber-source-column"><div class="fiber-source-cell"><span>${blocked ? "UG pole" : "No fiber"}</span></div></td>
            <td class="fiber-actions-cell"></td>
            ${blocked ? '<td class="fiber-add-cell"></td>' : addCell(poleId)}
          </tr>`;
      const ugRouteRow = (row, poleCell, isFirstPoleRow) => {
        const span = state.spans?.[row.spanId];
        return `<tr class="fiber-ug-row" data-fiber-plan-row="${escapeHtml(row.id)}">
            ${poleCell}
            <td class="fiber-messenger-cell">${escapeHtml(usesMessenger(row) && row.messengerSize || "—")}</td>
            <td class="fiber-type-cell">${escapeHtml(row.fiberType.replace(/ Fiber$/, ""))}</td>
            <td class="fiber-diameter-cell">${escapeHtml(row.diameter || "—")}</td>
            ${hasMst ? `<td class="fiber-ports-cell">${escapeHtml(row.fiberType === "MST" && row.mstPorts || "—")}</td>` : ""}
            <td class="fiber-install-cell">${row.installType === "NEW" ? "New" : row.installType === "OVERLASH" ? "Overlash" : "—"}</td>
            <td class="fiber-direction-cell">${escapeHtml(row.spanDirection || "—")}</td>
            <td class="fiber-span-cell">${escapeHtml(row.externalTo || (span ? spanLabel(state, row.poleId, span) : "—"))}</td>
            <td class="fiber-source-column"><div class="fiber-source-cell"><span>${escapeHtml(row.sourceLabel)}</span><small class="fiber-row-status needs-attention">UG · not exported</small></div></td>
            <td class="fiber-actions-cell"><button class="btn fiber-remove-btn" type="button" title="Remove manual fiber" aria-label="Remove ${escapeHtml(row.fiberType)} on ${escapeHtml(row.poleId)}" data-fiber-action="remove" data-fiber-assignment="${escapeHtml(row.id)}">×</button></td>
            ${!isFirstPoleRow ? "" : isBlockedPole(state, row.poleId)
              ? `<td class="fiber-add-cell" rowspan="${listedCounts.get(row.poleId)}"></td>`
              : addCell(row.poleId, listedCounts.get(row.poleId))}
          </tr>`;
      };
      let renderedPoleId = "";
      const table = tableRows.length ? `<div class="table-wrap fiber-plan-table-wrap"><table class="fiber-plan-table">
        <thead><tr><th>POLE</th><th>MESSENGER</th><th>FIBER</th><th>DIAMETER</th>${hasMst ? "<th>MST PORTS</th>" : ""}<th>INSTALL</th><th>DIRECTION</th><th>SPAN</th><th>SOURCE</th><th colspan="2">ACTIONS</th></tr></thead>
        <tbody>${tableRows.map(row => {
          if (row.blank) return blankPoleRow(row);
          const mst = row.fiberType === "MST";
          const isFirstPoleRow = row.poleId !== renderedPoleId;
          renderedPoleId = row.poleId;
          const poleCell = isFirstPoleRow
            ? `<td class="fiber-pole-cell" rowspan="${listedCounts.get(row.poleId)}"><strong>${escapeHtml(row.poleId)}</strong></td>`
            : "";
          if (row.ug) return ugRouteRow(row, poleCell, isFirstPoleRow);
          const messengerCell = usesMessenger(row)
            ? `<td class="fiber-messenger-cell"><select class="input" ${row.fiberType === MESSENGER_ONLY ? `data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="messengerSize"` : `data-fiber-pole-messenger="${escapeHtml(row.poleId)}"`}><option value="">Select</option>${MESSENGER_SIZES.map(size => `<option value="${size}" ${row.messengerSize === size ? "selected" : ""}>${size}</option>`).join("")}</select></td>`
            : `<td class="fiber-messenger-cell"><span class="fiber-not-applicable">—</span></td>`;
          const spanOptions = row.spans.map(span => `<option value="${escapeHtml(span.spanId)}" ${row.spanId === span.spanId ? "selected" : ""}>${escapeHtml(spanLabel(state, row.poleId, span))}</option>`).join("");
          const outsideName = row.externalTo || row.plannedTo;
          const outsideOption = outsideName
            ? `<option value="${OUTSIDE_JOB}" ${row.externalTo ? "selected" : ""}>${escapeHtml(outsideName)} · Outside this job</option>`
            : "";
          const spanSelect = `<select class="input" data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="spanId" aria-label="Span for ${escapeHtml(row.poleId)}">${row.externalTo ? "" : '<option value="">Select span</option>'}${outsideOption}${spanOptions}</select>`;
          const messengerOnly = row.fiberType === MESSENGER_ONLY;
          const needsMessenger = requiresNewMessenger(row);
          const invalidNewMessenger = needsMessenger && !isNewMessengerAllowed(row.messengerSize);
          const needsAttention = row.conflict || invalidNewMessenger || (!row.spanId && !row.externalTo) || !row.installType || (messengerOnly && row.installType !== "NEW") || !row.diameter || (mst && !row.mstPorts);
          const status = row.conflict
            ? "Review: different fibers on the same direction"
            : invalidNewMessenger
            ? "New requires 6M or 6.6M messenger"
            : !row.spanId && !row.externalTo
            ? "Select span"
            : row.externalTo && !row.spanDirection
              ? "Select direction"
              : row.externalTo
                ? "External fiber route"
            : messengerOnly && row.installType === "OVERLASH"
              ? "Messenger only must be New"
              : !row.installType
                ? (messengerOnly ? "Select New" : "Select install type")
                : !row.diameter
                  ? "Set global diameter"
                  : (mst && !row.mstPorts)
                    ? "Select port count"
                    : "Ready";
          return `<tr data-fiber-plan-row="${escapeHtml(row.id)}">
            ${poleCell}
            ${messengerCell}
            <td class="fiber-type-cell"><select class="input" data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="fiberType">${rowTypes.map(type => `<option value="${escapeHtml(type)}" ${row.fiberType === type ? "selected" : ""}>${escapeHtml(type === "MST" ? "MST" : type.replace(/ Fiber$/, ""))}</option>`).join("")}</select></td>
            <td class="fiber-diameter-cell"><span class="fiber-global-size-value">${escapeHtml(row.diameter || "Set globally")}</span></td>
            ${hasMst ? `<td class="fiber-ports-cell">${mst ? `<select class="input" data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="mstPorts"><option value="">Select</option><option value="8" ${row.mstPorts === "8" ? "selected" : ""}>8 Port</option><option value="16" ${row.mstPorts === "16" ? "selected" : ""}>16 Port</option></select>` : `<span class="fiber-not-applicable">—</span>`}</td>` : ""}
            <td class="fiber-install-cell"><select class="input" data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="installType"><option value="">Select</option><option value="NEW" ${row.installType === "NEW" ? "selected" : ""}>New</option>${messengerOnly ? "" : `<option value="OVERLASH" ${row.installType === "OVERLASH" ? "selected" : ""}>Overlash</option>`}</select></td>
            <td class="fiber-direction-cell">${row.externalTo ? `<select class="input" data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="direction"><option value="">Select direction</option>${DIRECTIONS.map(direction => `<option value="${direction}" ${row.spanDirection === direction ? "selected" : ""}>${direction}</option>`).join("")}</select>` : row.spanId ? `<select class="input" data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="directionOverride" aria-label="Direction for ${escapeHtml(row.poleId)}">${row.spanDirection ? "" : `<option value="">Select direction</option>`}${DIRECTIONS.map(direction => `<option value="${direction}" ${row.spanDirection === direction ? "selected" : ""}>${direction}</option>`).join("")}</select>` : escapeHtml(row.spanDirection || row.direction || "—")}</td>
            <td class="fiber-span-cell">${row.externalTo ? `${row.spans.length ? spanSelect : ""}<input class="input" type="text" data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="externalTo" value="${escapeHtml(row.externalTo)}" aria-label="External destination for ${escapeHtml(row.poleId)}" />` : spanSelect}</td>
            <td class="fiber-source-column"><div class="fiber-source-cell"><span>${escapeHtml(row.sourceLabel)}</span><small class="${needsAttention ? "fiber-row-status needs-attention" : "fiber-row-status"}">${escapeHtml(status)}</small></div></td>
            <td class="fiber-actions-cell">
              ${row.manual ? `<button class="btn fiber-remove-btn" type="button" title="Remove manual fiber" aria-label="Remove ${escapeHtml(row.fiberType)} on ${escapeHtml(row.poleId)}" data-fiber-action="remove" data-fiber-assignment="${escapeHtml(row.id)}">×</button>` : ""}
            </td>
            ${isFirstPoleRow ? addCell(row.poleId, listedCounts.get(row.poleId)) : ""}
          </tr>`;
        }).join("")}</tbody>
      </table></div>` : `<div class="detail-placeholder">${escapeHtml(emptyRowsMessage)}</div>`;

      const skippedNotice = skippedPlanRows.length ? `<section class="fiber-notice" aria-labelledby="fiberSkippedTitle">
          <div class="fiber-notice-heading"><h3 id="fiberSkippedTitle">${skippedPlanRows.length} plan route${skippedPlanRows.length === 1 ? " was" : "s were"} not imported</h3><button class="btn btn-secondary" type="button" data-fiber-action="dismiss-skipped-rows">Dismiss</button></div>
          <ul>${groupSkippedRows(skippedPlanRows).map(group => `<li><strong>${escapeHtml(group.reason)}</strong> <span>${escapeHtml(group.routes.join(", "))}</span></li>`).join("")}</ul>
        </section>` : "";
      const mismatches = installTypeMismatches(state, rows);
      const mismatchNotice = mismatches.length ? `<section class="fiber-notice" aria-labelledby="fiberMismatchTitle">
          <div class="fiber-notice-heading"><h3 id="fiberMismatchTitle">Check installation type for ${mismatches.length} route${mismatches.length === 1 ? "" : "s"}</h3></div>
          <p>Fiber Assignment uses New. Calculator uses Overlash settings. For new construction, select New under Attachment Type in Calculator. For Overlash, verify the existing cable and change Install below.</p>
          <ul>${mismatches.map(row => `<li>${escapeHtml(spanLabel(state, row.poleId, state.spans?.[row.spanId] || row))}</li>`).join("")}</ul>
        </section>` : "";

      const autoMR = els.exportAutoMRBtn && global.AutoMRExport?.inspect?.(state);
      const canExport = autoMR?.canExport === true;
      const plan = autoMR?.readiness;
      const readinessNotice = canExport && plan?.incomplete.length
        ? `<details class="fiber-notice"><summary>AsisMR can process ${plan.ready} of ${plan.total} poles. Check ${plan.incomplete.length} before using the batch.</summary>
            <p>The JSON keeps these notes. AsisMR skips incomplete records.</p>
            <ul>${plan.incomplete.map(item => `<li>${escapeHtml(item.id)} · Missing ${escapeHtml(item.missing.join(", "))}</li>`).join("")}</ul></details>` : "";

      container.innerHTML = `<div class="fiber-plan-content">
        <div class="panel-header split fiber-plan-header"><div><p class="eyebrow">Manual fiber planning</p><h2>Fiber Assignment</h2><p class="muted">Import a fiber plan and review each route. Each connected span gets its own route.</p></div><div class="fiber-plan-header-actions"><div class="fiber-plan-summary"><span>${rows.length} cable assignments</span>${unassignedCount ? `<span class="warning">${unassignedCount} need a span</span>` : ""}${ugCount ? `<span>${ugCount} on UG, not exported</span>` : ""}</div><div class="fiber-plan-export-action"></div></div></div>
        ${skippedNotice}${mismatchNotice}${readinessNotice}
        ${defaultsPanel}
        <section class="fiber-assignments-section" aria-labelledby="fiberAssignmentsTitle"><div class="fiber-section-heading"><h3 id="fiberAssignmentsTitle">Pole-by-pole assignments</h3><span>Only job poles appear here. Each real span has its own direction-specific fiber route.</span></div>${poleSelection}${table}</section>
      </div>`;
      const exportAction = container.querySelector?.(".fiber-plan-export-action");
      if (exportAction && els.importFiberPlanBtn) exportAction.append(els.importFiberPlanBtn);
      if (exportAction && els.exportProposedJsonBtn) exportAction.append(els.exportProposedJsonBtn);
      if (exportAction && els.exportAutoMRBtn) exportAction.append(els.exportAutoMRBtn);
      if (els.exportAutoMRBtn) {
        els.exportAutoMRBtn.disabled = !canExport;
        els.exportAutoMRBtn.classList?.toggle("btn-disabled", !canExport);
        els.exportAutoMRBtn.classList?.toggle("btn-success", canExport);
        els.exportAutoMRBtn.title = autoMR?.reason || "Export Collection Make Ready and the INTEC fiber plan.";
      }
      if (els.exportProposedJsonBtn) {
        const hasPoleData = Object.keys(state.poles || {}).length > 0;
        const hasProposedFiber = global.CompactAutoProposed?.hasProposedFiber?.(state) === true;
        const hasOverlashFiberPlan = global.CompactAutoProposed?.hasOverlashFiberPlan?.(state) === true;
        const supported = global.CompactAutoProposed?.isExportProjectSupported?.(state) === true;
        const allowsOverlashWithoutFiber = global.CompactAutoProposed?.allowsOverlashExportWithoutProposedFiber?.(state) === true;
        const canExport = hasPoleData && (hasProposedFiber || allowsOverlashWithoutFiber) && supported;
        els.exportProposedJsonBtn.disabled = !canExport;
        els.exportProposedJsonBtn.classList?.toggle("btn-disabled", !canExport);
        els.exportProposedJsonBtn.classList?.toggle("btn-success", canExport);
        els.exportProposedJsonBtn.title = !hasPoleData
          ? "Import pole data first."
          : !supported
            ? "AutoProposed export is currently available for INTEC and Olsson OPPD only."
            : !hasProposedFiber
              ? allowsOverlashWithoutFiber
                ? "Export Olsson OPPD overlash data without a newly proposed fiber."
                : hasOverlashFiberPlan
                  ? "Select the owner of the existing messenger as Proposed Owner so Overlash can use its current HOA."
                  : "Add at least one proposed fiber before exporting."
              : "Export the proposed fiber data.";
      }
      if (els.importMidspansBtn) {
        const hasAssignedFiber = rows.some(row => isFiberRowAssigned(row));
        els.importMidspansBtn.disabled = !hasAssignedFiber;
        els.importMidspansBtn.classList?.toggle("btn-disabled", !hasAssignedFiber);
        els.importMidspansBtn.title = hasAssignedFiber
          ? "Update matching O-CALC MS values from the plugin Midspans JSON."
          : "Assign at least one fiber to a physical span in Fiber Assignment first.";
      }
    }

    return { render, buildRows, importPlanFile };
  }

  global.FiberTabRenderer = {
    buildRows,
    collectionJobPoleIds: selectablePoleIds,
    collectFiberTypes,
    create,
    applyFiberPlan,
    missingFiberPlanData,
    installTypeMismatches,
    applyNewInstallToCalculator,
    groupSkippedRows,
    isFiberRowAssigned,
    isNewMessengerAllowed,
    messengerDiameterFor,
    messengerDiameters: MESSENGER_DIAMETERS,
    normalizeFiberPlan,
    parseFiberComponent,
    splitFiberComponents
  };
})(window);
