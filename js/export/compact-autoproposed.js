(function (global) {
  "use strict";

  const DEFAULT_MESSENGER_144 = "0.242";
  const DEFAULT_FIBER_144 = "0.51";
  const DEFAULT_COX_MESSENGER_96 = "0.25";
  const DEFAULT_COX_FIBER_96 = "0.53";
  const SUPPORTED_PROFILES = new Set(["INTEC", "METRONET", "CSU", "OLSSON_OPPD"]);
  const SUPPORTED_EXPORT_PROFILES = new Set(["INTEC", "OLSSON_OPPD"]);
  const OPPOSITE_DIRECTION = {
    N: "S",
    NE: "SW",
    E: "W",
    SE: "NW",
    S: "N",
    SW: "NE",
    W: "E",
    NW: "SE"
  };
  const BEARING_DIRECTIONS = ["N", "NE", "E", "SE", "S", "SW", "W", "NW"];
  const DIRECTION_DEGREES = {
    N: 0,
    NE: 45,
    E: 90,
    SE: 135,
    S: 180,
    SW: 225,
    W: 270,
    NW: 315
  };
  const DIRECTION_MATCH_TOLERANCE_DEGREES = 45;

  const S = () => global.AppStore;
  const H = () => global.HeightUtils;

  const poleResolutionOf = pole => S().getPoleResolution(pole);
  const ownerCanonicalOf = row => S().getOwnerCanonical(row);
  const ownerImportedOf = row => S().getOwnerImported(row);
  const spanRelationOf = span => S().getSpanRelation(span);

  function text(value) {
    return String(value ?? "").trim();
  }

  function escapeHtml(value) {
    return String(value ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#039;");
  }

  function fiberCounts(value) {
    return Array.from(text(value).matchAll(/\b(\d+)\s*CT\b/gi))
      .map(match => String(Number(match[1])))
      .filter((count, index, counts) => counts.indexOf(count) === index);
  }

  function fiberCount(value) {
    return fiberCounts(value)[0] || "";
  }

  /**
   * Return the fiber count for the direction represented by a physical span.
   * Make Ready can contain more than one directional fiber in one cell, for
   * example `24CT Fiber (N) + 72CT Fiber (S)`.  Using fiberCount() directly
   * on that value always selected the first fiber for both directions.
   */
  function fiberCountForReference(reference, span, endpointPoleId) {
    if (!reference) return "";
    const raw = text(reference.attachmentSizeRaw);
    const endpoint = reference.poleId || endpointPoleId || "";
    const direction = endpoint && span ? directionFromPole(span, endpoint) : "";
    if (raw && direction) {
      const directionalPart = raw
        .split(/\s*\+\s*/)
        .find(part => {
          const directionMatch = part.match(/\(([^)]+)\)\s*$/);
          if (!directionMatch) return false;
          const tokens = directionMatch[1]
            .split(/[\/,;\s]+/)
            .map(token => text(token).toUpperCase())
            .filter(Boolean);
          return tokens.includes(direction) && Boolean(fiberCount(part));
        });
      if (directionalPart) return fiberCount(directionalPart);
    }
    return fiberCount(`${reference.attachmentFiber || ""} ${raw}`);
  }

  function canonicalFiberName(count) {
    return count ? `${Number(count)}CT Fiber` : "";
  }

  function profileName(state) {
    return text(state?.settings?.projectProfile || "INTEC").toUpperCase();
  }

  function isExportProjectSupported(state = S()?.getState?.()) {
    return SUPPORTED_EXPORT_PROFILES.has(profileName(state));
  }

  function allowsOverlashExportWithoutProposedFiber(state = S()?.getState?.()) {
    return profileName(state) === "OLSSON_OPPD"
      && (text(state?.settings?.attachmentType).toUpperCase() === "OVERLASH"
        || text(state?.settings?.position).toUpperCase() === "OVERLASH");
  }

  function exportProjectContext(state) {
    const profile = profileName(state);
    if (profile === "OLSSON_OPPD") return { project: "OLSSON OPPD" };
    if (!["METRONET", "CSU", "COMED"].includes(profile)) return { project: profile };

    const configuredWI = text(state?.settings?.metronetWI).toUpperCase();
    const owner = text(state?.settings?.proposedOwner).toUpperCase();
    const fallbackWI = profile === "CSU" ? "CSU"
      : profile === "COMED" ? "COMED"
        : owner === "MNT" ? "CSU" : owner === "POWER" ? "COMED" : "MIDAM";
    const workInstruction = ["MIDAM", "CSU", "COMED"].includes(configuredWI)
      ? configuredWI
      : fallbackWI;

    return { project: "METRONET", workInstruction };
  }

  function detectedReferenceFiberCounts(state) {
    const counts = new Set();
    (state?.makeReadyReferences || []).forEach(ref => {
      fiberCounts(`${ref?.attachmentFiber || ""} ${ref?.attachmentSizeRaw || ""}`)
        .forEach(count => counts.add(count));
    });
    return counts;
  }

  function fiberEntries(state) {
    const entries = new Map();
    const configured = state?.settings?.fiberSizes && typeof state.settings.fiberSizes === "object"
      ? state.settings.fiberSizes
      : {};

    Object.keys(configured).forEach(name => {
      const count = fiberCount(name);
      if (count && !entries.has(count)) entries.set(count, name);
    });

    (state?.makeReadyReferences || []).forEach(ref => {
      const source = `${ref?.attachmentFiber || ""} ${ref?.attachmentSizeRaw || ""}`;
      fiberCounts(source).forEach(count => {
        if (!entries.has(count)) entries.set(count, canonicalFiberName(count));
      });
    });

    return Array.from(entries.entries())
      .map(([count, name]) => ({ count, name }))
      .sort((a, b) => Number(a.count) - Number(b.count));
  }

  function configuredFiberKey(state, count) {
    const configured = state?.settings?.fiberSizes && typeof state.settings.fiberSizes === "object"
      ? state.settings.fiberSizes
      : {};
    return Object.keys(configured).find(name => fiberCount(name) === String(Number(count))) || canonicalFiberName(count);
  }

  function applyAttachmentDefaults(state = S()?.getState?.()) {
    if (!state || !SUPPORTED_PROFILES.has(profileName(state))) return false;
    const detectedCounts = detectedReferenceFiberCounts(state);
    const has144 = detectedCounts.has("144");
    const hasCox96 = text(state?.settings?.proposedOwner).toUpperCase() === "COX" && detectedCounts.has("96");
    if (!has144 && !hasCox96) return false;

    state.settings = state.settings || {};
    state.settings.fiberSizes = state.settings.fiberSizes && typeof state.settings.fiberSizes === "object"
      ? state.settings.fiberSizes
      : {};

    let changed = false;
    if (!text(state.settings.attachmentMessengerSize)) {
      state.settings.attachmentMessengerSize = hasCox96 ? DEFAULT_COX_MESSENGER_96 : DEFAULT_MESSENGER_144;
      changed = true;
    }

    if (has144) {
      const key144 = configuredFiberKey(state, "144");
      if (!text(state.settings.fiberSizes[key144])) {
        state.settings.fiberSizes[key144] = DEFAULT_FIBER_144;
        changed = true;
      }
    }
    if (hasCox96) {
      const key96 = configuredFiberKey(state, "96");
      if (!text(state.settings.fiberSizes[key96])) {
        state.settings.fiberSizes[key96] = DEFAULT_COX_FIBER_96;
        changed = true;
      }
    }
    return changed;
  }

  function numericSize(value) {
    const parsed = Number(text(value));
    return Number.isFinite(parsed) && parsed > 0 ? parsed : null;
  }

  function inches(value) {
    if (typeof value === "number" && Number.isFinite(value)) return Math.round(value);
    const parsed = H()?.parseHeight?.(value);
    return parsed === null || parsed === undefined || !Number.isFinite(Number(parsed))
      ? null
      : Math.round(Number(parsed));
  }

  function spanLengthInches(span) {
    const display = inches(span?.lengthDisplay || "");
    if (display !== null) return display;
    const raw = Number(span?.length);
    if (!Number.isFinite(raw) || raw <= 0) return null;
    return Math.round(raw * 12);
  }

  function ownerForMove(row) {
    const raw = text(ownerImportedOf(row) || ownerCanonicalOf(row) || "COMM");
    if (/century\s*link|centurylink|\bctl\b/i.test(raw)) return "CTL";
    return raw
      .replace(/^COMMUNICATION\s*>\s*/i, "")
      .replace(/,\s*.*$/, "")
      .replace(/\s+inc\.?$/i, "")
      .trim() || "COMM";
  }

  function bearingDegrees(span) {
    const raw = text(span?.bearingDegrees);
    const value = Number(raw);
    return raw && Number.isFinite(value) ? value : null;
  }

  function directionFromBearing(value) {
    const bearing = Number(value);
    if (!Number.isFinite(bearing)) return "";
    const normalized = ((bearing % 360) + 360) % 360;
    return BEARING_DIRECTIONS[Math.round(normalized / 45) % 8];
  }

  function normalizeBearing(value) {
    const bearing = Number(value);
    if (!Number.isFinite(bearing)) return null;
    return ((bearing % 360) + 360) % 360;
  }

  function directionBearing(value) {
    const direction = text(value).toUpperCase();
    return Object.prototype.hasOwnProperty.call(DIRECTION_DEGREES, direction)
      ? DIRECTION_DEGREES[direction]
      : null;
  }

  function angularDistance(first, second) {
    const a = normalizeBearing(first);
    const b = normalizeBearing(second);
    if (a === null || b === null) return null;
    const difference = Math.abs(a - b);
    return Math.min(difference, 360 - difference);
  }

  function directionFromPole(span, poleId) {
    if (!span) return "";
    const imported = text(span.direction).toUpperCase();
    if (span.fromPole === poleId) return imported || directionFromBearing(bearingDegrees(span));
    if (imported) return OPPOSITE_DIRECTION[imported] || "";
    const bearing = bearingDegrees(span);
    return bearing === null ? "" : directionFromBearing(bearing + 180);
  }

  function bearingFromPole(span, poleId) {
    if (!span) return null;
    const importedBearing = normalizeBearing(bearingDegrees(span));
    if (importedBearing !== null) {
      return span.fromPole === poleId ? importedBearing : normalizeBearing(importedBearing + 180);
    }
    return directionBearing(directionFromPole(span, poleId));
  }

  function directionTokensForReference(ref) {
    if (Array.isArray(ref?.attachmentDirectionTokens) && ref.attachmentDirectionTokens.length) {
      return Array.from(new Set(ref.attachmentDirectionTokens
        .map(value => text(value).toUpperCase())
        .filter(value => BEARING_DIRECTIONS.includes(value))));
    }

    const source = [
      ref?.attachmentDirection,
      ref?.attachmentFiber,
      ref?.attachmentSizeRaw,
      ref?.attachmentType
    ].map(text).filter(Boolean).join(" ").toUpperCase();
    return Array.from(new Set(source.match(/\b(?:NE|NW|SE|SW|N|E|S|W)\b/g) || []));
  }

  function isDirectionalFiberOnlyOverlash(reference, span) {
    if (!reference || !span) return false;
    if (/overlash/i.test(String(reference.attachmentType || ""))) return true;
    const endpoint = reference.poleId === span.fromPole
      ? span.fromPole
      : reference.poleId === span.toPole ? span.toPole : "";
    if (!endpoint) return false;
    const direction = directionFromPole(span, endpoint);
    if (!direction) return false;
    const raw = text(reference.attachmentSizeRaw || reference.attachmentFiber);
    return raw.split(/\s*\+\s*/).some(part => {
      const directionMatch = part.match(/\(([^)]+)\)\s*$/);
      if (!directionMatch) return false;
      const tokens = directionMatch[1].split(/[\/,;\s]+/).map(token => text(token).toUpperCase()).filter(Boolean);
      if (!tokens.includes(direction)) return false;
      return !/\b\d+(?:\.\d+)?\s*M\b/i.test(part);
    });
  }

  function fiberReferencesForPole(state, poleId) {
    return (state?.makeReadyReferences || []).filter(ref => {
      if (ref?.poleId !== poleId) return false;
      return Boolean(fiberCount(`${ref?.attachmentFiber || ""} ${ref?.attachmentSizeRaw || ""}`));
    });
  }

  function referenceForSpan(state, poleId, span) {
    const refs = fiberReferencesForPole(state, poleId);
    if (!refs.length) return null;

    const direction = directionFromPole(span, poleId);
    const exact = direction
      ? refs.find(ref => directionTokensForReference(ref).includes(direction))
      : null;
    if (exact) return exact;

    // Make Ready directions are often entered visually (for example, SE for
    // a span whose actual bearing is closer to E). Accept the nearest
    // directional reference within one adjacent compass sector instead of
    // dropping an otherwise valid proposed attachment.
    const spanBearing = bearingFromPole(span, poleId);
    if (spanBearing !== null) {
      let nearest = null;
      refs.forEach(ref => {
        const distance = Math.min(...directionTokensForReference(ref)
          .map(token => angularDistance(spanBearing, directionBearing(token)))
          .filter(value => value !== null));
        if (!Number.isFinite(distance) || distance > DIRECTION_MATCH_TOLERANCE_DEGREES) return;
        if (!nearest || distance < nearest.distance) nearest = { ref, distance };
      });
      if (nearest) return nearest.ref;
    }

    return refs.find(ref => directionTokensForReference(ref).length === 0) || null;
  }

  function otherPoleForSpan(span, poleId) {
    if (!span) return "";
    if (span.fromPole === poleId) return text(span.toPole);
    if (span.toPole === poleId) return text(span.fromPole);
    return "";
  }

  function referencesForPhysicalSpan(state, poleId, span) {
    const endpoints = Array.from(new Set([poleId, otherPoleForSpan(span, poleId)].filter(Boolean)));
    const seen = new Set();
    return endpoints
      .map(endpoint => referenceForSpan(state, endpoint, span))
      .filter(ref => {
        if (!ref) return false;
        const key = `${ref.poleId || ""}|${ref.makeReadyId || ref.makeReadyIndex || ref.attachmentSizeRaw || ""}`;
        if (seen.has(key)) return false;
        seen.add(key);
        return true;
      })
      .sort((a, b) => Number(isDirectionalFiberOnlyOverlash(b, span))
        - Number(isDirectionalFiberOnlyOverlash(a, span)));
  }

  function preferredReferenceForSpan(state, poleId, span) {
    return referencesForPhysicalSpan(state, poleId, span)[0] || null;
  }

  function fiberTokenForPlan(fiberType) {
    if (/^\s*MST\s*$/i.test(String(fiberType || ""))) return "MST";
    const count = fiberCount(fiberType);
    return count ? Number(count) : null;
  }

  function isMessengerOnlyPlan(row) {
    return text(row?.fiberType).toLowerCase() === "messenger only";
  }

  // sizes.messenger is the job's one messenger for New fiber. A strand with its
  // own size names it on the span and carries its diameter in sizes.strand.
  function strandSizes(poles, fiberRows) {
    const used = new Set(poles.flatMap(pole => (pole.spans || []).map(span => span.strand).filter(Boolean)));
    const sizes = {};
    used.forEach(name => {
      sizes[name] = numericSize((fiberRows || []).find(row =>
        row.strandWithOwnSize === true && text(row.messengerSize) === name)?.diameter);
    });
    return sizes;
  }

  function fiberPlanRows(state) {
    const buildRows = global.FiberTabRenderer?.buildRows;
    if (typeof buildRows !== "function") return null;
    return buildRows(state).map(row => routeThroughUnknown(state, row));
  }

  const isUnknownPoleId = value => /^unknown(?:-|\b)/i.test(text(value));
  const poleNumberOf = value => text(value).match(/^P\s*0*(\d+)(?:\D|$)/i)?.[1] || "";

  function unknownSpansAt(state, poleId) {
    return Object.values(state?.spans || {}).filter(span =>
      span?.fromPole === poleId && isUnknownPoleId(span.toPole)
      && bearingFromPole(span, poleId) !== null && spanLengthInches(span) !== null);
  }

  function spanHasComms(state, span) {
    return Object.values(state?.spanComms || {}).some(row => samePhysicalSpan(state?.spans?.[row.spanId], span));
  }

  function onlySpan(pairs) {
    const ids = new Set(pairs.map(pair => pair[0].spanId));
    return ids.size === 1 ? pairs[0][0] : null;
  }

  // The field data can end a span at an Unknown point although the plan names
  // the next pole. Use the pole's own Unknown span only when the measurements
  // of both poles agree and leave a single option:
  // - no modeled span: both poles measured the same length, facing each other;
  // - a modeled span without any cable: both poles measured toward a pole in
  //   between, on the same line, and the two lengths add up to that span.
  function routeThroughUnknown(state, row) {
    const near = unknownSpansAt(state, row.poleId);
    if (!near.length) return row;

    const direct = state?.spans?.[row.spanId];
    if (direct) {
      const target = otherPoleForSpan(direct, row.poleId);
      const total = spanLengthInches(direct);
      if (!target || total === null || spanHasComms(state, direct)) return row;
      const aligned = (span, poleId) => {
        const distance = angularDistance(bearingFromPole(span, poleId), bearingFromPole(direct, poleId));
        return distance !== null && distance <= 5;
      };
      const far = unknownSpansAt(state, target).filter(span => aligned(span, target));
      const match = onlySpan(near.filter(span => aligned(span, row.poleId))
        .flatMap(span => far.map(other => [span, other]))
        .filter(([span, other]) => Math.abs(spanLengthInches(span) + spanLengthInches(other) - total) <= 36
          && (spanHasComms(state, span) || spanHasComms(state, other))));
      return match ? { ...row, spanId: match.spanId } : row;
    }

    const number = poleNumberOf(row.externalTo);
    const targets = number
      ? Object.keys(state?.poles || {}).filter(id => id !== row.poleId && poleNumberOf(id) === number
        && unknownSpansAt(state, id).length)
      : [];
    if (targets.length !== 1) return row;
    const direction = directionBearing(row.spanDirection);
    const match = onlySpan(near
      .filter(span => direction === null || angularDistance(bearingFromPole(span, row.poleId), direction) <= 45)
      .flatMap(span => unknownSpansAt(state, targets[0]).map(other => [span, other]))
      .filter(([span, other]) => Math.abs(spanLengthInches(span) - spanLengthInches(other)) <= 24
        && angularDistance(bearingFromPole(span, row.poleId), bearingFromPole(other, targets[0]) + 180) <= 5));
    return match ? { ...row, spanId: match.spanId, externalTo: "" } : row;
  }

  // Fiber the plan asks for that this payload does not carry. PCO and UG poles
  // are expected to have none of their own.
  function omittedFiberRoutes(payload, state) {
    return (fiberPlanRows(state) || []).filter(row => {
      if (fiberTokenForPlan(row.fiberType) === null || blocksLocalActions(state, row.poleId)) return false;
      const span = state?.spans?.[row.spanId];
      if (span && isUgSpan(state, span, row.poleId)) return false;
      return !span || !(payload?.poles || []).some(pole =>
        normalizedPhysicalPoleId(pole.id) === normalizedPhysicalPoleId(row.poleId)
        && (pole.spans || []).some(item => "fiber" in item && samePhysicalSpan(span, {
          fromPole: pole.id,
          toPole: item.to,
          length: Number.isFinite(Number(item.length)) ? Number(item.length) / 12 : undefined,
          bearingDegrees: item.bearing
        })));
    }).map(row => {
      const span = state?.spans?.[row.spanId];
      return `${row.poleId} → ${span ? otherPoleForSpan(span, row.poleId) : row.externalTo || row.direction || "no span"}`;
    });
  }

  function fiberPlanForSpan(state, span, allRows = fiberPlanRows(state)) {
    if (allRows === null) return null;
    const rows = allRows.filter(row => {
      const selectedSpan = state?.spans?.[row.spanId];
      return Boolean(row.spanId && samePhysicalSpan(selectedSpan, span));
    });
    const unique = new Map();
    rows.forEach(row => {
      const fiber = fiberTokenForPlan(row.fiberType);
      if (fiber === null) return;
      const ports = fiber === "MST" ? String(row.mstPorts || "") : "";
      const installType = text(row.installType).toUpperCase();
      const key = JSON.stringify([fiber, ports, installType]);
      if (!unique.has(key)) unique.set(key, { fiber, ports, installType, row });
    });
    const fibers = Array.from(unique.values()).sort((left, right) => {
      const overlashDiff = Number(right.installType === "OVERLASH") - Number(left.installType === "OVERLASH");
      if (overlashDiff) return overlashDiff;
      const localDiff = Number(right.row.poleId === span.fromPole) - Number(left.row.poleId === span.fromPole);
      return localDiff || text(left.row.id).localeCompare(text(right.row.id));
    });
    const messengerOnlyRows = rows.filter(isMessengerOnlyPlan);
    return { rows, fibers, messengerOnlyRows };
  }

  function normalizedOwnerToken(value) {
    const normalized = text(value)
      .replace(/^COMMUNICATION\s*>\s*/i, "")
      .replace(/\b(?:inc|llc|communications?)\b/gi, "")
      .replace(/[^a-z0-9]+/gi, "")
      .toLowerCase();
    if (/wecom/.test(normalized)) return "wecom";
    return normalized;
  }

  function existingJobMessengerHoa(state, span, poleId, owner) {
    if (!span || !poleId) return null;
    const targetOwner = normalizedOwnerToken(owner || state?.settings?.proposedOwner || "");
    if (!targetOwner) return null;
    const heights = new Set();
    // Two parallel messengers: the operator picks one in Calculator with Match
    // Overlash cable. Its height before any movement identifies it in O-Calc.
    const selectedKeys = new Set(Object.values(state?.spanSides || {})
      .filter(side => side.attachmentWireKey && side.poleId === poleId
        && samePhysicalSpan(state?.spans?.[side.spanId], span))
      .map(side => side.attachmentWireKey));
    let selectedHoa = null;
    Object.values(state?.spanComms || {}).forEach(row => {
      const rowSpan = state?.spans?.[row.spanId];
      if (!rowSpan || normalizedPhysicalPoleId(row.poleId) !== normalizedPhysicalPoleId(poleId)) return;
      if (!samePhysicalSpan(rowSpan, span)) return;
      const wireSize = `${row.size || ""} ${row.construction || ""}`;
      if (normalizedOwnerToken(ownerImportedOf(row) || row.ownerDisplay || row.owner || "") !== targetOwner
        || !/\bmsgr\b|messenger/i.test(wireSize)) return;
      const hoa = inches(row.existingHOA);
      if (hoa === null || hoa <= 0) return;
      heights.add(hoa);
      if (selectedKeys.has([row.spanId, row.poleId, row.owner, row.wireId || ""].map(text).join("__"))) selectedHoa = hoa;
    });
    if (selectedHoa !== null) return selectedHoa;
    // Do not guess which messenger to reuse when the same owner has multiple
    // different attachment heights on this pole/span.
    return heights.size === 1 ? Array.from(heights)[0] : null;
  }

  function hasOverlashFiberPlan(state = S()?.getState?.()) {
    if (!state) return false;
    return fiberPlanRows(state)?.some(row =>
      text(row.installType).toUpperCase() === "OVERLASH"
      && fiberTokenForPlan(row.fiberType) !== null
      && Boolean(state.spans?.[row.spanId])
    ) === true;
  }

  function fiberForSpan(state, poleId, span) {
    const ref = preferredReferenceForSpan(state, poleId, span);
    return ref ? fiberCountForReference(ref, span, poleId) : "";
  }

  function spanKind(span) {
    const type = text(spanRelationOf(span)).toLowerCase();
    if (/fore\s*span|forespan/.test(type)) return "F";
    if (/back\s*span|backspan/.test(type)) return "B";
    return "O";
  }

  function hasUgToken(value) {
    return /(?:^|\s)UG(?:\s|$)/i.test(text(value));
  }

  function findPole(state, poleId) {
    if (!poleId) return null;
    if (state?.poles?.[poleId]) return state.poles[poleId];
    const canonical = S()?.canonicalPoleIdentity?.(poleId);
    if (canonical) {
      const match = Object.values(state?.poles || {}).find(pole =>
        S()?.canonicalPoleIdentity?.(pole?.poleId || "") === canonical);
      if (match) return match;
    }
    return S()?.getPole?.(poleId) || null;
  }

  function isPoleFullyUg(state, poleId) {
    const pole = findPole(state, poleId);
    // A pole name may contain an imported status token such as "UG" while the
    // operator is still evaluating it as an aerial pole.  Only the explicit
    // Pole Actions state makes the pole UG; otherwise local comm movements
    // must remain exportable and visible in Make Ready.
    return poleResolutionOf(pole) === "UG";
  }

  function isPolePco(state, poleId) {
    const pole = findPole(state, poleId);
    return poleResolutionOf(pole) === "PCO";
  }

  function blocksLocalActions(state, poleId) {
    return isPoleFullyUg(state, poleId) || isPolePco(state, poleId);
  }

  function geometryOnlySpan(span, markUg) {
    const item = { to: span.to, kind: span.kind };
    if (Object.prototype.hasOwnProperty.call(span, "bearing")) item.bearing = span.bearing;
    if (Object.prototype.hasOwnProperty.call(span, "length")) item.length = span.length;
    if (markUg) item.ug = true;
    return item;
  }

  function sanitizeBlockedLocalPole(pole, state) {
    if (!pole) return pole;
    const fullyUg = isPoleFullyUg(state, pole.id);
    const pco = !fullyUg && isPolePco(state, pole.id);
    if (!fullyUg && !pco) return pole;

    const sanitized = { id: pole.id };
    if (Array.isArray(pole.spans) && pole.spans.length) {
      sanitized.spans = pole.spans.map(span => geometryOnlySpan(span, fullyUg));
    }
    return sanitized;
  }

  function hasExportablePoleData(pole) {
    return Boolean(
      pole && (
        (Array.isArray(pole.spans) && pole.spans.length) ||
        (Array.isArray(pole.moves) && pole.moves.length) ||
        pole.anc ||
        (Array.isArray(pole.additionalAncs) && pole.additionalAncs.length) ||
        Object.prototype.hasOwnProperty.call(pole, "dgHoa") ||
        pole.riser ||
        Object.prototype.hasOwnProperty.call(pole, "terminalHoa")
      )
    );
  }

  function sanitizeBlockedLocalPayload(payload, state = S()?.getState?.()) {
    if (!payload || !Array.isArray(payload.poles)) return payload;
    return {
      ...payload,
      poles: payload.poles
        .map(pole => sanitizeBlockedLocalPole(pole, state))
        .filter(hasExportablePoleData)
    };
  }

  function isUgSpan(state, span, poleId = span?.fromPole) {
    if (!span) return false;
    if (isPoleFullyUg(state, poleId || span.fromPole)) return true;
    // Case 2: only this physical span is underground while the pole and its
    // other spans remain aerial.  The explicit span decision takes priority
    // over adjacent-pole inference.
    if (span.ugActive === true) return true;

    const targetPole = findPole(state, span.toPole);
    // Do not infer UG from a pole identifier ending in "UG".  That token is
    // commonly part of an imported name, while the calculator must only mark
    // the relation UG when the destination action is active or the span's own
    // metadata explicitly identifies it as UG.
    const explicitSource = `${S()?.getImportedSpanRelation?.(span) || span.importedRelation || span.rawType || ""} ${span.notes || ""}`;
    return Boolean(poleResolutionOf(targetPole) === "UG" || hasUgToken(explicitSource));
  }

  function sideForSpan(state, poleId, spanId) {
    return Object.values(state?.spanSides || {}).find(side => side.poleId === poleId && side.spanId === spanId) || null;
  }

  function primaryProposalForPole(state, poleId) {
    return Object.values(state?.spanSides || {})
      .filter(side => side.poleId === poleId && inches(side.proposedHOA) !== null)
      .sort((a, b) => Number(Boolean(a.isAdditionalProposed)) - Number(Boolean(b.isAdditionalProposed)))[0] || null;
  }

  function hasSpanGeometry(span) {
    return Boolean(text(span?.toPole) && (
      bearingDegrees(span) !== null || spanLengthInches(span) !== null || text(span?.direction)
    ));
  }

  function samePhysicalSpan(first, second) {
    if (!first || !second) return false;
    const firstEndpoints = [first.fromPole, first.toPole].map(normalizedPhysicalPoleId).sort();
    const secondEndpoints = [second.fromPole, second.toPole].map(normalizedPhysicalPoleId).sort();
    if (!firstEndpoints[0] || firstEndpoints.join("|") !== secondEndpoints.join("|")) return false;

    const firstLength = spanLengthInches(first);
    const secondLength = spanLengthInches(second);
    if (firstLength !== null && secondLength !== null && Math.abs(firstLength - secondLength) > 12) return false;

    const referencePole = firstEndpoints[0];
    const firstReferencePole = normalizedPhysicalPoleId(first.fromPole) === referencePole ? first.fromPole : first.toPole;
    const secondReferencePole = normalizedPhysicalPoleId(second.fromPole) === referencePole ? second.fromPole : second.toPole;
    const firstBearing = bearingFromPole(first, firstReferencePole);
    const secondBearing = bearingFromPole(second, secondReferencePole);
    const difference = angularDistance(firstBearing, secondBearing);
    return difference === null || difference <= 3;
  }

  function isSlackOnPhysicalSpan(state, span) {
    return Object.values(state?.spanSides || {}).some(side => {
      if (!side?.isSlack) return false;
      if (side.spanId === span.spanId || span.sourceSpanId === side.spanId) return true;
      const markedSpan = state?.spans?.[side.spanId];
      return samePhysicalSpan(markedSpan, span);
    });
  }

  function compactSpan(state, poleId, span, primaryProposal, fiberRows) {
    const item = {
      to: text(span.toPole),
      kind: spanKind(span)
    };
    const bearing = bearingDegrees(span);
    const length = spanLengthInches(span);
    if (bearing !== null) item.bearing = bearing;
    if (length !== null) item.length = length;

    if (isUgSpan(state, span, poleId)) {
      item.ug = true;
      return item;
    }

    const exactSide = sideForSpan(state, poleId, span.spanId);
    if (isSlackOnPhysicalSpan(state, span)) item.slack = true;

    const fiberPlan = fiberPlanForSpan(state, span, fiberRows);
    const reference = fiberPlan === null ? preferredReferenceForSpan(state, poleId, span) : null;
    const plannedFiber = fiberPlan?.fibers?.[0] || null;
    // A messenger-only Make Ready belongs to the pole that carries the
    // attachment, not to whichever endpoint happens to own this span record.
    // The Fiber tab can map a direction to an inbound reciprocal span (for
    // example, P32's SE reference may resolve to the P30→P32 record).  Do not
    // borrow the other endpoint's proposed HOA while compacting that record.
    const messengerOnlyRow = fiberPlan?.fibers?.length ? null : fiberPlan?.messengerOnlyRows?.find(row =>
      normalizedPhysicalPoleId(row.poleId) === normalizedPhysicalPoleId(poleId)) || null;
    const messengerOnly = Boolean(messengerOnlyRow && text(messengerOnlyRow.installType).toUpperCase() === "NEW");
    const fiber = plannedFiber ? plannedFiber.fiber : reference ? Number(fiberCountForReference(reference, span, poleId)) : null;
    // When the Fiber plan is loaded it owns cable-to-span matching. An
    // unassigned row must not be guessed onto every direction of that pole.
    if ((fiber === null || fiber === 0 || fiberPlan && !plannedFiber) && !messengerOnly) return item;

    const outgoingSpanCount = Object.values(state?.spans || {})
      .filter(candidate => candidate?.fromPole === poleId && hasSpanGeometry(candidate))
      .length;
    // A strand follows the same height rule as a New fiber: the span's own
    // Proposed height, then the height already proposed on this same pole.
    const proposal = inches(exactSide?.proposedHOA) !== null
      ? exactSide
      : primaryProposal || (outgoingSpanCount === 1 ? {
        // A Make Ready attachment on a one-span/terminal pole is imported as
        // standaloneProposedHOA.  It still belongs on that outgoing span and
        // must not be exported as geometry-only; never substitute the
        // opposite endpoint's side proposal.
        proposedHOA: findPole(state, poleId)?.standaloneProposedHOA || ""
      } : null);
    const resolvedAttachment = exactSide && global.Calculations?.resolveAttachment?.(exactSide);
    const useAttachmentSetting = text(state?.settings?.attachmentType || "NEW").toUpperCase() !== "NEW";
    const isOverlash = !messengerOnly && (fiberPlan === null
      ? useAttachmentSetting ? resolvedAttachment?.type === "OVERLASH" : isDirectionalFiberOnlyOverlash(reference, span)
      : plannedFiber?.installType === "OVERLASH");
    const hoa = isOverlash
      ? fiberPlan === null && resolvedAttachment?.type === "OVERLASH"
        ? inches(exactSide?.proposedHOA)
        : existingJobMessengerHoa(state, span, poleId, state.settings?.proposedOwner || "")
      : inches(proposal?.proposedHOA);
    if (hoa === null) return item;

    item.hoa = hoa;
    if (!messengerOnly) item.fiber = fiber;
    else if (messengerOnlyRow.strandWithOwnSize === true) item.strand = text(messengerOnlyRow.messengerSize);
    if (!messengerOnly && fiber === "MST") {
      const ports = Number(plannedFiber?.ports);
      if (ports === 8 || ports === 16) item.ports = ports;
    }
    if (isOverlash) {
      // Overlash reuses the selected owner's existing messenger and its
      // current on-pole HOA; it does not require a separately proposed HOA.
      item.overlash = true;
    }

    if (!isOverlash && proposal === exactSide) {
      const endDrop = inches(exactSide?.endDrop);
      const nextHoa = inches(exactSide?.proposedHOAChange);
      if (endDrop !== null && item.kind !== "B") item.endDrop = endDrop;
      if (nextHoa !== null) item.nextHoa = nextHoa;
    }
    return item;
  }

  function normalizedPhysicalPoleId(value) {
    return text(S()?.canonicalPoleIdentity?.(value) || value).toUpperCase();
  }

  function physicalSpanKey(span) {
    const bearing = Number.isFinite(Number(span?.bearing)) ? Number(span.bearing).toFixed(2) : "";
    const length = Number.isFinite(Number(span?.length)) ? String(Math.round(Number(span.length))) : "";
    return `${normalizedPhysicalPoleId(span?.to)}|${bearing}|${length}`;
  }

  function spanProposalScore(span) {
    return Number("hoa" in span) + Number("fiber" in span) +
      (Number("endDrop" in span) * 2) + (Number("nextHoa" in span) * 2) +
      Number(span.kind !== "O");
  }

  function mergeCompactSpans(existing, incoming) {
    if (!existing) return { ...incoming };
    if (existing.ug || incoming.ug) {
      const preferredGeometry = spanProposalScore(incoming) > spanProposalScore(existing) ? incoming : existing;
      const result = {
        to: preferredGeometry.to || existing.to || incoming.to,
        kind: preferredGeometry.kind || existing.kind || incoming.kind
      };
      if (Number.isFinite(Number(preferredGeometry.bearing))) result.bearing = Number(preferredGeometry.bearing);
      else if (Number.isFinite(Number(existing.bearing))) result.bearing = Number(existing.bearing);
      else if (Number.isFinite(Number(incoming.bearing))) result.bearing = Number(incoming.bearing);
      if (Number.isFinite(Number(preferredGeometry.length))) result.length = Number(preferredGeometry.length);
      else if (Number.isFinite(Number(existing.length))) result.length = Number(existing.length);
      else if (Number.isFinite(Number(incoming.length))) result.length = Number(incoming.length);
      result.ug = true;
      return result;
    }

    const preferred = spanProposalScore(incoming) > spanProposalScore(existing) ? incoming : existing;
    const secondary = preferred === incoming ? existing : incoming;
    const result = { ...preferred };
    ["bearing", "length", "hoa", "fiber", "strand", "ports", "endDrop", "nextHoa"].forEach(field => {
      if (!(field in result) && field in secondary) result[field] = secondary[field];
    });
    if (preferred.slack || secondary.slack) result.slack = true;
    if (result.kind === "O" && secondary.kind && secondary.kind !== "O") result.kind = secondary.kind;
    if (result.kind === "B") delete result.endDrop;
    return result;
  }

  function compactSpansForPole(state, poleId, fiberRows = fiberPlanRows(state)) {
    const primaryProposal = primaryProposalForPole(state, poleId);
    const byPhysicalSpan = new Map();

    Object.values(state?.spans || {})
      .filter(span => span.fromPole === poleId && hasSpanGeometry(span))
      .map(span => compactSpan(state, poleId, span, primaryProposal, fiberRows))
      .forEach(span => {
        const key = physicalSpanKey(span);
        byPhysicalSpan.set(key, mergeCompactSpans(byPhysicalSpan.get(key), span));
      });

    return Array.from(byPhysicalSpan.values())
      .sort((a, b) => `${a.kind}|${a.to}`.localeCompare(`${b.kind}|${b.to}`, undefined, { numeric: true }));
  }

  function movementInstructionKey(candidate) {
    return [
      candidate.owner.toLowerCase(),
      candidate.from,
      candidate.to,
      candidate.service ? "service" : "normal"
    ].join("|");
  }

  function movementCandidates(state, poleId) {
    const candidates = [];
    const byInstruction = new Map();

    Object.values(state?.spanComms || {}).forEach(row => {
      if (row.poleId !== poleId) return;
      const from = inches(row.existingHOA);
      const to = inches(row.otherHOA || row.existingHOAChange || (row.transferToNewPole ? row.existingHOA : ""));
      if (from === null || to === null) return;
      if (from === to && !row.transferToNewPole) return;

      const candidate = {
        owner: ownerForMove(row),
        from,
        to,
        service: Boolean(row.serviceDrop),
        // Service drops are never relocated with a down guy. Keep this
        // invariant at the movement-candidate boundary so both the MR text
        // and the compact payload stay consistent even when imported data
        // incorrectly carries a DG flag on a drop.
        dg: !row.serviceDrop && Boolean(row.downGuy),
        transfer: Boolean(row.transferToNewPole)
      };
      const key = movementInstructionKey(candidate);
      const existing = byInstruction.get(key);
      if (existing) {
        existing.dg = existing.dg || candidate.dg;
        existing.transfer = existing.transfer || candidate.transfer;
        return;
      }
      byInstruction.set(key, candidate);
      candidates.push(candidate);
    });

    return candidates;
  }

  function riserHeight(value) {
    const cleaned = text(value).replace(/[.;,]+$/, "").trim();
    return inches(cleaned);
  }

  function riserAngle(value) {
    const match = text(value).match(/-?\d+(?:\.\d+)?/);
    if (!match) return null;
    const angle = Number(match[0]);
    return Number.isFinite(angle) ? angle : null;
  }

  function powerRiserForPole(state, poleId) {
    const rows = findPole(state, poleId)?.metadata?.powerEquipment;
    return Array.isArray(rows)
      ? rows.find(row => String(row?.category || row?.type || "").toUpperCase().includes("RISER")) || null
      : null;
  }

  // Preserve actionable riser information already present in the generated
  // Make Ready instead of exporting only the human-readable sentence.
  function compactRiserForPole(state, poleId) {
    if (!state || blocksLocalActions(state, poleId)) return null;
    const mrText = (state.mr || [])
      .filter(item => item?.poleId === poleId)
      .map(item => text(item.text))
      .join("\n");
    if (!mrText) return null;

    const result = {};
    for (const rawLine of mrText.split(/\r?\n/)) {
      const line = rawLine.trim();
      if (!line) continue;

      const place = line.match(/^(?:pl|place)\s+(?:new\s+)?riser(?:\s+([nesw]{1,2}))?\s+at\s+hoa\s+(.+?)\.?$/i);
      if (place) {
        const hoa = riserHeight(place[2]);
        if (hoa !== null) {
          delete result.fromHoa;
          delete result.secureHoa;
          delete result.owner;
          delete result.angle;
          result.action = "place";
          result.hoa = hoa;
          if (place[1]) result.direction = place[1].toUpperCase();
        }
        continue;
      }

      const intecRaise = line.match(/^raise\s+(?:aps\s+)?riser\s+from\s+hoa\s+(.+?)\s+to\s+hoa\s+(.+?)\.?$/i);
      const metronetRaise = line.match(/^at\s+hoa\s+(.+?)\s+raise\s+power\s+riser\s+to\s+hoa\s+(.+?)(?:\s+due\s+to\s+clearances)?\.?$/i);
      const raise = intecRaise || metronetRaise;
      if (raise) {
        const fromHoa = riserHeight(raise[1]);
        const hoa = riserHeight(raise[2]);
        if (fromHoa !== null && hoa !== null) {
          delete result.direction;
          result.action = "raise";
          result.fromHoa = fromHoa;
          result.hoa = hoa;
          const powerRiser = powerRiserForPole(state, poleId);
          const owner = text(powerRiser?.owner);
          const angle = riserAngle(powerRiser?.orientation);
          if (owner) result.owner = owner;
          if (angle !== null) result.angle = angle;
        }
        continue;
      }

      // Secure drip-loop instructions do not change the placement model and
      // therefore are intentionally not represented in AutoProposed.
    }

    return result.action ? result : null;
  }

  function compactMoves(state, poleId) {
    return movementCandidates(state, poleId).map(candidate => {
      const item = { owner: candidate.owner, from: candidate.from, to: candidate.to };
      if (candidate.service) item.service = true;
      if (candidate.dg && !candidate.service) item.dg = true;
      return item;
    });
  }

  function isProposedFiberSpan(span) {
    const fiber = span?.fiber;
    const hasFiber = /^MST$/i.test(String(fiber || ""))
      || Number.isFinite(Number(fiber)) && Number(fiber) > 0;
    return Boolean(span
      && !span.ug
      && hasFiber
      && Number.isFinite(Number(span.hoa))
      && Number(span.hoa) > 0);
  }

  function hasProposedFiber(state = S()?.getState?.()) {
    if (!state) return false;
    const fiberRows = fiberPlanRows(state);
    return Object.keys(state.poles || {}).some(poleId =>
      compactSpansForPole(state, poleId, fiberRows).some(isProposedFiberSpan)
    );
  }

  function payloadHasProposedFiber(payload) {
    return (payload?.poles || []).some(pole => (pole.spans || []).some(isProposedFiberSpan));
  }

  const ANC_DIRECTIONS = new Set(["N", "NE", "E", "SE", "S", "SW", "W", "NW"]);

  function compactAnchor(distanceValue, directionValue) {
    const distance = inches(distanceValue);
    if (distance === null || distance <= 0) return null;
    const direction = text(directionValue).toUpperCase();
    return ANC_DIRECTIONS.has(direction) ? { distance, direction } : { distance };
  }

  // Extra ANCs carry their own DG HOA. A missing direction is left out, as for
  // the first ANC, so AutoProposed reports the row instead of losing it.
  function compactAdditionalAnchors(poleId, pole) {
    const effective = global.MRLogic?.getEffectiveAdditionalANCs;
    const rows = typeof effective === "function"
      ? effective(poleId)
      : (pole.metadata?.proposedANCs || []).map(row => ({
        distance: row.ancDistance,
        direction: row.ancDirection,
        dgHoa: row.dgHoa
      }));
    return rows.map(row => {
      const anc = compactAnchor(row.distance, row.direction);
      const dgHoa = inches(row.dgHoa);
      return anc && dgHoa !== null ? { ...anc, dgHoa } : anc;
    }).filter(Boolean);
  }

  function makeReadyAnchorForPole(state, poleId, pole) {
    const notes = [pole?.makeReadyNotes, ...(state?.makeReadyReferences || [])
      .filter(reference => reference.poleId === poleId)
      .map(reference => reference.makeReadyNotes)]
      .map(text)
      .filter(Boolean);
    const anchorPattern = /\banc(?:hor)?\s+(?:\d+(?:\.\d+)?\s*["″]\s+)?(\d+(?:\.\d+)?\s*(?:'|ft\b)(?:\s*\d+(?:\.\d+)?\s*(?:"|in\b))?)(?:\s+(NE|NW|SE|SW|N|E|S|W)\b)?/i;
    for (const note of notes) {
      const normalizedNote = note.replace(/[’‘´′]/g, "'").replace(/[“”″]/g, '"');
      const match = normalizedNote.match(anchorPattern);
      if (!match) continue;
      const distance = inches(match[1]);
      if (distance === null || distance <= 0) continue;
      return {
        distance,
        direction: String(match[2] || "").toUpperCase()
      };
    }
    return null;
  }

  function compactAnchorForPole(state, poleId) {
    if (blocksLocalActions(state, poleId)) return null;
    const pole = findPole(state, poleId);
    if (!pole) return null;

    const mrLogic = global.MRLogic;
    const enabled = typeof mrLogic?.isANCEnabled === "function"
      ? mrLogic.isANCEnabled(poleId)
      : pole.ancActive === true;
    if (!enabled) return null;

    // Export the resolved values used by Make Ready (including defaults), not
    // merely the raw form fields. An intentionally blank manual direction is
    // kept blank so AutoProposed can distinguish it from a chosen direction.
    const effectiveDistance = typeof mrLogic?.getEffectiveANCDistance === "function"
      ? mrLogic.getEffectiveANCDistance(poleId)
      : pole.ancDistance;
    const effectiveDirection = typeof mrLogic?.getEffectiveANCDirection === "function"
      ? mrLogic.getEffectiveANCDirection(poleId)
      : pole.ancDirection;
    const dgHoaValue = typeof mrLogic?.getEffectiveANCDGHOA === "function"
      ? mrLogic.getEffectiveANCDGHOA(poleId)
      : pole.dgHoa;

    const noteAnchor = makeReadyAnchorForPole(state, poleId, pole);
    const distanceValue = pole.ancDistanceManual === true
      ? effectiveDistance
      : noteAnchor?.distance ?? effectiveDistance;
    const directionValue = pole.ancDirectionManual === true
      ? effectiveDirection
      : noteAnchor?.direction || effectiveDirection;
    const dgHoa = inches(dgHoaValue);
    return {
      anc: compactAnchor(distanceValue, directionValue),
      dgHoa: dgHoa !== null ? dgHoa : null,
      additionalAncs: compactAdditionalAnchors(poleId, pole),
      dgTransfers: typeof mrLogic?.guyTransfersForPole === "function" ? mrLogic.guyTransfersForPole(pole) : []
    };
  }

  function buildCompactPayload(state = S()?.getState?.()) {
    if (!state) return { project: "INTEC", sizes: { messenger: null, fiber: {} }, owner: "", poles: [] };
    applyAttachmentDefaults(state);
    const fiberRows = fiberPlanRows(state);

    const poles = [];
    Object.keys(state.poles || {})
      .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
      .forEach(poleId => {
        const spans = compactSpansForPole(state, poleId, fiberRows);
        const moves = compactMoves(state, poleId);
        const terminalHoa = isPoleFullyUg(state, poleId)
          ? null
          : inches(state.poles[poleId]?.standaloneProposedHOA);
        const riser = compactRiserForPole(state, poleId);
        const anchor = compactAnchorForPole(state, poleId);
        const hasAnchor = Boolean(anchor?.anc) || anchor?.dgHoa !== null && anchor?.dgHoa !== undefined
          || Boolean(anchor?.additionalAncs?.length) || Boolean(anchor?.dgTransfers?.length);
        if (!spans.length && !moves.length && terminalHoa === null && !riser && !hasAnchor) return;

        const pole = { id: poleId };
        // When a one-span Make Ready attachment was promoted from
        // standaloneProposedHOA into its outgoing fiber span, do not export
        // the same height twice as a terminal attachment.
        const terminalAlreadyOnSpan = terminalHoa !== null
          && spans.some(span => span.hoa === terminalHoa && isProposedFiberSpan(span));
        if (terminalHoa !== null && !terminalAlreadyOnSpan) pole.terminalHoa = terminalHoa;
        if (spans.length) pole.spans = spans;
        if (moves.length) pole.moves = moves;
        if (riser) pole.riser = riser;
        if (anchor?.anc) pole.anc = anchor.anc;
        if (anchor?.dgHoa !== null && anchor?.dgHoa !== undefined) pole.dgHoa = anchor.dgHoa;
        if (anchor?.additionalAncs?.length) pole.additionalAncs = anchor.additionalAncs;
        if (anchor?.dgTransfers?.length) pole.dgTransfers = anchor.dgTransfers;
        poles.push(pole);
      });

    const usedFibers = new Set();
    poles.forEach(pole => (pole.spans || []).forEach(span => {
      if (!span.ug && (String(span.fiber).toUpperCase() === "MST" || Number.isFinite(Number(span.fiber)) && Number(span.fiber) > 0)) {
        usedFibers.add(String(span.fiber).toUpperCase() === "MST" ? "MST" : String(Number(span.fiber)));
      }
    }));

    const fiberSizes = {};
    usedFibers.forEach(fiberType => {
      const key = fiberType === "MST"
        ? Object.keys(state.settings?.fiberSizes || {}).find(name => /^MST(?:\s|$)/i.test(name)) || "MST"
        : configuredFiberKey(state, fiberType);
      fiberSizes[fiberType] = numericSize(state.settings?.fiberSizes?.[key]);
    });

    const strands = strandSizes(poles, fiberRows);

    return sanitizeBlockedLocalPayload({
      ...exportProjectContext(state),
      sizes: {
        messenger: numericSize(state.settings?.attachmentMessengerSize),
        fiber: fiberSizes,
        ...(Object.keys(strands).length ? { strand: strands } : {})
      },
      owner: text(state.settings?.proposedOwner || "Wecom") || "Wecom",
      poles
    }, state);
  }

  function validationErrors(payload, state = null) {
    const usedFibers = new Set();
    (payload?.poles || []).forEach(pole => (pole.spans || []).forEach(span => {
      if (!span.ug && (String(span.fiber).toUpperCase() === "MST" || Number.isFinite(Number(span.fiber)) && Number(span.fiber) > 0)) {
        usedFibers.add(String(span.fiber).toUpperCase() === "MST" ? "MST" : String(Number(span.fiber)));
      }
    }));
    const errors = [];
    const payloadProject = text(payload?.project).toUpperCase().replace(/\s+/g, "_");
    const allowFiberlessOverlash = payloadProject === "OLSSON_OPPD"
      && allowsOverlashExportWithoutProposedFiber(state);
    if (!payloadHasProposedFiber(payload) && !allowFiberlessOverlash) {
      errors.push("No proposed fiber to export");
    }
    if (usedFibers.size) {
      Array.from(usedFibers).sort((a, b) => a === "MST" ? 1 : b === "MST" ? -1 : Number(a) - Number(b)).forEach(fiberType => {
        if (numericSize(payload?.sizes?.fiber?.[fiberType]) === null) {
          errors.push(fiberType === "MST" ? "Missing MST Diameter" : `Missing ${fiberType}CT Fiber Size`);
        }
      });
    }
    const messengerOnlySpans = (payload?.poles || []).flatMap(pole => (pole.spans || []).map(span => ({ pole, span })))
      .filter(({ span }) => !span.ug && !("fiber" in span) && Number.isFinite(Number(span.hoa)) && Number(span.hoa) > 0);
    const hasMessengerOnlyProposal = messengerOnlySpans.some(({ span }) => !span.strand);
    Array.from(new Set(messengerOnlySpans.map(({ span }) => span.strand).filter(Boolean))).sort().forEach(strand => {
      if (numericSize(payload?.sizes?.strand?.[strand]) === null) errors.push(`Missing ${strand} Strand Diameter`);
    });
    if ((usedFibers.size || hasMessengerOnlyProposal) && numericSize(payload?.sizes?.messenger) === null) {
      errors.push("Missing Messenger Size");
    }
    if (state && typeof global.FiberTabRenderer?.buildRows === "function") {
      const fiberRows = fiberPlanRows(state);
      (fiberRows || []).filter(isMessengerOnlyPlan).forEach(row => {
        // These rows never export a local proposal, so they cannot miss one.
        const rowSpan = state.spans?.[row.spanId];
        if (row.externalTo || blocksLocalActions(state, row.poleId)
          || rowSpan && isUgSpan(state, rowSpan, row.poleId)) return;
        const assignment = text(row.installType).toUpperCase();
        if (!row.spanId) errors.push(`Select a physical span for the messenger-only attachment on ${row.poleId}`);
        else if (assignment !== "NEW") errors.push(`Messenger-only attachment on ${row.poleId} must be marked New`);
        else {
          const sourceSpan = state.spans?.[row.spanId];
          const hasMessengerOnlyOutput = sourceSpan && (payload?.poles || []).some(pole =>
            normalizedPhysicalPoleId(pole.id) === normalizedPhysicalPoleId(row.poleId)
            && (pole.spans || []).some(span => samePhysicalSpan(sourceSpan, {
              fromPole: pole.id,
              toPole: span.to,
              length: Number.isFinite(Number(span.length)) ? Number(span.length) / 12 : undefined,
              bearingDegrees: span.bearing
            }) && "hoa" in span && !("fiber" in span))
          );
          if (!hasMessengerOnlyOutput) {
            errors.push(`Enter a Proposed HOA for the messenger-only attachment on ${row.poleId}`);
          }
        }
      });
      (payload?.poles || []).forEach(pole => (pole.spans || []).forEach(span => {
        const messengerOnly = !span.ug && !("fiber" in span)
          && Number.isFinite(Number(span.hoa)) && Number(span.hoa) > 0;
        if (span.ug || (!isProposedFiberSpan(span) && !messengerOnly)) return;
        const sourceSpan = Object.values(state.spans || {}).find(candidate =>
          candidate.fromPole === pole.id
          && normalizedPhysicalPoleId(candidate.toPole) === normalizedPhysicalPoleId(span.to)
          && samePhysicalSpan(candidate, {
            fromPole: pole.id,
            toPole: span.to,
            length: Number.isFinite(Number(span.length)) ? Number(span.length) / 12 : undefined,
            bearingDegrees: span.bearing
          })
        );
        if (!sourceSpan) return;
        const plan = fiberPlanForSpan(state, sourceSpan, fiberRows);
        if (messengerOnly && plan?.messengerOnlyRows?.some(row => text(row.installType).toUpperCase() !== "NEW")) {
          errors.push(`Messenger-only attachment on ${pole.id} must be marked New`);
        } else if (!messengerOnly && plan?.rows.some(row => !isMessengerOnlyPlan(row) && !["NEW", "OVERLASH"].includes(text(row.installType).toUpperCase()))) {
          errors.push(`Select New or Overlash for the fiber on ${pole.id} to ${span.to}`);
        }
      }));
    }
    (payload?.poles || []).forEach(pole => {
      (pole.spans || []).forEach(span => {
        if (String(span.fiber).toUpperCase() === "MST" && ![8, 16].includes(Number(span.ports))) {
          errors.push(`Missing MST port count on ${pole.id} to ${span.to}`);
        }
      });
      const riser = pole?.riser;
      if (!riser) return;
      if (riser.action === "place" && !text(riser.direction)) {
        errors.push(`Missing Riser Direction on ${pole.id}`);
      }
      if (riser.action === "raise" && !text(riser.owner)) {
        errors.push(`Missing Riser Owner on ${pole.id}`);
      }
      if (riser.action === "raise" && !Number.isInteger(riser.fromHoa)) {
        errors.push(`Missing Existing Riser HOA on ${pole.id}`);
      }
    });
    return errors;
  }

  function safeJobFilePart(value) {
    const raw = text(value || "pole_job")
      .replace(/\.(?:json|xlsx?|xlsm|csv)$/i, "")
      .replace(/_(?:Pole_Calculator|AutoProposed|Debug)$/i, "")
      .replace(/^excel[_\-\s]*/i, "")
      .replace(/[_\-\s]*20\d{2}[-_]\d{2}[-_]\d{2}$/i, "")
      .trim();
    return (raw || "pole_job")
      .replace(/[<>:"/\\|?*\u0000-\u001F]+/g, "_")
      .replace(/\s+/g, "_");
  }

  function notify(message, type = "warning") {
    if (global.document) {
      const host = global.document.getElementById("toastHost");
      if (host) {
        const item = global.document.createElement("div");
        item.className = `toast ${type}`;
        item.textContent = message;
        host.appendChild(item);
        global.setTimeout?.(() => item.remove(), 4200);
        return;
      }
    }
    global.alert?.(message);
  }

  function exportCompactProposedJson() {
    const currentState = S()?.getState?.();
    if (!isExportProjectSupported(currentState)) {
      notify("AutoProposed export is currently available for INTEC and Olsson OPPD only.", "warning");
      return false;
    }
    global.Calculations?.recalculateAll?.();
    const state = S()?.getState?.();
    const payload = buildCompactPayload(state);
    const errors = validationErrors(payload, state);
    if (errors.length) {
      errors.forEach(error => notify(error, "warning"));
      return false;
    }
    const jobName = safeJobFilePart(state?.jobName || state?.importedFileName || "pole_job");
    const filename = `${jobName}_AutoProposed.json`;
    const direct = global.ProjectExport?.downloadJobJson?.(filename, payload) === true;
    if (!direct) global.ProjectExport?.downloadJson?.(filename, payload);
    const omitted = omittedFiberRoutes(payload, state);
    if (omitted.length) {
      notify(`Exported without ${omitted.length} fiber route${omitted.length === 1 ? "" : "s"}: ${omitted.join(", ")}. Check their Proposed height or, for Overlash, the existing cable.`, "warning");
    }
    return true;
  }

  function movementMrLine(candidate, state = null) {
    if (candidate.transfer) return "";
    const from = H()?.formatHeight?.(candidate.from) || String(candidate.from);
    const to = H()?.formatHeight?.(candidate.to) || String(candidate.to);
    if (candidate.service && profileName(state) !== "OLSSON_OPPD") {
      return `Relocate ${candidate.owner} drop at HOA ${from} to HOA ${to}.`;
    }
    const dg = candidate.dg ? " with DG" : "";
    const verb = candidate.to > candidate.from ? "raise" : "lower";
    return `At HOA ${from} ${verb} ${candidate.owner} to HOA ${to}${dg}.`;
  }

  function applyMrCase(value, state) {
    return text(state?.settings?.mrCase).toUpperCase() === "UPPER" ? value.toUpperCase() : value;
  }

  function normalizeMrLine(value) {
    return text(value)
      .replace(/[’‘]/g, "'")
      .replace(/[“”]/g, '"')
      .replace(/(\d+)'(\d+)(?:")?(?=\s|[.,]|$)/g, '$1\'$2"')
      .replace(/\s+/g, " ")
      .trim()
      .toLowerCase();
  }

  function generatedMovementLineKeys(state, poleId) {
    return new Set(
      movementCandidates(state, poleId)
        .map(candidate => movementMrLine(candidate, state))
        .map(normalizeMrLine)
        .filter(Boolean)
    );
  }

  function sanitizeBlockedLocalMr(state, poleId) {
    if (!state || !Array.isArray(state.mr) || !blocksLocalActions(state, poleId)) {
      return state?.mr?.filter(item => item.poleId === poleId) || [];
    }

    const generatedMovementLines = generatedMovementLineKeys(state, poleId);
    state.mr = state.mr.reduce((items, item) => {
      if (item?.poleId !== poleId) {
        items.push(item);
        return items;
      }

      const remainingLines = text(item.text)
        .split(/\r?\n/)
        .map(line => line.trim())
        .filter(Boolean)
        .filter(line => !generatedMovementLines.has(normalizeMrLine(line)));

      if (remainingLines.length) items.push({ ...item, text: remainingLines.join("\n") });
      return items;
    }, []);

    return state.mr.filter(item => item.poleId === poleId);
  }

  function augmentPoleMakeReady(poleId) {
    const state = S()?.getState?.();
    if (!state) return [];
    const generated = movementCandidates(state, poleId)
      .map(candidate => movementMrLine(candidate, state))
      .filter(Boolean)
      .map(line => applyMrCase(line, state));
    if (!generated.length) return state.mr?.filter(item => item.poleId === poleId) || [];

    state.mr = Array.isArray(state.mr) ? state.mr : [];
    let item = state.mr.find(row => row.poleId === poleId);
    if (!item) {
      item = { poleId, spanId: "", owner: "MR", text: "", imported: false };
      state.mr.push(item);
    }
    const lines = text(item.text).split(/\n+/).map(line => line.trim()).filter(Boolean);
    const seen = new Set(lines.map(normalizeMrLine));
    generated.forEach(line => {
      const key = normalizeMrLine(line);
      if (seen.has(key)) return;
      const withoutDg = key.replace(/ with dg\.$/, ".");
      const baseIndex = lines.findIndex(existing => normalizeMrLine(existing) === withoutDg);
      if (baseIndex >= 0 && withoutDg !== key) {
        seen.delete(normalizeMrLine(lines[baseIndex]));
        lines[baseIndex] = line;
        seen.add(key);
        return;
      }
      seen.add(key);
      lines.push(line);
    });
    item.text = lines.join("\n");
    return state.mr.filter(row => row.poleId === poleId);
  }

  function patchMrLogic() {
    const logic = global.MRLogic;
    if (!logic || logic.__compactAutoProposedPatched || typeof logic.generateMRForPole !== "function") return;
    const originalGenerateMRForPole = logic.generateMRForPole.bind(logic);
    logic.generateMRForPole = function (poleId) {
      originalGenerateMRForPole(poleId);
      augmentPoleMakeReady(poleId);
      return sanitizeBlockedLocalMr(S()?.getState?.(), poleId);
    };
    logic.generateAllMR = function () {
      const state = S()?.getState?.();
      if (!state) return [];
      state.mr = [];
      Object.keys(state.poles || {}).forEach(poleId => logic.generateMRForPole(poleId));
      return state.mr;
    };
    logic.__compactAutoProposedPatched = true;
  }

  function markSaveDirty() {
    if (!global.document) return;
    const button = global.document.getElementById("saveLocalBtn");
    if (button && !/\*$/.test(button.textContent || "")) button.textContent = `${text(button.textContent) || "Save"} *`;
  }

  function updateInjectedSetting(input) {
    const state = S()?.getState?.();
    if (!state) return;
    state.settings = state.settings || {};
    if (input.dataset.field === "attachmentMessengerSize") {
      state.settings.attachmentMessengerSize = text(input.value);
    } else if (input.dataset.field === "fiberSize" && input.dataset.fiber) {
      state.settings.fiberSizes = state.settings.fiberSizes && typeof state.settings.fiberSizes === "object" ? state.settings.fiberSizes : {};
      state.settings.fiberSizes[input.dataset.fiber] = text(input.value);
    }
    markSaveDirty();
  }

  function createFiberSection(state, fibers) {
    const section = global.document.createElement("div");
    section.className = "settings-section settings-section-fiber";
    section.dataset.compactFiberSection = "true";
    section.innerHTML = `<h3>Fiber</h3><div class="settings-grid fiber-grid">
      <label class="clearance-row"><span>Messenger Size</span><input class="input" data-scope="attachmentSettings" data-field="attachmentMessengerSize" value="${escapeHtml(state.settings?.attachmentMessengerSize || "")}" /></label>
      ${fibers.map(item => {
        const key = configuredFiberKey(state, item.count);
        return `<label class="clearance-row"><span>${escapeHtml(item.name)} Size</span><input class="input" data-scope="attachmentSettings" data-field="fiberSize" data-fiber="${escapeHtml(key)}" value="${escapeHtml(state.settings?.fiberSizes?.[key] || "")}" /></label>`;
      }).join("")}
    </div>`;
    section.querySelectorAll("input[data-scope='attachmentSettings']").forEach(input => {
      input.addEventListener("input", () => updateInjectedSetting(input));
      input.addEventListener("change", () => updateInjectedSetting(input));
    });
    return section;
  }

  let syncingUi = false;
  function syncFiberSettingsUi() {
    if (syncingUi || !global.document || !S()?.getState) return;
    syncingUi = true;
    try {
      const state = S().getState();
      const changed = applyAttachmentDefaults(state);
      if (changed) markSaveDirty();
      const container = global.document.getElementById("clearanceSettings");
      if (!container) return;
      // Fiber configuration now lives in its own view. Keep attachment
      // defaults applied for export compatibility, but do not recreate the
      // old duplicate controls inside Calculation Values.
      if (global.document.querySelector('[data-view-tab="fiber"]')) {
        container.querySelectorAll(".settings-section-fiber").forEach(section => section.remove());
        return;
      }
      const fibers = fiberEntries(state);
      const supported = SUPPORTED_PROFILES.has(profileName(state));
      let section = container.querySelector(".settings-section-fiber");
      if (!supported || !fibers.length) {
        if (section?.dataset.compactFiberSection === "true") section.remove();
        return;
      }
      if (!section) {
        section = createFiberSection(state, fibers);
        container.appendChild(section);
      }
      const messenger = section.querySelector('[data-field="attachmentMessengerSize"]');
      if (messenger && global.document.activeElement !== messenger) messenger.value = state.settings?.attachmentMessengerSize || "";
      fibers.forEach(item => {
        const key = configuredFiberKey(state, item.count);
        const input = Array.from(section.querySelectorAll('[data-field="fiberSize"]'))
          .find(row => fiberCount(row.dataset.fiber) === item.count);
        if (input && global.document.activeElement !== input) input.value = state.settings?.fiberSizes?.[key] || "";
      });
    } finally {
      syncingUi = false;
    }
  }

  function patchStore() {
    const store = S();
    if (!store || store.__compactAutoProposedPatched) return;
    if (typeof store.setState === "function") {
      const originalSetState = store.setState.bind(store);
      store.setState = function (nextState) {
        const result = originalSetState(nextState);
        applyAttachmentDefaults(store.getState?.());
        return result;
      };
    }
    if (typeof store.updateSetting === "function") {
      const originalUpdateSetting = store.updateSetting.bind(store);
      store.updateSetting = function (field, value) {
        const result = originalUpdateSetting(field, value);
        if (field === "projectProfile" || field === "proposedOwner") applyAttachmentDefaults(store.getState?.());
        return result;
      };
    }
    store.__compactAutoProposedPatched = true;
  }

  function installUiSync() {
    if (!global.document) return;
    const start = () => {
      syncFiberSettingsUi();
      const container = global.document.getElementById("clearanceSettings");
      if (container && global.MutationObserver) {
        const observer = new global.MutationObserver(() => {
          if (global.queueMicrotask) global.queueMicrotask(syncFiberSettingsUi);
          else global.setTimeout?.(syncFiberSettingsUi, 0);
        });
        observer.observe(container, { childList: true, subtree: true });
      }
      global.document.addEventListener("input", event => {
        if (event.target?.dataset?.scope === "attachmentSettings") markSaveDirty();
      });
      global.document.addEventListener("change", event => {
        if (["projectProfile", "proposedOwner"].includes(event.target?.dataset?.field) || event.target?.dataset?.scope === "attachmentSettings") {
          global.setTimeout?.(syncFiberSettingsUi, 0);
        }
      });
    };
    if (global.document.readyState === "loading") global.document.addEventListener("DOMContentLoaded", start);
    else start();
  }

  patchStore();
  patchMrLogic();
  applyAttachmentDefaults();
  if (global.ProjectExport) global.ProjectExport.exportProposedJson = exportCompactProposedJson;
  installUiSync();

  global.CompactAutoProposed = {
    applyAttachmentDefaults,
    detectedReferenceFiberCounts,
    fiberEntries,
    buildCompactPayload,
    hasProposedFiber,
    hasOverlashFiberPlan,
    isExportProjectSupported,
    allowsOverlashExportWithoutProposedFiber,
    payloadHasProposedFiber,
    validationErrors,
    omittedFiberRoutes,
    compactMoves,
    compactSpansForPole,
    movementCandidates,
    compactRiserForPole,
    augmentPoleMakeReady,
    exportCompactProposedJson,
    isPoleFullyUg,
    isPolePco,
    blocksLocalActions,
    sanitizeBlockedLocalPayload,
    sanitizeBlockedLocalMr,
    sanitizeFullyUgPayload: sanitizeBlockedLocalPayload,
    isUgSpan,
    spanKind,
    spanLengthInches,
    directionFromPole,
    directionTokensForReference
  };
})(window);
