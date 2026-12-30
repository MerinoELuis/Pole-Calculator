(function (global) {
  "use strict";

  function text(value) {
    return String(value ?? "").trim();
  }

  function comparePoleIds(left, right) {
    return text(left).localeCompare(text(right), undefined, { numeric: true, sensitivity: "base" })
      || text(left).localeCompare(text(right));
  }

  function fiberToken(row) {
    const value = text(row?.fiberType);
    if (value === "MST") return "MST";
    if (value === "Messenger only") return "MESSENGER_ONLY";
    const count = value.match(/^(\d+)CT Fiber$/i)?.[1];
    return count && Number(count) > 0 ? Number(count) : null;
  }

  // Overlash adds only fiber; a messenger belongs to New routes.
  function isOverlashRow(row) {
    return text(row?.installType).toUpperCase() === "OVERLASH";
  }

  function messengerSizeForPole(state, poleId, rows) {
    if (rows.length && rows.every(isOverlashRow)) return "";
    // The pole's messenger is the one its New fiber uses. A strand without fiber
    // names the pole only when there is no New fiber.
    const own = rows.filter(row => text(row?.poleId) === poleId && !isOverlashRow(row));
    return text((own.find(row => fiberToken(row) !== "MESSENGER_ONLY") || own[0])?.messengerSize
      || state?.poles?.[poleId]?.metadata?.fiberAssignment?.messengerSize);
  }

  function numericSize(value) {
    const size = Number(text(value));
    return Number.isFinite(size) && size > 0 ? size : null;
  }

  const DEFAULT_MESSENGER_DIAMETERS = Object.freeze({
    "6M": 0.242,
    "6.6M": 0.25,
    "10M": 0.306,
    "12.5M": 0.343,
    "20M": 0.444,
    "25M": 0.519
  });

  function messengerDiameter(state, messengerSize) {
    return numericSize(state?.settings?.fiberPlanDefaults?.messengerDiameters?.[messengerSize]
      || (messengerSize === "6.6M" ? state?.settings?.attachmentMessengerSize : "")
      || DEFAULT_MESSENGER_DIAMETERS[messengerSize]);
  }

  function fiberDiameter(state, fiberType) {
    const sizes = state?.settings?.fiberSizes || {};
    if (fiberType === "MST") {
      const key = Object.keys(sizes).find(name => /^MST(?:\s|$)/i.test(name)) || "MST";
      return numericSize(sizes[key]);
    }
    const count = String(fiberType).match(/^(\d+)CT Fiber$/i)?.[1];
    const key = Object.keys(sizes).find(name => Number(String(name).match(/\b(\d+)\s*CT\b/i)?.[1] || 0) === Number(count))
      || `${Number(count)}CT Fiber`;
    return numericSize(sizes[key]);
  }

  // The attachment text names MST without its port count; the count stays in
  // each route's assignment.
  function attachmentSizeForPole(state, poleId, messengerSize, rows) {
    const messengerPrefix = text(messengerSize) ? `${text(messengerSize)} ` : "";
    const kindOrder = { F: 0, B: 1, O: 2 };
    const directionOrder = ["N", "S", "W", "E", "NW", "NE", "SW", "SE"];
    const routeKind = row => {
      const span = state?.spans?.[row.spanId];
      if (row.externalTo || !span) return "O";
      return spanKindAtPole(state.spans[span.sourceSpanId] || span, poleId);
    };
    const routeRows = rows.filter(row => text(row?.poleId) === poleId).slice().sort((left, right) => {
      const kindDifference = kindOrder[routeKind(left)] - kindOrder[routeKind(right)];
      if (kindDifference) return kindDifference;
      const leftIndex = Number(state?.spans?.[left?.spanId]?.spanIndex);
      const rightIndex = Number(state?.spans?.[right?.spanId]?.spanIndex);
      if (Number.isFinite(leftIndex) && Number.isFinite(rightIndex) && leftIndex !== rightIndex) return leftIndex - rightIndex;
      const leftDirection = text(left?.spanDirection || left?.direction).toUpperCase();
      const rightDirection = text(right?.spanDirection || right?.direction).toUpperCase();
      return directionOrder.indexOf(leftDirection) - directionOrder.indexOf(rightDirection);
    });
    const components = new Map();
    routeRows.forEach(row => {
      const fiber = fiberToken(row);
      if (fiber === null) return;
      const overlash = isOverlashRow(row);
      const strandSize = fiber === "MESSENGER_ONLY" ? text(row?.messengerSize) || text(messengerSize) : "";
      const key = `${fiber}|${overlash ? "OVERLASH" : "NEW"}|${strandSize}`;
      if (!components.has(key)) components.set(key, { fiber, overlash, strandSize, directions: [] });
      const direction = text(row?.spanDirection || row?.direction).toUpperCase();
      if (/^(N|NE|E|SE|S|SW|W|NW)$/.test(direction) && !components.get(key).directions.includes(direction)) {
        components.get(key).directions.push(direction);
      }
    });
    return Array.from(components.values()).map(component => {
      const fiberLabel = typeof component.fiber === "number" ? `${component.fiber}CT Fiber`
        : component.fiber === "MST" ? "MST" : "";
      const directionLabel = component.directions.length ? ` (${component.directions.join("/")})` : "";
      return fiberLabel ? `${component.overlash ? "" : messengerPrefix}${fiberLabel}${directionLabel}` : `${component.strandSize}${directionLabel}`.trim();
    }).join(" / ");
  }

  function spanKind(span) {
    const relation = text(span?.spanRelation || span?.type || span?.rawType).toLowerCase();
    if (/fore\s*span|forespan/.test(relation)) return "F";
    if (/back\s*span|backspan/.test(relation)) return "B";
    return "O";
  }

  function assignmentForRow(state, row) {
    const span = row?.spanId ? state?.spans?.[row.spanId] : null;
    const spanEnd = span ? text(span.fromPole) === text(row.poleId) ? text(span.toPole) : text(span.fromPole) : "";
    // A span that ends at an Unknown point keeps the destination of the plan.
    const outside = text(row?.externalTo) || (/^unknown(?:-|\b)/i.test(spanEnd) ? text(row?.plannedTo) : "");
    const to = outside || spanEnd;
    const direction = text(row?.spanDirection || row?.direction).toUpperCase();
    const fiber = fiberToken(row);
    const assignment = { to, direction, kind: row?.externalTo ? "O" : spanKind(span), fiber };
    if (fiber === "MST") assignment.ports = Number(row?.mstPorts) || null;
    if (outside) assignment.external = true;
    return assignment;
  }

  function poleInstallType(rows) {
    const values = rows.map(row => text(row?.installType).toUpperCase());
    if (values.some(value => value === "OVERLASH")) return "OVERLASH";
    return values.length && values.every(value => value === "NEW") ? "NEW" : "";
  }

  function spanKindAtPole(span, poleId) {
    const kind = spanKind(span);
    if (!span || text(span.fromPole) === poleId) return kind;
    return { F: "B", B: "F" }[kind] || kind;
  }

  function heightInches(value) {
    const parsed = global.HeightUtils?.parseHeight?.(value);
    return Number.isFinite(parsed) && parsed > 0 ? parsed : null;
  }

  // IKE stores one attachment per pole. The Fore Span supplies its height and
  // Midspan; each value falls back separately to another aerial span. The
  // Midspan is the displayed result (finalMidspan), as in Excel Review.
  function proposedForPole(state, poleId, installType = "", { review = false, reviewHoa = null, reviewSpanIds = null } = {}) {
    const pole = state?.poles?.[poleId];
    if (pole?.pcoActive || pole?.ugActive || ["PCO", "UG"].includes(pole?.poleResolution)) return {};
    const kindOrder = { F: 0, O: 1, B: 2 };
    const candidates = review && state === global.AppStore?.getState?.() && global.AppStore.getSpanSidesForPole
      ? global.AppStore.getSpanSidesForPole(poleId)
      : Object.values(state?.spanSides || {}).filter(side => text(side?.poleId) === poleId);
    const sides = candidates
      .filter(side => !reviewSpanIds || reviewSpanIds.has(side.spanId))
      .filter(side => reviewHoa === null || heightInches(side.proposedHOA) === reviewHoa)
      .map(side => {
        const own = state?.spans?.[side.spanId];
        const span = own?.sourceSpanId ? state?.spans?.[own.sourceSpanId] || own : own;
        const index = Number(span?.spanIndex);
        return {
          side,
          span,
          additional: Number(Boolean(side.isAdditionalProposed)),
          kind: kindOrder[spanKindAtPole(span, poleId)],
          index: Number.isFinite(index) ? index : Number.MAX_SAFE_INTEGER
        };
      })
      .filter(item => item.span && item.span.ugActive !== true)
      .sort((left, right) => left.kind - right.kind || left.additional - right.additional || left.index - right.index);
    const first = read => sides.map(item => read(item.side)).find(value => value !== null) ?? null;
    const hoa = first(side => heightInches(side.proposedHOA))
      ?? heightInches(state?.poles?.[poleId]?.standaloneProposedHOA);
    // The Midspan of an existing cable is not a Proposed: skip sides without a
    // Proposed, and sides calculated as Overlash on a pole that is only New.
    const borrowed = side => heightInches(side.proposedHOA) === null
      || installType === "NEW" && global.Calculations?.isOverlashSide?.(side) === true;
    const midspan = first(side => borrowed(side) ? null
      : heightInches(side.finalMidspan) ?? heightInches(side.msProposed)
        ?? (review && global.Calculations?.isOverlashSide?.(side)
          ? heightInches(global.Calculations.overlashMidspanForReview(side)) : null));
    return { ...(hoa === null ? {} : { hoa }), ...(midspan === null ? {} : { midspan }) };
  }

  function inspect(state = global.AppStore?.getState?.()) {
    const rows = global.FiberTabRenderer?.buildRows?.(state || {}, { collectionOnly: true }) || [];
    const collectionIds = global.FiberTabRenderer?.collectionJobPoleIds?.(state || {}) || [];
    const mrByPole = new Map();
    (state?.mr || []).forEach(item => {
      const id = text(item?.poleId);
      if (id && !mrByPole.has(id)) mrByPole.set(id, String(item?.text ?? ""));
    });
    const makeReady = collectionIds.map(id => ({ id, text: mrByPole.get(id) || "" }));
    const grouped = new Map();
    rows.forEach(row => {
      const id = text(row?.poleId);
      if (!id) return;
      if (!grouped.has(id)) grouped.set(id, []);
      grouped.get(id).push(row);
    });

    const poles = Array.from(grouped.entries()).map(([id, poleRows]) => {
      const assignments = poleRows.map(row => assignmentForRow(state || {}, row));
      const messengerSize = messengerSizeForPole(state || {}, id, poleRows);
      return {
        id,
        messengerSize,
        attachmentSize: attachmentSizeForPole(state || {}, id, messengerSize, poleRows),
        installType: poleInstallType(poleRows),
        ...proposedForPole(state || {}, id, poleInstallType(poleRows)),
        assignments
      };
    }).sort((left, right) => comparePoleIds(left.id, right.id));

    const usedMessengerSizes = new Set([
      ...poles.map(pole => pole.messengerSize),
      ...rows.filter(row => fiberToken(row) === "MESSENGER_ONLY").map(row => text(row.messengerSize))
    ].filter(Boolean));
    const usedFiberTypes = new Set(rows.map(row => {
      const token = fiberToken(row);
      if (typeof token === "number") return `${token}CT Fiber`;
      return token === "MST" ? "MST" : null;
    }).filter(Boolean));
    const sizes = {
      messenger: Object.fromEntries(Array.from(usedMessengerSizes).map(size => [size, messengerDiameter(state || {}, size)])),
      fiber: Object.fromEntries(Array.from(usedFiberTypes).map(type => [type, fiberDiameter(state || {}, type)]))
    };

    let reason = "";
    if (String(state?.settings?.projectProfile || "").toUpperCase() !== "INTEC") {
      reason = "Export MR is available only for INTEC.";
    } else if (!poles.length) {
      reason = "Assign at least one fiber before exporting MR.";
    } else {
      const invalidRows = rows.filter(row => {
        const assignment = assignmentForRow(state || {}, row);
        return !assignment.to
          || !/^(N|NE|E|SE|S|SW|W|NW)$/.test(assignment.direction)
          || assignment.fiber === null
          || !["NEW", "OVERLASH"].includes(text(row?.installType).toUpperCase())
          || row?.conflict === true
          || text(row?.installType).toUpperCase() === "NEW"
            && text(row?.fiberType) !== "Messenger only"
            && global.FiberTabRenderer?.isNewMessengerAllowed?.(row?.messengerSize) !== true
          || assignment.fiber === "MST" && ![8, 16].includes(assignment.ports)
          || assignment.fiber === "MESSENGER_ONLY" && text(row?.installType).toUpperCase() !== "NEW";
      });
      const missingMessengerPoles = poles.filter(pole => {
        const poleRows = rows.filter(row => text(row?.poleId) === pole.id);
        const needsMessenger = poleRows.some(row => text(row?.installType).toUpperCase() === "NEW"
          && text(row?.fiberType) !== "Messenger only");
        return needsMessenger && (!pole.messengerSize || sizes.messenger[pole.messengerSize] === null);
      }).map(pole => pole.id);
      const missingFiberSizes = Object.entries(sizes.fiber).filter(([, size]) => size === null).map(([type]) => type);
      if (missingMessengerPoles.length || missingFiberSizes.length) {
        const requirements = [];
        if (missingMessengerPoles.length) requirements.push(`messenger size/diameter for ${missingMessengerPoles.join(", ")}`);
        if (missingFiberSizes.length) requirements.push(`diameter for ${missingFiberSizes.join(", ")}`);
        reason = `Complete ${requirements.join(" and ")}.`;
      }
      if (invalidRows.length) {
        const poleIds = Array.from(new Set(invalidRows.map(row => text(row.poleId))));
        reason = `${reason ? `${reason} ` : ""}Complete fiber, destination, direction and install details for: ${poleIds.join(", ")}.`;
      }
    }

    const payload = {
      format: "AutoMR",
      version: 3,
      project: "INTEC",
      job: text(state?.jobName),
      owner: text(state?.settings?.proposedOwner || "Wecom") || "Wecom",
      sizes,
      makeReady,
      poles: poles.map(pole => ({
        id: pole.id,
        messengerSize: pole.messengerSize,
        attachmentSize: pole.attachmentSize,
        installType: pole.installType,
        ...("hoa" in pole ? { hoa: pole.hoa } : {}),
        ...("midspan" in pole ? { midspan: pole.midspan } : {}),
        assignments: pole.assignments
      }))
    };
    // Match the AsisMR v3 reader without changing the external payload.
    const byId = new Map(payload.poles.map(pole => [pole.id, pole]));
    const incomplete = [];
    for (const note of makeReady) {
      const pole = byId.get(note.id);
      const missing = [];
      if (!text(pole?.attachmentSize)) missing.push("Attachment Size");
      if (!["NEW", "OVERLASH"].includes(pole?.installType)) missing.push("Attachment Type");
      if (!text(note.text)) missing.push("Make Ready Notes");
      if (missing.length) incomplete.push({ id: note.id, missing });
    }
    const readiness = { ready: makeReady.length - incomplete.length, total: makeReady.length, incomplete };
    return { canExport: !reason, reason, payload, poles, readiness };
  }

  function exportAutoMRJson(state = global.AppStore?.getState?.()) {
    const result = inspect(state || {});
    if (!result.canExport) return { ...result, ok: false };
    if (typeof global.ProjectExport?.downloadJson !== "function") {
      return { ...result, canExport: false, ok: false, reason: "JSON download is not available." };
    }
    const filePart = global.AppPersistence?.safeJobFilePart?.(state?.jobName || state?.importedFileName || "pole_job") || "pole_job";
    const filename = `${filePart}_AutoMR.json`;
    const direct = global.ProjectExport.downloadJobJson?.(filename, result.payload) === true;
    if (!direct) global.ProjectExport.downloadJson(filename, result.payload);
    return { ...result, ok: true, filename, folderSavePending: direct };
  }

  global.AutoMRExport = Object.freeze({ assignmentForRow, attachmentSizeForPole, exportAutoMRJson, inspect, poleInstallType, proposedForPole });
})(window);
