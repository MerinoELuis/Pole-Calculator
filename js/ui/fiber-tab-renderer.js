(function (global) {
  "use strict";

  const FIBER_TYPES = ["24CT Fiber", "48CT Fiber", "72CT Fiber", "96CT Fiber", "144CT Fiber", "MST"];
  const MESSENGER_ONLY = "Messenger only";
  const MESSENGER_SIZES = ["6.6M", "6M", "10M"];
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
    const match = text(value).match(/\b(6\.6|6|10)\s*M\b/i);
    return match ? `${match[1]}M` : "";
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

  function connectedPhysicalSpans(state, poleId) {
    const grouped = new Map();
    Object.values(state?.spans || {}).forEach(span => {
      if (span?.fromPole !== poleId && span?.toPole !== poleId) return;
      if (span?.ugActive === true || isBlockedPole(state, span?.fromPole) || isBlockedPole(state, span?.toPole)) return;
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

  function isBlockedPole(state, poleId) {
    const id = text(poleId);
    if (!id) return false;
    const poles = state?.poles || {};
    const pole = poles[id] || Object.values(poles).find(candidate =>
      text(candidate?.poleId).toLocaleLowerCase() === id.toLocaleLowerCase());
    if (!pole) return false;
    const resolution = text(global.PoleResolution?.forPole?.(pole) || pole.poleResolution).toUpperCase();
    if (resolution) return resolution === "UG" || resolution === "PCO";
    return pole.ugActive === true || pole.pcoActive === true;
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
    const used = new Set(buildRows(state, { collectionOnly: true }).map(row => normalizedMessengerSize(row.messengerSize)).filter(Boolean));
    return MESSENGER_SIZES.filter(value => used.has(value));
  }

  function assignablePhysicalSpans(state, poleId) {
    return connectedPhysicalSpans(state, poleId).filter(span =>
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

  function isFiberType(value) {
    const fiberType = text(value);
    return fiberType === "MST" || /^\d+\s*CT Fiber$/i.test(fiberType);
  }

  function isFiberRowAssigned(row) {
    return isFiberType(row?.fiberType)
      && Boolean(text(row?.poleId))
      && Boolean(text(row?.spanId));
  }

  function buildRows(state, options = {}) {
    const collectionOnly = options.collectionOnly === true;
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
          : [{ direction: "", span: spans.length === 1 ? spans[0] : null, matchIndex: 0 }];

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
          const selectedSpan = spans.find(span => text(span.spanId) === selectedSpanId) || null;
          const externalTo = text(override.externalTo);
          rows.push({
            id,
            poleId,
            makeReadyId: text(reference.makeReadyId),
            sourceKey,
            sourceLabel: component.raw,
            componentIndex,
            sourceInstallType: text(reference.attachmentType),
            messengerSize,
            direction: slot.direction,
            fiberType,
            // Fiber size is configured once per fiber type and exported in
            // sizes.fiber. Do not keep a per-span diameter override.
            diameter: messengerOnly
              ? text(state?.settings?.attachmentMessengerSize)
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
              : selectedSpan ? directionAtPole(selectedSpan, poleId) : "",
            externalTo,
            spans
          });
        });
      });
    });
    assignments.filter(row => row?.manual === true && row.id).forEach(assignment => {
      const poleId = text(assignment.poleId);
      if (!poleId || (collectionOnly && !isCollectionPole(state, poleId)) || isBlockedPole(state, poleId)) return;
      const spans = assignablePhysicalSpans(state, poleId);
      const selectedSpanId = text(assignment.spanId);
      const externalTo = text(assignment.externalTo);
      const selectedSpan = externalTo ? null : spans.find(span => text(span.spanId) === selectedSpanId) || null;
      const assignmentType = text(assignment.fiberType);
      const fiberType = assignmentType === MESSENGER_ONLY || isFiberType(assignmentType)
        ? assignmentType
        : FIBER_TYPES[0];
      const messengerOnly = fiberType === MESSENGER_ONLY;
      const sizeKey = messengerOnly ? "" : sizeSettingKey(state?.settings, fiberType);
      rows.push({
        id: text(assignment.id),
        poleId,
        sourceKey: "manual",
        sourceLabel: externalTo ? `External destination ${externalTo}` : "Manual assignment",
        componentIndex: Number.MAX_SAFE_INTEGER,
        sourceInstallType: "",
        messengerSize: poleMessengerSize(state, poleId),
        direction: "",
        fiberType,
        diameter: messengerOnly
          ? text(state?.settings?.attachmentMessengerSize)
          : text(state?.settings?.fiberSizes?.[sizeKey]),
        mstPorts: Object.prototype.hasOwnProperty.call(assignment, "mstPorts")
          ? text(assignment.mstPorts)
          : text(state?.settings?.fiberPlanDefaults?.mstPorts),
        installType: installType(assignment.installType) || defaultInstallType(state, fiberType),
        spanId: selectedSpan ? selectedSpanId : "",
        spanDirection: externalTo
          ? normalizedDirection(assignment.direction)
          : selectedSpan ? directionAtPole(selectedSpan, poleId) : normalizedDirection(assignment.direction),
        externalTo,
        spans,
        manual: true
      });
    });
    return rows.sort((left, right) => {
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
      diameters: {}
    };
    const selectedPoleIds = new Set();
    let selectionAnchor = "";
    let manualRowSequence = 0;
    let lastStateRef = null;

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
      if (!messengerSize) {
        toast?.("Select a messenger size first.", "warning");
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
        if (pole && messengerSize && poleMessengerSize(state, poleId) !== messengerSize) {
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
              installType: Object.prototype.hasOwnProperty.call(existing, "installType")
                ? existing.installType
                : (pendingRow.installType || routeInstallType)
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

    function applyGlobalDiameters() {
      const entries = Object.entries(draft.diameters);
      if (!entries.length) {
        toast?.("Change at least one diameter before applying.", "warning");
        return;
      }
      recordUndoSnapshot();
      entries.forEach(([field, value]) => saveDefault({ dataset: { fiberDefault: field }, value }));
      draft.diameters = {};
      markDirty();
      render();
      toast?.(`Applied ${entries.length} global diameter${entries.length === 1 ? "" : "s"}.`, "success");
    }

    function stageGlobalDiameter(target) {
      const field = target?.dataset?.fiberDefault || "";
      if (!field.startsWith("size:") && !field.startsWith("messengerDiameter:")) return false;
      draft.diameters[field] = text(target.value);
      const applyButton = container.querySelector?.('[data-fiber-action="apply-global-diameters"]');
      if (applyButton) applyButton.disabled = Object.keys(draft.diameters).length === 0;
      return true;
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
      } else if (field === "mstPorts") {
        next.mstPorts = value === "8" || value === "16" ? value : "";
      } else if (field === "installType") {
        next.installType = value === "NEW" || value === "OVERLASH" ? value : "";
      } else if (field === "spanId") {
        next.spanId = value;
        delete next.externalTo;
        delete next.direction;
      } else if (field === "externalTo") {
        next.externalTo = value;
        next.spanId = "";
      } else if (field === "direction") {
        next.direction = normalizedDirection(value);
      } else {
        return;
      }
      if (index >= 0) rows[index] = next;
      else rows.push(next);
      state.fiberAssignments = rows;
    }

    function applyToAll() {
      const state = S.getState();
      const rows = buildRows(state, { collectionOnly: true });
      if (!rows.length) {
        toast?.("There are no fiber assignments to update.", "warning");
        return;
      }
      const defaults = state.settings?.fiberPlanDefaults || {};
      const ports = text(defaults.mstPorts);
      const assignments = Array.isArray(state.fiberAssignments) ? state.fiberAssignments : [];
      const byId = new Map(assignments.filter(row => row?.id).map(row => [row.id, row]));
      rows.forEach(row => {
        const next = { ...(byId.get(row.id) || {}), id: row.id, poleId: row.poleId, spanId: row.spanId, fiberType: row.fiberType };
        delete next.diameter;
        if (row.fiberType === "MST" && (ports === "8" || ports === "16")) next.mstPorts = ports;
        byId.set(row.id, next);
      });
      state.fiberAssignments = Array.from(byId.values());
      markDirty();
      render();
      toast?.("MST port count applied. You can still edit individual rows.", "success");
    }

    container.addEventListener("input", event => {
      stageGlobalDiameter(event.target);
    });

    container.addEventListener("change", event => {
      const target = event.target;
      if (target?.dataset && Object.prototype.hasOwnProperty.call(target.dataset, "fiberGroupType")) {
        draft.fiberType = text(target.value);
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
        if (stageGlobalDiameter(target)) return;
        recordUndoSnapshot();
        saveDefault(target);
        markDirty();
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
      if (action === "apply-global-install") {
        applyGlobalInstallType();
        return;
      }
      if (action === "apply-global-diameters") {
        applyGlobalDiameters();
        return;
      }
      if (action === "apply-all") {
        recordUndoSnapshot();
        applyToAll();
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
        draft.globalInstallType = defaultInstallType(state);
        lastStateRef = state;
      }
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
        ? "All poles are fully UG or PCO; no fiber assignment rows are needed."
        : availablePoleIds.length
          ? "No fiber rows yet. Select poles above and add an attachment."
          : allPoleIds.length
            ? "No imported aerial poles are available for fiber assignment."
            : "Import Collection poles to list them here.";
      const usedMessengerTypes = collectMessengerSizes(state);
      const sizeInputs = types.map(type => {
        const key = sizeSettingKey(settings, type);
        const field = `size:${type}`;
        const value = Object.prototype.hasOwnProperty.call(draft.diameters, field) ? draft.diameters[field] : (settings.fiberSizes?.[key] || "");
        return `<label class="fiber-default-field"><span>${escapeHtml(type === "MST" ? "MST Diameter" : `${type} Size`)}</span><input class="input" type="number" min="0" step="0.001" data-fiber-default="${escapeHtml(field)}" value="${escapeHtml(value)}" /></label>`;
      }).join("");
      const messengerDiameterInputs = usedMessengerTypes.map(messengerSize => {
        const legacy = messengerSize === "6.6M" ? settings.attachmentMessengerSize : "";
        const field = `messengerDiameter:${messengerSize}`;
        const diameter = Object.prototype.hasOwnProperty.call(draft.diameters, field)
          ? draft.diameters[field]
          : (settings.fiberPlanDefaults?.messengerDiameters?.[messengerSize] || legacy || "");
        return `<label class="fiber-default-field"><span>${escapeHtml(messengerSize)} Messenger Diameter</span><input class="input" type="number" min="0" step="0.001" data-fiber-default="messengerDiameter:${escapeHtml(messengerSize)}" value="${escapeHtml(diameter)}" /></label>`;
      }).join("");
      const poleAssignmentCounts = new Map();
      rows.forEach(row => poleAssignmentCounts.set(row.poleId, (poleAssignmentCounts.get(row.poleId) || 0) + 1));
      const attachmentPreviewByPole = new Map();
      rows.forEach(row => {
        if (attachmentPreviewByPole.has(row.poleId)) return;
        attachmentPreviewByPole.set(row.poleId, global.AutoMRExport?.attachmentSizeForPole?.(
          state,
          row.poleId,
          row.messengerSize,
          rows
        ) || "");
      });
      const poleSelection = allPoleIds.length ? `<div class="fiber-pole-selection">
        <div class="fiber-pole-selection-heading"><div><strong>Choose poles</strong><span>${selectedAvailable.length} selected · select one or several poles. Shift-click selects a range.</span></div><div class="fiber-pole-selection-actions"><button class="btn btn-secondary" type="button" data-fiber-action="select-all-poles">Select All</button><button class="btn btn-secondary" type="button" data-fiber-action="invert-pole-selection">Invert Selection</button><button class="btn btn-secondary" type="button" data-fiber-action="select-no-poles">Select None</button></div></div>
        <div class="fiber-pole-selection-grid">${allPoleIds.map(poleId => {
          const blocked = isBlockedPole(state, poleId);
          const count = poleAssignmentCounts.get(poleId) || 0;
          const messengerSize = poleMessengerSize(state, poleId);
          const summary = [messengerSize, count ? `${count} fiber assignment${count === 1 ? "" : "s"}` : "No fiber assigned"].filter(Boolean).join(" · ");
          return `<button class="fiber-pole-option${selectedPoleIds.has(poleId) ? " selected" : ""}${blocked ? " disabled" : ""}" type="button" data-fiber-pole-option="${escapeHtml(poleId)}" aria-pressed="${selectedPoleIds.has(poleId) ? "true" : "false"}" ${blocked ? "disabled title=\"Fully UG/PCO pole; aerial fiber cannot be assigned\"" : ""}><strong>${escapeHtml(poleId)}</strong><small>${blocked ? "UG/PCO · not assignable" : summary}</small></button>`;
        }).join("")}</div>
        <div class="fiber-group-add-controls"><label class="fiber-default-field"><span>Messenger</span><select class="input" data-fiber-group-messenger><option value="">Select messenger</option>${MESSENGER_SIZES.map(size => `<option value="${size}" ${draft.messengerSize === size ? "selected" : ""}>${size}</option>`).join("")}</select></label><label class="fiber-default-field"><span>Fiber</span><select class="input" data-fiber-group-type>${rowTypes.map(type => `<option value="${escapeHtml(type)}" ${draft.fiberType === type ? "selected" : ""}>${escapeHtml(type === "MST" ? "MST" : type.replace(/ Fiber$/, ""))}</option>`).join("")}</select></label><button class="btn btn-primary" type="button" data-fiber-action="add-selected-poles" ${selectedAvailable.length ? "" : "disabled"}>Add to Selected Poles</button></div>
        <div class="fiber-global-install-controls"><label class="fiber-default-field"><span>Install type for all routes</span><select class="input" data-fiber-global-install><option value="">Select install type</option><option value="NEW" ${draft.globalInstallType === "NEW" ? "selected" : ""}>New</option><option value="OVERLASH" ${draft.globalInstallType === "OVERLASH" ? "selected" : ""}>Overlash</option></select></label><button class="btn btn-secondary" type="button" data-fiber-action="apply-global-install" ${draft.globalInstallType ? "" : "disabled"}>Apply to All Routes</button><span>Route-level install choices can still be changed individually.</span></div>
      </div>` : `<div class="detail-placeholder">Import or load a job to list its poles.</div>`;
      const rowsPerPole = new Map();
      rows.forEach(row => rowsPerPole.set(row.poleId, (rowsPerPole.get(row.poleId) || 0) + 1));
      let renderedPoleId = "";
      const table = rows.length ? `<div class="table-wrap fiber-plan-table-wrap"><table class="fiber-plan-table">
        <thead><tr><th>POLE</th><th>MR ATTACHMENT</th><th>MESSENGER</th><th>FIBER</th><th>DIAMETER</th>${hasMst ? "<th>MST PORTS</th>" : ""}<th>INSTALL</th><th>DIRECTION</th><th>SPAN</th><th>SOURCE</th><th>ACTIONS</th></tr></thead>
        <tbody>${rows.map(row => {
          const mst = row.fiberType === "MST";
          const isFirstPoleRow = row.poleId !== renderedPoleId;
          renderedPoleId = row.poleId;
          const poleCell = isFirstPoleRow
            ? `<td class="fiber-pole-cell" rowspan="${rowsPerPole.get(row.poleId)}"><strong>${escapeHtml(row.poleId)}</strong></td>`
            : "";
          const attachmentPreview = attachmentPreviewByPole.get(row.poleId) || "";
          const attachmentCell = isFirstPoleRow
            ? `<td class="fiber-mr-attachment-cell" rowspan="${rowsPerPole.get(row.poleId)}"><strong>${escapeHtml(attachmentPreview || "Set messenger and route details")}</strong></td>`
            : "";
          const messengerCell = isFirstPoleRow
            ? `<td class="fiber-messenger-cell" rowspan="${rowsPerPole.get(row.poleId)}"><select class="input" data-fiber-pole-messenger="${escapeHtml(row.poleId)}"><option value="">Select</option>${MESSENGER_SIZES.map(size => `<option value="${size}" ${row.messengerSize === size ? "selected" : ""}>${size}</option>`).join("")}</select></td>`
            : "";
          const spanOptions = row.spans.map(span => `<option value="${escapeHtml(span.spanId)}" ${row.spanId === span.spanId ? "selected" : ""}>${escapeHtml(spanLabel(state, row.poleId, span))}</option>`).join("");
          const messengerOnly = row.fiberType === MESSENGER_ONLY;
          const needsAttention = !row.messengerSize || (!row.spanId && !row.externalTo) || !row.installType || (messengerOnly && row.installType !== "NEW") || !row.diameter || (mst && !row.mstPorts);
          const status = !row.messengerSize
            ? "Select messenger"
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
                  ? (messengerOnly ? "Set Messenger Size" : "Set global diameter")
                  : (mst && !row.mstPorts)
                    ? "Select port count"
                    : "Ready";
          return `<tr data-fiber-plan-row="${escapeHtml(row.id)}">
            ${poleCell}
            ${attachmentCell}
            ${messengerCell}
            <td class="fiber-type-cell"><select class="input" data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="fiberType">${rowTypes.map(type => `<option value="${escapeHtml(type)}" ${row.fiberType === type ? "selected" : ""}>${escapeHtml(type === "MST" ? "MST" : type.replace(/ Fiber$/, ""))}</option>`).join("")}</select></td>
            <td class="fiber-diameter-cell"><span class="fiber-global-size-value">${escapeHtml(row.diameter || "Set globally")}</span></td>
            ${hasMst ? `<td class="fiber-ports-cell">${mst ? `<select class="input" data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="mstPorts"><option value="">Select</option><option value="8" ${row.mstPorts === "8" ? "selected" : ""}>8 Port</option><option value="16" ${row.mstPorts === "16" ? "selected" : ""}>16 Port</option></select>` : `<span class="fiber-not-applicable">—</span>`}</td>` : ""}
            <td class="fiber-install-cell"><select class="input" data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="installType"><option value="">Select</option><option value="NEW" ${row.installType === "NEW" ? "selected" : ""}>New</option>${messengerOnly ? "" : `<option value="OVERLASH" ${row.installType === "OVERLASH" ? "selected" : ""}>Overlash</option>`}</select></td>
            <td class="fiber-direction-cell">${row.externalTo ? `<select class="input" data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="direction"><option value="">Select direction</option>${DIRECTIONS.map(direction => `<option value="${direction}" ${row.spanDirection === direction ? "selected" : ""}>${direction}</option>`).join("")}</select>` : escapeHtml(row.spanDirection || row.direction || "—")}</td>
            <td class="fiber-span-cell">${row.externalTo ? `<input class="input" type="text" data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="externalTo" value="${escapeHtml(row.externalTo)}" aria-label="External destination for ${escapeHtml(row.poleId)}" />` : `<select class="input" data-fiber-assignment="${escapeHtml(row.id)}" data-fiber-field="spanId"><option value="">Select span</option>${spanOptions}</select>`}</td>
            <td class="fiber-source-column"><div class="fiber-source-cell"><span>${escapeHtml(row.sourceLabel)}</span><small class="${needsAttention ? "fiber-row-status needs-attention" : "fiber-row-status"}">${escapeHtml(status)}</small></div></td>
            <td class="fiber-actions-cell">${row.manual ? `<button class="btn fiber-remove-btn" type="button" title="Remove manual fiber" aria-label="Remove ${escapeHtml(row.fiberType)} on ${escapeHtml(row.poleId)}" data-fiber-action="remove" data-fiber-assignment="${escapeHtml(row.id)}">×</button>` : `<span class="fiber-not-applicable">—</span>`}</td>
          </tr>`;
        }).join("")}</tbody>
      </table></div>` : `<div class="detail-placeholder">${escapeHtml(emptyRowsMessage)}</div>`;

      container.innerHTML = `<div class="fiber-plan-content">
        <div class="panel-header split fiber-plan-header"><div><p class="eyebrow">Manual fiber planning</p><h2>Fiber Assignment</h2><p class="muted">Choose poles, a messenger size, and a fiber type. Each real connected span gets its own route; the MR attachment preview is grouped by pole and direction.</p></div><div class="fiber-plan-header-actions"><div class="fiber-plan-summary"><span>${rows.length} cable assignments</span>${unassignedCount ? `<span class="warning">${unassignedCount} need a span</span>` : ""}</div><div class="fiber-plan-export-action"></div></div></div>
        <section class="fiber-defaults-panel" aria-labelledby="fiberDefaultsTitle"><div class="fiber-section-heading"><h3 id="fiberDefaultsTitle">Global diameters</h3><span>Set the diameter once for each messenger and fiber size used above.</span></div><div class="fiber-defaults-grid">
          ${messengerDiameterInputs}
          ${sizeInputs}
          ${hasMst ? `<label class="fiber-default-field"><span>MST ports for bulk apply</span><select class="input" data-fiber-default="mstPorts"><option value="">Keep current / select per row</option><option value="8" ${defaults.mstPorts === "8" ? "selected" : ""}>8 Port</option><option value="16" ${defaults.mstPorts === "16" ? "selected" : ""}>16 Port</option></select></label>` : ""}
          ${hasMst ? `<button class="btn btn-primary fiber-apply-all-btn" type="button" data-fiber-action="apply-all">Apply MST ports to rows</button>` : ""}
          ${types.length || usedMessengerTypes.length ? `<button class="btn btn-secondary fiber-apply-diameters-btn" type="button" data-fiber-action="apply-global-diameters" ${Object.keys(draft.diameters).length ? "" : "disabled"}>Apply Global Diameters</button>` : ""}
        </div></section>
        <section class="fiber-assignments-section" aria-labelledby="fiberAssignmentsTitle"><div class="fiber-section-heading"><h3 id="fiberAssignmentsTitle">Pole-by-pole assignments</h3><span>Only Collection poles appear here. Each real span at a selected pole receives its own direction-specific fiber route.</span></div>${poleSelection}${table}</section>
      </div>`;
      const exportAction = container.querySelector?.(".fiber-plan-export-action");
      if (exportAction && els.exportProposedJsonBtn) exportAction.append(els.exportProposedJsonBtn);
      if (exportAction && els.exportAutoMRBtn) exportAction.append(els.exportAutoMRBtn);
      if (els.exportAutoMRBtn) {
        const autoMR = global.AutoMRExport?.inspect?.(state);
        const canExport = autoMR?.canExport === true;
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

    return { render, buildRows };
  }

  global.FiberTabRenderer = {
    buildRows,
    collectionJobPoleIds: selectablePoleIds,
    collectFiberTypes,
    create,
    isFiberRowAssigned,
    parseFiberComponent,
    splitFiberComponents
  };
})(window);
