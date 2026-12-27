(function (global) {
  "use strict";

  // Physical side decisions for existing INTEC insulators. The calculator only
  // works with compass directions; the AutoExisting plugin converts them to
  // Street, Field or a crossarm offset for each element's own rotation.
  const LAYERS = Object.freeze({
    PIN: { label: "Center pin", order: 0 },
    SUSPENSION: { label: "Suspension", order: 1 },
    SPOOL: { label: "Spool", order: 2 },
    THREE_BOLT: { label: "Three Bolt", order: 3 }
  });
  const COMPASS = ["N", "NE", "E", "SE", "S", "SW", "W", "NW"];
  // Spans this close to one straight axis share an insulator orientation.
  const AXIS_TOLERANCE_DEGREES = 30;
  // Re-imported bearings can move slightly without losing a saved decision.
  const SAVED_AXIS_TOLERANCE_DEGREES = 20;

  function text(value) {
    return String(value ?? "").trim();
  }

  function normalizeDegrees(value) {
    return ((Number(value) % 360) + 360) % 360;
  }

  function angleDelta(left, right) {
    const delta = Math.abs(normalizeDegrees(left) - normalizeDegrees(right));
    return Math.min(delta, 360 - delta);
  }

  function axisDelta(left, right) {
    const delta = angleDelta(left, right);
    return Math.min(delta, 180 - delta);
  }

  function round(value) {
    return Math.round(value * 100) / 100;
  }

  function meanAxis(bearings) {
    let x = 0;
    let y = 0;
    bearings.forEach(bearing => {
      const doubled = normalizeDegrees(bearing) * Math.PI / 90;
      x += Math.cos(doubled);
      y += Math.sin(doubled);
    });
    const axis = normalizeDegrees(Math.atan2(y, x) * 90 / Math.PI) % 180;
    return round(axis) % 180;
  }

  function compassLabel(degrees) {
    return COMPASS[Math.round(normalizeDegrees(degrees) / 45) % 8];
  }

  function sidesForAxis(axisDegrees) {
    return [axisDegrees + 90, axisDegrees - 90]
      .map(value => Math.round(normalizeDegrees(value)) % 360)
      .sort((left, right) => normalizeDegrees(left + 45) - normalizeDegrees(right + 45));
  }

  function canonicalPoleId(value) {
    return global.AppStore?.canonicalPoleIdentity?.(value) || text(value).toUpperCase();
  }

  function ownerName(value) {
    return text(value).split(">").pop().trim();
  }

  function layerOf(row, pick) {
    const insulator = text(pick(row, ["Insulator"], { contains: false })).toLowerCase();
    const construction = text(pick(row, ["Construction"], { contains: false })).toUpperCase();
    const size = text(pick(row, ["Size"], { contains: false }));
    const power = /^utility\b/i.test(text(pick(row, ["Owner"], { contains: false }))) || /^(primary|secondary|neutral)\b/i.test(size);
    if (!power) return /^three[\s-]*bolt/.test(insulator) ? "THREE_BOLT" : "";
    if (/^suspension/.test(insulator)) return "SUSPENSION";
    if (/^spool/.test(insulator)) return "SPOOL";
    // Only a normal crossarm with three conductors has a center pin to move.
    if (/^pin/.test(insulator) && /^CROSSARM/.test(construction) && Number(pick(row, ["Quantity"], { contains: false })) === 3) return "PIN";
    return "";
  }

  function bearingOf(row, pick) {
    const match = text(pick(row, ["Span Length.bearing.display"], { contains: false })).match(/-?\d+(?:\.\d+)?/);
    return match ? normalizeDegrees(match[0]) : null;
  }

  function collectElements(state) {
    const pick = global.ExcelImport?.pick;
    const source = state?.excelReviewSource || {};
    const wires = source.spanWires?.rows || [];
    if (typeof pick !== "function" || !wires.length) return [];
    const aliases = state?.poleIdAliases || {};
    const poles = new Map((global.AutoExistingExport?.sortedExistingPoles(state) || [])
      .map(pole => [canonicalPoleId(pole.poleId), pole]));
    const poleKey = value => {
      const raw = text(value);
      return raw ? canonicalPoleId(aliases[raw] || raw) : "";
    };
    const spans = new Map((source.spans?.rows || [])
      .map(row => [text(pick(row, ["Span Id"], { contains: false })), row]));
    const connections = new Map();

    wires.forEach(row => {
      const layer = layerOf(row, pick);
      const key = poleKey(pick(row, ["Id"], { contains: false }));
      const span = spans.get(text(pick(row, ["Span Id"], { contains: false })));
      const bearing = span ? bearingOf(span, pick) : null;
      if (!layer || !poles.has(key) || bearing === null) return;
      const owner = layer === "THREE_BOLT" ? ownerName(pick(row, ["Owner"], { contains: false })) : "";
      const connectionKey = [key, layer, owner.toLowerCase()].join("|");
      if (!connections.has(connectionKey)) connections.set(connectionKey, { key, layer, owner, spans: [] });
      connections.get(connectionKey).spans.push({
        bearing,
        linkedKey: poleKey(pick(span, ["Linked Collection.Title"], { contains: false }))
      });
    });

    const elements = [];
    connections.forEach(connection => {
      const clusters = [];
      connection.spans.forEach(span => {
        const cluster = clusters
          .filter(item => axisDelta(meanAxis(item.map(entry => entry.bearing)), span.bearing) <= AXIS_TOLERANCE_DEGREES)
          .sort((left, right) => axisDelta(meanAxis(left.map(entry => entry.bearing)), span.bearing)
            - axisDelta(meanAxis(right.map(entry => entry.bearing)), span.bearing))[0];
        if (cluster) cluster.push(span);
        else clusters.push([span]);
      });
      clusters.forEach(cluster => {
        const axisDegrees = meanAxis(cluster.map(span => span.bearing));
        elements.push({
          id: [connection.key, connection.layer, connection.owner, axisDegrees].join("|"),
          poleKey: connection.key,
          poleId: poles.get(connection.key).poleId,
          layer: connection.layer,
          owner: connection.owner,
          axisDegrees,
          spans: cluster
        });
      });
    });
    return elements;
  }

  function savedEntries(state, poleId) {
    const saved = state?.poles?.[poleId]?.metadata?.plaExisting?.insulatorSides;
    return Array.isArray(saved) ? saved : [];
  }

  function matchesElement(entry, element) {
    return entry?.layer === element.layer
      && text(entry.owner).toLowerCase() === element.owner.toLowerCase()
      && axisDelta(entry.axisDegrees, element.axisDegrees) <= SAVED_AXIS_TOLERANCE_DEGREES;
  }

  function savedEntry(state, element) {
    return savedEntries(state, element.poleId)
      .filter(entry => matchesElement(entry, element))
      .sort((left, right) => axisDelta(left.axisDegrees, element.axisDegrees) - axisDelta(right.axisDegrees, element.axisDegrees))[0] || null;
  }

  function groupElements(elements) {
    const parent = new Map(elements.map(element => [element.id, element.id]));
    const find = id => {
      let root = id;
      while (parent.get(root) !== root) root = parent.get(root);
      return root;
    };
    const byLocation = new Map();
    elements.forEach(element => {
      const key = [element.poleKey, element.layer, element.owner.toLowerCase()].join("|");
      if (!byLocation.has(key)) byLocation.set(key, []);
      byLocation.get(key).push(element);
    });
    elements.forEach(element => element.spans.forEach(span => {
      const neighbors = byLocation.get([span.linkedKey, element.layer, element.owner.toLowerCase()].join("|")) || [];
      neighbors
        .filter(neighbor => axisDelta(neighbor.axisDegrees, element.axisDegrees) <= AXIS_TOLERANCE_DEGREES
          && neighbor.spans.some(other => other.linkedKey === element.poleKey))
        .forEach(neighbor => parent.set(find(neighbor.id), find(element.id)));
    }));
    const groups = new Map();
    elements.forEach(element => {
      const root = find(element.id);
      if (!groups.has(root)) groups.set(root, []);
      groups.get(root).push(element);
    });
    return Array.from(groups.values());
  }

  function optionFor(sides, sideDegrees) {
    return sides.reduce((best, side) => angleDelta(side, sideDegrees) < angleDelta(best, sideDegrees) ? side : best, sides[0]);
  }

  function inspect(state) {
    const poleOrder = new Map((global.AutoExistingExport?.sortedExistingPoles(state) || [])
      .map((pole, index) => [pole.poleId, index]));
    const elements = collectElements(state);
    elements.forEach(element => {
      const saved = savedEntry(state, element);
      element.saved = saved;
      element.action = saved?.action || "";
      element.sideDegrees = saved?.action === "SIDE" ? Number(saved.sideDegrees) : null;
      element.manual = saved?.manual === true;
      element.source = saved ? "selected" : "pending";
    });
    const groups = groupElements(elements).map(members => {
      members.sort((left, right) => (poleOrder.get(left.poleId) ?? 0) - (poleOrder.get(right.poleId) ?? 0));
      const axisDegrees = meanAxis(members.map(member => member.axisDegrees));
      return {
        id: members.map(member => member.id).sort()[0],
        layer: members[0].layer,
        label: LAYERS[members[0].layer].label,
        owner: members[0].owner,
        axisDegrees,
        sides: sidesForAxis(axisDegrees),
        members
      };
    });

    // Three Bolt proposes the side already chosen for compatible Power on the
    // same stretch. Any saved choice on the group replaces the proposal.
    const powerElements = elements.filter(element => ["SUSPENSION", "SPOOL"].includes(element.layer) && element.action === "SIDE");
    groups.filter(group => group.layer === "THREE_BOLT" && group.members.every(member => !member.saved || member.manual)).forEach(group => {
      const references = group.members.flatMap(member => powerElements.filter(power => power.poleId === member.poleId
        && axisDelta(power.axisDegrees, member.axisDegrees) <= SAVED_AXIS_TOLERANCE_DEGREES));
      const proposals = new Set(references.map(power => optionFor(group.sides, power.sideDegrees)));
      if (proposals.size !== 1) return;
      const [proposal] = proposals;
      group.members.filter(member => !member.saved).forEach(member => {
        member.action = "SIDE";
        member.sideDegrees = proposal;
        member.source = "power";
      });
    });

    groups.forEach(group => {
      group.members.forEach(member => {
        member.choice = member.action === "SIDE" ? String(optionFor(group.sides, member.sideDegrees)) : member.action;
      });
      const common = group.members.filter(member => !member.manual);
      const choices = new Set((common.length ? common : group.members).map(member => member.choice));
      group.choice = choices.size === 1 ? Array.from(choices)[0] : "MIXED";
      group.pending = group.members.some(member => !member.choice);
      group.fromPower = group.members.some(member => member.source === "power");
      group.members.forEach(member => {
        member.differs = Boolean(member.choice) && group.members.some(other => other.choice && other.choice !== member.choice)
          && member.choice !== group.choice;
      });
    });
    groups.sort((left, right) => LAYERS[left.layer].order - LAYERS[right.layer].order
      || left.owner.localeCompare(right.owner)
      || Number(left.members.length === 1) - Number(right.members.length === 1)
      || (poleOrder.get(left.members[0].poleId) ?? 0) - (poleOrder.get(right.members[0].poleId) ?? 0));
    return { groups, pendingCount: groups.filter(group => group.pending).length };
  }

  function entryFor(element, choice, manual) {
    const entry = { layer: element.layer, owner: element.owner, axisDegrees: element.axisDegrees };
    if (["KEEP", "INLINE"].includes(choice)) entry.action = choice;
    else {
      entry.action = "SIDE";
      entry.sideDegrees = Number(choice);
    }
    if (manual) entry.manual = true;
    return entry;
  }

  // Returns the new insulatorSides list for each affected pole. The caller owns
  // state writes so undo and dirty tracking stay in one place.
  function changesForChoice(state, groupId, choice, elementId = "") {
    const group = inspect(state).groups.find(item => item.id === groupId);
    if (!group) return {};
    const allowed = ["", "KEEP", ...group.sides.map(String), ...(group.layer === "PIN" ? [] : ["INLINE"])];
    if (!allowed.includes(choice)) return {};
    // An individual decision wins over a later group decision.
    const targets = elementId
      ? group.members.filter(member => member.id === elementId)
      : group.members.filter(member => !member.manual);
    // Clearing an individual decision returns that element to its group.
    const groupChoice = elementId && !choice
      ? group.members.find(member => member.saved && !member.manual)?.choice || ""
      : choice;
    const changes = {};
    targets.forEach(element => {
      const current = changes[element.poleId] || savedEntries(state, element.poleId);
      const next = current.filter(entry => !matchesElement(entry, element));
      if (groupChoice) next.push(entryFor(element, groupChoice, Boolean(elementId && choice)));
      changes[element.poleId] = next;
    });
    return changes;
  }

  function singleBoltInline(state) {
    return state?.settings?.plaExistingSingleBoltInline !== false;
  }

  function payloadByPole(state) {
    const result = {};
    inspect(state).groups.forEach(group => group.members.forEach(member => {
      if (!member.action || member.action === "KEEP") return;
      const adjustment = { layer: member.layer, axisDegrees: member.axisDegrees, action: member.action };
      if (member.owner) adjustment.owner = member.owner;
      if (member.action === "SIDE") {
        // Follow this pole's own axis, not the average of the whole group.
        adjustment.sideDegrees = optionFor(sidesForAxis(member.axisDegrees), member.sideDegrees);
      }
      (result[member.poleId] ||= []).push(adjustment);
    }));
    return result;
  }

  global.ExistingInsulators = Object.freeze({
    LAYERS,
    axisDelta,
    changesForChoice,
    compassLabel,
    inspect,
    payloadByPole,
    singleBoltInline
  });
})(window);
