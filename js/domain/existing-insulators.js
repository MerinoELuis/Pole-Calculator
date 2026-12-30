(function (global) {
  "use strict";

  // Physical side decisions for existing INTEC insulators. The calculator only
  // works with compass directions; the AutoExisting plugin converts them to
  // Street, Field or a crossarm offset for each element's own rotation.
  const LAYERS = Object.freeze({
    PIN: { label: "Center Pin" },
    SUSPENSION: { label: "Suspension" },
    SPOOL: { label: "Spool" },
    THREE_BOLT: { label: "Three Bolt" }
  });
  const COMPASS = ["North", "Northeast", "East", "Southeast", "South", "Southwest", "West", "Northwest"];
  // Spans this close to one straight axis share an insulator orientation.
  const AXIS_TOLERANCE_DEGREES = 30;
  const SET_AXIS_LIMIT_DEGREES = 60;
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

  function collectElements(state, fixedStops) {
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
      if (!poles.has(key) || bearing === null) return;
      if (!layer) {
        const hardware = text(pick(row, ["Insulator"], { contains: false }));
        if (/^(?:deadend|single[ -]bolt)\b/i.test(hardware)) {
          fixedStops.push({ poleId: poles.get(key).poleId, poleKey: key, axisDegrees: bearing % 180,
            hardware, inline: /^deadend/i.test(hardware) || singleBoltInline(state) });
        }
        return;
      }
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

  // One pole on one line: every listed insulator there that shares a direction.
  function collectStops(elements) {
    const stops = [];
    elements.forEach(element => {
      const stop = stops
        .filter(item => item.poleKey === element.poleKey && axisDelta(item.axisDegrees, element.axisDegrees) <= AXIS_TOLERANCE_DEGREES)
        .sort((left, right) => axisDelta(left.axisDegrees, element.axisDegrees) - axisDelta(right.axisDegrees, element.axisDegrees))[0];
      if (stop) {
        stop.elements.push(element);
        stop.axisDegrees = meanAxis(stop.elements.map(item => item.axisDegrees));
      } else {
        stops.push({ poleKey: element.poleKey, poleId: element.poleId, axisDegrees: element.axisDegrees, elements: [element] });
      }
    });
    stops.forEach(stop => {
      stop.id = [stop.poleKey, stop.axisDegrees].join("|");
      stop.elements.forEach(element => { element.stop = stop; });
    });
    return stops;
  }

  function plaExisting(state, poleId) {
    return state?.poles?.[poleId]?.metadata?.plaExisting || {};
  }

  function savedList(state, poleId, field) {
    const saved = plaExisting(state, poleId)[field];
    return Array.isArray(saved) ? saved : [];
  }

  function matchesElement(entry, element) {
    return entry?.layer === element.layer
      && text(entry.owner).toLowerCase() === element.owner.toLowerCase()
      && axisDelta(entry.axisDegrees, element.axisDegrees) <= SAVED_AXIS_TOLERANCE_DEGREES;
  }

  function nearestEntry(entries, axisDegrees) {
    return entries.filter(entry => axisDelta(entry.axisDegrees, axisDegrees) <= SAVED_AXIS_TOLERANCE_DEGREES)
      .sort((left, right) => axisDelta(left.axisDegrees, axisDegrees) - axisDelta(right.axisDegrees, axisDegrees))[0] || null;
  }

  // Both sides stay unambiguous for every pole only while directions are close.
  function compatible(left, right) {
    return left.every(first => right.every(second => axisDelta(first.axisDegrees, second.axisDegrees) <= SET_AXIS_LIMIT_DEGREES));
  }

  function linkedElements(elements) {
    const byLocation = new Map();
    elements.forEach(element => {
      const key = [element.poleKey, element.layer, element.owner.toLowerCase()].join("|");
      if (!byLocation.has(key)) byLocation.set(key, []);
      byLocation.get(key).push(element);
    });
    elements.forEach(element => {
      element.linked = element.spans.flatMap(span => byLocation.get([span.linkedKey, element.layer, element.owner.toLowerCase()].join("|")) || [])
        .filter((neighbor, index, all) => all.indexOf(neighbor) === index
          && neighbor.stop !== element.stop
          && axisDelta(neighbor.axisDegrees, element.axisDegrees) <= AXIS_TOLERANCE_DEGREES
          && neighbor.spans.some(other => other.linkedKey === element.poleKey));
    });
  }

  // Poles on one connected line form a set. A set the operator edited keeps its
  // saved poles; the automatic grouping only joins the poles left over.
  function groupStops(stops, links, resolveJunctions = true) {
    const sets = new Map();
    const owner = new Map();
    stops.forEach(stop => {
      const key = stop.savedSet ? `manual|${stop.savedSet}` : `auto|${stop.id}`;
      if (!sets.has(key)) sets.set(key, []);
      sets.get(key).push(stop);
      owner.set(stop, key);
    });
    const byPole = new Map();
    stops.forEach(stop => {
      if (!byPole.has(stop.poleKey)) byPole.set(stop.poleKey, []);
      byPole.get(stop.poleKey).push(stop);
    });
    stops.forEach(stop => (links.get(stop.poleKey) || new Map()).forEach(({ bearing }, key) => {
      if (axisDelta(stop.axisDegrees, bearing) > AXIS_TOLERANCE_DEGREES) return;
      const neighbor = (byPole.get(key) || []).find(item => axisDelta(item.axisDegrees, bearing) <= AXIS_TOLERANCE_DEGREES);
      if (!neighbor) return;
      const from = owner.get(neighbor);
      const to = owner.get(stop);
      if (from === to || stop.savedSet || neighbor.savedSet || !compatible(sets.get(from), sets.get(to))) return;
      sets.get(from).forEach(item => { owner.set(item, to); sets.get(to).push(item); });
      sets.delete(from);
    }));
    // At a junction the pole belongs to one line. Keep explicit edits first,
    // then the through direction, including spans outside the current job.
    const groups = Array.from(sets.values());
    if (!resolveJunctions) return groups;
    const best = new Map();
    const rank = (stop, group) => {
      const bearings = stop.elements.flatMap(element => element.spans.map(span => span.bearing));
      const through = bearings.some(a => bearings.some(b => angleDelta(a, b) >= 180 - AXIS_TOLERANCE_DEGREES));
      return [Number(Boolean(stop.savedSet)), Number(stop.elements.some(element => element.saved)),
        Number(through), group.length, stop.elements.length];
    };
    groups.forEach(group => group.forEach(stop => {
      const previous = best.get(stop.poleKey);
      const score = rank(stop, group);
      const difference = previous && score.findIndex((value, i) => value !== previous.score[i]);
      if (!previous || (difference >= 0 && score[difference] > previous.score[difference])) {
        best.set(stop.poleKey, { stop, score });
      }
    }));
    // Rebuild connectivity after removing junctions so the two branches
    // on opposite sides of a removed pole cannot remain joined through it.
    const selected = stops.filter(stop => best.get(stop.poleKey).stop === stop);
    return selected.length === stops.length ? groups : groupStops(selected, links, false);
  }

  function optionFor(sides, sideDegrees) {
    return sides.reduce((best, side) => angleDelta(side, sideDegrees) < angleDelta(best, sideDegrees) ? side : best, sides[0]);
  }

  function choiceOf(element, sides) {
    return element.action === "SIDE" ? String(optionFor(sides, element.sideDegrees)) : element.action;
  }

  function inspect(state) {
    const poleOrder = new Map((global.AutoExistingExport?.sortedExistingPoles(state) || [])
      .map((pole, index) => [pole.poleId, index]));
    const order = stop => poleOrder.get(stop.poleId) ?? 0;
    const fixed = [];
    const elements = collectElements(state, fixed);
    const stops = collectStops(elements);
    const editablePoles = new Set(stops.map(stop => stop.poleKey));
    for (const item of fixed) {
      if (editablePoles.has(item.poleKey)) continue;
      let stop = stops.find(stop => stop.poleKey === item.poleKey &&
        axisDelta(stop.axisDegrees, item.axisDegrees) <= AXIS_TOLERANCE_DEGREES);
      if (!stop) {
        stop = { ...item, id: [item.poleKey, item.axisDegrees].join("|"), elements: [] };
        stops.push(stop);
      }
      stop.inline &&= item.inline;
    }
    linkedElements(elements);
    stops.forEach(stop => { stop.savedSet = text(nearestEntry(savedList(state, stop.poleId, "insulatorSets"), stop.axisDegrees)?.set); });
    elements.forEach(element => {
      const saved = nearestEntry(savedList(state, element.poleId, "insulatorSides").filter(entry => matchesElement(entry, element)), element.axisDegrees);
      element.saved = saved;
      element.action = saved?.action || "";
      element.sideDegrees = saved?.action === "SIDE" ? Number(saved.sideDegrees) : null;
    });

    const sets = groupStops(stops, spanLinks(state).links)
      .filter(members => members.some(stop => stop.elements.length || stop.savedSet)).map(members => {
      members.sort((left, right) => order(left) - order(right));
      const axisDegrees = meanAxis(members.map(stop => stop.axisDegrees));
      const sides = sidesForAxis(axisDegrees);
      const all = members.flatMap(stop => stop.elements);
      // Three Bolt proposes the side already chosen for Suspension and Spool.
      const power = new Set(all.filter(element => ["SUSPENSION", "SPOOL"].includes(element.layer) && element.action === "SIDE")
        .map(element => choiceOf(element, sides)));
      if (power.size === 1) {
        const bolts = all.filter(element => element.layer === "THREE_BOLT");
        if (bolts.every(element => !element.saved)) bolts.forEach(element => {
          element.action = "SIDE";
          element.sideDegrees = Number(Array.from(power)[0]);
          element.fromPower = true;
        });
      }
      const layers = Object.keys(LAYERS).map(layer => {
        const items = all.filter(element => element.layer === layer);
        // Preserve individual Inline/Keep decisions when setting a side on
        // the other poles in a group. A separated pole can be edited normally.
        const remaining = items.filter(element => !["INLINE", "KEEP"].includes(element.saved?.action));
        const sharedFixedChoice = items.length && !remaining.length
          && items.every(element => element.saved.action === items[0].saved.action);
        const editable = members.length === 1 || sharedFixedChoice ? items : remaining;
        const choices = new Set((editable.length ? editable : items).map(element => choiceOf(element, sides)));
        return {
          layer,
          label: LAYERS[layer].label,
          elements: items,
          editable,
          choice: choices.size === 1 ? Array.from(choices)[0] : choices.size ? "MIXED" : "",
          pending: items.some(element => !element.action),
          fromPower: items.length > 0 && items.every(element => element.fromPower === true)
        };
      }).filter(item => item.elements.length);
      return { id: members.map(stop => stop.id).sort()[0], stops: members, axisDegrees, sides, layers, edited: Boolean(members[0].savedSet) };
    });

    // Report a pole whose neighbors on both sides agree with each other but not
    // with it. The difference can be real, so nothing is corrected.
    elements.forEach(element => {
      const neighbors = element.linked.filter(neighbor => neighbor.action === "SIDE");
      element.differs = element.action === "SIDE" && neighbors.length > 1
        && neighbors.every(neighbor => angleDelta(neighbor.sideDegrees, neighbors[0].sideDegrees) < 90)
        && angleDelta(neighbors[0].sideDegrees, element.sideDegrees) > 90;
    });
    sets.forEach(set => {
      set.pending = set.layers.some(item => item.pending || (item.editable.length && item.choice === "MIXED"));
      set.differs = set.stops.filter(stop => stop.elements.some(element => element.differs)).map(stop => stop.poleId);
    });
    sets.sort((left, right) => Number(left.stops.length === 1) - Number(right.stops.length === 1) || order(left.stops[0]) - order(right.stops[0]));
    sets.forEach((set, index) => { set.name = `Line ${index + 1}`; });
    return { sets, pendingCount: sets.filter(set => set.pending).length };
  }

  // Each change returns { poleId: { insulatorSides | insulatorSets } }. The
  // caller owns state writes so undo and dirty tracking stay in one place.
  function changesForSide(state, setId, layer, choice) {
    const set = inspect(state).sets.find(item => item.id === setId);
    const target = set?.layers.find(item => item.layer === layer);
    if (!target) return {};
    if (!["", "KEEP", ...set.sides.map(String), ...(layer === "PIN" ? [] : ["INLINE"])].includes(choice)) return {};
    const changes = {};
    target.editable.forEach(element => {
      const current = changes[element.poleId]?.insulatorSides || savedList(state, element.poleId, "insulatorSides");
      const next = current.filter(entry => !matchesElement(entry, element));
      if (choice) {
        const entry = { layer, owner: element.owner, axisDegrees: element.axisDegrees };
        if (["KEEP", "INLINE"].includes(choice)) entry.action = choice;
        else Object.assign(entry, { action: "SIDE", sideDegrees: Number(choice) });
        next.push(entry);
      }
      changes[element.poleId] = { insulatorSides: next };
    });
    return changes;
  }

  function assignSets(state, assignments) {
    const changes = {};
    assignments.forEach(([stop, name]) => {
      const current = changes[stop.poleId]?.insulatorSets || savedList(state, stop.poleId, "insulatorSets");
      changes[stop.poleId] = {
        insulatorSets: [
          ...current.filter(entry => axisDelta(entry.axisDegrees, stop.axisDegrees) > SAVED_AXIS_TOLERANCE_DEGREES),
          { axisDegrees: stop.axisDegrees, set: name }
        ]
      };
    });
    return changes;
  }

  // Poles and sets that can join a set without making its two sides ambiguous.
  function setOptions(inspection, set) {
    const others = inspection.sets.filter(item => item !== set);
    return {
      poles: others.flatMap(item => item.stops).filter(stop => compatible([stop], set.stops)
        && !set.stops.some(member => member.poleKey === stop.poleKey)),
      sets: others.filter(item => compatible(item.stops, set.stops))
    };
  }

  // Saving the poles that stay behind keeps the automatic grouping from
  // bringing an edited line back together.
  function changesForSet(state, setId, action, value) {
    const inspection = inspect(state);
    const set = inspection.sets.find(item => item.id === setId);
    if (!set || !value) return {};
    const options = setOptions(inspection, set);
    const used = new Set(Object.values(state?.poles || {})
      .flatMap(pole => (Array.isArray(pole?.metadata?.plaExisting?.insulatorSets) ? pole.metadata.plaExisting.insulatorSets : []).map(entry => entry.set)));
    let counter = 1;
    const newName = () => {
      while (used.has(`S${counter}`)) counter += 1;
      used.add(`S${counter}`);
      return `S${counter}`;
    };
    if (action === "add") {
      const stop = options.poles.find(item => item.id === value);
      if (!stop) return {};
      const source = inspection.sets.find(item => item.stops.includes(stop));
      const target = newName();
      const rest = newName();
      return assignSets(state, [
        ...[...set.stops, stop].map(item => [item, target]),
        ...source.stops.filter(item => item !== stop).map(item => [item, rest])
      ]);
    }
    if (action === "join") {
      const other = options.sets.find(item => item.id === value);
      if (!other) return {};
      const target = newName();
      return assignSets(state, [...set.stops, ...other.stops].map(item => [item, target]));
    }
    if (action === "remove") {
      const stop = set.stops.find(item => item.id === value);
      if (!stop || set.stops.length < 2) return {};
      const rest = newName();
      return assignSets(state, [...set.stops.filter(item => item !== stop).map(item => [item, rest]), [stop, newName()]]);
    }
    return {};
  }

  function clearSets(state) {
    return Object.fromEntries(Object.values(state?.poles || {})
      .filter(pole => pole?.metadata?.plaExisting?.insulatorSets?.length)
      .map(pole => [pole.poleId, { insulatorSets: [] }]));
  }

  function spanLinks(state) {
    const pick = global.ExcelImport?.pick;
    const rows = state?.excelReviewSource?.spans?.rows || [];
    const links = new Map();
    if (typeof pick !== "function") return { poles: new Map(), links };
    const poles = new Map((global.AutoExistingExport?.sortedExistingPoles(state) || [])
      .map(pole => [canonicalPoleId(pole.poleId), pole]));
    const aliases = state?.poleIdAliases || {};
    const poleKey = value => {
      const raw = text(value);
      return raw ? canonicalPoleId(aliases[raw] || raw) : "";
    };
    const connect = (from, to, bearing, length) => {
      if (!links.has(from)) links.set(from, new Map());
      if (!links.get(from).has(to)) links.get(from).set(to, { bearing, length });
    };
    rows.forEach(row => {
      const from = poleKey(pick(row, ["Id"], { contains: false }));
      const to = poleKey(pick(row, ["Linked Collection.Title"], { contains: false }));
      const bearing = bearingOf(row, pick);
      if (bearing === null || from === to || !poles.has(from) || !poles.has(to)) return;
      const length = Number.parseFloat(text(pick(row, ["Span Length.display", "Span Length"], { contains: false })));
      connect(from, to, bearing, length > 0 ? length : 100);
      connect(to, from, normalizeDegrees(bearing + 180), length > 0 ? length : 100);
    });
    return { poles, links };
  }

  // Relative pole positions for the map, from the measured bearings and lengths.
  function layout(state) {
    const { poles, links } = spanLinks(state);
    const positions = new Map();
    let offset = 0;
    poles.forEach((_, start) => {
      if (positions.has(start)) return;
      const component = [start];
      positions.set(start, { x: 0, y: 0 });
      for (let index = 0; index < component.length; index += 1) {
        const origin = positions.get(component[index]);
        (links.get(component[index]) || new Map()).forEach((link, key) => {
          if (positions.has(key)) return;
          const radians = link.bearing * Math.PI / 180;
          positions.set(key, { x: origin.x + Math.sin(radians) * link.length, y: origin.y - Math.cos(radians) * link.length });
          component.push(key);
        });
      }
      const xs = component.map(key => positions.get(key).x);
      const shift = offset - Math.min(...xs);
      component.forEach(key => { positions.get(key).x += shift; });
      offset += Math.max(...xs) - Math.min(...xs) + 150;
    });
    return { positions, links, label: key => poles.get(key)?.poleId || key };
  }

  function singleBoltInline(state) {
    return state?.settings?.plaExistingSingleBoltInline !== false;
  }

  function payloadByPole(state) {
    const result = {};
    inspect(state).sets.forEach(set => set.layers.forEach(layer => layer.elements.forEach(element => {
      if (!element.action || element.action === "KEEP") return;
      const adjustment = { layer: element.layer, axisDegrees: element.axisDegrees, action: element.action };
      if (element.owner) adjustment.owner = element.owner;
      // Follow this pole's own axis, not the average of the whole set.
      if (element.action === "SIDE") adjustment.sideDegrees = optionFor(sidesForAxis(element.axisDegrees), element.sideDegrees);
      (result[element.poleId] ||= []).push(adjustment);
    })));
    return result;
  }

  global.ExistingInsulators = Object.freeze({
    LAYERS,
    axisDelta,
    changesForSet,
    changesForSide,
    clearSets,
    compassLabel,
    inspect,
    layout,
    payloadByPole,
    setOptions,
    singleBoltInline
  });
})(window);
