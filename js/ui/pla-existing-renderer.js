(function (global) {
  "use strict";

  const WARNING_ICON = '<span class="pole-class-year-warning" role="img" aria-label="Additional loading required for poles installed in 2018 or later" title="Poles installed in 2018 or later require additional load cases."><svg class="pole-class-year-warning-icon" viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M12 3 2.8 19h18.4L12 3Z"/><path d="M12 9v4"/><path d="M12 16.5h.01"/></svg></span>';

  function create(context) {
    const { els, S, escapeHtml, wireEditableEvents, resetInsulatorSets } = context;
    const container = els.plaExistingResults;
    if (!container) return { render() {} };

    function caseLabel(loadCase) {
      if (loadCase.caseId === "NESC_MEDIUM_250B_GRADE_C") return `${escapeHtml(loadCase.name)} · 4 psf / 0.25" ice`;
      if (loadCase.caseId === "NESC_23_LIGHT_250B_GRADE_C") return escapeHtml(loadCase.name);
      if (loadCase.caseId === "NESC_23_EXT_WIND_ICE_250D_GRADE_C") return `${escapeHtml(loadCase.name)} · 30 mph / 0.25" ice`;
      return loadCase.windSpeedMph
        ? `${escapeHtml(loadCase.name)} · ${escapeHtml(loadCase.windSpeedMph)} mph`
        : `${escapeHtml(loadCase.name)} · enter wind speed`;
    }

    function renderLoadingList(plan) {
      if (plan.status === "YEAR_REQUIRED") return '<span class="pla-existing-empty">No loading selected until the year is known.</span>';
      const isModernPole = plan.yearInstalled >= 2018;
      const loadCases = plan.loadings.filter(loadCase => !isModernPole || loadCase.role === "ADDITIONAL");
      if (plan.status === "WIND_SPEED_REQUIRED") loadCases.unshift({ name: "NESC 23 Ext Wind (250C) Grade C" });
      return `<ul class="pla-existing-load-list">${loadCases.map(loadCase => `<li>${caseLabel(loadCase)}</li>`).join("")}</ul>`;
    }

    // Stops of the set on screen. Editing a set changes its id, so follow the
    // poles it had instead.
    let selectedStops = [];

    const shortId = poleId => String(poleId).split("-")[0];
    const poleNames = stops => stops.map(stop => shortId(stop.poleId)).join(", ");

    function selectedSet(inspection) {
      const shared = set => set.stops.filter(stop => selectedStops.includes(stop.id)).length;
      return inspection.sets.reduce((best, set) => shared(set) > shared(best) ? set : best, inspection.sets[0]);
    }

    function optionList(options, choice) {
      return options.map(([value, label]) => `<option value="${escapeHtml(value)}" ${value === choice ? "selected" : ""} ${value === "MIXED" ? "disabled" : ""}>${escapeHtml(label)}</option>`).join("");
    }

    function sideSelect(set, layer) {
      const options = [["", "Choose side"], ...set.sides.map(side => [String(side), global.ExistingInsulators.compassLabel(side)])];
      if (layer.layer !== "PIN") options.push(["INLINE", "Inline"]);
      options.push(["KEEP", "Keep as is"]);
      if (layer.choice === "MIXED") options.unshift(["MIXED", "Mixed"]);
      return `<select class="input" ${layer.editable.length ? "" : "disabled"} data-scope="plaExistingInsulator" data-field="side" data-set="${escapeHtml(set.id)}" data-layer="${layer.layer}" aria-label="${escapeHtml(`${layer.label} side for ${poleNames(set.stops)}`)}">${optionList(options, layer.choice)}</select>`;
    }

    function setStatus(set) {
      if (set.pending) return '<span class="badge warning">Choose side</span>';
      if (set.differs.length) return `<span class="badge warning" title="${escapeHtml(`${set.differs.map(shortId).join(", ")} is opposite to the poles next to it. Check the photos.`)}">Check ${escapeHtml(set.differs.map(shortId).join(", "))}</span>`;
      return '<span class="badge changed">Ready</span>';
    }

    function renderMap(state, set) {
      const WIDTH = 520;
      const HEIGHT = 330;
      const map = global.ExistingInsulators.layout(state);
      const members = new Map(set.stops.map(stop => [stop.poleKey, stop]));
      const visible = new Set(members.keys());
      members.forEach((_, key) => (map.links.get(key) || new Map()).forEach((link, other) => visible.add(other)));
      const points = Array.from(visible, key => [key, map.positions.get(key)]).filter(([, point]) => point);
      const xs = points.map(([, point]) => point.x);
      const ys = points.map(([, point]) => point.y);
      const spanX = Math.max(...xs) - Math.min(...xs);
      const spanY = Math.max(...ys) - Math.min(...ys);
      const scale = Math.min((WIDTH - 150) / (spanX || 1), (HEIGHT - 130) / (spanY || 1), 2);
      const place = new Map(points.map(([key, point]) => [key, {
        x: WIDTH / 2 + (point.x - (Math.max(...xs) + Math.min(...xs)) / 2) * scale,
        y: HEIGHT / 2 + (point.y - (Math.max(...ys) + Math.min(...ys)) / 2) * scale
      }]));
      const n = value => value.toFixed(1);
      const drawn = new Set();
      const lines = Array.from(members.keys()).flatMap(key => Array.from(map.links.get(key)?.keys() || []).map(other => {
        const id = [key, other].sort().join("|");
        if (drawn.has(id) || !place.has(key) || !place.has(other)) return "";
        drawn.add(id);
        const [from, to] = [place.get(key), place.get(other)];
        return `<line class="${members.has(other) ? "is-set" : ""}" x1="${n(from.x)}" y1="${n(from.y)}" x2="${n(to.x)}" y2="${n(to.y)}"/>`;
      })).join("");
      const nodes = Array.from(place, ([key, point]) => {
        const stop = members.get(key);
        const sides = stop ? Array.from(new Set(stop.elements.filter(element => element.action === "SIDE")
          .map(element => set.sides.reduce((best, side) => Math.cos((side - element.sideDegrees) * Math.PI / 180) > Math.cos((best - element.sideDegrees) * Math.PI / 180) ? side : best)))) : [];
        const arrows = sides.map(side => `<g transform="translate(${n(point.x)} ${n(point.y)}) rotate(${side})"><path class="arrow" d="M0 -11V-34"/><path class="arrow-head" d="M-5 -32 0 -42 5 -32z"/></g>`).join("");
        // Keep the name off the arrow: opposite side, or beside the pole when both are used.
        const radians = (sides.length === 1 ? sides[0] + 180 : sides.length ? set.axisDegrees + 45 : 180) * Math.PI / 180;
        const labelX = point.x + Math.sin(radians) * 24;
        const labelY = point.y - Math.cos(radians) * 20 + 4;
        return `${arrows}<circle class="${stop ? "is-set" : ""}" cx="${n(point.x)}" cy="${n(point.y)}" r="${stop ? 7 : 5}"/><text class="${stop ? "is-set" : ""}" x="${n(labelX)}" y="${n(labelY)}">${escapeHtml(shortId(map.label(key)))}</text>`;
      }).join("");
      const bySide = new Map();
      set.layers.filter(layer => layer.choice && !["KEEP", "MIXED"].includes(layer.choice)).forEach(layer => {
        const label = layer.choice === "INLINE" ? "Inline" : global.ExistingInsulators.compassLabel(layer.choice);
        bySide.set(label, [...(bySide.get(label) || []), layer.label]);
      });
      const caption = Array.from(bySide, ([side, labels]) => `<strong>${escapeHtml(side)}:</strong> ${escapeHtml(labels.join(", "))}`).join(" · ");
      const fixed = set.stops.filter(stop => !stop.elements.length)
        .map(stop => `${shortId(stop.poleId)} · ${stop.inline ? "Inline" : "Keep as is"}`);
      for (const layer of set.layers) {
        for (const element of layer.elements.filter(item => !layer.editable.includes(item))) {
          fixed.push(`${shortId(element.poleId)} · ${layer.label} · ${element.action === "INLINE" ? "Inline" : "Keep as is"}`);
        }
      }
      return `<svg class="pla-existing-insulator-map" viewBox="0 0 ${WIDTH} ${HEIGHT}" role="img" aria-label="${escapeHtml(`Map of ${set.name}: ${poleNames(set.stops)}`)}"><text x="16" y="20">N ↑</text>${lines}${nodes}</svg><p class="muted">${caption || "Choose a side to see the arrows."}</p>${fixed.length ? `<p class="muted">${escapeHtml([...new Set(fixed)].join(" · "))}</p>` : ""}`;
    }

    function renderInsulators(state, inspection) {
      const header = `<div class="panel-header split pla-existing-header"><div><p class="eyebrow">Existing insulators</p><h2>Insulator Sides</h2><p class="muted">Choose a set of poles, then the side of each insulator type as seen in the photos.</p></div>
        <label class="pla-existing-global-loading"><span>Single Bolt</span><select class="input pla-existing-single-bolt" data-scope="plaExistingSingleBolt" data-field="singleBoltInline" title="Inline faces each Single Bolt to its span and splits one that holds spans in several directions." aria-label="Single Bolt for this job">${optionList([["INLINE", "Inline"], ["KEEP", "Keep as is"]], global.ExistingInsulators.singleBoltInline(state) ? "INLINE" : "KEEP")}</select></label></div>`;
      if (!inspection.sets.length) return `<section class="pla-existing-insulators" aria-label="Insulator Sides">${header}<div class="detail-placeholder">Import the Excel workbook again to list the insulators.</div></section>`;

      const set = selectedSet(inspection);
      selectedStops = set.stops.map(stop => stop.id);
      const options = global.ExistingInsulators.setOptions(inspection, set);
      const list = inspection.sets.map(item => `<button type="button" class="pla-existing-insulator-set${item === set ? " selected" : ""}" data-insulator-set="${escapeHtml(item.id)}" aria-pressed="${item === set}"><strong>${escapeHtml(item.name)}</strong>${setStatus(item)}<span>${escapeHtml(poleNames(item.stops))}</span></button>`).join("");
      const row = (label, control, note = "") => `<div class="pla-existing-insulator-row"><span>${escapeHtml(label)}${note ? `<small class="muted">${escapeHtml(note)}</small>` : ""}</span>${control}</div>`;
      const edit = (label, action, placeholder, choices) => choices.length
        ? row(label, `<select class="input" data-scope="plaExistingInsulator" data-field="${action}" data-set="${escapeHtml(set.id)}" aria-label="${escapeHtml(`${label}: ${set.name}`)}">${optionList([["", placeholder], ...choices], "")}</select>`)
        : "";
      const byPole = stops => stops.map(stop => [stop.id, shortId(stop.poleId)])
        .sort((left, right) => left[1].localeCompare(right[1], undefined, { numeric: true }));
      const edited = inspection.sets.some(item => item.edited);
      const actions = [
        edit("Add pole", "add", "Choose pole", byPole(options.poles)),
        edit("Remove pole", "remove", "Choose pole", set.stops.length > 1 ? byPole(set.stops) : []),
        edit("Join with", "join", "Choose set", options.sets.map(item => [item.id, `${item.name} (${poleNames(item.stops)})`])),
        edited ? row("Edited sets", '<button class="btn" type="button" data-insulator-reset>Reset sets</button>') : ""
      ].join("");
      return `<section class="pla-existing-insulators" aria-label="Insulator Sides">${header}
        <div class="table-wrap pla-existing-table-wrap"><table class="pla-existing-insulator-table">
          <thead><tr><th>SETS OF POLES</th><th>MAP · ${escapeHtml(set.name)}</th><th>SIDE</th></tr></thead>
          <tbody><tr>
            <td><div class="pla-existing-insulator-sets">${list}</div></td>
            <td>${renderMap(state, set)}</td>
            <td>${set.layers.map(layer => row(layer.label, sideSelect(set, layer), layer.fromPower ? "Same as power" : "")).join("")}</td>
          </tr></tbody></table></div>
        ${actions ? `<div class="pla-existing-set-actions" role="group" aria-label="Edit ${escapeHtml(set.name)}">${actions}</div>` : ""}
      </section>`;
    }

    function render() {
      const state = S.getState();
      const result = global.AutoExistingExport?.inspect(state) || { canExport: false, reason: "AutoExisting export is unavailable.", plans: [] };
      const supported = String(state.settings?.projectProfile || "").toUpperCase() === "INTEC";
      const insulators = global.ExistingInsulators?.inspect(state) || { sets: [], pendingCount: 0 };
      const exportButton = els.exportAutoExistingBtn;
      if (exportButton) {
        exportButton.disabled = !supported || !result.canExport;
        exportButton.title = !supported ? "PLA Existing is available only for INTEC." : (result.reason || "Export existing pole load cases for the O-Calc plugin.");
        exportButton.classList.toggle("btn-disabled", exportButton.disabled);
        exportButton.classList.toggle("btn-success", !exportButton.disabled);
      }
      if (els.plaExistingSummary) {
        const ready = result.plans.filter(plan => plan.status === "READY").length;
        const pendingYears = result.missingYearPoleIds.length;
        const pendingWind = result.missingWindPoleIds.length;
        const pendingSides = supported ? insulators.pendingCount : 0;
        els.plaExistingSummary.innerHTML = `<span class="badge changed">${ready} ready</span>${pendingYears ? `<span class="badge warning">${pendingYears} need year</span>` : ""}${pendingWind ? `<span class="badge warning">${pendingWind} need wind speed</span>` : ""}${pendingSides ? `<span class="badge">${pendingSides} need side</span>` : ""}`;
      }

      if (!supported) {
        container.innerHTML = '<div class="detail-placeholder">PLA Existing is available only for INTEC jobs.</div>';
        return;
      }
      if (!result.plans.length) {
        container.innerHTML = '<div class="detail-placeholder">Import Collection data to assign existing pole load cases.</div>';
        return;
      }

      const loadingPrincipal = global.AutoExistingExport.loadingPrincipal(state);
      container.innerHTML = `<div class="pla-existing-layout">
        <div class="pla-existing-toolbar">
          <label class="pla-existing-global-loading"><span>Loading Principal</span><select class="input" data-scope="plaExistingGlobal" data-field="loadingPrincipal" aria-label="Loading Principal for this job">
            <option value="MEDIUM" ${loadingPrincipal === "MEDIUM" ? "selected" : ""}>NESC Medium (250B) Grade C</option>
            <option value="LIGHT" ${loadingPrincipal === "LIGHT" ? "selected" : ""}>NESC 23 Light (250B) Grade C</option>
          </select></label>
        </div>
        <div class="table-wrap pla-existing-table-wrap"><table class="pla-existing-table">
        <thead><tr><th>POLE</th><th>YEAR INSTALLED</th><th>WIND SPEED (MPH)</th><th>LOADINGS</th><th>STATUS</th></tr></thead>
        <tbody>${result.plans.map(plan => {
          const isModern = plan.yearInstalled !== null && plan.yearInstalled >= 2018;
          const yearHtml = plan.yearInstalled === null
            ? `<input class="input pla-existing-year-input" type="number" min="1800" max="2100" step="1" inputmode="numeric" data-scope="plaExisting" data-pole="${escapeHtml(plan.id)}" data-field="yearInstalled" value="${escapeHtml(plan.yearInputValue)}" placeholder="Enter year" aria-label="Year Installed for ${escapeHtml(plan.id)}">`
            : `<span class="pla-existing-year-value">${isModern ? WARNING_ICON : ""}<span>${escapeHtml(plan.yearInstalled)}</span></span>`;
          const windHtml = isModern
            ? `<label class="pla-existing-wind-field"><input class="input" type="number" min="0" step="any" inputmode="decimal" data-scope="plaExisting" data-pole="${escapeHtml(plan.id)}" data-field="windSpeedMph" value="${escapeHtml(plan.windSpeedMphInput)}" placeholder="Speed" aria-label="Wind speed in mph for ${escapeHtml(plan.id)}"><span>mph</span></label>`
            : '<span class="pla-existing-empty">—</span>';
          const status = plan.status === "YEAR_REQUIRED"
            ? '<span class="badge warning">Year required</span>'
            : plan.status === "WIND_SPEED_REQUIRED"
              ? '<span class="badge warning">Enter wind speed</span>'
              : '<span class="badge changed">Ready</span>';
          return `<tr data-pla-existing-pole="${escapeHtml(plan.id)}">
            <td><strong>${escapeHtml(plan.id)}</strong></td>
            <td>${yearHtml}</td>
            <td>${windHtml}</td>
            <td>${renderLoadingList(plan)}</td>
            <td>${status}</td>
          </tr>`;
        }).join("")}</tbody>
      </table></div>${global.ExistingInsulators ? renderInsulators(state, insulators) : ""}</div>`;
      container.querySelectorAll?.("[data-insulator-set]").forEach(button => button.addEventListener("click", () => {
        const scroll = container.querySelector(".pla-existing-insulator-sets").scrollTop;
        selectedStops = (insulators.sets.find(set => set.id === button.dataset.insulatorSet)?.stops || []).map(stop => stop.id);
        render();
        container.querySelector(".pla-existing-insulator-sets").scrollTop = scroll;
        container.querySelector(".pla-existing-insulator-set.selected")?.focus({ preventScroll: true });
      }));
      container.querySelector?.("[data-insulator-reset]")?.addEventListener("click", () => resetInsulatorSets?.());
      wireEditableEvents(container);
    }

    return { render };
  }

  global.PlaExistingRenderer = Object.freeze({ create });
})(window);
