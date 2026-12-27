(function (global) {
  "use strict";

  const WARNING_ICON = '<span class="pole-class-year-warning" role="img" aria-label="Additional loading required for poles installed in 2018 or later" title="Poles installed in 2018 or later require additional load cases."><svg class="pole-class-year-warning-icon" viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M12 3 2.8 19h18.4L12 3Z"/><path d="M12 9v4"/><path d="M12 16.5h.01"/></svg></span>';

  function create(context) {
    const { els, S, escapeHtml, wireEditableEvents } = context;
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

    const openGroups = new Set();

    function sideOptions(group, choice, emptyLabel) {
      const options = [["", emptyLabel], ...group.sides.map(side => [String(side), global.ExistingInsulators.compassLabel(side)])];
      if (group.layer !== "PIN") options.push(["INLINE", "Inline"]);
      options.push(["KEEP", "Keep as is"]);
      if (choice === "MIXED") options.unshift(["MIXED", "Mixed"]);
      return options.map(([value, label]) => `<option value="${escapeHtml(value)}" ${value === choice ? "selected" : ""} ${value === "MIXED" ? "disabled" : ""}>${escapeHtml(label)}</option>`).join("");
    }

    function axisLabel(group) {
      const [first, second] = [group.axisDegrees, group.axisDegrees + 180].map(global.ExistingInsulators.compassLabel);
      return ["S", "W", "SW", "SE"].includes(first) ? `${second}–${first} line` : `${first}–${second} line`;
    }

    function groupStatus(group) {
      if (group.pending) return '<span class="badge">Not set</span>';
      if (group.members.some(member => member.differs) || group.choice === "MIXED") return '<span class="badge warning">Poles differ</span>';
      if (group.fromPower) return '<span class="badge changed">Same as power</span>';
      return '<span class="badge changed">Ready</span>';
    }

    function renderInsulators(state, inspection) {
      const singleBolt = `<label class="pla-existing-single-bolt"><input type="checkbox" data-scope="plaExistingSingleBolt" data-field="singleBoltInline" ${global.ExistingInsulators.singleBoltInline(state) ? "checked" : ""}><span>Set Single Bolt to Inline, facing its span</span></label>`;
      const rows = inspection.groups.map(group => {
        const title = `${group.label}${group.owner ? ` · ${group.owner}` : ""}`;
        const members = group.members.map(member => `<label class="pla-existing-insulator-pole${member.differs ? " is-different" : ""}">
            <span>${escapeHtml(member.poleId)}</span>
            <select class="input" data-scope="plaExistingInsulator" data-field="side" data-group="${escapeHtml(group.id)}" data-element="${escapeHtml(member.id)}" aria-label="${escapeHtml(`${title} side at ${member.poleId}`)}">${sideOptions(group, member.manual ? member.choice : "", member.choice ? "Follow group" : "Not set")}</select>
          </label>`).join("");
        return `<tr>
          <td><strong>${escapeHtml(group.label)}</strong><br><span class="muted">${group.owner ? `${escapeHtml(group.owner)} · ` : ""}${escapeHtml(axisLabel(group))}</span></td>
          <td><details data-insulator-group="${escapeHtml(group.id)}" ${openGroups.has(group.id) ? "open" : ""}><summary>${escapeHtml(group.members.map(member => member.poleId.split("-")[0]).join(" · "))}</summary><div class="pla-existing-insulator-poles">${members}</div></details></td>
          <td><select class="input" data-scope="plaExistingInsulator" data-field="side" data-group="${escapeHtml(group.id)}" aria-label="${escapeHtml(`${title} side for ${group.members.map(member => member.poleId).join(", ")}`)}">${sideOptions(group, group.choice, "Choose side")}</select></td>
          <td>${groupStatus(group)}</td>
        </tr>`;
      }).join("");
      const table = rows
        ? `<div class="table-wrap pla-existing-table-wrap"><table class="pla-existing-insulator-table"><thead><tr><th>INSULATOR</th><th>POLES ON THE LINE</th><th>SIDE</th><th>STATUS</th></tr></thead><tbody>${rows}</tbody></table></div>`
        : '<p class="pla-existing-empty">Import the Excel workbook again to list the insulators by line.</p>';
      return `<section class="pla-existing-insulators" aria-label="Insulators"><div class="pla-existing-insulators-header"><div><h3>Insulators</h3><p class="muted">Choose the side seen in the photos. AutoExisting sets Street, Field or 18 in on each pole. Lines without a side stay as they are.</p></div>${singleBolt}</div>${table}</section>`;
    }

    function render() {
      const state = S.getState();
      const result = global.AutoExistingExport?.inspect(state) || { canExport: false, reason: "AutoExisting export is unavailable.", plans: [] };
      const supported = String(state.settings?.projectProfile || "").toUpperCase() === "INTEC";
      const insulators = global.ExistingInsulators?.inspect(state) || { groups: [], pendingCount: 0 };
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
        els.plaExistingSummary.innerHTML = `<span class="badge changed">${ready} ready</span>${pendingYears ? `<span class="badge warning">${pendingYears} need year</span>` : ""}${pendingWind ? `<span class="badge warning">${pendingWind} need wind speed</span>` : ""}${pendingSides ? `<span class="badge">${pendingSides} insulator lines without side</span>` : ""}`;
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
      container.querySelectorAll?.("details[data-insulator-group]").forEach(details => {
        details.addEventListener("toggle", () => {
          if (details.open) openGroups.add(details.dataset.insulatorGroup);
          else openGroups.delete(details.dataset.insulatorGroup);
        });
      });
      wireEditableEvents(container);
    }

    return { render };
  }

  global.PlaExistingRenderer = Object.freeze({ create });
})(window);
