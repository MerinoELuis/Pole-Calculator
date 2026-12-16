(function (global) {
  "use strict";

  function create({
    poleLink, bindScrollLinks, els, escapeHtml, S, wireEditableEvents
  }) {
    function renderPoleClassResults() {
      if (!els.poleClassResults) return;
      const state = S.getState();
      const rows = state.poleClassChecks || [];
      renderPoleClassTabWarning();
      if (!rows.length) {
        els.poleClassResults.innerHTML = `<div class="detail-placeholder">Import an Excel file with Collection data to review Height / Class.</div>`;
        return;
      }
      const heightIssueCount = rows.filter(row => poleClassSeverity(row) === "critical").length;
      const classIssueCount = rows.filter(row => poleClassSeverity(row) === "warning").length;
      const issueCount = rows.filter(row => row.status !== "OK").length;
      els.poleClassResults.innerHTML = `
        <div class="pole-class-summary">
          <span class="badge changed">OK ${rows.length - issueCount}</span>
          <span class="badge danger">Height ${heightIssueCount}</span>
          <span class="badge warning">Class ${classIssueCount}</span>
        </div>
        <div class="table-wrap"><table class="pole-class-table">
          <thead><tr>
            <th>Pole ID</th><th>Birthmark</th><th>Tip</th><th>Imported Circ.</th><th>Diameter</th><th>Circumference</th><th>Imported Type</th><th>Height</th><th>Class</th><th>Expected Type</th><th>Status</th>
          </tr></thead>
          <tbody>${rows.map((row, index) => {
            const severity = poleClassSeverity(row);
            const birthmarkActive = row.birthmarkActive === undefined
              ? Boolean(row.birthmarkExists)
              : Boolean(row.birthmarkActive);
            const birthmarkLabel = birthmarkActive ? "active" : "inactive";
            return `
            <tr class="${poleClassRowClass(severity)}">
              <td><strong>${poleLink(row.poleId)}</strong></td>
              <td><input class="pole-class-birthmark-toggle" type="checkbox" data-scope="poleClassCheck" data-index="${index}" data-field="birthmarkActive" ${birthmarkActive ? "checked" : ""} aria-label="Birthmark ${birthmarkLabel}" title="${row.birthmarkExists ? `Birthmark imported; click to ${birthmarkActive ? "disable" : "enable"} its use in the class review.` : `No Birthmark imported; click to ${birthmarkActive ? "disable" : "enable"} manual Birthmark authority.`}"></td>
              <td>${escapeHtml(row.tip || "")}</td>
              <td>${escapeHtml(row.importedCircumference || "")}</td>
              <td><input class="input pole-class-diameter-input" data-scope="poleClassCheck" data-index="${index}" data-field="manualDiameter" value="${escapeHtml(row.manualDiameter || "")}" /></td>
              <td>${escapeHtml(row.circumference || "")}</td>
              <td>${escapeHtml(row.importedType || "")}</td>
              <td>${escapeHtml(row.calculatedHeight || "")}</td>
              <td>${escapeHtml(row.calculatedClass || "")}</td>
              <td>${escapeHtml(row.expectedType || "")}</td>
              <td>${renderPoleClassStatus(row, severity)}</td>
            </tr>
          `; }).join("")}</tbody>
        </table></div>`;
      els.poleClassResults.insertAdjacentHTML("beforeend", renderAnsiReferenceTable());
      wireEditableEvents(els.poleClassResults);
      bindScrollLinks(els.poleClassResults);
    }

    function poleClassSeverity(row) {
      const status = String(row?.status || "");
      if (status === "OK") return "ok";
      if (/Height mismatch|Missing Tip|No (?:ANSI|reference) height row/i.test(status)) return "critical";
      return "warning";
    }

    // Height discrepancies are operationally more important than class-only
    // differences. Keep this lookup independent from comm/proposed flagging so
    // the warning remains visible even when a pole is marked UG or PCO.
    function hasCriticalPoleHeightIssue(poleId) {
      const normalizedPoleId = String(poleId || "").trim().toUpperCase();
      return (S.getState().poleClassChecks || []).some(row => (
        String(row?.poleId || "").trim().toUpperCase() === normalizedPoleId
        && poleClassSeverity(row) === "critical"
      ));
    }

    function renderPoleClassTabWarning() {
      if (!els.poleClassTabWarning || !els.poleClassTabWarningCount) return;
      const criticalCount = (S.getState().poleClassChecks || [])
        .filter(row => poleClassSeverity(row) === "critical")
        .length;
      els.poleClassTabWarningCount.textContent = String(criticalCount);
      els.poleClassTabWarning.classList.toggle("hidden", criticalCount === 0);
      els.poleClassTabWarning.title = criticalCount === 1
        ? "1 pole has a critical height issue"
        : `${criticalCount} poles have critical height issues`;
    }

    function poleClassRowClass(severity) {
      if (severity === "ok") return "changed-row";
      if (severity === "critical") return "pole-class-critical-row";
      return "pole-class-warning-row";
    }

    function renderPoleClassStatus(row, severity) {
      if (severity === "ok") return `<span class="badge changed">OK</span>`;
      const label = severity === "critical" ? "Height Critical" : "Review Class";
      const badgeClass = severity === "critical" ? "danger" : "warning";
      return `<div class="flagging-cell">
        <span class="badge ${badgeClass}">${label}</span>
        <div class="flagging-message">${escapeHtml(row.status)}</div>
      </div>`;
    }

    function renderAnsiReferenceTable() {
      const classes = global.ExcelImport?.ANSI_POLE_CLASSES || [];
      const isOlsson = String(S.getState().settings?.projectProfile || "").toUpperCase() === "OLSSON_OPPD";
      const oppdTypes = isOlsson ? (global.ExcelImport?.OPPD_POLE_TYPES || []) : [];
      const table = global.ExcelImport?.ANSI_CLASS_TABLE || {};
      const groundline = global.ExcelImport?.ANSI_APPROX_GROUNDLINE_DISTANCE || {};
      const heights = Object.keys(table).map(Number).sort((a, b) => a - b);
      return `<details class="reference-table-panel" open>
        <summary>Pole Height and Class Reference Table</summary>
        ${oppdTypes.length ? `<p class="reference-note"><strong>OPPD permitted pole types:</strong> ${oppdTypes.map(escapeHtml).join(", ")}. Expected Type rounds to the available conservative class (for example 35-3 becomes 35-4).</p>` : ""}
        <div class="table-wrap"><table class="ansi-reference-table">
          <thead>
            <tr><th>Length of Pole (ft)</th><th>Approx. Groundline Distance from Butt (ft)</th>${classes.map(item => `<th>${escapeHtml(item)}</th>`).join("")}</tr>
          </thead>
          <tbody>${heights.map(height => `
            <tr>
              <td><strong>${height}</strong></td>
              <td>${escapeHtml(groundline[height] ?? "-")}</td>
              ${(table[height] || []).map(value => `<td>${value === null || value === undefined ? "-" : escapeHtml(value)}</td>`).join("")}
            </tr>
          `).join("")}</tbody>
        </table></div>
      </details>`;
    }

    return {
      renderPoleClassResults, poleClassSeverity, hasCriticalPoleHeightIssue,
      renderPoleClassTabWarning, poleClassRowClass, renderPoleClassStatus,
      renderAnsiReferenceTable
    };
  }

  global.PoleClassRenderer = Object.freeze({ create });
})(window);
