(function (global) {
  "use strict";

  // What each program will find in the job file: ready, or what is missing.
  function html(names, state, escapeHtml) {
    return names.map(name => {
      const { ready, reason, notice } = global.JobExports.inspect(name, state);
      const detail = ready ? notice : reason;
      return `<div class="export-status" data-export-status="${escapeHtml(name)}">
        <strong>${escapeHtml(global.JobExports.LABELS[name])}</strong>
        <span class="badge ${ready ? "changed" : "warning"}">${ready ? "Ready" : "Not ready"}</span>
        ${detail ? `<span class="export-status-detail">${escapeHtml(detail)}</span>` : ""}
      </div>`;
    }).join("");
  }

  global.ExportStatus = Object.freeze({ html });
})(window);
