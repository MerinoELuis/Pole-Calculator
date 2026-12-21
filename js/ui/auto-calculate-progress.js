(function (global) {
  "use strict";

  function create({ els, getCancelRequested = () => false }) {
    function update(visible, detail = {}) {
      if (!els.autoCalculateOverlay) return;
      els.autoCalculateOverlay.classList.toggle("hidden", !visible);
      document.body.classList.toggle("auto-calculate-running", visible);
      els.autoCalculateBtn?.setAttribute("aria-busy", String(visible));
      els.cancelAutoCalculateBtn?.classList.toggle("hidden", !visible);
      if (!visible) {
        if (els.cancelAutoCalculateBtn) {
          els.cancelAutoCalculateBtn.disabled = false;
          els.cancelAutoCalculateBtn.textContent = "Cancel";
        }
        return;
      }
      const cancelRequested = getCancelRequested();
      if (els.cancelAutoCalculateBtn) {
        els.cancelAutoCalculateBtn.disabled = cancelRequested;
        els.cancelAutoCalculateBtn.textContent = cancelRequested ? "Canceling..." : "Cancel";
      }
      const progress = Math.max(0, Math.min(100, Math.round(Number(detail.progress) || 0)));
      if (els.autoCalculateProgressBar) {
        els.autoCalculateProgressBar.value = progress;
        els.autoCalculateProgressBar.textContent = `${progress}%`;
      }
      if (els.autoCalculateProgressPercent) els.autoCalculateProgressPercent.textContent = `${progress}%`;
      let message = "Preparing pole data...";
      if (detail.phase === "canceling") message = "Canceling and restoring the previous state...";
      else if (detail.phase === "pole" || detail.phase === "candidate") {
        const passText = `Pass ${detail.pass || 1} of ${detail.maxPasses || 1}`;
        const poleText = `Pole ${detail.poleIndex || 0} of ${detail.poleCount || 0}`;
        const candidateText = detail.phase === "candidate" && detail.candidateCount
          ? ` · Candidate ${detail.candidateIndex} of ${detail.candidateCount}` : "";
        message = `${passText} · ${poleText}${detail.poleId ? ` · ${detail.poleId}` : ""}${candidateText}`;
      } else if (detail.phase === "complete") message = "Finalizing results...";
      if (els.autoCalculateProgressText) els.autoCalculateProgressText.textContent = message;
    }
    return Object.freeze({ update });
  }

  global.AutoCalculateProgress = Object.freeze({ create });
})(window);
