(function (global) {
  "use strict";

  // Compatibility adapter: JSON export preserves the established enumerable
  // fields while the calculation/debug views read canonical AppStore values.
  const S = () => global.AppStore;
  const H = () => global.HeightUtils;

  function downloadJson(filename, data) {
    const blob = new Blob([JSON.stringify(data, null, 2)], { type: "application/json;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  function safeJobFilePart(value) {
    const raw = String(value || "pole_job")
      .replace(/\.(?:json|xlsx?|xlsm|csv)$/i, "")
      // Strip an existing calculator/export suffix first so a preceding date
      // becomes the end of the job name and can be removed consistently.
      .replace(/_(?:Pole_Calculator|AutoProposed|Debug)$/i, "")
      .replace(/^excel[_\-\s]*/i, "")
      .replace(/[_\-\s]*20\d{2}[-_]\d{2}[-_]\d{2}$/i, "")
      .trim();
    return (raw || "pole_job")
      .replace(/[<>:"/\\|?*\u0000-\u001F]+/g, "_")
      .replace(/\s+/g, "_");
  }

  function normalizedOwner(value) {
    return String(value || "")
      .replace(/^communication\s*>\s*/i, "")
      .replace(/century\s*link/g, "centurylink")
      .trim()
      .toLowerCase();
  }

  function multipleWireOwnerGroups(state) {
    const groups = new Map();
    Object.values(state.spanComms || {}).forEach(row => {
      const key = [row.spanId, row.poleId, normalizedOwner(S().getOwnerCanonical?.(row) || row.ownerBase || row.owner)].join(" | ");
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push({ owner: row.owner, wireId: row.wireId || "", existingHOA: row.existingHOA || "", midspan: row.midspan || "" });
    });
    return Array.from(groups.entries())
      .filter(([, rows]) => rows.length > 1)
      .map(([identity, rows]) => ({ identity, count: rows.length, rows }));
  }

  // This mirrors the movement formula used by calculations.js and records each
  // input next to its matched remote comm. The debug file therefore shows when
  // a duplicated/stale row or an unexpected remote match changes the result.
  function midspanDebugRow(row) {
    const span = S().getSpan(row.spanId);
    const remote = global.Calculations.findRemoteComm(
      row.spanId,
      row.poleId,
      S().getOwnerCanonical?.(row) || row.ownerBase || row.owner,
      row.wireId || "",
      row
    );
    const localExisting = H().parseHeight(row.existingHOA || "");
    const localEffectiveText = global.Calculations.getEffectiveCommHOA(row);
    const localEffective = H().parseHeight(localEffectiveText);
    const remoteExisting = H().parseHeight(remote?.existingHOA || "");
    const remoteEffectiveText = remote ? global.Calculations.getEffectiveCommHOA(remote) : "";
    const remoteEffective = H().parseHeight(remoteEffectiveText);
    const importedText = row.midspan || row.ocalcMS || "";
    const imported = H().parseHeight(importedText);
    const localAdjustment = localExisting !== null && localEffective !== null ? (localEffective - localExisting) / 2 : 0;
    const remoteAdjustment = remoteExisting !== null && remoteEffective !== null ? (remoteEffective - remoteExisting) / 2 : 0;
    const expected = imported !== null ? Math.round(imported + localAdjustment + remoteAdjustment) : null;

    return {
      identity: {
        spanId: row.spanId,
        poleId: row.poleId,
        owner: row.owner,
        ownerBase: S().getOwnerCanonical?.(row) || row.ownerBase || "",
        wireId: row.wireId || "",
        wireIndex: row.wireIndex || ""
      },
      span: span ? { fromPole: span.fromPole, toPole: span.toPole, type: S().getSpanRelation?.(span) || span.type || "" } : null,
      local: {
        existingHOA: row.existingHOA || "",
        hoaChange: row.existingHOAChange || "",
        otherHOA: row.otherHOA || "",
        effectiveHOA: localEffectiveText || "",
        halfMovement: H().formatHeight(localAdjustment),
        halfMovementInches: localAdjustment
      },
      remoteMatch: remote ? {
        spanId: remote.spanId,
        poleId: remote.poleId,
        owner: remote.owner,
        wireId: remote.wireId || "",
        existingHOA: remote.existingHOA || "",
        hoaChange: remote.existingHOAChange || "",
        otherHOA: remote.otherHOA || "",
        effectiveHOA: remoteEffectiveText || "",
        halfMovement: H().formatHeight(remoteAdjustment),
        halfMovementInches: remoteAdjustment
      } : null,
      midspan: {
        imported: importedText,
        expectedFromFormula: expected === null ? "" : H().formatHeight(expected),
        storedCalculated: row.calculatedMidspan || "",
        displayed: global.Calculations.displayMidspanForComm(row) || "",
        formula: "imported + (local change / 2) + (remote change / 2)"
      },
      flagging: {
        status: row.flaggingStatus || "",
        message: row.flaggingMessage || ""
      }
    };
  }

  function movementDebugRow(row) {
    const existing = H().parseHeight(row.existingHOA || "");
    const effectiveText = global.Calculations.getEffectiveCommHOA(row);
    const effective = H().parseHeight(effectiveText);
    const difference = existing !== null && effective !== null ? effective - existing : null;
    const detail = midspanDebugRow(row);
    return {
      identity: detail.identity,
      span: detail.span,
      existingHOA: row.existingHOA || "",
      hoaChange: row.existingHOAChange || "",
      otherHOA: row.otherHOA || "",
      effectiveHOA: effectiveText || "",
      movement: difference === null ? "" : H().formatHeight(difference),
      movementInches: difference,
      movementSource: row.autoCalcStatus || "MANUAL",
      midspanContribution: difference === null ? "" : H().formatHeight(difference / 2),
      midspanContributionInches: difference === null ? null : difference / 2,
      midspan: detail.midspan,
      remoteMatch: detail.remoteMatch,
      flagging: detail.flagging
    };
  }

  function exportJson() {
    global.Calculations.recalculateAll();
    const state = S().getState();
    const date = new Date().toISOString().slice(0, 10);
    downloadJson(`pole-calculator-data-${date}.json`, {
      app: "pole-calculator",
      exportedAt: new Date().toISOString(),
      version: state.version || S().CURRENT_VERSION,
      state
    });
  }

  /** Recalculates and downloads full state plus midspan diagnostic traces. */
  function exportDebugJson(saveDiagnostics = null, loadDiagnostics = null) {
    if (String(global.AppDeploymentVersion?.source || "development").toLowerCase() === "github-pages") return;
    global.Calculations.recalculateAll();
    const state = S().getState();
    const jobName = safeJobFilePart(state.jobName || state.importedFileName || "pole_job");
    const spanComms = Object.values(state.spanComms || {});
    downloadJson(`${jobName}_Debug.json`, {
      app: "pole-calculator",
      exportType: "calculation-debug",
      exportedAt: new Date().toISOString(),
      sourceFile: state.importedFileName || "",
      saveDiagnostics: saveDiagnostics ? JSON.parse(JSON.stringify(saveDiagnostics)) : null,
      loadDiagnostics: loadDiagnostics ? JSON.parse(JSON.stringify(loadDiagnostics)) : null,
      summary: {
        poles: Object.keys(state.poles || {}).length,
        spans: Object.keys(state.spans || {}).length,
        spanComms: spanComms.length,
        spanPower: Object.keys(state.spanPower || {}).length,
        multipleWiresPerOwner: multipleWireOwnerGroups(state),
        lastExcelUpdate: state.updateDiagnostics || null
      },
      autoCalculateTrace: global.AutoCalculateSolver?.getDebugTrace?.() || null,
      performanceTrace: global.PoleCalcPerformance?.snapshot?.() || null,
      undoTrace: global.AppUndoTrace?.getTrace?.() || [],
      movementTrace: spanComms
        .filter(row => row.existingHOAChange || row.otherHOA || row.autoCalcStatus)
        .map(movementDebugRow),
      midspanCalculations: spanComms.map(midspanDebugRow),
      state
    });
  }

  /** @namespace ProjectExport */
  global.ProjectExport = {
    exportJson,
    exportDebugJson,
    downloadJson
  };
})(window);
