(function (global) {
  "use strict";

  // app.js coordinates the browser UI: binding controls, dispatching edits,
  // persistence, and refreshing affected poles after recalculation.
  const S = global.AppStore;
  const H = global.HeightUtils;
  let mergeImportedUpdate, logExcelUpdateChanges;
  let poleActionHandlers = null;
  let history = null;
  let persistence = null;
  let mobileKeyboard = null;
  let themeControl = null;
  let fiberTabRenderer = null;
  let plaExistingRenderer = null;

  const poleResolutionOf = pole => S.getPoleResolution(pole);
  const ownerCanonicalOf = row => S.getOwnerCanonical(row);
  const ownerImportedOf = row => S.getOwnerImported(row);
  const spanRelationOf = span => S.getSpanRelation(span);

  const els = {};
  let poleNavigation = null;
  let spanLabel, shortSpanLabel, spanLengthDisplay, poleLink, displayMidspan, displayDecimalFeetInput, connectedSpansSorted, spanColorClass, spanRowClasses, spanChip, spanColorDot, commOwnerLabel, normalizedHeightLabel, commGroupKey, spanHasRealMidspan, isSpanEligibleForProposed, proposedSpansForPole, groupedCommsForPole, commMidspanEntries, renderCommSpanRefs, renderCommServiceDropValues, renderCommDownGuyValues, renderCommTransferValues, renderCommResagValues, renderCommMidspanValues, renderCommMaxHeightAtMSValues, renderCommRemoteValues, renderCommFlagging, poleIdsForSpan, affectedPoleIdsForElement, bindScrollLinks, replacePoleCard, renderAffectedPoles, noteList, commMidspanNote, poleClearanceNote, spanSideClearanceNote, renderMidspanClearanceStatus, renderCombinedSpanFlagging, renderCommHoaChangeValues, renderCommOtherHoaValues, renderClearanceStatus, renderClearanceSettings, updateAutoCalculateButtonState, updateFollowProposedButtonState, renderPoleClassResults, poleClassSeverity, reviewStatusBadge, renderReviewCheck, renderExcelReviewTabWarning, updateExcelReviewWarningActions, renderExcelReviewResults, setAllExcelReviewWarningsIgnored, hasCriticalPoleHeightIssue, renderPoleClassTabWarning, poleClassRowClass, renderPoleClassStatus, renderAnsiReferenceTable, renderActiveView, renderEnvironmentOptions, poleSummary, isSelfSupportingComm, poleHasProposed, poleFlaggingSummary, renderSummary, filteredPoles, renderPoleListItem, renderPoleLists, renderMRText, formatExistingViolationsText, renderMidamPreMoveViolations, renderPoleActions, renderPoleEditableHeader, renderSpanProposedTable, renderManualProposedSpanStarter, renderCommMovementTable, renderPowerTable, renderEquipmentTable, renderPoleWorkspace, renderAllPolesWorkspace;
  const editableInputTimers = new Map();
  const SPAN_COLOR_CLASS_COUNT = 10;
  let autoCalculateRunning = false;
  let autoCalculateCancelRequested = false;


  function qs(id) { return document.getElementById(id); }

  function renderDeploymentVersion() {
    if (!els.deploymentVersion) return;
    const build = global.AppDeploymentVersion || {};
    const version = String(build.version || "unknown").trim() || "unknown";
    const branch = String(build.branch || "").trim();
    const deployedAt = String(build.deployedAt || "").trim();
    // Keep the visible badge focused on the numeric application version. Build
    // and deployment details remain available in the tooltip without exposing
    // local/development labels in either the desktop or GitHub Pages UI.
    els.deploymentVersion.textContent = `Version ${version}`;
    const details = [
      `Version: ${version}`,
      build.commit ? `Commit: ${build.commit}` : "",
      branch ? `Branch: ${branch}` : "",
      deployedAt ? `Deployed: ${deployedAt}` : "",
      build.runId ? `GitHub Actions run: ${build.runId}` : ""
    ].filter(Boolean).join("\n");
    if (details) els.deploymentVersion.title = details;
  }

  function escapeHtml(value) {
    return String(value ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#039;");
  }

  function toast(message, type = "info") {
    if (!els.toastHost) return;
    const div = document.createElement("div");
    div.className = `toast ${type}`;
    div.textContent = message;
    els.toastHost.appendChild(div);
    setTimeout(() => div.remove(), 4200);
  }

  const autoCalculateProgress = global.AutoCalculateProgress.create({ els, getCancelRequested: () => autoCalculateCancelRequested });
  const setAutoCalculateProgress = autoCalculateProgress.update;

  function setPoleIndexOpen(open) {
    poleNavigation?.setOpen(open);
  }

  function updateMobileKeyboardToggle() { mobileKeyboard?.updateToggle(); }
  function setMobileKeyboardEnabled(enabled) { mobileKeyboard?.setEnabled(enabled); }
  function setMobileHeightKeyboardOpen(open, input) { mobileKeyboard?.setOpen(open, input); }
  function bindMobileHeightKeyboard() { mobileKeyboard?.bind(); }
  function isMobileHeightKeyboardViewport() { return Boolean(mobileKeyboard?.isViewport()); }

  function updatePoleIndexToggleVisibility() {
    poleNavigation?.updateToggleVisibility();
  }

  const { openAppDialog, confirmInApp } = global.AppDialogs.create(escapeHtml);
  const commPairingDialog = global.CommPairingDialogModule.create({
    S,
    H,
    getCalculations: () => global.Calculations,
    openAppDialog,
    escapeHtml
  });

  function cloneCurrentState() {
    return JSON.parse(JSON.stringify(S.getState()));
  }

  let reviewTimer;
  let fileOperation = false;

  function refreshPendingReview() {
    const review = global.ExcelReview.getReviewState();
    if (!review.pending || autoCalculateRunning) return;
    clearTimeout(reviewTimer);
    try {
      renderExcelReviewTabWarning(global.ExcelReview.runReview());
    } catch (error) {
      console.error(error);
      toast("Excel Review could not refresh. Check the data and re-run Review.", "error");
    }
  }

  function invalidateReview() {
    const review = global.ExcelReview.getReviewState();
    if (!review.reviewedAt || !S.getState().excelReviewSource?.collection?.rows?.length) return;
    review.pending = true;
    renderExcelReviewTabWarning(review);
    clearTimeout(reviewTimer);
    reviewTimer = setTimeout(refreshPendingReview, 400);
  }

  function recordUndoSnapshot({ affectsReview = true } = {}) {
    history?.recordUndoSnapshot();
    if (affectsReview) invalidateReview();
  }
  function undoLastAction(source = "Ctrl+Z") { history?.undoLastAction(source); }
  function redoLastAction(source = "Ctrl+Y") { history?.redoLastAction(source); }

  function safeJobFilePart(value) {
    return global.AppPersistence.safeJobFilePart(value);
  }

  ({ mergeImportedUpdate, logExcelUpdateChanges } = global.UpdateDataReconciler.create({ S, ownerCanonicalOf, safeJobFilePart }));

  function savePayload() { return persistence?.savePayload(); }
  function serializedSavePayload() { return persistence?.serializedSavePayload() || ""; }
  function textEditor(element) {
    return element?.isContentEditable || element?.matches?.('textarea, input:not([type]), input[type="text"], input[type="number"], input[type="search"], input[type="tel"]');
  }

  async function withFileOperation(run) {
    if (fileOperation || autoCalculateRunning) {
      toast("Please finish the current operation first.", "warning");
      return false;
    }
    if (textEditor(document.activeElement)) document.activeElement.blur();
    fileOperation = true;
    try { return await run(); }
    finally { fileOperation = false; }
  }

  function saveLocalFile() {
    return withFileOperation(() => {
      const invalid = document.querySelector('.height-input[aria-invalid="true"], .decimal-height-input[aria-invalid="true"]');
      if (invalid) {
        toast("Correct the invalid height before saving.", "warning");
        invalid.focus();
        return false;
      }
      return persistence.saveLocalFile();
    });
  }
  function loadLocalFile() { return withFileOperation(() => persistence.loadLocalFile()); }
  function markDirty() { persistence?.markDirty(); }
  function markClean(serialized = "") { persistence?.markClean(serialized); }
  function updateSaveButtonState() { persistence?.updateSaveButtonState(); }

  function wireEditableEvents(root) {
    root.querySelectorAll("input[data-scope], textarea[data-scope], select[data-scope]").forEach(input => {
      if (input.classList.contains("height-input") || input.classList.contains("decimal-height-input")) {
        const decimal = input.classList.contains("decimal-height-input");

        // Feet/inch notation needs apostrophes and quotes, so use the normal
        // keyboard instead of Samsung's numeric-only layout.
        input.setAttribute("inputmode", isMobileHeightKeyboardViewport() ? "none" : "text");
        input.setAttribute("enterkeyhint", "next");
        input.addEventListener("focus", () => setMobileHeightKeyboardOpen(true, input));
        input.addEventListener("blur", () => {
          if (!mobileKeyboard?.ownsInput(input)) return;
          global.setTimeout(() => {
            if (document.activeElement !== input && !els.mobileHeightKeyboard?.contains(document.activeElement)) {
              setMobileHeightKeyboardOpen(false);
            }
          }, 0);
        });
        input.addEventListener("input", () => {
          // Do not strip letters or commas into a different, valid number.
          if (decimal && input.value.includes(",")) input.value = input.value.replace(",", ".");
          const invalid = Boolean(input.value.trim()) && Boolean(H.heightError(input.value));
          input.classList.toggle("invalid", invalid);
          input.setAttribute("aria-invalid", String(invalid));
        });
      }
      if (input.classList.contains("pole-mr-editor")) {
        // Capture one undo point when a new editing session starts. The input
        // handler updates MR in place, so the textarea keeps focus while the
        // operator writes a multiline UG/PCO instruction.
        input.addEventListener("focus", () => { delete input.dataset.undoCaptured; });
      }
      input.addEventListener("input", handleEditableInput);
      input.addEventListener("change", handleEditableChange);
      input.addEventListener("blur", handleEditableBlur);
      if (input.tagName !== "TEXTAREA") {
        input.addEventListener("keydown", event => {
          if (event.key === "Enter") {
            event.preventDefault();
            handleEditableBlur(event);
            handleEditableChange(event);
          }
        });
      }
    });
  }

  function bindLocalActions(root) {
    return poleActionHandlers?.(root);
  }

  function updateCommGroupField(poleId, groupKey, field, value) {
    if (!["existingHOA", "existingHOAChange", "otherHOA", "otherHOAActive", "transferToNewPole", "pofActive"].includes(field)) return [poleId].filter(Boolean);
    const nextValue = ["transferToNewPole", "otherHOAActive", "pofActive"].includes(field) ? Boolean(value) : value;
    const affected = new Set([poleId].filter(Boolean));
    const rows = S.getSpanCommsForPole(poleId).filter(sc => commGroupKey(sc) === groupKey);
    if (field === "otherHOAActive") {
      // Turning Other HOA off restores the original grouped behavior. Keep the
      // first entered per-span value as the shared HOA Change so disabling the
      // option never leaves the group with divergent heights.
      const sharedHOA = rows.map(row => String(row.existingHOAChange || "").trim()).find(Boolean) || "";
      rows.forEach(sc => {
        global.Calculations.updateSpanCommField(sc.spanId, sc.poleId, sc.owner, sc.wireId || "", field, nextValue, true);
        if (!nextValue) {
          global.Calculations.updateSpanCommField(sc.spanId, sc.poleId, sc.owner, sc.wireId || "", "existingHOAChange", sharedHOA, true);
        }
        poleIdsForSpan(sc.spanId).forEach(id => affected.add(id));
      });
      return Array.from(affected);
    }
    rows.forEach(sc => {
        // SpanComm remains the persistence unit, but a comm-level field must
        // be identical on every relationship represented by this table row.
        global.Calculations.updateSpanCommField(sc.spanId, sc.poleId, sc.owner, sc.wireId || "", field, nextValue, true);
        poleIdsForSpan(sc.spanId).forEach(id => affected.add(id));
    });
    return Array.from(affected);
  }

  function defaultSpanForNewComm(poleId) {
    return connectedSpansSorted(poleId)[0] || null;
  }

  async function addCommToPole(poleId) {
    const values = await openAppDialog({
      title: "Add Comm",
      fields: [
        { name: "owner", label: "Owner / Comm" },
        { name: "existingHOA", label: "Existing HOA" }
      ],
      confirmLabel: "Add Comm"
    });
    const owner = values?.owner?.trim();
    if (!owner) return;
    const existingHOA = values.existingHOA || "";
    const span = defaultSpanForNewComm(poleId);
    if (!span) return toast("That pole has no spans to associate with this comm.", "warning");
    recordUndoSnapshot();
    const wireId = `manual-${Date.now()}`;
    S.upsertComm(poleId, owner, existingHOA, "", { ownerCanonical: owner, ownerDisplay: owner, ownerImported: owner, wireId });
    S.upsertSpanComm({ spanId: span.spanId, poleId, owner, ownerCanonical: owner, ownerDisplay: owner, ownerImported: owner, existingHOA, wireId });
    renderAffectedPoles([poleId, S.getOtherPoleId(span, poleId)]);
  }

  async function editCommSpans(poleId, groupKey) {
    const group = groupedCommsForPole(poleId).find(item => item.key === groupKey);
    if (!group) return;
    const spans = connectedSpansSorted(poleId);
    if (!spans.length) return toast("That pole has no available spans.", "warning");
    const spanValues = await openAppDialog({
      title: "Edit Comm Spans",
      description: group.owner,
      fields: [{
        name: "spanIds",
        label: "Spans",
        type: "checkbox-list",
        options: spans.map(span => ({
          value: span.spanId,
          label: shortSpanLabel(span),
          checked: group.rows.some(row => row.spanId === span.spanId)
        }))
      }],
      confirmLabel: "Continue"
    });
    if (!spanValues) return;
    const selected = new Set(spanValues.spanIds || []);
    if (!selected.size) return;
    recordUndoSnapshot();

    group.rows.forEach(row => {
      if (!selected.has(row.spanId)) S.removeSpanComm(row.spanId, row.poleId, row.owner, row.wireId || "");
    });

    for (const span of spans.filter(item => selected.has(item.spanId))) {
      const existing = group.rows.find(row => row.spanId === span.spanId);
      const midspanValues = await openAppDialog({
        title: "Midspan",
        description: shortSpanLabel(span),
        fields: [{ name: "midspan", label: "Midspan", value: existing?.midspan || "" }],
        confirmLabel: "Save"
      });
      const midspan = midspanValues ? midspanValues.midspan : (existing?.midspan || "");
      if (existing) {
        global.Calculations.updateSpanCommField(existing.spanId, existing.poleId, existing.owner, existing.wireId || "", "midspan", midspan);
        continue;
      }
      const wireId = `manual-${Date.now()}-${span.spanId}`;
      S.upsertSpanComm({
        spanId: span.spanId,
        poleId,
        owner: group.rows[0].owner,
        ownerCanonical: S.getOwnerCanonical?.(group.rows[0]) || group.rows[0].owner,
        ownerDisplay: S.getOwnerDisplay?.(group.rows[0]) || group.rows[0].owner,
        ownerImported: S.getOwnerImported?.(group.rows[0]) || group.rows[0].owner,
        existingHOA: group.existingHOA,
        existingHOAChange: group.existingHOAChange || "",
        serviceDrop: Boolean(group.rows[0].serviceDrop),
        downGuy: Boolean(group.rows[0].downGuy),
        transferToNewPole: group.rows.some(row => row.transferToNewPole),
        resagServiceDrop: false,
        midspan,
        wireId
      });
    }
    renderAffectedPoles([poleId]);
  }

  async function copyCommGroup(poleId, groupKey) {
    const group = groupedCommsForPole(poleId).find(item => item.key === groupKey);
    if (!group?.rows?.length) return;

    const values = await openAppDialog({
      title: "Duplicate Comm at New Height",
      description: `${group.owner} · current HOA ${group.existingHOA || "not set"}`,
      fields: [{ name: "existingHOA", label: "New Existing HOA", placeholder: "e.g. 18'6\"" }],
      confirmLabel: "Duplicate"
    });
    if (!values) return;
    const newHeightInches = H.parseHeight(values.existingHOA || "");
    if (newHeightInches === null) return toast("Enter a valid new comm height.", "warning");
    const heightError = H.heightError(values.existingHOA);
    if (heightError) return toast(heightError, "warning");
    const sameOwnerAtHeight = groupedCommsForPole(poleId).some(candidate => (
      candidate.owner.toLowerCase() === group.owner.toLowerCase()
      && H.parseHeight(candidate.existingHOA || "") === newHeightInches
    ));
    if (sameOwnerAtHeight) {
      return toast("That owner already has a comm at this height. Choose a different height to keep the copy separate.", "warning");
    }
    const newExistingHOA = H.formatHeight(newHeightInches);

    recordUndoSnapshot();
    const copiedWireIds = new Map();
    const occupiedWireIds = new Set(Object.values(S.getState().spanComms || {}).map(row => row.wireId).filter(Boolean));
    let nextId = 1;
    const newWireIdFor = row => {
      const sourceKey = row.wireId ? `wire:${row.wireId}` : `row:${row.spanId}:${nextId}`;
      if (copiedWireIds.has(sourceKey)) return copiedWireIds.get(sourceKey);
      let wireId = "";
      do {
        wireId = `manual-copy-${Date.now()}-${nextId++}`;
      } while (occupiedWireIds.has(wireId));
      occupiedWireIds.add(wireId);
      copiedWireIds.set(sourceKey, wireId);
      return wireId;
    };

    const affectedPoles = new Set([poleId]);
    group.rows.forEach(row => {
      const ownerCanonical = S.getOwnerCanonical?.(row) || row.ownerCanonical || row.ownerBase || row.owner || group.owner;
      const ownerDisplay = S.getOwnerDisplay?.(row) || row.ownerDisplay || row.owner || group.owner;
      const ownerImported = S.getOwnerImported?.(row) || row.ownerImported || row.rawOwner || "";
      const wireId = newWireIdFor(row);

      S.upsertComm(poleId, ownerDisplay, newExistingHOA, row.notes || "", {
        ownerCanonical,
        ownerDisplay,
        ownerImported,
        existingHOAChange: "",
        otherHOA: row.otherHOA || "",
        pofActive: Boolean(row.pofActive),
        unknownOwner: Boolean(row.unknownOwner),
        size: row.size || "",
        wireId
      });
      S.upsertSpanComm({
        ...row,
        poleId,
        owner: ownerDisplay,
        ownerCanonical,
        ownerDisplay,
        ownerImported,
        wireId,
        existingHOA: newExistingHOA,
        existingHOAChange: "",
        wireIndex: "",
        isEndpointPlaceholder: false,
        remotePoleId: "",
        remoteHOA: "",
        manualRemoteMatch: null,
        midspanMatchStatus: "",
        calculatedMidspan: "",
        msProposed: "",
        finalMidspan: "",
        clearanceMSStatus: "",
        clearanceMSMessage: "",
        clearanceMSIssue: false,
        pendingMidspanFinal: "",
        clearanceFixReadyAt: 0,
        flaggingStatus: "",
        flaggingMessage: "",
        autoCalcStatus: "",
        autoCalcMessage: ""
      });
      poleIdsForSpan(row.spanId).forEach(id => affectedPoles.add(id));
    });

    renderAffectedPoles(Array.from(affectedPoles));
    markDirty();
    toast(`Comm duplicated at ${newExistingHOA} on this pole.`, "success");
  }

  async function editCommPairing(poleId, warningIndex = null) {
    const values = await commPairingDialog.open(poleId, warningIndex);
    if (!values?.length) return;
    recordUndoSnapshot();
    const affectedPoles = new Set([poleId]);
    for (const { otherPoleId, spanId, pairs } of values) {
      const result = global.Calculations.setCommRemoteMatchPairs(poleId, otherPoleId, "", pairs, "", spanId);
      if (!result.ok) return toast(result.reason || "Cable matches could not be saved.", "warning");
      affectedPoles.add(otherPoleId);
    }
    renderAffectedPoles(Array.from(affectedPoles));
    markDirty();
    toast("Cable matches saved. Midspans recalculated.", "success");
  }
  async function deleteCommGroup(poleId, groupKey) {
    const group = groupedCommsForPole(poleId).find(item => item.key === groupKey);
    if (!group || !(await confirmInApp("Delete Comm", `Delete ${group.owner}?`))) return;
    recordUndoSnapshot();
    group.rows.forEach(row => S.removeSpanComm(row.spanId, row.poleId, row.owner, row.wireId || ""));
    renderAffectedPoles([poleId]);
  }

  async function deleteSpanPower(powerKey, poleId, spanId) {
    if (!powerKey) return;
    const row = S.getSpanPowerForPole(poleId).find(item => item.key === powerKey);
    if (!row) return;
    const label = row.label || "power wire";
    if (!(await confirmInApp("Delete Imported Power", `Delete this ${label} power row?`))) return;
    recordUndoSnapshot();
    S.removeSpanPower(powerKey);
    const span = S.getSpan(spanId);
    const affected = [poleId, span ? S.getOtherPoleId(span, poleId) : ""].filter(Boolean);
    renderAffectedPoles(affected);
    markDirty();
  }

  async function deletePowerEquipment(poleId, equipmentIndex) {
    const row = S.getPole(poleId)?.metadata?.powerEquipment?.[Number(equipmentIndex)];
    if (!row) return;
    const label = row.type || row.category || "equipment";
    if (!(await confirmInApp("Delete Equipment", `Delete this ${label} row?`))) return;
    recordUndoSnapshot();
    S.removePowerEquipment(poleId, Number(equipmentIndex));
    renderAffectedPoles([poleId, ...S.getConnectedSpans(poleId).flatMap(span => [span.fromPole, span.toPole]).filter(Boolean)]);
    markDirty();
  }

  function hidePole(poleId) {
    if (!S.getPole(poleId)) return;
    recordUndoSnapshot();
    const hidden = new Set(S.getState().ui.hiddenPoleIds || []);
    hidden.add(poleId);
    S.getState().ui.hiddenPoleIds = Array.from(hidden);
    S.getState().ui.revealedUnknownPoleIds = (S.getState().ui.revealedUnknownPoleIds || []).filter(id => id !== poleId);
    if (S.getState().selectedPoleId === poleId) S.getState().selectedPoleId = "";
    refreshWorkspace();
    toast(`${poleId} hidden. Select it in the Pole Index to show it again.`, "success");
  }

  async function deletePole(poleId) {
    const pole = S.getPole(poleId);
    if (!pole) return;
    const spans = S.getConnectedSpans(poleId).length;
    const comms = groupedCommsForPole(poleId).length;
    const confirmed = await confirmInApp(
      "Delete Pole",
      `Delete ${poleId}, its ${spans} connected span${spans === 1 ? "" : "s"}, and ${comms} comm${comms === 1 ? "" : "s"}? This can be undone with Ctrl+Z.`,
      "Delete Pole"
    );
    if (!confirmed) return;

    recordUndoSnapshot();
    S.removePole(poleId);
    render();
    toast(`${poleId} deleted.`, "success");
  }

  async function deleteCommSpan(spanId, poleId, owner, wireId = "") {
    if (!spanId || !poleId || !owner) return;
    if (!(await confirmInApp("Delete Span", "Delete only this span from the comm?"))) return;
    recordUndoSnapshot();
    S.removeSpanComm(spanId, poleId, owner, wireId || "");
    renderAffectedPoles([poleId, ...poleIdsForSpan(spanId)]);
  }

  async function clearCommMidspan(spanId, poleId, owner, wireId = "") {
    if (!spanId || !poleId || !owner) return;
    if (!(await confirmInApp("Clear Midspan", "Clear only this midspan and keep the span?"))) return;
    recordUndoSnapshot();
    global.Calculations.clearSpanCommMidspan(spanId, poleId, owner, wireId || "");
    renderAffectedPoles([poleId, ...poleIdsForSpan(spanId)]);
  }


  function handleEditableInput(event) {
    const el = event.currentTarget;
    if (!el) return;
    if (el.classList.contains("ug-span-mr-editor")) {
      if (!el.dataset.undoCaptured) {
        recordUndoSnapshot();
        el.dataset.undoCaptured = "true";
      }
      const poleId = el.dataset.pole || "";
      S.updatePoleField(poleId, "ugSpanMRText", el.value);
      S.updatePoleField(poleId, "ugSpanMRSpanId", "MULTI");
      global.MRLogic.updateUGSpanReasonsFromMRText?.(poleId, el.value);
      const affectedPoleIds = global.MRLogic.generateMRForUGChange?.(poleId) || [poleId];
      affectedPoleIds.filter(id => id !== poleId).forEach(replacePoleCard);
      const generated = S.getState().mr.find(item => item.poleId === poleId)?.text || "";
      const output = el.closest("[data-pole-card]")?.querySelector(".mr-output");
      if (output) output.textContent = generated;
      markDirty();
      return;
    }
    if (el.classList.contains("pole-mr-editor")) {
      if (!el.dataset.undoCaptured) {
        recordUndoSnapshot();
        el.dataset.undoCaptured = "true";
      }
      const poleId = el.dataset.pole || "";
      S.updatePoleField(poleId, el.dataset.field, el.value);
      if (el.dataset.field === "ugSpanMRText") {
        S.updatePoleField(poleId, "ugSpanMRSpanId", S.getPole(poleId)?.ugSpanId || "ALL");
      }
      const affectsUGConnections = ["ugMRText", "ugSpanId", "ugSpanMRText", "ugReason"].includes(el.dataset.field);
      const affectedPoleIds = affectsUGConnections
        ? (global.MRLogic.generateMRForUGChange?.(poleId) || [poleId])
        : (global.MRLogic.generateMRForPole(poleId), [poleId]);
      // Keep the active editor in place while refreshing adjacent cards. This
      // makes a changed UG reason appear on the previous pole's Forespan
      // without replacing the textarea under the user's cursor.
      affectedPoleIds.filter(id => id !== poleId).forEach(replacePoleCard);
      const generated = S.getState().mr.find(item => item.poleId === poleId)?.text || "";
      const output = el.closest("[data-pole-card]")?.querySelector(".mr-output");
      if (output) output.textContent = generated;
      markDirty();
      return;
    }
    if (el.tagName === "TEXTAREA" || el.tagName === "SELECT") return;
  }

  function handleEditableBlur(event) {
    const el = event.currentTarget;
    if (el.classList.contains("decimal-height-input")) {
      if (!el.value) {
        el.classList.remove("invalid");
        return;
      }
      if (H.heightError(el.value)) {
        el.classList.add("invalid");
        return;
      }
      el.classList.remove("invalid");
      return;
    }

    if (!el.classList.contains("height-input")) return;
    if (!el.value) {
      el.classList.remove("invalid");
      return;
    }
    if (H.heightError(el.value)) {
      el.classList.add("invalid");
      return;
    }
    el.classList.remove("invalid");
  }

  // Replacing an input on Enter can synchronously fire its native change.
  const committingInputs = new WeakSet();
  function handleEditableChange(event) {
    const input = event.currentTarget;
    if (committingInputs.has(input)) return;
    committingInputs.add(input);
    try {
      commitEditableChange(event);
    } finally {
      committingInputs.delete(input);
    }
  }

  function applyPlaExistingChanges(changes) {
    Object.entries(changes || {}).forEach(([poleId, fields]) => {
      const pole = S.getPole(poleId);
      if (!pole) return;
      const plaExisting = { ...(pole.metadata?.plaExisting || {}), ...fields };
      S.upsertPole({ ...pole, metadata: { ...(pole.metadata || {}), plaExisting } });
    });
    plaExistingRenderer?.render();
    markDirty();
  }

  function resetInsulatorSets() {
    recordUndoSnapshot();
    applyPlaExistingChanges(global.ExistingInsulators.clearSets(S.getState()));
  }

  function commitEditableChange(event) {
    const el = event.currentTarget;
    const scope = el.dataset.scope;
    const field = el.dataset.field;
    let value = el.type === "checkbox" ? el.checked : el.value;
    // Multiline UG/PCO editors persist on every input so the card is not
    // replaced while typing. Blur/change only closes that editing session.
    if (el.classList.contains("pole-mr-editor")) {
      delete el.dataset.undoCaptured;
      return;
    }
    if (el.matches(".height-input, .decimal-height-input") && value) {
      const parsed = H.parseHeight(value);
      const heightError = H.heightError(value);
      if (heightError) {
        el.classList.add("invalid");
        el.setAttribute("aria-invalid", "true");
        toast(heightError, "warning");
        return;
      }
      const compound = String(value).match(/\d\s*(?:['’´′]|ft|feet|foot)\s*(\d+(?:[.,]\d+)?)/i);
      if (compound && Number(compound[1].replace(",", ".")) >= 12) {
        toast("Check the inches entered. Height normalized to " + H.formatHeight(parsed) + ".", "warning");
      }
      if (el.classList.contains("decimal-height-input")) {
        value = String(value).replace(",", ".");
        if (!Number.isFinite(Number(value))) value = String(H.heightToDecimalFeet(value));
      } else value = H.formatHeight(parsed);
      el.value = value;
      el.setAttribute("aria-invalid", "false");
    }
    recordUndoSnapshot();

    if (scope === "plaExistingGlobal") {
      if (field !== "loadingPrincipal") return;
      S.updateSetting("plaExistingLoadingProfile", String(value || "").toUpperCase() === "LIGHT" ? "LIGHT" : "MEDIUM");
      plaExistingRenderer?.render();
      markDirty();
      return;
    }

    if (scope === "plaExistingSingleBolt") {
      S.updateSetting("plaExistingSingleBoltInline", value === "INLINE");
      plaExistingRenderer?.render();
      markDirty();
      return;
    }

    if (scope === "plaExistingInsulator") {
      const api = global.ExistingInsulators;
      applyPlaExistingChanges(field === "side"
        ? api.changesForSide(S.getState(), el.dataset.set || "", el.dataset.layer || "", String(value || ""))
        : api.changesForSet(S.getState(), el.dataset.set || "", field, String(value || "")));
      return;
    }

    if (scope === "plaExisting") {
      const pole = S.getPole(el.dataset.pole || "");
      if (!pole || !["yearInstalled", "windSpeedMph"].includes(field)) return;
      const plaExisting = { ...(pole.metadata?.plaExisting || {}) };
      plaExisting[field] = String(value || "").trim();
      S.upsertPole({
        ...pole,
        metadata: { ...(pole.metadata || {}), plaExisting }
      });
      plaExistingRenderer?.render();
      markDirty();
      return;
    }

    if (scope === "pole") {
      const previousProposed = field === "standaloneProposedHOA"
        ? H.parseHeight(S.getPole(el.dataset.pole)?.standaloneProposedHOA || "")
        : null;
      if (field === "lowPower") {
        const pole = S.getPole(el.dataset.pole);
        S.upsertPole({
          ...pole,
          lowPower: value,
          metadata: { ...(pole?.metadata || {}), lowPowerBaseline: value }
        });
      } else {
        S.updatePoleField(el.dataset.pole, field, value);
      }
      if (field === "ugSpanId" && String(value || "").toUpperCase() !== "ALL") {
        const pole = S.getPole(el.dataset.pole);
        if (pole && pole.ugSpanMRSpanId !== value) {
          S.updatePoleField(el.dataset.pole, "ugSpanMRSpanId", value);
          S.updatePoleField(
            el.dataset.pole,
            "ugSpanMRText",
            global.MRLogic.getDefaultUGSpanTemplate?.(pole) || ""
          );
        }
      }
      const nextProposed = field === "standaloneProposedHOA" ? H.parseHeight(value) : null;
      if (field === "standaloneProposedHOA"
        && (S.getState().settings?.autoMoveCommsToProposed === true
          || String(S.getState().settings?.autoMoveCommsToProposed).toLowerCase() === "true")
        && nextProposed !== null
        && nextProposed !== previousProposed) {
        global.AutoCalculateSolver?.applyProposedCommTarget?.(el.dataset.pole, nextProposed);
      }
    }

    if (scope === "equipment") {
      if (field === "raiseHeight" && value) {
        const row = S.getPole(el.dataset.pole)?.metadata?.powerEquipment?.[Number(el.dataset.equipmentIndex)];
        const source = H.parseHeight(row?.attachmentHeight || "");
        const target = H.parseHeight(value);
        if (source !== null && target !== null && target > source + 12) {
          value = H.formatHeight(source + 12);
          el.value = value;
          toast(`Streetlight Raise is limited to ${value} (1 foot maximum).`, "warning");
        } else if (source !== null && target !== null && target <= source) {
          value = "";
          el.value = "";
          toast("Streetlight New HOA must be above its Attachment Height.", "warning");
        }
      }
      S.updatePowerEquipmentField(el.dataset.pole, Number(el.dataset.equipmentIndex), field, value);
    }

    if (scope === "anchor") {
      S.updateAnchorField(
        el.dataset.pole,
        Number(el.dataset.anchorIndex),
        field,
        value,
        el.dataset.guyIndex === undefined ? null : Number(el.dataset.guyIndex)
      );
    }

    const restoreFocus = event.key === "Enter" || el.type === "checkbox" || el.tagName === "SELECT";
    if (scope === "proposedANC") {
      S.updateProposedANCField(
        el.dataset.pole,
        Number(el.dataset.proposedAncIndex),
        field,
        value
      );
      renderAffectedPoles([el.dataset.pole], el, restoreFocus);
      markDirty();
      return;
    }

    if (scope === "unitilNote") {
      global.UnitilNotes?.update(el.dataset.pole, el.dataset.note, field, value);
      renderAffectedPoles([el.dataset.pole], el, restoreFocus);
      markDirty();
      return;
    }

    if (scope === "spanSide") {
      if (field === "proposedHOA") {
        const side = S.getSpanSide(el.dataset.span, el.dataset.pole);
        if (side && global.Calculations.resolveAttachment?.(side).type === "NEW") side.proposedHOAManual = true;
      }
      const previousProposed = field === "proposedHOA"
        ? H.parseHeight(S.getSpanSide(el.dataset.span, el.dataset.pole)?.proposedHOA || "")
        : null;
      global.Calculations.updateSpanSideField(el.dataset.span, el.dataset.pole, field, value, field !== "proposedHOA");
      const nextProposed = field === "proposedHOA" ? H.parseHeight(value) : null;
      if (field === "proposedHOA"
        && (S.getState().settings?.autoMoveCommsToProposed === true
          || String(S.getState().settings?.autoMoveCommsToProposed).toLowerCase() === "true")
        && nextProposed !== null
        && nextProposed !== previousProposed) {
        global.AutoCalculateSolver?.applyProposedCommTarget?.(el.dataset.pole, nextProposed);
      }
    }

    if (scope === "span") {
      if (field === "environment") {
        global.Calculations.updateSpanField(el.dataset.span, "environment", value, true);
        global.Calculations.updateSpanField(
          el.dataset.span,
          "environmentClearance",
          S.defaultEnvironmentClearance ? S.defaultEnvironmentClearance(value) : "", true
        );
      } else {
        global.Calculations.updateSpanField(el.dataset.span, field, value, true);
      }
    }

    if (scope === "spanComm") {
      global.Calculations.updateSpanCommField(el.dataset.span, el.dataset.pole, el.dataset.owner, el.dataset.wireId || "", field, value, true);
    }

    if (scope === "commGroup") {
      const affected = updateCommGroupField(el.dataset.pole, el.dataset.groupKey || "", field, value);
      renderAffectedPoles(affected, el, restoreFocus);
      return;
    }

    if (scope === "spanPower") {
      S.updateSpanPowerField(el.dataset.powerKey || "", field, value);
    }

    if (scope === "settings") {
      S.updateSetting(field, value);
      if (["projectProfile", "metronetWI", "proposedOwner"].includes(field) && global.ExcelImport?.recalculatePoleClassCheck) {
        const settings = S.getState().settings || {};
        S.getState().poleClassChecks = (S.getState().poleClassChecks || [])
          .map(row => global.ExcelImport.recalculatePoleClassCheck({
            ...row,
            projectProfile: String(settings.projectProfile || "").toUpperCase(),
            metronetWI: String(settings.metronetWI || "").toUpperCase(),
            proposedOwner: String(settings.proposedOwner || "")
          }));
      }
    }

    if (scope === "attachmentSettings") {
      const settings = S.getState().settings || {};
      if (field === "attachmentMessengerSize") settings.attachmentMessengerSize = String(value || "").trim();
      if (field === "fiberSize" && el.dataset.fiber) {
        settings.fiberSizes = settings.fiberSizes && typeof settings.fiberSizes === "object" ? settings.fiberSizes : {};
        settings.fiberSizes[el.dataset.fiber] = String(value || "").trim();
      }
      updateSaveButtonState();
      return;
    }

    if (scope === "poleClassCheck") {
      const rows = S.getState().poleClassChecks || [];
      const index = Number(el.dataset.index);
      if (Number.isInteger(index) && rows[index]) {
        rows[index] = global.ExcelImport.recalculatePoleClassCheck({ ...rows[index], [field]: value });
      }
      renderPoleClassResults();
      calculatorDirty = true;
      markDirty();
      return;
    }

    const affectedPoleIds = affectedPoleIdsForElement(el, scope);
    if (scope === "settings") render();
    else renderAffectedPoles(affectedPoleIds, el, restoreFocus);
    if (scope === "anchor") markDirty();
  }

  function scrollToPole(poleId) {
    poleNavigation?.scrollToPole(poleId);
  }

  function selectPole(poleId) {
    poleNavigation?.selectPole(poleId);
  }

  let calculatorDirty = true;
  let fiberPoleListShown = false;

  function showActiveView() {
    renderActiveView();
    const view = S.getState().ui.activeView || "calculator";
    if (view === "poleClass") renderPoleClassResults();
    if (view === "plaExisting") plaExistingRenderer?.render();
    if (view === "excelReview") {
      refreshPendingReview();
      renderExcelReviewResults();
    }
    if (view === "fiber") {
      renderPoleLists();
      fiberPoleListShown = true;
      fiberTabRenderer?.render();
    }
    if (view === "calculator" && calculatorDirty) {
      renderClearanceSettings();
      renderPoleLists();
      renderAllPolesWorkspace();
      calculatorDirty = false;
      fiberPoleListShown = false;
    }
    if (view === "calculator" && fiberPoleListShown) {
      renderPoleLists();
      fiberPoleListShown = false;
    }
    updateAutoCalculateButtonState();
  }

  function refreshWorkspace() {
    calculatorDirty = true;
    S.withRelations(showActiveView);
  }

  function render({ recalculate = true } = {}) {
    const run = () => {
      if (recalculate) global.Calculations.recalculateAll();
      renderSummary();
      renderPoleClassTabWarning();
      renderExcelReviewTabWarning(global.ExcelReview.getReviewState());
      refreshWorkspace();
    };
    const performance = global.PoleCalcPerformance;
    if (!performance) return run();
    return performance.measure("ui.render", run, () => {
      const state = S.getState();
      return {
        poles: Object.keys(state.poles || {}).length,
        spans: Object.keys(state.spans || {}).length,
        activeView: state.ui?.activeView || ""
      };
    });
  }

  function installJob(candidate, { fromJson = false, updateFile = "", previous } = {}) {
    const undo = history.captureTransaction();
    const dirty = persistence.captureDirtyState();
    const review = global.ExcelReview.getReviewState();
    let loadedText;
    try {
      if (!fromJson) history.recordUndoSnapshot();
      S.installJob(candidate, () => {
        global.Calculations.recalculateAll();
        if (updateFile) logExcelUpdateChanges(updateFile, previous, cloneCurrentState());
        if (S.getState().excelReviewSource?.collection?.rows?.length) global.ExcelReview.runReview();
        else global.ExcelReview.clearResults();
        render({ recalculate: false });
        if (fromJson) loadedText = persistence.serializedSavePayload({ recalculate: false });
      });
    } catch (error) {
      history.restoreTransaction(undo);
      persistence.restoreDirtyState(dirty);
      global.ExcelReview.restoreResults(review);
      render({ recalculate: false });
      throw error;
    }
    clearTimeout(reviewTimer);
    if (fromJson) {
      history.startJob();
      return loadedText;
    }
    if (!updateFile) persistence.resetSaveFileHandle();
    markDirty();
  }

  function jobIdentities(state) {
    const rows = state.excelReviewSource?.collection?.rows;
    const ids = rows?.length
      ? rows.map(row => global.ExcelImport.pick(row, ["Id", "Pole ID", "PoleId", "PoleName", "Structure Number", "Pole"], { contains: false }))
      : Object.keys(state.poles || {}).filter(id => !state.poles[id]?.isGenerated);
    return ids.filter(id => String(id ?? "").trim() && !/^Unknown-/i.test(id)).map(id => S.canonicalPoleIdentity(id));
  }

  async function handleWorkbook(file, update) {
    if (!file) return;
    try {
      await withFileOperation(async () => {
        const revision = persistence.revision();
        const imported = await global.ExcelImport.prepareExcelFile(file);
        if (update) {
          const previous = cloneCurrentState();
          const existing = new Set(jobIdentities(previous));
          for (const [alias, target] of Object.entries(previous.poleIdAliases || {})) {
            if (previous.poles[target]) existing.add(S.canonicalPoleIdentity(alias));
          }
          if (existing.size && !jobIdentities(imported).some(id => existing.has(id))) {
            const confirmed = await confirmInApp("No matching poles",
              "This workbook shares no pole IDs with the current job. Updating will combine unrelated data unless this is a planned extension.", "Combine jobs");
            if (!confirmed) return;
          }
          if (revision !== persistence.revision()) throw new Error("Work changed during import. Please try again.");
          installJob(mergeImportedUpdate(previous, imported), { updateFile: file.name, previous });
          toast("Excel data updated. Existing movements were reconciled and midspans recalculated.", "success");
        } else {
          if (revision !== persistence.revision()) throw new Error("Work changed during import. Please try again.");
          installJob(imported);
          toast("Raw data imported. Available sheets were loaded.", "success");
        }
      });
    } catch (error) {
      console.error(error);
      toast((update ? "Error updating Excel data: " : "Error importing Excel: ") + error.message, "error");
    } finally {
      (update ? els.updateExcelFileInput : els.excelFileInput).value = "";
    }
  }

  async function handleMidspansImport(file) {
    if (!file) return;
    try {
      const payload = JSON.parse(await file.text());
      const plan = global.MidspanJsonImport?.buildPlan?.(payload, S.getState());
      if (!plan?.ok) throw new Error(plan?.reason || "Midspans JSON import is unavailable.");
      if (!plan.assignments.length) {
        if (!plan.hasSourceSpanRecords) {
          toast("No O-CALC MS updated. The Midspans JSON contains no pole/span records.", "warning");
          return;
        }
        const skipped = plan.unmatched.length + plan.unavailable.length + plan.invalid.length + plan.ambiguous.length;
        toast(skipped
          ? `No O-CALC MS updated. ${skipped} Midspans JSON record(s) did not produce a calculator match.`
          : "No available Midspans JSON values matched calculator spans.", "warning");
        return;
      }

      recordUndoSnapshot();
      plan.assignments.forEach(assignment => {
        global.Calculations.updateSpanSideField(assignment.spanId, assignment.poleId, "ocalcMS", assignment.value, true);
      });
      render();
      markDirty();

      const skipped = plan.unmatched.length + plan.unavailable.length + plan.invalid.length + plan.ambiguous.length;
      const details = [];
      if (plan.unmatched.length) details.push(`${plan.unmatched.length} span(s) not in calculator`);
      if (plan.unavailable.length) details.push(`${plan.unavailable.length} unavailable`);
      if (plan.invalid.length) details.push(`${plan.invalid.length} without a valid midspan`);
      if (plan.ambiguous.length) details.push(`${plan.ambiguous.length} ambiguous match(es)`);
      toast(
        `Updated O-CALC MS on ${plan.assignments.length} span(s)${details.length ? `; skipped ${details.join(", ")}` : ""}.`,
        skipped ? "warning" : "success"
      );
    } catch (error) {
      console.error(error);
      toast(`Error importing Midspans JSON: ${error.message}`, "error");
    }
  }

  function bindEvents() {
    qs("importExcelBtn").addEventListener("click", () => els.excelFileInput.click());
    qs("updateExcelBtn").addEventListener("click", () => els.updateExcelFileInput.click());
    els.excelFileInput.addEventListener("change", event => handleWorkbook(event.target.files[0], false));
    els.updateExcelFileInput.addEventListener("change", event => handleWorkbook(event.target.files[0], true));
    els.importMidspansBtn.addEventListener("click", () => {
      if (els.importMidspansBtn.disabled) return;
      els.midspansFileInput.click();
    });
    els.midspansFileInput.addEventListener("change", event => {
      const file = event.target.files[0];
      event.target.value = "";
      withFileOperation(() => handleMidspansImport(file));
    });
    els.importFiberPlanBtn?.addEventListener("click", () => {
      els.fiberPlanFileInput?.click();
    });
    els.fiberPlanFileInput?.addEventListener("change", event => {
      const file = event.target.files[0];
      withFileOperation(() => fiberTabRenderer?.importPlanFile?.(file));
      event.target.value = "";
    });
    els.exportProposedJsonBtn.addEventListener("click", () => {
      if (els.exportProposedJsonBtn.disabled) return;
      refreshPendingReview();
      global.ProjectExport.exportProposedJson();
    });
    els.exportAutoExistingBtn?.addEventListener("click", () => {
      if (els.exportAutoExistingBtn.disabled) return;
      refreshPendingReview();
      const result = global.AutoExistingExport?.exportAutoExistingJson?.(S.getState());
      if (!result?.ok) {
        toast(result?.reason || "AutoExisting could not be exported.", "warning");
        return;
      }
      if (!result.folderSavePending) toast("AutoExisting JSON exported.", "success");
    });
    els.exportAutoMRBtn?.addEventListener("click", () => {
      if (els.exportAutoMRBtn.disabled) return;
      refreshPendingReview();
      const result = global.AutoMRExport?.exportAutoMRJson?.(S.getState());
      if (!result?.ok) {
        toast(result?.reason || "AutoMR could not be exported.", "warning");
        return;
      }
      if (!result.folderSavePending) toast("AutoMR JSON exported.", "success");
    });
    els.followProposedBtn.addEventListener("click", () => {
      if (els.followProposedBtn.disabled) return;
      recordUndoSnapshot();
      const next = !(S.getState().settings?.autoMoveCommsToProposed === true);
      S.updateSetting("autoMoveCommsToProposed", next);
      updateFollowProposedButtonState();
      render();
      markDirty();
      toast(next ? "Follow Proposed enabled." : "Follow Proposed disabled.", "info");
    });
    els.exportDebugJsonBtn.addEventListener("click", () => {
      if (els.exportDebugJsonBtn.disabled) return;
      refreshPendingReview();
      global.ProjectExport.exportDebugJson(
        persistence?.getSaveDiagnostics?.() || null,
        persistence?.getLoadDiagnostics?.() || null
      );
    });
    els.autoCalculateBtn.addEventListener("click", async () => {
      if (els.autoCalculateBtn.disabled || autoCalculateRunning || fileOperation) return;
      const autoCalculateSnapshot = cloneCurrentState();
      const undoStateBefore = history.captureTransaction();
      const dirtyStateBefore = persistence.captureDirtyState();
      recordUndoSnapshot();
      autoCalculateCancelRequested = false;
      autoCalculateRunning = true;
      updateAutoCalculateButtonState();
      setAutoCalculateProgress(true, { phase: "starting", progress: 0 });
      try {
        // Let the overlay paint before the first calculation begins.
        await new Promise(resolve => global.setTimeout(resolve, 0));
        const result = await global.Calculations.autoCalculateMovements({
          onProgress: detail => setAutoCalculateProgress(true, detail),
          isCancelled: () => autoCalculateCancelRequested
        });
        if (result.disabled) {
          toast("Auto Calculate is only available in Top Comm mode.", "warning");
          return;
        }
        render();
        const passText = result.passes ? ` in ${result.passes} pass${result.passes === 1 ? "" : "es"}` : "";
        const stopText = result.maxPassesReached
          ? " Max pass safety limit reached."
          : result.stoppedByRepeat
            ? " Repeated state detected."
            : "";
        toast(`Auto Calculate: ${result.applied} applied, ${result.manual} need review, ${result.skipped} unchanged${passText}.${stopText}`, result.applied ? "success" : "warning");
      } catch (error) {
        history.restoreSnapshot(autoCalculateSnapshot);
        history.restoreTransaction(undoStateBefore);
        persistence.restoreDirtyState(dirtyStateBefore);
        if (error?.code === "AUTO_CALCULATE_CANCELLED") {
          toast("Auto Proposed canceled. No changes were applied.", "info");
          return;
        }
        global.console?.error?.(error);
        toast(`Auto Calculate failed: ${error.message}`, "error");
      } finally {
        autoCalculateRunning = false;
        refreshPendingReview();
        autoCalculateCancelRequested = false;
        setAutoCalculateProgress(false);
        updateAutoCalculateButtonState();
      }
    });
    els.rerunExcelReviewBtn.addEventListener("click", () => {
      if (els.rerunExcelReviewBtn.disabled) return;
      try {
        global.Calculations.recalculateAll();
        global.ExcelReview.runReview();
        renderExcelReviewResults();
        toast("Excel Review completed.", "success");
      } catch (error) {
        console.error(error);
        global.ExcelReview.getReviewState().pending = true;
        renderExcelReviewResults();
        toast("Excel Review could not refresh. Check the data and re-run Review.", "error");
      }
    });
    els.ignoreHoaWarningsBtn.addEventListener("click", () => setAllExcelReviewWarningsIgnored("HOA"));
    els.ignoreFinalWarningsBtn.addEventListener("click", () => setAllExcelReviewWarningsIgnored("FINAL"));
    els.saveLocalBtn.addEventListener("click", async () => {
      try {
        await saveLocalFile();
      } catch (error) {
        if (error?.name === "AbortError") return;
        console.error(error);
        toast(`Error saving JSON: ${error.message}`, "error");
      }
    });
    els.loadLocalBtn.addEventListener("click", async () => {
      try {
        await loadLocalFile();
      } catch (error) {
        if (error?.name === "AbortError") return;
        console.error(error);
        toast(`Error loading JSON: ${error.message}`, "error");
      }
    });
    function filterWorkspace() {
      S.withRelations(() => {
        renderPoleLists();
        if ((S.getState().ui.activeView || "calculator") === "calculator") renderAllPolesWorkspace();
        else calculatorDirty = true;
      });
    }
    els.warningFilterSelect.addEventListener("change", event => { S.getState().ui.filter = event.target.value; filterWorkspace(); });
    els.warningFilterSelectTop.addEventListener("change", event => { S.getState().ui.filter = event.target.value; filterWorkspace(); });
    els.poleIndexToggle.addEventListener("click", () => {
      const isOpen = els.poleIndexDrawer?.classList.contains("open");
      setPoleIndexOpen(!isOpen);
    });
    els.cancelAutoCalculateBtn?.addEventListener("click", () => {
      if (!autoCalculateRunning || autoCalculateCancelRequested) return;
      autoCalculateCancelRequested = true;
      setAutoCalculateProgress(true, { phase: "canceling", progress: 0 });
    });
    els.themeToggleBtn?.addEventListener("click", () => themeControl.toggle());
    els.mobileKeyboardToggleBtn?.addEventListener("click", () => {
      setMobileKeyboardEnabled(!mobileKeyboard.isEnabled());
    });
    els.poleIndexClose.addEventListener("click", () => setPoleIndexOpen(false));
    els.poleIndexBackdrop.addEventListener("click", () => setPoleIndexOpen(false));
    els.jobNameInput?.addEventListener("change", event => {
      const nextName = String(event.target.value || "").trim()
        || S.jobNameFromFileName(S.getState().importedFileName);
      if (nextName === S.getState().jobName) return;
      recordUndoSnapshot({ affectsReview: false });
      S.getState().jobName = nextName;
      event.target.value = nextName;
      markDirty();
    });
    els.jobNameInput?.addEventListener("keydown", event => {
      if (event.key !== "Enter") return;
      event.preventDefault();
      event.currentTarget.blur();
    });
    window.addEventListener("scroll", updatePoleIndexToggleVisibility, { passive: true });
    window.addEventListener("resize", updatePoleIndexToggleVisibility);
    document.querySelectorAll("[data-view-tab]").forEach(btn => {
      btn.addEventListener("click", () => {
        if (btn.disabled) return;
        S.getState().ui.activeView = btn.dataset.viewTab || "calculator";
        S.withRelations(showActiveView);
      });
    });
    document.addEventListener("input", event => {
      if (textEditor(event.target) && event.target.matches("[data-scope], #jobNameInput, [data-fiber-field]")) {
        markDirty();
        if (event.target.matches(".pole-mr-editor, .ug-span-mr-editor")) invalidateReview();
      }
    });
    document.addEventListener("keydown", event => {
      if ((event.ctrlKey || event.metaKey) && ["z", "y"].includes(event.key.toLowerCase())) {
        if (textEditor(event.target)) return;
        if (fileOperation || autoCalculateRunning) {
          event.preventDefault();
          return;
        }
      }
      if ((event.ctrlKey || event.metaKey) && !event.shiftKey && event.code === "Space") {
        if (!poleNavigation?.isAvailable()) return;
        event.preventDefault();
        const isOpen = els.poleIndexDrawer?.classList.contains("open");
        setPoleIndexOpen(!isOpen);
        return;
      }
      if (event.key === "Escape" && els.poleIndexDrawer?.classList.contains("open")) {
        setPoleIndexOpen(false);
        return;
      }
      if ((event.ctrlKey || event.metaKey) && !event.shiftKey && event.key.toLowerCase() === "z") {
        event.preventDefault();
        undoLastAction("Ctrl+Z");
      }
      if ((event.ctrlKey || event.metaKey)
        && ((!event.shiftKey && event.key.toLowerCase() === "y")
          || (event.shiftKey && event.key.toLowerCase() === "z"))) {
        event.preventDefault();
        redoLastAction(event.shiftKey ? "Ctrl+Shift+Z" : "Ctrl+Y");
      }
      if ((event.ctrlKey || event.metaKey) && !event.shiftKey && event.key.toLowerCase() === "s") {
        event.preventDefault();
        saveLocalFile().catch(error => {
          if (error?.name === "AbortError") return;
          console.error(error);
          toast(`Error saving JSON: ${error.message}`, "error");
        });
      }
    });
    window.addEventListener("beforeunload", event => {
      if (!persistence?.hasUnsavedChanges()) return;
      event.preventDefault();
      event.returnValue = "";
    });
  }

  function init() {
    Object.assign(els, {
      excelFileInput: qs("excelFileInput"),
      updateExcelFileInput: qs("updateExcelFileInput"),
      importMidspansBtn: qs("importMidspansBtn"),
      midspansFileInput: qs("midspansFileInput"),
      exportProposedJsonBtn: qs("exportProposedJsonBtn"),
      followProposedBtn: qs("followProposedBtn"),
      exportDebugJsonBtn: qs("exportDebugJsonBtn"),
      exportAutoExistingBtn: qs("exportAutoExistingBtn"),
      exportAutoMRBtn: qs("exportAutoMRBtn"),
      plaExistingSummary: qs("plaExistingSummary"),
      plaExistingResults: qs("plaExistingResults"),
      autoCalculateBtn: qs("autoCalculateBtn"),
      mobileKeyboardToggleBtn: qs("toggleMobileKeyboardBtn"),
      autoCalculateOverlay: qs("autoCalculateOverlay"),
      autoCalculateProgressBar: qs("autoCalculateProgressBar"),
      autoCalculateProgressText: qs("autoCalculateProgressText"),
      autoCalculateProgressPercent: qs("autoCalculateProgressPercent"),
      cancelAutoCalculateBtn: qs("cancelAutoCalculateBtn"),
      saveLocalBtn: qs("saveLocalBtn"),
      loadLocalBtn: qs("loadLocalBtn"),
      themeToggleBtn: qs("themeToggleBtn"),
      projectMeta: qs("projectMeta"),
      jobNameInput: qs("jobNameInput"),
      warningFilterSelect: qs("warningFilterSelect"),
      polesList: qs("polesList"),
      warningFilterSelectTop: qs("warningFilterSelectTop"),
      polesListTop: qs("polesListTop"),
      poleIndexToggle: qs("poleIndexToggle"),
      poleIndexDrawer: qs("poleIndexDrawer"),
      poleIndexClose: qs("poleIndexClose"),
      poleIndexBackdrop: qs("poleIndexBackdrop"),
      topIndexPanel: qs("topIndexPanel"),
      polesOverview: qs("polesOverview"),
      poleClassResults: qs("poleClassResults"),
      poleClassTabWarning: qs("poleClassTabWarning"),
      poleClassTabWarningCount: qs("poleClassTabWarningCount"),
      fiberPlanResults: qs("fiberPlanResults"),
      fiberPlanFileInput: qs("fiberPlanFileInput"),
      importFiberPlanBtn: qs("importFiberPlanBtn"),
      excelReviewTabWarning: qs("excelReviewTabWarning"),
      excelReviewTabWarningCount: qs("excelReviewTabWarningCount"),
      excelReviewResults: qs("excelReviewResults"),
      excelReviewTimestamp: qs("excelReviewTimestamp"),
      expandExcelReviewIssuesBtn: qs("expandExcelReviewIssuesBtn"),
      rerunExcelReviewBtn: qs("rerunExcelReviewBtn"),
      ignoreHoaWarningsBtn: qs("ignoreHoaWarningsBtn"),
      ignoreFinalWarningsBtn: qs("ignoreFinalWarningsBtn"),
      appLayout: qs("appLayout"),
      clearanceSettings: qs("clearanceSettings"),
      toastHost: qs("toastHost"),
      mobileHeightKeyboard: qs("mobileHeightKeyboard")
    });

    themeControl = global.AppTheme.create({ els });
    mobileKeyboard = global.MobileHeightKeyboard.create({
      els,
      commitInput(input) {
        if (!input) return;
        handleEditableBlur({ currentTarget: input });
        handleEditableChange({ currentTarget: input });
      }
    });
    persistence = global.AppPersistence.create({
      S,
      Calculations: global.Calculations,
      ProjectExport: global.ProjectExport,
      ExcelImport: global.ExcelImport,
      ExcelReview: global.ExcelReview,
      els,
      render,
      installLoadedJob: candidate => installJob(candidate, { fromJson: true }),
      toast,
      confirmFallback: (title, description, confirmLabel) => openAppDialog({
        title,
        description,
        confirmLabel
      }).then(Boolean)
    });
    global.ProjectExport.setJobExportWriter?.((filename, data) =>
      persistence.exportJsonToJobFolder(filename, data));
    history = global.AppHistory.create({
      S,
      Calculations: global.Calculations,
      ExcelReview: global.ExcelReview,
      markDirty,
      render: () => render({ recalculate: false }),
      toast
    });
    poleNavigation = global.PoleNavigation.create({
      document,
      els,
      mobileKeyboard,
      recordUndoSnapshot,
      render() {
        const id = S.getState().selectedPoleId;
        const pending = els.polesOverview.querySelector(`[data-pending-pole="${CSS.escape(id)}"]`);
        if (pending && !calculatorDirty) rendererContext.mountPole(pending);
        if (calculatorDirty || !els.polesOverview.querySelector(`[data-pole-card="${CSS.escape(id)}"]`)) {
          refreshWorkspace();
          return;
        }
        renderActiveView();
        document.querySelectorAll("[data-pole-select]").forEach(btn => {
          btn.classList.toggle("active", btn.dataset.poleSelect === id);
        });
      },
      S,
      toast
    });

    const rendererContext = {
      get autoCalculateRunning() { return autoCalculateRunning; },
      bindLocalActions: bindLocalActions,
      els: els,
      escapeHtml: escapeHtml,
      H: H,
      markDirty: markDirty,
      ownerCanonicalOf: ownerCanonicalOf,
      ownerImportedOf: ownerImportedOf,
      poleResolutionOf: poleResolutionOf,
      recordUndoSnapshot: recordUndoSnapshot,
      render: render,
      S: S,
      scrollToPole: scrollToPole,
      selectPole: selectPole,
      SPAN_COLOR_CLASS_COUNT: SPAN_COLOR_CLASS_COUNT,
      spanRelationOf: spanRelationOf,
      toast: toast,
      updatePoleIndexToggleVisibility: updatePoleIndexToggleVisibility,
      wireEditableEvents: wireEditableEvents,
      resetInsulatorSets: resetInsulatorSets
    };
    fiberTabRenderer = global.FiberTabRenderer?.create(rendererContext) || null;
    plaExistingRenderer = global.PlaExistingRenderer?.create(rendererContext) || null;
    ({ spanLabel, shortSpanLabel, spanLengthDisplay, poleLink, displayMidspan, displayDecimalFeetInput, connectedSpansSorted, spanColorClass, spanRowClasses, spanChip, spanColorDot, commOwnerLabel, normalizedHeightLabel, commGroupKey, spanHasRealMidspan, isSpanEligibleForProposed, proposedSpansForPole, groupedCommsForPole, commMidspanEntries, renderCommSpanRefs, renderCommServiceDropValues, renderCommDownGuyValues, renderCommTransferValues, renderCommResagValues, renderCommMidspanValues, renderCommMaxHeightAtMSValues, renderCommRemoteValues, renderCommFlagging, poleIdsForSpan, affectedPoleIdsForElement, bindScrollLinks, replacePoleCard, renderAffectedPoles, noteList, commMidspanNote, poleClearanceNote, spanSideClearanceNote, renderMidspanClearanceStatus, renderCombinedSpanFlagging, renderCommHoaChangeValues, renderCommOtherHoaValues, renderClearanceStatus, renderClearanceSettings, updateAutoCalculateButtonState, updateFollowProposedButtonState, renderPoleClassResults, poleClassSeverity, reviewStatusBadge, renderReviewCheck, renderExcelReviewTabWarning, updateExcelReviewWarningActions, renderExcelReviewResults, setAllExcelReviewWarningsIgnored, hasCriticalPoleHeightIssue, renderPoleClassTabWarning, poleClassRowClass, renderPoleClassStatus, renderAnsiReferenceTable, renderActiveView, renderEnvironmentOptions, poleSummary, isSelfSupportingComm, poleHasProposed, poleFlaggingSummary, renderSummary, filteredPoles, renderPoleListItem, renderPoleLists, renderMRText, formatExistingViolationsText, renderMidamPreMoveViolations, renderPoleActions, renderPoleEditableHeader, renderSpanProposedTable, renderManualProposedSpanStarter, renderCommMovementTable, renderPowerTable, renderEquipmentTable, renderPoleWorkspace, renderAllPolesWorkspace } = global.PoleWorkspaceRenderer.create(rendererContext));
    poleActionHandlers = global.PoleActions.create({
      S,
      H,
      addCommToPole,
      clearCommMidspan,
      confirmInApp,
      connectedSpansSorted,
      copyCommGroup,
      deleteCommGroup,
      deleteCommSpan,
      deletePole,
      deletePowerEquipment,
      deleteSpanPower,
      editCommPairing,
      editCommSpans,
      formatExistingViolationsText,
      groupedCommsForPole,
      hidePole,
      markDirty,
      poleIdsForSpan,
      poleResolutionOf,
      recordUndoSnapshot,
      renderAffectedPoles,
      shortSpanLabel,
      toast,
      updateCommGroupField
    }).bindLocalActions;
    themeControl.apply(themeControl.savedTheme(), false);
    renderDeploymentVersion();
    updateMobileKeyboardToggle();
    bindEvents();
    bindMobileHeightKeyboard();
    global.FloatingCalculator?.setupFloatingCalculator();
    S.resetState();
    render();
    // Desktop/web layouts have enough room for the navigation drawer up
    // front. Phones keep it closed so the calculator remains unobstructed.
    if (window.matchMedia?.("(min-width: 701px)").matches) {
      setPoleIndexOpen(true);
    }
    updatePoleIndexToggleVisibility();
    markClean(serializedSavePayload());
  }

  document.addEventListener("DOMContentLoaded", init);
})(window);
