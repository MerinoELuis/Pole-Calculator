(function (global) {
  "use strict";

  // Joins the job file with the page: save status, automatic saving, O-Calc
  // results, earlier versions and "Continue" after a reload.
  const OCALC_RETRY_MS = 1000;
  const STATE_LABELS = Object.freeze({ saved: "Saved", saving: "Saving", unsaved: "Not saved" });

  function create({
    S, els, toast, escapeHtml, openAppDialog, recordUndoSnapshot, renderPoles, markDirty,
    isBusy, runFileOperation, installVersion
  }) {
    const document = global.document;
    let persistence = null;
    let autosave = null;
    let remembered = null;
    let statusAction = "";
    let ocalcTimer = null;
    const reportedPoles = new Set();

    const hasJob = () => Object.keys(S.getState().poles || {}).length > 0;
    const hasOpenDialog = () => Boolean(document.querySelector("[data-app-dialog]"));

    // Text in a field that Calculator has not taken yet.
    function hasPendingInput() {
      const input = document.activeElement;
      if (input?.tagName !== "INPUT" || !input.matches("[data-scope], #jobNameInput, [data-fiber-field]")) return false;
      if (["checkbox", "radio", "file"].includes(input.type)) return false;
      return input.value !== (input === els.jobNameInput ? S.getState().jobName || "" : input.defaultValue);
    }

    function setStatus({ state, detail = "", action = "" }) {
      if (state === "empty" && remembered) {
        action = "continue";
        detail = "Your last job in this tab is not open.";
      }
      statusAction = action;
      if (els.saveStatusState) {
        els.saveStatusState.textContent = STATE_LABELS[state] || "";
        els.saveStatusState.dataset.state = state;
        els.saveStatusState.classList.toggle("hidden", !STATE_LABELS[state]);
      }
      // Announce only real changes; typing would repeat the same text.
      if (els.saveStatusDetail && els.saveStatusDetail.textContent !== detail) els.saveStatusDetail.textContent = detail;
      if (els.saveStatusActionBtn) {
        els.saveStatusActionBtn.classList.toggle("hidden", !action);
        els.saveStatusActionBtn.textContent = action === "continue"
          ? `Continue with ${remembered?.jobName || remembered?.fileName || "the last job"}`
          : "Choose version";
      }
    }

    function plural(count, one, many = `${one}s`) {
      return `${count} ${count === 1 ? one : many}`;
    }

    /**
     * Applies the O-Calc runs that this job does not have yet.
     * now: opening or saving the job asks for it, so that operation is not a reason to wait.
     */
    function applyOcalc(disk, { now = false } = {}) {
      global.clearTimeout(ocalcTimer);
      const state = S.getState();
      const plan = global.MidspanJsonImport.planRuns(disk.ocalc, state, disk.payload?.state || state);
      if (!plan) return;
      // Do not redraw a pole while the operator types in it or answers a question.
      if (!now && isBusy() || hasOpenDialog() || hasPendingInput()) {
        const handle = persistence.fileHandle();
        ocalcTimer = global.setTimeout(() => {
          if (persistence.fileHandle() === handle) applyOcalc(disk);
        }, OCALC_RETRY_MS);
        return;
      }
      const missing = plan.missing.filter(item => !reportedPoles.has(`${item.poleId}|${item.runId}`));
      missing.forEach(item => reportedPoles.add(`${item.poleId}|${item.runId}`));
      if (Object.keys(plan.runs).length) {
        if (plan.assignments.length) {
          recordUndoSnapshot();
          plan.assignments.forEach(({ spanId, poleId, value }) =>
            global.Calculations.updateSpanSideField(spanId, poleId, "ocalcMS", value, true));
        }
        global.MidspanJsonImport.recordRuns(S.getState(), plan);
        if (plan.assignments.length) renderPoles(Array.from(new Set(plan.assignments.map(item => item.poleId))));
        markDirty();
      }
      reportOcalc(plan, missing);
    }

    function reportOcalc(plan, missing) {
      const problems = [
        plan.unmatched.length ? `${plural(plan.unmatched.length, "span")} not in calculator` : "",
        plan.unavailable.length ? `${plan.unavailable.length} unavailable` : "",
        plan.invalid.length ? `${plan.invalid.length} without a valid midspan` : "",
        plan.ambiguous.length ? plural(plan.ambiguous.length, "ambiguous match", "ambiguous matches") : "",
        missing.length ? `poles not found: ${missing.map(item => item.poleId).join(", ")}` : ""
      ].filter(Boolean);
      if (!plan.assignments.length && !problems.length) return;
      toast(
        `${plan.assignments.length ? `O-Calc updated MS on ${plural(plan.assignments.length, "span")}` : "O-Calc sent no new MS"}${problems.length ? `; skipped ${problems.join(", ")}` : ""}.`,
        problems.length ? "warning" : "success"
      );
    }

    async function chooseVersion(disk) {
      const state = S.getState();
      const time = disk.payload?.exportedAt ? new Date(disk.payload.exportedAt).toLocaleString() : "an unknown time";
      const otherJob = disk.jobName !== (state.jobName || "");
      const result = await openAppDialog({
        title: "This job was saved somewhere else",
        description: `The file now holds ${otherJob ? `the job "${disk.jobName || "without a name"}"` : "another version"}, saved ${time}. Automatic saving is paused and nothing was replaced. The version you do not keep stays in Versions.`,
        fields: [{
          name: "keep",
          label: "Version to keep",
          type: "select",
          value: "file",
          options: [
            { value: "file", label: "The version in the file" },
            { value: "tab", label: "The version in this tab" }
          ]
        }],
        confirmLabel: "Keep this version"
      });
      return result?.keep || "";
    }

    function poleCount(state) {
      return Object.keys(state?.poles || {}).length;
    }

    // disk is the version about to be replaced; null means the one in this tab.
    async function keepVersion(disk) {
      const state = disk ? disk.payload?.state : S.getState();
      if (!state) return true;
      try {
        await global.JobVersions.add({
          jobName: state.jobName, stateText: JSON.stringify(state), poles: poleCount(state),
          fileName: persistence.fileHandle()?.name || "", kind: "replaced"
        });
        return true;
      } catch (error) {
        global.console?.warn?.("The version could not be kept in this browser.", error);
        return Boolean(await openAppDialog({
          title: "Continue without a copy?",
          description: "This browser could not keep the version that will be replaced. It cannot be recovered afterwards.",
          confirmLabel: "Replace it",
          danger: true
        }));
      }
    }

    const VERSION_KINDS = Object.freeze({ opened: "opened", replaced: "replaced", manual: "saved" });

    async function showVersions() {
      const versions = await global.JobVersions.list(hasJob() ? S.getState().jobName : "");
      if (!versions.length) return toast("There are no earlier versions of this job in this browser.", "info");
      const result = await openAppDialog({
        title: "Earlier versions",
        description: "Kept only in this browser. The version on screen is kept too, and Undo brings it back.",
        fields: [{
          name: "id",
          label: "Version to restore",
          type: "select",
          options: versions.map(version => ({
            value: version.id,
            label: `${hasJob() ? "" : `${version.jobName} · `}${new Date(version.savedAt).toLocaleString()} · ${VERSION_KINDS[version.kind] || "automatic"} · ${plural(version.poles, "pole")}`
          }))
        }],
        confirmLabel: "Restore"
      });
      if (!result?.id) return;
      await runFileOperation(async () => {
        const text = await global.JobVersions.read(result.id);
        if (!text) throw new Error("This version is no longer in the browser.");
        const version = versions.find(item => item.id === result.id);
        if (hasJob() && !await keepVersion(null)) return;
        installVersion(JSON.parse(text), version.fileName || `${version.jobName}.json`);
        toast("Earlier version restored.", "success");
      });
    }

    async function continueJob() {
      const record = remembered;
      if (!record) return;
      await runFileOperation(async () => {
        if (!await persistence.hasPermission(record.handle, { ask: true })) {
          return toast("The browser needs your permission to open the job file.", "warning");
        }
        const disk = await global.JobFile.read(record.handle);
        if (disk.jobName !== (record.jobName || "") && !await openAppDialog({
          title: "The file holds another job",
          description: `It was "${record.jobName || "without a name"}" and now it is "${disk.jobName || "without a name"}".`,
          confirmLabel: "Open it"
        })) return;
        if (persistence.hasUnsavedChanges() && !await openAppDialog({
          title: "Open another job?",
          description: "Unsaved changes and the current undo history will be discarded.",
          confirmLabel: "Open job",
          danger: true
        })) return;
        await persistence.openHandle(record.handle);
      });
    }

    async function restoreAfterReload() {
      if (!autosave.supported) return;
      const record = await global.JobHandles.current();
      if (!record || hasJob()) return;
      remembered = record;
      autosave.refreshStatus();
      if (!await persistence.hasPermission(record.handle)) return;
      const disk = await global.JobFile.read(record.handle);
      if (disk.jobName !== (record.jobName || "") || hasJob() || persistence.hasUnsavedChanges() || isBusy()) return;
      await runFileOperation(() => persistence.openHandle(record.handle));
    }

    function report(prefix) {
      return error => {
        global.console?.error?.(error);
        toast(`${prefix}: ${error.message}`, "error");
      };
    }

    function start() {
      els.saveStatusActionBtn?.addEventListener("click", () => {
        if (statusAction === "conflict") void autosave.resolve();
        else if (statusAction === "continue") continueJob().catch(report("The job could not be opened"));
      });
      els.versionsBtn?.addEventListener("click", () => {
        showVersions().catch(report("The version could not be restored"));
      });
      // The field that lost the focus was committed or left as it was.
      document.addEventListener("focusout", () => {
        global.setTimeout(() => {
          if (persistence.hasUnsavedChanges()) autosave.schedule();
        }, 0);
      });
      global.addEventListener("focus", () => { void autosave.check(); });
      global.addEventListener("blur", () => autosave.flush());
      document.addEventListener("visibilitychange", () => {
        if (document.visibilityState === "hidden") autosave.flush();
        else void autosave.check();
      });
      autosave.refreshStatus();
      restoreAfterReload().catch(error => {
        global.console?.warn?.("The last job could not be opened automatically.", error);
      });
    }

    return {
      /** Callbacks for AppPersistence.create. */
      hooks: {
        hasPendingInput,
        onDirty: () => autosave?.schedule(),
        onDisk: applyOcalc,
        onConflict: disk => autosave.resolve(disk),
        onWriting: () => setStatus({ state: "saving" }),
        onSaved(content, fileName, kind = "auto") {
          remembered = null;
          autosave.saved();
          global.JobVersions.add({ ...content, fileName, kind }).catch(error => {
            global.console?.warn?.("This version could not be kept in the browser.", error);
          });
        }
      },
      connect(target) {
        persistence = target;
        autosave = global.Autosave.create({
          persistence, toast, setStatus, chooseVersion, keepVersion, isBusy, hasPendingInput, hasOpenDialog, hasJob,
          reopenFile: () => persistence.openHandle(persistence.fileHandle()),
          onDisk: disk => applyOcalc(disk)
        });
      },
      jobChanged() {
        global.clearTimeout(ocalcTimer);
        reportedPoles.clear();
        remembered = null;
        autosave?.reset();
      },
      refreshStatus: () => autosave?.refreshStatus(),
      start
    };
  }

  global.JobSync = Object.freeze({ create });
})(window);
