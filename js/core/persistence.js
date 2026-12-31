(function (global) {
  "use strict";

  const JSON_PICKER_ID = "pole-calculator-json";

  function emptySaveDiagnostics() {
    return {
      status: "not_attempted",
      attemptedAt: null,
      completedAt: null,
      fileName: "",
      method: "",
      location: "",
      locationKnown: false,
      stage: "",
      reason: "No Save attempt has been made for this job in the current session.",
      fallbackFrom: null,
      warning: null
    };
  }

  function emptyLoadDiagnostics() {
    return {
      status: "not_attempted",
      attemptedAt: null,
      completedAt: null,
      fileName: "",
      method: "",
      location: "",
      locationKnown: false,
      stage: "",
      reason: "No Load attempt has been made for this job in the current session.",
      fallbackFrom: null,
      warning: null
    };
  }

  function errorDetails(error, stage) {
    return {
      stage,
      name: String(error?.name || "Error"),
      message: String(error?.message || error || "Unknown save error")
    };
  }

  function create({
    S, Calculations, ProjectExport, ExcelImport, els, installLoadedJob, toast,
    confirmFallback = async () => false,
    hasPendingInput = () => false,
    onDirty = () => {}, onDisk = () => {}, onConflict = async () => false, onWriting = () => {}, onSaved = () => {}
  }) {
    let session = emptySession();
    let hasUnsavedChanges = false;
    // False while the only change is text the operator is still typing.
    let hasCommittedChanges = false;
    let revision = 0;
    let recalculatedRevision = -1;
    let lastSaveDiagnostics = emptySaveDiagnostics();
    let lastLoadDiagnostics = emptyLoadDiagnostics();
    let pickerStart = null;
    let queue = Promise.resolve();

    global.JobHandles.last()
      .then(handle => { pickerStart = handle; })
      .catch(error => console.warn("Could not restore the remembered JSON file location.", error));
    global.JobHandles.prune()
      .catch(error => console.warn("Could not clean the remembered JSON files.", error));

    // The file this tab works on: which save it last read or wrote, and the
    // O-Calc results it holds. Replaced whole when the job changes, so work
    // started for one job can tell that it is no longer the open one.
    function emptySession() {
      return { handle: null, stamp: "", attempted: "", jobName: "", replace: false, ocalc: global.JobFile.ocalcOf(null) };
    }

    // One file operation at a time: a manual Save waits for an automatic one.
    function exclusive(run) {
      const result = queue.then(run, run);
      queue = result.catch(() => {});
      return result;
    }

    function saveFileName() {
      const state = S.getState();
      return `${global.JobFileName.safeJobFilePart(state.jobName || state.importedFileName || "pole_job")}_Pole_Calculator.json`;
    }

    async function rememberHandle(sameFile = false) {
      await global.JobHandles.remember({
        handle: session.handle, jobName: session.jobName, fileName: session.handle?.name || "", sameFile
      });
      pickerStart = session.handle;
    }

    async function hasPermission(handle, { ask = false, mode = "readwrite" } = {}) {
      if (typeof handle?.queryPermission !== "function") return true;
      if (await handle.queryPermission({ mode }) === "granted") return true;
      return ask && typeof handle.requestPermission === "function"
        && await handle.requestPermission({ mode }) === "granted";
    }

    // Everything but ocalc, serialized once per revision. pause() lets the
    // browser handle typing between the heavy steps; a change then stops it.
    async function serializeJob({ pause = null, cancelled = () => false } = {}) {
      const startedAt = revision;
      const owner = session;
      const interrupted = async () => {
        if (!pause) return false;
        await pause();
        return revision !== startedAt || session !== owner || cancelled();
      };
      if (recalculatedRevision !== revision) {
        Calculations.recalculateAll();
        recalculatedRevision = revision;
      }
      if (await interrupted()) return null;
      const exportsText = JSON.stringify(global.JobExports.build(S.getState()));
      if (await interrupted()) return null;
      const state = S.getState();
      return {
        revision: startedAt,
        exportsText,
        stateText: JSON.stringify(state),
        jobName: state.jobName || "",
        poles: Object.keys(state.poles || {}).length,
        sourceFile: state.importedFileName || ""
      };
    }

    function composeJob(content, ocalc, saveId) {
      return global.JobFile.compose({
        ...content,
        appVersion: global.AppDeploymentVersion?.version,
        saveId,
        exportedAt: new Date().toISOString(),
        ocalc
      });
    }

    function updateSaveButtonState() {
      if (!els.saveLocalBtn) return;
      els.saveLocalBtn.textContent = hasUnsavedChanges ? "Save *" : "Save";
      els.saveLocalBtn.title = session.handle
        ? "Save changes to the selected JSON file"
        : "Choose where to save the job JSON file";
    }

    function markDirty({ draft = false } = {}) {
      revision++;
      hasUnsavedChanges = true;
      if (!draft) hasCommittedChanges = true;
      updateSaveButtonState();
      onDirty();
    }

    function markClean() {
      hasUnsavedChanges = false;
      hasCommittedChanges = false;
      updateSaveButtonState();
    }

    function captureDirtyState() {
      return { hasUnsavedChanges, hasCommittedChanges };
    }

    function restoreDirtyState(snapshot) {
      if (!snapshot) return;
      hasUnsavedChanges = snapshot.hasUnsavedChanges === true;
      hasCommittedChanges = snapshot.hasCommittedChanges === true;
      updateSaveButtonState();
    }

    /** Writes the open job to its file. Used by Save and by autosave. */
    async function writeJob({ pause = null, cancelled = () => false, kind = "auto" } = {}) {
      const owner = session;
      let content = null;
      onWriting();
      const result = await global.JobFile.write({
        handle: owner.handle,
        known: { stamps: [owner.stamp, owner.attempted].filter(Boolean), jobName: owner.jobName },
        replace: owner.replace,
        memoryOcalc: owner.ocalc,
        async draft(disk) {
          if (session !== owner || cancelled()) return null;
          // Runs found now belong in this save, not in the next one.
          if (disk.payload) onDisk(disk, { now: true });
          if (content?.revision !== revision) content = await serializeJob({ pause, cancelled });
          if (!content || session !== owner) return null;
          const saveId = global.JobFile.newSaveId();
          return {
            saveId,
            text: ocalc => composeJob(content, ocalc, saveId),
            beforeClose() { owner.attempted = saveId; }
          };
        }
      });
      if (result.status !== "saved") return result;
      const renamed = owner.jobName !== result.disk.jobName && !owner.replace;
      Object.assign(owner, {
        stamp: result.next.saveId, attempted: "", jobName: result.disk.jobName, ocalc: result.disk.ocalc, replace: false
      });
      const current = session === owner && revision === content.revision;
      if (current) {
        markClean();
        // Text still being typed is not in the file yet.
        if (hasPendingInput()) hasUnsavedChanges = true;
        updateSaveButtonState();
      }
      onSaved(content, owner.handle?.name || "", kind);
      if (session === owner) {
        if (renamed) rememberHandle(true).catch(error => console.warn("Could not remember the new job name.", error));
        onDisk(result.disk);
      }
      return { ...result, current };
    }

    function chooseJsonFileWithInput() {
      return new Promise(resolve => {
        const input = global.document.createElement("input");
        let settled = false;
        const finish = file => {
          if (settled) return;
          settled = true;
          input.remove?.();
          resolve(file || null);
        };
        input.type = "file";
        input.accept = ".json,application/json";
        input.addEventListener("change", () => finish(input.files?.[0] || null), { once: true });
        input.addEventListener("cancel", () => finish(null), { once: true });
        input.click();
      });
    }

    async function downloadJob(fileName) {
      const content = await serializeJob();
      ProjectExport.downloadJson(fileName, JSON.parse(composeJob(content, session.ocalc, global.JobFile.newSaveId())));
      if (revision === content.revision) markClean();
      onSaved(content, fileName, "manual");
    }

    async function saveJob() {
      const attemptedAt = new Date().toISOString();
      let stage = "prepare_filename";
      let suggestedName = "";
      lastSaveDiagnostics = {
        ...emptySaveDiagnostics(),
        status: "in_progress",
        attemptedAt,
        reason: "Save is in progress."
      };

      try {
        suggestedName = saveFileName();
        lastSaveDiagnostics.fileName = suggestedName;

        if (global.showSaveFilePicker) {
          let nativeSaveError = null;
          let result = null;
          const sameFile = Boolean(session.handle) && !session.replace;
          stage = session.handle ? "write_selected_file" : "choose_save_location";
          try {
            if (!session.handle) {
              const handle = await global.showSaveFilePicker({
                id: JSON_PICKER_ID,
                suggestedName,
                types: [{ description: "Pole Calculator JSON", accept: { "application/json": [".json"] } }]
              });
              session = { ...session, handle, replace: true };
            }
            stage = "write_selected_file";
            if (!await hasPermission(session.handle, { ask: true })) {
              throw new Error("Permission to write the selected file was not granted.");
            }
            result = await writeJob({ kind: "manual" });
          } catch (error) {
            if (error?.name === "AbortError") {
              const abortedPicker = errorDetails(error, stage);
              lastSaveDiagnostics = {
                ...lastSaveDiagnostics,
                status: "picker_aborted",
                stage,
                reason: "The Save dialog ended before a file was selected and written.",
                error: abortedPicker
              };
              const useDownloadFallback = await confirmFallback(
                "Save dialog did not finish",
                "The browser closed the file picker before the app received a destination. Download a copy to your browser's Downloads location instead?",
                "Download JSON"
              );
              if (!useDownloadFallback) {
                lastSaveDiagnostics = {
                  ...lastSaveDiagnostics,
                  status: "cancelled",
                  completedAt: new Date().toISOString(),
                  reason: "The Save dialog did not return a file, and the browser-download fallback was declined."
                };
                toast("Save cancelled; no file was downloaded.", "info");
                return false;
              }
              nativeSaveError = abortedPicker;
              session = { ...session, handle: null };
              console.warn("The Save picker was aborted; using the confirmed browser download fallback.", error);
            } else {
              nativeSaveError = errorDetails(error, stage);
              session = { ...session, handle: null };
              console.warn("Saving through the selected file handle failed; downloading JSON instead.", error);
            }
          }

          if (!nativeSaveError) {
            if (result.status === "conflict") {
              lastSaveDiagnostics = {
                ...lastSaveDiagnostics, status: "conflict", stage, reason: "The file was saved somewhere else after this tab last read it."
              };
              return { conflict: result.disk };
            }
            if (result.status === "stopped") throw new Error("Another job was opened while saving. Please try again.");
            lastSaveDiagnostics = {
              ...lastSaveDiagnostics,
              status: "saved",
              completedAt: new Date().toISOString(),
              fileName: session.handle.name || suggestedName,
              method: "file-system-access-api",
              location: "The location chosen in the Save dialog. The browser does not expose its full path to the app.",
              locationKnown: false,
              stage: "write_selected_file",
              reason: "The selected file was written and its writable stream closed successfully."
            };
            try {
              await rememberHandle(sameFile);
            } catch (error) {
              // Remembering the destination is convenient, but an IndexedDB
              // failure must not turn a completed file write into a failed save.
              const warning = errorDetails(error, "remember_save_location");
              lastSaveDiagnostics.warning = warning;
              console.warn("Could not remember the JSON save location.", error);
            }
            if (result.current) toast(`Saved ${session.handle.name || suggestedName}.`, "success");
            else toast("Earlier revision saved. Newer edits still need saving.", "warning");
            return true;
          }

          stage = "fallback_download";
          lastSaveDiagnostics = {
            ...lastSaveDiagnostics,
            status: "in_progress",
            stage,
            fileName: suggestedName,
            method: "browser-download",
            location: "The browser's configured download location (usually Downloads). The app cannot confirm the final disk write.",
            locationKnown: false,
            fallbackFrom: nativeSaveError,
            reason: "The selected file could not be written; trying a browser download instead."
          };
          await downloadJob(suggestedName);
          lastSaveDiagnostics = {
            ...lastSaveDiagnostics,
            status: "download_started",
            completedAt: new Date().toISOString(),
            fileName: suggestedName,
            method: "browser-download",
            location: "The browser's configured download location (usually Downloads). The app cannot confirm the final disk write.",
            locationKnown: false,
            stage,
            reason: "A browser download was initiated after the selected-file write failed."
          };
          toast("The selected location could not be written; the JSON download was started instead.", "warning");
          return true;
        }

        stage = "browser_download";
        lastSaveDiagnostics = {
          ...lastSaveDiagnostics,
          status: "in_progress",
          fileName: suggestedName,
          method: "browser-download",
          location: "The browser's configured download location (usually Downloads). The app cannot confirm the final disk write.",
          locationKnown: false,
          stage,
          reason: "Starting a browser download because the file picker is unavailable."
        };
        await downloadJob(suggestedName);
        lastSaveDiagnostics = {
          ...lastSaveDiagnostics,
          status: "download_started",
          completedAt: new Date().toISOString(),
          fileName: suggestedName,
          method: "browser-download",
          location: "The browser's configured download location (usually Downloads). The app cannot confirm the final disk write.",
          locationKnown: false,
          stage,
          reason: "The browser file picker is unavailable; a browser download was initiated instead."
        };
        toast("Browser file overwrite is not available; the JSON download was started.", "warning");
        return true;
      } catch (error) {
        if (error?.name !== "AbortError" && lastSaveDiagnostics.status !== "cancelled") {
          lastSaveDiagnostics = {
            ...lastSaveDiagnostics,
            status: "failed",
            completedAt: new Date().toISOString(),
            fileName: suggestedName || lastSaveDiagnostics.fileName,
            stage,
            reason: String(error?.message || error || "Unknown save error"),
            error: errorDetails(error, stage)
          };
        }
        throw error;
      }
    }

    /** Installs a job read from a file and makes that file the open one. */
    function installFile(disk, fileName, handle) {
      const candidate = ExcelImport.readJobPayload(disk.payload, fileName);
      installLoadedJob(candidate);
      // A Debug export opens as a job, but saving must not replace it.
      const ownFile = disk.payload.exportType ? null : handle;
      session = { ...emptySession(), handle: ownFile, stamp: disk.stamp, jobName: disk.jobName, ocalc: disk.ocalc };
      recalculatedRevision = -1;
      lastSaveDiagnostics = emptySaveDiagnostics();
      markClean();
      onSaved({
        stateText: JSON.stringify(S.getState()), jobName: S.getState().jobName, poles: Object.keys(S.getState().poles || {}).length
      }, fileName, "opened");
      onDisk(disk, { now: true });
    }

    /** Opens a remembered handle after a reload, or the other version of a conflict. */
    async function openHandle(handle) {
      const file = await handle.getFile();
      const disk = global.JobFile.describe(await file.text());
      installFile(disk, file.name || handle.name || "", handle);
      await rememberHandle().catch(error => console.warn("Could not remember the JSON file location.", error));
      return true;
    }

    /** Reads the open file without changing it. */
    async function readDisk() {
      const owner = session;
      if (!owner.handle || owner.replace) return null;
      const disk = await global.JobFile.read(owner.handle);
      if (session !== owner) return null;
      const known = [owner.stamp, owner.attempted].includes(disk.stamp) && disk.jobName === owner.jobName;
      if (known) owner.ocalc = disk.ocalc;
      return { disk, known };
    }

    async function openJob() {
      const attemptedAt = new Date().toISOString();
      let file = null;
      let selectedHandle = null;
      const openingRevision = revision;
      let stage = "choose_json_file";
      let method = "";
      let pickerError = null;
      lastLoadDiagnostics = {
        ...emptyLoadDiagnostics(),
        status: "in_progress",
        attemptedAt,
        reason: "Load is in progress."
      };

      try {
        if (global.showOpenFilePicker) {
          const pickerOptions = {
            id: JSON_PICKER_ID,
            multiple: false,
            types: [{ description: "Pole Calculator JSON", accept: { "application/json": [".json"] } }]
          };
          const storedHandle = session.handle || pickerStart;
          if (storedHandle) pickerOptions.startIn = storedHandle;

          stage = "choose_json_file";
          try {
            let handles;
            try {
              handles = await global.showOpenFilePicker(pickerOptions);
            } catch (error) {
              if (!pickerOptions.startIn || error?.name !== "TypeError") throw error;
              delete pickerOptions.startIn;
              handles = await global.showOpenFilePicker(pickerOptions);
            }
            const [handle] = handles;
            if (!handle) {
              lastLoadDiagnostics = {
                ...lastLoadDiagnostics,
                status: "cancelled",
                completedAt: new Date().toISOString(),
                stage,
                reason: "The Open dialog returned no selected file."
              };
              return false;
            }
            // Asked during the Open click, because autosave may never ask.
            try {
              await hasPermission(handle, { ask: true });
            } catch (error) {
              console.warn("Automatic saving needs one click on Save.", error);
            }
            stage = "read_selected_file";
            file = await handle.getFile();
            selectedHandle = handle;
            method = "file-system-access-api";
          } catch (error) {
            if (error?.name !== "AbortError" && error?.name !== "SecurityError") throw error;
            pickerError = errorDetails(error, stage);
            lastLoadDiagnostics = {
              ...lastLoadDiagnostics,
              status: "picker_aborted",
              stage,
              reason: "The Open dialog ended before the app received the selected JSON file.",
              error: pickerError
            };
            const useCompatibilityPicker = await confirmFallback(
              "Open dialog did not finish",
              "The browser ended the file picker before the app received the JSON file. Try the compatibility file chooser instead?",
              "Choose JSON"
            );
            if (!useCompatibilityPicker) {
              lastLoadDiagnostics = {
                ...lastLoadDiagnostics,
                status: "cancelled",
                completedAt: new Date().toISOString(),
                reason: "The Open dialog did not return a file, and the compatibility chooser was declined."
              };
              toast("Load cancelled; no file was opened.", "info");
              return false;
            }
            stage = "compatibility_file_input";
            method = "html-file-input";
            file = await chooseJsonFileWithInput();
          }
        } else {
          stage = "compatibility_file_input";
          method = "html-file-input";
          file = await chooseJsonFileWithInput();
        }

        if (!file) {
          lastLoadDiagnostics = {
            ...lastLoadDiagnostics,
            status: "cancelled",
            completedAt: new Date().toISOString(),
            stage,
            reason: "No JSON file was selected in the compatibility chooser.",
            fallbackFrom: pickerError
          };
          return false;
        }

        stage = "import_json";
        const disk = global.JobFile.describe(await file.text());
        // Check the whole job before asking about unsaved work.
        ExcelImport.readJobPayload(disk.payload, file.name);
        if (openingRevision !== revision) throw new Error("Work changed while opening. Please try again.");
        if (hasUnsavedChanges && !await confirmFallback(
          "Open another job?", "Unsaved changes and the current undo history will be discarded.", "Open job"
        )) {
          lastLoadDiagnostics = { ...lastLoadDiagnostics, status: "cancelled", stage, reason: "Kept current work." };
          return false;
        }
        if (openingRevision !== revision) throw new Error("Work changed while opening. Please try again.");
        installFile(disk, file.name, selectedHandle);
        if (!session.handle) global.JobHandles.forget();
        else {
          try {
            await rememberHandle();
          } catch (error) {
            lastLoadDiagnostics.warning = errorDetails(error, "remember_save_location");
            console.warn("Could not remember the JSON file location after loading.", error);
          }
        }
        lastLoadDiagnostics = {
          ...lastLoadDiagnostics,
          status: "loaded",
          completedAt: new Date().toISOString(),
          fileName: file.name || "",
          method,
          location: method === "file-system-access-api"
            ? "The location selected in the Open dialog. The browser does not expose its full path to the app."
            : "Selected through the browser's compatibility file chooser; the full path is not exposed to the app.",
          locationKnown: false,
          stage,
          reason: "The JSON file was selected and imported successfully.",
          fallbackFrom: pickerError
        };
        toast("JSON loaded.", "success");
        return true;
      } catch (error) {
        lastLoadDiagnostics = {
          ...lastLoadDiagnostics,
          status: "failed",
          completedAt: new Date().toISOString(),
          fileName: file?.name || lastLoadDiagnostics.fileName,
          method,
          stage,
          reason: String(error?.message || error || "Unknown load error"),
          error: errorDetails(error, stage),
          fallbackFrom: pickerError
        };
        throw error;
      }
    }

    return {
      // The question about a conflict starts its own file operations, so it
      // waits until this one ends.
      saveLocalFile: async () => {
        const result = await exclusive(saveJob);
        return result?.conflict ? onConflict(result.conflict) : result;
      },
      loadLocalFile: () => exclusive(openJob),
      autosave: options => exclusive(() => writeJob(options)),
      openHandle: handle => exclusive(() => openHandle(handle)),
      readDisk: () => exclusive(readDisk),
      serializeJob,
      hasPermission,
      markDirty,
      markClean,
      updateSaveButtonState,
      fileHandle: () => session.handle,
      /** The operator chose this tab's version over the one on disk. */
      keepOverDisk(disk) {
        Object.assign(session, { stamp: disk.stamp, jobName: disk.jobName, ocalc: disk.ocalc });
        hasUnsavedChanges = hasCommittedChanges = true;
        updateSaveButtonState();
      },
      hasUnsavedChanges: () => hasUnsavedChanges,
      hasCommittedChanges: () => hasCommittedChanges,
      revision: () => revision,
      getSaveDiagnostics: () => JSON.parse(JSON.stringify(lastSaveDiagnostics)),
      getLoadDiagnostics: () => JSON.parse(JSON.stringify(lastLoadDiagnostics)),
      /** A new Excel job never continues in the file of the former one. */
      resetSaveFileHandle: () => {
        session = emptySession();
        global.JobHandles.forget();
        lastSaveDiagnostics = emptySaveDiagnostics();
        lastLoadDiagnostics = emptyLoadDiagnostics();
        updateSaveButtonState();
      },
      captureDirtyState,
      restoreDirtyState
    };
  }

  global.AppPersistence = Object.freeze({ create, safeJobFilePart: global.JobFileName.safeJobFilePart });
})(window);
