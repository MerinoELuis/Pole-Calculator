(function (global) {
  "use strict";

  // One job, one file: docs/integrations/JobFile.md. This module knows the
  // format and the safe read/write cycle. It holds no job of its own.
  const APP = "pole-calculator";
  const FILE_VERSION = 2;
  const MAX_ATTEMPTS = 4;

  function isRecord(value) {
    return Boolean(value && typeof value === "object" && !Array.isArray(value));
  }

  function jobFileError(code, message) {
    const error = new Error(message);
    error.code = code;
    return error;
  }

  function newSaveId() {
    return global.crypto?.randomUUID?.()
      || `${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}${Math.random().toString(36).slice(2)}`;
  }

  // Former saves have no fileVersion and still open.
  function assertSupported(payload) {
    if (payload?.app && payload.app !== APP) {
      throw jobFileError("OTHER_APP", "This file belongs to another program. Choose a job saved by Pole Calculator.");
    }
    if (payload?.fileVersion === undefined) return;
    if (Number.isInteger(payload.fileVersion) && payload.fileVersion > FILE_VERSION) {
      throw jobFileError("NEWER_VERSION", "This job was saved by a newer version of Pole Calculator. Reload the page to update it, then open the job again.");
    }
    if (payload.fileVersion !== FILE_VERSION) {
      throw jobFileError("UNKNOWN_VERSION", "This job file has an unknown format version. Nothing was opened.");
    }
  }

  // The page never edits ocalc; it returns what the file holds.
  function ocalcOf(payload) {
    const ocalc = payload?.ocalc;
    if (!isRecord(ocalc)) return { poles: {} };
    return isRecord(ocalc.poles) ? ocalc : { ...ocalc, poles: {} };
  }

  // Identifies the last page save. A former file has no saveId, so its date
  // stands in for one.
  function stampOf(payload) {
    if (!isRecord(payload)) return "";
    return typeof payload.saveId === "string" && payload.saveId ? payload.saveId : `former:${payload.exportedAt || ""}`;
  }

  function describe(text) {
    if (!String(text).trim()) return { text, empty: true, payload: null, stamp: "", jobName: "", ocalc: ocalcOf(null) };
    let payload;
    try {
      payload = JSON.parse(text);
    } catch {
      throw jobFileError("UNREADABLE", "The job file is incomplete or damaged.");
    }
    if (!isRecord(payload)) throw jobFileError("UNREADABLE", "The job file does not contain a job.");
    return {
      text,
      empty: false,
      payload,
      stamp: stampOf(payload),
      jobName: String(payload.state?.jobName || ""),
      ocalc: ocalcOf(payload)
    };
  }

  async function read(handle) {
    return describe(await (await handle.getFile()).text());
  }

  // stateText and exportsText are already serialized, so a retry that only
  // changes ocalc does not serialize the job again.
  function compose({ appVersion, saveId, exportedAt, sourceFile, stateText, exportsText, ocalc }) {
    const fields = [
      ["app", JSON.stringify(APP)],
      ["fileVersion", JSON.stringify(FILE_VERSION)],
      ["appVersion", JSON.stringify(String(appVersion || "unknown"))],
      ["saveId", JSON.stringify(saveId)],
      ["exportedAt", JSON.stringify(exportedAt)],
      ["sourceFile", JSON.stringify(sourceFile || "")],
      ["state", stateText],
      ["exports", exportsText],
      ["ocalc", JSON.stringify(ocalc)]
    ];
    return `{\n${fields.map(([key, value]) => `  "${key}": ${value}`).join(",\n")}\n}\n`;
  }

  /**
   * Read, compare, write and check again.
   * known: { stamps, jobName } of the last page save this tab read or wrote.
   * replace: the operator just chose this file, so its content may be replaced.
   * draft(disk): returns { saveId, text(ocalc) }, or null to stop.
   */
  async function write({ handle, known, replace = false, memoryOcalc, draft }) {
    for (let attempt = 0; attempt < MAX_ATTEMPTS; attempt++) {
      const before = replace
        ? { text: await (await handle.getFile()).text(), empty: true, ocalc: memoryOcalc || ocalcOf(null) }
        : await read(handle);
      if (!replace) {
        if (before.empty) throw jobFileError("UNREADABLE", "The job file is empty.");
        if (!known.stamps.includes(before.stamp) || before.jobName !== known.jobName) {
          return { status: "conflict", disk: before };
        }
      }
      const next = await draft(before);
      if (!next) return { status: "stopped" };
      const text = next.text(before.ocalc);
      const writable = await handle.createWritable();
      try {
        await writable.write(text);
        // The file keeps its old content until close(). Look once more, so a
        // plugin run that finished in the meantime is not replaced.
        if (await (await handle.getFile()).text() !== before.text) {
          await writable.abort?.();
          continue;
        }
      } catch (error) {
        try { await writable.abort?.(); } catch { /* The first error matters. */ }
        throw error;
      }
      next.beforeClose?.();
      await writable.close();
      const after = await read(handle);
      if (after.stamp !== next.saveId) return { status: "conflict", disk: after };
      return { status: "saved", next, disk: after };
    }
    throw jobFileError("BUSY", "Another program keeps changing the job file.");
  }

  global.JobFile = Object.freeze({
    APP, FILE_VERSION, assertSupported, compose, describe, newSaveId, ocalcOf, read, stampOf, write
  });
})(window);
