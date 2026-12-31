"use strict";

const fs = require("node:fs");
const path = require("node:path");
const { createCalculator } = require("./calculator-context.js");
const { createClock, createIndexedDB, createSessionStorage } = require("./browser-storage.js");

const fixture = () => JSON.parse(fs.readFileSync(path.join(__dirname, "..", "fixtures", "one-file-job-state.json"), "utf8"));

/**
 * The page without its renderers: real state, calculations, history, file and
 * autosave code over a fake browser. Dialog answers are given by title.
 */
function createPage({ indexedDB = createIndexedDB(), session = {}, supported = true, pickSave = null, pickOpen = null } = {}) {
  const clock = createClock();
  const listeners = {};
  const listen = (name, run) => { (listeners[name] ||= []).push(run); };
  const page = {
    clock, indexedDB, session, toasts: [], dialogs: [], answers: {}, busy: false, downloads: [], statuses: [],
    activeElement: null, pickers: 0, openDialog: false, renders: []
  };
  const element = () => ({
    textContent: "", title: "", dataset: {}, classes: new Set(["hidden"]), listeners: {},
    classList: { toggle(name, on) { if (on) this.owner.classes.add(name); else this.owner.classes.delete(name); } },
    addEventListener(name, run) { this.listeners[name] = run; }
  });
  const els = Object.fromEntries(["saveLocalBtn", "saveStatusState", "saveStatusDetail", "saveStatusActionBtn", "versionsBtn"].map(id => {
    const item = element();
    item.classList.owner = item;
    return [id, item];
  }));
  const document = {
    visibilityState: "visible",
    get activeElement() { return page.activeElement; },
    querySelector: () => page.openDialog ? {} : null,
    addEventListener: listen
  };
  const picker = {};
  if (supported) {
    picker.showSaveFilePicker = async () => { page.pickers++; return pickSave; };
    picker.showOpenFilePicker = async () => [pickOpen];
  }
  const window = createCalculator({
    indexedDB, sessionStorage: createSessionStorage(session),
    setTimeout: clock.setTimeout, clearTimeout: clock.clearTimeout, addEventListener: listen,
    console: { ...console, warn() {}, error() {} }, ...picker
  });
  // The export module draws controls when it finds a document while loading.
  window.document = document;
  ["job-sync"].forEach(name => {
    const file = path.join(__dirname, "..", "..", "js", "ui", `${name}.js`);
    require("node:vm").runInNewContext(fs.readFileSync(file, "utf8"), { window, Date, JSON, Promise, Set }, { filename: file });
  });
  const S = window.AppStore;
  let persistence = null;
  let history = null;
  let sync = null;
  const markDirty = options => persistence?.markDirty(options);
  const toast = (...args) => { page.toasts.push(args); };

  function install(candidate, { fromJson = false, restored = false } = {}) {
    if (!fromJson) history.recordUndoSnapshot();
    S.installJob(candidate, () => window.Calculations.recalculateAll());
    if (fromJson) {
      history.startJob();
      sync.jobChanged();
      return;
    }
    if (!restored) {
      persistence.resetSaveFileHandle();
      sync.jobChanged();
    }
    markDirty();
  }

  async function openAppDialog(dialog) {
    page.dialogs.push(dialog);
    const answer = page.answers[dialog.title];
    return typeof answer === "function" ? answer(dialog) : answer ?? null;
  }

  sync = window.JobSync.create({
    S, els, toast, escapeHtml: String, openAppDialog,
    recordUndoSnapshot: () => history.recordUndoSnapshot(),
    renderPoles: ids => { page.renders.push(ids); window.Calculations.recalculateAll(); },
    markDirty,
    isBusy: () => page.busy,
    runFileOperation: async run => {
      page.busy = true;
      try { return await run(); } finally { page.busy = false; }
    },
    installVersion(state, name) {
      const { ocalcApplied, poles } = S.getState();
      const open = Object.keys(poles || {}).length > 0;
      const candidate = window.ExcelImport.readJobPayload({ state }, name);
      if (open && ocalcApplied) candidate.ocalcApplied = ocalcApplied;
      install(candidate, { restored: open });
    }
  });
  persistence = window.AppPersistence.create({
    S, Calculations: window.Calculations, ExcelImport: window.ExcelImport, els, toast,
    ProjectExport: { downloadJson: (name, data) => page.downloads.push({ name, data }) },
    installLoadedJob: candidate => install(candidate, { fromJson: true }),
    confirmFallback: async title => Boolean(page.answers[title]),
    ...sync.hooks
  });
  sync.connect(persistence);
  history = window.AppHistory.create({
    S, Calculations: window.Calculations, ExcelReview: { runReview() {} }, markDirty, render() {}, toast
  });
  S.resetState();

  return Object.assign(page, {
    window, S, persistence, history, els, sync, clock,
    importJob: (job = fixture()) => install(window.ExcelImport.readJobPayload({ state: job }, `${job.jobName}.xlsx`)),
    edit(spanId, poleId, field, value) {
      history.recordUndoSnapshot();
      window.Calculations.updateSpanSideField(spanId, poleId, field, value, true);
      window.Calculations.recalculateAll();
    },
    side: (spanId, poleId) => S.getState().spanSides[S.keyForSpanSide(spanId, poleId)],
    fire: async name => { (listeners[name] || []).forEach(run => run({})); await clock.advance(0); },
    status: () => ({
      state: els.saveStatusState.textContent,
      detail: els.saveStatusDetail.textContent,
      action: els.saveStatusActionBtn.classes.has("hidden") ? "" : els.saveStatusActionBtn.textContent
    }),
    click: async id => { els[id].listeners.click(); await clock.advance(0); },
    async settle(promise) {
      let done = false;
      const result = Promise.resolve(promise).finally(() => { done = true; });
      result.catch(() => {});
      for (let i = 0; !done && i < 200; i++) await clock.advance(1);
      return result;
    }
  });
}

module.exports = { createPage, fixture };
