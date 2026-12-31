(function (global) {
  "use strict";

  // Remembers which file each browser tab was working on. The id lives in
  // sessionStorage, so two tabs with two jobs never exchange their files.
  const DATABASE = "poleCalculatorFileHandles";
  const STORE = "handles";
  const LAST_KEY = "currentSaveFile";
  const FORMER_DIRECTORY_KEY = "jobExportDirectory";
  const TAB_KEY = "poleCalculatorJobFile";
  const TAB_PREFIX = "tab:";
  const KEEP_MS = 30 * 24 * 60 * 60 * 1000;

  function open() {
    return new Promise((resolve, reject) => {
      if (!global.indexedDB) return resolve(null);
      const request = global.indexedDB.open(DATABASE, 1);
      request.onupgradeneeded = () => request.result.createObjectStore(STORE);
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
  }

  async function withStore(mode, run) {
    const db = await open();
    if (!db) return null;
    try {
      return await new Promise((resolve, reject) => {
        const tx = db.transaction(STORE, mode);
        let request = null;
        tx.oncomplete = () => resolve(request?.result ?? null);
        tx.onerror = tx.onabort = () => reject(tx.error);
        request = run(tx.objectStore(STORE));
      });
    } finally {
      db.close();
    }
  }

  function tabId() {
    try { return global.sessionStorage?.getItem(TAB_KEY) || ""; } catch { return ""; }
  }

  function setTabId(id) {
    try {
      if (id) global.sessionStorage?.setItem(TAB_KEY, id);
      else global.sessionStorage?.removeItem(TAB_KEY);
    } catch { /* Without session storage only "Continue" is lost. */ }
  }

  // A duplicated tab copies the id. A new id per chosen file keeps the
  // original tab on its own job.
  async function remember({ handle, jobName, fileName, sameFile = false }) {
    if (!handle) return;
    const id = sameFile && tabId() || `${TAB_PREFIX}${Date.now()}:${Math.random().toString(36).slice(2)}`;
    await withStore("readwrite", store => {
      store.put(handle, LAST_KEY);
      return store.put({ handle, jobName, fileName }, id);
    });
    setTabId(id);
  }

  async function current() {
    const id = tabId();
    const record = id ? await withStore("readonly", store => store.get(id)) : null;
    return record?.handle ? record : null;
  }

  function last() {
    return withStore("readonly", store => store.get(LAST_KEY));
  }

  function forget() {
    setTabId("");
  }

  async function prune(now = Date.now()) {
    const keys = await withStore("readonly", store => store.getAllKeys());
    const own = tabId();
    const old = (keys || []).filter(key => key === FORMER_DIRECTORY_KEY
      || String(key).startsWith(TAB_PREFIX) && key !== own && now - Number(String(key).split(":")[1]) > KEEP_MS);
    if (old.length) await withStore("readwrite", store => { old.forEach(key => store.delete(key)); });
  }

  global.JobHandles = Object.freeze({ current, forget, last, prune, remember });
})(window);
