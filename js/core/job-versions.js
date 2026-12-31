(function (global) {
  "use strict";

  // The last versions of each job, kept in this browser. Autosave removed the
  // option of closing without saving, so an earlier version must stay reachable.
  const DATABASE = "poleCalculatorJobVersions";
  const INDEX = "index";
  const CONTENT = "content";
  const MAX_VERSIONS = 10;
  const MAX_JOBS = 40;
  // Automatic saves within this time share one version. Without it, ten
  // versions would cover less than a minute of work.
  const MERGE_MS = 3 * 60 * 1000;

  function open() {
    return new Promise((resolve, reject) => {
      if (!global.indexedDB) return resolve(null);
      const request = global.indexedDB.open(DATABASE, 1);
      request.onupgradeneeded = () => {
        request.result.createObjectStore(INDEX);
        request.result.createObjectStore(CONTENT);
      };
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
  }

  async function transaction(mode, run) {
    const db = await open();
    if (!db) return null;
    try {
      return await new Promise((resolve, reject) => {
        const tx = db.transaction([INDEX, CONTENT], mode);
        let result = null;
        tx.oncomplete = () => resolve(result);
        tx.onerror = tx.onabort = () => reject(tx.error || new Error("The browser stopped the operation."));
        run(tx.objectStore(INDEX), tx.objectStore(CONTENT), value => { result = value; });
      });
    } finally {
      db.close();
    }
  }

  function jobKey(jobName) {
    return global.JobFileName.safeJobFilePart(jobName).toLowerCase();
  }

  function fingerprint(text) {
    let hash = 5381;
    for (let i = 0; i < text.length; i++) hash = (hash * 33 ^ text.charCodeAt(i)) >>> 0;
    return `${text.length}:${hash}`;
  }

  // The newest "opened" version stays until the end: it is the job as it was
  // before this session changed anything.
  function trim(versions) {
    const removed = [];
    while (versions.length > MAX_VERSIONS) {
      const keep = versions.findIndex(version => version.kind === "opened");
      const position = versions.length - 1 === keep ? versions.length - 2 : versions.length - 1;
      removed.push(...versions.splice(position, 1));
    }
    return removed;
  }

  function put({ jobName, fileName = "", stateText, poles = 0, kind = "auto", now = Date.now() }) {
    const key = jobKey(jobName);
    const mark = fingerprint(stateText);
    return transaction("readwrite", (index, content) => {
      const request = index.get(key);
      request.onsuccess = () => {
        const versions = (request.result?.versions || []).slice();
        const latest = versions[0];
        if (latest?.mark === mark) return;
        const merge = kind === "auto" && latest?.kind === "auto" && now - latest.startedAt < MERGE_MS;
        const version = {
          id: merge ? latest.id : `${key}|${now}|${Math.random().toString(36).slice(2)}`,
          startedAt: merge ? latest.startedAt : now,
          savedAt: now,
          kind, mark, poles, fileName, jobName
        };
        if (merge) versions[0] = version;
        else versions.unshift(version);
        trim(versions).forEach(old => content.delete(old.id));
        content.put(stateText, version.id);
        index.put({ jobKey: key, jobName, savedAt: now, versions }, key);
      };
    });
  }

  // Frees the oldest job that is not in use, then the oldest versions of the
  // current one. Returns false when nothing is left to remove.
  function free(currentKey) {
    return transaction("readwrite", (index, content, done) => {
      const request = index.getAll();
      request.onsuccess = () => {
        const jobs = (request.result || []).sort((a, b) => a.savedAt - b.savedAt);
        const other = jobs.find(job => job.jobKey !== currentKey);
        if (other) {
          other.versions.forEach(version => content.delete(version.id));
          index.delete(other.jobKey);
          return done(true);
        }
        const own = jobs.find(job => job.jobKey === currentKey);
        if (!own || own.versions.length < 2) return done(false);
        content.delete(own.versions[own.versions.length - 1].id);
        index.put({ ...own, versions: own.versions.slice(0, -1) }, own.jobKey);
        done(true);
      };
    });
  }

  function isQuota(error) {
    return error?.name === "QuotaExceededError";
  }

  async function add(entry) {
    for (;;) {
      try {
        await put(entry);
        break;
      } catch (error) {
        if (!isQuota(error) || !await free(jobKey(entry.jobName))) throw error;
      }
    }
    if (entry.kind === "opened" && (await jobs()).length > MAX_JOBS) await free(jobKey(entry.jobName));
  }

  async function jobs() {
    return (await transaction("readonly", (index, content, done) => {
      const request = index.getAll();
      request.onsuccess = () => done(request.result || []);
    })) || [];
  }

  /** Newest first. Without a job name, the versions of every job. */
  async function list(jobName = "") {
    const key = jobName ? jobKey(jobName) : "";
    return (await jobs())
      .filter(job => !key || job.jobKey === key)
      .flatMap(job => job.versions)
      .sort((a, b) => b.savedAt - a.savedAt);
  }

  function read(id) {
    return transaction("readonly", (index, content, done) => {
      const request = content.get(id);
      request.onsuccess = () => done(request.result ?? null);
    });
  }

  global.JobVersions = Object.freeze({ MAX_VERSIONS, MERGE_MS, add, list, read });
})(window);
