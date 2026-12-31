"use strict";

// Small in-memory versions of the browser storage that the job file uses.

function createIndexedDB() {
  const databases = new Map();
  const failures = [];
  const indexedDB = {
    /** The next writes that match fail like a full disk. */
    failPut: (matches, times = 1) => failures.push({ matches, times }),
    values: (database, store) => databases.get(database)?.get(store),
    open(name) {
      const request = {};
      queueMicrotask(() => {
        const isNew = !databases.has(name);
        if (isNew) databases.set(name, new Map());
        const stores = databases.get(name);
        request.result = {
          createObjectStore(store) { stores.set(store, new Map()); },
          transaction: () => transaction(stores),
          close() {}
        };
        if (isNew) request.onupgradeneeded?.();
        request.onsuccess?.();
      });
      return request;
    }
  };

  function transaction(stores) {
    const before = new Map(Array.from(stores, ([name, values]) => [name, new Map(values)]));
    let pending = 0;
    let finished = false;
    const tx = { error: null, objectStore };

    function settle() {
      queueMicrotask(() => {
        if (pending || finished) return;
        finished = true;
        tx.oncomplete?.();
      });
    }

    function request(run) {
      const result = {};
      pending++;
      queueMicrotask(() => {
        if (finished) return;
        try {
          result.result = run();
          result.onsuccess?.();
        } catch (error) {
          finished = true;
          tx.error = error;
          before.forEach((values, name) => stores.set(name, values));
          tx.onabort?.();
          return;
        }
        pending--;
        settle();
      });
      return result;
    }

    function objectStore(name) {
      return {
        get: key => request(() => stores.get(name).get(key)),
        getAll: () => request(() => Array.from(stores.get(name).values())),
        getAllKeys: () => request(() => Array.from(stores.get(name).keys())),
        delete: key => request(() => { stores.get(name).delete(key); }),
        put: (value, key) => request(() => {
          const failure = failures.find(item => item.times > 0 && item.matches(name, key));
          if (failure) {
            failure.times--;
            throw new DOMException("The disk is full", "QuotaExceededError");
          }
          stores.get(name).set(key, value);
          return key;
        })
      };
    }

    settle();
    return tx;
  }

  return indexedDB;
}

function createSessionStorage(values = {}) {
  return {
    getItem: key => values[key] ?? null,
    setItem: (key, value) => { values[key] = String(value); },
    removeItem: key => { delete values[key]; }
  };
}

/** A file on disk with the parts of FileSystemFileHandle that the page uses. */
function createFile({ name = "Job_Pole_Calculator.json", text = "", permission = "granted" } = {}) {
  const file = {
    name,
    text,
    permission,
    writes: 0,
    open: 0,
    maxOpen: 0,
    requests: 0,
    beforeClose: null,
    beforeWrite: null,
    writeError: null,
    async queryPermission() { return file.permission; },
    async requestPermission() { file.requests++; file.permission = "granted"; return "granted"; },
    async getFile() {
      const content = file.text;
      return { name: file.name, text: async () => content };
    },
    async createWritable() {
      if (file.writeError) throw file.writeError;
      file.open++;
      file.maxOpen = Math.max(file.maxOpen, file.open);
      let next = "";
      return {
        async write(value) { await file.beforeWrite?.(); next = value; },
        async abort() { file.open--; },
        async close() {
          await file.beforeClose?.();
          file.text = next;
          file.writes++;
          file.open--;
        }
      };
    },
    json: () => JSON.parse(file.text),
    /** What O-Calc or another tab does: change the file from outside. */
    edit(change) {
      const value = JSON.parse(file.text);
      file.text = JSON.stringify(change(value) || value);
    }
  };
  return file;
}

/** setTimeout that moves only when the test says so. */
function createClock() {
  let now = 0;
  let nextId = 1;
  const timers = new Map();
  const settle = () => new Promise(resolve => setImmediate(resolve));
  return {
    setTimeout(run, delay = 0) { timers.set(nextId, { run, at: now + delay }); return nextId++; },
    clearTimeout(id) { timers.delete(id); },
    async advance(ms) {
      const end = now + ms;
      for (let i = 0; i < 5; i++) await settle();
      for (;;) {
        const due = Array.from(timers).filter(([, timer]) => timer.at <= end).sort((a, b) => a[1].at - b[1].at)[0];
        if (!due) break;
        now = Math.max(now, due[1].at);
        timers.delete(due[0]);
        due[1].run();
        for (let i = 0; i < 5; i++) await settle();
      }
      now = end;
    }
  };
}

module.exports = { createClock, createFile, createIndexedDB, createSessionStorage };
