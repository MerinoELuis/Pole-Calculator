(function (global) {
  "use strict";

  // Decides when the open job is written. Persistence does the writing. This
  // module never opens a picker, never asks for permission and never downloads.
  const DELAY_MS = 2000;
  const BUSY_MS = 1000;
  const RETRY_MS = Object.freeze([5000, 15000, 30000, 60000]);

  function create({
    persistence, toast, setStatus, chooseVersion, reopenFile,
    isBusy = () => false, hasPendingInput = () => false, hasOpenDialog = () => false,
    hasJob = () => true, keepVersion = async () => true, onDisk = () => {}
  }) {
    const supported = typeof global.showSaveFilePicker === "function";
    let timer = null;
    let running = false;
    let checking = false;
    let failures = 0;
    let conflict = null;
    let resolving = null;

    const pause = () => new Promise(resolve => global.setTimeout(resolve, 0));

    function cancelTimer() {
      if (timer !== null) global.clearTimeout(timer);
      timer = null;
    }

    function wait(ms) {
      cancelTimer();
      timer = global.setTimeout(() => {
        timer = null;
        void run();
      }, ms);
    }

    function showResting() {
      if (conflict) {
        return setStatus({ state: "unsaved", detail: "This job was saved somewhere else.", action: "conflict" });
      }
      if (!hasJob()) return setStatus({ state: "empty" });
      if (!supported) {
        return setStatus({
          state: persistence.hasUnsavedChanges() ? "unsaved" : "saved",
          detail: "This browser does not save automatically. Use Save, or open the page in Chrome or Edge."
        });
      }
      if (!persistence.fileHandle()) {
        return setStatus(persistence.hasUnsavedChanges()
          ? { state: "unsaved", detail: "Click Save to choose the job file. After that it saves automatically." }
          : { state: "saved", detail: "Automatic saving starts after you choose the job file with Save." });
      }
      if (!persistence.hasUnsavedChanges()) return setStatus({ state: "saved" });
      if (!persistence.hasCommittedChanges() && hasPendingInput()) {
        return setStatus({ state: "unsaved", detail: "Finish the field you are editing." });
      }
      setStatus({ state: "unsaved" });
    }

    /** Call after every change. */
    function schedule() {
      showResting();
      if (!supported || conflict || !persistence.fileHandle()) return;
      wait(DELAY_MS);
    }

    function fail(error) {
      const delay = RETRY_MS[Math.min(failures, RETRY_MS.length - 1)];
      failures++;
      global.console?.warn?.("Automatic saving failed; it will be tried again.", error);
      setStatus({
        state: "unsaved",
        detail: error?.name === "NotFoundError"
          ? "The job file was not found. Click Save to choose where to save it."
          : `The job file could not be written. ${error?.code ? `${error.message} ` : ""}Trying again.`
      });
      wait(delay);
    }

    async function run() {
      cancelTimer();
      const handle = persistence.fileHandle();
      if (!supported || conflict || !handle || !persistence.hasUnsavedChanges()) return showResting();
      if (running || isBusy()) return wait(BUSY_MS);
      if (!persistence.hasCommittedChanges()) {
        // Typed and then left as it was: there is nothing to write.
        if (!hasPendingInput()) persistence.markClean();
        return showResting();
      }
      running = true;
      try {
        if (!await persistence.hasPermission(handle)) {
          return setStatus({ state: "unsaved", detail: "Click Save to let the browser write the job file again." });
        }
        setStatus({ state: "saving" });
        const result = await persistence.autosave({ pause, cancelled: isBusy });
        if (result.status === "conflict") return pauseFor(result.disk);
        failures = 0;
        if (persistence.hasCommittedChanges()) schedule();
        else showResting();
      } catch (error) {
        if (persistence.fileHandle() === handle) fail(error);
        else showResting();
      } finally {
        running = false;
      }
    }

    /** Save now what is waiting, for example before O-Calc reads the file. */
    function flush() {
      if (timer !== null && !failures) void run();
    }

    function pauseFor(disk) {
      conflict = disk;
      cancelTimer();
      showResting();
      // Opening a dialog closes the one on screen, so wait for the button.
      if (!hasOpenDialog()) void resolve();
    }

    /** Asks which version stays. Nothing is replaced before the answer. */
    function resolve(disk = conflict) {
      if (disk) conflict = disk;
      if (!conflict) return Promise.resolve(true);
      if (!resolving) resolving = ask().finally(() => { resolving = null; });
      return resolving;
    }

    async function ask() {
      cancelTimer();
      showResting();
      const asked = conflict;
      const choice = await chooseVersion(asked);
      if (conflict !== asked || !choice) {
        showResting();
        return false;
      }
      if (!await keepVersion(choice === "file" ? null : asked)) return false;
      try {
        if (choice === "file") {
          await reopenFile();
          conflict = null;
          showResting();
          return true;
        }
        persistence.keepOverDisk(asked);
        conflict = null;
        await run();
        return !persistence.hasUnsavedChanges();
      } catch (error) {
        toast(`The job file could not be opened: ${error.message}`, "error");
        showResting();
        return false;
      }
    }

    /** Looks at the file after a reload or when the window is used again. */
    async function check() {
      const handle = persistence.fileHandle();
      if (!supported || checking || running || conflict || !handle || isBusy()) return;
      checking = true;
      try {
        if (!await persistence.hasPermission(handle, { mode: "read" })) return;
        const result = await persistence.readDisk();
        if (!result) return;
        if (!result.known) return pauseFor(result.disk);
        onDisk(result.disk);
      } catch (error) {
        // A program may be replacing the file now. The next look or save tells.
        global.console?.warn?.("The job file could not be checked.", error);
      } finally {
        checking = false;
      }
    }

    /** The file was written or opened, here or with the Save button. */
    function saved() {
      failures = 0;
      conflict = null;
      showResting();
    }

    /** Another job is open now. */
    function reset() {
      cancelTimer();
      conflict = null;
      failures = 0;
      showResting();
    }

    return { check, flush, refreshStatus: showResting, reset, resolve, saved, schedule, supported };
  }

  global.Autosave = Object.freeze({ DELAY_MS, RETRY_MS, create });
})(window);
