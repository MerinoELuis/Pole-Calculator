"use strict";

const assert = require("node:assert/strict");
const { createFile, createIndexedDB, createSessionStorage } = require("./helpers/browser-storage.js");
const { createPage } = require("./helpers/job-page.js");

const CONFLICT = "This job was saved somewhere else";
const plain = value => JSON.parse(JSON.stringify(value));

async function savedPage(options = {}) {
  const file = options.pickSave || createFile();
  const page = createPage({ ...options, pickSave: file });
  page.sync.start();
  page.importJob();
  await page.settle(page.persistence.saveLocalFile());
  await page.clock.advance(5000);
  return { page, file };
}

const tests = {
  async "saves two seconds after the last change, without pickers, questions or downloads"() {
    const { page, file } = await savedPage();
    assert.equal(page.status().state, "Saved");
    const writes = file.writes;
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    assert.equal(page.status().state, "Not saved");
    await page.clock.advance(1500);
    page.edit("S1", "P1", "proposedHOA", "22'4\"");
    await page.clock.advance(1500);
    assert.equal(file.writes, writes, "the wait starts again with each change");
    await page.clock.advance(1000);
    assert.equal(file.writes, writes + 1);
    assert.equal(page.status().state, "Saved");
    assert.equal(page.persistence.hasUnsavedChanges(), false);
    const saved = file.json();
    assert.equal(saved.fileVersion, 2);
    assert.equal(saved.state.spanSides.S1__P1.proposedHOA, "22'4\"");
    assert.equal(saved.exports.autoProposed.data.poles[0].spans[0].hoa, 268, "the outputs match the saved heights");
    assert.equal(page.pickers, 1, "only the first Save chose a file");
    assert.equal(file.requests, 0);
    assert.equal(page.downloads.length, 0);
  },

  async "never picks a file on its own"() {
    const page = createPage({ pickSave: createFile() });
    page.importJob();
    await page.clock.advance(60000);
    assert.equal(page.pickers, 0);
    assert.equal(page.downloads.length, 0);
    assert.equal(page.status().state, "Not saved");
    assert.match(page.status().detail, /Click Save to choose/);
  },

  async "never runs two saves at once and saves a change made during a save"() {
    const { page, file } = await savedPage();
    let release;
    file.beforeClose = () => new Promise(resolve => { release = resolve; });
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    await page.clock.advance(2100);
    assert.equal(file.open, 1);
    page.edit("S1", "P1", "proposedHOA", "22'8\"");
    const manual = page.persistence.saveLocalFile();
    await page.clock.advance(10000);
    assert.equal(file.maxOpen, 1);
    file.beforeClose = null;
    release();
    await page.settle(manual);
    await page.clock.advance(5000);
    assert.equal(file.maxOpen, 1);
    assert.equal(file.json().state.spanSides.S1__P1.proposedHOA, "22'8\"");
    assert.equal(page.status().state, "Saved");
  },

  async "tries again after a failure and only shows it"() {
    const { page, file } = await savedPage();
    const before = file.text;
    file.writeError = new Error("locked");
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    await page.clock.advance(2100);
    assert.equal(page.status().state, "Not saved");
    assert.match(page.status().detail, /Trying again/);
    assert.equal(file.text, before);
    assert.equal(page.downloads.length, 0);
    file.writeError = null;
    await page.clock.advance(5000);
    assert.equal(page.status().state, "Saved");
    assert.equal(file.json().state.spanSides.S1__P1.proposedHOA, "22'6\"");
  },

  async "asks for permission only through Save"() {
    const { page, file } = await savedPage();
    file.permission = "prompt";
    const writes = file.writes;
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    await page.clock.advance(30000);
    assert.equal(file.requests, 0);
    assert.equal(file.writes, writes);
    assert.match(page.status().detail, /Click Save to let the browser write/);
    await page.settle(page.persistence.saveLocalFile());
    assert.equal(file.requests, 1);
    assert.equal(file.writes, writes + 1);
  },

  async "waits for a running operation and for the text being typed"() {
    const { page, file } = await savedPage();
    const writes = file.writes;
    page.busy = true;
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    await page.clock.advance(20000);
    assert.equal(file.writes, writes, "Auto Proposed or an import is not saved half way");
    page.busy = false;
    await page.clock.advance(2000);
    assert.equal(file.writes, writes + 1);

    page.activeElement = { tagName: "INPUT", type: "text", matches: () => true, value: "23", defaultValue: "22'6\"" };
    page.persistence.markDirty({ draft: true });
    await page.clock.advance(10000);
    assert.equal(file.writes, writes + 1, "half a height is not written");
    assert.match(page.status().detail, /Finish the field/);
    assert.equal(page.persistence.hasUnsavedChanges(), true);
    page.activeElement = null;
    await page.fire("focusout");
    await page.clock.advance(2100);
    assert.equal(page.status().state, "Saved", "a field left as it was has nothing to save");
  },

  async "saves at once when the window loses the focus"() {
    const { page, file } = await savedPage();
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    await page.fire("blur");
    await page.clock.advance(100);
    assert.equal(file.json().state.spanSides.S1__P1.proposedHOA, "22'6\"");
  },

  async "recalculates once per saved change"() {
    const { page, file } = await savedPage();
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    await page.clock.advance(3000);
    const writes = file.writes;
    await page.fire("focus");
    await page.clock.advance(60000);
    assert.equal(file.writes, writes, "an unchanged job is not written again");
  },

  async "another tab saved: pauses, asks and replaces nothing"() {
    const { page, file } = await savedPage();
    file.edit(value => { value.saveId = "other-tab"; value.state.spanSides.S1__P1.proposedHOA = "20'"; });
    const foreign = file.text;
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    await page.clock.advance(3000);
    assert.equal(page.dialogs.at(-1).title, CONFLICT);
    assert.equal(file.text, foreign, "Cancel leaves the file as it is");
    assert.equal(page.status().action, "Choose version");
    page.edit("S1", "P1", "proposedHOA", "22'7\"");
    await page.clock.advance(120000);
    assert.equal(file.text, foreign, "autosave stays paused");
    assert.equal(page.dialogs.length, 1, "the question is not repeated by itself");

    page.answers[CONFLICT] = { keep: "tab" };
    await page.click("saveStatusActionBtn");
    await page.clock.advance(3000);
    assert.equal(file.json().state.spanSides.S1__P1.proposedHOA, "22'7\"");
    assert.equal(page.status().state, "Saved");
    const versions = await page.settle(page.window.JobVersions.list("Synthetic One File"));
    const replaced = versions.find(item => item.kind === "replaced");
    const text = await page.settle(page.window.JobVersions.read(replaced.id));
    assert.equal(JSON.parse(text).spanSides.S1__P1.proposedHOA, "20'", "the version not kept can be restored");
  },

  async "another tab saved: the version in the file can be kept"() {
    const { page, file } = await savedPage();
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    file.edit(value => { value.saveId = "other-tab"; value.state.spanSides.S1__P1.proposedHOA = "20'"; });
    const foreign = file.text;
    page.answers[CONFLICT] = { keep: "file" };
    await page.fire("focus");
    await page.clock.advance(3000);
    assert.equal(page.side("S1", "P1").proposedHOA, "20'");
    assert.equal(file.text, foreign);
    assert.equal(page.status().state, "Saved");
  },

  async "a manual Save also asks before replacing another version"() {
    const { page, file } = await savedPage();
    file.edit(value => { value.saveId = "other-tab"; });
    const foreign = file.text;
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    assert.equal(await page.settle(page.persistence.saveLocalFile()), false);
    assert.equal(file.text, foreign);
    assert.equal(page.downloads.length, 0);
    assert.equal(page.persistence.getSaveDiagnostics().status, "conflict");
  },

  async "a file that holds another job is not written"() {
    const { page, file } = await savedPage();
    file.edit(value => { value.state.jobName = "Job B"; });
    const foreign = file.text;
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    await page.clock.advance(3000);
    assert.equal(file.text, foreign);
    assert.match(page.dialogs.at(-1).description, /the job "Job B"/);
  },

  async "a new Excel job never continues in the former file"() {
    const { page, file } = await savedPage();
    const before = file.text;
    const next = require("./helpers/job-page.js").fixture();
    next.jobName = "Second Job";
    page.importJob(next);
    await page.clock.advance(60000);
    assert.equal(file.text, before);
    assert.equal(page.persistence.fileHandle(), null);
    assert.deepEqual(page.session, {}, "Continue does not offer the former file either");
  },

  async "a new Excel job during a save does not reach the former file"() {
    const { page, file } = await savedPage();
    let release;
    file.beforeWrite = () => new Promise(resolve => { release = resolve; });
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    await page.clock.advance(2100);
    const next = require("./helpers/job-page.js").fixture();
    next.jobName = "Second Job";
    page.importJob(next);
    file.beforeWrite = null;
    release();
    await page.clock.advance(10000);
    assert.equal(file.json().state.jobName, "Synthetic One File");
    assert.equal(page.persistence.hasUnsavedChanges(), true, "the new job still needs its own file");
  },

  async "two tabs keep their own file, and a reload continues with it"() {
    const indexedDB = createIndexedDB();
    const a = createFile({ name: "A.json" });
    const b = createFile({ name: "B.json" });
    const first = createPage({ indexedDB, pickSave: a });
    first.importJob();
    await first.settle(first.persistence.saveLocalFile());
    const second = createPage({ indexedDB, pickSave: b });
    const jobB = require("./helpers/job-page.js").fixture();
    jobB.jobName = "Job B";
    second.importJob(jobB);
    await second.settle(second.persistence.saveLocalFile());

    // Without permission the browser needs a click.
    a.permission = "prompt";
    const reloaded = createPage({ indexedDB, session: first.session });
    reloaded.sync.start();
    await reloaded.clock.advance(100);
    assert.equal(reloaded.status().action, "Continue with Synthetic One File");
    assert.equal(a.requests, 0, "permission is asked only after the click");
    await reloaded.click("saveStatusActionBtn");
    await reloaded.clock.advance(100);
    assert.equal(a.requests, 1);
    assert.equal(reloaded.S.getState().jobName, "Synthetic One File");
    assert.equal(reloaded.status().action, "");
    reloaded.edit("S1", "P1", "proposedHOA", "22'6\"");
    await reloaded.clock.advance(3000);
    assert.equal(a.json().state.spanSides.S1__P1.proposedHOA, "22'6\"");
    assert.equal(b.json().state.jobName, "Job B");

    // With permission it opens by itself.
    const again = createPage({ indexedDB, session: second.session });
    again.sync.start();
    await again.clock.advance(100);
    assert.equal(again.S.getState().jobName, "Job B");
  },

  async "Continue asks when the file holds another job"() {
    const { page, file } = await savedPage();
    file.edit(value => { value.state.jobName = "Job B"; value.saveId = "b"; });
    const reloaded = createPage({ indexedDB: page.indexedDB, session: page.session });
    reloaded.sync.start();
    await reloaded.clock.advance(100);
    assert.equal(Object.keys(reloaded.S.getState().poles).length, 0);
    await reloaded.click("saveStatusActionBtn");
    await reloaded.clock.advance(100);
    assert.equal(reloaded.dialogs.at(-1).title, "The file holds another job");
    assert.equal(Object.keys(reloaded.S.getState().poles).length, 0, "Cancel opens nothing");
  },

  async "a browser without file access says so and keeps Save"() {
    const page = createPage({ supported: false });
    page.importJob();
    await page.clock.advance(60000);
    assert.match(page.status().detail, /does not save automatically/);
    assert.equal(page.downloads.length, 0);
    await page.settle(page.persistence.saveLocalFile());
    assert.equal(page.downloads.length, 1);
    assert.equal(page.downloads[0].data.fileVersion, 2);
  },

  async "opens a former file, saves it in the new format and refuses newer ones"() {
    const file = createFile({ text: JSON.stringify({
      app: "pole-calculator", version: "1.8.223", exportedAt: "2025-01-01T00:00:00Z", state: require("./helpers/job-page.js").fixture()
    }) });
    const page = createPage({ pickOpen: file });
    assert.equal(await page.settle(page.persistence.loadLocalFile()), true);
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    await page.clock.advance(3000);
    const saved = file.json();
    assert.equal(saved.fileVersion, 2);
    assert.equal("version" in saved, false);
    assert.deepEqual(saved.ocalc, { poles: {} });
    assert.equal(page.dialogs.length, 0);

    for (const [change, message] of [[{ fileVersion: 3 }, /newer version/], [{ app: "other" }, /another program/]]) {
      const refused = createFile({ text: JSON.stringify({ ...saved, ...change }) });
      const target = createPage({ pickOpen: refused });
      await assert.rejects(target.settle(target.persistence.loadLocalFile()), message);
      assert.equal(target.persistence.fileHandle(), null);
      assert.equal(Object.keys(target.S.getState().poles).length, 0);
    }
  },

  async "a Debug export opens without becoming the job file"() {
    const { page, file } = await savedPage();
    const debug = createFile({ text: JSON.stringify({ ...file.json(), exportType: "debug" }) });
    const other = createPage({ pickOpen: debug });
    await other.settle(other.persistence.loadLocalFile());
    assert.equal(Object.keys(other.S.getState().poles).length, 3);
    assert.equal(other.persistence.fileHandle(), null);
    assert.ok(page);
  },

  async "a failing output does not stop the save"() {
    const { page, file } = await savedPage();
    page.window.AutoMRExport = { inspect() { throw new Error("bad wire"); } };
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    await page.clock.advance(3000);
    assert.equal(file.json().exports.autoMR.ready, false);
    assert.equal(file.json().state.spanSides.S1__P1.proposedHOA, "22'6\"");
  },

  async "a full browser storage does not stop the save"() {
    const { page, file } = await savedPage();
    page.indexedDB.failPut(() => true, 1000);
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    await page.clock.advance(3000);
    assert.equal(page.status().state, "Saved");
    assert.equal(file.json().state.spanSides.S1__P1.proposedHOA, "22'6\"");
  },

  async "an earlier version is restored as one Undo step in the same file"() {
    const { page, file } = await savedPage();
    page.edit("S1", "P1", "proposedHOA", "20'");
    await page.clock.advance(3000);
    page.answers["Earlier versions"] = dialog => ({ id: dialog.fields[0].options.at(-1).value });
    await page.click("versionsBtn");
    await page.clock.advance(3000);
    assert.equal(page.side("S1", "P1").proposedHOA, "22'");
    assert.equal(file.json().state.spanSides.S1__P1.proposedHOA, "22'");
    page.history.undoLastAction();
    assert.equal(page.side("S1", "P1").proposedHOA, "20'");
  }
};

async function handles() {
  const indexedDB = createIndexedDB();
  const session = {};
  const page = createPage({ indexedDB, session });
  const { JobHandles } = page.window;
  await page.settle(JobHandles.remember({ handle: { name: "a" }, jobName: "A", fileName: "a" }));
  const copy = createSessionStorage({ ...session });
  await page.settle(JobHandles.remember({ handle: { name: "b" }, jobName: "B", fileName: "b" }));
  assert.equal((await page.settle(JobHandles.current())).jobName, "B");
  const key = copy.getItem("poleCalculatorJobFile");
  assert.equal(plain(indexedDB.values("poleCalculatorFileHandles", "handles").get(key)).jobName, "A",
    "a duplicated tab keeps the file it had");
  await page.settle(JobHandles.prune(Date.now() + 31 * 24 * 60 * 60 * 1000));
  assert.equal(indexedDB.values("poleCalculatorFileHandles", "handles").has(key), false);
  assert.equal((await page.settle(JobHandles.current())).jobName, "B", "the file of this tab is never cleaned");
}

(async () => {
  for (const [name, run] of Object.entries(tests)) {
    try {
      await run();
    } catch (error) {
      error.message = `${name}: ${error.message}`;
      throw error;
    }
  }
  await handles();
  console.log(`Job autosave tests passed (${Object.keys(tests).length + 1})`);
})().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
