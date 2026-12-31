"use strict";

const assert = require("node:assert/strict");
const { createFile } = require("./helpers/browser-storage.js");
const { createPage, fixture } = require("./helpers/job-page.js");

const plain = value => JSON.parse(JSON.stringify(value));
let minute = 0;
const run = (runId, spans) => ({ runId, writtenAt: new Date(Date.UTC(2026, 0, 1, 0, ++minute)).toISOString(), spans });
const span = (To, MsFeet, extra = {}) => ({ To, MsFeet, Available: true, ...extra });

async function open(ocalc = { poles: {} }, change = () => {}) {
  const first = createFile();
  const maker = createPage({ pickSave: first });
  const job = fixture();
  change(job);
  maker.importJob(job);
  await maker.settle(maker.persistence.saveLocalFile());
  const file = createFile({ text: first.text });
  file.edit(value => { value.ocalc = ocalc; });
  const page = createPage({ pickOpen: file, indexedDB: maker.indexedDB });
  page.sync.start();
  await page.settle(page.persistence.loadLocalFile());
  await page.clock.advance(3000);
  return { page, file };
}

const outdated = (page, spanId, poleId) => page.window.MidspanJsonImport.isOutdated(page.side(spanId, poleId));

const tests = {
  async "applies runs when the job opens and remembers them"() {
    const { page, file } = await open({ poles: { P1: run("r1", [span("P2", 17.5)]) } });
    const value = page.side("S1", "P1").ocalcMS;
    assert.ok(value, "the MS is filled");
    assert.match(page.toasts.map(item => item[0]).join("\n"), /O-Calc updated MS on 1 span\./);
    assert.equal(file.json().state.ocalcApplied.runs.P1, "r1");
    assert.equal(file.json().ocalc.poles.P1.runId, "r1", "the page returns the results as they were");
    assert.equal(outdated(page, "S1", "P1"), false);

    page.edit("S1", "P1", "ocalcMS", "16.25");
    await page.clock.advance(3000);
    await page.fire("focus");
    await page.clock.advance(3000);
    assert.notEqual(page.side("S1", "P1").ocalcMS, value, "a value entered by hand survives the same run");
    const manual = page.side("S1", "P1").ocalcMS;

    const reopened = createPage({ pickOpen: file });
    await reopened.settle(reopened.persistence.loadLocalFile());
    assert.equal(reopened.side("S1", "P1").ocalcMS, manual, "and survives opening the job again");

    file.edit(data => { data.ocalc.poles.P1 = run("r2", [span("P2", 18)]); });
    await page.fire("focus");
    await page.clock.advance(3000);
    assert.notEqual(page.side("S1", "P1").ocalcMS, manual, "a new run replaces it");
    assert.equal(file.json().state.ocalcApplied.runs.P1, "r2");
  },

  async "reads the results before saving, also with Save"() {
    const { page, file } = await open();
    file.edit(data => { data.ocalc.poles.P1 = run("r1", [span("P2", 17.5)]); });
    page.edit("S2", "P2", "proposedHOA", "21'4\"");
    page.busy = true;
    await page.settle(page.persistence.saveLocalFile());
    page.busy = false;
    assert.ok(file.json().state.spanSides.S1__P1.ocalcMS, "the same save already has the new MS");
    assert.equal(file.json().ocalc.poles.P1.runId, "r1");
  },

  async "Undo takes back the MS and the run is not applied again"() {
    const { page } = await open({ poles: { P1: run("r1", [span("P2", 17.5)]) } });
    page.history.undoLastAction();
    assert.equal(page.side("S1", "P1").ocalcMS || "", "");
    assert.equal(page.S.getState().ocalcApplied.runs.P1, "r1");
    await page.fire("focus");
    await page.clock.advance(5000);
    assert.equal(page.side("S1", "P1").ocalcMS || "", "");
    page.history.redoLastAction();
    assert.ok(page.side("S1", "P1").ocalcMS);
  },

  async "marks an MS as outdated after a height change and keeps it"() {
    const { page } = await open({ poles: { P1: run("r1", [span("P2", 17.5)]) } });
    const value = page.side("S1", "P1").ocalcMS;
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    assert.equal(outdated(page, "S1", "P1"), true);
    assert.equal(page.side("S1", "P1").ocalcMS, value);
    page.edit("S1", "P1", "proposedHOA", "22'");
    assert.equal(outdated(page, "S1", "P1"), false, "the same heights make it valid again");
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    page.edit("S1", "P1", "ocalcMS", "16.25");
    assert.equal(outdated(page, "S1", "P1"), false, "a value entered by hand is not judged");
  },

  async "a height changed while O-Calc was running makes the result outdated"() {
    const { page, file } = await open();
    file.edit(data => { data.ocalc.poles.P1 = run("r1", [span("P2", 17.5)]); });
    page.edit("S1", "P1", "proposedHOA", "22'6\"");
    await page.clock.advance(3000);
    assert.ok(page.side("S1", "P1").ocalcMS);
    assert.equal(outdated(page, "S1", "P1"), true);
  },

  async "finds a renamed pole through its former name"() {
    const { page, file } = await open();
    page.S.renamePole("P1", "P1-NEW");
    page.persistence.markDirty();
    await page.clock.advance(3000);
    file.edit(data => { data.ocalc.poles.p1 = run("r1", [span("P2", 17.5)]); });
    await page.fire("focus");
    await page.clock.advance(3000);
    assert.ok(page.side("S1", "P1-NEW").ocalcMS);
    file.edit(data => { data.ocalc.poles["P1-NEW"] = run("r2", [span("P2", 18)]); });
    await page.fire("focus");
    await page.clock.advance(3000);
    const latest = page.side("S1", "P1-NEW").ocalcMS;
    await page.fire("focus");
    await page.clock.advance(3000);
    assert.equal(page.side("S1", "P1-NEW").ocalcMS, latest, "the older run under the former name does not come back");
  },

  async "warns once about a pole that is not in the job and creates nothing"() {
    const { page, file } = await open({ poles: { P9: run("r1", [span("P1", 17.5)]) } });
    const warnings = () => page.toasts.filter(item => /poles not found: P9/.test(item[0])).length;
    assert.equal(warnings(), 1);
    await page.fire("focus");
    await page.clock.advance(3000);
    assert.equal(warnings(), 1);
    assert.equal("P9" in page.S.getState().poles, false);
    assert.equal(file.json().ocalc.poles.P9.runId, "r1", "the result stays in the file");
  },

  async "reports ambiguous, unknown and unavailable spans without guessing"() {
    const { page } = await open({ poles: { P1: run("r1", [
      span("P2", 17.5), span("P7", 15), span("P2", null, { Available: false, Reason: "No MS" })
    ]) } }, job => {
      job.spans.S3 = { ...job.spans.S1, spanId: "S3" };
    });
    const spans = Object.keys(page.S.getState().spans).length;
    const [message, type] = page.toasts.find(item => /skipped/.test(item[0]));
    assert.equal(type, "warning");
    assert.match(message, /1 span not in calculator/);
    assert.match(message, /1 ambiguous match/);
    assert.equal(spans, 3);
  },

  async "an unavailable result keeps the current MS"() {
    const { page, file } = await open({ poles: { P1: run("r1", [span("P2", 17.5)]) } });
    const value = page.side("S1", "P1").ocalcMS;
    file.edit(data => { data.ocalc.poles.P1 = run("r2", [span("P2", null, { Available: false })]); });
    await page.fire("focus");
    await page.clock.advance(3000);
    assert.equal(page.side("S1", "P1").ocalcMS, value);
    assert.equal(file.json().state.ocalcApplied.runs.P1, "r2");
  },

  async "waits while the operator types or answers a question"() {
    const { page, file } = await open();
    page.openDialog = true;
    file.edit(data => { data.ocalc.poles.P1 = run("r1", [span("P2", 17.5)]); });
    await page.fire("focus");
    await page.clock.advance(5000);
    assert.equal(page.side("S1", "P1").ocalcMS || "", "");
    page.openDialog = false;
    await page.clock.advance(1500);
    assert.ok(page.side("S1", "P1").ocalcMS);
  },

  async "Update Data keeps which runs were applied"() {
    const { page } = await open({ poles: { P1: run("r1", [span("P2", 17.5)]) } });
    const previous = plain(page.S.getState());
    const imported = page.window.ExcelImport.readJobPayload({ state: fixture() }, "job.xlsx");
    const merged = page.window.UpdateDataReconciler
      .create({ S: page.S, ownerCanonicalOf: page.S.getOwnerCanonical, safeJobFilePart: String })
      .mergeImportedUpdate(previous, imported);
    assert.equal(merged.ocalcApplied.runs.P1, "r1");
  }
};

(async () => {
  for (const [name, test] of Object.entries(tests)) {
    try {
      await test();
    } catch (error) {
      error.message = `${name}: ${error.message}`;
      throw error;
    }
  }
  console.log(`O-Calc runs tests passed (${Object.keys(tests).length})`);
})().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
