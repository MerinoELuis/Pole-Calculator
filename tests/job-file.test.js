"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { createCalculator } = require("./helpers/calculator-context.js");
const { createFile } = require("./helpers/browser-storage.js");

const window = createCalculator();
const { JobFile } = window;
const schema = JSON.parse(fs.readFileSync(path.join(__dirname, "..", "schemas", "job-file.schema.json"), "utf8"));
const compose = (saveId, ocalc, jobName = "Job") => JobFile.compose({
  appVersion: "1.0.0", saveId, exportedAt: "2026-01-01T00:00:00.000Z", sourceFile: "job.xlsx",
  stateText: JSON.stringify({ jobName }), exportsText: "{}", ocalc
});
const draft = (saveId, extra = {}) => async () => ({ saveId, text: ocalc => compose(saveId, ocalc), ...extra });
const run = id => ({ poles: { P1: { runId: id, writtenAt: "2026-01-01T00:00:00Z", spans: [] } } });

async function main() {
  const written = JSON.parse(compose("a", { poles: {} }));
  assert.deepEqual(Object.keys(written), schema.required, "the file has the fields of the contract, in its order");
  assert.equal(written.app, schema.properties.app.const);
  assert.equal(written.fileVersion, schema.properties.fileVersion.const);
  assert.notEqual(JobFile.newSaveId(), JobFile.newSaveId());

  assert.doesNotThrow(() => JobFile.assertSupported({ app: "pole-calculator", state: {} }), "former files still open");
  assert.doesNotThrow(() => JobFile.assertSupported({ app: "pole-calculator", fileVersion: 2 }));
  assert.throws(() => JobFile.assertSupported({ app: "pole-calculator", fileVersion: 3 }), /newer version/);
  assert.throws(() => JobFile.assertSupported({ app: "other", fileVersion: 2 }), /another program/);
  ["2", 1, null, 2.5].forEach(fileVersion =>
    assert.throws(() => JobFile.assertSupported({ app: "pole-calculator", fileVersion }), /unknown format/));
  assert.throws(() => JobFile.describe("{\"app\":"), /incomplete or damaged/);

  const known = { stamps: ["a"], jobName: "Job" };
  // O-Calc finishes after the page read the file and before the page closes it.
  const file = createFile({ text: compose("a", run("r1")) });
  let edited = false;
  file.beforeWrite = () => {
    if (edited) return;
    edited = true;
    file.edit(value => { value.ocalc = run("r2"); });
  };
  let result = await JobFile.write({ handle: file, known, draft: draft("b") });
  assert.equal(result.status, "saved");
  assert.equal(file.json().ocalc.poles.P1.runId, "r2", "a run written during the save is kept");
  assert.equal(file.json().saveId, "b");
  assert.equal(file.writes, 1, "the first try was abandoned before it reached the file");

  // Another tab saved.
  const other = createFile({ text: compose("z", run("r1")) });
  result = await JobFile.write({ handle: other, known, draft: draft("b") });
  assert.equal(result.status, "conflict");
  assert.equal(other.writes, 0, "nothing is replaced");
  // The remembered file now holds another job.
  const wrong = createFile({ text: compose("a", run("r1"), "Other job") });
  result = await JobFile.write({ handle: wrong, known, draft: draft("b") });
  assert.equal(result.status, "conflict");
  assert.equal(wrong.writes, 0);
  // Two writers close together: the check after writing finds it.
  const race = createFile({ text: compose("a", run("r1")) });
  const getFile = race.getFile;
  race.getFile = async () => {
    if (race.writes === 1) race.text = compose("z", run("r1"));
    return getFile();
  };
  result = await JobFile.write({ handle: race, known, draft: draft("b") });
  assert.equal(result.status, "conflict");

  // A damaged or empty file is never taken as "no results".
  for (const text of ["", "{\"app\":\"pole"]) {
    const damaged = createFile({ text });
    await assert.rejects(JobFile.write({ handle: damaged, known, draft: draft("b") }), { code: "UNREADABLE" });
    assert.equal(damaged.text, text);
  }
  // Unless the operator just chose that file.
  const chosen = createFile({ text: "" });
  result = await JobFile.write({ handle: chosen, known, replace: true, memoryOcalc: run("r5"), draft: draft("b") });
  assert.equal(result.status, "saved");
  assert.equal(chosen.json().ocalc.poles.P1.runId, "r5");

  const never = createFile({ text: compose("a", run("r0")) });
  let count = 0;
  never.beforeWrite = () => never.edit(value => { value.ocalc = run(`r${++count}`); });
  await assert.rejects(JobFile.write({ handle: never, known, draft: draft("b") }), { code: "BUSY" });
  assert.equal(never.open, 0, "every abandoned write is closed");

  console.log("Job file tests passed");
}

main().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
