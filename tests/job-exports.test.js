"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { createCalculator } = require("./helpers/calculator-context.js");
const { fixture } = require("./helpers/job-page.js");

const plain = value => JSON.parse(JSON.stringify(value));
// Written by the former Export buttons before they were removed.
const former = JSON.parse(fs.readFileSync(path.join(__dirname, "expected", "one-file-job-exports.json"), "utf8"));

const window = createCalculator({ console: { ...console, error() {} } });
window.AppStore.setState(fixture());
window.Calculations.recalculateAll();

const outputs = plain(window.JobExports.build());
assert.deepEqual(Object.keys(outputs), ["autoExisting", "autoProposed", "autoMR"]);
for (const name of Object.keys(former)) {
  assert.deepEqual(Object.keys(outputs[name]), ["ready", "reason", "data"]);
  assert.equal(outputs[name].ready, true, outputs[name].reason);
  assert.equal(outputs[name].reason, "");
  assert.equal(JSON.stringify(outputs[name].data), JSON.stringify(former[name]), `${name} equals the former exported file`);
}

// Every save starts from the current data and keeps nothing from before.
window.AppStore.getState().spanSides[window.AppStore.keyForSpanSide("S1", "P1")].proposedHOA = "";
window.AppStore.getState().fiberAssignments = [];
delete window.AppStore.getState().poles.P1.metadata.plaExisting;
window.AppStore.getState().excelReviewSource.collection.rows[0]["Year Installed"] = "";
window.Calculations.recalculateAll();
const incomplete = plain(window.JobExports.build());
["autoMR", "autoExisting"].forEach(name => {
  assert.equal(incomplete[name].ready, false);
  assert.equal(incomplete[name].data, null);
  assert.ok(incomplete[name].reason);
});

// An empty job and a builder that fails give a reason, never an exception.
window.AppStore.resetState();
Object.values(plain(window.JobExports.build())).forEach(block => {
  assert.equal(block.ready, false);
  assert.ok(block.reason);
});
window.AppStore.setState(fixture());
window.Calculations.recalculateAll();
const { AutoMRExport } = window;
window.AutoMRExport = { inspect() { throw new Error("bad wire"); } };
const failing = plain(window.JobExports.build());
assert.deepEqual(failing.autoMR, { ready: false, reason: "AutoMR could not be prepared: bad wire.", data: null });
assert.equal(failing.autoProposed.ready, true, "the other outputs are still built");
const loop = {};
loop.self = loop;
window.AutoMRExport = { inspect: () => ({ canExport: true, payload: loop }) };
assert.equal(window.JobExports.build().autoMR.ready, false, "data that cannot be written is not ready");
window.AutoMRExport = AutoMRExport;

console.log("Job outputs tests passed");
