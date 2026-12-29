"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const sourcePath = path.join(__dirname, "..", "js", "import", "midspan-json-import.js");
const indexPath = path.join(__dirname, "..", "index.html");
const window = {
  AppStore: {
    canonicalPoleIdentity(value) {
      return String(value || "").trim().toUpperCase();
    }
  },
  HeightUtils: {
    parseHeight(value) {
      const match = String(value || "").match(/^(\d+)'\s*(\d+)?\s*"?$/);
      return match ? Number(match[1]) * 12 + Number(match[2] || 0) : null;
    }
  }
};
vm.runInNewContext(fs.readFileSync(sourcePath, "utf8"), { window }, { filename: sourcePath });
const importer = window.MidspanJsonImport;

const state = {
  poles: { P1: {}, P2: {}, P3: {}, P4: {} },
  spans: {
    S12: { spanId: "S12", fromPole: "P1", toPole: "P2", type: "Fore Span" },
    S23: { spanId: "S23", fromPole: "P3", toPole: "P2", type: "Back Span" }
  }
};

const plan = importer.buildPlan({
  Job: "Test",
  Poles: [
    { Pole: "P1", Spans: [{ To: "P2", Kind: "F", MsFeet: 14.756151, Ms: "14'9\"", Available: true }] },
    { Pole: "P2", Spans: [{ To: "P3", Kind: "F", MsFeet: 13.565008, Ms: "13'7\"", Available: true }] },
    { Pole: "P1", Spans: [{ To: "P4", Kind: "F", MsFeet: 18.5, Available: true }] },
    { Pole: "P4", Spans: [{ To: "P3", Kind: "F", MsFeet: 12, Available: false }] },
    { Pole: "P3", Spans: [{ To: "P4", Kind: "F", MsFeet: null, Ms: "bad", Available: true }] }
  ]
}, state);

assert.equal(plan.ok, true);
assert.equal(plan.assignments.length, 2);
assert.equal(plan.assignments[0].spanId, "S12");
assert.equal(plan.assignments[0].poleId, "P1");
assert.equal(plan.assignments[0].value, "14.756", "Import the plugin's precise feet value, rounded for the decimal-feet input");
assert.equal(plan.assignments[1].spanId, "S23", "A reversed calculator span still matches the same physical pole pair");
assert.equal(plan.assignments[1].poleId, "P2", "Store the value on the Pole endpoint named in the JSON");
assert.equal(plan.unmatched.length, 1);
assert.equal(plan.unavailable.length, 1);
assert.equal(plan.invalid.length, 1);
assert.equal(plan.hasSourceSpanRecords, true, "records exist even if some fail to match");

const emptyPlan = importer.buildPlan({ Job: "Empty", Poles: [] }, state);
assert.equal(emptyPlan.ok, true);
assert.equal(emptyPlan.assignments.length, 0);
assert.equal(emptyPlan.hasSourceSpanRecords, false, "an empty Poles array has no source span records");

const polesWithoutSpansPlan = importer.buildPlan({ Poles: [{ Pole: "P1", Spans: [] }] }, state);
assert.equal(polesWithoutSpansPlan.hasSourceSpanRecords, false, "pole entries with empty Spans arrays still have no span records");

const appSource = fs.readFileSync(path.join(__dirname, "..", "js", "ui", "app.js"), "utf8");
assert.match(appSource, /if \(!plan\.hasSourceSpanRecords\)\s*\{\s*toast\("No O-CALC MS updated\. The Midspans JSON contains no pole\/span records\.", "warning"\);/,
  "an empty Midspans file should report that nothing was updated because it contains no pole/span records");
assert.ok(appSource.includes("No O-CALC MS updated. ${skipped} Midspans JSON record(s) did not produce a calculator match."),
  "files with records that do not map must retain the existing no-match warning");

const fallbackPlan = importer.buildPlan({
  Poles: [{ Pole: "P3", Spans: [{ To: "P4", Ms: "12'7\"", Available: true }] }]
}, {
  poles: { P3: {}, P4: {} },
  spans: { S34: { spanId: "S34", fromPole: "P3", toPole: "P4" } }
});
assert.equal(fallbackPlan.assignments[0].value, "12.583", "Formatted Ms is converted when MsFeet is not provided");

const conflicting = importer.buildPlan({
  Poles: [
    { Pole: "P1", Spans: [{ To: "P2", MsFeet: 14.5, Available: true }] },
    { Pole: "P1", Spans: [{ To: "P2", MsFeet: 15.5, Available: true }] },
    { Pole: "P1", Spans: [{ To: "P2", MsFeet: 16.5, Available: true }] }
  ]
}, state);
assert.equal(conflicting.assignments.length, 0);
assert.equal(conflicting.ambiguous.length, 2, "Conflicting duplicate values remain skipped after the first conflict");

const ambiguousState = {
  poles: { P1: {}, P2: {} },
  spans: {
    S1: { spanId: "S1", fromPole: "P1", toPole: "P2" },
    S2: { spanId: "S2", fromPole: "P1", toPole: "P2" }
  }
};
const ambiguous = importer.buildPlan({
  Poles: [{ Pole: "P1", Spans: [{ To: "P2", MsFeet: 14.5, Available: true }] }]
}, ambiguousState);
assert.equal(ambiguous.assignments.length, 0);
assert.equal(ambiguous.ambiguous.length, 1, "Do not guess when multiple calculator spans match a pole pair");

const noSource = importer.buildPlan({ Poles: [
  { Spans: [{ To: "P2", MsFeet: 17 }, { To: "P3", MsFeet: 16 }] },
  { Pole: "P1", Spans: [{ To: "P2", MsFeet: 15 }] }
] }, state);
assert.equal(noSource.assignments.length, 1);
assert.equal(noSource.invalid.length, 2);
assert.match(noSource.invalid[0], /missing source pole/);

const index = fs.readFileSync(indexPath, "utf8");
const followIndex = index.indexOf('id="followProposedBtn"');
const updateIndex = index.indexOf('id="importMidspansBtn"');
const debugIndex = index.indexOf('id="exportDebugJsonBtn"');
assert.ok(followIndex >= 0 && updateIndex > followIndex && debugIndex > updateIndex, "Update O-CALC MS appears directly after Follow Proposed");
assert.match(index, /id="midspansFileInput"[^>]*accept="\.json,application\/json"/);

console.log("Midspans JSON import tests passed.");
