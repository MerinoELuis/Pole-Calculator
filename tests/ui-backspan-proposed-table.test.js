"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

function renderTable(spanRecords, overlashSpanIds = []) {
  const sides = Object.fromEntries(spanRecords.map(span => [span.spanId, {
    spanId: span.spanId,
    poleId: "P34",
    proposedHOA: `20'`,
    proposedHOAChange: `19'4\"`,
    endDrop: `-8\"`,
    ocalcMS: `20'`,
    msProposed: `19'`,
    finalMidspan: `19'`,
    clearanceMSStatus: "OK",
    proposedFlaggingStatus: "OK"
  }]));
  const store = {
    ENVIRONMENT_OPTIONS: [],
    getState: () => ({ settings: { proposeForeSpanWithoutMidspan: true } }),
    getPole: () => ({ poleId: "P34", maxCommHeight: `25'` }),
    getSpanSide: spanId => sides[spanId] || null,
    upsertSpanSide: side => (sides[side.spanId] ||= side),
    getSpan: spanId => spanRecords.find(span => span.spanId === spanId) || null,
    getConnectedSpans: () => spanRecords
  };
  const window = {
    Calculations: {
      isSpanEligibleForProposed: () => true,
      spanHasRealMidspan: () => true,
      isOverlashSide: side => overlashSpanIds.includes(side.spanId),
      evaluateProposedPoleClearance: () => ({ ok: true }),
      evaluateSpanSideFlagging: () => ({ status: "OK" }),
      isReciprocalBackSpan: () => false,
      isTerminalBackSpan: () => false
    }
  };
  const reviewRendererPath = path.join(__dirname, "..", "js", "ui", "excel-review-renderer.js");
  vm.runInNewContext(fs.readFileSync(reviewRendererPath, "utf8"), { window }, { filename: reviewRendererPath });
  const powerRendererPath = path.join(__dirname, "..", "js", "ui", "poles", "power-equipment-renderer.js");
  vm.runInNewContext(fs.readFileSync(powerRendererPath, "utf8"), { window }, { filename: powerRendererPath });
  const anchorRendererPath = path.join(__dirname, "..", "js", "ui", "poles", "anchor-renderer.js");
  vm.runInNewContext(fs.readFileSync(anchorRendererPath, "utf8"), { window }, { filename: anchorRendererPath });
  const settingsRendererPath = path.join(__dirname, "..", "js", "ui", "settings-renderer.js");
  vm.runInNewContext(fs.readFileSync(settingsRendererPath, "utf8"), { window }, { filename: settingsRendererPath });
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, "..", "js/ui/poles/action-renderer.js"), "utf8"), { window }, { filename: "js/ui/poles/action-renderer.js" });
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, "..", "js/ui/poles/class-renderer.js"), "utf8"), { window }, { filename: "js/ui/poles/class-renderer.js" });
  const sourcePath = path.join(__dirname, "..", "js", "ui", "pole-renderer.js");
  vm.runInNewContext(fs.readFileSync(sourcePath, "utf8"), { window }, { filename: sourcePath });
  const escapeHtml = value => String(value ?? "").replace(/[&<>\"]/g, char => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;"
  })[char]);
  const renderer = window.PoleWorkspaceRenderer.create({
    S: store,
    H: { compareHeights: () => 0, parseHeight: () => null },
    escapeHtml,
    spanRelationOf: span => span?.type || "",
    SPAN_COLOR_CLASS_COUNT: 10
  });
  return renderer.renderSpanProposedTable("P34");
}

const backspanOnly = renderTable([{
  spanId: "BACK",
  fromPole: "P34",
  toPole: "P33",
  type: "Backspan",
  midspanMaxCommHeight: `25'9\"`
}]);
assert.match(backspanOnly, /backspan-proposed-only-table/);
assert.match(backspanOnly, /<th>Span<\/th><th>Proposed<\/th><th>Actions<\/th>/);
const backspanOnlyBody = backspanOnly.match(/<tbody>([\s\S]*?)<\/tbody>/)?.[1] || "";
const backspanOnlyRows = Array.from(backspanOnlyBody.matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/g));
assert.equal(backspanOnlyRows.length, 1, "a backspan-only pole without a standalone Proposed HOA should render one data row");
assert.equal(
  (backspanOnlyRows[0][1].match(/<td\b/g) || []).length,
  3,
  "backspan-only rows must contain only the Span, Proposed, and Actions cells"
);
assert.doesNotMatch(backspanOnly, /End Drop|Next Pole Proposed|O-CALC MS|MS Proposed|Max Height at MS|Adjusted Final MS|Environment Clearance/);
assert.match(backspanOnly, /data-field="proposedHOA"/);
assert.match(backspanOnly, /data-delete-proposed-span/);

const mixedSpans = renderTable([
  { spanId: "BACK", fromPole: "P34", toPole: "P33", type: "Backspan", midspanMaxCommHeight: `25'9\"` },
  { spanId: "FORE", fromPole: "P34", toPole: "P35", type: "Forespan", midspanMaxCommHeight: `25'9\"` }
]);
assert.doesNotMatch(mixedSpans, /backspan-proposed-only-table/);
assert.match(mixedSpans, /<th>End Drop<\/th>/);
const proposedHeader = mixedSpans.match(/<thead><tr>([\s\S]*?)<\/tr><\/thead>/)?.[1] || "";
const headerOrder = [
  proposedHeader.indexOf("Next Pole Proposed"),
  proposedHeader.indexOf("<th>Slack</th>"),
  proposedHeader.indexOf("O-CALC MS")
];
assert.ok(headerOrder.every(position => position >= 0), "Next Pole Proposed, Slack, and O-CALC MS columns should be present");
assert.deepEqual(headerOrder, [...headerOrder].sort((a, b) => a - b), "Slack should appear between Next Pole Proposed and O-CALC MS");
const backspanRow = mixedSpans.match(/<tr class="[^"]*">(?=[\s\S]*?data-span="BACK")[\s\S]*?<\/tr>/)?.[0] || "";
assert.match(backspanRow, /data-field="proposedHOA"/);
assert.match(backspanRow, /data-field="proposedHOAChange"/);
assert.ok(
  backspanRow.indexOf('data-field="proposedHOAChange"') < backspanRow.indexOf('data-field="isSlack"')
    && backspanRow.indexOf('data-field="isSlack"') < backspanRow.indexOf('data-field="ocalcMS"'),
  "Slack checkbox cell should align between Next Pole Proposed and O-CALC MS"
);
assert.match(backspanRow, /data-field="ocalcMS"/);
assert.match(mixedSpans, /data-span="FORE" data-field="ocalcMS"/);

const attachmentSpans = [
  { spanId: "FORE", fromPole: "P34", toPole: "P35", type: "Forespan" },
  { spanId: "OTHER", fromPole: "P34", toPole: "P36", type: "Other Span" }
];
const allOverlash = renderTable(attachmentSpans, ["FORE", "OTHER"]);
assert.doesNotMatch(allOverlash, /End Drop|Next Pole Proposed|proposedHOAChange|Adjusted Final MS|midspan-highlight-display/, "an Overlash-only pole hides the New-only columns");
assert.match(allOverlash, /<th>MS Proposed<\/th>/, "Overlash keeps MS Proposed");
assert.equal((allOverlash.match(/<th>/g) || []).length, (allOverlash.match(/<tbody><tr\b[^>]*>([\s\S]*?)<\/tr>/)[1].match(/<td\b/g) || []).length, "hidden columns keep the header and cells aligned");
const newAndOverlash = renderTable(attachmentSpans, ["FORE"]);
assert.match(newAndOverlash, /<th>End Drop<\/th><th>Next Pole Proposed<\/th>/);
assert.doesNotMatch(newAndOverlash, /data-span="FORE" data-field="proposedHOAChange"/);
assert.match(newAndOverlash, /data-span="OTHER" data-field="proposedHOAChange"/);
assert.match(newAndOverlash, /<th>Adjusted Final MS<\/th>/);
assert.equal((newAndOverlash.match(/midspan-highlight-display/g) || []).length, 1, "only the New row shows Adjusted Final MS");
const cellCounts = Array.from(newAndOverlash.match(/<tbody>([\s\S]*?)<\/tbody>/)[1].matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/g), row => (row[1].match(/<td\b/g) || []).length);
assert.ok(cellCounts.length >= 2 && new Set(cellCounts.slice(0, 2)).size === 1, "New and Overlash rows keep the same columns");

console.log("Backspan Proposed table display tests passed");
