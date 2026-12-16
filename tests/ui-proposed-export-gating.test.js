"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const state = {
  settings: { projectProfile: "METRONET", position: "TOP_COMM" },
  poles: { P1: {} }
};
let hasProposedFiber = true;
let hasOverlashFiberPlan = false;
let fiberPlanRows = [];
const window = {
  FiberTabRenderer: {
    buildRows: () => fiberPlanRows,
    isFiberRowAssigned: row => row?.assigned === true
  },
  CompactAutoProposed: {
    hasProposedFiber: () => hasProposedFiber,
    hasOverlashFiberPlan: () => hasOverlashFiberPlan,
    allowsOverlashExportWithoutProposedFiber: currentState =>
      String(currentState.settings.projectProfile).toUpperCase() === "OLSSON_OPPD"
      && String(currentState.settings.position).toUpperCase() === "OVERLASH",
    isExportProjectSupported: currentState => ["INTEC", "OLSSON_OPPD"].includes(String(currentState.settings.projectProfile).toUpperCase())
  }
};
vm.runInNewContext(fs.readFileSync(path.join(__dirname, "..", "js/ui/poles/action-renderer.js"), "utf8"), { window }, { filename: "js/ui/poles/action-renderer.js" });
vm.runInNewContext(fs.readFileSync(path.join(__dirname, "..", "js/ui/poles/class-renderer.js"), "utf8"), { window }, { filename: "js/ui/poles/class-renderer.js" });
const modulePath = path.join(__dirname, "..", "js", "ui", "pole-renderer.js");
const reviewRendererPath = path.join(__dirname, "..", "js", "ui", "excel-review-renderer.js");
vm.runInNewContext(fs.readFileSync(reviewRendererPath, "utf8"), { window }, { filename: reviewRendererPath });
const powerRendererPath = path.join(__dirname, "..", "js", "ui", "poles", "power-equipment-renderer.js");
vm.runInNewContext(fs.readFileSync(powerRendererPath, "utf8"), { window }, { filename: powerRendererPath });
const anchorRendererPath = path.join(__dirname, "..", "js", "ui", "poles", "anchor-renderer.js");
vm.runInNewContext(fs.readFileSync(anchorRendererPath, "utf8"), { window }, { filename: anchorRendererPath });
const settingsRendererPath = path.join(__dirname, "..", "js", "ui", "settings-renderer.js");
vm.runInNewContext(fs.readFileSync(settingsRendererPath, "utf8"), { window }, { filename: settingsRendererPath });
vm.runInNewContext(fs.readFileSync(modulePath, "utf8"), { window }, { filename: modulePath });

const button = () => ({ disabled: false, textContent: "", title: "", attributes: {}, setAttribute(name, value) { this.attributes[name] = value; }, classList: { toggle() {} } });
const autoCalculateBtn = button();
const exportProposedJsonBtn = button();
const importMidspansBtn = button();
const renderer = window.PoleWorkspaceRenderer.create({
  S: { getState: () => state },
  els: { autoCalculateBtn, exportProposedJsonBtn, importMidspansBtn },
  autoCalculateRunning: false
});

renderer.updateAutoCalculateButtonState();
assert.equal(autoCalculateBtn.title, "Auto Proposed", "icon-only Auto Proposed should retain a tooltip label");
assert.equal(autoCalculateBtn.attributes["aria-label"], "Auto Proposed", "icon-only Auto Proposed should retain an accessible label");
assert.equal(importMidspansBtn.disabled, true, "Update O-CALC MS should stay disabled until a ready fiber row exists");
assert.match(importMidspansBtn.title, /assign at least one fiber to a physical span/i);
fiberPlanRows = [{ assigned: false }];
renderer.updateAutoCalculateButtonState();
assert.equal(importMidspansBtn.disabled, true, "a fiber row without a physical span assignment should not unlock Update O-CALC MS");
fiberPlanRows = [{ assigned: true }];
renderer.updateAutoCalculateButtonState();
assert.equal(importMidspansBtn.disabled, false, "a fiber assigned to a physical span should unlock Update O-CALC MS");
assert.match(importMidspansBtn.title, /Update matching O-CALC MS values/i);
assert.equal(exportProposedJsonBtn.disabled, true, "MetroNet must disable AutoProposed export until plugin support exists");
assert.match(exportProposedJsonBtn.title, /INTEC and Olsson OPPD only/i);

state.settings.projectProfile = "OLSSON_OPPD";
renderer.updateAutoCalculateButtonState();
assert.equal(exportProposedJsonBtn.disabled, false, "Olsson OPPD may export when pole data and proposed fiber are present");
assert.equal(exportProposedJsonBtn.title, "Export the proposed fiber data.");

state.settings.projectProfile = "INTEC";
renderer.updateAutoCalculateButtonState();
assert.equal(exportProposedJsonBtn.disabled, false, "INTEC may export when pole data and proposed fiber are present");
assert.equal(exportProposedJsonBtn.title, "Export the proposed fiber data.");

hasProposedFiber = false;
hasOverlashFiberPlan = true;
state.settings.projectProfile = "INTEC";
renderer.updateAutoCalculateButtonState();
assert.equal(exportProposedJsonBtn.disabled, true, "INTEC must still require a proposed fiber");
assert.match(exportProposedJsonBtn.title, /owner of the existing messenger/i, "Overlash owner mismatch should explain how to enable export");
hasOverlashFiberPlan = false;

state.settings.projectProfile = "OLSSON_OPPD";
state.settings.position = "TOP_COMM";
renderer.updateAutoCalculateButtonState();
assert.equal(exportProposedJsonBtn.disabled, true, "regular Olsson OPPD export must still require a proposed fiber");
state.settings.position = "OVERLASH";
renderer.updateAutoCalculateButtonState();
assert.equal(exportProposedJsonBtn.disabled, false, "Olsson OPPD overlash can export without a new fiber proposal");
assert.equal(exportProposedJsonBtn.title, "Export Olsson OPPD overlash data without a newly proposed fiber.");

console.log("Proposed export project gating tests passed");
