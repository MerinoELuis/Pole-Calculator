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
let payload = { poles: [{ id: "P1" }] };
let errors = [];
let omitted = [];
const window = {
  CompactAutoProposed: {
    buildCompactPayload: () => payload,
    payloadHasProposedFiber: () => hasProposedFiber,
    validationErrors: () => errors,
    omittedFiberRoutes: () => omitted,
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
const jobExportsPath = path.join(__dirname, "..", "js", "export", "job-exports.js");
vm.runInNewContext(fs.readFileSync(jobExportsPath, "utf8"), { window }, { filename: jobExportsPath });

const button = () => ({ disabled: false, textContent: "", title: "", attributes: {}, setAttribute(name, value) { this.attributes[name] = value; }, classList: { toggle() {} } });
const autoCalculateBtn = button();
const renderer = window.PoleWorkspaceRenderer.create({
  S: { getState: () => state },
  els: { autoCalculateBtn },
  autoCalculateRunning: false
});

renderer.updateAutoCalculateButtonState();
assert.equal(autoCalculateBtn.title, "Auto Proposed", "icon-only Auto Proposed should retain a tooltip label");
assert.equal(autoCalculateBtn.attributes["aria-label"], "Auto Proposed", "icon-only Auto Proposed should retain an accessible label");

const inspect = () => window.JobExports.inspect("autoProposed", state);
assert.equal(inspect().ready, false, "MetroNet has no AutoProposed until plugin support exists");
assert.match(inspect().reason, /INTEC and Olsson OPPD only/i);

for (const project of ["OLSSON_OPPD", "INTEC"]) {
  state.settings.projectProfile = project;
  assert.equal(inspect().ready, true, `${project} is ready with pole data and proposed fiber`);
  assert.equal(inspect().data, payload);
  assert.equal(inspect().reason, "");
}

const { poles } = state;
state.poles = {};
assert.equal(inspect().reason, "Import pole data first.");
state.poles = poles;

hasProposedFiber = false;
assert.equal(inspect().ready, false, "INTEC must still require a proposed fiber");
assert.equal(inspect().reason, "Add at least one proposed fiber.");
hasOverlashFiberPlan = true;
assert.match(inspect().reason, /owner of the existing messenger/i, "an Overlash owner mismatch explains what is missing");
hasOverlashFiberPlan = false;

state.settings.projectProfile = "OLSSON_OPPD";
state.settings.position = "TOP_COMM";
assert.equal(inspect().ready, false, "regular Olsson OPPD must still require a proposed fiber");
state.settings.position = "OVERLASH";
assert.equal(inspect().ready, true, "Olsson OPPD overlash is ready without a new fiber proposal");

hasProposedFiber = true;
errors = ["P1 needs a height", "P1 needs a height", "Messenger size is missing"];
assert.equal(inspect().reason, "P1 needs a height. Messenger size is missing.", "each problem is listed once");
assert.equal(inspect().data, null);
errors = [];
omitted = ["P1 → P2"];
assert.equal(inspect().ready, true, "an omitted route does not block the others");
assert.match(inspect().notice, /Without 1 fiber route: P1 → P2/);

console.log("Proposed export project gating tests passed");
