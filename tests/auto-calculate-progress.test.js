"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const classes = () => {
  const values = new Set();
  return { values, toggle(name, enabled) { enabled ? values.add(name) : values.delete(name); } };
};
const body = { classList: classes() };
const document = { body };
const window = {};
vm.runInNewContext(fs.readFileSync(path.join(__dirname, "..", "js/ui/auto-calculate-progress.js"), "utf8"), { window, document });

const overlay = { classList: classes() };
const button = { classList: classes(), setAttribute(name, value) { this[name] = value; } };
const cancel = { classList: classes(), disabled: false, textContent: "Cancel" };
const bar = { value: 0, textContent: "" };
const percent = { textContent: "" };
const text = { textContent: "" };
let cancelRequested = false;
const progress = window.AutoCalculateProgress.create({ els: {
  autoCalculateOverlay: overlay, autoCalculateBtn: button, cancelAutoCalculateBtn: cancel,
  autoCalculateProgressBar: bar, autoCalculateProgressPercent: percent, autoCalculateProgressText: text
}, getCancelRequested: () => cancelRequested });

progress.update(true, { phase: "candidate", progress: 41.6, pass: 2, maxPasses: 4, poleIndex: 7, poleCount: 20, poleId: "P7", candidateIndex: 3, candidateCount: 9 });
assert.equal(bar.value, 42);
assert.equal(percent.textContent, "42%");
assert.equal(text.textContent, "Pass 2 of 4 · Pole 7 of 20 · P7 · Candidate 3 of 9");
assert.equal(button["aria-busy"], "true");
cancelRequested = true;
progress.update(true, { phase: "pole" });
assert.equal(cancel.disabled, true);
assert.equal(cancel.textContent, "Canceling...");
progress.update(false);
assert.equal(button["aria-busy"], "false");
assert.equal(cancel.disabled, false);
assert.equal(overlay.classList.values.has("hidden"), true);
console.log("Auto Calculate progress UI tests passed.");
