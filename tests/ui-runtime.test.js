"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const calls = [];
const document = {
  readyState: "complete",
  getElementById: () => ({ name: "overview" }),
  body: {},
  documentElement: {}
};
let notify;
function MutationObserver(callback) {
  notify = callback;
  this.callback = callback;
  this.observe = () => calls.push("observe");
  this.disconnect = () => calls.push("disconnect");
}
const window = {
  document,
  MutationObserver,
  queueMicrotask: callback => callback(),
  UiDomContract: { apply: () => { calls.push("dom"); return 2; } },
  CommTableUI: { refresh: () => { calls.push("comm"); return 1; } },
  SpanColorUI: { refresh: () => { calls.push("colors"); return 3; } },
  AppStore: {}
};
const sourcePath = path.join(__dirname, "..", "js", "ui", "runtime.js");
vm.runInNewContext(fs.readFileSync(sourcePath, "utf8"), { window }, { filename: sourcePath });

calls.length = 0;
const result = window.PoleCalculatorUI.runRefresh(document);
assert.deepEqual(JSON.parse(JSON.stringify(result)), {
  cards: 2,
  tablesChanged: 1,
  coloredSpans: 3
});
assert.deepEqual(
  calls,
  ["dom", "comm", "dom", "colors"],
  "DOM contract and table cleanup must run before span color rendering."
);

const changed = { isConnected: true, matches: () => true };
const roots = [];
window.UiDomContract.apply = root => roots.push(root);
window.CommTableUI.refresh = () => 0;
notify([{ target: {}, addedNodes: [changed] }, { target: { closest: () => changed } }]);
assert.deepEqual(roots, [changed], "only normalize a replaced card once");
let intersect;
const pending = new Set();
window.IntersectionObserver = function(callback) {
  intersect = callback;
  this.observe = node => pending.add(node);
  this.unobserve = node => pending.delete(node);
  this.disconnect = () => pending.clear();
};
const p5 = {}, p40 = {};
const mounted = [];
window.PoleCalculatorUI.watchPoles({
  querySelectorAll: () => [p5, p40],
  contains: node => pending.has(node)
}, node => mounted.push(node));
intersect([{ target: p5, isIntersecting: false }, { target: p40, isIntersecting: true }]);
assert.deepEqual(mounted, [p40]);
assert.deepEqual([...pending], [p5]);
window.PoleCalculatorUI.stop();
assert.equal(pending.size, 0);
console.log("UI runtime tests passed");
