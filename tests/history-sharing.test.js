"use strict";
const assert = require("node:assert/strict");
global.window = {};
require("../js/core/history.js");
let state = { poles: { P1: { hoa: 10 }, P2: { anchors: [{ owner: "APS" }] } },
  excelReviewSource: { collection: { rows: [{ id: "P1" }] } } };
const noop = () => {};
const history = window.AppHistory.create({
  S: { getState: () => state, setState: value => { state = value; } },
  Calculations: { recalculateAll: noop }, ExcelReview: { runReview: noop },
  render: noop, markDirty: noop, toast: noop
});
history.recordUndoSnapshot();
history.recordUndoSnapshot();
state.poles.P1.hoa = 11;
history.recordUndoSnapshot();
const entries = history.captureTransaction().undoHistory;
assert.equal(entries.length, 2);
assert.equal(entries[0].excelReviewSource, entries[1].excelReviewSource);
assert.equal(entries[0].poles.P2, entries[1].poles.P2);
assert.notEqual(entries[0].poles.P1, entries[1].poles.P1);
state.poles.P2.anchors.push({ owner: "Comm" });
delete state.poles.P1;
history.undoLastAction();
assert.equal(state.poles.P1.hoa, 11);
assert.equal(state.poles.P2.anchors.length, 1);
history.undoLastAction();
assert.equal(state.poles.P1.hoa, 10);
history.redoLastAction();
assert.equal(state.poles.P1.hoa, 11);
const transaction = history.captureTransaction();
history.recordUndoSnapshot();
assert.equal(history.captureTransaction().redoHistory.length, 0);
history.restoreTransaction(transaction);
history.redoLastAction();
assert.equal(state.poles.P1, undefined);
assert.equal(state.poles.P2.anchors.length, 2);
for (let i = 0; i < 105; i++) {
  history.recordUndoSnapshot();
  state.poles.P2.anchors[0].owner = i;
}
const stack = history.captureTransaction().undoHistory;
assert.equal(stack.length, 100);
assert.equal(new Set(stack.map(s => s.excelReviewSource)).size, 1);
assert.equal(stack[0].poles.P2.anchors[0].owner, 4);
assert.equal(stack[99].poles.P2.anchors[0].owner, 103);
assert.equal(window.AppUndoTrace.getTrace().length, 4);
