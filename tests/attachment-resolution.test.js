"use strict";
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const window = {};
const sandbox = vm.createContext({ window, console });
for (const file of [
  "domain/height-math.js", ...require("./project-files"), "core/project-config.js",
  "domain/pole-resolution.js", "core/state-compat.js", "core/store-identity.js",
  "core/store-records.js", "core/store.js", "domain/comm-movements.js",
  "domain/midspan-engine.js", "domain/pole-inset-calculation.js",
  "domain/clearance/power-clearance.js", "domain/cable-matching.js", "domain/clearance-rules.js"
]) vm.runInContext(fs.readFileSync(path.join(__dirname, "../js", file), "utf8"), sandbox);
const S = window.AppStore;
const C = window.Calculations;
for (const poleId of ["P1", "P2", "P3"]) S.upsertPole(S.createPole({ poleId, lowPower: "35'" }));
S.upsertSpan(S.createSpan("A", "P1", "P2", "E"));
S.upsertSpan(S.createSpan("B", "P2", "P3", "E"));
for (const [poleId, hoa] of [["P1", "19'"], ["P2", "18'6\""]]) {
  S.upsertSpanComm(S.createSpanComm({ spanId: "A", poleId, owner: "Century Link", wireId: "W1", size: "Messenger", existingHOA: hoa, midspan: "17'" }));
}
S.updateSetting("proposedOwner", "CenturyLink");
S.updateSetting("attachmentType", "NEW_OVERLASH");
const a = S.upsertSpanSide({ spanId: "A", poleId: "P2" });
const b = S.upsertSpanSide({ spanId: "B", poleId: "P2" });
assert.equal(C.resolveAttachment(a).type, "OVERLASH");
// Existing attachment height is shared, not a new bolt collision. An
// unresolved remote match must not turn the local CTL support into a conflict.
S.upsertSpanComm(S.createSpanComm({ spanId: "A", poleId: "P2", owner: "Cox", wireId: "C1", size: "CATV", existingHOA: "22'" }));
S.upsertSpanSide({ ...a, proposedHOA: "18'6\"", proposedHOAChange: "19'", endDrop: "0'6\"" });
assert.equal(C.evaluateProposedPoleClearance(S.getSpanSide("A", "P2")).ok, true);
assert.equal(C.calculateEndDropForSpanSide("A", "P2"), "");
assert.equal(S.getSpanSide("A", "P2").endDrop, "");
a.attachmentWireKey = "missing";
assert.equal(C.resolveAttachment(a).type, "REVIEW");
assert.equal(C.evaluateProposedPoleClearance(a).ok, true);
a.proposedHOA = "22'";
assert.match(C.evaluateProposedPoleClearance(a).message, /Cox/);
a.proposedHOA = "18'6\"";
a.attachmentWireKey = "";
const overlaySpan = S.getSpan("A");
overlaySpan.midspanMaxCommHeight = "15'2\"";
const overlayResult = C.evaluateSpanSideMidspan(15 * 12 + 6, overlaySpan, "P2");
assert.equal(overlayResult.finalFormatted, "15'6\"", "Overlash must retain the CTL midspan");
assert.equal(overlayResult.needsAdjustment, false);
assert.equal(overlayResult.status, "PROBLEM", "Power violations must remain visible");
assert.equal(C.resolveAttachment(b).type, "NEW");
b.attachmentTypeOverride = "OVERLASH";
assert.equal(C.resolveAttachment(b).type, "REVIEW");
b.attachmentTypeOverride = "NEW";
S.updateSetting("proposedOwner", "Other");
assert.equal(C.resolveAttachment(a).type, "NEW");
console.log("Physical attachment resolution tests passed.");
