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
assert.equal(S.getSpanSide("A", "P2").proposedHOAChange, "", "Overlash has no Next Pole Proposed");
a.attachmentWireKey = "missing";
assert.equal(C.resolveAttachment(a).type, "REVIEW");
assert.equal(C.evaluateProposedPoleClearance(a).ok, true);
a.proposedHOA = "22'";
assert.match(C.evaluateProposedPoleClearance(a).message, /Cox/);
a.proposedHOA = "18'6\"";
a.attachmentWireKey = "";
// The proposed owner's Service Drop needs no spacing from the Overlash and may
// share its bolt. Another owner's drop and a same-owner regular cable still do.
const drop = S.upsertSpanComm(S.createSpanComm({ spanId: "A", poleId: "P2", owner: "Century Link", wireId: "D1", size: "Communication Drops", serviceDrop: true, existingHOA: "18'4\"" }));
assert.equal(C.evaluateProposedPoleClearance(a).ok, true, "same-owner Service Drop 2 inches away is allowed");
drop.existingHOA = "18'6\"";
assert.equal(C.evaluateProposedPoleClearance(a).ok, true, "same-owner Service Drop may share the bolt");
drop.existingHOA = "18'4\"";
drop.serviceDrop = false;
assert.match(C.evaluateProposedPoleClearance(a).message, /Comm-comm/, "a regular same-owner cable keeps its clearance");
Object.assign(drop, { serviceDrop: true, owner: "Cox", ownerBase: "Cox", ownerCanonical: "Cox", ownerDisplay: "Cox", ownerImported: "Cox", rawOwner: "Cox" });
assert.match(C.evaluateProposedPoleClearance(a).message, /Comm-comm.*Cox/, "another owner's Service Drop keeps its clearance");
S.deleteSpanComm?.(S.keyForSpanComm("A", "P2", "Century Link", "D1"));
drop.existingHOA = "";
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
S.updateSetting("proposedOwner", "CenturyLink");
S.updateSetting("position", "LOW_COMM");
S.updateSetting("attachmentType", "OVERLASH");
S.updateSetting("midspanCommCommClearance", '4"');
S.upsertSpanComm(S.createSpanComm({
  spanId: "B", poleId: "P2", owner: "Cox", wireId: "W2",
  existingHOA: "21'", existingHOAChange: "20'2\"", midspan: "16'6\""
}));
S.upsertSpanSide({ ...b, attachmentTypeOverride: "NEW", proposedHOA: "19'2\"", ocalcMS: "16.51" });
C.calculateMidspanForComm(S.getSpanCommsForSpan("B")[0]);
const proposed = C.calculateSpanSideMidspan("B", "P2");
assert.equal(proposed.msProposed, "16'6\"");
assert.equal(proposed.finalMidspan, "15'9\"");
assert.equal(proposed.clearanceMSStatus, "ADJUSTED");
assert.equal(C.resolveAttachment(S.getSpanSide("A", "P2")).type, "OVERLASH");
assert.equal(C.evaluateSpanSideMidspan(186, overlaySpan, "P2").finalFormatted, "15'6\"");
const overlay = C.resolveAttachment(S.getSpanSide("A", "P2"));
Object.assign(overlay.row, { finalMidspan: "", msProposed: "", calculatedMidspan: "17'9\"" });
assert.equal(C.overlashMidspanForReview(a), "17'9\"");
overlay.row.midspanMatchStatus = "AMBIGUOUS";
assert.equal(C.overlashMidspanForReview(a), "");
S.updateSetting("attachmentType", "NEW_OVERLASH");
for (const [spanId, owner, proposed] of [["CX", "Cox Communications", "Cable One"], ["CO", "Cable One", "Cox"]]) {
  const target = "P-" + spanId;
  S.upsertPole(S.createPole({ poleId: target }));
  S.upsertSpan(S.createSpan(spanId, "P1", target, "E"));
  for (const poleId of ["P1", target]) {
    S.upsertSpanComm(S.createSpanComm({ spanId, poleId, owner, wireId: spanId,
      size: "Messenger", existingHOA: "20'", midspan: "17'" }));
  }
  const side = S.upsertSpanSide({ spanId, poleId: "P1" });
  S.updateSetting("proposedOwner", proposed);
  assert.notEqual(C.resolveAttachment(side).type, "OVERLASH", "CATV alone cannot identify an Overlash provider");
  assert.equal(C.resolveAttachment({ ...side, attachmentTypeOverride: "OVERLASH" }).type, "REVIEW");
  S.updateSetting("proposedOwner", owner.replace(" Communications", ""));
  assert.equal(C.resolveAttachment(side).type, "OVERLASH", "an exact provider remains eligible");
}
S.updateSetting("proposedOwner", "Cox");
for (const poleId of ["P2", "P3"]) {
  S.upsertSpanComm(S.createSpanComm({ spanId: "B", poleId, owner: "CATV", wireId: "TV",
    size: "Messenger", existingHOA: "20'", midspan: "17'" }));
}
assert.equal(C.resolveAttachment({ ...b, attachmentTypeOverride: "" }).type, "REVIEW",
  "a CATV category without a named provider is ambiguous in mixed mode");
console.log("Physical attachment resolution tests passed.");
