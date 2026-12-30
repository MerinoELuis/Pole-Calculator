"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const window = {
  localStorage: { getItem: () => null, setItem: () => {} },
  MRLogic: { generateAllMR: () => {}, generateMRForPole: () => {} },
  Validations: { validateAll: () => {}, validatePole: () => {}, validateSpan: () => {} }
};
const sandbox = { window, console, Date, Set, Map, Math, JSON, Object, Array, String, Number, Boolean, RegExp };

for (const file of ["domain/height-math.js", ...require("./project-files"), "core/project-config.js", "domain/pole-resolution.js", "core/state-compat.js", "core/store-identity.js", "core/store-records.js", "core/store.js", "domain/comm-movements.js", "domain/midspan-engine.js", "domain/pole-inset-calculation.js", "domain/clearance/power-clearance.js", "domain/cable-matching.js", "domain/clearance-rules.js"]) {
  const modulePath = path.join(__dirname, "..", "js", file);
  vm.runInNewContext(fs.readFileSync(modulePath, "utf8"), sandbox, { filename: modulePath });
}

const S = window.AppStore;
const C = window.Calculations;

function seedSpan(profile, spanId, lengthDisplay, proposedHOA) {
  S.resetState();
  S.applyProjectProfile(profile);
  S.upsertPole(S.createPole({ poleId: "P1", lowPower: "35'" }));
  S.upsertPole(S.createPole({ poleId: "P2", lowPower: "35'" }));
  S.upsertSpan(S.createSpan(spanId, "P1", "P2", "E", "", {
    type: "Fore Span",
    rawType: "Fore Span",
    lengthDisplay
  }));
  S.upsertSpanSide(S.createSpanSide({ spanId, poleId: "P1", proposedHOA }));
}

seedSpan("INTEC", "WITH-MS", "150'", "22'");
S.upsertSpanComm(S.createSpanComm({
  spanId: "WITH-MS",
  poleId: "P1",
  owner: "COMMUNICATION > CATV",
  existingHOA: "20'",
  midspan: "17'"
}));
S.upsertPole({ ...S.getPole("P1"), commMovementsActive: false });
assert.equal(
  C.getEffectiveCommHOA({ poleId: "P1", existingHOA: "20'", existingHOAChange: "18'", otherHOA: "19'6\"" }),
  "19'6\"",
  "Other HOA must override HOA Change even when Comm Moves is disabled"
);
S.upsertPole({ ...S.getPole("P1"), commMovementsActive: true });
S.upsertSpan(S.createSpan("UNRELATED", "P1", "P3", "N", "", { type: "Other", rawType: "Other", lengthDisplay: "100'" }));
S.upsertSpanComm(S.createSpanComm({
  spanId: "UNRELATED",
  poleId: "P1",
  owner: "COMMUNICATION > Fiber",
  existingHOA: "30'",
  midspan: "29'"
}));
let side = S.getSpanSide("WITH-MS", "P1");
let span = S.getSpan("WITH-MS");
assert.equal(C.calculateProposedMidspanBase(side, span), null, "INTEC must require a manually entered O-CALC MS");
C.calculateSpanSideMidspan("WITH-MS", "P1");
assert.equal(S.getSpanSide("WITH-MS", "P1").msProposed, "", "INTEC must not derive MS Proposed from comm midspans or span length");
S.upsertSpanSide({ ...S.getSpanSide("WITH-MS", "P1"), ocalcMS: "17.5" });
C.calculateSpanSideMidspan("WITH-MS", "P1");
assert.equal(S.getSpanSide("WITH-MS", "P1").msProposed, "17'6\"", "INTEC must convert a manually entered decimal O-CALC MS for display");

seedSpan("INTEC", "SERVICE-DROP-PROPOSED-MS", "100'", "22'");
S.upsertSpanComm(S.createSpanComm({
  spanId: "SERVICE-DROP-PROPOSED-MS",
  poleId: "P1",
  owner: "COMMUNICATION > CATV",
  existingHOA: "18'",
  midspan: "16'",
  serviceDrop: true
}));
side = S.getSpanSide("SERVICE-DROP-PROPOSED-MS", "P1");
S.upsertSpanSide({ ...side, ocalcMS: "15'10\"" });
C.calculateSpanSideMidspan("SERVICE-DROP-PROPOSED-MS", "P1");
assert.equal(
  S.getSpanSide("SERVICE-DROP-PROPOSED-MS", "P1").finalMidspan,
  "15'10\"",
  "a Service Drop at 16' must not push Proposed Midspan from 15'10\" to 16'4\""
);
S.upsertSpanComm(S.createSpanComm({
  spanId: "SERVICE-DROP-PROPOSED-MS",
  poleId: "P1",
  owner: "COMMUNICATION > CTL",
  existingHOA: "19'",
  midspan: "16'"
}));
C.calculateSpanSideMidspan("SERVICE-DROP-PROPOSED-MS", "P1");
assert.equal(
  S.getSpanSide("SERVICE-DROP-PROPOSED-MS", "P1").finalMidspan,
  "16'4\"",
  "a regular communication at 16' must still require 4 inches of Proposed Midspan clearance"
);

S.upsertPole(S.createPole({ poleId: "P3", lowPower: "35'" }));
S.upsertPole(S.createPole({ poleId: "P4", lowPower: "35'" }));
S.upsertSpan(S.createSpan("ENV-ONLY", "P3", "P4", "E", "", {
  type: "Fore Span",
  rawType: "Fore Span",
  lengthDisplay: "150'"
}));
S.upsertSpanSide(S.createSpanSide({ spanId: "ENV-ONLY", poleId: "P3", ocalcMS: "11.93" }));
C.calculateSpanSideMidspan("ENV-ONLY", "P3");
assert.equal(
  S.getSpanSide("ENV-ONLY", "P3").finalMidspan,
  "11'11\"",
  "Environment clearance must not raise Proposed MS automatically"
);
assert.equal(
  S.getSpanSide("ENV-ONLY", "P3").clearanceMSStatus,
  "PROBLEM",
  "An O-CALC MS below the environment minimum must remain a visible issue"
);
assert.match(
  S.getSpanSide("ENV-ONLY", "P3").clearanceMSMessage,
  /Environment: 11'11\" < 15'6\"/,
  "The environment shortfall must explain why Proposed MS is flagged"
);

S.upsertSpan(S.createSpan("POWER-ONLY", "P1", "P2", "E", "", {
  type: "Fore Span",
  rawType: "Fore Span",
  lengthDisplay: "147'4\""
}));
S.addSpanPower(S.createSpanPower({
  spanId: "POWER-ONLY",
  poleId: "P1",
  wireId: "NEUTRAL-1",
  size: "Neutral",
  midspan: "25'10\""
}));
assert.equal(C.spanHasRealMidspan("POWER-ONLY"), true, "an INTEC Fore Span with only a Power midspan must be eligible for Proposed by Span");

S.upsertSpan(S.createSpan("EMPTY-FORE", "P1", "P2", "E", "", {
  type: "Fore Span",
  rawType: "Fore Span",
  lengthDisplay: "140'"
}));
assert.equal(C.spanHasRealMidspan("EMPTY-FORE"), false, "a truly empty Fore Span must remain hidden under the INTEC profile");

S.upsertSpan(S.createSpan("OTHER-WITH-MS", "P1", "P4", "S", "", {
  type: "Other",
  rawType: "Other",
  lengthDisplay: "125'"
}));
S.upsertSpanComm(S.createSpanComm({
  spanId: "OTHER-WITH-MS",
  poleId: "P1",
  owner: "COMMUNICATION > CATV",
  existingHOA: "20'",
  midspan: "16'8\""
}));
assert.equal(
  C.isSpanEligibleForProposed(S.getSpan("OTHER-WITH-MS"), "P1"),
  false,
  "an Other span must remain reference/manual even when it has real midspan data"
);
assert.equal(
  C.isSpanEligibleForProposed(S.getSpan("OTHER-WITH-MS"), "P4"),
  false,
  "the receiving endpoint must not duplicate Proposed for the same Other span"
);
S.upsertSpan(S.createSpan("OTHER-UNKNOWN-MS", "P1", "Unknown-OTHER-MS", "W", "", {
  type: "Other",
  rawType: "Other",
  lengthDisplay: "30'"
}));
S.upsertSpanComm(S.createSpanComm({
  spanId: "OTHER-UNKNOWN-MS",
  poleId: "P1",
  owner: "COMMUNICATION > CATV",
  existingHOA: "20'",
  midspan: "16'"
}));
assert.equal(
  C.isSpanEligibleForProposed(S.getSpan("OTHER-UNKNOWN-MS"), "P1"),
  false,
  "an Other span ending at a generated Unknown pole must remain reference/manual"
);

seedSpan("INTEC", "DELETABLE-FORE", "150'", "22'");
S.upsertSpanComm(S.createSpanComm({
  spanId: "DELETABLE-FORE",
  poleId: "P1",
  owner: "COMMUNICATION > CATV",
  existingHOA: "20'",
  midspan: "17'"
}));
assert.deepEqual(
  Array.from(C.autoCalcProposedSpansForPole("P1"), span => span.spanId),
  ["DELETABLE-FORE"],
  "an eligible Fore Span must initially appear in Proposed by Span"
);
S.upsertSpanSide({
  ...S.getSpanSide("DELETABLE-FORE", "P1"),
  proposedHOA: "",
  isProposedExcluded: true
});
assert.equal(
  S.getSpanSide("DELETABLE-FORE", "P1").isProposedExcluded,
  true,
  "the delete marker must survive SpanSide normalization"
);
assert.deepEqual(
  Array.from(C.autoCalcProposedSpansForPole("P1"), span => span.spanId),
  [],
  "deleting Proposed must hide its row without deleting the physical Fore Span"
);
assert.ok(S.getSpan("DELETABLE-FORE"), "deleting Proposed must preserve the physical span");

seedSpan("METRONET", "NO-MS", "148'5\"", "22'");
side = S.getSpanSide("NO-MS", "P1");
span = S.getSpan("NO-MS");
assert.equal(C.getEstimatedSagInches(span), 18, "148 feet 5 inches must round to the 150-foot sag bucket");
assert.equal(C.calculateProposedMidspanBase(side, span), 20 * 12 + 6, "MidAm Proposed MS without a comm midspan must subtract 18 inches of estimated sag");
C.calculateSpanSideMidspan("NO-MS", "P1");
assert.equal(S.getSpanSide("NO-MS", "P1").msProposed, "20'6\"", "the estimated MidAm base must be persisted for display and validation");
assert.equal(
  S.createSpanComm({ midspan: "001 432334021", ocalcMS: "001 432334021" }).midspan,
  "",
  "a pole Id must never be normalized as an imported Midspan height"
);

seedSpan("CSU", "CSU-MIDSPAN", "150'", "22'");
S.upsertSpanComm(S.createSpanComm({
  spanId: "CSU-MIDSPAN",
  poleId: "P1",
  owner: "COMMUNICATION > Fiber",
  existingHOA: "20'",
  midspan: "18'"
}));
side = S.getSpanSide("CSU-MIDSPAN", "P1");
span = S.getSpan("CSU-MIDSPAN");
C.calculateSpanSideMidspan("CSU-MIDSPAN", "P1");
assert.equal(S.getSpanSide("CSU-MIDSPAN", "P1").finalMidspan, "17'", "CSU without comm movement must stay one foot below the existing midspan");
S.upsertSpanComm(S.createSpanComm({
  spanId: "CSU-MIDSPAN",
  poleId: "P1",
  owner: "COMMUNICATION > Fiber",
  existingHOA: "20'",
  existingHOAChange: "19'",
  midspan: "18'"
}));
side = S.getSpanSide("CSU-MIDSPAN", "P1");
C.calculateSpanSideMidspan("CSU-MIDSPAN", "P1");
assert.equal(S.getSpanSide("CSU-MIDSPAN", "P1").finalMidspan, "16'6\"", "CSU with a comm movement must keep the calculated comm midspan and place Proposed one foot below it");

seedSpan("CSU", "CSU-MOVES-OFF", "150'", "22'");
S.upsertSpanComm(S.createSpanComm({
  spanId: "CSU-MOVES-OFF",
  poleId: "P1",
  owner: "COMMUNICATION > Fiber",
  existingHOA: "20'",
  existingHOAChange: "19'",
  midspan: "18'"
}));
S.upsertPole({ ...S.getPole("P1"), commMovementsActive: false });
C.calculateSpanSideMidspan("CSU-MOVES-OFF", "P1");
assert.equal(
  S.getSpanSide("CSU-MOVES-OFF", "P1").finalMidspan,
  "17'",
  "CSU with Comm Moves OFF must ignore HOA changes and stay one foot below the imported midspan"
);

seedSpan("CSU", "CSU-NO-MS-LOW", "100'", "22'");
side = S.getSpanSide("CSU-NO-MS-LOW", "P1");
S.upsertSpanSide({ ...side, proposedHOA: "10'6\"" });
span = S.getSpan("CSU-NO-MS-LOW");
S.upsertSpan({ ...span, environmentClearance: "15'6\"" });
C.calculateSpanSideMidspan("CSU-NO-MS-LOW", "P1");
assert.equal(
  S.getSpanSide("CSU-NO-MS-LOW", "P1").finalMidspan,
  "9'6\"",
  "CSU without an imported Midspan must be allowed to use the one-foot-per-100-feet estimate down to 9'6\""
);
assert.equal(
  S.getSpanSide("CSU-NO-MS-LOW", "P1").clearanceMSStatus,
  "OK",
  "CSU without an imported Fore Span Midspan must use the 9'6\" environmental floor"
);

[
  ["100'", 12],
  ["150'", 18],
  ["200'", 24],
  ["250'", 30]
].forEach(([lengthDisplay, expectedSag]) => {
  assert.equal(C.getEstimatedSagInches({ lengthDisplay }), expectedSag, `${lengthDisplay} must produce ${expectedSag} inches of sag`);
});

side = S.getSpanSide("CSU-NO-MS-LOW", "P1");
S.upsertSpanSide({ ...side, ocalcMS: "19.25" });
side = S.getSpanSide("CSU-NO-MS-LOW", "P1");
span = S.getSpan("CSU-NO-MS-LOW");
assert.equal(C.calculateProposedMidspanBase(side, span), 19 * 12 + 3, "manual O-CALC MS must override the automatic Proposed calculation");

seedSpan("METRONET", "FORE", "101'6\"", "20'");
S.upsertSpan(S.createSpan("BACK", "P2", "P1", "W", "", {
  type: "Back Span",
  rawType: "Back Span",
  lengthDisplay: "101'6\""
}));
S.upsertSpanComm(S.createSpanComm({
  spanId: "FORE",
  poleId: "P1",
  owner: "COMMUNICATION > Fiber",
  existingHOA: "19'"
}));
S.upsertSpanComm(S.createSpanComm({
  spanId: "BACK",
  poleId: "P2",
  owner: "COMMUNICATION > Fiber",
  existingHOA: "20'2\"",
  midspan: "18'10\""
}));
side = S.getSpanSide("FORE", "P1");
span = S.getSpan("FORE");
assert.equal(C.calculateProposedMidspanBase(side, span), 19 * 12 + 10, "MidAm must use the reciprocal same-connection midspan before falling back to span sag");

seedSpan("INTEC", "TRANSFER-BOLT", "100'", "18'6\"");
S.upsertSpanComm(S.createSpanComm({
  spanId: "TRANSFER-BOLT",
  poleId: "P1",
  owner: "COMMUNICATION > CATV",
  existingHOA: "18'8\"",
  existingHOAChange: "17'6\"",
  transferToNewPole: true
}));
const transferSide = S.getSpanSide("TRANSFER-BOLT", "P1");
assert.equal(
  C.evaluateProposedPoleClearance(transferSide).ok,
  true,
  "a transfer must not reserve the old Existing HOA bolt point on the destination pole"
);
const transferComm = S.getSpanCommsForPole("P1")[0];
S.upsertSpanComm({ ...transferComm, transferToNewPole: false });
assert.equal(
  C.evaluateProposedPoleClearance(transferSide).ok,
  false,
  "the old Existing HOA must retain Bolt-bolt validation when the comm is not transferred"
);

seedSpan("INTEC", "SERVICE-DROP-BOLT", "100'", "");
const regularSameOwner = S.createSpanComm({
  spanId: "SERVICE-DROP-BOLT",
  poleId: "P1",
  owner: "COMMUNICATION > Century Link Communications",
  wireId: "REGULAR-WIRE",
  existingHOA: "18'10\""
});
const serviceDropSameOwner = S.createSpanComm({
  spanId: "SERVICE-DROP-BOLT",
  poleId: "P1",
  owner: "COMMUNICATION > Century Link Communications",
  wireId: "SERVICE-WIRE",
  existingHOA: "18'8\"",
  serviceDrop: true
});
regularSameOwner.midspan = "15'6\"";
serviceDropSameOwner.midspan = "15'4\"";
S.upsertSpanComm(regularSameOwner);
S.upsertSpanComm(serviceDropSameOwner);
assert.doesNotMatch(
  C.evaluateCommFlagging(regularSameOwner, "").flaggingMessage,
  /bolt-bolt/i,
  "a regular comm must not receive Bolt-bolt flagging against a same-owner Service Drop 2 inches away"
);
assert.doesNotMatch(
  C.evaluateCommFlagging(serviceDropSameOwner, "").flaggingMessage,
  /bolt-bolt/i,
  "a Service Drop must not receive Bolt-bolt flagging 2 inches from a same-owner comm"
);
assert.doesNotMatch(
  C.evaluateCommFlagging(serviceDropSameOwner, "").flaggingMessage,
  /Comm-comm MS/i,
  "a Service Drop must not receive Midspan comm-comm flagging"
);

seedSpan("INTEC", "SAME-OWNER-MIDSPAN", "100'", "");
const regularMidspanA = S.createSpanComm({
  spanId: "SAME-OWNER-MIDSPAN",
  poleId: "P1",
  owner: "COMMUNICATION > Century Link Communications",
  wireId: "REGULAR-A",
  existingHOA: "18'10\"",
  midspan: "15'6\""
});
const regularMidspanB = S.createSpanComm({
  spanId: "SAME-OWNER-MIDSPAN",
  poleId: "P1",
  owner: "COMMUNICATION > Century Link Communications",
  wireId: "REGULAR-B",
  existingHOA: "18'4\"",
  midspan: "15'3\""
});
S.upsertSpanComm(regularMidspanA);
S.upsertSpanComm(regularMidspanB);
assert.match(
  C.evaluateCommFlagging(regularMidspanA, "").flaggingMessage,
  /Comm-comm MS.*separation 3".*minimum 4"/i,
  "regular same-owner comms must receive Midspan clearance flagging"
);

seedSpan("INTEC", "MOVED-CLEARANCE", "100'", "");
const clearanceUnmoved = S.createSpanComm({
  spanId: "MOVED-CLEARANCE",
  poleId: "P1",
  owner: "COMMUNICATION > Telco",
  wireId: "UNMOVED",
  existingHOA: "21'6\""
});
const clearanceMoved = S.createSpanComm({
  spanId: "MOVED-CLEARANCE",
  poleId: "P1",
  owner: "COMMUNICATION > Telco",
  wireId: "MOVED",
  existingHOA: "21'4\"",
  existingHOAChange: "20'8\""
});
S.upsertSpanComm(clearanceUnmoved);
S.upsertSpanComm(clearanceMoved);
assert.match(
  C.evaluateCommFlagging(clearanceUnmoved, "").flaggingMessage,
  /Existing HOA 21'4".*minimum 4"/i,
  "a moved communication must retain its historical bolt point for other comm spacing"
);

seedSpan("INTEC", "DG-STILL-BOLT", "100'", "");
const regularWithDg = S.createSpanComm({
  spanId: "DG-STILL-BOLT",
  poleId: "P1",
  owner: "COMMUNICATION > Century Link Communications",
  wireId: "DG-WIRE",
  existingHOA: "18'10\"",
  downGuy: true
});
const regularWithoutDrop = S.createSpanComm({
  spanId: "DG-STILL-BOLT",
  poleId: "P1",
  owner: "COMMUNICATION > Century Link Communications",
  wireId: "REGULAR-WIRE",
  existingHOA: "18'8\""
});
S.upsertSpanComm(regularWithDg);
S.upsertSpanComm(regularWithoutDrop);
assert.match(
  C.evaluateCommFlagging(regularWithDg, "").flaggingMessage,
  /Pole bolt-bolt: 2"/i,
  "DG alone must not receive the Service Drop Bolt-bolt exception"
);

seedSpan("METRONET", "MIDAM-HISTORICAL-BOLTS", "100'", "");
const midamHistoricalA = S.createSpanComm({
  spanId: "MIDAM-HISTORICAL-BOLTS",
  poleId: "P1",
  owner: "COMMUNICATION > Telco",
  wireId: "A",
  existingHOA: "20'"
});
const midamHistoricalB = S.createSpanComm({
  spanId: "MIDAM-HISTORICAL-BOLTS",
  poleId: "P1",
  owner: "COMMUNICATION > Telco",
  wireId: "B",
  existingHOA: "20'4\""
});
S.upsertSpanComm(midamHistoricalA);
S.upsertSpanComm(midamHistoricalB);
assert.doesNotMatch(
  C.evaluateCommFlagging(midamHistoricalA, "").flaggingMessage,
  /bolt-bolt/i,
  "MidAm must not flag imported historical bolt spacing before a movement"
);
S.upsertSpanComm({ ...midamHistoricalB, existingHOAChange: "20'2\"" });
assert.match(
  C.evaluateCommFlagging({ ...midamHistoricalB, existingHOAChange: "20'2\"" }, "").flaggingMessage,
  /Pole bolt-bolt: 2".*minimum 6"/i,
  "MidAm must apply the six-inch bolt rule when a communication is moved"
);

seedSpan("METRONET", "MIDAM-HISTORICAL-COMM", "100'", "");
const midamHistoricalCatv = S.createSpanComm({
  spanId: "MIDAM-HISTORICAL-COMM",
  poleId: "P1",
  owner: "COMMUNICATION > CATV",
  wireId: "CATV-WIRE",
  existingHOA: "13'2\""
});
const midamHistoricalTelco = S.createSpanComm({
  spanId: "MIDAM-HISTORICAL-COMM",
  poleId: "P1",
  owner: "COMMUNICATION > Telco",
  wireId: "TELCO-WIRE",
  existingHOA: "12'4\""
});
S.upsertSpanComm(midamHistoricalCatv);
S.upsertSpanComm(midamHistoricalTelco);
assert.doesNotMatch(
  C.evaluateCommFlagging(midamHistoricalCatv, "").flaggingMessage,
  /Pole comm-comm/i,
  "MidAm must accept an imported comm-comm separation below one foot before any movement"
);
const movedMidamHistoricalTelco = { ...midamHistoricalTelco, existingHOAChange: "13'1\"" };
S.upsertSpanComm(movedMidamHistoricalTelco);
assert.match(
  C.evaluateCommFlagging(movedMidamHistoricalTelco, "").flaggingMessage,
  /Pole comm-comm: 1".*minimum (?:1'|12")/i,
  "MidAm must flag the comm-comm separation once one of the existing comms is moved"
);

seedSpan("INTEC", "PROPOSED-SERVICE-BOLT", "100'", "18'10\"");
S.upsertSpanComm(S.createSpanComm({
  spanId: "PROPOSED-SERVICE-BOLT",
  poleId: "P1",
  owner: "COMMUNICATION > Century Link Communications",
  wireId: "SERVICE-WIRE",
  existingHOA: "18'8\"",
  serviceDrop: true
}));
const proposedAgainstServiceDrop = C.evaluateProposedPoleClearance(S.getSpanSide("PROPOSED-SERVICE-BOLT", "P1"));
assert.doesNotMatch(
  proposedAgainstServiceDrop.message,
  /Bolt-bolt/i,
  "a Service Drop Existing HOA must not reserve a Bolt-bolt exclusion point for Proposed"
);
assert.match(
  proposedAgainstServiceDrop.message,
  /Comm-comm/i,
  "the Service Drop Bolt-bolt exception must not remove Proposed Comm-comm clearance"
);

seedSpan("INTEC", "OVERLASH-CONNECTION", "124'7\"", "22'");
S.upsertSpan(S.createSpan("OVERLASH-CONNECTION", "P1", "P2", "E", "", {
  type: "Other",
  rawType: "Other",
  lengthDisplay: "124'7\""
}));
S.upsertSpanComm(S.createSpanComm({
  spanId: "OVERLASH-CONNECTION",
  poleId: "P1",
  owner: "COMMUNICATION > Wecom Inc",
  existingHOA: "22'6\"",
  midspan: "20'11\"",
  size: "Telco Bundles > 0.5\" Communication Bundle Msgr:0.242\""
}));
S.getState().makeReadyReferences = [{
  poleId: "P2",
  attachmentType: "Overlash",
  attachmentSizeRaw: "72CT Fiber (W)",
  attachmentDirectionTokens: ["W"]
}];
assert.equal(
  C.isSpanEligibleForProposed(S.getSpan("OVERLASH-CONNECTION"), "P1"),
  true,
  "an Overlash reference on the opposite endpoint must keep the physical connection eligible for Proposed"
);
assert.equal(
  C.isSpanEligibleForProposed(S.getSpan("OVERLASH-CONNECTION"), "P2"),
  false,
  "the reciprocal Back Span must not display the same Overlash Proposed row on the other pole"
);

S.resetState();
S.applyProjectProfile("INTEC");
S.upsertPole(S.createPole({ poleId: "P1", lowPower: "35'" }));
S.upsertPole(S.createPole({ poleId: "P2", lowPower: "35'" }));
S.upsertSpan(S.createSpan("MIXED-NEW-OVERLASH", "P1", "P2", "E", "", {
  type: "Other",
  rawType: "Other",
  lengthDisplay: "120'"
}));
S.upsertSpanSide(S.createSpanSide({ spanId: "MIXED-NEW-OVERLASH", poleId: "P1", proposedHOA: "22'" }));
S.getState().makeReadyReferences = [{
  poleId: "P1",
  attachmentType: "New",
  attachmentSizeRaw: "6.6M 72CT Fiber (S) + 72CT Fiber (E/W)",
  attachmentDirectionTokens: ["S", "E", "W"]
}];
assert.equal(
  C.isSpanEligibleForProposed(S.getSpan("MIXED-NEW-OVERLASH"), "P1"),
  true,
  "a fiber-only directional component must make an otherwise New reference eligible for Overlash Proposed"
);

S.resetState();
S.applyProjectProfile("INTEC");
S.upsertPole(S.createPole({ poleId: "P1", lowPower: "35'" }));
S.upsertPole(S.createPole({ poleId: "P2", lowPower: "35'" }));
S.upsertSpan(S.createSpan("FORE-NO-MS", "P1", "P2", "S", "", {
  type: "Fore Span",
  rawType: "Fore Span",
  lengthDisplay: "200'"
}));
S.upsertSpanSide(S.createSpanSide({ spanId: "FORE-NO-MS", poleId: "P1" }));
S.getState().makeReadyReferences = [{
  poleId: "P1",
  attachmentType: "New",
  attachmentSizeRaw: "6.6M 24CT Fiber (S)",
  attachmentDirectionTokens: ["S"]
}];
assert.ok(
  C.autoCalcProposedSpansForPole("P1").some(span => span.spanId === "FORE-NO-MS"),
  "a Fore Span with a Make Ready fiber reference must remain available even without an imported midspan"
);

S.resetState();
S.applyProjectProfile("INTEC");
S.upsertPole(S.createPole({ poleId: "P1", lowPower: "35'" }));
S.upsertPole(S.createPole({ poleId: "P2", lowPower: "35'" }));
S.upsertSpan(S.createSpan("RECIPROCAL-FORE", "P1", "P2", "E", "", {
  type: "Fore Span",
  rawType: "Fore Span",
  lengthDisplay: "73'8\""
}));
S.upsertSpan(S.createSpan("RECIPROCAL-BACK", "P2", "P1", "W", "", {
  type: "Back Span",
  rawType: "Back Span",
  lengthDisplay: "73'8\""
}));
S.upsertPole(S.createPole({ poleId: "P3", lowPower: "35'" }));
S.upsertSpan(S.createSpan("RECIPROCAL-NEXT", "P2", "P3", "E", "", {
  type: "Fore Span",
  rawType: "Fore Span",
  lengthDisplay: "80'"
}));
S.getState().makeReadyReferences = [{
  poleId: "P2",
  attachmentType: "New",
  attachmentSizeRaw: "6.6M 24CT Fiber (S) + 72CT Fiber (N)",
  attachmentDirectionTokens: ["S", "N"]
}];
assert.equal(
  C.isReciprocalBackSpan(S.getSpan("RECIPROCAL-BACK")),
  true,
  "a Back Span with a matching opposite Fore Span must be recognized as reciprocal"
);
assert.equal(
  C.isSpanEligibleForProposed(S.getSpan("RECIPROCAL-BACK"), "P2"),
  false,
  "a reciprocal Back Span must not become Proposed from a directional fiber reference"
);
assert.ok(
  !C.autoCalcProposedSpansForPole("P2").some(span => span.spanId === "RECIPROCAL-BACK"),
  "Auto Calculate must not return a reciprocal Back Span"
);

S.resetState();
S.applyProjectProfile("INTEC");
S.upsertPole(S.createPole({ poleId: "P1", lowPower: "35'" }));
S.upsertPole(S.createPole({ poleId: "P2", lowPower: "35'" }));
S.upsertSpan(S.createSpan("TERMINAL-BACK", "P2", "P1", "W", "", {
  type: "Back Span",
  rawType: "Back Span",
  lengthDisplay: "73'8\""
}));
S.upsertSpanComm(S.createSpanComm({
  spanId: "TERMINAL-BACK",
  poleId: "P2",
  owner: "COMMUNICATION > Fiber",
  existingHOA: "20'",
  midspan: "18'"
}));
assert.equal(
  C.isTerminalBackSpan(S.getSpan("TERMINAL-BACK"), "P2"),
  true,
  "the last pole Back Span must be recognized as terminal when no Fore Span leaves it"
);
assert.equal(
  C.isSpanEligibleForProposed(S.getSpan("TERMINAL-BACK"), "P2"),
  true,
  "the terminal Back Span must be eligible for the attachment arriving from the previous pole"
);
assert.ok(
  C.autoCalcProposedSpansForPole("P2").some(span => span.spanId === "TERMINAL-BACK"),
  "Auto Calculate must include the terminal Back Span"
);

S.resetState();
S.applyProjectProfile("INTEC");
S.upsertPole(S.createPole({ poleId: "P2-NO-MS", lowPower: "35'" }));
S.upsertPole(S.createPole({ poleId: "P3-NO-MS", lowPower: "35'" }));
S.upsertSpan(S.createSpan("TERMINAL-BACK-NO-MS", "P3-NO-MS", "P2-NO-MS", "W", "", {
  type: "Back Span",
  rawType: "Back Span",
  lengthDisplay: "135'3\""
}));
assert.ok(
  C.autoCalcProposedSpansForPole("P3-NO-MS").some(span => span.spanId === "TERMINAL-BACK-NO-MS"),
  "a terminal Back Span must remain Proposed-eligible even without an imported Midspan"
);

S.resetState();
S.applyProjectProfile("METRONET");
S.updateSetting("position", "OVERLASH");
S.upsertPole(S.createPole({ poleId: "OL-P1", lowPower: "35'", topComm: "25'", maxCommHeight: "30'" }));
S.upsertPole(S.createPole({ poleId: "OL-P2", lowPower: "35'" }));
S.upsertSpan(S.createSpan("OVERLASH-SPAN", "OL-P1", "OL-P2", "E", "", {
  type: "Fore Span",
  rawType: "Fore Span",
  lengthDisplay: "150'"
}));
S.upsertSpanComm(S.createSpanComm({
  spanId: "OVERLASH-SPAN",
  poleId: "OL-P1",
  owner: "COMMUNICATION > Existing Cable",
  existingHOA: "20'",
  midspan: "18'"
}));
const overlashSide = S.createSpanSide({
  spanId: "OVERLASH-SPAN",
  poleId: "OL-P1",
  proposedHOA: "20'"
});
S.upsertSpanSide(overlashSide);
const overlashSpan = S.getSpan("OVERLASH-SPAN");
assert.equal(
  C.calculateProposedMidspanBase(overlashSide, overlashSpan),
  18 * 12,
  "Overlash must reuse the matching existing cable midspan without adding comm spacing"
);
const defaultProposedOwner = S.getState().settings.proposedOwner;
S.updateSetting("proposedOwner", "Existing Cable");
assert.equal(
  C.evaluateSpanSideFlagging(overlashSide).status,
  "OK",
  "Overlash at the matching owner's existing cable HOA must not be flagged for Top Comm or same-HOA spacing"
);
S.updateSetting("proposedOwner", "Other Owner");
assert.equal(
  C.evaluateSpanSideFlagging(overlashSide).status,
  "PROBLEM",
  "Overlash at another owner's existing cable HOA must be flagged"
);
S.updateSetting("proposedOwner", defaultProposedOwner);
S.updateSetting("position", "TOP_COMM");
S.upsertSpan({ ...overlashSpan, midspanMaxCommHeight: "18'2\"" });
S.getState().makeReadyReferences.push({
  poleId: "OL-P1",
  attachmentType: "Overlash",
  attachmentDirectionTokens: ["E"]
});
const overlashComm = S.getSpanComm("OVERLASH-SPAN", "OL-P1", "COMMUNICATION > Existing Cable");
const overlashCommFlagging = C.evaluateCommFlagging(overlashComm, "18'");
assert.doesNotMatch(
  overlashCommFlagging.flaggingMessage,
  /No room for proposed above top comm\./,
  "an Overlash reference must not require space above Top Comm"
);
const mismatchedOverlash = { ...overlashSide, proposedHOA: "21'" };
assert.equal(
  C.evaluateSpanSideFlagging(mismatchedOverlash).status,
  "PROBLEM",
  "Overlash at a different HOA must require a matching existing communication"
);

seedSpan("OLSSON_OPPD", "OLSSON-RESAG", "100'", "22'");
const olssonResagComm = S.createSpanComm({
  spanId: "OLSSON-RESAG",
  poleId: "P1",
  owner: "Cox",
  midspan: "14'10\"",
  serviceDrop: true,
  resagServiceDrop: true
});
S.upsertSpanComm(olssonResagComm);
assert.equal(
  C.displayMidspanForComm(olssonResagComm),
  "15'6\"",
  "Olsson Re-sag must raise an opted-in Service Drop's effective midspan to 15 feet 6 inches"
);
assert.equal(
  S.getSpanComm("OLSSON-RESAG", "P1", "Cox").midspan,
  "14'10\"",
  "Olsson Re-sag must preserve the imported midspan baseline"
);

// A moved bolt that lands 2" from another bolt already at the same pole is
// flagged on its own measured row.
seedSpan("INTEC", "BOLT-SPACING", "100'", "22'");
S.upsertSpanComm(S.createSpanComm({ spanId: "BOLT-SPACING", poleId: "P1", owner: "Cablevision", existingHOA: "19'4\"", existingHOAChange: "18'10\"", wireId: "bolt-a" }));
S.upsertSpanComm(S.createSpanComm({ spanId: "BOLT-SPACING", poleId: "P1", owner: "Cablevision", existingHOA: "19'8\"", existingHOAChange: "19'2\"", wireId: "bolt-b" }));
C.recalculateAll();
const boltSpacingRow = Object.values(S.getState().spanComms).find(row => row.wireId === "bolt-b");
assert.match(boltSpacingRow.flaggingMessage, /Pole bolt-bolt: 2" against Existing HOA 19'4"/, "a moved bolt 2 inches from another existing bolt at the pole must flag as PROBLEM");
assert.equal(boltSpacingRow.flaggingStatus, "PROBLEM");

// The same pole on a row whose midspan comes from the other endpoint's
// measurement: the bolt check is reported there, and the midspan violation
// stays only on the measured row.
seedSpan("INTEC", "BOLT-RECIPROCAL", "100'", "22'");
S.upsertSpan({ ...S.getSpan("BOLT-RECIPROCAL"), environmentClearance: "15'6\"" });
S.upsertSpanComm(S.createSpanComm({ spanId: "BOLT-RECIPROCAL", poleId: "P1", owner: "Cablevision", existingHOA: "19'8\"", midspan: "14'", wireId: "measured" }));
S.upsertSpanComm(S.createSpanComm({ spanId: "BOLT-RECIPROCAL", poleId: "P2", owner: "Cablevision", existingHOA: "19'8\"", existingHOAChange: "19'2\"", wireId: "measured" }));
S.upsertSpan(S.createSpan("BOLT-OTHER", "P2", "P3", "E", "", { type: "Fore Span", rawType: "Fore Span", lengthDisplay: "100'" }));
S.upsertSpanComm(S.createSpanComm({ spanId: "BOLT-OTHER", poleId: "P2", owner: "Cablevision", existingHOA: "19'4\"", existingHOAChange: "18'10\"", wireId: "other-bolt" }));
C.recalculateAll();
const reciprocalRow = S.getSpanComm("BOLT-RECIPROCAL", "P2", "Cablevision", "measured");
const measuredRow = S.getSpanComm("BOLT-RECIPROCAL", "P1", "Cablevision", "measured");
if (process.env.SHOW) console.log(reciprocalRow, measuredRow);
assert.notEqual(reciprocalRow.calculatedMidspan, "", "the reciprocal row still shows its calculated midspan");
assert.match(reciprocalRow.flaggingMessage, /Pole bolt-bolt: 2" against Existing HOA 19'4"/, "a reciprocal row must report its own pole's bolt spacing");
assert.equal(reciprocalRow.flaggingStatus, "PROBLEM");
assert.match(measuredRow.flaggingMessage, /Environment:/, "the measured row keeps the midspan violation");
assert.doesNotMatch(reciprocalRow.flaggingMessage, /Environment:/, "the reciprocal row must not duplicate the midspan violation");

console.log("Proposed midspan fallback tests passed.");
