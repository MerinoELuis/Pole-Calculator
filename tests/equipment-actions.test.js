"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const window = {
  localStorage: { getItem: () => null, setItem: () => {} },
  Validations: { validateAll: () => {}, validatePole: () => {}, validateSpan: () => {} }
};
const sandbox = { window, console, Date, Set, Map, Math, JSON, Object, Array, String, Number, Boolean, RegExp };

for (const file of ["domain/height-math.js", ...require("./project-files"), "core/project-config.js", "domain/pole-resolution.js", "core/state-compat.js", "core/store-identity.js", "core/store-records.js", "core/store.js", "rules/mr-logic.js", "domain/comm-movements.js", "domain/midspan-engine.js", "domain/pole-inset-calculation.js", "domain/clearance/power-clearance.js", "domain/cable-matching.js", "domain/clearance-rules.js"]) {
  const modulePath = path.join(__dirname, "..", "js", file);
  vm.runInNewContext(fs.readFileSync(modulePath, "utf8"), sandbox, { filename: modulePath });
}

const S = window.AppStore;
const C = window.Calculations;

function mrText(poleId) {
  return S.getState().mr.find(item => item.poleId === poleId)?.text || "";
}

S.resetState();
S.applyProjectProfile("METRONET");
S.upsertPole(S.createPole({
  poleId: "TRANSFORMER",
  lowPower: "24'",
  metadata: {
    lowPowerBaseline: "24'",
    powerEquipment: [{
      category: "TRANSFORMER",
      attachmentHeight: "30'",
      dripLoopHeight: "24'",
      actionActive: true,
      actionHeight: "25'6\""
    }]
  }
}));
S.updatePowerEquipmentField("TRANSFORMER", 0, "owner", "UTILITY > OPPD");
S.updatePowerEquipmentField("TRANSFORMER", 0, "attachmentHeight", "31'");
assert.equal(S.getPole("TRANSFORMER").metadata.powerEquipment[0].owner, "UTILITY > OPPD", "equipment owner must be editable");
assert.equal(S.getPole("TRANSFORMER").metadata.powerEquipment[0].attachmentHeight, "31'", "equipment attachment height must be editable");
C.recalculateAll();
assert.equal(S.getPole("TRANSFORMER").lowPower, "25'6\"", "redressing the limiting drip loop must update Low Power");
assert.match(mrText("TRANSFORMER"), /POWER REDRESS TRANSFORMER DRIP LOOP TO HOA 25'6"\./);

S.updatePowerEquipmentField("TRANSFORMER", 0, "actionActive", false);
C.recalculateAll();
assert.equal(S.getPole("TRANSFORMER").lowPower, "24'", "disabling redress must restore imported Low Power");
assert.equal(mrText("TRANSFORMER"), "", "disabled equipment work must leave no MR instruction");

S.upsertPole(S.createPole({
  poleId: "RISER",
  lowPower: "23'6\"",
  metadata: {
    lowPowerBaseline: "23'6\"",
    powerEquipment: [{
      category: "RISER",
      attachmentHeight: "23'6\"",
      actionActive: true,
      actionHeight: "26'6\""
    }]
  }
}));
C.recalculateAll();
assert.equal(S.getPole("RISER").lowPower, "25'10\"", "raising a limiting Power Riser must update Low Power eight inches below the new HOA");
assert.match(mrText("RISER"), /AT HOA 23'6" RAISE POWER RISER TO HOA 26'6" DUE TO CLEARANCES\./);

S.updatePowerEquipmentField("RISER", 0, "actionHeight", "23'");
C.recalculateAll();
assert.equal(S.getPole("RISER").lowPower, "23'6\"", "a Riser target that does not raise the attachment must be ignored");
assert.equal(mrText("RISER"), "", "an invalid Riser raise must not generate MR");

S.updatePowerEquipmentField("RISER", 0, "secureActive", true);
S.updatePowerEquipmentField("RISER", 0, "actionActive", false);
S.updatePowerEquipmentField("RISER", 0, "actionHeight", "");
C.recalculateAll();
assert.match(
  mrText("RISER"),
  /^secure riser drip loop to HOA 22'10\"\.$/i,
  "Riser Secure must work independently and place the drip loop 8 inches below the existing riser"
);

S.upsertPole(S.createPole({
  poleId: "STREETLIGHT",
  lowPower: "25'",
  metadata: {
    powerEquipment: [{
      category: "STREETLIGHT",
      attachmentHeight: "26'",
      bottomHeight: "21'",
      dripLoopHeight: "21'",
      actionActive: false,
      actionHeight: "",
      raiseActive: false,
      raiseHeight: ""
    }]
  }
}));
C.recalculateAll();
assert.equal(S.getPole("STREETLIGHT").metadata.powerEquipment[0].actionActive, true, "MidAm must automatically ground every Streetlight");
assert.equal(S.getPole("STREETLIGHT").metadata.lowPowerBaseline, "25'", "old Save files must gain a Low Power baseline without losing mandatory Ground");
assert.equal(S.getPole("STREETLIGHT").lowPower, "25'", "grounding has no vertical target and must not invent a Low Power height");
assert.equal(S.getPole("STREETLIGHT").maxCommHeight, "21'8\"", "MidAm pole clearance must ignore invalid Bottom/Drip Loop fields and retain the lower Low Power ceiling");
assert.equal(C.getPowerEquipmentCeiling(S.getPole("STREETLIGHT").metadata.powerEquipment[0]), "24'4\"", "MidAm streetlight equipment ceiling must use Attachment Height only");
assert.match(mrText("STREETLIGHT"), /MNT GROUND STREETLIGHT/);
S.updatePowerEquipmentField("STREETLIGHT", 0, "raiseActive", true);
C.recalculateAll();
assert.equal(S.getPole("STREETLIGHT").metadata.powerEquipment[0].raiseHeight, "27'", "activating MidAm Streetlight Raise must choose one foot above Attachment Height");
assert.equal(C.getPowerEquipmentCeiling(S.getPole("STREETLIGHT").metadata.powerEquipment[0]), "25'4\"", "MidAm Streetlight Raise must move the Attachment Height ceiling");
assert.match(mrText("STREETLIGHT"), /AT HOA 26' RAISE STREETLIGHT TO HOA 27' DUE TO CLEARANCE VIOLATIONS\./);

S.resetState();
S.applyProjectProfile("COMED");
S.upsertPole(S.createPole({
  poleId: "COMED-STREETLIGHT",
  lowPower: "25'",
  metadata: {
    powerEquipment: [{
      category: "STREETLIGHT",
      attachmentHeight: "26'",
      bottomHeight: "21'",
      dripLoopHeight: "21'",
      actionActive: false,
      groundingRequired: false
    }]
  }
}));
C.recalculateAll();
assert.equal(S.getPole("COMED-STREETLIGHT").metadata.powerEquipment[0].actionActive, false, "ComEd Ground must remain off until manually activated");
assert.doesNotMatch(mrText("COMED-STREETLIGHT"), /GROUND STREETLIGHT/);
S.updatePowerEquipmentField("COMED-STREETLIGHT", 0, "actionActive", true);
C.recalculateAll();
assert.match(mrText("COMED-STREETLIGHT"), /MNT GROUND STREETLIGHT/);

S.resetState();
S.applyProjectProfile("INTEC");
S.upsertPole(S.createPole({
  poleId: "INTEC-EQUIPMENT",
  lowPower: "23'",
  metadata: {
    lowPowerBaseline: "23'",
    powerEquipment: [
      { category: "TRANSFORMER", dripLoopHeight: "23'", actionActive: true, actionHeight: "25'8\"" },
      { category: "STREETLIGHT", attachmentHeight: "24'", actionActive: true, actionHeight: "", raiseActive: true, raiseHeight: "25'" },
      { category: "RISER", attachmentHeight: "27'", actionActive: true, actionHeight: "28'2\"", secureActive: true }
    ]
  }
}));
C.recalculateAll();
const intecEquipmentMR = mrText("INTEC-EQUIPMENT");
assert.match(intecEquipmentMR, /Secure transformer drip loop to HOA 25'8"\./);
assert.match(intecEquipmentMR, /Install flex conduit to STLT circuit\. bond STLT housing to pole GRND\/NEUT\./);
assert.match(intecEquipmentMR, /Raise streetlight from HOA 24' to 25'\./);
assert.match(intecEquipmentMR, /Raise APS riser from HOA 27' to HOA 28'2"\./);
assert.match(intecEquipmentMR, /Secure riser drip loop to HOA 27'6"\./);
assert.equal(
  C.getPowerEquipmentCeiling({ category: "STREETLIGHT", attachmentHeight: "24'2\"", actionActive: true }),
  "23'2\"",
  "an INTEC grounded Streetlight bracket must keep 12 inches to comm"
);
assert.equal(
  C.getPowerEquipmentCeiling({ category: "STREETLIGHT", attachmentHeight: "24'2\"", actionActive: false }),
  "20'10\"",
  "an INTEC ungrounded Streetlight bracket must keep 40 inches to comm"
);
S.updateSetting("streetlightBracketCommClearance", "42\"");
S.updateSetting("streetlightGroundedBracketCommClearance", "14\"");
assert.equal(
  C.getPowerEquipmentCeiling({ category: "STREETLIGHT", attachmentHeight: "24'2\"", actionActive: false }),
  "20'8\"",
  "INTEC ungrounded bracket clearance must use its editable value"
);
assert.equal(
  C.getPowerEquipmentCeiling({ category: "STREETLIGHT", attachmentHeight: "24'2\"", actionActive: true }),
  "23'",
  "INTEC grounded bracket clearance must use its separate editable value"
);
S.updateSetting("streetlightBracketCommClearance", "40\"");
S.updateSetting("streetlightGroundedBracketCommClearance", "12\"");
assert.equal(
  C.getPowerEquipmentCeiling({ category: "STREETLIGHT", attachmentHeight: "24'2\"", dripLoopHeight: "22'", actionActive: true }),
  "18'8\"",
  "an INTEC Streetlight drip loop must still keep 40 inches after the bracket is grounded"
);
assert.equal(
  C.getPowerEquipmentCeiling({ category: "STREETLIGHT", attachmentHeight: "24'", actionActive: true, raiseActive: true, raiseHeight: "25'" }),
  "24'",
  "a valid INTEC Streetlight Raise must move the bracket ceiling by the same amount"
);
assert.equal(
  C.getPowerEquipmentCeiling({ category: "STREETLIGHT", attachmentHeight: "24'", actionActive: true, raiseActive: true, raiseHeight: "25'1\"" }),
  "23'",
  "an INTEC Streetlight Raise above the one-foot limit must not affect calculations"
);
assert.equal(
  C.getPowerEquipmentCeiling({ category: "TRANSFORMER", attachmentHeight: "28'", bottomHeight: "25'" }),
  "21'8\"",
  "an INTEC Transformer must keep 40 inches below its Bottom Height"
);

S.resetState();
S.applyProjectProfile("OLSSON_OPPD");
S.upsertPole(S.createPole({
  poleId: "OPPD-STREETLIGHT",
  metadata: {
    powerEquipment: [{ category: "STREETLIGHT", owner: "UTILITY > OPPD", actionActive: true }]
  }
}));
C.recalculateAll();
const oppdStreetlightMR = mrText("OPPD-STREETLIGHT");
assert.match(oppdStreetlightMR, /OPPD GROUND STREETLIGHT/,
  "Olsson OPPD Streetlight Ground must use its dedicated MR wording");
assert.doesNotMatch(oppdStreetlightMR, /Install flex conduit to STLT circuit/,
  "Olsson OPPD grounding must not use the INTEC streetlight instruction");

console.log("Power Equipment action tests passed.");
