"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const window = {
  localStorage: { getItem: () => null, setItem: () => {} },
  Validations: { validateAll: () => {}, validatePole: () => {}, validateSpan: () => {} },
  AnchorRenderer: { create: () => ({ renderAnchorSection: () => "" }) }
};
const sandbox = { window, console, Date, Set, Map, Math, JSON, Object, Array, String, Number, Boolean, RegExp };
for (const file of [
  "domain/height-math.js", ...require("./project-files"), "projects/unitil/notes.js", "core/project-config.js",
  "domain/pole-resolution.js", "core/state-compat.js", "core/store-identity.js", "core/store-records.js", "core/store.js",
  "domain/comm-movements.js", "domain/midspan-engine.js", "domain/pole-inset-calculation.js",
  "domain/clearance/power-clearance.js", "domain/cable-matching.js", "domain/clearance-rules.js", "rules/mr-logic.js",
  "import/import-normalizers.js", "import/excel-import.js", "import/excel-review-wire-checks.js",
  "import/excel-final-checks.js", "import/excel-review.js", "ui/poles/action-renderer.js"
]) {
  const filename = path.join(__dirname, "..", "js", file);
  vm.runInNewContext(fs.readFileSync(filename, "utf8"), sandbox, { filename });
}

const { AppStore: S, Calculations: C, ProjectProfiles: P, UnitilNotes: N } = window;
const mr = poleId => S.getState().mr.find(item => item.poleId === poleId)?.text || "";
const lines = poleId => mr(poleId).split("\n").filter(Boolean);

function reset(profile = "UNITIL") {
  S.resetState();
  S.applyProjectProfile(profile);
}

function addPole(poleId, values = {}) {
  S.upsertPole(S.createPole({
    poleId, ...values, metadata: { lowPowerBaseline: values.lowPower || "", ...(values.metadata || {}) }
  }));
}

// Profile
const settings = P.applyProfileSettings({}, "UNITIL");
assert.equal(settings.position, "LOW_COMM");
assert.equal(settings.proposedOwner, "i3 Broadband");
assert.equal(settings.mrCase, "UPPER");
assert.equal(settings.boltClearance, "4\"");
assert.equal(settings.primaryPowerCommsClearance, "43\"");
assert.equal(settings.environmentClearances.RAILROAD, "23'6\"");
assert.equal(P.applyProfileSettings(settings, "INTEC").streetlightGroundedBracketCommClearance, "12\"", "leaving Unitil restores INTEC");

// Detection: Unitil is recognised without changing any other project
assert.equal(P.detectProfile({ fileName: "job.xlsx", poleReferences: ["UTILITY > Unitil"] }), "UNITIL");
assert.equal(P.detectProfile({ fileName: "job.xlsx", owners: ["UTILITY > Unitil"] }), "UNITIL");
assert.equal(P.detectProfile({ fileName: "job.xlsx", owners: ["UTILITY > APS"], poleReferences: ["P1", "UTILITY > APS"] }), "INTEC");
assert.equal(P.detectProfile({ owners: ["UTILITY > OPPD"], poleReferences: ["22 / Unitil"] }), "OLSSON_OPPD");
assert.equal(P.detectProfile({ owners: ["UTILITY > MidAm"], poleReferences: ["22 / Unitil"] }), "METRONET");

// Equipment clearances
reset();
const ceiling = row => C.getPowerEquipmentCeiling(row);
assert.equal(ceiling({ category: "TRANSFORMER", attachmentHeight: "30'", bottomHeight: "27'", dripLoopHeight: "28'" }), "24'6\"", "canister bottom: 30 inches");
assert.equal(ceiling({ category: "TRANSFORMER", attachmentHeight: "30'", bottomHeight: "27'", dripLoopHeight: "26'" }), "22'8\"", "drip loop: 40 inches");
assert.equal(ceiling({ category: "STREETLIGHT", attachmentHeight: "25'" }), "21'8\"", "ungrounded bracket: 40 inches");
assert.equal(ceiling({ category: "STREETLIGHT", attachmentHeight: "25'", actionActive: true }), "24'8\"", "grounded bracket: 4 inches");
assert.equal(ceiling({ category: "STREETLIGHT", attachmentHeight: "25'", dripLoopHeight: "24'", actionActive: true }), "23'", "drip loop: 12 inches");
assert.equal(ceiling({ category: "RISER", attachmentHeight: "24'", actionActive: true, actionHeight: "27'" }), "20'8\"", "a Power Riser is never raised");
reset("INTEC");
assert.equal(ceiling({ category: "TRANSFORMER", attachmentHeight: "30'", bottomHeight: "27'", dripLoopHeight: "28'" }), "23'8\"", "INTEC transformer rule is unchanged");
assert.equal(ceiling({ category: "STREETLIGHT", attachmentHeight: "25'", dripLoopHeight: "24'", actionActive: true }), "20'8\"", "INTEC drip loop rule is unchanged");
assert.equal(ceiling({ category: "RISER", attachmentHeight: "24'", actionActive: true, actionHeight: "27'" }), "23'8\"", "INTEC can still raise a riser");

// Low Comm Proposed on a Fore Span without a midspan
function buildSpan(profile = "UNITIL") {
  reset(profile);
  addPole("16 NT", { lowPower: "27'" });
  addPole("17 2105 STEEL", { lowPower: "27'" });
  S.upsertSpan({ spanId: "S1", fromPole: "16 NT", toPole: "17 2105 STEEL", type: "Fore Span", direction: "E" });
  S.upsertSpanComm({ spanId: "S1", poleId: "16 NT", owner: "CATV", ownerImported: "COMMUNICATION > CATV", wireId: "W1", existingHOA: "22'" });
  S.upsertSpanComm({ spanId: "S1", poleId: "16 NT", owner: "Telco", ownerImported: "COMMUNICATION > Telco", wireId: "W2", existingHOA: "21'" });
  S.upsertSpanSide({ spanId: "S1", poleId: "16 NT", proposedHOA: "20'" });
  C.recalculateAll();
}
buildSpan();
let side = S.getSpanSide("S1", "16 NT");
assert.equal(S.getPole("16 NT").maxCommHeight, "23'8\"");
assert.equal(C.evaluateSpanSideFlagging(side).status, "OK", "a Proposed 12 inches below the low comm passes");
assert.ok(!["PROBLEM", "PENDING"].includes(side.clearanceMSStatus), "a missing midspan is not a clearance problem");
assert.equal(side.msProposed || "", "", "a missing midspan is not estimated");
assert.equal(mr("16 NT"), "", "the Proposed attachment adds no Make Ready note");
S.updateSpanSideField?.("S1", "16 NT", "proposedHOA", "22'6\"");
S.upsertSpanSide({ ...S.getSpanSide("S1", "16 NT"), proposedHOA: "22'6\"" });
assert.match(C.evaluateSpanSideFlagging(S.getSpanSide("S1", "16 NT")).message, /above low comm/);

// Make Ready wording
buildSpan();
S.upsertSpanComm({ ...S.getSpanCommsForPole("16 NT").find(row => row.wireId === "W1"), existingHOAChange: "23'" });
S.upsertSpanComm({ ...S.getSpanCommsForPole("16 NT").find(row => row.wireId === "W2"), existingHOAChange: "20'6\"", downGuy: true, transferToNewPole: true });
S.upsertSpanComm({ spanId: "S1", poleId: "16 NT", owner: "Drop", ownerImported: "COMMUNICATION > CATV", wireId: "W3", existingHOA: "19'", existingHOAChange: "18'", serviceDrop: true });
S.upsertSpanSide({ ...S.getSpanSide("S1", "16 NT"), isSlack: true });
S.upsertPole({
  ...S.getPole("16 NT"),
  ancActive: true, ancDistance: "15'", ancDistanceManual: true, ancDirection: "E", ancDirectionManual: true, dgHoa: "20'",
  ohgActive: true, ohgDirection: "N", ohgHoa: "20'",
  riserActive: true, ugRiserDirection: "NE",
  secondaryDripLoopActive: true, secondaryDripLoopHoa: "25'",
  poleInsetActive: true,
  metadata: {
    ...S.getPole("16 NT").metadata,
    anchors: [{ owner: "UTILITY > Unitil", groundlineViolation: "Yes", guys: [] }],
    powerEquipment: [
      { category: "STREETLIGHT", attachmentHeight: "26'", actionActive: true, raiseActive: true, raiseHeight: "26'6\"" },
      { category: "TRANSFORMER", attachmentHeight: "32'", dripLoopHeight: "27'", actionActive: true, actionHeight: "28'" },
      { category: "RISER", attachmentHeight: "28'", actionActive: true, actionHeight: "30'", secureActive: true }
    ]
  }
});
[
  ["lowerCommDrops", {}],
  ["commDownGuy", { hoa: "19'6\"" }],
  ["powerAnchor", { distance: "20'", direction: "E", hoa: "30'", reason: "slack guy." }],
  ["lowPowerMidspan", { source: "FIELDED" }],
  ["poleFailing", { reason: "load" }],
  ["midspanGround", { direction: "N" }]
].forEach(([note, values]) => {
  N.update("16 NT", note, "active", true);
  Object.entries(values).forEach(([field, value]) => N.update("16 NT", note, field, value));
});
C.recalculateAll();
assert.deepEqual(lines("16 NT").sort(), [
  "AT HOA 21' LOWER TELCO TO HOA 20'6\" WITH DG.",
  "AT HOA 22' RAISE CATV TO HOA 23'.",
  "GROUND STREETLIGHT.",
  "LOW POWER MIDSPAN FIELDED VALUE INCONSISTENT - VIOLATION LEFT AS IS.",
  "LOWER COMM DROPS.",
  "PL NEW 3/8 HS DG AT HOA 19'6\".",
  "PL NEW ANC 15' E AND PL NEW DG AT HOA 20'.",
  "PL NEW OHG N AT HOA 20' AND PL DG ON N POLE.",
  "PL NEW POWER ANC 20' E WITH NEW 7/16\" UG DG AT HOA 30' DUE TO SLACK GUY.",
  "PL NEW RISER NE AT HOA 19'.",
  "PROPOSED SLACK SPAN E.",
  "RAISE STREETLIGHT AT HOA 26' TO 26'6\".",
  "RELOCATE COMM DROP AT HOA 19' TO HOA 18'.",
  "SECURE RISER DRIP LOOP TO HOA 27'4\".",
  "SECURE SECONDARY DRIP LOOP TO HOA 25'.",
  "SECURE TRANSFORMER DRIP LOOP TO HOA 28'."
].sort());
assert.equal(N.reviewText(S.getPole("16 NT")), "POLE FAILING (LOAD) - USS REVIEW\nMIDSPAN N NEEDS REVIEW FOR GROUND VIOLATION.");

// The same notes never reach another project
S.applyProjectProfile("INTEC");
C.recalculateAll();
assert.doesNotMatch(mr("16 NT"), /lower comm drops|power anc|3\/8 hs|value inconsistent/i);
assert.match(mr("16 NT"), /APS replacing the anchor/);
S.applyProjectProfile("UNITIL");

// Incomplete notes stay out of the text; PCO keeps only its own lines
N.update("16 NT", "powerAnchor", "reason", "");
C.recalculateAll();
assert.doesNotMatch(mr("16 NT"), /POWER ANC/);
S.upsertPole(S.createPole({ ...S.getPole("16 NT"), pcoActive: true, poleResolution: "PCO" }));
C.recalculateAll();
assert.equal(mr("16 NT"), "REPLACE POLE TO 45FT CLASS 3 DUE TO (FAILING CLEARANCES ON POLE / FAILING MIDSPAN (N/E/S/W) / FAILING EXISTING LOAD CAPACITY).");

// Slack directions
buildSpan();
addPole("18 NT", { lowPower: "27'" });
S.upsertSpan({ spanId: "S2", fromPole: "16 NT", toPole: "18 NT", type: "Fore Span", direction: "N" });
S.upsertSpanSide({ spanId: "S2", poleId: "16 NT", proposedHOA: "20'", isSlack: true });
S.upsertSpanSide({ ...S.getSpanSide("S1", "16 NT"), isSlack: true });
C.recalculateAll();
assert.match(mr("16 NT"), /^PROPOSED SLACK SPAN (E\/N|N\/E)\.$/);

// Pole Actions
const actions = window.PoleActionRenderer.create({
  escapeHtml: value => String(value ?? "").replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;"),
  poleResolutionOf: pole => S.getPoleResolution(pole), S
});
let html = actions.renderPoleActions("16 NT");
for (const name of ["pco", "riser", "anc", "ohg", "secondary-drip-loop"]) assert.match(html, new RegExp(`data-toggle-${name} `), name);
for (const name of ["ug", "pole-inset", "red-tag", "less-than-12-comm"]) assert.doesNotMatch(html, new RegExp(`data-toggle-${name} `), name);
assert.match(html, /data-scope="unitilNote"/);
S.applyProjectProfile("INTEC");
html = actions.renderPoleActions("16 NT");
assert.match(html, /data-toggle-ug /);
assert.doesNotMatch(html, /unitilNote/);

// Import: repeated tags stay separate and Ids keep their width
function workbook(owner) {
  return {
    SheetNames: ["Collection", "Span", "Anchor"],
    Sheets: {
      Collection: [["collectionId", "ID"], ["aaaa1111", "NT"], ["bbbb2222", "NT"], ["cccc3333", 35], ["dddd4444", "09 2105 STEEL"]],
      Span: [
        ["collectionId", "ID", "Span Id", "Type", "Linked Collection.ID", "Linked Collection.Title"],
        ["aaaa1111", "NT", "S1", "Fore Span", "bbbb2222", "NT"],
        ["bbbb2222", "NT", "S2", "Fore Span", "cccc3333", 35]
      ],
      Anchor: [["collectionId", "ID", "Anchor Id", "Owner"], ["bbbb2222", "NT", "A1", owner]]
    }
  };
}
let state = window.ExcelImport.importOriginalWorkbook(workbook("UTILITY > Unitil"), "job.xlsx");
assert.equal(state.settings.projectProfile, "UNITIL");
assert.deepEqual(Object.keys(state.poles).sort(), ["09 2105 STEEL", "35", "NT [1111]", "NT [2222]"]);
assert.deepEqual([state.spans.S1.fromPole, state.spans.S1.toPole], ["NT [1111]", "NT [2222]"]);
assert.deepEqual([state.spans.S2.fromPole, state.spans.S2.toPole], ["NT [2222]", "35"]);
assert.equal(state.poles["NT [2222]"].metadata.anchors.length, 1, "anchors follow their Collection");
state = window.ExcelImport.importOriginalWorkbook(workbook("UTILITY > APS"), "job.xlsx");
assert.equal(state.settings.projectProfile, "INTEC");
assert.ok(state.poles["035"] && state.poles.NT, "other projects keep their identifier rules");

console.log("Unitil project tests passed");
