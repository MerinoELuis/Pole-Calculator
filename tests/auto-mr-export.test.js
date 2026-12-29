"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const window = {};
for (const relativePath of ["js/domain/height-math.js", "js/ui/fiber-tab-renderer.js", "js/export/auto-mr-export.js"]) {
  const filename = path.join(__dirname, "..", relativePath);
  vm.runInNewContext(fs.readFileSync(filename, "utf8"), { window, console }, { filename });
}

const state = {
  jobName: "Wecom-Test Fiber Job",
  settings: {
    projectProfile: "INTEC",
    proposedOwner: "Wecom",
    attachmentMessengerSize: "0.25",
    fiberSizes: { "24CT Fiber": "0.44", "48CT Fiber": "0.46" },
    fiberPlanDefaults: { messengerDiameters: { "6.6M": "0.25" } }
  },
  poles: {
    P1: { metadata: { fiberAssignment: { messengerSize: "6.6M" } } },
    P2: { metadata: { fiberAssignment: { messengerSize: "6.6M" } } },
    P3: { metadata: { fiberAssignment: { messengerSize: "6.6M" } } },
    P4: { pcoActive: true, metadata: { fiberAssignment: { messengerSize: "6.6M" } } },
    P5: {},
    P6: { ugActive: true },
    P7: {},
    "P8-78001 STEEL": {},
    "Unknown-S1": { isGenerated: true }
  },
  poleClassChecks: [{ poleId: "P1" }, { poleId: "P2" }, { poleId: "P3" }, { poleId: "P4" }],
  excelReviewSource: { collection: { rows: [
    { Id: "P5" }, { Id: "P3" }, { Id: "P1" }, { Id: "P4" }, { Id: "P2" }, { Id: "P6" }, { Id: "P8-78001" }, { Id: "Unknown-S1" }
  ] } },
  mr: [
    { poleId: "P1", text: "Attach Wecom at HOA 20'4\".\nProposed slack span E." },
    { poleId: "P2", text: "Transfer existing comm to new HOA." },
    { poleId: "P4", text: "Replace pole due to PCO." },
    { poleId: "P5", text: "Pl new ANC 15' W and DG.\n" },
    { poleId: "P6", text: "Replace pole due to UG." },
    { poleId: "P8-78001 STEEL", text: "Preserve alias-linked pole MR." },
    { poleId: "P7", text: "Outside Collection; do not export." },
    { poleId: "Unknown-S1", text: "Generated endpoint; do not export." }
  ],
  spans: {
    p1p2: { spanId: "p1p2", fromPole: "P1", toPole: "P2", type: "Fore Span", bearingDegrees: 90 },
    p2p3: { spanId: "p2p3", fromPole: "P2", toPole: "P3", type: "Other", bearingDegrees: 0 },
    p3p4: { spanId: "p3p4", fromPole: "P3", toPole: "P4", type: "Fore Span", bearingDegrees: 90 }
  },
  makeReadyReferences: [],
  fiberAssignments: [
    { id: "p1-24", manual: true, poleId: "P1", spanId: "p1p2", fiberType: "24CT Fiber", installType: "NEW" },
    { id: "p2-24", manual: true, poleId: "P2", spanId: "p1p2", fiberType: "24CT Fiber", installType: "NEW" },
    { id: "p2-48", manual: true, poleId: "P2", spanId: "p2p3", fiberType: "48CT Fiber", installType: "OVERLASH" },
    { id: "p3-48", manual: true, poleId: "P3", spanId: "p2p3", fiberType: "48CT Fiber", installType: "OVERLASH" },
    { id: "p3-external", manual: true, poleId: "P3", externalTo: "PXX", direction: "W", fiberType: "24CT Fiber", installType: "NEW" },
    { id: "pco", manual: true, poleId: "P4", spanId: "p3p4", fiberType: "24CT Fiber", installType: "NEW" },
    { id: "ug", manual: true, poleId: "P6", externalTo: "PXX", direction: "E", fiberType: "24CT Fiber", installType: "NEW" }
  ]
};

const result = window.AutoMRExport.inspect(state);
assert.equal(result.canExport, true, result.reason);
assert.equal(result.payload.format, "AutoMR");
assert.equal(result.payload.version, 3);
assert.equal(result.payload.project, "INTEC");
assert.deepEqual(Array.from(result.payload.poles, pole => pole.id), ["P1", "P2", "P3", "P4"],
  "a PCO pole keeps its fiber in the MR export; a full UG pole has none");
assert.deepEqual(JSON.parse(JSON.stringify(result.payload.makeReady)), [
  { id: "P1", text: "Attach Wecom at HOA 20'4\".\nProposed slack span E." },
  { id: "P2", text: "Transfer existing comm to new HOA." },
  { id: "P3", text: "" },
  { id: "P4", text: "Replace pole due to PCO." },
  { id: "P5", text: "Pl new ANC 15' W and DG.\n" },
  { id: "P6", text: "Replace pole due to UG." },
  { id: "P8-78001 STEEL", text: "Preserve alias-linked pole MR." }
], "generated Make Ready text is included for every real Collection pole in numeric order, even without fiber or when UG/PCO");
const pcoJob = { ...state, spanSides: {
  retained: { spanId: "p3p4", poleId: "P4", proposedHOA: "20'", finalMidspan: "17'" }
} };
const pcoResult = window.AutoMRExport.inspect(pcoJob);
const pco = pcoResult.payload.poles.find(pole => pole.id === "P4");
assert.ok(pco.assignments.length);
assert.ok(!("hoa" in pco) && !("midspan" in pco));
assert.equal(pcoResult.readiness.ready, 3);
assert.equal(pcoResult.readiness.total, 7);
assert.equal(pcoResult.readiness.incomplete.find(row => row.id === "P3").missing[0], "Make Ready Notes");
assert.ok(!("readiness" in pcoResult.payload));

const pole1 = result.payload.poles.find(pole => pole.id === "P1");
assert.equal(pole1.installType, "NEW");
assert.equal(pole1.messengerSize, "6.6M");
assert.equal(pole1.attachmentSize, "6.6M 24CT Fiber (E)");
assert.deepEqual(JSON.parse(JSON.stringify(pole1.assignments[0])), {
  to: "P2", direction: "E", kind: "F", fiber: 24
});
const pole2 = result.payload.poles.find(pole => pole.id === "P2");
assert.equal(pole2.installType, "OVERLASH", "Overlash takes precedence once per pole when routes mix New and Overlash");
assert.equal(pole2.assignments.some(assignment => assignment.to === "P3" && assignment.fiber === 48), true);
const external = result.payload.poles.find(pole => pole.id === "P3").assignments.find(assignment => assignment.external);
assert.deepEqual(JSON.parse(JSON.stringify(external)), {
  to: "PXX", direction: "W", kind: "O", fiber: 24, external: true
});
assert.equal(result.payload.sizes.messenger["6.6M"], 0.25);
assert.equal(result.payload.sizes.fiber["24CT Fiber"], 0.44);
assert.equal(result.payload.sizes.fiber["48CT Fiber"], 0.46);
assert.match(result.payload.poles.find(pole => pole.id === "P3").attachmentSize, /24CT Fiber \(W\)/);
assert.equal(window.AutoMRExport.attachmentSizeForPole({}, "P3", "6.6M", [
  { poleId: "P3", fiberType: "144CT Fiber", spanDirection: "W" },
  { poleId: "P3", fiberType: "24CT Fiber", spanDirection: "E" }
]), "6.6M 144CT Fiber (W) / 6.6M 24CT Fiber (E)");
assert.equal(window.AutoMRExport.attachmentSizeForPole({}, "P3", "6.6M", [
  { poleId: "P3", fiberType: "MST", mstPorts: "8", spanDirection: "W" },
  { poleId: "P3", fiberType: "MST", mstPorts: "16", spanDirection: "E" }
]), "6.6M MST (W/E)",
"the MR attachment text names MST without its port count");
assert.equal(pole2.attachmentSize, "6.6M 24CT Fiber (W) / 48CT Fiber (N)",
  "on a mixed pole only the New fiber carries the messenger");
assert.equal(window.AutoMRExport.attachmentSizeForPole({}, "P3", "6.6M", [
  { poleId: "P3", fiberType: "24CT Fiber", spanDirection: "W", installType: "NEW" },
  { poleId: "P3", fiberType: "24CT Fiber", spanDirection: "E", installType: "OVERLASH" }
]), "6.6M 24CT Fiber (W) / 24CT Fiber (E)", "the same fiber splits when one route is New and the other Overlash");
assert.equal("hoa" in result.payload.poles[0], false,
  "a pole without a Proposed omits hoa instead of exporting a blank height");
const localOrder = {
  spans: {
    incoming: { fromPole: "P1", toPole: "P2", type: "Fore Span", spanIndex: 2 },
    outgoing: { fromPole: "P2", toPole: "P3", type: "Fore Span", spanIndex: 3 },
    branch: { fromPole: "P2", toPole: "P4", type: "Other", spanIndex: 1 }
  }
};
const routes = [
  { poleId: "P2", spanId: "branch", direction: "N", fiberType: "48CT Fiber", installType: "OVERLASH" },
  { poleId: "P2", spanId: "incoming", direction: "E", fiberType: "48CT Fiber", installType: "OVERLASH" },
  { poleId: "P2", spanId: "outgoing", direction: "W", fiberType: "24CT Fiber", installType: "OVERLASH" }
];
assert.equal(window.AutoMRExport.attachmentSizeForPole(localOrder, "P2", "", routes),
  "24CT Fiber (W) / 48CT Fiber (E/N)", "Order components and grouped directions from the current pole");
const proposedState = {
  ...state,
  spans: {
    p1p2: { spanId: "p1p2", fromPole: "P1", toPole: "P2", type: "Fore Span", bearingDegrees: 90, spanIndex: 2 },
    p2p1: { spanId: "p2p1", fromPole: "P2", toPole: "P1", type: "Back Span", bearingDegrees: 270, spanIndex: 1 },
    p2p3: { spanId: "p2p3", fromPole: "P2", toPole: "P3", type: "Fore Span", bearingDegrees: 0, spanIndex: 2 }
  }
};
const proposedFor = (poleId, spanSides, spans = proposedState.spans) => JSON.parse(JSON.stringify(
  window.AutoMRExport.proposedForPole({ ...proposedState, spans, spanSides }, poleId)));
const backSide = { spanId: "p2p1", poleId: "P2", proposedHOA: "19'", finalMidspan: "16'" };
const foreSide = { spanId: "p2p3", poleId: "P2", proposedHOA: "20'4\"", msProposed: "17'", finalMidspan: "17'2\"" };
assert.equal(window.AutoMRExport.proposedForPole({ ...proposedState, spanSides: { a: backSide, b: foreSide } },
  "P2", "OVERLASH", { review: true, reviewHoa: 228 }).midspan, 192);
assert.deepEqual(proposedFor("P2", { a: backSide, b: foreSide }), { hoa: 244, midspan: 206 },
  "the Fore Span supplies the height and the adjusted final Midspan, in inches");
assert.deepEqual(proposedFor("P2", { a: backSide, b: { ...foreSide, msProposed: "", finalMidspan: "" } }), { hoa: 244, midspan: 192 },
  "without a Fore Span Midspan the other span's Midspan is used");
assert.deepEqual(proposedFor("P2", { a: { ...backSide, proposedHOA: "" }, b: { ...foreSide, msProposed: "", finalMidspan: "" } }), { hoa: 244 },
  "the Midspan of a span without a Proposed is never borrowed");
assert.deepEqual(proposedFor("P2", { a: { spanId: "p1p2", poleId: "P2", proposedHOA: "18'", finalMidspan: "15'" }, b: foreSide }), { hoa: 244, midspan: 206 },
  "a Fore Span recorded from the other pole is a Back Span at this pole");
assert.deepEqual(proposedFor("P2", { a: backSide, b: foreSide }, { ...proposedState.spans, p2p3: { ...proposedState.spans.p2p3, ugActive: true } }),
  { hoa: 228, midspan: 192 }, "an underground span has no aerial height");
assert.deepEqual(JSON.parse(JSON.stringify(window.AutoMRExport.proposedForPole({ poles: { P9: { standaloneProposedHOA: "21'" } } }, "P9"))), { hoa: 252 },
  "a terminal pole exports its standalone Proposed without a Midspan");
window.Calculations = { isOverlashSide: side => side.spanId === "p2p3" };
const mixedSides = { ...proposedState, spanSides: { a: foreSide } };
assert.equal(window.AutoMRExport.proposedForPole(mixedSides, "P2", "NEW").midspan, undefined,
  "a pole that is only New does not take the Midspan of an existing cable");
assert.equal(window.AutoMRExport.proposedForPole(mixedSides, "P2", "OVERLASH").midspan, 206);
delete window.Calculations;
const proposedPole = window.AutoMRExport.inspect({ ...state, spanSides: { a: { spanId: "p1p2", poleId: "P1", proposedHOA: "20'4\"", finalMidspan: "17'2\"" } } })
  .payload.poles.find(pole => pole.id === "P1");
assert.equal(proposedPole.hoa, 244);
assert.equal(proposedPole.midspan, 206);
assert.equal("diameter" in result.payload.poles[0].assignments[0], false,
  "diameter is global in the sizes maps, not repeated on each physical route");

const withStrand = window.AutoMRExport.inspect({ ...state, fiberAssignments: [
  { id: "p2-strand", manual: true, poleId: "P2", spanId: "p2p3", fiberType: "Messenger only", messengerSize: "10M", installType: "NEW" },
  ...state.fiberAssignments.filter(row => row.id === "p1-24" || row.id === "p2-24")
] });
assert.equal(withStrand.canExport, true, withStrand.reason);
const strandPole = withStrand.payload.poles.find(pole => pole.id === "P2");
assert.equal(strandPole.messengerSize, "6.6M", "the pole's messenger stays the one of its New fiber");
assert.deepEqual(strandPole.attachmentSize.split(" / ").sort(), ["10M (N)", "6.6M 24CT Fiber (W)"],
  "a strand without fiber exports its own size and direction");
assert.equal(withStrand.payload.sizes.messenger["10M"], 0.306);

const missingDirection = window.AutoMRExport.inspect({
  ...state,
  fiberAssignments: [{ id: "bad", manual: true, poleId: "P1", externalTo: "PXX", fiberType: "24CT Fiber", installType: "NEW" }]
});
assert.equal(missingDirection.canExport, false);
assert.match(missingDirection.reason, /P1/);

const overlashWithoutMessenger = window.AutoMRExport.inspect({
  ...state,
  poles: { P1: {}, P2: {} },
  poleClassChecks: [{ poleId: "P1" }, { poleId: "P2" }],
  excelReviewSource: { collection: { rows: [{ Id: "P1" }, { Id: "P2" }] } },
  mr: [],
  spans: { p1p2: { spanId: "p1p2", fromPole: "P1", toPole: "P2", type: "Fore Span", bearingDegrees: 90 } },
  fiberAssignments: [{ id: "overlash-only", manual: true, poleId: "P1", spanId: "p1p2", fiberType: "24CT Fiber", installType: "OVERLASH" }]
});
assert.equal(overlashWithoutMessenger.canExport, true, overlashWithoutMessenger.reason);
assert.equal(overlashWithoutMessenger.payload.poles[0].messengerSize, "");
assert.equal(overlashWithoutMessenger.payload.poles[0].attachmentSize, "24CT Fiber (E)",
  "Overlash attachment text contains only the fiber when no new messenger is assigned");

const nonIntec = window.AutoMRExport.inspect({ ...state, settings: { ...state.settings, projectProfile: "METRONET" } });
assert.equal(nonIntec.canExport, false);
assert.match(nonIntec.reason, /only for INTEC/i);

const schema = JSON.parse(fs.readFileSync(path.join(__dirname, "..", "schemas", "automr.schema.json"), "utf8"));
assert.equal(schema.properties.format.const, "AutoMR");
assert.equal(schema.properties.version.const, 3);
assert.deepEqual(schema.required, ["format", "version", "project", "job", "owner", "sizes", "makeReady", "poles"]);
assert.deepEqual(schema.$defs.makeReadyPole.required, ["id", "text"]);
assert.equal(schema.$defs.pole.properties.hoa.type, "integer");
assert.equal(schema.$defs.pole.properties.midspan.type, "integer");
assert.equal(schema.$defs.assignment.additionalProperties, false);

let saved;
window.ProjectExport = {
  downloadJobJson(filename, payload) { saved = { filename, payload }; return true; },
  downloadJson() { assert.fail("job-folder export should not use the browser download fallback when successful"); }
};
window.AppPersistence = { safeJobFilePart: value => value.replace(/\s+/g, "_") };
const exported = window.AutoMRExport.exportAutoMRJson(state);
assert.equal(exported.ok, true);
assert.equal(exported.filename, "Wecom-Test_Fiber_Job_AutoMR.json");
assert.equal(exported.folderSavePending, true);
assert.equal(saved.payload.format, "AutoMR");
assert.equal(saved.payload.makeReady.length, 7);

console.log("AutoMR export tests passed");
