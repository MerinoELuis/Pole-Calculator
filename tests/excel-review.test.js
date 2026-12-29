"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const state = {
  settings: { projectProfile: "METRONET", proposedOwner: "Metronet" },
  poles: { P1: { poleId: "P1" }, P2: { poleId: "P2" } },
  spans: {
    F1: { spanId: "F1", fromPole: "P1", toPole: "P2", direction: "E" },
    F2: { spanId: "F2", fromPole: "P2", toPole: "P1", direction: "W" },
    B2: { spanId: "B2", fromPole: "P2", toPole: "P1", direction: "E" },
    M1: { spanId: "M1", fromPole: "P1", toPole: "P2", direction: "E" },
    M2: { spanId: "M2", fromPole: "P1", toPole: "P2", direction: "E" }
  },
  spanSides: {
    F1__P1: { spanId: "F1", poleId: "P1", proposedHOA: "23'2\"", finalMidspan: "20'1\"" },
    M1__P1: { spanId: "M1", poleId: "P1", proposedHOA: "23'2\"", isManualProposed: true },
    M2__P1: { spanId: "M2", poleId: "P1", proposedHOA: "23'2\"", isManualProposed: true, isAdditionalProposed: true }
  },
  spanComms: {},
  mr: [{ poleId: "P2", text: "Attach Metronet at HOA 20'." }],
  excelReviewSource: {}
};

function normalizeHeaderName(value) {
  return String(value || "").toLowerCase().replace(/[^a-z0-9]/g, "");
}

function pick(row, names, options = {}) {
  const entries = Object.entries(row || {});
  for (const name of names) {
    const wanted = normalizeHeaderName(name);
    const found = entries.find(([key]) => {
      const actual = normalizeHeaderName(key);
      return options.contains ? actual.includes(wanted) : actual === wanted;
    });
    if (found) return found[1];
  }
  return "";
}

function parseHeight(value) {
  const source = String(value ?? "").trim();
  if (!source) return null;
  if (/^-?\d+(?:\.\d+)?$/.test(source)) return Math.round(Number(source) * 12);
  const match = source.match(/^(-?\d+)\s*'(?:\s*(\d+)\s*\")?$/);
  return match ? (Number(match[1]) * 12) + Number(match[2] || 0) : null;
}

const AppStore = {
  getState: () => state,
  getPoleResolution: pole => pole?.poleResolution || (pole?.ugActive ? "UG" : pole?.pcoActive ? "PCO" : "AERIAL"),
  getOwnerDisplay: row => row?.ownerDisplay || row?.owner || row?.ownerCanonical || row?.ownerImported || "",
  getOwnerImported: row => row?.ownerImported || row?.rawOwner || row?.ownerCanonical || row?.ownerBase || row?.ownerDisplay || row?.owner || "",
  getSpanRelation: span => span?.spanRelation || span?.type || span?.importedRelation || span?.rawType || "",
  canonicalPoleIdentity(value) {
    const parts = String(value || "").trim().split(/\s+/).filter(Boolean);
    while (parts.length > 1 && /^(STEEL|UG|PCO)$/i.test(parts[parts.length - 1])) parts.pop();
    return parts.join(" ").toUpperCase();
  },
  getSpanCommsForPole: poleId => Object.values(state.spanComms).filter(row => row.poleId === poleId),
  getSpanSidesForPole: poleId => Object.values(state.spanSides).filter(row => row.poleId === poleId),
  getSpan: spanId => state.spans[spanId] || null,
  getOtherPoleId: (span, poleId) => span.fromPole === poleId ? span.toPole : span.fromPole
};

const sandbox = {
  window: {
    AppStore,
    HeightUtils: { parseHeight },
    ExcelImport: {
      pick,
      normalizeHeaderName,
      isPowerWire: row => /^utility\s*>/i.test(String(row.Owner || "")),
      isCommunicationWire: row => !/^utility\s*>/i.test(String(row.Owner || ""))
    }
  },
  console,
  Date,
  Set,
  Map
};

vm.runInNewContext(fs.readFileSync(path.join(__dirname, "..", "js/import/excel-final-checks.js"), "utf8"), sandbox, { filename: "js/import/excel-final-checks.js" });
for (const file of require("./project-files")) {
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, "../js", file), "utf8"), sandbox, { filename: file });
}
const modulePath = path.join(__dirname, "..", "js", "import", "excel-review.js");
const wireChecksPath = path.join(__dirname, "..", "js", "import", "excel-review-wire-checks.js");
vm.runInNewContext(fs.readFileSync(wireChecksPath, "utf8"), sandbox, { filename: wireChecksPath });
vm.runInNewContext(fs.readFileSync(modulePath, "utf8"), sandbox, { filename: modulePath });
const review = sandbox.window.ExcelReview;

state.excelReviewSource = {
  collection: {
    headers: ["Id", "Sequence", "Year Installed", "Low Power Attachment.display", "Drivable Access in Mid Span", "MRE Construction Type", "PLA STATUS"],
    rows: [
      { Id: "P1", Sequence: "P1", "Year Installed": 2010, "Low Power Attachment.display": "27'", "Drivable Access in Mid Span": "no", "MRE Construction Type": "Aerial", "PLA STATUS": "Complete" },
      { Id: "P2", Sequence: "P2", "Year Installed": 2011, "Low Power Attachment.display": "", "Low Power": "27'", "Drivable Access in Mid Span": "yes", "MRE Construction Type": "Aerial", "PLA STATUS": "Complete" }
    ]
  },
  spans: {
    headers: ["Id", "Span Id", "Span Index", "Type", "Linked Collection.Title", "Environment"],
    rows: [
      { Id: "P1", "Span Id": "F1", "Span Index": 1, Type: "Fore Span", "Linked Collection.Title": "P2", Environment: "STREET" },
      { Id: "P1", "Span Id": "O1", "Span Index": 3, Type: "Other", "Linked Collection.Title": "P2", Environment: "STREET" },
      { Id: "P2", "Span Id": "F2", "Span Index": 4, Type: "Fore Span", "Linked Collection.Title": "P1", Environment: "STREET" },
      { Id: "P2", "Span Id": "B2", "Span Index": 5, Type: "Back Span", "Linked Collection.Title": "P1", Environment: "STREET" }
    ]
  },
  spanWires: { headers: [], rows: [] },
  makeReady: {
    headers: ["Id", "Attachment Size", "Attachment Height.display", "Proposed Mid Span.display"],
    rows: [{ Id: "P1", "Attachment Size": "6.6M 24CT Fiber (E/W)", "Attachment Height.display": 23.1667, "Proposed Mid Span.display": 20.0833 }]
  },
  commTransfers: { headers: [], rows: [] }
};

{
  const row = state.excelReviewSource.spans.rows[0];
  for (const external of ["P10", "P1234", "X99"]) {
    row["Linked Collection.Title"] = external;
    review.runReview();
    assert.ok(!review.reviewPole("P1").checks.some(c => c.code === "RECIPROCAL_SPAN_WARNING"),
      "a partial ID must not resolve to a local endpoint");
  }
  row["Linked Collection.Title"] = "P2";
}

let output = review.runReview();
assert.equal(output.summary.activeWarnings,
  output.results.flatMap(r => r.checks).filter(c => c.status === "WARNING").length);
const p1 = review.reviewPole("P1");
const p2 = review.reviewPole("P2");
assert.equal(p1.hoaStatus, "WARNING", "Other must not count as Fore/Back and zero Back must warn");
assert.ok(p1.checks.some(item => item.code === "MISSING_BACK_SPAN" && item.status === "WARNING"), "zero Back Span must create a warning, not an error");
assert.equal(p1.finalStatus, "PASS", "decimal feet must match feet/inches");
assert.equal(
  p1.checks.filter(item => ["MISSING_PROPOSED_ATTACHMENT", "PROPOSED_HOA_MISMATCH"].includes(item.code)).length,
  0,
  "manual/additional references at the same proposed HOA must share one Make Ready attachment"
);
assert.equal(
  p1.checks.filter(item => item.code === "ATTACHMENT_SIZE_NOT_APPLICABLE").length,
  1,
  "duplicate state-side references must not create duplicate Make Ready comparisons"
);

{
  const settings = state.settings;
  const sides = state.spanSides;
  const sheet = state.excelReviewSource.makeReady;
  state.settings = { projectProfile: "INTEC" };
  state.spanSides = {
    F1: { spanId: "F1", poleId: "P1", proposedHOA: "20'", finalMidspan: "16'5\"" },
    M1: { spanId: "M1", poleId: "P1", proposedHOA: "20'" }
  };
  state.spans.M1.direction = "W";
  sandbox.window.Calculations = {
    isOverlashSide: side => side.spanId === "M1",
    overlashMidspanForReview: side => side.spanId === "M1" ? "17'9\"" : ""
  };
  const row = { Id: "P1", "Attachment Size": "48CT Fiber (W)", "Attachment Height.display": "20'",
    "Proposed Mid Span.display": "17' 9\"" };
  state.excelReviewSource.makeReady = { headers: Object.keys(row), rows: [row] };
  const checkMS = () => {
    review.runReview();
    return review.reviewPole("P1").checks.find(check => check.title === "Proposed Midspan");
  };
  assert.equal(checkMS(), undefined);
  row["Proposed Mid Span.display"] = "17'8\"";
  assert.equal(checkMS()?.expected, "17'9\"");
  row["Attachment Size"] = "48CT Fiber (E)";
  assert.equal(checkMS()?.expected, "16'5\"");
  row["Attachment Size"] = "48CT Fiber (W/E)";
  assert.equal(checkMS()?.code, "UNMATCHED_EXCEL_MIDSPAN");
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, "../js/export/auto-mr-export.js"), "utf8"), sandbox);
  sandbox.window.HeightUtils.formatHeight = inches => `${Math.floor(inches / 12)}'${inches % 12}"`;
  state.spans.M1.type = "Fore Span";
  state.spans.F1.type = "Back Span";
  row["Attachment Type"] = "Overlash";
  row["Proposed Mid Span.display"] = "17' 9\"";
  assert.equal(checkMS(), undefined, "One combined attachment uses the Fore cable even when its REF display is blank");
  row["Proposed Mid Span.display"] = "16'5\"";
  assert.equal(checkMS()?.expected, "17'9\"", "The Excel value cannot select the Back Span");
  // Two New routes have the same HOA. An exact span wins even when the
  // wrong side was inserted first. A unique direction works without an Id.
  const previousCalc = sandbox.window.Calculations;
  sandbox.window.Calculations = { isOverlashSide: () => false };
  state.spanSides.M1.finalMidspan = "17'9\"";
  row["Attachment Type"] = "New";
  row["Attachment Size"] = "24CT Fiber (W)";
  row["Proposed Mid Span.display"] = "17'9\"";
  for (const spanId of ["M1", ""]) {
    row["Span Id"] = spanId;
    for (let order = 0; order < 2; order++) {
      assert.equal(checkMS(), undefined);
      assert.ok(!review.reviewPole("P1").checks.some(c => c.code === "ATTACHMENT_DIRECTION_MISMATCH"));
      state.spanSides = Object.fromEntries(Object.entries(state.spanSides).reverse());
    }
  }
  row["Other Pole"] = "P20";
  assert.equal(checkMS().code, "UNMATCHED_EXCEL_MIDSPAN", "a direction cannot override a different endpoint");
  delete row["Other Pole"];
  row["Span Id"] = "F1";
  assert.equal(checkMS().expected, "16'5\"");
  assert.ok(review.reviewPole("P1").checks.some(c => c.code === "ATTACHMENT_DIRECTION_MISMATCH"));
  row["Span Id"] = "missing";
  assert.equal(checkMS().code, "UNMATCHED_EXCEL_MIDSPAN");
  delete row["Span Id"];
  sandbox.window.Calculations = previousCalc;
  row["Attachment Type"] = "Overlash";
  state.poles.P1.pcoActive = true;
  row["Attachment Height.display"] = "";
  row["Proposed Mid Span.display"] = "";
  assert.equal(checkMS(), undefined);
  assert.ok(!review.reviewPole("P1").checks.some(check => check.code === "PROPOSED_HOA_MISMATCH"));
  delete state.poles.P1.pcoActive;
  delete state.spans.M1.type;
  delete state.spans.F1.type;
  delete sandbox.window.AutoMRExport;
  delete sandbox.window.HeightUtils.formatHeight;
  state.settings = settings;
  state.spanSides = sides;
  state.spans.M1.direction = "E";
  state.excelReviewSource.makeReady = sheet;
  delete sandbox.window.Calculations;
}

const p1AttachmentSize = state.excelReviewSource.makeReady.rows[0]["Attachment Size"];
const p1SpanDirection = state.spans.F1.direction;
state.spans.F1.direction = "N";
state.excelReviewSource.makeReady.rows[0]["Attachment Size"] = "6.6M 24CT Fiber (S)";
review.runReview();
const wrongAttachmentDirection = review.reviewPole("P1").checks.find(item => item.code === "ATTACHMENT_DIRECTION_MISMATCH");
assert.equal(wrongAttachmentDirection?.expected, "N", "the Calculator's physical span direction remains the expected direction");
assert.equal(wrongAttachmentDirection?.actual, "S", "a single conflicting Excel direction must still be reported");
state.excelReviewSource.makeReady.rows[0]["Attachment Size"] = "6.6M 24CT Fiber (N) / 6.6M 72CT Fiber (S)";
review.runReview();
assert.equal(
  review.reviewPole("P1").checks.some(item => item.code === "ATTACHMENT_DIRECTION_MISMATCH"),
  false,
  "all direction groups in Attachment Size must count, including N before a final (S) group"
);
state.excelReviewSource.makeReady.rows[0]["Attachment Size"] = p1AttachmentSize;
state.spans.F1.direction = p1SpanDirection;
review.runReview();

const originalP1SpanSides = state.spanSides;
state.spanSides = {
  F1__P1: { spanId: "F1", poleId: "P1", proposedHOA: "23'2\"", finalMidspan: "20'1\"" },
  M1__P1: { spanId: "M1", poleId: "P1", proposedHOA: "22'", isManualProposed: true }
};
review.runReview();
const singleAttachmentReview = review.reviewPole("P1");
assert.equal(
  singleAttachmentReview.checks.some(item => item.code === "MISSING_PROPOSED_ATTACHMENT"),
  false,
  "one Excel Make Ready attachment must satisfy a pole with multiple Calculator proposals while IO allows only one attachment"
);
state.spanSides = originalP1SpanSides;
review.runReview();

assert.ok(p2.checks.some(item => item.code === "MISSING_LOW_POWER"), "Low Power fallback columns must not satisfy the exact display check");
assert.ok(p2.checks.some(item => item.code === "CALCULATOR_WORK_EXCEL_EMPTY"), "generated MR must count as Calculator final work");
assert.equal(p1.checks.some(item => item.code === "MISSING_DRIVABLE_ACCESS_MID_SPAN"), false,
  "a missing Drivable Access field must not error for Metronet");
assert.equal(output.summary.total, 2);
assert.deepEqual(output.results.map(item => item.poleId), ["P1", "P2"], "review poles must stay in natural sequence order regardless of severity");

const duplicateReviewState = {
  settings: state.settings,
  poles: state.poles,
  poleIdAliases: state.poleIdAliases,
  spans: state.spans,
  spanSides: state.spanSides,
  spanComms: state.spanComms,
  mr: state.mr,
  excelReviewSource: state.excelReviewSource
};
state.settings = { projectProfile: "INTEC", proposedOwner: "Wecom" };
state.poles = {
  "P8-313678 PCO": { poleId: "P8-313678 PCO", pcoActive: true },
  "P9-313680": { poleId: "P9-313680" }
};
state.poleIdAliases = { "P9-NT 313680": "P9-313680" };
state.spans = { P9S: { spanId: "P9S", fromPole: "P9-313680", toPole: "P10", direction: "S" } };
state.spanSides = {
  P9S__P9: { spanId: "P9S", poleId: "P9-313680", proposedHOA: "18'2\"", finalMidspan: "16'11\"" }
};
state.spanComms = {};
state.mr = [{ poleId: "P9-313680", text: "Attach Wecom at HOA 18'2\".\nProposed slack span S." }];
state.excelReviewSource = {
  collection: {
    headers: ["Id", "Sequence", "collectionId", "updatedAt", "Year Installed", "Low Power Attachment.display", "Drivable Access in Mid Span", "MRE Construction Type", "PLA STATUS"],
    rows: [
      { Id: "P8-313678 PCO", Sequence: "P8", collectionId: "COL-P8", updatedAt: "2026-10-29T10:00:00Z", "Year Installed": "2000", "Low Power Attachment.display": "25'", "Drivable Access in Mid Span": "yes", "MRE Construction Type": "Aerial", "PLA STATUS": "Complete" },
      { Id: "P8-NT 313678", Sequence: "P8", collectionId: "COL-P8", updatedAt: "2026-10-28T10:00:00Z", "Year Installed": "2000", "Low Power Attachment.display": "25'", "Drivable Access in Mid Span": "yes", "MRE Construction Type": "Aerial", "PLA STATUS": "Complete" },
      { Id: "P9-313680", Sequence: "P9", collectionId: "COL-P9", updatedAt: "2026-10-29T10:00:00Z", "Year Installed": "2000", "Low Power Attachment.display": "25'", "Drivable Access in Mid Span": "yes", "MRE Construction Type": "Aerial", "PLA STATUS": "Complete" },
      { Id: "P9-NT 313680", Sequence: "P9", collectionId: "COL-P9", updatedAt: "2026-10-28T10:00:00Z", "Year Installed": "2000", "Low Power Attachment.display": "25'", "Drivable Access in Mid Span": "yes", "MRE Construction Type": "Aerial", "PLA STATUS": "Complete" }
    ]
  },
  spans: { headers: [], rows: [] },
  spanWires: { headers: [], rows: [] },
  equipment: { headers: [], rows: [] },
  anchors: { headers: [], rows: [] },
  anchorGuys: { headers: [], rows: [] },
  makeReady: {
    headers: ["Id", "collectionId", "Make Ready Id", "Make Ready Index", "Attachment Height.display", "Proposed Mid Span.display", "Make Ready Notes"],
    rows: [
      { Id: "P8-313678 PCO", collectionId: "COL-P8", "Make Ready Id": "MR-P8", "Make Ready Index": "7", "Attachment Height.display": "", "Proposed Mid Span.display": "", "Make Ready Notes": "Pole replacement." },
      { Id: "P8-NT 313678", collectionId: "COL-P8", "Make Ready Id": "MR-P8", "Make Ready Index": "7", "Attachment Height.display": "21'", "Proposed Mid Span.display": "", "Make Ready Notes": "Attach Wecom at HOA 21'." },
      { Id: "P9-313680", collectionId: "COL-P9", "Make Ready Id": "MR-P9", "Make Ready Index": "8", "Attachment Height.display": "18'2\"", "Proposed Mid Span.display": "16'11\"", "Make Ready Notes": "Attach Wecom at HOA 18'2\".\nProposed slack span S." },
      { Id: "P9-NT 313680", collectionId: "COL-P9", "Make Ready Id": "MR-P9", "Make Ready Index": "8", "Attachment Height.display": "18'2\"", "Proposed Mid Span.display": "9'5\"", "Make Ready Notes": "Attach Wecom at HOA 18'2\"." }
    ]
  },
  commTransfers: { headers: [], rows: [] }
};
const duplicateReviewResults = review.runReview().results;
assert.equal(duplicateReviewResults.length, 2, "Collection revisions/ID suffixes for one Collection ID must yield one Excel Review card");
assert.ok(duplicateReviewResults.some(item => item.poleId === "P8-313678 PCO"), "the latest Collection revision must supply the displayed pole ID");
const duplicateP9Review = review.reviewPole("P9-313680");
assert.equal(duplicateP9Review.checks.some(item => item.code === "UNMATCHED_EXCEL_ATTACHMENT" && item.actual.includes("9'5\"")), false,
  "an older Make Ready revision of the same Collection/Make Ready ID must not create a stale unmatched attachment warning");
state.settings = duplicateReviewState.settings;
state.poles = duplicateReviewState.poles;
state.poleIdAliases = duplicateReviewState.poleIdAliases;
state.spans = duplicateReviewState.spans;
state.spanSides = duplicateReviewState.spanSides;
state.spanComms = duplicateReviewState.spanComms;
state.mr = duplicateReviewState.mr;
state.excelReviewSource = duplicateReviewState.excelReviewSource;
output = review.runReview();

state.settings = { projectProfile: "INTEC", proposedOwner: "Wecom" };
review.runReview();
assert.equal(review.reviewPole("P1").checks.some(item => item.code === "MISSING_DRIVABLE_ACCESS_MID_SPAN"), false,
  "a populated Drivable Access in Mid Span value must pass for INTEC");
state.excelReviewSource.collection.rows[0]["Drivable Access in Mid Span"] = "";
review.runReview();
let drivableAccessCheck = review.reviewPole("P1").checks.find(item => item.code === "MISSING_DRIVABLE_ACCESS_MID_SPAN");
assert.ok(drivableAccessCheck && drivableAccessCheck.status === "ERROR", "an empty Drivable Access in Mid Span value must error");
state.excelReviewSource.collection.rows[0]["Drivable Access in Mid Span"] = "no";

const collectionHeaders = state.excelReviewSource.collection.headers;
state.excelReviewSource.collection.headers = collectionHeaders.filter(header => header !== "Drivable Access in Mid Span");
delete state.excelReviewSource.collection.rows[0]["Drivable Access in Mid Span"];
review.runReview();
drivableAccessCheck = review.reviewPole("P1").checks.find(item => item.code === "MISSING_DRIVABLE_ACCESS_MID_SPAN");
assert.ok(drivableAccessCheck && drivableAccessCheck.status === "ERROR", "a missing Drivable Access in Mid Span column/value must error");

state.settings = { projectProfile: "METRONET", metronetWI: "MIDAM", proposedOwner: "MidAm" };
review.runReview();
drivableAccessCheck = review.reviewPole("P1").checks.find(item => item.code === "MISSING_DRIVABLE_ACCESS_MID_SPAN");
assert.equal(drivableAccessCheck, undefined, "a missing Drivable Access field must not error for Metronet MidAm");

state.settings = { projectProfile: "OLSSON_OPPD", proposedOwner: "Cox" };
review.runReview();
drivableAccessCheck = review.reviewPole("P1").checks.find(item => item.code === "MISSING_DRIVABLE_ACCESS_MID_SPAN");
assert.equal(drivableAccessCheck, undefined, "a missing Drivable Access field must not error for Olsson OPPD");

state.excelReviewSource.collection.headers = collectionHeaders;
state.excelReviewSource.collection.rows[0]["Drivable Access in Mid Span"] = "no";
state.settings = duplicateReviewState.settings;
output = review.runReview();

const originalSizeRows = state.excelReviewSource.spanWires.rows;
state.excelReviewSource.spanWires.rows = [
  { Id: "P1", Owner: "COMMUNICATION > Century Link Communications", Size: "0.5in Telco" },
  { Id: "P1", Owner: "COMMUNICATION > Century Link Communications", Size: '2" Communication Bundle Msgr:0.306"' },
  { Id: "P1", Owner: "COMMUNICATION > Century Link Communications", Size: 'Telco Bundles > 1" Communication Bundle  Msgr:0.242" > Tension to Sag' },
  { Id: "P1", Owner: "COMMUNICATION > MCI Metro", Size: "0.75in Telco" },
  { Id: "P1", Owner: "COMMUNICATION > Cable One, Prescott", Size: "0.5in CATV" },
  { Id: "P1", Owner: "COMMUNICATION > Cable One, Show Low", Size: "0.75in CATV" },
  { Id: "P1", Owner: "COMMUNICATION > Cox Communications", Size: "1in CATV" }
];
review.runReview();
assert.equal(
  review.reviewPole("P1").checks.some(item => ["COMM_SIZE_OWNER_MISMATCH", "INVALID_TELCO_BUNDLE_SIZE"].includes(item.code)),
  false,
  "Telco and CATV owners must pass their matching drop sizes and approved Century Link bundles"
);

state.excelReviewSource.spanWires.rows.push(
  { Id: "P1", Owner: "COMMUNICATION > Century Link Communications", Size: "0.5in CATV" },
  { Id: "P1", Owner: "COMMUNICATION > MCI Metro", Size: "0.75in CATV" },
  { Id: "P1", Owner: "COMMUNICATION > Cable One, Prescott", Size: "0.5in Telco" },
  { Id: "P1", Owner: "COMMUNICATION > Cable One, Show Low", Size: "0.75in Telco" },
  { Id: "P1", Owner: "COMMUNICATION > Cox Communications", Size: "1in Telco" },
  { Id: "P1", Owner: "COMMUNICATION > Century Link Communications", Size: '3.5" Communication Bundle Msgr:0.242"' }
);
review.runReview();
const sizeChecks = review.reviewPole("P1").checks;
assert.equal(sizeChecks.filter(item => item.code === "COMM_SIZE_OWNER_MISMATCH" && item.status === "ERROR").length, 5, "wrong Telco/CATV drop size categories must error for the five configured owners");
assert.ok(sizeChecks.some(item => item.code === "INVALID_TELCO_BUNDLE_SIZE" && item.status === "ERROR"), "an unsupported Century Link bundle and messenger combination must error");
state.excelReviewSource.spanWires.rows = originalSizeRows;
output = review.runReview();

const originalSpanRows = state.excelReviewSource.spans.rows;
originalSpanRows.push(
  { Id: "P1", "Span Id": "UNLINKED-FORE", "Span Index": 8, Type: "Fore Span", Environment: "STREET" },
  { Id: "P1", "Span Id": "UNLINKED-BACK", "Span Index": 9, Type: "Back Span", Environment: "RESIDENTIAL_DRIVEWAY" },
  { Id: "P1", "Span Id": "SELF-FORE", "Span Index": 10, Type: "Fore Span", "Linked Collection.Title": "P1", Environment: "STREET" },
  { Id: "P1", "Span Id": "SELF-BACK", "Span Index": 11, Type: "Back Span", "Linked Collection.Title": "P1", Environment: "RESIDENTIAL_DRIVEWAY" }
);
output = review.runReview();
assert.equal(
  review.reviewPole("P1").checks.some(item => item.code === "ENVIRONMENT_MISMATCH"),
  false,
  "unlinked or same-pole Fore/Back spans must not be compared for environment mismatch"
);
originalSpanRows.splice(-4);
output = review.runReview();

const initialHoaWarnings = output.results.flatMap(result => result.checks)
  .filter(item => item.phase === "HOA" && item.status === "WARNING");
assert.ok(initialHoaWarnings.length, "fixture must include an HOA warning for bulk-ignore coverage");
review.setAllWarningsIgnored("HOA", true);
assert.ok(review.getReviewState().results.flatMap(result => result.checks)
  .filter(item => item.phase === "HOA" && item.status === "WARNING")
  .every(item => item.ignored), "bulk HOA ignore must mark every HOA warning ignored");
assert.equal(review.warningControlState("HOA").allIgnored, true, "HOA warning control must report all warnings ignored");
review.setAllWarningsIgnored("HOA", false);
assert.equal(review.warningControlState("HOA").allIgnored, false, "HOA warning control must restore warnings");

state.excelReviewSource.makeReady.rows.push({ Id: "P1", "Attachment Height.display": "21'" });
output = review.runReview();
const finalWarnings = output.results.flatMap(result => result.checks)
  .filter(item => item.phase === "FINAL" && item.status === "WARNING");
assert.ok(finalWarnings.length, "fixture must include a Final QC warning for bulk-ignore coverage");
review.setAllWarningsIgnored("FINAL", true);
assert.ok(review.getReviewState().results.flatMap(result => result.checks)
  .filter(item => item.phase === "FINAL" && item.status === "WARNING")
  .every(item => item.ignored), "bulk Final QC ignore must mark every Final warning ignored");
assert.equal(review.warningControlState("FINAL").allIgnored, true, "Final QC warning control must report all warnings ignored");
review.setAllWarningsIgnored("FINAL", false);
state.excelReviewSource.makeReady.rows.pop();
output = review.runReview();

const finalWorkbookSource = state.excelReviewSource.makeReady;
state.excelReviewSource.makeReady = { headers: [], rows: [] };
output = review.runReview();
output.results.forEach(result => {
  assert.equal(result.finalStatus, "NOT_APPLICABLE", "a workbook without Make Ready must be treated as HOA-only");
  assert.equal(result.overallStatus, result.hoaStatus, "an HOA-only workbook must derive Overall exclusively from HOA Review");
  assert.equal(result.checks.some(item => item.phase === "FINAL"), false, "an HOA-only workbook must not emit Final Review findings");
});
assert.equal(review.reviewPole("P2").checks.some(item => item.code === "CALCULATOR_WORK_EXCEL_EMPTY"), false, "derived Calculator MR must not force Final Review when the workbook has no Make Ready data");
state.excelReviewSource.makeReady = finalWorkbookSource;
output = review.runReview();

state.excelReviewSource.spans.rows.find(row => row["Span Id"] === "F1")["Linked Collection.Title"] = "P11-EXTERNAL-JOB";
output = review.runReview();
assert.equal(
  review.reviewPole("P1").checks.some(item => item.code === "UNKNOWN_LINKED_COLLECTION"),
  false,
  "a populated linked pole outside this job must not create a review warning"
);
state.excelReviewSource.spans.rows.find(row => row["Span Id"] === "F1")["Linked Collection.Title"] = "P2";

state.excelReviewSource.spans.rows.find(row => row["Span Id"] === "O1")["Linked Collection.Title"] = "P14-NOT-IN-COLLECTION";
output = review.runReview();
assert.equal(
  review.reviewPole("P1").checks.some(item => item.code === "UNKNOWN_LINKED_COLLECTION" && item.details.some(detail => /Span Id: O1/.test(detail))),
  false,
  "Other linked to an unknown collection must not create a review warning"
);

state.excelReviewSource.spans.rows.find(row => row["Span Id"] === "O1")["Linked Collection.Title"] = "";
output = review.runReview();
assert.equal(
  review.reviewPole("P1").checks.some(item => item.code === "MISSING_LINKED_COLLECTION_TITLE" && item.details.some(detail => /Span Id: O1/.test(detail))),
  false,
  "Other without a linked pole must not create a review warning"
);

state.excelReviewSource.spans.rows.push({
  Id: "P1", "Span Id": "B-EXTRA-1", "Span Index": 6, Type: "Back Span", "Linked Collection.Title": "P2", Environment: "STREET"
}, {
  Id: "P1", "Span Id": "B-EXTRA-2", "Span Index": 7, Type: "Back Span", "Linked Collection.Title": "P2", Environment: "STREET"
});
output = review.runReview();
assert.ok(review.reviewPole("P1").checks.some(item => item.code === "MULTIPLE_BACK_SPANS"), "more than one Back Span must error");

state.settings.projectProfile = "INTEC";
state.poles = { P3: { poleId: "P3" } };
state.spans = {};
state.spanSides = {};
state.mr = [];
state.excelReviewSource = {
  collection: { headers: ["Id"], rows: [{ Id: "P3", Sequence: "P3", "Year Installed": 2020, "Low Power Attachment.display": "25'" }] },
  spans: { headers: [], rows: [] },
  spanWires: {
    headers: ["Id", "Owner", "Size", "Construction", "Insulator"],
    rows: [
      { Id: "P3", Owner: "COMMUNICATION > Unknown Network", Size: "Fiber", Construction: " DAVIT ", Insulator: "Hook" },
      { Id: "P3", Owner: "COMMUNICATION > Century Link Communications", Size: "Fiber", Construction: "ON_POLE", Insulator: "Single Bolt" },
      { Id: "P3", Owner: "COMMUNICATION > Eagle West LLC", Size: "Fiber", Construction: "ON_POLE", Insulator: "Single Bolt" },
      { Id: "P3", Owner: "COMMUNICATION > Cablevision of Flagstaff", Size: "Fiber / Self-Supporting Fiber > ADSS 2-60 FIBERS (0.47)", Construction: "ON_POLE", Insulator: "Suspension APS" },
      { Id: "P3", Owner: "COMMUNICATION > Zayo Group.2", Size: "Fiber", Construction: "ON_POLE", Insulator: "Single Bolt" },
      { Id: "P3", Owner: "UTILITY > Other", Size: "Primary", Construction: "ON_POLE", Insulator: "Spool 3in" }
    ]
  },
  equipment: {
    headers: ["Id", "Type", "Riser Type"],
    rows: [{ Id: "P3", Type: 'Risers > Riser 4" diameter', "Riser Type": "" }]
  },
  makeReady: { headers: [], rows: [] },
  commTransfers: { headers: [], rows: [] }
};

// INTEC uses an imported Back Span midspan for calculation, while HOA Review
// warns because that directed row is normally expected to be empty.
state.excelReviewSource.spans = {
  headers: ["Id", "Span Id", "Span Index", "Type", "Linked Collection.Title"],
  rows: [{ Id: "P3", "Span Id": "P3-BACK", "Span Index": 2, Type: "Back Span", "Linked Collection.Title": "P2" }]
};
state.excelReviewSource.spanWires.rows.push({
  Id: "P3",
  "Span Id": "P3-BACK",
  Owner: "COMMUNICATION > CATV",
  Size: "CATV",
  Construction: "ON_POLE",
  Insulator: "Single Bolt",
  "Mid Span Height.display": "18'10\""
}, {
  Id: "P3",
  "Span Id": "P3-BACK",
  Owner: "UTILITY > APS",
  Size: "Primary",
  Construction: "ON_POLE",
  Insulator: "Pin",
  "Mid Span Height.display": "24'"
});

output = review.runReview();
const codes = new Set(output.results[0].checks.map(item => item.code));
["DAVIT_NOT_ALLOWED", "UNKNOWN_COMM_OWNER", "INVALID_COMM_INSULATOR", "INVALID_POWER_OWNER", "INVALID_PRIMARY_INSULATOR"].forEach(code => {
  assert.ok(codes.has(code), `expected INTEC check ${code}`);
});
assert.ok(codes.has("INTEC_BACKSPAN_MIDSPAN"), "an INTEC Back Span with its own communication midspan must warn in HOA Review");
const backspanMidspanCheck = review.reviewPole("P3").checks.find(item => item.code === "INTEC_BACKSPAN_MIDSPAN");
assert.match(backspanMidspanCheck.actual, /CATV: 18'10\"/);
assert.match(backspanMidspanCheck.actual, /UTILITY > APS: 24'/);
assert.ok(codes.has("MISSING_RISER_TYPE"), "INTEC must error when a Riser Type is empty");
[2017, 2018, 2020].forEach(year => {
  state.excelReviewSource.collection.rows[0]["Year Installed"] = year;
  review.runReview();
  assert.equal(
    review.reviewPole("P3").checks.some(item => item.title === "Load Cases" || item.code === "MISSING_YEAR_INSTALLED"),
    false,
    `Excel Review must not raise a Load Cases or year warning for a pole installed in ${year}`
  );
});
state.excelReviewSource.collection.rows[0]["Year Installed"] = "";
review.runReview();
assert.ok(review.reviewPole("P3").checks.some(item => item.code === "MISSING_YEAR_INSTALLED"), "INTEC must still warn when Year Installed is missing");
state.excelReviewSource.collection.rows[0]["Year Installed"] = 2020;
review.runReview();
assert.equal(
  review.reviewPole("P3").checks.some(item => item.code === "UNKNOWN_COMM_OWNER" && /Century Link Communications/i.test(item.actual)),
  false,
  "Century Link Communications must remain an accepted INTEC communication owner"
);
assert.equal(
  review.reviewPole("P3").checks.some(item => item.code === "UNKNOWN_COMM_OWNER" && /Eagle West LLC/i.test(item.actual)),
  false,
  "Eagle West LLC must remain an accepted INTEC communication owner"
);
assert.equal(
  review.reviewPole("P3").checks.some(item => item.code === "UNKNOWN_COMM_OWNER" && /Cablevision of Flagstaff/i.test(item.actual)),
  false,
  "Cablevision of Flagstaff must remain an accepted INTEC communication owner"
);
state.excelReviewSource.spanWires.rows.push({
  Id: "P3",
  Owner: "COMMUNICATION > Cablevision of Sedona",
  Size: "Fiber",
  Construction: "ON_POLE",
  Insulator: "Single Bolt"
});
review.runReview();
assert.equal(
  review.reviewPole("P3").checks.some(item => item.code === "UNKNOWN_COMM_OWNER" && /Cablevision of Sedona/i.test(item.actual)),
  false,
  "Cablevision of Sedona must be accepted as an INTEC communication owner"
);
state.excelReviewSource.spanWires.rows.pop();
review.runReview();
assert.equal(
  review.reviewPole("P3").checks.some(item => item.code === "UNKNOWN_COMM_OWNER" && /Zayo Group\.2/i.test(item.actual)),
  false,
  "Zayo Group.2 must be accepted as an INTEC communication owner"
);
assert.equal(
  review.reviewPole("P3").checks.some(item => item.code === "UNKNOWN_COMM_OWNER" && /Unknown Network/i.test(item.actual)),
  true,
  "INTEC must continue warning on communication owners outside the registered list"
);
assert.equal(
  review.reviewPole("P3").checks.some(item => item.code === "INVALID_COMM_INSULATOR" && /Suspension APS/i.test(item.actual)),
  false,
  "Suspension APS must be accepted for INTEC Self-Supporting Fiber"
);

state.settings.projectProfile = "METRONET";
output = review.runReview();
assert.equal(review.reviewPole("P3").checks.some(item => item.code === "MISSING_RISER_TYPE"), false, "Riser Type requirement must be INTEC-only");
state.settings.projectProfile = "INTEC";

state.excelReviewSource.spanWires.rows.push({
  Id: "P3",
  Owner: "UTILITY > APS (Joint use)",
  Size: "Neutral > R1/0V Raven 1/0 ACSR 6/1 > Tension to Sag",
  Construction: "ON_POLE",
  Insulator: "Pin 8.38\" APS"
});
output = review.runReview();
assert.equal(
  review.reviewPole("P3").checks.some(item => item.code === "INVALID_NEUTRAL_INSULATOR"),
  false,
  "INTEC Neutral must allow a Pin 8.38 APS insulator"
);

state.poles = { PUG: { poleId: "PUG", ugActive: true } };
state.spans = {};
state.spanSides = {};
state.spanComms = {};
state.mr = [{
  poleId: "PUG",
  text: "Unable to attach due to (reasoning).\nRed tag\nInability to place ANC\nTDU replace required\nExisting neutral / multiplex above 26'9\"\nPCO neutral / multiplex exceeds 26'9\""
}];
state.excelReviewSource = {
  collection: {
    headers: ["Id", "Sequence", "Year Installed", "Low Power Attachment.display", "MRE Construction Type", "PLA STATUS"],
    rows: [{ Id: "PUG", Sequence: "PUG", "Year Installed": 2010, "Low Power Attachment.display": "27'", "MRE Construction Type": "Underground", "PLA STATUS": "Complete" }]
  },
  spans: { headers: [], rows: [] },
  spanWires: { headers: [], rows: [] },
  makeReady: {
    headers: ["Id", "Make Ready Notes"],
    rows: [{ Id: "PUG", "Make Ready Notes": "Unable to attach due to proposed pole overloaded." }]
  },
  commTransfers: { headers: [], rows: [] }
};

output = review.runReview();
let ugChecks = review.reviewPole("PUG").checks.filter(item => item.section === "Make Ready");
assert.ok(ugChecks.some(item => item.code === "VALID_UG_INSTRUCTION" && item.status === "PASS"), "a specific unable-to-attach reason must be valid UG MR");
assert.equal(ugChecks.filter(item => item.status === "ERROR").length, 0, "valid UG MR must not create template-line errors");

state.excelReviewSource.makeReady.rows[0]["Make Ready Notes"] = "Unable to attach due to (reasoning).";
output = review.runReview();
ugChecks = review.reviewPole("PUG").checks.filter(item => item.section === "Make Ready" && item.status === "ERROR");
assert.equal(ugChecks.length, 1, "invalid UG MR must create one consolidated error");
assert.equal(ugChecks[0].code, "MISSING_UG_INSTRUCTION");

state.poles = { PNOTE: { poleId: "PNOTE" } };
state.spans = {};
state.spanSides = {};
state.spanComms = {
  T1: { poleId: "PNOTE", spanId: "", owner: "Century Link Communications", ownerBase: "Century Link Communications", rawOwner: "COMMUNICATION > Century Link Communications", existingHOA: "18'4\"", transferToNewPole: true }
};
state.mr = [{ poleId: "PNOTE", text: "At HOA 18'10\" lower CATV to HOA 16'8\".\nTransfer CTL to new pole at HOA 18'4\"." }];
state.excelReviewSource = {
  collection: {
    headers: ["Id", "Sequence", "Year Installed", "Low Power Attachment.display", "MRE Construction Type", "PLA STATUS"],
    rows: [{ Id: "PNOTE", Sequence: "PNOTE", "Year Installed": 2010, "Low Power Attachment.display": "27'", "MRE Construction Type": "Aerial", "PLA STATUS": "Complete" }]
  },
  spans: { headers: [], rows: [] },
  spanWires: { headers: [], rows: [] },
  makeReady: {
    headers: ["Id", "Make Ready Notes"],
    rows: [
      { Id: "PNOTE", "Make Ready Notes": "At HOA 18'10\" lower CATV to HOA 16'8\".\nTransfer CTL to new pole at HOA 18'4\".\nProposed slack span S.\nPl new ANC 19' S and pl new DG at HOA 22'2\"." },
      { Id: "PNOTE", "Make Ready Notes": "At HOA 18'10\" lower CATV to HOA 16'8\"." }
    ]
  },
  commTransfers: {
    headers: ["Id", "Owner", "Height.display"],
    rows: [{ Id: "PNOTE", Owner: "TELCO", "Height.display": "18'4\"" }]
  }
};

output = review.runReview();
const noteChecks = review.reviewPole("PNOTE").checks;
assert.equal(noteChecks.some(item => item.code === "ADDITIONAL_MR_INSTRUCTION"), false, "duplicate and model-only MR instructions must not warn");
assert.equal(noteChecks.some(item => ["MISSING_COMM_TRANSFER", "TRANSFER_HEIGHT_MISMATCH", "UNEXPECTED_COMM_TRANSFER"].includes(item.code)), false, "TELCO must match CenturyLink/CTL transfers");

state.spanComms = {
  T1: {
    poleId: "PNOTE",
    spanId: "",
    owner: "Cablevision of Sedona",
    ownerBase: "Cablevision of Sedona",
    rawOwner: "COMMUNICATION > Cablevision of Sedona",
    existingHOA: "21'",
    transferToNewPole: true
  }
};
state.excelReviewSource.commTransfers.rows = [{ Id: "PNOTE", Owner: "CATV", "Height.display": "21'" }];

output = review.runReview();
const cablevisionTransferChecks = review.reviewPole("PNOTE").checks;
assert.equal(
  cablevisionTransferChecks.some(item => ["MISSING_COMM_TRANSFER", "TRANSFER_HEIGHT_MISMATCH", "UNEXPECTED_COMM_TRANSFER"].includes(item.code)),
  false,
  "Cablevision owners must match the CATV selector category for transfers"
);

state.poles = { PANC: { poleId: "PANC", metadata: { anchors: [{ groundlineViolation: true }] } } };
state.spans = {};
state.spanSides = {};
state.spanComms = {};
state.mr = [{ poleId: "PANC", text: "APS replacing the anchor due to it being set improperly.\nPl new ANC 8\" 15' E and pl new DG at HOA 20'." }];
state.excelReviewSource = {
  collection: {
    headers: ["Id", "Sequence", "Year Installed", "Low Power Attachment.display", "MRE Construction Type", "PLA STATUS"],
    rows: [{ Id: "PANC", Sequence: "PANC", "Year Installed": 2010, "Low Power Attachment.display": "27'", "MRE Construction Type": "Aerial", "PLA STATUS": "Complete" }]
  },
  spans: { headers: [], rows: [] },
  spanWires: { headers: [], rows: [] },
  makeReady: {
    headers: ["Id", "Make Ready Notes"],
    rows: [{ Id: "PANC", "Make Ready Notes": "Pl new ANC 8\" 15' E and pl new DG at HOA 20'." }]
  },
  commTransfers: { headers: [], rows: [] }
};
output = review.runReview();
const anchorReplacementCheck = review.reviewPole("PANC").checks.find(item => item.code === "MISSING_MR_INSTRUCTION");
assert.equal(anchorReplacementCheck?.expected, "APS replacing the anchor due to it being set improperly.", "a regular ANC-placement instruction must not mask the separate groundline replacement MR");

state.poles = { PMISMATCH: { poleId: "PMISMATCH" } };
state.spans = {};
state.spanSides = {};
state.spanComms = {};
state.excelReviewIgnoredChecks = {};
state.mr = [{ poleId: "PMISMATCH", text: "Backspan to go UG S due to existing pole overloaded.\nPl riser S at HOA 18'." }];
state.excelReviewSource = {
  collection: {
    headers: ["Id", "Sequence", "Year Installed", "Low Power Attachment.display", "Drivable Access in Mid Span", "MRE Construction Type", "PLA STATUS"],
    rows: [{ Id: "PMISMATCH", Sequence: "PMISMATCH", "Year Installed": 2010, "Low Power Attachment.display": "27'", "Drivable Access in Mid Span": "no", "MRE Construction Type": "Aerial", "PLA STATUS": "Complete" }]
  },
  spans: {
    headers: ["Id", "Span Id", "Span Index", "Type", "Linked Collection.Title", "Environment"],
    rows: [
      { Id: "PMISMATCH", "Span Id": "PM-F", "Span Index": 1, Type: "Fore Span", "Linked Collection.Title": "PMISMATCH", Environment: "STREET" },
      { Id: "PMISMATCH", "Span Id": "PM-B", "Span Index": 2, Type: "Back Span", "Linked Collection.Title": "PMISMATCH", Environment: "STREET" }
    ]
  },
  spanWires: { headers: [], rows: [] },
  makeReady: {
    headers: ["Id", "Make Ready Notes"],
    rows: [{ Id: "PMISMATCH", "Make Ready Notes": "Backspan to go UG SE due to existing pole overloaded.\nPl riser S at HOA 18'8\"." }]
  },
  commTransfers: { headers: [], rows: [] }
};

output = review.runReview();
const mismatchChecks = review.reviewPole("PMISMATCH").checks.filter(item => item.section === "Make Ready");
assert.equal(mismatchChecks.filter(item => item.code === "MR_INSTRUCTION_MISMATCH").length, 2, "UG direction and riser height must remain separate paired mismatches");
assert.equal(mismatchChecks.some(item => ["MISSING_MR_INSTRUCTION", "ADDITIONAL_MR_INSTRUCTION"].includes(item.code)), false, "paired MR mismatches must not be duplicated as missing/additional results");

mismatchChecks.filter(item => item.code === "MR_INSTRUCTION_MISMATCH").forEach(item => review.setCheckIgnored(item.ignoreKey, true));
const ignoredResult = review.reviewPole("PMISMATCH");
assert.equal(ignoredResult.checks.filter(item => item.code === "MR_INSTRUCTION_MISMATCH" && item.ignored).length, 2, "ignored findings must remain visible in review details");
assert.equal(ignoredResult.finalStatus, "PASS", "ignored findings must not affect the phase status");
assert.equal(review.getSummary().errors, 0, "ignored findings must not be counted in the review summary");
const restoredKey = ignoredResult.checks.find(item => item.code === "MR_INSTRUCTION_MISMATCH").ignoreKey;
review.setCheckIgnored(restoredKey, false);
assert.equal(review.reviewPole("PMISMATCH").finalStatus, "ERROR", "restored findings must affect review status again");

state.settings = { projectProfile: "METRONET", proposedOwner: "MidAm" };
state.poles = { PMIDAM: { poleId: "PMIDAM" } };
state.spans = {};
state.spanSides = {};
state.spanComms = {};
state.mr = [];
state.excelReviewIgnoredChecks = {};
state.excelReviewSource = {
  collection: {
    headers: ["Id", "Sequence", "Owner", "Lowest Power.display"],
    rows: [{ Id: "PMIDAM", Sequence: "PMIDAM", Owner: "UTILITY > MidAm", "Lowest Power.display": "27'" }]
  },
  spans: { headers: [], rows: [] },
  spanWires: {
    headers: ["Id", "Owner", "Size", "Insulator"],
    rows: [
      { Id: "PMIDAM", Owner: "COMMUNICATION > Fiber", Size: "Fiber", Insulator: "Pin 7.5\"" },
      { Id: "PMIDAM", Owner: "UTILITY > Other", Size: "Primary > OTHER > Static", Insulator: "Single Bolt" }
    ]
  },
  equipment: {
    headers: ["Id", "Type", "Owner", "Attachment Height.display", "Bottom Height.display", "Drip Loop Height.display"],
    rows: [{ Id: "PMIDAM", Type: "Streetlight > SMALL", Owner: "UTILITY > Other", "Attachment Height.display": "", "Bottom Height.display": "", "Drip Loop Height.display": "" }]
  },
    anchorGuys: {
      headers: ["Id", "Owner", "Size"],
      rows: [
        { Id: "PMIDAM", Owner: "UTILITY > MidAm", Size: "Down > EHS 3/8" },
      { Id: "PMIDAM", Owner: "COMMUNICATION > Fiber", Size: "Down > EHS 1/2" },
      { Id: "PMIDAM", Owner: "COMMUNICATION > Proposed MNT", Size: "Down > EHS 1/4 0.250\" 6650.0 lb Strength" }
      ]
  },
  makeReady: { headers: [], rows: [] },
  commTransfers: { headers: [], rows: [] }
};

output = review.runReview();
const midAmCodes = new Set(review.reviewPole("PMIDAM").checks.map(item => item.code));
[
  "INVALID_MIDAM_COMM_INSULATOR",
  "INVALID_MIDAM_POWER_OWNER",
  "INVALID_MIDAM_PRIMARY_SIZE",
  "INVALID_MIDAM_PRIMARY_INSULATOR",
  "INVALID_MIDAM_POWER_GUY_SIZE",
  "INVALID_MIDAM_COMM_GUY_SIZE",
  "INVALID_MIDAM_STREETLIGHT_OWNER",
  "MISSING_MIDAM_STREETLIGHT_ATTACHMENT"
].forEach(code => assert.ok(midAmCodes.has(code), `expected MidAm review check ${code}`));

state.excelReviewSource.equipment = {
  headers: ["Id", "Type", "Owner", "Attachment Height.display", "Bottom Height.display", "Drip Loop Height.display"],
  rows: [{
    Id: "PMIDAM",
    Type: "Streetlight > SMALL",
    Owner: "UTILITY > MidAm",
    "Attachment Height.display": "25'",
    "Bottom Height.display": "24'",
    "Drip Loop Height.display": "23'6\""
  }]
};
review.runReview();
assert.ok(
  review.reviewPole("PMIDAM").checks.some(item => item.code === "INVALID_MIDAM_STREETLIGHT_HEIGHT"),
  "MidAm streetlights with Bottom or Drip Loop heights must fail review"
);
assert.equal(review.reviewPole("PMIDAM").checks.some(item => item.code === "INVALID_MIDAM_COMM_GUY_SIZE" && /Proposed MNT/i.test(item.actual)), false, "proposed communication guy size must not be audited as an existing communication owner");
assert.equal(midAmCodes.has("MISSING_LOW_POWER"), false, "MidAm review must accept Lowest Power.display");
assert.equal(midAmCodes.has("MISSING_YEAR_INSTALLED"), false, "MidAm review must not require Year Installed");

// The complete MidAm insulator catalog is valid for power rows, including
// every approved Pin size for Primary. Communication rows remain restricted
// to communication hardware only.
state.excelReviewSource.spanWires = {
  headers: ["Id", "Owner", "Size", "Insulator"],
  rows: [
    { Id: "PMIDAM", Owner: "COMMUNICATION > Fiber", Size: "Fiber", Insulator: "J-Hook" },
    { Id: "PMIDAM", Owner: "UTILITY > MidAm", Size: "Primary > AAC 477.0 kcm 19 strand Cosmos > Static", Insulator: "Pin 11.5\"" },
    { Id: "PMIDAM", Owner: "UTILITY > MidAm", Size: "Secondary > Triplex 2 AWG > Static", Insulator: "Post 28\"" },
    { Id: "PMIDAM", Owner: "UTILITY > MidAm", Size: "Neutral > AAAC 2 AWG 7 STRAND Ames > Static", Insulator: "Davit 60\"" }
  ]
};
state.excelReviewSource.equipment = { headers: [], rows: [] };
state.excelReviewSource.anchorGuys = { headers: [], rows: [] };
review.runReview();
const validMidAmCodes = new Set(review.reviewPole("PMIDAM").checks.map(item => item.code));
assert.equal(validMidAmCodes.has("INVALID_MIDAM_COMM_INSULATOR"), false, "MidAm J-Hook must be valid for communication");
assert.equal(validMidAmCodes.has("INVALID_MIDAM_PRIMARY_INSULATOR"), false, "MidAm Primary must allow every approved Pin");
assert.equal(validMidAmCodes.has("INVALID_MIDAM_SECONDARY_INSULATOR"), false, "MidAm Secondary must allow approved Post insulators");
assert.equal(validMidAmCodes.has("INVALID_MIDAM_NEUTRAL_INSULATOR"), false, "MidAm Neutral must allow approved Davit insulators");

state.excelReviewSource.collection = {
  headers: ["Id", "Sequence", "Owner", "Lowest Power.display"],
  rows: [{ Id: "058 14998783", Sequence: 58, Owner: "UTILITY > MidAm", "Lowest Power.display": "26'8\"" }]
};
state.excelReviewSource.spans = { headers: [], rows: [] };
state.excelReviewSource.spanWires = { headers: [], rows: [] };
state.excelReviewSource.equipment = { headers: [], rows: [] };
state.excelReviewSource.anchorGuys = { headers: [], rows: [] };
review.runReview();
let collectionChecks = review.reviewPole("058 14998783").checks;
assert.equal(collectionChecks.some(item => ["INVALID_MIDAM_SEQUENCE", "SEQUENCE_ID_MISMATCH"].includes(item.code)), false, "numeric 58 must normalize to MidAm Sequence 058");
assert.equal(collectionChecks.some(item => item.code.includes("MIDAM_COLLECTION_OWNER")), false, "UTILITY > MidAm must pass the Collection Owner rule");

state.settings = { projectProfile: "METRONET", metronetWI: "CSU", proposedOwner: "MNT" };
state.excelReviewSource.collection.rows[0] = { Id: "001 OH006466", Sequence: 1, "Lowest Power.display": "27'" };
review.runReview();
collectionChecks = review.reviewPole("001 OH006466").checks;
assert.equal(collectionChecks.some(item => ["INVALID_MIDAM_SEQUENCE", "SEQUENCE_ID_MISMATCH"].includes(item.code)), false, "CSU must validate the Sequence column as 001 without deriving it from Id");

state.settings = { projectProfile: "METRONET", proposedOwner: "MidAm" };
state.excelReviewSource.collection.rows[0] = { Id: "058 14998783", Sequence: 58, Owner: "UTILITY > MidAm", "Lowest Power.display": "26'8\"" };

state.excelReviewSource.collection.rows[0].Owner = "";
review.runReview();
collectionChecks = review.reviewPole("058 14998783").checks;
assert.ok(collectionChecks.some(item => item.code === "MISSING_MIDAM_COLLECTION_OWNER" && item.status === "ERROR"), "empty MidAm Collection Owner must error");

state.excelReviewSource.collection.rows[0].Owner = "UTILITY > Other";
review.runReview();
collectionChecks = review.reviewPole("058 14998783").checks;
assert.ok(collectionChecks.some(item => item.code === "UNEXPECTED_MIDAM_COLLECTION_OWNER" && item.status === "WARNING"), "a different MidAm Collection Owner must warn");

state.excelReviewSource.collection.rows[0] = { Id: "051B 12919312", Sequence: "51b", Owner: "UTILITY > MidAm", "Lowest Power.display": "26'8\"" };
review.runReview();
collectionChecks = review.reviewPole("051B 12919312").checks;
assert.equal(collectionChecks.some(item => ["INVALID_MIDAM_SEQUENCE", "INVALID_MIDAM_ID_SEQUENCE", "SEQUENCE_ID_MISMATCH"].includes(item.code)), false, "MidAm Sequence 51b must normalize to 051B and equal the first Id block");

state.excelReviewSource.collection.rows[0] = { Id: "058A 14998783", Sequence: 58, Owner: "UTILITY > MidAm", "Lowest Power.display": "26'8\"" };
review.runReview();
collectionChecks = review.reviewPole("058A 14998783").checks;
assert.ok(collectionChecks.some(item => item.code === "SEQUENCE_ID_MISMATCH"), "MidAm Sequence 058 must not match Id sequence 058A");

state.excelReviewSource.collection.rows[0] = { Id: "58 14998783", Sequence: 58, Owner: "UTILITY > MidAm", "Lowest Power.display": "26'8\"" };
review.runReview();
collectionChecks = review.reviewPole("58 14998783").checks;
assert.ok(collectionChecks.some(item => item.code === "INVALID_MIDAM_ID_SEQUENCE"), "the first MidAm Id block must itself contain three digits");

state.excelReviewSource.collection.rows[0] = { collectionId: "C058", Id: "058 14998783", Sequence: 58, Owner: "UTILITY > MidAm", "Lowest Power.display": "26'8\"" };
state.excelReviewSource.anchors = {
  headers: ["collectionId", "Id", "Anchor Index", "Anchor Id", "Type", "Lead Length.display", "Lead Length.provider", "Lead Length.bearing.display", "Lead Length.pitch.display", "Owner", "Guys"],
  rows: [{
    collectionId: "C058", Id: "058 14998783", "Anchor Index": 1, "Anchor Id": "A1", Type: "",
    "Lead Length.display": "7'11\"", "Lead Length.provider": "pointtopoint", "Lead Length.bearing.display": "255.5°",
    "Lead Length.pitch.display": "-18.1°", Owner: "", Guys: ""
  }]
};
review.runReview();
let anchorChecks = review.reviewPole("058 14998783").checks;
const missingAnchor = anchorChecks.find(item => item.code === "ANCHOR_MISSING_REQUIRED_DATA");
assert.ok(missingAnchor, "Anchor rows with blank required values must error");
assert.match(missingAnchor.message, /Type, Owner, Guys/, "Anchor error must identify every blank required field");

Object.assign(state.excelReviewSource.anchors.rows[0], { Type: "Single - 14\" - Soil Class 4", Owner: "UTILITY > MidAm", Guys: 1 });
review.runReview();
anchorChecks = review.reviewPole("058 14998783").checks;
assert.equal(anchorChecks.some(item => item.code === "ANCHOR_MISSING_REQUIRED_DATA"), false, "a complete Anchor row must pass the integrity audit");

// ComEd Collection Owner is a pole-level rule. This job had MidAm owners on
// later poles even though the ComEd WI requires UTILITY > Power.
state.settings = { projectProfile: "METRONET", metronetWI: "COMED", proposedOwner: "Power" };
state.poles = { "011 472051002": { poleId: "011 472051002" } };
state.spans = {};
state.spanSides = {};
state.spanComms = {};
state.mr = [];
state.excelReviewIgnoredChecks = {};
state.excelReviewSource = {
  collection: {
    headers: ["Id", "Sequence", "Owner", "Lowest Power.display"],
    rows: [{ Id: "011 472051002", Sequence: 11, Owner: "UTILITY > MidAm", "Lowest Power.display": "27'" }]
  },
  spans: { headers: [], rows: [] },
  spanWires: { headers: [], rows: [] },
  equipment: { headers: [], rows: [] },
  anchors: { headers: [], rows: [] },
  anchorGuys: { headers: [], rows: [] },
  makeReady: { headers: [], rows: [] },
  commTransfers: { headers: [], rows: [] }
};
review.runReview();
let comedCollectionChecks = review.reviewPole("011 472051002").checks;
assert.ok(comedCollectionChecks.some(item => item.code === "INVALID_COMED_COLLECTION_OWNER" && item.status === "ERROR"), "ComEd must flag a MidAm Collection Owner");
state.excelReviewSource.collection.rows[0].Owner = "UTILITY > Power";
review.runReview();
comedCollectionChecks = review.reviewPole("011 472051002").checks;
assert.equal(comedCollectionChecks.some(item => item.code === "INVALID_COMED_COLLECTION_OWNER"), false, "UTILITY > Power must pass the ComEd Collection Owner rule");

// Olsson OPPD uses its own Excel Review rules. P1 and 1 are equivalent
// sequence values, Year Installed is not required, power ownership is OPPD,
// and the approved power insulator catalog is the OPPD catalog.
state.settings = { projectProfile: "OLSSON_OPPD", proposedOwner: "Cox" };
state.poles = {
  "P1 (IPID 1035 / 172NE 40)": { poleId: "P1 (IPID 1035 / 172NE 40)" },
  "P2 (IPID 1035 / 1720 40)": { poleId: "P2 (IPID 1035 / 1720 40)" }
};
state.spans = {};
state.spanSides = {};
state.spanComms = {};
state.mr = [];
state.excelReviewSource = {
  collection: {
    headers: ["Id", "Sequence", "Low Power Attachment.display", "MRE Construction Type", "PLA STATUS"],
    rows: [
      { Id: "P1 (IPID 1035 / 172NE 40)", Sequence: 1, "Low Power Attachment.display": "27'", "MRE Construction Type": "Aerial", "PLA STATUS": "Complete" },
      { Id: "P2 (IPID 1035 / 1720 40)", Sequence: "P2", "Low Power Attachment.display": "27'", "MRE Construction Type": "Aerial", "PLA STATUS": "Complete" }
    ]
  },
  spans: { headers: [], rows: [] },
  spanWires: {
    headers: ["Id", "Owner", "Size", "Insulator"],
    rows: [
      { Id: "P1 (IPID 1035 / 172NE 40)", Owner: "UTILITY > OPPD", Size: "Primary > AAC 477.0 kcm", Insulator: 'Deadend 12.75"' },
      { Id: "P1 (IPID 1035 / 172NE 40)", Owner: "COMMUNICATION > Fiber", Size: "Fiber", Insulator: "J-Hook" }
    ]
  },
  equipment: { headers: [], rows: [] },
  anchors: { headers: [], rows: [] },
  anchorGuys: { headers: [], rows: [] },
  makeReady: { headers: [], rows: [] },
  commTransfers: { headers: [], rows: [] }
};
review.runReview();
const olssonP1Checks = review.reviewPole("P1 (IPID 1035 / 172NE 40)").checks;
const olssonCodes = new Set(olssonP1Checks.map(item => item.code));
assert.equal(olssonCodes.has("SEQUENCE_ID_MISMATCH"), false, "Olsson must treat P1 and 1 as the same sequence");
assert.equal(olssonCodes.has("MISSING_YEAR_INSTALLED"), false, "Olsson must not require Year Installed");
assert.equal(olssonCodes.has("INVALID_POWER_OWNER"), false, "Olsson must not apply the INTEC power-owner rule");
assert.equal(olssonCodes.has("INVALID_PRIMARY_INSULATOR"), false, "Olsson must use the approved OPPD power-insulator catalog");
assert.equal(olssonCodes.has("INVALID_OLSSON_POWER_OWNER"), false, "UTILITY > OPPD must be a valid Olsson power owner");
assert.equal(olssonCodes.has("INVALID_OLSSON_POWER_INSULATOR"), false, "Deadend 12.75 inch must be a valid Olsson power insulator");
assert.equal(olssonCodes.has("INVALID_OLSSON_COMM_INSULATOR"), false, "J-Hook must be a valid Olsson communication insulator");
const olssonP2Codes = new Set(review.reviewPole("P2 (IPID 1035 / 1720 40)").checks.map(item => item.code));
assert.equal(olssonP2Codes.has("SEQUENCE_ID_MISMATCH"), false, "Olsson must treat a P-prefixed sequence as its numeric sequence");

const originalOlssonId = "P1 (IPID 1035 / 172NE 40)";
state.poleIdAliases = { [originalOlssonId]: "P1-RENAMED" };
state.poles["P1-RENAMED"] = { poleId: "P1-RENAMED" };
delete state.poles[originalOlssonId];
review.runReview();
const renamedReview = review.reviewPole("P1-RENAMED");
assert.equal(renamedReview.poleId, "P1-RENAMED", "Excel Review must resolve a renamed active pole ID");
assert.equal(renamedReview.sourcePoleId, originalOlssonId, "Excel Review must retain the source workbook ID for traceability");
assert.equal(
  renamedReview.checks.some(item => item.code === "INVALID_OLSSON_COMM_INSULATOR"),
  false,
  "Excel Review must continue matching workbook wire rows to the renamed pole"
);

// A Back Span at P5 can be reciprocated by an Other row at P2 when P2's only
// Fore Span correctly points to a different pole. Do not demand a second
// Fore Span at P2 just to describe that physical back connection.
state.settings = { projectProfile: "INTEC", proposedOwner: "Wecom" };
state.poleIdAliases = {};
state.poles = Object.fromEntries(["P2", "P3", "P5", "P6"].map(poleId => [poleId, { poleId }]));
state.spans = {};
state.spanSides = {};
state.spanComms = {};
state.mr = [];
state.excelReviewSource = {
  collection: {
    headers: ["Id", "Sequence", "Year Installed", "Low Power Attachment.display", "Drivable Access in Mid Span", "MRE Construction Type", "PLA STATUS"],
    rows: ["P2", "P3", "P5", "P6"].map((Id, index) => ({
      Id, Sequence: index + 2, "Year Installed": 2010, "Low Power Attachment.display": "27'",
      "Drivable Access in Mid Span": "yes", "MRE Construction Type": "Aerial", "PLA STATUS": "Complete"
    }))
  },
  spans: {
    headers: ["Id", "Span Id", "Span Index", "Type", "Linked Collection.Title", "Environment"],
    rows: [
      { Id: "P2", "Span Id": "P2-F", "Span Index": 1, Type: "Fore Span", "Linked Collection.Title": "P3", Environment: "STREET" },
      { Id: "P2", "Span Id": "P2-O", "Span Index": 5, Type: "Other", "Linked Collection.Title": "P5", Environment: "STREET" },
      { Id: "P3", "Span Id": "P3-B", "Span Index": 2, Type: "Back Span", "Linked Collection.Title": "P2", Environment: "STREET" },
      { Id: "P5", "Span Id": "P5-B", "Span Index": 12, Type: "Back Span", "Linked Collection.Title": "P2", Environment: "STREET" },
      { Id: "P5", "Span Id": "P5-F", "Span Index": 13, Type: "Fore Span", "Linked Collection.Title": "P6", Environment: "STREET" },
      { Id: "P6", "Span Id": "P6-B", "Span Index": 14, Type: "Back Span", "Linked Collection.Title": "P5", Environment: "STREET" }
    ]
  },
  spanWires: { headers: [], rows: [] },
  equipment: { headers: [], rows: [] },
  anchors: { headers: [], rows: [] },
  anchorGuys: { headers: [], rows: [] },
  makeReady: { headers: [], rows: [] },
  commTransfers: { headers: [], rows: [] }
};
review.runReview();
assert.equal(
  review.reviewPole("P5").checks.some(item => item.code === "RECIPROCAL_SPAN_WARNING" && item.details?.some(detail => detail.spanId === "P5-B")),
  false,
  "a Back Span paired with exactly one reverse Other span must pass when the forward pole's Fore Span points elsewhere"
);
state.excelReviewSource.spans.rows = state.excelReviewSource.spans.rows.filter(row => row["Span Id"] !== "P2-O");
review.runReview();
assert.ok(
  review.reviewPole("P5").checks.some(item => item.code === "RECIPROCAL_SPAN_WARNING" && item.details?.some(detail => detail.spanId === "P5-B")),
  "a Back Span with no reverse Fore or Other span must still warn"
);
state.excelReviewSource.spans.rows.push(
  { Id: "P2", "Span Id": "P2-O", "Span Index": 5, Type: "Other", "Linked Collection.Title": "P5", Environment: "STREET" },
  { Id: "P2", "Span Id": "P2-O-2", "Span Index": 6, Type: "Other", "Linked Collection.Title": "P5", Environment: "STREET" }
);
review.runReview();
const duplicateOtherReciprocal = review.reviewPole("P5").checks.find(item => (
  item.code === "RECIPROCAL_SPAN_WARNING" && item.details?.some(detail => detail.spanId === "P5-B")
));
assert.ok(duplicateOtherReciprocal, "more than one reverse Other row must remain ambiguous and warn");
assert.match(duplicateOtherReciprocal.message, /Found 2\./, "the duplicate reciprocal warning should report both compatible reverse rows");

// Count source reads instead of wall time so a slow CI runner is reliable.
let reads = 0;
const collection = Array.from({ length: 200 }, (_, index) => ({
  get Id() { reads++; return "P" + (index + 1); }, Sequence: index + 1
}));
state.excelReviewSource = {
  collection: { headers: ["Id", "Sequence"], rows: collection },
  makeReady: { headers: ["Id", "Make Ready Notes"], rows: [{ Id: "P1", "Make Ready Notes": "Review" }] }
};
state.poles = Object.fromEntries(collection.map(({ Id }) => [Id, { poleId: Id }]));
reads = 0;
assert.equal(review.runReview().results.length, 200);
assert.ok(reads < collection.length * 10, "Collection must not be read again for each pole");
state.excelReviewSource.collection.rows = [collection[1]];
assert.equal(review.runReview().results.length, 1);
assert.equal(review.getResults()[0].poleId, "P2", "per-run indexes must not retain a previous source");
console.log("Excel Review tests passed.");
