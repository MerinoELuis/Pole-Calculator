"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const state = {
  settings: { projectProfile: "INTEC", proposedOwner: "Wecom", mrCase: "LOWER" },
  poles: {
    P1: { poleId: "P1" },
    P2: { poleId: "P2", ugActive: true, ugReason: "proposed pole overloaded" },
    P3: { poleId: "P3" }
  },
  spans: {
    OTHER: { spanId: "OTHER", fromPole: "P1", toPole: "P2", type: "Other", rawType: "Other", direction: "S" },
    BACK: { spanId: "BACK", fromPole: "P1", toPole: "P2", type: "Back Span", rawType: "Back Span", direction: "SE" },
    PROP: { spanId: "PROP", fromPole: "P1", toPole: "P3", type: "Fore Span", rawType: "Fore Span", direction: "N" }
  },
  spanSides: {
    PROP__P1: { spanId: "PROP", poleId: "P1", proposedHOA: "19'" }
  },
  spanComms: {
    A: { spanId: "PROP", poleId: "P1", owner: "CATV", ownerBase: "CATV", existingHOA: "21'6\"", transferToNewPole: true, downGuy: true },
    B: { spanId: "BACK", poleId: "P1", owner: "CATV", ownerBase: "CATV", existingHOA: "21'10\"", transferToNewPole: true },
    C: { spanId: "OTHER", poleId: "P1", owner: "Century Link Communications", ownerBase: "Century Link Communications", existingHOA: "19'10\"", transferToNewPole: true },
    D: { spanId: "BACK", poleId: "P1", owner: "Century Link Communications", ownerBase: "Century Link Communications", existingHOA: "20'2\"", transferToNewPole: true },
    E: { spanId: "PROP", poleId: "P1", owner: "Century Link Communications", ownerBase: "Century Link Communications", existingHOA: "20'6\"", transferToNewPole: true }
  },
  makeReadyReferences: [{ poleId: "P1", makeReadyNotes: "Pl riser W at HOA 18'.", raw: {} }],
  mr: []
};

const AppStore = {
  getState: () => state,
  getPoleResolution: pole => pole?.poleResolution || (pole?.ugActive ? "UG" : pole?.pcoActive ? "PCO" : "AERIAL"),
  getOwnerCanonical: row => row?.ownerCanonical || row?.ownerBase || row?.owner || "",
  getOwnerImported: row => row?.ownerImported || row?.rawOwner || row?.ownerCanonical || row?.ownerBase || row?.owner || "",
  getSpanRelation: span => span?.spanRelation || span?.type || span?.importedRelation || span?.rawType || "",
  getPole: poleId => state.poles[poleId] || null,
  getSpan: spanId => state.spans[spanId] || null,
  updateSpanField(spanId, field, value) { state.spans[spanId][field] = value; },
  getConnectedSpans: poleId => Object.values(state.spans).filter(span => span.fromPole === poleId || span.toPole === poleId),
  getOtherPoleId: (span, poleId) => span.fromPole === poleId ? span.toPole : span.fromPole,
  getSpanSidesForPole: poleId => Object.values(state.spanSides).filter(side => side.poleId === poleId),
  getSpanSidesForSpan: spanId => Object.values(state.spanSides).filter(side => side.spanId === spanId),
  getSpanSide: (spanId, poleId) => Object.values(state.spanSides).find(side => side.spanId === spanId && side.poleId === poleId) || null,
  getSpanCommsForPole: poleId => Object.values(state.spanComms).filter(row => row.poleId === poleId),
  getSpanCommsForSpan: spanId => Object.values(state.spanComms).filter(row => row.spanId === spanId)
};

const sandbox = { window: { AppStore, Calculations: { getPoleInsetDetails: () => ({ direction: "E" }) } }, console, Set, Map };
const heightPath = path.join(__dirname, "..", "js", "domain", "height-math.js");
const mrPath = path.join(__dirname, "..", "js", "rules", "mr-logic.js");
vm.runInNewContext(fs.readFileSync(heightPath, "utf8"), sandbox, { filename: heightPath });
vm.runInNewContext(fs.readFileSync(mrPath, "utf8"), sandbox, { filename: mrPath });

assert.deepEqual(JSON.parse(JSON.stringify(sandbox.window.MRLogic.commTransfersForPole("P1"))), [
  { owner: "CATV", height: 262 },
  { owner: "CATV", height: 258 },
  { owner: "TELCO", height: 246 },
  { owner: "TELCO", height: 242 },
  { owner: "TELCO", height: 238 }
], "INTEC exports each transfer height in pole order");

const defaultUGTemplate = sandbox.window.MRLogic.getEditableUGTemplate(state.poles.P2);
assert.equal(defaultUGTemplate.split("\n").length, 6, "the UG editor must start with all six template lines");
assert.match(defaultUGTemplate, /^Unable to attach due to proposed pole overloaded\./, "legacy UG Reason must populate the first template line");

sandbox.window.MRLogic.generateMRForPole("P1");
const p1Text = state.mr.find(item => item.poleId === "P1").text;
assert.match(p1Text, /Backspan to go UG SE due to on adj pole proposed pole overloaded\./);
assert.match(p1Text, /Pl riser W at HOA 18'\./);
assert.equal(sandbox.window.MRLogic.isANCEnabled("P1"), true, "INTEC must auto-enable ANC on the aerial pole adjacent to UG");
assert.match(p1Text, /Pl new ANC 7' SE and pl new DG at HOA 19'\./i, "INTEC adjacent UG must aim the automatic ANC toward the adjacent UG pole without an ANC size");
assert.match(p1Text, /Transfer CATV to new pole at HOA 21'6" and 21'10" with DG\./);
assert.match(p1Text, /Transfer CTL to new pole at HOA 19'10", 20'2" and 20'6"\./);
assert.ok(p1Text.indexOf("Transfer CATV") < p1Text.indexOf("Transfer CTL"), "transfer groups must follow the pole from highest to lowest comm");
assert.equal(p1Text.trim().split("\n").at(-1), "Pl riser W at HOA 18'.", "riser must be final and use the imported IO direction");
state.spanSides.PROP__P1.proposedHOA = "30'";
assert.equal(sandbox.window.MRLogic.getEffectiveANCDistance("P1"), "10'", "automatic ANC distance must be one-third of Proposed");
state.spanSides.PROP__P1.proposedHOA = "28'10\"";
assert.equal(sandbox.window.MRLogic.getEffectiveANCDistance("P1"), "10'", "automatic ANC distance must round one-third up to the next whole foot");
state.spanSides.PROP__P1.proposedHOA = "19'";
assert.equal(sandbox.window.MRLogic.getEffectiveANCDGHOA("P1"), "19'", "ANC DG HOA must default to Proposed when no manual DG HOA is entered");

state.poles.P1.ancActive = true;
state.poles.P1.ancSize = "8\"";
state.poles.P1.ancDistance = "15'";
state.poles.P1.ancDistanceManual = true;
state.poles.P1.ancDirection = "W";
state.poles.P1.ancDirectionManual = false;
state.poles.P1.dgHoa = "22'2\"";
sandbox.window.MRLogic.generateMRForPole("P1");
assert.match(state.mr.find(item => item.poleId === "P1").text, /Pl new ANC 15' W and pl new DG at HOA 22'2"\./i, "an active ANC must use a populated direction even if an older save missed its manual marker");
state.poles.P1.ancDirection = "N";
state.poles.P1.ancDirectionManual = true;
sandbox.window.MRLogic.generateMRForPole("P1");
assert.match(state.mr.find(item => item.poleId === "P1").text, /Pl new ANC 15' N and pl new DG at HOA 22'2"\./i, "INTEC ANC action must generate the configured anchor and DG MR without an ANC size");
state.poles.P1.ancDirection = "NW";
sandbox.window.MRLogic.generateMRForPole("P1");
assert.match(state.mr.find(item => item.poleId === "P1").text, /Pl new ANC 15' NW and pl new DG at HOA 22'2"\./i, "INTEC ANC action must preserve a manually selected diagonal direction");
state.poles.P1.metadata = {
  proposedANCs: [
    { ancSize: '10"', ancDistance: "18'", ancDirection: "E", dgHoa: "21'" },
    { ancSize: '8"', ancDistance: "", ancDirection: "S", dgHoa: "" },
    { ancSize: '8"', ancDistance: "", ancDirection: "", dgHoa: "" }
  ]
};
sandbox.window.MRLogic.generateMRForPole("P1");
const multipleANCText = state.mr.find(item => item.poleId === "P1").text;
const configuredANCInstructions = multipleANCText.split(/\r?\n/).filter(line => /\bANC\b.*\bDG AT HOA\b/i.test(line));
assert.equal(configuredANCInstructions.length, 3, "the original ANC and each complete additional ANC should produce a separate MR line");
assert.match(multipleANCText, /Pl new ANC 18' E and pl new DG at HOA 21'\./i, "additional ANC values should be independent from the original ANC");
assert.match(multipleANCText, /Pl new ANC 7' S and pl new DG at HOA 19'\./i, "blank additional ANC distance and DG HOA should use the same defaults as the original action");
assert.doesNotMatch(multipleANCText, /Pl new ANC .*\s\s+and pl new DG/i, "an additional ANC without a direction should not create an incomplete MR line");
assert.deepEqual(JSON.parse(JSON.stringify(sandbox.window.MRLogic.getEffectiveAdditionalANCs("P1"))).slice(0, 2), [
  { direction: "E", distance: "18'", dgHoa: "21'" },
  { direction: "S", distance: "7'", dgHoa: "19'" }
], "AutoProposed must receive the additional ANC values shown in Make Ready");
state.poles.P1.metadata = {};
state.poles.P1.ancActive = null;
state.poles.P1.ancDirection = "";
state.poles.P1.ancDirectionManual = false;
state.poles.P1.dgHoa = "";
state.poles.P1.ancDistanceManual = false;

state.spans.SLACK = { spanId: "SLACK", fromPole: "P1", toPole: "P3", type: "Fore Span", rawType: "Fore Span", direction: "E" };
state.spanSides.SLACK__P1 = { spanId: "SLACK", poleId: "P1", isSlack: true };
sandbox.window.MRLogic.generateMRForPole("P1");
assert.match(state.mr.find(item => item.poleId === "P1").text, /Proposed slack span E\./, "INTEC Slack must generate the lowercase MR instruction");
state.spanSides.SLACK__P3 = { spanId: "SLACK", poleId: "P3", isSlack: false };
sandbox.window.MRLogic.generateMRForPole("P3");
assert.match(state.mr.find(item => item.poleId === "P3").text, /Proposed slack span W\./, "the opposite end of a Slack span must use the reversed physical direction");
delete state.spanSides.SLACK__P3;
state.spanSides.PROP__P1.isSlack = true;
sandbox.window.MRLogic.generateMRForPole("P1");
const combinedSlackText = state.mr.find(item => item.poleId === "P1").text;
assert.match(combinedSlackText, /Proposed slack span (?:E and N|N and E)\./, "multiple Slack spans must be combined into one MR line");
assert.equal(combinedSlackText.split(/\r?\n/).filter(line => /Proposed slack span/i.test(line)).length, 1, "combined Slack directions must not generate duplicate MR lines");
state.spanSides.PROP__P1.isSlack = false;
state.spanSides.SLACK__P1.isSlack = false;
sandbox.window.MRLogic.generateMRForPole("P1");
assert.doesNotMatch(state.mr.find(item => item.poleId === "P1").text, /Proposed slack span E\./, "turning Slack off must remove its MR instruction");

state.settings = { projectProfile: "METRONET", mrTemplate: "METRONET", proposedOwner: "MidAm", mrCase: "UPPER" };
state.spanSides.SLACK__P1.isSlack = true;
sandbox.window.MRLogic.generateMRForPole("P1");
assert.match(state.mr.find(item => item.poleId === "P1").text, /PL NEW SLACK SPAN E\./, "Metronet MidAm Slack must generate the MidAm instruction");
state.spanSides.SLACK__P1.isSlack = false;
sandbox.window.MRLogic.generateMRForPole("P1");
assert.doesNotMatch(state.mr.find(item => item.poleId === "P1").text, /PL NEW SLACK SPAN E\./, "turning MidAm Slack off must remove its MR instruction");
state.settings = { projectProfile: "INTEC", proposedOwner: "Wecom", mrCase: "LOWER" };

state.spanComms.MOVE = {
  spanId: "PROP",
  poleId: "P1",
  owner: "Cable One, Prescott",
  ownerBase: "Cable One, Prescott",
  existingHOA: "22'6\"",
  existingHOAChange: "21'",
  transferToNewPole: false,
  serviceDrop: false,
  downGuy: false
};
state.spanComms.MOVE_DUPLICATE = {
  spanId: "OTHER",
  poleId: "P1",
  owner: "Cable One, Prescott",
  ownerBase: "Cable One, Prescott",
  existingHOA: "22’6”",
  existingHOAChange: "21’",
  transferToNewPole: false,
  serviceDrop: false,
  downGuy: false
};
sandbox.window.MRLogic.generateMRForPole("P1");
const movementText = state.mr.find(item => item.poleId === "P1").text;
assert.match(
  movementText,
  /At HOA 22'6\" lower Cable One to HOA 21'\./,
  "an HOA Change must produce a regular comm movement in MR"
);
assert.equal(
  movementText.split("\n").filter(line => /lower Cable One to HOA 21'\./i.test(line)).length,
  1,
  "the same movement must be emitted only once when source rows use different quote characters"
);
state.spanComms.OTHER_HOA_MOVE = {
  spanId: "PROP",
  poleId: "P1",
  owner: "Other HOA Cable",
  ownerBase: "Other HOA Cable",
  existingHOA: "20'",
  existingHOAChange: "",
  otherHOA: "18'6\"",
  transferToNewPole: false,
  serviceDrop: false,
  downGuy: false
};
sandbox.window.MRLogic.generateMRForPole("P1");
assert.match(
  state.mr.find(item => item.poleId === "P1").text,
  /At HOA 20' lower Other HOA Cable to HOA 18'6"\./,
  "Other HOA must be the movement target used by MR generation"
);
state.spanSides.PROP__P1.clearanceMSReason = "LOW_POWER";
state.spanSides.PROP__P1.clearanceMSIssue = true;
sandbox.window.MRLogic.generateMRForPole("P1");
const orderedEnsureText = state.mr.find(item => item.poleId === "P1").text;
assert.ok(
  orderedEnsureText.indexOf("Transfer CATV") < orderedEnsureText.indexOf('Ensure min 30"'),
  "Ensure must follow communication movements"
);
assert.ok(
  orderedEnsureText.indexOf('Ensure min 30"') < orderedEnsureText.indexOf("Attach Wecom"),
  "Ensure must precede the new attachment instruction"
);
state.spans.ENSURE2 = { spanId: "ENSURE2", fromPole: "P1", toPole: "P3", type: "Fore Span", rawType: "Fore Span", direction: "S" };
state.spanSides.ENSURE2__P1 = {
  spanId: "ENSURE2",
  poleId: "P1",
  proposedHOA: "20'",
  clearanceMSReason: "LOW_POWER",
  clearanceMSIssue: true
};
sandbox.window.MRLogic.generateMRForPole("P1");
assert.match(
  state.mr.find(item => item.poleId === "P1").text,
  /Ensure min 30" to low power at midspan N and S\./,
  "INTEC must combine Ensure directions when multiple spans need the adjustment"
);
state.spanSides.ENSURE2__P1.clearanceMSReason = "";
state.spanSides.ENSURE2__P1.clearanceMSIssue = false;
sandbox.window.MRLogic.generateMRForPole("P1");
assert.match(
  state.mr.find(item => item.poleId === "P1").text,
  /Ensure min 30" to low power at midspan N\./,
  "INTEC must identify the only affected direction when another proposed span is clear"
);
assert.doesNotMatch(
  state.mr.find(item => item.poleId === "P1").text,
  /Ensure min 30" to low power at midspan N and S\./,
  "INTEC must not list a direction that does not need Ensure"
);
delete state.spanSides.ENSURE2__P1;
delete state.spans.ENSURE2;
state.spanSides.PROP__P1.clearanceMSReason = "";
state.spanSides.PROP__P1.clearanceMSIssue = false;
state.spanComms.MOVE.mr = "Review attachment and maintain existing route.";
sandbox.window.MRLogic.generateMRForPole("P1");
const customMovementText = state.mr.find(item => item.poleId === "P1").text;
assert.match(customMovementText, /Review attachment and maintain existing route\./);
assert.match(
  customMovementText,
  /At HOA 22'6\" lower Cable One to HOA 21'\./,
  "an imported custom MR note must not hide its HOA movement"
);

state.spanComms.WECOM_MOVE = {
  spanId: "PROP",
  poleId: "P1",
  owner: "COMMUNICATION > Wecom Inc",
  ownerBase: "COMMUNICATION > Wecom Inc",
  existingHOA: "23'6\"",
  existingHOAChange: "23'",
  transferToNewPole: false,
  serviceDrop: false,
  downGuy: false
};
sandbox.window.MRLogic.generateMRForPole("P1");
const normalizedOwnerMR = state.mr.find(item => item.poleId === "P1").text;
assert.match(normalizedOwnerMR, /lower Wecom to HOA 23'\./, "MR movement owners must omit the Inc suffix");
assert.doesNotMatch(normalizedOwnerMR, /Wecom Inc/, "MR text must not include the Wecom Inc suffix");
delete state.spanComms.WECOM_MOVE;
delete state.spanComms.MOVE;
delete state.spanComms.MOVE_DUPLICATE;

state.settings.showServiceDrop = false;
state.spanComms.DROP = {
  spanId: "PROP",
  poleId: "P1",
  owner: "DropCo",
  ownerBase: "DropCo",
  existingHOA: "18'",
  existingHOAChange: "17'",
  serviceDrop: true,
  transferToNewPole: true,
  resagServiceDrop: true
};
sandbox.window.MRLogic.generateMRForPole("P1");
const noDropMR = state.mr.find(item => item.poleId === "P1")?.text || "";
assert.doesNotMatch(noDropMR, /DropCo|Re-sag/i, "disabled service drops must not generate movement or re-sag MR");
delete state.spanComms.DROP;
state.settings.showServiceDrop = true;

state.makeReadyReferences = [];
sandbox.window.MRLogic.generateMRForPole("P1");
let generatedWithoutDirection = state.mr.find(item => item.poleId === "P1").text;
assert.match(generatedWithoutDirection, /Pl riser SE at HOA 18'\./, "a Back Span riser must use the UG span direction");
assert.equal(generatedWithoutDirection.trim().split("\n").at(-1), "Pl riser SE at HOA 18'.", "the defaulted riser must remain the final instruction");
assert.equal(sandbox.window.MRLogic.getDefaultRiserDirection("Forespan", "SE"), "SE", "Fore Span keeps the span direction");
assert.equal(sandbox.window.MRLogic.getDefaultRiserDirection("Backspan", "SE"), "SE", "Back Span also keeps the UG span direction");
assert.equal(sandbox.window.MRLogic.getDefaultRiserDirection("Otherspan", "SE"), "", "Other Span remains pending for manual review");

state.poles.P1.riserActive = false;
sandbox.window.MRLogic.generateMRForPole("P1");
assert.doesNotMatch(state.mr.find(item => item.poleId === "P1").text, /Pl riser/i, "the Riser action can suppress the automatic Back Span riser");

state.poles.P1.riserActive = true;
state.poles.P1.ugRiserDirection = "E";
sandbox.window.MRLogic.generateMRForPole("P1");
const generatedWithOverride = state.mr.find(item => item.poleId === "P1").text;
assert.match(generatedWithOverride, /Pl riser E at HOA 18'\./, "the editable riser direction must override a missing imported direction");
assert.equal(generatedWithOverride.trim().split("\n").at(-1), "Pl riser E at HOA 18'.", "the edited riser must remain the final instruction");

state.poles.P1.ugRiserDirection = "";
state.poles.P2.ugActive = false;
state.poles.P3.ugActive = false;
sandbox.window.MRLogic.generateMRForPole("P1");
const foreSpanRiser = state.mr.find(item => item.poleId === "P1").text;
assert.doesNotMatch(foreSpanRiser, /to go UG/i, "manual Riser must not require or invent an adjacent UG instruction");
assert.equal(foreSpanRiser.trim().split("\n").at(-1), "Pl riser N at HOA 18'.", "a manually enabled Riser must use the primary Proposed span direction");
state.poles.P1.riserActive = null;
state.poles.P3.ugActive = true;
sandbox.window.MRLogic.generateMRForPole("P1");
const automaticForeSpanRiser = state.mr.find(item => item.poleId === "P1").text;
assert.doesNotMatch(automaticForeSpanRiser, /Forespan to go UG/i, "an adjacent UG without a specific reason must not export a placeholder relation instruction");
assert.equal(automaticForeSpanRiser.trim().split("\n").at(-1), "Pl riser N at HOA 18'.", "Fore Span toward an adjacent UG pole must receive an automatic riser");
state.poles.P3.ugActive = false;
state.poles.P2.ugActive = true;
state.poles.P1.riserActive = true;
state.poles.P1.ugRiserDirection = "E";

state.poles.P2.ugMRText = [
  "Unable to attach due to red tag.",
  "Red tag",
  "Inability to place ANC"
].join("\n");
const ugChangePoleIds = sandbox.window.MRLogic.generateMRForUGChange("P2");
assert.ok(ugChangePoleIds.includes("P1"), "editing UG MR must include the adjacent previous pole");
assert.match(
  state.mr.find(item => item.poleId === "P1").text,
  /Backspan to go UG SE due to on adj pole red tag\./,
  "connected UG instructions must extract only the reason from the editable template"
);

state.poles.P1.ugActive = true;
sandbox.window.MRLogic.generateMRForPole("P1");
assert.doesNotMatch(state.mr.find(item => item.poleId === "P1").text, /Pl riser/i, "Riser must be disabled on the pole's own UG replacement MR");
assert.equal(sandbox.window.MRLogic.isRiserAvailable("P1"), false, "Riser control must be unavailable while the pole is UG");
state.poles.P1.ugActive = false;
state.poles.P1.pcoActive = true;
const defaultPCOTemplate = sandbox.window.MRLogic.getEditablePCOTemplate(state.poles.P1);
assert.equal(defaultPCOTemplate.split("\n").length, 2, "the INTEC PCO editor must start with both replacement options");
state.poles.P1.pcoMRText = "Replace pole due to CATV overload.\nTransfer CATV to new pole.";
sandbox.window.MRLogic.generateMRForPole("P1");
assert.equal(
  state.mr.find(item => item.poleId === "P1").text,
  "Replace pole due to CATV overload.\nTransfer CATV to new pole.",
  "PCO Make Ready must use the operator-edited multiline text"
);
assert.doesNotMatch(state.mr.find(item => item.poleId === "P1").text, /Pl riser/i, "Riser must be disabled on the pole's own PCO replacement MR");
assert.equal(sandbox.window.MRLogic.isRiserAvailable("P1"), false, "Riser control must be unavailable while the pole is PCO");
state.poles.P1.pcoActive = false;

state.poles.P1.ugActive = true;
state.poles.P1.ugSpanId = "PROP";
state.poles.P1.ugReason = "Red tag";
state.spans.OTHER_REVERSE = { spanId: "OTHER_REVERSE", fromPole: "P2", toPole: "P1", type: "Other", rawType: "Other", direction: "N" };
const ugSpanOptions = sandbox.window.MRLogic.getUGSpanOptions("P1");
assert.ok(ugSpanOptions.some(option => option.spanId === "PROP" && option.relation === "Forespan" && option.direction === "N"), "INTEC UG selector must expose the connected Fore Span and its direction");
assert.equal(ugSpanOptions.filter(option => option.otherPoleId === "P2" && option.direction === "S" && option.relation === "Otherspan").length, 1, "UG selector must collapse reciprocal rows to the row owned by the current pole");
assert.equal(ugSpanOptions.find(option => option.otherPoleId === "P2" && option.direction === "S" && option.relation === "Otherspan").spanId, "OTHER", "UG selector must prefer the current pole's span record");
delete state.spans.OTHER_REVERSE;
sandbox.window.MRLogic.generateMRForPole("P1");
assert.equal(
  state.mr.find(item => item.poleId === "P1").text,
  [
    "Forespan to go UG N due to Red tag.",
    "Red tag",
    "TDU Replace required",
    "PCO neutral (inclusive of triplex/quadruplexes as noted above) exceeds 26'9\"",
    "inability to place ANC"
  ].join("\n"),
  "a selected INTEC UG span must generate an editable directed MR template"
);
state.poles.P1.ugSpanMRSpanId = "PROP";
state.poles.P1.ugSpanMRText = "Forespan to go UG N due to custom reason.\nRed tag";
sandbox.window.MRLogic.generateMRForPole("P1");
assert.equal(state.mr.find(item => item.poleId === "P1").text, state.poles.P1.ugSpanMRText, "the selected-span UG MR must preserve manual edits");
state.poles.P1.ugSpanMRText = "";
state.poles.P1.ugSpanId = "ALL";
sandbox.window.MRLogic.generateMRForPole("P1");
assert.equal(state.mr.find(item => item.poleId === "P1").text.split("\n").length, 6, "INTEC UG All must retain the six-line replacement template");
state.poles.P1.ugActive = false;

state.spans.PROP.ugActive = true;
state.spans.PROP.ugSourcePoleId = "P1";
state.spans.PROP.ugReason = "";
state.spans.BACK.ugActive = true;
state.spans.BACK.ugSourcePoleId = "P1";
state.spans.BACK.ugReason = "";
const sharedSpanUGTemplate = sandbox.window.MRLogic.getUGSpanMRTemplate("P1", ["PROP", "BACK"]);
assert.equal(sharedSpanUGTemplate, [
  "Forespan to go UG N due to [insert reason].",
  "Backspan to go UG SE due to [insert reason]."
].join("\n"), "multiple selected spans should populate one shared text box with directed placeholder lines");
const editedSharedSpanUGTemplate = [
  "Forespan to go UG N due to cutout clearance.",
  "Backspan to go UG SE due to equipment conflict."
].join("\n");
assert.deepEqual(
  Array.from(sandbox.window.MRLogic.updateUGSpanReasonsFromMRText("P1", editedSharedSpanUGTemplate)),
  ["BACK", "PROP"],
  "editing the shared span Make Ready box should update every selected span reason"
);
assert.equal(state.spans.PROP.ugReason, "cutout clearance");
assert.equal(state.spans.BACK.ugReason, "equipment conflict");
state.poles.P1.ugSpanMRText = editedSharedSpanUGTemplate;
sandbox.window.MRLogic.generateMRForPole("P1");
assert.ok(
  state.mr.find(item => item.poleId === "P1").text.includes(editedSharedSpanUGTemplate),
  "the selecting pole should use its single editable Make Ready box for all selected spans"
);
sandbox.window.MRLogic.generateMRForPole("P3");
assert.match(
  state.mr.find(item => item.poleId === "P3").text,
  /Backspan to go UG S due to cutout clearance\./,
  "the far pole should receive the direction-reversed instruction using the edited shared reason"
);
state.poles.P1.ugSpanMRText = "";
state.spans.PROP.ugActive = false;
state.spans.PROP.ugSourcePoleId = "";
state.spans.PROP.ugReason = "";
state.spans.BACK.ugActive = false;
state.spans.BACK.ugSourcePoleId = "";
state.spans.BACK.ugReason = "";

state.poles.P1.poleInsetActive = true;
state.poles.P1.poleInsetReason = "OVERLOADED";
sandbox.window.MRLogic.generateMRForPole("P1");
assert.equal(
  state.mr.find(item => item.poleId === "P1").text.split("\n")[0],
  "Pole overloaded unless comm inset pole placed at midspan to reduce span length E.",
  "Pole Inset must generate the overloaded Make Ready wording"
);
state.poles.P1.poleInsetReason = "FAILING_CLEARANCES";
sandbox.window.MRLogic.generateMRForPole("P1");
assert.equal(
  state.mr.find(item => item.poleId === "P1").text.split("\n")[0],
  "Pole failing clearances unless comm inset pole placed at midspan to reduce span length E.",
  "Pole Inset must generate the failing-clearances Make Ready wording"
);
state.poles.P1.poleInsetActive = false;
state.settings = { projectProfile: "METRONET", proposedOwner: "MidAm", mrCase: "UPPER" };
state.poles.P1.poleInsetActive = true;
sandbox.window.MRLogic.generateMRForPole("P1");
assert.doesNotMatch(
  state.mr.find(item => item.poleId === "P1").text,
  /^Pole (?:overloaded|failing clearances)/im,
  "Metronet/MidAm must not generate Pole Inset Make Ready"
);
state.poles.P1.poleInsetActive = false;
state.poles.P1.ugActive = true;
state.poles.P1.ugMRText = "FORESPAN GOING UG DUE TO [CLEARANCE VIOLATION].";
state.poles.P1.riserActive = null;
state.poles.P1.ugRiserDirection = "W";
sandbox.window.MRLogic.generateMRForPole("P1");
const metronetUGText = state.mr.find(item => item.poleId === "P1").text;
assert.match(metronetUGText, /FORESPAN GOING UG/i, "MidAm must preserve the Fore Span UG instruction");
assert.match(metronetUGText, /PL NEW 8" ANC 15' W AND PL NEW DG AT HOA 19'\./i, "MidAm UG must include the detailed ANC/DG instruction");
assert.match(metronetUGText, /PL NEW RISER FOR UG TRANSFER W\./i, "MidAm Fore Span UG must include the correctly directed riser");
state.poles.P1.ugActive = false;
state.poles.P1.ugMRText = "";
state.poles.P1.ugRiserDirection = "";
state.poles.P2.ugActive = true;
state.poles.P2.ugMRText = "";
state.poles.P1.riserActive = null;
sandbox.window.MRLogic.generateMRForPole("P1");
const incompleteMetronetAdjacentText = state.mr.find(item => item.poleId === "P1").text;
assert.match(incompleteMetronetAdjacentText, /BACKSPAN GOING UG SE DUE TO ON ADJ POLE \[CLEARANCE VIOLATION \/ INSERT OTHER REASON\]/i, "MidAm must show an incomplete adjacent UG MR before the reason is edited");
assert.match(incompleteMetronetAdjacentText, /PL NEW RISER FOR UG TRANSFER SE\./i, "Incomplete adjacent UG MR must still show the riser action");
state.poles.P2.ugMRText = "BACKSPAN GOING UG DUE TO CLEARANCE VIOLATION.";
state.poles.P1.ugRiserDirection = "NE";
state.poles.P1.metadata = { powerEquipment: [{ category: "STREETLIGHT", actionActive: true }] };
state.poles.P1.ancDirection = "E";
state.poles.P1.ancDirectionManual = true;
state.spanSides.BACK__P1 = { spanId: "BACK", poleId: "P1", proposedHOA: "23'", notes: "8\" ANC 15' E" };
sandbox.window.MRLogic.generateMRForPole("P1");
const metronetAdjacentUGText = state.mr.find(item => item.poleId === "P1").text;
assert.equal(sandbox.window.MRLogic.isANCEnabled("P1"), true, "MidAm ANC must auto-enable for a connected UG transfer");
assert.match(metronetAdjacentUGText, /BACKSPAN GOING UG SE DUE TO ON ADJ POLE CLEARANCE VIOLATION/i, "MidAm adjacent UG must use the local Back Span relation and direction");
assert.match(metronetAdjacentUGText, /PL NEW 8" ANC 15' E AND PL NEW DG AT HOA 23'\./i, "MidAm adjacent UG must use the detailed ANC/DG instruction");
assert.match(metronetAdjacentUGText, /PL NEW RISER FOR UG TRANSFER NE\./i, "MidAm adjacent UG must honor the selected riser direction");
assert.ok(metronetAdjacentUGText.indexOf("MNT GROUND STREETLIGHT") < metronetAdjacentUGText.indexOf("PL NEW 8"), "MidAm streetlight must precede ANC");
assert.ok(metronetAdjacentUGText.indexOf("PL NEW 8") < metronetAdjacentUGText.indexOf("PL NEW RISER"), "MidAm ANC must precede the riser");
state.poles.P1.ancActive = false;
state.poles.P1.riserActive = false;
sandbox.window.MRLogic.generateMRForPole("P1");
const disabledMidamText = state.mr.find(item => item.poleId === "P1").text;
assert.doesNotMatch(disabledMidamText, /PL NEW .*ANC|PL NEW RISER FOR UG TRANSFER/i, "Turning off ANC and Riser must remove both MidAm MR lines");
state.poles.P1.ancActive = null;
state.poles.P1.riserActive = null;
state.poles.P1.ancActive = true;
state.poles.P1.ancSize = "8\"";
state.poles.P1.ancDistance = "15'";
state.poles.P1.ancDistanceManual = true;
state.poles.P1.ancDirection = "E";
state.poles.P1.dgHoa = "23'";
state.poles.P1.ohgActive = true;
state.poles.P1.ohgDirection = "W";
state.poles.P1.ohgHoa = "24'";
sandbox.window.MRLogic.generateMRForPole("P1");
const configuredMidamText = state.mr.find(item => item.poleId === "P1").text;
assert.match(configuredMidamText, /PL NEW 8" ANC 15' E AND PL NEW DG AT HOA 23'\./i, "ANC action must use its editable fields");
assert.match(configuredMidamText, /PL NEW OHG W AT HOA 24' AND PL DG ON W POLE\./i, "OHG action must use its editable fields");
state.poles.P2.ugActive = true;
state.poles.P2.ugMRText = [
  "Unable to attach due to red tag.",
  "Red tag",
  "Inability to place ANC"
].join("\n");
state.poles.P1.ugRiserDirection = "";
delete state.poles.P1.metadata;
delete state.spanSides.BACK__P1;
delete state.poles.P1.ancActive;
delete state.poles.P1.ohgActive;
state.settings = { projectProfile: "INTEC", proposedOwner: "Wecom", mrCase: "LOWER" };

state.spanSides.OTHER__P1 = { spanId: "OTHER", poleId: "P1", proposedHOA: "22'6\"" };
state.spanComms.OVERLASH_MESSENGER = {
  spanId: "OTHER",
  poleId: "P1",
  owner: "COMMUNICATION > Wecom Inc",
  rawOwner: "COMMUNICATION > Wecom Inc",
  existingHOA: "22'6\"",
  size: "Telco Bundles > 0.5\" Communication Bundle Msgr:0.242\""
};
state.makeReadyReferences = [{
  poleId: "P2",
  attachmentType: "Overlash",
  attachmentSizeRaw: "72CT Fiber (N)",
  attachmentDirectionTokens: ["N"]
}];
state.spanSides.BACK__P1 = { spanId: "BACK", poleId: "P1", proposedHOA: "24'8\"" };
state.spanComms.OVERLASH_BACK_MESSENGER = {
  spanId: "BACK",
  poleId: "P1",
  owner: "COMMUNICATION > Wecom Inc",
  rawOwner: "COMMUNICATION > Wecom Inc",
  existingHOA: "24'8\"",
  size: "Telco Bundles > 0.5\" Communication Bundle Msgr:0.242\""
};
state.makeReadyReferences.push({
  poleId: "P2",
  attachmentType: "Overlash",
  attachmentSizeRaw: "72CT Fiber (N)",
  attachmentDirectionTokens: []
});
sandbox.window.MRLogic.generateMRForPole("P1");
const mixedNewOverlashMR = state.mr.find(item => item.poleId === "P1").text;
assert.doesNotMatch(mixedNewOverlashMR, /Overlash Wecom/i, "automatic Overlash MR must stay suppressed at every pole for now");
assert.match(mixedNewOverlashMR, /Attach Wecom at HOA 19'\./, "a New proposal must still generate its Attach MR on the same pole");
assert.doesNotMatch(mixedNewOverlashMR, /^Attach Wecom at HOA .*22'6"/m, "Overlash must not be merged into the New Attach instruction");
assert.deepEqual(
  Array.from(sandbox.window.MRLogic.generateOverlashMRForPole("P1")),
  [],
  "the Overlash MR helper must remain disabled while its matching logic is being fixed"
);
assert.deepEqual(
  Array.from(sandbox.window.MRLogic.generateOverlashMRForPole("P2")),
  [],
  "the Overlash MR helper must stay disabled for all poles"
);
delete state.spanComms.OVERLASH_MESSENGER;
delete state.spanComms.OVERLASH_BACK_MESSENGER;
delete state.spanSides.OTHER__P1;
delete state.spanSides.BACK__P1;
state.settings = { projectProfile: "INTEC", proposedOwner: "Wecom", mrCase: "LOWER" };

sandbox.window.MRLogic.generateMRForPole("P2");
assert.equal(state.mr.find(item => item.poleId === "P2").text, [
  "Unable to attach due to red tag.",
  "Red tag",
  "Inability to place ANC"
].join("\n"));

state.settings = { projectProfile: "METRONET", metronetWI: "CSU", proposedOwner: "MNT", mrCase: "UPPER" };
state.poles.P2.ugMRText = "";
sandbox.window.MRLogic.generateMRForPole("P2");
assert.equal(
  state.mr.find(item => item.poleId === "P2").text,
  "SUGGEST GOING UG DUE TO [CLEARANCE VIOLATION / 500FT/1500FT AERIAL REQUIREMENT].",
  "Metronet UG must use the editable CSU/MetroNet template"
);
state.poles.P2.ugMRText = "CUSTOM CSU UG INSTRUCTION.";
sandbox.window.MRLogic.generateMRForPole("P2");
assert.equal(state.mr.find(item => item.poleId === "P2").text, "CUSTOM CSU UG INSTRUCTION.", "Metronet UG text must be editable");
state.poles.P2.ugMRText = "";
state.poles.P2.ugActive = true;
state.poles.P1.riserActive = true;
state.poles.P1.ugActive = false;
sandbox.window.MRLogic.generateMRForPole("P1");
assert.match(state.mr.find(item => item.poleId === "P1").text, /PL NEW RISER FOR UG TRANSFER SE\./, "Metronet must show the incomplete UG transfer Riser MR when no UG reason is available");

// Case 2: only one physical span goes UG. The pole remains aerial, the
// affected relation gets its own reason and transfer riser, and ANC is not
// inferred from the span-level decision.
state.poles.P2.ugActive = false;
state.poles.P1.riserActive = null;
state.poles.P1.ugRiserDirection = "";
state.spans.PROP.ugActive = true;
state.spans.PROP.ugReason = "CLEARANCE VIOLATION";
sandbox.window.MRLogic.generateMRForPole("P1");
const caseTwoText = state.mr.find(item => item.poleId === "P1").text;
assert.match(caseTwoText, /FORESPAN GOING UG N DUE TO CLEARANCE VIOLATION\./, "Case 2 must use a direction-specific span-owned Fore Span UG instruction");
assert.match(caseTwoText, /PL NEW RISER FOR UG TRANSFER N\./, "Case 2 must use the affected span direction for the transfer riser");
assert.doesNotMatch(caseTwoText, /PL NEW .*ANC/i, "Case 2 must not auto-add ANC");
state.spans.BACK_E = { spanId: "BACK_E", fromPole: "P1", toPole: "P2", type: "Back Span", rawType: "Back Span", direction: "E", ugActive: true, ugReason: "TDU REPLACE REQUIRED" };
sandbox.window.MRLogic.generateMRForPole("P1");
const multipleSpanUGText = state.mr.find(item => item.poleId === "P1").text;
assert.match(multipleSpanUGText, /FORESPAN GOING UG N DUE TO CLEARANCE VIOLATION\./, "the first selected physical span must keep its own direction and reason");
assert.match(multipleSpanUGText, /BACKSPAN GOING UG E DUE TO TDU REPLACE REQUIRED\./, "a second span in another direction must independently appear in Make Ready");
delete state.spans.BACK_E;
state.spans.PROP.ugActive = false;
state.spans.PROP.ugReason = "";

state.settings = { projectProfile: "OLSSON_OPPD", mrTemplate: "INTEC", proposedOwner: "Cox", mrCase: "UPPER" };
state.spanSides.SLACK__P1.isSlack = true;
sandbox.window.MRLogic.generateMRForPole("P1");
assert.match(state.mr.find(item => item.poleId === "P1").text, /PROPOSED SLACK SPAN E\./, "Olsson OPPD Slack must generate the uppercase MR instruction");
state.spanSides.SLACK__P1.isSlack = false;
state.settings.showServiceDrop = true;
state.settings.showResagServiceDrop = true;
state.spanComms.OLSSON_DROP = {
  spanId: "PROP",
  poleId: "P1",
  owner: "Cox",
  ownerBase: "Cox",
  existingHOA: "18'",
  existingHOAChange: "17'",
  midspan: "15'2\"",
  serviceDrop: true,
  resagServiceDrop: true,
  transferToNewPole: false
};
state.poles.P1 = {
  ...state.poles.P1,
  metadata: {
    powerEquipment: [{
      category: "RISER",
      owner: "UTILITY > OPPD",
      attachmentHeight: "23'6\"",
      actionActive: true,
      actionHeight: "26'6\"",
      secureActive: true
    }]
  },
  lessThan12CommClearanceActive: true,
  ugActive: false,
  pcoActive: false,
  poleInsetActive: true,
  redTagActive: true,
  redTagMinHeight: "45'",
  redTagClass: "4",
  redTagReason: "CLEARANCE VIOLATIONS",
  ohgActive: true,
  ohgDirection: "W",
  ohgHoa: "24'"
};
sandbox.window.MRLogic.generateMRForPole("P1");
const olssonText = state.mr.find(item => item.poleId === "P1").text;
assert.match(olssonText, /AT HOA 23'6" RAISE OPPD RISER TO HOA 26'6" DUE TO CLEARANCES\./i, "Olsson Power Riser Raise must use the OPPD-specific MR wording");
assert.match(olssonText, /SECURE RISER DRIP LOOP TO HOA 25'10"\./i, "Olsson must generate the Power Riser Secure drip-loop MR");
assert.match(olssonText, /LESS THAN 12" COMM CLEARANCE REQUESTED\./i, "Olsson must generate the optional less-than-12-inch clearance note");
assert.match(olssonText, /AT HOA 18' LOWER COX TO HOA 17'\./i, "Olsson Service Drop must use the normal raise/lower MR wording");
assert.doesNotMatch(olssonText, /Relocate Cox drop/i, "Olsson must not use the dedicated Relocate drop wording");
assert.match(olssonText, /RE-SAG COX COMM DROP N, ENSURE 15'6\" AT MIDSPAN\./, "Olsson Service Drop Re-sag must generate the 15-foot-6 midspan MR");
const backSpanResag = {
  spanId: "BACK",
  poleId: "P1",
  owner: "Cox",
  existingHOA: "18'",
  midspan: "14'10\"",
  serviceDrop: true,
  resagServiceDrop: true,
  transferToNewPole: false
};
assert.match(
  sandbox.window.MRLogic.generateResagServiceDropMR(backSpanResag),
  /Re-sag Cox comm drop SE, ensure 15'6\" at midspan\./,
  "a Back Span with its own Midspan must remain eligible for Service Drop Re-sag"
);
assert.equal(
  sandbox.window.MRLogic.generateResagServiceDropMR({ ...backSpanResag, midspan: "" }),
  "",
  "a Back Span reference row without its own Midspan must remain blocked for Service Drop Re-sag"
);
assert.match(olssonText, /^RED TAG PRESENT - POLE IS MARKED FOR OPPD REPLACEMENT - MIN 45'-4 DUE TO CLEARANCE VIOLATIONS\./, "Olsson Red Tag must be a separate first MR line");
assert.match(olssonText, /PL NEW OHG W AT HOA 24' AND PL DG ON W POLE\./, "Olsson should reuse the configured OHG action");
assert.doesNotMatch(olssonText, /POLE INSET/i, "Olsson must not generate Pole Inset MR");
state.poles.P1.secondaryDripLoopActive = true;
state.poles.P1.secondaryDripLoopHoa = "25'8\"";
sandbox.window.MRLogic.generateMRForPole("P1");
assert.match(state.mr.find(item => item.poleId === "P1").text, /SECURE SECONDARY DRIP LOOP TO HOA 25'8"\./i, "Olsson secondary drip-loop action must use its own HOA");
state.poles.P1.secondaryDripLoopActive = false;
state.poles.P1.secondaryDripLoopHoa = "";
state.poles.P1.riserActive = true;
state.poles.P1.ugRiserDirection = "W";
state.spanSides.PROP__P1.proposedHOA = "23'";
sandbox.window.MRLogic.generateMRForPole("P1");
const olssonRiserText = state.mr.find(item => item.poleId === "P1").text;
assert.match(olssonRiserText, /PL RISER W AT HOA 22'\./, "Olsson OPPD Riser action must generate the approved placement MR");
state.poles.P1.riserActive = null;
state.poles.P1.ugRiserDirection = "";
state.spanSides.PROP__P1.proposedHOA = "19'";
state.poles.P1.redTagMinHeight = "";
state.poles.P1.redTagClass = "";
sandbox.window.MRLogic.generateMRForPole("P1");
assert.match(state.mr.find(item => item.poleId === "P1").text, /^RED TAG PRESENT - POLE IS MARKED FOR OPPD REPLACEMENT\n/, "Olsson Red Tag must support the short form without a minimum");
state.poles.P1.redTagActive = false;
state.poles.P1.ohgActive = false;
state.poles.P1.ugActive = true;
state.poles.P1.ugMRText = "";
sandbox.window.MRLogic.generateMRForPole("P1");
assert.equal(state.mr.find(item => item.poleId === "P1"), undefined, "Olsson UG must not invent an INTEC or Metronet MR template");
state.poles.P1.ugActive = false;
state.poles.P1.pcoActive = true;
state.poles.P1.pcoMRText = "";
sandbox.window.MRLogic.generateMRForPole("P1");
assert.match(state.mr.find(item => item.poleId === "P1").text, /^OPPD REPL POLE TO 45FT CLASS 2/, "Olsson PCO must use the OPPD replacement template");

// MidAm transfers are already completed on the receiving pole and must not
// generate a duplicate Transfer MR line.
state.settings = { projectProfile: "METRONET", mrTemplate: "METRONET", proposedOwner: "MidAm", mrCase: "UPPER" };
state.poles.P1.ugActive = false;
state.poles.P1.pcoActive = false;
state.spanComms.A.transferToNewPole = true;
state.spanComms.B.transferToNewPole = true;
state.spanComms.C.transferToNewPole = true;
state.spanComms.D.transferToNewPole = true;
state.spanComms.E.transferToNewPole = true;
sandbox.window.MRLogic.generateMRForPole("P1");
const midAmTransferText = state.mr.find(item => item.poleId === "P1")?.text || "";
assert.doesNotMatch(midAmTransferText, /Transfer CATV|Transfer CTL/i, "MidAm transfer rows must not generate Transfer MR");

// One violated power anchor is enough to add one pole-level MR,
// regardless of how many Anchor rows exist; it must remain first in the block.
state.settings = { projectProfile: "INTEC", mrTemplate: "INTEC", proposedOwner: "Wecom", mrCase: "LOWER" };
state.poles.P4 = {
  poleId: "P4",
  redTagActive: true,
  ohgActive: true,
  ohgDirection: "W",
  ohgHoa: "24'",
  metadata: {
    anchors: [
      { owner: "UTILITY > APS", groundlineViolation: false },
      { owner: "UTILITY > APS (Joint use)", groundlineViolation: true },
      { owner: "POWER > APS", groundlineViolation: true },
      { owner: "COMMUNICATION > Century Link", groundlineViolation: true },
      { groundlineViolation: true }
    ]
  }
};
sandbox.window.MRLogic.generateMRForPole("P4");
const anchorViolationText = state.mr.find(item => item.poleId === "P4").text;
assert.equal(anchorViolationText.split("\n")[0], "APS replacing the anchor due to it being set improperly.", "a Yes on a power anchor must put the exact APS instruction first");
assert.equal(anchorViolationText.split("\n").filter(line => /APS replacing the anchor/i.test(line)).length, 1, "multiple violated anchors must still produce only one pole-level instruction");
assert.match(anchorViolationText.split("\n")[1], /OHG/i, "the groundline anchor instruction must precede other pole MR");

// The note names the INTEC utility, so no other project may receive it.
const intecSettings = state.settings;
for (const [projectProfile, metronetWI] of [["OLSSON_OPPD", ""], ["METRONET", "MIDAM"], ["METRONET", "CSU"], ["METRONET", "COMED"], ["UNITIL", ""]]) {
  state.settings = { ...intecSettings, projectProfile, metronetWI, mrTemplate: projectProfile };
  sandbox.window.MRLogic.generateMRForPole("P4");
  const text = state.mr.find(item => item.poleId === "P4")?.text || "";
  assert.doesNotMatch(text, /APS replacing the anchor/i, `${projectProfile} ${metronetWI} must not receive the APS anchor note`);
  if (projectProfile === "OLSSON_OPPD") assert.match(text, /^RED TAG PRESENT/, "Olsson keeps its other pole MR");
}
state.settings = intecSettings;

state.poles.P4.metadata.anchors.splice(1, 2);
sandbox.window.MRLogic.generateMRForPole("P4");
assert.doesNotMatch(state.mr.find(item => item.poleId === "P4").text, /APS replacing the anchor/i, "a compliant power anchor cannot trigger replacement for a comm or unknown owner violation");

state.poles.P4.metadata.anchors.forEach(anchor => { anchor.groundlineViolation = false; });
sandbox.window.MRLogic.generateMRForPole("P4");
assert.doesNotMatch(state.mr.find(item => item.poleId === "P4").text, /APS replacing the anchor/i, "no Yes groundline toggles means no anchor replacement MR");

state.poles.P5 = { poleId: "P5", pcoActive: true, pcoMRText: "Replace pole as required.", metadata: { anchors: [{ owner: "UTILITY > APS", groundlineViolation: "Yes" }] } };
sandbox.window.MRLogic.generateMRForPole("P5");
assert.equal(state.mr.find(item => item.poleId === "P5").text, "Replace pole as required.", "PCO retains its instructions without the APS anchor note");
state.poles.P5.pcoActive = false;
sandbox.window.MRLogic.generateMRForPole("P5");
assert.match(state.mr.find(item => item.poleId === "P5").text, /^APS replacing the anchor/i, "removing PCO restores the note for a violated power anchor");

state.settings = { projectProfile: "INTEC", proposedOwner: "Wecom", mrCase: "LOWER" };
state.poles.P6 = {
  poleId: "P6",
  ugActive: true,
  ugMRText: "Unable to attach due to damaged pole.\nReplace pole as required.",
  metadata: { anchors: [{ owner: "UTILITY > APS", groundlineViolation: true }] }
};
sandbox.window.MRLogic.generateMRForPole("P6");
const ugViolationText = state.mr.find(item => item.poleId === "P6").text;
assert.doesNotMatch(ugViolationText, /APS replacing the anchor/i, "the groundline anchor replacement MR must be omitted for a UG pole");
assert.match(ugViolationText, /^Unable to attach due to damaged pole\./, "UG replacement instructions should remain at the top when the anchor MR is excluded");

console.log("Make Ready logic tests passed.");
