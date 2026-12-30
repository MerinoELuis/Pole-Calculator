"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const path = require("node:path");

function parseHeight(value) {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  const raw = String(value ?? "").trim();
  if (!raw) return null;
  if (/^-?\d+(?:\.\d+)?$/.test(raw)) return Number(raw);
  const sign = raw.startsWith("-") ? -1 : 1;
  const clean = raw.replace(/^-/, "");
  const feetMatch = clean.match(/(\d+)\s*'/);
  const inchMatch = clean.match(/(\d+)\s*"/);
  if (!feetMatch && !inchMatch) return null;
  return sign * ((Number(feetMatch?.[1] || 0) * 12) + Number(inchMatch?.[1] || 0));
}

function formatHeight(total) {
  const sign = total < 0 ? "-" : "";
  const abs = Math.abs(Math.round(total));
  const feet = Math.floor(abs / 12);
  const inches = abs % 12;
  return `${sign}${feet}'${inches ? `${inches}\"` : ""}`;
}

function canonicalPoleIdentity(value) {
  const parts = String(value || "").trim().split(/\s+/).filter(Boolean);
  while (parts.length > 1 && /^(STEEL|UG|PCO)$/i.test(parts[parts.length - 1])) parts.pop();
  return parts.join(" ").toUpperCase();
}

function baseState(profile = "INTEC") {
  return {
    settings: {
      projectProfile: profile,
      proposedOwner: "Wecom",
      attachmentMessengerSize: "",
      fiberSizes: {},
      mrCase: "LOWER"
    },
    poles: {},
    spans: {},
    spanSides: {},
    spanComms: {},
    makeReadyReferences: [],
    mr: []
  };
}

let state = baseState();
let download = null;
const window = {
  AppStore: {
    getState: () => state,
    setState: next => { state = next; },
    updateSetting: (field, value) => { state.settings[field] = value; },
    getPole: poleId => state.poles[poleId] || null,
    getPoleResolution: pole => pole?.poleResolution || (pole?.ugActive ? "UG" : pole?.pcoActive ? "PCO" : "AERIAL"),
    getOwnerCanonical: row => row?.ownerCanonical || row?.ownerBase || row?.owner || "",
    getOwnerImported: row => row?.ownerImported || row?.rawOwner || row?.ownerCanonical || row?.ownerBase || row?.owner || "",
    getSpanRelation: span => span?.spanRelation || span?.type || span?.importedRelation || span?.rawType || "",
    canonicalPoleIdentity
  },
  HeightUtils: { parseHeight, formatHeight },
  Calculations: { recalculateAll() {} },
  ProjectExport: { downloadJson: (filename, payload) => { download = { filename, payload }; } },
  MRLogic: {
    isANCEnabled(poleId) { return state.poles[poleId]?.ancActive === true; },
    getEffectiveANCDistance(poleId) {
      return state.poles[poleId]?.effectiveANCDistance || state.poles[poleId]?.ancDistance || "";
    },
    getEffectiveANCDirection(poleId) {
      return state.poles[poleId]?.effectiveANCDirection ?? state.poles[poleId]?.ancDirection ?? "";
    },
    getEffectiveANCDGHOA(poleId) {
      return state.poles[poleId]?.effectiveANCDGHOA ?? state.poles[poleId]?.dgHoa ?? "";
    },
    generateMRForPole(poleId) {
      state.mr = state.mr.filter(item => item.poleId !== poleId);
      state.mr.push({ poleId, spanId: "", owner: "MR", text: "Relocate CTL drop at HOA 18'10\" to HOA 20'.", imported: false });
      return state.mr.filter(item => item.poleId === poleId);
    },
    generateAllMR() { return []; }
  },
  console,
  setTimeout,
  queueMicrotask,
  alert() {}
};

const sourcePath = path.join(__dirname, "..", "js", "export", "compact-autoproposed.js");
vm.runInNewContext(fs.readFileSync(sourcePath, "utf8"), { window }, { filename: sourcePath });
const fiberRendererPath = path.join(__dirname, "..", "js", "ui", "fiber-tab-renderer.js");
vm.runInNewContext(fs.readFileSync(fiberRendererPath, "utf8"), { window }, { filename: fiberRendererPath });
const api = window.CompactAutoProposed;

state = baseState("INTEC");
state.makeReadyReferences = [{ attachmentFiber: "144CT Fiber" }];
assert.equal(api.applyAttachmentDefaults(state), true);
assert.equal(state.settings.attachmentMessengerSize, "0.242");
assert.equal(state.settings.fiberSizes["144CT Fiber"], "0.51");

state = baseState("METRONET");
state.makeReadyReferences = [{ attachmentSizeRaw: "6.6M 144CT Fiber (E/W)" }];
api.applyAttachmentDefaults(state);
assert.equal(state.settings.attachmentMessengerSize, "0.242");
assert.equal(state.settings.fiberSizes["144CT Fiber"], "0.51");
const metronetContext = api.buildCompactPayload(state);
assert.equal(metronetContext.project, "METRONET");
assert.equal(metronetContext.workInstruction, "MIDAM");
assert.equal(metronetContext.owner, "Wecom");
assert.equal(api.isExportProjectSupported(state), false, "MetroNet is not yet supported by the AutoProposed plugin");
assert.equal(api.isExportProjectSupported(baseState("INTEC")), true, "INTEC remains supported by the AutoProposed plugin");
assert.equal(api.isExportProjectSupported(baseState("OLSSON_OPPD")), true, "Olsson OPPD is supported by the AutoProposed plugin");

state.settings.attachmentMessengerSize = "0.188";
state.settings.fiberSizes["144CT Fiber"] = "0.44";
assert.equal(api.applyAttachmentDefaults(state), false);
assert.equal(state.settings.attachmentMessengerSize, "0.188");
assert.equal(state.settings.fiberSizes["144CT Fiber"], "0.44");

state = baseState("INTEC");
state.settings.proposedOwner = "Cox";
state.makeReadyReferences = [{ attachmentFiber: "96CT Fiber" }];
assert.equal(api.applyAttachmentDefaults(state), true);
assert.equal(state.settings.attachmentMessengerSize, "0.25");
assert.equal(state.settings.fiberSizes["96CT Fiber"], "0.53");

state.settings.attachmentMessengerSize = "0.22";
state.settings.fiberSizes["96CT Fiber"] = "0.49";
assert.equal(api.applyAttachmentDefaults(state), false);
assert.equal(state.settings.attachmentMessengerSize, "0.22");
assert.equal(state.settings.fiberSizes["96CT Fiber"], "0.49");

state = baseState("INTEC");
state.makeReadyReferences = [{ attachmentFiber: "96CT Fiber" }];
window.AppStore.updateSetting("proposedOwner", "Cox");
assert.equal(state.settings.attachmentMessengerSize, "0.25");
assert.equal(state.settings.fiberSizes["96CT Fiber"], "0.53");

state = baseState("INTEC");
state.settings.attachmentMessengerSize = "0.242";
state.settings.fiberSizes = { "144CT Fiber": "0.51" };
state.poles = {
  P1: { poleId: "P1" },
  P2: { poleId: "P2" },
  "P3 UG": { poleId: "P3 UG", ugActive: true },
  P4: { poleId: "P4", standaloneProposedHOA: "18'10\"" },
  P5: { poleId: "P5" },
  P6: { poleId: "P6" },
  P10: { poleId: "P10" },
  P11: { poleId: "P11", ugActive: true },
  P12: { poleId: "P12" }
};
state.spans = {
  S1: { spanId: "S1", fromPole: "P1", toPole: "P2", type: "Fore Span", direction: "E", bearingDegrees: 81.94, lengthDisplay: "51'8\"" },
  S1_DUP: { spanId: "S1_DUP", fromPole: "P1", toPole: "P2", type: "Other", direction: "E", bearingDegrees: 81.94, lengthDisplay: "51'8\"", sourceSpanId: "S1" },
  S2: { spanId: "S2", fromPole: "P1", toPole: "P3 UG", type: "Back Span", direction: "W", bearingDegrees: 265.06, lengthDisplay: "167'9\"" },
  S3: { spanId: "S3", fromPole: "P1", toPole: "P4", type: "Other", direction: "S", bearingDegrees: 171.83, lengthDisplay: "109'7\"" },
  S4: { spanId: "S4", fromPole: "P1", toPole: "P5", type: "Other", direction: "N", bearingDegrees: 0, lengthDisplay: "70'" },
  S6: { spanId: "S6", fromPole: "P6", toPole: "P7", type: "Fore Span", direction: "E", bearingDegrees: 102.64, lengthDisplay: "173'6\"" },
  P10_TO_P11: { spanId: "P10_TO_P11", fromPole: "P10", toPole: "P11", type: "Fore Span", direction: "N", bearingDegrees: 0, lengthDisplay: "100'" },
  P10_TO_P12: { spanId: "P10_TO_P12", fromPole: "P10", toPole: "P12", type: "Other", direction: "E", bearingDegrees: 90, lengthDisplay: "80'" },
  P11_TO_P10: { spanId: "P11_TO_P10", fromPole: "P11", toPole: "P10", type: "Back Span", direction: "S", bearingDegrees: 180, lengthDisplay: "100'" },
  P11_TO_P12: { spanId: "P11_TO_P12", fromPole: "P11", toPole: "P12", type: "Fore Span", direction: "E", bearingDegrees: 90, lengthDisplay: "60'" }
};
state.spanSides = {
  S1_P1: { spanId: "S1", poleId: "P1", proposedHOA: "23'" },
  S1_DUP_P1: { spanId: "S1_DUP", poleId: "P1", proposedHOA: "23'", endDrop: "-4\"", proposedHOAChange: "22'8\"", isAdditionalProposed: true },
  S6_P6: { spanId: "S6", poleId: "P6", proposedHOA: "19'10\"" },
  P10_E: { spanId: "P10_TO_P12", poleId: "P10", proposedHOA: "22'" },
  P11_S: { spanId: "P11_TO_P10", poleId: "P11", proposedHOA: "20'10\"" }
};
state.makeReadyReferences = [
  { poleId: "P1", attachmentFiber: "144CT Fiber", attachmentDirectionTokens: ["E", "W", "S"], attachmentType: "New" },
  { poleId: "P10", attachmentSizeRaw: "144CT Fiber N/E", attachmentDirectionTokens: ["N", "E"], attachmentType: "New" },
  { poleId: "P11", attachmentSizeRaw: "144CT Fiber S/E", attachmentDirectionTokens: ["S", "E"], attachmentType: "New" },
  { poleId: "P6", attachmentFiber: "144CT Fiber", attachmentDirectionTokens: ["SE"], attachmentType: "New" }
];
state.spanComms = {
  regularFore: { spanId: "S1", poleId: "P1", owner: "CenturyLink", ownerBase: "CenturyLink", wireId: "W1", existingHOA: "18'10\"", existingHOAChange: "20'" },
  regularOtherRelation: { spanId: "S3", poleId: "P1", owner: "CenturyLink", ownerBase: "CenturyLink", wireId: "W1", existingHOA: "18'10\"", existingHOAChange: "20'" },
  duplicatePhysicalInstruction: { spanId: "S4", poleId: "P1", owner: "CenturyLink", ownerBase: "CenturyLink", wireId: "W9", existingHOA: "18'10\"", existingHOAChange: "20'" },
  service: { spanId: "S1", poleId: "P1", owner: "CenturyLink", ownerBase: "CenturyLink", wireId: "W2", existingHOA: "18'10\"", existingHOAChange: "20'", serviceDrop: true, downGuy: true },
  dg: { spanId: "S1", poleId: "P1", owner: "CATV", wireId: "W3", existingHOA: "23'6\"", existingHOAChange: "21'8\"", downGuy: true },
  duplicateDgInstruction: { spanId: "S3", poleId: "P1", owner: "CATV", wireId: "W8", existingHOA: "23'6\"", existingHOAChange: "21'8\"", downGuy: false },
  transfer: { spanId: "S1", poleId: "P1", owner: "Cox", wireId: "W4", existingHOA: "18'", existingHOAChange: "20'", transferToNewPole: true },
  resagOnly: { spanId: "S1", poleId: "P1", owner: "Drop", wireId: "W5", existingHOA: "17'", serviceDrop: true, resagServiceDrop: true }
};

const payload = api.buildCompactPayload(state);
assert.equal(JSON.stringify(payload.sizes), JSON.stringify({ messenger: 0.242, fiber: { 144: 0.51 } }));
assert.equal(payload.project, "INTEC");
assert.equal("workInstruction" in payload, false);
assert.equal(payload.owner, "Wecom");

const p1 = payload.poles.find(pole => pole.id === "P1");
assert.ok(p1);
assert.equal(p1.spans.length, 4, "duplicate physical spans must export once");
const fore = p1.spans.find(span => span.to === "P2");
assert.equal(JSON.stringify(fore), JSON.stringify({ to: "P2", kind: "F", bearing: 81.94, length: 620, hoa: 276, fiber: 144, endDrop: -4, nextHoa: 272 }));

const backspanWithEndDropState = structuredClone(state);
backspanWithEndDropState.spans.BACKSPAN_END_DROP = {
  spanId: "BACKSPAN_END_DROP",
  fromPole: "P1",
  toPole: "P20",
  type: "Back Span",
  direction: "W",
  bearingDegrees: 270,
  lengthDisplay: "100'"
};
backspanWithEndDropState.spanSides.BACKSPAN_END_DROP_P1 = {
  spanId: "BACKSPAN_END_DROP",
  poleId: "P1",
  proposedHOA: "21'",
  endDrop: "-8\"",
  proposedHOAChange: "20'4\""
};
backspanWithEndDropState.spans.BACKSPAN_END_DROP_DUP = {
  spanId: "BACKSPAN_END_DROP_DUP",
  fromPole: "P1",
  toPole: "P20",
  type: "Other",
  direction: "W",
  bearingDegrees: 270,
  lengthDisplay: "100'"
};
backspanWithEndDropState.spanSides.BACKSPAN_END_DROP_DUP_P1 = {
  spanId: "BACKSPAN_END_DROP_DUP",
  poleId: "P1",
  proposedHOA: "21'",
  endDrop: "-8\"",
  proposedHOAChange: "20'4\""
};
const exportedBackspan = api.buildCompactPayload(backspanWithEndDropState)
  .poles.find(pole => pole.id === "P1")
  .spans.find(span => span.to === "P20");
assert.equal(exportedBackspan.kind, "B");
assert.equal("endDrop" in exportedBackspan, false, "Back Spans must never export End Drop");
assert.equal(exportedBackspan.nextHoa, 244, "Back Span Next Pole Proposed remains available");

state.poles.P1.ancActive = true;
state.poles.P1.ancDistance = "15'";
state.poles.P1.effectiveANCDistance = "6'";
state.poles.P1.ancDirection = "W";
state.poles.P1.dgHoa = "";
state.poles.P1.effectiveANCDGHOA = "17'8\"";
const poleWithAnchor = api.buildCompactPayload(state).poles.find(pole => pole.id === "P1");
assert.deepEqual(JSON.parse(JSON.stringify(poleWithAnchor.anc)), { distance: 72, direction: "W" }, "ANC export must use the effective distance and chosen direction");
assert.equal(poleWithAnchor.dgHoa, 212, "DG export must use the effective HOA, including the Proposed default");
state.poles.P1.ancActive = false;
delete state.poles.P1.effectiveANCDistance;
delete state.poles.P1.effectiveANCDGHOA;
state.poles.P25 = { poleId: "P25", ancActive: true, ancDistance: "6'", ancDirection: "E", dgHoa: "17'" };
const anchorOnlyPole = api.buildCompactPayload(state).poles.find(pole => pole.id === "P25");
assert.deepEqual(JSON.parse(JSON.stringify(anchorOnlyPole.anc)), { distance: 72, direction: "E" }, "anchor-only poles must remain in the export");
assert.equal(anchorOnlyPole.dgHoa, 204);
state.poles.P25.effectiveANCDirection = "";
const anchorWithoutDirection = api.buildCompactPayload(state).poles.find(pole => pole.id === "P25");
assert.deepEqual(JSON.parse(JSON.stringify(anchorWithoutDirection.anc)), { distance: 72 }, "an unselected ANC direction must stay blank rather than use stale input");
assert.equal("additionalAncs" in anchorWithoutDirection, false, "poles with one ANC keep the original format");
state.poles.P25.metadata = { proposedANCs: [
  { ancDistance: "18'", ancDirection: "w", dgHoa: "21'" },
  { ancDistance: "10'", ancDirection: "", dgHoa: "" }
] };
const poleWithSeveralAnchors = api.buildCompactPayload(state).poles.find(pole => pole.id === "P25");
assert.deepEqual(JSON.parse(JSON.stringify(poleWithSeveralAnchors.additionalAncs)), [
  { distance: 216, direction: "W", dgHoa: 252 },
  { distance: 120 }
], "every additional ANC must be exported with its own distance, direction and DG HOA");
assert.equal(poleWithSeveralAnchors.dgHoa, 204, "the first ANC keeps its own DG HOA");
state.poles.P25.ancActive = false;
assert.equal(api.buildCompactPayload(state).poles.some(pole => pole.id === "P25"), false, "a disabled ANC action must not export additional ANCs");
state.poles.P25.ancActive = true;
state.poles.P25.pcoActive = true;
assert.equal(api.buildCompactPayload(state).poles.some(pole => pole.id === "P25" && pole.additionalAncs), false, "PCO poles must not export additional ANCs");
delete state.poles.P25;
const stateBeforeAnchorNotes = state;
state = JSON.parse(JSON.stringify(state));
const anchorNoteCases = [
  { poleId: "P1", note: "Pl new ANC 18' W and pl new DG at HOA 22'4\".", computedDistance: "8'", direction: "W", dgHoa: "22'4\"", distanceInches: 216, dgHoaInches: 268 },
  { poleId: "P11", note: "Pl new ANC 8' E and pl new DG at HOA 19'6\".", computedDistance: "7'", direction: "E", dgHoa: "19'6\"", distanceInches: 96, dgHoaInches: 234 },
  { poleId: "P12", note: "Pl new ANC 19' W and pl new DG at HOA 20'4\".", computedDistance: "7'", direction: "W", dgHoa: "20'4\"", distanceInches: 228, dgHoaInches: 244 }
];
anchorNoteCases.forEach(({ poleId, computedDistance, direction, dgHoa }) => {
  state.poles[poleId] = {
    ...state.poles[poleId],
    poleId,
    ugActive: false,
    pcoActive: false,
    ancActive: true,
    ancDistance: computedDistance,
    ancDistanceManual: false,
    effectiveANCDistance: computedDistance,
    ancDirection: "",
    ancDirectionManual: false,
    effectiveANCDirection: "",
    dgHoa,
    effectiveANCDGHOA: dgHoa
  };
});
state.makeReadyReferences = anchorNoteCases.map(({ poleId, note }) => ({ poleId, makeReadyNotes: note }));
const anchorsFromMakeReady = api.buildCompactPayload(state).poles;
anchorNoteCases.forEach(({ poleId, direction, distanceInches, dgHoaInches }) => {
  const exported = anchorsFromMakeReady.find(pole => pole.id === poleId);
  assert.deepEqual(JSON.parse(JSON.stringify(exported.anc)), { distance: distanceInches, direction }, `${poleId} ANC must use Make Ready Notes distance in inches and direction`);
  assert.equal(exported.dgHoa, dgHoaInches, `${poleId} DG HOA must remain unchanged`);
});
state.poles.P1.ancDistance = "12'";
state.poles.P1.ancDistanceManual = true;
state.poles.P1.effectiveANCDistance = "12'";
state.poles.P1.ancDirection = "E";
state.poles.P1.ancDirectionManual = true;
state.poles.P1.effectiveANCDirection = "E";
const manualAnchorOverride = api.buildCompactPayload(state).poles.find(pole => pole.id === "P1");
assert.deepEqual(JSON.parse(JSON.stringify(manualAnchorOverride.anc)), { distance: 144, direction: "E" }, "manually selected ANC values must take precedence over imported Make Ready Notes");
state = stateBeforeAnchorNotes;
state.spanSides.S1_P1.isSlack = true;
const slackFore = api.buildCompactPayload(state).poles.find(pole => pole.id === "P1").spans.find(span => span.to === "P2");
assert.equal(slackFore.slack, true, "a Proposed Slack check must survive compact AutoProposed export");
state.spanSides.S1_P1.isSlack = false;
state.spans.S1_REVERSE = { spanId: "S1_REVERSE", fromPole: "P2", toPole: "P1", type: "Back Span", direction: "W", bearingDegrees: 261.94, lengthDisplay: "51'8\"" };
state.spanSides.S1_P1.isSlack = true;
const remoteSlackBack = api.buildCompactPayload(state).poles.find(pole => pole.id === "P2").spans.find(span => span.to === "P1");
assert.equal(remoteSlackBack.slack, true, "Slack must follow the physical span to its reverse endpoint record");
state.spanSides.S1_P1.isSlack = false;
delete state.spans.S1_REVERSE;
const backUg = p1.spans.find(span => span.to === "P3 UG");
assert.equal(backUg.ug, true);
assert.equal("fiber" in backUg, false);
assert.equal("hoa" in backUg, false);
const other = p1.spans.find(span => span.to === "P4");
assert.equal(other.hoa, 276);
assert.equal(other.fiber, 144);

// Case 2: an explicit span-level UG decision must export only that relation
// as geometry, while the same pole's other spans remain aerial.
state.spans.S3.ugActive = true;
const caseTwoPayload = api.buildCompactPayload(state);
const caseTwoPole = caseTwoPayload.poles.find(pole => pole.id === "P1");
const caseTwoSpan = caseTwoPole.spans.find(span => span.to === "P4");
assert.equal(caseTwoSpan.ug, true, "explicit span UG must export as geometry-only UG");
assert.equal("hoa" in caseTwoSpan, false, "span-level UG must not export an aerial HOA");
assert.equal("fiber" in caseTwoSpan, false, "span-level UG must not export aerial fiber");
const stillAerial = caseTwoPole.spans.find(span => span.to === "P2");
assert.equal("hoa" in stillAerial, true, "other spans on the same pole must remain aerial");
state.spans.S3.ugActive = false;

state.makeReadyReferences.push({
  poleId: "P4",
  attachmentSizeRaw: "72CT Fiber (N)",
  attachmentType: "Overlash",
  attachmentDirectionTokens: ["N"]
});
state.spanComms.overlashMessenger = {
  spanId: "S3",
  poleId: "P1",
  owner: "COMMUNICATION > Wecom Inc",
  rawOwner: "COMMUNICATION > Wecom Inc",
  existingHOA: "18'",
  size: "Telco Bundles > 0.5\" Communication Bundle Msgr:0.242\""
};
const overlash = api.buildCompactPayload(state).poles.find(pole => pole.id === "P1").spans.find(span => span.to === "P4");
assert.equal(overlash.overlash, true, "an Overlash Make Ready row on the opposite endpoint must reuse the job-owner messenger");
assert.equal(overlash.hoa, 216, "Overlash Make Ready uses the existing owner's current HOA");

state.makeReadyReferences = [{
  poleId: "P1",
  attachmentType: "New",
  attachmentSizeRaw: "6.6M 72CT Fiber (S) + 72CT Fiber (E/W)",
  attachmentDirectionTokens: ["S", "E", "W"]
}];
state.spanComms.overlashMessenger = {
  spanId: "S1",
  poleId: "P1",
  owner: "COMMUNICATION > Wecom Inc",
  rawOwner: "COMMUNICATION > Wecom Inc",
  size: "Telco Bundles > 0.5\" Communication Bundle Msgr:0.242\""
};
const mixedAttachment = api.buildCompactPayload(state).poles.find(pole => pole.id === "P1").spans.find(span => span.to === "P2");
assert.equal("overlash" in mixedAttachment, false, "an explicit New attachment type must override the old fiber-only Overlash heuristic");
const northNotSelected = p1.spans.find(span => span.to === "P5");
assert.equal("fiber" in northNotSelected, false, "a span outside Fiber E/W/S must stay geometry-only");
assert.equal("hoa" in northNotSelected, false);

const tolerant = payload.poles.find(pole => pole.id === "P6").spans.find(span => span.to === "P7");
assert.equal(tolerant.hoa, 238, "a nearby directional fiber reference must preserve the proposed HOA");
assert.equal(tolerant.fiber, 144, "a nearby directional fiber reference must be accepted");

assert.equal(p1.moves.length, 4, "identical physical instructions must collapse while service and normal remain separate");
assert.ok(p1.moves.some(move => move.owner === "CTL" && !move.service && move.from === 226 && move.to === 240));
const ctlDropMove = p1.moves.find(move => move.owner === "CTL" && move.service === true && move.from === 226 && move.to === 240);
assert.ok(ctlDropMove);
assert.equal("dg" in ctlDropMove, false, "service drop moves must never carry DG");
assert.ok(p1.moves.some(move => move.owner === "CATV" && move.dg === true && move.from === 282 && move.to === 260));
assert.ok(p1.moves.some(move => move.owner === "Cox" && move.from === 216 && move.to === 240));

const p4 = payload.poles.find(pole => pole.id === "P4");
assert.equal(p4.terminalHoa, 226);
assert.equal("moves" in p4, false);

state.poles.P22 = { poleId: "P22" };
state.mr = [{
  poleId: "P22",
  spanId: "",
  owner: "MR",
  text: "Attach Wecom at HOA 27'4\".\nPl riser W at HOA 26'4\".",
  imported: false
}];
const riserPole = api.buildCompactPayload(state).poles.find(pole => pole.id === "P22");
assert.deepEqual(
  JSON.parse(JSON.stringify(riserPole.riser)),
  { action: "place", hoa: 316, direction: "W" },
  "a generated Pl riser MR line must export actionable placement data"
);

state.poles.P23 = {
  poleId: "P23",
  metadata: {
    powerEquipment: [{
      category: "RISER",
      owner: "UTILITY > APS (Joint use)",
      orientation: "290",
      attachmentHeight: "24'6\"",
      actionActive: true,
      actionHeight: "26'6\""
    }]
  }
};
state.mr = [{
  poleId: "P23",
  spanId: "",
  owner: "MR",
  text: "Raise APS riser from HOA 24'6\" to HOA 26'6\".\nSecure riser drip loop to HOA 25'8\".",
  imported: false
}];
const raisedRiserPole = api.buildCompactPayload(state).poles.find(pole => pole.id === "P23");
assert.deepEqual(
  JSON.parse(JSON.stringify(raisedRiserPole.riser)),
  { action: "raise", fromHoa: 294, hoa: 318, owner: "UTILITY > APS (Joint use)", angle: 290 },
  "raise riser MR lines must export the placement change"
);

state.poles.P24 = { poleId: "P24" };
state.mr = [{
  poleId: "P24",
  spanId: "",
  owner: "MR",
  text: "Secure riser drip loop to HOA 25'8\".",
  imported: false
}];
assert.equal(
  api.buildCompactPayload(state).poles.some(pole => pole.id === "P24"),
  false,
  "secure-only riser work must not create AutoProposed placement data"
);

// A Make Ready row can keep a one-span pole's attachment in
// standaloneProposedHOA.  The attachment still belongs on its outgoing
// proposed fiber span, and multiple directional fibers must keep their own
// count instead of reusing the first CT value in the cell.
const directionalState = baseState("METRONET");
directionalState.settings.attachmentMessengerSize = "0.25";
directionalState.settings.fiberSizes = { "24CT Fiber": "0.22", "72CT Fiber": "0.47" };
directionalState.poles = {
  P2: { poleId: "P2" },
  P3: { poleId: "P3", standaloneProposedHOA: "13'4\"" },
  P9: { poleId: "P9" },
  P18: { poleId: "P18", standaloneProposedHOA: "22'6\"" },
  P19: { poleId: "P19" }
};
directionalState.spans = {
  P3_TO_P2: { spanId: "P3_TO_P2", fromPole: "P3", toPole: "P2", type: "Back Span", direction: "E", bearingDegrees: 90, lengthDisplay: "135'3\"" },
  P18_TO_P9: { spanId: "P18_TO_P9", fromPole: "P18", toPole: "P9", type: "Back Span", direction: "S", bearingDegrees: 180, lengthDisplay: "65'1\"" },
  P18_TO_P19: { spanId: "P18_TO_P19", fromPole: "P18", toPole: "P19", type: "Fore Span", direction: "N", bearingDegrees: 0, lengthDisplay: "68'1\"" }
};
directionalState.spanSides = {
  P18_TO_P19_P18: { spanId: "P18_TO_P19", poleId: "P18", proposedHOA: "22'6\"" }
};
directionalState.makeReadyReferences = [
  { poleId: "P3", attachmentSizeRaw: "6.6M 24CT Fiber (E)", attachmentFiber: "24CT Fiber", attachmentDirectionTokens: ["E"], attachmentType: "New" },
  { poleId: "P18", attachmentSizeRaw: "6.6M 24CT Fiber (N) + 6.6M 72CT Fiber (S)", attachmentFiber: "24CT Fiber + 6.6M 72CT Fiber", attachmentDirectionTokens: ["N", "S"], attachmentType: "New" }
];
const directionalPayload = api.buildCompactPayload(directionalState);
assert.equal(api.hasProposedFiber(directionalState), true, "a real aerial fiber with a proposed HOA is exportable");
const p3Payload = directionalPayload.poles.find(pole => pole.id === "P3");
const p3Directional = p3Payload.spans.find(span => span.to === "P2");
assert.equal(p3Directional.hoa, 160, "standalone Make Ready HOA must populate the outgoing fiber span");
assert.equal(p3Directional.fiber, 24);
assert.equal("terminalHoa" in p3Payload, false, "the promoted standalone HOA must not duplicate the span attachment");
const p18Directional = directionalPayload.poles.find(pole => pole.id === "P18");
assert.equal(p18Directional.spans.find(span => span.to === "P19").fiber, 24, "North fiber must remain 24CT");
assert.equal(p18Directional.spans.find(span => span.to === "P9").fiber, 72, "South fiber must be exported as 72CT");

const messengerOnlyState = baseState("INTEC");
messengerOnlyState.settings.attachmentMessengerSize = "0.242";
messengerOnlyState.settings.fiberSizes = { "24CT Fiber": "0.44" };
messengerOnlyState.poles = { P32: { poleId: "P32" }, P33: { poleId: "P33" }, P40: { poleId: "P40" }, P41: { poleId: "P41" } };
messengerOnlyState.spans = {
  p32ToP33: { spanId: "p32ToP33", fromPole: "P32", toPole: "P33", type: "Fore Span", direction: "SE", bearingDegrees: 135, lengthDisplay: "100'" },
  p40ToP41: { spanId: "p40ToP41", fromPole: "P40", toPole: "P41", type: "Fore Span", direction: "E", bearingDegrees: 90, lengthDisplay: "120'" }
};
messengerOnlyState.spanSides = {
  p32Proposal: { spanId: "p32ToP33", poleId: "P32", proposedHOA: "20'" },
  p40Proposal: { spanId: "p40ToP41", poleId: "P40", proposedHOA: "21'" }
};
messengerOnlyState.makeReadyReferences = [
  { poleId: "P32", attachmentSizeRaw: "6.6M (SE)", attachmentMessenger: "6.6M", attachmentFiber: "", attachmentDirectionTokens: ["SE"], attachmentType: "New" },
  { poleId: "P40", attachmentSizeRaw: "6.6M 24CT Fiber (E)", attachmentFiber: "24CT Fiber", attachmentDirectionTokens: ["E"], attachmentType: "New" }
];
const messengerOnlyPayload = api.buildCompactPayload(messengerOnlyState);
const p32MessengerSpan = messengerOnlyPayload.poles.find(pole => pole.id === "P32").spans.find(span => span.to === "P33");
assert.equal(p32MessengerSpan.hoa, 240, "messenger-only attachment exports the proposed HOA");
assert.equal("fiber" in p32MessengerSpan, false, "messenger-only attachment does not invent a CT fiber");
assert.equal("ports" in p32MessengerSpan, false, "messenger-only attachment does not export fiber port data");
assert.equal(api.hasProposedFiber(messengerOnlyState), true, "messenger-only span can coexist with a fiber proposal elsewhere in the job");
assert.deepEqual(JSON.parse(JSON.stringify(api.validationErrors(messengerOnlyPayload, messengerOnlyState))), [],
  "mixed jobs validate messenger-only HOA proposals without requiring a per-span fiber type");
const missingMessengerSizeOnly = structuredClone(messengerOnlyPayload);
missingMessengerSizeOnly.sizes.messenger = null;
assert.deepEqual(JSON.parse(JSON.stringify(api.validationErrors(missingMessengerSizeOnly, messengerOnlyState))), ["Missing Messenger Size"],
  "a messenger-only HOA proposal still requires the global messenger size");
const missingMessengerProposalState = structuredClone(messengerOnlyState);
missingMessengerProposalState.spanSides.p32Proposal.proposedHOA = "";
const missingMessengerProposalPayload = api.buildCompactPayload(missingMessengerProposalState);
assert.ok(api.validationErrors(missingMessengerProposalPayload, missingMessengerProposalState)
  .includes("Enter a Proposed HOA for the messenger-only attachment on P32"),
"a messenger-only assignment without a proposed height cannot be silently omitted");

const reverseMessengerOnlyState = baseState("INTEC");
reverseMessengerOnlyState.settings.attachmentMessengerSize = "0.242";
reverseMessengerOnlyState.settings.fiberSizes = { "24CT Fiber": "0.44" };
reverseMessengerOnlyState.poles = {
  "P30-505934": { poleId: "P30-505934" },
  "P32-719913": { poleId: "P32-719913", standaloneProposedHOA: "22'2\"" },
  P40: { poleId: "P40" },
  P41: { poleId: "P41" }
};
reverseMessengerOnlyState.spans = {
  JkdVskftjn: {
    spanId: "JkdVskftjn", fromPole: "P30-505934", toPole: "P32-719913",
    type: "Other", direction: "NW", bearingDegrees: 332.6, lengthDisplay: "28'1\"", spanIndex: "24"
  },
  "0naWyGnTSi": {
    spanId: "0naWyGnTSi", fromPole: "P32-719913", toPole: "P30-505934",
    type: "Other", direction: "SE", bearingDegrees: 152.6, lengthDisplay: "28'1\"", spanIndex: "30"
  },
  p40ToP41: { spanId: "p40ToP41", fromPole: "P40", toPole: "P41", type: "Fore Span", direction: "E", bearingDegrees: 90, lengthDisplay: "120'" }
};
reverseMessengerOnlyState.spanSides = {
  "JkdVskftjn__P30-505934": { spanId: "JkdVskftjn", poleId: "P30-505934", proposedHOA: "22'10\"" },
  "0naWyGnTSi__P32-719913": { spanId: "0naWyGnTSi", poleId: "P32-719913", proposedHOA: "" },
  "p40ToP41__P40": { spanId: "p40ToP41", poleId: "P40", proposedHOA: "21'" }
};
reverseMessengerOnlyState.makeReadyReferences = [
  {
    poleId: "P32-719913", makeReadyId: "1b6Rajto1o", attachmentSizeRaw: "6.6M (SE)",
    attachmentMessenger: "6.6M", attachmentFiber: "", attachmentDirection: "SE",
    attachmentDirectionTokens: ["SE"], attachmentType: "New"
  },
  { poleId: "P40", attachmentSizeRaw: "6.6M 24CT Fiber (E)", attachmentFiber: "24CT Fiber", attachmentDirectionTokens: ["E"], attachmentType: "New" }
];
const reverseMessengerRow = window.FiberTabRenderer.buildRows(reverseMessengerOnlyState)
  .find(row => row.poleId === "P32-719913" && row.fiberType === "Messenger only");
assert.equal(reverseMessengerRow.spanId, "JkdVskftjn",
  "the P32 SE reference can map to the reciprocal P30→P32 source span, as in the imported Debug");
const reverseMessengerPayload = api.buildCompactPayload(reverseMessengerOnlyState);
const p30ToP32 = reverseMessengerPayload.poles.find(pole => pole.id === "P30-505934").spans
  .find(span => span.to === "P32-719913");
const p32ToP30 = reverseMessengerPayload.poles.find(pole => pole.id === "P32-719913").spans
  .find(span => span.to === "P30-505934");
assert.equal("hoa" in p30ToP32, false,
  "the opposite endpoint's 22'10\" proposal must not be borrowed for P32's messenger-only row");
assert.equal(p32ToP30.hoa, 266,
  "the messenger-only proposal must use P32's standalone 22'2\" HOA on P32's outgoing reciprocal span");
assert.equal("fiber" in p32ToP30, false);
assert.deepEqual(JSON.parse(JSON.stringify(api.validationErrors(reverseMessengerPayload, reverseMessengerOnlyState))), [],
  "reverse-oriented imported spans validate when the row's own endpoint has a matching HOA-only output");

const sizedStrandState = structuredClone(reverseMessengerOnlyState);
sizedStrandState.makeReadyReferences = sizedStrandState.makeReadyReferences.filter(row => row.poleId === "P40");
sizedStrandState.fiberAssignments = [{
  id: "strand", manual: true, poleId: "P30-505934", spanId: "JkdVskftjn",
  fiberType: "Messenger only", messengerSize: "10M", installType: "NEW"
}];
const sizedStrandPayload = api.buildCompactPayload(sizedStrandState);
const sizedStrandSpan = sizedStrandPayload.poles.find(pole => pole.id === "P30-505934").spans
  .find(span => span.to === "P32-719913");
const strandErrors = (currentPayload, currentState) =>
  JSON.parse(JSON.stringify(api.validationErrors(currentPayload, currentState)));
assert.equal(sizedStrandSpan.hoa, 274);
assert.equal(sizedStrandSpan.strand, "10M", "a strand with its own size names it on the span");
assert.equal("fiber" in sizedStrandSpan, false);
assert.equal(sizedStrandPayload.sizes.strand["10M"], 0.306);
assert.equal(sizedStrandPayload.sizes.messenger, 0.242, "the job messenger for New fiber does not change");
assert.equal("strand" in reverseMessengerPayload.sizes, false, "jobs without a sized strand keep their previous sizes");
assert.deepEqual(strandErrors(sizedStrandPayload, sizedStrandState), []);

const strandWithoutDiameter = structuredClone(sizedStrandPayload);
strandWithoutDiameter.sizes.strand["10M"] = null;
assert.ok(strandErrors(strandWithoutDiameter, sizedStrandState).includes("Missing 10M Strand Diameter"));

const samePoleStrandState = structuredClone(sizedStrandState);
samePoleStrandState.spanSides["JkdVskftjn__P30-505934"].proposedHOA = "";
samePoleStrandState.spans.p30Other = {
  spanId: "p30Other", fromPole: "P30-505934", toPole: "P40", type: "Fore Span",
  direction: "E", bearingDegrees: 90, lengthDisplay: "90'"
};
samePoleStrandState.spanSides.p30Other = { spanId: "p30Other", poleId: "P30-505934", proposedHOA: "19'2\"" };
const samePoleStrand = api.buildCompactPayload(samePoleStrandState).poles
  .find(pole => pole.id === "P30-505934").spans.find(span => span.to === "P32-719913");
assert.equal(samePoleStrand.hoa, 230, "a strand without its own height uses the one proposed on the same pole, like New fiber");

const pcoStrandState = structuredClone(sizedStrandState);
pcoStrandState.poles["P30-505934"].pcoActive = true;
const pcoStrandPayload = api.buildCompactPayload(pcoStrandState);
const pcoStrandSpan = pcoStrandPayload.poles.find(pole => pole.id === "P30-505934").spans
  .find(span => span.to === "P32-719913");
assert.equal("hoa" in pcoStrandSpan || "strand" in pcoStrandSpan, false, "a PCO pole keeps its strand span as geometry only");
assert.deepEqual(strandErrors(pcoStrandPayload, pcoStrandState), [], "the strand of a PCO pole does not block the export");

const externalStrandState = structuredClone(sizedStrandState);
Object.assign(externalStrandState.fiberAssignments[0], { spanId: "", externalTo: "P99", direction: "E" });
assert.deepEqual(strandErrors(api.buildCompactPayload(externalStrandState), externalStrandState), [],
  "a strand toward an outside pole does not block the export");

const unknownState = baseState("INTEC");
unknownState.settings.proposedOwner = "CenturyLink";
unknownState.settings.attachmentMessengerSize = "0.25";
unknownState.settings.fiberSizes = { "48CT Fiber": "0.44" };
["P1-A", "P2-B", "P3-C", "P4-D", "Unknown-1", "Unknown-2", "Unknown-3", "Unknown-4"]
  .forEach(poleId => { unknownState.poles[poleId] = { poleId }; });
const unknownSpan = (spanId, fromPole, toPole, bearingDegrees, lengthDisplay) => {
  unknownState.spans[spanId] = { spanId, fromPole, toPole, type: "Other", bearingDegrees, lengthDisplay };
};
unknownSpan("a", "P1-A", "Unknown-1", 180, "60'3\"");
unknownSpan("b", "P2-B", "Unknown-2", 0, "60'3\"");
unknownSpan("cd", "P3-C", "P4-D", 180, "157'9\"");
unknownSpan("dc", "P4-D", "P3-C", 0, "157'9\"");
unknownSpan("c", "P3-C", "Unknown-3", 180, "120'5\"");
unknownSpan("d", "P4-D", "Unknown-4", 1, "36'8\"");
unknownState.spanSides = {
  a: { spanId: "a", poleId: "P1-A", proposedHOA: "20'" }, b: { spanId: "b", poleId: "P2-B", proposedHOA: "21'" }
};
const telco = "Telco Bundles > 0.5\" Communication Bundle Msgr:0.242\"";
unknownState.spanComms = {
  c: { spanId: "c", poleId: "P3-C", owner: "CenturyLink", wireId: "w1", existingHOA: "18'", otherHOA: "17'", size: telco },
  d: { spanId: "d", poleId: "P4-D", owner: "CenturyLink", wireId: "w2", existingHOA: "16'", size: telco }
};
const route = (id, poleId, spanId, externalTo, direction, installType) => ({
  id, manual: true, poleId, spanId, externalTo, direction, fiberType: "48CT Fiber", installType
});
unknownState.fiberAssignments = [
  route("r1", "P1-A", "", "P2", "S", "NEW"), route("r2", "P2-B", "", "P1", "N", "NEW"),
  route("r3", "P3-C", "cd", "", "S", "OVERLASH"), route("r4", "P4-D", "cd", "", "N", "OVERLASH")
];
const fiberBySpan = currentState => {
  const result = {};
  api.buildCompactPayload(currentState).poles.forEach(pole => (pole.spans || []).forEach(span => {
    if ("fiber" in span) result[`${pole.id}>${span.to}`] = span.hoa;
  }));
  return result;
};
const omittedRoutes = currentState => Array.from(api.omittedFiberRoutes(api.buildCompactPayload(currentState), currentState));
assert.deepEqual(fiberBySpan(unknownState), {
  "P1-A>Unknown-1": 240, "P2-B>Unknown-2": 252, "P3-C>Unknown-3": 216, "P4-D>Unknown-4": 192
}, "plan routes use each pole's Unknown span, never the empty span across a pole in between; Overlash keeps the height before the move");
assert.deepEqual(omittedRoutes(unknownState), []);

const unmatchedState = structuredClone(unknownState);
unmatchedState.spans.b.lengthDisplay = "90'";
unmatchedState.spans.d.lengthDisplay = "60'";
assert.deepEqual(fiberBySpan(unmatchedState), {}, "Unknown spans are not guessed when the two poles disagree");
assert.deepEqual(omittedRoutes(unmatchedState), ["P1-A → P2", "P2-B → P1", "P3-C → P4-D", "P4-D → P3-C"],
  "routes left out of the export are reported");

const ambiguousState = structuredClone(unknownState);
ambiguousState.spans.a2 = { ...ambiguousState.spans.a, spanId: "a2", toPole: "Unknown-5", bearingDegrees: 182 };
assert.equal(Object.keys(fiberBySpan(ambiguousState)).some(key => key.startsWith("P1-A")), false, "two possible Unknown spans are not guessed");

const parallelState = structuredClone(unknownState);
parallelState.spanComms.c2 = { ...parallelState.spanComms.c, wireId: "w3", existingHOA: "16'6\"" };
assert.equal("P3-C>Unknown-3" in fiberBySpan(parallelState), false, "parallel messengers need a selected cable");
assert.deepEqual(omittedRoutes(parallelState), ["P3-C → Unknown-3"]);
parallelState.spanSides.c = { spanId: "c", poleId: "P3-C", attachmentWireKey: "c__P3-C__CenturyLink__w3" };
assert.equal(fiberBySpan(parallelState)["P3-C>Unknown-3"], 198, "the cable selected in Calculator sets the Overlash height");

const p10 = payload.poles.find(pole => pole.id === "P10");
const p10ToP11 = p10.spans.find(span => span.to === "P11");
const p10ToP12 = p10.spans.find(span => span.to === "P12");
assert.equal(p10ToP11.ug, true, "a normal pole must mark only the span toward a fully UG destination as UG");
assert.equal("fiber" in p10ToP11, false);
assert.equal(p10ToP12.ug, undefined);
assert.equal(p10ToP12.fiber, 144, "the other selected aerial direction must still receive fiber");

const p11 = payload.poles.find(pole => pole.id === "P11");
assert.ok(p11.spans.every(span => span.ug === true), "a pole with the UG action active must export every outgoing span as UG");
assert.ok(p11.spans.every(span => !("fiber" in span) && !("hoa" in span)));

assert.equal(JSON.stringify(api.validationErrors(payload, state)), JSON.stringify([]));
assert.equal(
  JSON.stringify(api.validationErrors({ sizes: { messenger: null, fiber: {} }, owner: "Wecom", poles: [{ id: "P-RISER", riser: { action: "raise", hoa: 318, fromHoa: 294 } }] })),
  JSON.stringify(["No proposed fiber to export", "Missing Riser Owner on P-RISER"])
);
const missingMessenger = structuredClone(payload);
missingMessenger.sizes.messenger = null;
assert.equal(JSON.stringify(api.validationErrors(missingMessenger)), JSON.stringify(["Missing Messenger Size"]));
const missingFiber = structuredClone(payload);
missingFiber.sizes.fiber[144] = null;
assert.equal(JSON.stringify(api.validationErrors(missingFiber)), JSON.stringify(["Missing 144CT Fiber Size"]));
const onlyUg = { sizes: { messenger: null, fiber: {} }, owner: "Wecom", poles: [{ id: "P1", spans: [{ to: "P2 UG", kind: "F", ug: true }] }] };
assert.equal(JSON.stringify(api.validationErrors(onlyUg)), JSON.stringify(["No proposed fiber to export"]));

const mstState = baseState("INTEC");
mstState.settings.proposedOwner = "CenturyLink";
mstState.settings.attachmentMessengerSize = "0.242";
mstState.settings.fiberSizes = { MST: "0.50" };
mstState.settings.fiberPlanDefaults = { mstPorts: "16" };
mstState.poles = { P1: { poleId: "P1" }, P2: { poleId: "P2" } };
mstState.spans = {
  MST_SPAN: { spanId: "MST_SPAN", fromPole: "P1", toPole: "P2", type: "Fore Span", direction: "E", bearingDegrees: 90, lengthDisplay: "100'" }
};
mstState.spanSides = {};
mstState.fiberAssignments = [{
  id: "manual-fiber:mst:1", manual: true, poleId: "P1", spanId: "MST_SPAN",
  fiberType: "MST", mstPorts: "16", installType: "OVERLASH"
}];
mstState.spanComms.mstMessenger = {
  spanId: "MST_SPAN", poleId: "P1", owner: "COMMUNICATION > Wecom Inc",
  size: "Telco Bundles > 0.5\" Communication Bundle Msgr:0.242\""
};
mstState.spanComms.ctlMessenger = {
  spanId: "MST_SPAN", poleId: "P1", owner: "Century Link", ownerBase: "Century Link",
  existingHOA: "18'", size: "Telco Bundles > 1\" Communication Bundle Msgr:0.242\""
};
const mstPayload = api.buildCompactPayload(mstState);
const mstSpan = mstPayload.poles.find(pole => pole.id === "P1").spans.find(span => span.to === "P2");
assert.equal(mstSpan.hoa, 216, "Overlash uses the existing Century Link HOA when no proposed HOA exists");
assert.equal(mstSpan.fiber, "MST", "MST is exported as its own fiber type rather than a CT count");
assert.equal(mstSpan.ports, 16, "MST port count is exported on the selected span");
assert.equal(mstSpan.overlash, true, "an explicit Fiber-tab Overlash reuses the selected owner's existing messenger");
assert.equal(api.hasProposedFiber(mstState), true, "a valid all-Overlash job is exportable without a proposed HOA");
assert.equal(mstPayload.sizes.fiber.MST, 0.5, "MST diameter comes from the global fiber-size map");
assert.equal("fiberDiameter" in mstSpan, false, "fiber diameter is not duplicated on individual spans");
assert.deepEqual(JSON.parse(JSON.stringify(api.validationErrors(mstPayload))), []);
const mixedFiberState = structuredClone(mstState);
mixedFiberState.settings.fiberSizes["24CT Fiber"] = "0.44";
mixedFiberState.spans.MIXED_SPAN = {
  spanId: "MIXED_SPAN", fromPole: "P1", toPole: "P3", type: "Fore Span",
  direction: "N", bearingDegrees: 0, lengthDisplay: "120'"
};
mixedFiberState.poles.P3 = { poleId: "P3" };
mixedFiberState.spanSides.MIXED_SPAN_P1 = { spanId: "MIXED_SPAN", poleId: "P1", proposedHOA: "20'" };
mixedFiberState.fiberAssignments.push({
  id: "manual-fiber:new:24ct", manual: true, poleId: "P1", spanId: "MIXED_SPAN",
  fiberType: "24CT Fiber", installType: "NEW"
});
const mixedFiberSpans = api.buildCompactPayload(mixedFiberState).poles.find(pole => pole.id === "P1").spans;
assert.equal(mixedFiberSpans.find(span => span.to === "P2").hoa, 216, "mixed work retains existing CTL HOA for Overlash");
assert.equal(mixedFiberSpans.find(span => span.to === "P3").hoa, 240, "mixed work retains proposed HOA for New fiber");
const missingMstPorts = structuredClone(mstPayload);
delete missingMstPorts.poles.find(pole => pole.id === "P1").spans[0].ports;
assert.deepEqual(
  JSON.parse(JSON.stringify(api.validationErrors(missingMstPorts))),
  ["Missing MST port count on P1 to P2"]
);
const missingMstSize = structuredClone(mstPayload);
missingMstSize.sizes.fiber.MST = null;
assert.deepEqual(JSON.parse(JSON.stringify(api.validationErrors(missingMstSize))), ["Missing MST Diameter"]);
mstState.settings.proposedOwner = "Wecom";
assert.equal(api.hasProposedFiber(mstState), false, "Overlash must not borrow the HOA from a different selected owner");
assert.equal(api.hasOverlashFiberPlan(mstState), true, "the UI can explain the owner mismatch for an Overlash plan");

const unclassifiedFiberState = structuredClone(state);
unclassifiedFiberState.makeReadyReferences[0].attachmentType = "";
const unclassifiedPayload = api.buildCompactPayload(unclassifiedFiberState);
assert.ok(
  api.validationErrors(unclassifiedPayload, unclassifiedFiberState).includes("Select New or Overlash for the fiber on P1 to P2"),
  "an exported fiber with no Excel installation type must be classified before export"
);

state.mr = [];
window.MRLogic.generateMRForPole("P1");
const mr = state.mr.find(item => item.poleId === "P1").text;
assert.match(mr, /Relocate CTL drop/);
assert.doesNotMatch(mr, /Relocate CTL drop[^\n]*with DG/i, "service drop MR must never include with DG");
assert.match(mr, /At HOA 18'10" raise CTL to HOA 20'\./, "regular fiber movement must remain beside service drop movement");

state.settings.attachmentMessengerSize = "";
state.settings.fiberSizes = { "72CT Fiber": "0.40" };
state.makeReadyReferences = [{ poleId: "P1", attachmentFiber: "72CT Fiber", attachmentDirectionTokens: ["E", "W", "S"], attachmentType: "New" }];
download = null;
assert.equal(api.exportCompactProposedJson(), false);
assert.equal(download, null, "invalid export must not download a file");
state.settings.attachmentMessengerSize = "0.242";
state.settings.projectProfile = "METRONET";
download = null;
assert.equal(api.exportCompactProposedJson(), false, "unsupported projects must not export AutoProposed JSON");
assert.equal(download, null, "unsupported projects must not download an AutoProposed file");
state.settings.projectProfile = "INTEC";
assert.equal(api.exportCompactProposedJson(), true);
assert.equal(download.filename, "pole_job_AutoProposed.json");
assert.equal("app" in download.payload, false);
assert.equal("commMakeReady" in download.payload, false);
let routedAutoProposed = null;
window.ProjectExport.downloadJobJson = (filename, payload) => {
  routedAutoProposed = { filename, payload };
  return true;
};
download = null;
assert.equal(api.exportCompactProposedJson(), true);
assert.equal(routedAutoProposed.filename, "pole_job_AutoProposed.json");
assert.equal(download, null, "the direct folder writer must prevent a duplicate browser download");
delete window.ProjectExport.downloadJobJson;
download = { filename: "pole_job_AutoProposed.json", payload: routedAutoProposed.payload };

state.settings.projectProfile = "OLSSON_OPPD";
state.settings.proposedOwner = "Cox";
download = null;
assert.equal(api.exportCompactProposedJson(), true, "Olsson OPPD with proposed fiber may export AutoProposed JSON");
assert.equal(download.payload.project, "OLSSON OPPD", "Olsson OPPD export uses the plugin-facing project name");
assert.equal(download.payload.owner, "Cox", "Olsson OPPD exports the selected proposal owner");

const fiberReferencesForExport = state.makeReadyReferences;
state.makeReadyReferences = [];
download = null;
assert.equal(api.hasProposedFiber(state), false, "fiber references without a proposed fiber must not pass export gating");
assert.equal(api.exportCompactProposedJson(), false, "export must require at least one proposed aerial fiber");
assert.equal(download, null, "a non-fiber payload must not download as AutoProposed");
state.settings.projectProfile = "OLSSON_OPPD";
state.settings.position = "OVERLASH";
assert.equal(api.allowsOverlashExportWithoutProposedFiber(state), true, "Olsson OPPD overlash mode may export without a new fiber proposal");
download = null;
assert.equal(api.exportCompactProposedJson(), true, "Olsson OPPD overlash export must not require a new proposed fiber");
assert.equal(download.payload.project, "OLSSON OPPD");
assert.equal(api.payloadHasProposedFiber(download.payload), false, "the overlash exception must not invent a new fiber attachment");
assert.equal(JSON.stringify(api.validationErrors(download.payload, state)), JSON.stringify([]));
state.settings.position = "TOP_COMM";
assert.equal(api.exportCompactProposedJson(), false, "Olsson OPPD still requires a proposed fiber outside overlash mode");
assert.equal(download.payload.project, "OLSSON OPPD", "a regular OPPD export without proposed fiber must not replace the last valid export");
state.makeReadyReferences = fiberReferencesForExport;

state = baseState("INTEC");
state.settings.attachmentMessengerSize = "0.25";
state.settings.fiberSizes = { "144CT Fiber": "0.62" };
state.makeReadyReferences = [];
state.poles = { P1: { poleId: "P1" }, P7: { poleId: "P7" }, P8: { poleId: "P8" } };
state.poleClassChecks = [{ poleId: "P1" }, { poleId: "P7" }, { poleId: "P8" }];
state.spans = {};
state.spanSides = {};
state.fiberAssignments = [];
[["P1", "P7", 90], ["P7", "P8", 90], ["P8", "P7", 270], ["P7", "P1", 270], ["P1", "P8", 0], ["P8", "P1", 180]].forEach(([from, to, bearing]) => {
  const spanId = `${from}-${to}`;
  state.spans[spanId] = { spanId, fromPole: from, toPole: to, length: "50", bearingDegrees: bearing, type: "Other" };
  state.spanSides[spanId] = { spanId, poleId: from, proposedHOA: "21'" };
  state.fiberAssignments.push({ id: spanId, manual: true, poleId: from, spanId, fiberType: "144CT Fiber", installType: "NEW" });
});
const fiberRoutes = payload => Array.from(payload.poles).flatMap(pole => Array.from(pole.spans || [])
  .filter(span => "fiber" in span).map(span => `${pole.id}-${span.to}`)).sort();
assert.deepEqual(fiberRoutes(api.buildCompactPayload(state)), ["P1-P7", "P1-P8", "P7-P1", "P7-P8", "P8-P1", "P8-P7"],
  "every saved route exports its fiber while P7 is aerial");
state.poles.P7.ugActive = true;
const ugRoutePayload = api.buildCompactPayload(state);
assert.deepEqual(fiberRoutes(ugRoutePayload), ["P1-P8", "P8-P1"],
  "fiber saved on a UG pole, or toward it, is not proposed; the other spans keep theirs");
const allRoutes = state.fiberAssignments;
state.fiberAssignments = allRoutes.filter(row => !row.spanId.includes("P7"));
assert.equal(JSON.stringify(api.buildCompactPayload(state)), JSON.stringify(ugRoutePayload),
  "saving fiber on a UG pole does not change the AutoProposed payload");

console.log("compact-autoproposed tests passed");
