"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const window = {};
for (const relativePath of ["js/export/auto-mr-export.js", "js/ui/fiber-tab-renderer.js"]) {
  const modulePath = path.join(__dirname, "..", relativePath);
  vm.runInNewContext(fs.readFileSync(modulePath, "utf8"), { window, console }, { filename: modulePath });
}
const FiberTabRenderer = window.FiberTabRenderer;

assert.deepEqual(
  Array.from(FiberTabRenderer.splitFiberComponents("6.6M 48CT Fiber (S/N) / MST (E/W) + 24CT Fiber (NW)")),
  ["6.6M 48CT Fiber (S/N)", "MST (E/W)", "24CT Fiber (NW)"]
);
assert.deepEqual(
  JSON.parse(JSON.stringify(FiberTabRenderer.parseFiberComponent("MST 8 Port (E/W)"))),
  { raw: "MST 8 Port (E/W)", fiberType: "MST", directions: ["E", "W"], mstPorts: "8" }
);
assert.equal(FiberTabRenderer.isFiberRowAssigned({ poleId: "P1", spanId: "S1", fiberType: "24CT Fiber" }), true);
assert.equal(FiberTabRenderer.isFiberRowAssigned({ poleId: "P1", spanId: "", fiberType: "MST" }), false,
  "a fiber row without a selected physical span should not unlock Midspan import");
const baseState = {
  settings: {
    fiberSizes: { "24CT Fiber": "0.44", MST: "0.50", "48CT Fiber": "0.46" },
    fiberPlanDefaults: { mstPorts: "16" }
  },
  poles: { P1: {}, P2: {}, P3: {} },
  poleClassChecks: [{ poleId: "P1" }, { poleId: "P2" }, { poleId: "P3" }],
  spans: {
    northFore: { spanId: "northFore", fromPole: "P1", toPole: "P2", bearingDegrees: 0, type: "Fore Span", spanIndex: 1 },
    northBack: { spanId: "northBack", fromPole: "P2", toPole: "P1", bearingDegrees: 180, type: "Back Span", spanIndex: 2 },
    east: { spanId: "east", fromPole: "P1", toPole: "P3", bearingDegrees: 90, type: "Fore Span", spanIndex: 3 }
  },
  makeReadyReferences: [
    {
      makeReadyId: "MR-1", makeReadyIndex: "1", poleId: "P1", collectionId: "COL-1",
      attachmentSizeRaw: "6.6M 24CT Fiber (N) / MST 8 Port (E)",
      attachmentType: "Overlash"
    },
    {
      makeReadyId: "MR-2", makeReadyIndex: "2", poleId: "P1", collectionId: "COL-1",
      attachmentSizeRaw: "6.6M 48CT Fiber (SW)", attachmentType: "New"
    }
  ],
  fiberAssignments: []
};

const initialRows = FiberTabRenderer.buildRows(baseState);
assert.equal(initialRows.length, 3, "fiber components are split into pole/span planning rows");
const initial24 = initialRows.find(row => row.fiberType === "24CT Fiber");
const initialMst = initialRows.find(row => row.fiberType === "MST");
const initial48 = initialRows.find(row => row.fiberType === "48CT Fiber");
assert.equal(initial24.spanId, "northFore", "reciprocal Fore/Back rows represent one physical span; Fore is preferred");
assert.equal(initial24.diameter, "0.44");
assert.equal(initial24.installType, "OVERLASH");
assert.equal(initialMst.mstPorts, "8", "an imported MST port count takes precedence over the bulk default");
assert.equal(initialMst.spanId, "east");
assert.equal(initialMst.installType, "OVERLASH");
assert.equal(initial48.spanId, "", "a direction without a matching span remains unassigned for manual selection");
assert.equal(initial48.installType, "NEW");

const messengerOnlyState = {
  settings: { attachmentMessengerSize: "0.242", fiberSizes: {} },
  poles: { P32: {}, P33: {} },
  poleClassChecks: [{ poleId: "P32" }, { poleId: "P33" }],
  spans: {
    p32ToP33: { spanId: "p32ToP33", fromPole: "P32", toPole: "P33", type: "Fore Span", bearingDegrees: 135, lengthDisplay: "100'" }
  },
  makeReadyReferences: [{
    makeReadyId: "MR-P32", poleId: "P32", attachmentSizeRaw: "6.6M (SE)",
    attachmentMessenger: "6.6M", attachmentFiber: "", attachmentDirectionTokens: ["SE"], attachmentType: "New"
  }],
  fiberAssignments: []
};
const messengerOnlyRows = FiberTabRenderer.buildRows(messengerOnlyState);
assert.equal(messengerOnlyRows.length, 1, "a Make Ready messenger reference without CT/MST still gets a plan row");
assert.equal(messengerOnlyRows[0].fiberType, "Messenger only", "6.6M (SE) is represented explicitly without inventing a fiber type");
assert.equal(messengerOnlyRows[0].spanId, "p32ToP33", "messenger-only direction maps to its connected physical span");
assert.equal(messengerOnlyRows[0].diameter, "0.242", "messenger-only row displays the global messenger size");
assert.equal(messengerOnlyRows[0].installType, "NEW");
assert.equal(FiberTabRenderer.isFiberRowAssigned(messengerOnlyRows[0]), false,
  "messenger-only plans do not unlock the O-CALC Midspan fiber import");
assert.equal(FiberTabRenderer.buildRows({ ...messengerOnlyState, poleClassChecks: [] }, { collectionOnly: true }).length, 0,
  "Fiber Assignment can explicitly restrict rows to Collection without changing shared AutoProposed readers");

const fullyUgPoleState = {
  settings: { attachmentMessengerSize: "0.242", fiberSizes: { "24CT Fiber": "0.44" } },
  poles: { "P1-F739640 STEEL UG": { poleId: "P1-F739640 STEEL UG", ugActive: true, ugSpanId: "ALL" }, P2: {} },
  poleClassChecks: [{ poleId: "P1-F739640 STEEL UG" }, { poleId: "P2" }],
  spans: {},
  makeReadyReferences: [{
    makeReadyId: "MR-UG-MESSENGER", poleId: "P1-F739640 STEEL UG", attachmentSizeRaw: "6.6M",
    attachmentMessenger: "6.6M", attachmentFiber: "", attachmentType: "New"
  }, {
    makeReadyId: "MR-UG-FIBER", poleId: "P1-F739640 STEEL UG", attachmentSizeRaw: "6.6M 24CT Fiber (N)",
    attachmentFiber: "24CT Fiber", attachmentType: "New"
  }],
  fiberAssignments: [{
    id: "manual-ug-fiber", manual: true, poleId: "P1-F739640 STEEL UG", fiberType: "24CT Fiber", installType: "NEW"
  }]
};
assert.equal(FiberTabRenderer.buildRows(fullyUgPoleState).length, 0,
  "an explicitly full-pole UG pole must not require fiber, messenger, install type, or span assignments");
assert.deepEqual(Array.from(FiberTabRenderer.collectFiberTypes(fullyUgPoleState)), [],
  "fiber types referenced only on full-pole UG poles do not populate the fiber plan");
const fullyUgHtml = renderFiberView(fullyUgPoleState);
assert.doesNotMatch(fullyUgHtml, /<option value="P1-F739640 STEEL UG"/,
  "full-pole UG poles are not offered in the individual aerial fiber selector");
assert.match(fullyUgHtml, /data-fiber-pole-option="P1-F739640 STEEL UG"[^>]*disabled/,
  "full-pole UG poles remain visible in the job pole list but cannot receive aerial fiber");
assert.match(fullyUgHtml, /fiber-pole-cell"><strong>P2<\/strong>/, "without a plan, the table still lists the job's poles");
assert.match(fullyUgHtml, /data-fiber-action="add-fiber" data-fiber-pole="P2"/, "a pole without fiber can receive a route by hand");
assert.match(fullyUgHtml, /fiber-pole-cell"[^>]*><strong>P1-F739640 STEEL UG<\/strong>/, "a full UG pole is listed too");
assert.doesNotMatch(fullyUgHtml, /data-fiber-pole="P1-F739640 STEEL UG"/, "a full UG pole does not offer aerial fiber");
assert.match(fullyUgHtml, /0 cable assignments/, "poles without fiber are not counted as routes");
assert.match(renderFiberView({ settings: {}, poles: {}, spans: {}, makeReadyReferences: [], fiberAssignments: [] }),
  /Import Collection poles to list them here/, "the table stays hidden until the job has poles");
const onlyUgHtml = renderFiberView({
  ...fullyUgPoleState,
  poles: { "P1-F739640 STEEL UG": fullyUgPoleState.poles["P1-F739640 STEEL UG"] }
});
assert.match(onlyUgHtml, /All poles are fully UG; no fiber assignment rows are needed/,
  "when every pole is blocked as UG, the empty state explains that no fiber data is required");
assert.match(onlyUgHtml, /All poles are fully UG; no fiber assignment rows are needed/,
  "an all-UG job has no aerial assignment rows");

const pcoPoleState = {
  ...fullyUgPoleState,
  poles: {
    P1: { poleId: "P1", pcoActive: true },
    P2: { poleId: "P2" }
  },
  poleClassChecks: [{ poleId: "P1" }, { poleId: "P2" }],
  makeReadyReferences: [{
    makeReadyId: "MR-PCO", poleId: "P1", attachmentSizeRaw: "6.6M 24CT Fiber (E)", attachmentType: "New"
  }],
  fiberAssignments: [{
    id: "manual-pco-fiber", manual: true, poleId: "P1", fiberType: "48CT Fiber", installType: "NEW"
  }]
};
assert.deepEqual(Array.from(FiberTabRenderer.buildRows(pcoPoleState), row => row.poleId), ["P1", "P1"],
  "PCO poles keep their fiber assignment rows");
assert.deepEqual(Array.from(FiberTabRenderer.collectFiberTypes(pcoPoleState)), ["24CT Fiber", "48CT Fiber"],
  "fiber types on PCO poles populate the assignment view");
assert.doesNotMatch(renderFiberView(pcoPoleState), /data-fiber-pole-option="P1"[^>]*disabled/,
  "PCO poles can receive aerial fiber");
const pcoPlanState = {
  settings: {}, makeReadyReferences: [], fiberAssignments: [],
  poles: { P1: { poleId: "P1", pcoActive: true }, P2: { poleId: "P2" }, P3: { poleId: "P3", pcoActive: true, ugActive: true } },
  poleClassChecks: [{ poleId: "P1" }, { poleId: "P2" }, { poleId: "P3" }],
  spans: {
    p1p2: { spanId: "p1p2", fromPole: "P1", toPole: "P2", bearingDegrees: 90, type: "Fore Span" },
    p2p3: { spanId: "p2p3", fromPole: "P2", toPole: "P3", bearingDegrees: 90, type: "Fore Span" }
  }
};
const pcoPlanReport = FiberTabRenderer.applyFiberPlan(pcoPlanState, {
  format: "pole-calculator-fiber-plan", version: 1,
  rows: [["P1", "P2"], ["P2", "P1"], ["P2", "P3"], ["P3", "P2"]]
    .map(([poleId, neighborPoleId]) => ({ poleId, neighborPoleId, installType: "OVERLASH", fiberType: "24CT Fiber" }))
});
assert.equal(pcoPlanReport.imported, 4, "routes from and toward PCO and UG poles are saved");
assert.equal(pcoPlanReport.ug, 2, "the import counts the routes held by the UG pole");
assert.deepEqual(Array.from(pcoPlanReport.skipped), [], "a UG pole does not reject its fiber plan rows");
const routeEnds = rows => Array.from(rows, row => `${row.poleId}:${row.spanId}`);
assert.deepEqual(routeEnds(FiberTabRenderer.buildRows(pcoPlanState)), ["P1:p1p2", "P2:p1p2"],
  "UG takes priority over PCO: exports read no fiber at either end and no route without a span");
const ugPlanHtml = renderFiberView(pcoPlanState);
assert.match(ugPlanHtml, /2 cable assignments/, "UG routes are not counted as aerial routes");
assert.equal((ugPlanHtml.match(/UG · not exported/g) || []).length, 2, "the table shows the saved UG routes at both ends");
assert.doesNotMatch(ugPlanHtml, /need a span/, "a route toward a UG pole does not ask for another span");
assert.equal(FiberTabRenderer.applyFiberPlan(pcoPlanState, {
  format: "pole-calculator-fiber-plan", version: 1,
  rows: [{ poleId: "P3", neighborPoleId: "P2", installType: "OVERLASH", fiberType: "24CT Fiber" }]
}).duplicates, 1, "importing the plan again does not duplicate a UG route");
pcoPlanState.poles.P3.ugActive = false;
assert.deepEqual(routeEnds(FiberTabRenderer.buildRows(pcoPlanState)), ["P1:p1p2", "P2:p1p2", "P2:p2p3", "P3:p2p3"],
  "removing UG brings the saved fiber back without importing again");
pcoPlanState.poles.P3.ugActive = true;
assert.equal(FiberTabRenderer.buildRows(pcoPlanState).length, 2, "marking UG again removes it from the exports");

const spanOnlyUgPoleState = {
  ...fullyUgPoleState,
  poles: { "P1-F739640 STEEL UG": { poleId: "P1-F739640 STEEL UG", ugActive: false, ugSpanId: "ALL" } },
  fiberAssignments: []
};
assert.equal(FiberTabRenderer.buildRows(spanOnlyUgPoleState).length, 2,
  "span-only UG work does not hide an otherwise aerial pole's fiber assignment");

const outOfOrderPolesState = {
  settings: baseState.settings,
  poles: { P1: {}, P10: {}, P2: {}, P3: {} },
  poleClassChecks: [{ poleId: "P1" }, { poleId: "P10" }, { poleId: "P2" }, { poleId: "P3" }],
  spans: {},
  makeReadyReferences: ["P1", "P10", "P2", "P3"].map((poleId, index) => ({
    makeReadyId: `MR-${index + 1}`,
    poleId,
    attachmentSizeRaw: "24CT Fiber",
    attachmentType: "New"
  })),
  fiberAssignments: []
};
assert.deepEqual(
  Array.from(FiberTabRenderer.buildRows(outOfOrderPolesState), row => row.poleId),
  ["P1", "P2", "P3", "P10"],
  "fiber assignments use natural pole order even when imported pole keys put P10 before P2"
);

const unknownPoleState = {
  settings: baseState.settings,
  poles: { P1: {}, P2: {}, P10: {}, "Unknown-S1": { poleId: "Unknown-S1", isGenerated: true } },
  poleClassChecks: [{ poleId: "P1" }, { poleId: "P2" }, { poleId: "P10" }],
  spans: {
    p1p2: { spanId: "p1p2", fromPole: "P1", toPole: "P2", bearingDegrees: 0, type: "Fore Span" },
    p2Unknown: { spanId: "p2Unknown", fromPole: "P2", toPole: "Unknown-S1", bearingDegrees: 90, type: "Other" }
  },
  makeReadyReferences: [],
  fiberAssignments: [{
    id: "saved-manual-p2", manual: true, poleId: "P2", spanId: "p1p2",
    fiberType: "24CT Fiber", installType: "NEW"
  }]
};
const savedFiberAssignments = JSON.stringify(unknownPoleState.fiberAssignments);
const unknownPoleHtml = renderFiberView(unknownPoleState);
assert.match(unknownPoleHtml, /data-fiber-action="select-all-poles"/);
assert.match(unknownPoleHtml, /data-fiber-action="invert-pole-selection"/,
  "the pole selector provides an invert-selection action");
assert.match(unknownPoleHtml, /data-fiber-action="select-no-poles"/);
assert.match(unknownPoleHtml, /data-fiber-plan-row="saved-manual-p2"/,
  "the pole selector does not remove an existing physical-span assignment row");
assert.equal(JSON.stringify(unknownPoleState.fiberAssignments), savedFiberAssignments,
  "rendering the simplified view preserves saved assignment state");
assert.doesNotMatch(unknownPoleHtml, /<option value="Unknown-S1"/,
  "generated Unknown poles are never shown as an option");
assert.doesNotMatch(unknownPoleHtml, /data-fiber-pole-option="Unknown-S1"/,
  "generated Unknown poles are omitted from the selectable job-pole list");
const knownPoleOptions = unknownPoleHtml.match(/<div class="fiber-pole-selection-grid">([^]*?)<\/div>/)?.[1] || "";
assert.ok(knownPoleOptions.indexOf('data-fiber-pole-option="P1"') < knownPoleOptions.indexOf('data-fiber-pole-option="P2"')
  && knownPoleOptions.indexOf('data-fiber-pole-option="P2"') < knownPoleOptions.indexOf('data-fiber-pole-option="P10"'),
"job poles, including ones without fiber, can be selected in natural order P1, P2, P10");

const editedState = {
  ...baseState,
  fiberAssignments: [{
    id: initial24.id,
    poleId: "P1",
    spanId: "east",
    diameter: "0.45",
    installType: "NEW"
  }]
};
const editedRows = FiberTabRenderer.buildRows(editedState);
const edited24 = editedRows.find(row => row.fiberType === "24CT Fiber");
assert.equal(edited24.id, initial24.id, "row identity remains stable when its selected span changes");
assert.equal(edited24.spanId, "east");
assert.equal(edited24.spanDirection, "E");
assert.equal(edited24.diameter, "0.44", "the global fiber diameter remains authoritative over legacy row overrides");
assert.equal(edited24.installType, "NEW");
const overriddenFiberTypes = FiberTabRenderer.collectFiberTypes({
  ...baseState,
  fiberAssignments: [{ id: initial24.id, poleId: "P1", spanId: "east", fiberType: "72CT Fiber" }]
});
assert.deepEqual(Array.from(overriddenFiberTypes), ["48CT Fiber", "72CT Fiber", "MST"],
  "global diameter controls reflect effective row types, not stale Excel types overridden by the operator");

const noImportedFiberState = {
  ...baseState,
  makeReadyReferences: [],
  fiberAssignments: [{
    id: "manual-fiber:1:1", manual: true, poleId: "P1", spanId: "east",
    fiberType: "MST", diameter: "0.50", mstPorts: "16", installType: "OVERLASH"
  }]
};
const manuallyAddedRows = FiberTabRenderer.buildRows(noImportedFiberState);
assert.equal(manuallyAddedRows.length, 1, "manual rows keep the Fiber view usable with no imported fibers");
assert.equal(manuallyAddedRows[0].sourceLabel, "Manual assignment");
assert.equal(manuallyAddedRows[0].spanDirection, "E");
assert.equal(manuallyAddedRows[0].mstPorts, "16");
assert.equal(manuallyAddedRows[0].installType, "OVERLASH");
const manualWithoutExcelType = FiberTabRenderer.buildRows({
  ...noImportedFiberState,
  fiberAssignments: [{ id: "manual-fiber:1:2", manual: true, poleId: "P1", spanId: "east", fiberType: "24CT Fiber" }]
});
assert.equal(manualWithoutExcelType[0].installType, "", "New/Overlash is not inherited from a global default for manual fibers");

const manuallyAddedMessengerOnly = FiberTabRenderer.buildRows({
  ...noImportedFiberState,
  settings: { ...baseState.settings, attachmentMessengerSize: "0.242" },
  fiberAssignments: [{
    id: "manual-messenger:1", manual: true, poleId: "P1", spanId: "east",
    fiberType: "Messenger only", installType: "NEW"
  }]
});
assert.equal(manuallyAddedMessengerOnly[0].fiberType, "Messenger only");
assert.equal(manuallyAddedMessengerOnly[0].diameter, "0.242", "manual Messenger only assignment uses the global messenger size");
assert.equal(manuallyAddedMessengerOnly[0].installType, "NEW");

const strandState = {
  ...noImportedFiberState,
  settings: { ...baseState.settings, attachmentMessengerSize: "0.25" },
  poles: JSON.parse(JSON.stringify(noImportedFiberState.poles)),
  fiberAssignments: []
};
const strandRow = { poleId: "P1", direction: "E", installType: "NEW", fiberType: "10MM Strand" };
const strandReport = FiberTabRenderer.applyFiberPlan(strandState, {
  format: "pole-calculator-fiber-plan", version: 1,
  rows: [strandRow, { ...strandRow, installType: "OVERLASH" }, { ...strandRow, fiberType: "Strand" }]
});
assert.equal(strandReport.imported, 1, "a 10MM strand without fiber can be imported");
assert.equal(strandReport.skipped.length, 2, "an Overlash strand or one without size is not imported");
const [strandPlanRow] = FiberTabRenderer.buildRows(strandState).filter(row => row.fiberType === "Messenger only");
assert.equal(strandPlanRow.messengerSize, "10M", "10MM on the staking sheet is the 10M messenger");
assert.equal(strandPlanRow.diameter, "0.306", "the strand uses the diameter of its own size");
assert.equal(strandState.poles.P1.metadata?.fiberAssignment?.messengerSize, undefined,
  "a strand never replaces the messenger of the pole's New fiber");

const staleFiberSettingsState = {
  ...baseState,
  settings: {
    fiberSizes: {
      "24CT Fiber": "0.44",
      "48CT Fiber": "0.46",
      "144CT Fiber": "0.51",
      MST: "0.50"
    }
  },
  makeReadyReferences: [{
    makeReadyId: "MR-144",
    poleId: "P1",
    attachmentSizeRaw: "6M 144CT Fiber (N/S)",
    attachmentType: "New"
  }],
  fiberAssignments: []
};
assert.deepEqual(
  Array.from(FiberTabRenderer.collectFiberTypes(staleFiberSettingsState)),
  ["144CT Fiber"],
  "the Fiber view only exposes fiber types present in the imported Excel references"
);
const staleFiberSettingsHtml = renderFiberView(staleFiberSettingsState);
assert.match(staleFiberSettingsHtml, /data-fiber-default="size:144CT Fiber"/);
assert.doesNotMatch(staleFiberSettingsHtml, /data-fiber-default="size:(?:24|48|72|96)CT Fiber"/,
  "unused fiber diameters from prior jobs are not offered for this plan");
assert.match(staleFiberSettingsHtml, /data-fiber-default="messengerDiameter:6M"/,
  "the selected per-pole messenger's diameter is configured globally");
assert.doesNotMatch(staleFiberSettingsHtml, /data-fiber-default="size:MST"/,
  "MST diameter is hidden until an MST assignment exists");
assert.match(staleFiberSettingsHtml, /data-fiber-group-messenger/,
  "messenger type is selected in the per-pole assignment controls");
assert.doesNotMatch(staleFiberSettingsHtml, /<th>MST PORTS<\/th>|class="fiber-ports-cell"/,
  "MST Ports column and cells are hidden when no MST fiber is planned");

function renderFiberView(state, extraEls = {}) {
  const container = { innerHTML: "", addEventListener() {} };
  FiberTabRenderer.create({
    els: { fiberPlanResults: container, ...extraEls },
    S: { getState: () => state },
    recordUndoSnapshot() {},
    markDirty() {},
    toast() {}
  }).render();
  return container.innerHTML;
}

function createInteractiveFiberView(state) {
  let innerHTML = "";
  let globalDiameterApplyDisabled = true;
  const container = {
    handlers: {},
    querySelector(selector) {
      if (selector !== '[data-fiber-action="apply-global-diameters"]') return null;
      return {
        get disabled() { return globalDiameterApplyDisabled; },
        set disabled(value) { globalDiameterApplyDisabled = Boolean(value); }
      };
    }
  };
  Object.defineProperty(container, "innerHTML", {
    get() { return innerHTML; },
    set(value) {
      innerHTML = value;
      const applyButton = value.match(/data-fiber-action="apply-global-diameters"([^>]*)>/)?.[1] || "";
      globalDiameterApplyDisabled = /\bdisabled\b/.test(applyButton);
    }
  });
  container.addEventListener = (type, handler) => { container.handlers[type] = handler; };
  const snapshots = [];
  const ui = FiberTabRenderer.create({
    els: { fiberPlanResults: container },
    S: { getState: () => state },
    recordUndoSnapshot: () => snapshots.push(JSON.stringify(state.fiberAssignments || [])),
    markDirty() {},
    toast() {}
  });
  ui.render();
  return {
    container,
    snapshots,
    clickPole(poleId, modifiers = {}) {
      const pole = { dataset: { fiberPoleOption: poleId } };
      container.handlers.click({
        ...modifiers,
        target: { closest: selector => selector === "[data-fiber-pole-option]" ? pole : null }
      });
    },
    clickAction(action, targetId) {
      const button = { dataset: { fiberAction: action, fiberPole: targetId, fiberAssignment: targetId } };
      container.handlers.click({
        target: { closest: selector => selector === "[data-fiber-pole-option]" ? null : button }
      });
    },
    changeFiberType(fiberType) {
      container.handlers.change({ target: { dataset: { fiberGroupType: "" }, value: fiberType } });
    },
    changeMessengerSize(messengerSize) {
      container.handlers.change({ target: { dataset: { fiberGroupMessenger: "" }, value: messengerSize } });
    },
    changeGlobalInstallType(installType) {
      container.handlers.change({ target: { dataset: { fiberGlobalInstall: "" }, value: installType } });
    },
    changeGlobalDiameter(field, value) {
      container.handlers.change({ target: { dataset: { fiberDefault: field }, value } });
    },
    inputGlobalDiameter(field, value) {
      container.handlers.input({ target: { dataset: { fiberDefault: field }, value } });
    }
  };
}

assert.doesNotMatch(renderFiberView({ ...noImportedFiberState, fiberAssignments: [] }), /data-fiber-default="mstPorts"/);
assert.match(renderFiberView(noImportedFiberState), /data-fiber-default="mstPorts"/, "global MST ports control appears when an MST row exists");
assert.match(renderFiberView(noImportedFiberState), /<option value="Messenger only"/, "an operator can manually add a messenger-only attachment");
assert.doesNotMatch(renderFiberView(noImportedFiberState), /data-fiber-field="diameter"/, "individual spans do not override the global diameter");
const messengerOnlyHtml = renderFiberView(messengerOnlyState);
assert.match(messengerOnlyHtml, /<option value="Messenger only" selected>Messenger only<\/option>/,
  "messenger-only Make Ready rows are labeled explicitly in Fiber Assignment");
const groupedRowsHtml = renderFiberView(baseState);
assert.match(groupedRowsHtml, /<th>MST PORTS<\/th>/, "MST Ports column appears when the plan includes MST");
assert.match(groupedRowsHtml, /data-fiber-field="mstPorts"/, "MST row exposes its port selector when MST exists");
assert.match(groupedRowsHtml, /class="fiber-pole-cell" rowspan="3"><strong>P1<\/strong><\/td>/, "consecutive rows for one pole share a row-spanning pole cell");
assert.equal((groupedRowsHtml.match(/class="fiber-pole-cell"[^>]*><strong>P1</g) || []).length, 1, "the repeated pole label is rendered once per pole group");
assert.match(groupedRowsHtml, /class="fiber-actions-cell"/, "Actions remains a per-fiber row so manual fibers can be removed individually");
assert.ok(groupedRowsHtml.indexOf("<th>INSTALL</th><th>DIRECTION</th><th>SPAN</th>") >= 0, "Direction follows Install and precedes Span");
assert.doesNotMatch(groupedRowsHtml, /MR ATTACHMENT|fiber-mr-attachment-cell/);
const orderedPoleOptions = renderFiberView(outOfOrderPolesState).match(/<div class="fiber-pole-selection-grid">([^]*?)<\/div>/)?.[1] || "";
assert.ok(
  orderedPoleOptions.indexOf('data-fiber-pole-option="P1"') < orderedPoleOptions.indexOf('data-fiber-pole-option="P2"')
    && orderedPoleOptions.indexOf('data-fiber-pole-option="P2"') < orderedPoleOptions.indexOf('data-fiber-pole-option="P3"')
    && orderedPoleOptions.indexOf('data-fiber-pole-option="P3"') < orderedPoleOptions.indexOf('data-fiber-pole-option="P10"'),
  "the all-poles selector is in natural numeric order"
);

// Adding to a pole without fiber creates one route and keeps the others listed.
const emptyPlanState = {
  settings: { fiberSizes: {} },
  poles: { P10: { poleId: "P10" }, P2: { poleId: "P2" }, P1: { poleId: "P1" } },
  poleClassChecks: [{ poleId: "P10" }, { poleId: "P2" }, { poleId: "P1" }],
  spans: { a: { spanId: "a", fromPole: "P1", toPole: "P2", type: "Fore Span", bearingDegrees: 90, lengthDisplay: "100'" } },
  makeReadyReferences: [],
  fiberAssignments: []
};
const listedPoles = html => Array.from(html.matchAll(/fiber-pole-cell"[^>]*><strong>([^<]+)</g), match => match[1]);
const emptyPlanUi = createInteractiveFiberView(emptyPlanState);
assert.deepEqual(listedPoles(emptyPlanUi.container.innerHTML), ["P1", "P2", "P10"], "all poles are listed in natural order");
assert.deepEqual(emptyPlanState.fiberAssignments, [], "listing the poles does not create routes");
emptyPlanUi.clickAction("add-fiber", "P2");
assert.deepEqual(Array.from(emptyPlanState.fiberAssignments, row => [row.poleId, row.spanId, row.manual, row.installType]), [["P2", "", true, "NEW"]]);
assert.equal(emptyPlanUi.snapshots.length, 1, "the new route can be undone");
assert.deepEqual(listedPoles(emptyPlanUi.container.innerHTML), ["P1", "P2", "P10"], "the other poles stay listed");
assert.match(emptyPlanUi.container.innerHTML, /1 cable assignments/);

const groupUiState = {
  ...unknownPoleState,
  fiberAssignments: []
};
const groupUi = createInteractiveFiberView(groupUiState);
groupUi.clickPole("P1");
groupUi.clickPole("P2", { shiftKey: true });
assert.match(groupUi.container.innerHTML, /2 selected/,
  "Shift-click selects a contiguous pole range for group assignment");
groupUi.changeFiberType("48CT Fiber");
groupUi.changeMessengerSize("6M");
groupUi.changeGlobalInstallType("NEW");
groupUi.clickAction("add-selected-poles");
assert.deepEqual(
  Array.from(groupUiState.fiberAssignments, row => [row.poleId, row.fiberType, row.spanId]),
  [["P1", "48CT Fiber", "p1p2"], ["P2", "48CT Fiber", "p1p2"]],
  "group assignment creates one route per actual span at each selected pole"
);
assert.equal(groupUiState.poles.P1.metadata.fiberAssignment.messengerSize, "6M",
  "the messenger selected with a group fiber assignment is stored per pole");
assert.equal(groupUiState.poles.P2.metadata.fiberAssignment.messengerSize, "6M");
assert.equal(groupUi.snapshots.length, 1, "group assignment is captured as one undoable change");
const sourceId = groupUiState.fiberAssignments[0].id;
assert.match(groupUi.container.innerHTML, /data-fiber-action="add-fiber"/);
groupUi.clickAction("add-fiber", "P1");
groupUi.clickAction("add-fiber", "P1");
assert.equal(groupUi.container.innerHTML.match(/data-fiber-action="add-fiber" data-fiber-pole="P1"/g).length, 1, "each pole has one add button");
assert.equal(groupUiState.fiberAssignments.length, 3);
assert.equal(groupUi.snapshots.length, 2);
const added = groupUiState.fiberAssignments[2];
assert.equal(added.poleId, "P1");
assert.equal(added.spanId, "");
assert.equal(added.fiberType, "48CT Fiber");
assert.equal(added.installType, "NEW");
assert.match(groupUi.container.innerHTML, /rowspan="2"/);
groupUi.clickAction("remove", added.id);
assert.equal(groupUiState.fiberAssignments.length, 2);
assert.equal(groupUiState.fiberAssignments[0].id, sourceId);
groupUi.clickAction("select-no-poles");
groupUi.clickPole("P10");
groupUi.changeFiberType("72CT Fiber");
groupUi.changeGlobalInstallType("NEW");
groupUi.clickAction("add-selected-poles");
assert.equal(groupUiState.fiberAssignments[2].poleId, "P10",
  "a pole without any imported fiber can be selected and assigned a new fiber row");
assert.equal(groupUiState.fiberAssignments[2].spanId, "",
  "a pole with no modeled physical span does not get an invented connection");

const invertSelectionState = {
  settings: {},
  poles: { P1: { poleId: "P1", ugActive: true, ugSpanId: "ALL" }, P2: {}, P3: {} },
  poleClassChecks: [{ poleId: "P1" }, { poleId: "P2" }, { poleId: "P3" }],
  spans: {},
  makeReadyReferences: [],
  fiberAssignments: []
};
const invertSelectionUi = createInteractiveFiberView(invertSelectionState);
invertSelectionUi.clickPole("P2");
invertSelectionUi.clickAction("invert-pole-selection");
assert.match(invertSelectionUi.container.innerHTML, /data-fiber-pole-option="P1"[^>]*disabled/,
  "invert selection does not enable a fully UG pole");
assert.match(invertSelectionUi.container.innerHTML, /data-fiber-pole-option="P2"[^>]*aria-pressed="false"/,
  "invert selection deselects an eligible pole that was selected");
assert.match(invertSelectionUi.container.innerHTML, /data-fiber-pole-option="P3"[^>]*aria-pressed="true"/,
  "invert selection selects the remaining eligible pole");

const globalInstallState = {
  settings: { fiberSizes: { "24CT Fiber": "0.44" }, fiberPlanDefaults: {} },
  poles: { P1: {}, P2: {}, P3: {} },
  poleClassChecks: [{ poleId: "P1" }, { poleId: "P2" }, { poleId: "P3" }],
  spans: {
    p1p2: { spanId: "p1p2", fromPole: "P1", toPole: "P2", bearingDegrees: 0, type: "Fore Span" },
    p2p3: { spanId: "p2p3", fromPole: "P2", toPole: "P3", bearingDegrees: 0, type: "Fore Span" }
  },
  makeReadyReferences: [
    { makeReadyId: "INSTALL-1", poleId: "P1", attachmentSizeRaw: "6.6M 24CT Fiber (N)", attachmentType: "New" },
    { makeReadyId: "INSTALL-2", poleId: "P2", attachmentSizeRaw: "6.6M 24CT Fiber (S)", attachmentType: "New" },
    { makeReadyId: "INSTALL-3", poleId: "P2", attachmentSizeRaw: "6.6M (S)", attachmentMessenger: "6.6M", attachmentType: "New" }
  ],
  fiberAssignments: []
};
const globalInstallUi = createInteractiveFiberView(globalInstallState);
globalInstallUi.changeGlobalInstallType("OVERLASH");
assert.match(globalInstallUi.container.innerHTML, /data-fiber-action="apply-global-install"[^>]*>Apply to All Routes/,
  "a global New/Overlash control can apply a selected install type to current routes");
globalInstallUi.clickAction("apply-global-install");
const globallyInstalledRows = FiberTabRenderer.buildRows(globalInstallState, { collectionOnly: true });
assert.deepEqual(Array.from(globallyInstalledRows.filter(row => row.fiberType === "24CT Fiber"), row => row.installType),
  ["OVERLASH", "OVERLASH"], "global Overlash overrides imported fiber routes");
assert.equal(globallyInstalledRows.find(row => row.fiberType === "Messenger only")?.installType, "NEW",
  "global Overlash keeps messenger-only routes New");
assert.equal(globalInstallState.settings.fiberPlanDefaults.installType, "OVERLASH",
  "global install selection is saved as the default for routes added later");
assert.equal(globalInstallUi.snapshots.length, 1, "bulk install change is captured as one undoable change");
globalInstallUi.clickPole("P3");
globalInstallUi.changeFiberType("48CT Fiber");
globalInstallUi.changeMessengerSize("6M");
globalInstallUi.clickAction("add-selected-poles");
assert.equal(FiberTabRenderer.buildRows(globalInstallState).find(row => row.poleId === "P3")?.installType, "OVERLASH",
  "a newly created route inherits the saved global install default");

const diameterState = {
  ...baseState,
  fiberAssignments: []
};
const diameterUi = createInteractiveFiberView(diameterState);
assert.match(diameterUi.container.innerHTML, /data-fiber-action="apply-global-diameters"[^>]*disabled/,
  "global diameter changes start unapplied");
assert.match(diameterUi.container.innerHTML, /<input[^>]*readonly[^>]*data-fiber-default="size:24CT Fiber"/,
  "a global diameter reads as a plain value until it is edited");
{
  const input = { value: "0.44", readOnly: true, dataset: { fiberDefault: "size:24CT Fiber" }, matches: () => true };
  const apply = () => diameterUi.container.querySelector('[data-fiber-action="apply-global-diameters"]').disabled;
  diameterUi.container.handlers.dblclick({ target: input });
  assert.equal(input.readOnly, false, "a double-click opens the value");
  input.value = "0.9";
  diameterUi.container.handlers.input({ target: input });
  assert.equal(apply(), false);
  diameterUi.container.handlers.keydown({ target: input, key: "Escape", preventDefault() {} });
  assert.deepEqual([input.value, input.readOnly, apply()], ["0.44", true, true], "Escape discards the edit");
}
diameterUi.inputGlobalDiameter("size:24CT Fiber", "0.47");
assert.equal(diameterUi.container.querySelector('[data-fiber-action="apply-global-diameters"]').disabled, false,
  "typing a global diameter enables Apply immediately without requiring blur");
diameterUi.changeGlobalDiameter("messengerDiameter:6.6M", "0.28");
assert.equal(diameterState.settings.fiberSizes["24CT Fiber"], "0.44",
  "editing a global diameter does not save it before the operator accepts it");
assert.equal(diameterState.settings.fiberPlanDefaults.messengerDiameters?.["6.6M"], undefined);
assert.equal(diameterUi.container.querySelector('[data-fiber-action="apply-global-diameters"]').disabled, false,
  "the global diameter button enables after a staged value changes");
diameterUi.clickAction("apply-global-diameters");
assert.equal(diameterState.settings.fiberSizes["24CT Fiber"], "0.47");
assert.equal(diameterState.settings.fiberPlanDefaults.messengerDiameters["6.6M"], "0.28");
assert.equal(diameterState.settings.attachmentMessengerSize, "0.28",
  "applying 6.6M diameter also updates the legacy messenger-size setting used by exports");
assert.equal(diameterUi.snapshots.length, 1, "global diameters are accepted as one undoable change");

const portsState = { ...noImportedFiberState, settings: { ...baseState.settings, fiberPlanDefaults: {} }, fiberAssignments: [
  { id: "mst", manual: true, poleId: "P1", spanId: "east", fiberType: "MST", mstPorts: "8", installType: "NEW" }
] };
const portsUi = createInteractiveFiberView(portsState);
portsUi.changeGlobalDiameter("mstPorts", "16");
assert.equal(portsState.fiberAssignments[0].mstPorts, "8", "the port count waits for Apply");
portsUi.changeGlobalDiameter("size:MST", "0.3");
portsUi.clickAction("apply-global-diameters");
assert.equal(portsState.fiberAssignments[0].mstPorts, "16", "one Apply sets the ports on every MST route");
assert.ok(Object.values(portsState.settings.fiberSizes).includes("0.3"), "the same Apply sets the diameters");
assert.equal(portsUi.snapshots.length, 1);
portsUi.changeGlobalDiameter("size:MST", "0.31");
portsState.fiberAssignments[0].mstPorts = "8";
portsUi.clickAction("apply-global-diameters");
assert.equal(portsState.fiberAssignments[0].mstPorts, "8", "applying only diameters keeps the ports of each route");

const multiSpanPoleState = {
  settings: { fiberSizes: { "144CT Fiber": "0.50" }, fiberPlanDefaults: { messengerDiameters: { "6.6M": "0.25" } } },
  poles: { P2: {}, P3: {}, P4: {} },
  poleClassChecks: [{ poleId: "P2" }, { poleId: "P3" }, { poleId: "P4" }],
  spans: {
    p2p3: { spanId: "p2p3", fromPole: "P2", toPole: "P3", type: "Back Span", bearingDegrees: 90, spanIndex: 2 },
    p3p4: { spanId: "p3p4", fromPole: "P3", toPole: "P4", type: "Fore Span", bearingDegrees: 90, spanIndex: 3 }
  },
  makeReadyReferences: [],
  fiberAssignments: []
};
const multiSpanUi = createInteractiveFiberView(multiSpanPoleState);
multiSpanUi.clickPole("P3");
multiSpanUi.changeFiberType("144CT Fiber");
multiSpanUi.changeMessengerSize("6.6M");
multiSpanUi.changeGlobalInstallType("NEW");
multiSpanUi.clickAction("add-selected-poles");
assert.deepEqual(
  Array.from(FiberTabRenderer.buildRows(multiSpanPoleState).filter(row => row.poleId === "P3"), row => [row.spanId, row.spanDirection]),
  [["p2p3", "W"], ["p3p4", "E"]],
  "one selected pole with two real connections creates separate W and E fiber routes"
);
assert.equal(window.AutoMRExport.attachmentSizeForPole(
  multiSpanPoleState, "P3", "6.6M", FiberTabRenderer.buildRows(multiSpanPoleState)
), "6.6M 144CT Fiber (W/E)");

const importedUndirectedState = {
  ...multiSpanPoleState,
  makeReadyReferences: [{ poleId: "P3", attachmentSizeRaw: "6.6M 144CT Fiber", attachmentType: "New" }],
  fiberAssignments: []
};
assert.equal(FiberTabRenderer.buildRows(importedUndirectedState).length, 2);
assert.deepEqual(Array.from(FiberTabRenderer.buildRows(importedUndirectedState), row => [row.spanId, row.spanDirection]),
  [["p2p3", "W"], ["p3p4", "E"]],
  "an imported attachment with no direction uses each real connected span direction automatically");
const importedUndirectedUi = createInteractiveFiberView(importedUndirectedState);
importedUndirectedUi.clickPole("P3");
importedUndirectedUi.changeFiberType("144CT Fiber");
importedUndirectedUi.changeMessengerSize("6.6M");
importedUndirectedUi.changeGlobalInstallType("NEW");
importedUndirectedUi.clickAction("add-selected-poles");
assert.deepEqual(
  Array.from(FiberTabRenderer.buildRows(importedUndirectedState).filter(row => row.poleId === "P3"), row => [row.spanId, row.spanDirection]),
  [["p2p3", "W"], ["p3p4", "E"]],
  "applying an undirected imported component reuses its pending row and fills each real route without leaving a blank duplicate"
);

const externalPoleState = {
  settings: { fiberSizes: { "24CT Fiber": "0.44" }, fiberPlanDefaults: { messengerDiameters: { "10M": "0.30" } } },
  poles: { P10: {} },
  poleClassChecks: [{ poleId: "P10" }],
  spans: {},
  makeReadyReferences: [],
  fiberAssignments: []
};
externalPoleState.poles.P10.metadata = { fiberAssignment: { messengerSize: "10M" } };
externalPoleState.fiberAssignments = [{
  id: "saved-external-route", manual: true, poleId: "P10", externalTo: "PXX", direction: "E",
  fiberType: "24CT Fiber", installType: "NEW"
}];
const externalUi = createInteractiveFiberView(externalPoleState);
assert.match(externalUi.container.innerHTML, /data-fiber-field="externalTo" value="PXX"/,
  "previously saved outside-Collection routes remain editable in the assignment table");
assert.match(externalUi.container.innerHTML, /<option value="E" selected>E<\/option>/);
assert.doesNotMatch(externalUi.container.innerHTML, /For a destination outside Collection|data-fiber-action="add-external-route"/,
  "the separate external-destination group-add panel is removed from the UI");

assert.equal(FiberTabRenderer.isNewMessengerAllowed("6M"), true);
assert.equal(FiberTabRenderer.isNewMessengerAllowed("6.6M"), true);
assert.equal(FiberTabRenderer.isNewMessengerAllowed("10M"), false,
  "New fiber is limited to 6M and 6.6M messenger sizes");
assert.equal(FiberTabRenderer.messengerDiameterFor("6M"), "0.242");
assert.equal(FiberTabRenderer.messengerDiameterFor("6.6M"), "0.25");
assert.equal(FiberTabRenderer.messengerDiameterFor("25M"), "0.519");

const overlashNoMessengerState = {
  settings: { fiberSizes: { "24CT Fiber": "0.44" }, fiberPlanDefaults: {} },
  poles: { P1: {}, P2: {} },
  poleClassChecks: [{ poleId: "P1" }, { poleId: "P2" }],
  spans: { p1p2: { spanId: "p1p2", fromPole: "P1", toPole: "P2", type: "Fore Span", bearingDegrees: 90 } },
  makeReadyReferences: [],
  fiberAssignments: []
};
const overlashNoMessengerUi = createInteractiveFiberView(overlashNoMessengerState);
overlashNoMessengerUi.clickPole("P1");
overlashNoMessengerUi.changeFiberType("24CT Fiber");
overlashNoMessengerUi.changeGlobalInstallType("OVERLASH");
overlashNoMessengerUi.clickAction("add-selected-poles");
assert.equal(overlashNoMessengerState.fiberAssignments.length, 1,
  "Overlash adds the fiber route without requiring a new messenger");
assert.equal(overlashNoMessengerState.fiberAssignments[0].installType, "OVERLASH");
assert.equal(overlashNoMessengerState.poles.P1.metadata, undefined,
  "Overlash does not write a new messenger to the pole");
assert.equal(FiberTabRenderer.buildRows(overlashNoMessengerState)[0].messengerSize, "",
  "a manual Overlash route remains messenger-free when the pole has no existing messenger");

const duplicateAndConflictState = {
  ...overlashNoMessengerState,
  fiberAssignments: [
    { id: "duplicate-1", manual: true, poleId: "P1", spanId: "p1p2", fiberType: "24CT Fiber", installType: "OVERLASH" },
    { id: "duplicate-2", manual: true, poleId: "P1", spanId: "p1p2", fiberType: "24CT Fiber", installType: "OVERLASH" },
    { id: "conflict-1", manual: true, poleId: "P1", spanId: "p1p2", fiberType: "48CT Fiber", installType: "OVERLASH" }
  ]
};
const dedupedRows = FiberTabRenderer.buildRows(duplicateAndConflictState);
assert.equal(dedupedRows.length, 2, "identical fiber routes are not duplicated");
assert.equal(dedupedRows.every(row => row.conflict === true), true,
  "different fibers on the same direction are marked for review");

const fiberPlanImportState = JSON.parse(JSON.stringify(baseState));
fiberPlanImportState.makeReadyReferences = [];
fiberPlanImportState.fiberAssignments = [];
fiberPlanImportState.poles = { P1: { poleId: "P1" }, P2: { poleId: "P2" }, P3: { poleId: "P3" } };
const fiberPlanReport = FiberTabRenderer.applyFiberPlan(fiberPlanImportState, {
  format: "pole-calculator-fiber-plan",
  version: 1,
  rows: [
    { poleNumber: "1", installType: "New", messengerSize: "6.6M", fiberType: "144CT", direction: "N", neighborPoleId: "P2", sourceRow: 4 },
    { poleId: "P1", installType: "Overlash", fiberType: "72CT Fiber", direction: "E", neighborPoleId: "P3", sourceRow: 5 },
    { poleId: "P2", installType: "Overlash", fiberType: "24CT Fiber", externalTo: "PXX", direction: "W", sourceRow: 6 },
    { poleId: "P1", installType: "New", messengerSize: "6.6M", fiberType: "144CT Fiber", direction: "N", neighborPoleId: "P2", sourceRow: 7 },
    { poleNumber: "99", installType: "Overlash", fiberType: "24CT Fiber", direction: "N", sourceRow: 8 }
  ]
});
assert.equal(fiberPlanReport.imported, 3, "the Fiber Assignment plan imports valid physical and external routes");
assert.equal(fiberPlanReport.duplicates, 1, "the Fiber Assignment plan skips an identical route");
assert.equal(fiberPlanReport.skipped.length, 1, "the Fiber Assignment plan reports an unresolved pole");
assert.ok(fiberPlanReport.skipped[0].route, "a skipped plan row names its planned route");
assert.deepEqual(JSON.parse(JSON.stringify(FiberTabRenderer.groupSkippedRows([
  { row: 1, reason: "P7 is fully UG.", route: "7 → P6" },
  { row: 2, reason: "Fiber type is missing or invalid.", route: "" },
  { row: 3, reason: "P7 is fully UG.", route: "6 → P7" }
]))), [
  { reason: "P7 is fully UG.", routes: ["7 → P6", "6 → P7"] },
  { reason: "Fiber type is missing or invalid.", routes: ["Row 2"] }
], "skipped plan rows are grouped by reason");
assert.equal(fiberPlanImportState.poles.P1.metadata.fiberAssignment.messengerSize, "6.6M",
  "New Fiber Assignment plan rows store the selected messenger per pole");
assert.equal(fiberPlanImportState.poles.P2.metadata, undefined,
  "Overlash Fiber Assignment plan rows do not create a new messenger");
assert.equal(fiberPlanImportState.fiberAssignments.find(row => row.externalTo === "PXX")?.direction, "W",
  "external Fiber Assignment routes retain their explicit destination and direction");

const sizedPlan = {
  format: "pole-calculator-fiber-plan", version: 1,
  fiberSizes: { "24CT Fiber": 0.44, MST: 0.25 },
  messengerDiameters: { "6.6M": 0.25 },
  rows: [
    { poleId: "P1", neighborPoleId: "P2", installType: "NEW", messengerSize: "6.6M", fiberType: "24CT Fiber" },
    { poleId: "P2", neighborPoleId: "P1", installType: "NEW", messengerSize: "6.6M", fiberType: "24CT Fiber" },
    { poleId: "P2", neighborPoleId: "P3", installType: "OVERLASH", fiberType: "MST", mstPorts: 8 },
    { poleId: "P3", neighborPoleId: "P2", installType: "OVERLASH", fiberType: "MST", mstPorts: 8 }
  ]
};
const sizedPlanState = fiberSizes => ({
  settings: { fiberSizes, fiberPlanDefaults: {} },
  poles: { P1: { poleId: "P1" }, P2: { poleId: "P2" }, P3: { poleId: "P3" } },
  poleClassChecks: [{ poleId: "P1" }, { poleId: "P2" }, { poleId: "P3" }],
  spans: {
    a: { spanId: "a", fromPole: "P1", toPole: "P2", type: "Fore Span", bearingDegrees: 90 },
    b: { spanId: "b", fromPole: "P2", toPole: "P3", type: "Fore Span", bearingDegrees: 90 }
  },
  makeReadyReferences: [], fiberAssignments: []
});
const sizedState = sizedPlanState({});
const bareRows = sizedPlan.rows.map(({ mstPorts, ...row }) => row);
FiberTabRenderer.applyFiberPlan(sizedState, { format: sizedPlan.format, version: 1, rows: bareRows });
assert.ok(FiberTabRenderer.buildRows(sizedState).every(row => !row.diameter), "a plan without diameters still imports");
assert.deepEqual(Array.from(FiberTabRenderer.missingFiberPlanData(sizedState)), ["diameters", "MST ports"], "the import names what the plan left out");
const completed = FiberTabRenderer.applyFiberPlan(sizedState, sizedPlan);
assert.equal(FiberTabRenderer.missingFiberPlanData(sizedState).length, 0);
assert.equal(completed.imported, 0);
assert.equal(completed.duplicates, 4);
assert.equal(completed.changed, true, "re-importing a complete plan fills the missing data");
const completedRows = FiberTabRenderer.buildRows(sizedState);
assert.equal(completedRows.length, 4);
assert.deepEqual(Array.from(completedRows, row => row.diameter), ["0.44", "0.44", "0.25", "0.25"]);
assert.ok(completedRows.filter(row => row.fiberType === "MST").every(row => row.mstPorts === "8"));
const presetState = sizedPlanState({ "24CT Fiber": "0.5" });
const presetReport = FiberTabRenderer.applyFiberPlan(presetState, sizedPlan);
assert.equal(presetState.settings.fiberSizes["24CT Fiber"], "0.5", "an operator diameter is never replaced");
assert.match(presetReport.warnings[0].reason, /24CT Fiber diameter stays 0\.5/);
const mixedHtml = renderFiberView(sizedState);
assert.equal((mixedHtml.match(/data-fiber-pole-messenger="P2"/g) || []).length, 1, "a mixed pole offers a messenger only on its New route");
assert.doesNotMatch(mixedHtml, /data-fiber-pole-messenger="P3"/, "an Overlash-only pole offers no messenger");

// An edited direction reaches the MR text and survives importing the plan again.
const directionRow = FiberTabRenderer.buildRows(sizedState).find(row => row.poleId === "P1");
const directionStored = sizedState.fiberAssignments.find(row => row.id === directionRow.id);
const directionHandlers = {};
const directionContainer = { innerHTML: "", addEventListener: (type, handler) => { directionHandlers[type] = handler; } };
FiberTabRenderer.create({
  els: { fiberPlanResults: directionContainer }, S: { getState: () => sizedState },
  recordUndoSnapshot() {}, markDirty() {}, toast() {}
}).render();
const changeAssignment = (field, value) => directionHandlers.change({
  target: { dataset: { fiberAssignment: directionRow.id, fiberField: field }, value }
});
const currentDirection = () => FiberTabRenderer.buildRows(sizedState).find(row => row.id === directionRow.id).spanDirection;
const editedDirection = directionRow.spanDirection === "SW" ? "NE" : "SW";
assert.match(directionContainer.innerHTML, /data-fiber-field="directionOverride"/, "a span route offers an editable direction");
changeAssignment("directionOverride", editedDirection);
assert.equal(currentDirection(), editedDirection);
assert.ok(directionContainer.innerHTML.includes(`<option value="${editedDirection}" selected>${editedDirection}</option>`));
assert.equal(FiberTabRenderer.applyFiberPlan(sizedState, sizedPlan).imported, 0,
  "an edited direction does not duplicate the route on a later import");
changeAssignment("spanId", directionRow.spanId);
assert.equal(currentDirection(), directionRow.spanDirection, "selecting a span restores its modeled direction");
sizedState.fiberAssignments[sizedState.fiberAssignments.findIndex(row => row.id === directionRow.id)] = directionStored;

// The job default is Overlash, so blank Calculator sides resolve as Overlash.
const calculatorSides = new Map();
const sideKey = (spanId, poleId) => `${spanId}|${poleId}`;
window.AppStore = {
  getSpanSide: (spanId, poleId) => calculatorSides.get(sideKey(spanId, poleId)) || null,
  upsertSpanSide: side => calculatorSides.set(sideKey(side.spanId, side.poleId), side)
};
window.Calculations = { isOverlashSide: side => side.attachmentTypeOverride !== "NEW" };
const resetSides = () => Object.values(sizedState.spans).forEach(span => [span.fromPole, span.toPole]
  .forEach(poleId => window.AppStore.upsertSpanSide({ spanId: span.spanId, poleId, attachmentTypeOverride: "" })));
const newRoutes = Array.from(FiberTabRenderer.buildRows(sizedState)).filter(row => row.installType === "NEW");
const mismatchPoles = () => Array.from(FiberTabRenderer.installTypeMismatches(sizedState), row => row.poleId);
resetSides();
assert.deepEqual(mismatchPoles(), newRoutes.map(row => row.poleId), "only New routes are compared");
assert.match(renderFiberView(sizedState), /Calculator uses Overlash settings/);

// A choice on the reciprocal record of the same span counts for the route.
const plannedSpan = sizedState.spans[newRoutes[0].spanId];
sizedState.spans.reciprocal = { ...plannedSpan, spanId: "reciprocal", fromPole: plannedSpan.toPole, toPole: plannedSpan.fromPole, type: "Back Span" };
resetSides();
window.AppStore.upsertSpanSide({ spanId: "reciprocal", poleId: newRoutes[0].poleId, attachmentTypeOverride: "NEW" });
assert.equal(mismatchPoles().includes(newRoutes[0].poleId), false, "New chosen on either record clears the notice");

resetSides();
assert.equal(FiberTabRenderer.applyNewInstallToCalculator(sizedState), newRoutes.length);
assert.deepEqual(mismatchPoles(), []);
assert.equal(FiberTabRenderer.applyNewInstallToCalculator(sizedState), 0, "a second import changes nothing");
assert.doesNotMatch(renderFiberView(sizedState), /Calculator uses Overlash settings/, "matching installs show no notice");
assert.equal(window.AppStore.getSpanSide("reciprocal", newRoutes[0].poleId).attachmentTypeOverride, "NEW");

resetSides();
window.AppStore.upsertSpanSide({ spanId: newRoutes[0].spanId, poleId: newRoutes[0].poleId, attachmentTypeOverride: "OVERLASH" });
FiberTabRenderer.applyNewInstallToCalculator(sizedState);
assert.deepEqual(mismatchPoles(), [newRoutes[0].poleId], "an Overlash chosen by the operator is kept and still reported");
delete window.AppStore;
delete window.Calculations;

assert.doesNotMatch(renderFiberView(strandState), /MR only|does not include a strand/, "a strand row is Ready like any exported route");
assert.match(renderFiberView(strandState), /class="fiber-pole-selection hidden"/, "Choose poles stays hidden for now");

// The Span selector offers every aerial span of the pole, also on a route that
// the plan sends outside the job, and the direction follows the chosen span.
const spanChoiceState = {
  settings: { projectProfile: "INTEC", fiberSizes: { "24CT Fiber": "0.44" }, fiberPlanDefaults: {} },
  poles: { P1: {}, P2: {}, P3: { ugActive: true, ugSpanId: "ALL" }, "Unknown-S9": { poleId: "Unknown-S9", isGenerated: true } },
  poleClassChecks: [{ poleId: "P1" }, { poleId: "P2" }, { poleId: "P3" }],
  spans: {
    p1p2: { spanId: "p1p2", fromPole: "P1", toPole: "P2", bearingDegrees: 90, type: "Fore Span" },
    p1p3: { spanId: "p1p3", fromPole: "P1", toPole: "P3", bearingDegrees: 0, type: "Other" },
    p1Unknown: { spanId: "p1Unknown", fromPole: "P1", toPole: "Unknown-S9", bearingDegrees: 225, type: "Fore Span" }
  },
  makeReadyReferences: [],
  fiberAssignments: [
    { id: "to-p2", manual: true, poleId: "P1", spanId: "p1p2", fiberType: "24CT Fiber", installType: "NEW" },
    { id: "to-p12", manual: true, poleId: "P1", externalTo: "P12", direction: "S", fiberType: "24CT Fiber", installType: "NEW" }
  ]
};
const spanChoiceHandlers = {};
const assignedUnknown = {
  ...spanChoiceState,
  makeReadyReferences: [{ poleId: "P1", attachmentSizeRaw: "6.6M 24CT Fiber (SW)", attachmentType: "New" }],
  fiberAssignments: [{ ...spanChoiceState.fiberAssignments[0], spanId: "p1Unknown" }]
};
assert.deepEqual(Array.from(FiberTabRenderer.buildRows(assignedUnknown), row => row.spanId), ["p1Unknown"]);
assignedUnknown.fiberAssignments[0].installType = "OVERLASH";
assert.equal(FiberTabRenderer.buildRows(assignedUnknown).length, 2, "different installations must remain visible");
const spanChoiceToasts = [];
const spanChoiceContainer = { innerHTML: "", addEventListener: (type, handler) => { spanChoiceHandlers[type] = handler; } };
FiberTabRenderer.create({
  els: { fiberPlanResults: spanChoiceContainer }, S: { getState: () => spanChoiceState },
  recordUndoSnapshot() {}, markDirty() {}, toast: message => spanChoiceToasts.push(message)
}).render();
const chooseSpan = (id, value) => spanChoiceHandlers.change({ target: { dataset: { fiberAssignment: id, fiberField: "spanId" }, value } });
const spanChoiceRow = id => FiberTabRenderer.buildRows(spanChoiceState).find(row => row.id === id);
const spanCell = id => spanChoiceContainer.innerHTML.split(`data-fiber-plan-row="${id}"`)[1].split("fiber-span-cell")[1].split("</td>")[0];
for (const id of ["to-p2", "to-p12"]) {
  assert.match(spanCell(id), /value="p1p2"/, `${id} offers the span to a job pole`);
  assert.match(spanCell(id), /value="p1Unknown"/, `${id} offers the span that ends at an Unknown point`);
  assert.doesNotMatch(spanCell(id), /value="p1p3"/, "a span to a full UG pole takes no aerial fiber");
}
assert.match(spanCell("to-p12"), /data-fiber-field="externalTo" value="P12"/, "the outside destination stays editable");
chooseSpan("to-p12", "p1Unknown");
assert.equal(spanChoiceRow("to-p12").spanId, "p1Unknown");
assert.equal(spanChoiceRow("to-p12").externalTo, "");
assert.equal(spanChoiceRow("to-p12").spanDirection, "SW", "the direction changes to the one of the chosen span");
assert.equal(spanChoiceRow("to-p12").plannedTo, "P12", "the planned destination is remembered");
assert.equal(FiberTabRenderer.applyFiberPlan(spanChoiceState, {
  format: "pole-calculator-fiber-plan", version: 1,
  rows: [{ poleId: "P1", externalTo: "P12", direction: "S", fiberType: "24CT Fiber", installType: "New", messengerSize: "6.6M" }]
}).imported, 0, "importing the plan again does not add the outside route a second time");
chooseSpan("to-p2", "p1Unknown");
assert.equal(spanChoiceRow("to-p2").spanId, "p1p2", "a span already used by the same fiber is not taken");
assert.equal(FiberTabRenderer.buildRows(spanChoiceState).length, 2, "no route disappears from the table");
assert.match(spanChoiceToasts.at(-1), /already has 24CT Fiber on that span/);
const outsideOption = spanCell("to-p12").match(/value="([^"]*)"[^>]*>P12/)[1];
chooseSpan("to-p12", outsideOption);
assert.equal(spanChoiceRow("to-p12").externalTo, "P12", "the outside destination can be selected again");
assert.equal(spanChoiceRow("to-p12").spanDirection, "SW", "returning to it keeps the visible direction");
spanChoiceState.fiberAssignments = [];
assert.ok(!FiberTabRenderer.applyFiberPlan(spanChoiceState, {
  format: "pole-calculator-fiber-plan", version: 1,
  rows: [{ poleId: "P1", fiberType: "24CT Fiber", installType: "New", messengerSize: "6.6M" }]
}).skipped.length);
assert.deepEqual(Array.from(FiberTabRenderer.buildRows(spanChoiceState), row => row.spanId), ["p1p2"],
  "automatic routes still leave out Unknown endpoints");

const collectionUnknownSuffix = {
  jobName: "Synthetic back span",
  settings: { projectProfile: "INTEC", attachmentMessengerSize: "0.25", fiberSizes: { "24CT Fiber": "0.44" } },
  poles: { P5: {}, "P6-Unknown": { poleId: "P6-Unknown" }, "Unknown-S1": { isGenerated: true } },
  excelReviewSource: { collection: { rows: [{ Id: "P5" }, { Id: "P6-Unknown" }] } },
  spans: {
    S1: { spanId: "S1", fromPole: "P5", toPole: "P6-Unknown", bearingDegrees: 90, type: "Fore Span" },
    S2: { spanId: "S2", fromPole: "P5", toPole: "Unknown-S1", bearingDegrees: 0, type: "Other" }
  },
  makeReadyReferences: [{ poleId: "P6-Unknown", attachmentSizeRaw: "6.6M 24CT Fiber (W)", attachmentType: "New" }],
  fiberAssignments: [],
  mr: [{ poleId: "P6-Unknown", text: "Attach at proposed HOA." }]
};
assert.ok(Array.from(FiberTabRenderer.collectionJobPoleIds(collectionUnknownSuffix)).includes("P6-Unknown"),
  "a real Collection pole with an Unknown suffix remains eligible");
assert.deepEqual(Array.from(FiberTabRenderer.buildRows(collectionUnknownSuffix, { collectionOnly: true }), row => row.spanId), ["S1"],
  "the Collection pole retains its back span");
const backExport = window.AutoMRExport.inspect(collectionUnknownSuffix).payload.poles[0];
assert.equal(backExport.id, "P6-Unknown");
assert.equal(backExport.assignments[0].kind, "B", "export span kind is relative to the selected pole");
assert.equal(backExport.assignments[0].to, "P5");
assert.equal(backExport.attachmentSize, "6.6M 24CT Fiber (W)");

console.log("fiber tab tests passed");
