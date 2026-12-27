"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const window = {
  AppStore: { canonicalPoleIdentity: value => String(value || "").trim().toUpperCase().replace(/\s+STEEL$/, "") },
  ExcelImport: {
    pick(row, names) {
      for (const name of names) if (Object.prototype.hasOwnProperty.call(row, name)) return row[name];
      return "";
    }
  }
};
["js/export/autoexisting-export.js", "js/domain/existing-insulators.js", "js/ui/pla-existing-renderer.js"].forEach(file => {
  const filename = path.join(__dirname, "..", file);
  vm.runInNewContext(fs.readFileSync(filename, "utf8"), { window }, { filename });
});
const api = window.ExistingInsulators;
const plain = value => JSON.parse(JSON.stringify(value));

const spans = [];
const wires = [];
function connect(from, to, bearing, rows) {
  [[from, to, bearing], [to, from, (bearing + 180) % 360]].forEach(([pole, linked, degrees]) => {
    const spanId = `${pole}>${linked}`;
    spans.push({ Id: pole, "Span Id": spanId, "Span Length.bearing.display": `${degrees.toFixed(2)}°`, "Linked Collection.Title": linked });
    rows.forEach(row => wires.push({ Id: pole, "Span Id": spanId, ...row }));
  });
}
const POWER = "UTILITY > Example Power";
const pins = { Insulator: "Pin 8.38\" APS", Construction: "CROSSARM_X1", Size: "Primary > A", Quantity: "3", Owner: POWER };
const suspension = { Insulator: "Suspension APS", Construction: "ON_POLE", Size: "Secondary > A", Quantity: "1", Owner: POWER };
const deadend = { ...suspension, Insulator: "Deadend APS" };
const bolt = owner => ({ Insulator: "Three Bolt", Construction: "ON_POLE", Size: "CATV Bundles > A", Quantity: "1", Owner: `COMMUNICATION > ${owner}` });
// P1 - P2 - P3 run east; P4 is north of P2.
connect("P1", "P2 STEEL", 89, [pins, suspension, bolt("Example Cable"), bolt("Example Phone")]);
connect("P2 STEEL", "P3", 91, [pins, suspension, bolt("Example Cable")]);
connect("P2 STEEL", "P4", 1, [{ ...pins, Quantity: "2" }, suspension, deadend, { ...bolt("Example Cable"), Insulator: "J-Hook" }]);

const poles = {};
["P1", "P2 STEEL", "P3", "P4"].forEach(id => {
  poles[id] = { poleId: id, sequence: id.slice(0, 2), isGenerated: false, metadata: { plaExisting: { yearInstalled: "2000" } } };
});
const state = {
  jobName: "Example",
  settings: { projectProfile: "INTEC" },
  poles,
  poleIdAliases: {},
  excelReviewSource: { collection: { rows: Object.keys(poles).map(Id => ({ Id })) }, spans: { rows: spans }, spanWires: { rows: wires } }
};
const find = (layer, poleIds, owner = "") => api.inspect(state).groups.find(group => group.layer === layer && group.owner === owner
  && group.members.map(member => member.poleId).join() === poleIds);
function choose(group, choice, poleId = "") {
  const element = poleId ? group.members.find(member => member.poleId === poleId).id : "";
  Object.entries(api.changesForChoice(state, group.id, choice, element)).forEach(([id, insulatorSides]) => {
    poles[id].metadata.plaExisting = { ...poles[id].metadata.plaExisting, insulatorSides };
  });
}

assert.equal(api.inspect(state).groups.length, 5, "Deadend, J-Hook and crossarms without a center pin are not listed");
const pinLine = find("PIN", "P1,P2 STEEL,P3");
const mainLine = find("SUSPENSION", "P1,P2 STEEL,P3");
assert.ok(pinLine && mainLine, "connected poles on one line form one group");
assert.ok(find("SUSPENSION", "P2 STEEL,P4"), "a crossing line at the same pole is separate");
assert.ok(find("THREE_BOLT", "P1,P2 STEEL", "Example Phone"), "Three Bolt groups are split by owner");
assert.deepEqual(plain(mainLine.sides.map(api.compassLabel)), ["N", "S"], "an east-west line offers its two physical sides");
assert.equal(api.inspect(state).pendingCount, 5);
let payload = window.AutoExistingExport.inspect(state).payload;
assert.equal(payload.poles.some(pole => "insulators" in pole), false, "undecided lines are not exported");
assert.equal(payload.singleBoltInline, true);
assert.equal(window.AutoExistingExport.inspect(state).canExport, true, "undecided lines do not block the export");

const [north, south] = mainLine.sides.map(String);
choose(mainLine, south);
let cable = find("THREE_BOLT", "P1,P2 STEEL,P3", "Example Cable");
assert.equal(cable.choice, south, "Three Bolt proposes the side of the power on the same line");
assert.equal(cable.fromPower, true);
choose(cable, north);
cable = find("THREE_BOLT", "P1,P2 STEEL,P3", "Example Cable");
assert.equal(cable.choice, north, "a choice on the line replaces the proposal");
assert.equal(cable.fromPower, false);

choose(mainLine, north, "P2 STEEL");
let current = find("SUSPENSION", "P1,P2 STEEL,P3");
assert.deepEqual(plain(current.members.map(member => member.differs)), [false, true, false], "the pole that differs is highlighted");
choose(current, "KEEP");
current = find("SUSPENSION", "P1,P2 STEEL,P3");
assert.deepEqual(plain(current.members.map(member => member.choice)), ["KEEP", north, "KEEP"], "a pole decision wins over a later line decision");
choose(current, "", "P2 STEEL");
assert.equal(find("SUSPENSION", "P1,P2 STEEL,P3").members[1].choice, "KEEP", "clearing a pole decision returns it to its line");
assert.deepEqual(plain(api.changesForChoice(state, pinLine.id, "INLINE")), {}, "a center pin cannot be set Inline");

choose(pinLine, south);
payload = plain(window.AutoExistingExport.inspect(state).payload);
const second = payload.poles.find(pole => pole.id === "P2 STEEL");
assert.deepEqual(second.insulators.map(item => item.layer), ["PIN", "THREE_BOLT"], "Keep as is is not exported");
assert.deepEqual(second.insulators[0], { layer: "PIN", axisDegrees: 90, action: "SIDE", sideDegrees: 180 });
assert.equal(payload.poles[0].insulators.find(item => item.owner === "Example Cable").sideDegrees, 359, "each pole follows its own line direction");

const schema = JSON.parse(fs.readFileSync(path.join(__dirname, "..", "schemas", "autoexisting.schema.json"), "utf8"));
const allowed = schema.$defs.insulator.properties;
payload.poles.flatMap(pole => pole.insulators || []).forEach(item => {
  Object.keys(item).forEach(key => assert.ok(allowed[key], `${key} is part of the contract`));
  schema.$defs.insulator.required.forEach(key => assert.ok(key in item));
  assert.ok(allowed.layer.enum.includes(item.layer) && allowed.action.enum.includes(item.action));
});

// A new import can move a bearing slightly without losing the decision.
spans.forEach(span => { if (span.Id === "P1") span["Span Length.bearing.display"] = "93.00°"; });
assert.equal(api.compassLabel(api.inspect(state).groups.find(group => group.layer === "PIN").choice), "S");

const results = { innerHTML: "" };
window.PlaExistingRenderer.create({
  S: { getState: () => state },
  els: { plaExistingResults: results },
  escapeHtml: value => String(value ?? "").replace(/[&<>"]/g, char => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;" })[char]),
  wireEditableEvents() {}
}).render();
assert.match(results.innerHTML, /<h3>Insulators<\/h3>/);
assert.match(results.innerHTML, /data-scope="plaExistingSingleBolt"[^>]*checked/);
assert.equal((results.innerHTML.match(/data-insulator-group=/g) || []).length, 5);

console.log("Existing insulator side tests passed.");
