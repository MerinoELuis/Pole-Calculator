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
const names = set => set.stops.map(stop => stop.poleId).join();
const find = poleIds => api.inspect(state).sets.find(set => names(set) === poleIds);
const layer = (set, name) => set.layers.find(item => item.layer === name);
function apply(changes) {
  Object.entries(changes).forEach(([id, fields]) => {
    poles[id].metadata.plaExisting = { ...poles[id].metadata.plaExisting, ...fields };
  });
}
const choose = (poleIds, name, choice) => apply(api.changesForSide(state, find(poleIds).id, name, choice));
const edit = (poleIds, action, value) => apply(api.changesForSet(state, find(poleIds).id, action, value));
const stopId = (poleIds, poleId) => find(poleIds).stops.find(stop => stop.poleId === poleId).id;

assert.deepEqual(plain(api.inspect(state).sets.map(names)), ["P1,P2 STEEL,P3", "P4"], "the junction belongs to the through line only");
let main = find("P1,P2 STEEL,P3");
assert.deepEqual(plain(main.layers.map(item => item.layer)), ["PIN", "SUSPENSION", "THREE_BOLT"], "one set holds each insulator type of the line");
assert.deepEqual(plain(find("P4").layers.map(item => item.layer)), ["SUSPENSION"], "Deadend, J-Hook and crossarms without a center pin are not listed");
assert.deepEqual(plain(main.sides.map(api.compassLabel)), ["North", "South"], "an east-west line offers its two physical sides");
assert.equal(api.inspect(state).pendingCount, 2);
let payload = window.AutoExistingExport.inspect(state).payload;
assert.equal(payload.poles.some(pole => "insulators" in pole), false, "undecided lines are not exported");
assert.equal(payload.singleBoltInline, true, "Single Bolt Inline is on by default");
assert.equal(window.AutoExistingExport.inspect(state).canExport, true, "undecided lines do not block the export");

const [north, south] = main.sides.map(String);
choose("P1,P2 STEEL,P3", "SUSPENSION", south);
main = find("P1,P2 STEEL,P3");
assert.equal(layer(main, "PIN").choice, "", "each insulator type has its own side");
assert.equal(layer(main, "THREE_BOLT").choice, south, "Three Bolt proposes the side of the power");
assert.equal(layer(main, "THREE_BOLT").fromPower, true);
choose("P1,P2 STEEL,P3", "THREE_BOLT", north);
main = find("P1,P2 STEEL,P3");
assert.equal(layer(main, "THREE_BOLT").choice, north, "a chosen side replaces the proposal");
assert.equal(layer(main, "THREE_BOLT").fromPower, false);
assert.deepEqual(plain(api.changesForSide(state, main.id, "PIN", "INLINE")), {}, "a center pin cannot be set Inline");

choose("P1,P2 STEEL,P3", "PIN", south);
assert.equal(find("P1,P2 STEEL,P3").pending, false);
payload = plain(window.AutoExistingExport.inspect(state).payload);
const second = payload.poles.find(pole => pole.id === "P2 STEEL");
assert.deepEqual(second.insulators.map(item => item.layer), ["PIN", "SUSPENSION", "THREE_BOLT", "THREE_BOLT"], "the undecided crossing line is not exported");
assert.deepEqual(second.insulators[0], { layer: "PIN", axisDegrees: 90, action: "SIDE", sideDegrees: 180 });
assert.equal(payload.poles[0].insulators.find(item => item.owner === "Example Cable").sideDegrees, 359, "each pole uses its own line direction");

// Editing the poles of a set.
edit("P1,P2 STEEL,P3", "remove", stopId("P1,P2 STEEL,P3", "P2 STEEL"));
assert.ok(find("P1,P3") && find("P2 STEEL"), "a removed pole gets its own set and the rest stay together");
assert.equal(layer(find("P2 STEEL"), "SUSPENSION").choice, south, "editing a set keeps the chosen sides");
choose("P2 STEEL", "SUSPENSION", north);
assert.deepEqual(plain(find("P2 STEEL").differs), ["P2 STEEL"], "a pole opposite to both neighbors is reported");
assert.equal(layer(find("P1,P3"), "SUSPENSION").choice, south, "neighbors are not corrected");
assert.ok(find("P4"), "editing the through line leaves the branch independent");
edit("P1,P3", "add", stopId("P2 STEEL", "P2 STEEL"));
main = find("P1,P2 STEEL,P3");
assert.equal(layer(main, "SUSPENSION").choice, "MIXED", "a set with both sides asks for one");
assert.equal(main.pending, true);
{
  const inspection = api.inspect(state);
  assert.equal(api.setOptions(inspection, inspection.sets[0]).sets.length, 0, "a line in another direction cannot join");
}
edit("P1,P2 STEEL,P3", "remove", stopId("P1,P2 STEEL,P3", "P1"));
edit("P2 STEEL,P3", "join", find("P1").id);
assert.ok(find("P1,P2 STEEL,P3"), "two sets can be joined");
apply(api.clearSets(state));
assert.equal(find("P1,P2 STEEL,P3").edited, false, "Reset returns to the automatic sets");

// A branch with different hardware at its two ends still forms one line.
connect("P4", "P5", 1, [bolt("Example Cable")]);
poles.P5 = { poleId: "P5", sequence: "P5", metadata: { plaExisting: { yearInstalled: "2000" } } };
state.excelReviewSource.collection.rows.push({ Id: "P5" });
assert.ok(find("P4,P5"));
choose("P4,P5", "SUSPENSION", String(find("P4,P5").sides[0]));
assert.equal(layer(find("P1,P2 STEEL,P3"), "SUSPENSION").choice, "MIXED");
assert.equal(api.payloadByPole(state)["P2 STEEL"].filter(item => item.layer === "SUSPENSION").length, 1);
assert.equal(api.payloadByPole(state).P5.some(item => item.layer === "SUSPENSION"), false);

// A terminal Deadend stays visible on the branch, with no per-pole adjustment.
connect("P5", "P6", 0, [deadend]);
poles.P6 = { poleId: "P6", sequence: "P6", metadata: {} };
state.excelReviewSource.collection.rows.push({ Id: "P6" });
const branch = find("P4,P5,P6");
assert.ok(branch.stops.find(stop => stop.poleId === "P6").inline);
assert.ok(!api.changesForSide(state, branch.id, "THREE_BOLT", String(branch.sides[0])).P6);
assert.equal(api.payloadByPole(state).P6, undefined);
// Inline on one layer stays in place while the same layer is edited elsewhere.
const protectedEntry = { layer: "SUSPENSION", owner: "", axisDegrees: 90, action: "INLINE" };
poles.P1.metadata.plaExisting.insulatorSides = [protectedEntry];
const beforeSideEdit = plain(api.payloadByPole(state).P1);
choose("P1,P2 STEEL,P3", "SUSPENSION", south);
assert.deepEqual(plain(api.payloadByPole(state).P1), beforeSideEdit);
assert.equal(api.payloadByPole(state)["P2 STEEL"].find(entry => entry.layer === "SUSPENSION").sideDegrees, 180);

// Once all members share the choice it is a group setting again.
choose("P1,P2 STEEL,P3", "SUSPENSION", "INLINE");
assert.equal(layer(find("P1,P2 STEEL,P3"), "SUSPENSION").choice, "INLINE");
choose("P1,P2 STEEL,P3", "SUSPENSION", north);
assert.equal(layer(find("P1,P2 STEEL,P3"), "SUSPENSION").choice, north, "a uniform Inline group can be edited again");

// The map follows the measured bearings: north is up.
const map = api.layout(state);
assert.ok(map.positions.get("P3").x > map.positions.get("P2").x && map.positions.get("P2").x > map.positions.get("P1").x);
assert.ok(map.positions.get("P4").y < map.positions.get("P2").y);

// A line that slowly turns is split before its two sides become ambiguous.
for (let index = 0; index < 8; index += 1) {
  connect(`C${index}`, `C${index + 1}`, 10 + index * 20, [suspension]);
}
for (let index = 0; index < 9; index += 1) {
  poles[`C${index}`] = { poleId: `C${index}`, sequence: `C${index}`, isGenerated: false, metadata: { plaExisting: { yearInstalled: "2000" } } };
}
state.excelReviewSource.collection.rows = Object.keys(poles).map(Id => ({ Id }));
const curve = api.inspect(state).sets.filter(set => set.stops[0].poleId.startsWith("C"));
assert.ok(curve.length > 1);
assert.ok(curve.every(set => set.stops.every(stop => api.axisDelta(stop.axisDegrees, set.axisDegrees) <= 60)));

console.log("Existing insulator side tests passed.");
