"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

// Load the application scripts in page order up to the validations.
const root = path.join(__dirname, "..");
const store = new Map();
const sandbox = {
  console,
  localStorage: { getItem: key => store.get(key) ?? null, setItem: (key, value) => store.set(key, value), removeItem: key => store.delete(key) }
};
sandbox.window = sandbox;
vm.createContext(sandbox);
const scripts = Array.from(fs.readFileSync(path.join(root, "index.html"), "utf8").matchAll(/<script src="(js\/[^"?]+)/g), match => match[1]);
for (const script of scripts.slice(0, scripts.indexOf("js/rules/validations.js") + 1)) {
  vm.runInContext(fs.readFileSync(path.join(root, script), "utf8"), sandbox, { filename: script });
}
const { AppStore: S, Calculations: C, MRLogic: MR } = sandbox;

function resagLines(profile, drops) {
  S.setState({
    settings: { projectProfile: profile, showServiceDrop: true, showResagServiceDrop: true },
    poles: Object.fromEntries(["P1", ...drops.map((_, index) => `P${index + 2}`)].map(poleId => [poleId, { poleId }])),
    spans: Object.fromEntries(drops.map((drop, index) => [`S${index}`, {
      spanId: `S${index}`, fromPole: "P1", toPole: `P${index + 2}`, type: "Fore Span",
      direction: drop.direction, environment: drop.environment, environmentClearance: drop.clearance
    }])),
    spanComms: Object.fromEntries(drops.map((drop, index) => [`C${index}`, {
      spanId: `S${index}`, poleId: "P1", owner: "Century Link", ownerBase: "Century Link", wireId: `W${index}`,
      existingHOA: "18'", midspan: drop.midspan, serviceDrop: true, resagServiceDrop: true
    }]))
  });
  C.recalculateAll();
  MR.generateMRForPole("P1");
  const text = S.getState().mr.find(item => item.poleId === "P1")?.text || "";
  return text.split("\n").filter(line => /re-sag/i.test(line));
}
const shownMidspan = () => C.displayMidspanForComm(S.getSpanCommsForPole("P1")[0]);

const pedestrian = { direction: "W", environment: "PEDESTRIAN", clearance: "9'6\"", midspan: "8'2\"" };
const street = { direction: "E", environment: "STREET", clearance: "15'6\"", midspan: "14'1\"" };

assert.deepEqual(resagLines("INTEC", [pedestrian]), ["Re-sag CTL comm drop W, ensure 9'6\" at midspan."],
  "a Pedestrian span re-sags to its own clearance");
assert.equal(shownMidspan(), "9'6\"", "the effective Midspan uses the same height as the MR");
assert.deepEqual(resagLines("INTEC", [street]), ["Re-sag CTL comm drop E, ensure 15'6\" at midspan."], "a Street span keeps 15'6\"");
assert.deepEqual(resagLines("INTEC", [pedestrian, street]).sort(),
  ["Re-sag CTL comm drop E, ensure 15'6\" at midspan.", "Re-sag CTL comm drop W, ensure 9'6\" at midspan."],
  "drops of one owner with different targets are not merged");
assert.equal(resagLines("INTEC", [pedestrian, { ...pedestrian, direction: "N" }]).length, 1, "drops with the same target share one line");
assert.deepEqual(resagLines("INTEC", [{ ...pedestrian, midspan: "12'" }]), [], "a drop that already meets its environment needs no Re-sag");
assert.equal(shownMidspan(), "12'", "a drop above its target keeps its Midspan");
assert.deepEqual(resagLines("INTEC", [{ ...street, environment: "HIGHWAY", clearance: "18'", midspan: "16'" }]),
  ["Re-sag CTL comm drop E, ensure 18' at midspan."], "a higher environment clearance raises the target");
assert.deepEqual(resagLines("INTEC", [{ ...street, environment: "WATER_WITH_SAILBOATS", clearance: "Variable" }]),
  ["Re-sag CTL comm drop E, ensure 15'6\" at midspan."], "an environment without a fixed clearance falls back to 15'6\"");
assert.match(resagLines("OLSSON_OPPD", [pedestrian])[0], /ENSURE 15'6" AT MIDSPAN/i, "Olsson OPPD keeps 15'6\"");

console.log("Re-sag environment tests passed.");
