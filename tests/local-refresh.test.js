"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const window = {};
const sandbox = vm.createContext({ window });
for (const file of [
  "domain/height-math", ...require("./project-files").map(file => file.slice(0, -3)), "core/project-config", "domain/pole-resolution",
  "core/state-compat", "core/store-identity", "core/store-records", "core/store", "rules/mr-logic",
  "rules/validations", "domain/comm-movements", "domain/midspan-engine",
  "domain/pole-inset-calculation", "domain/clearance/power-clearance", "domain/cable-matching", "domain/clearance-rules"
]) {
  const filename = path.join(__dirname, "../js", file + ".js");
  vm.runInContext(fs.readFileSync(filename, "utf8"), sandbox, { filename });
}
const { AppStore: S, Calculations: C } = window;
const count = Number(process.argv[2]) || 12;
const owner = "COMMUNICATION > Century Link";
for (let i = 1; i <= count; i++) {
  const poleId = "P" + i;
  S.upsertPole(S.createPole({ poleId, lowPower: "26'" }));
  if (i === 1) continue;
  const previous = "P" + (i - 1);
  for (const [from, to, type] of [[previous, poleId, "Fore Span"], [poleId, previous, "Back Span"]]) {
    const spanId = from + "-" + to;
    S.upsertSpan(S.createSpan(spanId, from, to, from === previous ? "E" : "W", "", { type }));
    S.upsertSpanSide({ spanId, poleId: from, proposedHOA: "21'", ocalcMS: "19'" });
    S.upsertSpanComm({ spanId, poleId: from, owner, wireId: spanId, existingHOA: "19'",
      size: "1in Telco Bundle", midspan: from === previous ? "17'" : "" });
  }
}
C.recalculateAll();
const start = performance.now();
const untouched = S.getSpanSidesForPole("P10")[0];
for (const spanId of ["P4-P3", "P4-P5"]) {
  C.updateSpanCommField(spanId, "P4", owner, spanId, "existingHOAChange", "18'", true);
}
const ids = C.recalculateAffected(["P3", "P4", "P5"]);
console.log(count, "poles, grouped HOA edit (ms):", Math.round(performance.now() - start));
assert.equal(ids.includes("P10"), false);
assert.equal(S.getSpanSidesForPole("P10")[0], untouched);
function snapshot() {
  const { poles, spans, spanComms, spanSides, mr, warnings } = S.getState();
  return JSON.parse(JSON.stringify({ poles, spans, spanComms, spanSides,
    mr: mr.map(item => JSON.stringify(item)).sort(), warnings: warnings.map(item => JSON.stringify(item)).sort()
  }, (key, value) => key === "updatedAt" ? undefined : value));
}
function checkParity() {
  const local = snapshot();
  C.recalculateAll();
  assert.deepEqual(local, snapshot());
}
checkParity();
C.updateSpanSideField("P4-P5", "P4", "proposedHOA", "22'", true);
C.recalculateAffected(["P4"]);
checkParity();
S.updatePoleField("P4", "lowPower", "20'");
C.recalculateAffected(["P4"]);
checkParity();
