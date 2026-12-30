"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");

const root = path.join(__dirname, "..");
const schema = JSON.parse(fs.readFileSync(path.join(root, "schemas", "autoproposed.schema.json"), "utf8"));

assert.equal(schema.$schema, "https://json-schema.org/draft/2020-12/schema");
assert.equal(schema.additionalProperties, false);
assert.deepEqual(schema.required, ["project", "sizes", "owner", "poles"]);
assert.equal(schema.$defs.pole.additionalProperties, false);
assert.equal(schema.$defs.span.additionalProperties, false);
assert.equal(schema.$defs.move.additionalProperties, false);
assert.equal(schema.$defs.riser.additionalProperties, false);
assert.equal(schema.$defs.anc.additionalProperties, false);
assert.equal(schema.$defs.additionalAnc.additionalProperties, false);

function exactKeys(value, allowed, context) {
  Object.keys(value || {}).forEach(key => assert.ok(allowed.includes(key), `${context}: unexpected property ${key}`));
}

function validatePayload(payload, filename) {
  exactKeys(payload, ["project", "workInstruction", "sizes", "owner", "poles"], filename);
  assert.equal(typeof payload.project, "string");
  assert.ok(payload.project.trim());
  if (payload.project === "METRONET") {
    assert.ok(["MIDAM", "CSU", "COMED"].includes(payload.workInstruction));
  } else {
    assert.equal("workInstruction" in payload, false);
  }
  assert.equal(typeof payload.owner, "string");
  assert.ok(payload.owner.trim());
  assert.ok(Array.isArray(payload.poles));
  assert.equal(typeof payload.sizes, "object");
  exactKeys(payload.sizes, ["messenger", "fiber", "strand"], `${filename}.sizes`);
  assert.ok(payload.sizes.messenger === null || (typeof payload.sizes.messenger === "number" && payload.sizes.messenger > 0));
  assert.equal(typeof payload.sizes.fiber, "object");
  Object.entries(payload.sizes.fiber).forEach(([fiberType, size]) => {
    assert.match(fiberType, /^(?:\d+|MST)$/);
    assert.ok(size === null || (typeof size === "number" && size > 0));
  });

  payload.poles.forEach((pole, poleIndex) => {
    const context = `${filename}.poles[${poleIndex}]`;
    exactKeys(pole, ["id", "pco", "terminalHoa", "spans", "moves", "anc", "dgHoa", "additionalAncs", "dgTransfers", "riser"], context);
    assert.equal(typeof pole.id, "string");
    assert.ok(pole.id.trim());
    if ("terminalHoa" in pole) assert.equal(Number.isInteger(pole.terminalHoa), true);
    if ("pco" in pole) assert.equal(typeof pole.pco, "boolean");
    if (pole.pco === true) {
      assert.equal("moves" in pole, false, `${context}: PCO cannot contain moves`);
      assert.equal("terminalHoa" in pole, false, `${context}: PCO cannot contain terminalHoa`);
      assert.equal("anc" in pole, false, `${context}: PCO cannot contain ANC`);
      assert.equal("dgHoa" in pole, false, `${context}: PCO cannot contain DG HOA`);
      assert.equal("additionalAncs" in pole, false, `${context}: PCO cannot contain additional ANCs`);
      assert.equal("dgTransfers" in pole, false, `${context}: PCO cannot contain DG transfers`);
      assert.equal("riser" in pole, false, `${context}: PCO cannot contain riser`);
    }

    if (pole.anc) {
      exactKeys(pole.anc, ["distance", "direction"], `${context}.anc`);
      assert.equal(Number.isInteger(pole.anc.distance), true, `${context}.anc.distance must be integer inches`);
      assert.ok(pole.anc.distance > 0, `${context}.anc.distance must be positive`);
      if ("direction" in pole.anc) assert.match(pole.anc.direction, /^(N|NE|E|SE|S|SW|W|NW)$/);
    }
    if ("dgHoa" in pole) assert.equal(Number.isInteger(pole.dgHoa), true, `${context}.dgHoa must be integer inches`);

    if (pole.riser) {
      exactKeys(pole.riser, ["action", "direction", "hoa", "fromHoa", "owner", "angle"], `${context}.riser`);
      assert.ok(["place", "raise"].includes(pole.riser.action));
      assert.equal(Number.isInteger(pole.riser.hoa), true);
      ["fromHoa"].forEach(field => {
        if (field in pole.riser) assert.equal(Number.isInteger(pole.riser[field]), true);
      });
      if ("owner" in pole.riser) assert.equal(typeof pole.riser.owner, "string");
      if ("angle" in pole.riser) assert.equal(typeof pole.riser.angle, "number");
    }

    (pole.moves || []).forEach((move, moveIndex) => {
      exactKeys(move, ["owner", "from", "to", "service", "dg"], `${context}.moves[${moveIndex}]`);
      assert.equal(typeof move.owner, "string");
      assert.equal(Number.isInteger(move.from), true);
      assert.equal(Number.isInteger(move.to), true);
    });

    (pole.spans || []).forEach((span, spanIndex) => {
      const spanContext = `${context}.spans[${spanIndex}]`;
      exactKeys(span, ["to", "kind", "bearing", "length", "hoa", "fiber", "strand", "ports", "endDrop", "nextHoa", "slack", "ug", "overlash"], spanContext);
      assert.equal(typeof span.to, "string");
      assert.ok(["F", "B", "O"].includes(span.kind));
      if ("slack" in span) assert.equal(typeof span.slack, "boolean", `${spanContext}.slack must be a boolean`);
      if ("overlash" in span) assert.equal(typeof span.overlash, "boolean", `${spanContext}.overlash must be a boolean`);
      if ("fiber" in span) {
        assert.ok(span.fiber === "MST" || Number.isInteger(span.fiber) && span.fiber > 0, `${spanContext}.fiber must be a CT count or MST`);
        if (span.fiber === "MST") assert.ok([8, 16].includes(span.ports), `${spanContext}.ports must specify 8 or 16 for MST`);
        else assert.equal("ports" in span, false, `${spanContext}: ports are only valid for MST`);
      }
      ["length", "hoa", "endDrop", "nextHoa"].forEach(field => {
        if (field in span) assert.equal(Number.isInteger(span[field]), true, `${spanContext}.${field} must be integer inches`);
      });
      if (span.ug === true) {
        ["hoa", "fiber", "strand", "ports", "endDrop", "nextHoa"].forEach(field => {
          assert.equal(field in span, false, `${spanContext}: UG cannot contain ${field}`);
        });
      }
    });
  });
}

for (const filename of ["autoproposed-ug.json", "autoproposed-pco.json", "autoproposed-multi-span.json"]) {
  validatePayload(JSON.parse(fs.readFileSync(path.join(__dirname, "fixtures", filename), "utf8")), filename);
}
validatePayload(JSON.parse(fs.readFileSync(path.join(__dirname, "expected", "compact-normal-output.json"), "utf8")), "compact-normal-output.json");
validatePayload({
  project: "INTEC",
  sizes: { messenger: 0.242, fiber: { MST: 0.5 } },
  owner: "Wecom",
  poles: [{ id: "P1", spans: [{ to: "P2", kind: "F", hoa: 240, fiber: "MST", ports: 8, overlash: true }] }]
}, "mst-autoproposed");

assert.match(schema.$defs.sizes.properties.fiber.propertyNames.pattern, /MST/);
assert.deepEqual(schema.$defs.span.properties.ports.enum, [8, 16]);
assert.equal(schema.$defs.span.allOf.some(rule => rule.if?.properties?.fiber?.const === "MST" && rule.then?.required?.includes("ports")), true);

console.log("AutoProposed schema and fixture contract tests passed");
