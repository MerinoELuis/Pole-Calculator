"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const sandbox = { window: {}, console };
const modulePath = path.join(__dirname, "..", "js", "domain", "height-math.js");
vm.runInNewContext(fs.readFileSync(modulePath, "utf8"), sandbox, { filename: modulePath });

const parseHeight = sandbox.window.HeightUtils.parseHeight;
assert.equal(parseHeight("15'6´´"), 186, "acute-accent double mark must parse as inches");
assert.equal(parseHeight("15'6′′"), 186, "prime double mark must parse as inches");
assert.equal(parseHeight("6´´"), 6, "inch-only acute-accent input must parse");

for (const value of ["15,5", "15 ft 6 in", "15ft6in", "15.5", "15′6″"]) assert.equal(parseHeight(value), 186);
assert.equal(parseHeight("15,6,5"), null);
assert.equal(parseHeight('40"'), 40);
console.log("Height input tests passed.");
