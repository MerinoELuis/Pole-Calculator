"use strict";
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const sandbox = { window: {}, console };
for (const file of ["domain/height-math.js", ...require("./project-files"), "core/project-config.js", "domain/pole-resolution.js", "core/state-compat.js", "core/store-identity.js", "core/store-records.js", "core/store.js"]) {
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, "../js", file), "utf8"), sandbox);
}
const store = sandbox.window.AppStore;
assert.equal(store.getState().settings.attachmentType, "NEW");
store.updateSetting("attachmentType", "NEW_OVERLASH");
assert.equal(store.getState().settings.attachmentType, "NEW_OVERLASH");
const state = store.setState({ settings: { position: "OVERLASH" }, poles: {}, spans: {} });
assert.equal(state.settings.position, "TOP_COMM");
assert.equal(state.settings.attachmentType, "OVERLASH");
console.log("Attachment settings tests passed.");
