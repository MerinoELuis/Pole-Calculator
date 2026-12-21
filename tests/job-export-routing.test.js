"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

let write = null;
const window = {
  ProjectExport: undefined
};
const modulePath = path.join(__dirname, "..", "js", "export", "json-export.js");
vm.runInNewContext(fs.readFileSync(modulePath, "utf8"), { window }, { filename: modulePath });

assert.equal(window.ProjectExport.downloadJobJson("job.json", {}), false,
  "without the application persistence writer, exporters can use browser download");
window.ProjectExport.setJobExportWriter((filename, payload) => {
  write = { filename, payload };
  return Promise.resolve({ ok: true, method: "selected-folder" });
});
assert.equal(window.ProjectExport.downloadJobJson("job_AutoExisting.json", { format: "AutoExisting" }), true);
assert.deepEqual(write, { filename: "job_AutoExisting.json", payload: { format: "AutoExisting" } });
window.ProjectExport.setJobExportWriter(null);
assert.equal(window.ProjectExport.downloadJobJson("job.json", {}), false,
  "the browser-download fallback remains available when the writer is removed");

console.log("Job JSON export routing tests passed.");
