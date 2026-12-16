"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const workflow = fs.readFileSync(".github/workflows/static.yml", "utf8");
assert.match(workflow, /uses: \.\/\.github\/workflows\/tests\.yml/);
assert.match(workflow, /build:\s+needs: test/);
assert.match(workflow, /deploy:\s+needs: build/);
assert.match(fs.readFileSync(".github/workflows/tests.yml", "utf8"), /workflow_call:/);
const script = workflow.match(/node <<'EOF'\r?\n([\s\S]*?)\r?\n +EOF/)[1];
const outputs = new Map();
const env = { GITHUB_SHA: "abcdef012345", GITHUB_REF_NAME: "main", GITHUB_RUN_ID: "42" };
vm.runInNewContext(script, {
  process: { env },
  require: name => {
    if (name === "./package.json") return require("../package.json");
    assert.equal(name, "node:fs");
    return { readFileSync: fs.readFileSync, writeFileSync: (file, contents) => outputs.set(file, contents) };
  }
});
const window = {};
vm.runInNewContext(outputs.get("js/core/deployment-version.js"), { window });
assert.equal(window.AppDeploymentVersion.source, "github-pages");
assert.equal(window.AppDeploymentVersion.commit, env.GITHUB_SHA);
assert.equal(window.AppDeploymentVersion.branch, "main");
assert.ok(outputs.get("index.html").includes("js/core/deployment-version.js?v=" + require("../package.json").version + "-42"));
