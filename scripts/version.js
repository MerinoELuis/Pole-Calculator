"use strict";

// Local release preparation only. GitHub Pages adds its own run ID at deploy.
const fs = require("node:fs");
const path = require("node:path");
const mode = process.argv[2];
if (!["check", "sync", "patch"].includes(mode)) throw Error("Expected check, sync or patch");
const root = path.resolve(__dirname, "..");
const read = file => fs.readFileSync(path.join(root, file), "utf8");
const manifest = read("package.json");
const current = JSON.parse(manifest).version;
if (!/^\d+\.\d+\.\d+$/.test(current)) throw Error("Expected numeric major.minor.patch");
const version = mode === "patch" ? current.replace(/\d+$/, n => String(Number(n) + 1)) : current;
const lockText = read("package-lock.json");
const lock = JSON.parse(lockText);
lock.version = version;
lock.packages[""].version = version;
const lineBreak = lockText.includes("\r\n") ? "\r\n" : "\n";
const updatedLock = (JSON.stringify(lock, null, 2) + "\n").replace(/\n/g, lineBreak);
const badge = read("js/core/deployment-version.js");
const html = read("index.html");
const assets = /((?:src|href)="(?:js|css)\/[^"?]+\?v=)[^"]*(?=")/g;
const fallback = /(id="deploymentVersion"[^>]*>Version )\d+\.\d+\.\d+(?=<)/;
if (!html.includes('src="js/core/deployment-version.js?v=') || !fallback.test(html) || !/version: "[^"]+"/.test(badge)) {
  throw Error("Missing deployment references. No files updated.");
}
const updated = [
  ["package-lock.json", lockText, updatedLock],
  ["package.json", manifest, manifest.replace(/("version"\s*:\s*")[^"]+"/, (_, prefix) => prefix + version + '"')],
  ["js/core/deployment-version.js", badge, badge.replace(/version: "[^"]+"/, 'version: "' + version + '"')],
  ["index.html", html, html.replace(assets, (_, prefix) => prefix + version)
    .replace(fallback, (_, prefix) => prefix + version)]
];
const changed = updated.filter(([, before, after]) => before !== after);
if (mode === "check" && changed.length) {
  throw Error("Run npm run version:sync to update: " + changed.map(([file]) => file).join(", "));
}
for (const [file, , after] of changed) fs.writeFileSync(path.join(root, file), after);
console.log("Version %s; %d files updated.", version, changed.length);
