"use strict";

const fs = require("node:fs");
const path = require("node:path");
const root = path.resolve(__dirname, "..");
const read = file => fs.readFileSync(path.join(root, file), "utf8");
const scripts = [...read("index.html").matchAll(/<script\b[^>]*\bsrc="((?:js|libs)\/[^"?]+\.js)(?:\?[^"]*)?"/g)];
console.log("Browser order | lines | module | direct references to other published globals");
const modules = scripts.map(([, file]) => {
  const source = file.startsWith("libs/") ? "" : read(file);
  const provides = [...source.matchAll(/\b(?:window|global)\.(\w+)\s*=(?!=)/g)].map(m => m[1]);
  return { file, source, provides };
});
const known = new Set(modules.flatMap(m => m.provides));
modules.forEach(({ file, source, provides }, i) => {
  const lines = source ? source.trimEnd().split("\n").length : 0;
  const uses = new Set([...source.matchAll(/\b(?:window|global)\.(\w+)/g)]
    .map(m => m[1]).filter(name => known.has(name) && !provides.includes(name)));
  console.log(i + 1, lines || "-", lines > 800 ? "[review]" : "", file, [...uses].join(", "));
});
