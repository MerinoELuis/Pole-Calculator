"use strict";

const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const root = path.join(__dirname, "..", "..");
const html = fs.readFileSync(path.join(root, "index.html"), "utf8");
const runtimeOrder = Array.from(html.matchAll(/<script src="(js\/[^"?]+)/g), match => match[1]);

// Everything that calculates, imports or exports, in the page's own order.
// The page coordinator and the DOM modules are left out.
function isModel(file) {
  return !/^js\/ui\//.test(file) || file === "js/ui/fiber-tab-renderer.js";
}

function createCalculator(extra = {}) {
  const window = { console: { ...console, warn() {} }, setTimeout, queueMicrotask, ...extra };
  const sandbox = vm.createContext({
    window, console: window.console, setTimeout, clearTimeout, queueMicrotask, URL, Blob
  });
  runtimeOrder.filter(isModel).forEach(file => {
    vm.runInContext(fs.readFileSync(path.join(root, file), "utf8"), sandbox, { filename: file });
  });
  return window;
}

module.exports = { createCalculator, runtimeOrder };
