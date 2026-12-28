const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");

const events = new EventTarget();
const frames = [];
let scroll = 0;
const window = {
  document: {}, CSS: { escape: id => id },
  addEventListener: events.addEventListener.bind(events),
  requestAnimationFrame: callback => frames.push(callback),
  scrollBy: ({ top }) => { scroll += top; },
  getComputedStyle: () => ({ paddingTop: "12px", paddingBottom: "12px",
    borderTopWidth: "1px", borderBottomWidth: "1px" })
};
vm.runInNewContext(fs.readFileSync("js/ui/pole-viewport.js", "utf8"), { window, AbortController });
const { capturePosition, captureCard } = window.PoleViewport;
const card = {
  dataset: { poleCard: "P12" },
  getBoundingClientRect: () => ({ top: 10, height: 926 }),
  querySelector: selector => ({ open: selector !== ".equipment-section" }),
  querySelectorAll: () => [{ scrollLeft: 320, scrollTop: 5 }]
};
const sections = { ".power-section": {}, ".equipment-section": { open: true }, ".anchor-section": {} };
const table = {};
const next = { style: {}, querySelector: selector => sections[selector], querySelectorAll: () => [table] };
captureCard(card)(next);
assert.equal(sections[".power-section"].open, true);
assert.equal(sections[".equipment-section"].open, false);
assert.equal(sections[".anchor-section"].open, true);
assert.equal(next.style.containIntrinsicBlockSize, "auto 900px");
assert.deepEqual(table, { scrollLeft: 320, scrollTop: 5 });

function input(wireId, top) {
  return {
    tagName: "INPUT", dataset: { field: "midspan", wireId }, isConnected: true,
    closest: () => card, selectionStart: 1, selectionEnd: 3,
    getBoundingClientRect: () => ({ top: top - scroll }),
    focus(options) { assert.ok(options.preventScroll); window.document.activeElement = this; },
    setSelectionRange(start, end) { this.range = [start, end]; }
  };
}
const original = input("B", 400), replacement = input("B", 536);
const root = { contains: () => true, querySelector: () => next };
next.querySelectorAll = () => [input("A", 220), replacement];
window.document.activeElement = original;
capturePosition(root, original, true)();
assert.equal(scroll, 136);
assert.equal(window.document.activeElement, replacement);
assert.deepEqual(replacement.range, [1, 3]);
scroll += 50; // Delayed layout of an adjacent pole.
frames.shift()();
assert.equal(scroll, 136);
events.dispatchEvent(new Event("wheel"));
scroll += 100;
frames.shift()();
assert.equal(scroll, 236, "Follow the user's scroll once they move away");
assert.equal(frames.length, 0);

const destination = input("target", scroll + 18);
window.PoleViewport.alignWhileLoading(destination, 18, 6);
frames.shift()();
scroll -= 1640;
frames.shift()();
assert.equal(destination.getBoundingClientRect().top, 18, "Keep the target aligned after two preceding cards expand");
while (frames.length) frames.shift()();
