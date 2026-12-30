"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const root = path.join(__dirname, "..");
const store = new Map();
const sandbox = {
  console,
  localStorage: { getItem: key => store.get(key) ?? null, setItem: (key, value) => store.set(key, value), removeItem: key => store.delete(key) }
};
sandbox.window = sandbox;
vm.createContext(sandbox);
const scripts = Array.from(fs.readFileSync(path.join(root, "index.html"), "utf8").matchAll(/<script src="(js\/[^"?]+)/g), match => match[1]);
for (const script of [...scripts.slice(0, scripts.indexOf("js/rules/validations.js") + 1), "js/ui/poles/anchor-renderer.js"]) {
  vm.runInContext(fs.readFileSync(path.join(root, script), "utf8"), sandbox, { filename: script });
}
const { AppStore: S, MRLogic: MR } = sandbox;
const guy = (owner, attachmentHeight) => ({ owner, attachmentHeight, size: "EHS 1/4 DG", manualFields: [] });

function setJob(profile, pole = {}) {
  S.setState({
    settings: { projectProfile: profile, proposedOwner: "Wecom" },
    poles: { P1: { poleId: "P1", ancActive: true, ancDistance: "14'", ancDistanceManual: true, ancDirection: "E", ancDirectionManual: true, ...pole,
      metadata: { anchors: [{ anchorId: "A1", bearing: "89.53°", owner: "UTILITY > APS (Joint use)", manualFields: [], guys: [
        guy("UTILITY > APS (Joint use)", "25'"),
        guy("COMMUNICATION > Century Link Communications", "18'"),
        guy("COMMUNICATION > Cablevision of Sedona", "21'2\"")
      ] }] } }, P2: { poleId: "P2" } },
    spans: { S1: { spanId: "S1", fromPole: "P1", toPole: "P2", type: "Fore Span", direction: "W" } },
    spanSides: { "S1__P1": { spanId: "S1", poleId: "P1", proposedHOA: "20'6\"" } }
  });
}
function lines() {
  MR.generateMRForPole("P1");
  return (S.getState().mr.find(item => item.poleId === "P1")?.text || "").split("\n");
}
const transfers = () => lines().filter(line => /^transfer/i.test(line));
const send = (index, active = true) => S.updateAnchorField("P1", 0, "transferToNewAnc", active, index);
const markup = () => sandbox.AnchorRenderer.create({ S, escapeHtml: value => String(value ?? ""), renderCollapseEyeIcon: () => "" }).renderAnchorSection("P1");

setJob("INTEC");
assert.deepEqual(transfers(), [], "a DG is never transferred on its own");
send(2);
assert.deepEqual(transfers(), ["Transfer Cablevision of Sedona DG to new comm ANC 14' E."]);
const text = lines();
assert.equal(text.findIndex(line => line.startsWith("Transfer")) + 1, text.findIndex(line => line.startsWith("Attach Wecom")),
  "the transfer is read immediately before the new attachment");
send(0);
send(1);
assert.deepEqual(transfers(), ["Transfer Cablevision of Sedona, CTL, UTILITY DG to new comm ANC 14' E."], "one line lists every owner and UTILITY goes last");
assert.equal(S.getPole("P1").metadata.anchors[0].guys[2].manualFields.includes("transferToNewAnc"), true, "Update Data keeps the choice as an operator edit");
S.setState(JSON.parse(JSON.stringify(S.getState())));
assert.equal(transfers().length, 1, "the choice survives Save and Load");

S.updateAnchorField("P1", 0, "bearing", "SE");
S.addProposedANC("P1", { ancDistance: "20'", ancDirection: "SE", dgHoa: "20'6\"" });
S.addProposedANC("P1", { ancDistance: "12'", ancDirection: "W", dgHoa: "20'6\"" });
assert.deepEqual(transfers(), ["Transfer Cablevision of Sedona, CTL, UTILITY DG to new comm ANC 20' SE."],
  "with several new ANCs the DG goes to the one in its own direction");
S.updateAnchorField("P1", 0, "bearing", "N");
assert.deepEqual(transfers(), [], "a DG never moves to a new ANC on another side of the pole");
assert.match(markup(), /data-toggle-guy-transfer[^>]*disabled/, "Transfer is disabled when no new ANC is in that direction");
S.updateAnchorField("P1", 0, "bearing", "89.53°");
assert.deepEqual(transfers(), ["Transfer Cablevision of Sedona, CTL, UTILITY DG to new comm ANC 14' E."]);
send(0, false);
assert.deepEqual(transfers(), ["Transfer Cablevision of Sedona, CTL DG to new comm ANC 14' E."], "Transfer can be turned off for one DG");
assert.match(markup(), /aria-pressed="true"/);

S.upsertPole({ ...S.getPole("P1"), ancActive: false });
assert.deepEqual(transfers(), [], "without a new ANC there is no transfer");
assert.match(markup(), /data-toggle-guy-transfer[^>]*disabled/, "Transfer is disabled until ANC is on");

setJob("METRONET");
send(2);
assert.deepEqual(transfers(), [], "only INTEC has the DG transfer");
assert.doesNotMatch(markup(), /data-toggle-guy-transfer/);

// The export names each moved DG by owner and HOA, and its ANC by position.
setJob("INTEC");
send(2, true);
assert.deepEqual(JSON.parse(JSON.stringify(MR.guyTransfersForPole(S.getPole("P1")))),
  [{ owner: "COMMUNICATION > Cablevision of Sedona", hoa: 21 * 12 + 2, anc: 1 }],
  "the export carries the moved DG with its owner, HOA and ANC number");
const exported = S.addProposedANC("P1", { ancDistance: "20'", ancDirection: "SE", dgHoa: "20'6\"" });
S.updateAnchorField("P1", 0, "bearing", "SE");
send(2, false);
send(2, true);
assert.deepEqual(JSON.parse(JSON.stringify(MR.guyTransfersForPole(S.getPole("P1")))),
  [{ owner: "COMMUNICATION > Cablevision of Sedona", hoa: 21 * 12 + 2, anc: 2 }],
  "an additional ANC is numbered after the first one");
assert.ok(exported.id);
S.removeProposedANC("P1", 0);
assert.deepEqual(JSON.parse(JSON.stringify(MR.guyTransfersForPole(S.getPole("P1")))),
  [{ owner: "COMMUNICATION > Cablevision of Sedona", hoa: 21 * 12 + 2, anc: 1 }],
  "after removing the additional ANC, the DG goes to the remaining ANC on its side");
S.updateAnchorField("P1", 0, "bearing", "N");
assert.deepEqual(JSON.parse(JSON.stringify(MR.guyTransfersForPole(S.getPole("P1")))), [], "no transfer when no new ANC is on the DG's side");

console.log("DG transfer to new ANC tests passed.");
