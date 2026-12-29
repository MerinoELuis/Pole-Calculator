"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const sandbox = { window: {} };
for (const file of require("./project-files")) {
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, "../js", file), "utf8"), sandbox, { filename: file });
}
const modulePath = path.join(__dirname, "..", "js", "core", "project-config.js");
vm.runInNewContext(fs.readFileSync(modulePath, "utf8"), sandbox, { filename: modulePath });

const profiles = sandbox.window.ProjectProfiles;
for (const [token, expected] of Object.entries({ UNITIL: "UNITIL", OPPD: "OLSSON_OPPD",
  COMED: "COMED", MIDAM: "METRONET", CSU: "CSU" })) {
  assert.equal(profiles.detectProfile({ fileName: "JOB_" + token + "_001.xlsx" }), expected);
}
assert.equal(profiles.detectProfile({ fileName: "JOB_NOTUNITIL_001.xlsx" }), "INTEC");
const metronet = profiles.applyProfileSettings({}, "METRONET");
const intec = profiles.applyProfileSettings({}, "INTEC");
const csu = profiles.applyProfileSettings({}, "CSU");
const comed = profiles.applyProfileSettings({}, "COMED");
const oppd = profiles.applyProfileSettings({}, "OLSSON_OPPD");
const metroToIntec = profiles.applyProfileSettings(metronet, "INTEC");
const comedToIntec = profiles.applyProfileSettings(comed, "INTEC");

assert.equal(metronet.projectProfile, "METRONET");
assert.equal(metronet.proposedOwner, "MidAm", "Metronet WI must default to MidAm");
assert.equal(intec.proposedOwner, "Wecom", "INTEC must default to Wecom as the proposed owner");
assert.deepEqual(
  Array.from(intec.proposedOwners),
  ["Wecom", "CenturyLink", "Cable One", "Cox", "Fatbeam", "Vexus", "MCI Metro", "Zayo", "Zona Wyyerd"],
  "INTEC must offer all supported proposed owners except MidAm"
);
assert.equal(profiles.applyProfileSettings({ proposedOwner: "Cable One" }, "INTEC").proposedOwner, "Wecom", "switching to INTEC must use Wecom as the default proposed owner");
assert.equal(metronet.position, "TOP_COMM", "MidAm must default to Top Comm");
assert.equal(metronet.calculateBackspanMidspan, true, "MidAm must calculate an imported Back Span midspan");
assert.equal(intec.calculateBackspanMidspan, true, "INTEC must calculate a Back Span only when that row owns a midspan");
assert.equal(intec.midspanPrimaryPowerCommClearance, "33\"", "INTEC must use 33 inches from Primary midspan to comm");
assert.equal(intec.streetlightBracketCommClearance, "40\"", "INTEC ungrounded streetlight bracket clearance must default to 40 inches");
assert.equal(intec.streetlightGroundedBracketCommClearance, "12\"", "INTEC grounded streetlight bracket clearance must default to 12 inches");
assert.equal(metronet.midspanPrimaryPowerCommClearance, "30\"", "Metronet must retain its generic Primary midspan clearance");
assert.equal(metronet.environmentClearances.RAILROAD, "23'6\"", "MidAm railroad crossing must use 23 feet 6 inches");
assert.equal(metronet.environmentClearances.WATER_WITHOUT_SAILBOATS, "14'", "MidAm non-sailboat water crossing must use 14 feet");
assert.equal(metronet.streetlightBracketCommClearance, "20\"", "MidAm streetlight bracket clearance must be configured");
assert.equal(metronet.streetlightDripLoopCommClearance, "12\"", "MidAm uncovered drip-loop clearance must be configured");
assert.equal(metronet.boltClearance, "6\"", "MidAm must use 6 inches between new bolt points");
assert.equal(intec.boltClearance, "4\"", "INTEC must default to 4 inches between bolt points");
assert.equal(metroToIntec.boltClearance, "4\"", "switching from MidAm to INTEC must restore the INTEC bolt clearance");
assert.equal(comedToIntec.boltClearance, "4\"", "switching from ComEd to INTEC must restore the INTEC bolt clearance");
assert.equal(comedToIntec.polePowerCommsClearance, "40\"", "switching from ComEd to INTEC must not retain ComEd power clearance");
assert.equal(comedToIntec.clearanceToPower, "40\"", "switching from ComEd to INTEC must reset the linked legacy power-clearance value");
assert.equal(comedToIntec.primaryPowerCommsClearance, "43\"", "switching to INTEC must restore its primary-comm clearance");
assert.equal(comedToIntec.midspanPrimaryPowerCommClearance, "33\"", "switching to INTEC must restore its primary-midspan clearance");
assert.equal(metronet.midspanCommCommClearance, "4\"", "MidAm must use 4 inches between comm midspans");
assert.equal(metronet.powerGuyCommClearance, "", "MidAm must not apply the removed power guy-to-comm clearance");
assert.equal(profiles.detectProfile({ owners: ["UTILITY > MidAm"] }), "METRONET", "MidAm utility ownership must select Metronet automatically");
assert.equal(profiles.normalizeProfileId("WI"), "INTEC", "WI is a Metronet field, not a separate project profile");
assert.equal(csu.projectProfile, "METRONET", "CSU must be represented as a MetroNet work instruction");
assert.equal(csu.metronetWI, "CSU", "CSU must be selected through the MetroNet WI control");
assert.equal(csu.proposedOwner, "MNT", "CSU must use Proposed MNT as its proposed owner");
assert.equal(csu.position, "LOW_COMM", "CSU must place the proposed attachment at bottom comm");
assert.equal(csu.showServiceDrop, false, "CSU must not expose service-drop movements");
assert.equal(csu.showResagServiceDrop, false, "CSU must not generate service-drop re-sag MR");
assert.equal(csu.polePowerCommsClearance, "52\"", "CSU must reserve 52 inches below low power");
assert.equal(csu.environmentClearances.RAILROAD, "23'6\"", "CSU railroad clearance must use 23 feet 6 inches");
assert.equal(profiles.detectProfile({ fileName: "EXCEL_COCS174 92026.xlsx", owners: ["UTILITY > CSU"] }), "CSU", "CSU workbook should select the CSU profile automatically");
assert.equal(comed.projectProfile, "METRONET", "COMED must use the MetroNet calculation profile");
assert.equal(comed.metronetWI, "COMED", "COMED must select the COMED work instruction");
assert.equal(comed.proposedOwner, "Power", "COMED must use Power as the proposed owner");
assert.equal(comed.polePowerCommsClearance, "48\"", "COMED must use 48 inches from low power to comm");
assert.equal(comed.primaryPowerCommsClearance, "", "COMED must not use a separate Primary-comm clearance");
assert.equal(comed.commClearance, "12\"", "COMED must use 12 inches between different comm owners");
assert.equal(comed.boltClearance, "4\"", "COMED must use 4 inches between bolt points");
assert.equal(comed.midspanPowerCommClearance, "30\"", "COMED must use 30 inches from low power midspan to comm");
assert.equal(comed.midspanPrimaryPowerCommClearance, "", "COMED must not use a separate Midspan Primary-comm clearance");
assert.equal(comed.midspanCommCommClearance, "4\"", "COMED must use 4 inches between comm midspans");
assert.equal(comed.streetlightBracketCommClearance, "4\"", "COMED must use 4 inches below a low streetlight bracket");
assert.equal(comed.streetlightDripLoopCommClearance, "12\"", "COMED must use 12 inches below a streetlight drip loop");
assert.equal(profiles.detectProfile({ fileName: "Metronet WI COMED.xlsx", owners: ["UTILITY > Power"] }), "COMED", "COMED workbook should select the COMED work instruction automatically");
assert.equal(profiles.detectProfile({ fileName: "job.xlsx", owners: ["UTILITY > Power", "Primary > ACSR 1/0 AWG 6/1 RAVEN > Static"] }), "COMED", "COMED conductor data should select the COMED work instruction automatically");
assert.equal(oppd.projectProfile, "OLSSON_OPPD");
assert.equal(oppd.proposedOwner, "Cox", "Olsson OPPD should start with Cox as the proposed owner");
assert.equal(oppd.primaryPowerCommsClearance, "72\"", "Olsson OPPD should use 72 inches from primary to top comm");
assert.equal(oppd.midspanPrimaryPowerCommClearance, "60\"", "Olsson OPPD should use 60 inches from primary midspan to top comm midspan");
assert.equal(oppd.environmentClearances.HIGHWAY, "18'", "Olsson OPPD highway clearance should use 18 feet");
assert.equal(oppd.showServiceDrop, true, "Olsson OPPD must expose imported Service Drop rows and their relocation MR");
assert.equal(oppd.showResagServiceDrop, true, "Olsson OPPD must expose the optional Re-sag Service Drop action");
assert.equal(profiles.detectProfile({ fileName: "job.xlsx", owners: ["UTILITY > OPPD"] }), "OLSSON_OPPD", "OPPD ownership must select the Olsson OPPD profile automatically");

console.log("Project profile tests passed.");
