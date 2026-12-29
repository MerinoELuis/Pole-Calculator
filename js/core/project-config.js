(function (global) {
  "use strict";

  // ProjectProfiles keeps customer/project defaults outside of the calculator
  // logic. Add new projects here instead of scattering special cases across
  // app.js, calculations.js, or the importers.
  // These editable clearance fields are owned by the selected department. When
  // changing profiles, reset omitted fields to the INTEC baseline first so a
  // value from the previous department cannot silently become the new rule.
  const BASE_CLEARANCE_SETTINGS = Object.freeze({
    polePowerCommsClearance: "40\"",
    clearanceToPower: "40\"",
    primaryPowerCommsClearance: "43\"",
    commClearance: "12\"",
    boltClearance: "4\"",
    midspanPowerCommClearance: "30\"",
    midspanPrimaryPowerCommClearance: "33\"",
    midspanCommCommClearance: "4\"",
    transformerCommClearance: "42\"",
    streetlightBracketCommClearance: "",
    streetlightGroundedBracketCommClearance: "",
    streetlightUngroundedBracketCommClearance: "",
    streetlightDripLoopCommClearance: "",
    powerGuyCommClearance: ""
  });

  const PROFILES = {
    ...global.IntecProject.profiles,
    ...global.MetronetProject.profiles,
    ...global.OlssonProject.profiles,
    ...global.UnitilProject.profiles
  };

  function normalizeProfileId(value) {
    const id = String(value || "").trim().toUpperCase();
    return PROFILES[id] ? id : "INTEC";
  }

  function getProfile(value) {
    return PROFILES[normalizeProfileId(value)];
  }

  function getProfileSettings(value) {
    const profileId = normalizeProfileId(value);
    const profile = PROFILES[profileId];
    if (!profile) return {};
    // COMED shares the MetroNet calculation defaults; only its WI-specific
    // owner and conductor validation differ.
    const base = profileId === "COMED" ? (PROFILES.METRONET.settings || {}) : {};
    return { ...base, ...(profile.settings || {}) };
  }

  function applyProfileSettings(settings = {}, profileId = "INTEC") {
    const normalizedId = normalizeProfileId(profileId);
    const profile = getProfile(normalizedId);
    return {
      ...settings,
      ...BASE_CLEARANCE_SETTINGS,
      projectProfile: profile.id,
      ...getProfileSettings(normalizedId)
    };
  }

  function detectProfile({ fileName = "", owners = [], poleReferences = [] } = {}) {
    const text = [String(fileName).replace(/_/g, " "), ...owners].join(" ").toLowerCase();
    if (/\bcsu\b|colorado\s*springs|\bcocs\d*/.test(text)) return "CSU";
    // OPPD ownership identifies the Olsson work instruction. This prevents
    // raw OPPD workbooks from being audited with INTEC-only rules.
    if (/olsson|\boppd\b/.test(text)) return "OLSSON_OPPD";
    if (/\bcomed\b|acsr\s*1\/0\s*awg\s*6\/1\s*raven|metronet[\s\S]{0,80}utility\s*>\s*power|utility\s*>\s*power[\s\S]{0,80}metronet/.test(text)) return "COMED";
    if (/metronet|proposed\s*mnt|\bmnt\b|utility\s*>\s*midam|\bmidam\b/.test(text)) return "METRONET";
    // Checked last so it never changes the detection of another project. An
    // early Unitil export has no wires: only its Anchor owners or pole Ids
    // name the utility.
    if (/\bunitil\b/i.test([text, ...poleReferences].join(" "))) return "UNITIL";
    return "INTEC";
  }

  /**
   * Public project-profile registry and detection helpers.
   * @namespace ProjectProfiles
   */
  global.ProjectProfiles = {
    PROFILES,
    normalizeProfileId,
    getProfile,
    getProfileSettings,
    applyProfileSettings,
    detectProfile
  };
})(window);
