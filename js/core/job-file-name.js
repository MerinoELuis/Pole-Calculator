(function (global) {
  "use strict";

  function safeJobFilePart(value) {
    const raw = String(value || "pole_job")
      .replace(/\.(?:json|xlsx?|xlsm|csv)$/i, "")
      .replace(/_(?:Pole_Calculator|AutoProposed|Debug)$/i, "")
      .replace(/^excel[_\-\s]*/i, "")
      .replace(/[_\-\s]*20\d{2}[-_]\d{2}[-_]\d{2}$/i, "")
      .trim();
    return (raw || "pole_job")
      .replace(/[<>:"/\\|?*\u0000-\u001F]+/g, "_")
      .replace(/\s+/g, "_");
  }

  global.JobFileName = Object.freeze({ safeJobFilePart });
})(window);
