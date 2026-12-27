(function (global) {
  "use strict";

  // Make Ready and Review Notes that only the Unitil work instruction uses.
  // Each note is stored in pole.metadata.unitilNotes[id] and stays out of the
  // text until every field it needs has a value.
  const DIRECTIONS = Object.freeze(["N", "NE", "E", "SE", "S", "SW", "W", "NW"]);
  const DIRECTION = Object.freeze({ id: "direction", label: "Direction", type: "select", options: DIRECTIONS });
  const REASON = Object.freeze({ id: "reason", label: "Reason", type: "text" });

  const NOTES = Object.freeze([
    {
      id: "lowerCommDrops", label: "Lower Comm Drops", target: "MR", group: "DROPS", fields: [],
      text: () => "LOWER COMM DROPS."
    },
    {
      id: "commDownGuy", label: "New DG only", target: "MR", group: "ANCHORS",
      fields: [{ id: "hoa", label: "DG HOA", type: "height", defaultsToProposed: true }],
      text: value => `PL NEW 3/8 HS DG AT HOA ${value.hoa}.`
    },
    {
      id: "powerAnchor", label: "Power ANC", target: "MR", group: "ANCHORS",
      fields: [
        { id: "distance", label: "ANC Distance", type: "height" },
        DIRECTION,
        { id: "hoa", label: "DG HOA", type: "height" },
        REASON
      ],
      text: value => `PL NEW POWER ANC ${value.distance} ${value.direction} WITH NEW 7/16" UG DG AT HOA ${value.hoa} DUE TO ${value.reason}.`
    },
    {
      id: "lowPowerMidspan", label: "Low Power Midspan", target: "MR", group: "NOTES",
      fields: [{ id: "source", label: "Value", type: "select", options: ["FIELDED", "SAGLINE"] }],
      text: value => `LOW POWER MIDSPAN ${value.source} VALUE INCONSISTENT - VIOLATION LEFT AS IS.`
    },
    {
      id: "poleFailing", label: "Pole Failing", target: "REVIEW", fields: [REASON],
      text: value => `POLE FAILING (${value.reason}) - USS REVIEW`
    },
    {
      id: "midspanGround", label: "Midspan Ground", target: "REVIEW", fields: [DIRECTION],
      text: value => `MIDSPAN ${value.direction} NEEDS REVIEW FOR GROUND VIOLATION.`
    }
  ]);

  const text = value => String(value ?? "").trim();

  function proposedHoa(pole) {
    const standalone = text(pole?.standaloneProposedHOA);
    if (standalone) return standalone;
    return text(global.AppStore.getSpanSidesForPole(pole?.poleId).find(side => text(side.proposedHOA))?.proposedHOA);
  }

  function fieldValue(pole, note, field) {
    const saved = text(pole?.metadata?.unitilNotes?.[note.id]?.[field.id]);
    const value = saved || (field.defaultsToProposed ? proposedHoa(pole) : "");
    if (field.type === "height") {
      const inches = global.HeightUtils.parseHeight(value);
      return inches === null ? "" : global.HeightUtils.formatHeight(inches);
    }
    return field.id === "reason" ? value.replace(/[.\s]+$/, "") : value;
  }

  function isActive(pole, note) {
    return pole?.metadata?.unitilNotes?.[note.id]?.active === true;
  }

  function lineFor(pole, note) {
    if (!isActive(pole, note)) return "";
    const values = {};
    note.fields.forEach(field => { values[field.id] = fieldValue(pole, note, field); });
    if (note.fields.some(field => !values[field.id])) return "";
    return note.text(values).toUpperCase();
  }

  function mrLines(pole, group) {
    return NOTES.filter(note => note.target === "MR" && note.group === group)
      .map(note => lineFor(pole, note)).filter(Boolean);
  }

  function reviewText(pole) {
    return NOTES.filter(note => note.target === "REVIEW")
      .map(note => lineFor(pole, note)).filter(Boolean).join("\n");
  }

  function update(poleId, noteId, fieldId, value) {
    const S = global.AppStore;
    const pole = S.getPole(poleId);
    const note = NOTES.find(item => item.id === noteId);
    if (!pole || !note || (fieldId !== "active" && !note.fields.some(field => field.id === fieldId))) return null;
    const saved = pole.metadata?.unitilNotes || {};
    const unitilNotes = {
      ...saved,
      [noteId]: { ...(saved[noteId] || {}), [fieldId]: fieldId === "active" ? value === true : text(value) }
    };
    return S.upsertPole({ ...pole, metadata: { ...(pole.metadata || {}), unitilNotes } });
  }

  function render(pole, escapeHtml) {
    const poleId = escapeHtml(pole?.poleId || "");
    const attributes = (note, field) =>
      `data-scope="unitilNote" data-pole="${poleId}" data-note="${note.id}" data-field="${field}"`;
    const control = (note, field) => {
      const value = fieldValue(pole, note, field);
      const input = field.type === "select"
        ? `<select class="input" ${attributes(note, field.id)}>${["", ...field.options].map(option => `<option value="${option}" ${option === value ? "selected" : ""}>${option || "Select"}</option>`).join("")}</select>`
        : `<input class="input ${field.type === "height" ? "height-input" : ""}" ${attributes(note, field.id)} value="${escapeHtml(value)}">`;
      return `<label class="pole-action-field"><span>${field.label}</span>${input}</label>`;
    };
    const renderNote = note => {
      const active = isActive(pole, note);
      const incomplete = active && !lineFor(pole, note);
      return `<div class="unitil-note">
        <label class="unitil-note-toggle"><input type="checkbox" ${attributes(note, "active")} ${active ? "checked" : ""}><span>${note.label}</span></label>
        ${active && note.fields.length ? `<div class="pole-action-fields action-detail-grid">${note.fields.map(field => control(note, field)).join("")}</div>` : ""}
        ${incomplete ? `<p class="muted">Fill every field to add this note.</p>` : ""}
      </div>`;
    };
    // PCO replaces the whole Make Ready, so only Review Notes remain usable.
    const aerial = global.AppStore.getPoleResolution(pole) === "AERIAL";
    const review = reviewText(pole);
    return `${aerial ? `<div class="pole-action-section unitil-notes">
        <strong>Make Ready Notes</strong>
        <div class="unitil-note-list">${NOTES.filter(note => note.target === "MR").map(renderNote).join("")}</div>
      </div>` : ""}
      <div class="pole-action-section unitil-notes">
        <strong>Review Notes</strong>
        <div class="unitil-note-list">${NOTES.filter(note => note.target === "REVIEW").map(renderNote).join("")}</div>
        ${review ? `<pre class="mr-output unitil-review-output">${escapeHtml(review)}</pre>
        <button class="mini-btn" type="button" data-copy-unitil-review data-pole="${poleId}">Copy Review Notes</button>` : ""}
      </div>`;
  }

  global.UnitilNotes = Object.freeze({ NOTES, mrLines, reviewText, update, render });
})(window);
