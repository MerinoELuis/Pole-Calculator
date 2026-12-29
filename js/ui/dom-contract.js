(function (global) {
  "use strict";

  function text(value) {
    return String(value ?? "").trim();
  }

  function normalizeLabel(value) {
    return text(value)
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/[^a-z0-9]+/g, " ")
      .trim();
  }

  function columnKey(value) {
    return normalizeLabel(value).replace(/\s+/g, "-") || "column";
  }

  function controlIdPart(value) {
    return normalizeLabel(value).replace(/\s+/g, "-").slice(0, 48);
  }

  function ensureFormControlIds(root) {
    if (!root?.querySelectorAll) return 0;
    const controls = Array.from(root.querySelectorAll("input, select, textarea"));
    if (root.matches?.("input, select, textarea")) controls.unshift(root);
    const document = global.document || root.ownerDocument;
    const usedIds = new Set();
    let generated = 0;

    controls.forEach((control, index) => {
      const data = control.dataset || {};
      if (!control.labels?.length && !control.getAttribute?.("aria-label") && !control.getAttribute?.("aria-labelledby")) {
        const field = text(data.field || data.fiberField || data.manualProposedTarget || data.scope)
          .replace(/([a-z])([A-Z])/g, "$1 $2");
        const label = [field || control.title || control.placeholder, data.pole || data.poleId,
          data.span || data.spanId, data.owner, data.wireId].filter(Boolean).join(" · ");
        if (label) control.setAttribute?.("aria-label", label);
      }
      if (text(control.id) || text(control.getAttribute?.("name"))) return;
      const identity = [
        data.scope,
        data.pole || data.poleId,
        data.span || data.spanId,
        data.owner,
        data.wireId,
        data.groupKey,
        data.powerKey,
        data.equipmentIndex ?? data.index,
        data.field,
        data.fiber,
        data.manualProposedTarget
      ].map(controlIdPart).filter(Boolean);
      const base = `form-field-${identity.join("-") || `control-${index + 1}`}`;
      let id = base;
      let suffix = 2;
      while (usedIds.has(id) || (document?.getElementById?.(id) && document.getElementById(id) !== control)) {
        id = `${base}-${suffix++}`;
      }
      control.id = id;
      usedIds.add(id);
      generated += 1;
    });

    return generated;
  }

  function spanIdFrom(element) {
    const own = text(element?.dataset?.spanId || element?.dataset?.span);
    if (own) return own;
    const nested = element?.querySelector?.("[data-span-id], [data-span]");
    return text(nested?.dataset?.spanId || nested?.dataset?.span);
  }

  function poleIdFromCard(card) {
    return text(card?.dataset?.poleId || card?.dataset?.poleCard);
  }

  function annotateTableColumns(table) {
    if (!table?.querySelectorAll) return [];
    const headers = Array.from(table.querySelectorAll("thead th"));
    const keys = headers.map(header => {
      const key = columnKey(header.textContent);
      header.dataset.column = key;
      return key;
    });

    table.querySelectorAll("tbody tr").forEach(row => {
      Array.from(row.children || []).forEach((cell, index) => {
        if (keys[index]) cell.dataset.column = keys[index];
      });
    });
    return keys;
  }

  function pairCommRows(tableRow) {
    if (!tableRow?.querySelectorAll) return [];
    const spanRows = Array.from(tableRow.querySelectorAll(".comm-span-list .comm-span-row"));
    let midspanRows = Array.from(tableRow.querySelectorAll(".comm-midspan-list[data-midspan-list] .comm-midspan-value"));
    if (!midspanRows.length) {
      midspanRows = Array.from(tableRow.querySelectorAll(".comm-midspan-list .comm-midspan-value"));
    }
    const midspanBySpanId = new Map();
    midspanRows.forEach(row => {
      const spanId = spanIdFrom(row);
      if (spanId && !midspanBySpanId.has(spanId)) midspanBySpanId.set(spanId, row);
    });
    return spanRows.map((spanRow, index) => ({
      spanId: spanIdFrom(spanRow),
      spanRow,
      midspanRow: midspanBySpanId.get(spanIdFrom(spanRow)) || midspanRows[index] || null
    }));
  }

  function setIdentity(element, poleId, spanId) {
    if (!element?.dataset) return;
    if (poleId) element.dataset.poleId = poleId;
    if (spanId) element.dataset.spanId = spanId;
  }

  function annotateProposedRows(card, poleId) {
    card.querySelectorAll(".span-proposed-table tbody tr").forEach(row => {
      const spanId = spanIdFrom(row);
      setIdentity(row, poleId, spanId);
      row.dataset.component = "proposed-span-row";
      row.querySelectorAll(".span-color-chip, .midspan-highlight-input, .midspan-highlight-display")
        .forEach(element => setIdentity(element, poleId, spanId));
    });
  }

  function annotateCommRows(card, poleId) {
    card.querySelectorAll(".comm-movement-table tbody > tr").forEach(tableRow => {
      tableRow.dataset.component = "comm-movement-row";
      if (poleId) tableRow.dataset.poleId = poleId;
      pairCommRows(tableRow).forEach(pair => {
        setIdentity(pair.spanRow, poleId, pair.spanId);
        pair.spanRow.dataset.component = "comm-span-row";
        pair.spanRow.querySelectorAll(".span-color-dot")
          .forEach(element => setIdentity(element, poleId, pair.spanId));

        if (!pair.midspanRow) return;
        setIdentity(pair.midspanRow, poleId, pair.spanId);
        pair.midspanRow.dataset.component = "comm-midspan-row";
        pair.midspanRow.querySelectorAll(".midspan-highlight-input, .midspan-highlight-display")
          .forEach(element => setIdentity(element, poleId, pair.spanId));
      });
    });
  }

  function annotatePoleCard(card) {
    if (!card?.querySelectorAll || !card.dataset) return false;
    const poleId = poleIdFromCard(card);
    card.dataset.component = "pole-card";
    if (poleId) card.dataset.poleId = poleId;

    card.querySelectorAll("table").forEach(table => annotateTableColumns(table));
    card.querySelectorAll(".span-proposed-table").forEach(table => {
      table.dataset.component = "proposed-span-table";
    });
    card.querySelectorAll(".comm-movement-table").forEach(table => {
      table.dataset.component = "comm-movement-table";
    });
    card.querySelectorAll(".power-table").forEach(table => {
      table.dataset.component = "power-table";
    });
    card.querySelectorAll(".equipment-table").forEach(table => {
      table.dataset.component = "equipment-table";
    });

    annotateProposedRows(card, poleId);
    annotateCommRows(card, poleId);
    return true;
  }

  function apply(root = global.document) {
    if (!root?.querySelectorAll) return 0;
    ensureFormControlIds(root);
    const cards = root.matches?.("[data-pole-card]") ? [root]
      : Array.from(root.querySelectorAll("[data-pole-card], [data-component='pole-card']"));
    cards.forEach(annotatePoleCard);
    return cards.length;
  }

  global.UiDomContract = {
    normalizeLabel,
    columnKey,
    ensureFormControlIds,
    spanIdFrom,
    pairCommRows,
    annotateTableColumns,
    annotatePoleCard,
    apply
  };
})(window);
