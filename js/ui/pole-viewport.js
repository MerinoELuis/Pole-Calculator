(function (global) {
  "use strict";

  const sections = [".power-section", ".equipment-section", ".anchor-section"];

  function captureCard(card) {
    // A replacement loses the browser's remembered content-visibility size.
    // Keep the previous content height as its offscreen layout estimate.
    const style = global.getComputedStyle(card);
    const inset = ["paddingTop", "paddingBottom", "borderTopWidth", "borderBottomWidth"]
      .reduce((sum, property) => sum + parseFloat(style[property]), 0);
    const height = card.getBoundingClientRect().height - inset;
    const open = sections.map(selector => card.querySelector(selector)?.open);
    const offsets = Array.from(card.querySelectorAll(".table-wrap"), wrapper => ({
      left: wrapper.scrollLeft, top: wrapper.scrollTop
    }));
    return next => {
      if (height > 0) next.style.containIntrinsicBlockSize = `auto ${height}px`;
      sections.forEach((selector, index) => {
        const section = next.querySelector(selector);
        if (section && open[index] !== undefined) section.open = open[index];
      });
      next.querySelectorAll(".table-wrap").forEach((wrapper, index) => {
        const position = offsets[index];
        if (!position) return;
        wrapper.scrollLeft = position.left;
        wrapper.scrollTop = position.top;
      });
    };
  }

  // A field may appear on several spans. Match its record, not its position
  // in the table or the displayed height, which may both change on edit.
  function controlKey(control) {
    const fields = Object.keys(control.dataset)
      .filter(key => !["component", "poleId", "spanId", "column", "undoCaptured"].includes(key))
      .sort().map(key => [key, control.dataset[key]]);
    return JSON.stringify([control.tagName, fields]);
  }

  function capturePosition(root, source, restoreFocus) {
    const card = source?.closest?.("[data-pole-card]");
    if (!card || !root.contains(card)) return () => {};
    const poleId = card.dataset.poleCard;
    const key = controlKey(source);
    const top = source.getBoundingClientRect().top;
    const cardTop = card.getBoundingClientRect().top;
    const focused = restoreFocus && global.document.activeElement === source;
    const caret = focused && source.selectionStart != null
      ? [source.selectionStart, source.selectionEnd] : null;

    return () => {
      const next = root.querySelector(`[data-pole-card="${global.CSS.escape(poleId)}"]`);
      if (!next) return; // Removed by the current filter.
      const control = Array.from(next.querySelectorAll("input, select, textarea, button"))
        .find(candidate => controlKey(candidate) === key);
      if (focused && control && !control.disabled) {
        control.focus({ preventScroll: true });
        if (caret) control.setSelectionRange(...caret);
      }
      const anchor = control || next;
      const expected = control ? top : cardTop;
      alignWhileLoading(anchor, expected);
    };
  }

  function alignWhileLoading(anchor, expected, frameCount = 3) {
    function align() {
      const delta = anchor.getBoundingClientRect().top - expected;
      if (Math.abs(delta) >= 1) global.scrollBy({ top: delta, behavior: "instant" });
    }
    align();
    // content-visibility:auto resolves neighboring card heights after
    // layout. Native scroll anchoring may compensate for only one card.
    const pending = new AbortController();
    for (const type of ["wheel", "touchstart", "pointerdown", "keydown"]) {
      global.addEventListener(type, () => pending.abort(), { signal: pending.signal, passive: true });
    }
    let frames = frameCount;
    function settle() {
      if (pending.signal.aborted || !anchor.isConnected) return pending.abort();
      align();
      if (--frames) global.requestAnimationFrame(settle);
      else pending.abort();
    }
    global.requestAnimationFrame(settle);
  }

  global.PoleViewport = { captureCard, capturePosition, alignWhileLoading };
})(window);
