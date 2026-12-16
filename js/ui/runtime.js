(function (global) {
  "use strict";

  let observer = null;
  let viewport = null;
  let refreshQueued = false;

  function runRefresh(root = global.document) {
    if (!root) return { cards: 0, tablesChanged: 0, coloredSpans: 0 };
    const cards = global.UiDomContract?.apply?.(root) || 0;
    const tablesChanged = global.CommTableUI?.refresh?.(root) || 0;
    if (tablesChanged) global.UiDomContract?.apply?.(root);
    const coloredSpans = global.SpanColorUI?.refresh?.(root, global.AppStore) || 0;
    return { cards, tablesChanged, coloredSpans };
  }

  function queueRefresh() {
    if (refreshQueued) return;
    refreshQueued = true;
    const run = () => {
      refreshQueued = false;
      runRefresh();
    };
    if (typeof global.queueMicrotask === "function") global.queueMicrotask(run);
    else global.setTimeout?.(run, 0);
  }

  function start() {
    const document = global.document;
    if (!document) return false;
    queueRefresh();
    if (observer || typeof global.MutationObserver !== "function") return true;
    const root = document.getElementById("polesOverview") || document.body || document.documentElement;
    if (!root) return true;
    observer = new global.MutationObserver(records => {
      const cards = new Set();
      for (const record of records) {
        const card = record.target.closest?.("[data-pole-card]");
        if (card) cards.add(card);
        else for (const node of record.addedNodes) {
          if (node.matches?.("[data-pole-card]")) cards.add(node);
        }
      }
      for (const card of cards) if (card.isConnected) runRefresh(card);
    });
    observer.observe(root, { childList: true, subtree: true });
    return true;
  }

  function stop() {
    viewport?.disconnect();
    viewport = null;
    observer?.disconnect?.();
    observer = null;
    refreshQueued = false;
  }

  // Materialize each deferred card once. Keep edited controls mounted so
  // scrolling never discards focus, open sections or horizontal offsets.
  function watchPoles(root, mount) {
    viewport?.disconnect();
    viewport = null;
    if (!global.IntersectionObserver) return;
    const pending = root.querySelectorAll("[data-pending-pole]");
    if (!pending.length) return;
    viewport = new global.IntersectionObserver((entries, source) => {
      if (source && source !== viewport) return;
      for (const { target, isIntersecting } of entries) {
        if (!isIntersecting || !root.contains(target)) continue;
        viewport.unobserve(target);
        mount(target);
      }
    }, { rootMargin: "1600px 0px" });
    pending.forEach(card => viewport.observe(card));
  }

  if (global.document?.readyState === "loading") {
    global.document.addEventListener("DOMContentLoaded", start, { once: true });
  } else {
    start();
  }

  global.PoleCalculatorUI = {
    watchPoles,
    runRefresh,
    queueRefresh,
    start,
    stop
  };
})(window);
