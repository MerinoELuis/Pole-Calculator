(function (global) {
  "use strict";

  // The three outputs of a job. AutoExisting, AutoProposed and AutoMR read
  // them from the job file, so each block is rebuilt from the calculated state
  // on every save and never keeps a former result.
  const NAMES = Object.freeze(["autoExisting", "autoProposed", "autoMR"]);
  const LABELS = Object.freeze({ autoExisting: "AutoExisting", autoProposed: "AutoProposed", autoMR: "AutoMR" });

  function hasPoles(state) {
    return Object.keys(state?.poles || {}).length > 0;
  }

  function fromInspection(result) {
    return result.canExport ? { data: result.payload } : { reason: result.reason };
  }

  function autoProposed(state) {
    const compact = global.CompactAutoProposed;
    if (!hasPoles(state)) return { reason: "Import pole data first." };
    if (!compact.isExportProjectSupported(state)) {
      return { reason: "AutoProposed is currently available for INTEC and Olsson OPPD only." };
    }
    const payload = compact.buildCompactPayload(state);
    if (!compact.payloadHasProposedFiber(payload) && !compact.allowsOverlashExportWithoutProposedFiber(state)) {
      return {
        reason: compact.hasOverlashFiberPlan(state)
          ? "Select the owner of the existing messenger as Proposed Owner so Overlash can use its current HOA."
          : "Add at least one proposed fiber."
      };
    }
    const errors = Array.from(new Set(compact.validationErrors(payload, state)));
    if (errors.length) return { reason: `${errors.join(". ")}.` };
    const omitted = compact.omittedFiberRoutes(payload, state);
    return {
      data: payload,
      notice: omitted.length
        ? `Without ${omitted.length} fiber route${omitted.length === 1 ? "" : "s"}: ${omitted.join(", ")}. Check their Proposed height or, for Overlash, the existing cable.`
        : ""
    };
  }

  const BUILDERS = Object.freeze({
    autoExisting: state => fromInspection(global.AutoExistingExport.inspect(state)),
    autoProposed,
    autoMR: state => fromInspection(global.AutoMRExport.inspect(state))
  });

  /** One output with the page-only notice. A failing builder is not ready. */
  function inspect(name, state = global.AppStore.getState()) {
    try {
      const { data = null, reason = "", notice = "" } = BUILDERS[name](state);
      if (data) return { ready: true, reason: "", data, notice };
      return { ready: false, reason: reason || `${LABELS[name]} is not ready.`, data: null, notice: "" };
    } catch (error) {
      global.console?.error?.(`${LABELS[name]} could not be prepared.`, error);
      return {
        ready: false,
        reason: `${LABELS[name]} could not be prepared: ${error?.message || "unknown error"}.`,
        data: null,
        notice: ""
      };
    }
  }

  /** The `exports` object of the job file. Expects a recalculated state. */
  function build(state = global.AppStore.getState()) {
    return Object.fromEntries(NAMES.map(name => {
      let { ready, reason, data } = inspect(name, state);
      try {
        JSON.stringify(data);
      } catch (error) {
        ready = false;
        data = null;
        reason = `${LABELS[name]} could not be prepared: ${error.message}.`;
      }
      return [name, { ready, reason, data }];
    }));
  }

  global.JobExports = Object.freeze({ LABELS, NAMES, build, inspect });
})(window);
