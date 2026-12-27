(function (global) {
  "use strict";

  function create({
    escapeHtml, poleResolutionOf, S
  }) {
    function renderPoleActions(poleId) {
      const pole = S.getPole(poleId);
      const resolution = poleResolutionOf(pole);
      const projectProfile = String(S.getState().settings?.projectProfile || "INTEC").toUpperCase();
      const isIntec = projectProfile === "INTEC";
      const isMetronet = projectProfile === "METRONET";
      const isOlsson = projectProfile === "OLSSON_OPPD";
      const isUnitil = projectProfile === "UNITIL";
      // Unitil uses the same ANC fields and wording as INTEC.
      const usesIntecAnc = isIntec || isUnitil;
      const connectedSpans = S.getConnectedSpans?.(poleId) || [];
      const allUGSpanOptions = (isIntec || isMetronet)
        ? (global.MRLogic.getUGSpanOptions?.(poleId) || [])
        : [];
      const activeUGSpanIds = allUGSpanOptions
        .filter(option => {
          const span = S.getSpan(option.spanId);
          return span?.ugActive === true && String(span.ugSourcePoleId || span.fromPole || "") === poleId;
        })
        .map(option => option.spanId);
      const hasSpanLevelUG = activeUGSpanIds.length > 0;
      const powerEquipment = Array.isArray(pole?.metadata?.powerEquipment) ? pole.metadata.powerEquipment : [];
      const riserEquipment = powerEquipment.filter(row => String(row.category || row.type || "").toUpperCase().includes("RISER"));
      const secondaryDripLoopActive = Boolean(pole?.secondaryDripLoopActive);
      const showUGReason = (resolution === "UG" || ((isIntec || isMetronet) && resolution === "AERIAL" && hasSpanLevelUG))
        && (isIntec || isMetronet || isOlsson);
      const ugTemplate = showUGReason
        ? global.MRLogic.getEditableUGTemplate(pole)
        : "";
      const ugSpanOptions = showUGReason ? allUGSpanOptions : [];
      const ugSpanSelectorValues = resolution === "UG"
        ? ["ALL"]
        : activeUGSpanIds;
      const availableUGSpanOptions = ugSpanOptions.filter(option => S.getSpan(option.spanId)?.ugActive !== true);
      const ugSpanMRText = hasSpanLevelUG
        ? String(pole?.ugSpanMRText || global.MRLogic.getUGSpanMRTemplate?.(poleId, activeUGSpanIds) || "")
        : "";
      const showPCOEditor = resolution === "PCO";
      const pcoTemplate = showPCOEditor
        ? global.MRLogic.getEditablePCOTemplate(pole)
        : "";
      const makeReadyText = S.getState().mr.find(item => item.poleId === poleId)?.text || "";
      const riserAvailable = (isIntec || isMetronet || isOlsson || isUnitil) && Boolean(global.MRLogic.isRiserAvailable?.(poleId));
      const riserEnabled = riserAvailable && Boolean(global.MRLogic.isRiserEnabled?.(poleId));
      // Pole Inset and UG/PCO are mutually exclusive actions.  Use the
      // effective state here as a guard as well as in the toggle handlers so
      // stale/imported state cannot leave the Pole Inset controls visible after
      // the pole is moved to UG or PCO.
      const poleInsetEnabled = !isMetronet && !isOlsson && !isUnitil
        && resolution === "AERIAL"
        && Boolean(pole?.poleInsetActive);
      const poleInsetReason = String(pole?.poleInsetReason || "FAILING_CLEARANCES").toUpperCase() === "OVERLOADED"
        ? "OVERLOADED"
        : "FAILING_CLEARANCES";
      const poleInsetDetails = poleInsetEnabled
        ? (global.Calculations.getPoleInsetDetails?.(poleId) || {})
        : {};
      const showRiserDirection = (isIntec || isMetronet || isOlsson || isUnitil) && (riserEnabled || /\bPl riser\b/i.test(makeReadyText));
      const riserDirection = String(
        global.MRLogic.getResolvedRiserDirection?.(poleId)
          || pole?.ugRiserDirection
          || global.MRLogic.getImportedRiserDirection?.(poleId)
          || ""
      ).toUpperCase();
      const compassDirections = ["", "N", "NE", "E", "SE", "S", "SW", "W", "NW"];
      const directionOptions = compassDirections
        .map(direction => `<option value="${direction}" ${direction === riserDirection ? "selected" : ""}>${direction || "Select direction"}</option>`)
        .join("");
      const ancAvailable = (usesIntecAnc || isMetronet) && resolution === "AERIAL";
      const ohgAvailable = (isMetronet || isOlsson || isUnitil) && resolution === "AERIAL";
      const ancEnabled = ancAvailable && Boolean(global.MRLogic.isANCEnabled?.(poleId));
      const ohgEnabled = ohgAvailable && Boolean(pole?.ohgActive);
      const ancDistance = global.MRLogic.getEffectiveANCDistance?.(poleId)
        || pole?.ancDistance
        || "";
      const ancDGHOA = global.MRLogic.getEffectiveANCDGHOA?.(poleId)
        || pole?.dgHoa
        || "";
      const anchorDirection = String(global.MRLogic.getEffectiveANCDirection?.(poleId)
        || pole?.ancDirection
        || "").toUpperCase();
      const ohgDirection = String(pole?.ohgDirection || "").toUpperCase();
      const anchorDirectionOptions = compassDirections
        .map(direction => `<option value="${direction}" ${direction === anchorDirection ? "selected" : ""}>${direction || "Select direction"}</option>`)
        .join("");
      const ohgDirectionOptions = ["", "N", "E", "S", "W"]
        .map(direction => `<option value="${direction}" ${direction === ohgDirection ? "selected" : ""}>${direction || "Select direction"}</option>`)
        .join("");
      const additionalANCs = Array.isArray(pole?.metadata?.proposedANCs) ? pole.metadata.proposedANCs : [];
      const renderAdditionalANC = (anchor, index) => {
        const direction = String(anchor?.ancDirection || "").toUpperCase();
        const directionOptions = compassDirections
          .map(option => `<option value="${option}" ${option === direction ? "selected" : ""}>${option || "Select direction"}</option>`)
          .join("");
        const field = (label, fieldName, value, inputClass = "") => `<label class="pole-action-field"><span>${label}</span><input class="input ${inputClass}" data-scope="proposedANC" data-pole="${escapeHtml(poleId)}" data-proposed-anc-index="${index}" data-field="${fieldName}" value="${escapeHtml(value || "")}"></label>`;
        const controls = `${index === additionalANCs.length - 1 ? `<button class="mini-btn proposed-anc-icon-btn" type="button" data-add-proposed-anc data-pole="${escapeHtml(poleId)}" title="Add another ANC" aria-label="Add another ANC">+</button>` : ""}<button class="mini-btn proposed-anc-icon-btn proposed-anc-remove-btn" type="button" data-remove-proposed-anc data-pole="${escapeHtml(poleId)}" data-proposed-anc-index="${index}" title="Remove ANC ${index + 2}" aria-label="Remove ANC ${index + 2}">−</button>`;
        const dgField = `<label class="pole-action-field"><span>DG HOA</span><div class="proposed-anc-dg-row"><input class="input height-input" data-scope="proposedANC" data-pole="${escapeHtml(poleId)}" data-proposed-anc-index="${index}" data-field="dgHoa" value="${escapeHtml(anchor?.dgHoa || "")}">${usesIntecAnc ? "" : `<div class="proposed-anc-row-controls">${controls}</div>`}</div></label>`;
        return `<div class="proposed-anc-entry additional-proposed-anc" aria-label="Additional ANC ${index + 2}">
          <div class="proposed-anc-title">Additional ANC ${index + 2}</div>
          <div class="pole-action-fields action-detail-grid">
            ${usesIntecAnc ? "" : field("ANC Size", "ancSize", anchor?.ancSize || '8"')}
            ${field("ANC Distance", "ancDistance", anchor?.ancDistance, "height-input")}
            <label class="pole-action-field"><span>ANC Direction</span><select class="input" data-scope="proposedANC" data-pole="${escapeHtml(poleId)}" data-proposed-anc-index="${index}" data-field="ancDirection">${directionOptions}</select></label>
            ${dgField}
            ${usesIntecAnc ? `<div class="proposed-anc-row-controls">${controls}</div>` : ""}
          </div>
        </div>`;
      };
      return `<div class="pole-action-buttons">
        ${!isUnitil || resolution === "UG" ? `<button class="mini-btn ${resolution === "UG" || hasSpanLevelUG ? "active-action" : ""}" type="button" data-toggle-ug data-pole="${escapeHtml(poleId)}">UG</button>` : ""}
        <button class="mini-btn ${resolution === "PCO" ? "active-action" : ""}" type="button" data-toggle-pco data-pole="${escapeHtml(poleId)}">PCO</button>
        ${!isMetronet && !isOlsson && !isUnitil ? `<button class="mini-btn ${poleInsetEnabled ? "active-action" : ""}" type="button" data-toggle-pole-inset data-pole="${escapeHtml(poleId)}" ${resolution !== "AERIAL" ? "disabled" : ""} title="${resolution !== "AERIAL" ? "Pole Inset is disabled while this pole is UG or PCO" : "Add or remove the Pole Inset Make Ready"}">Pole Inset</button>` : ""}
        ${isOlsson ? `<button class="mini-btn ${pole?.redTagActive ? "active-action" : ""}" type="button" data-toggle-red-tag data-pole="${escapeHtml(poleId)}" title="Add or remove the Olsson OPPD Red Tag Make Ready">Red Tag</button>` : ""}
        <button class="mini-btn ${riserEnabled ? "active-action" : ""}" type="button" data-toggle-riser data-pole="${escapeHtml(poleId)}" ${riserAvailable ? "" : "disabled"} title="${riserAvailable ? "Add or remove the pole Riser Make Ready" : "Riser is disabled while this pole is UG or PCO"}">Riser</button>
        ${isOlsson ? `<button class="mini-btn ${pole?.lessThan12CommClearanceActive ? "active-action" : ""}" type="button" data-toggle-less-than-12-comm data-pole="${escapeHtml(poleId)}" title="Add or remove LESS THAN 12&quot; COMM CLEARANCE REQUESTED.">&lt;12&quot; Comm</button>` : ""}
        ${isOlsson || isUnitil ? `<button class="mini-btn ${secondaryDripLoopActive ? "active-action" : ""}" type="button" data-toggle-secondary-drip-loop data-pole="${escapeHtml(poleId)}" title="Add or remove the secondary drip-loop Make Ready">Secure Secondary Drip Loop</button>` : ""}
        ${(usesIntecAnc || isMetronet) ? `<button class="mini-btn ${ancEnabled ? "active-action" : ""}" type="button" data-toggle-anc data-pole="${escapeHtml(poleId)}" ${ancAvailable ? "" : "disabled"} title="${ancAvailable ? `Add or remove the ${isMetronet ? "MidAm" : isUnitil ? "Unitil" : "INTEC"} ANC Make Ready` : "ANC is disabled while this pole is UG or PCO"}">ANC</button>` : ""}
        ${(isMetronet || isOlsson || isUnitil) ? `<button class="mini-btn ${ohgEnabled ? "active-action" : ""}" type="button" data-toggle-ohg data-pole="${escapeHtml(poleId)}" ${ohgAvailable ? "" : "disabled"} title="${ohgAvailable ? `Add or remove the ${isOlsson ? "Olsson OPPD" : isUnitil ? "Unitil" : "MidAm"} OHG Make Ready` : "OHG is disabled while this pole is UG or PCO"}">OHG</button>` : ""}
      </div>
      ${poleInsetEnabled ? `<div class="pole-action-section pole-inset-section"><div class="pole-action-fields action-detail-grid pole-inset-controls">
        <label class="pole-action-field">
          <span>Pole Inset Reason</span>
          <select class="input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="poleInsetReason">
            <option value="OVERLOADED" ${poleInsetReason === "OVERLOADED" ? "selected" : ""}>Overloaded</option>
            <option value="FAILING_CLEARANCES" ${poleInsetReason === "FAILING_CLEARANCES" ? "selected" : ""}>Failing clearances</option>
          </select>
        </label>
        <label class="pole-action-field">
          <span>Pole Inset Span</span>
          <select class="input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="poleInsetSpanId">
            ${(poleInsetDetails.spanOptions || []).length
              ? poleInsetDetails.spanOptions.map(option => `<option value="${escapeHtml(option.spanId)}" ${option.spanId === poleInsetDetails.spanId ? "selected" : ""}>${escapeHtml(option.label)}</option>`).join("")
              : '<option value="" selected disabled>No connected span available</option>'}
          </select>
        </label>
      </div>
      <div class="pole-action-fields action-detail-grid pole-inset-details">
        <div class="pole-action-field pole-action-readout"><span>Max Height at Midspan</span><strong>${escapeHtml(poleInsetDetails.maxHeightAtMidspan || "—")}</strong></div>
        <label class="pole-action-field"><span>Pole Inset HOA</span><input class="input height-input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="poleInsetHeight" value="${escapeHtml(poleInsetDetails.selectedHeight || "")}" placeholder="Enter height"></label>
        <div class="pole-action-field pole-action-readout"><span>End Drop to Pole</span><strong>${escapeHtml(poleInsetDetails.endDropToPole || "—")}</strong></div>
        <div class="pole-action-field pole-action-readout"><span>End Drop to Next Pole</span><strong>${escapeHtml(poleInsetDetails.endDropToNextPole || "—")}</strong></div>
      </div></div>` : ""}
      ${isOlsson && pole?.redTagActive ? `<div class="pole-action-section"><div class="pole-action-fields action-detail-grid red-tag-fields">
        <label class="pole-action-field"><span>Red Tag Minimum Height</span><input class="input height-input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="redTagMinHeight" value="${escapeHtml(pole?.redTagMinHeight || "")}"></label>
        <label class="pole-action-field"><span>Red Tag Minimum Class</span><input class="input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="redTagClass" value="${escapeHtml(pole?.redTagClass || "")}"></label>
        <label class="pole-action-field"><span>Red Tag Reason</span><input class="input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="redTagReason" value="${escapeHtml(pole?.redTagReason || "")}" placeholder="CLEARANCES / LOAD FAILURE"></label>
      </div></div>` : ""}
      ${showUGReason ? `<div class="pole-action-section ug-action-section">
      ${(isIntec || isMetronet) ? `<div class="span-ug-transfer-section">
        <div class="span-ug-transfer-heading">
          <strong>UG Span</strong>
          <span>Select ALL for the whole pole or choose individual spans to keep this pole aerial.</span>
        </div>
        <div class="ug-span-selector-list">
          ${ugSpanSelectorValues.map((selectedSpanId, index) => {
            const isPoleScope = selectedSpanId.toUpperCase() === "ALL";
            const options = ugSpanOptions.map(option => {
              const selectedElsewhere = activeUGSpanIds.includes(option.spanId) && option.spanId !== selectedSpanId;
              const activeElsewhere = S.getSpan(option.spanId)?.ugActive === true && option.spanId !== selectedSpanId;
              return `<option value="${escapeHtml(option.spanId)}" ${option.spanId === selectedSpanId ? "selected" : ""} ${selectedElsewhere || activeElsewhere ? "disabled" : ""}>${escapeHtml(option.label)}</option>`;
            }).join("");
            return `<div class="ug-span-selector-row">
              <label class="pole-action-field">
                <span>${isPoleScope ? "Pole Scope" : `UG Span ${index + 1}`}</span>
                <select class="input" data-ug-span-select data-pole="${escapeHtml(poleId)}" data-current-span="${escapeHtml(selectedSpanId)}">
                  <option value="ALL" ${isPoleScope ? "selected" : ""}>ALL · Entire pole</option>
                  ${options}
                </select>
              </label>
              ${hasSpanLevelUG && !isPoleScope ? `<button class="mini-btn ug-span-remove-btn" type="button" data-remove-ug-span data-pole="${escapeHtml(poleId)}" data-span="${escapeHtml(selectedSpanId)}" title="Remove this UG span" aria-label="Remove UG span ${escapeHtml(selectedSpanId)}">−</button>` : ""}
            </div>`;
          }).join("")}
        </div>
        ${hasSpanLevelUG ? `<label class="pole-action-field ug-span-mr-field">
          <span>Make Ready</span>
          <textarea class="input pole-mr-editor ug-span-mr-editor" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="ugSpanMRText">${escapeHtml(ugSpanMRText)}</textarea>
        </label>
        <div class="ug-span-add-controls">
          <button class="mini-btn ug-span-add-btn" type="button" data-add-ug-span title="Add another UG span" aria-label="Add another UG span" ${availableUGSpanOptions.length ? "" : "disabled"}>+</button>
          <div class="ug-span-add-row" data-ug-span-add-row hidden>
            <label class="pole-action-field">
              <span>Additional UG Span</span>
              <select class="input" data-ug-span-select data-pole="${escapeHtml(poleId)}" data-current-span="">
                <option value="" selected>Select span</option>
                ${availableUGSpanOptions.map(option => `<option value="${escapeHtml(option.spanId)}">${escapeHtml(option.label)}</option>`).join("")}
              </select>
            </label>
            <button class="mini-btn ug-span-remove-btn" type="button" data-cancel-ug-span title="Cancel adding a span" aria-label="Cancel adding a span">−</button>
          </div>
        </div>` : ""}
        ${hasSpanLevelUG ? `<p class="muted span-ug-transfer-note">Selected spans go UG; this pole remains aerial, so ANC and Riser stay available.</p>` : ""}
      </div>` : ""}
      ${resolution === "UG" ? `<label class="pole-action-field">
        <span>UG Make Ready</span>
        <textarea class="input pole-mr-editor" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="ugMRText">${escapeHtml(ugTemplate)}</textarea>
      </label>` : ""}</div>` : ""}
      ${showPCOEditor ? `<div class="pole-action-section"><label class="pole-action-field">
        <span>PCO Make Ready</span>
        <textarea class="input pole-mr-editor" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="pcoMRText">${escapeHtml(pcoTemplate)}</textarea>
      </label></div>` : ""}
      ${showRiserDirection ? `<div class="pole-action-section"><label class="pole-action-field riser-direction-field">
        <span>Riser Direction</span>
        <select class="input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="ugRiserDirection">${directionOptions}</select>
      </label></div>` : ""}
      ${(isOlsson || isUnitil) && secondaryDripLoopActive ? `<div class="pole-action-section"><label class="pole-action-field">
        <span>Secondary Drip Loop HOA</span>
        <input class="input height-input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="secondaryDripLoopHoa" value="${escapeHtml(pole?.secondaryDripLoopHoa || "")}" placeholder="25'8\"">
      </label></div>` : ""}
      ${ancEnabled ? `<div class="pole-action-section proposed-anc-section"><div class="proposed-anc-list">
        <div class="proposed-anc-entry primary-proposed-anc">
          <div class="pole-action-fields action-detail-grid">
            ${usesIntecAnc ? "" : `<label class="pole-action-field"><span>ANC Size</span><input class="input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="ancSize" value="${escapeHtml(pole?.ancSize || "8\"")}"></label>`}
            <label class="pole-action-field"><span>ANC Distance</span><input class="input height-input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="ancDistance" value="${escapeHtml(ancDistance)}" title="Defaults to one-third of Proposed, rounded up to the next whole foot; edit to override"></label>
            <label class="pole-action-field"><span>ANC Direction</span><select class="input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="ancDirection">${anchorDirectionOptions}</select></label>
            <label class="pole-action-field"><span>DG HOA</span><div class="proposed-anc-dg-row"><input class="input height-input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="dgHoa" value="${escapeHtml(ancDGHOA)}" title="Defaults to Proposed when ANC is active; edit to override">${usesIntecAnc ? "" : `<div class="proposed-anc-row-controls"><button class="mini-btn proposed-anc-icon-btn" type="button" data-add-proposed-anc data-pole="${escapeHtml(poleId)}" title="Add another ANC" aria-label="Add another ANC">+</button></div>`}</div></label>
            ${usesIntecAnc ? `<div class="proposed-anc-row-controls"><button class="mini-btn proposed-anc-icon-btn" type="button" data-add-proposed-anc data-pole="${escapeHtml(poleId)}" title="Add another ANC" aria-label="Add another ANC">+</button></div>` : ""}
          </div>
        </div>
        ${additionalANCs.map(renderAdditionalANC).join("")}
      </div></div>` : ""}
      ${ohgEnabled ? `<div class="pole-action-section"><div class="pole-action-fields action-detail-grid">
        <label class="pole-action-field"><span>OHG Direction</span><select class="input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="ohgDirection">${ohgDirectionOptions}</select></label>
        <label class="pole-action-field"><span>OHG HOA</span><input class="input height-input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="ohgHoa" value="${escapeHtml(pole?.ohgHoa || "")}"></label>
      </div></div>` : ""}
      ${isUnitil && global.UnitilNotes ? global.UnitilNotes.render(pole, escapeHtml) : ""}`;
    }

    return {
      renderPoleActions
    };
  }

  global.PoleActionRenderer = Object.freeze({ create });
})(window);
