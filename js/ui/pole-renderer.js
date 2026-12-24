(function (global) {
  "use strict";

  global.PoleWorkspaceRenderer = {
    create(context) {
      const { autoCalculateRunning, bindLocalActions, els, escapeHtml, H, markDirty, ownerCanonicalOf, ownerImportedOf, poleResolutionOf, recordUndoSnapshot, render, S, scrollToPole, selectPole, setPoleIndexOpen, SPAN_COLOR_CLASS_COUNT, spanRelationOf, toast, updatePoleIndexToggleVisibility, wireEditableEvents } = context;
      const excelReviewRenderer = global.ExcelReviewRenderer.create({
        els,
        escapeHtml,
        markDirty,
        recordUndoSnapshot,
        S,
        selectPole,
        toast
      });
      const powerEquipmentRenderer = global.PowerEquipmentRenderer.create({
        S,
        H,
        escapeHtml,
        poleLink,
        getCalculations: () => global.Calculations
      });
      const { renderPowerTable, renderCollapseEyeIcon, renderEquipmentTable } = powerEquipmentRenderer;
      const anchorRenderer = global.AnchorRenderer.create({ S, escapeHtml, renderCollapseEyeIcon });
      const { renderAnchorSection } = anchorRenderer;
      const { renderClearanceSettings, updateAutoCalculateButtonState, updateFollowProposedButtonState } = global.PoleSettingsRenderer.create(context);

      function spanLabel(span) {
        if (!span) return "";
        return `${span.fromPole} → ${span.toPole || "Unknown"}`;
      }

      function shortSpanLabel(span) {
        if (!span) return "";
        return `${span.fromPole || "?"} → ${span.toPole || "Unknown"}`;
      }

      function spanLengthDisplay(span) {
        if (!span) return "";
        return span.lengthDisplay || "";
      }

      function isBackspan(span) {
        return /back\s*span|backspan/i.test(spanRelationOf(span));
      }

      function poleLink(poleId) {
        if (!poleId) return "";
        return `<button class="link-button" type="button" data-scroll-to-pole="${escapeHtml(poleId)}">${escapeHtml(poleId)}</button>`;
      }

      function displayMidspan(sc) {
        return global.Calculations.displayMidspanForComm(sc);
      }

      function displayDecimalFeetInput(primary, fallback = "") {
        if (primary) return primary;
        const parsed = H.parseHeight(fallback);
        if (parsed === null) return fallback || "";
        return String(Number((parsed / 12).toFixed(3)));
      }

      function connectedSpansSorted(poleId) {
        return S.getConnectedSpans(poleId).sort((a, b) =>
          String(a.spanIndex || a.spanId).localeCompare(String(b.spanIndex || b.spanId), undefined, { numeric: true })
        );
      }

      function spanColorClass(poleId, spanId) {
        const spans = connectedSpansSorted(poleId);
        const index = Math.max(0, spans.findIndex(span => span.spanId === spanId));
        return `span-color-${index % SPAN_COLOR_CLASS_COUNT}`;
      }

      function spanRowClasses(poleId, spanId) {
        return `span-color-row ${spanColorClass(poleId, spanId)}`;
      }

      function spanChip(poleId, spanId) {
        return `<span class="span-color-chip ${spanColorClass(poleId, spanId)}" aria-hidden="true"></span>`;
      }

      function spanColorDot(poleId, spanId) {
        return `<span class="span-color-dot ${spanColorClass(poleId, spanId)}" aria-hidden="true"></span>`;
      }

      function commOwnerLabel(sc) {
        const label = global.Calculations.commOwnerLabel
          ? global.Calculations.commOwnerLabel(sc)
          : String(sc?.ownerDisplay || sc?.owner || ownerCanonicalOf(sc) || ownerImportedOf(sc) || "").trim();
        return label || "No owner";
      }

      function normalizedHeightLabel(value) {
        const parsed = H.parseHeight(value || "");
        return parsed === null ? String(value || "").trim() : H.formatHeight(parsed);
      }

      function commGroupKey(sc) {
        return [
          commOwnerLabel(sc).toLowerCase(),
          normalizedHeightLabel(sc?.existingHOA || "").toLowerCase()
        ].join("|");
      }

      function spanHasRealMidspan(spanId) {
        return global.Calculations.spanHasRealMidspan(spanId);
      }

      function isSpanEligibleForProposed(span, poleId) {
        if (global.Calculations.isSpanEligibleForProposed) {
          return global.Calculations.isSpanEligibleForProposed(span, poleId);
        }
        const type = spanRelationOf(span).toLowerCase();
        return /fore\s*span|forespan/.test(type) && span?.fromPole === poleId;
      }

      function proposedSpansForPole(poleId) {
        const seen = new Set();
        const allowNoMidspan = S.getState().settings?.proposeForeSpanWithoutMidspan === true;
        return connectedSpansSorted(poleId)
          .filter(span => isSpanEligibleForProposed(span, poleId) || S.getSpanSide(span.spanId, poleId)?.isManualProposed)
          // The terminal Back Span is the visible attachment endpoint for the
          // preceding pole's span. Keep it in the table even though it is also a
          // reciprocal Back Span and may not have imported Midspan data.
          .filter(span => !global.Calculations.isReciprocalBackSpan?.(span)
            || global.Calculations.isTerminalBackSpan?.(span, poleId))
          .filter(span => !S.getSpanSide(span.spanId, poleId)?.isProposedExcluded)
          .filter(span => global.Calculations.isTerminalBackSpan?.(span, poleId)
            || allowNoMidspan
            || span.ugActive === true
            || spanHasRealMidspan(span.spanId)
            || S.getSpanSide(span.spanId, poleId)?.isManualProposed
            || global.Calculations.hasMakeReadyFiberReference?.(span))
          .filter(span => {
            const side = S.getSpanSide(span.spanId, poleId);
            const key = side?.isAdditionalProposed
              ? `${span.fromPole || ""}->${span.toPole || ""}->${span.spanId}`
              : `${span.fromPole || ""}->${span.toPole || ""}`;
            if (seen.has(key)) return false;
            seen.add(key);
            return true;
          });
      }

      function groupedCommsForPole(poleId) {
        const groups = new Map();
        S.getSpanCommsForPole(poleId).forEach(sc => {
          const key = commGroupKey(sc);
          if (!groups.has(key)) {
            groups.set(key, {
              key,
              owner: commOwnerLabel(sc),
              existingHOA: normalizedHeightLabel(sc.existingHOA || ""),
              existingHOAChange: sc.existingHOAChange || "",
              otherHOA: sc.otherHOA || "",
              otherHOAActive: Boolean(sc.otherHOAActive),
              pofActive: Boolean(sc.pofActive),
              pofEligible: isSelfSupportingComm(sc),
              isPof: false,
              rows: []
            });
          }
          const group = groups.get(key);
          if (!group.existingHOAChange && sc.existingHOAChange) group.existingHOAChange = sc.existingHOAChange;
          if (!group.otherHOA && sc.otherHOA) group.otherHOA = sc.otherHOA;
          group.otherHOAActive = group.otherHOAActive || Boolean(sc.otherHOAActive);
          group.pofActive = group.pofActive || Boolean(sc.pofActive);
          group.pofEligible = group.pofEligible || isSelfSupportingComm(sc);
          if (global.Calculations.isPofComm && global.Calculations.isPofComm(sc)) group.isPof = true;
          group.rows.push(sc);
        });
        return Array.from(groups.values()).sort((a, b) => {
          // The table represents the original physical pole stack, so sorting stays
          // based on Existing HOA instead of HOA Change.
          const aHeight = H.parseHeight(a.existingHOA || "");
          const bHeight = H.parseHeight(b.existingHOA || "");
          if (aHeight !== null && bHeight !== null && aHeight !== bHeight) return bHeight - aHeight;
          if (aHeight !== null && bHeight === null) return -1;
          if (aHeight === null && bHeight !== null) return 1;
          return `${a.owner}${a.existingHOA}`.localeCompare(`${b.owner}${b.existingHOA}`, undefined, { numeric: true });
        });
      }

      function commMidspanEntries(group, poleId) {
        // One comm can touch more than one span. The Span, Max Height at MS,
        // Midspan and Other Pole HOA columns all come from this list so every
        // stacked value stays visually aligned row by row.
        const seen = new Set();
        const entries = [];
        const rows = [...group.rows].sort((a, b) =>
          `${a.spanId}${a.wireIndex || ""}`.localeCompare(`${b.spanId}${b.wireIndex || ""}`, undefined, { numeric: true })
        );
        rows.forEach(sc => {
          const span = S.getSpan(sc.spanId);
          const spanType = spanRelationOf(span).toLowerCase();
          const ownMidspan = H.parseHeight(sc.midspan || sc.ocalcMS || "") !== null;
          const isBackspan = /back\s*span|backspan/.test(spanType);
          const isOtherReference = /other/.test(spanType) && !ownMidspan;
          const calculatedBackspan = Boolean(global.Calculations.isCalculatedBackspanComm?.(sc));
          const isDerivedPhysicalMidspan = Boolean(global.Calculations.isDerivedPhysicalMidspanComm?.(sc));
          const matchRequired = sc.midspanMatchStatus === "AMBIGUOUS";
          // A Back Span is REF only while it lacks its own measured midspan. When
          // INTEC/MidAm imports one on this exact row, it participates in endpoint
          // movement calculations and should no longer look like a passive REF.
          const isReferenceSpan = isDerivedPhysicalMidspan
            || (isBackspan && !calculatedBackspan)
            || isOtherReference;
          const midspan = displayMidspan(sc);
          const originalMidspan = sc.midspan || sc.ocalcMS || "";
          const originalMidspanTitle = originalMidspan
            ? `Original Midspan before movements: ${originalMidspan}`
            : "No original Midspan was imported";
          const hasMidspan = H.parseHeight(midspan || "") !== null;
          const hasStoredMidspan = H.parseHeight(sc.midspan || sc.ocalcMS || "") !== null;
          // Keep different wires on the same physical span as separate editable
          // rows. They may share an imported midspan today but still need
          // independent HOA changes and midspan calculations after a move.
          const key = `${sc.spanId}|${sc.wireId || ""}|${midspan || ""}|${hasMidspan ? "ms" : "ref"}`;
          if (seen.has(key)) return;
          seen.add(key);
          const remote = global.Calculations.findRemoteComm(sc.spanId, sc.poleId, ownerCanonicalOf(sc), sc.wireId || "", sc);
          const midspanLocked = Boolean(sc.otherHOA || sc.existingHOAChange || remote?.otherHOA || remote?.existingHOAChange);
          // Backspans are reference-only here, but Fore/Other rows without an
          // imported midspan must stay editable so the user can create the MS.
          const canEditMidspan = !isBackspan && !isDerivedPhysicalMidspan && (!midspanLocked || !ownMidspan);
          const rawMidspan = H.parseHeight(sc.calculatedMidspan || sc.midspan || sc.ocalcMS || "");
          const resagTarget = H.parseHeight("15'6\"");
          const canResagServiceDrop = Boolean(
            !isReferenceSpan
            && sc.serviceDrop
            && (sc.resagServiceDrop || (rawMidspan !== null && resagTarget !== null && rawMidspan < resagTarget))
          );
          entries.push({
            otherHOAActive: Boolean(sc.otherHOAActive),
            spanHtml: `<div class="comm-span-row" data-span-id="${escapeHtml(sc.spanId)}">
              ${span ? spanColorDot(poleId, span.spanId) : ""}
              <span>${span ? `${poleLink(span.fromPole)} → ${poleLink(span.toPole)}` : escapeHtml(sc.spanId || "")}</span>
              ${isReferenceSpan ? `<em>REF</em>` : ""}
              <button class="inline-icon-action danger-action" type="button"
                data-delete-comm-span
                data-pole="${escapeHtml(sc.poleId)}"
                data-span="${escapeHtml(sc.spanId)}"
                data-owner="${escapeHtml(sc.owner)}"
                data-wire-id="${escapeHtml(sc.wireId || "")}"
                title="Delete only this span"
                aria-label="Delete only this span">&#10005;</button>
            </div>`,
            serviceDropHtml: `<div class="comm-midspan-value">
              <input type="checkbox"
                data-scope="spanComm"
                data-pole="${escapeHtml(sc.poleId)}"
                data-span="${escapeHtml(sc.spanId)}"
                data-owner="${escapeHtml(sc.owner)}"
                data-wire-id="${escapeHtml(sc.wireId || "")}"
                data-field="serviceDrop"
                ${sc.serviceDrop ? "checked" : ""}>
            </div>`,
            otherHoaHtml: `<div class="comm-midspan-value">
              <input class="input height-input remote-height-input" data-scope="spanComm" data-pole="${escapeHtml(sc.poleId)}" data-span="${escapeHtml(sc.spanId)}" data-owner="${escapeHtml(sc.owner)}" data-wire-id="${escapeHtml(sc.wireId || "")}" data-field="otherHOA" value="${escapeHtml(sc.otherHOA || "")}" placeholder="" title="Override HOA used for this comm movement" aria-label="Other HOA for ${escapeHtml(commOwnerLabel(sc))}">
            </div>`,
            hoaChangeHtml: `<div class="comm-midspan-value">
              <input class="input height-input remote-height-input" data-scope="spanComm" data-pole="${escapeHtml(sc.poleId)}" data-span="${escapeHtml(sc.spanId)}" data-owner="${escapeHtml(sc.owner)}" data-wire-id="${escapeHtml(sc.wireId || "")}" data-field="existingHOAChange" value="${escapeHtml(sc.existingHOAChange || "")}">
            </div>`,
            downGuyHtml: `<div class="comm-midspan-value">
              <input type="checkbox"
                data-scope="spanComm"
                data-pole="${escapeHtml(sc.poleId)}"
                data-span="${escapeHtml(sc.spanId)}"
                data-owner="${escapeHtml(sc.owner)}"
                data-wire-id="${escapeHtml(sc.wireId || "")}"
                data-field="downGuy"
                ${sc.downGuy ? "checked" : ""}>
            </div>`,
            resagHtml: `<div class="comm-midspan-value">
              <input type="checkbox"
                data-scope="spanComm"
                data-pole="${escapeHtml(sc.poleId)}"
                data-span="${escapeHtml(sc.spanId)}"
                data-owner="${escapeHtml(sc.owner)}"
                data-wire-id="${escapeHtml(sc.wireId || "")}"
                data-field="resagServiceDrop"
                title="Re-sag this service drop to 15'6&quot; at midspan"
                aria-label="Re-sag this service drop to 15 feet 6 inches at midspan"
                ${sc.resagServiceDrop ? "checked" : ""}
                ${canResagServiceDrop ? "" : "disabled"}>
            </div>`,
            midspanHtml: `<div class="comm-midspan-value colored-midspan ${span ? spanColorClass(poleId, span.spanId) : ""}" data-span-id="${escapeHtml(sc.spanId)}">${matchRequired ? '<span class="badge warning" title="Match the remote cable before calculating Midspan.">Match required</span>' : canEditMidspan
              ? `<input class="input height-input remote-height-input midspan-highlight-input" data-scope="spanComm" data-pole="${escapeHtml(sc.poleId)}" data-span="${escapeHtml(sc.spanId)}" data-owner="${escapeHtml(sc.owner)}" data-wire-id="${escapeHtml(sc.wireId || "")}" data-field="midspan" value="${escapeHtml(midspan)}" placeholder="" title="${escapeHtml(originalMidspanTitle)}">`
              : `<strong class="midspan-highlight-display" title="${escapeHtml(originalMidspanTitle)}">${escapeHtml(midspan)}</strong>`}
              ${hasStoredMidspan ? `<button class="inline-icon-action danger-action" type="button"
                data-clear-comm-midspan
                data-pole="${escapeHtml(sc.poleId)}"
                data-span="${escapeHtml(sc.spanId)}"
                data-owner="${escapeHtml(sc.owner)}"
                data-wire-id="${escapeHtml(sc.wireId || "")}"
                title="Clear only this midspan"
                aria-label="Clear only this midspan">&#10005;</button>` : ""}
              ${!hasStoredMidspan ? `<span class="inline-icon-action ghost-action" aria-hidden="true"></span>` : ""}
            </div>`,
            maxHeightAtMSHtml: `<div class="comm-midspan-value"><strong>${(!isReferenceSpan || calculatedBackspan) && hasMidspan ? escapeHtml(span?.midspanMaxCommHeight || "") : ""}</strong></div>`,
            remoteHtml: (isReferenceSpan && !calculatedBackspan) || !hasMidspan || !remote
              ? `<div class="comm-midspan-value"><strong></strong></div>`
              : `<div class="comm-midspan-value"><input class="input height-input remote-height-input" data-scope="spanComm" data-pole="${escapeHtml(remote.poleId)}" data-span="${escapeHtml(remote.spanId)}" data-owner="${escapeHtml(remote.owner)}" data-wire-id="${escapeHtml(remote.wireId || "")}" data-field="existingHOAChange" value="${escapeHtml(remote.existingHOAChange || remote.existingHOA || "")}"></div>`
          });
        });
        return entries;
      }

      function renderCommSpanRefs(group, poleId) {
        const entries = commMidspanEntries(group, poleId);
        return `<div class="comm-span-list">${entries.map(entry => entry.spanHtml).join("")}</div>`;
      }

      function renderCommServiceDropValues(group, poleId) {
        const entries = commMidspanEntries(group, poleId);
        return `<div class="comm-midspan-list">${entries.map(entry => entry.serviceDropHtml).join("")}</div>`;
      }

      function renderCommDownGuyValues(group, poleId) {
        const entries = commMidspanEntries(group, poleId);
        return `<div class="comm-midspan-list">${entries.map(entry => entry.downGuyHtml).join("")}</div>`;
      }

      function renderCommTransferValues(group, poleId) {
        // Transfer belongs to the physical comm at this pole, not to each span
        // touching it. Existing files may still have the flag on only one span,
        // so any checked relation makes the single grouped control active.
        const checked = group.rows.some(row => row.transferToNewPole);
        return `<div class="comm-group-checkbox">
          <input type="checkbox"
            data-scope="commGroup"
            data-pole="${escapeHtml(poleId)}"
            data-group-key="${escapeHtml(group.key)}"
            data-field="transferToNewPole"
            title="Replace raise/lower MR with one transfer to the new pole"
            aria-label="Transfer ${escapeHtml(group.owner)} to the new pole"
            ${checked ? "checked" : ""}>
        </div>`;
      }

      function renderCommResagValues(group, poleId) {
        const entries = commMidspanEntries(group, poleId);
        return `<div class="comm-midspan-list">${entries.map(entry => entry.resagHtml).join("")}</div>`;
      }

      function renderCommMidspanValues(group, poleId) {
        const entries = commMidspanEntries(group, poleId);
        return `<div class="comm-midspan-list comm-midspan-values" data-midspan-list>${entries.map(entry => entry.midspanHtml).join("")}</div>`;
      }

      function renderCommMaxHeightAtMSValues(group, poleId) {
        const entries = commMidspanEntries(group, poleId);
        return `<div class="comm-midspan-list">${entries.map(entry => entry.maxHeightAtMSHtml).join("")}</div>`;
      }

      function renderCommRemoteValues(group) {
        const entries = commMidspanEntries(group, group.rows[0]?.poleId || "");
        return `<div class="comm-midspan-list">${entries.map(entry => entry.remoteHtml).join("")}</div>`;
      }

      function renderCommFlagging(group) {
        const messages = Array.from(new Set(group.rows
          .map(row => String(row.flaggingMessage || "").trim())
          .filter(message => message && message !== "OK")));
        const hasProblem = group.rows.some(row => row.flaggingStatus === "PROBLEM");
        const hasMissing = group.rows.some(row => row.flaggingStatus === "MISSING" || row.flaggingStatus === "MISSING_POWER");
        if (group.rows.some(row => row.midspanMatchStatus === "AMBIGUOUS")) {
          return "<div class=\"flagging-cell\"><span class=\"badge warning\">Match Required</span><div class=\"flagging-message\">Confirm the cable pair before Midspan clearances can be evaluated.</div></div>";
        }
        if (!messages.length && !hasProblem && !hasMissing) return `<span class="badge changed">OK</span>`;
        const badgeClass = hasProblem ? "danger" : "warning";
        const label = hasProblem ? "Clearance Issue" : "Missing Data";
        return `<div class="flagging-cell">
          <span class="badge ${badgeClass}">${label}</span>
          <div class="flagging-message">${messages.map(escapeHtml).join(" ")}</div>
        </div>`;
      }

      function poleIdsForSpan(spanId) {
        const span = S.getSpan(spanId);
        return span ? [span.fromPole, span.toPole].filter(Boolean) : [];
      }

      function affectedPoleIdsForElement(el, scope) {
        const ids = new Set();
        if (el?.dataset?.pole) ids.add(el.dataset.pole);
        if (el?.dataset?.span) poleIdsForSpan(el.dataset.span).forEach(id => ids.add(id));
        if (scope === "pole" && el?.dataset?.pole) {
          S.getConnectedSpans(el.dataset.pole).forEach(span => {
            if (span.fromPole) ids.add(span.fromPole);
            if (span.toPole) ids.add(span.toPole);
          });
        }
        if (scope === "spanSide" && el?.dataset?.pole && el?.dataset?.field === "proposedHOA") {
          // A proposed value on the current pole can feed Next Pole Proposed for
          // spans arriving from previous poles, even when the spanId is different.
          S.getConnectedSpans(el.dataset.pole).forEach(span => {
            if (span.fromPole) ids.add(span.fromPole);
            if (span.toPole) ids.add(span.toPole);
          });
        }
        if (scope === "spanPower" && el?.dataset?.pole && ["attachmentHeight", "attachmentHeightChange"].includes(el?.dataset?.field)) {
          const selectedPower = S.getSpanPowerForPole(el.dataset.pole)
            .find(row => row.key === el.dataset.powerKey);
          const sourceHeight = H.parseHeight(selectedPower?.attachmentHeight || "");
          if (sourceHeight !== null) {
            S.getSpanPowerForPole(el.dataset.pole)
              .filter(row => H.parseHeight(row.attachmentHeight || "") === sourceHeight)
              .forEach(row => poleIdsForSpan(row.spanId).forEach(id => ids.add(id)));
          }
        }
        return Array.from(ids).filter(Boolean);
      }

      function bindScrollLinks(root) {
        if (!root) return;
        root.querySelectorAll("[data-scroll-to-pole]").forEach(btn => {
          btn.addEventListener("click", () => selectPole(btn.dataset.scrollToPole));
        });
      }

      function replacePoleCard(poleId) {
        if (!els.polesOverview || !poleId || !S.getPole(poleId)) return false;
        const oldCard = els.polesOverview.querySelector(`[data-pole-card="${CSS.escape(poleId)}"]`);
        if (!oldCard || !oldCard.isConnected || !oldCard.parentNode) return false;
        const restoreCard = global.PoleViewport.captureCard(oldCard);
        const template = document.createElement("template");
        template.innerHTML = renderPoleWorkspace(poleId).trim();
        const nextCard = template.content.firstElementChild;
        if (!nextCard) return false;
        const parent = oldCard.parentNode;
        if (!parent || !parent.contains(oldCard)) return false;
        parent.replaceChild(nextCard, oldCard);
        restoreCard(nextCard);
        wireEditableEvents(nextCard);
        bindScrollLinks(nextCard);
        bindLocalActions(nextCard);
        return true;
      }

      function renderAffectedPoles(poleIds, source = document.activeElement, restoreFocus = true) {
        const restorePosition = global.PoleViewport.capturePosition(els.polesOverview, source, restoreFocus);
        const ids = Array.from(new Set((poleIds || []).filter(Boolean)));
        if (!ids.length || ids.some(id => !S.getPole(id))) {
          render();
          restorePosition();
          return;
        }
        const affected = global.Calculations.recalculateAffected(ids);
        const ui = S.getState().ui;
        S.withRelations(() => {
          renderSummary();
          renderPoleLists();
          if ((ui.filter || "all") !== "all" || ui.search) renderAllPolesWorkspace(true);
          else affected.forEach(replacePoleCard);
          updateAutoCalculateButtonState();
        });
        restorePosition();
      }

      function noteList(lines) {
        const clean = (Array.isArray(lines) ? lines : [lines])
          .map(line => String(line || "").trim())
          .filter(Boolean);
        if (!clean.length) return "";
        return `<div class="auto-notes">${clean.map(line => `<div>${escapeHtml(line)}</div>`).join("")}</div>`;
      }

      function commMidspanNote(row, span) {
        if (!span || !span.midspanLowPower) return "Missing Power MS to calculate Max MS Comm.";
        const midspan = typeof row === "string" ? row : displayMidspan(row);
        if (!midspan) return span.midspanMaxCommHeight ? `Missing midspan. Max ${span.midspanMaxCommHeight}.` : "Missing midspan.";
        return row?.clearanceMSMessage || `Max ${span.midspanMaxCommHeight} · Low Power MS ${span.midspanLowPower}.`;
      }

      function poleClearanceNote(height, pole, missingLabel = "Missing Data") {
        if (!pole || !pole.lowPower) return missingLabel;
        const max = pole.maxCommHeight || "";
        if (!height) return max ? `Missing data. Max ${max}.` : "Missing data.";
        const aboveMax = max && H.compareHeights(height, max) === 1;
        return aboveMax
          ? `Clearance issue. Max ${max} · Low Power ${pole.lowPower}.`
          : `OK. Max ${max} · Low Power ${pole.lowPower}.`;
      }

      function spanSideClearanceNote(side) {
        if (!side.msProposed && !side.finalMidspan) return "Missing O-CALC MS or automatic Proposed MS inputs.";
        const settings = S.getState().settings || {};
        if (side.clearanceMSReason === "LOW_POWER" && side.clearanceMSIssue && settings.allowLowPowerMidspanAdjustment !== false) return `Ensure min 30" to low power at midspan.`;
        if (side.clearanceMSStatus === "PENDING") {
          return `${side.clearanceMSMessage || "Clearance issue."} Adjusting to ${side.pendingMidspanFinal || ""}...`;
        }
        return side.clearanceMSMessage || "";
      }

      function renderMidspanClearanceStatus(row, span) {
        const status = typeof row === "string" ? "" : row?.clearanceMSStatus || "";
        const midspan = typeof row === "string" ? row : displayMidspan(row);
        if (!span || !span.midspanLowPower) return `<span class="badge warning">Missing Power MS</span>`;
        if (!midspan) return `<span class="badge warning">Missing Data</span>`;
        if (status === "PROBLEM") return `<span class="badge danger">Clearance Issue</span>`;
        if (status === "MISSING_POWER") return `<span class="badge warning">Missing Power MS</span>`;
        return `<span class="badge changed">OK</span>`;
      }

      function renderCombinedSpanFlagging(side) {
        const msStatus = String(side?.clearanceMSStatus || "").toUpperCase();
        const msIssue = msStatus === "PENDING" || msStatus === "PROBLEM";
        const proposedIssue = String(side?.proposedFlaggingStatus || "").toUpperCase() === "PROBLEM";
        const messages = [
          msIssue ? side.clearanceMSMessage : "",
          proposedIssue ? side.proposedFlaggingMessage : ""
        ].map(value => String(value || "").trim()).filter(Boolean);

        if (msIssue || proposedIssue) {
          return `<div class="flagging-cell">
            <span class="badge danger">Clearance Issue</span>
            ${messages.length ? `<div class="flagging-message">${escapeHtml(Array.from(new Set(messages)).join(" "))}</div>` : ""}
          </div>`;
        }

        const hasMS = Boolean(side?.msProposed || side?.finalMidspan);
        const hasProposed = Boolean(side?.proposedHOA);
        if (!hasMS || !hasProposed) return "";
        if (msStatus === "ADJUSTED" || msStatus === "ADJUSTMENT_NEEDED") {
          return `<span class="badge warning">Adjusted</span>`;
        }
        return `<span class="badge changed">OK</span>`;
      }

      function renderCommHoaChangeValues(group, poleId) {
        const entries = commMidspanEntries(group, poleId);
        if (!entries.some(entry => entry.otherHOAActive)) {
          return `<div class="comm-group-height-input"><input class="input height-input" data-scope="commGroup" data-pole="${escapeHtml(poleId)}" data-group-key="${escapeHtml(group.key)}" data-field="existingHOAChange" value="${escapeHtml(group.existingHOAChange || "")}"></div>`;
        }
        return `<div class="comm-midspan-list">${entries.map(entry => entry.otherHOAActive
          ? entry.hoaChangeHtml
          : `<div class="comm-midspan-value"><span class="muted">${escapeHtml(group.existingHOAChange || "")}</span></div>`).join("")}</div>`;
      }

      function renderCommOtherHoaValues(group, poleId) {
        const entries = commMidspanEntries(group, poleId);
        return `<div class="comm-midspan-list">${entries.map(entry => entry.otherHoaHtml).join("")}</div>`;
      }

      function renderClearanceStatus(height, pole, missingLabel = "Missing Data") {
        if (!pole || !pole.lowPower) return `<span class="badge warning">${missingLabel}</span>`;
        const max = pole.maxCommHeight || "";
        if (!height) return `<span class="badge warning">Missing Data</span>`;
        const aboveMax = max && H.compareHeights(height, max) === 1;
        if (aboveMax) return `<span class="badge danger">Clearance Issue</span>`;
        return `<span class="badge changed">OK</span>`;
      }

      const {
        renderPoleClassResults, poleClassSeverity, hasCriticalPoleHeightIssue,
        renderPoleClassTabWarning, poleClassRowClass, renderPoleClassStatus,
        renderAnsiReferenceTable
      } = global.PoleClassRenderer.create({
        poleLink, bindScrollLinks, els, escapeHtml, S, wireEditableEvents
      });

      function renderActiveView() {
        const state = S.getState();
        const isIntec = String(state.settings?.projectProfile || "").toUpperCase() === "INTEC";
        let activeView = state.ui.activeView || "calculator";
        const intecOnlyViews = ["plaExisting", "fiber"];
        if (intecOnlyViews.includes(activeView) && !isIntec) {
          activeView = "calculator";
          state.ui.activeView = activeView;
        }
        const isPoleClassView = activeView === "poleClass";
        document.querySelectorAll("[data-view-tab]").forEach(btn => {
          const projectRestricted = intecOnlyViews.includes(btn.dataset.viewTab);
          if (projectRestricted) {
            btn.classList.toggle("hidden", !isIntec);
            btn.disabled = !isIntec;
            btn.title = isIntec ? "Available for INTEC." : `${btn.textContent.trim()} is available only for INTEC.`;
          }
          btn.classList.toggle("active", btn.dataset.viewTab === activeView);
        });
        document.querySelectorAll("[data-view-panel]").forEach(panel => {
          const projectRestricted = intecOnlyViews.includes(panel.dataset.viewPanel);
          panel.classList.toggle("hidden", panel.dataset.viewPanel !== activeView || (projectRestricted && !isIntec));
        });
        document.body.classList.toggle("pole-class-view", isPoleClassView);
        document.body.classList.toggle("excel-review-view", activeView === "excelReview");
        if (activeView !== "calculator" && activeView !== "fiber") setPoleIndexOpen(false);
        updatePoleIndexToggleVisibility();
      }

      function renderEnvironmentOptions(selected) {
        const current = selected || "NONE";
        return (S.ENVIRONMENT_OPTIONS || []).map(option => (
          `<option value="${escapeHtml(option.value)}" ${option.value === current ? "selected" : ""}>${escapeHtml(option.label)}</option>`
        )).join("");
      }

      function poleSummary(poleId) {
        const state = S.getState();
        const pole = S.getPole(poleId) || S.createPole({ poleId, isGenerated: /^Unknown-/i.test(poleId) });
        const spans = S.getConnectedSpans(poleId);
        const warnings = state.warnings.filter(w => w.poleId === poleId);
        const midspanCount = S.getSpanCommsForPole(poleId).filter(sc => sc.calculatedMidspan || sc.midspan || sc.ocalcMS).length;
        return {
          pole,
          spans,
          warnings,
          midspanCount,
          hasChanges: S.poleHasChanges(poleId)
        };
      }

      function isSelfSupportingComm(sc) {
        return /self[\s-]*supporting\s*fiber/i.test(`${sc?.size || ""} ${ownerImportedOf(sc)} ${sc?.ownerDisplay || sc?.owner || ""}`);
      }

      function poleHasProposed(poleId) {
        return S.getSpanSidesForPole(poleId).some(side => String(side?.proposedHOA || "").trim() !== "");
      }

      function poleFlaggingSummary(poleId) {
        const pole = S.getPole(poleId);
        const commIssues = S.getSpanCommsForPole(poleId)
          .filter(sc => sc.flaggingStatus === "PROBLEM")
          .length;
        const proposedIssues = S.getSpanSidesForPole(poleId)
          // The proposed table combines pole and midspan clearance in one
          // Clearance Issue badge. Count either source once in the pole index.
          .filter(side => side.proposedFlaggingStatus === "PROBLEM" || side.clearanceMSStatus === "PROBLEM")
          .length;
        const standaloneIssue = pole?.standaloneProposedHOA && global.Calculations.evaluateSpanSideFlagging({
          spanId: "",
          poleId,
          proposedHOA: pole.standaloneProposedHOA
        }).status === "PROBLEM" ? 1 : 0;
        const calculationIssueCount = commIssues + proposedIssues + standaloneIssue;
        const heightCritical = hasCriticalPoleHeightIssue(poleId);
        return {
          calculationIssueCount,
          heightCritical,
          issueCount: calculationIssueCount + (heightCritical ? 1 : 0),
          resolution: poleResolutionOf(pole) === "UG" ? "UG" : poleResolutionOf(pole) === "PCO" ? "PCO" : ""
        };
      }

      function renderSummary() {
        const state = S.getState();
        if (els.jobNameInput && document.activeElement !== els.jobNameInput) {
          els.jobNameInput.value = state.jobName || S.jobNameFromFileName(state.importedFileName);
        }
        if (els.projectMeta) {
          els.projectMeta.textContent = state.importedFileName
            ? `${state.importedFileName} · ${new Date(state.importedAt || Date.now()).toLocaleString()}`
            : "No file imported";
        }
      }

      function filteredPoles({ includeHidden = true, includeUnknown = true } = {}) {
        const state = S.getState();
        const search = (state.ui.search || "").toLowerCase();
        const filter = state.ui.filter || "all";
        const hidden = new Set(state.ui.hiddenPoleIds || []);
        return Object.keys(state.poles).filter(poleId => {
          // Generated endpoint placeholders (and imported poles whose identifier
          // contains "Unknown") are useful for span geometry, but they should not
          // clutter either user-facing pole index. Keep them in state so the
          // calculations remain intact and only filter them at the index render.
          // Keep real imported IDs such as P6-Unknown addressable. Only generated
          // endpoint placeholders beginning with Unknown- stay out of the index.
          if (!includeUnknown && /^unknown(?:-|\b)/i.test(String(poleId))) return false;
          if (!includeHidden && hidden.has(poleId)) return false;
          if (filter === "all" && !search) return true;
          const summary = poleSummary(poleId);
          const pole = summary.pole;
          const comms = Array.isArray(pole.comms) ? pole.comms : [];
          const flagging = poleFlaggingSummary(poleId);
          const hasComms = comms.length > 0 || S.getSpanCommsForPole(poleId).length > 0;
          const text = `${poleId} ${pole.sequence || ""} ${pole.poleHeight || ""} ${pole.lowPower || ""} ${pole.maxCommHeight || ""} ${comms.map(c => `${c.owner || ""} ${c.existingHOA || ""}`).join(" ")}`.toLowerCase();
          if (search && !text.includes(search)) return false;
          if (filter === "warnings" && summary.warnings.length === 0 && flagging.issueCount === 0) return false;
          if (filter === "changed" && !summary.hasChanges) return false;
          if (filter === "ug" && poleResolutionOf(pole) !== "UG") return false;
          if (filter === "pco" && poleResolutionOf(pole) !== "PCO") return false;
          if (filter === "height" && !flagging.heightCritical) return false;
          if (filter === "ready" && flagging.issueCount > 0) return false;
          if (filter === "comms" && !hasComms) return false;
          return true;
        }).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
      }

      function renderPoleListItem(poleId) {
        const state = S.getState();
        const { pole, warnings, hasChanges } = poleSummary(poleId);
        const hasProposed = poleHasProposed(poleId);
        const flagging = poleFlaggingSummary(poleId);
        const hasMR = (state.mr || []).some(item => item?.poleId === poleId && String(item.text || "").trim());
        const hasExistingViolations = Boolean(global.Calculations?.getMidamPreMoveViolations?.(poleId)?.length);
        const hidden = (state.ui.hiddenPoleIds || []).includes(poleId);
        const active = state.selectedPoleId === poleId ? " active" : "";
        return `<button class="pole-index-link${active}${hidden ? " hidden-pole" : ""}" data-pole-select="${escapeHtml(poleId)}" type="button" title="${hidden ? "Show this pole" : "Open this pole"}">
          <span>${escapeHtml(poleId)}</span>
          ${hidden ? `<span class="mini-dot hidden-status">Hidden</span>` : ""}
          ${pole.isGenerated ? `<span class="mini-dot warning">Gen</span>` : ""}
          ${flagging.resolution ? `<span class="mini-dot ${flagging.resolution.toLowerCase()}">${flagging.resolution}</span>` : ""}
          ${!flagging.resolution && flagging.calculationIssueCount ? `<span class="mini-dot danger">Flag ${flagging.calculationIssueCount}</span>` : ""}
          ${flagging.heightCritical ? `<span class="mini-dot danger" title="Critical pole height issue">&#9888; Height</span>` : ""}
          ${hasExistingViolations ? `<span class="mini-dot ev" title="Existing violations">EV</span>` : ""}
          ${hasMR ? `<span class="mini-dot warning" title="Make Ready exists for this pole">MR</span>` : ""}
          ${hasProposed ? `<span class="mini-dot changed">Proposed</span>` : ""}
        </button>`;
      }

      function renderFiberPoleListItem(poleId) {
        const active = S.getState().selectedPoleId === poleId ? " active" : "";
        return `<button class="pole-index-link${active}" data-pole-select="${escapeHtml(poleId)}" type="button" title="Go to this pole"><span>${escapeHtml(poleId)}</span></button>`;
      }

      function renderPoleLists() {
        // Keep generated Unknown endpoints addressable in the index. They remain
        // hidden from the workspace through hiddenPoleIds and carry a Hidden badge.
        // Fiber Assignment works on Collection poles only and needs no badges.
        const fiberPoleIds = S.getState().ui.activeView === "fiber"
          ? new Set(global.FiberTabRenderer?.collectionJobPoleIds?.(S.getState()) || [])
          : null;
        const poleIds = filteredPoles({ includeUnknown: true }).filter(id => !fiberPoleIds || fiberPoleIds.has(id));
        els.poleSearchInput.value = S.getState().ui.search || "";
        els.warningFilterSelect.value = S.getState().ui.filter || "all";
        els.poleSearchInputTop.value = S.getState().ui.search || "";
        els.warningFilterSelectTop.value = S.getState().ui.filter || "all";
        const markup = poleIds.map(id => fiberPoleIds ? renderFiberPoleListItem(id) : renderPoleListItem(id)).join("") || `<div class="detail-placeholder">No poles match that filter.</div>`;
        [els.polesList, els.polesListTop].forEach(list => {
          list.innerHTML = markup;
          list.querySelectorAll("[data-pole-select]").forEach(btn => {
            btn.addEventListener("click", () => selectPole(btn.dataset.poleSelect));
          });
        });
      }

      function renderMRText(poleId) {
        const item = S.getState().mr.find(mr => mr.poleId === poleId);
        if (!item) return `<p class="muted">No Make Ready generated yet.</p>`;
        return `<pre class="mr-output">${escapeHtml(item.text)}</pre>`;
      }

      function formatExistingViolationsText(violations) {
        return violations.map(item => {
          const scope = item.scope === "pole" ? "ON POLE" : "MIDSPAN";
          const message = String(item.message || "")
            .trim()
            .replace(/^on[- ]pole\s+violation:\s*/i, "")
            .replace(/^midspan\s+violation:\s*/i, "")
            .replace(/;\s*separation\s+.*$/i, "")
            .replace(/;\s*environment\s+clearance\s+.*$/i, "")
            .toUpperCase();
          return `${scope} VIOLATION: ${message}`;
        }).join("\n");
      }

      function renderMidamPreMoveViolations(poleId) {
        const settings = S.getState().settings || {};
        const isMidAm = String(settings.projectProfile || "").toUpperCase() === "METRONET"
          && String(settings.proposedOwner || "MidAm").toUpperCase() === "MIDAM";
        if (!isMidAm) return "";
        const violations = global.Calculations?.getMidamPreMoveViolations?.(poleId) || [];
        if (!violations.length) return "";
        const text = formatExistingViolationsText(violations);
        return `<section class="subsection wide midam-violations-section" id="existing-violations-${escapeHtml(poleId)}">
          <div class="subsection-title-row">
            <h4>Existing Violations</h4>
            <button class="mini-btn" type="button" data-copy-existing-violations data-pole="${escapeHtml(poleId)}">Copy</button>
          </div>
          <pre class="existing-violations-output">${escapeHtml(text)}</pre>
        </section>`;
      }

      const {
        renderPoleActions
      } = global.PoleActionRenderer.create({
        escapeHtml, poleResolutionOf, S
      });

      function renderPoleEditableHeader(poleId) {
        const { pole } = poleSummary(poleId);
        const hasProposed = poleHasProposed(poleId);
        const flagging = poleFlaggingSummary(poleId);
        const hasMR = (S.getState().mr || []).some(item => item?.poleId === poleId && String(item.text || "").trim());
        const hasExistingViolations = Boolean(global.Calculations?.getMidamPreMoveViolations?.(poleId)?.length);
        return `<div class="pole-workspace-header">
          <div class="pole-heading-block">
            <div class="pole-heading-row">
              <h3 class="inline-pole-id" id="pole-${escapeHtml(poleId)}" data-inline-pole-edit data-pole="${escapeHtml(poleId)}" title="Double-click to edit pole ID">${escapeHtml(poleId)}</h3>
              <div class="pole-header-actions">
                <button class="mini-btn pole-header-icon-btn" type="button" data-hide-pole data-pole="${escapeHtml(poleId)}" title="Hide this pole from the workspace" aria-label="Hide ${escapeHtml(poleId)}"><svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M3 3l18 18M10.6 10.6a2 2 0 002.8 2.8M9.9 5.2A10.8 10.8 0 0112 5c5.5 0 9 7 9 7a15 15 0 01-3.1 3.9M6.2 6.2C3.9 7.8 3 12 3 12s3.5 7 9 7a10.8 10.8 0 004.1-.8" /></svg></button>
                <button class="mini-btn pole-header-icon-btn pole-header-match-btn" type="button" data-match-pole data-pole="${escapeHtml(poleId)}" title="Match or review cables" aria-label="Match cables for ${escapeHtml(poleId)}"><svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M10 13a5 5 0 007.07 0l3-3a5 5 0 00-7.07-7.07l-1.72 1.72M14 11a5 5 0 00-7.07 0l-3 3A5 5 0 0011 21.07l1.72-1.72" /></svg></button>
                <button class="mini-btn danger-action pole-header-icon-btn" type="button" data-delete-pole data-pole="${escapeHtml(poleId)}" title="Delete this pole and its connected data" aria-label="Delete ${escapeHtml(poleId)}"><svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M4 7h16M9 7V4h6v3m-9 0l1 13h10l1-13M10 11v5m4-5v5" /></svg></button>
              </div>
            </div>
            <div class="pole-meta">
              ${pole.isGenerated ? `<span class="badge warning">Editable generated other pole</span>` : ""}
              ${flagging.resolution ? `<span class="badge ${flagging.resolution.toLowerCase()}">${flagging.resolution}</span>` : ""}
              ${!flagging.resolution && flagging.calculationIssueCount ? `<span class="badge danger">Flagging ${flagging.calculationIssueCount}</span>` : ""}
              ${flagging.heightCritical ? `<span class="badge danger" title="Critical pole height issue">&#9888; Height Critical</span>` : ""}
              ${hasExistingViolations ? `<span class="badge ev" title="Existing violations">EV</span>` : ""}
              ${hasMR ? `<span class="badge warning" title="Make Ready exists for this pole">MR</span>` : ""}
              ${hasProposed ? `<span class="badge changed">Proposed</span>` : ""}
            </div>
          </div>
          <div class="pole-kpis two-up">
            <label>Low Power on Pole<input class="input height-input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="lowPower" value="${escapeHtml(pole.lowPower || "")}"></label>
            <label>Max Height on Pole<input class="input height-input muted-input" value="${escapeHtml(pole.maxCommHeight || "")}" readonly></label>
          </div>
        </div>`;
      }

      function renderSpanProposedTable(poleId) {
        const spans = proposedSpansForPole(poleId);
        const pole = S.getPole(poleId);
        const settings = S.getState().settings || {};
        const isSimplifiedMetronetProposed = String(settings.projectProfile || "").toUpperCase() === "METRONET"
          && (String(settings.metronetWI || "").toUpperCase() === "CSU"
            || String(settings.metronetWI || "").toUpperCase() === "MIDAM"
            || String(settings.metronetWI || "").toUpperCase() === "COMED"
            || String(settings.proposedOwner || "").toUpperCase() === "MNT");
        const isOverlashSpan = span => {
          const side = S.getSpanSide(span.spanId, poleId) || { spanId: span.spanId, poleId };
          return global.Calculations.isOverlashSide?.(side) === true;
        };
        // End Drop, Next Pole Proposed and Adjusted Final MS only describe New
        // attachments. Overlash uses MS Proposed as is.
        const hasNewSpan = !spans.length || spans.some(span => !isOverlashSpan(span));
        const showEndDrop = !isSimplifiedMetronetProposed && hasNewSpan;
        const showNextPoleProposed = !isSimplifiedMetronetProposed && hasNewSpan;
        const showOcalcMS = !isSimplifiedMetronetProposed;
        const showAdjustedFinalMS = hasNewSpan;
        const compactBackspanTable = spans.length > 0
          && !pole?.standaloneProposedHOA
          && spans.every(span => isBackspan(span.sourceSpanId ? S.getSpan(span.sourceSpanId) || span : span));
        const showStandalone = !spans.length || Boolean(pole?.standaloneProposedHOA);
        const standaloneFlagging = global.Calculations.evaluateSpanSideFlagging({
          spanId: "",
          poleId,
          proposedHOA: pole?.standaloneProposedHOA || ""
        });
        return `<div class="table-wrap"><table class="span-proposed-table wide-table${compactBackspanTable ? " backspan-proposed-only-table" : ""}">
          <thead><tr>
            <th>Span</th>${settings.attachmentType && settings.attachmentType !== "NEW" ? "<th>Attachment Type</th>" : ""}<th>Proposed</th>${compactBackspanTable ? "" : `${showEndDrop ? "<th>End Drop</th>" : ""}${showNextPoleProposed ? "<th>Next Pole Proposed</th>" : ""}<th>Slack</th>${showOcalcMS ? "<th>O-CALC MS</th>" : ""}<th>MS Proposed</th><th>Max Height at MS</th>${showAdjustedFinalMS ? "<th>Adjusted Final MS</th>" : ""}<th>Flagging</th><th>Environment</th><th>Environment Clearance</th>`}<th>Actions</th>
          </tr></thead>
          <tbody>${spans.map(span => {
            const side = S.getSpanSide(span.spanId, poleId) || S.upsertSpanSide({ spanId: span.spanId, poleId });
            const physicalSpan = span.sourceSpanId ? S.getSpan(span.sourceSpanId) || span : span;
            const spanUG = physicalSpan.ugActive === true;
            const spanUGReason = physicalSpan.ugReason || "CLEARANCE VIOLATION";
            const aboveMax = side.proposedHOA && H.compareHeights(side.proposedHOA, side.maxCommHeight || pole?.maxCommHeight) === 1;
            const midspanIssue = side.clearanceMSStatus === "PENDING" || side.clearanceMSStatus === "PROBLEM";
            const boltIssue = global.Calculations.evaluateProposedPoleClearance(side);
            const proposedFlaggingIssue = side.proposedFlaggingStatus === "PROBLEM";
            const rowClasses = [
              spanRowClasses(poleId, physicalSpan.spanId),
              side.proposedHOA || side.isSlack || side.ocalcMS || side.msProposed || side.finalMidspan || side.proposedMidspan || side.endDrop || spanUG ? "changed-row" : "",
              aboveMax || midspanIssue || !boltIssue.ok || proposedFlaggingIssue ? "warning-row" : ""
            ].filter(Boolean).join(" ");
            const attachment = global.Calculations.resolveAttachment?.(side) || { type: "NEW" };
            const showAttachment = settings.attachmentType && settings.attachmentType !== "NEW";
            const isOverlash = global.Calculations.isOverlashSide?.(side, attachment) === true;
            return `<tr class="${rowClasses}">
              <td class="span-cell">
                <strong class="span-main-line">${spanChip(poleId, physicalSpan.spanId)}${poleLink(span.fromPole)} → ${poleLink(span.toPole)}</strong>
                ${spanLengthDisplay(physicalSpan) ? `<span class="span-distance-line">${escapeHtml(spanLengthDisplay(physicalSpan))}</span>` : ""}
              </td>
              ${showAttachment ? `<td><select class="input" data-scope="spanSide" data-pole="${escapeHtml(poleId)}" data-span="${escapeHtml(span.spanId)}" data-field="attachmentTypeOverride" aria-label="Attachment Type"><option value="">Auto · ${attachment.type}</option><option value="NEW" ${side.attachmentTypeOverride === "NEW" ? "selected" : ""}>New</option><option value="OVERLASH" ${side.attachmentTypeOverride === "OVERLASH" ? "selected" : ""}>Overlash</option></select>
                ${attachment.candidates?.length ? `<select class="input" aria-label="Match Overlash cable" data-scope="spanSide" data-pole="${escapeHtml(poleId)}" data-span="${escapeHtml(span.spanId)}" data-field="attachmentWireKey"><option value="">Select cable</option>${attachment.candidates.map(c => `<option value="${escapeHtml(c.key)}" ${side.attachmentWireKey === c.key ? "selected" : ""}>${escapeHtml(c.owner)} · ${escapeHtml(c.hoa)}</option>`).join("")}</select>` : ""}</td>` : ""}
              <td><input class="input height-input" ${attachment.type === "OVERLASH" ? "readonly" : ""} data-scope="spanSide" data-pole="${escapeHtml(poleId)}" data-span="${escapeHtml(span.spanId)}" data-field="proposedHOA" value="${escapeHtml(side.proposedHOA || "")}"></td>
              ${compactBackspanTable ? "" : `${showEndDrop ? `<td><span class="calculated-value">${isOverlash ? "" : escapeHtml(side.endDrop || "")}</span></td>` : ""}
              ${showNextPoleProposed ? `<td>${isOverlash ? "" : `<input class="input height-input" data-scope="spanSide" data-pole="${escapeHtml(poleId)}" data-span="${escapeHtml(span.spanId)}" data-field="proposedHOAChange" value="${escapeHtml(side.proposedHOAChange || "")}">`}</td>` : ""}
              <td><input type="checkbox" data-scope="spanSide" data-pole="${escapeHtml(poleId)}" data-span="${escapeHtml(span.spanId)}" data-field="isSlack" ${side.isSlack ? "checked" : ""} aria-label="Proposed span is slack" title="Mark this Proposed span as Slack"></td>
              ${showOcalcMS ? `<td><input class="input decimal-height-input" data-scope="spanSide" data-pole="${escapeHtml(poleId)}" data-span="${escapeHtml(span.spanId)}" data-field="ocalcMS" value="${escapeHtml(displayDecimalFeetInput(side.ocalcMS, side.proposedMidspan))}"></td>` : ""}
              <td><span class="calculated-value">${escapeHtml(side.msProposed || "")}</span></td>
              <td>${escapeHtml(physicalSpan.midspanMaxCommHeight || "")}</td>
              ${showAdjustedFinalMS ? `<td>${isOverlash ? "" : `<span class="calculated-value midspan-highlight-display ${spanColorClass(poleId, physicalSpan.spanId)}">${escapeHtml(side.finalMidspan || "")}</span>`}</td>` : ""}
              <td>${renderCombinedSpanFlagging(side)}</td>
              <td><select class="input environment-input" data-scope="span" data-span="${escapeHtml(physicalSpan.spanId)}" data-field="environment">${renderEnvironmentOptions(physicalSpan.environment)}</select></td>
              <td><input class="input" data-scope="span" data-span="${escapeHtml(physicalSpan.spanId)}" data-field="environmentClearance" value="${escapeHtml(physicalSpan.environmentClearance || "")}"></td>`}
              <td><button class="icon-action danger-action" type="button" data-delete-proposed-span data-pole="${escapeHtml(poleId)}" data-span="${escapeHtml(span.spanId)}" title="Delete proposed span" aria-label="Delete proposed span">&#10005;</button></td>
            </tr>`;
          }).join("")}${showStandalone ? `<tr class="standalone-proposed-row ${pole?.standaloneProposedHOA ? "changed-row" : ""} ${standaloneFlagging.status === "PROBLEM" ? "warning-row" : ""}">
              <td class="span-cell"></td>
              <td><input class="input height-input" data-scope="pole" data-pole="${escapeHtml(poleId)}" data-field="standaloneProposedHOA" value="${escapeHtml(pole?.standaloneProposedHOA || "")}" aria-label="Proposed attachment on terminal pole"></td>
              ${compactBackspanTable ? "" : `${showEndDrop ? "<td></td>" : ""}${showNextPoleProposed ? "<td></td>" : ""}${showOcalcMS ? "<td></td>" : ""}<td></td><td></td><td></td>${showAdjustedFinalMS ? "<td></td>" : ""}`}
              <td>${standaloneFlagging.status === "PROBLEM"
                ? `<div class="flagging-cell"><span class="badge danger">Clearance Issue</span><div class="flagging-message">${escapeHtml(standaloneFlagging.message || "")}</div></div>`
                : (pole?.standaloneProposedHOA ? `<span class="badge changed">OK</span>` : "")}</td>
               ${compactBackspanTable ? "" : "<td></td><td></td><td></td>"}
            </tr>` : ""}</tbody>
        </table></div>`;
      }

      function renderManualProposedSpanStarter(poleId, optionsConfig = {}) {
        const targets = Object.keys(S.getState().poles || {})
          .filter(id => id !== poleId)
          .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
          .map(id => ({ id, alreadyProposed: S.hasProposedSpanForPolePair(poleId, id) }));
        if (!targets.length) return `<p class="muted">No other pole is available for a proposed span.</p>`;
        const options = targets.map(({ id, alreadyProposed }) =>
          `<option value="${escapeHtml(id)}" ${alreadyProposed ? "disabled" : ""}>${escapeHtml(id)}${alreadyProposed ? " (Proposed already added)" : ""}</option>`
        ).join("");
        const hasAvailableTarget = targets.some(target => !target.alreadyProposed);
        if (!hasAvailableTarget) return `<p class="muted">A Proposed Span already exists from this pole to every other pole.</p>`;
        return `<div class="manual-proposed-starter ${optionsConfig.compact ? "compact-starter" : ""}">
          ${optionsConfig.compact ? "" : `<span class="muted">No spans with midspan are available to propose from this pole.</span>`}
          <label>
            <span>Propose to</span>
            <select class="input" data-manual-proposed-target="${escapeHtml(poleId)}">
              <option value="">Select pole</option>
              ${options}
            </select>
          </label>
          <button class="mini-btn" type="button" data-add-proposed-span data-pole="${escapeHtml(poleId)}">Add Proposed Span</button>
        </div>`;
      }

      function renderCommMovementTable(poleId) {
        const groups = groupedCommsForPole(poleId);
        if (!groups.length) return `<p class="muted">No comms imported from Span.Wire for this pole.</p>`;
        const settings = S.getState().settings || {};
        const isCsuMetronet = String(settings.projectProfile || "").toUpperCase() === "METRONET"
          && (String(settings.metronetWI || "").toUpperCase() === "CSU"
            || String(settings.proposedOwner || "").toUpperCase() === "MNT");
        const showServiceDrop = settings.showServiceDrop !== false;
        const showTransferToNewPole = !isCsuMetronet;
        const showResagServiceDrop = settings.showResagServiceDrop !== false;
        const showPof = String(settings.projectProfile || "INTEC").toUpperCase() === "INTEC";
        const pairingWarnings = global.Calculations.getCommPairingWarnings(poleId);
        const pairingWarningMarkup = pairingWarnings.map((warning, index) =>
          "<div class=\"comm-pairing-warning\" role=\"alert\">"
          + "<div><strong>Midspan cable match required</strong><span>"
          + escapeHtml(warning.poleId) + " ↔ " + escapeHtml(warning.otherPoleId) + " · "
          + escapeHtml(warning.cableLabel || warning.owner)
          + "</span></div><button class=\"mini-btn\" type=\"button\" data-match-comms data-pole=\""
          + escapeHtml(poleId) + "\" data-match-index=\"" + index + "\">Match Cables</button></div>"
        ).join("");
        return `<div class="table-wrap"><table class="comm-movement-table">
          <thead><tr>
            <th>Owner/Comm</th><th>Existing HOA</th><th>HOA Change</th><th>Other Pole HOA</th><th>Span</th><th>Max Height at MS</th><th>Midspan</th><th>Flagging</th>${showServiceDrop ? "<th>Service Drop</th>" : ""}${showResagServiceDrop ? "<th>Re-sag Service Drop</th>" : ""}${showTransferToNewPole ? "<th>Transfer to New Pole</th>" : ""}<th>DG</th><th>Other HOA</th>${showPof ? "<th>POF</th>" : ""}<th>Actions</th>
          </tr></thead>
          <tbody>${groups.map(group => {
            const pole = S.getPole(poleId);
            const effective = group.rows.map(row => row.otherHOA || row.existingHOAChange || row.existingHOA).filter(Boolean).sort((a, b) => (H.parseHeight(b) || -Infinity) - (H.parseHeight(a) || -Infinity))[0] || group.existingHOA;
            const aboveMax = effective && H.compareHeights(effective, pole?.maxCommHeight) === 1;
            const changed = Boolean(group.existingHOAChange || group.rows.some(row => (
              row.otherHOA || row.mr || row.transferToNewPole || row.resagServiceDrop
            )));
            const flaggingIssue = group.rows.some(row => row.flaggingStatus === "PROBLEM");
            const flaggingMissing = group.rows.some(row => row.flaggingStatus === "MISSING" || row.flaggingStatus === "MISSING_POWER");
            const rowClasses = [
              changed ? "changed-row" : "",
              aboveMax || flaggingIssue || flaggingMissing ? "warning-row" : ""
            ].filter(Boolean).join(" ");
            return `<tr class="${rowClasses}">
              <td class="inline-edit-cell" data-inline-comm-edit="owner" data-pole="${escapeHtml(poleId)}" data-group-key="${escapeHtml(group.key)}" title="Double-click to edit owner/comm"><span class="badge owner">${escapeHtml(group.owner)}</span>${group.isPof ? ` <span class="badge pof">POF</span>` : ""}</td>
              <td class="inline-edit-cell" data-inline-comm-edit="existingHOA" data-pole="${escapeHtml(poleId)}" data-group-key="${escapeHtml(group.key)}" title="Double-click to edit existing HOA">${escapeHtml(group.existingHOA || "")}</td>
              <td>${renderCommHoaChangeValues(group, poleId)}</td>
              <td>${renderCommRemoteValues(group)}</td>
              <td>${renderCommSpanRefs(group, poleId)}</td>
              <td>${renderCommMaxHeightAtMSValues(group, poleId)}</td>
              <td>${renderCommMidspanValues(group, poleId)}</td>
              <td>${renderCommFlagging(group)}</td>
              ${showServiceDrop ? `<td>${renderCommServiceDropValues(group, poleId)}</td>` : ""}
              ${showResagServiceDrop ? `<td>${renderCommResagValues(group, poleId)}</td>` : ""}
              ${showTransferToNewPole ? `<td>${renderCommTransferValues(group, poleId)}</td>` : ""}
              <td>${renderCommDownGuyValues(group, poleId)}</td>
              <td>${renderCommOtherHoaValues(group, poleId)}</td>
              ${showPof ? `<td>${group.pofEligible ? `<label class="equipment-action-control" title="Activar POF manualmente después de Re-sag"><input type="checkbox" data-scope="commGroup" data-pole="${escapeHtml(poleId)}" data-group-key="${escapeHtml(group.key)}" data-field="pofActive" ${group.pofActive ? "checked" : ""}><span>POF</span></label>` : `<span class="muted">&mdash;</span>`}</td>` : ""}
              <td><div class="row-actions">
                <button class="icon-action" type="button" data-copy-comm data-pole="${escapeHtml(poleId)}" data-group-key="${escapeHtml(group.key)}" title="Copy comm to a new height" aria-label="Copy comm to a new height">
                  <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false"><rect x="8" y="8" width="12" height="12" rx="2"/><path d="M16 8V5a2 2 0 0 0-2-2H5a2 2 0 0 0-2 2v9a2 2 0 0 0 2 2h3"/></svg>
                </button>
                <button class="icon-action" type="button" data-edit-comm-spans data-pole="${escapeHtml(poleId)}" data-group-key="${escapeHtml(group.key)}" title="Edit comm spans" aria-label="Edit comm spans">&#8644;</button>
                <button class="icon-action danger-action" type="button" data-delete-comm data-pole="${escapeHtml(poleId)}" data-group-key="${escapeHtml(group.key)}" title="Delete full comm" aria-label="Delete full comm">&#10005;</button>
              </div></td>
            </tr>`;
          }).join("")}</tbody>
        </table></div>${pairingWarningMarkup}`;
      }

      function renderPoleWorkspace(poleId) {
        const run = () => {
          const pole = S.getPole(poleId);
          const hasCommMovements = S.getSpanCommsForPole(poleId).some(row => Boolean(row.existingHOAChange || row.otherHOA));
          const commMovementsActive = hasCommMovements && pole?.commMovementsActive !== false;
          const resolution = poleResolutionOf(pole);
          return `<article class="pole-workspace-card ${resolution === "UG" ? "ug-active" : ""} ${resolution === "PCO" ? "pco-active" : ""}" data-pole-card="${escapeHtml(poleId)}">
          ${renderPoleEditableHeader(poleId)}
          <div class="workspace-grid">
            <section class="subsection wide" id="spans-${escapeHtml(poleId)}">
              <div class="subsection-title-row">
                <h4>Proposed by Span</h4>
                ${renderManualProposedSpanStarter(poleId, { compact: true })}
              </div>
              ${renderSpanProposedTable(poleId)}
            </section>
            <section class="subsection wide" id="comms-${escapeHtml(poleId)}">
              <div class="subsection-title-row">
                <h4>Existing Comm Movements</h4>
                <div class="pole-action-buttons">
                  <button class="mini-btn ${commMovementsActive ? "active-action" : ""}" type="button" data-toggle-comm-movements data-pole="${escapeHtml(poleId)}" ${hasCommMovements ? "" : "disabled"} title="${hasCommMovements ? (commMovementsActive ? "Ignore comm HOA changes in calculations" : "Use comm HOA changes in calculations") : "Enter a comm HOA Change first"}">Comm Moves ${commMovementsActive ? "ON" : "OFF"}</button>
                  <button class="mini-btn" type="button" data-add-comm data-pole="${escapeHtml(poleId)}">Add Comm</button>
                  <button class="mini-btn danger-action" type="button" data-clear-comm-movements data-pole="${escapeHtml(poleId)}" ${hasCommMovements ? "" : "disabled"} title="Clear all comm movement heights">Clear Moves</button>
                </div>
              </div>
              <p class="muted">Move each existing comm to a new height. When the other pole on the same span changes, the calculated Midspan updates.</p>
              ${renderCommMovementTable(poleId)}
            </section>
            <details class="subsection wide power-section">
              <summary class="subsection-collapse-summary">
                <h4>Imported Power / Clearance</h4>
                ${renderCollapseEyeIcon()}
              </summary>
              ${renderPowerTable(poleId)}
            </details>
            <details class="subsection wide equipment-section" open>
              <summary class="subsection-collapse-summary">
                <h4>Equipment</h4>
                ${renderCollapseEyeIcon()}
              </summary>
              ${renderEquipmentTable(poleId)}
            </details>
            ${renderAnchorSection(poleId)}
            <section class="subsection make-ready-section" id="warnings-${escapeHtml(poleId)}">
              <div class="subsection-title-row">
                <h4>Make Ready</h4>
                <button class="mini-btn" type="button" data-copy-mr data-pole="${escapeHtml(poleId)}">Copy</button>
              </div>
              ${renderMRText(poleId)}
            </section>
            <section class="subsection pole-actions-section">
              <h4>Pole Actions</h4>
              ${renderPoleActions(poleId)}
            </section>
            ${renderMidamPreMoveViolations(poleId)}
          </div>
          </article>`;
        };
        const performance = global.PoleCalcPerformance;
        if (!performance) return run();
        return performance.measure("ui.renderPoleWorkspace", run, { poleId });
      }

      function cardMarkup(id) {
        try {
          return renderPoleWorkspace(id);
        } catch (error) {
          console.error(`Error rendering pole ${id}`, error);
          return `<article class="pole-workspace-card warning-row" data-pole-card="${escapeHtml(id)}">
          <div class="pole-workspace-header">
            <div>
              <h3>${escapeHtml(id)}</h3>
              <span class="badge danger">Data Error</span>
            </div>
          </div>
          <p class="muted">This pole was imported, but it has incomplete or unexpected data. Review the Excel file or import again.</p>
          </article>`;
        }
      }

      function mountPole(placeholder) {
        const template = document.createElement("template");
        template.innerHTML = cardMarkup(placeholder.dataset.pendingPole).trim();
        const card = template.content.firstElementChild;
        placeholder.replaceWith(card);
        wireEditableEvents(card);
        bindScrollLinks(card);
        bindLocalActions(card);
      }
      context.mountPole = mountPole;

      function renderAllPolesWorkspace(preserveCards = false) {
        let rendered = 0;
        const run = () => {
          const previous = new Map();
          if (preserveCards) {
            els.polesOverview.querySelectorAll("[data-pole-card]").forEach(card => {
              previous.set(card.dataset.poleCard, global.PoleViewport.captureCard(card));
            });
          }
          const poleIds = filteredPoles({ includeHidden: false });
          const hiddenCount = (S.getState().ui.hiddenPoleIds || []).filter(id => S.getPole(id)).length;
          const lazy = poleIds.length > 15 && global.IntersectionObserver && global.PoleCalculatorUI?.watchPoles;
          els.polesOverview.innerHTML = poleIds.map((id, index) => {
            if (lazy && index >= 4 && !previous.has(id) && id !== S.getState().selectedPoleId) {
              return `<article class="pole-workspace-card" data-pending-pole="${escapeHtml(id)}">${escapeHtml(id)}</article>`;
            }
            rendered++;
            return cardMarkup(id);
          }).join("") || `<div class="detail-placeholder">${hiddenCount
            ? `${hiddenCount} pole${hiddenCount === 1 ? " is" : "s are"} hidden. Select a Hidden pole in the index to show it again.`
            : "No poles to show."}</div>`;
          if (previous.size) {
            els.polesOverview.querySelectorAll("[data-pole-card]").forEach(card => previous.get(card.dataset.poleCard)?.(card));
          }
          wireEditableEvents(els.polesOverview);
          bindScrollLinks(els.polesOverview);
          bindLocalActions(els.polesOverview);
          global.PoleCalculatorUI?.watchPoles?.(els.polesOverview, mountPole);
          return { polesRendered: rendered };
        };
        const performance = global.PoleCalcPerformance;
        if (!performance) return run();
        return performance.measure("ui.renderAllPolesWorkspace", run, () => ({
          poles: rendered
        }));
      }

      return { spanLabel, shortSpanLabel, spanLengthDisplay, poleLink, displayMidspan, displayDecimalFeetInput, connectedSpansSorted, spanColorClass, spanRowClasses, spanChip, spanColorDot, commOwnerLabel, normalizedHeightLabel, commGroupKey, spanHasRealMidspan, isSpanEligibleForProposed, proposedSpansForPole, groupedCommsForPole, commMidspanEntries, renderCommSpanRefs, renderCommServiceDropValues, renderCommDownGuyValues, renderCommTransferValues, renderCommResagValues, renderCommMidspanValues, renderCommMaxHeightAtMSValues, renderCommRemoteValues, renderCommFlagging, poleIdsForSpan, affectedPoleIdsForElement, bindScrollLinks, replacePoleCard, renderAffectedPoles, noteList, commMidspanNote, poleClearanceNote, spanSideClearanceNote, renderMidspanClearanceStatus, renderCombinedSpanFlagging, renderCommHoaChangeValues, renderCommOtherHoaValues, renderClearanceStatus, renderClearanceSettings, updateAutoCalculateButtonState, updateFollowProposedButtonState, renderPoleClassResults, poleClassSeverity, ...excelReviewRenderer, hasCriticalPoleHeightIssue, renderPoleClassTabWarning, poleClassRowClass, renderPoleClassStatus, renderAnsiReferenceTable, renderActiveView, renderEnvironmentOptions, poleSummary, isSelfSupportingComm, poleHasProposed, poleFlaggingSummary, renderSummary, filteredPoles, renderPoleListItem, renderPoleLists, renderMRText, formatExistingViolationsText, renderMidamPreMoveViolations, renderPoleActions, renderPoleEditableHeader, renderSpanProposedTable, renderManualProposedSpanStarter, renderCommMovementTable, renderPowerTable, renderEquipmentTable, renderAnchorSection, renderPoleWorkspace, renderAllPolesWorkspace };
    }
  };
})(window);
