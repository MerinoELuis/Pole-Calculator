(function (global) {
  "use strict";

  function create({
    S, H, poleResolutionOf, ownerDisplayOf, ownerImportedOf, text, normalizedText,
    normalizedOwner, check, add, rows, headers, pick, isIntecProject, rowsForPole
  }) {
    function calculatorWorkForPole(poleId) {
      const state = S().getState();
      const pole = state.poles[poleId];
      const commWork = S().getSpanCommsForPole(poleId).some(row => text(row.existingHOAChange || row.otherHOA));
      const proposedWork = S().getSpanSidesForPole(poleId).some(side => [
        side.proposedHOA, side.proposedHOAChange, side.ocalcMS, side.proposedMidspan,
        side.msProposed, side.finalMidspan, side.endDrop
      ].some(value => text(value)));
      const standalone = text(pole?.standaloneProposedHOA);
      // Legacy or imported state can retain generated instructions without every
      // originating edit field. A non-empty generated MR is still final work.
      const generatedMR = text((state.mr || []).find(item => normalizedText(item.poleId) === normalizedText(poleId))?.text);
      return Boolean(commWork || proposedWork || standalone || poleResolutionOf(pole) === "UG" || generatedMR);
    }

    function makeReadyRowHasFinalData(row) {
      return [
        pick(row, ["Attachment Size"], { contains: true }),
        pick(row, ["Attachment Type"], { contains: true }),
        pick(row, ["Attachment Height.display", "Attachment Height Display"], { contains: true }),
        pick(row, ["Proposed Mid Span.display", "Proposed Midspan.display", "Proposed Mid Span Display"], { contains: true }),
        pick(row, ["Make Ready Notes", "MR Notes", "Notes"], { contains: true }),
        pick(row, ["Comm Transfers"], { contains: true })
      ].some(value => text(value));
    }

    function commTransferRowHasFinalData(row) {
      return [
        pick(row, ["Owner"]),
        pick(row, ["Height.display", "Height Display", "Height"], { contains: true })
      ].some(value => text(value));
    }

    // Final review is a workbook stage, not a per-pole inference. A raw HOA
    // workbook can produce derived Calculator MR, but that must not make an
    // absent Make Ready deliverable look like a final-review error.
    function workbookHasFinalReviewData() {
      return rows("makeReady").some(makeReadyRowHasFinalData)
        || rows("commTransfers").some(commTransferRowHasFinalData);
    }

    function excelFinalRowsForPole(poleId) {
      return rowsForPole("makeReady", poleId).filter(makeReadyRowHasFinalData);
    }

    function excelTransferRowsForPole(poleId) {
      return rowsForPole("commTransfers", poleId).filter(commTransferRowHasFinalData);
    }

    function excelHasFinalForPole(poleId) {
      return excelFinalRowsForPole(poleId).length > 0 || excelTransferRowsForPole(poleId).length > 0;
    }

    function poleById(poleId) {
      const wanted = normalizedText(poleId);
      if (S().getState().poles?.[poleId]) return S().getState().poles[poleId];
      return Object.values(S().getState().poles || {}).find(pole => normalizedText(pole.poleId) === wanted) || null;
    }

    function finalMidspan(side, overlash) {
      if (overlash) {
        return side.finalMidspan || side.msProposed || global.Calculations.overlashMidspanForReview(side);
      }
      return side.finalMidspan || side.msProposed || side.proposedMidspan || side.ocalcMS || "";
    }

    function heightValue(row, displayNames, fallbackNames) {
      const display = pick(row, displayNames, { contains: true });
      return text(display) ? display : pick(row, fallbackNames || [], { contains: true });
    }

    function heightMatches(a, b) {
      const left = H().parseHeight(a);
      const right = H().parseHeight(b);
      return left !== null && right !== null && left === right;
    }

    function attachmentDirection(value) {
      const validDirections = new Set(["N", "NE", "E", "SE", "S", "SW", "W", "NW"]);
      return Array.from(new Set(
        Array.from(text(value).matchAll(/\(([^)]+)\)/g))
          .flatMap(match => match[1].toUpperCase().split(/[\s/,;]+/))
          .filter(direction => validDirections.has(direction))
      ));
    }

    function selectMakeReadyRow(expected, candidates, used) {
      const expectedHeight = H().parseHeight(expected.proposedHOA);
      return candidates
        .map((row, index) => ({ row, index }))
        .filter(item => !used.has(item.index))
        .map(item => {
          const rawSpanId = text(pick(item.row, ["Span Id", "Span ID", "spanId"], { contains: false }));
          const rawConnection = text(pick(item.row, ["Linked Collection.Title", "Other Pole", "To Pole"], { contains: false }));
          const directions = attachmentDirection(pick(item.row, ["Attachment Size"], { contains: true }));
          const actualHeight = H().parseHeight(heightValue(item.row, ["Attachment Height.display", "Attachment Height Display"], ["Attachment Height"]));
          let score = 0;
          const routes = isIntecProject() ? expected.alternatives : [expected];
          if (rawSpanId && routes.some(route => route.spanId === rawSpanId)) score += 200;
          if (rawConnection && routes.some(route => route.otherPole &&
            S().canonicalPoleIdentity(rawConnection) === S().canonicalPoleIdentity(route.otherPole))) score += 70;
          if (routes.some(route => route.direction && directions.includes(route.direction.toUpperCase()))) score += 40;
          if (expectedHeight !== null && actualHeight !== null) score -= Math.abs(expectedHeight - actualHeight) / 100;
          return { ...item, score };
        })
        .sort((a, b) => b.score - a.score)[0] || null;
    }

    function proposedExpectations(poleId) {
      const items = S().getSpanSidesForPole(poleId)
        .filter(side => text(side.proposedHOA))
        .map(side => {
          const span = S().getSpan(side.spanId);
          const overlash = isIntecProject() && global.Calculations?.isOverlashSide?.(side);
          return {
            spanId: side.spanId,
            otherPole: span ? S().getOtherPoleId(span, poleId) : "",
            direction: span?.fromPole === poleId ? span.direction : oppositeDirection(span?.direction),
            proposedHOA: side.proposedHOA,
            proposedMidspan: finalMidspan(side, overlash),
            overlash,
            isManualProposed: Boolean(side.isManualProposed),
            isAdditionalProposed: Boolean(side.isAdditionalProposed)
          };
        });
      const standalone = poleById(poleId)?.standaloneProposedHOA;
      if (text(standalone)) items.push({ spanId: "", otherPole: "", direction: "", proposedHOA: standalone, proposedMidspan: "" });

      // Make Ready stores the physical proposed attachment at a pole. A pole
      // can have several state-side references to that same attachment (for
      // example the imported span plus manually added destination spans), so
      // matching every reference to a separate Excel row incorrectly reports
      // duplicate MISSING_PROPOSED_ATTACHMENT errors. Keep distinct proposed
      // heights, but consolidate equivalent heights and prefer the primary
      // imported side over manual/additional references.
      const unique = new Map();
      items.forEach(item => {
        const parsed = H().parseHeight(item.proposedHOA);
        const key = parsed === null ? `text:${normalizedText(item.proposedHOA)}` : `height:${parsed}`;
        const rank = Number(Boolean(item.isManualProposed)) + Number(Boolean(item.isAdditionalProposed));
        const previous = unique.get(key);
        if (!previous) {
          unique.set(key, { item, rank, alternatives: [item] });
        } else {
          previous.alternatives.push(item);
          if (rank < previous.rank) Object.assign(previous, { item, rank });
        }
      });
      return Array.from(unique.values()).map(({ item, alternatives }) => ({ ...item, alternatives }));
    }

    function addIntecEquipmentChecks(result, poleId) {
      if (!isIntecProject()) return;
      rowsForPole("equipment", poleId).forEach((row, index) => {
        const type = text(pick(row, ["Type"]));
        if (!/riser/i.test(type)) return;
        const riserType = text(pick(row, ["Riser Type", "Riser Type.display"], { contains: true }));
        if (riserType) return;
        add(result, {
          phase: "HOA", section: "Equipment", code: "MISSING_RISER_TYPE", status: "ERROR",
          title: "Riser Type", message: `Equipment Riser Type is empty for ${type || `Riser row ${index + 2}`}.`,
          expected: "Non-empty Riser Type", actual: "Empty"
        });
      });
    }

    function oppositeDirection(direction) {
      return { N: "S", NE: "SW", E: "W", SE: "NW", S: "N", SW: "NE", W: "E", NW: "SE" }[text(direction).toUpperCase()] || text(direction);
    }

    function addProposedComparisons(result, poleId, makeReadyRows) {
      const expected = proposedExpectations(poleId);
      // IKE may have one row for several attachments. Match the physical
      // span first, then its HOA, before consuming that row.
      if (isIntecProject() && makeReadyRows.length === 1 && expected.length > 1) {
        const row = makeReadyRows[0];
        const spanId = text(pick(row, ["Span Id", "Span ID", "spanId"], { contains: false }));
        const hoa = H().parseHeight(heightValue(row, ["Attachment Height.display"], ["Attachment Height"]));
        const rank = item => (spanId && item.alternatives.some(route => route.spanId === spanId) ? 2 : 0)
          + Number(hoa !== null && H().parseHeight(item.proposedHOA) === hoa);
        expected.sort((a, b) => rank(b) - rank(a));
      }
      const used = new Set();
      const missing = [];
      expected.forEach(item => {
        const selected = selectMakeReadyRow(item, makeReadyRows, used);
        if (!selected) {
          missing.push(item);
          return;
        }
        used.add(selected.index);
        const excelHOA = heightValue(selected.row, ["Attachment Height.display", "Attachment Height Display"], ["Attachment Height"]);
        if (!text(excelHOA) || !heightMatches(item.proposedHOA, excelHOA)) {
          add(result, {
            phase: "FINAL", section: "Make Ready", code: "PROPOSED_HOA_MISMATCH", status: "ERROR",
            title: "Proposed HOA", message: `Proposed HOA mismatch. Calculator: ${item.proposedHOA}. Excel: ${text(excelHOA) || "empty"}.`,
            expected: item.proposedHOA, actual: text(excelHOA) || "Empty"
          });
        }

        const excelMS = heightValue(selected.row, ["Proposed Mid Span.display", "Proposed Midspan.display", "Proposed Mid Span Display"], ["Proposed Mid Span", "Proposed Midspan"]);
        const spanId = text(pick(selected.row, ["Span Id", "Span ID", "spanId"], { contains: false }));
        if (isIntecProject() && (item.alternatives.length > 1 || item.overlash || (item.spanId && spanId))) {
          const directions = attachmentDirection(pick(selected.row, ["Attachment Size"], { contains: true }));
          const routes = item.alternatives;
          const exact = routes.filter(route => spanId && route.spanId === spanId);
          const linked = text(pick(selected.row, ["Linked Collection.Title", "Other Pole", "To Pole"], { contains: false }));
          const byEndpoint = linked ? routes.filter(route => route.otherPole &&
            S().canonicalPoleIdentity(route.otherPole) === S().canonicalPoleIdentity(linked)) : [];
          const matching = spanId ? exact : linked ? byEndpoint : routes.filter(route =>
            !directions.length || directions.includes(text(route.direction).toUpperCase()));
          const install = text(pick(selected.row, ["Attachment Type"])).toUpperCase();
          // IKE stores one MS per pole. A combined attachment follows the
          // same Fore-first selection as AutoMR, independent of the Excel MS.
          const combined = !spanId && !linked && makeReadyRows.length === 1 && directions.length > 1 && matching.length
            && ["OVERLASH", "NEW"].includes(install);
          if (combined) {
            const ms = global.AutoMRExport?.proposedForPole(S().getState(), poleId, install, {
              review: true, reviewHoa: H().parseHeight(item.proposedHOA),
              reviewSpanIds: new Set(matching.map(route => route.spanId))
            }).midspan;
            item.proposedMidspan = ms == null ? "" : H().formatHeight(ms);
          } else {
            const heights = new Set(matching.map(route => H().parseHeight(route.proposedMidspan)));
            item.proposedMidspan = heights.size === 1 && !heights.has(null) ? matching[0].proposedMidspan : "";
          }
          if (matching.length) {
            // A single direction can identify several physical rows. Only
            // compare their MS when they agree. Never borrow from another side.
            item.direction = matching.find(route => directions.includes(text(route.direction).toUpperCase()))?.direction
              || matching[0].direction;
          } else if (spanId) {
            add(result, {
              phase: "FINAL", section: "Make Ready", code: "UNKNOWN_ATTACHMENT_SPAN", status: "WARNING",
              title: "Attachment span", message: "The supplied Span Id does not match a proposal at this height.",
              expected: routes.map(route => route.spanId).filter(Boolean).join(", "), actual: spanId
            });
          }
        }
        if (text(item.proposedMidspan) && (!text(excelMS) || !heightMatches(item.proposedMidspan, excelMS))) {
          add(result, {
            phase: "FINAL", section: "Make Ready", code: "PROPOSED_MIDSPAN_MISMATCH", status: "ERROR",
            title: "Proposed Midspan", message: `Proposed Midspan mismatch. Calculator: ${item.proposedMidspan}. Excel: ${text(excelMS) || "empty"}.`,
            expected: item.proposedMidspan, actual: text(excelMS) || "Empty"
          });
        } else if (!text(item.proposedMidspan) && text(excelMS)) {
          add(result, {
            phase: "FINAL", section: "Make Ready", code: "UNMATCHED_EXCEL_MIDSPAN", status: "WARNING",
            title: "Proposed Midspan", message: `Excel has Proposed Midspan ${excelMS}, but Calculator has no comparable final midspan.`,
            expected: "No comparable value", actual: excelMS
          });
        }

        const size = text(pick(selected.row, ["Attachment Size"], { contains: true }));
        const directions = attachmentDirection(size);
        if (item.direction && directions.length && !directions.includes(item.direction.toUpperCase())) {
          add(result, {
            phase: "FINAL", section: "Make Ready", code: "ATTACHMENT_DIRECTION_MISMATCH", status: "ERROR",
            title: "Attachment Size", message: `Attachment direction does not include ${item.direction}.`,
            expected: item.direction, actual: directions.join("/")
          });
        } else {
          add(result, {
            phase: "FINAL", section: "Make Ready", code: "ATTACHMENT_SIZE_NOT_APPLICABLE", status: "PASS", applicable: false,
            title: "Attachment Size", message: "Not applicable: Calculator does not store a reliable per-Proposed fiber and messenger description for exact Attachment Size comparison."
          });
        }
      });

      // The IO form currently accepts only one attachment row per pole. When
      // Calculator has multiple proposed attachments, one valid Excel match is
      // therefore sufficient; the remaining Calculator proposals cannot be
      // represented in that form and must not become false missing-attachment
      // errors. If no row matched at all, retain the existing errors for every
      // expected attachment so a genuinely empty Make Ready remains visible.
      if (!used.size) {
        missing.forEach(item => add(result, {
          phase: "FINAL", section: "Make Ready", code: "MISSING_PROPOSED_ATTACHMENT", status: "ERROR",
          title: "Proposed HOA", message: `Expected Proposed HOA ${item.proposedHOA} was not found in Excel Make Ready.`,
          expected: item.proposedHOA, actual: "Missing"
        }));
      }

      makeReadyRows.forEach((row, index) => {
        if (used.has(index)) return;
        const hoa = heightValue(row, ["Attachment Height.display", "Attachment Height Display"], ["Attachment Height"]);
        const ms = heightValue(row, ["Proposed Mid Span.display", "Proposed Midspan.display", "Proposed Mid Span Display"], ["Proposed Mid Span", "Proposed Midspan"]);
        if (!text(hoa) && !text(ms)) return;
        add(result, {
          phase: "FINAL", section: "Make Ready", code: "UNMATCHED_EXCEL_ATTACHMENT", status: "WARNING",
          title: "Excel Attachment", message: "Excel has an attachment or Proposed Midspan without a comparable Calculator Proposed.",
          expected: "Comparable Calculator Proposed", actual: [text(hoa), text(ms)].filter(Boolean).join(" / ")
        });
      });
    }

    function splitInstructions(value) {
      return text(value)
        .split(/\r?\n+|(?<=[.!?])\s+(?=[A-Za-z(])/)
        .map(line => line.trim())
        .filter(Boolean);
    }

    function instructionTextKey(value) {
      return normalizedText(text(value).replace(/[’‘]/g, "'").replace(/[“”]/g, "\""))
        .replace(/\s+/g, " ")
        .replace(/[.!]+$/, "")
        .trim();
    }

    function uniqueInstructions(lines) {
      const seen = new Set();
      return lines.filter(line => {
        const key = instructionTextKey(line);
        if (!key || seen.has(key)) return false;
        seen.add(key);
        return true;
      });
    }

    function isModelOnlyInstruction(value) {
      const clean = normalizedText(value);
      return /\b(?:pl|pla)\s+new\s+anc\b/.test(clean)
        || /\bnew\s+comm\s+anc\b/.test(clean)
        || /\bsplit\b.*\bpwr\s+anc\b/.test(clean)
        || /\bproposed\s+slack\s+span\b/.test(clean);
    }

    function instructionSignature(value, poleId) {
      const raw = text(value).replace(/[’‘]/g, "'").replace(/[“”]/g, "\"");
      const clean = normalizedText(raw).replace(/[^a-z0-9'\".\s/-]/g, " ").replace(/\s+/g, " ");
      const action = /aps\s+replacing\s+the\s+anchor\s+due\s+to\s+it\s+being\s+set\s+improperly/.test(clean) ? "anchor-replacement"
        : /re[-\s]?sag/.test(clean) ? "resag"
        : /relocate/.test(clean) ? "relocate"
          : /transfer/.test(clean) ? "transfer"
            : /lower/.test(clean) ? "lower"
              : /raise|raising/.test(clean) ? "raise"
                : /attach/.test(clean) ? "attach"
                  : /underground|\bgoing ug\b|\bgo ug\b|\bug transfer\b/.test(clean) ? "ug"
                    : /anchor|\banc\b/.test(clean) ? "anchor"
                      : /riser/.test(clean) ? "riser"
                        : /slack/.test(clean) ? "slack" : "other";
      const heightTokens = raw.match(/\d+(?:\.\d+)?\s*'\s*\d*(?:\.\d+)?\s*\"?|\d+\.\d+/g) || [];
      const heights = heightTokens.map(token => H().parseHeight(token)).filter(value => value !== null);
      const ownerCandidates = S().getSpanCommsForPole(poleId)
        .flatMap(row => [ownerImportedOf(row), row.ownerCanonical, ownerDisplayOf(row)])
        .concat([S().getState().settings?.proposedOwner, "CTL", "CATV", "TELCO", "FIBER"])
        .filter(Boolean);
      const ownerIsMentioned = owner => {
        if (owner === "ctl") return /century\s*link|centurylink|\bctl\b|\btelco\b/.test(clean);
        if (owner === "cable one" || owner === "cable one show low") return /cable\s*one/.test(clean);
        if (owner === "cox") return /\bcox\b/.test(clean);
        if (owner === "catv") return /\bcatv\b/.test(clean);
        if (owner === "telco") return /\btelco\b/.test(clean);
        if (owner === "fiber") return /\bfiber\b/.test(clean);
        return clean.includes(owner.replace(/[^a-z0-9]/g, " "));
      };
      const owners = Array.from(new Set(ownerCandidates.map(normalizedOwner).filter(owner => owner && ownerIsMentioned(owner))));
      const directionMatch = clean.toUpperCase().match(/(?:^|\s)(NE|SE|SW|NW|N|E|S|W)(?:\s|$)/);
      return {
        raw,
        action,
        heights,
        owners,
        direction: directionMatch ? directionMatch[1] : "",
        dg: /\bdg\b|down\s*guy/.test(clean),
        slack: /slack/.test(clean),
        anchor: /anchor|\banc\b/.test(clean),
        riser: /riser/.test(clean)
      };
    }

    function instructionMatches(expected, actual) {
      if (expected.action !== actual.action) return false;
      if (expected.heights.some(height => !actual.heights.includes(height))) return false;
      if (expected.owners.some(owner => !actual.owners.includes(owner))) return false;
      if (expected.dg && !actual.dg) return false;
      if (expected.slack && !actual.slack) return false;
      if (expected.anchor && !actual.anchor) return false;
      if (expected.riser && !actual.riser) return false;
      if (expected.direction && ["ug", "anchor", "riser", "slack"].includes(expected.action) && expected.direction !== actual.direction) return false;
      return true;
    }

    function instructionMismatchScore(expected, actual) {
      if (expected.action !== actual.action) return Infinity;
      // "other" has no reliable action identity and could pair unrelated prose.
      if (expected.action === "other") return Infinity;
      if (expected.owners.length && actual.owners.length
        && !expected.owners.some(owner => actual.owners.includes(owner))) return Infinity;
      const expectedHeight = expected.heights[0];
      const actualHeight = actual.heights[0];
      const heightDistance = expectedHeight === undefined || actualHeight === undefined
        ? 0
        : Math.abs(expectedHeight - actualHeight);
      const directionPenalty = expected.direction && actual.direction && expected.direction !== actual.direction ? 120 : 0;
      return heightDistance + directionPenalty;
    }

    function addMakeReadyNotesComparison(result, poleId, makeReadyRows) {
      const generated = S().getState().mr.find(item => normalizedText(item.poleId) === normalizedText(poleId));
      const expectedLines = uniqueInstructions(splitInstructions(generated?.text || ""));
      const actualLines = uniqueInstructions(makeReadyRows.flatMap(row => splitInstructions(pick(row, ["Make Ready Notes", "MR Notes", "Notes"], { contains: true }))));
      const used = new Set();

      expectedLines.forEach(line => {
        const expected = instructionSignature(line, poleId);
        const exactKey = instructionTextKey(line);
        let matchIndex = actualLines.findIndex((actualLine, index) => !used.has(index) && instructionTextKey(actualLine) === exactKey);
        if (matchIndex < 0) {
          matchIndex = actualLines.findIndex((actualLine, index) => !used.has(index) && instructionMatches(expected, instructionSignature(actualLine, poleId)));
        }
        if (matchIndex >= 0) {
          used.add(matchIndex);
          return;
        }
        // Pair a near instruction with the same action/owner before reporting a
        // mismatch. This avoids showing one missing error plus one additional
        // warning for the same UG, riser, movement, or transfer instruction.
        const mismatchCandidates = actualLines
          .map((actualLine, index) => ({
            actualLine,
            index,
            score: used.has(index) ? Infinity : instructionMismatchScore(expected, instructionSignature(actualLine, poleId))
          }))
          .filter(candidate => Number.isFinite(candidate.score))
          .sort((a, b) => a.score - b.score);
        if (mismatchCandidates.length) {
          const mismatch = mismatchCandidates[0];
          used.add(mismatch.index);
          add(result, {
            phase: "FINAL", section: "Make Ready", code: "MR_INSTRUCTION_MISMATCH", status: "ERROR",
            title: "Make Ready Notes", message: "Calculator and Excel instructions differ.",
            expected: line, actual: mismatch.actualLine
          });
          return;
        }
        add(result, {
          phase: "FINAL", section: "Make Ready", code: "MISSING_MR_INSTRUCTION", status: "ERROR",
          title: "Make Ready Notes", message: `Expected instruction not found: ${line}`,
          expected: line, actual: actualLines.join(" | ") || "Empty"
        });
      });

      actualLines.forEach((line, index) => {
        if (used.has(index)) return;
        // Anchor placement and split-pole directives are proposed by the model,
        // outside the calculator's current deterministic inputs. They are valid
        // supplemental MR and are not reported as unmatched instructions.
        if (isModelOnlyInstruction(line)) return;
        add(result, {
          phase: "FINAL", section: "Make Ready", code: "ADDITIONAL_MR_INSTRUCTION", status: "WARNING",
          title: "Make Ready Notes", message: `Excel instruction has no Calculator equivalent: ${line}`,
          expected: "Calculator instruction", actual: line
        });
      });
    }

    function validUndergroundMakeReady(value) {
      const notes = text(value);
      if (/underground|\bgoing\s+ug\b|\bgo\s+ug\b|\bug\s+transfer\b/i.test(notes)) return true;
      const unableToAttach = notes.match(/\bunable\s+to\s+attach\s+due\s+to\s+([^\r\n.]+)/i);
      if (!unableToAttach) return false;
      const reason = normalizedText(unableToAttach[1]).replace(/[()[\]]/g, "").trim();
      return Boolean(reason && !/^(reason|reasoning|specify reason|insert reason|specific reason|enter specific reason)$/.test(reason));
    }

    function expectedTransfers(poleId) {
      const seen = new Set();
      return S().getSpanCommsForPole(poleId).filter(row => row.transferToNewPole && text(row.otherHOA || row.existingHOAChange || row.existingHOA)).reduce((items, row) => {
        const owner = normalizedOwner(ownerImportedOf(row) || row.ownerCanonical || ownerDisplayOf(row));
        const heightDisplay = row.otherHOA || row.existingHOAChange || row.existingHOA;
        const height = H().parseHeight(heightDisplay);
        const key = `${owner}|${height}`;
        if (!owner || height === null || seen.has(key)) return items;
        seen.add(key);
        items.push({ owner, ownerDisplay: text(ownerDisplayOf(row) || ownerImportedOf(row)), height, heightDisplay });
        return items;
      }, []);
    }

    function addTransferComparisons(result, poleId) {
      const expected = expectedTransfers(poleId);
      const sheetExists = headers("commTransfers").length > 0;
      if (!expected.length) {
        add(result, {
          phase: "FINAL", section: "Make Ready", code: "COMM_TRANSFERS_NOT_APPLICABLE", status: "PASS", applicable: false,
          title: "Comm Transfers", message: "Not applicable: this pole has no Calculator transfer."
        });
        return;
      }
      if (!sheetExists) {
        add(result, {
          phase: "FINAL", section: "Make Ready", code: "COMM_TRANSFERS_NOT_COMPARABLE", status: "PASS", applicable: false,
          title: "Comm Transfers", message: "Not applicable: Make Ready.Comm Transfers is not available for structured comparison."
        });
        return;
      }
      const actual = excelTransferRowsForPole(poleId).map(row => ({
        owner: normalizedOwner(pick(row, ["Owner"])),
        ownerDisplay: text(pick(row, ["Owner"])),
        height: H().parseHeight(heightValue(row, ["Height.display", "Height Display"], ["Height"])),
        heightDisplay: text(heightValue(row, ["Height.display", "Height Display"], ["Height"]))
      }));
      const used = new Set();
      expected.forEach(item => {
        const exact = actual.findIndex((candidate, index) => !used.has(index) && candidate.owner === item.owner && candidate.height === item.height);
        if (exact >= 0) {
          used.add(exact);
          return;
        }
        const sameOwner = actual.findIndex((candidate, index) => !used.has(index) && candidate.owner === item.owner);
        add(result, {
          phase: "FINAL", section: "Make Ready", code: sameOwner >= 0 ? "TRANSFER_HEIGHT_MISMATCH" : "MISSING_COMM_TRANSFER", status: "ERROR",
          title: "Comm Transfers",
          message: sameOwner >= 0
            ? `Transfer height mismatch for ${item.ownerDisplay}. Calculator: ${item.heightDisplay}. Excel: ${actual[sameOwner].heightDisplay || "empty"}.`
            : `Expected transfer not found for ${item.ownerDisplay} at ${item.heightDisplay}.`,
          expected: `${item.ownerDisplay} ${item.heightDisplay}`,
          actual: sameOwner >= 0 ? `${actual[sameOwner].ownerDisplay} ${actual[sameOwner].heightDisplay}` : "Missing"
        });
        if (sameOwner >= 0) used.add(sameOwner);
      });
      actual.forEach((item, index) => {
        if (used.has(index)) return;
        add(result, {
          phase: "FINAL", section: "Make Ready", code: "UNEXPECTED_COMM_TRANSFER", status: "WARNING",
          title: "Comm Transfers", message: `Excel transfer has no Calculator equivalent: ${item.ownerDisplay} ${item.heightDisplay}.`,
          expected: "No additional transfer", actual: `${item.ownerDisplay} ${item.heightDisplay}`
        });
      });
    }

    function addFinalChecks(result, entry) {
      if (!entry.poleId) {
        add(result, {
          phase: "FINAL", section: "Make Ready", code: "FINAL_NOT_READY", status: "NOT_READY",
          title: "Final Review", message: "Final review cannot match a Collection row without Id."
        });
        return;
      }
      const calculatorHasFinal = calculatorWorkForPole(entry.poleId);
      const excelHasFinal = excelHasFinalForPole(entry.poleId);
      if (!calculatorHasFinal && !excelHasFinal) {
        add(result, {
          phase: "FINAL", section: "Make Ready", code: "FINAL_NOT_READY", status: "NOT_READY",
          title: "Final Review", message: "Final Review is not ready because neither Calculator nor Excel contains final work."
        });
        return;
      }
      if (calculatorHasFinal && !excelHasFinal) {
        add(result, {
          phase: "FINAL", section: "Make Ready", code: "CALCULATOR_WORK_EXCEL_EMPTY", status: "ERROR",
          title: "Final Review", message: "Calculator has final work, but Excel Make Ready is empty.",
          expected: "Excel Make Ready data", actual: "Empty"
        });
      }
      if (excelHasFinal && !calculatorHasFinal) {
        add(result, {
          phase: "FINAL", section: "Make Ready", code: "EXCEL_WORK_CALCULATOR_EMPTY", status: "WARNING",
          title: "Final Review", message: "Excel has final Make Ready data, but there is no calculator work available for comparison.",
          expected: "Calculator work", actual: "Excel only"
        });
      }

      const pla = text(pick(entry.row, ["PLA STATUS"], { contains: false }));
      if (!pla) {
        add(result, {
          phase: "FINAL", section: "PLA", code: "MISSING_PLA_STATUS", status: "ERROR",
          title: "PLA STATUS", message: "PLA STATUS is empty.", expected: "Non-empty value", actual: "Empty"
        });
      }

      const construction = text(pick(entry.row, ["MRE Construction Type"], { contains: false }));
      const normalizedConstruction = normalizedText(construction);
      if (!construction) {
        add(result, {
          phase: "FINAL", section: "Collection", code: "MISSING_MRE_CONSTRUCTION_TYPE", status: "ERROR",
          title: "MRE Construction Type", message: "MRE Construction Type is empty.", expected: "Aerial or Underground", actual: "Empty"
        });
      } else if (!["aerial", "underground"].includes(normalizedConstruction)) {
        add(result, {
          phase: "FINAL", section: "Collection", code: "UNKNOWN_MRE_CONSTRUCTION_TYPE", status: "WARNING",
          title: "MRE Construction Type", message: `Unexpected MRE Construction Type: ${construction}.`,
          expected: "Aerial or Underground", actual: construction
        });
      }

      const pole = poleById(entry.poleId);
      const expectedConstruction = poleResolutionOf(pole) === "UG" ? "underground" : calculatorHasFinal ? "aerial" : "";
      if (expectedConstruction && normalizedConstruction && normalizedConstruction !== expectedConstruction) {
        add(result, {
          phase: "FINAL", section: "Collection", code: "MRE_CONSTRUCTION_MISMATCH", status: "ERROR",
          title: "MRE Construction Type",
          message: `Calculator solution is ${expectedConstruction === "underground" ? "Underground" : "Aerial"}, but Excel says ${construction}.`,
          expected: expectedConstruction === "underground" ? "Underground" : "Aerial", actual: construction
        });
      }

      if (!calculatorHasFinal || !excelHasFinal) return;
      const makeReadyRows = excelFinalRowsForPole(entry.poleId);
      if (poleResolutionOf(pole) === "UG") {
        const notes = makeReadyRows.map(row => text(pick(row, ["Make Ready Notes", "MR Notes", "Notes"], { contains: true }))).join("\n");
        if (!validUndergroundMakeReady(notes)) {
          add(result, {
            phase: "FINAL", section: "Make Ready", code: "MISSING_UG_INSTRUCTION", status: "ERROR",
            title: "Underground Make Ready", message: "Calculator is UG, but Excel does not contain one valid underground resolution instruction.",
            expected: "UG instruction or Unable to attach due to a specific reason", actual: notes || "Empty"
          });
        } else {
          add(result, {
            phase: "FINAL", section: "Make Ready", code: "VALID_UG_INSTRUCTION", status: "PASS",
            title: "Underground Make Ready", message: "Excel contains a valid underground resolution instruction.",
            expected: "One valid UG resolution", actual: notes
          });
        }
        // UG replacement text describes alternative reasons, not six mandatory
        // instructions. The semantic check above therefore produces at most one
        // problem instead of comparing every generated template line literally.
        addTransferComparisons(result, entry.poleId);
        return;
      }

      if (poleResolutionOf(pole) !== "PCO") {
        addProposedComparisons(result, entry.poleId, makeReadyRows);
      }
      addMakeReadyNotesComparison(result, entry.poleId, makeReadyRows);
      addTransferComparisons(result, entry.poleId);
    }

    return {
      workbookHasFinalReviewData, heightValue, addIntecEquipmentChecks, addFinalChecks
    };
  }

  global.ExcelFinalChecks = Object.freeze({ create });
})(window);
