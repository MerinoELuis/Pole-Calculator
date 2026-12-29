(function (global) {
  "use strict";

  // ExcelReview audits the imported workbook against the current calculator
  // state. It never mutates calculator entities and deliberately excludes the
  // clearance and Pole Type rules owned by their existing modules.
  const S = () => global.AppStore;
  const H = () => global.HeightUtils;
  const I = () => global.ExcelImport;

  const poleResolutionOf = pole => S().getPoleResolution(pole);
  const ownerDisplayOf = row => S().getOwnerDisplay(row);
  const ownerImportedOf = row => S().getOwnerImported(row);
  const spanRelationOf = span => S().getSpanRelation(span);

  // Metronet/MidAm uses the complete approved insulator catalog.  The
  // restriction is by wire function: communications may only use the three
  // communication hardware types, while Primary/Secondary/Neutral may use
  // the approved power families and sizes below.  In particular, Primary is
  // not limited to one Pin size; every approved Pin is valid for Primary.
  const MIDAM_COMM_INSULATORS = ["single bolt", "three bolt", "j-hook"];
  const MIDAM_POWER_INSULATORS = [
    "pin 7.5\"", "pin 8.5\"", "pin 9.5\"", "pin 10.5\"", "pin 11.5\"",
    "post 11.5\"", "post 13\"", "post 13.5\"", "post 16.75\"",
    "post 19.75\"", "post 22.88\"", "post 25.38\"", "post 28\"",
    "spool 2.5\"", "spool 3\"", "spool 4\"", "spool 5.5\"",
    "deadend 12.75\"", "deadend 17.13\"", "deadend 19.63\"",
    "suspension 11.50\"", "suspension 13.00\"", "suspension 13.50\"",
    "suspension 16.75\"", "suspension 19.75\"", "suspension 22.88\"",
    "suspension 25.38\"", "suspension 28.00\"",
    "davit 42\"", "davit 48\"", "davit 54\"", "davit 60\""
  ];

  let current = emptyResults();
  // These indexes live for exactly one synchronous review. Never reuse a
  // previous job's rows or aliases when importing, editing or undoing.
  let indexes;

  function groupBy(items, keyFor) {
    const groups = new Map();
    items.forEach((item, index) => {
      const key = keyFor(item, index);
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(item);
    });
    return groups;
  }

  function buildIndexes() {
    const state = S().getState();
    return {
      poles: groupBy(Object.keys(state.poles || {}), id => S().canonicalPoleIdentity(id)),
      aliases: groupBy(Object.entries(state.poleIdAliases || {}), ([id]) => S().canonicalPoleIdentity(id)),
      sheets: new Map(),
      mr: new Map(),
      anchors: groupBy(rows("anchors").map((row, index) => ({ row, index })),
        ({ row }) => normalizedText(pick(row, ["Id", "Pole ID"], { contains: false })))
    };
  }

  function emptyResults() {
    return {
      reviewedAt: "",
      results: [],
      globalChecks: [],
      summary: { errors: 0, warnings: 0, passed: 0, finalNotReady: 0, total: 0 }
    };
  }

  function text(value) {
    return String(value ?? "").trim();
  }

  function normalizedText(value) {
    return text(value)
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/\s+/g, " ");
  }

  function normalizedOwner(value) {
    const clean = normalizedText(value).replace(/^communication\s*>\s*/i, "").trim();
    if (/century\s*link|centurylink|\bctl\b|\btelco\b/.test(clean)) return "ctl";
    if (/cable\s*one/.test(clean)) return clean.includes("show low") ? "cable one show low" : "cable one";
    if (/cablevision|cox/.test(clean)) return "catv";
    if (/\bcatv\b/.test(clean)) return "catv";
    if (/\btelco\b/.test(clean)) return "telco";
    if (/fiber/.test(clean)) return "fiber";
    return clean;
  }

  function stableReviewHash(value) {
    let hash = 2166136261;
    const source = String(value || "");
    for (let index = 0; index < source.length; index += 1) {
      hash ^= source.charCodeAt(index);
      hash = Math.imul(hash, 16777619);
    }
    return (hash >>> 0).toString(36);
  }

  function checkIdentity(data) {
    const details = (Array.isArray(data.details) ? data.details : []).map(detail => [
      detail.spanIndex,
      detail.spanId,
      detail.type,
      detail.linkedCollectionTitle
    ].map(text).join("|")).join(";");
    const identity = [
      data.poleId,
      data.phase,
      data.section,
      data.code,
      data.title,
      data.expected,
      data.actual,
      details
    ].map(normalizedText).join("||");
    return `review-${stableReviewHash(identity)}`;
  }

  function normalizeSpanType(value) {
    const clean = normalizedText(value).replace(/[^a-z]/g, "");
    if (clean === "forespan") return "FORE";
    if (clean === "backspan") return "BACK";
    if (clean === "other" || clean === "otherspan") return "OTHER";
    return clean.toUpperCase();
  }

  function check(data) {
    const ignoreKey = checkIdentity(data);
    const ignored = Boolean(S().getState().excelReviewIgnoredChecks?.[ignoreKey]);
    return {
      poleId: text(data.poleId),
      phase: data.phase === "FINAL" ? "FINAL" : "HOA",
      section: text(data.section),
      code: text(data.code),
      status: ["PASS", "WARNING", "ERROR", "NOT_READY"].includes(data.status) ? data.status : "PASS",
      level: data.level === "low" ? "low" : "normal",
      title: text(data.title),
      message: text(data.message),
      expected: text(data.expected),
      actual: text(data.actual),
      applicable: data.applicable !== false,
      details: Array.isArray(data.details) ? data.details : [],
      ignoreKey,
      ignored
    };
  }

  function add(result, data) {
    result.checks.push(check({ poleId: result.poleId, ...data }));
  }

  function source() {
    return S().getState().excelReviewSource || {};
  }

  function rows(sheetName) {
    return Array.isArray(source()[sheetName]?.rows) ? source()[sheetName].rows : [];
  }

  function headers(sheetName) {
    return Array.isArray(source()[sheetName]?.headers) ? source()[sheetName].headers : [];
  }

  function pick(row, names, options) {
    return I().pick(row || {}, names, options || {});
  }

  function hasHeader(sheetName, names) {
    const wanted = names.map(I().normalizeHeaderName);
    return headers(sheetName).some(header => wanted.includes(I().normalizeHeaderName(header)));
  }

  function exactDisplayLowPower(row) {
    const accepted = ["lowestpowerdisplay", "lowpowerattachmentdisplay"];
    const entries = Object.entries(row || {});
    for (const normalizedName of accepted) {
      const match = entries.find(([header]) => I().normalizeHeaderName(header) === normalizedName);
      if (match && text(match[1])) return match[1];
    }
    return "";
  }

  function isMidAmProject() {
    const settings = S().getState().settings || {};
    return text(settings.projectProfile).toUpperCase() === "METRONET"
      && text(settings.proposedOwner || "MidAm").toUpperCase() === "MIDAM";
  }

  function isCsuProject() {
    const settings = S().getState().settings || {};
    const profile = text(settings.projectProfile).toUpperCase();
    const wi = text(settings.metronetWI).toUpperCase();
    const owner = text(settings.proposedOwner).toUpperCase();
    return profile === "CSU" || (profile === "METRONET" && (wi === "CSU" || owner === "MNT"));
  }

  function isComedProject() {
    const settings = S().getState().settings || {};
    return text(settings.projectProfile).toUpperCase() === "METRONET"
      && text(settings.metronetWI).toUpperCase() === "COMED";
  }

  function isIntecProject() {
    return text(S().getState().settings?.projectProfile).toUpperCase() === "INTEC";
  }

  function isOlssonProject() {
    return text(S().getState().settings?.projectProfile).toUpperCase() === "OLSSON_OPPD";
  }

  function collectionPoleId(row) {
    return text(pick(row, ["Id", "Pole ID", "PoleId", "PoleName", "Structure Number", "Pole"], { contains: false }));
  }

  function currentPoleIdForSource(value) {
    const sourceId = text(value);
    if (!sourceId) return "";
    const state = S().getState();
    const aliases = state.poleIdAliases || {};
    const poleForCanonicalIdentity = value => {
      const id = text(value);
      if (state.poles?.[id]) return id;
      const canonicalId = S().canonicalPoleIdentity(id);
      const matches = indexes.poles.get(canonicalId) || [];
      return matches.length === 1 ? matches[0] : "";
    };
    const directAlias = poleForCanonicalIdentity(aliases[sourceId]);
    if (directAlias) return directAlias;

    const canonical = S().canonicalPoleIdentity(sourceId);
    const directCanonicalMatches = indexes.poles.get(canonical) || [];
    if (directCanonicalMatches.length === 1) return directCanonicalMatches[0];

    const targets = new Set((indexes.aliases.get(canonical) || [])
      .map(([, target]) => poleForCanonicalIdentity(target))
      .filter(Boolean));
    if (targets.size === 1) return Array.from(targets)[0];
    return sourceId;
  }

  function collectionSequence(row) {
    return text(pick(row, ["Sequence", "Seq"]));
  }

  // Excel can expose a formatted MidAm Sequence such as 058 as the number 58.
  // Normalize the numeric part back to three digits and retain one optional
  // route suffix letter before comparing it with the pole Id.
  function normalizeMidAmSequence(value) {
    const raw = text(value).toUpperCase().replace(/\s+/g, "");
    const match = raw.match(/^(\d{1,3})([A-Z])?$/);
    return match ? `${match[1].padStart(3, "0")}${match[2] || ""}` : "";
  }

  // Olsson Collection exports use both P1 and 1 for the same sequence. The
  // numeric route number is the authoritative value for this project.
  function normalizeOlssonSequence(value) {
    const match = text(value).toUpperCase().replace(/\s+/g, "").match(/^P?(\d+)/);
    return match ? String(Number(match[1])) : "";
  }

  function midAmIdSequence(value) {
    return text(value).toUpperCase().split(/\s+/).filter(Boolean)[0] || "";
  }

  function collectionEntries() {
    const entries = rows("collection").map((row, index) => {
      const sourcePoleId = collectionPoleId(row);
      const poleId = currentPoleIdForSource(sourcePoleId);
      return {
        row,
        sourceRow: index + 2,
        poleId,
        sourcePoleId,
        displayPoleId: poleId || `Collection row ${index + 2}`,
        sequence: collectionSequence(row),
        collectionId: text(pick(row, ["collectionId", "Collection ID"], { contains: false }))
      };
    });
    const timestamp = entry => {
      const raw = pick(entry.row, ["updatedAt", "Updated At", "collectedAt", "Collected At"]);
      const parsed = Date.parse(text(raw));
      return Number.isFinite(parsed) ? parsed : 0;
    };
    const prefer = (candidate, previous) => {
      if (!previous) return true;
      if (timestamp(candidate) !== timestamp(previous)) return timestamp(candidate) > timestamp(previous);
      const candidateIsCurrent = Boolean(S().getState().poles?.[candidate.poleId]);
      const previousIsCurrent = Boolean(S().getState().poles?.[previous.poleId]);
      if (candidateIsCurrent !== previousIsCurrent) return candidateIsCurrent;
      return candidate.sourceRow > previous.sourceRow;
    };
    const deduplicate = (values, identityFor) => {
      const unique = new Map();
      values.forEach((entry, index) => {
        const identity = identityFor(entry) || `row:${index}`;
        if (prefer(entry, unique.get(identity))) unique.set(identity, entry);
      });
      const winners = new Set(unique.values());
      return values.filter(entry => winners.has(entry));
    };
    // A Collection ID survives pole renames and new Steel/UG/PCO descriptors.
    // Then collapse any remaining exact/canonical pole identity duplicates.
    const byCollection = deduplicate(entries, entry => entry.collectionId
      ? `collection:${normalizedText(entry.collectionId)}`
      : `pole:${S().canonicalPoleIdentity(entry.poleId || entry.sourcePoleId) || normalizedText(entry.sourcePoleId)}`);
    return deduplicate(byCollection, entry => {
      const canonicalId = S().canonicalPoleIdentity(entry.poleId || entry.sourcePoleId) || normalizedText(entry.sourcePoleId);
      return canonicalId ? `pole:${canonicalId}` : "";
    });
  }

  function collectionMaps(entries) {
    const byPole = new Map();
    const byCollection = new Map();
    const byCanonicalPole = new Map();
    entries.forEach(entry => {
      if (entry.poleId) {
        byPole.set(normalizedText(entry.poleId), entry.poleId);
        if (entry.sourcePoleId) byPole.set(normalizedText(entry.sourcePoleId), entry.poleId);
        const canonical = S().canonicalPoleIdentity(entry.poleId);
        if (canonical && !byCanonicalPole.has(canonical)) byCanonicalPole.set(canonical, entry.poleId);
        const sourceCanonical = S().canonicalPoleIdentity(entry.sourcePoleId);
        if (sourceCanonical && !byCanonicalPole.has(sourceCanonical)) byCanonicalPole.set(sourceCanonical, entry.poleId);
      }
      if (entry.collectionId && entry.poleId) byCollection.set(normalizedText(entry.collectionId), entry.poleId);
    });
    return { byPole, byCollection, byCanonicalPole };
  }

  function resolvePole(value, maps) {
    const candidate = normalizedText(value);
    if (!candidate) return "";
    if (maps.byPole.has(candidate)) return maps.byPole.get(candidate);
    if (maps.byCollection.has(candidate)) return maps.byCollection.get(candidate);
    const canonical = S().canonicalPoleIdentity(value);
    if (maps.byCanonicalPole.has(canonical)) return maps.byCanonicalPole.get(canonical);
    return "";
  }

  function spanModels(entries, maps) {
    return rows("spans").map((row, index) => {
      const sourceId = text(pick(row, ["Id", "Pole ID", "Pole", "From Pole"], { contains: false }));
      const sourceCollection = text(pick(row, ["collectionId", "Collection ID"], { contains: false }));
      const linkedTitle = text(pick(row, ["Linked Collection.Title", "Linked Collection Title", "Other Pole", "To Pole", "Remote Pole"], { contains: false }));
      const linkedCollectionId = text(pick(row, ["Linked Collection.ID", "Linked Collection ID"], { contains: false }));
      const fromPole = resolvePole(sourceId, maps) || maps.byCollection.get(normalizedText(sourceCollection)) || sourceId;
      const toPole = resolvePole(linkedTitle, maps) || maps.byCollection.get(normalizedText(linkedCollectionId)) || "";
      return {
        row,
        sourceRow: index + 2,
        spanId: text(pick(row, ["Span Id", "Span ID", "spanId", "Wire Span ID"], { contains: false })),
        spanIndex: text(pick(row, ["Span Index"])),
        typeRaw: text(pick(row, ["Type"])),
        type: normalizeSpanType(pick(row, ["Type"])),
        fromPole,
        toPole,
        linkedTitle,
        linkedCollectionId,
        environment: normalizedText(pick(row, ["Environment"])).replace(/[^a-z0-9]+/g, "_"),
        hasConnectionData: Boolean(linkedTitle || linkedCollectionId),
        details: {
          spanIndex: text(pick(row, ["Span Index"])),
          spanId: text(pick(row, ["Span Id", "Span ID", "spanId", "Wire Span ID"], { contains: false })),
          type: text(pick(row, ["Type"])),
          linkedCollectionTitle: linkedTitle
        }
      };
    }).filter(span => span.fromPole);
  }

  function spanDescription(span) {
    const label = span.spanIndex ? `Span ${span.spanIndex}` : (span.spanId ? `Span ${span.spanId}` : `source row ${span.sourceRow}`);
    return `${label}${span.toPole ? ` to ${span.toPole}` : ""}`;
  }

  function rowsForPole(sheetName, poleId) {
    const wanted = normalizedText(poleId);
    if (!indexes.sheets.has(sheetName)) {
      indexes.sheets.set(sheetName, groupBy(rows(sheetName), row => normalizedText(currentPoleIdForSource(
        pick(row, ["Id", "Pole ID", "PoleId", "Pole", "Structure Number"], { contains: false })
      ))));
    }
    const matches = indexes.sheets.get(sheetName).get(wanted) || [];
    if (sheetName !== "makeReady") return matches;
    if (indexes.mr.has(wanted)) return indexes.mr.get(wanted);
    const entries = indexes.entries.get(wanted) || [];
    const entriesByCollectionId = new Map(entries
      .filter(entry => entry.collectionId)
      .map(entry => [normalizedText(entry.collectionId), entry]));
    const entriesByPoleId = new Map(entries.map(entry => [normalizedText(entry.poleId), entry]));
    const unique = new Map();
    matches.forEach((row, index) => {
      const collectionId = text(pick(row, ["collectionId", "Collection ID"], { contains: false }));
      const sourcePoleId = collectionPoleId(row);
      const resolvedPoleId = currentPoleIdForSource(sourcePoleId);
      const entry = (collectionId && entriesByCollectionId.get(normalizedText(collectionId)))
        || entriesByPoleId.get(normalizedText(resolvedPoleId));
      const recordId = text(pick(row, ["Make Ready Id", "Make Ready ID", "MR ID"], { contains: false }))
        || text(pick(row, ["Make Ready Index", "MR Index"], { contains: false }));
      // Without a stable Make Ready identity, keep every row; it may represent
      // a separate attachment on the same pole.
      if (!recordId) {
        unique.set(`row:${index}`, { row, index });
        return;
      }
      const groupId = collectionId
        ? `collection:${normalizedText(collectionId)}`
        : `pole:${normalizedText(resolvedPoleId || sourcePoleId || wanted)}`;
      const key = `${groupId}::${normalizedText(recordId)}`;
      const current = unique.get(key);
      const currentSourceMatch = Boolean(entry && normalizedText(sourcePoleId) === normalizedText(entry.sourcePoleId));
      const currentRecordSourceMatch = Boolean(current?.entry && normalizedText(current.sourcePoleId) === normalizedText(current.entry.sourcePoleId));
      if (!current || (currentSourceMatch && !currentRecordSourceMatch)
        || (currentSourceMatch === currentRecordSourceMatch && index > current.index)) {
        unique.set(key, { row, index, entry, sourcePoleId });
      }
    });
    const result = Array.from(unique.values()).sort((a, b) => a.index - b.index).map(item => item.row);
    indexes.mr.set(wanted, result);
    return result;
  }

  function statusFromChecks(checks, phase) {
    const applicable = checks.filter(item => item.phase === phase && item.applicable !== false && !item.ignored);
    if (applicable.some(item => item.status === "ERROR")) return "ERROR";
    if (applicable.some(item => item.status === "WARNING")) return "WARNING";
    if (applicable.some(item => item.status === "NOT_READY")) return "NOT_READY";
    return "PASS";
  }

  function addCollectionChecks(result, entry) {
    if (!entry.poleId) {
      add(result, {
        phase: "HOA", section: "Collection", code: "MISSING_POLE_ID", status: "ERROR",
        title: "Pole Id", message: `Id is empty on Collection row ${entry.sourceRow}.`, expected: "Non-empty Id", actual: "Empty"
      });
    }

    const midAm = isMidAmProject();
    const comed = isComedProject();
    const csu = isCsuProject();
    const olsson = isOlssonProject();
    const normalizedSequence = olsson
      ? normalizeOlssonSequence(entry.sequence)
      : (midAm || csu || comed) ? normalizeMidAmSequence(entry.sequence) : entry.sequence;
    const idSequence = (midAm || comed) ? midAmIdSequence(entry.poleId) : "";
    const unitil = text(S().getState().settings?.projectProfile).toUpperCase() === "UNITIL";
    if (!entry.sequence && unitil) {
      addUnitilCollectionChecks(result, entry);
    } else if (!entry.sequence) {
      add(result, {
        phase: "HOA", section: "Collection", code: "MISSING_SEQUENCE", status: "ERROR",
        title: "Sequence", message: "Sequence is empty.",
        expected: csu ? "Three-digit value in the Sequence column (for example 001)"
          : olsson ? "Sequence number matching the numeric part of Id (P1 and 1 are equivalent)"
            : "Sequence matching the start of Id",
        actual: "Empty"
      });
    } else if (olsson && !normalizedSequence) {
      add(result, {
        phase: "HOA", section: "Collection", code: "INVALID_OLSSON_SEQUENCE", status: "ERROR",
        title: "Sequence", message: `Sequence ${entry.sequence} must contain a pole number, such as P1 or 1.`,
        expected: "P<number> or <number>", actual: entry.sequence
      });
    } else if ((midAm || csu || comed) && !normalizedSequence) {
      add(result, {
        phase: "HOA", section: "Collection", code: csu ? "INVALID_CSU_SEQUENCE" : comed ? "INVALID_COMED_SEQUENCE" : "INVALID_MIDAM_SEQUENCE", status: "ERROR",
        title: "Sequence", message: `Sequence ${entry.sequence} must contain three digits and may end with one letter.`,
        expected: "000 or 000A", actual: entry.sequence
      });
    }

    if (olsson && entry.poleId && normalizedSequence) {
      const olssonSequence = normalizeOlssonSequence(entry.poleId);
      if (!olssonSequence) {
        add(result, {
          phase: "HOA", section: "Collection", code: "INVALID_OLSSON_ID_SEQUENCE", status: "ERROR",
          title: "Id / Sequence", message: `Id ${entry.poleId} does not begin with a pole number.`,
          expected: "P<number> or <number>", actual: entry.poleId
        });
      } else if (olssonSequence !== normalizedSequence) {
        add(result, {
          phase: "HOA", section: "Collection", code: "SEQUENCE_ID_MISMATCH", status: "ERROR",
          title: "Sequence", message: `Sequence must equal ${olssonSequence}, derived from Id ${entry.poleId}.`,
          expected: olssonSequence, actual: normalizedSequence
        });
      }
    } else if ((midAm || comed) && entry.poleId && !/^\d{3}[A-Z]?$/.test(idSequence)) {
      add(result, {
        phase: "HOA", section: "Collection", code: comed ? "INVALID_COMED_ID_SEQUENCE" : "INVALID_MIDAM_ID_SEQUENCE", status: "ERROR",
        title: "Id / Sequence", message: `The first block of Id ${entry.poleId} must contain three digits and may end with one letter.`,
        expected: "000 or 000A", actual: idSequence || "Empty"
      });
    } else if ((midAm || comed) && entry.poleId && normalizedSequence && idSequence !== normalizedSequence) {
      add(result, {
        phase: "HOA", section: "Collection", code: "SEQUENCE_ID_MISMATCH", status: "ERROR",
        title: "Sequence", message: `Sequence must equal ${idSequence}, derived from Id ${entry.poleId}.`,
        expected: idSequence, actual: normalizedSequence
      });
    } else if (!midAm && !csu && entry.poleId && !normalizedText(entry.poleId).startsWith(normalizedText(normalizedSequence))) {
      add(result, {
        phase: "HOA", section: "Collection", code: "SEQUENCE_ID_MISMATCH", status: "ERROR",
        title: "Sequence", message: `Sequence ${entry.sequence} does not match the start of Id ${entry.poleId}.`,
        expected: `${entry.sequence}...`, actual: entry.poleId
      });
    }

    if (midAm) {
      const owner = text(pick(entry.row, ["Owner"], { contains: false }));
      const normalizedOwner = normalizedText(owner).replace(/\s*>\s*/g, ">");
      if (!owner) {
        add(result, {
          phase: "HOA", section: "Collection", code: "MISSING_MIDAM_COLLECTION_OWNER", status: "ERROR",
          title: "Owner", message: "Collection Owner is empty. MidAm requires UTILITY > MidAm.",
          expected: "UTILITY > MidAm", actual: "Empty"
        });
      } else if (normalizedOwner !== "utility>midam") {
        add(result, {
          phase: "HOA", section: "Collection", code: "UNEXPECTED_MIDAM_COLLECTION_OWNER", status: "WARNING",
          title: "Owner", message: `Collection Owner ${owner} differs from the MidAm project owner.`,
          expected: "UTILITY > MidAm", actual: owner
        });
      }
    }
    if (comed) {
      const owner = text(pick(entry.row, ["Owner"], { contains: false }));
      const normalizedOwner = normalizedText(owner).replace(/\s*>\s*/g, ">");
      if (!owner) {
        add(result, {
          phase: "HOA", section: "Collection", code: "MISSING_COMED_COLLECTION_OWNER", status: "ERROR",
          title: "Owner", message: "Collection Owner is empty. ComEd requires UTILITY > Power.",
          expected: "UTILITY > Power", actual: "Empty"
        });
      } else if (normalizedOwner !== "utility>power") {
        add(result, {
          phase: "HOA", section: "Collection", code: "INVALID_COMED_COLLECTION_OWNER", status: "ERROR",
          title: "Owner", message: `Collection Owner ${owner} is invalid for the ComEd project.`,
          expected: "UTILITY > Power", actual: owner
        });
      }
    }

    const lowPower = exactDisplayLowPower(entry.row);
    if (!text(lowPower)) {
      add(result, {
        phase: "HOA", section: "Collection", code: "MISSING_LOW_POWER", status: "ERROR",
        title: "Low Power", message: "Low Power Attachment.display is empty.", expected: "Non-empty value", actual: "Empty"
      });
    }

    const drivableAccess = pick(entry.row, ["Drivable Access in Mid Span"], { contains: false });
    if (isIntecProject() && !text(drivableAccess)) {
      add(result, {
        phase: "HOA", section: "Collection", code: "MISSING_DRIVABLE_ACCESS_MID_SPAN", status: "ERROR",
        title: "Drivable Access in Mid Span", message: "Drivable Access in Mid Span is empty.",
        expected: "Non-empty value", actual: "Empty"
      });
    }

    const year = pick(entry.row, ["Year Installed"], { contains: false });
    if (isIntecProject() && !text(year)) {
      add(result, {
        phase: "HOA", section: "Collection", code: "MISSING_YEAR_INSTALLED", status: "WARNING",
        title: "Year Installed", message: "Year Installed is missing. Review the required project loading manually.",
        expected: "Non-empty value", actual: "Empty"
      });
    }
  }

  function missingAnchorFields(row) {
    const firstValue = names => {
      for (const name of names) {
        const value = pick(row, [name], { contains: false });
        if (text(value)) return value;
      }
      return "";
    };
    const required = [
      ["Collection Id", pick(row, ["collectionId", "Collection ID"], { contains: false })],
      ["Id", pick(row, ["Id", "Pole ID"], { contains: false })],
      ["Anchor Index", pick(row, ["Anchor Index"], { contains: false })],
      ["Anchor Id", pick(row, ["Anchor Id", "Anchor ID"], { contains: false })],
      ["Type", pick(row, ["Type"], { contains: false })],
      ["Lead Length", firstValue(["Lead Length.display", "Lead Length"])],
      ["Lead Length provider", pick(row, ["Lead Length.provider", "Lead Length Provider"], { contains: false })],
      ["Lead Length bearing", firstValue(["Lead Length.bearing.display", "Lead Length.bearing"])],
      ["Lead Length pitch", firstValue(["Lead Length.pitch.display", "Lead Length.pitch"])],
      ["Owner", pick(row, ["Owner"], { contains: false })],
      ["Guys", pick(row, ["Guys"], { contains: false })]
    ];
    return required.filter(([, value]) => !text(value)).map(([label]) => label);
  }

  function addAnchorChecks(result, poleId) {
    const wanted = normalizedText(poleId);
    (indexes.anchors.get(wanted) || []).forEach(({ row, index }) => {
      const missing = missingAnchorFields(row);
      if (!missing.length) return;
      add(result, {
        phase: "HOA", section: "Anchor", code: "ANCHOR_MISSING_REQUIRED_DATA", status: "ERROR",
        title: "Required Fields", message: `Anchor row ${index + 2} has empty required fields: ${missing.join(", ")}.`,
        expected: "All required Anchor fields populated", actual: `Missing: ${missing.join(", ")}`
      });
    });
  }

  function addUnassignedAnchorChecks(globalChecks) {
    (indexes.anchors.get("") || []).forEach(({ row, index }) => {
      const missing = missingAnchorFields(row);
      globalChecks.push(check({
        phase: "HOA", section: "Anchor", code: "ANCHOR_MISSING_REQUIRED_DATA", status: "ERROR",
        title: "Required Fields", message: `Anchor row ${index + 2} has no Id and cannot be assigned to a pole.`,
        expected: "All required Anchor fields populated", actual: `Missing: ${missing.join(", ") || "Id"}`
      }));
    });
  }

  function addSpanCountChecks(result, poleSpans) {
    const foreSpans = poleSpans.filter(span => spanRelationOf(span) === "FORE");
    if (foreSpans.length !== 1) {
      const listed = foreSpans.map(span => span.spanIndex || span.spanId || `row ${span.sourceRow}`).join(", ");
      add(result, {
        phase: "HOA", section: "Span", code: foreSpans.length ? "MULTIPLE_FORE_SPANS" : "MISSING_FORE_SPAN",
        status: "ERROR", title: "Fore Span",
        message: `Expected exactly one Fore Span. Found ${foreSpans.length}${listed ? `: ${listed}` : ""}.`,
        expected: "1", actual: String(foreSpans.length), details: foreSpans.map(span => span.details)
      });
    }

    const backSpans = poleSpans.filter(span => spanRelationOf(span) === "BACK");
    if (backSpans.length === 1) return;
    if (backSpans.length === 0) {
      add(result, {
        phase: "HOA", section: "Span", code: "MISSING_BACK_SPAN", status: "WARNING", title: "Back Span",
        message: "No Back Span was found. Zero is allowed, but the pole connection should be reviewed.",
        expected: "0 or 1; 1 preferred", actual: "0"
      });
      return;
    }
    const listed = backSpans.map(span => span.spanIndex || span.spanId || `row ${span.sourceRow}`).join(", ");
    add(result, {
      phase: "HOA", section: "Span", code: "MULTIPLE_BACK_SPANS", status: "ERROR", title: "Back Span",
      message: `Expected zero or one Back Span. Found ${backSpans.length}: ${listed}.`,
      expected: "0 or 1", actual: String(backSpans.length), details: backSpans.map(span => span.details)
    });
  }

  function addLinkedCollectionChecks(result, poleSpans, maps) {
    poleSpans.forEach(span => {
      if (!span.linkedTitle) {
        if (spanRelationOf(span) === "OTHER") return;
        add(result, {
          phase: "HOA", section: "Span", code: "MISSING_LINKED_COLLECTION_TITLE", status: "WARNING", level: "low",
          title: "Linked Collection", message: "Linked Collection.Title is empty. Review the span connection.",
          expected: "Existing Collection Id", actual: "Empty", details: [span.details]
        });
        return;
      }
      // A populated linked title can legitimately point to a pole maintained
      // in another job. Only an empty Fore/Back link is reviewable here.
    });
  }

  function addReciprocalChecks(result, poleSpans, spansByPole) {
    poleSpans.filter(span => spanRelationOf(span) === "FORE" || spanRelationOf(span) === "BACK").forEach(span => {
      if (!span.hasConnectionData || !span.toPole) return;
      const relation = spanRelationOf(span);
      const expectedType = relation === "FORE" ? "BACK" : "FORE";
      const targetSpans = spansByPole.get(normalizedText(span.toPole)) || [];
      const endpointReverse = targetSpans.filter(candidate => (
        normalizedText(candidate.fromPole) === normalizedText(span.toPole)
        && normalizedText(candidate.toPole) === normalizedText(span.fromPole)
      ));
      const targetForeSpans = relation === "BACK"
        ? targetSpans.filter(candidate => (
          normalizedText(candidate.fromPole) === normalizedText(span.toPole)
          && spanRelationOf(candidate) === "FORE"
        ))
        : [];
      const targetForeContinuesElsewhere = targetForeSpans.length === 1
        && normalizedText(targetForeSpans[0].toPole) !== normalizedText(span.fromPole);
      // When this pole owns a Back Span, its reciprocal endpoint may be
      // recorded as Other because that pole's single Fore Span continues to
      // a different neighbor. A matching Other is therefore valid in that
      // direction only; Fore Span reciprocals still require a Back Span.
      const reverse = endpointReverse.filter(candidate => (
        spanRelationOf(candidate) === expectedType
        || (relation === "BACK" && targetForeContinuesElsewhere && spanRelationOf(candidate) === "OTHER")
      ));
      if (reverse.length === 1) return;
      const expectedLabel = expectedType === "BACK" ? "Back Span" : "Fore Span or Other Span";
      const actual = endpointReverse.length
        ? endpointReverse.map(candidate => candidate.typeRaw || spanRelationOf(candidate)).join(", ")
        : "No reciprocal span";
      add(result, {
        phase: "HOA", section: "Span", code: "RECIPROCAL_SPAN_WARNING", status: "WARNING",
        title: "Fore / Back Relationship",
        message: `${spanDescription(span)} expects exactly one ${expectedLabel} from ${span.toPole} back to ${span.fromPole}. Found ${reverse.length}.`,
        expected: expectedLabel, actual, details: [span.details, ...endpointReverse.map(candidate => candidate.details)]
      });
    });
  }

  function addEnvironmentChecks(result, poleSpans, spansByPole, environmentPairsSeen) {
    poleSpans.forEach(span => {
      const fromPole = normalizedText(span.fromPole);
      const toPole = normalizedText(span.toPole);
      // Environment consistency is meaningful only for a directed connection
      // between two distinct poles. Unlinked spans (or self-references) on the
      // same Collection must not be compared as reciprocal spans.
      if (!span.hasConnectionData || !fromPole || !toPole || fromPole === toPole || !span.environment) return;
      const reverse = (spansByPole.get(toPole) || []).filter(candidate => (
        candidate.hasConnectionData
        && normalizedText(candidate.fromPole)
        && normalizedText(candidate.toPole)
        && normalizedText(candidate.fromPole) !== normalizedText(candidate.toPole)
        && normalizedText(candidate.fromPole) === normalizedText(span.toPole)
        && normalizedText(candidate.toPole) === normalizedText(span.fromPole)
        && ((spanRelationOf(span) === "FORE" && spanRelationOf(candidate) === "BACK") || (spanRelationOf(span) === "BACK" && spanRelationOf(candidate) === "FORE") || (spanRelationOf(span) === "OTHER" && spanRelationOf(candidate) === "OTHER"))
      ));
      reverse.forEach(candidate => {
        if (!candidate.environment) return;
        const pairKey = `${normalizedText(result.sourcePoleId)}|${[span.fromPole, span.toPole].map(normalizedText).sort().join("|")}|${spanRelationOf(span)}|${spanRelationOf(candidate)}`;
        if (environmentPairsSeen.has(pairKey)) return;
        environmentPairsSeen.add(pairKey);
        if (span.environment === candidate.environment) return;
        add(result, {
          phase: "HOA", section: "Span", code: "ENVIRONMENT_MISMATCH", status: "ERROR",
          title: "Environment",
          message: `Environment mismatch on ${span.fromPole} to ${span.toPole}: ${span.environment || "empty"} vs ${candidate.environment || "empty"}.`,
          expected: span.environment, actual: candidate.environment, details: [span.details, candidate.details]
        });
      });
    });
  }

  function normalizedInsulator(value) {
    return normalizedText(value).replace(/\s+/g, " ").replace(/\.+$/g, "");
  }

  const { addUnitilCollectionChecks } = global.UnitilProject.createReview({ S, text, add });

  const { addMidAmChecks, addComedChecks } = global.MetronetProject.createReview({
    S, normalizedText, I, MIDAM_COMM_INSULATORS, MIDAM_POWER_INSULATORS,
    text, add, pick, isComedProject, rowsForPole, normalizedInsulator
  });
  const { addOlssonWireChecks } = global.OlssonProject.createReview({
    I, MIDAM_COMM_INSULATORS, MIDAM_POWER_INSULATORS,
    text, normalizedText, add, pick, isOlssonProject, rowsForPole, normalizedInsulator
  });

  const {
    workbookHasFinalReviewData, heightValue, addIntecEquipmentChecks, addFinalChecks
  } = global.ExcelFinalChecks.create({
    S, H, poleResolutionOf, ownerDisplayOf, ownerImportedOf, text, normalizedText,
    normalizedOwner, check, add, rows, headers, pick, isIntecProject, rowsForPole
  });

  const { addIntecBackspanMidspanChecks } = global.IntecProject.createReview({
    S, I, spanRelationOf, text, normalizedText, add, pick, spanDescription, rowsForPole, heightValue
  });

  function finalizeResult(result) {
    result.hoaStatus = statusFromChecks(result.checks, "HOA");
    result.finalStatus = result.finalApplicable === false
      ? "NOT_APPLICABLE"
      : statusFromChecks(result.checks, "FINAL");
    const statuses = [result.hoaStatus, result.finalStatus]
      .filter(status => !["NOT_READY", "NOT_APPLICABLE"].includes(status));
    result.overallStatus = statuses.includes("ERROR") ? "ERROR" : statuses.includes("WARNING") ? "WARNING" : "PASS";
    const applicableProblems = result.checks.filter(item => item.applicable !== false && !item.ignored && ["ERROR", "WARNING"].includes(item.status));
    if (!applicableProblems.length) {
      result.checks.push(check({
        poleId: result.poleId, phase: "HOA", section: "Review", code: "ALL_APPLICABLE_CHECKS_PASSED", status: "PASS",
        title: "Review", message: "PASS — All applicable checks passed."
      }));
    }
    return result;
  }

  function naturalCompare(a, b) {
    return text(a).localeCompare(text(b), undefined, { numeric: true, sensitivity: "base" });
  }

  function sortResults(results) {
    // Review order follows the job sequence at all times. Severity remains
    // visible in badges and borders but never rearranges the physical route.
    return results.sort((a, b) => naturalCompare(a.sequence || a.poleId, b.sequence || b.poleId));
  }

  function buildSummary(results, globalChecks) {
    const activeGlobalChecks = globalChecks.filter(item => !item.ignored);
    const active = results.flatMap(result => result.checks).filter(item => item.applicable !== false && !item.ignored);
    return {
      activeWarnings: active.filter(item => item.status === "WARNING").length + activeGlobalChecks.filter(item => item.status === "WARNING").length,
      activeErrors: active.filter(item => item.status === "ERROR").length + activeGlobalChecks.filter(item => item.status === "ERROR").length,
      flaggedPoles: results.filter(result => result.overallStatus !== "PASS").length,
      errors: results.filter(result => result.overallStatus === "ERROR").length + activeGlobalChecks.filter(item => item.status === "ERROR").length,
      warnings: results.filter(result => result.overallStatus === "WARNING").length + activeGlobalChecks.filter(item => item.status === "WARNING").length,
      passed: results.filter(result => result.overallStatus === "PASS").length,
      finalNotReady: results.filter(result => result.finalStatus === "NOT_READY").length,
      total: results.length
    };
  }

  const projectWireChecks = global.ExcelReviewWireChecks.create({
    add,
    I,
    isIntecProject,
    normalizedInsulator,
    normalizedText,
    pick,
    rowsForPole,
    text
  });

  function runReview() {
    const previous = current;
    indexes = buildIndexes();
    try {
      return S().withRelations ? S().withRelations(reviewWorkbook) : reviewWorkbook();
    } catch (error) {
      current = previous;
      throw error;
    } finally {
      indexes = null;
    }
  }

  function reviewWorkbook() {
    current = emptyResults();
    const entries = collectionEntries();
    indexes.entries = groupBy(entries, entry => normalizedText(entry.poleId));
    const maps = collectionMaps(entries);
    const spans = groupBy(spanModels(entries, maps), span => normalizedText(span.fromPole));
    const environmentPairsSeen = new Set();
    const finalReviewApplicable = workbookHasFinalReviewData();

    if (!hasHeader("collection", ["Id"])) {
      current.globalChecks.push(check({
        phase: "HOA", section: "Collection", code: "MISSING_ID_COLUMN", status: "ERROR",
        title: "Collection Id Column", message: "Collection is missing the Id column.", expected: "Id column", actual: "Missing"
      }));
    }
    addUnassignedAnchorChecks(current.globalChecks);

    current.results = entries.map(entry => {
      const result = {
        poleId: entry.displayPoleId,
        sourcePoleId: entry.sourcePoleId || entry.poleId,
        sequence: entry.sequence,
        sourceRow: entry.sourceRow,
        hoaStatus: "PASS",
        finalStatus: finalReviewApplicable ? "NOT_READY" : "NOT_APPLICABLE",
        finalApplicable: finalReviewApplicable,
        overallStatus: "PASS",
        checks: []
      };
      const poleSpans = spans.get(normalizedText(entry.poleId)) || [];
      addCollectionChecks(result, entry);
      addAnchorChecks(result, entry.poleId);
      addSpanCountChecks(result, poleSpans);
      addIntecBackspanMidspanChecks(result, entry.poleId, poleSpans);
      addLinkedCollectionChecks(result, poleSpans, maps);
      addReciprocalChecks(result, poleSpans, spans);
      addEnvironmentChecks(result, poleSpans, spans, environmentPairsSeen);
      if (entry.poleId) projectWireChecks.addCommunicationSizeChecks(result, entry.poleId);
      if (entry.poleId) projectWireChecks.addIntecWireChecks(result, entry.poleId);
      if (entry.poleId) addOlssonWireChecks(result, entry.poleId);
      if (entry.poleId) addIntecEquipmentChecks(result, entry.poleId);
      if (entry.poleId) addMidAmChecks(result, entry.poleId);
      if (entry.poleId) addComedChecks(result, entry.poleId);
      if (finalReviewApplicable) addFinalChecks(result, entry);
      return finalizeResult(result);
    });

    current.results = sortResults(current.results);
    current.reviewedAt = new Date().toISOString();
    current.summary = buildSummary(current.results, current.globalChecks);
    return current;
  }

  function reviewPole(poleId) {
    const wanted = normalizedText(poleId);
    return current.results.find(result => normalizedText(result.poleId) === wanted)
      || current.results.find(result => normalizedText(result.sourcePoleId || result.poleId) === wanted)
      || null;
  }

  function getResults() {
    return current.results;
  }

  function getSummary() {
    return current.summary;
  }

  function getReviewState() {
    return current;
  }

  function clearResults() {
    current = emptyResults();
  }

  function setCheckIgnored(ignoreKey, ignored) {
    const key = text(ignoreKey);
    if (!key) return current;
    const state = S().getState();
    state.excelReviewIgnoredChecks = state.excelReviewIgnoredChecks || {};
    if (ignored) state.excelReviewIgnoredChecks[key] = true;
    else delete state.excelReviewIgnoredChecks[key];
    const affected = new Set();
    [...current.globalChecks, ...current.results.flatMap(result => result.checks || [])]
      .filter(item => item.ignoreKey === key)
      .forEach(item => { item.ignored = Boolean(ignored); if (item.poleId) affected.add(item.poleId); });
    refreshIgnoredResultStatuses(affected);
    return current;
  }

  function checksForWarnings(phase) {
    const wantedPhase = phase === "FINAL" ? "FINAL" : "HOA";
    return [
      ...(current.globalChecks || []),
      ...(current.results || []).flatMap(result => result.checks || [])
    ].filter(item => item.phase === wantedPhase && item.status === "WARNING");
  }

  function setAllWarningsIgnored(phase, ignored) {
    const warnings = checksForWarnings(phase);
    const state = S().getState();
    state.excelReviewIgnoredChecks = state.excelReviewIgnoredChecks || {};
    const affected = new Set();
    warnings.forEach(item => {
      if (!item.ignoreKey) return;
      if (ignored) state.excelReviewIgnoredChecks[item.ignoreKey] = true;
      else delete state.excelReviewIgnoredChecks[item.ignoreKey];
      item.ignored = Boolean(ignored);
      if (item.poleId) affected.add(item.poleId);
    });
    refreshIgnoredResultStatuses(affected);
    return current;
  }

  function refreshIgnoredResultStatuses(poleIds) {
    for (const result of current.results) {
      if (!poleIds.has(result.poleId)) continue;
      result.checks = result.checks.filter(item => item.code !== "ALL_APPLICABLE_CHECKS_PASSED");
      finalizeResult(result);
    }
    current.summary = buildSummary(current.results, current.globalChecks);
  }

  function warningControlState(phase) {
    const warnings = checksForWarnings(phase);
    return {
      count: warnings.length,
      ignoredCount: warnings.filter(item => item.ignored).length,
      allIgnored: warnings.length > 0 && warnings.every(item => item.ignored)
    };
  }

  /** @namespace ExcelReview */
  global.ExcelReview = {
    runReview,
    reviewPole,
    getResults,
    getSummary,
    getReviewState,
    setCheckIgnored,
    setAllWarningsIgnored,
    warningControlState,
    clearResults,
    restoreResults(review) { current = review; }
  };
})(window);
