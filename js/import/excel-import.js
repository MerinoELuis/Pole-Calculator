(function (global) {
  "use strict";

  // ExcelImport translates workbook sheets into the normalized graph stored in
  // AppStore. Flexible header matching keeps imports resilient to export drift.
  const S = () => global.AppStore;
  const H = () => global.HeightUtils;
  const {
    collectionCsv,
    rowsToObjects,
    normalizeNumericProjectIdentifiers,
    sheetSnapshot,
    normalizeHeaderName,
    isBlank,
    truthyCell,
    hasBirthmarkValue,
    findKey,
    pick,
    findSheet,
    cleanHeight,
    heightFromMeters,
    pickDisplayValue,
    heightFromRow,
    parsePoleHeightFromType
  } = global.ImportNormalizers.create(global.HeightUtils);

  const ANSI_POLE_CLASSES = ["H6", "H5", "H4", "H3", "H2", "H1", "1", "2", "3", "4", "5", "6", "7", "9", "10"];
  const ANSI_CLASS_TABLE = {
    20: [null, null, null, null, null, null, 31, 29, 27, 25, 23, 21, 19.6, 17.6, 14],
    25: [null, null, null, null, null, null, 33.5, 31.5, 29.5, 27.5, 25.5, 23, 21.5, 19.5, 15],
    30: [null, null, null, null, null, null, 36.5, 34, 32, 29.5, 27.5, 25, 23.5, 20.5, null],
    35: [null, null, null, null, null, null, 39, 36.5, 34, 31.5, 29, 27, 25, null, null],
    40: [null, null, 51, 48.5, 46, 43.5, 41, 38.5, 36, 33.5, 31, 28.5, null, null, null],
    45: [58.5, 56, 53.5, 51, 48.5, 45.5, 43, 40.5, 37.5, 35, 32.5, 30, null, null, null],
    50: [61, 58.5, 55.5, 53, 50.5, 47.5, 45, 42, 39, 36.5, 34, null, null, null, null],
    55: [63.5, 60.5, 58, 55, 52, 49.5, 46.5, 43.5, 40.5, 38, null, null, null, null, null],
    60: [65.5, 62.5, 59.5, 57, 54, 51, 48, 45, 42, 39, null, null, null, null, null],
    65: [67.5, 64.5, 61.5, 58.5, 55.5, 52.5, 49.5, 46.5, 43.5, 40.5, null, null, null, null, null],
    70: [69, 66.5, 63.5, 60.5, 57, 54, 51, 48, 45, 41.5, null, null, null, null, null],
    75: [71, 68, 65, 62, 59, 55.5, 52.5, 49, 46, null, null, null, null, null, null],
    80: [72.5, 69.5, 66.5, 63.5, 60, 57, 54, 50.5, 47, null, null, null, null, null, null],
    85: [74.5, 71.5, 68, 65, 61.5, 58.5, 55, 51.5, 48, null, null, null, null, null, null],
    90: [76, 73, 69.5, 66.5, 63, 59.5, 56, 53, 49, null, null, null, null, null, null],
    95: [77.5, 74.5, 71, 67.5, 64.5, 61, 57, 54, null, null, null, null, null, null, null],
    100: [79, 76, 72.5, 69, 65.5, 62, 58.5, 55, null, null, null, null, null, null, null],
    105: [80.5, 77, 74, 70.5, 67, 63, 59.5, 56, null, null, null, null, null, null, null],
    110: [82, 78.5, 75, 71.5, 68, 64.5, 60.5, 57, null, null, null, null, null, null, null],
    115: [83.5, 80, 76.5, 72.5, 69, 65.5, 61.5, 58, null, null, null, null, null, null, null],
    120: [85, 81, 77.5, 74, 70, 66.5, 62.5, 59, null, null, null, null, null, null, null],
    125: [86, 82.5, 78.5, 75, 71, 67.5, 63.5, 59.5, null, null, null, null, null, null, null]
  };
  const ANSI_APPROX_GROUNDLINE_DISTANCE = {
    20: 4,
    25: 5,
    30: 5.5,
    35: 6,
    40: 6,
    45: 6.5,
    50: 7,
    55: 7.5,
    60: 8,
    65: 8.5,
    70: 9,
    75: 9.5,
    80: 10,
    85: 10.5,
    90: 11,
    95: 11,
    100: 11,
    105: 12,
    110: 12,
    115: 12,
    120: 12,
    125: 12
  };

  // OPPD permitted pole types used by the Olsson Pole Type Check.
  const OPPD_POLE_TYPES = [
    "30-6", "30-4",
    "35-6", "35-4", "35-2",
    "40-6", "40-4", "40-2",
    "45-4", "45-2",
    "50-4", "50-2",
    "55-4", "55-2",
    "60-4", "60-2"
  ];
  const OPPD_POLE_HEIGHTS = Array.from(new Set(OPPD_POLE_TYPES
    .map(type => Number(type.split("-")[0])))).sort((a, b) => a - b);

  function oppdRecommendedClass(calculatedClass, height) {
    const allowed = OPPD_POLE_TYPES
      .filter(type => Number(type.split("-")[0]) === Number(height))
      .map(type => Number(type.split("-")[1]))
      .sort((a, b) => a - b);
    if (!allowed.length) return "";
    const numeric = Number(String(calculatedClass || "").trim());
    if (!Number.isFinite(numeric)) return "";
    // OPPD's conservative rule: 1 -> 2, 3 -> 4, and 5 -> 6.
    return String(allowed.find(value => value >= numeric) ?? allowed[allowed.length - 1]);
  }

  function oppdRecommendedHeight(calculatedHeight) {
    const numeric = Number(calculatedHeight);
    if (!Number.isFinite(numeric)) return "";
    return OPPD_POLE_HEIGHTS.filter(height => height <= numeric).pop() || "";
  }

  function isOppdPoleTypeAllowed(height, classValue) {
    const numericHeight = Number(height);
    const numericClass = Number(String(classValue || "").trim());
    if (!Number.isFinite(numericHeight) || !Number.isFinite(numericClass)) return false;
    return OPPD_POLE_TYPES.includes(`${numericHeight}-${numericClass}`);
  }

  function isOlssonPoleClassProfile(data = {}) {
    const explicit = String(data.projectProfile || "").toUpperCase();
    if (explicit) return explicit === "OLSSON_OPPD";
    const state = S()?.getState?.();
    return String(state?.settings?.projectProfile || "").toUpperCase() === "OLSSON_OPPD";
  }

  function parseNumber(value) {
    if (isBlank(value)) return null;
    const match = String(value).replace(/,/g, "").match(/-?\d+(?:\.\d+)?/);
    if (!match) return null;
    const n = Number(match[0]);
    return Number.isFinite(n) ? n : null;
  }

  function parseImportedType(typeValue) {
    const parts = String(typeValue || "").split(">").map(part => part.trim()).filter(Boolean);
    const height = parts.length >= 3 ? parseNumber(parts[2]) : parseNumber(parts[parts.length - 1]);
    return {
      species: parts[0] || "",
      classValue: parts.length >= 2 ? parts[1] : "",
      height: height === null ? "" : height
    };
  }

  function roundPoleLengthFromTip(tipHeight) {
    const tipInches = H().parseHeight(tipHeight);
    if (tipInches === null) return "";
    const totalFeet = (tipInches / 12) * 1.10 + 2;
    // IKE estimates can land just above a standard length because embedment is
    // inferred. Keep tiny overages on the lower length, but move up once the
    // estimate is meaningfully past that boundary.
    const lower = Math.floor(totalFeet / 5) * 5;
    const overLower = totalFeet - lower;
    return overLower <= 1 ? lower : lower + 5;
  }

  function classFromAnsiTable(height, circumference) {
    const row = ANSI_CLASS_TABLE[height];
    if (!row || circumference === null) return "";
    let match = null;
    row.forEach((minimum, index) => {
      if (minimum === null || minimum === undefined) return;
      if (minimum <= circumference && (!match || minimum > match.minimum)) {
        match = { classValue: ANSI_POLE_CLASSES[index], minimum };
      }
    });
    return match || null;
  }

  function recalculatePoleClassCheck(data = {}) {
    const importedType = String(data.importedType || "").trim();
    const parsedType = parseImportedType(importedType);
    const manualDiameter = parseNumber(data.manualDiameter);
    const importedDiameter = parseNumber(data.importedDiameter);
    const importedCircumference = parseNumber(data.importedCircumference ?? data.circumference);
    const diameterForCalc = manualDiameter;
    const circumference = diameterForCalc === null
      ? (importedCircumference ?? (importedDiameter === null ? null : Number((importedDiameter * 3.14).toFixed(2))))
      : Number((diameterForCalc * 3.14).toFixed(2));
    const calculatedHeight = roundPoleLengthFromTip(data.tip);
    const tableMatch = classFromAnsiTable(calculatedHeight, circumference);
    const calculatedClass = tableMatch?.classValue || "";
    const useOppdRule = isOlssonPoleClassProfile(data);
    const recommendedHeight = useOppdRule ? oppdRecommendedHeight(calculatedHeight) : calculatedHeight;
    const recommendedClass = useOppdRule ? oppdRecommendedClass(calculatedClass, recommendedHeight) : calculatedClass;
    const species = parsedType.species || "Pole";
    const hasCircumference = circumference !== null;
    // When an Olsson collection row has no circumference, the class cannot be
    // validated from the OPPD table.  In that case only the calculated height
    // is authoritative; the imported class is intentionally ignored.
    const typeMatchesOppdHeight = useOppdRule
      && Number(parsedType.height) === Number(recommendedHeight);
    const expectedType = useOppdRule && !hasCircumference
      ? (typeMatchesOppdHeight
        ? importedType
        : (recommendedHeight ? `${species} > 2/4/6 > ${recommendedHeight}` : importedType))
      : (recommendedClass && recommendedHeight
        ? `${species} > ${recommendedClass} > ${recommendedHeight}`
        : "");
    const importedClass = String(parsedType.classValue || "").toUpperCase();
    const expectedClass = String((useOppdRule ? recommendedClass : calculatedClass) || "").toUpperCase();
    const tipIsValid = H().parseHeight(data.tip) !== null;
    const birthmarkExists = data.birthmarkExists === undefined
      ? hasBirthmarkValue(data.birthmark)
      : Boolean(data.birthmarkExists);
    // Keep the imported fact separate from the operator's review choice. New
    // imports start active when a Birthmark value exists, while saved/manual
    // edits can explicitly enable or disable the authority used by the check.
    const birthmarkActive = data.birthmarkActive === undefined
      ? birthmarkExists
      : Boolean(data.birthmarkActive);
    // An active Birthmark is authoritative for type/class checks in every
    // project, but a valid Tip measurement is still required for Pole Type.
    const birthmarkClassAuthority = birthmarkActive && tipIsValid;
    const birthmarkClassOverride = birthmarkClassAuthority
      && Boolean(tableMatch)
      && Boolean(importedClass)
      && importedClass !== expectedClass;
    const issues = [];

    if (!tipIsValid) issues.push("Missing Tip");
    if (circumference === null && !useOppdRule && !birthmarkClassAuthority) issues.push("Missing Circumference");
    if (!importedType && !birthmarkClassAuthority) issues.push("Missing Type");
    if (calculatedHeight && !ANSI_CLASS_TABLE[calculatedHeight] && !birthmarkClassAuthority) issues.push("No reference height row");
    if (useOppdRule && !hasCircumference) {
      // No circumference means there is no class check for Olsson.  Keep the
      // normal missing-type and height checks below, but do not reject a row
      // solely because its imported class is not one of the OPPD classes.
    } else {
      if (data.tip && circumference !== null && !tableMatch && !birthmarkClassAuthority) issues.push("No table match");
      if (tableMatch && importedClass && importedClass !== expectedClass && !birthmarkClassOverride) issues.push("Class mismatch");
    }
    if (calculatedHeight && parsedType.height && Number(parsedType.height) !== Number(calculatedHeight) && !birthmarkClassAuthority) {
      issues.push("Height mismatch");
    }

    return {
      ...data,
      manualDiameter: String(data.manualDiameter || ""),
      circumference: circumference === null ? "" : String(circumference),
      calculatedHeight: calculatedHeight || "",
      calculatedClass,
      recommendedHeight: recommendedHeight || "",
      recommendedClass,
      expectedType,
      birthmark: String(data.birthmark ?? ""),
      birthmarkExists,
      birthmarkActive,
      birthmarkClassOverride,
      status: issues.length ? issues.join(", ") : "OK",
      tableMinimumCircumference: tableMatch?.minimum || "",
      circumferenceSource: diameterForCalc === null ? (importedCircumference === null ? "Imported diameter" : "Collection") : "Manual diameter"
    };
  }

  function buildPoleClassChecks(collectionRows) {
    return latestCollectionRowsByPoleIdentity(collectionRows).map(row => {
      const poleId = String(pick(row, ["Id", "Pole ID", "PoleId", "PoleName", "Structure Number", "Pole"], { contains: false })).trim();
      if (!poleId) return null;
      const importedType = String(pick(row, ["Type", "Pole Type"])).trim();
      const tipHeight = heightFromRow(row, ["Tip.display", "Tip Display"], ["Tip"]);
      const circumferenceRaw = pick(row, ["Circumference", "Circumfer", "Circumference (\")", "Ground Circumference"], { contains: true });
      const diameterRaw = pick(row, ["Diameter", "Groundline Diameter"], { contains: true });
      const birthmarkRaw = pick(row, ["Birthmark", "Birth Mark", "Birthmark Photos", "Birth Mark Photos"], { contains: true });
      const yearInstalledRaw = pick(row, ["Year Installed"], { contains: false });
      const state = S()?.getState?.();

      return recalculatePoleClassCheck({
        poleId,
        tip: tipHeight,
        importedCircumference: parseNumber(circumferenceRaw) === null ? "" : String(parseNumber(circumferenceRaw)),
        importedDiameter: parseNumber(diameterRaw) === null ? "" : String(parseNumber(diameterRaw)),
        manualDiameter: "",
        importedType,
        yearInstalled: String(yearInstalledRaw ?? "").trim(),
        birthmark: birthmarkRaw,
        birthmarkExists: hasBirthmarkValue(birthmarkRaw),
        birthmarkActive: hasBirthmarkValue(birthmarkRaw),
        projectProfile: String(state?.settings?.projectProfile || "").toUpperCase(),
        metronetWI: String(state?.settings?.metronetWI || "").toUpperCase(),
        proposedOwner: String(state?.settings?.proposedOwner || ""),
        source: "Collection"
      });
    }).filter(Boolean);
  }

  function normalizeOwner(rawOwner, size) {
    const text = `${rawOwner || ""} ${size || ""}`.toLowerCase();
    if (/century\s*link|centurylink|\bctl\b|telco/.test(text)) return "CTL";
    if (/cable\s*one|cablevision|cox|catv/.test(text)) return "CATV";
    if (/vexus/.test(text)) return "Vexus";
    if (/wecom/.test(text)) return "Wecom";
    if (/fiber/.test(text)) return "FIBER";
    if (/communication/.test(text)) {
      const owner = normalizeImportedCommOwner(rawOwner);
      return owner || "COMM";
    }
    return "";
  }

  // Collection owners are supplied as labels such as
  // "COMMUNICATION > Cox Communications". Keep the actual owner identity
  // while removing the category prefix and generic Communications suffix so
  // every imported row and its generated MR use one consistent label.
  function normalizeImportedCommOwner(rawOwner) {
    return String(rawOwner || "")
      .replace(/^COMMUNICATION\s*>\s*/i, "")
      .replace(/\s+communications?$/i, "")
      .trim();
  }

  function ownerMatchToken(value) {
    return String(value || "")
      .replace(/^COMMUNICATION\s*>\s*/i, "")
      .replace(/,\s*.*$/, "")
      .toLowerCase()
      .replace(/[^a-z0-9]/g, "");
  }

  function ownersMatchForAnchorGuy(anchorOwner, spanComm) {
    const anchor = ownerMatchToken(anchorOwner);
    if (!anchor) return false;
    return [spanComm.owner, spanComm.ownerBase, spanComm.rawOwner]
      .map(ownerMatchToken)
      .filter(Boolean)
      .some(token => token === anchor || token.includes(anchor) || anchor.includes(token));
  }

  function isUtilityAnchorGuyOwner(owner) {
    return /^utility\s*>/i.test(String(owner || "").trim());
  }

  function parseAttachmentSize(value) {
    const raw = String(value || "").trim();
    if (!raw) {
      return {
        attachmentSizeRaw: "",
        attachmentMessenger: "",
        attachmentFiber: "",
        attachmentDirection: "",
        attachmentDirectionTokens: []
      };
    }

    const directionGroups = Array.from(raw.matchAll(/\(([^)]+)\)/g))
      .map(match => String(match[1] || "").trim())
      .filter(Boolean);
    const attachmentDirection = directionGroups.join(" / ");
    const withoutDirection = raw.replace(/\s*\([^)]+\)/g, "").trim();
    const parts = withoutDirection.split(/\s+/).filter(Boolean);
    const attachmentMessenger = parts.shift() || "";
    const attachmentFiber = parts.join(" ");
    const attachmentDirectionTokens = directionGroups
      .flatMap(group => group.split(/[\/,;\s]+/))
      .map(token => token.trim().toUpperCase())
      .filter(Boolean)
      .filter((token, index, tokens) => tokens.indexOf(token) === index);

    return {
      attachmentSizeRaw: raw,
      attachmentMessenger,
      attachmentFiber,
      attachmentDirection,
      attachmentDirectionTokens
    };
  }

  function importMakeReadyReferences(makeReadyRows) {
    return makeReadyRows.map(row => {
      const poleId = resolveImportedPoleId(pick(row, ["Id", "Pole ID", "PoleId", "Pole", "Structure Number"]));
      const attachmentSize = parseAttachmentSize(pick(row, ["Attachment Size"], { contains: true }));
      if (!poleId && !attachmentSize.attachmentSizeRaw) return null;
      return S().createMakeReadyReference({
        poleId,
        collectionId: String(pick(row, ["collectionId", "Collection ID"], { contains: false })).trim(),
        makeReadyIndex: pick(row, ["Make Ready Index", "MR Index"], { contains: true }),
        makeReadyId: pick(row, ["Make Ready Id", "Make Ready ID", "MR ID"], { contains: true }),
        ...attachmentSize,
        attachmentType: pick(row, ["Attachment Type"], { contains: true }),
        attachmentHeight: heightFromRow(row, ["Attachment Height.display", "Attachment Height Display"], ["Attachment Height"]),
        proposedMidspan: heightFromRow(row, ["Proposed Mid Span.display", "Proposed Midspan.display", "Proposed Mid Span Display"], ["Proposed Mid Span", "Proposed Midspan"]),
        makeReadyNotes: pick(row, ["Make Ready Notes", "MR Notes", "Notes"], { contains: true }),
        commTransfers: pick(row, ["Comm Transfers"], { contains: true }),
        raw: row
      });
    }).filter(Boolean);
  }

  function fallbackOwner(rawOwner, size, wireId) {
    const raw = String(rawOwner || "").replace(/^COMMUNICATION\s*>\s*/i, "").trim();
    if (raw) return raw;
    const text = String(size || "").trim();
    if (text) return text.split(">")[0].trim() || text;
    return wireId ? `UNKNOWN-${wireId}` : "UNKNOWN_COMM";
  }

  function isCommunicationWire(row) {
    const rawOwner = String(pick(row, ["Owner", "owner"])).trim();
    const size = String(pick(row, ["Size", "Size.display", "Wire Size"])).trim();
    const text = `${rawOwner} ${size}`.toLowerCase();
    if (/^utility\s*>/i.test(rawOwner)) return false;
    if (/primary|neutral|secondary|transformer|service\s+drop|street\s*light/i.test(size)) return false;
    return /communication|catv|telco|fiber|cable\s*one|cablevision|century\s*link|centurylink|cox|vexus|wecom/i.test(text);
  }

  function isPowerWire(row) {
    const rawOwner = String(pick(row, ["Owner", "owner"])).trim();
    const size = String(pick(row, ["Size", "Size.display", "Wire Size"])).trim();
    const text = `${rawOwner} ${size}`.toLowerCase();
    return /^utility\s*>/i.test(rawOwner) || /primary|neutral|secondary|transformer/i.test(text);
  }

  function directionFromBearingDisplay(value) {
    const text = String(value || "").trim();
    if (!text) return { direction: "", degrees: "" };
    const n = Number(text.replace(/°/g, "").trim());
    if (!Number.isFinite(n)) return { direction: text, degrees: "" };
    const normalized = (((n % 360) + 360) % 360);
    const dirs8 = ["N", "NE", "E", "SE", "S", "SW", "W", "NW"];
    const index = Math.round(normalized / 45) % 8;
    return { direction: dirs8[index], degrees: Number(normalized.toFixed(2)) };
  }

  function normalizeEnvironment(value) {
    const raw = String(value || "").trim();
    if (!raw) return "NONE";
    const normalized = raw
      .toUpperCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/[^A-Z0-9]+/g, "_")
      .replace(/^_+|_+$/g, "");
    const aliases = {
      NONE: "NONE",
      NO_DATA: "NONE",
      STREET: "STREET",
      VEHICULAR_TRAFFIC_STREET_ALONG_STREET_DRIVEWAY_ALLEY: "STREET",
      ALONG_STREET: "STREET",
      DRIVEWAY: "RESIDENTIAL_DRIVEWAY",
      HIGHWAY: "HIGHWAY",
      STATE_HIGHWAYS_AND_INTERSTATES: "HIGHWAY",
      PEDESTRIAN: "PEDESTRIAN",
      NO_VEHICULAR_TRAFFIC_PEDESTRIAN_ONLY_BACKYARD: "PEDESTRIAN",
      BACKYARD: "PEDESTRIAN",
      PARALLEL_TO_STREET: "PARALLEL_TO_STREET",
      OBSTRUCTED_PARALLEL_TO_STREET: "OBSTRUCTED_PARALLEL_TO_STREET",
      UNLIKELY_PARALLEL_TO_STREET: "UNLIKELY_PARALLEL_TO_STREET",
      RESIDENTIAL_DRIVEWAY: "RESIDENTIAL_DRIVEWAY",
      COMMERCIAL_DRIVEWAY: "COMMERCIAL_DRIVEWAY",
      PARKING_LOT: "PARKING_LOT",
      ALLEY: "ALLEY",
      RAILROAD: "RAILROAD",
      RURAL: "RURAL",
      FARM: "FARM",
      CULTIVATED_FARM_FIELDS_FOREST_INDUSTRIAL_SITES: "FARM",
      WATER_WITH_SAILBOATS: "WATER_WITH_SAILBOATS",
      WATER_SAILBOATS: "WATER_WITH_SAILBOATS",
      WATER_WITHOUT_SAILBOATS: "WATER_WITHOUT_SAILBOATS",
      WATER_NO_SAILBOATS: "WATER_WITHOUT_SAILBOATS",
      TROLLEY: "TROLLEY"
    };
    return aliases[normalized] || normalized;
  }

  function clearanceForEnvironment(environment) {
    return S().defaultEnvironmentClearance
      ? S().defaultEnvironmentClearance(environment)
      : ((S().ENVIRONMENT_OPTIONS || []).find(item => item.value === environment)?.clearance || "");
  }

  function latestCollectionRowsByPoleIdentity(collectionRows) {
    const winners = new Map();
    (collectionRows || []).forEach((row, index) => {
      const poleId = String(pick(row, ["Id", "Pole ID", "PoleId", "PoleName", "Structure Number", "Pole"], { contains: false })).trim();
      const canonical = S().canonicalPoleIdentity
        ? S().canonicalPoleIdentity(poleId)
        : poleId.replace(/\s+/g, " ").toUpperCase();
      if (!canonical) return;
      const timestampRaw = pick(row, ["updatedAt", "Updated At", "collectedAt", "Collected At"]);
      const parsedTimestamp = Date.parse(String(timestampRaw || ""));
      const timestamp = Number.isFinite(parsedTimestamp) ? parsedTimestamp : 0;
      const previous = winners.get(canonical);
      // A Collection row is a revision when its pole ID differs only by
      // removable suffix descriptors. Keep the latest fact row as the one
      // normalized pole; the unmodified workbook rows stay in Excel Review.
      if (!previous || timestamp >= previous.timestamp) winners.set(canonical, { index, timestamp });
    });
    const winningIndexes = new Set(Array.from(winners.values(), entry => entry.index));
    return (collectionRows || []).filter((row, index) => {
      const poleId = String(pick(row, ["Id", "Pole ID", "PoleId", "PoleName", "Structure Number", "Pole"], { contains: false })).trim();
      return !poleId || winningIndexes.has(index);
    });
  }

  function importAppStateSheet(workbook) {
    const sheet = findSheet(workbook, ["AppState"]);
    if (!sheet) return null;
    const cell = sheet.flat().find(value => typeof value === "string" && value.trim().startsWith("{"));
    if (!cell) return null;
    return S().setState(validatedJobState(JSON.parse(cell)));
  }

  function importExportedTables(workbook) {
    const polesSheet = findSheet(workbook, ["Poles"]);
    const spansSheet = findSheet(workbook, ["Spans"]);
    const spanCommsSheet = findSheet(workbook, ["SpanComms"]);
    const spanSidesSheet = findSheet(workbook, ["SpanSides"]);
    const spanPowerSheet = findSheet(workbook, ["SpanPower"]);
    const makeReadyRefsSheet = findSheet(workbook, ["MakeReadyRefs", "Make Ready References"]);
    if (!polesSheet && !spansSheet && !spanCommsSheet && !spanSidesSheet && !spanPowerSheet && !makeReadyRefsSheet) return null;

    const state = S().resetState();
    state.importedFileName = "Reimported exported Excel";
    state.autoCreateSpanComms = false;

    rowsToObjects(polesSheet || [], "Poles").forEach(row => {
      const poleId = String(pick(row, ["poleId", "Pole ID", "Id"])).trim();
      if (!poleId) return;
      S().upsertPole(S().createPole({
        poleId,
        collectionId: pick(row, ["collectionId", "Collection ID"], { contains: false }),
        sequence: pick(row, ["sequence", "Sequence"]),
        poleHeight: pick(row, ["poleHeight", "Height", "Altura"]),
        tipHeight: pick(row, ["tipHeight", "Tip Height"]),
        lowPower: pick(row, ["lowPower", "Low Power", "Low Power Attachment"], { contains: true }),
        maxCommHeight: pick(row, ["maxCommHeight", "Max Height", "Altura Max"]),
        topComm: pick(row, ["topComm", "Top Comm"]),
        lowComm: pick(row, ["lowComm", "Low Comm"]),
        owner: pick(row, ["owner", "Owner"]),
        poleType: pick(row, ["poleType", "Pole Type", "Type"]),
        isGenerated: String(pick(row, ["isGenerated", "Generated"])).toLowerCase() === "yes",
        notes: pick(row, ["notes", "Notas"])
      }));
    });

    rowsToObjects(spansSheet || [], "Spans").forEach(row => {
      const spanId = String(pick(row, ["spanId", "Span ID"])).trim();
      if (!spanId) return;
      S().upsertSpan(S().createSpan(
        spanId,
        String(pick(row, ["fromPole", "From Pole", "Pole"])).trim(),
        String(pick(row, ["toPole", "To Pole", "Other Pole"])).trim(),
        pick(row, ["direction", "Direction", "Dir"]),
        pick(row, ["notes", "Notas"]),
        {
          spanRelation: pick(row, ["type", "Type"]),
          spanIndex: pick(row, ["spanIndex", "Span Index"]),
          length: pick(row, ["length", "Span Length"]),
          lengthDisplay: pick(row, ["lengthDisplay", "Span Length.display"], { contains: true }),
          environment: pick(row, ["environment", "Environment"]) || "NONE",
          environmentClearance: pick(row, ["environmentClearance", "Environment Clearance", "Env Clearance"]),
          midspanLowPower: pick(row, ["midspanLowPower", "Midspan Low Power"]),
          sourceMidspanLowPower: pick(row, ["sourceMidspanLowPower", "Source Midspan Low Power"]),
          midspanMaxCommHeight: pick(row, ["midspanMaxCommHeight", "Max Midspan Comm", "Midspan Max Comm"]),
          bearingDegrees: pick(row, ["bearingDegrees", "Bearing Degrees"]),
          importedRelation: pick(row, ["rawType", "Raw Type"]),
          sourceCollectionId: pick(row, ["sourceCollectionId"]),
          linkedCollectionId: pick(row, ["linkedCollectionId"]),
          isGeneratedOtherPole: String(pick(row, ["isGeneratedOtherPole"])).toLowerCase() === "yes"
        }
      ));
    });

    rowsToObjects(spanSidesSheet || [], "SpanSides").forEach(row => {
      S().upsertSpanSide({
        spanId: String(pick(row, ["spanId", "Span ID"])).trim(),
        poleId: String(pick(row, ["poleId", "Pole ID"])).trim(),
        proposedHOA: pick(row, ["proposedHOA", "Proposed HOA", "Proposed"]),
        proposedHOAChange: pick(row, ["proposedHOAChange", "Cambio Proposed", "Proposed Change"]),
        nextPoleProposedAuto: /^(true|yes|1|si|sí)$/i.test(String(pick(row, ["nextPoleProposedAuto", "Next Pole Proposed Auto"]))),
        proposedMidspan: pick(row, ["proposedMidspan", "Proposed Midspan"]),
        ocalcMS: pick(row, ["ocalcMS", "O-CALC MS", "O-Calc MS"]),
        msProposed: pick(row, ["msProposed", "MS Proposed"]),
        finalMidspan: pick(row, ["finalMidspan", "Midspan final ajustado", "Final Midspan"]),
        clearanceMSReason: pick(row, ["clearanceMSReason", "Clearance MS Reason"]),
        endDrop: pick(row, ["endDrop", "End Drop"]),
        clearanceReference: pick(row, ["clearanceReference", "Clearance Reference"]),
        maxCommHeight: pick(row, ["maxCommHeight", "Max Height"]),
        notes: pick(row, ["notes", "Notas"])
      });
    });

    rowsToObjects(findSheet(workbook, ["Comms"]) || []).forEach(row => {
      const poleId = String(pick(row, ["poleId", "Pole ID", "Id"])).trim();
      const owner = normalizeImportedCommOwner(pick(row, ["owner", "Owner", "Comm"]));
      if (poleId && owner) S().upsertComm(poleId, owner, pick(row, ["existingHOA", "Existing HOA", "Altura actual"]), pick(row, ["notes", "Notas"]), {
        ownerCanonical: normalizeImportedCommOwner(pick(row, ["ownerBase", "Owner Base"])) || owner,
        ownerDisplay: owner,
        existingHOAChange: pick(row, ["existingHOAChange", "Existing HOA Change"]),
        pofActive: truthyCell(pick(row, ["pofActive", "POF", "POF Active"])),
        serviceDrop: truthyCell(pick(row, ["serviceDrop", "Service Drop"])),
        ownerImported: normalizeImportedCommOwner(pick(row, ["rawOwner", "Raw Owner"])) || owner,
        unknownOwner: String(pick(row, ["unknownOwner", "Unknown Owner"])).toLowerCase() === "yes",
        size: pick(row, ["size", "Size"]),
        wireId: pick(row, ["wireId", "Wire ID"])
      });
    });

    rowsToObjects(spanCommsSheet || [], "SpanComms").forEach(row => {
      const owner = normalizeImportedCommOwner(pick(row, ["owner", "Owner", "Comm"]));
      S().upsertSpanComm({
        spanId: String(pick(row, ["spanId", "Span ID"])).trim(),
        poleId: String(pick(row, ["poleId", "Pole ID"])).trim(),
        owner,
        ownerCanonical: normalizeImportedCommOwner(pick(row, ["ownerBase", "Owner Base"])) || owner,
        ownerDisplay: owner,
        existingHOA: pick(row, ["existingHOA", "Existing HOA"]),
        existingHOAChange: pick(row, ["existingHOAChange", "Existing HOA Change"]),
        otherHOA: pick(row, ["otherHOA", "Other HOA Height"]),
        otherHOAActive: truthyCell(pick(row, ["otherHOAActive", "Other HOA", "Other HOA Active"])),
        serviceDrop: truthyCell(pick(row, ["serviceDrop", "Service Drop"])),
        downGuy: truthyCell(pick(row, ["downGuy", "DG", "Down Guy", "Has DG"])),
        transferToNewPole: truthyCell(pick(row, ["transferToNewPole", "Transfer to New Pole", "Pole Transfer"])),
        resagServiceDrop: truthyCell(pick(row, ["resagServiceDrop", "Re-sag Service Drop", "Resag Service Drop"])),
        pofActive: truthyCell(pick(row, ["pofActive", "POF", "POF Active"])),
        difference: pick(row, ["difference", "Difference"]),
        remotePoleId: pick(row, ["remotePoleId", "Remote Pole"]),
        remoteHOA: pick(row, ["remoteHOA", "Remote HOA"]),
        ocalcMS: pick(row, ["ocalcMS", "O-Calc MS"]),
        midspan: pick(row, ["midspan", "Imported Midspan", "Midspan"]),
        calculatedMidspan: pick(row, ["calculatedMidspan", "Calculated Midspan"]),
        msProposed: pick(row, ["msProposed", "MS Proposed"]),
        finalMidspan: pick(row, ["finalMidspan", "Final Midspan", "Midspan final ajustado"]),
        mr: pick(row, ["mr", "MR", "Make Ready"]),
        notes: pick(row, ["notes", "Notas"]),
        ownerImported: normalizeImportedCommOwner(pick(row, ["rawOwner", "Raw Owner"])) || owner,
        unknownOwner: String(pick(row, ["unknownOwner", "Unknown Owner"])).toLowerCase() === "yes",
        size: pick(row, ["size", "Size"]),
        construction: pick(row, ["construction", "Construction"]),
        insulator: pick(row, ["insulator", "Insulator"]),
        wireId: pick(row, ["wireId", "Wire ID"]),
        wireIndex: pick(row, ["wireIndex", "Wire Index"])
      });
    });

    rowsToObjects(spanPowerSheet || [], "SpanPower").forEach(row => {
      S().addSpanPower({
        spanId: String(pick(row, ["spanId", "Span ID"])).trim(),
        poleId: String(pick(row, ["poleId", "Pole ID"])).trim(),
        label: pick(row, ["label", "Type", "Tipo"]),
        attachmentHeight: pick(row, ["attachmentHeight", "Attachment Height"]),
        attachmentHeightChange: pick(row, ["attachmentHeightChange", "Attachment Height Change", "HOA Change"]),
        midspan: pick(row, ["midspan", "Midspan"]),
        calculatedMidspan: pick(row, ["calculatedMidspan", "Calculated Midspan"]),
        size: pick(row, ["size", "Size"]),
        owner: pick(row, ["owner", "Owner"]),
        wireId: pick(row, ["wireId", "Wire ID"])
      });
    });

    state.makeReadyReferences = rowsToObjects(makeReadyRefsSheet || [], "Make Ready References").map(row => S().createMakeReadyReference({
      poleId: pick(row, ["poleId", "Pole ID", "Id"]),
      collectionId: pick(row, ["collectionId", "Collection ID"], { contains: false }),
      makeReadyIndex: pick(row, ["makeReadyIndex", "Make Ready Index"]),
      makeReadyId: pick(row, ["makeReadyId", "Make Ready ID"]),
      attachmentSizeRaw: pick(row, ["attachmentSizeRaw", "Attachment Size"]),
      attachmentMessenger: pick(row, ["attachmentMessenger", "Messenger"]),
      attachmentFiber: pick(row, ["attachmentFiber", "Fiber"]),
      attachmentDirection: pick(row, ["attachmentDirection", "Direction"]),
      attachmentDirectionTokens: String(pick(row, ["attachmentDirectionTokens", "Direction Tokens"])).split(/[|,]/).map(item => item.trim()).filter(Boolean),
      attachmentType: pick(row, ["attachmentType", "Attachment Type"]),
      attachmentHeight: pick(row, ["attachmentHeight", "Attachment Height"]),
      proposedMidspan: pick(row, ["proposedMidspan", "Proposed Midspan"]),
      makeReadyNotes: pick(row, ["makeReadyNotes", "Make Ready Notes"]),
      commTransfers: pick(row, ["commTransfers", "Comm Transfers"]),
      raw: row
    }));

    return S().normalizeState(state);
  }

  function buildCollectionIndex(collectionRows) {
    const byCollectionId = {};
    const byPoleId = {};
    const byCanonicalPoleId = {};
    const collectionPoleCandidates = {};

    latestCollectionRowsByPoleIdentity(collectionRows).forEach(row => {
      const collectionId = String(pick(row, ["collectionId", "Collection ID"], { contains: false })).trim();
      const poleId = String(pick(row, ["Id", "Pole ID", "PoleId", "PoleName", "Structure Number", "Pole"], { contains: false })).trim();
      const sequence = String(pick(row, ["Sequence", "Seq"])).trim();
      if (collectionId && poleId) {
        if (!collectionPoleCandidates[collectionId]) collectionPoleCandidates[collectionId] = new Set();
        collectionPoleCandidates[collectionId].add(poleId);
      }
      if (poleId) {
        byPoleId[poleId] = { collectionId, sequence };
        const canonical = S().canonicalPoleIdentity(poleId);
        if (canonical && !byCanonicalPoleId[canonical]) byCanonicalPoleId[canonical] = poleId;
      }
    });

    // A collection id is only a valid pole lookup when it identifies one
    // pole. Some exports repeat the job/collection id on every pole; using
    // the last row in that case makes every span point at the same pole.
    Object.entries(collectionPoleCandidates).forEach(([collectionId, poleIds]) => {
      if (poleIds.size === 1) byCollectionId[collectionId] = [...poleIds][0];
    });

    return { byCollectionId, byPoleId, byCanonicalPoleId };
  }

  function resolveCollectionPoleId(value, collectionIndex) {
    const raw = String(value || "").trim();
    if (!raw) return "";
    if (collectionIndex.byPoleId[raw]) return raw;
    return collectionIndex.byCanonicalPoleId[S().canonicalPoleIdentity(raw)] || raw;
  }

  function resolveImportedPoleId(value) {
    const raw = String(value || "").trim();
    if (!raw || S().getPole(raw)) return raw;
    const canonical = S().canonicalPoleIdentity(raw);
    const matches = Object.keys(S().getState().poles || {}).filter(poleId => S().canonicalPoleIdentity(poleId) === canonical);
    return matches.length === 1 ? matches[0] : raw;
  }

  function importPolesFromCollection(collectionRows, collectionIndex) {
    latestCollectionRowsByPoleIdentity(collectionRows).forEach(row => {
      const poleId = resolveCollectionPoleId(pick(row, ["Id", "Pole ID", "PoleId", "PoleName", "Structure Number", "Pole"], { contains: false }), collectionIndex);
      if (!poleId) return;

      const poleType = String(pick(row, ["Type", "Pole Type"])).trim();
      const lowPower = heightFromRow(
        row,
        ["Lowest Power.display", "Low Power Attachment.display", "Low Power Attachment Display", "Low Power Attachment", "Low Power.display"],
        ["Lowest Power", "Low Power Attachment", "Low Power"]
      );
      const tipHeight = heightFromRow(row, ["Tip.display", "Tip Display"], ["Tip"]);
      const poleHeight = parsePoleHeightFromType(poleType) || heightFromRow(row, ["Pole Height.display", "Height.display", "Length.display"], ["Pole Height", "Height", "Length"]);

      S().upsertPole(S().createPole({
        poleId,
        collectionId: String(pick(row, ["collectionId", "Collection ID"], { contains: false })).trim(),
        sequence: String(pick(row, ["Sequence", "Seq"])).trim(),
        poleHeight,
        tipHeight,
        lowPower,
        owner: String(pick(row, ["Owner"])).trim(),
        poleType,
        notes: "",
        metadata: {
          rawNote: String(pick(row, ["Note", "Notes", "Notas"])).trim(),
          status: pick(row, ["Status"]),
          vehicleAccessible: pick(row, ["Vehicle Accessible", "Vehicle Accessible (Y/N)"], { contains: true }),
          latitude: pick(row, ["Location.latitude"], { contains: true }),
          longitude: pick(row, ["Location.longitude"], { contains: true })
        }
      }));
    });
  }

  function buildSpanRecords(spanRows, collectionIndex) {
    // Span rows define the graph edges between poles. Unknown remote poles are
    // still created so the user can finish the missing data manually.
    return spanRows.map((row, index) => {
      const rawSpanId = String(pick(row, ["Span Id", "Span ID", "spanId", "Wire Span ID"], { contains: false })).trim() || `SPAN-${index + 1}`;
      const currentPoleRaw = String(pick(row, ["Id", "Pole ID", "Pole", "From Pole"], { contains: false })).trim();
      const currentPole = resolveCollectionPoleId(currentPoleRaw, collectionIndex)
        || collectionIndex.byCollectionId[String(pick(row, ["collectionId"], { contains: false })).trim()] || "";
      const linkedCollectionId = String(pick(row, ["Linked Collection.ID", "Linked Collection ID"], { contains: false })).trim();
      const linkedTitle = String(pick(row, ["Linked Collection.Title", "Linked Collection Title", "Other Pole", "To Pole", "Remote Pole"], { contains: false })).trim();
      const linkedPole = resolveCollectionPoleId(linkedTitle, collectionIndex)
        || collectionIndex.byCollectionId[linkedCollectionId]
        || `Unknown-${rawSpanId}`;
      const type = String(pick(row, ["Type"])).trim();
      const length = pick(row, ["Span Length"]);
      const lengthDisplay = heightFromRow(row, ["Span Length.display", "Span Length Display"], ["Span Length"]);
      const lowPowerMidspan = heightFromRow(
        row,
        ["Low Power Midspan.display", "Low Power Midspan Display"],
        ["Low Power Midspan"]
      );
      const dir = directionFromBearingDisplay(pick(row, ["Span Length.bearing.display", "bearing.display"], { contains: true }));
      const environment = normalizeEnvironment(pick(row, ["Environment"]));

      return {
        row,
        index,
        rawSpanId,
        currentPole,
        linkedPole,
        linkedTitle,
        type,
        length,
        lengthDisplay,
        midspanLowPower: lowPowerMidspan,
        environment,
        environmentClearance: clearanceForEnvironment(environment),
        direction: dir.direction || String(pick(row, ["Direction", "Dir", "Bearing"])).trim(),
        bearingDegrees: dir.degrees,
        spanIndex: pick(row, ["Span Index"]),
        sourceCollectionId: String(pick(row, ["collectionId"], { contains: false })).trim(),
        linkedCollectionId,
        note: "",
        isGeneratedOtherPole: !linkedTitle && !collectionIndex.byCollectionId[linkedCollectionId]
      };
    }).filter(record => record.currentPole);
  }

  function importSpans(spanRecords) {
    const rawSpanToSpanId = {};
    spanRecords.forEach(record => {
      const fromPole = record.currentPole || `Unknown-FROM-${record.rawSpanId}`;
      const toPole = record.linkedPole || `Unknown-${record.rawSpanId}`;

      if (!S().getPole(fromPole)) S().upsertPole(S().createPole({ poleId: fromPole, isGenerated: /^Unknown-/i.test(fromPole) }));
      if (!S().getPole(toPole)) S().upsertPole(S().createPole({ poleId: toPole, isGenerated: record.isGeneratedOtherPole || /^Unknown-/i.test(toPole) }));

      S().upsertSpan(S().createSpan(
        record.rawSpanId,
        fromPole,
        toPole,
        record.direction,
        record.note,
        {
          spanRelation: record.type,
          importedRelation: record.type,
          spanIndex: record.spanIndex,
          length: record.length,
          lengthDisplay: record.lengthDisplay,
          midspanLowPower: record.midspanLowPower,
          sourceMidspanLowPower: record.midspanLowPower,
          environment: record.environment,
          environmentClearance: record.environmentClearance,
          bearingDegrees: record.bearingDegrees,
          rawSpanId: record.rawSpanId,
          linkedCollectionId: record.linkedCollectionId,
          linkedCollectionTitle: record.linkedTitle,
          sourceCollectionId: record.sourceCollectionId,
          isGeneratedOtherPole: record.isGeneratedOtherPole
        }
      ));
      rawSpanToSpanId[record.rawSpanId] = record.rawSpanId;
    });
    return rawSpanToSpanId;
  }

  function importSpanWires(wireRows, rawSpanToSpanId) {
    // These IDs are local to the saved calculator state, not Excel wire IDs.
    // A fresh import must not accidentally reuse an ID from an older workbook.
    const importNonce = Date.now().toString(36) + "-" + Math.random().toString(36).slice(2);
    wireRows.forEach((row, rowIndex) => {
      const rawSpanId = String(pick(row, ["Span Id", "Span ID", "spanId", "Wire Span ID"], { contains: false })).trim();
      const spanId = rawSpanToSpanId[rawSpanId] || rawSpanId;
      if (!spanId) return;

      let span = S().getSpan(spanId);
      const poleId = resolveImportedPoleId(pick(row, ["Id", "Pole ID", "Pole", "CollectionId", "Structure Number"]));
      if (!poleId) return;

      if (!span) {
        const unknownPole = `Unknown-${spanId}`;
        S().upsertSpan(S().createSpan(spanId, poleId, unknownPole, "", "", { rawSpanId, isGeneratedOtherPole: true }));
        span = S().getSpan(spanId);
      }
      if (!S().getPole(poleId)) S().upsertPole(S().createPole(poleId));

      const sourceOwner = String(pick(row, ["Owner", "owner"])).trim();
      const size = String(pick(row, ["Size", "Size.display", "Wire Size"])).trim();
      const construction = String(pick(row, ["Construction"])).trim();
      const insulator = String(pick(row, ["Insulator"])).trim();
      const importedWireId = String(pick(row, ["Wire Id", "Wire ID", "wireId"], { contains: false })).trim();
      const wireId = importedWireId || `local-comm-${importNonce}-${rowIndex}`;
      const wireIndex = String(pick(row, ["Wire Index"])).trim();
      const attachmentHeight = heightFromRow(row, ["Attachment Height.display", "Attachment Height Display", "Existing HOA", "HOA"], ["Attachment Height", "Height", "Wire Height"]);
      const midspan = heightFromRow(row, ["Mid Span Height.display", "Midspan.display", "Midspan"], ["Mid Span Height", "Midspan"]);

      if (isPowerWire(row)) {
        S().addSpanPower({
          spanId,
          poleId,
          label: /primary/i.test(size) ? "Primary" : /secondary/i.test(size) ? "Secondary" : /neutral/i.test(size) ? "Neutral" : "Power",
          attachmentHeight,
          midspan,
          size,
          owner: sourceOwner,
          wireId
        });
        return;
      }

      if (!isCommunicationWire(row) && !sourceOwner) return;
      const owner = sourceOwner
        ? normalizeImportedCommOwner(sourceOwner)
        : (wireId ? `UNKNOWN-${wireId}` : `UNKNOWN-${spanId}-${poleId}`);
      const ownerCanonical = owner;
      const unknownOwner = !sourceOwner;
      const serviceDrop = /communication\s*drops?|service\s*drop|\bdrop\b/i.test(size);
      S().upsertComm(poleId, owner, attachmentHeight, "", { ownerCanonical, ownerDisplay: owner, ownerImported: owner, size, wireId, unknownOwner });
      S().upsertSpanComm({
        spanId,
        poleId,
        owner,
        ownerCanonical,
        ownerDisplay: owner,
        ownerImported: owner,
        existingHOA: attachmentHeight,
        existingHOAChange: "",
        serviceDrop,
        remotePoleId: span ? S().getOtherPoleId(span, poleId) : "",
        ocalcMS: midspan,
        midspan,
        calculatedMidspan: "",
        mr: "",
        notes: "",
        unknownOwner,
        size,
        construction,
        insulator,
        wireId,
        wireIndex,
        isEndpointPlaceholder: false
      });
    });
  }

  function importAnchorGuys(anchorRows) {
    anchorRows.forEach(row => {
      const poleId = resolveImportedPoleId(pick(row, ["Id", "Pole ID", "PoleId", "Pole", "Structure Number"]));
      const owner = String(pick(row, ["Owner", "owner"])).trim();
      const attachmentHeight = heightFromRow(row, ["Attachment Height.display", "Attachment Height Display", "Existing HOA", "HOA"], ["Attachment Height", "Height"]);
      const attachmentInches = H().parseHeight(attachmentHeight);
      if (!poleId || !owner || attachmentInches === null) return;

      const commsAtHeight = S().getSpanCommsForPole(poleId)
        .filter(sc => H().parseHeight(sc.existingHOA || "") === attachmentInches);
      const ownerMatches = commsAtHeight.filter(sc => ownersMatchForAnchorGuy(owner, sc));
      // Normal rows still require the exact owner match. Some IKE exports,
      // including the Uniti workbook, record a utility-owned DG that is
      // physically attached at the only non-service communication HOA on the
      // pole. Preserve that DG instead of dropping it when the source does not
      // repeat the communication owner on Anchor.Guys.
      const fallbackMatches = !ownerMatches.length && isUtilityAnchorGuyOwner(owner)
        ? commsAtHeight.filter(sc => !sc.serviceDrop)
        : [];
      const matches = ownerMatches.length ? ownerMatches : (fallbackMatches.length === 1 ? fallbackMatches : []);
      matches.forEach(sc => {
        S().upsertSpanComm({ ...sc, downGuy: true });
      });
    });
  }

  function importPoleAnchors(anchorRows, anchorGuyRows, anchorSheetProvided) {
    if (!anchorSheetProvided) return;
    const anchorsByPole = new Map(Object.keys(S().getState().poles || {}).map(poleId => [poleId, []]));
    const normalizedKey = value => String(value || "").trim().toLowerCase();
    (anchorRows || []).forEach((row, rowIndex) => {
      const poleId = resolveImportedPoleId(pick(row, ["Id", "Pole ID", "PoleId", "Pole", "Structure Number"]));
      if (!poleId || !S().getPole(poleId)) return;
      const anchorId = String(pick(row, ["Anchor Id", "Anchor ID"], { contains: false })).trim();
      const anchorIndex = String(pick(row, ["Anchor Index"], { contains: false })).trim();
      const parentId = normalizedKey(anchorId);
      const parentIndex = normalizedKey(anchorIndex);
      const guys = (anchorGuyRows || [])
        .filter(guyRow => {
          const guyPoleId = resolveImportedPoleId(pick(guyRow, ["Id", "Pole ID", "PoleId", "Pole", "Structure Number"]));
          if (guyPoleId !== poleId) return false;
          const guyAnchorId = normalizedKey(pick(guyRow, ["Anchor Id", "Anchor ID"], { contains: false }));
          const guyAnchorIndex = normalizedKey(pick(guyRow, ["Anchor Index"], { contains: false }));
          if (parentId && guyAnchorId) return parentId === guyAnchorId;
          return Boolean(parentIndex && guyAnchorIndex && parentIndex === guyAnchorIndex);
        })
        .map((guyRow, guyRowIndex) => ({
          guyId: String(pick(guyRow, ["Guys Id", "Guy Id", "Guys ID", "Guy ID"], { contains: false })).trim()
            || `${anchorId || `anchor-${anchorIndex || rowIndex + 1}`}-guy-${guyRowIndex + 1}`,
          guyIndex: String(pick(guyRow, ["Guys Index", "Guy Index"], { contains: false })).trim(),
          size: String(pick(guyRow, ["Size", "Size.display"], { contains: false })).trim(),
          owner: String(pick(guyRow, ["Owner", "owner"], { contains: false })).trim(),
          attachmentHeight: heightFromRow(guyRow, ["Attachment Height.display", "Attachment Height Display"], ["Attachment Height", "Height"]),
          manualFields: []
        }));
      const violation = pick(row, [
        'Anchor Violation: <6" or >18" from GL',
        "Anchor Violation",
        "Groundline Violation"
      ], { contains: false });
      anchorsByPole.get(poleId).push({
        anchorId: anchorId || `anchor-${anchorIndex || rowIndex + 1}`,
        anchorIndex,
        owner: String(pick(row, ["Owner", "owner"], { contains: false })).trim(),
        leadLength: heightFromRow(row, ["Lead Length.display", "Lead Length Display"], ["Lead Length"]),
        bearing: String(pick(row, ["Lead Length.bearing.display", "Lead Length Bearing.display", "Lead Length.bearing", "Lead Length Bearing"], { contains: false })).trim(),
        groundlineViolation: truthyCell(violation),
        manualFields: [],
        guys
      });
    });

    anchorsByPole.forEach((anchors, poleId) => {
      const pole = S().getPole(poleId);
      if (!pole) return;
      S().upsertPole({
        ...pole,
        metadata: { ...(pole.metadata || {}), anchors }
      });
    });
  }

  // Equipment is normalized for every project so it can be displayed and can
  // participate in Max Height on Pole without reading raw workbook rows. Only
  // Utility/Power equipment is included; communication risers are deliberately
  // excluded from this power-clearance model.
  function importPoleEquipment(equipmentRows, anchorGuyRows) {
    const importSettings = S().getState().settings || {};
    const isMidAm = String(importSettings.projectProfile || "").toUpperCase() === "METRONET"
      && String(importSettings.metronetWI || importSettings.proposedOwner || "").toUpperCase() === "MIDAM";
    const metadataByPole = new Map();
    const metadataFor = poleId => {
      if (!metadataByPole.has(poleId)) {
        metadataByPole.set(poleId, {
          powerEquipment: [],
          midAmConstraints: { streetlights: [], powerGuys: [] }
        });
      }
      return metadataByPole.get(poleId);
    };

    equipmentRows.forEach(row => {
      const type = String(pick(row, ["Type"])).trim();
      const owner = String(pick(row, ["Owner"])).trim();
      const category = /street\s*light|streetlight/i.test(type)
        ? "STREETLIGHT"
        : /transformer/i.test(type)
          ? "TRANSFORMER"
          : /riser/i.test(type)
            ? "RISER"
            : "";
      if (!category || !/^(?:utility|power)(?:\s*>|$)/i.test(owner)) return;
      const poleId = resolveImportedPoleId(pick(row, ["Id", "Pole ID", "PoleId", "Pole", "Structure Number"]));
      if (!poleId || !S().getPole(poleId)) return;
      const equipment = {
        equipmentId: String(pick(row, ["Equipment Id", "Equipment ID"])).trim(),
        equipmentIndex: String(pick(row, ["Equipment Index", "Index"])).trim(),
        owner,
        type,
        category,
        orientation: String(pick(row, ["Orientation"])).trim(),
        quantity: String(pick(row, ["Quantity"])).trim(),
        attachmentHeight: heightFromRow(row, ["Attachment Height.display"], ["Attachment Height"]),
        bottomHeight: heightFromRow(row, ["Bottom Height.display"], ["Bottom Height"]),
        dripLoopHeight: heightFromRow(row, ["Drip Loop Height.display"], ["Drip Loop Height"]),
        uncoveredDripLoop: category === "STREETLIGHT",
        groundingRequired: category === "STREETLIGHT" && isMidAm,
        // MidAm requires every streetlight to be grounded. Store the action
        // immediately so MR is complete without manual row-by-row clicks.
        actionActive: category === "STREETLIGHT" && isMidAm,
        actionHeight: "",
        // Raising a Streetlight is an optional INTEC-only action. It remains
        // separate from Ground because either instruction may exist alone.
        raiseActive: false,
        raiseHeight: ""
      };
      metadataFor(poleId).powerEquipment.push(equipment);
      if (isMidAm && category === "STREETLIGHT") {
        metadataFor(poleId).midAmConstraints.streetlights.push(equipment);
      }
    });

    if (isMidAm) {
      anchorGuyRows.forEach(row => {
        const owner = String(pick(row, ["Owner"])).trim();
        if (!/^utility\s*>\s*midam$/i.test(owner)) return;
        const poleId = resolveImportedPoleId(pick(row, ["Id", "Pole ID", "PoleId", "Pole", "Structure Number"]));
        const attachmentHeight = heightFromRow(row, ["Attachment Height.display"], ["Attachment Height"]);
        if (!poleId || !S().getPole(poleId) || H().parseHeight(attachmentHeight) === null) return;
        metadataFor(poleId).midAmConstraints.powerGuys.push({
          guyId: String(pick(row, ["Guys Id", "Guy Id", "Guys ID", "Guy ID"])).trim(),
          owner,
          size: String(pick(row, ["Size"])).trim(),
          attachmentHeight
        });
      });
    }

    metadataByPole.forEach((metadata, poleId) => {
      const pole = S().getPole(poleId);
      S().upsertPole({
        ...pole,
        metadata: {
          ...(pole.metadata || {}),
          // Keep the imported/manual Low Power separate from equipment
          // actions so disabling an action can restore the original value.
          lowPowerBaseline: pole.metadata?.lowPowerBaseline || pole.lowPower || "",
          powerEquipment: metadata.powerEquipment,
          ...(isMidAm ? { midAmConstraints: metadata.midAmConstraints } : {})
        }
      });
    });
  }

  /**
   * Imports a raw field workbook into a new normalized AppState.
   * @param {Object} workbook Parsed XLSX-compatible workbook.
   * @param {string} fileName Source filename used for profile detection and saving.
   * @returns {Object} Imported application state.
   */
  function buildOriginalWorkbook(workbook, fileName) {
    const state = S().resetState();
    state.importedFileName = fileName || "Excel original";
    state.jobName = S().jobNameFromFileName(state.importedFileName);
    state.importedAt = new Date().toISOString();
    state.autoCreateSpanComms = false;

    const collectionSheet = findSheet(workbook, ["Collection", "Poles", "Postes"]);
    const spanSheet = findSheet(workbook, ["Span", "Spans"]);
    const wireSheet = findSheet(workbook, ["Span.Wire", "Span Wire", "Wires", "Comms"]);
    const makeReadySheet = findSheet(workbook, ["Make Ready", "MakeReady", "MR"]);
    const commTransfersSheet = findSheet(workbook, ["Make Ready.Comm Transfers", "MakeReady.CommTransfers", "Make Ready Comm Transfers", "Comm Transfers"]);
    const collectionRows = rowsToObjects(collectionSheet || [], "Collection");
    const spanRows = rowsToObjects(spanSheet || [], "Span");
    const wireRows = rowsToObjects(wireSheet || [], "Span.Wire");
    const equipmentSheet = findSheet(workbook, ["Equipment"]);
    const anchorSheet = findSheet(workbook, ["Anchor"]);
    const anchorGuySheet = findSheet(workbook, ["Anchor.Guys", "Anchor Guys", "Anchor Guy", "Guys"]);
    const equipmentRows = rowsToObjects(equipmentSheet || [], "Equipment");
    const anchorRows = rowsToObjects(anchorSheet || [], "Anchor");
    const anchorGuyRows = rowsToObjects(anchorGuySheet || [], "Anchor.Guys");
    const makeReadyRows = rowsToObjects(makeReadySheet || [], "Make Ready");

    if (!collectionRows.length && !spanRows.length && !wireRows.length) {
      throw new Error("Could not find readable Collection, Span or Span.Wire sheets.");
    }

    if (global.ProjectProfiles) {
      const owners = wireRows.map(row => String(pick(row, ["Owner", "owner"])).trim()).filter(Boolean);
      S().applyProjectProfile(global.ProjectProfiles.detectProfile({
        fileName,
        owners,
        poleReferences: [
          ...anchorRows.map(row => String(pick(row, ["Owner"], { contains: false })).trim()),
          ...collectionRows.map(row => String(pick(row, ["Id", "Pole ID"], { contains: false })).trim())
        ].filter(Boolean)
      }));
    }

    // The bundled XLSX reader exposes numeric Excel cells as numbers, so a
    // formatted value such as 001 arrives as 1. MidAm/ComEd/CSU pole IDs and
    // sequences are three-digit identifiers; restore that padding before any
    // indexes, links, review snapshots, or state entities are built.
    // Unitil Ids are free text without a fixed width, so they stay as written.
    const isUnitil = String(S().getState().settings?.projectProfile || "").toUpperCase() === "UNITIL";
    if (isUnitil) {
      global.UnitilProject.separateRepeatedPoleIds({
        collectionRows,
        linkedSheets: [spanRows, wireRows, equipmentRows, anchorRows, anchorGuyRows, makeReadyRows]
      }, pick);
    } else {
      [collectionRows, spanRows, wireRows, equipmentRows, anchorRows, anchorGuyRows, makeReadyRows]
        .forEach(rows => normalizeNumericProjectIdentifiers(rows));
    }

    state.excelReviewSource = {
      collection: sheetSnapshot(collectionSheet, collectionRows),
      spans: sheetSnapshot(spanSheet, spanRows),
      spanWires: sheetSnapshot(wireSheet, wireRows),
      equipment: sheetSnapshot(equipmentSheet, equipmentRows),
      anchors: sheetSnapshot(anchorSheet, isUnitil ? anchorRows : undefined),
      anchorGuys: sheetSnapshot(anchorGuySheet, anchorGuyRows),
      makeReady: sheetSnapshot(makeReadySheet, makeReadyRows),
      commTransfers: sheetSnapshot(commTransfersSheet, rowsToObjects(commTransfersSheet || [], "Make Ready.Comm Transfers"))
    };

    const collectionIndex = buildCollectionIndex(collectionRows);
    importPolesFromCollection(collectionRows, collectionIndex);
    importPoleEquipment(equipmentRows, anchorGuyRows);
    state.poleClassChecks = buildPoleClassChecks(collectionRows);

    const spanRecords = buildSpanRecords(spanRows, collectionIndex);
    const rawSpanToSpanId = importSpans(spanRecords);
    importSpanWires(wireRows, rawSpanToSpanId);
    importPoleAnchors(anchorRows, anchorGuyRows, Boolean(anchorSheet));
    importAnchorGuys(anchorGuyRows);
    state.makeReadyReferences = importMakeReadyReferences(makeReadyRows);

    S().normalizeState(state);

    if (!Object.keys(S().getState().poles).length) {
      throw new Error("Could not load any pole from the file.");
    }

    return S().getState();
  }

  function repairRestoredSpanLinks(nextState) {
    const spans = nextState && nextState.spans && typeof nextState.spans === "object"
      ? nextState.spans
      : {};
    const collectionRows = nextState?.excelReviewSource?.collection?.rows;
    const spanRows = nextState?.excelReviewSource?.spans?.rows;
    const collectionIndex = Array.isArray(collectionRows) && collectionRows.length
      ? buildCollectionIndex(collectionRows)
      : null;
    const sourceRowsBySpanId = new Map();

    (Array.isArray(spanRows) ? spanRows : []).forEach(row => {
      const rawSpanId = String(pick(row, ["Span Id", "Span ID", "spanId", "Wire Span ID"], { contains: false })).trim();
      if (rawSpanId && !sourceRowsBySpanId.has(rawSpanId)) sourceRowsBySpanId.set(rawSpanId, row);
    });

    Object.keys(spans).forEach(spanKey => {
      const span = spans[spanKey];
      if (!span) return;

      const rawSpanId = String(span.rawSpanId || span.rawSpanIds?.[0] || span.spanId || spanKey).trim() || spanKey;
      const sourceRow = sourceRowsBySpanId.get(rawSpanId);
      let missingOrAmbiguousLink = false;

      if (collectionIndex && sourceRow) {
        const linkedCollectionId = String(pick(sourceRow, ["Linked Collection.ID", "Linked Collection ID"], { contains: false })).trim();
        const linkedTitle = String(pick(sourceRow, ["Linked Collection.Title", "Linked Collection Title", "Other Pole", "To Pole", "Remote Pole"], { contains: false })).trim();
        missingOrAmbiguousLink = !linkedTitle && !collectionIndex.byCollectionId[linkedCollectionId];
      }

      const normalizedFrom = String(span.fromPole || "").trim().toLowerCase();
      const normalizedTo = String(span.toPole || "").trim().toLowerCase();
      const selfLinked = Boolean(normalizedFrom && normalizedTo && normalizedFrom === normalizedTo);
      if (!missingOrAmbiguousLink && !selfLinked) return;

      spans[spanKey] = {
        ...span,
        toPole: `Unknown-${rawSpanId}`,
        linkedCollectionId: "",
        linkedCollectionTitle: "",
        isGeneratedOtherPole: true
      };
    });

    return nextState;
  }

  /**
   * Restores and normalizes a complete calculator JSON save.
   * @param {File} file
   * @returns {Promise<Object>} Restored AppState.
   */
  function validatedJobState(payload) {
    const job = payload?.state ?? payload?.data?.state ?? payload;
    const record = value => Boolean(value && typeof value === "object" && !Array.isArray(value));
    const validMap = value => record(value) && Object.values(value).every(record);
    global.JobFile.assertSupported(payload);
    if (!record(job)
        || !validMap(job.poles) || !validMap(job.spans)
        || ["spanSides", "spanComms", "spanPower"].some(key => job[key] != null && !validMap(job[key]))) {
      throw new Error("Choose a saved Pole Calculator job or Debug JSON with valid pole and span records.");
    }
    return job;
  }

  async function readJob(file) {
    return readJobPayload(JSON.parse(await file.text()), file.name);
  }

  function readJobPayload(payload, fileName) {
    const nextState = repairRestoredSpanLinks(validatedJobState(payload));
    return {
      ...nextState,
      jobName: nextState.jobName || S().jobNameFromFileName(nextState.importedFileName || fileName),
      importedFileName: fileName || nextState.importedFileName || "Imported data",
      importedAt: new Date().toISOString()
    };
  }

  function installImport(candidate) {
    S().installJob(candidate, () => global.Calculations.recalculateAll());
    return S().getState();
  }

  function importOriginalWorkbook(workbook, fileName) {
    return installImport(S().stageImport(() => buildOriginalWorkbook(workbook, fileName)));
  }

  async function importJsonFile(file) {
    return installImport(await readJob(file));
  }

  /**
   * Reads CSV/XLSX input and selects AppState, exported-table, or raw import flow.
   * @param {File} file
   * @returns {Promise<Object>} Imported AppState.
   */
  async function readExcelFile(file) {
    if (/\.csv$/i.test(file.name)) {
      const rows = collectionCsv(await file.text());
      return { SheetNames: ["Collection"], Sheets: { Collection: rows } };
    }
    return global.MiniXLSX.readArrayBuffer(await file.arrayBuffer());
  }

  function buildWorkbook(workbook, fileName) {
    const state = importAppStateSheet(workbook) || importExportedTables(workbook) || buildOriginalWorkbook(workbook, fileName);
    if (!Object.keys(state.poles || {}).length) throw new Error("No poles found in the workbook.");
    return state;
  }

  async function prepareExcelFile(file) {
    const workbook = await readExcelFile(file);
    return S().stageImport(() => buildWorkbook(workbook, file.name));
  }

  async function importExcelFile(file) {
    return installImport(await prepareExcelFile(file));
  }

  /** @namespace ExcelImport */
  global.ExcelImport = {
    prepareExcelFile,
    readJob,
    readJobPayload,
    importExcelFile,
    importJsonFile,
    importOriginalWorkbook,
    importDataFile: file => {
      const ext = file.name.split(".").pop().toLowerCase();
      return ext === "json" || file.type === "application/json" ? importJsonFile(file) : importExcelFile(file);
    },
    rowsToObjects,
    pick,
    findSheet,
    normalizeHeaderName,
    isCommunicationWire,
    isPowerWire,
    directionFromBearingDisplay,
    recalculatePoleClassCheck,
    buildPoleClassChecks,
    hasBirthmarkValue,
    ANSI_POLE_CLASSES,
    ANSI_CLASS_TABLE,
    ANSI_APPROX_GROUNDLINE_DISTANCE,
    OPPD_POLE_TYPES
  };
})(window);
