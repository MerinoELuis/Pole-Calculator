(function (global) {
  "use strict";

  function create(heightUtils) {
    const H = () => heightUtils || global.HeightUtils;

    // CSV import supports one Collection table. Keep quoted commas, escaped
    // quotes and embedded line breaks in the same cell.
    function collectionCsv(text) {
      const rows = [];
      let row = [], value = "", quoted = false, closed = false;
      const source = text.replace(/^\uFEFF/, "");
      for (let i = 0; i <= source.length; i++) {
        const c = source[i];
        if (quoted) {
          if (c === undefined) throw new Error("Unclosed quote in CSV.");
          if (c !== '"') value += c;
          else if (source[i + 1] === '"') { value += '"'; i++; }
          else { quoted = false; closed = true; }
        } else if (c === "," || c === "\n" || c === "\r" || c === undefined) {
          row.push(value);
          value = "";
          closed = false;
          if (c !== ",") {
            if (row.some(cell => cell.trim())) rows.push(row);
            row = [];
            if (c === "\r" && source[i + 1] === "\n") i++;
          }
        } else if (closed && c.trim()) {
          throw new Error("Unexpected text after a quoted CSV field.");
        } else if (!value && !closed && c === '"') quoted = true;
        else if (!closed) value += c;
      }
      const headers = (rows[0] || []).map(normalizeHeaderName);
      const ids = ["id", "poleid", "polename", "structurenumber", "pole"];
      if (!headers.some(h => ids.includes(h)) || headers.some(h => ["spanid", "wireid", "makereadyid"].includes(h))) {
        throw new Error("CSV must be one Collection table with a pole Id column. Use XLSX for other sheets.");
      }
      validateHeaders(rows[0], "Collection");
      if (rows.some(row => row.length > headers.length)) throw new Error("Check the CSV for extra columns.");
      return rows;
    }

    function validateHeaders(headers, sheet) {
      const seen = new Map();
      headers.forEach((name, index) => {
        const key = normalizeHeaderName(name);
        if (!key) return;
        if (seen.has(key)) {
          throw new Error(`${sheet} has duplicate header "${name}" in columns ${seen.get(key)} and ${index + 1}.`);
        }
        seen.set(key, index + 1);
      });
    }

    function rowsToObjects(rows, sheet = "Worksheet") {
      if (!Array.isArray(rows) || rows.length === 0) return [];
      const headerRow = rows.find(row => Array.isArray(row) && row.some(v => v !== undefined && v !== null && String(v).trim() !== ""));
      if (!headerRow) return [];
      validateHeaders(headerRow, sheet);
      const headerIndex = rows.indexOf(headerRow);
      const headers = headerRow.map(h => String(h ?? "").trim());

      return rows.slice(headerIndex + 1)
        .filter(row => Array.isArray(row) && row.some(v => v !== undefined && v !== null && String(v).trim() !== ""))
        .map(row => {
          const obj = {};
          headers.forEach((header, index) => {
            if (header) obj[header] = row[index] ?? "";
          });
          return obj;
        });
    }

    function normalizeHeaderName(name) {
      return String(name || "")
        .toLowerCase()
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .replace(/[._\-\s()\[\]/]/g, "")
        .replace(/[^a-z0-9]/g, "");
    }

    function isBlank(value) {
      return value === undefined || value === null || String(value).trim() === "";
    }

    function normalizeNumericProjectIdentifiers(rows) {
      if (!Array.isArray(rows)) return rows;

      const poleIdentifierFields = new Set([
        "id", "poleid", "pole", "frompole", "topole", "otherpole", "remotepole",
        "structurenumber", "collectionid", "linkedcollectionid"
      ]);
      rows.forEach(row => {
        Object.keys(row || {}).forEach(key => {
          const normalizedKey = normalizeHeaderName(key);
          const value = row[key];
          if (normalizedKey === "sequence" || normalizedKey === "seq" || poleIdentifierFields.has(normalizedKey)) {
            const textValue = String(value ?? "").trim();
            if (/^\d{1,2}$/.test(textValue)) row[key] = textValue.padStart(3, "0");
          }
        });
      });
      return rows;
    }

    function sheetSnapshot(sheet, normalizedRows) {
      const rows = Array.isArray(sheet) ? sheet : [];
      const headerRow = rows.find(row => Array.isArray(row) && row.some(value => !isBlank(value)));
      return {
        headers: headerRow ? headerRow.map(value => String(value ?? "").trim()).filter(Boolean) : [],
        rows: Array.isArray(normalizedRows) ? normalizedRows : rowsToObjects(rows)
      };
    }

    function truthyCell(value) {
      return /^(true|yes|1|si|sí)$/i.test(String(value || "").trim());
    }

    function hasBirthmarkValue(value) {
      if (typeof value === "boolean") return value;
      const text = String(value ?? "").trim();
      if (!text) return false;
      return !/^(0|false|no|n|none|null|n\/a)$/i.test(text);
    }

    function findKey(row, names, options = {}) {
      if (!row) return "";
      const keys = Object.keys(row);
      const wanted = names.map(name => ({ raw: name, normalized: normalizeHeaderName(name) })).filter(item => item.normalized);

      for (const item of wanted) {
        const exact = keys.find(k => normalizeHeaderName(k) === item.normalized);
        if (exact) return exact;
      }

      if (options.contains !== false) {
        for (const item of wanted) {
          const partial = keys.find(k => {
            const normalizedKey = normalizeHeaderName(k);
            const minimumLength = Number(options.minPartialLength || 0);
            if (minimumLength > 0
              && (normalizedKey.length < minimumLength || item.normalized.length < minimumLength)) return false;
            return normalizedKey.includes(item.normalized) || item.normalized.includes(normalizedKey);
          });
          if (partial) return partial;
        }
      }

      return "";
    }

    function pick(row, names, options = {}) {
      const key = findKey(row, names, options);
      return key ? row[key] : "";
    }

    function findSheet(workbook, preferredNames) {
      const normalized = preferredNames.map(normalizeHeaderName);
      const name = workbook.SheetNames.find(sheetName => normalized.includes(normalizeHeaderName(sheetName)));
      return name ? workbook.Sheets[name] : null;
    }

    function cleanHeight(value) {
      if (isBlank(value)) return "";
      const parsed = H().parseHeight(value);
      return parsed === null ? String(value).trim() : H().formatHeight(parsed);
    }

    function heightFromMeters(value) {
      if (isBlank(value)) return "";
      const n = Number(value);
      if (!Number.isFinite(n)) return cleanHeight(value);
      return H().formatHeight(Math.round(n * 3.280839895 * 12));
    }

    function pickDisplayValue(row, displayNames) {
      if (!row) return "";
      const keys = Object.keys(row);
      const wanted = displayNames.map(normalizeHeaderName).filter(Boolean);

      const exactDisplay = keys.find(k => wanted.includes(normalizeHeaderName(k))
        && normalizeHeaderName(k).includes("display")
        && !isBlank(row[k]));
      if (exactDisplay) return row[exactDisplay];

      const partialDisplay = keys.find(k => {
        const normalizedKey = normalizeHeaderName(k);
        if (!normalizedKey.includes("display")) return false;
        if (isBlank(row[k])) return false;
        return wanted.some(w => {
          const base = w.replace(/display/g, "");
          return normalizedKey.includes(base) || base.includes(normalizedKey.replace(/display/g, ""));
        });
      });
      return partialDisplay ? row[partialDisplay] : "";
    }

    function heightFromRow(row, displayNames, decimalNames) {
      const display = pickDisplayValue(row, displayNames);
      if (!isBlank(display)) return cleanHeight(display);
      const decimal = pick(row, decimalNames, { contains: true, minPartialLength: 3 });
      return heightFromMeters(decimal);
    }

    function parsePoleHeightFromType(typeValue) {
      const text = String(typeValue || "");
      const parts = text.split(">").map(p => p.trim()).filter(Boolean);
      const last = parts.length ? parts[parts.length - 1] : text;
      const match = last.match(/\d+(?:\.\d+)?/);
      if (!match) return "";
      const feet = Number(match[0]);
      if (!Number.isFinite(feet)) return "";
      return H().formatHeight(Math.round(feet * 12));
    }

    return {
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
    };
  }

  global.ImportNormalizers = { create };
})(window);
