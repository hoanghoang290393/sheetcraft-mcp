// Core local Excel (.xlsx / .xls / .csv / .tsv) intelligence engine for SheetCraft MCP.
// 100% offline: inspects, audits formulas/truncated SUMs/text-numbers, diffs workbooks,
// queries tabular sheets, converts CSV, and generates standards-compliant styled .xlsx workbooks.
import fs from "node:fs";
import path from "node:path";
import * as XLSX from "xlsx";
import { zipSync, strToU8 } from "fflate";

const FORMULA_ERROR_TOKENS = new Set([
  "#REF!",
  "#NAME?",
  "#VALUE!",
  "#DIV/0!",
  "#N/A",
  "#NUM!",
  "#NULL!",
  "#SPILL!",
  "#CALC!",
]);

function resolveSafePath(filePath) {
  if (!filePath || typeof filePath !== "string") {
    throw new Error("File path is required.");
  }
  const abs = path.resolve(filePath);
  if (!fs.existsSync(abs)) {
    throw new Error(`File not found: ${abs}`);
  }
  return abs;
}

function loadWorkbook(filePath) {
  const abs = resolveSafePath(filePath);
  const buf = fs.readFileSync(abs);
  return {
    abs,
    wb: XLSX.read(buf, {
      type: "buffer",
      cellFormula: true,
      cellDates: false,
      cellNF: true,
      cellStyles: false,
      sheetStubs: true,
      raw: false,
    }),
  };
}

function colLetter(idx) {
  let n = idx + 1;
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function colIndexFromLetters(letters) {
  let n = 0;
  for (const ch of letters.toUpperCase()) {
    n = n * 26 + (ch.charCodeAt(0) - 64);
  }
  return n - 1;
}

function getSheetRange(ws) {
  if (!ws || !ws["!ref"]) return null;
  return XLSX.utils.decode_range(ws["!ref"]);
}

function cellDisplay(cell) {
  if (!cell) return "";
  if (cell.t === "e") return cell.w || String(cell.v ?? "#ERROR!");
  if (cell.v === undefined || cell.v === null) return "";
  return cell.v;
}

function parseNumericCandidate(raw) {
  if (typeof raw === "number") return { kind: "number", value: raw };
  const s = String(raw ?? "").trim();
  if (!s) return { kind: "text", value: "" };
  // Preserve leading-zero codes (ZIP/SKU) & phone numbers
  if (/^0\d{2,}$/.test(s)) return { kind: "text", value: s };
  if (/^\+?\d[\d\s()-]{6,}\d$/.test(s) && /[\s()-]/.test(s) && !/^\(\s*[$€£¥]?[\d.,]+\s*\)$/.test(s)) {
    return { kind: "text", value: s };
  }
  const pct = s.match(/^([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*%$/);
  if (pct) {
    const n = Number(pct[1].replace(/,/g, ""));
    if (Number.isFinite(n)) return { kind: "percent", value: n / 100 };
  }
  let neg = false;
  let inner = s;
  if (/^\(.*\)$/.test(inner)) {
    neg = true;
    inner = inner.slice(1, -1).trim();
  }
  if (inner.startsWith("-")) {
    neg = true;
    inner = inner.slice(1).trim();
  } else if (inner.startsWith("+")) {
    inner = inner.slice(1).trim();
  }
  const curPre = inner.match(/^([$€£¥₫]|US\$)\s*(.+)$/);
  const curSuf = !curPre ? inner.match(/^(.+?)\s*([$€£¥₫]|USD|EUR|GBP|VND)$/) : null;
  let currency = null;
  let numStr = inner;
  if (curPre) {
    currency = curPre[1] === "€" ? "EUR" : curPre[1] === "£" ? "GBP" : curPre[1] === "¥" ? "JPY" : curPre[1] === "₫" ? "VND" : "USD";
    numStr = curPre[2].trim();
  } else if (curSuf) {
    const sym = curSuf[2];
    currency = sym === "€" || sym === "EUR" ? "EUR" : sym === "£" || sym === "GBP" ? "GBP" : sym === "¥" ? "JPY" : sym === "₫" || sym === "VND" ? "VND" : "USD";
    numStr = curSuf[1].trim();
  }
  if (numStr.startsWith("-")) {
    neg = true;
    numStr = numStr.slice(1).trim();
  }
  const digits = numStr.replace(/[^\d]/g, "");
  if (digits && digits.length <= 14) {
    let n = null;
    if (/^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(numStr) || /^\d+(?:\.\d+)?$/.test(numStr)) {
      n = Number(numStr.replace(/,/g, ""));
    } else if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(numStr) || /^\d+,\d{1,2}$/.test(numStr)) {
      n = Number(numStr.replace(/\./g, "").replace(",", "."));
    } else if (/^\d{1,3}(?:\.\d{3}){2,}$/.test(numStr)) {
      n = Number(numStr.replace(/\./g, ""));
    }
    if (n !== null && Number.isFinite(n)) {
      const val = neg ? -Math.abs(n) : n;
      return currency ? { kind: "currency", value: val, currency } : { kind: "number", value: val };
    }
  }
  return { kind: "text", value: s };
}

/**
 * 1. inspect_workbook — Fast structural summary of all sheets, headers, row/col counts, formulas, and errors.
 */
export function inspectWorkbook(filePath) {
  const { abs, wb } = loadWorkbook(filePath);
  const stat = fs.statSync(abs);
  const sheets = wb.SheetNames.map((name) => {
    const ws = wb.Sheets[name];
    const range = getSheetRange(ws);
    if (!range) {
      return { name, rows: 0, cols: 0, headers: [], formulaCount: 0, errorCount: 0, sampleRows: [] };
    }
    const rows = range.e.r - range.s.r + 1;
    const cols = range.e.c - range.s.c + 1;
    const headers = [];
    for (let c = range.s.c; c <= Math.min(range.e.c, range.s.c + 49); c++) {
      const cell = ws[XLSX.utils.encode_cell({ r: range.s.r, c })];
      headers.push(String(cellDisplay(cell) || `Col ${c + 1}`));
    }
    let formulaCount = 0;
    let errorCount = 0;
    for (const addr of Object.keys(ws)) {
      if (addr.startsWith("!")) continue;
      const cell = ws[addr];
      if (cell.f) formulaCount++;
      if (cell.t === "e" || (typeof cell.v === "string" && FORMULA_ERROR_TOKENS.has(cell.v.trim()))) {
        errorCount++;
      }
    }
    const sampleRows = [];
    const maxSample = Math.min(range.e.r, range.s.r + 3);
    for (let r = range.s.r + 1; r <= maxSample; r++) {
      const obj = {};
      for (let c = range.s.c; c <= Math.min(range.e.c, range.s.c + 19); c++) {
        const key = headers[c - range.s.c] || `Col ${c + 1}`;
        obj[key] = cellDisplay(ws[XLSX.utils.encode_cell({ r, c })]);
      }
      sampleRows.push(obj);
    }
    return {
      name,
      rows,
      cols,
      headers,
      formulaCount,
      errorCount,
      mergedRegions: (ws["!merges"] || []).length,
      sampleRows,
    };
  });

  return {
    file: abs,
    sizeBytes: stat.size,
    sheetCount: sheets.length,
    sheets,
  };
}

/**
 * 2. read_sheet — Paginated reader returning structured rows (and optional formulas).
 */
export function readSheet(filePath, opts = {}) {
  const { wb } = loadWorkbook(filePath);
  const sheetName = opts.sheet || wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  if (!ws) throw new Error(`Sheet "${sheetName}" not found. Available: ${wb.SheetNames.join(", ")}`);

  const range = getSheetRange(ws);
  if (!range) return { sheet: sheetName, headers: [], totalDataRows: 0, rows: [] };

  const startRow = Math.max(1, Number(opts.start_row || 1)); // 1-based data row (excluding header)
  const maxRows = Math.max(1, Math.min(500, Number(opts.max_rows || 50)));
  const includeFormulas = Boolean(opts.include_formulas);
  const filterCols = Array.isArray(opts.columns) && opts.columns.length ? new Set(opts.columns.map(String)) : null;

  const allHeaders = [];
  const colIndices = [];
  for (let c = range.s.c; c <= range.e.c; c++) {
    const h = String(cellDisplay(ws[XLSX.utils.encode_cell({ r: range.s.r, c })]) || `Col ${c + 1}`);
    if (!filterCols || filterCols.has(h)) {
      allHeaders.push(h);
      colIndices.push(c);
    }
  }

  const totalDataRows = Math.max(0, range.e.r - range.s.r);
  const firstR = range.s.r + startRow;
  const lastR = Math.min(range.e.r, firstR + maxRows - 1);

  const rows = [];
  for (let r = firstR; r <= lastR; r++) {
    const rec = { _row: r + 1 };
    for (let i = 0; i < colIndices.length; i++) {
      const c = colIndices[i];
      const cell = ws[XLSX.utils.encode_cell({ r, c })];
      const val = cellDisplay(cell);
      if (includeFormulas && cell?.f) {
        rec[allHeaders[i]] = { value: val, formula: `=${cell.f}` };
      } else {
        rec[allHeaders[i]] = val;
      }
    }
    rows.push(rec);
  }

  return {
    sheet: sheetName,
    headers: allHeaders,
    totalDataRows,
    returnedRange: rows.length ? `${startRow}-${startRow + rows.length - 1}` : "empty",
    hasMore: lastR < range.e.r,
    rows,
  };
}

/**
 * 3. audit_workbook — Deep spreadsheet integrity audit:
 *    - Formula error cells (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!, #NULL!)
 *    - Truncated SUM/AVERAGE/COUNT ranges (classic accounting bug missing bottom data rows!)
 *    - Numeric / currency strings stored as text inside numeric columns (breaks SUM!)
 *    - Exact duplicate rows
 *    - Health score (0-100)
 */
export function auditWorkbook(filePath) {
  const { abs, wb } = loadWorkbook(filePath);
  const formulaErrors = [];
  const truncatedRanges = [];
  const numbersStoredAsText = [];
  const duplicateRowSummaries = [];
  let totalFormulas = 0;
  let totalCells = 0;

  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    const range = getSheetRange(ws);
    if (!range) continue;

    // Pre-scan column numeric counts to identify numeric columns
    const colNumericCounts = new Map();
    const colTotalCounts = new Map();
    const colLastNumericRow = new Map(); // colIdx -> 1-based Excel row number

    for (let r = range.s.r + 1; r <= range.e.r; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr];
        if (!cell) continue;
        totalCells++;
        if (cell.f) totalFormulas++;

        // 1. Check formula / cell errors
        const isErr =
          cell.t === "e" ||
          (typeof cell.v === "string" && FORMULA_ERROR_TOKENS.has(cell.v.trim()));
        if (isErr) {
          formulaErrors.push({
            sheet: name,
            cell: addr,
            error: cell.w || String(cell.v),
            formula: cell.f ? `=${cell.f}` : null,
          });
        }

        if (cell.t === "n") {
          colNumericCounts.set(c, (colNumericCounts.get(c) || 0) + 1);
          colTotalCounts.set(c, (colTotalCounts.get(c) || 0) + 1);
          if (!cell.f) colLastNumericRow.set(c, r + 1);
        } else if (cell.t === "s" && String(cell.v || "").trim() !== "") {
          colTotalCounts.set(c, (colTotalCounts.get(c) || 0) + 1);
        }
      }
    }

    // 2. Check text-stored numbers inside numeric-looking columns AND truncated SUM/AVERAGE formulas
    for (let r = range.s.r + 1; r <= range.e.r; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr];
        if (!cell) continue;

        if (cell.t === "s" && !cell.f) {
          const parsed = parseNumericCandidate(cell.v);
          const numCount = colNumericCounts.get(c) || 0;
          if (parsed.kind !== "text" && (numCount >= 1 || parsed.kind === "currency" || parsed.kind === "percent")) {
            if (numbersStoredAsText.length < 50) {
              numbersStoredAsText.push({
                sheet: name,
                cell: addr,
                rawText: String(cell.v),
                parsedAs: `${parsed.kind} (${parsed.value})`,
              });
            }
          }
        }

        if (cell.f) {
          // Match SUM(B2:B10) / AVERAGE(C2:C15) / COUNT(D2:D20)
          const matches = String(cell.f).matchAll(/\b(SUM|AVERAGE|COUNT|COUNTA|MIN|MAX)\(\s*\$?([A-Z]+)\$?(\d+)\s*:\s*\$?([A-Z]+)\$?(\d+)\s*\)/gi);
          for (const m of matches) {
            const fn = m[1].toUpperCase();
            const colA = m[2].toUpperCase();
            const rowA = Number(m[3]);
            const colB = m[4].toUpperCase();
            const rowB = Number(m[5]);
            if (colA === colB && rowB > rowA) {
              const cIdx = colIndexFromLetters(colA);
              const formulaRow1 = r + 1;
              const lastDataRow1 = colLastNumericRow.get(cIdx) || 0;
              // If formula sits BELOW the data (e.g. total row at row 12) and stops short (e.g. SUM(B2:B9) while row 10-11 have data!)
              const expectedEnd = Math.min(lastDataRow1, formulaRow1 - 1);
              if (formulaRow1 > rowB + 1 && expectedEnd > rowB) {
                truncatedRanges.push({
                  sheet: name,
                  cell: addr,
                  formula: `=${cell.f}`,
                  issue: `${fn} ends at row ${rowB}, but numeric data continues through row ${expectedEnd} (rows ${rowB + 1}-${expectedEnd} excluded!)`,
                });
              }
            }
          }
        }
      }
    }

    // 3. Check exact duplicate data rows
    const seen = new Map();
    let dupCount = 0;
    const dupExamples = [];
    for (let r = range.s.r + 1; r <= range.e.r; r++) {
      const vals = [];
      let nonEmpty = false;
      for (let c = range.s.c; c <= range.e.c; c++) {
        const v = String(cellDisplay(ws[XLSX.utils.encode_cell({ r, c })])).trim();
        if (v) nonEmpty = true;
        vals.push(v);
      }
      if (!nonEmpty) continue;
      const key = vals.join("\u0001");
      if (seen.has(key)) {
        dupCount++;
        if (dupExamples.length < 5) {
          dupExamples.push({ firstRow: seen.get(key), duplicateRow: r + 1 });
        }
      } else {
        seen.set(key, r + 1);
      }
    }
    if (dupCount > 0) {
      duplicateRowSummaries.push({ sheet: name, duplicateRows: dupCount, examples: dupExamples });
    }
  }

  let penalty =
    formulaErrors.length * 18 +
    truncatedRanges.length * 15 +
    Math.min(25, numbersStoredAsText.length * 4) +
    Math.min(15, duplicateRowSummaries.reduce((a, b) => a + b.duplicateRows, 0) * 2);
  const healthScore = Math.max(0, 100 - penalty);

  return {
    file: abs,
    healthScore,
    summary: {
      sheetsAudited: wb.SheetNames.length,
      totalCells,
      totalFormulas,
      formulaErrorCount: formulaErrors.length,
      truncatedRangeCount: truncatedRanges.length,
      numbersStoredAsTextCount: numbersStoredAsText.length,
      duplicateRowsTotal: duplicateRowSummaries.reduce((a, b) => a + b.duplicateRows, 0),
    },
    formulaErrors: formulaErrors.slice(0, 50),
    truncatedRanges: truncatedRanges.slice(0, 30),
    numbersStoredAsText: numbersStoredAsText.slice(0, 30),
    duplicateRows: duplicateRowSummaries,
  };
}

/**
 * 4. diff_workbooks — Compare two workbooks sheet-by-sheet (cell-by-cell or by key_column).
 */
export function diffWorkbooks(pathA, pathB, opts = {}) {
  const a = loadWorkbook(pathA);
  const b = loadWorkbook(pathB);
  const keyCol = opts.key_column ? String(opts.key_column) : null;
  const maxChanges = Math.max(10, Math.min(200, Number(opts.max_changes || 100)));

  const sheetsA = new Set(a.wb.SheetNames);
  const sheetsB = new Set(b.wb.SheetNames);
  const addedSheets = b.wb.SheetNames.filter((s) => !sheetsA.has(s));
  const removedSheets = a.wb.SheetNames.filter((s) => !sheetsB.has(s));
  const commonSheets = a.wb.SheetNames.filter((s) => sheetsB.has(s));

  const sheetDiffs = [];

  for (const name of commonSheets) {
    const wsA = a.wb.Sheets[name];
    const wsB = b.wb.Sheets[name];

    if (keyCol) {
      const rowsA = XLSX.utils.sheet_to_json(wsA, { defval: "" });
      const rowsB = XLSX.utils.sheet_to_json(wsB, { defval: "" });
      const mapA = new Map();
      const mapB = new Map();
      rowsA.forEach((r) => { if (r[keyCol] !== undefined && r[keyCol] !== "") mapA.set(String(r[keyCol]), r); });
      rowsB.forEach((r) => { if (r[keyCol] !== undefined && r[keyCol] !== "") mapB.set(String(r[keyCol]), r); });

      const addedKeys = [];
      const removedKeys = [];
      const modified = [];

      for (const [k, rb] of mapB) {
        if (!mapA.has(k)) {
          addedKeys.push(k);
        } else {
          const ra = mapA.get(k);
          const allCols = new Set([...Object.keys(ra), ...Object.keys(rb)]);
          for (const col of allCols) {
            const va = ra[col] ?? "";
            const vb = rb[col] ?? "";
            if (String(va) !== String(vb)) {
              const entry = { key: k, column: col, before: va, after: vb };
              if (typeof va === "number" && typeof vb === "number") {
                entry.delta = Number((vb - va).toFixed(6));
                if (va !== 0) entry.pctChange = `${(((vb - va) / Math.abs(va)) * 100).toFixed(2)}%`;
              }
              if (modified.length < maxChanges) modified.push(entry);
            }
          }
        }
      }
      for (const k of mapA.keys()) {
        if (!mapB.has(k)) removedKeys.push(k);
      }

      sheetDiffs.push({
        sheet: name,
        mode: `key_column:${keyCol}`,
        addedRows: addedKeys.length,
        removedRows: removedKeys.length,
        modifiedCells: modified.length,
        addedKeys: addedKeys.slice(0, 30),
        removedKeys: removedKeys.slice(0, 30),
        changes: modified,
      });
    } else {
      const rA = getSheetRange(wsA) || { s: { r: 0, c: 0 }, e: { r: -1, c: -1 } };
      const rB = getSheetRange(wsB) || { s: { r: 0, c: 0 }, e: { r: -1, c: -1 } };
      const maxR = Math.max(rA.e.r, rB.e.r);
      const maxC = Math.max(rA.e.c, rB.e.c);
      const changes = [];
      let totalChanged = 0;

      for (let r = 0; r <= maxR; r++) {
        for (let c = 0; c <= maxC; c++) {
          const addr = XLSX.utils.encode_cell({ r, c });
          const va = cellDisplay(wsA[addr]);
          const vb = cellDisplay(wsB[addr]);
          if (String(va) !== String(vb)) {
            totalChanged++;
            if (changes.length < maxChanges) {
              const entry = { cell: addr, before: va, after: vb };
              if (typeof va === "number" && typeof vb === "number") {
                entry.delta = Number((vb - va).toFixed(6));
                if (va !== 0) entry.pctChange = `${(((vb - va) / Math.abs(va)) * 100).toFixed(2)}%`;
              }
              changes.push(entry);
            }
          }
        }
      }

      sheetDiffs.push({
        sheet: name,
        mode: "cell_coordinates",
        totalChangedCells: totalChanged,
        changes,
      });
    }
  }

  return {
    fileA: a.abs,
    fileB: b.abs,
    addedSheets,
    removedSheets,
    identical:
      addedSheets.length === 0 &&
      removedSheets.length === 0 &&
      sheetDiffs.every((d) => (d.totalChangedCells ?? d.modifiedCells + d.addedRows + d.removedRows) === 0),
    sheetDiffs,
  };
}

/**
 * 5. query_sheet — Filter, group, aggregate (sum/avg/count), and sort rows inside a sheet.
 */
export function querySheet(filePath, opts = {}) {
  const { wb } = loadWorkbook(filePath);
  const sheetName = opts.sheet || wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  if (!ws) throw new Error(`Sheet "${sheetName}" not found.`);

  let rows = XLSX.utils.sheet_to_json(ws, { defval: "" });

  // Filter: where = { column, op: 'eq'|'neq'|'contains'|'gt'|'gte'|'lt'|'lte', value }
  if (opts.where && opts.where.column) {
    const { column, op = "eq", value } = opts.where;
    rows = rows.filter((row) => {
      const cell = row[column];
      const numCell = typeof cell === "number" ? cell : Number(String(cell).replace(/[$,%]/g, ""));
      const numVal = typeof value === "number" ? value : Number(String(value).replace(/[$,%]/g, ""));
      switch (op) {
        case "eq": return String(cell).toLowerCase() === String(value).toLowerCase();
        case "neq": return String(cell).toLowerCase() !== String(value).toLowerCase();
        case "contains": return String(cell).toLowerCase().includes(String(value).toLowerCase());
        case "gt": return Number.isFinite(numCell) && Number.isFinite(numVal) && numCell > numVal;
        case "gte": return Number.isFinite(numCell) && Number.isFinite(numVal) && numCell >= numVal;
        case "lt": return Number.isFinite(numCell) && Number.isFinite(numVal) && numCell < numVal;
        case "lte": return Number.isFinite(numCell) && Number.isFinite(numVal) && numCell <= numVal;
        default: return true;
      }
    });
  }

  const limit = Math.max(1, Math.min(200, Number(opts.limit || 50)));

  // Optional group_by aggregation
  if (opts.group_by) {
    const gCol = String(opts.group_by);
    const sCol = opts.sum_column ? String(opts.sum_column) : null;
    const groups = new Map();
    for (const r of rows) {
      const k = String(r[gCol] ?? "(blank)");
      if (!groups.has(k)) groups.set(k, { [gCol]: k, count: 0, sum: 0, _numCount: 0 });
      const g = groups.get(k);
      g.count++;
      if (sCol) {
        const parsed = parseNumericCandidate(r[sCol]);
        if (parsed.kind !== "text") {
          g.sum += parsed.value;
          g._numCount++;
        }
      }
    }
    let agg = Array.from(groups.values()).map((g) => {
      const out = { [gCol]: g[gCol], count: g.count };
      if (sCol) {
        out[`sum_${sCol}`] = Number(g.sum.toFixed(4));
        out[`avg_${sCol}`] = g._numCount ? Number((g.sum / g._numCount).toFixed(4)) : 0;
      }
      return out;
    });
    const sortKey = opts.sort_by || (sCol ? `sum_${sCol}` : "count");
    const dir = String(opts.sort_dir || "desc").toLowerCase() === "asc" ? 1 : -1;
    agg.sort((a, b) => (a[sortKey] > b[sortKey] ? dir : a[sortKey] < b[sortKey] ? -dir : 0));
    return { sheet: sheetName, matchedRows: rows.length, groupedBy: gCol, rows: agg.slice(0, limit) };
  }

  if (opts.sort_by) {
    const sk = String(opts.sort_by);
    const dir = String(opts.sort_dir || "asc").toLowerCase() === "desc" ? -1 : 1;
    rows.sort((a, b) => (a[sk] > b[sk] ? dir : a[sk] < b[sk] ? -dir : 0));
  }

  return {
    sheet: sheetName,
    matchedRows: rows.length,
    returnedRows: Math.min(rows.length, limit),
    rows: rows.slice(0, limit),
  };
}

// --- Styled OOXML .xlsx Writer (supports live Excel formulas =SUM(...), zero openpyxl warnings!) ---
function xmlEscape(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;")
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "");
}

function sanitizeSheetName(raw, used) {
  let base = String(raw || "Sheet").replace(/[:\\/?*\[\]]/g, " ").replace(/\s+/g, " ").trim().slice(0, 31) || "Sheet";
  let name = base;
  let k = 2;
  while (used.has(name.toLowerCase())) {
    const suf = ` (${k++})`;
    name = base.slice(0, 31 - suf.length) + suf;
  }
  used.add(name.toLowerCase());
  return name;
}

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="5">
    <numFmt numFmtId="164" formatCode="#,##0.##"/>
    <numFmt numFmtId="165" formatCode="$#,##0.00"/>
    <numFmt numFmtId="166" formatCode="&quot;€&quot;#,##0.00"/>
    <numFmt numFmtId="167" formatCode="&quot;£&quot;#,##0.00"/>
    <numFmt numFmtId="168" formatCode="#,##0"/>
  </numFmts>
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/><color rgb="FF1E293B"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/><color rgb="FFFFFFFF"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E3A5F"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFE2E8F0"/></left>
      <right style="thin"><color rgb="FFE2E8F0"/></right>
      <top style="thin"><color rgb="FFE2E8F0"/></top>
      <bottom style="thin"><color rgb="FFE2E8F0"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="8">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="167" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="10" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="168" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>`;

function styleIndex(parsed) {
  if (parsed.kind === "percent") return 6;
  if (parsed.kind === "currency") {
    if (parsed.currency === "EUR") return 4;
    if (parsed.currency === "GBP") return 5;
    if (parsed.currency === "JPY" || parsed.currency === "VND") return 7;
    return 3;
  }
  if (parsed.kind === "number") return Number.isInteger(parsed.value) ? 7 : 2;
  return 0;
}

/**
 * 6. create_styled_workbook — Create a clean, styled multi-sheet .xlsx workbook (supports live formulas like "=SUM(B2:B10)").
 */
export function createStyledWorkbook(outputPath, sheets) {
  if (!outputPath) throw new Error("output_path is required.");
  if (!Array.isArray(sheets) || !sheets.length) throw new Error("sheets array must contain at least one sheet.");

  const sstMap = new Map();
  const sstList = [];
  const intern = (str) => {
    const s = String(str ?? "");
    if (sstMap.has(s)) return sstMap.get(s);
    const id = sstList.length;
    sstList.push(s);
    sstMap.set(s, id);
    return id;
  };

  const used = new Set();
  const files = {};
  const wbSheetsXml = [];
  const wbRelsXml = [];
  const ctOverrides = [
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
  ];

  const stats = [];

  sheets.forEach((sh, idx) => {
    const sheetNum = idx + 1;
    const sheetName = sanitizeSheetName(sh.name || `Sheet ${sheetNum}`, used);
    const headers = Array.isArray(sh.headers) ? sh.headers.map(String) : [];
    const rows = Array.isArray(sh.rows) ? sh.rows : [];
    if (!headers.length) throw new Error(`Sheet "${sheetName}" must include non-empty headers.`);

    const colCount = headers.length;
    const rowCount = rows.length + 1;
    const lastCol = colLetter(colCount - 1);
    const widths = headers.map((h) => Math.max(10, Math.min(46, h.length + 4)));
    const rowXmlParts = [];

    const hCells = headers.map((h, c) => `<c r="${colLetter(c)}1" t="s" s="1"><v>${intern(h)}</v></c>`);
    rowXmlParts.push(`<row r="1" ht="24" customHeight="1">${hCells.join("")}</row>`);

    for (let r = 0; r < rows.length; r++) {
      const excelRow = r + 2;
      const rawRow = Array.isArray(rows[r]) ? rows[r] : headers.map((h) => rows[r]?.[h] ?? "");
      const cells = [];
      for (let c = 0; c < colCount; c++) {
        const val = rawRow[c];
        const ref = `${colLetter(c)}${excelRow}`;
        const dispLen = String(val ?? "").length + 3;
        if (dispLen > widths[c]) widths[c] = Math.min(48, dispLen);

        if (typeof val === "string" && val.trim().startsWith("=") && val.trim().length > 1) {
          const formulaExpr = val.trim().slice(1);
          cells.push(`<c r="${ref}" s="2"><f>${xmlEscape(formulaExpr)}</f></c>`);
        } else {
          const parsed = parseNumericCandidate(val);
          if (parsed.kind !== "text" && typeof parsed.value === "number" && Number.isFinite(parsed.value)) {
            cells.push(`<c r="${ref}" s="${styleIndex(parsed)}"><v>${parsed.value}</v></c>`);
          } else if (parsed.value === "") {
            cells.push(`<c r="${ref}" s="0"/>`);
          } else {
            cells.push(`<c r="${ref}" t="s" s="0"><v>${intern(parsed.value)}</v></c>`);
          }
        }
      }
      rowXmlParts.push(`<row r="${excelRow}" ht="20" customHeight="1">${cells.join("")}</row>`);
    }

    const colsXml = widths.map((w, c) => `<col min="${c + 1}" max="${c + 1}" width="${w.toFixed(1)}" customWidth="1"/>`).join("");
    const sheetXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      `<dimension ref="A1:${lastCol}${rowCount}"/>` +
      `<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>` +
      `<sheetFormatPr defaultRowHeight="20"/>` +
      `<cols>${colsXml}</cols>` +
      `<sheetData>${rowXmlParts.join("")}</sheetData>` +
      `<autoFilter ref="A1:${lastCol}${rowCount}"/>` +
      `</worksheet>`;

    files[`xl/worksheets/sheet${sheetNum}.xml`] = strToU8(sheetXml);
    wbSheetsXml.push(`<sheet name="${xmlEscape(sheetName)}" sheetId="${sheetNum}" r:id="rId${sheetNum}"/>`);
    wbRelsXml.push(`<Relationship Id="rId${sheetNum}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${sheetNum}.xml"/>`);
    ctOverrides.push(`<Override PartName="/xl/worksheets/sheet${sheetNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
    stats.push({ name: sheetName, rows: rows.length, cols: colCount });
  });

  const nextRel = sheets.length + 1;
  wbRelsXml.push(`<Relationship Id="rId${nextRel}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`);
  wbRelsXml.push(`<Relationship Id="rId${nextRel + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>`);

  files["[Content_Types].xml"] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${ctOverrides.join("")}</Types>`
  );
  files["_rels/.rels"] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`
  );
  files["xl/workbook.xml"] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${wbSheetsXml.join("")}</sheets></workbook>`
  );
  files["xl/_rels/workbook.xml.rels"] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRelsXml.join("")}</Relationships>`
  );
  files["xl/styles.xml"] = strToU8(STYLES_XML);
  files["xl/sharedStrings.xml"] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sstList.length}" uniqueCount="${sstList.length}">${sstList.map((s) => `<si><t xml:space="preserve">${xmlEscape(s)}</t></si>`).join("")}</sst>`
  );

  const bytes = zipSync(files, { level: 6 });
  const absOut = path.resolve(outputPath);
  fs.mkdirSync(path.dirname(absOut), { recursive: true });
  fs.writeFileSync(absOut, bytes);

  return { outputPath: absOut, sizeBytes: bytes.length, sheets: stats };
}

/**
 * 7. convert_csv_to_xlsx — Convert a CSV/TSV file into a clean, typed, styled .xlsx workbook.
 */
export function convertCsvToXlsx(csvPath, outputPath, sheetName = "Data") {
  const abs = resolveSafePath(csvPath);
  const rawText = fs.readFileSync(abs, "utf8").replace(/^\uFEFF/, "");
  const wb = XLSX.read(rawText, { type: "string", raw: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "", raw: true });
  if (!matrix.length) throw new Error("CSV file is empty.");
  const headers = matrix[0].map((h, i) => String(h || `Column ${i + 1}`));
  const rows = matrix.slice(1);
  const out = outputPath || abs.replace(/\.(csv|tsv)$/i, "") + ".xlsx";
  return createStyledWorkbook(out, [{ name: sheetName, headers, rows }]);
}

/**
 * 8. batch_audit_folder — Audit every .xlsx file in a folder and return a ranked health report.
 */
export function batchAuditFolder(folderPath, recursive = false) {
  const absDir = resolveSafePath(folderPath);
  if (!fs.statSync(absDir).isDirectory()) throw new Error(`Not a directory: ${absDir}`);

  const found = [];
  const walk = (dir) => {
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
      if (entry.name.startsWith("~$") || entry.name.startsWith(".")) continue;
      const full = path.join(dir, entry.name);
      if (entry.isDirectory()) {
        if (recursive) walk(full);
      } else if (/\.(xlsx|xlsm|xls)$/i.test(entry.name)) {
        found.push(full);
      }
    }
  };
  walk(absDir);

  const results = [];
  for (const file of found.slice(0, 100)) {
    try {
      const rep = auditWorkbook(file);
      results.push({
        file: path.relative(absDir, file),
        healthScore: rep.healthScore,
        formulaErrors: rep.summary.formulaErrorCount,
        truncatedRanges: rep.summary.truncatedRangeCount,
        numbersAsText: rep.summary.numbersStoredAsTextCount,
        duplicateRows: rep.summary.duplicateRowsTotal,
      });
    } catch (e) {
      results.push({ file: path.relative(absDir, file), error: e.message });
    }
  }
  results.sort((a, b) => (a.healthScore ?? -1) - (b.healthScore ?? -1));
  return {
    folder: absDir,
    filesScanned: results.length,
    totalFound: found.length,
    filesWithIssues: results.filter((r) => (r.healthScore ?? 0) < 100).length,
    results,
  };
}
