// Non-HTML input sources: array of arrays, array of objects (JSON), and CSV/TSV.

import { Workbook } from '../core/Workbook.js';

/** Writes a 2D array into a worksheet. Nested arrays are rows. */
export function writeAoaToSheet(ws, rows, options = {}) {
  const { startColumn = 1, header, detectTypes, numFmt } = options;
  if (!Array.isArray(rows)) throw new TypeError('Expected an array of rows');
  if (header) ws.addRow(header, { startColumn, detectTypes: false });
  for (const row of rows) {
    if (!Array.isArray(row)) throw new TypeError('Each row must be an array');
    ws.addRow(row, { startColumn, detectTypes, numFmt });
  }
  return ws;
}

/**
 * Writes an array of plain objects. Columns come from `columns` (keys or
 * { key, header, numFmt }) or, by default, the union of keys in document order.
 */
export function writeObjectsToSheet(ws, records, options = {}) {
  const { detectTypes, headerRow = true } = options;
  if (!Array.isArray(records)) throw new TypeError('Expected an array of objects');

  const columns = normalizeColumns(options.columns, records);
  if (headerRow) ws.addRow(columns.map((c) => c.header), { detectTypes: false });
  for (const record of records) {
    const values = columns.map((c) => flatten(record?.[c.key]));
    const formats = columns.map((c) => c.numFmt ?? null);
    ws.addRow(values, { detectTypes, numFmt: formats });
  }
  return ws;
}

function normalizeColumns(columns, records) {
  if (columns) {
    return columns.map((c) => (typeof c === 'string'
      ? { key: c, header: c, numFmt: null }
      : { key: c.key, header: c.header ?? c.key, numFmt: c.numFmt ?? null }));
  }
  const keys = [];
  const seen = new Set();
  for (const record of records) {
    if (record && typeof record === 'object') {
      for (const k of Object.keys(record)) if (!seen.has(k)) { seen.add(k); keys.push(k); }
    }
  }
  return keys.map((k) => ({ key: k, header: k, numFmt: null }));
}

function flatten(value) {
  if (value === null || value === undefined) return null;
  if (value instanceof Date || typeof value !== 'object') return value;
  return JSON.stringify(value); // arrays/objects become JSON text in a cell
}

/**
 * Parses CSV / TSV text into a 2D array of strings. Handles quoted fields,
 * doubled quotes, and newlines inside quotes. Delimiter is auto-detected
 * between comma, tab and semicolon when not given.
 */
export function parseDelimited(text, options = {}) {
  let src = text.charCodeAt(0) === 0xFEFF ? text.slice(1) : text; // strip BOM
  const delimiter = options.delimiter ?? detectDelimiter(src);
  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;
  let started = false;

  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (inQuotes) {
      if (ch === '"') {
        if (src[i + 1] === '"') { field += '"'; i++; }
        else inQuotes = false;
      } else field += ch;
      continue;
    }
    if (ch === '"') { inQuotes = true; started = true; }
    else if (ch === delimiter) { row.push(field); field = ''; started = true; }
    else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && src[i + 1] === '\n') i++;
      row.push(field); rows.push(row);
      row = []; field = ''; started = false;
    } else { field += ch; started = true; }
  }
  if (started || field !== '' || row.length) { row.push(field); rows.push(row); }
  return rows;
}

function detectDelimiter(text) {
  const sample = text.slice(0, 4096).split(/\r?\n/).slice(0, 5).join('\n');
  const counts = { ',': 0, '\t': 0, ';': 0 };
  let inQuotes = false;
  for (const ch of sample) {
    if (ch === '"') inQuotes = !inQuotes;
    else if (!inQuotes && ch in counts) counts[ch]++;
  }
  return Object.entries(counts).sort((a, b) => b[1] - a[1])[0][1] > 0
    ? Object.entries(counts).sort((a, b) => b[1] - a[1])[0][0]
    : ',';
}

/** Builds a one-sheet workbook from CSV/TSV text (type detection on by default). */
export function csvToWorkbook(text, options = {}) {
  const wb = new Workbook({ detectTypes: options.detectTypes ?? true, ...(options.workbook ?? {}) });
  const ws = wb.addSheet(options.sheetName);
  const rows = parseDelimited(text, options);
  writeAoaToSheet(ws, rows, { detectTypes: options.detectTypes ?? true });
  return wb;
}

/** Builds a one-sheet workbook from an array of arrays or array of objects. */
export function dataToWorkbook(data, options = {}) {
  const wb = new Workbook({ detectTypes: options.detectTypes ?? false, ...(options.workbook ?? {}) });
  const ws = wb.addSheet(options.sheetName);
  if (Array.isArray(data) && data.length && Array.isArray(data[0])) writeAoaToSheet(ws, data, options);
  else writeObjectsToSheet(ws, data, options);
  return wb;
}
