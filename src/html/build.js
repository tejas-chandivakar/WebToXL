// Writes an extracted HTML table (or array / JSON / CSV data) into a worksheet.

import { Workbook } from '../core/Workbook.js';
import { extractTable } from './table.js';
import { toNode, findAll } from './domAdapter.js';
import { detectType } from '../format/detect.js';

const DEFAULTS = Object.freeze({
  startRow: 1,
  startColumn: 1,
  detectTypes: true, // turn "₹1,250", "25%", "26/12/2026" into real values
  headerDetectTypes: false, // header cells stay as text
});

/** Applies a data-xl-type / data-xl-value override, or auto-detects. */
function resolveCell(rawText, attrs, parse) {
  const forcedValue = attrs['data-xl-value'] ?? attrs['data-value'];
  const raw = forcedValue !== undefined ? forcedValue : rawText;
  const forcedType = (attrs['data-xl-type'] ?? attrs['data-type'] ?? '').toLowerCase();
  const forcedFmt = attrs['data-xl-format'] ?? attrs['data-xl-numfmt'] ?? attrs['data-format'];

  let value, numFmt = null;
  switch (forcedType) {
    case 'text': case 'string':
      value = raw; numFmt = raw !== '' && /^0\d+$/.test(raw) ? 'text' : null; break;
    case 'number': case 'currency': case 'percent': {
      const d = detectType(raw, parse);
      value = d.type === 'number' ? d.value : (Number.parseFloat(raw.replace(/[^\d.eE+-]/g, '')) || 0);
      numFmt = d.numFmt;
      break;
    }
    case 'date': case 'datetime': case 'time': {
      const d = detectType(raw, { ...parse, currencies: false, percentages: false });
      value = d.type === 'date' || d.type === 'number' ? d.value : raw;
      numFmt = d.numFmt;
      break;
    }
    case 'boolean': case 'bool':
      value = /^(true|yes|1|✓|y)$/i.test(raw.trim()); break;
    case '': case 'auto': default: {
      if (parse.detectTypes) { const d = detectType(raw, parse); value = d.value; numFmt = d.numFmt; }
      else value = raw;
      break;
    }
  }
  if (forcedFmt) numFmt = forcedFmt;
  return { value, numFmt };
}

/**
 * Writes an extracted table into a worksheet.
 * @returns {{ rows:number, cols:number }} the area written (in sheet coordinates)
 */
export function writeTableToSheet(ws, table, options = {}) {
  // Workbook parse options supply decimalSeparator / dateOrder, but HTML
  // extraction detects types by default (DEFAULTS wins); an explicit option wins over both.
  const opt = { ...ws.workbook.parseOptions, ...DEFAULTS, ...options };
  const r0 = opt.startRow - 1;
  const c0 = opt.startColumn - 1;

  for (const cell of table.cells) {
    const header = cell.header;
    const parse = { ...ws.workbook.parseOptions, ...opt, detectTypes: header ? opt.headerDetectTypes : opt.detectTypes };
    const { value, numFmt } = resolveCell(cell.text, cell.attrs, parse);
    if (value === null || value === '') {
      if (cell.link) ws.cell(r0 + cell.row + 1, c0 + cell.col + 1); // keep placeholder for links (Phase 5)
      continue;
    }
    const target = ws.cell(r0 + cell.row + 1, c0 + cell.col + 1);
    target.value = value;
    if (numFmt) target.numFmt = numFmt;
    if (cell.link) target._link = cell.link; // consumed in Phase 5
  }

  for (const m of table.merges) {
    ws.merge(r0 + m.top + 1, c0 + m.left + 1, r0 + m.bottom + 1, c0 + m.right + 1);
  }
  return { rows: table.rowCount, cols: table.colCount };
}

/** Writes one HTML table into a (new or given) worksheet. */
export function tableToSheet(target, input, options = {}) {
  const ws = typeof target.addSheet === 'function' ? target.addSheet(options.sheetName) : target;
  writeTableToSheet(ws, extractTable(input), options);
  return ws;
}

/**
 * Converts HTML into a Workbook. One <table> becomes one sheet; with several
 * tables each becomes its own sheet (Sheet1, Sheet2, ... or names from
 * data-xl-sheet / a preceding caption).
 */
export function htmlToWorkbook(input, options = {}) {
  const root = toNode(input);
  const tables = root.tag === 'table' ? [root] : findAll(root, 'table');
  if (tables.length === 0) throw new Error('No <table> found in the input');

  const wb = new Workbook(options.workbook ?? {});
  tables.forEach((table, i) => {
    const name = sheetNameFor(table, i, wb);
    writeTableToSheet(wb.addSheet(name), extractTable(table), options);
  });
  return wb;
}

function sheetNameFor(table, index, wb) {
  let name = table.attrs['data-xl-sheet'] || captionText(table);
  if (name) {
    name = name.replace(/[\[\]:*?/\\]/g, ' ').trim().slice(0, 31);
    if (name && !wb.getSheet(name)) return name;
  }
  return undefined; // let the workbook assign Sheet1, Sheet2, ...
}

function captionText(table) {
  const caption = table.children.find((c) => c && c.tag === 'caption');
  if (!caption) return '';
  let text = '';
  const walk = (n) => { for (const ch of n.children) typeof ch === 'string' ? (text += ch) : walk(ch); };
  walk(caption);
  return text.replace(/\s+/g, ' ').trim();
}
