// Writes an extracted HTML table (or array / JSON / CSV data) into a worksheet.

import { Workbook } from '../core/Workbook.js';
import { extractTable } from './table.js';
import { toNode, findAll } from './domAdapter.js';
import { detectType } from '../format/detect.js';
import { collectStylesheet, matchedDeclarations } from './css.js';
import { cssToExcelStyle } from './cssToStyle.js';
import { HtmlNode } from './parse.js';

const DEFAULTS = Object.freeze({
  startRow: 1,
  startColumn: 1,
  detectTypes: true, // turn "₹1,250", "25%", "26/12/2026" into real values
  headerDetectTypes: false, // header cells stay as text
  styles: true,     // read CSS (inline + <style>) and apply font/fill/border/alignment
});

/** Applies a data-xl-type / data-xl-value override, or auto-detects. */
function resolveCell(rawText, attrs, parse) {
  const forcedValue = attrs['data-xl-value'] ?? attrs['data-value'];
  const raw = forcedValue !== undefined ? forcedValue : rawText;
  const forcedType = (attrs['data-xl-type'] ?? attrs['data-type'] ?? '').toLowerCase();
  const forcedFmt = attrs['data-xl-format'] ?? attrs['data-xl-numfmt'] ?? attrs['data-numfmt'] ?? attrs['data-format'];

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

  // Precompute ancestors for each cell's node: [..., row, table]. Used by the
  // CSS reader so `color` on a <tr> trickles down to its cells.
  const stylesheet = opt.styles ? (opt.stylesheet ?? table.stylesheet ?? null) : null;

  for (const cell of table.cells) {
    const header = cell.header;
    const parse = { ...ws.workbook.parseOptions, ...opt, detectTypes: header ? opt.headerDetectTypes : opt.detectTypes };
    const { value, numFmt } = resolveCell(cell.text, cell.attrs, parse);
    const target = ws.cell(r0 + cell.row + 1, c0 + cell.col + 1);
    const formulaExpr = cell.attrs?.['data-formula'] ?? cell.attrs?.['data-xl-formula'];
    if (formulaExpr) {
      target.setFormula(formulaExpr, value ?? null);
      if (numFmt) target.numFmt = numFmt;
    } else if (value !== null && value !== '') {
      target.value = value;
      if (numFmt) target.numFmt = numFmt;
    }
    if (cell.link) target._link = cell.link; // consumed in Phase 5
    if (opt.styles && cell.node instanceof HtmlNode) {
      applyCssStyle(target, cell, stylesheet, table);
    }
    if ((value === null || value === '') && !target._style && !cell.link) {
      // Nothing to write and no styling: don't leave an empty cell behind.
      ws.cell(r0 + cell.row + 1, c0 + cell.col + 1).value = null;
    }
  }

  // Row heights from <tr style="height:…"> or from CSS on the row.
  if (opt.styles && table.rowStyles) {
    for (const [rowIndex, props] of table.rowStyles) {
      if (props?.height) ws.row(r0 + rowIndex + 1, { height: props.height });
    }
  }

  // Column widths from <col style="width:…">.
  if (opt.styles && table.colWidths) {
    for (const [colIndex, width] of table.colWidths) {
      ws.column(c0 + colIndex + 1, { width });
    }
  }

  for (const m of table.merges) {
    ws.merge(r0 + m.top + 1, c0 + m.left + 1, r0 + m.bottom + 1, c0 + m.right + 1);
  }

  // Propagate anchor cell borders to merge edge cells so Excel renders them.
  if (opt.styles) {
    for (const m of table.merges) {
      const tr = r0 + m.top + 1, lc = c0 + m.left + 1;
      const br = r0 + m.bottom + 1, rc = c0 + m.right + 1;
      const anchor = ws.cell(tr, lc);
      const bdr = anchor._style?.border;
      if (!bdr) continue;
      // Every edge cell of the merge gets the matching border side.
      for (let r = tr; r <= br; r++) {
        for (let c = lc; c <= rc; c++) {
          if (r === tr && c === lc) continue; // anchor already styled
          const patch = {};
          if (r === tr && bdr.top) patch.top = bdr.top;
          if (r === br && bdr.bottom) patch.bottom = bdr.bottom;
          if (c === lc && bdr.left) patch.left = bdr.left;
          if (c === rc && bdr.right) patch.right = bdr.right;
          if (Object.keys(patch).length) ws.cell(r, c).applyStyle({ border: patch });
        }
      }
    }
  }

  if (opt.autoFit !== false) {
    const explicitCols = new Set();
    if (table.colWidths) for (const [ci] of table.colWidths) explicitCols.add(c0 + ci + 1);
    for (let c = 1; c <= table.colCount; c++) {
      if (!explicitCols.has(c0 + c)) ws.autoFitColumn(c0 + c);
    }
  }

  return { rows: table.rowCount, cols: table.colCount };
}

function applyCssStyle(target, extractedCell, stylesheet, table) {
  const node = extractedCell.node;
  const ancestors = [table.rootTable, extractedCell.section, extractedCell.rowNode].filter(Boolean);
  // Try getComputedStyle first when a real DOM node is behind this HtmlNode.
  let css = null;
  if (node._dom && typeof globalThis !== 'undefined' && typeof globalThis.getComputedStyle === 'function') {
    try { css = flattenComputed(globalThis.getComputedStyle(node._dom)); }
    catch { /* ignore and fall back to parsed inline/stylesheet */ }
  }
  if (!css) css = matchedDeclarations(node, ancestors, stylesheet);
  if (!css || Object.keys(css).length === 0) return;
  const spec = cssToExcelStyle(css);
  if (spec.font || spec.fill || spec.border || spec.alignment) target.applyStyle(spec);
}

function flattenComputed(decl) {
  const out = {};
  for (let i = 0; i < decl.length; i++) {
    const name = decl.item(i);
    out[name] = decl.getPropertyValue(name);
  }
  // Core text props may not be in the enumeration — pull a known list explicitly.
  for (const p of ['color', 'background-color', 'font-family', 'font-size', 'font-weight',
    'font-style', 'text-decoration', 'text-decoration-line', 'text-align', 'vertical-align',
    'white-space', 'direction', 'text-indent', 'transform', 'width', 'height',
    'border', 'border-left', 'border-right', 'border-top', 'border-bottom']) {
    if (!(p in out)) {
      const v = decl.getPropertyValue(p);
      if (v) out[p] = v;
    }
  }
  return out;
}

/** Writes one HTML table into a (new or given) worksheet. */
export function tableToSheet(target, input, options = {}) {
  const ws = typeof target.addSheet === 'function' ? target.addSheet(options.sheetName) : target;
  const root = toNode(input);
  const tableNode = root.tag === 'table' ? root : findAll(root, 'table')[0] ?? root;
  const extracted = extractTable(tableNode);
  const stylesheet = options.styles === false ? null : collectStylesheet(root);
  extracted.stylesheet = stylesheet;
  extracted.rootTable = tableNode;
  attachRowAndColInfo(tableNode, extracted);
  writeTableToSheet(ws, extracted, options);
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
  const stylesheet = options.styles === false ? null : collectStylesheet(root);
  tables.forEach((table, i) => {
    const name = sheetNameFor(table, i, wb);
    const extracted = extractTable(table);
    extracted.stylesheet = stylesheet;
    extracted.rootTable = table;
    attachRowAndColInfo(table, extracted);
    writeTableToSheet(wb.addSheet(name), extracted, options);
  });
  return wb;
}

function attachRowAndColInfo(tableNode, extracted) {
  // Row heights from <tr style="height:…">.
  const rowStyles = new Map();
  const colWidths = new Map();
  if (tableNode && tableNode.children) {
    let rowIndex = 0;
    const visit = (node) => {
      for (const child of node.children) {
        if (!(child instanceof HtmlNode)) continue;
        if (child.tag === 'tr') {
          const inline = child.attrs.style;
          if (inline) {
            const m = /height\s*:\s*([^;]+)/i.exec(inline);
            if (m) {
              const ptMatch = /([\d.]+)\s*(px|pt)/.exec(m[1]);
              if (ptMatch) {
                const v = Number.parseFloat(ptMatch[1]);
                const height = ptMatch[2] === 'px' ? v * 0.75 : v;
                rowStyles.set(rowIndex, { height });
              }
            }
          }
          rowIndex++;
        } else if (child.tag === 'col') {
          const idx = colWidths.size;
          const inline = child.attrs.style ?? '';
          const m = /width\s*:\s*([^;]+)/i.exec(inline) ?? (child.attrs.width ? [, child.attrs.width] : null);
          if (m) {
            const px = parsePixels(m[1]);
            if (px !== null) colWidths.set(idx, Math.max(4, Math.round((px / 7) * 100) / 100));
          }
        } else {
          visit(child);
        }
      }
    };
    visit(tableNode);
  }
  if (rowStyles.size) extracted.rowStyles = rowStyles;
  if (colWidths.size) extracted.colWidths = colWidths;
}

function parsePixels(raw) {
  const text = String(raw).trim();
  const m = /^(-?\d*\.?\d+)(px|pt|%)?$/.exec(text);
  if (!m) return null;
  const n = Number.parseFloat(m[1]);
  const unit = m[2] ?? 'px';
  if (unit === 'pt') return n / 0.75;
  if (unit === '%') return null;
  return n;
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
