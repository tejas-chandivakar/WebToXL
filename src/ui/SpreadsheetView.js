import { columnToLetters } from '../utils/cellRef.js';

const DEFAULT_COL_WIDTH = 100;
const DEFAULT_ROW_HEIGHT = 24;
const HEADER_WIDTH = 50;
const HEADER_HEIGHT = 28;

function escHtml(s) {
  return String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function cellKey(r, c) { return `${r},${c}`; }

export class SpreadsheetView {
  #workbook;
  #activeSheet = 0;

  constructor(workbook) {
    this.#workbook = workbook;
  }

  get sheetNames() {
    return this.#workbook.sheets.map(s => s.name);
  }

  get activeSheet() { return this.#activeSheet; }
  set activeSheet(idx) {
    if (idx >= 0 && idx < this.#workbook.sheets.length) this.#activeSheet = idx;
  }

  #sheetGrid(sheet) {
    const cells = new Map();
    let maxRow = 0, maxCol = 0;
    for (const { row, cells: rowCells } of sheet._sortedRows()) {
      if (row > maxRow) maxRow = row;
      for (const cell of rowCells) {
        cells.set(cellKey(row, cell.col), cell);
        if (cell.col > maxCol) maxCol = cell.col;
      }
    }
    maxRow = Math.max(maxRow, 20);
    maxCol = Math.max(maxCol, 10);
    return { cells, maxRow, maxCol };
  }

  toHTML({ maxRows, maxCols, theme = 'light' } = {}) {
    const sheet = this.#workbook.sheets[this.#activeSheet];
    if (!sheet) return '<p>No sheet</p>';
    const { cells, maxRow, maxCol } = this.#sheetGrid(sheet);
    const rows = maxRows ? Math.min(maxRow, maxRows) : maxRow;
    const cols = maxCols ? Math.min(maxCol, maxCols) : maxCol;

    const merges = new Set();
    const mergeOrigin = new Map();
    for (const ref of sheet._mergeRefs) {
      const m = ref.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
      if (!m) continue;
      const c1 = lettersToCol(m[1]), r1 = parseInt(m[2], 10);
      const c2 = lettersToCol(m[3]), r2 = parseInt(m[4], 10);
      const rs = r2 - r1 + 1, cs = c2 - c1 + 1;
      mergeOrigin.set(cellKey(r1, c1), { rowspan: rs, colspan: cs });
      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          if (r !== r1 || c !== c1) merges.add(cellKey(r, c));
        }
      }
    }

    const isDark = theme === 'dark';
    const bg = isDark ? '#1e1e1e' : '#ffffff';
    const headerBg = isDark ? '#2d2d2d' : '#f3f3f3';
    const borderColor = isDark ? '#404040' : '#e0e0e0';
    const textColor = isDark ? '#d4d4d4' : '#333333';
    const headerText = isDark ? '#a0a0a0' : '#666666';
    const activeBg = isDark ? '#264f78' : '#e8f0fe';
    const tabBg = isDark ? '#252526' : '#f5f5f5';
    const tabActiveBg = isDark ? '#1e1e1e' : '#ffffff';

    let html = `<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<title>${escHtml(sheet.name)} – WebToXL Preview</title>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font:13px/1.4 -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif;color:${textColor};background:${bg};overflow:hidden}
.container{display:flex;flex-direction:column;height:100vh}
.formula-bar{display:flex;align-items:center;border-bottom:1px solid ${borderColor};padding:4px 8px;gap:8px;background:${headerBg}}
.cell-ref{font-weight:600;min-width:60px;font-size:12px;color:${headerText}}
.formula-input{flex:1;border:1px solid ${borderColor};border-radius:3px;padding:2px 6px;font:13px monospace;background:${bg};color:${textColor}}
.grid-wrapper{flex:1;overflow:auto;position:relative}
table{border-collapse:collapse;table-layout:fixed}
th,td{border:1px solid ${borderColor};padding:2px 5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;height:${DEFAULT_ROW_HEIGHT}px}
th{background:${headerBg};color:${headerText};font-weight:500;text-align:center;position:sticky;z-index:2;font-size:12px}
thead th{top:0;z-index:3}
.row-header{position:sticky;left:0;z-index:2;width:${HEADER_WIDTH}px;min-width:${HEADER_WIDTH}px}
.corner{position:sticky;top:0;left:0;z-index:4;background:${headerBg}}
td{background:${bg};min-width:${DEFAULT_COL_WIDTH}px}
td.num{text-align:right}
.sheet-tabs{display:flex;border-top:1px solid ${borderColor};background:${tabBg};padding:4px 8px;gap:4px}
.sheet-tab{padding:4px 12px;border:1px solid ${borderColor};border-radius:4px 4px 0 0;cursor:pointer;font-size:12px;color:${headerText};background:${tabBg}}
.sheet-tab.active{background:${tabActiveBg};color:${textColor};font-weight:600;border-bottom-color:${tabActiveBg}}
</style>
</head>
<body>
<div class="container">
<div class="formula-bar">
<span class="cell-ref">A1</span>
<input class="formula-input" readonly>
</div>
<div class="grid-wrapper">
<table>
<thead><tr><th class="corner row-header"></th>`;

    for (let c = 1; c <= cols; c++) {
      html += `<th style="width:${DEFAULT_COL_WIDTH}px">${columnToLetters(c)}</th>`;
    }
    html += '</tr></thead><tbody>';

    for (let r = 1; r <= rows; r++) {
      html += `<tr><th class="row-header">${r}</th>`;
      for (let c = 1; c <= cols; c++) {
        const key = cellKey(r, c);
        if (merges.has(key)) continue;
        const merge = mergeOrigin.get(key);
        const cell = cells.get(key);
        const val = cell?.value;
        const cls = typeof val === 'number' ? ' class="num"' : '';
        const span = merge ? ` rowspan="${merge.rowspan}" colspan="${merge.colspan}"` : '';
        html += `<td${cls}${span}>${escHtml(val)}</td>`;
      }
      html += '</tr>';
    }

    html += '</tbody></table></div>';
    html += '<div class="sheet-tabs">';
    for (let i = 0; i < this.#workbook.sheets.length; i++) {
      const active = i === this.#activeSheet ? ' active' : '';
      html += `<div class="sheet-tab${active}">${escHtml(this.#workbook.sheets[i].name)}</div>`;
    }
    html += '</div></div></body></html>';
    return html;
  }

  toJSON() {
    const sheet = this.#workbook.sheets[this.#activeSheet];
    if (!sheet) return { rows: [], merges: [] };
    const { cells, maxRow, maxCol } = this.#sheetGrid(sheet);
    const rows = [];
    for (let r = 1; r <= maxRow; r++) {
      const row = {};
      for (let c = 1; c <= maxCol; c++) {
        const cell = cells.get(cellKey(r, c));
        if (cell?.value !== undefined && cell.value !== null) {
          row[columnToLetters(c) + r] = cell.value;
        }
      }
      if (Object.keys(row).length) rows.push(row);
    }
    return { rows, sheetName: sheet.name, merges: [...sheet._mergeRefs] };
  }
}

function lettersToCol(letters) {
  let col = 0;
  for (const c of letters.toUpperCase()) col = col * 26 + (c.charCodeAt(0) - 64);
  return col;
}
