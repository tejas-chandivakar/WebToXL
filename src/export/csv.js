function escCsv(val, delimiter) {
  const s = val === null || val === undefined ? '' : String(val);
  if (s.includes(delimiter) || s.includes('"') || s.includes('\n') || s.includes('\r')) {
    return '"' + s.replace(/"/g, '""') + '"';
  }
  return s;
}

function sheetToGrid(sheet) {
  const grid = [];
  let maxCol = 0;
  for (const { row, cells } of sheet._sortedRows()) {
    while (grid.length < row) grid.push([]);
    const rowArr = [];
    for (const cell of cells) {
      while (rowArr.length < cell.col - 1) rowArr.push(null);
      rowArr.push(cell.value);
      if (cell.col > maxCol) maxCol = cell.col;
    }
    grid[row - 1] = rowArr;
  }
  for (const r of grid) {
    while (r.length < maxCol) r.push(null);
  }
  return grid;
}

export function toCsv(sheet, { delimiter = ',', bom = false, lineEnding = '\r\n' } = {}) {
  const grid = sheetToGrid(sheet);
  const lines = grid.map(r => r.map(v => escCsv(v, delimiter)).join(delimiter));
  const csv = lines.join(lineEnding);
  return (bom ? '\uFEFF' : '') + csv;
}

export function toTsv(sheet, options = {}) {
  return toCsv(sheet, { ...options, delimiter: '\t' });
}

export function toMarkdown(sheet) {
  const grid = sheetToGrid(sheet);
  if (grid.length === 0) return '';
  const header = grid[0];
  const lines = [];
  lines.push('| ' + header.map(v => String(v ?? '')).join(' | ') + ' |');
  lines.push('| ' + header.map(() => '---').join(' | ') + ' |');
  for (let i = 1; i < grid.length; i++) {
    lines.push('| ' + grid[i].map(v => String(v ?? '')).join(' | ') + ' |');
  }
  return lines.join('\n');
}

export function toJsonRecords(sheet) {
  const grid = sheetToGrid(sheet);
  if (grid.length < 2) return [];
  const headers = grid[0].map(v => String(v ?? ''));
  return grid.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i] ?? null; });
    return obj;
  });
}

export function toHtmlTable(sheet, { className, caption } = {}) {
  const grid = sheetToGrid(sheet);
  const cls = className ? ` class="${className}"` : '';
  let html = `<table${cls}>\n`;
  if (caption) html += `<caption>${escHtml(caption)}</caption>\n`;
  for (let i = 0; i < grid.length; i++) {
    const tag = i === 0 ? 'th' : 'td';
    html += '<tr>';
    for (const v of grid[i]) {
      html += `<${tag}>${escHtml(String(v ?? ''))}</${tag}>`;
    }
    html += '</tr>\n';
  }
  html += '</table>';
  return html;
}

function escHtml(s) {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
