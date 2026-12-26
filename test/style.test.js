import test from 'node:test';
import assert from 'node:assert/strict';

import { Workbook, toArgb, toRgb, isDark,
  normalizeFont, normalizeFill, normalizeBorder, normalizeAlignment,
  parseInlineStyle, collectStylesheet, matchedDeclarations, cssToExcelStyle,
  parseHtml, htmlToWorkbook } from '../src/index.js';
import { readStoredZip } from './helpers.js';

// ---------- color -----------------------------------------------------------

test('toArgb: hex forms', () => {
  assert.equal(toArgb('#F00'), 'FFFF0000');
  assert.equal(toArgb('#f00'), 'FFFF0000');
  assert.equal(toArgb('#FF0000'), 'FFFF0000');
  assert.equal(toArgb('FF0000'), 'FFFF0000');
  assert.equal(toArgb('#80FF0000'), '80FF0000'); // 4-byte ARGB input
});

test('toArgb: named and rgb/hsl', () => {
  assert.equal(toArgb('red'), 'FFFF0000');
  assert.equal(toArgb('RebeccaPurple'), 'FF663399');
  assert.equal(toArgb('rgb(255,0,0)'), 'FFFF0000');
  assert.equal(toArgb('rgb(100%,0%,0%)'), 'FFFF0000');
  assert.equal(toArgb('rgba(255,0,0,0.5)'), '80FF0000');
  assert.equal(toArgb('hsl(0,100%,50%)'), 'FFFF0000');
  assert.equal(toArgb('hsl(120,100%,50%)'), 'FF00FF00');
});

test('toArgb: empties and unparseable → null', () => {
  assert.equal(toArgb(null), null);
  assert.equal(toArgb(''), null);
  assert.equal(toArgb('transparent'), null);
  assert.equal(toArgb('currentColor'), null);
  assert.equal(toArgb('pantone-306-c'), null);
});

test('toRgb strips alpha; isDark judges luminance', () => {
  assert.equal(toRgb('red'), 'FF0000');
  assert.equal(toRgb('#80FF0000'), 'FF0000');
  assert.ok(isDark(toArgb('#1F4E78')));
  assert.ok(!isDark(toArgb('#FFEB9C')));
});

// ---------- style normalization --------------------------------------------

test('normalizeFont: shorthand strings', () => {
  assert.deepEqual(normalizeFont('bold'), { bold: true });
  assert.deepEqual(normalizeFont('italic'), { italic: true });
  assert.deepEqual(normalizeFont('underline'), { underline: 'single' });
});

test('normalizeFont: full spec', () => {
  const f = normalizeFont({ name: 'Arial', size: 12.25, color: '#333', bold: true, italic: true, underline: 'double' });
  assert.equal(f.name, 'Arial');
  assert.equal(f.size, 12.5); // half-point rounding
  assert.equal(f.color, 'FF333333');
  assert.equal(f.bold, true);
  assert.equal(f.italic, true);
  assert.equal(f.underline, 'double');
});

test('normalizeFill: solid shorthand and pattern', () => {
  assert.deepEqual(normalizeFill('#FFE699'), { patternType: 'solid', fgColor: 'FFFFE699' });
  const p = normalizeFill({ patternType: 'darkDown', fgColor: 'red', bgColor: 'white' });
  assert.equal(p.patternType, 'darkDown');
  assert.equal(p.fgColor, 'FFFF0000');
  assert.equal(p.bgColor, 'FFFFFFFF');
});

test('normalizeBorder: shorthand and per-side', () => {
  const all = normalizeBorder('thin');
  assert.equal(all.left.style, 'thin');
  assert.equal(all.right.style, 'thin');
  const perSide = normalizeBorder({ bottom: 'medium', top: { style: 'thin', color: '#888' } });
  assert.equal(perSide.bottom.style, 'medium');
  assert.equal(perSide.top.style, 'thin');
  assert.equal(perSide.top.color, 'FF888888');
  assert.equal(perSide.left, undefined);
});

test('normalizeAlignment: various shapes', () => {
  assert.deepEqual(normalizeAlignment('center'), { horizontal: 'center' });
  assert.deepEqual(normalizeAlignment({ wrap: true }), { wrapText: true });
  assert.deepEqual(normalizeAlignment({ vertical: 'middle' }), { vertical: 'center' });
  assert.deepEqual(normalizeAlignment({ rtl: true }), { readingOrder: 2 });
  assert.equal(normalizeAlignment({ textRotation: -45 }).textRotation, 135);
});

// ---------- Cell fluent API ------------------------------------------------

test('Cell: fluent chain builds a style', () => {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  const a1 = ws.cell('A1');
  a1.value = 'Header';
  a1.bold().italic().color('red').fontSize(14).fill('#FFE699').border('thin').align({ horizontal: 'center', vertical: 'middle', wrap: true });
  const s = a1.style;
  assert.equal(s.font.bold, true);
  assert.equal(s.font.italic, true);
  assert.equal(s.font.color, 'FFFF0000');
  assert.equal(s.font.size, 14);
  assert.equal(s.fill.fgColor, 'FFFFE699');
  assert.equal(s.border.left.style, 'thin');
  assert.equal(s.alignment.horizontal, 'center');
  assert.equal(s.alignment.wrapText, true);
});

// ---------- CSS reader -----------------------------------------------------

test('parseInlineStyle', () => {
  const out = parseInlineStyle('color:red; font-weight: bold !important; background:#eee');
  assert.equal(out.color, 'red');
  assert.equal(out['font-weight'], 'bold');
  assert.equal(out.background, '#eee');
});

test('collectStylesheet + matchedDeclarations', () => {
  const html = `
    <style>
      td { color: red; }
      .num { text-align: right; }
      thead th { background: #1F4E78; color: white; font-weight: bold; }
    </style>
    <table id="t">
      <thead><tr><th>A</th><th>B</th></tr></thead>
      <tbody><tr><td class="num" style="color: blue">1</td><td>2</td></tr></tbody>
    </table>`;
  const root = parseHtml(html);
  const rules = collectStylesheet(root);
  assert.ok(rules.length >= 3);

  // Find the first td.num under tbody.
  const findTd = (n) => {
    for (const c of n.children ?? []) {
      if (typeof c === 'string') continue;
      if (c.tag === 'td' && c.attrs.class === 'num') return c;
      const r = findTd(c); if (r) return r;
    }
    return null;
  };
  const td = findTd(root);
  const decls = matchedDeclarations(td, [], rules);
  assert.equal(decls['text-align'], 'right');
  assert.equal(decls.color, 'blue'); // inline beats stylesheet
});

test('cssToExcelStyle maps the common CSS props', () => {
  const spec = cssToExcelStyle({
    color: '#1F4E78',
    'background-color': '#FFE699',
    'font-family': '"Segoe UI", Arial, sans-serif',
    'font-size': '12pt',
    'font-weight': '700',
    'font-style': 'italic',
    'text-decoration': 'underline',
    'text-align': 'center',
    'vertical-align': 'middle',
    'white-space': 'pre-wrap',
    border: '1px solid #000',
  });
  assert.equal(spec.font.color, '#1F4E78');
  assert.equal(spec.font.name, 'Segoe UI');
  assert.equal(spec.font.size, 12);
  assert.equal(spec.font.bold, true);
  assert.equal(spec.font.italic, true);
  assert.equal(spec.font.underline, 'single');
  assert.equal(spec.fill.color, '#FFE699');
  assert.equal(spec.border.left.style, 'thin');
  assert.equal(spec.border.right.style, 'thin');
  assert.equal(spec.alignment.horizontal, 'center');
  assert.equal(spec.alignment.vertical, 'center');
  assert.equal(spec.alignment.wrapText, true);
});

// ---------- End-to-end: HTML → styled XLSX --------------------------------

test('htmlToWorkbook applies inline + stylesheet CSS to cells', async () => {
  const html = `
    <style>
      thead th { background:#1F4E78; color:#ffffff; font-weight:bold; text-align:center; }
      td.money { color:#006100; }
    </style>
    <table>
      <thead><tr><th>Item</th><th>Price</th></tr></thead>
      <tbody>
        <tr><td>Rice</td><td class="money" style="font-weight:bold">₹1,250</td></tr>
      </tbody>
    </table>`;
  const wb = htmlToWorkbook(html);
  const bytes = wb.toUint8Array();
  const files = readStoredZip(bytes);
  const styles = files.get('xl/styles.xml');
  const sheet = files.get('xl/worksheets/sheet1.xml');
  assert.ok(styles.includes('rgb="FF1F4E78"'), 'header fill color present');
  assert.ok(styles.includes('rgb="FFFFFFFF"'), 'header font color present');
  assert.ok(styles.includes('<b/>'), 'bold font emitted');
  // Cell styles referenced on both header and body cells.
  const bodyCellStyles = [...sheet.matchAll(/<c[^/>]+s="(\d+)"/g)].map((m) => Number(m[1]));
  assert.ok(bodyCellStyles.length >= 3);
});

// ---------- Workbook named styles & banded rows ---------------------------

test('Workbook: built-in named style', () => {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  ws.cell('A1').value = 'OK';
  ws.cell('A1').useStyle(wb, 'Good');
  const s = ws.cell('A1').style;
  assert.equal(s.fill.fgColor, 'FFC6EFCE');
  assert.equal(s.font.color, 'FF006100');
  assert.equal(s.font.bold, true);
});

test('Worksheet: banded rows + column widths', () => {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  ws.addRow(['A', 'B', 'C']);
  ws.addRow([1, 2, 3]);
  ws.addRow([4, 5, 6]);
  ws.addRow([7, 8, 9]);
  ws.banded({ header: { fill: '#4472C4', font: { color: '#FFFFFF', bold: true } }, odd: '#F0F7FF', even: '#FFFFFF' });
  ws.column('B', { width: 20 });
  const bytes = wb.toUint8Array();
  const files = readStoredZip(bytes);
  const sheet = files.get('xl/worksheets/sheet1.xml');
  assert.ok(sheet.includes('<col min="2" max="2"'));
  const styles = files.get('xl/styles.xml');
  assert.ok(styles.includes('FF4472C4'));
  assert.ok(styles.includes('FFF0F7FF'));
});
