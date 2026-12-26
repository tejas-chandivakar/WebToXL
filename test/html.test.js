import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseHtml } from '../src/html/parse.js';
import { decodeEntities } from '../src/html/entities.js';
import { extractTable } from '../src/html/table.js';
import { htmlToWorkbook, tableToSheet } from '../src/html/build.js';
import { parseDelimited, dataToWorkbook, csvToWorkbook } from '../src/sources/data.js';
import { Workbook } from '../src/index.js';
import { readStoredZip } from './helpers.js';

test('entity decoding', () => {
  assert.equal(decodeEntities('a &amp; b &lt;c&gt;'), 'a & b <c>');
  assert.equal(decodeEntities('&#8377;100 &rupee;50'), '₹100 ₹50');
  assert.equal(decodeEntities('&#x1F600;'), '😀');
  assert.equal(decodeEntities('5 &times; 3'), '5 × 3');
  assert.equal(decodeEntities('&nbsp;'), '\u00A0');
  assert.equal(decodeEntities('&unknownentity;'), '&unknownentity;');
});

test('HTML parser builds a tree and recovers from unclosed tags', () => {
  const root = parseHtml('<div class="x"><p>hi<p>there</div>');
  const div = root.children[0];
  assert.equal(div.tag, 'div');
  assert.equal(div.attrs.class, 'x');
  assert.equal(div.children.length, 2, 'second <p> implicitly closes the first');
  assert.equal(div.children[0].tag, 'p');

  const img = parseHtml('<img src="a.png">text').children;
  assert.equal(img[0].tag, 'img');
  assert.equal(img[1], 'text');

  // Comments and scripts are ignored by text extraction.
  const t = parseHtml('<b>keep</b><!-- drop --><script>var x=1<2;</script>');
  assert.equal(t.children[0].tag, 'b');
});

test('simple table extraction with header', () => {
  const html = `<table><thead><tr><th>Item</th><th>Qty</th></tr></thead>
    <tbody><tr><td>Milk</td><td>2</td></tr><tr><td>Eggs</td><td>12</td></tr></tbody></table>`;
  const { cells, rowCount, colCount } = extractTable(html);
  assert.equal(rowCount, 3);
  assert.equal(colCount, 2);
  const at = (r, c) => cells.find((x) => x.row === r && x.col === c);
  assert.equal(at(0, 0).text, 'Item');
  assert.equal(at(0, 0).header, true);
  assert.equal(at(1, 0).text, 'Milk');
  assert.equal(at(2, 1).text, '12');
  assert.equal(at(2, 1).header, false);
});

test('colspan and rowspan become merges and correct positions', () => {
  const html = `<table>
    <tr><td colspan="2">Top</td><td>C</td></tr>
    <tr><td rowspan="2">L</td><td>b</td><td>c</td></tr>
    <tr><td>b2</td><td>c2</td></tr>
  </table>`;
  const { cells, merges, colCount } = extractTable(html);
  assert.equal(colCount, 3);
  const at = (r, c) => cells.find((x) => x.row === r && x.col === c);
  assert.equal(at(0, 0).text, 'Top');
  assert.equal(at(0, 2).text, 'C');
  assert.equal(at(1, 0).text, 'L');
  assert.equal(at(1, 1).text, 'b', 'cell sits right of the rowspan');
  assert.equal(at(2, 0), undefined, 'covered by rowspan');
  assert.equal(at(2, 1).text, 'b2', 'row 3 col B skips the rowspan column');

  assert.ok(merges.some((m) => m.top === 0 && m.left === 0 && m.right === 1 && m.bottom === 0), 'colspan merge');
  assert.ok(merges.some((m) => m.top === 1 && m.left === 0 && m.bottom === 2 && m.right === 0), 'rowspan merge');
});

test('htmlToWorkbook detects types and writes merges', () => {
  const html = `<table>
    <thead><tr><th colspan="2">Sales</th></tr><tr><th>Item</th><th>Amount</th></tr></thead>
    <tbody>
      <tr><td>Milk</td><td>₹1,250.50</td></tr>
      <tr><td>Tax</td><td>18%</td></tr>
      <tr><td>Date</td><td>26/12/2026</td></tr>
    </tbody></table>`;
  const wb = htmlToWorkbook(html);
  const files = readStoredZip(wb.toUint8Array());
  const sheet = files.get('xl/worksheets/sheet1.xml');

  assert.match(sheet, /<mergeCells count="1"><mergeCell ref="A1:B1"\/><\/mergeCells>/);
  // Header "Sales" is text; ₹ amount is a number with a currency format.
  assert.match(sheet, /<c r="B3"[^>]*><v>1250.5<\/v>/);
  assert.match(sheet, /<c r="B4"[^>]*><v>0.18<\/v>/);
  assert.match(files.get('xl/styles.xml'), /&quot;₹&quot;/);
});

test('data-xl-* overrides', () => {
  const html = `<table><tr>
    <td data-xl-type="text">00123</td>
    <td data-xl-value="42" data-xl-type="number">forty-two</td>
    <td data-xl-skip>ignored</td>
    <td data-xl-format="0.00">7</td>
  </tr><tr data-xl-skip><td>whole row gone</td></tr></table>`;
  const ws = tableToSheet(new Workbook(), html);
  assert.equal(ws.getValue('A1'), '00123');
  assert.equal(ws.getValue('B1'), 42);
  assert.equal(ws.getValue('C1'), 7, 'skipped cell left a gap, so "7" lands in C1');
  assert.equal(ws.rowCount, 1, 'second row skipped');
});

test('multiple tables become multiple sheets with caption names', () => {
  const html = `
    <table><caption>First: Q1</caption><tr><td>a</td></tr></table>
    <table data-xl-sheet="Summary"><tr><td>b</td></tr></table>
    <table><tr><td>c</td></tr></table>`;
  const wb = htmlToWorkbook(html);
  assert.deepEqual(wb.sheets.map((s) => s.name), ['First  Q1', 'Summary', 'Sheet3']);
});

test('CSV parsing with quotes, newlines and auto delimiter', () => {
  const csv = 'name,note,amount\r\n"Smith, J.","line1\nline2",1000\r\nDoe,plain,"2,000"';
  const rows = parseDelimited(csv);
  assert.equal(rows.length, 3);
  assert.deepEqual(rows[1], ['Smith, J.', 'line1\nline2', '1000']);
  assert.deepEqual(rows[2], ['Doe', 'plain', '2,000']);

  const tsv = parseDelimited('a\tb\tc\n1\t2\t3');
  assert.deepEqual(tsv[1], ['1', '2', '3']);

  const bom = parseDelimited('\uFEFFx,y\n1,2');
  assert.deepEqual(bom[0], ['x', 'y']);
});

test('array of objects → sheet with header from keys', () => {
  const wb = dataToWorkbook([
    { item: 'Milk', qty: 2, price: 52.5 },
    { item: 'Eggs', qty: 12 }, // missing price
  ], { detectTypes: false });
  const ws = wb.getSheet(0);
  assert.deepEqual([ws.getValue('A1'), ws.getValue('B1'), ws.getValue('C1')], ['item', 'qty', 'price']);
  assert.equal(ws.getValue('A2'), 'Milk');
  assert.equal(ws.getValue('C2'), 52.5);
  assert.equal(ws.getValue('C3'), null, 'missing field left empty');
});

test('array of objects with explicit columns and formats', () => {
  const wb = dataToWorkbook(
    [{ name: 'A', share: 0.25 }],
    { columns: [{ key: 'name', header: 'Name' }, { key: 'share', header: 'Share', numFmt: 'percent' }] },
  );
  const files = readStoredZip(wb.toUint8Array());
  assert.match(files.get('xl/worksheets/sheet1.xml'), /<c r="B1" t="s"><v>\d+<\/v>/); // header
  assert.match(files.get('xl/worksheets/sheet1.xml'), /<c r="B2" s="\d+"><v>0.25<\/v>/);
});

test('csvToWorkbook end to end', () => {
  const wb = csvToWorkbook('item,price\nMilk,₹52.50\nEggs,₹75');
  const ws = wb.getSheet(0);
  assert.equal(ws.getValue('B2'), 52.5);
  assert.equal(ws.getValue('A3'), 'Eggs');
});

test('merge API validates overlap and clears covered cells', () => {
  const ws = new Workbook().addSheet('S');
  ws.setValue('A1', 'keep'); ws.setValue('B1', 'gone');
  ws.merge('A1:B2');
  assert.equal(ws.getValue('A1'), 'keep');
  assert.equal(ws.getValue('B1'), null);
  assert.deepEqual(ws._mergeRefs, ['A1:B2']);
  assert.throws(() => ws.merge('B2:C3'), /overlaps/);
  assert.throws(() => ws.merge('A1:A1'), /more than one/);
});
