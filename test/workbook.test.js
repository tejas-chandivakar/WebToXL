import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, CellError } from '../src/index.js';
import { readStoredZip } from './helpers.js';

test('sheet names follow Excel rules', () => {
  const wb = new Workbook();
  assert.equal(wb.addSheet().name, 'Sheet1');
  assert.equal(wb.addSheet().name, 'Sheet2');
  wb.addSheet('Sales');
  assert.throws(() => wb.addSheet('sales'), /already exists/);
  assert.throws(() => wb.addSheet('a'.repeat(32)), /31/);
  assert.throws(() => wb.addSheet('Q1/Q2'), RangeError);
  assert.throws(() => wb.addSheet("'quoted"), RangeError);
  assert.throws(() => wb.addSheet('History'), RangeError);
  assert.throws(() => wb.addSheet('  '), TypeError);
  assert.equal(wb.getSheet('SALES').name, 'Sales');
  assert.equal(wb.getSheet(0).name, 'Sheet1');
  assert.ok(wb.removeSheet('Sheet2'));
  assert.equal(wb.sheets.length, 2);
  assert.throws(() => wb.getSheet(0).rename('Sales'), /already exists/);
  wb.getSheet(0).rename('sheet1'); // same sheet, new case: allowed
  assert.equal(wb.getSheet(0).name, 'sheet1');
});

test('cell values are normalized', () => {
  const ws = new Workbook().addSheet();
  ws.setValue('A1', 'text');
  ws.setValue(1, 2, 42);
  ws.setValue('C1', true);
  ws.setValue('D1', new Date(2026, 0, 15));
  ws.setValue('E1', NaN);
  ws.setValue('F1', -0);
  ws.setValue('G1', 12345678901234567890n);
  ws.setValue('H1', new CellError('#N/A'));
  ws.setValue('I1', null);

  assert.equal(ws.getValue('A1'), 'text');
  assert.equal(ws.getValue('B1'), 42);
  assert.equal(ws.getValue('C1'), true);
  assert.ok(ws.getValue('D1') instanceof Date);
  assert.equal(ws.cell('E1').type, 'error');
  assert.ok(Object.is(ws.getValue('F1'), 0));
  assert.equal(ws.getValue('G1'), '12345678901234567890');
  assert.equal(String(ws.getValue('H1')), '#N/A');
  assert.equal(ws.getValue('I1'), null);
  assert.equal(ws.getValue('Z99'), null);
  assert.throws(() => ws.setValue('A2', { a: 1 }), TypeError);
  assert.throws(() => ws.setValue('A2', 'x'.repeat(32768)), RangeError);
  assert.throws(() => new CellError('#WRONG'), RangeError);
});

test('addRow appends below the last row, blank rows included', () => {
  const ws = new Workbook().addSheet();
  assert.equal(ws.addRow(['Name', 'Qty']), 1);
  assert.equal(ws.addRow([]), 2);
  assert.equal(ws.addRow(['Milk', 2]), 3);
  ws.addRows([['Eggs', 12], ['Rice', 5]], { startColumn: 2 });
  assert.equal(ws.rowCount, 5);
  assert.equal(ws.getValue('C5'), 5);
  assert.deepEqual(ws.dimensions, { top: 1, left: 1, bottom: 5, right: 3 });
});

test('writes a complete, valid package', () => {
  const wb = new Workbook({ properties: { title: 'Report & Co', creator: 'WebToXL test', company: 'Acme' } });
  const ws = wb.addSheet('Data');
  ws.addRow(['Item', 'Price', 'In stock', 'Added']);
  ws.addRow(['Milk', 52.5, true, new Date(2026, 11, 26)]);
  ws.addRow(['Milk', 1e21, false, new Date(2026, 11, 26, 18, 30)]);
  ws.setValue('A10', 'ગુજરાતી <ok> & 😀');
  wb.addSheet('Empty');

  const files = readStoredZip(wb.toUint8Array());
  const names = [...files.keys()];
  assert.equal(names[0], '[Content_Types].xml', 'content types must be the first entry');
  for (const part of ['_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/styles.xml',
    'xl/sharedStrings.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'docProps/core.xml', 'docProps/app.xml']) {
    assert.ok(files.has(part), `missing ${part}`);
  }

  const sheet1 = files.get('xl/worksheets/sheet1.xml');
  assert.match(sheet1, /<dimension ref="A1:D10"\/>/);
  assert.match(sheet1, /<c r="A1" t="s"><v>0<\/v><\/c>/);
  assert.match(sheet1, /<c r="B2"><v>52.5<\/v><\/c>/);
  assert.match(sheet1, /<c r="C2" t="b"><v>1<\/v><\/c>/);
  assert.match(sheet1, /<c r="D2" s="1"><v>46382<\/v><\/c>/);
  assert.match(sheet1, /<c r="D3" s="2"><v>46382.7708333/);
  assert.match(sheet1, /<c r="B3"><v>1e\+21<\/v><\/c>/);
  assert.match(sheet1, /tabSelected="1"/);
  assert.match(sheet1, /<sheetFormatPr defaultRowHeight="15"\/><cols><col min="4" max="4" width="15.71" customWidth="1"\/><\/cols><sheetData>/,
    'date column is widened (datetime width wins over date width)');

  const sst = files.get('xl/sharedStrings.xml');
  assert.match(sst, /count="7" uniqueCount="6"/, '"Milk" is stored once');
  assert.ok(sst.includes('ગુજરાતી &lt;ok&gt; &amp; 😀'));

  assert.match(files.get('xl/worksheets/sheet2.xml'), /<dimension ref="A1"\/><sheetViews><sheetView workbookViewId="0"\/>/);
  assert.match(files.get('xl/workbook.xml'), /<sheet name="Data" sheetId="1" r:id="rId1"\/><sheet name="Empty" sheetId="2" r:id="rId2"\/>/);
  assert.match(files.get('xl/_rels/workbook.xml.rels'), /Id="rId3"[^>]*styles/);
  assert.match(files.get('docProps/core.xml'), /<dc:title>Report &amp; Co<\/dc:title>/);
  assert.match(files.get('docProps/app.xml'), /<Company>Acme<\/Company>/);
});

test('empty workbook is rejected with a clear message', () => {
  assert.throws(() => new Workbook().toUint8Array(), /at least one sheet/);
});

test('dates outside Excel range are kept as text', () => {
  const wb = new Workbook();
  wb.addSheet().setValue('A1', new Date(Date.UTC(1850, 0, 1)));
  const files = readStoredZip(wb.toUint8Array());
  assert.match(files.get('xl/worksheets/sheet1.xml'), /<c r="A1" t="s">/);
  assert.match(files.get('xl/sharedStrings.xml'), /1850-01-01T/);
});

test('toBlob uses the Excel MIME type', () => {
  const wb = new Workbook();
  wb.addSheet().setValue('A1', 1);
  const blob = wb.toBlob();
  assert.equal(blob.type, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  assert.ok(blob.size > 0);
});
