// Phase 6 — sheet features (freeze, filters, hidden, tabColor, tables, validation, outline).

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/index.js';
import { readStoredZip } from './helpers.js';

function build(fn) {
  const wb = new Workbook();
  const ws = wb.addSheet('S1');
  fn(ws, wb);
  return readStoredZip(wb.toUint8Array());
}

test('freeze top row produces <pane ySplit=1>', () => {
  const files = build((ws) => {
    ws.addRow(['h1', 'h2']);
    ws.addRow([1, 2]);
    ws.freeze({ row: 1 });
  });
  const xml = files.get('xl/worksheets/sheet1.xml');
  assert.match(xml, /<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"\/>/);
});

test('freeze row + column emits both splits', () => {
  const files = build((ws) => {
    ws.cell('A1').value = 'x'; ws.freeze({ row: 1, col: 1 });
  });
  const xml = files.get('xl/worksheets/sheet1.xml');
  assert.match(xml, /xSplit="1" ySplit="1"/);
  assert.match(xml, /activePane="bottomRight"/);
});

test('auto-filter over used range', () => {
  const files = build((ws) => {
    ws.addRow(['A', 'B', 'C']);
    ws.addRow([1, 2, 3]);
    ws.addRow([4, 5, 6]);
    ws.autoFilter();
  });
  assert.match(files.get('xl/worksheets/sheet1.xml'), /<autoFilter ref="A1:C3"\/>/);
});

test('auto-filter over explicit range', () => {
  const files = build((ws) => {
    ws.cell('A1').value = 1;
    ws.autoFilter('A1:D10');
  });
  assert.match(files.get('xl/worksheets/sheet1.xml'), /<autoFilter ref="A1:D10"\/>/);
});

test('view flags: no gridlines, zoom', () => {
  const files = build((ws) => {
    ws.cell('A1').value = 1;
    ws.view({ showGridLines: false, zoomScale: 150 });
  });
  assert.match(files.get('xl/worksheets/sheet1.xml'), /showGridLines="0"/);
  assert.match(files.get('xl/worksheets/sheet1.xml'), /zoomScale="150"/);
});

test('tab color', () => {
  const files = build((ws) => {
    ws.cell('A1').value = 1;
    ws.tabColor('#FF0000');
  });
  assert.match(files.get('xl/worksheets/sheet1.xml'), /<sheetPr><tabColor rgb="FFFF0000"\/><\/sheetPr>/);
});

test('hidden sheet marks workbook.xml', () => {
  const wb = new Workbook();
  wb.addSheet('Visible').cell('A1').value = 1;
  wb.addSheet('Hidden').cell('A1').value = 2;
  wb.getSheet('Hidden').hide();
  const files = readStoredZip(wb.toUint8Array());
  assert.match(files.get('xl/workbook.xml'), /<sheet name="Hidden" sheetId="2" state="hidden"/);
});

test('Excel Table emits table1.xml and tableParts rel', () => {
  const files = build((ws) => {
    ws.addRows([['Name', 'Qty'], ['Rice', 3], ['Dal', 5]]);
    ws.addTable('A1:B3', { name: 'Grocery', style: 'TableStyleMedium9' });
  });
  const sheet = files.get('xl/worksheets/sheet1.xml');
  const rels = files.get('xl/worksheets/_rels/sheet1.xml.rels');
  const table = files.get('xl/tables/table1.xml');
  const types = files.get('[Content_Types].xml');
  assert.match(sheet, /<tableParts count="1"><tablePart r:id="rId1"\/><\/tableParts>/);
  assert.match(rels, /Target="\.\.\/tables\/table1\.xml"/);
  assert.match(table, /name="Grocery"/);
  assert.match(table, /<tableColumn id="1" name="Name"\/>/);
  assert.match(table, /name="TableStyleMedium9"/);
  assert.match(types, /spreadsheetml\.table\+xml/);
});

test('list validation', () => {
  const files = build((ws) => {
    ws.addRow(['Status']);
    ws.addValidation('A2:A100', { type: 'list', values: ['Low', 'Medium', 'High'] });
  });
  const xml = files.get('xl/worksheets/sheet1.xml');
  assert.match(xml, /<dataValidation type="list"[^>]*sqref="A2:A100"><formula1>&quot;Low,Medium,High&quot;<\/formula1>/);
});

test('number validation between 0 and 100', () => {
  const files = build((ws) => {
    ws.addValidation('B2:B10', { type: 'decimal', operator: 'between', formula1: 0, formula2: 100, prompt: 'Enter 0-100' });
  });
  const xml = files.get('xl/worksheets/sheet1.xml');
  assert.match(xml, /type="decimal" operator="between"[^>]*sqref="B2:B10"><formula1>0<\/formula1><formula2>100<\/formula2>/);
  assert.match(xml, /prompt="Enter 0-100"/);
});

test('grouped columns set outlineLevel', () => {
  const files = build((ws) => {
    ws.addRow(['a', 'b', 'c', 'd', 'e']);
    ws.groupColumns('B', 'D', { level: 1 });
  });
  const xml = files.get('xl/worksheets/sheet1.xml');
  assert.match(xml, /<col min="2" max="2"[^/]*outlineLevel="1"/);
  assert.match(xml, /<col min="4" max="4"[^/]*outlineLevel="1"/);
});

test('grouped rows set outlineLevel', () => {
  const files = build((ws) => {
    for (let i = 0; i < 5; i++) ws.addRow(['row ' + i]);
    ws.groupRows(2, 4, { level: 1 });
  });
  const xml = files.get('xl/worksheets/sheet1.xml');
  assert.match(xml, /<row r="2"[^>]*outlineLevel="1"/);
  assert.match(xml, /<row r="3"[^>]*outlineLevel="1"/);
  assert.match(xml, /<row r="4"[^>]*outlineLevel="1"/);
});
