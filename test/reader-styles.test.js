import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, XlsxReader, dateToSerial, serialToDate } from '../src/index.js';

// ----- serialToDate -----

test('serialToDate round-trips dateToSerial (1900 system)', () => {
  const dates = [
    new Date(1900, 0, 1), // serial 1
    new Date(2000, 0, 1), // Y2K
    new Date(2026, 11, 27), // today
    new Date(2000, 5, 15, 14, 30, 0), // with time
  ];
  for (const d of dates) {
    const serial = dateToSerial(d);
    assert.notEqual(serial, null, `dateToSerial returned null for ${d}`);
    const back = serialToDate(serial);
    assert.deepStrictEqual(back, d, `round-trip failed for ${d} (serial ${serial})`);
  }
});

test('serialToDate round-trips dateToSerial (1904 system)', () => {
  const d = new Date(2026, 0, 1);
  const serial = dateToSerial(d, { date1904: true });
  assert.notEqual(serial, null);
  const back = serialToDate(serial, { date1904: true });
  assert.deepStrictEqual(back, d);
});

test('serialToDate handles serial 60 (Excel leap-year bug)', () => {
  // Serial 60 in 1900 system = the non-existent 1900-02-29.
  // JS Date normalizes it to 1900-03-01.
  const d = serialToDate(60);
  assert.ok(d instanceof Date);
  assert.equal(d.getFullYear(), 1900);
  assert.equal(d.getMonth(), 1); // Feb (0-indexed)
  assert.equal(d.getDate(), 28); // rolls to Feb 28 or Mar 1 — depends on how serial is interpreted
});

test('serialToDate returns null for bad values', () => {
  assert.equal(serialToDate(NaN), null);
  assert.equal(serialToDate(-1), null);
  assert.equal(serialToDate(Infinity), null);
  assert.equal(serialToDate('hello'), null);
});

// ----- styles / numFmt / kind -----

test('readSheet exposes numFmt and kind on cells', () => {
  const wb = new Workbook();
  const ws = wb.addSheet('Data');
  ws.cell(1, 1).value = 'Name';
  ws.cell(1, 2).value = 'Amount';
  ws.cell(1, 3).value = 'Date';
  ws.cell(1, 4).value = 'Pct';
  ws.cell(2, 1).value = 'Alice';
  ws.cell(2, 2).value = 1500;
  ws.cell(2, 2).numFmt = '$#,##0.00';
  ws.cell(2, 3).value = new Date(2026, 0, 15);
  ws.cell(2, 4).value = 0.42;
  ws.cell(2, 4).numFmt = '0%';

  const bytes = wb.toUint8Array();
  const reader = XlsxReader.from(bytes);
  const sheet = reader.readSheet(0);

  // Find cells in row 2
  const row2 = sheet.rows.find(r => r.row === 2);
  assert.ok(row2, 'row 2 should exist');

  const cellMap = {};
  for (const c of row2.cells) cellMap[c.ref.replace(/\d+/, '')] = c;

  // Name cell: text kind
  assert.equal(cellMap.A.kind, 'text');
  assert.equal(cellMap.A.value, 'Alice');

  // Amount cell: currency kind
  assert.equal(cellMap.B.kind, 'currency');
  assert.match(cellMap.B.numFmt, /\$/);

  // Date cell: date kind, value is Date object
  assert.equal(cellMap.C.kind, 'date');
  assert.ok(cellMap.C.value instanceof Date, `expected Date, got ${typeof cellMap.C.value}`);
  assert.equal(cellMap.C.value.getFullYear(), 2026);
  assert.equal(cellMap.C.value.getMonth(), 0);
  assert.equal(cellMap.C.value.getDate(), 15);

  // Percent cell: percent kind
  assert.equal(cellMap.D.kind, 'percent');
});

test('readSheet with dates: false keeps serials as numbers', () => {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  ws.cell(1, 1).value = new Date(2026, 0, 1);

  const bytes = wb.toUint8Array();
  const reader = XlsxReader.from(bytes);
  const sheet = reader.readSheet(0, { dates: false });
  const cell = sheet.rows[0]?.cells[0];
  assert.equal(typeof cell.value, 'number', 'date should stay as serial number');
  assert.equal(cell.kind, 'date', 'kind should still say date');
});

test('boolean cells get kind "boolean"', () => {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  ws.cell(1, 1).value = true;
  ws.cell(1, 2).value = false;

  const bytes = wb.toUint8Array();
  const reader = XlsxReader.from(bytes);
  const sheet = reader.readSheet(0);
  for (const c of sheet.rows[0].cells) {
    assert.equal(c.kind, 'boolean');
  }
});

// ----- readStyles helpers -----

import { classifyFormat, isDateFormatCode, stripFormatCode } from '../src/xlsx/readStyles.js';

test('stripFormatCode removes quotes and brackets but keeps elapsed time', () => {
  assert.equal(stripFormatCode('"$"#,##0.00'), '#,##0.00');
  assert.equal(stripFormatCode('[Red]0.00'), '0.00');
  assert.equal(stripFormatCode('[h]:mm:ss'), 'h:mm:ss');
  assert.equal(stripFormatCode('[$-409]d-mmm-yy'), 'd-mmm-yy');
  assert.equal(stripFormatCode('\\$#,##0'), '#,##0');
});

test('isDateFormatCode recognises date formats', () => {
  assert.ok(isDateFormatCode('yyyy-mm-dd'));
  assert.ok(isDateFormatCode('d-mmm-yy'));
  assert.ok(isDateFormatCode('h:mm:ss'));
  assert.ok(isDateFormatCode('[h]:mm:ss')); // elapsed time
  assert.ok(!isDateFormatCode('#,##0.00'));
  assert.ok(!isDateFormatCode('0%'));
  assert.ok(!isDateFormatCode('General'));
  assert.ok(!isDateFormatCode('[Red]0.00'));
});

test('classifyFormat identifies currency with $ and ₹', () => {
  assert.equal(classifyFormat('$#,##0.00', 164), 'currency');
  assert.equal(classifyFormat('₹#,##0.00', 165), 'currency');
  assert.equal(classifyFormat('[$€-407]#,##0.00', 166), 'currency');
});
