import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, XlsxReader } from '../src/index.js';

function roundTrip(fn) {
  const wb = new Workbook();
  fn(wb);
  return XlsxReader.from(wb.toUint8Array());
}

test('toObjects maps values by column letter, not position', () => {
  const reader = roundTrip(wb => {
    const ws = wb.addSheet('S');
    ws.cell(1, 1).value = 'Name';
    ws.cell(1, 3).value = 'Score'; // skip column B
    ws.cell(2, 1).value = 'Alice';
    ws.cell(2, 3).value = 95;
  });
  const data = reader.toObjects(0);
  assert.equal(data.length, 1);
  assert.equal(data[0].Name, 'Alice');
  assert.equal(data[0].Score, 95);
});

test('toObjects: empty headers get Column_<Letter> names', () => {
  const reader = roundTrip(wb => {
    const ws = wb.addSheet('S');
    ws.cell(1, 1).value = 'Name';
    ws.cell(1, 2).value = ''; // empty header
    ws.cell(2, 1).value = 'Bob';
    ws.cell(2, 2).value = 10;
  });
  const data = reader.toObjects(0);
  assert.equal(data[0].Name, 'Bob');
  assert.equal(data[0].Column_B, 10);
});

test('toObjects: duplicate headers get _2, _3 suffixes', () => {
  const reader = roundTrip(wb => {
    const ws = wb.addSheet('S');
    ws.cell(1, 1).value = 'Score';
    ws.cell(1, 2).value = 'Score';
    ws.cell(1, 3).value = 'Score';
    ws.cell(2, 1).value = 10;
    ws.cell(2, 2).value = 20;
    ws.cell(2, 3).value = 30;
  });
  const data = reader.toObjects(0);
  assert.equal(data[0].Score, 10);
  assert.equal(data[0].Score_2, 20);
  assert.equal(data[0].Score_3, 30);
});

test('toObjects: headerRow option (number)', () => {
  const reader = roundTrip(wb => {
    const ws = wb.addSheet('S');
    ws.cell(1, 1).value = 'Title row (not header)';
    ws.cell(2, 1).value = 'Name';
    ws.cell(2, 2).value = 'Age';
    ws.cell(3, 1).value = 'Alice';
    ws.cell(3, 2).value = 30;
    ws.cell(4, 1).value = 'Bob';
    ws.cell(4, 2).value = 25;
  });
  const data = reader.toObjects(0, { headerRow: 2 });
  assert.equal(data.length, 2);
  assert.equal(data[0].Name, 'Alice');
  assert.equal(data[0].Age, 30);
  assert.equal(data[1].Name, 'Bob');
  assert.equal(data[1].Age, 25);
});

test('toObjects: headerRow auto detects the header', () => {
  const reader = roundTrip(wb => {
    const ws = wb.addSheet('S');
    ws.cell(1, 1).value = 'Company Report';
    // Row 2 is empty (gap above header)
    ws.cell(3, 1).value = 'Name';
    ws.cell(3, 2).value = 'Age';
    ws.cell(3, 3).value = 'City';
    ws.cell(4, 1).value = 'Alice';
    ws.cell(4, 2).value = 30;
    ws.cell(4, 3).value = 'Mumbai';
  });
  const hdr = reader.detectHeaderRow(0);
  // Row 1 has only 1 cell (title), row 2 is empty, row 3 has all text — should pick 3.
  assert.equal(hdr, 3);
  const data = reader.toObjects(0, { headerRow: 'auto' });
  assert.equal(data[0].Name, 'Alice');
  assert.equal(data[0].City, 'Mumbai');
});

test('toObjects: range option', () => {
  const reader = roundTrip(wb => {
    const ws = wb.addSheet('S');
    ws.cell(1, 1).value = 'Junk';
    ws.cell(2, 2).value = 'Name';
    ws.cell(2, 3).value = 'Score';
    ws.cell(3, 2).value = 'Alice';
    ws.cell(3, 3).value = 95;
    ws.cell(4, 2).value = 'Bob';
    ws.cell(4, 3).value = 88;
  });
  const data = reader.toObjects(0, { headerRow: 2, range: 'B2:C4' });
  assert.equal(data.length, 2);
  assert.equal(data[0].Name, 'Alice');
  assert.equal(data[1].Score, 88);
});

test('toObjects: skipEmptyRows and defval', () => {
  const reader = roundTrip(wb => {
    const ws = wb.addSheet('S');
    ws.cell(1, 1).value = 'A';
    ws.cell(1, 2).value = 'B';
    ws.cell(2, 1).value = 'x';
    // Row 3 intentionally blank
    ws.cell(4, 2).value = 'y';
  });
  // With skipEmptyRows (default) — row 3 should be skipped.
  let data = reader.toObjects(0);
  assert.equal(data.length, 2); // rows 2 and 4

  // Without skipEmptyRows — row 3 included.
  data = reader.toObjects(0, { skipEmptyRows: false });
  assert.ok(data.length >= 2);

  // defval fills missing cells
  data = reader.toObjects(0, { defval: 'N/A' });
  assert.equal(data[0].B, 'N/A'); // row 2 has no B
});

test('toObjects backward-compatible: no options = headerRow 1', () => {
  const reader = roundTrip(wb => {
    const ws = wb.addSheet('S');
    ws.cell(1, 1).value = 'Name';
    ws.cell(1, 2).value = 'Value';
    ws.cell(2, 1).value = 'x';
    ws.cell(2, 2).value = 1;
  });
  const data = reader.toObjects(0);
  assert.equal(data.length, 1);
  assert.equal(data[0].Name, 'x');
  assert.equal(data[0].Value, 1);
});
