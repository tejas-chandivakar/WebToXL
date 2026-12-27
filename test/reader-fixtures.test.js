import { describe, test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { XlsxReader, Workbook } from '../src/index.js';

function fixture(name) {
  return readFileSync(new URL(`./fixtures/${name}`, import.meta.url));
}

describe('Reader – fixture files', () => {
  test('dates-and-percents: kind classification', () => {
    const r = XlsxReader.from(fixture('dates-and-percents.xlsx'));
    const sheet = r.readSheet(0);
    // Row 2 (index 1) has date, percent, currency
    const row2 = sheet.rows.find(r => r.row === 2);
    assert.ok(row2, 'row 2 should exist');
    const kinds = row2.cells.map(c => c.kind);
    assert.equal(kinds[0], 'date');
    assert.equal(kinds[1], 'percent');
    assert.equal(kinds[2], 'currency');
  });

  test('dates-and-percents: date conversion', () => {
    const r = XlsxReader.from(fixture('dates-and-percents.xlsx'));
    const sheet = r.readSheet(0, { dates: true });
    const row2 = sheet.rows.find(r => r.row === 2);
    const dateCell = row2.cells[0];
    assert.ok(dateCell.value instanceof Date, 'should be a Date');
    assert.equal(dateCell.value.getFullYear(), 2024);
    assert.equal(dateCell.value.getMonth(), 11); // 0-based: December = 11
    assert.equal(dateCell.value.getDate(), 25, `expected 25th, got ${dateCell.value.getDate()}`);
  });

  test('sparse-rows: correct row positions', () => {
    const r = XlsxReader.from(fixture('sparse-rows.xlsx'));
    const sheet = r.readSheet(0);
    const rowNums = sheet.rows.map(r => r.row);
    assert.deepEqual(rowNums, [1, 5, 100]);
    assert.equal(sheet.maxRow, 100);
    assert.equal(sheet.maxCol, 3); // col C
  });

  test('title-above-header: detectHeaderRow finds row 3', () => {
    const r = XlsxReader.from(fixture('title-above-header.xlsx'));
    const headerRow = r.detectHeaderRow(0);
    assert.equal(headerRow, 3, 'header should be row 3 (Product/Qty/Price)');
  });

  test('title-above-header: toObjects with auto header', () => {
    const r = XlsxReader.from(fixture('title-above-header.xlsx'));
    const objs = r.toObjects(0, { headerRow: 'auto' });
    assert.equal(objs.length, 2);
    assert.equal(objs[0].Product, 'Widget');
    assert.equal(objs[0].Qty, 10);
    assert.equal(objs[1].Product, 'Gadget');
    assert.equal(objs[1].Price, 49.99);
  });

  test('duplicate-empty-headers: renamed columns', () => {
    const r = XlsxReader.from(fixture('duplicate-empty-headers.xlsx'));
    const objs = r.toObjects(0);
    assert.equal(objs.length, 1);
    const keys = Object.keys(objs[0]);
    assert.ok(keys.includes('Name'), 'should have Name');
    assert.ok(keys.includes('Name_2'), 'duplicate should become Name_2');
    assert.ok(keys.some(k => k.startsWith('Column_')), 'empty header gets Column_X');
    assert.equal(objs[0].Score, 95);
  });

  test('mixed-types: round-trip value types', () => {
    const r = XlsxReader.from(fixture('mixed-types.xlsx'));
    const sheet = r.readSheet(0, { dates: false });
    const row1 = sheet.rows.find(r => r.row === 1);
    assert.equal(row1.cells[0].value, 'String');
    assert.equal(row1.cells[1].value, 42);
    assert.equal(row1.cells[2].value, true);
    assert.equal(row1.cells[3].value, false);
    const row2 = sheet.rows.find(r => r.row === 2);
    assert.equal(row2.cells[1].value, 0);
    assert.equal(row2.cells[2].value, -1.5);
  });
});

describe('Reader – header row detection', () => {
  function sheetOf(rows) {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    rows.forEach((cells, i) => cells.forEach((v, j) => {
      if (v !== undefined) ws.cell(i + 1, j + 1).value = v;
    }));
    return XlsxReader.from(wb.toUint8Array());
  }

  test('title directly above header (no gap) is skipped', () => {
    const r = sheetOf([
      ['Sales Report 2026'],
      ['Region', 'Product', 'Qty', 'Price'],
      ['North', 'Tea', 5, 10.5],
      ['South', 'Milk', 3, 2],
    ]);
    assert.equal(r.detectHeaderRow(0), 2);
    const objs = r.toObjects(0, { headerRow: 'auto' });
    assert.equal(objs.length, 2);
    assert.deepEqual(objs[0], { Region: 'North', Product: 'Tea', Qty: 5, Price: 10.5 });
  });

  test('title and subtitle directly above header are skipped', () => {
    const r = sheetOf([
      ['ACME Ltd'],
      ['Period:', 'Jan 2026'],
      ['Date', 'Region', 'Product', 'Qty', 'Amount'],
      [45658, 'East', 'Sugar', 2, 90],
    ]);
    assert.equal(r.detectHeaderRow(0), 3);
  });

  test('header with a blank column name is still found', () => {
    const r = sheetOf([
      ['Name', undefined, 'City', 'Score'],
      ['Asha', 'x', 'Surat', 90],
      ['Ravi', 'y', 'Rajkot', 85],
    ]);
    assert.equal(r.detectHeaderRow(0), 1);
  });

  test('single-column sheet uses its first row', () => {
    const r = sheetOf([['Name'], ['Asha'], ['Ravi']]);
    assert.equal(r.detectHeaderRow(0), 1);
  });

  test('range limits the columns used to judge the header', () => {
    const r = sheetOf([
      ['Note', 'Q', 'R'],
      [undefined, 'Item', 'Qty'],
      [undefined, 'Pen', 4],
    ]);
    const objs = r.toObjects(0, { headerRow: 'auto', range: 'B2:C10' });
    assert.deepEqual(objs, [{ Item: 'Pen', Qty: 4 }]);
  });
});
