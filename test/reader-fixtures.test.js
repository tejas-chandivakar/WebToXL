import { describe, test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { XlsxReader } from '../src/index.js';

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
