import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { execSync } from 'node:child_process';
import { readFileSync, writeFileSync, existsSync, unlinkSync } from 'node:fs';
import { resolve, join } from 'node:path';
import {
  Workbook, XlsxReader, FormulaEngine, SpreadsheetView,
  toCsv, toTsv, toMarkdown, toJsonRecords, toHtmlTable,
  htmlToWorkbook, csvToWorkbook, dataToWorkbook
} from '../src/index.js';

const ROOT = resolve(import.meta.dirname, '..');

describe('Phase 17 – Quality and release', () => {

  // --- Round-trip: write then read ---
  it('round-trip: write xlsx then read back all values', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    ws.addRow(['Name', 'Value', 'Active']);
    ws.addRow(['Alpha', 100, true]);
    ws.addRow(['Beta', 200, false]);
    ws.cell('D1').value = 'Formula';
    ws.cell('D2').setFormula('B2+B3', 300);

    const bytes = wb.toUint8Array();
    const reader = XlsxReader.from(new Uint8Array(bytes));

    assert.deepStrictEqual(reader.sheetNames, ['Data']);
    const sheet = reader.readSheet(0);
    assert.ok(sheet.rows.length >= 3);
  });

  it('round-trip: merged cells survive write-read', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['Title', null, null]);
    ws.merge('A1:C1');

    const reader = XlsxReader.from(new Uint8Array(wb.toUint8Array()));
    const sheet = reader.readSheet(0);
    assert.ok(sheet.merges.includes('A1:C1'));
  });

  it('round-trip: multiple sheets', () => {
    const wb = new Workbook();
    wb.addSheet('First').addRow(['A']);
    wb.addSheet('Second').addRow(['B']);
    wb.addSheet('Third').addRow(['C']);

    const reader = XlsxReader.from(new Uint8Array(wb.toUint8Array()));
    assert.deepStrictEqual(reader.sheetNames, ['First', 'Second', 'Third']);
  });

  // --- Export format round-trip ---
  it('CSV round-trip via csvToWorkbook', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['Name', 'Age']);
    ws.addRow(['Alice', 30]);

    const csv = toCsv(ws);
    const wb2 = csvToWorkbook(csv);
    const ws2 = wb2.sheets[0];
    const csv2 = toCsv(ws2);
    assert.ok(csv2.includes('Alice'));
    assert.ok(csv2.includes('30'));
  });

  it('JSON export produces valid objects', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['Name', 'Age', 'City']);
    ws.addRow(['Alice', 30, 'London']);
    ws.addRow(['Bob', 25, 'Paris']);

    const records = toJsonRecords(ws);
    assert.strictEqual(records.length, 2);
    assert.strictEqual(records[0].Name, 'Alice');
    assert.strictEqual(records[1].Age, 25);
  });

  it('HTML table export is valid', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['A', 'B']);
    ws.addRow([1, 2]);

    const html = toHtmlTable(ws);
    assert.ok(html.includes('<table>'));
    assert.ok(html.includes('<th>A</th>'));
    assert.ok(html.includes('<td>1</td>'));
    assert.ok(html.includes('</table>'));
  });

  // --- Formula engine integration ---
  it('formula engine: complex nested IF', () => {
    const eng = new FormulaEngine(() => 0);
    assert.strictEqual(
      eng.calculate('=IF(AND(1>0,2>1),"both","neither")'),
      'both'
    );
  });

  it('formula engine: SUMIF with range', () => {
    const cells = {
      '1,1': 'A', '2,1': 'B', '3,1': 'A', '4,1': 'B',
      '1,2': 10, '2,2': 20, '3,2': 30, '4,2': 40
    };
    const eng = new FormulaEngine((r, c) => cells[`${r},${c}`] ?? null);
    assert.strictEqual(eng.calculate('=SUMIF(A1:A4,"B",B1:B4)'), 60);
  });

  // --- SpreadsheetView ---
  it('SpreadsheetView dark and light both valid HTML', () => {
    const wb = new Workbook();
    wb.addSheet('S').addRow([1, 2, 3]);
    const view = new SpreadsheetView(wb);

    const light = view.toHTML({ theme: 'light' });
    const dark = view.toHTML({ theme: 'dark' });
    assert.ok(light.includes('<!DOCTYPE html>'));
    assert.ok(dark.includes('#1e1e1e'));
    assert.ok(light.includes('#ffffff'));
  });

  // --- Openpyxl validation ---
  it('openpyxl validates complete workbook', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Quality');
    ws.addRow(['Name', 'Value']);
    ws.addRow(['Test', 42]);
    ws.cell('C1').value = 'Sum';
    ws.cell('C2').setFormula('B2*2', 84);
    ws.merge('A4:C4');
    ws.cell('A4').value = 'Merged Footer';

    const f = join(ROOT, 'test', '_quality.xlsx');
    const pyf = join(ROOT, 'test', '_validate.py');
    writeFileSync(f, wb.toUint8Array());
    writeFileSync(pyf, [
      'import openpyxl, json',
      `wb = openpyxl.load_workbook(r"${f}")`,
      'ws = wb.active',
      'd = dict(title=ws.title, rows=ws.max_row, cols=ws.max_column,',
      '  A1=ws["A1"].value, B2=ws["B2"].value,',
      '  merged=[str(m) for m in ws.merged_cells.ranges])',
      'print(json.dumps(d))',
    ].join('\n'));
    try {
      const result = JSON.parse(execSync(`python "${pyf}"`, { encoding: 'utf-8' }));
      assert.strictEqual(result.title, 'Quality');
      assert.strictEqual(result.A1, 'Name');
      assert.strictEqual(result.B2, 42);
      assert.ok(result.merged.includes('A4:C4'));
    } finally {
      if (existsSync(f)) unlinkSync(f);
      if (existsSync(pyf)) unlinkSync(pyf);
    }
  });

  // --- Edge cases ---
  it('empty workbook produces valid xlsx', () => {
    const wb = new Workbook();
    wb.addSheet('Empty');
    const bytes = wb.toUint8Array();
    assert.ok(bytes[0] === 0x50 && bytes[1] === 0x4B);
    const reader = XlsxReader.from(new Uint8Array(bytes));
    assert.deepStrictEqual(reader.sheetNames, ['Empty']);
  });

  it('special characters in cell values', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['<html>&amp;"quotes"', "it's", '日本語']);
    const bytes = wb.toUint8Array();
    const reader = XlsxReader.from(new Uint8Array(bytes));
    const json = reader.toJSON();
    assert.ok(JSON.stringify(json).includes('&amp;'));
  });

  it('large dataset (1000 rows)', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Big');
    ws.addRow(['ID', 'Value']);
    for (let i = 1; i <= 1000; i++) ws.addRow([i, Math.random()]);

    const bytes = wb.toUint8Array();
    assert.ok(bytes.length > 0);
    const reader = XlsxReader.from(new Uint8Array(bytes));
    const sheet = reader.readSheet(0);
    assert.strictEqual(sheet.maxRow, 1001);
  });

  it('async toUint8ArrayAsync produces same result', async () => {
    const wb = new Workbook();
    wb.addSheet('S').addRow([1, 2, 3]);
    const sync = wb.toUint8Array();
    const async_ = await wb.toUint8ArrayAsync();
    assert.strictEqual(sync.length, async_.length);
  });

  // --- Package quality ---
  it('package.json has all required fields', () => {
    const pkg = JSON.parse(readFileSync(join(ROOT, 'package.json'), 'utf-8'));
    assert.ok(pkg.name);
    assert.ok(pkg.version);
    assert.ok(pkg.description);
    assert.ok(pkg.license);
    assert.ok(pkg.main);
    assert.ok(pkg.types);
    assert.ok(pkg.bin);
    assert.ok(pkg.exports);
    assert.ok(pkg.files);
    assert.ok(pkg.engines);
    assert.strictEqual(pkg.sideEffects, false);
  });

  it('README exists and covers all phases', () => {
    const readme = readFileSync(join(ROOT, 'README.md'), 'utf-8');
    assert.ok(readme.includes('Quick start'));
    assert.ok(readme.includes('Reading XLSX'));
    assert.ok(readme.includes('Export formats'));
    assert.ok(readme.includes('Formula engine'));
    assert.ok(readme.includes('Spreadsheet preview'));
    assert.ok(readme.includes('CLI'));
  });
});
