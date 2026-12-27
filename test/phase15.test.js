import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, SpreadsheetView } from '../src/index.js';

function makeWb() {
  const wb = new Workbook();
  const ws = wb.addSheet('Data');
  ws.addRow(['Name', 'Age', 'City']);
  ws.addRow(['Alice', 30, 'London']);
  ws.addRow(['Bob', 25, 'Paris']);
  wb.addSheet('Summary');
  return wb;
}

describe('Phase 15 – Spreadsheet UI', () => {

  it('creates SpreadsheetView from Workbook', () => {
    const view = new SpreadsheetView(makeWb());
    assert.ok(view);
    assert.deepStrictEqual(view.sheetNames, ['Data', 'Summary']);
  });

  it('activeSheet defaults to 0', () => {
    const view = new SpreadsheetView(makeWb());
    assert.strictEqual(view.activeSheet, 0);
  });

  it('can switch active sheet', () => {
    const view = new SpreadsheetView(makeWb());
    view.activeSheet = 1;
    assert.strictEqual(view.activeSheet, 1);
  });

  it('ignores out-of-range sheet index', () => {
    const view = new SpreadsheetView(makeWb());
    view.activeSheet = 99;
    assert.strictEqual(view.activeSheet, 0);
  });

  // --- HTML output ---
  it('generates valid HTML document', () => {
    const html = new SpreadsheetView(makeWb()).toHTML();
    assert.ok(html.startsWith('<!DOCTYPE html>'));
    assert.ok(html.includes('<table>'));
    assert.ok(html.includes('</html>'));
  });

  it('contains cell data in HTML', () => {
    const html = new SpreadsheetView(makeWb()).toHTML();
    assert.ok(html.includes('Alice'));
    assert.ok(html.includes('30'));
    assert.ok(html.includes('London'));
  });

  it('renders column headers', () => {
    const html = new SpreadsheetView(makeWb()).toHTML();
    assert.ok(html.includes('>A<'));
    assert.ok(html.includes('>B<'));
    assert.ok(html.includes('>C<'));
  });

  it('renders row numbers', () => {
    const html = new SpreadsheetView(makeWb()).toHTML();
    assert.ok(html.includes('>1<'));
    assert.ok(html.includes('>2<'));
  });

  it('renders sheet tabs', () => {
    const html = new SpreadsheetView(makeWb()).toHTML();
    assert.ok(html.includes('Data'));
    assert.ok(html.includes('Summary'));
    assert.ok(html.includes('active'));
  });

  it('numbers get right-aligned class', () => {
    const html = new SpreadsheetView(makeWb()).toHTML();
    assert.ok(html.includes('class="num"'));
  });

  it('supports dark theme', () => {
    const html = new SpreadsheetView(makeWb()).toHTML({ theme: 'dark' });
    assert.ok(html.includes('#1e1e1e'));
  });

  it('supports maxRows and maxCols', () => {
    const html = new SpreadsheetView(makeWb()).toHTML({ maxRows: 2, maxCols: 2 });
    assert.ok(html.includes('Alice'));
    assert.ok(!html.includes('London'));
  });

  it('escapes HTML in cell values', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['<script>alert(1)</script>']);
    const html = new SpreadsheetView(wb).toHTML();
    assert.ok(html.includes('&lt;script&gt;'));
    assert.ok(!html.includes('<script>alert'));
  });

  // --- Merge cells ---
  it('handles merged cells with rowspan/colspan', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['Title', null, null]);
    ws.addRow([1, 2, 3]);
    ws.merge('A1:C1');
    const html = new SpreadsheetView(wb).toHTML();
    assert.ok(html.includes('rowspan="1"'));
    assert.ok(html.includes('colspan="3"'));
  });

  // --- Formula bar ---
  it('includes formula bar', () => {
    const html = new SpreadsheetView(makeWb()).toHTML();
    assert.ok(html.includes('formula-bar'));
    assert.ok(html.includes('cell-ref'));
  });

  // --- JSON output ---
  it('toJSON returns sheet data', () => {
    const json = new SpreadsheetView(makeWb()).toJSON();
    assert.strictEqual(json.sheetName, 'Data');
    assert.ok(json.rows.length >= 2);
  });

  it('toJSON includes merges', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['A']); ws.merge('A1:B1');
    const json = new SpreadsheetView(wb).toJSON();
    assert.ok(json.merges.includes('A1:B1'));
  });
});
