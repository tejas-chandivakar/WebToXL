import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, toCsv, toTsv, toMarkdown, toJsonRecords, toHtmlTable } from '../src/index.js';

function makeSheet() {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  ws.addRow(['Name', 'Age', 'City']);
  ws.addRow(['Alice', 30, 'London']);
  ws.addRow(['Bob', 25, 'Paris']);
  return ws;
}

describe('Phase 13 – Export formats', () => {

  // --- CSV ---
  it('toCsv produces comma-separated values', () => {
    const csv = toCsv(makeSheet());
    assert.ok(csv.includes('Name,Age,City'));
    assert.ok(csv.includes('Alice,30,London'));
  });

  it('toCsv with BOM prefix', () => {
    const csv = toCsv(makeSheet(), { bom: true });
    assert.ok(csv.startsWith('\uFEFF'));
  });

  it('toCsv with custom delimiter', () => {
    const csv = toCsv(makeSheet(), { delimiter: ';' });
    assert.ok(csv.includes('Name;Age;City'));
  });

  it('toCsv escapes values with commas and quotes', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['Hello, World', 'He said "hi"']);
    const csv = toCsv(ws);
    assert.ok(csv.includes('"Hello, World"'));
    assert.ok(csv.includes('"He said ""hi"""'));
  });

  it('toCsv handles newlines in values', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['Line1\nLine2']);
    const csv = toCsv(ws);
    assert.ok(csv.includes('"Line1\nLine2"'));
  });

  // --- TSV ---
  it('toTsv produces tab-separated values', () => {
    const tsv = toTsv(makeSheet());
    assert.ok(tsv.includes('Name\tAge\tCity'));
  });

  // --- Markdown ---
  it('toMarkdown produces table with separator', () => {
    const md = toMarkdown(makeSheet());
    assert.ok(md.includes('| Name | Age | City |'));
    assert.ok(md.includes('| --- | --- | --- |'));
    assert.ok(md.includes('| Alice | 30 | London |'));
  });

  it('toMarkdown on empty sheet returns empty string', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    assert.strictEqual(toMarkdown(ws), '');
  });

  // --- JSON ---
  it('toJsonRecords produces array of objects', () => {
    const records = toJsonRecords(makeSheet());
    assert.strictEqual(records.length, 2);
    assert.strictEqual(records[0].Name, 'Alice');
    assert.strictEqual(records[0].Age, 30);
    assert.strictEqual(records[1].City, 'Paris');
  });

  it('toJsonRecords with single row returns empty array', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['Header only']);
    assert.deepStrictEqual(toJsonRecords(ws), []);
  });

  // --- HTML ---
  it('toHtmlTable produces table with th headers', () => {
    const html = toHtmlTable(makeSheet());
    assert.ok(html.includes('<table>'));
    assert.ok(html.includes('<th>Name</th>'));
    assert.ok(html.includes('<td>Alice</td>'));
  });

  it('toHtmlTable with caption and className', () => {
    const html = toHtmlTable(makeSheet(), { caption: 'Test', className: 'data' });
    assert.ok(html.includes('<caption>Test</caption>'));
    assert.ok(html.includes('class="data"'));
  });

  it('toHtmlTable escapes special characters', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['<script>alert(1)</script>']);
    const html = toHtmlTable(ws);
    assert.ok(html.includes('&lt;script&gt;'));
    assert.ok(!html.includes('<script>'));
  });

  // --- Null/empty handling ---
  it('toCsv handles null values', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1, null, 3]);
    const csv = toCsv(ws);
    assert.ok(csv.includes('1,,3'));
  });
});
