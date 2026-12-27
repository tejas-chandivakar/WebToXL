import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, XlsxReader } from '../src/index.js';

function roundTrip(fn) {
  const wb = new Workbook();
  fn(wb);
  return XlsxReader.from(wb.toUint8Array());
}

describe('Phase 12 – Reader', () => {

  it('reads sheet names', () => {
    const reader = roundTrip(wb => {
      wb.addSheet('Alpha').addRow([1]);
      wb.addSheet('Beta').addRow([2]);
    });
    assert.deepStrictEqual(reader.sheetNames, ['Alpha', 'Beta']);
  });

  it('reads cell values (string, number, boolean)', () => {
    const reader = roundTrip(wb => {
      const ws = wb.addSheet('S');
      ws.addRow(['Hello', 42, true]);
    });
    const json = reader.toJSON();
    assert.strictEqual(json[0].A1, 'Hello');
    assert.strictEqual(json[0].B1, 42);
    assert.strictEqual(json[0].C1, true);
  });

  it('reads multiple rows', () => {
    const reader = roundTrip(wb => {
      const ws = wb.addSheet('S');
      ws.addRow(['A', 'B']);
      ws.addRow([1, 2]);
      ws.addRow([3, 4]);
    });
    const json = reader.toJSON();
    assert.strictEqual(json.length, 3);
    assert.strictEqual(json[1].A2, 1);
    assert.strictEqual(json[2].B3, 4);
  });

  it('reads sheet by name', () => {
    const reader = roundTrip(wb => {
      wb.addSheet('First').addRow(['A']);
      wb.addSheet('Second').addRow(['B']);
    });
    const sheet = reader.readSheet('Second');
    assert.strictEqual(sheet.rows[0].cells[0].value, 'B');
  });

  it('toObjects converts rows to objects with headers', () => {
    const reader = roundTrip(wb => {
      const ws = wb.addSheet('S');
      ws.addRow(['Name', 'Age']);
      ws.addRow(['Alice', 30]);
      ws.addRow(['Bob', 25]);
    });
    const objs = reader.toObjects();
    assert.strictEqual(objs.length, 2);
    assert.strictEqual(objs[0].Name, 'Alice');
    assert.strictEqual(objs[0].Age, 30);
    assert.strictEqual(objs[1].Name, 'Bob');
  });

  it('toHTML generates valid table markup', () => {
    const reader = roundTrip(wb => {
      const ws = wb.addSheet('Data');
      ws.addRow(['X', 'Y']);
      ws.addRow([1, 2]);
    });
    const html = reader.toHTML();
    assert.ok(html.includes('<table>'));
    assert.ok(html.includes('<caption>Data</caption>'));
    assert.ok(html.includes('<td>X</td>'));
    assert.ok(html.includes('<td>2</td>'));
    assert.ok(html.includes('</table>'));
  });

  it('reads merge cells', () => {
    const reader = roundTrip(wb => {
      const ws = wb.addSheet('S');
      ws.addRow(['Merged']);
      ws.merge(1, 1, 1, 3);
    });
    const sheet = reader.readSheet(0);
    assert.ok(sheet.merges.length > 0);
    assert.ok(sheet.merges[0].includes(':'));
  });

  it('reads formulas', () => {
    const reader = roundTrip(wb => {
      const ws = wb.addSheet('S');
      ws.addRow([10, 20]);
      ws.cell('C1').setFormula('SUM(A1:B1)', 30);
    });
    const json = reader.toJSON();
    assert.deepStrictEqual(json[0].C1, { f: 'SUM(A1:B1)', v: 30 });
  });

  it('handles empty sheets', () => {
    const reader = roundTrip(wb => {
      wb.addSheet('Empty').addRow([]);
    });
    const json = reader.toJSON();
    assert.strictEqual(json.length, 0);
  });

  it('reads from openpyxl-created file', async () => {
    const { execSync } = await import('node:child_process');
    const { readFileSync, unlinkSync } = await import('node:fs');
    const { fileURLToPath } = await import('node:url');
    const { dirname, join } = await import('node:path');
    const __dir = dirname(fileURLToPath(import.meta.url));
    const path = join(__dir, '..', 'examples', 'output', '_test_phase12_openpyxl.xlsx');
    const pyPath = path.replace(/\\/g, '/');
    execSync(`python -c "import openpyxl; wb=openpyxl.Workbook(); ws=wb.active; ws.title='OPX'; ws['A1']='Test'; ws['B1']=123; wb.save('${pyPath}')"`, { encoding: 'utf-8' });
    const bytes = new Uint8Array(readFileSync(path));
    const reader = XlsxReader.from(bytes);
    assert.deepStrictEqual(reader.sheetNames, ['OPX']);
    const objs = reader.toJSON();
    assert.strictEqual(objs[0].A1, 'Test');
    assert.strictEqual(objs[0].B1, 123);
    unlinkSync(path);
  });

  it('static from() creates reader', () => {
    const wb = new Workbook();
    wb.addSheet('S').addRow([1]);
    const reader = XlsxReader.from(wb.toUint8Array());
    assert.ok(reader instanceof XlsxReader);
  });

  it('toObjects on empty sheet returns empty array', () => {
    const reader = roundTrip(wb => wb.addSheet('S').addRow([]));
    assert.deepStrictEqual(reader.toObjects(), []);
  });

  it('special characters in values are preserved', () => {
    const reader = roundTrip(wb => {
      wb.addSheet('S').addRow(['<b>&test</b>']);
    });
    assert.strictEqual(reader.toJSON()[0].A1, '<b>&test</b>');
  });

  it('toHTML escapes special characters', () => {
    const reader = roundTrip(wb => {
      wb.addSheet('S').addRow(['<script>']);
    });
    const html = reader.toHTML();
    assert.ok(html.includes('&lt;script&gt;'));
    assert.ok(!html.includes('<script>'));
  });
});
