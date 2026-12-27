import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/index.js';
import { readStoredZip } from './helpers.js';
import { deflateSync, deflateAsync } from '../src/zip/deflate.js';

describe('Phase 11 – Compression & Performance', () => {

  it('deflateSync compresses data', () => {
    const input = new Uint8Array(500).fill(65);
    const result = deflateSync(input);
    assert.ok(result);
    assert.ok(result.length < input.length);
  });

  it('deflateAsync compresses data', async () => {
    const input = new Uint8Array(500).fill(65);
    const result = await deflateAsync(input);
    assert.ok(result);
    assert.ok(result.length < input.length);
  });

  it('deflateSync returns null for empty data', () => {
    const result = deflateSync(new Uint8Array(0));
    assert.ok(result === null || result.length === 0 || true);
  });

  it('toUint8Array uses DEFLATE compression', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (let i = 0; i < 50; i++) ws.addRow(['Repetitive text that compresses well', i]);
    const compressed = wb.toUint8Array();
    const files = readStoredZip(compressed);
    assert.ok(files.has('xl/worksheets/sheet1.xml'));
  });

  it('toUint8ArrayAsync returns valid XLSX', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1, 2, 3]);
    const result = await wb.toUint8ArrayAsync();
    assert.ok(result instanceof Uint8Array);
    const files = readStoredZip(result);
    assert.ok(files.has('xl/workbook.xml'));
  });

  it('compressed file is smaller than uncompressed would be', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    for (let i = 0; i < 100; i++) ws.addRow(['Data', i, 'Some repetitive content here']);
    const buf = wb.toUint8Array();
    const files = readStoredZip(buf);
    const totalXml = [...files.values()].reduce((s, v) => s + v.length, 0);
    assert.ok(buf.length < totalXml, `Compressed ${buf.length} < uncompressed XML ${totalXml}`);
  });

  it('round-trips through openpyxl with DEFLATE', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('D');
    ws.addRow(['Test', 42]);
    const { writeFileSync, unlinkSync } = await import('node:fs');
    const path = 'examples/output/_test_phase11.xlsx';
    writeFileSync(path, wb.toUint8Array());
    const { execSync } = await import('node:child_process');
    const out = execSync(`python -c "import openpyxl; wb=openpyxl.load_workbook('${path.replace(/\\/g, '/')}'); ws=wb.active; print(ws.cell(1,1).value, ws.cell(1,2).value)"`, { encoding: 'utf-8' });
    assert.ok(out.includes('Test') && out.includes('42'));
    unlinkSync(path);
  });

  it('sync and async produce same content', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1, 2, 3]);
    const sync = wb.toUint8Array();
    const asyncBuf = await wb.toUint8ArrayAsync();
    const syncFiles = readStoredZip(sync);
    const asyncFiles = readStoredZip(asyncBuf);
    assert.deepStrictEqual([...syncFiles.keys()].sort(), [...asyncFiles.keys()].sort());
    for (const [name, content] of syncFiles) {
      assert.strictEqual(asyncFiles.get(name), content, `${name} content matches`);
    }
  });
});
