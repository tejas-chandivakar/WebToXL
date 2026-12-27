import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/index.js';
import { allXmlText } from './helpers.js';

// Minimal valid PNG (1x1 red pixel)
function minimalPng() {
  const ihdr = new Uint8Array([0,0,0,1, 0,0,0,1, 8, 2, 0,0,0]);
  const raw = new Uint8Array([0, 0xFF, 0, 0]); // filter=0, R, G, B
  const deflated = zlibStore(raw);

  return concat([
    new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]),
    uint32be(13), str('IHDR'), ihdr, uint32be(crc(concat([str('IHDR'), ihdr]))),
    uint32be(deflated.length), str('IDAT'), deflated, uint32be(crc(concat([str('IDAT'), deflated]))),
    uint32be(0), str('IEND'), uint32be(crc(str('IEND'))),
  ]);
}

function str(s) { return new TextEncoder().encode(s); }
function uint32be(n) { const b = new Uint8Array(4); new DataView(b.buffer).setUint32(0, n, false); return b; }
function concat(a) { const l = a.reduce((s,x) => s+x.length, 0); const o = new Uint8Array(l); let p=0; for (const x of a) { o.set(x, p); p += x.length; } return o; }
function crc(d) { let c = 0xFFFFFFFF; for (let i=0;i<d.length;i++) { c ^= d[i]; for (let j=0;j<8;j++) c = (c>>>1)^((c&1)?0xEDB88320:0); } return (c^0xFFFFFFFF)>>>0; }
function zlibStore(d) {
  const o = new Uint8Array(2+5+d.length+4);
  o[0]=0x78; o[1]=0x01; o[2]=0x01;
  o[3]=d.length&0xFF; o[4]=(d.length>>8)&0xFF;
  o[5]=~d.length&0xFF; o[6]=(~d.length>>8)&0xFF;
  o.set(d, 7);
  let a=1, b=0;
  for (let i=0;i<d.length;i++) { a=(a+d[i])%65521; b=(b+a)%65521; }
  new DataView(o.buffer).setUint32(7+d.length, ((b<<16)|a)>>>0, false);
  return o;
}

// Minimal JPEG (SOI + EOI markers only, enough for type detection)
function fakeJpeg() {
  return new Uint8Array([0xFF, 0xD8, 0xFF, 0xE0, 0, 2, 0xFF, 0xD9]);
}

function xlsxText(wb) {
  return allXmlText(wb);
}

describe('Phase 8 – Images and drawings', () => {
  it('detects PNG from magic bytes', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addImage(minimalPng(), { from: { row: 1, col: 1 }, width: 100, height: 100 });
    const text = xlsxText(wb);
    assert.ok(text.includes('image/png'), 'content type for png');
    assert.ok(text.includes('drawing1.xml'), 'drawing part');
  });

  it('detects JPEG from magic bytes', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addImage(fakeJpeg(), { from: { row: 1, col: 1 }, width: 50, height: 50 });
    const text = xlsxText(wb);
    assert.ok(text.includes('image/jpeg'), 'content type for jpeg');
  });

  it('allows explicit type override', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addImage(new Uint8Array([1, 2, 3]), { type: 'gif', from: { row: 1, col: 1 }, width: 50, height: 50 });
    const text = xlsxText(wb);
    assert.ok(text.includes('image/gif'));
  });

  it('throws on unknown image type without explicit type', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    assert.throws(() => {
      ws.addImage(new Uint8Array([0, 0, 0, 0]), { from: { row: 1, col: 1 } });
    }, /Cannot detect image type/);
  });

  it('one-cell anchor uses EMU dimensions from width/height', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addImage(minimalPng(), { from: { row: 2, col: 3 }, width: 200, height: 100 });
    const text = xlsxText(wb);
    assert.ok(text.includes('editAs="oneCell"'), 'one-cell anchor mode');
    // col=3 → 0-based col index 2
    assert.ok(text.includes('<xdr:col>2</xdr:col>'));
    // row=2 → 0-based row index 1
    assert.ok(text.includes('<xdr:row>1</xdr:row>'));
    // 200px * 9525 = 1905000 EMU
    assert.ok(text.includes('1905000'));
    // 100px * 9525 = 952500 EMU
    assert.ok(text.includes('952500'));
  });

  it('two-cell anchor when to is specified', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addImage(minimalPng(), { from: { row: 1, col: 1 }, to: { row: 10, col: 5 } });
    const text = xlsxText(wb);
    assert.ok(text.includes('<xdr:twoCellAnchor>'), 'two-cell anchor (no editAs)');
    assert.ok(!text.includes('editAs="oneCell"'));
  });

  it('drawing relationship links worksheet to drawing', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addImage(minimalPng(), { from: { row: 1, col: 1 }, width: 50, height: 50 });
    const text = xlsxText(wb);
    assert.ok(text.includes('/drawing"'), 'drawing relationship type');
    assert.ok(text.includes('drawing1.xml'));
  });

  it('image relationship in drawing rels', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addImage(minimalPng(), { from: { row: 1, col: 1 }, width: 50, height: 50 });
    const text = xlsxText(wb);
    assert.ok(text.includes('/image"'), 'image relationship type');
    assert.ok(text.includes('image1.png'));
  });

  it('multiple images on same sheet', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addImage(minimalPng(), { from: { row: 1, col: 1 }, width: 100, height: 100 });
    ws.addImage(minimalPng(), { from: { row: 5, col: 3 }, width: 50, height: 50 });
    const text = xlsxText(wb);
    const matches = text.match(/xdr:twoCellAnchor/g);
    assert.ok(matches && matches.length >= 4, 'at least 2 anchors (open + close each)');
    assert.ok(text.includes('Image 1'));
    assert.ok(text.includes('Image 2'));
  });

  it('images on separate sheets get separate drawings', () => {
    const wb = new Workbook();
    const ws1 = wb.addSheet('S1');
    ws1.addRow([1]);
    ws1.addImage(minimalPng(), { from: { row: 1, col: 1 }, width: 100, height: 100 });
    const ws2 = wb.addSheet('S2');
    ws2.addRow([1]);
    ws2.addImage(minimalPng(), { from: { row: 1, col: 1 }, width: 100, height: 100 });
    const text = xlsxText(wb);
    assert.ok(text.includes('drawing1.xml'));
    assert.ok(text.includes('drawing2.xml'));
  });

  it('sheet without images has no drawing', () => {
    const wb = new Workbook();
    const ws1 = wb.addSheet('S1');
    ws1.addRow([1]);
    const ws2 = wb.addSheet('S2');
    ws2.addRow([1]);
    ws2.addImage(minimalPng(), { from: { row: 1, col: 1 }, width: 100, height: 100 });
    const text = xlsxText(wb);
    // Sheet 2 (index 1) → drawing2.xml; sheet 1 should have no drawing ref
    assert.ok(text.includes('drawing2.xml'));
    assert.ok(!text.includes('drawing1.xml'), 'sheet 1 has no drawing');
  });

  it('round-trips through openpyxl', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Img');
    ws.addRow(['Test']);
    ws.addImage(minimalPng(), { from: { row: 2, col: 1 }, width: 100, height: 100 });
    const { writeFileSync, unlinkSync } = await import('node:fs');
    const path = 'examples/output/_test_phase8.xlsx';
    writeFileSync(path, wb.toUint8Array());
    const { execSync } = await import('node:child_process');
    const out = execSync(`python -c "import openpyxl; wb=openpyxl.load_workbook('${path.replace(/\\/g, '/')}'); ws=wb.active; print(len(ws._images))"`, { encoding: 'utf-8' });
    assert.ok(out.trim() === '1', 'openpyxl sees 1 image');
    unlinkSync(path);
  });
});
