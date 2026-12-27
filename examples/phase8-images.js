import { Workbook } from '../src/index.js';
import { writeFileSync, readFileSync, existsSync } from 'node:fs';

// Create a minimal 2x2 red PNG programmatically
function createTestPng() {
  // Minimal PNG: 2x2 pixels, red (#FF0000)
  const ihdr = new Uint8Array([
    0, 0, 0, 2, // width = 2
    0, 0, 0, 2, // height = 2
    8,           // bit depth
    2,           // color type (RGB)
    0, 0, 0,     // compression, filter, interlace
  ]);
  const ihdrCrc = crc32Png(concat([strToBytes('IHDR'), ihdr]));

  // Raw scanlines: filter byte (0) + 2 pixels * 3 bytes each = 7 bytes per row
  const raw = new Uint8Array([
    0, 0xFF, 0, 0, 0xFF, 0, 0, // row 0: filter=0, red, red
    0, 0xFF, 0, 0, 0xFF, 0, 0, // row 1: filter=0, red, red
  ]);
  // zlib DEFLATE (store, no compression)
  const deflated = zlibStore(raw);
  const idatCrc = crc32Png(concat([strToBytes('IDAT'), deflated]));
  const iendCrc = crc32Png(strToBytes('IEND'));

  return concat([
    new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]), // PNG signature
    uint32be(13), strToBytes('IHDR'), ihdr, uint32be(ihdrCrc),
    uint32be(deflated.length), strToBytes('IDAT'), deflated, uint32be(idatCrc),
    uint32be(0), strToBytes('IEND'), uint32be(iendCrc),
  ]);
}

function strToBytes(s) { return new TextEncoder().encode(s); }
function uint32be(n) { const b = new Uint8Array(4); new DataView(b.buffer).setUint32(0, n, false); return b; }
function concat(arrays) {
  const len = arrays.reduce((s, a) => s + a.length, 0);
  const out = new Uint8Array(len); let p = 0;
  for (const a of arrays) { out.set(a, p); p += a.length; }
  return out;
}

function crc32Png(data) {
  let c = 0xFFFFFFFF;
  for (let i = 0; i < data.length; i++) {
    c ^= data[i];
    for (let j = 0; j < 8; j++) c = (c >>> 1) ^ ((c & 1) ? 0xEDB88320 : 0);
  }
  return (c ^ 0xFFFFFFFF) >>> 0;
}

function zlibStore(data) {
  const len = data.length;
  const out = new Uint8Array(2 + 5 + len + 4); // header + block header + data + adler32
  out[0] = 0x78; out[1] = 0x01; // zlib header (CM=8, CINFO=7, no dict, FLEVEL=0)
  // DEFLATE stored block
  out[2] = 0x01; // BFINAL=1, BTYPE=00 (stored)
  out[3] = len & 0xFF; out[4] = (len >> 8) & 0xFF;
  out[5] = ~len & 0xFF; out[6] = (~len >> 8) & 0xFF;
  out.set(data, 7);
  // Adler-32
  let a = 1, b = 0;
  for (let i = 0; i < len; i++) { a = (a + data[i]) % 65521; b = (b + a) % 65521; }
  const adler = ((b << 16) | a) >>> 0;
  new DataView(out.buffer).setUint32(7 + len, adler, false);
  return out;
}

const wb = new Workbook();
const ws = wb.addSheet('Images');

ws.addRow(['Image Embedding Test']);
ws.cell('A1').bold().fontSize(16);

ws.addRow([]);
ws.addRow(['Below is a programmatically created PNG image:']);

// Create and embed test PNG
const pngBuf = createTestPng();
ws.addImage(pngBuf, {
  type: 'png',
  from: { row: 4, col: 1 },
  width: 100,
  height: 100,
});

ws.addRow([]);
ws.addRow([]);
ws.addRow([]);
ws.addRow([]);
ws.addRow(['Second image with two-cell anchor:']);

ws.addImage(pngBuf, {
  type: 'png',
  from: { row: 10, col: 1 },
  to: { row: 15, col: 4 },
});

// Second sheet with an image
const ws2 = wb.addSheet('Sheet2');
ws2.addRow(['Image on second sheet']);
ws2.addImage(pngBuf, {
  type: 'png',
  from: { row: 3, col: 2 },
  width: 150,
  height: 80,
});

const buf = wb.toUint8Array();
writeFileSync('examples/output/phase8-images.xlsx', buf);
console.log(`Wrote phase8-images.xlsx (${buf.length} bytes)`);
