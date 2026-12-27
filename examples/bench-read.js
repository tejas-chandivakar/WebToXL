#!/usr/bin/env node
// Benchmark: generate a large .xlsx, then read it back and measure time + memory.
//
// Usage:  node examples/bench-read.js [rows] [cols]
// Default: 100000 rows × 10 columns

import { Workbook, XlsxReader } from '../src/index.js';

const ROWS = parseInt(process.argv[2] ?? '100000', 10);
const COLS = parseInt(process.argv[3] ?? '10', 10);

console.log(`Generating ${ROWS.toLocaleString()} rows × ${COLS} columns…`);
const t0 = performance.now();

const wb = new Workbook();
const ws = wb.addSheet('Bench');
for (let r = 1; r <= ROWS; r++) {
  for (let c = 1; c <= COLS; c++) {
    if (r === 1) {
      ws.cell(r, c).value = `Col${c}`;
    } else {
      ws.cell(r, c).value = r * 1000 + c;
    }
  }
}
const bytes = wb.toUint8Array();
const tWrite = performance.now();
console.log(`Write: ${((tWrite - t0) / 1000).toFixed(2)}s, ${(bytes.length / 1048576).toFixed(1)} MB`);

// Force GC if available (run with --expose-gc).
if (globalThis.gc) globalThis.gc();
const memBefore = process.memoryUsage().heapUsed;

const tRead0 = performance.now();
const reader = XlsxReader.from(bytes);
const sheet = reader.readSheet(0, { dates: false });
const tRead = performance.now();

if (globalThis.gc) globalThis.gc();
const memAfter = process.memoryUsage().heapUsed;
const memDelta = memAfter - memBefore;

console.log(`Read:  ${((tRead - tRead0) / 1000).toFixed(2)}s`);
console.log(`Rows:  ${sheet.rows.length.toLocaleString()}, maxRow: ${sheet.maxRow}, maxCol: ${sheet.maxCol}`);
console.log(`Heap delta: ~${(memDelta / 1048576).toFixed(1)} MB`);

// Spot-check the last row.
const lastRow = sheet.rows[sheet.rows.length - 1];
const expected = ROWS * 1000 + COLS;
const actual = lastRow.cells[lastRow.cells.length - 1]?.value;
console.log(`Last cell: ${actual} (expected ${expected}) ${actual === expected ? '✓' : '✗ MISMATCH'}`);
