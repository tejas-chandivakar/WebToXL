#!/usr/bin/env node
// Generate small .xlsx fixture files for reader tests.
// Run:  node test/gen-fixtures.mjs
// Output: test/fixtures/*.xlsx

import { writeFileSync, mkdirSync } from 'node:fs';
import { Workbook } from '../src/index.js';

const DIR = new URL('./fixtures/', import.meta.url).pathname.replace(/^\/([A-Z]:)/, '$1');
mkdirSync(DIR, { recursive: true });

function save(name, wb) {
  writeFileSync(`${DIR}/${name}`, wb.toUint8Array());
  console.log(`  ${name}`);
}

console.log('Generating fixtures…');

// 1. dates-and-percents.xlsx — numeric cells with date/percent styles
{
  const wb = new Workbook();
  const ws = wb.addSheet('Data');
  ws.cell(1, 1).value = 'Date';
  ws.cell(1, 2).value = 'Percent';
  ws.cell(1, 3).value = 'Currency';
  ws.cell(2, 1).value = 45651; // 2024-12-25 as serial
  ws.cell(2, 1).numFmt = 'yyyy-mm-dd';
  ws.cell(2, 2).value = 0.42;
  ws.cell(2, 2).numFmt = '0.00%';
  ws.cell(2, 3).value = 1500;
  ws.cell(2, 3).numFmt = '₹#,##0.00';
  ws.cell(3, 1).value = 44927; // 2023-01-01
  ws.cell(3, 1).numFmt = 'dd/mm/yyyy';
  ws.cell(3, 2).value = 0.95;
  ws.cell(3, 2).numFmt = '0%';
  ws.cell(3, 3).value = 2500.50;
  ws.cell(3, 3).numFmt = '₹#,##0.00';
  save('dates-and-percents.xlsx', wb);
}

// 2. sparse-rows.xlsx — rows with gaps (row 1, 5, 100)
{
  const wb = new Workbook();
  const ws = wb.addSheet('Sparse');
  ws.cell(1, 1).value = 'Top';
  ws.cell(5, 1).value = 'Middle';
  ws.cell(5, 2).value = 42;
  ws.cell(100, 1).value = 'Bottom';
  ws.cell(100, 3).value = 'Far right';
  save('sparse-rows.xlsx', wb);
}

// 3. title-above-header.xlsx — title row, then header, then data
{
  const wb = new Workbook();
  const ws = wb.addSheet('Report');
  ws.cell(1, 1).value = 'Monthly Sales Report';
  // Row 2 is empty
  ws.cell(3, 1).value = 'Product';
  ws.cell(3, 2).value = 'Qty';
  ws.cell(3, 3).value = 'Price';
  ws.cell(4, 1).value = 'Widget';
  ws.cell(4, 2).value = 10;
  ws.cell(4, 3).value = 25.99;
  ws.cell(5, 1).value = 'Gadget';
  ws.cell(5, 2).value = 5;
  ws.cell(5, 3).value = 49.99;
  save('title-above-header.xlsx', wb);
}

// 4. duplicate-empty-headers.xlsx — empty and duplicate column headers
{
  const wb = new Workbook();
  const ws = wb.addSheet('Headers');
  ws.cell(1, 1).value = 'Name';
  ws.cell(1, 2).value = ''; // empty header
  ws.cell(1, 3).value = 'Name'; // duplicate
  ws.cell(1, 4).value = 'Score';
  ws.cell(2, 1).value = 'Alice';
  ws.cell(2, 2).value = 'extra';
  ws.cell(2, 3).value = 'Bob';
  ws.cell(2, 4).value = 95;
  save('duplicate-empty-headers.xlsx', wb);
}

// 5. mixed-types.xlsx — booleans, errors, strings, numbers
{
  const wb = new Workbook();
  const ws = wb.addSheet('Types');
  ws.cell(1, 1).value = 'String';
  ws.cell(1, 2).value = 42;
  ws.cell(1, 3).value = true;
  ws.cell(1, 4).value = false;
  ws.cell(2, 1).value = '';
  ws.cell(2, 2).value = 0;
  ws.cell(2, 3).value = -1.5;
  ws.cell(2, 4).value = 'Hello\nWorld';
  save('mixed-types.xlsx', wb);
}

console.log('Done.');
