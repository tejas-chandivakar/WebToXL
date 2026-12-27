import { Workbook } from '../src/index.js';
import { writeFileSync } from 'node:fs';

const wb = new Workbook();

// --- Sheet 1: Sales data with bar + line charts ---
const ws = wb.addSheet('Sales');
ws.addRow(['Month', 'Revenue', 'Expenses', 'Profit']);
const data = [
  ['Jan', 45000, 32000, 13000],
  ['Feb', 52000, 35000, 17000],
  ['Mar', 48000, 30000, 18000],
  ['Apr', 61000, 38000, 23000],
  ['May', 55000, 34000, 21000],
  ['Jun', 67000, 40000, 27000],
];
for (const r of data) ws.addRow(r);

// Bar chart
ws.addChart({
  type: 'column',
  title: 'Monthly Revenue vs Expenses',
  from: { row: 1, col: 6 },
  to: { row: 16, col: 14 },
  series: [
    { name: 'Sales!$B$1', categories: 'Sales!$A$2:$A$7', values: 'Sales!$B$2:$B$7' },
    { name: 'Sales!$C$1', categories: 'Sales!$A$2:$A$7', values: 'Sales!$C$2:$C$7' },
  ],
  legend: 'bottom',
});

// Line chart
ws.addChart({
  type: 'line',
  title: 'Profit Trend',
  from: { row: 18, col: 6 },
  to: { row: 33, col: 14 },
  series: [
    { name: 'Sales!$D$1', categories: 'Sales!$A$2:$A$7', values: 'Sales!$D$2:$D$7' },
  ],
  legend: 'bottom',
});

// --- Sheet 2: Pie chart ---
const ws2 = wb.addSheet('Distribution');
ws2.addRow(['Category', 'Amount']);
ws2.addRow(['Electronics', 35]);
ws2.addRow(['Clothing', 25]);
ws2.addRow(['Food', 20]);
ws2.addRow(['Books', 10]);
ws2.addRow(['Other', 10]);

ws2.addChart({
  type: 'pie',
  title: 'Sales Distribution',
  from: { row: 1, col: 4 },
  to: { row: 16, col: 12 },
  series: [
    { name: 'Distribution', categories: 'Distribution!$A$2:$A$6', values: 'Distribution!$B$2:$B$6' },
  ],
  legend: 'right',
});

// --- Sheet 3: Scatter chart ---
const ws3 = wb.addSheet('Scatter');
ws3.addRow(['X', 'Y']);
for (let i = 0; i < 20; i++) ws3.addRow([i, Math.round(Math.sin(i * 0.5) * 100)]);

ws3.addChart({
  type: 'scatter',
  title: 'Scatter Plot',
  from: { row: 1, col: 4 },
  to: { row: 20, col: 12 },
  series: [
    { name: 'Sine', categories: 'Scatter!$A$2:$A$21', values: 'Scatter!$B$2:$B$21' },
  ],
});

// --- Sheet 4: Area chart ---
const ws4 = wb.addSheet('Area');
ws4.addRow(['Q', 'Product A', 'Product B']);
ws4.addRow(['Q1', 100, 80]);
ws4.addRow(['Q2', 120, 95]);
ws4.addRow(['Q3', 90, 110]);
ws4.addRow(['Q4', 150, 130]);

ws4.addChart({
  type: 'area',
  title: 'Quarterly Sales',
  from: { row: 1, col: 5 },
  to: { row: 16, col: 12 },
  series: [
    { name: 'Area!$B$1', categories: 'Area!$A$2:$A$5', values: 'Area!$B$2:$B$5' },
    { name: 'Area!$C$1', categories: 'Area!$A$2:$A$5', values: 'Area!$C$2:$C$5' },
  ],
  legend: 'bottom',
});

const buf = wb.toUint8Array();
writeFileSync('examples/output/phase9-charts.xlsx', buf);
console.log(`Wrote phase9-charts.xlsx (${buf.length} bytes)`);
