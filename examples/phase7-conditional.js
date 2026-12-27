import { Workbook } from '../src/index.js';
import { writeFileSync } from 'node:fs';

const wb = new Workbook();
const ws = wb.addSheet('Conditional');

// Header
ws.addRow(['Name', 'Score', 'Grade', 'Trend', 'Status', 'Note']);
ws.cell('A1').bold();
ws.cell('B1').bold();
ws.cell('C1').bold();
ws.cell('D1').bold();
ws.cell('E1').bold();
ws.cell('F1').bold();

// Data
const data = [
  ['Alice', 95, 'A', 88, 'Pass', 'Top performer'],
  ['Bob', 72, 'B', 65, 'Pass', ''],
  ['Carol', 58, 'C', 42, 'Fail', 'Needs review'],
  ['Dave', 89, 'A', 91, 'Pass', ''],
  ['Eve', 34, 'F', 20, 'Fail', 'At risk'],
  ['Frank', 78, 'B', 80, 'Pass', ''],
  ['Grace', 92, 'A', 95, 'Pass', 'Excellent'],
  ['Hank', 61, 'C', 55, 'Fail', ''],
  ['Iris', 85, 'A', 82, 'Pass', ''],
  ['Jack', 45, 'D', 38, 'Fail', 'Needs help'],
];
for (const row of data) ws.addRow(row);

// 1. Cell value rules: highlight scores > 80 green, < 50 red
ws.addConditionalFormat('B2:B11', {
  type: 'cellIs', operator: 'greaterThan', formula: '80',
  style: { font: { bold: true, color: 'FF006100' }, fill: 'FFC6EFCE' },
});
ws.addConditionalFormat('B2:B11', {
  type: 'cellIs', operator: 'lessThan', formula: '50',
  style: { font: { bold: true, color: 'FF9C0006' }, fill: 'FFFFC7CE' },
});

// 2. Color scale: 2-color gradient on Score
ws.addConditionalFormat('D2:D11', {
  type: 'colorScale',
  min: { type: 'min', color: 'FFF8696B' },
  max: { type: 'max', color: 'FF63BE7B' },
});

// 3. Data bar on Trend
ws.addConditionalFormat('D2:D11', {
  type: 'dataBar', color: 'FF638EC6',
});

// 4. Icon set: 3 traffic lights on Score
ws.addConditionalFormat('B2:B11', {
  type: 'iconSet', iconSet: '3TrafficLights1',
  thresholds: [
    { type: 'percent', val: 0 },
    { type: 'percent', val: 33 },
    { type: 'percent', val: 67 },
  ],
});

// 5. Top/bottom: highlight top 3 scores
ws.addConditionalFormat('B2:B11', {
  type: 'top10', rank: 3,
  style: { fill: 'FFFFFF00' },
});

// 6. Duplicate values
ws.addConditionalFormat('C2:C11', {
  type: 'duplicateValues',
  style: { fill: 'FFFFC7CE' },
});

// 7. Text contains "Fail"
ws.addConditionalFormat('E2:E11', {
  type: 'containsText', text: 'Fail',
  style: { font: { color: 'FF9C0006' }, fill: 'FFFFC7CE' },
});

// 8. Blank cells highlighted
ws.addConditionalFormat('F2:F11', {
  type: 'containsBlanks',
  style: { fill: 'FFF2F2F2' },
});

// 9. Formula-based rule: row where Score > 90
ws.addConditionalFormat('A2:F11', {
  type: 'expression', formula: '$B2>90',
  style: { border: { left: { style: 'thin', color: 'FF0070C0' }, right: { style: 'thin', color: 'FF0070C0' }, top: { style: 'thin', color: 'FF0070C0' }, bottom: { style: 'thin', color: 'FF0070C0' } } },
});

// 10. 3-color scale
const ws2 = wb.addSheet('ThreeColor');
ws2.addRow(['Value']);
for (let i = 1; i <= 20; i++) ws2.addRow([i * 5]);
ws2.addConditionalFormat('A2:A21', {
  type: 'colorScale',
  min: { type: 'min', color: 'FFF8696B' },
  mid: { type: 'percentile', val: 50, color: 'FFFFEB84' },
  max: { type: 'max', color: 'FF63BE7B' },
});

const buf = wb.toUint8Array();
writeFileSync('examples/output/phase7-conditional.xlsx', buf);
console.log('Wrote phase7-conditional.xlsx');
