// Phase 4 demo: CSS → Excel styling, fluent API, named styles, banded rows.

import { mkdirSync, writeFileSync } from 'node:fs';
import { Workbook, htmlToWorkbook } from '../src/index.js';

mkdirSync(new URL('./output/', import.meta.url), { recursive: true });

// ---------- 1. Fluent API ---------------------------------------------------

const wb = new Workbook({
  properties: { title: 'Q4 2026 sales', creator: 'WebToXL' },
});
const summary = wb.addSheet('Summary');

summary.cell('A1').value = 'Q4 2026 Sales Report';
summary.cell('A1').fontSize(18).bold().color('#1F4E78');
summary.merge('A1:D1');

summary.addRow(['Region', 'Units', 'Revenue (₹)', 'Change']);
summary.row(2, { style: { font: { bold: true, color: '#FFFFFF' }, fill: '#2563EB', alignment: 'center' }, height: 22 });

summary.addRow(['North',  12480,  12345678, 0.142]);
summary.addRow(['South',   9820,   9876543, -0.065]);
summary.addRow(['East',   15600,  15123456, 0.231]);
summary.addRow(['West',   11200,  11456789, 0.088]);

// Column formats
summary.column('B', { width: 12 });
summary.column('C', { width: 20 });
summary.column('D', { width: 10 });

for (let r = 3; r <= 6; r++) {
  summary.cell(r, 2).format('thousands0');
  summary.cell(r, 3).format('indian');          // ₹ lakhs/crores
  const pct = summary.cell(r, 4);
  pct.format('percent1');
  pct.color(pct.value >= 0 ? '#006100' : '#9C0006').bold();
}

summary.banded({
  startRow: 3,
  endRow: 6,
  odd: '#F3F6FC',
  even: '#FFFFFF',
});

// Totals row with built-in named style
summary.addRow(['Total', 49100, 48802466, 0.098]);
summary.cell(7, 2).format('thousands0');
summary.cell(7, 3).format('indian');
summary.cell(7, 4).format('percent1');
for (let c = 1; c <= 4; c++) summary.cell(7, c).useStyle(wb, 'Accent1');

summary.cell('A9').value = 'Rotated header';
summary.cell('A9').rotate(45).bold().align('center');

summary.cell('B9').value = 'Wrapped\nmulti-line\nnote';
summary.cell('B9').wrap().align({ vertical: 'middle' });
summary.row(9, { height: 60 });

// ---------- 2. CSS → Excel from HTML ---------------------------------------

const html = `
  <style>
    thead th {
      background: #1F4E78;
      color: #FFFFFF;
      font-weight: bold;
      text-align: center;
      border: 1px solid #0F2F4E;
    }
    tbody td { border: 1px solid #CCCCCC; }
    tbody td.name { font-weight: bold; color: #1F4E78; }
    tbody td.money { color: #006100; text-align: right; }
    tr.alt td { background: #F5F7FA; }
  </style>
  <table>
    <caption>Monthly groceries</caption>
    <colgroup>
      <col style="width:160px">
      <col style="width:80px">
      <col style="width:140px">
    </colgroup>
    <thead>
      <tr style="height:28px"><th>Item</th><th>Qty</th><th>Amount</th></tr>
    </thead>
    <tbody>
      <tr><td class="name">Rice (Basmati)</td><td>5 kg</td><td class="money">₹1,250</td></tr>
      <tr class="alt"><td class="name">Dal (Toor)</td><td>2 kg</td><td class="money">₹360</td></tr>
      <tr><td class="name">Ghee</td><td>1 kg</td><td class="money">₹650</td></tr>
      <tr class="alt"><td class="name">Oil (Sunflower)</td><td>5 L</td><td class="money">₹1,075</td></tr>
      <tr><td class="name" style="font-style:italic">Spices</td><td>varied</td><td class="money">₹820</td></tr>
    </tbody>
  </table>`;

const cssWb = htmlToWorkbook(html);
const groceries = cssWb.getSheet(0);
groceries.rename('Groceries');

// ---------- 3. Status table via named styles --------------------------------

const status = wb.addSheet('Status');
status.addRow(['Item', 'State']);
status.row(1, { style: { font: { bold: true } } });
status.addRow(['Backup job', 'OK']);         status.cell('B2').useStyle(wb, 'Good');
status.addRow(['SSL cert', 'Expiring']);     status.cell('B3').useStyle(wb, 'Warning');
status.addRow(['Prod DB', 'Error']);         status.cell('B4').useStyle(wb, 'Bad');
status.addRow(['API latency', 'Normal']);    status.cell('B5').useStyle(wb, 'Neutral');
status.addRow(['Release', 'On track']);      status.cell('B6').useStyle(wb, 'Accent2');
status.column(1, { width: 20 });
status.column(2, { width: 16 });

// Merge both workbooks into the final file.
for (const src of cssWb.sheets) {
  // In Phase 13 we will support real cross-workbook copy; for Phase 4 the HTML
  // demo is written as a separate file instead.
}

writeFileSync(new URL('./output/phase4-fluent.xlsx', import.meta.url), wb.toUint8Array());
writeFileSync(new URL('./output/phase4-from-css.xlsx', import.meta.url), cssWb.toUint8Array());

console.log('Phase 4 files written:');
console.log('  examples/output/phase4-fluent.xlsx    — fluent API, named styles, banded rows');
console.log('  examples/output/phase4-from-css.xlsx  — HTML + CSS → styled XLSX');
