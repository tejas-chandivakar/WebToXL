// Phase 6 — sheet features (freeze, filter, Excel Table, validation, grouping).

import { writeFileSync, mkdirSync } from 'node:fs';
import { Workbook } from '../src/index.js';

mkdirSync(new URL('./output', import.meta.url), { recursive: true });
const out = (n) => new URL(`./output/${n}`, import.meta.url);

const wb = new Workbook({ properties: { title: 'Phase 6 — Sheet features' } });

// --- Sheet 1: Dashboard with frozen header + filter + table + validation ---
const dash = wb.addSheet('Dashboard');
dash.tabColor('#1F4E78');
dash.addRow(['Order', 'Item', 'Qty', 'Price', 'Priority', 'Date']);
for (let i = 0; i < 20; i++) {
  dash.addRow([
    1000 + i,
    ['Rice', 'Dal', 'Oil', 'Wheat'][i % 4],
    Math.floor(Math.random() * 20) + 1,
    Math.floor(Math.random() * 2000) + 100,
    ['Low', 'Medium', 'High'][i % 3],
    new Date(2026, 11, i + 1),
  ]);
  dash.cell(`D${i + 2}`).format('rupees');
}
// Header style
for (const c of ['A1', 'B1', 'C1', 'D1', 'E1', 'F1']) dash.cell(c).useStyle(wb, 'Accent1');
dash.freeze({ row: 1 });
dash.autoFilter();
dash.addTable('A1:F21', { name: 'Orders', style: 'TableStyleMedium2' });
dash.addValidation('E2:E21', {
  type: 'list', values: ['Low', 'Medium', 'High'],
  prompt: 'Pick a priority', promptTitle: 'Priority',
});
dash.addValidation('C2:C21', {
  type: 'whole', operator: 'between', formula1: 1, formula2: 100,
  error: 'Qty must be 1..100', errorTitle: 'Bad qty',
});
dash.autoFit();

// --- Sheet 2: Collapsed sections via column/row groups ---
const grp = wb.addSheet('Grouped');
grp.tabColor('#70AD47');
grp.addRow(['Region', 'Q1', 'Q2', 'Q3', 'Q4', 'Total']);
const regions = ['North', 'South', 'East', 'West'];
for (const r of regions) {
  grp.addRow([r, 100, 120, 130, 110]);
}
grp.setFormula('F2', 'SUM(B2:E2)', 460);
grp.setFormula('F3', 'SUM(B3:E3)', 460);
grp.setFormula('F4', 'SUM(B4:E4)', 460);
grp.setFormula('F5', 'SUM(B5:E5)', 460);
grp.groupColumns('B', 'E', { level: 1 });  // collapsible quarters
grp.view({ showGridLines: false });

// --- Sheet 3: Hidden ---
const hidden = wb.addSheet('BackupData');
hidden.cell('A1').value = 'secret stuff';
hidden.hide();

// --- Sheet 4: RTL ---
const rtl = wb.addSheet('Hebrew');
rtl.view({ rightToLeft: true });
rtl.addRow(['שם', 'מחיר']);
rtl.addRow(['אורז', 1250]);

writeFileSync(out('phase6-sheets.xlsx'), wb.toUint8Array());
console.log('Wrote phase6-sheets.xlsx');
