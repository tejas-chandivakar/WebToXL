import { Workbook } from '../src/index.js';
import { writeFileSync } from 'node:fs';

const wb = new Workbook();

// --- Sheet 1: Protected sheet with password ---
const ws = wb.addSheet('Protected');
ws.addRow(['Name', 'Salary', 'Department']);
ws.addRow(['Alice', 75000, 'Engineering']);
ws.addRow(['Bob', 65000, 'Marketing']);
ws.addRow(['Carol', 80000, 'Engineering']);
ws.protect({ password: 'test123', sheet: true, objects: true, scenarios: true });

// --- Sheet 2: Page setup + margins ---
const ws2 = wb.addSheet('Print Setup');
ws2.addRow(['Report Title']);
for (let i = 1; i <= 50; i++) ws2.addRow([`Data row ${i}`, i * 100, i % 3 === 0 ? 'Yes' : 'No']);
ws2.pageSetup({
  orientation: 'landscape',
  paperSize: 1,
  fitToWidth: 1,
  fitToHeight: 0,
  margins: { left: 0.5, right: 0.5, top: 1.0, bottom: 1.0, header: 0.5, footer: 0.5 },
});

// --- Sheet 3: Header/footer ---
const ws3 = wb.addSheet('HeaderFooter');
ws3.addRow(['Quarterly Report']);
for (let i = 1; i <= 20; i++) ws3.addRow([`Item ${i}`, Math.round(Math.random() * 1000)]);
ws3.headerFooter({
  oddHeader: '&CQuarterly Report',
  oddFooter: '&LConfidential&CPage &P of &N&R&D',
});

// --- Sheet 4: Print area + print titles + page breaks ---
const ws4 = wb.addSheet('PrintArea');
ws4.addRow(['ID', 'Product', 'Price', 'Stock']);
for (let i = 1; i <= 100; i++) {
  ws4.addRow([i, `Product ${i}`, (i * 9.99).toFixed(2), Math.floor(Math.random() * 500)]);
}
ws4.printArea("PrintArea!$A$1:$D$51");
ws4.printTitles({ rows: '$1:$1' });
ws4.addRowPageBreak(26);
ws4.addRowPageBreak(51);

// Workbook protection
wb.protect({ lockStructure: true });

// Update version
const buf = wb.toUint8Array();
writeFileSync('examples/output/phase10-protection-print.xlsx', buf);
console.log(`Wrote phase10-protection-print.xlsx (${buf.length} bytes)`);
