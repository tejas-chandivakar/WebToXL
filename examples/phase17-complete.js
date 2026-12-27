import { Workbook, FormulaEngine, SpreadsheetView, toCsv, toMarkdown, toJsonRecords, XlsxReader } from '../src/index.js';
import { writeFileSync, readFileSync } from 'node:fs';

// --- Complete demonstration of all WebToXL features ---

const wb = new Workbook();

// Sheet 1: Sales data with styling and formulas
const sales = wb.addSheet('Sales');
sales.cell('A1').value = 'Product';
sales.cell('B1').value = 'Q1';
sales.cell('C1').value = 'Q2';
sales.cell('D1').value = 'Total';
['A1', 'B1', 'C1', 'D1'].forEach(ref =>
  sales.cell(ref).style({ font: { bold: true, color: 'FFFFFF' }, fill: { fgColor: '4472C4' } })
);

const data = [['Widget', 1500, 1800], ['Gadget', 2200, 2500], ['Doohickey', 900, 1100]];
data.forEach((row, i) => {
  const r = i + 2;
  sales.cell(`A${r}`).value = row[0];
  sales.cell(`B${r}`).value = row[1];
  sales.cell(`C${r}`).value = row[2];
  sales.cell(`D${r}`).setFormula(`B${r}+C${r}`, row[1] + row[2]);
  if (i % 2 === 0) {
    ['A', 'B', 'C', 'D'].forEach(c =>
      sales.cell(`${c}${r}`).style({ fill: { fgColor: 'D6E4F0' } })
    );
  }
});
sales.cell('A5').value = 'TOTAL';
sales.cell('A5').style({ font: { bold: true } });
sales.cell('B5').setFormula('SUM(B2:B4)', 4600);
sales.cell('C5').setFormula('SUM(C2:C4)', 5400);
sales.cell('D5').setFormula('SUM(D2:D4)', 10000);
sales.setColumnWidth(1, 15);
sales.setColumnWidth(2, 12);
sales.setColumnWidth(3, 12);
sales.setColumnWidth(4, 12);

// Sheet 2: Merged header
const report = wb.addSheet('Report');
report.cell('A1').value = 'Quarterly Report';
report.cell('A1').style({ font: { size: 16, bold: true }, alignment: { horizontal: 'center' } });
report.merge('A1:D1');
report.addRow([]);
report.cell('A3').value = 'Department';
report.cell('B3').value = 'Budget';
report.cell('C3').value = 'Actual';
report.cell('D3').value = 'Variance';

// Sheet 3: Protected sheet
const locked = wb.addSheet('Protected');
locked.cell('A1').value = 'This sheet is protected';
locked.protect({ password: 'test123' });

// Generate XLSX
const bytes = wb.toUint8Array();
writeFileSync('phase17-demo.xlsx', bytes);
console.log(`XLSX: ${bytes.length} bytes`);

// Round-trip: read it back
const reader = XlsxReader.from(new Uint8Array(readFileSync('phase17-demo.xlsx')));
console.log('Sheets:', reader.sheetNames);
console.log('JSON:', JSON.stringify(reader.toJSON()).substring(0, 100) + '...');

// Export formats
console.log('\n=== CSV ===');
console.log(toCsv(sales));
console.log('\n=== Markdown ===');
console.log(toMarkdown(sales));
console.log('\n=== JSON Records ===');
console.log(JSON.stringify(toJsonRecords(sales), null, 2));

// Formula engine
const engine = new FormulaEngine((r, c) => {
  const cellData = { '2,2': 1500, '3,2': 2200, '4,2': 900 };
  return cellData[`${r},${c}`] ?? 0;
});
console.log('\nFormula SUM(B2:B4):', engine.calculate('=SUM(B2:B4)'));

// Spreadsheet preview
const view = new SpreadsheetView(wb);
writeFileSync('phase17-preview.html', view.toHTML());
writeFileSync('phase17-preview-dark.html', view.toHTML({ theme: 'dark' }));
console.log('\nPreview HTML generated');

console.log('\nAll Phase 17 demos complete!');
