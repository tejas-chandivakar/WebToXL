// Run: node examples/phase2-types.js  →  examples/output/phase2-types.xlsx
import { writeFileSync, mkdirSync } from 'node:fs';
import { Workbook, numberFormat } from '../src/index.js';

const wb = new Workbook({ detectTypes: true, properties: { title: 'Type detection demo' } });
const ws = wb.addSheet('Detected');

ws.addRow(['Raw text', 'Becomes']);
for (const raw of ['42', '52.50', '1,234.50', '1,25,000', '₹1,250.50', '₹1,23,45,678',
  '25%', '12.5%', '26/12/2026', '26 Dec 2026', '2026-12-26 18:30', '14:30',
  '(1,234)', '00123', '+91 98765 43210', 'true', 'INR 2,00,000']) {
  ws.addRow([raw, raw]); // col A stays text, col B is detected
}
// Column A must stay literal text so the demo shows the input.
for (let r = 2; r <= ws.rowCount; r++) ws.setValue(r, 1, ws.getValue(r, 1), { detectTypes: false, numFmt: 'text' });

const explicit = wb.addSheet('Explicit formats');
explicit.addRow(['Value', 'Format', 'Shows as']);
const demos = [
  [1234.5, 'thousands2', numberFormat.decimal(2)],
  [0.1875, 'percent2', numberFormat.percent(2)],
  [1250.5, 'currency ₹', numberFormat.currency('₹')],
  [12345678, 'indian', numberFormat.indian(0)],
  [1250.5, 'accounting $', numberFormat.accounting('$')],
  [0.75, 'fraction', numberFormat.fraction(2)],
];
demos.forEach(([value, label, fmt], i) => {
  const row = i + 2;
  explicit.setValue(row, 1, value, { numFmt: fmt });
  explicit.setValue(row, 2, label);
  explicit.setValue(row, 3, value, { numFmt: fmt });
});

mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
const out = new URL('./output/phase2-types.xlsx', import.meta.url);
writeFileSync(out, wb.toUint8Array());
console.log('Written', out.pathname);
