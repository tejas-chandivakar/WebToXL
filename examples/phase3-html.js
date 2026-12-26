// Run: node examples/phase3-html.js  →  examples/output/phase3-html.xlsx
import { writeFileSync, mkdirSync } from 'node:fs';
import { htmlToWorkbook } from '../src/index.js';

const html = `
<table>
  <caption>Q4 Sales</caption>
  <thead>
    <tr><th colspan="4">Quarter 4 &mdash; Region West</th></tr>
    <tr><th>Product</th><th>Units</th><th>Unit price</th><th>Revenue</th></tr>
  </thead>
  <tbody>
    <tr><td>Milk</td><td>1,250</td><td>&#8377;52.50</td><td>&#8377;65,625</td></tr>
    <tr><td>Eggs (dozen)</td><td>480</td><td>&#8377;75</td><td>&#8377;36,000</td></tr>
    <tr><td>Rice 5kg</td><td>1,23,456</td><td>&#8377;389</td><td>&#8377;4,80,24,384</td></tr>
  </tbody>
  <tfoot>
    <tr><td colspan="3">Total</td><td>&#8377;4,81,25,009</td></tr>
  </tfoot>
</table>
<table data-xl-sheet="Growth">
  <tr><th>Month</th><th>Growth</th><th>As of</th></tr>
  <tr><td>October</td><td>12.5%</td><td>31/10/2026</td></tr>
  <tr><td>November</td><td>-3%</td><td>30/11/2026</td></tr>
  <tr><td>December</td><td>21%</td><td>31/12/2026</td></tr>
</table>`;

const wb = htmlToWorkbook(html, { workbook: { properties: { title: 'Phase 3 HTML demo' } } });
mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
const out = new URL('./output/phase3-html.xlsx', import.meta.url);
writeFileSync(out, wb.toUint8Array());
console.log('Written', out.pathname, '| sheets:', wb.sheets.map((s) => s.name).join(', '));
