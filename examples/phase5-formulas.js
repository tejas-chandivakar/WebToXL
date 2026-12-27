// Phase 5 — formulas, defined names, hyperlinks and notes.

import { writeFileSync, mkdirSync } from 'node:fs';
import { Workbook, Formula, htmlToWorkbook } from '../src/index.js';

mkdirSync(new URL('./output', import.meta.url), { recursive: true });
const here = (name) => new URL(`./output/${name}`, import.meta.url);

// ---- 1. Formulas + defined names -----------------------------------------

{
  const wb = new Workbook({ properties: { title: 'Phase 5 — Formulas' } });
  const sales = wb.addSheet('Sales');
  sales.addRow(['Item', 'Price', 'Qty', 'Line total']);
  sales.cell('A1').bold().fill('#1F4E78').color('#FFFFFF');
  sales.cell('B1').bold().fill('#1F4E78').color('#FFFFFF');
  sales.cell('C1').bold().fill('#1F4E78').color('#FFFFFF');
  sales.cell('D1').bold().fill('#1F4E78').color('#FFFFFF');

  const items = [['Rice', 1250, 3], ['Dal', 360, 5], ['Oil', 420, 2]];
  items.forEach(([n, p, q], i) => {
    sales.addRow([n, p, q]);
    sales.cell(`B${i + 2}`).format('rupees');
    sales.setFormula(`D${i + 2}`, `B${i + 2}*C${i + 2}`, p * q);
    sales.cell(`D${i + 2}`).format('rupees');
  });

  // Sum under D column
  sales.addRow(['', '', 'Total', null]);
  sales.setFormula('D5', 'SUM(D2:D4)', items.reduce((s, [, p, q]) => s + p * q, 0));
  sales.cell('C5').bold().align('right');
  sales.cell('D5').bold().format('rupees').border({ top: 'thin' });

  // Add a tax line that uses a defined name.
  wb.defineName('TaxRate', 'Sales!$F$1', { comment: 'GST 18%' });
  sales.cell('F1').value = 0.18;
  sales.cell('F1').format('percent0');
  sales.cell('E5').value = 'GST (TaxRate):';
  sales.cell('E5').align('right');
  sales.setFormula('F5', 'D5*TaxRate', sales.getValue('D5') * 0.18);
  sales.cell('F5').format('rupees');

  sales.autoFit();
  writeFileSync(here('phase5-formulas.xlsx'), wb.toUint8Array());
  console.log('Wrote phase5-formulas.xlsx');
}

// ---- 2. Hyperlinks (external + internal) ---------------------------------

{
  const wb = new Workbook({ properties: { title: 'Phase 5 — Links' } });
  const home = wb.addSheet('Index');
  home.addRow(['WebToXL', '— phase 5 demo']);
  home.cell('A1').bold().fontSize(16);

  home.addRow(['Docs', 'Repo']);
  home.cell('A3').bold();
  home.cell('B3').bold();
  home.addRow(['WebToXL GitHub', 'npm']);
  home.cell('A4').hyperlink('https://github.com/tejas-chandivakar/WebToXL', { tooltip: 'Source' });
  home.cell('B4').hyperlink('https://www.npmjs.com/package/webtoxl', { tooltip: 'Package' });

  home.addRow([]);
  home.addRow(['Email us', 'Call us']);
  home.cell('A6').bold();
  home.cell('B6').bold();
  home.cell('A7').hyperlink('mailto:hello@example.com', { display: 'hello@example.com' });
  home.cell('B7').hyperlink('tel:+911234567890', { display: '+91 12345 67890' });

  // Internal link to another sheet.
  const detail = wb.addSheet('Detail');
  detail.cell('B5').value = 'Jump target';
  home.addRow([]);
  home.addRow(['Jump to Detail']);
  home.cell('A9').hyperlink('Detail!B5', { display: '→ Detail!B5' });

  home.column('A', { width: 30 });
  home.column('B', { width: 30 });
  writeFileSync(here('phase5-links.xlsx'), wb.toUint8Array());
  console.log('Wrote phase5-links.xlsx');
}

// ---- 3. Comments / notes -------------------------------------------------

{
  const wb = new Workbook();
  const ws = wb.addSheet('Review');
  ws.addRow(['Line', 'Owner', 'Status']);
  ws.addRow(['Engine', 'Tejas', 'Working on it']);
  ws.cell('A1').bold(); ws.cell('B1').bold(); ws.cell('C1').bold();
  ws.cell('C2').useStyle(wb, 'Warning');
  ws.setComment('C2', 'Please confirm by Friday.\nBlocker: tax rate unknown.', { author: 'Tejas' });
  ws.setComment('B2', 'Owner since 2026-12-15', { author: 'System', showAuthor: false });
  ws.autoFit();
  writeFileSync(here('phase5-comments.xlsx'), wb.toUint8Array());
  console.log('Wrote phase5-comments.xlsx');
}

// ---- 4. HTML with <a href> → auto hyperlinks -----------------------------

{
  const html = `
    <table>
      <caption>Links</caption>
      <thead><tr><th>Name</th><th>Link</th></tr></thead>
      <tbody>
        <tr><td>Anthropic</td><td><a href="https://anthropic.com">Open</a></td></tr>
        <tr><td>Contact</td><td><a href="mailto:hi@example.com">Email</a></td></tr>
      </tbody>
    </table>`;
  const wb = htmlToWorkbook(html);
  writeFileSync(here('phase5-html-links.xlsx'), wb.toUint8Array());
  console.log('Wrote phase5-html-links.xlsx');
}

console.log('All Phase 5 files written to examples/output/');
