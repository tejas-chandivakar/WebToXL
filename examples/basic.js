// Run: npm run example  →  examples/output/basic.xlsx
import { writeFileSync, mkdirSync } from 'node:fs';
import { Workbook, CellError } from '../src/index.js';

const wb = new Workbook({
  properties: { title: 'Grocery report', creator: 'WebToXL', company: 'WebToXL demo' },
});

const items = wb.addSheet('Items');
items.addRow(['Item', 'Qty', 'Price', 'In stock', 'Added on']);
items.addRows([
  ['Milk', 2, 52.5, true, new Date(2026, 11, 20)],
  ['Eggs', 12, 6.25, true, new Date(2026, 11, 21, 9, 30)],
  ['Rice (5 kg)', 1, 389, false, new Date(2026, 11, 22)],
  ['ગુજરાતી ચા', 3, 120, true, new Date(2026, 11, 23)],
]);
items.setValue('A7', 'Not available');
items.setValue('C7', new CellError('#N/A'));

const notes = wb.addSheet('Notes');
notes.setValue('A1', 'Line one\nLine two');
notes.setValue('A2', '  leading spaces kept');
notes.setValue('B3', 'Emoji 😀 and symbols < > & "');

mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
const out = new URL('./output/basic.xlsx', import.meta.url);
writeFileSync(out, wb.toUint8Array());
console.log('Written', out.pathname);
