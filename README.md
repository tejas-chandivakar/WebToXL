# WebToXL

**Turn any web data into Excel.**

WebToXL is a zero-dependency JavaScript library that writes real `.xlsx` files
in the browser, Node.js, Deno and Bun. It is a clean-room implementation of the
Office Open XML (ECMA-376) format.

> **v1.0.0** — 18 phases complete. Zero dependencies, plain ESM.
> Writer, reader (Node + browser), formula engine, spreadsheet UI, CLI, TypeScript types.
> 301 tests, openpyxl + Excel COM verified.
> See [ROADMAP.md](ROADMAP.md).

## Quick start

```js
import { Workbook } from 'webtoxl';

const wb = new Workbook({ properties: { title: 'Grocery report' } });
const ws = wb.addSheet('Items');

ws.addRow(['Item', 'Qty', 'Price', 'In stock', 'Added on']);
ws.addRow(['Milk', 2, 52.5, true, new Date()]);
ws.setValue('A4', 'ગુજરાતી text works too');

wb.download('report.xlsx');          // browser
// fs.writeFileSync('report.xlsx', wb.toUint8Array());   // Node.js
```

## API (Phase 1)

### `new Workbook({ properties })`
`properties`: `title`, `subject`, `creator`, `keywords`, `description`, `company`, `created`, `modified`.

| Method | Description |
|---|---|
| `addSheet(name?)` | Adds a sheet (`Sheet1`, `Sheet2`… when no name). Names follow Excel rules. |
| `getSheet(nameOrIndex)` | Case-insensitive name or 0-based index. |
| `removeSheet(nameOrIndex)` | Removes a sheet. |
| `sheets` | Sheets in tab order. |
| `toUint8Array()` | The `.xlsx` bytes. Works everywhere. |
| `toBlob()` | A `Blob` with the Excel MIME type. |
| `download(fileName)` | Browser download. |

### `Worksheet`
| Method | Description |
|---|---|
| `cell('B3')` / `cell(row, col)` | Gets or creates a cell. `cell.value = 5` |
| `setValue('B3', v)` / `setValue(row, col, v)` | Sets a value. |
| `getValue('B3')` | Reads a value without creating the cell. |
| `addRow(values, { startColumn })` | Appends a row below the last used row. |
| `addRows(rows)` | Appends several rows. |
| `rename(name)`, `rowCount`, `columnCount`, `dimensions` | |

### Values
| JavaScript | Excel |
|---|---|
| `string` | Text (shared, de-duplicated; up to 32,767 chars) |
| `number` | Number; `NaN` / `Infinity` become `#NUM!` |
| `boolean` | TRUE / FALSE |
| `Date` | Date or date-time (1900 system); column widened automatically |
| `bigint` | Number, or text beyond 15-digit precision |
| `new CellError('#N/A')` | Excel error value |
| `null` / `undefined` | Empty cell |

## Type detection and number formats (Phase 2)

Let WebToXL read text the way a person does — currencies, percentages and dates
become real Excel values with the right format:

```js
import { Workbook, numberFormat } from 'webtoxl';

const wb = new Workbook({ detectTypes: true });   // on for the whole workbook
const ws = wb.addSheet('Sales');

ws.addRow(['₹1,250.50', '25%', '26/12/2026', '00123']);
// → 1250.5 (₹ currency), 0.25 (percent), a real date, and "00123" kept as text

// Or set a format yourself (preset name or Excel code):
ws.setValue('A3', 0.1875, { numFmt: 'percent2' });        // 18.75%
ws.setValue('B3', 1234.5, { numFmt: numberFormat.currency('$') });
ws.setValue('C3', 12345678, { numFmt: numberFormat.indian(0) }); // 1,23,45,678
```

Options (on the `Workbook`, or per `setValue` / `addRow` call): `detectTypes`,
`decimalSeparator` (`.`/`,`), `dateOrder` (`DMY`/`MDY`/`YMD`), and per-type
switches `dates`, `currencies`, `percentages`, `booleans`.

Format builders in `numberFormat`: `decimal`, `percent`, `currency`,
`accounting`, `indian`, `scientific`, `fraction`. Presets by name: `integer`,
`thousands`, `thousands2`, `percent`, `percent2`, `date`, `datetime`, `time`,
`text`, and more.

## HTML, JSON and CSV input (Phase 3)

```js
import { htmlToWorkbook, htmlToXlsx, dataToWorkbook, csvToWorkbook } from 'webtoxl';

// An HTML table (a CSS selector in the browser, or a markup string anywhere):
const wb = htmlToWorkbook('#salesTable');   // or htmlToWorkbook('<table>…</table>')
wb.download('sales.xlsx');

// colspan / rowspan become merged cells; ₹, %, and dates become real values;
// several <table>s become several sheets (named by <caption> or data-xl-sheet).

// One-liner to bytes:
const bytes = htmlToXlsx('<table><tr><td>₹1,250</td></tr></table>');

// Array of objects → sheet (header from keys, or give columns):
dataToWorkbook(
  [{ item: 'Milk', qty: 2, price: 52.5 }],
  { columns: [{ key: 'price', header: 'Price', numFmt: 'currency' }] },
).download('items.xlsx');

// CSV / TSV text (auto delimiter, quotes, BOM):
csvToWorkbook('item,price\nMilk,₹52.50').toUint8Array();
```

Per-cell control in HTML with `data-xl-*` attributes:

```html
<td data-xl-type="text">00123</td>        <!-- keep leading zeros -->
<td data-xl-value="42">forty-two</td>      <!-- store 42, ignore the text -->
<td data-xl-format="0.00">7</td>           <!-- force a number format -->
<td data-xl-skip>note</td>                 <!-- leave this cell out -->
<tr data-xl-skip>…</tr>                     <!-- leave the whole row out -->
<table data-xl-sheet="Summary">…           <!-- name the sheet -->
```

## Development

```bash
npm test          # node:test suite, no dependencies
npm run example   # writes examples/output/basic.xlsx
```

## License

MIT

## Styling (Phase 4)

Every cell has a fluent styling API and a CSS reader fed by the HTML path.

```js
import { Workbook, htmlToWorkbook } from 'webtoxl';

const wb = new Workbook();
const ws = wb.addSheet('Report');

ws.addRow(['Region', 'Revenue']);
ws.cell('A1').bold().color('#1F4E78').fontSize(13);
ws.cell('B1').bold().align('center');

ws.addRow(['North', 12345678]);
ws.cell('B2').format('indian');                 // ₹1,23,45,678
ws.cell('B2').fill('#F3F6FC').border('thin');

// Built-in named styles (Excel's Good/Bad/Neutral/Accent1..6/Heading1..4)
ws.cell('A3').value = 'Pass'; ws.cell('A3').useStyle(wb, 'Good');
ws.cell('A4').value = 'Fail'; ws.cell('A4').useStyle(wb, 'Bad');

ws.column('B', { width: 20 });
ws.row(1, { height: 24 });
ws.banded({ odd: '#F7FAFF', even: '#FFFFFF', header: { fill:'#2563EB', font:{ color:'#FFFFFF', bold:true } } });
```

### CSS → Excel from HTML

Inline `style="…"` and `<style>` blocks (tag, `.class`, `#id` selectors) are
read automatically. In a browser `getComputedStyle` is used, so inherited
colors and fonts come through as Excel sees them.

```html
<style>
  thead th { background:#1F4E78; color:#fff; font-weight:bold; text-align:center; }
  td.money { color:#006100; text-align:right; }
</style>
<table>
  <thead><tr><th>Item</th><th>Amount</th></tr></thead>
  <tbody>
    <tr><td>Rice</td><td class="money">₹1,250</td></tr>
  </tbody>
</table>
```
```js
const wb = htmlToWorkbook(htmlAbove);  // header fill, font, colors — all preserved
```

### Fluent helpers on Cell
`bold()` · `italic()` · `strike()` · `underline(kind?)` · `color(css)` · `fontName(name)` · `fontSize(pt)` · `font(spec)` · `fill(cssOrSpec)` · `border(sideOrSpec)` · `align(spec)` · `wrap()` · `rotate(deg)` · `indent(n)` · `useStyle(wb, name)` · `format(preset|code)` · `style = …`.

### Worksheet helpers
`column(col, {width, hidden, style})` · `columns(array|map)` · `row(n, {height, hidden, style})` · `autoFit(opts?)` · `banded(spec)`.

## Formulas, links and notes (Phase 5)

```js
import { Workbook, formula, hyperlink, comment } from 'webtoxl';

const wb = new Workbook();
const ws = wb.addSheet('Sales');
ws.addRow(['Item', 'Price', 'Qty', 'Total']);
ws.addRow(['Rice', 1250, 3]);
ws.setFormula('D2', 'B2*C2', 3750);               // =B2*C2, cached 3750
ws.setFormula('D3', 'SUM(D2:D2)', 3750);

// Shared formulas: one definition, many cells
ws.sharedFormula('E2:E10', 'B2*C2', { '0,0': 3750 /* ... */ });

// Array formulas
ws.arrayFormula('A20:A22', 'ROW(A20:A22)', [[20], [21], [22]]);

// Named ranges — workbook-scoped by default, worksheet-scoped on request
wb.defineName('TaxRate', 'Sales!$F$1', { comment: 'GST 18%' });
wb.defineName('Local',  'Sales!$A$1', { sheet: 'Sales' });

// Hyperlinks: URL, mailto:, tel:, file:, "Sheet!A1", or a defined name
ws.cell('A4').hyperlink('https://example.com', { tooltip: 'Docs' });
ws.cell('A5').hyperlink('mailto:hi@example.com');
ws.cell('A6').hyperlink('Sales!D3', { display: 'Jump to total' });

// Notes (yellow sticky comments)
ws.setComment('D3', 'Please double-check.\nTax rate?', { author: 'Tejas' });
```

### Cell helpers
`setFormula(expr, cached?)` · `formula = (string|Formula)` · `hyperlink(target, {display, tooltip})` · `link = …` · `addComment(text, {author, width, height})` · `comment = …`.

### Worksheet helpers
`setFormula(ref, expr, cached?)` · `sharedFormula(range, expr, results)` · `arrayFormula(range, expr, results)` · `setLink(ref, target, opts)` · `setComment(ref, text, opts)`.

### Workbook helpers
`defineName(name, formula, {sheet, comment, hidden})` · `definedNames`.

## Sheet features and data tools (Phase 6)

```js
import { Workbook } from 'webtoxl';

const wb = new Workbook();
const ws = wb.addSheet('Dashboard');

// Freeze panes — header row stays visible while scrolling
ws.freeze(1, 0);

// View flags
ws.view({ showGridLines: false, zoomScale: 125, rightToLeft: false });

// Tab color
ws.tabColor('#FF6600');

// Auto filter (dropdown arrows on header)
ws.autoFilter('A1:F1');

// Excel Table (ListObject) with auto-filter and styling
ws.addTable('A1:F21', { name: 'Orders', style: 'TableStyleMedium2' });

// Data validation — dropdown list
ws.addValidation('E2:E100', { type: 'list', values: ['Low', 'Medium', 'High'] });

// Data validation — numeric range
ws.addValidation('C2:C100', { type: 'decimal', operator: 'between', formula1: 0, formula2: 100000 });

// Column / row grouping (outlining)
ws.groupColumns(3, 5, { level: 1, collapsed: true });
ws.groupRows(10, 20, { level: 1 });

// Hidden sheet
const backup = wb.addSheet('BackupData');
backup.hide();
```

### Worksheet helpers
`freeze(rows, cols)` · `split(x, y)` · `view(flags)` · `tabColor(css)` · `hide()` · `autoFilter(range)` · `addTable(range, opts)` · `addValidation(sqref, spec)` · `groupColumns(min, max, opts)` · `groupRows(min, max, opts)`.

## Conditional formatting (Phase 7)

```js
// Cell value rules — highlight scores > 80 green, < 50 red
ws.addConditionalFormat('B2:B100', {
  type: 'cellIs', operator: 'greaterThan', formula: '80',
  style: { font: { bold: true, color: 'FF006100' }, fill: 'FFC6EFCE' },
});

// 2-color gradient (red → green)
ws.addConditionalFormat('C2:C100', {
  type: 'colorScale',
  min: { type: 'min', color: 'FFF8696B' },
  max: { type: 'max', color: 'FF63BE7B' },
});

// Data bars
ws.addConditionalFormat('D2:D100', { type: 'dataBar', color: 'FF638EC6' });

// Icon sets (3 traffic lights)
ws.addConditionalFormat('E2:E100', {
  type: 'iconSet', iconSet: '3TrafficLights1',
});

// Top N / bottom N
ws.addConditionalFormat('B2:B100', {
  type: 'top10', rank: 5, style: { fill: 'FFFFFF00' },
});

// Duplicates
ws.addConditionalFormat('A2:A100', {
  type: 'duplicateValues', style: { fill: 'FFFFC7CE' },
});

// Text contains
ws.addConditionalFormat('F2:F100', {
  type: 'containsText', text: 'Fail',
  style: { font: { color: 'FF9C0006' }, fill: 'FFFFC7CE' },
});

// Formula-based rule
ws.addConditionalFormat('A2:F100', {
  type: 'expression', formula: '$B2>90',
  style: { font: { bold: true } },
});
```

**Rule types:** `cellIs` · `colorScale` · `dataBar` · `iconSet` · `top10` · `aboveAverage` · `duplicateValues` · `uniqueValues` · `containsText` · `notContainsText` · `beginsWith` · `endsWith` · `containsBlanks` · `notContainsBlanks` · `containsErrors` · `notContainsErrors` · `timePeriod` · `expression`.

**Style** accepts `{ font, fill, border, numFmt }` as differential formatting (dxf).

## Images (Phase 8)

```js
import { readFileSync } from 'node:fs';

// From file
const logo = readFileSync('logo.png');
ws.addImage(logo, {
  from: { row: 1, col: 1 },
  width: 300,                // pixels
  height: 100,
});

// Two-cell anchor (stretches to fill)
ws.addImage(logo, {
  from: { row: 5, col: 1 },
  to: { row: 20, col: 6 },
});

// JPEG with explicit type
ws.addImage(jpegBuffer, {
  type: 'jpeg',
  from: { row: 1, col: 4 },
  width: 200, height: 150,
});
```

Supports PNG, JPEG and GIF. Type is auto-detected from magic bytes or set with `type`.

## Charts (Phase 9)

```js
ws.addChart({
  type: 'column',       // bar, column, line, pie, doughnut, area, scatter
  title: 'Sales Report',
  from: { row: 1, col: 5 },
  to: { row: 15, col: 12 },
  series: [
    { name: 'Sheet1!$B$1', categories: 'Sheet1!$A$2:$A$7', values: 'Sheet1!$B$2:$B$7' },
    { name: 'Sheet1!$C$1', categories: 'Sheet1!$A$2:$A$7', values: 'Sheet1!$C$2:$C$7' },
  ],
  legend: 'bottom',     // top, bottom, left, right, none
});
```

**Chart types:** `bar` · `column` · `line` · `pie` · `doughnut` · `area` · `scatter`.

## Protection (Phase 10)

```js
// Sheet protection
ws.protect({ password: 'secret', sheet: true });

// Workbook protection
wb.protect({ lockStructure: true });
```

## Print setup (Phase 10)

```js
ws.pageSetup({
  orientation: 'landscape',
  paperSize: 1,
  fitToWidth: 1, fitToHeight: 0,
  margins: { left: 0.5, right: 0.5, top: 1, bottom: 1 },
});

ws.headerFooter({
  oddHeader: '&CReport Title',
  oddFooter: '&LConfidential&CPage &P of &N&R&D',
});

ws.printArea('Sheet1!$A$1:$D$50');
ws.printTitles({ rows: '$1:$1' });
ws.addRowPageBreak(26);
ws.addColPageBreak('D');
```

## Reading XLSX files (Phase 12 + 18)

### Node.js

```js
import { XlsxReader } from 'webtoxl';
import { readFileSync } from 'node:fs';

const bytes = readFileSync('data.xlsx');
const reader = XlsxReader.from(new Uint8Array(bytes));

reader.sheetNames;        // ['Sheet1', 'Sheet2']
reader.toJSON();          // [{ A1: 'Name', B1: 42 }, ...]
reader.toObjects();       // [{ Name: 'Alice', Age: 30 }, ...]
reader.toHTML();          // '<table>...'

const sheet = reader.readSheet('Sheet1');
// { rows, merges, maxRow, maxCol }
// Each cell has: ref, value, formula, numFmt, kind ('date'|'number'|'percent'|'currency'|…)
// Date serials are automatically converted to JS Date objects (opt out with { dates: false })
```

### Browser (via `<input type="file">`)

```js
import { XlsxReader } from 'webtoxl';

document.querySelector('#file').addEventListener('change', async (e) => {
  const bytes = new Uint8Array(await e.target.files[0].arrayBuffer());
  const reader = await XlsxReader.load(bytes); // async — no Node.js zlib needed

  const objects = reader.toObjects(0, {
    headerRow: 'auto',    // auto-detect the header row
    skipEmptyRows: true,
  });
  console.table(objects);
});
```

### `toObjects()` options

| Option | Type | Default | Description |
|---|---|---|---|
| `headerRow` | `number \| 'auto'` | `1` | Row number to use as header, or `'auto'` to detect it |
| `range` | `string` | — | Restrict to a range like `'B2:D10'` |
| `skipEmptyRows` | `boolean` | `false` | Skip rows where every cell is null |
| `defval` | `any` | `undefined` | Default value for missing cells |
| `dates` | `boolean` | `true` | Convert date serials to JS Date objects |

## Export formats (Phase 13)

```js
import { Workbook, toCsv, toTsv, toMarkdown, toJsonRecords, toHtmlTable } from 'webtoxl';

const wb = new Workbook();
const ws = wb.addSheet('S');
ws.addRow(['Name', 'Age']); ws.addRow(['Alice', 30]);

toCsv(ws);                  // 'Name,Age\r\nAlice,30'
toCsv(ws, { bom: true });   // with UTF-8 BOM
toTsv(ws);                  // tab-separated
toMarkdown(ws);              // '| Name | Age |\n| --- | --- |\n...'
toJsonRecords(ws);           // [{ Name: 'Alice', Age: 30 }]
toHtmlTable(ws, { caption: 'People' }); // '<table>...'
```

## Formula engine (Phase 14)

```js
import { FormulaEngine } from 'webtoxl';

const data = { '1,1': 10, '1,2': 20, '2,1': 30 };
const engine = new FormulaEngine((row, col) => data[`${row},${col}`] ?? null);

engine.calculate('=SUM(A1:B1)');       // 30
engine.calculate('=IF(A1>5,"big","small")'); // 'big'
engine.calculate('=VLOOKUP(10,A1:B2,2,FALSE)'); // 20

FormulaEngine.registerFunction('DOUBLE', (args) => args[0] * 2);
engine.calculate('=DOUBLE(21)');       // 42
FormulaEngine.functions;               // ['SUM', 'AVERAGE', ...]
```

## Spreadsheet preview (Phase 15)

```js
import { Workbook, SpreadsheetView } from 'webtoxl';
import { writeFileSync } from 'node:fs';

const wb = new Workbook();
wb.addSheet('Sales').addRow(['Product', 'Revenue']);
const view = new SpreadsheetView(wb);

writeFileSync('preview.html', view.toHTML());              // light theme
writeFileSync('dark.html', view.toHTML({ theme: 'dark' })); // dark theme
view.toJSON();              // { rows: [...], sheetName, merges }
view.activeSheet = 1;       // switch sheets
```

## CLI (Phase 16)

```bash
npx webtoxl data.html output.xlsx
npx webtoxl report.csv output.xlsx
npx webtoxl data.json output.md
npx webtoxl data.html output.csv --bom
npx webtoxl --version
```

TypeScript types are included via `types/index.d.ts`.
