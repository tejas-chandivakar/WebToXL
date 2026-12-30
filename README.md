<p align="center">
  <img src="assets/banner.svg" alt="WebToXL — Turn any web data into Excel" width="100%"/>
</p>

<p align="center">
  <a href="https://github.com/tejas-chandivakar/WebToXL/blob/main/LICENSE"><img src="https://img.shields.io/badge/license-MIT-blue.svg" alt="MIT License"/></a>
  <img src="https://img.shields.io/badge/dependencies-0-brightgreen.svg" alt="Zero Dependencies"/>
  <img src="https://img.shields.io/badge/tests-301%20passed-brightgreen.svg" alt="301 Tests"/>
  <img src="https://img.shields.io/badge/node-%3E%3D18-6fbd59.svg" alt="Node >= 18"/>
  <img src="https://img.shields.io/badge/module-ESM-blue.svg" alt="ESM"/>
  <img src="https://img.shields.io/badge/spec-ECMA--376-orange.svg" alt="ECMA-376"/>
  <img src="https://img.shields.io/badge/phases-18%2F18-blueviolet.svg" alt="18 Phases Complete"/>
</p>

<p align="center">
  <b>Zero-dependency JavaScript library that writes <em>and reads</em> real <code>.xlsx</code> files<br/>in the browser, Node.js, Deno and Bun.</b>
</p>

<p align="center">
  Clean-room implementation of the Office Open XML (ECMA-376) format.<br/>
  No code from ExcelJS, SheetJS or any other library.
</p>

---

## Highlights

| | Feature | Description |
|---|---|---|
| **Write** | HTML, JSON, CSV, arrays | Any web data → real `.xlsx` with merged cells, types, styles |
| **Read** | `.xlsx` → objects, HTML, JSON | Parse Excel files in Node.js (sync) or browser (async) |
| **Style** | CSS → Excel | Fonts, fills, borders, alignment — from inline CSS or fluent API |
| **Format** | Smart type detection | `₹1,250.50`, `25%`, `26/12/2026` → real Excel values |
| **Formula** | 40+ functions | `SUM`, `IF`, `VLOOKUP`, custom functions, shared/array formulas |
| **Chart** | 7 chart types | Column, bar, line, pie, doughnut, area, scatter |
| **Image** | PNG, JPEG, GIF | Embed images with one-cell or two-cell anchors |
| **Protect** | Sheet & workbook | Password protection, locked cells |
| **Print** | Full page setup | Orientation, margins, headers/footers, page breaks |
| **UI** | Spreadsheet preview | Light/dark theme HTML preview with formula bar |
| **CLI** | `npx webtoxl` | Convert HTML/CSV/JSON from the command line |
| **Types** | TypeScript | Full `.d.ts` declarations included |

---

## Table of Contents

- [Quick Start](#quick-start)
- [Installation](#installation)
- [Writing Excel Files](#writing-excel-files)
  - [From HTML](#from-html)
  - [From JSON / Arrays](#from-json--arrays)
  - [From CSV](#from-csv)
- [Reading Excel Files](#reading-excel-files)
  - [Node.js](#nodejs)
  - [Browser](#browser)
- [Styling](#styling)
- [Number Formats & Type Detection](#number-formats--type-detection)
- [Formulas, Links & Notes](#formulas-links--notes)
- [Sheet Features](#sheet-features)
- [Conditional Formatting](#conditional-formatting)
- [Images](#images)
- [Charts](#charts)
- [Protection & Print Setup](#protection--print-setup)
- [Export Formats](#export-formats)
- [Formula Engine](#formula-engine)
- [Spreadsheet Preview](#spreadsheet-preview)
- [CLI](#cli)
- [API Reference](#api-reference)
- [Development](#development)
- [License](#license)

---

## Quick Start

```js
import { Workbook } from 'webtoxl';

const wb = new Workbook({ properties: { title: 'Grocery report' } });
const ws = wb.addSheet('Items');

ws.addRow(['Item', 'Qty', 'Price', 'In stock', 'Added on']);
ws.addRow(['Milk', 2, 52.5, true, new Date()]);
ws.setValue('A4', 'Unicode works too: ગુજરાતી, हिन्दी, العربية');

wb.download('report.xlsx');          // browser
// fs.writeFileSync('report.xlsx', wb.toUint8Array());   // Node.js
```

## Installation

```bash
npm install webtoxl
```

> **No dependencies to install.** WebToXL is a single package — zero `node_modules` bloat.

---

## Writing Excel Files

### From HTML

```js
import { htmlToWorkbook, htmlToXlsx } from 'webtoxl';

// A CSS selector (browser) or markup string (anywhere)
const wb = htmlToWorkbook('#salesTable');
wb.download('sales.xlsx');

// colspan/rowspan → merged cells, ₹/% → real values, multiple tables → sheets

// One-liner to bytes
const bytes = htmlToXlsx('<table><tr><td>₹1,250</td></tr></table>');
```

Per-cell control with `data-xl-*` attributes:

```html
<td data-xl-type="text">00123</td>        <!-- keep leading zeros -->
<td data-xl-value="42">forty-two</td>      <!-- store 42, show text -->
<td data-xl-format="0.00">7</td>           <!-- force a number format -->
<td data-xl-skip>internal note</td>        <!-- skip this cell -->
<table data-xl-sheet="Summary">...</table>  <!-- name the sheet -->
```

### From JSON / Arrays

```js
import { dataToWorkbook } from 'webtoxl';

dataToWorkbook(
  [{ item: 'Milk', qty: 2, price: 52.5 }],
  { columns: [{ key: 'price', header: 'Price', numFmt: 'currency' }] },
).download('items.xlsx');
```

### From CSV

```js
import { csvToWorkbook } from 'webtoxl';

csvToWorkbook('item,price\nMilk,₹52.50').toUint8Array();
```

---

## Reading Excel Files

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
// Each cell: { ref, value, formula, numFmt, kind }
// kind: 'date' | 'number' | 'percent' | 'currency' | 'text'
// Date serials → JS Date automatically (opt out: { dates: false })
```

### Browser

```js
import { XlsxReader } from 'webtoxl';

document.querySelector('#file').addEventListener('change', async (e) => {
  const bytes = new Uint8Array(await e.target.files[0].arrayBuffer());
  const reader = await XlsxReader.load(bytes); // async — no Node.js zlib needed

  const objects = reader.toObjects(0, {
    headerRow: 'auto',      // auto-detect the header row
    skipEmptyRows: true,
  });
  console.table(objects);
});
```

#### `toObjects()` options

| Option | Type | Default | Description |
|---|---|---|---|
| `headerRow` | `number \| 'auto'` | `1` | Row to use as header, or auto-detect |
| `range` | `string` | — | Restrict to a range like `'B2:D10'` |
| `skipEmptyRows` | `boolean` | `false` | Skip rows where every cell is null |
| `defval` | `any` | `undefined` | Default for missing cells |
| `dates` | `boolean` | `true` | Convert date serials to JS Date |

---

## Styling

```js
const ws = wb.addSheet('Report');

ws.addRow(['Region', 'Revenue']);
ws.cell('A1').bold().color('#1F4E78').fontSize(13);
ws.cell('B2').fill('#F3F6FC').border('thin');

// Named styles
ws.cell('A3').value = 'Pass';
ws.cell('A3').useStyle(wb, 'Good');

// Column/row sizing
ws.column('B', { width: 20 });
ws.row(1, { height: 24 });

// Banded rows
ws.banded({
  odd: '#F7FAFF', even: '#FFFFFF',
  header: { fill: '#2563EB', font: { color: '#FFFFFF', bold: true } },
});
```

**CSS → Excel:** Inline `style="..."` and `<style>` blocks are read automatically from HTML. In a browser, `getComputedStyle` captures inherited styles.

<details>
<summary><strong>Fluent API reference</strong></summary>

**Cell:** `bold()` `italic()` `strike()` `underline()` `color(css)` `fontName(name)` `fontSize(pt)` `font(spec)` `fill(css)` `border(spec)` `align(spec)` `wrap()` `rotate(deg)` `indent(n)` `useStyle(wb, name)` `format(preset)`

**Worksheet:** `column(col, opts)` `columns(arr)` `row(n, opts)` `autoFit()` `banded(spec)`

</details>

---

## Number Formats & Type Detection

```js
const wb = new Workbook({ detectTypes: true });
const ws = wb.addSheet('Sales');

ws.addRow(['₹1,250.50', '25%', '26/12/2026', '00123']);
// → 1250.5 (currency), 0.25 (percent), real date, "00123" (text)
```

Format builders: `decimal` `percent` `currency` `accounting` `indian` `scientific` `fraction`

Presets: `integer` `thousands` `percent` `percent2` `date` `datetime` `time` `text`

Options: `detectTypes` `decimalSeparator` `dateOrder` `dates` `currencies` `percentages` `booleans`

---

## Formulas, Links & Notes

```js
ws.setFormula('D2', 'B2*C2', 3750);                    // cached value
ws.sharedFormula('E2:E10', 'B2*C2', { '0,0': 3750 });  // shared
ws.arrayFormula('A20:A22', 'ROW(A20:A22)', [[20],[21],[22]]);

wb.defineName('TaxRate', 'Sales!$F$1', { comment: 'GST 18%' });

ws.cell('A4').hyperlink('https://example.com', { tooltip: 'Docs' });
ws.cell('A5').hyperlink('mailto:hi@example.com');
ws.cell('A6').hyperlink('Sales!D3', { display: 'Jump to total' });

ws.setComment('D3', 'Double-check this.\nTax rate?', { author: 'QA' });
```

---

## Sheet Features

```js
ws.freeze(1, 0);                        // freeze header row
ws.view({ showGridLines: false, zoomScale: 125 });
ws.tabColor('#FF6600');
ws.autoFilter('A1:F1');                  // dropdown arrows
ws.addTable('A1:F21', { name: 'Orders', style: 'TableStyleMedium2' });

// Data validation
ws.addValidation('E2:E100', { type: 'list', values: ['Low', 'Medium', 'High'] });
ws.addValidation('C2:C100', { type: 'decimal', operator: 'between', formula1: 0, formula2: 100000 });

// Grouping
ws.groupColumns(3, 5, { level: 1, collapsed: true });
ws.groupRows(10, 20, { level: 1 });

// Hidden sheet
wb.addSheet('BackupData').hide();
```

---

## Conditional Formatting

```js
// Cell value rules
ws.addConditionalFormat('B2:B100', {
  type: 'cellIs', operator: 'greaterThan', formula: '80',
  style: { font: { bold: true, color: 'FF006100' }, fill: 'FFC6EFCE' },
});

// Color scales, data bars, icon sets
ws.addConditionalFormat('C2:C100', {
  type: 'colorScale',
  min: { type: 'min', color: 'FFF8696B' },
  max: { type: 'max', color: 'FF63BE7B' },
});

ws.addConditionalFormat('D2:D100', { type: 'dataBar', color: 'FF638EC6' });
ws.addConditionalFormat('E2:E100', { type: 'iconSet', iconSet: '3TrafficLights1' });
```

<details>
<summary><strong>All rule types</strong></summary>

`cellIs` `colorScale` `dataBar` `iconSet` `top10` `aboveAverage` `duplicateValues` `uniqueValues` `containsText` `notContainsText` `beginsWith` `endsWith` `containsBlanks` `notContainsBlanks` `containsErrors` `notContainsErrors` `timePeriod` `expression`

</details>

---

## Images

```js
import { readFileSync } from 'node:fs';

ws.addImage(readFileSync('logo.png'), {
  from: { row: 1, col: 1 },
  width: 300, height: 100,
});

// Two-cell anchor (stretches to fill)
ws.addImage(logo, {
  from: { row: 5, col: 1 },
  to: { row: 20, col: 6 },
});
```

Supports PNG, JPEG, GIF. Type is auto-detected from magic bytes.

---

## Charts

```js
ws.addChart({
  type: 'column',       // bar, column, line, pie, doughnut, area, scatter
  title: 'Sales Report',
  from: { row: 1, col: 5 },
  to: { row: 15, col: 12 },
  series: [
    { name: 'Sheet1!$B$1', categories: 'Sheet1!$A$2:$A$7', values: 'Sheet1!$B$2:$B$7' },
  ],
  legend: 'bottom',
});
```

---

## Protection & Print Setup

```js
ws.protect({ password: 'secret', sheet: true });
wb.protect({ lockStructure: true });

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
```

---

## Export Formats

```js
import { toCsv, toTsv, toMarkdown, toJsonRecords, toHtmlTable } from 'webtoxl';

toCsv(ws);                              // CSV (with optional BOM)
toTsv(ws);                              // TSV
toMarkdown(ws);                         // Markdown table
toJsonRecords(ws);                      // [{ Name: 'Alice', Age: 30 }]
toHtmlTable(ws, { caption: 'People' }); // <table>...</table>
```

---

## Formula Engine

```js
import { FormulaEngine } from 'webtoxl';

const data = { '1,1': 10, '1,2': 20, '2,1': 30 };
const engine = new FormulaEngine((row, col) => data[`${row},${col}`] ?? null);

engine.calculate('=SUM(A1:B1)');       // 30
engine.calculate('=IF(A1>5,"big","small")'); // 'big'
engine.calculate('=VLOOKUP(10,A1:B2,2,FALSE)'); // 20

// Register custom functions
FormulaEngine.registerFunction('DOUBLE', (args) => args[0] * 2);
engine.calculate('=DOUBLE(21)');       // 42
```

**40+ built-in functions:** math, logical, string, lookup, info.

---

## Spreadsheet Preview

```js
import { SpreadsheetView } from 'webtoxl';

const view = new SpreadsheetView(wb);
writeFileSync('preview.html', view.toHTML());              // light theme
writeFileSync('dark.html', view.toHTML({ theme: 'dark' })); // dark theme
```

---

## CLI

```bash
npx webtoxl data.html output.xlsx
npx webtoxl report.csv output.xlsx
npx webtoxl data.json output.md
npx webtoxl data.html output.csv --bom
npx webtoxl --version
```

---

## API Reference

<details>
<summary><strong>Workbook</strong></summary>

| Method | Description |
|---|---|
| `new Workbook({ properties })` | Create with optional title, subject, creator, etc. |
| `addSheet(name?)` | Add a sheet (auto-named if omitted) |
| `getSheet(nameOrIndex)` | Get by name (case-insensitive) or 0-based index |
| `removeSheet(nameOrIndex)` | Remove a sheet |
| `sheets` | All sheets in tab order |
| `toUint8Array()` | Generate `.xlsx` bytes |
| `toBlob()` | Blob with Excel MIME type |
| `download(fileName)` | Trigger browser download |
| `toBlobAsync()` | Async blob (browser, compressed) |
| `downloadAsync(fileName)` | Async browser download (compressed) |
| `protect(opts)` | Workbook-level protection |
| `defineName(name, formula, opts)` | Named ranges |

</details>

<details>
<summary><strong>Worksheet</strong></summary>

| Method | Description |
|---|---|
| `cell(ref)` / `cell(row, col)` | Get or create a cell |
| `setValue(ref, value, opts)` | Set a value with optional format |
| `getValue(ref)` | Read without creating |
| `addRow(values, opts)` | Append a row |
| `addRows(rows)` | Append multiple rows |
| `setFormula(ref, expr, cached)` | Set a formula |
| `freeze(rows, cols)` | Freeze panes |
| `autoFilter(range)` | Auto filter |
| `addTable(range, opts)` | Excel Table |
| `addValidation(sqref, spec)` | Data validation |
| `addConditionalFormat(sqref, rule)` | Conditional formatting |
| `addImage(buffer, opts)` | Embed an image |
| `addChart(spec)` | Add a chart |
| `protect(opts)` | Sheet protection |
| `pageSetup(opts)` | Print setup |

</details>

<details>
<summary><strong>XlsxReader</strong></summary>

| Method | Description |
|---|---|
| `XlsxReader.from(bytes)` | Sync reader (Node.js) |
| `XlsxReader.load(bytes)` | Async reader (browser + Node.js) |
| `sheetNames` | Sheet name array |
| `readSheet(nameOrIndex)` | Parsed rows, merges, dimensions |
| `toJSON(nameOrIndex)` | `{ A1: value, ... }` |
| `toObjects(nameOrIndex, opts)` | `[{ Header: value }]` |
| `toHTML(nameOrIndex)` | HTML table string |
| `detectHeaderRow(nameOrIndex)` | Auto-detect header row number |

</details>

<details>
<summary><strong>Values</strong></summary>

| JavaScript | Excel |
|---|---|
| `string` | Text (shared, de-duplicated) |
| `number` | Number; `NaN`/`Infinity` → `#NUM!` |
| `boolean` | TRUE / FALSE |
| `Date` | Date or date-time (1900 system) |
| `bigint` | Number, or text beyond 15-digit precision |
| `CellError('#N/A')` | Excel error value |
| `null` / `undefined` | Empty cell |

</details>

---

## Development

```bash
npm test          # 301 tests, node:test suite
npm run example   # writes examples/output/basic.xlsx
```

---

## License

[MIT](LICENSE) &copy; WebToXL contributors
