# WebToXL

**Turn any web data into Excel.**

WebToXL is a zero-dependency JavaScript library that writes real `.xlsx` files
in the browser, Node.js, Deno and Bun. It is a clean-room implementation of the
Office Open XML (ECMA-376) format.

> Status: **Phase 2 of 17** done (core writer + data types & number formats).
> HTML tables, styling, formulas, charts and more are on the way.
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

## Development

```bash
npm test          # node:test suite, no dependencies
npm run example   # writes examples/output/basic.xlsx
```

## License

MIT
