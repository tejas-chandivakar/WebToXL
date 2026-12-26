# WebToXL

**Turn any web data into Excel.**

WebToXL is a zero-dependency JavaScript library that writes real `.xlsx` files
in the browser, Node.js, Deno and Bun. It is a clean-room implementation of the
Office Open XML (ECMA-376) format.

> Status: **Phase 1 of 17** (core XLSX writer). HTML tables, styling, formulas,
> charts and more are on the way. See [ROADMAP.md](ROADMAP.md).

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

## Development

```bash
npm test          # node:test suite, no dependencies
npm run example   # writes examples/output/basic.xlsx
```

## License

MIT
