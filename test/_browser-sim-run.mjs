// Runs under `node --conditions=browser`, so `#zlib` resolves to the
// null-exports shim and node:zlib is unavailable.
import { Workbook, XlsxReader } from '../src/index.js';
import { hasSyncInflate } from '../src/zip/ZipReader.js';

function fail(msg) {
  process.stderr.write(`FAIL: ${msg}\n`);
  process.exit(1);
}

if (hasSyncInflate) fail('expected hasSyncInflate to be false with --conditions=browser');

// Writing: sync path returns stored (uncompressed) entries because deflateSync
// is null; async path must compress through CompressionStream.
const wb = new Workbook();
const ws = wb.addSheet('Sheet1');
ws.cell(1, 1).value = 'Hello';
ws.cell(1, 2).value = 42;
ws.cell(2, 1).value = 'World';
ws.cell(2, 2).value = 3.14159;
ws.cell(3, 1).value = 'મહત્વ';
ws.cell(3, 2).value = true;

const bytes = await wb.toUint8ArrayAsync();
if (!(bytes instanceof Uint8Array) || bytes.length < 500) fail(`tiny output: ${bytes?.length}`);

// Reading via load() must go through DecompressionStream.
try {
  XlsxReader.from(bytes);
  fail('XlsxReader.from() should throw in browser mode');
} catch (e) {
  if (!/XlsxReader\.load/.test(e.message)) fail(`unexpected error: ${e.message}`);
}

const reader = await XlsxReader.load(bytes);
const names = reader.sheetNames;
if (names.length !== 1 || names[0] !== 'Sheet1') fail(`sheetNames: ${JSON.stringify(names)}`);

const sheet = reader.readSheet(0);
const map = {};
for (const row of sheet.rows) for (const c of row.cells) map[c.ref] = c.value;

if (map.A1 !== 'Hello') fail(`A1: ${map.A1}`);
if (map.B1 !== 42) fail(`B1: ${map.B1}`);
if (map.A2 !== 'World') fail(`A2: ${map.A2}`);
if (Math.abs(map.B2 - 3.14159) > 1e-9) fail(`B2: ${map.B2}`);
if (map.A3 !== 'મહત્વ') fail(`A3: ${map.A3}`);
if (map.B3 !== true) fail(`B3: ${map.B3}`);

process.stdout.write('PASS\n');
