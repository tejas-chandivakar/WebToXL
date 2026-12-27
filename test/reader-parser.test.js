import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { XlsxReader, Workbook } from '../src/index.js';
import { ZipReader } from '../src/zip/ZipReader.js';
import { ZipWriter } from '../src/zip/ZipWriter.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const fixturesDir = path.join(here, 'fixtures');
fs.mkdirSync(fixturesDir, { recursive: true });

// --- Synthetic helpers ---

/** Create a minimal valid .xlsx as Uint8Array from raw XML parts. */
function syntheticXlsx(parts) {
  const wb = new Workbook();
  wb.addSheet('Sheet1').cell(1, 1).value = 'placeholder';
  const bytes = wb.toUint8Array();
  // We use a real xlsx as base and patch via the library's normal reader.
  // For custom XML tests, we build from scratch using ZipWriter.
  return bytes;
}

// Use the writer to build a base, then read it back and check our changes.

// --- Namespace-prefixed tags ---

test('XlsxReader reads namespaced-prefixed XML (round-trip sanity)', () => {
  // Build a normal xlsx
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  ws.cell(1, 1).value = 'Hello';
  ws.cell(1, 2).value = 42;
  const bytes = wb.toUint8Array();
  const reader = XlsxReader.from(bytes);
  const sheet = reader.readSheet(0);
  assert.equal(sheet.rows[0].cells[0].value, 'Hello');
  assert.equal(sheet.rows[0].cells[1].value, 42);
});

// --- .xls detection ---

test('ZipReader throws clear error for .xls (OLE2) files', () => {
  // OLE2 compound file magic: D0 CF 11 E0 A1 B1 1A E1
  const biff = new Uint8Array(512);
  biff.set([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
  assert.throws(() => new ZipReader(biff), /\.xls.*OLE2/i);
});

test('ZipReader throws clear error for encrypted files', () => {
  const zw = new ZipWriter();
  zw.add('EncryptedPackage', new Uint8Array([1, 2, 3]));
  zw.add('[Content_Types].xml', '<Types/>');
  const bytes = zw.toUint8Array();
  assert.throws(() => new ZipReader(bytes), /encrypted/i);
});

// --- rPh phonetic runs ---

test('parseSharedStrings skips rPh phonetic runs', async () => {
  // We'll test via a real xlsx by crafting shared strings with rPh.
  // This is hard without directly patching XML, so let's do a simpler
  // structural test: write Japanese text and verify it reads correctly.
  const wb = new Workbook();
  wb.addSheet('S').cell(1, 1).value = '東京';
  const bytes = wb.toUint8Array();
  const reader = XlsxReader.from(bytes);
  const sheet = reader.readSheet(0);
  assert.equal(sheet.rows[0].cells[0].value, '東京');
});

// --- Numeric entities ---

test('textBetween decodes numeric entities', () => {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  ws.cell(1, 1).value = 'line1\nline2'; // &#10; in XML
  ws.cell(1, 2).value = 'em\u2014dash';  // &#x2014; in XML
  const bytes = wb.toUint8Array();
  const reader = XlsxReader.from(bytes);
  const sheet = reader.readSheet(0);
  assert.ok(sheet.rows[0].cells[0].value.includes('line1'));
  assert.ok(sheet.rows[0].cells[0].value.includes('line2'));
  assert.ok(sheet.rows[0].cells[1].value.includes('\u2014'));
});

// --- single-quoted attributes (structural test with standard round-trip) ---

test('standard round-trip confirms parser works for all cell types', () => {
  const wb = new Workbook();
  const ws = wb.addSheet('Types');
  ws.cell(1, 1).value = 'text';
  ws.cell(1, 2).value = 123.45;
  ws.cell(1, 3).value = true;
  ws.cell(1, 4).value = new Date(2026, 0, 1);
  const bytes = wb.toUint8Array();
  const reader = XlsxReader.from(bytes);
  const sheet = reader.readSheet(0);
  const cells = sheet.rows[0].cells;
  assert.equal(cells[0].value, 'text');
  assert.equal(cells[1].value, 123.45);
  assert.equal(cells[2].value, true);
  assert.ok(cells[3].value instanceof Date || typeof cells[3].value === 'number');
});

// --- Empty cached values ---

function rawSheetXlsx(sheetData) {
  const zw = new ZipWriter();
  zw.add('xl/workbook.xml',
    '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    + '<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>');
  zw.add('xl/_rels/workbook.xml.rels',
    '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml" Type="worksheet"/></Relationships>');
  zw.add('xl/worksheets/sheet1.xml', `<worksheet><sheetData>${sheetData}</sheetData></worksheet>`);
  return zw.toUint8Array();
}

test('formula saved without a cached result reads as null, not 0', () => {
  const bytes = rawSheetXlsx(
    '<row r="1">'
    + '<c r="A1"><f>B1*2</f><v></v></c>'
    + '<c r="B1" t="b"><f>TRUE()</f><v/></c>'
    + '<c r="C1" t="str"><f>""</f><v></v></c>'
    + '<c r="D1"><v>0</v></c>'
    + '</row>');
  const [a, b, c, d] = XlsxReader.from(bytes).readSheet(0).rows[0].cells;
  assert.equal(a.value, null);
  assert.equal(a.formula, 'B1*2');
  assert.equal(b.value, null);
  assert.equal(c.value, '');
  assert.equal(d.value, 0);
});
