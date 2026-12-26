import { test } from 'node:test';
import assert from 'node:assert/strict';
import { detectType } from '../src/format/detect.js';
import { numberFormat, resolveFormat, PRESETS } from '../src/format/numFmt.js';
import { Workbook } from '../src/index.js';
import { readStoredZip } from './helpers.js';
import { dateToSerial } from '../src/utils/date.js';

const d = (s, opts) => detectType(s, opts);

test('plain numbers and separators', () => {
  assert.deepEqual(d('42'), { value: 42, numFmt: null, type: 'number' });
  assert.deepEqual(d('-3.5'), { value: -3.5, numFmt: null, type: 'number' });
  assert.deepEqual(d('52.50'), { value: 52.5, numFmt: '0.00', type: 'number' });
  assert.deepEqual(d('1,234'), { value: 1234, numFmt: '#,##0', type: 'number' });
  assert.deepEqual(d('1,234.50'), { value: 1234.5, numFmt: '#,##0.00', type: 'number' });
  assert.deepEqual(d('(1,234)'), { value: -1234, numFmt: '#,##0', type: 'number' });
  assert.equal(d('1.234,56', { decimalSeparator: ',' }).value, 1234.56);
  assert.equal(d('1 234 567').value, 1234567); // space grouping
  assert.equal(d('2.5e3').value, 2500);
});

test('indian lakh/crore grouping', () => {
  assert.deepEqual(d('1,25,000'), { value: 125000, numFmt: numberFormat.indian(0), type: 'number' });
  assert.equal(d('1,23,45,678').value, 12345678);
  assert.match(numberFormat.indian(0), /\[>=10000000\]/);
});

test('percentages', () => {
  assert.deepEqual(d('25%'), { value: 0.25, numFmt: '0%', type: 'number' });
  assert.deepEqual(d('12.5%'), { value: 0.125, numFmt: '0.0%', type: 'number' });
  assert.equal(d('100%').value, 1);
});

test('currencies', () => {
  const inr = d('₹1,250.50');
  assert.equal(inr.value, 1250.5);
  assert.equal(inr.type, 'number');
  assert.ok(inr.numFmt.includes('₹'));
  assert.equal(d('$1,000').value, 1000);
  assert.equal(d('1.000,00 €', { decimalSeparator: ',' }).value, 1000);
  assert.equal(d('Rs. 500').value, 500);
  assert.equal(d('INR 2,00,000').value, 200000);
  assert.ok(d('₹1,23,45,678').numFmt.includes('>=10000000'), 'indian currency grouping');
  assert.equal(d('-₹50').value, -50);
  assert.equal(d('(₹50)').value, -50);
});

test('dates in many shapes', () => {
  assert.deepEqual(d('2026-12-26').value, new Date(2026, 11, 26));
  assert.deepEqual(d('26/12/2026').value, new Date(2026, 11, 26));
  assert.deepEqual(d('12/26/2026', { dateOrder: 'MDY' }).value, new Date(2026, 11, 26));
  assert.deepEqual(d('05/06/2026').value, new Date(2026, 5, 5), 'DMY default');
  assert.deepEqual(d('05/06/2026', { dateOrder: 'MDY' }).value, new Date(2026, 4, 6));
  assert.deepEqual(d('13/01/2026').value, new Date(2026, 0, 13), 'day > 12 forces DMY');
  assert.deepEqual(d('26 Dec 2026').value, new Date(2026, 11, 26));
  assert.deepEqual(d('December 26, 2026').value, new Date(2026, 11, 26));
  assert.deepEqual(d('26-Dec-26').value, new Date(2026, 11, 26));
  assert.equal(d('2026-12-26').numFmt, PRESETS.date);

  const dt = d('2026-12-26 18:30');
  assert.deepEqual(dt.value, new Date(2026, 11, 26, 18, 30));
  assert.equal(dt.numFmt, PRESETS.datetime);
  assert.deepEqual(d('26/12/2026 6:30 PM').value, new Date(2026, 11, 26, 18, 30));

  assert.equal(d('31/02/2026').type, 'string', 'impossible date stays text');
  assert.equal(d('2026-13-01').type, 'string');
});

test('time-only values become day fractions', () => {
  const t = d('14:30');
  assert.equal(t.type, 'number');
  assert.ok(Math.abs(t.value - 14.5 / 24) < 1e-9);
  assert.equal(d('2:30 PM').value.toFixed(6), (14.5 / 24).toFixed(6));
});

test('booleans and text that must not be mangled', () => {
  assert.deepEqual(d('true'), { value: true, numFmt: null, type: 'boolean' });
  assert.deepEqual(d('FALSE').value, false);
  assert.deepEqual(d('00123'), { value: '00123', numFmt: '@', type: 'string' });
  assert.equal(d('+91 98765 43210').type, 'string', 'phone stays text');
  assert.equal(d('1234567890123456').type, 'string', '16 digits lose precision as number');
  assert.equal(d('hello').value, 'hello');
  assert.equal(d('').type, 'empty');
  assert.equal(d('  ').type, 'empty');
  assert.equal(d('12abc').value, '12abc');
});

test('detection can be turned off per option', () => {
  assert.equal(d('25%', { percentages: false }).type, 'string');
  assert.equal(d('26/12/2026', { dates: false }).type, 'string');
  assert.equal(d('$5', { currencies: false }).type, 'string');
});

test('numberFormat builders', () => {
  assert.equal(numberFormat.decimal(2), '#,##0.00');
  assert.equal(numberFormat.decimal(0, { thousands: false }), '0');
  assert.equal(numberFormat.percent(1), '0.0%');
  assert.equal(numberFormat.currency('$'), '"$"#,##0.00');
  assert.equal(numberFormat.currency('€', { position: 'suffix', decimals: 0 }), '#,##0 "€"');
  assert.equal(numberFormat.scientific(), '0.00E+00');
  assert.equal(numberFormat.fraction(2), '# ??/??');
  assert.throws(() => numberFormat.decimal(31), RangeError);
  assert.equal(resolveFormat('percent'), '0%');
  assert.equal(resolveFormat('#,##0'), '#,##0');
  assert.throws(() => resolveFormat('a;b;c;d;e'), /4 sections/);
});

test('setValue with detectTypes and explicit numFmt reach the file', () => {
  const wb = new Workbook({ detectTypes: true });
  const ws = wb.addSheet('S');
  ws.addRow(['₹1,250.50', '25%', '26/12/2026', '00123', 'plain']);
  ws.setValue('A2', 0.2, { numFmt: 'percent' });
  ws.setValue('B2', 1234.5, { numFmt: 'thousands2' });
  ws.setValue('C2', 'leave me', { numFmt: 'text' });

  const files = readStoredZip(wb.toUint8Array());
  const sheet = files.get('xl/worksheets/sheet1.xml');
  const styles = files.get('xl/styles.xml');

  // ₹ currency, percent, date and explicit formats all registered as custom/builtin numFmts.
  assert.match(styles, /formatCode="&quot;₹&quot;#,##0.00"/);
  assert.match(styles, /numFmtId="9"|formatCode="0%"/);
  assert.match(sheet, /<c r="A1" s="\d+"><v>1250.5<\/v><\/c>/);
  assert.match(sheet, /<c r="B1" s="\d+"><v>0.25<\/v><\/c>/);
  assert.match(sheet, new RegExp(`<c r="C1" s="\\d+"><v>${dateToSerial(new Date(2026, 11, 26))}</v></c>`));
  assert.match(sheet, /<c r="D1" s="\d+" t="s">/, '00123 kept as styled text');
  assert.match(sheet, /<c r="E1" t="s"><v>\d+<\/v><\/c>/, 'plain text has no style');
  assert.match(sheet, /<c r="A2" s="\d+"><v>0.2<\/v><\/c>/);
  assert.match(styles, /<numFmts count="\d+">/);
});

test('identical formats share one style index', () => {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  ws.setValue('A1', 1, { numFmt: 'thousands2' });
  ws.setValue('A2', 2, { numFmt: '#,##0.00' }); // same code as the preset
  ws.setValue('A3', 3, { numFmt: 'thousands2' });
  const styles = readStoredZip(wb.toUint8Array()).get('xl/styles.xml');
  const cellXfsCount = Number(/<cellXfs count="(\d+)"/.exec(styles)[1]);
  assert.equal(cellXfsCount, 2, 'default + one shared format');
});

test('1904 date system', () => {
  const wb = new Workbook({ date1904: true });
  wb.addSheet('S').setValue('A1', new Date(1904, 0, 1));
  const files = readStoredZip(wb.toUint8Array());
  assert.match(files.get('xl/workbook.xml'), /date1904="1"/);
  assert.match(files.get('xl/worksheets/sheet1.xml'), /<v>0<\/v>/);
});
