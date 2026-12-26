import { test } from 'node:test';
import assert from 'node:assert/strict';
import { crc32 } from '../src/zip/crc32.js';
import { columnToLetters, lettersToColumn, encodeCell, decodeCell } from '../src/utils/cellRef.js';
import { dateToSerial } from '../src/utils/date.js';
import { escapeXml, textElement } from '../src/xlsx/xml.js';

test('crc32 matches the standard check value', () => {
  assert.equal(crc32(new TextEncoder().encode('123456789')), 0xcbf43926);
  assert.equal(crc32(new Uint8Array(0)), 0);
});

test('column letters round-trip', () => {
  const cases = [[1, 'A'], [26, 'Z'], [27, 'AA'], [52, 'AZ'], [53, 'BA'], [702, 'ZZ'], [703, 'AAA'], [16384, 'XFD']];
  for (const [n, s] of cases) {
    assert.equal(columnToLetters(n), s);
    assert.equal(lettersToColumn(s), n);
  }
  assert.equal(lettersToColumn('xfd'), 16384);
  assert.throws(() => columnToLetters(0), RangeError);
  assert.throws(() => columnToLetters(16385), RangeError);
  assert.throws(() => lettersToColumn('XFE'), RangeError);
});

test('cell references', () => {
  assert.equal(encodeCell(1, 1), 'A1');
  assert.equal(encodeCell(1048576, 16384), 'XFD1048576');
  assert.deepEqual(decodeCell('B3'), { row: 3, col: 2 });
  assert.deepEqual(decodeCell('$c$10'), { row: 10, col: 3 });
  assert.throws(() => decodeCell('A0'), RangeError);
  assert.throws(() => decodeCell('A1048577'), RangeError);
  assert.throws(() => decodeCell('1A'), RangeError);
});

test('Excel 1900 date serials, including the leap-year bug', () => {
  assert.equal(dateToSerial(new Date(1900, 0, 1)), 1);
  assert.equal(dateToSerial(new Date(1900, 1, 28)), 59);
  assert.equal(dateToSerial(new Date(1900, 2, 1)), 61);
  assert.equal(dateToSerial(new Date(2026, 11, 26)), 46382);
  assert.equal(dateToSerial(new Date(2026, 11, 26, 12, 0, 0)), 46382.5);
  assert.equal(dateToSerial(new Date(9999, 11, 31)), 2958465);
  assert.equal(dateToSerial(new Date(1899, 11, 31)), null);
  assert.equal(dateToSerial(new Date(NaN)), null);
});

test('XML escaping removes characters XML cannot hold', () => {
  assert.equal(escapeXml('a & b < c > "d"'), 'a &amp; b &lt; c &gt; &quot;d&quot;');
  assert.equal(escapeXml('x\u0000\u0007y\uFFFE'), 'xy');
  assert.equal(escapeXml('lone \uD800 surrogate'), 'lone  surrogate');
  assert.equal(escapeXml('ગુજરાતી 😀'), 'ગુજરાતી 😀');
  assert.equal(textElement('plain'), '<t>plain</t>');
  assert.equal(textElement(' padded'), '<t xml:space="preserve"> padded</t>');
  assert.equal(textElement('two\nlines'), '<t xml:space="preserve">two\nlines</t>');
});
