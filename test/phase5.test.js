// Phase 5 — formulas, defined names, hyperlinks, comments.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  Workbook, Formula, formula, Hyperlink, hyperlink, Comment, comment,
} from '../src/index.js';
import { readStoredZip } from './helpers.js';

function build(fn) {
  const wb = new Workbook();
  const ws = wb.addSheet('S1');
  fn(ws, wb);
  return readStoredZip(wb.toUint8Array());
}

test('plain formula with cached result', () => {
  const files = build((ws) => {
    ws.cell('A1').value = 10;
    ws.cell('A2').value = 20;
    ws.setFormula('A3', 'SUM(A1:A2)', 30);
  });
  const xml = files.get('xl/worksheets/sheet1.xml');
  assert.match(xml, /<c r="A3"[^>]*><f>SUM\(A1:A2\)<\/f><v>30<\/v><\/c>/);
});

test('formula without cached value still writes the <f> element', () => {
  const files = build((ws) => {
    ws.cell('A1').formula = 'TODAY()';
  });
  const xml = files.get('xl/worksheets/sheet1.xml');
  assert.match(xml, /<c r="A1"[^>]*><f>TODAY\(\)<\/f><\/c>/);
});

test('formula result keeps cell numFmt', () => {
  const files = build((ws) => {
    ws.cell('A1').value = 0.25;
    ws.cell('A2').setFormula('A1*2', 0.5).format('percent');
  });
  const xml = files.get('xl/worksheets/sheet1.xml');
  assert.match(xml, /<c r="A2" s="\d+"><f>A1\*2<\/f><v>0\.5<\/v><\/c>/);
});

test('shared formula emits ref on anchor and si on followers', () => {
  const files = build((ws) => {
    ws.cell('A1').value = 2;
    ws.cell('A2').value = 3;
    ws.cell('A3').value = 4;
    ws.sharedFormula('B1:B3', 'A1*2', { '0,0': 4, '1,0': 6, '2,0': 8 });
  });
  const xml = files.get('xl/worksheets/sheet1.xml');
  assert.match(xml, /<c r="B1"><f t="shared" ref="B1:B3" si="0">A1\*2<\/f><v>4<\/v><\/c>/);
  assert.match(xml, /<c r="B2"><f t="shared" si="0"\/><v>6<\/v><\/c>/);
});

test('array formula marks the range', () => {
  const files = build((ws) => {
    ws.arrayFormula('A1:A3', 'ROW(A1:A3)', [[1], [2], [3]]);
  });
  const xml = files.get('xl/worksheets/sheet1.xml');
  assert.match(xml, /<c r="A1"><f t="array" ref="A1:A3">ROW\(A1:A3\)<\/f><v>1<\/v><\/c>/);
  assert.match(xml, /<c r="A2"><v>2<\/v><\/c>/);
});

test('defined name reaches workbook.xml', () => {
  const wb = new Workbook();
  wb.addSheet('Data').cell('A1').value = 0.18;
  wb.defineName('TaxRate', 'Data!$A$1', { comment: 'GST 18%' });
  wb.defineName('LocalName', 'Data!$A$1', { sheet: 'Data' });
  const files = readStoredZip(wb.toUint8Array());
  const xml = files.get('xl/workbook.xml');
  assert.match(xml, /<definedName name="TaxRate" comment="GST 18%">Data!\$A\$1<\/definedName>/);
  assert.match(xml, /<definedName name="LocalName" localSheetId="0">Data!\$A\$1<\/definedName>/);
});

test('invalid defined name is rejected', () => {
  const wb = new Workbook();
  wb.addSheet('S');
  assert.throws(() => wb.defineName('1bad', 'S!$A$1'), /must start with/);
});

test('external hyperlink goes into sheet rels + <hyperlinks>', () => {
  const files = build((ws) => {
    ws.cell('A1').hyperlink('https://example.com', { tooltip: 'docs' });
    ws.cell('A2').hyperlink('mailto:a@b.com');
  });
  const xml = files.get('xl/worksheets/sheet1.xml');
  const rels = files.get('xl/worksheets/_rels/sheet1.xml.rels');
  assert.match(xml, /<hyperlink ref="A1" r:id="rId1" tooltip="docs"\/>/);
  assert.match(xml, /<hyperlink ref="A2" r:id="rId2"\/>/);
  assert.match(rels, /Target="https:\/\/example\.com" TargetMode="External"/);
  assert.match(rels, /Target="mailto:a@b\.com" TargetMode="External"/);
});

test('internal hyperlink has location attr, no rels row', () => {
  const files = build((ws, wb) => {
    wb.addSheet('Target').cell('B5').value = 'hi';
    ws.cell('A1').hyperlink('Target!B5', { display: 'Go' });
  });
  const xml = files.get('xl/worksheets/sheet1.xml');
  assert.match(xml, /<hyperlink ref="A1" location="Target!B5" display="Go"\/>/);
  // No external rels file for sheet 1.
  assert.equal(files.has('xl/worksheets/_rels/sheet1.xml.rels'), false);
});

test('hyperlink styles the cell blue + underline by default', () => {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  ws.cell('A1').value = 'click';
  ws.cell('A1').hyperlink('https://example.com');
  const files = readStoredZip(wb.toUint8Array());
  const styles = files.get('xl/styles.xml');
  // There should be a font with color FF0563C1 (ARGB).
  assert.match(styles, /FF0563C1/i);
});

test('comment writes comments part + VML + content type', () => {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  ws.cell('A1').value = 'needs review';
  ws.cell('A1').addComment('Please double-check.\nTax rate?', { author: 'Tejas' });
  const files = readStoredZip(wb.toUint8Array());
  const comments = files.get('xl/comments1.xml');
  const vml = files.get('xl/drawings/vmlDrawing1.vml');
  const sheet = files.get('xl/worksheets/sheet1.xml');
  const types = files.get('[Content_Types].xml');
  assert.ok(comments && vml);
  assert.match(comments, /<author>Tejas<\/author>/);
  assert.match(comments, /Please double-check/);
  assert.match(vml, /ObjectType="Note"/);
  assert.match(sheet, /<legacyDrawing r:id="rId1"\/>/);
  assert.match(types, /spreadsheetml\.comments\+xml/);
  assert.match(types, /Extension="vml"/);
});

test('Formula wrapper validates expression', () => {
  assert.throws(() => new Formula(''), /non-empty/);
  const f = formula('=SUM(A:A)');
  assert.equal(f.expression, 'SUM(A:A)');
});

test('Hyperlink classifier picks external vs internal', () => {
  assert.equal(new Hyperlink('https://x.com').kind, 'external');
  assert.equal(new Hyperlink('mailto:a@b').kind, 'external');
  assert.equal(new Hyperlink('www.foo.com').kind, 'external');
  assert.equal(new Hyperlink('Sheet1!A1').kind, 'internal');
  assert.equal(new Hyperlink('MyRange').kind, 'internal');
});

test('Comment accepts string and options', () => {
  const c = comment('Hi', { author: 'Me', width: 120 });
  assert.equal(c.text, 'Hi');
  assert.equal(c.author, 'Me');
  assert.equal(c.width, 120);
});

test('setLink / setComment fluent helpers on Worksheet', () => {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  ws.setLink('A1', 'https://example.com', { display: 'go' });
  ws.setComment('A2', 'hey', { author: 'Me' });
  assert.ok(ws.cell('A1').link);
  assert.ok(ws.cell('A2').comment);
});

test('html <a href> extracts into a working hyperlink', async () => {
  const { htmlToWorkbook } = await import('../src/index.js');
  const html = `<table><tr><td><a href="https://ex.com">Open</a></td></tr></table>`;
  const wb = htmlToWorkbook(html);
  const bytes = wb.toUint8Array();
  const files = readStoredZip(bytes);
  const xml = files.get('xl/worksheets/sheet1.xml');
  assert.match(xml, /<hyperlink ref="A1"/);
  assert.match(files.get('xl/worksheets/_rels/sheet1.xml.rels'), /https:\/\/ex\.com/);
});
