import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/index.js';
import { allXmlText } from './helpers.js';

function xlsxText(wb) {
  return allXmlText(wb);
}

describe('Phase 10 – Protection & Print', () => {

  // --- Sheet protection ---
  it('sheet protection emits sheetProtection element', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.protect();
    const text = xlsxText(wb);
    assert.ok(text.includes('sheetProtection'));
    assert.ok(text.includes('sheet="1"'));
  });

  it('sheet protection with password emits hash', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.protect({ password: 'test123' });
    const text = xlsxText(wb);
    assert.ok(text.includes('password="'));
    assert.ok(!text.includes('test123'));
  });

  it('sheet protection comes after sheetData and before autoFilter', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.protect();
    ws.autoFilter('A1:A1');
    const text = xlsxText(wb);
    const sdIdx = text.indexOf('</sheetData>');
    const spIdx = text.indexOf('<sheetProtection');
    const afIdx = text.indexOf('<autoFilter');
    assert.ok(sdIdx < spIdx);
    assert.ok(spIdx < afIdx);
  });

  // --- Workbook protection ---
  it('workbook protection emits workbookProtection element', () => {
    const wb = new Workbook();
    wb.addSheet('S').addRow([1]);
    wb.protect({ lockStructure: true });
    const text = xlsxText(wb);
    assert.ok(text.includes('workbookProtection'));
    assert.ok(text.includes('lockStructure="1"'));
  });

  it('workbookProtection comes before bookViews', () => {
    const wb = new Workbook();
    wb.addSheet('S').addRow([1]);
    wb.protect();
    const text = xlsxText(wb);
    const wpIdx = text.indexOf('workbookProtection');
    const bvIdx = text.indexOf('bookViews');
    assert.ok(wpIdx < bvIdx);
  });

  // --- Page setup ---
  it('page setup emits orientation', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.pageSetup({ orientation: 'landscape' });
    const text = xlsxText(wb);
    assert.ok(text.includes('orientation="landscape"'));
  });

  it('page setup emits paperSize and fitToWidth', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.pageSetup({ paperSize: 9, fitToWidth: 1, fitToHeight: 0 });
    const text = xlsxText(wb);
    assert.ok(text.includes('paperSize="9"'));
    assert.ok(text.includes('fitToWidth="1"'));
    assert.ok(text.includes('fitToHeight="0"'));
  });

  it('custom margins are emitted', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.pageSetup({ margins: { left: 0.5, right: 0.5, top: 1.0, bottom: 1.0 } });
    const text = xlsxText(wb);
    assert.ok(text.includes('left="0.5"'));
    assert.ok(text.includes('top="1"'));
  });

  // --- Header / Footer ---
  it('header/footer emits oddHeader and oddFooter', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.headerFooter({ oddHeader: '&CTitle', oddFooter: '&LLeft&RRight' });
    const text = xlsxText(wb);
    assert.ok(text.includes('<oddHeader>'));
    assert.ok(text.includes('&amp;CTitle'));
    assert.ok(text.includes('<oddFooter>'));
  });

  it('differentFirst flag is emitted', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.headerFooter({ differentFirst: true, firstHeader: '&CFirst page' });
    const text = xlsxText(wb);
    assert.ok(text.includes('differentFirst="1"'));
    assert.ok(text.includes('<firstHeader>'));
  });

  // --- Print area & titles ---
  it('print area emits _xlnm.Print_Area defined name', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.printArea("S!$A$1:$C$10");
    const text = xlsxText(wb);
    assert.ok(text.includes('_xlnm.Print_Area'));
    assert.ok(text.includes('S!$A$1:$C$10'));
  });

  it('print titles emits _xlnm.Print_Titles defined name', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.printTitles({ rows: '$1:$1' });
    const text = xlsxText(wb);
    assert.ok(text.includes('_xlnm.Print_Titles'));
    assert.ok(text.includes('S!$1:$1'));
  });

  // --- Page breaks ---
  it('row page break emits rowBreaks element', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addRowPageBreak(10);
    ws.addRowPageBreak(20);
    const text = xlsxText(wb);
    assert.ok(text.includes('<rowBreaks count="2"'));
    assert.ok(text.includes('id="10"'));
    assert.ok(text.includes('id="20"'));
  });

  it('column page break emits colBreaks element', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addColPageBreak(5);
    const text = xlsxText(wb);
    assert.ok(text.includes('<colBreaks count="1"'));
    assert.ok(text.includes('id="5"'));
  });

  it('column page break accepts letter', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addColPageBreak('D');
    const text = xlsxText(wb);
    assert.ok(text.includes('id="4"'));
  });

  // --- Element order ---
  it('pageSetup comes after pageMargins', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.pageSetup({ orientation: 'portrait' });
    const text = xlsxText(wb);
    const pmIdx = text.indexOf('pageMargins');
    const psIdx = text.indexOf('pageSetup');
    assert.ok(pmIdx < psIdx);
  });

  it('rowBreaks comes after headerFooter', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.headerFooter({ oddHeader: '&CTest' });
    ws.addRowPageBreak(5);
    const text = xlsxText(wb);
    const hfIdx = text.indexOf('headerFooter');
    const rbIdx = text.indexOf('rowBreaks');
    assert.ok(hfIdx < rbIdx);
  });

  it('round-trips through openpyxl', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('P');
    ws.addRow([1, 2, 3]);
    ws.protect({ password: 'abc' });
    ws.pageSetup({ orientation: 'landscape' });
    ws.headerFooter({ oddHeader: '&CTest' });
    ws.printArea("P!$A$1:$C$1");
    ws.addRowPageBreak(1);
    const { writeFileSync, unlinkSync } = await import('node:fs');
    const path = 'examples/output/_test_phase10.xlsx';
    writeFileSync(path, wb.toUint8Array());
    const { execSync } = await import('node:child_process');
    const out = execSync(`python -c "import openpyxl; wb=openpyxl.load_workbook('${path.replace(/\\/g, '/')}'); ws=wb.active; print(ws.protection.sheet, ws.page_setup.orientation, ws.print_area)"`, { encoding: 'utf-8' });
    assert.ok(out.includes('True'), 'protection active');
    assert.ok(out.includes('landscape'), 'orientation');
    assert.ok(out.includes('$A$1:$C$1'), 'print area');
    unlinkSync(path);
  });
});
