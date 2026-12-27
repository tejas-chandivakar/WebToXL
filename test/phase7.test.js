import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/index.js';
import { StyleRegistry } from '../src/xlsx/StyleRegistry.js';

function xlsxParts(wb) {
  const buf = wb.toUint8Array();
  assert.ok(buf.length > 0, 'buffer is non-empty');
  return buf;
}

function xmlIncludes(wb, substr) {
  const buf = xlsxParts(wb);
  const text = new TextDecoder().decode(buf);
  return text.includes(substr);
}

describe('Phase 7 – Conditional formatting', () => {
  it('cellIs rule emits cfRule with operator and formula', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1, 2, 3]);
    ws.addConditionalFormat('A1:A10', {
      type: 'cellIs', operator: 'greaterThan', formula: '50',
      style: { font: { bold: true, color: 'FF9C0006' }, fill: 'FFFFC7CE' },
    });
    const buf = xlsxParts(wb);
    const text = new TextDecoder().decode(buf);
    assert.ok(text.includes('type="cellIs"'));
    assert.ok(text.includes('operator="greaterThan"'));
    assert.ok(text.includes('<formula>50</formula>'));
  });

  it('cellIs between rule emits two formulas', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addConditionalFormat('A1:A10', {
      type: 'cellIs', operator: 'between', formula: '10', formula2: '90',
      style: { fill: 'FFFFFF00' },
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('operator="between"'));
    assert.ok(text.includes('<formula>10</formula>'));
    assert.ok(text.includes('<formula>90</formula>'));
  });

  it('2-color scale emits colorScale element', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addConditionalFormat('A1:A10', {
      type: 'colorScale',
      min: { type: 'min', color: 'FFF8696B' },
      max: { type: 'max', color: 'FF63BE7B' },
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('type="colorScale"'));
    assert.ok(text.includes('<cfvo type="min"/>'));
    assert.ok(text.includes('<cfvo type="max"/>'));
    assert.ok(text.includes('rgb="FFF8696B"'));
    assert.ok(text.includes('rgb="FF63BE7B"'));
  });

  it('3-color scale emits mid cfvo and color', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addConditionalFormat('A1:A10', {
      type: 'colorScale',
      min: { type: 'min', color: 'FFF8696B' },
      mid: { type: 'percentile', val: 50, color: 'FFFFEB84' },
      max: { type: 'max', color: 'FF63BE7B' },
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('type="percentile"'));
    assert.ok(text.includes('rgb="FFFFEB84"'));
  });

  it('dataBar emits dataBar element', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addConditionalFormat('A1:A10', {
      type: 'dataBar', color: 'FF638EC6',
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('type="dataBar"'));
    assert.ok(text.includes('rgb="FF638EC6"'));
  });

  it('iconSet emits iconSet element with thresholds', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addConditionalFormat('A1:A10', {
      type: 'iconSet', iconSet: '3Arrows',
      thresholds: [
        { type: 'percent', val: 0 },
        { type: 'percent', val: 33 },
        { type: 'percent', val: 67 },
      ],
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('iconSet="3Arrows"'));
    assert.ok(text.includes('<cfvo type="percent" val="33"/>'));
  });

  it('top10 rule emits rank attribute', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addConditionalFormat('A1:A10', {
      type: 'top10', rank: 5,
      style: { fill: 'FFFFFF00' },
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('type="top10"'));
    assert.ok(text.includes('rank="5"'));
  });

  it('top10 bottom percent rule', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addConditionalFormat('A1:A10', {
      type: 'top10', rank: 25, bottom: true, percent: true,
      style: { fill: 'FFFFC7CE' },
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('bottom="1"'));
    assert.ok(text.includes('percent="1"'));
  });

  it('duplicateValues rule', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addConditionalFormat('A1:A10', {
      type: 'duplicateValues',
      style: { fill: 'FFFFC7CE' },
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('type="duplicateValues"'));
  });

  it('uniqueValues rule', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addConditionalFormat('A1:A10', {
      type: 'uniqueValues',
      style: { fill: 'FFC6EFCE' },
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('type="uniqueValues"'));
  });

  it('containsText rule emits operator and formula', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['hello']);
    ws.addConditionalFormat('A1:A10', {
      type: 'containsText', text: 'Fail',
      style: { font: { color: 'FF9C0006' } },
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('type="containsText"'));
    assert.ok(text.includes('operator="containsText"'));
    assert.ok(text.includes('text="Fail"'));
    assert.ok(text.includes('SEARCH'));
  });

  it('beginsWith and endsWith rules', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['abc']);
    ws.addConditionalFormat('A1:A10', {
      type: 'beginsWith', text: 'ab',
      style: { fill: 'FFFFFF00' },
    });
    ws.addConditionalFormat('A1:A10', {
      type: 'endsWith', text: 'bc',
      style: { fill: 'FFFFFF00' },
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('type="beginsWith"'));
    assert.ok(text.includes('operator="beginsWith"'));
    assert.ok(text.includes('LEFT'));
    assert.ok(text.includes('type="endsWith"'));
    assert.ok(text.includes('RIGHT'));
  });

  it('containsBlanks rule', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['']);
    ws.addConditionalFormat('A1:A10', {
      type: 'containsBlanks',
      style: { fill: 'FFF2F2F2' },
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('type="containsBlanks"'));
    assert.ok(text.includes('LEN(TRIM'));
  });

  it('expression (formula) rule', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addConditionalFormat('A1:C10', {
      type: 'expression', formula: '$A1>100',
      style: { font: { bold: true } },
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('type="expression"'));
    assert.ok(text.includes('$A1&gt;100') || text.includes('$A1>100'));
  });

  it('aboveAverage rule', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addConditionalFormat('A1:A10', {
      type: 'aboveAverage',
      style: { fill: 'FFC6EFCE' },
    });
    ws.addConditionalFormat('A1:A10', {
      type: 'aboveAverage', aboveAverage: false,
      style: { fill: 'FFFFC7CE' },
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('type="aboveAverage"'));
    assert.ok(text.includes('aboveAverage="0"'));
  });

  it('timePeriod rule', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([new Date()]);
    ws.addConditionalFormat('A1:A10', {
      type: 'timePeriod', timePeriod: 'today',
      style: { fill: 'FFFFFF00' },
    });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('type="timePeriod"'));
    assert.ok(text.includes('timePeriod="today"'));
  });

  it('dxf entries are created in styles', () => {
    const reg = new StyleRegistry();
    const id1 = reg.dxfId({ font: { bold: true, color: 'FF9C0006' } });
    const id2 = reg.dxfId({ fill: 'FFFFC7CE' });
    const id3 = reg.dxfId({ font: { bold: true, color: 'FF9C0006' } });
    assert.equal(id1, 0);
    assert.equal(id2, 1);
    assert.equal(id3, 0, 'same spec returns same id');
    const xml = reg.toXml();
    assert.ok(xml.includes('dxfs count="2"'));
    assert.ok(xml.includes('<dxf>'));
    assert.ok(xml.includes('rgb="FF9C0006"'));
  });

  it('multiple rules on same sqref are grouped', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addConditionalFormat('A1:A10', { type: 'cellIs', operator: 'greaterThan', formula: '90', style: { fill: 'FF00FF00' } });
    ws.addConditionalFormat('A1:A10', { type: 'cellIs', operator: 'lessThan', formula: '10', style: { fill: 'FFFF0000' } });
    const text = new TextDecoder().decode(xlsxParts(wb));
    const matches = text.match(/conditionalFormatting sqref="A1:A10"/g);
    assert.equal(matches?.length, 1, 'one conditionalFormatting element groups both rules');
  });

  it('priority increments across rules', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addConditionalFormat('A1:A10', { type: 'cellIs', operator: 'greaterThan', formula: '90', style: { fill: 'FF00FF00' } });
    ws.addConditionalFormat('B1:B10', { type: 'colorScale' });
    const text = new TextDecoder().decode(xlsxParts(wb));
    assert.ok(text.includes('priority="1"'));
    assert.ok(text.includes('priority="2"'));
  });

  it('round-trips through openpyxl without error', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('CF');
    for (let i = 1; i <= 10; i++) ws.addRow([i * 10]);
    ws.addConditionalFormat('A1:A10', {
      type: 'colorScale',
      min: { type: 'min', color: 'FFFF0000' },
      max: { type: 'max', color: 'FF00FF00' },
    });
    ws.addConditionalFormat('A1:A10', {
      type: 'cellIs', operator: 'greaterThan', formula: '50',
      style: { font: { bold: true } },
    });
    const { writeFileSync, unlinkSync } = await import('node:fs');
    const path = 'examples/output/_test_phase7.xlsx';
    writeFileSync(path, xlsxParts(wb));
    const { execSync } = await import('node:child_process');
    const out = execSync(`python -c "import openpyxl; wb=openpyxl.load_workbook('${path.replace(/\\/g, '/')}'); ws=wb.active; cfs=list(ws.conditional_formatting); print(len(cfs)); [print(cf.sqref, len(cf.rules)) for cf in cfs]"`, { encoding: 'utf-8' });
    assert.ok(out.includes('2'), 'openpyxl sees conditional formats');
    unlinkSync(path);
  });
});
