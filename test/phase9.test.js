import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/index.js';
import { allXmlText } from './helpers.js';

function xlsxText(wb) {
  return allXmlText(wb);
}

describe('Phase 9 – Charts', () => {
  it('bar chart emits barChart element with barDir=bar', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['Cat', 'Val']);
    ws.addRow(['A', 10]);
    ws.addChart({
      type: 'bar',
      series: [{ name: 'V', categories: 'S!$A$2', values: 'S!$B$2' }],
    });
    const text = xlsxText(wb);
    assert.ok(text.includes('barDir val="bar"'));
    assert.ok(text.includes('grouping val="clustered"'));
  });

  it('column chart emits barDir=col', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['A', 1]);
    ws.addChart({
      type: 'column',
      series: [{ name: 'V', categories: 'S!$A$1', values: 'S!$B$1' }],
    });
    const text = xlsxText(wb);
    assert.ok(text.includes('barDir val="col"'));
  });

  it('line chart emits lineChart element', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['A', 1]);
    ws.addChart({
      type: 'line',
      series: [{ name: 'V', values: 'S!$B$1' }],
    });
    const text = xlsxText(wb);
    assert.ok(text.includes('lineChart'));
    assert.ok(text.includes('grouping val="standard"'));
  });

  it('pie chart emits pieChart element with no axes', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['A', 1]);
    ws.addChart({
      type: 'pie',
      series: [{ categories: 'S!$A$1', values: 'S!$B$1' }],
    });
    const text = xlsxText(wb);
    assert.ok(text.includes('pieChart'));
    assert.ok(!text.includes('catAx'));
  });

  it('doughnut chart emits doughnutChart element', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['A', 1]);
    ws.addChart({
      type: 'doughnut',
      series: [{ values: 'S!$B$1' }],
    });
    const text = xlsxText(wb);
    assert.ok(text.includes('doughnutChart'));
  });

  it('area chart emits areaChart element', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['A', 1]);
    ws.addChart({
      type: 'area',
      series: [{ values: 'S!$B$1' }],
    });
    const text = xlsxText(wb);
    assert.ok(text.includes('areaChart'));
  });

  it('scatter chart emits scatterChart with xVal/yVal', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1, 2]);
    ws.addChart({
      type: 'scatter',
      series: [{ categories: 'S!$A$1', values: 'S!$B$1' }],
    });
    const text = xlsxText(wb);
    assert.ok(text.includes('scatterChart'));
    assert.ok(text.includes('xVal'));
    assert.ok(text.includes('yVal'));
  });

  it('chart title is emitted', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addChart({ type: 'bar', title: 'My Title', series: [] });
    const text = xlsxText(wb);
    assert.ok(text.includes('My Title'));
  });

  it('no title emits autoTitleDeleted', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addChart({ type: 'bar', series: [] });
    const text = xlsxText(wb);
    assert.ok(text.includes('autoTitleDeleted'));
  });

  it('legend position is emitted', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addChart({ type: 'bar', series: [], legend: 'right' });
    const text = xlsxText(wb);
    assert.ok(text.includes('legendPos val="r"'));
  });

  it('legend none emits no legend element', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addChart({ type: 'bar', series: [], legend: 'none' });
    const text = xlsxText(wb);
    assert.ok(!text.includes('c:legend'));
  });

  it('chart content type is emitted', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addChart({ type: 'bar', series: [] });
    const text = xlsxText(wb);
    assert.ok(text.includes('drawingml.chart+xml'));
    assert.ok(text.includes('chart1.xml'));
  });

  it('drawing contains graphicFrame for chart', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addChart({ type: 'bar', from: { row: 1, col: 3 }, to: { row: 10, col: 8 }, series: [] });
    const text = xlsxText(wb);
    assert.ok(text.includes('graphicFrame'));
    assert.ok(text.includes('Chart 1'));
  });

  it('multiple charts on same sheet', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addChart({ type: 'bar', series: [] });
    ws.addChart({ type: 'line', series: [] });
    const text = xlsxText(wb);
    assert.ok(text.includes('chart1.xml'));
    assert.ok(text.includes('chart2.xml'));
  });

  it('series with cell reference name uses strRef', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow(['A', 1]);
    ws.addChart({
      type: 'bar',
      series: [{ name: 'S!$A$1', values: 'S!$B$1' }],
    });
    const text = xlsxText(wb);
    assert.ok(text.includes('strRef'));
  });

  it('series with plain name uses string value', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addRow([1]);
    ws.addChart({
      type: 'bar',
      series: [{ name: 'Revenue', values: 'S!$A$1' }],
    });
    const text = xlsxText(wb);
    assert.ok(text.includes('<c:v>Revenue</c:v>'));
  });

  it('round-trips through openpyxl', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('C');
    ws.addRow(['Cat', 'Val']);
    ws.addRow(['A', 10]);
    ws.addRow(['B', 20]);
    ws.addChart({
      type: 'column',
      title: 'Test Chart',
      series: [{ name: 'C!$B$1', categories: 'C!$A$2:$A$3', values: 'C!$B$2:$B$3' }],
    });
    const { writeFileSync, unlinkSync } = await import('node:fs');
    const path = 'examples/output/_test_phase9.xlsx';
    writeFileSync(path, wb.toUint8Array());
    const { execSync } = await import('node:child_process');
    const out = execSync(`python -c "import openpyxl; wb=openpyxl.load_workbook('${path.replace(/\\/g, '/')}'); ws=wb.active; print(len(ws._charts))"`, { encoding: 'utf-8' });
    assert.ok(out.trim() === '1', 'openpyxl sees 1 chart');
    unlinkSync(path);
  });
});
