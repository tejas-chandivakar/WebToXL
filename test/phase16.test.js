import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync, mkdirSync, rmSync, existsSync } from 'node:fs';
import { resolve, join } from 'node:path';

const ROOT = resolve(import.meta.dirname, '..');
const CLI = join(ROOT, 'bin', 'webtoxl.js');
const TMP = join(ROOT, 'test', '_tmp_phase16');

function run(...args) {
  return execFileSync(process.execPath, [CLI, ...args], { cwd: TMP, encoding: 'utf-8' });
}

describe('Phase 16 – Developer experience', () => {

  it('CLI --version prints version', () => {
    const out = execFileSync(process.execPath, [CLI, '--version'], { encoding: 'utf-8' });
    assert.ok(out.startsWith('webtoxl v'));
  });

  it('CLI --help shows usage', () => {
    const out = execFileSync(process.execPath, [CLI, '--help'], { encoding: 'utf-8' });
    assert.ok(out.includes('Usage:'));
    assert.ok(out.includes('webtoxl'));
  });

  it('CLI converts HTML to XLSX', () => {
    mkdirSync(TMP, { recursive: true });
    writeFileSync(join(TMP, 'test.html'), '<table><tr><td>Hello</td><td>42</td></tr></table>');
    run('test.html', 'out.xlsx');
    assert.ok(existsSync(join(TMP, 'out.xlsx')));
    const bytes = readFileSync(join(TMP, 'out.xlsx'));
    assert.ok(bytes[0] === 0x50 && bytes[1] === 0x4B);
    rmSync(TMP, { recursive: true, force: true });
  });

  it('CLI converts CSV to XLSX', () => {
    mkdirSync(TMP, { recursive: true });
    writeFileSync(join(TMP, 'data.csv'), 'Name,Age\nAlice,30\nBob,25');
    run('data.csv', 'out.xlsx');
    assert.ok(existsSync(join(TMP, 'out.xlsx')));
    rmSync(TMP, { recursive: true, force: true });
  });

  it('CLI converts JSON to XLSX', () => {
    mkdirSync(TMP, { recursive: true });
    writeFileSync(join(TMP, 'data.json'), JSON.stringify([{ Name: 'Alice', Age: 30 }]));
    run('data.json', 'out.xlsx');
    assert.ok(existsSync(join(TMP, 'out.xlsx')));
    rmSync(TMP, { recursive: true, force: true });
  });

  it('CLI converts HTML to CSV', () => {
    mkdirSync(TMP, { recursive: true });
    writeFileSync(join(TMP, 'test.html'), '<table><tr><td>A</td><td>B</td></tr></table>');
    run('test.html', 'out.csv');
    const csv = readFileSync(join(TMP, 'out.csv'), 'utf-8');
    assert.ok(csv.includes('A'));
    rmSync(TMP, { recursive: true, force: true });
  });

  it('CLI converts HTML to Markdown', () => {
    mkdirSync(TMP, { recursive: true });
    writeFileSync(join(TMP, 'test.html'), '<table><tr><td>Name</td></tr><tr><td>Alice</td></tr></table>');
    run('test.html', 'out.md');
    const md = readFileSync(join(TMP, 'out.md'), 'utf-8');
    assert.ok(md.includes('| Name |'));
    rmSync(TMP, { recursive: true, force: true });
  });

  it('CLI converts HTML to JSON', () => {
    mkdirSync(TMP, { recursive: true });
    writeFileSync(join(TMP, 'test.html'), '<table><tr><td>Name</td></tr><tr><td>Alice</td></tr></table>');
    run('test.html', 'out.json');
    const json = JSON.parse(readFileSync(join(TMP, 'out.json'), 'utf-8'));
    assert.ok(Array.isArray(json));
    rmSync(TMP, { recursive: true, force: true });
  });

  // --- TypeScript types ---
  it('types/index.d.ts exists and exports Workbook', () => {
    const dts = readFileSync(join(ROOT, 'types', 'index.d.ts'), 'utf-8');
    assert.ok(dts.includes('export declare class Workbook'));
    assert.ok(dts.includes('export declare class Worksheet'));
    assert.ok(dts.includes('export declare class Cell'));
    assert.ok(dts.includes('export declare class XlsxReader'));
    assert.ok(dts.includes('export declare class FormulaEngine'));
    assert.ok(dts.includes('export declare class SpreadsheetView'));
  });

  it('types include CellStyle interface', () => {
    const dts = readFileSync(join(ROOT, 'types', 'index.d.ts'), 'utf-8');
    assert.ok(dts.includes('export interface CellStyle'));
    assert.ok(dts.includes('font?: FontStyle'));
    assert.ok(dts.includes('fill?: FillStyle'));
  });

  it('types include export format functions', () => {
    const dts = readFileSync(join(ROOT, 'types', 'index.d.ts'), 'utf-8');
    assert.ok(dts.includes('export declare function toCsv'));
    assert.ok(dts.includes('export declare function toTsv'));
    assert.ok(dts.includes('export declare function toMarkdown'));
    assert.ok(dts.includes('export declare function toJsonRecords'));
    assert.ok(dts.includes('export declare function toHtmlTable'));
  });

  it('package.json has bin and types fields', () => {
    const pkg = JSON.parse(readFileSync(join(ROOT, 'package.json'), 'utf-8'));
    assert.ok(pkg.bin);
    assert.strictEqual(pkg.bin.webtoxl, './bin/webtoxl.js');
    assert.strictEqual(pkg.types, './types/index.d.ts');
  });
});
