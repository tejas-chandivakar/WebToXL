#!/usr/bin/env node

import { readFileSync, writeFileSync } from 'node:fs';
import { resolve, extname, basename } from 'node:path';

async function main() {
  const args = process.argv.slice(2);

  if (args.includes('--help') || args.includes('-h') || args.length === 0) {
    console.log(`WebToXL - Turn any web data into Excel

Usage: webtoxl <input> [output] [options]

Input formats:  .html, .htm, .csv, .tsv, .json
Output formats: .xlsx (default), .csv, .tsv, .json, .md, .html

Options:
  --sheet <name>   Sheet name (default: "Sheet1")
  --delimiter <c>  CSV delimiter (default: ",")
  --bom            Add UTF-8 BOM to CSV output
  --help, -h       Show this help
  --version, -v    Show version

Examples:
  webtoxl data.html output.xlsx
  webtoxl data.csv output.xlsx
  webtoxl data.html --csv > output.csv
  webtoxl --version`);
    process.exit(0);
  }

  if (args.includes('--version') || args.includes('-v')) {
    const { VERSION } = await import('../src/index.js');
    console.log(`webtoxl v${VERSION}`);
    process.exit(0);
  }

  const input = args.find(a => !a.startsWith('-'));
  if (!input) { console.error('Error: no input file'); process.exit(1); }

  const outputIdx = args.indexOf(input) + 1;
  let output = args[outputIdx] && !args[outputIdx].startsWith('-') ? args[outputIdx] : null;

  const sheetIdx = args.indexOf('--sheet');
  const sheetName = sheetIdx >= 0 ? args[sheetIdx + 1] : 'Sheet1';
  const delimIdx = args.indexOf('--delimiter');
  const delimiter = delimIdx >= 0 ? args[delimIdx + 1] : ',';
  const bom = args.includes('--bom');

  const inputPath = resolve(input);
  const inputExt = extname(inputPath).toLowerCase();
  const inputData = readFileSync(inputPath, 'utf-8');

  const { Workbook, htmlToWorkbook, csvToWorkbook, dataToWorkbook, toCsv, toTsv, toMarkdown, toJsonRecords, toHtmlTable } = await import('../src/index.js');

  let wb;
  if (inputExt === '.html' || inputExt === '.htm') {
    wb = htmlToWorkbook(inputData);
  } else if (inputExt === '.csv' || inputExt === '.tsv') {
    wb = csvToWorkbook(inputData, { delimiter: inputExt === '.tsv' ? '\t' : delimiter });
  } else if (inputExt === '.json') {
    const json = JSON.parse(inputData);
    const data = Array.isArray(json) ? json : [json];
    if (data.length && typeof data[0] === 'object' && !Array.isArray(data[0])) {
      const headers = [...new Set(data.flatMap(o => Object.keys(o)))];
      const aoa = [headers, ...data.map(o => headers.map(h => o[h] ?? null))];
      wb = dataToWorkbook(aoa);
    } else {
      wb = dataToWorkbook(data);
    }
  } else {
    console.error(`Unsupported input format: ${inputExt}`);
    process.exit(1);
  }

  if (!output) output = basename(input, extname(input)) + '.xlsx';
  const outputExt = extname(output).toLowerCase();

  if (outputExt === '.xlsx') {
    writeFileSync(resolve(output), wb.toUint8Array());
  } else if (outputExt === '.csv') {
    writeFileSync(resolve(output), toCsv(wb.sheets[0], { delimiter, bom }));
  } else if (outputExt === '.tsv') {
    writeFileSync(resolve(output), toTsv(wb.sheets[0]));
  } else if (outputExt === '.json') {
    writeFileSync(resolve(output), JSON.stringify(toJsonRecords(wb.sheets[0]), null, 2));
  } else if (outputExt === '.md') {
    writeFileSync(resolve(output), toMarkdown(wb.sheets[0]));
  } else if (outputExt === '.html' || outputExt === '.htm') {
    writeFileSync(resolve(output), toHtmlTable(wb.sheets[0]));
  } else {
    console.error(`Unsupported output format: ${outputExt}`);
    process.exit(1);
  }

  console.log(`${input} → ${output}`);
}

main().catch(err => { console.error(err.message); process.exit(1); });
