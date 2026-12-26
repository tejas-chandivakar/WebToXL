// Turns a Workbook into the parts of an Office Open XML (ECMA-376) package.

import { ZipWriter } from '../zip/ZipWriter.js';
import { XML_HEADER, escapeXml, textElement } from './xml.js';
import { encodeCell } from '../utils/cellRef.js';
import { dateToSerial, isDateOnly } from '../utils/date.js';

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument';

// Fixed cellXfs indexes until the Phase 4 style engine replaces them.
const STYLE_DEFAULT = 0;
const STYLE_DATE = 1; // numFmtId 14: short date
const STYLE_DATETIME = 2; // numFmtId 22: m/d/yyyy h:mm

class SharedStrings {
  #index = new Map();
  #list = [];
  count = 0;

  add(text) {
    this.count++;
    let i = this.#index.get(text);
    if (i === undefined) {
      i = this.#list.length;
      this.#index.set(text, i);
      this.#list.push(text);
    }
    return i;
  }

  toXml() {
    const items = this.#list.map((t) => `<si>${textElement(t)}</si>`).join('');
    return `${XML_HEADER}<sst xmlns="${NS_MAIN}" count="${this.count}" uniqueCount="${this.#list.length}">${items}</sst>`;
  }
}

function cellXml(cell, strings) {
  const { type, value } = cell._data;
  const ref = encodeCell(cell.row, cell.col);
  switch (type) {
    case 'string':
      return `<c r="${ref}" t="s"><v>${strings.add(value)}</v></c>`;
    case 'number':
      return `<c r="${ref}"><v>${value}</v></c>`;
    case 'boolean':
      return `<c r="${ref}" t="b"><v>${value ? 1 : 0}</v></c>`;
    case 'error':
      return `<c r="${ref}" t="e"><v>${escapeXml(value)}</v></c>`;
    case 'date': {
      const serial = dateToSerial(value);
      if (serial === null) {
        // Outside Excel's range (before 1900 or after 9999): keep it readable as text.
        return `<c r="${ref}" t="s"><v>${strings.add(value.toISOString())}</v></c>`;
      }
      const style = isDateOnly(value) ? STYLE_DATE : STYLE_DATETIME;
      return `<c r="${ref}" s="${style}"><v>${serial}</v></c>`;
    }
    default:
      throw new Error(`Unknown cell type: ${type}`);
  }
}

// The default column (8.43 chars) is too narrow for dates, which then show as
// "########". Until Phase 4 brings real widths, widen columns that hold dates.
const DATE_COLUMN_WIDTH = 10.71;
const DATETIME_COLUMN_WIDTH = 15.71;

function colsXml(widths) {
  if (widths.size === 0) return '';
  const cols = [...widths.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([col, width]) => `<col min="${col}" max="${col}" width="${width}" customWidth="1"/>`);
  return `<cols>${cols.join('')}</cols>`;
}

function worksheetXml(sheet, strings, isFirst) {
  const rows = [];
  const widths = new Map();
  let top = Infinity, left = Infinity, bottom = 0, right = 0;

  for (const { row, cells } of sheet._sortedRows()) {
    top = Math.min(top, row);
    bottom = Math.max(bottom, row);
    left = Math.min(left, cells[0].col);
    right = Math.max(right, cells[cells.length - 1].col);
    rows.push(`<row r="${row}">${cells.map((c) => cellXml(c, strings)).join('')}</row>`);
    for (const c of cells) {
      if (c.type === 'date' && dateToSerial(c._data.value) !== null) {
        const w = isDateOnly(c._data.value) ? DATE_COLUMN_WIDTH : DATETIME_COLUMN_WIDTH;
        if (w > (widths.get(c.col) ?? 0)) widths.set(c.col, w);
      }
    }
  }

  const dimension = bottom === 0
    ? 'A1'
    : top === bottom && left === right
      ? encodeCell(top, left)
      : `${encodeCell(top, left)}:${encodeCell(bottom, right)}`;

  return XML_HEADER
    + `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">`
    + `<dimension ref="${dimension}"/>`
    + `<sheetViews><sheetView${isFirst ? ' tabSelected="1"' : ''} workbookViewId="0"/></sheetViews>`
    + '<sheetFormatPr defaultRowHeight="15"/>'
    + colsXml(widths)
    + (rows.length ? `<sheetData>${rows.join('')}</sheetData>` : '<sheetData/>')
    + '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
    + '</worksheet>';
}

function stylesXml() {
  const xf = (numFmtId) => `<xf numFmtId="${numFmtId}" fontId="0" fillId="0" borderId="0" xfId="0"${numFmtId ? ' applyNumberFormat="1"' : ''}/>`;
  return XML_HEADER
    + `<styleSheet xmlns="${NS_MAIN}">`
    + '<fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>'
    + '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
    + '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    + `<cellXfs count="3">${xf(0)}${xf(14)}${xf(22)}</cellXfs>`
    + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    + '<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'
    + '</styleSheet>';
}

function workbookXml(sheets) {
  const entries = sheets
    .map((s, i) => `<sheet name="${escapeXml(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
    .join('');
  return XML_HEADER
    + `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">`
    + '<bookViews><workbookView activeTab="0"/></bookViews>'
    + `<sheets>${entries}</sheets>`
    + '<calcPr calcId="191029"/>'
    + '</workbook>';
}

function workbookRelsXml(sheetCount) {
  const rels = [];
  for (let i = 1; i <= sheetCount; i++) {
    rels.push(`<Relationship Id="rId${i}" Type="${REL_TYPE}/worksheet" Target="worksheets/sheet${i}.xml"/>`);
  }
  rels.push(`<Relationship Id="rId${sheetCount + 1}" Type="${REL_TYPE}/styles" Target="styles.xml"/>`);
  rels.push(`<Relationship Id="rId${sheetCount + 2}" Type="${REL_TYPE}/sharedStrings" Target="sharedStrings.xml"/>`);
  return `${XML_HEADER}<Relationships xmlns="${NS_PKG_REL}">${rels.join('')}</Relationships>`;
}

function rootRelsXml() {
  return XML_HEADER
    + `<Relationships xmlns="${NS_PKG_REL}">`
    + `<Relationship Id="rId1" Type="${REL_TYPE}/officeDocument" Target="xl/workbook.xml"/>`
    + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
    + `<Relationship Id="rId3" Type="${REL_TYPE}/extended-properties" Target="docProps/app.xml"/>`
    + '</Relationships>';
}

function contentTypesXml(sheetCount) {
  const sheets = [];
  for (let i = 1; i <= sheetCount; i++) {
    sheets.push(`<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="${CT}.spreadsheetml.worksheet+xml"/>`);
  }
  return XML_HEADER
    + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    + '<Default Extension="xml" ContentType="application/xml"/>'
    + `<Override PartName="/xl/workbook.xml" ContentType="${CT}.spreadsheetml.sheet.main+xml"/>`
    + sheets.join('')
    + `<Override PartName="/xl/styles.xml" ContentType="${CT}.spreadsheetml.styles+xml"/>`
    + `<Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.spreadsheetml.sharedStrings+xml"/>`
    + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    + `<Override PartName="/docProps/app.xml" ContentType="${CT}.extended-properties+xml"/>`
    + '</Types>';
}

const w3cdtf = (date) => date.toISOString().replace(/\.\d{3}Z$/, 'Z');

function corePropsXml(props, now) {
  const el = (tag, value) => (value ? `<${tag}>${escapeXml(value)}</${tag}>` : '');
  const created = props.created instanceof Date ? props.created : now;
  const modified = props.modified instanceof Date ? props.modified : now;
  return XML_HEADER
    + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
    + ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"'
    + ' xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
    + el('dc:title', props.title)
    + el('dc:subject', props.subject)
    + el('dc:creator', props.creator)
    + el('cp:keywords', props.keywords)
    + el('dc:description', props.description)
    + el('cp:lastModifiedBy', props.creator)
    + `<dcterms:created xsi:type="dcterms:W3CDTF">${w3cdtf(created)}</dcterms:created>`
    + `<dcterms:modified xsi:type="dcterms:W3CDTF">${w3cdtf(modified)}</dcterms:modified>`
    + '</cp:coreProperties>';
}

function appPropsXml(props, sheets) {
  const titles = sheets.map((s) => `<vt:lpstr>${escapeXml(s.name)}</vt:lpstr>`).join('');
  return XML_HEADER
    + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"'
    + ' xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
    + '<Application>WebToXL</Application>'
    + '<HeadingPairs><vt:vector size="2" baseType="variant">'
    + `<vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>${sheets.length}</vt:i4></vt:variant>`
    + '</vt:vector></HeadingPairs>'
    + `<TitlesOfParts><vt:vector size="${sheets.length}" baseType="lpstr">${titles}</vt:vector></TitlesOfParts>`
    + (props.company ? `<Company>${escapeXml(props.company)}</Company>` : '')
    + '</Properties>';
}

/**
 * @param {import('../core/Workbook.js').Workbook} workbook
 * @returns {Uint8Array}
 */
export function writeXlsx(workbook) {
  const sheets = workbook.sheets;
  const now = new Date();
  const strings = new SharedStrings();

  // Worksheets first: they fill the shared-string table.
  const sheetParts = sheets.map((sheet, i) => worksheetXml(sheet, strings, i === 0));

  const zip = new ZipWriter();
  zip.add('[Content_Types].xml', contentTypesXml(sheets.length));
  zip.add('_rels/.rels', rootRelsXml());
  zip.add('docProps/core.xml', corePropsXml(workbook.properties, now));
  zip.add('docProps/app.xml', appPropsXml(workbook.properties, sheets));
  zip.add('xl/workbook.xml', workbookXml(sheets));
  zip.add('xl/_rels/workbook.xml.rels', workbookRelsXml(sheets.length));
  zip.add('xl/styles.xml', stylesXml());
  sheetParts.forEach((xml, i) => zip.add(`xl/worksheets/sheet${i + 1}.xml`, xml));
  zip.add('xl/sharedStrings.xml', strings.toXml());
  return zip.toUint8Array(now);
}

export const _internal = { worksheetXml, SharedStrings, STYLE_DATE, STYLE_DATETIME, STYLE_DEFAULT };
