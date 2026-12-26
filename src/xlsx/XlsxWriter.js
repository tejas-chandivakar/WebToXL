// Turns a Workbook into the parts of an Office Open XML (ECMA-376) package.

import { ZipWriter } from '../zip/ZipWriter.js';
import { XML_HEADER, escapeXml, textElement } from './xml.js';
import { StyleRegistry } from './StyleRegistry.js';
import { encodeCell } from '../utils/cellRef.js';
import { dateToSerial, isDateOnly } from '../utils/date.js';
import { DATE_FORMAT, DATETIME_FORMAT } from '../format/numFmt.js';

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument';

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

/**
 * Writes one <c> element. Returns { xml, width } where width is an estimate of
 * the column width the formatted value needs (0 when General is fine).
 */
function cellXml(cell, ctx) {
  const { type, value } = cell._data;
  const ref = encodeCell(cell.row, cell.col);
  const style = cell._style;
  const styleAttr = (fmt) => {
    const s = ctx.styles.styleIndexFor({
      numFmt: fmt,
      font: style?.font,
      fill: style?.fill,
      border: style?.border,
      alignment: style?.alignment,
    });
    return s ? ` s="${s}"` : '';
  };
  switch (type) {
    case 'string':
      return { xml: `<c r="${ref}"${styleAttr(cell.numFmt)} t="s"><v>${ctx.strings.add(value)}</v></c>`, width: 0 };
    case 'number':
      return { xml: `<c r="${ref}"${styleAttr(cell.numFmt)}><v>${value}</v></c>`, width: estimateNumberWidth(value, cell.numFmt) };
    case 'boolean':
      return { xml: `<c r="${ref}"${styleAttr(cell.numFmt)} t="b"><v>${value ? 1 : 0}</v></c>`, width: 0 };
    case 'error':
      return { xml: `<c r="${ref}"${styleAttr(cell.numFmt)} t="e"><v>${escapeXml(value)}</v></c>`, width: 0 };
    case 'date': {
      const serial = dateToSerial(value, { date1904: ctx.date1904 });
      if (serial === null) {
        // Outside Excel's range: keep it readable as text.
        return { xml: `<c r="${ref}" t="s"><v>${ctx.strings.add(value.toISOString())}</v></c>`, width: 0 };
      }
      const dateOnly = isDateOnly(value);
      const fmt = cell.numFmt ?? (dateOnly ? DATE_FORMAT : DATETIME_FORMAT);
      return { xml: `<c r="${ref}"${styleAttr(fmt)}><v>${serial}</v></c>`, width: estimateDateWidth(fmt, dateOnly) };
    }
    default:
      throw new Error(`Unknown cell type: ${type}`);
  }
}

// Formatted numbers and dates that do not fit show as "########". Until the
// Phase 4 auto-fit, widen such columns from a rough estimate of the text width.
const DEFAULT_COLUMN_WIDTH = 8.43;

/** First section of a format code, without quotes, escapes and [..] parts. */
function displaySkeleton(fmt) {
  let first = '', quoted = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '"') { quoted = !quoted; continue; }
    if (!quoted && ch === ';') break;
    first += ch;
  }
  return first;
}

function estimateNumberWidth(value, fmt) {
  if (!fmt || fmt === 'General' || fmt === '@') return 0;
  const skeleton = displaySkeleton(fmt).replace(/\[[^\]]*\]/g, '');
  if (/[hms]/i.test(skeleton) && !/[#0]/.test(skeleton)) return skeleton.length + 2; // times
  const intDigits = String(Math.trunc(Math.abs(value))).length;
  const decimals = (/\.(0+)/.exec(skeleton)?.[1].length) ?? 0;
  const grouped = /,/.test(skeleton) ? Math.floor((intDigits - 1) / 3) + 1 : 0;
  const literal = skeleton.replace(/[#0?.,%E+\-_*\\() ]/g, '').length; // symbols such as ₹ or "Rs."
  const width = intDigits + grouped + (decimals ? decimals + 1 : 0) + literal
    + (skeleton.includes('%') ? 1 : 0) + (value < 0 ? 1 : 0) + 2;
  return width > DEFAULT_COLUMN_WIDTH ? width : 0;
}

function estimateDateWidth(fmt, dateOnly) {
  if (fmt === DATE_FORMAT) return 10.71;
  if (fmt === DATETIME_FORMAT) return 15.71;
  const width = displaySkeleton(fmt).replace(/\[[^\]]*\]/g, '').replace(/mmmm/g, 'September').length + 2;
  return Math.max(width, dateOnly ? 10.71 : 15.71);
}

function colsXml(sheet, autoWidths, ctx) {
  const columns = new Map();
  // Explicit columns (set via ws.column) take precedence.
  for (const [col, props] of sheet._columnProps.entries()) {
    const entry = { col, width: props.width, hidden: props.hidden };
    if (props.style) {
      entry.style = ctx.styles.styleIndexFor({
        numFmt: props.style.numFmt,
        font: props.style.font,
        fill: props.style.fill,
        border: props.style.border,
        alignment: props.style.alignment,
      });
    }
    columns.set(col, entry);
  }
  // Auto-widths for formatted numbers/dates — only where no explicit width.
  for (const [col, width] of autoWidths.entries()) {
    if (!columns.has(col)) columns.set(col, { col, width });
    else if (columns.get(col).width === undefined) columns.get(col).width = width;
  }
  if (columns.size === 0) return '';
  const cols = [...columns.values()]
    .sort((a, b) => a.col - b.col)
    .map(({ col, width, hidden, style }) => {
      const widthAttr = width !== undefined ? ` width="${Math.min(width, 255)}" customWidth="1"` : ' width="8.43"';
      const hiddenAttr = hidden ? ' hidden="1"' : '';
      const styleAttr = style ? ` style="${style}"` : '';
      return `<col min="${col}" max="${col}"${widthAttr}${hiddenAttr}${styleAttr}/>`;
    });
  return `<cols>${cols.join('')}</cols>`;
}

function mergeCellsXml(refs) {
  if (!refs.length) return '';
  return `<mergeCells count="${refs.length}">${refs.map((r) => `<mergeCell ref="${r}"/>`).join('')}</mergeCells>`;
}

function worksheetXml(sheet, ctx, isFirst) {
  const rows = [];
  const widths = new Map();
  let top = Infinity, left = Infinity, bottom = 0, right = 0;

  for (const { row, cells, props } of sheet._sortedRows()) {
    top = Math.min(top, row);
    bottom = Math.max(bottom, row);
    left = Math.min(left, cells[0].col);
    right = Math.max(right, cells[cells.length - 1].col);
    let xml = '';
    for (const c of cells) {
      const out = cellXml(c, ctx);
      xml += out.xml;
      if (out.width > (widths.get(c.col) ?? 0)) widths.set(c.col, out.width);
    }
    const rowAttrs = [];
    if (props?.height !== undefined) rowAttrs.push(` ht="${props.height}" customHeight="1"`);
    if (props?.hidden) rowAttrs.push(' hidden="1"');
    if (props?.style) {
      const s = ctx.styles.styleIndexFor({
        numFmt: props.style.numFmt,
        font: props.style.font,
        fill: props.style.fill,
        border: props.style.border,
        alignment: props.style.alignment,
      });
      if (s) rowAttrs.push(` s="${s}" customFormat="1"`);
    }
    rows.push(`<row r="${row}"${rowAttrs.join('')}>${xml}</row>`);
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
    + colsXml(sheet, widths, ctx)
    + (rows.length ? `<sheetData>${rows.join('')}</sheetData>` : '<sheetData/>')
    + mergeCellsXml(sheet._mergeRefs)
    + '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
    + '</worksheet>';
}

function workbookXml(sheets, date1904) {
  const entries = sheets
    .map((s, i) => `<sheet name="${escapeXml(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
    .join('');
  return XML_HEADER
    + `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">`
    + (date1904 ? '<workbookPr date1904="1"/>' : '')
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
  const ctx = { strings: new SharedStrings(), styles: new StyleRegistry(), date1904: workbook.date1904 };

  // Worksheets first: they fill the shared-string and style tables.
  const sheetParts = sheets.map((sheet, i) => worksheetXml(sheet, ctx, i === 0));

  const zip = new ZipWriter();
  zip.add('[Content_Types].xml', contentTypesXml(sheets.length));
  zip.add('_rels/.rels', rootRelsXml());
  zip.add('docProps/core.xml', corePropsXml(workbook.properties, now));
  zip.add('docProps/app.xml', appPropsXml(workbook.properties, sheets));
  zip.add('xl/workbook.xml', workbookXml(sheets, workbook.date1904));
  zip.add('xl/_rels/workbook.xml.rels', workbookRelsXml(sheets.length));
  zip.add('xl/styles.xml', ctx.styles.toXml());
  sheetParts.forEach((xml, i) => zip.add(`xl/worksheets/sheet${i + 1}.xml`, xml));
  zip.add('xl/sharedStrings.xml', ctx.strings.toXml());
  return zip.toUint8Array(now);
}

export const _internal = { worksheetXml, SharedStrings, estimateNumberWidth };
