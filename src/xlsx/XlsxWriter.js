// Turns a Workbook into the parts of an Office Open XML (ECMA-376) package.

import { ZipWriter } from '../zip/ZipWriter.js';
import { XML_HEADER, escapeXml, textElement } from './xml.js';
import { StyleRegistry } from './StyleRegistry.js';
import { encodeCell } from '../utils/cellRef.js';
import { dateToSerial, isDateOnly } from '../utils/date.js';
import { DATE_FORMAT, DATETIME_FORMAT } from '../format/numFmt.js';
import { externalUrl } from '../core/Hyperlink.js';
import { toArgb } from '../format/color.js';

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument';
const NS_DRW_SS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const NS_DRW = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const EMU_PER_PX = 9525; // 914400 / 96 dpi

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
function formulaXml(f) {
  if (!f) return '';
  const expr = escapeXml(f.expression);
  if (f.type === 'shared') {
    const refAttr = f.ref ? ` ref="${f.ref}"` : '';
    if (!expr) return `<f t="shared"${refAttr} si="${f.si}"/>`;
    return `<f t="shared"${refAttr} si="${f.si}">${expr}</f>`;
  }
  if (f.type === 'array') return `<f t="array" ref="${f.ref ?? ''}">${expr}</f>`;
  if (f.type === 'dataTable') return `<f t="dataTable" ref="${f.ref ?? ''}">${expr}</f>`;
  return `<f>${expr}</f>`;
}

function cellXml(cell, ctx) {
  const ref = encodeCell(cell.row, cell.col);
  const style = cell._style;
  const formula = cell._formula;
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

  // Formula cell: shape depends on the cached result (if any).
  if (formula) {
    const fXml = formulaXml(formula);
    const data = cell._data;
    if (!data) return { xml: `<c r="${ref}"${styleAttr(cell.numFmt)}>${fXml}</c>`, width: 0 };
    switch (data.type) {
      case 'number':
        return { xml: `<c r="${ref}"${styleAttr(cell.numFmt)}>${fXml}<v>${data.value}</v></c>`, width: estimateNumberWidth(data.value, cell.numFmt) };
      case 'string':
        return { xml: `<c r="${ref}"${styleAttr(cell.numFmt)} t="str">${fXml}<v>${escapeXml(data.value)}</v></c>`, width: 0 };
      case 'boolean':
        return { xml: `<c r="${ref}"${styleAttr(cell.numFmt)} t="b">${fXml}<v>${data.value ? 1 : 0}</v></c>`, width: 0 };
      case 'error':
        return { xml: `<c r="${ref}"${styleAttr(cell.numFmt)} t="e">${fXml}<v>${escapeXml(data.value)}</v></c>`, width: 0 };
      case 'date': {
        const serial = dateToSerial(data.value, { date1904: ctx.date1904 });
        const fmt = cell.numFmt ?? DATETIME_FORMAT;
        return { xml: `<c r="${ref}"${styleAttr(fmt)}>${fXml}<v>${serial ?? ''}</v></c>`, width: estimateDateWidth(fmt, false) };
      }
      default:
        return { xml: `<c r="${ref}"${styleAttr(cell.numFmt)}>${fXml}</c>`, width: 0 };
    }
  }

  const data = cell._data;
  if (!data) return { xml: `<c r="${ref}"${styleAttr(cell.numFmt)}/>`, width: 0 };
  const { type, value } = data;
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
  // Outlines may apply to a column that had no other settings.
  const outlineByCol = new Map();
  for (const o of sheet._colOutline) {
    for (let c = o.min; c <= o.max; c++) outlineByCol.set(c, { level: o.level, collapsed: o.collapsed, hidden: o.hidden });
  }
  for (const [col, info] of outlineByCol) {
    const cur = columns.get(col) ?? { col };
    cur.outlineLevel = info.level;
    if (info.collapsed) cur.collapsed = true;
    if (info.hidden) cur.hidden = true;
    columns.set(col, cur);
  }
  // Auto-widths for formatted numbers/dates — only where no explicit width.
  for (const [col, width] of autoWidths.entries()) {
    if (!columns.has(col)) columns.set(col, { col, width });
    else if (columns.get(col).width === undefined) columns.get(col).width = width;
  }
  if (columns.size === 0) return '';
  const cols = [...columns.values()]
    .sort((a, b) => a.col - b.col)
    .map(({ col, width, hidden, style, outlineLevel, collapsed }) => {
      const widthAttr = width !== undefined ? ` width="${Math.min(width, 255)}" customWidth="1"` : ' width="8.43"';
      const hiddenAttr = hidden ? ' hidden="1"' : '';
      const styleAttr = style ? ` style="${style}"` : '';
      const outlineAttr = outlineLevel ? ` outlineLevel="${outlineLevel}"` : '';
      const collapsedAttr = collapsed ? ' collapsed="1"' : '';
      return `<col min="${col}" max="${col}"${widthAttr}${hiddenAttr}${styleAttr}${outlineAttr}${collapsedAttr}/>`;
    });
  return `<cols>${cols.join('')}</cols>`;
}

function mergeCellsXml(refs) {
  if (!refs.length) return '';
  return `<mergeCells count="${refs.length}">${refs.map((r) => `<mergeCell ref="${r}"/>`).join('')}</mergeCells>`;
}

function hyperlinksXml(sheet, sheetRels) {
  const items = [];
  for (const cell of sheet._links()) {
    const link = cell._link;
    const ref = encodeCell(cell.row, cell.col);
    const tooltip = link.tooltip ? ` tooltip="${escapeXml(link.tooltip)}"` : '';
    const display = link.display ? ` display="${escapeXml(link.display)}"` : '';
    if (link.isExternal) {
      const rId = sheetRels.add('hyperlink', externalUrl(link.target), 'External');
      items.push(`<hyperlink ref="${ref}" r:id="${rId}"${tooltip}${display}/>`);
    } else {
      items.push(`<hyperlink ref="${ref}" location="${escapeXml(link.target)}"${tooltip}${display}/>`);
    }
  }
  if (!items.length) return '';
  return `<hyperlinks>${items.join('')}</hyperlinks>`;
}

function paneXml(sheet) {
  const pane = sheet._pane;
  if (!pane) return '';
  const parts = [];
  if (pane.xSplit) parts.push(`xSplit="${pane.xSplit}"`);
  if (pane.ySplit) parts.push(`ySplit="${pane.ySplit}"`);
  if (pane.topLeftCell) parts.push(`topLeftCell="${pane.topLeftCell}"`);
  parts.push(`activePane="${pane.activePane}"`);
  parts.push(`state="${pane.type}"`);
  return `<pane ${parts.join(' ')}/>`;
}

function sheetViewXml(sheet, isFirst) {
  const v = sheet._viewFlags;
  const flags = [];
  if (!v.showGridLines) flags.push('showGridLines="0"');
  if (!v.showRowColHeaders) flags.push('showRowColHeaders="0"');
  if (v.rightToLeft) flags.push('rightToLeft="1"');
  if (v.zoomScale) flags.push(`zoomScale="${v.zoomScale}"`);
  if (isFirst) flags.push('tabSelected="1"');
  flags.push('workbookViewId="0"');
  const pane = paneXml(sheet);
  if (!pane) return `<sheetViews><sheetView ${flags.join(' ')}/></sheetViews>`;
  return `<sheetViews><sheetView ${flags.join(' ')}>${pane}</sheetView></sheetViews>`;
}

function tabColorXml(sheet) {
  const color = sheet._tabColor;
  if (!color) return '';
  const argb = toArgb(color);
  if (!argb) return '';
  return `<sheetPr><tabColor rgb="${argb}"/></sheetPr>`;
}

function autoFilterXml(sheet) {
  const ref = sheet._autoFilter;
  if (!ref) return '';
  // Tables carry their own autoFilter; a duplicate worksheet-level one on the
  // same range makes Excel reject the file.
  for (const t of sheet._tables) {
    const tRef = `${encodeCell(t.top, t.left)}:${encodeCell(t.bottom, t.right)}`;
    if (tRef === ref) return '';
  }
  return `<autoFilter ref="${ref}"/>`;
}

function dataValidationsXml(sheet) {
  const list = sheet._validations;
  if (!list.length) return '';
  const items = list.map((v) => {
    const attrs = [];
    attrs.push(`type="${v.type}"`);
    if (v.operator) attrs.push(`operator="${v.operator}"`);
    if (v.allowBlank) attrs.push('allowBlank="1"');
    if (v.showDropDown) attrs.push('showDropDown="1"');
    if (v.showInputMessage) attrs.push('showInputMessage="1"');
    if (v.showErrorMessage) attrs.push('showErrorMessage="1"');
    if (v.errorStyle && v.errorStyle !== 'stop') attrs.push(`errorStyle="${v.errorStyle}"`);
    if (v.promptTitle) attrs.push(`promptTitle="${escapeXml(v.promptTitle)}"`);
    if (v.prompt) attrs.push(`prompt="${escapeXml(v.prompt)}"`);
    if (v.errorTitle) attrs.push(`errorTitle="${escapeXml(v.errorTitle)}"`);
    if (v.error) attrs.push(`error="${escapeXml(v.error)}"`);
    attrs.push(`sqref="${v.sqref}"`);
    const f1 = v.formula1 !== undefined ? `<formula1>${escapeXml(v.formula1)}</formula1>` : '';
    const f2 = v.formula2 !== undefined ? `<formula2>${escapeXml(v.formula2)}</formula2>` : '';
    return `<dataValidation ${attrs.join(' ')}>${f1}${f2}</dataValidation>`;
  });
  return `<dataValidations count="${items.length}">${items.join('')}</dataValidations>`;
}

function sheetProtectionXml(sheet) {
  const p = sheet._protection;
  if (!p) return '';
  const attrs = [];
  if (p._hash) attrs.push(`password="${p._hash}"`);
  if (p.sheet) attrs.push('sheet="1"');
  if (p.objects) attrs.push('objects="1"');
  if (p.scenarios) attrs.push('scenarios="1"');
  if (p.formatCells === false) attrs.push('formatCells="0"');
  if (p.formatColumns === false) attrs.push('formatColumns="0"');
  if (p.formatRows === false) attrs.push('formatRows="0"');
  if (p.insertColumns === false) attrs.push('insertColumns="0"');
  if (p.insertRows === false) attrs.push('insertRows="0"');
  if (p.insertHyperlinks === false) attrs.push('insertHyperlinks="0"');
  if (p.deleteColumns === false) attrs.push('deleteColumns="0"');
  if (p.deleteRows === false) attrs.push('deleteRows="0"');
  if (p.sort === false) attrs.push('sort="0"');
  if (p.autoFilter === false) attrs.push('autoFilter="0"');
  if (p.pivotTables === false) attrs.push('pivotTables="0"');
  return `<sheetProtection ${attrs.join(' ')}/>`;
}

function pageMarginsXml(sheet) {
  const ps = sheet._pageSetup;
  if (ps && ps.margins) {
    const m = ps.margins;
    return `<pageMargins left="${m.left ?? 0.7}" right="${m.right ?? 0.7}" top="${m.top ?? 0.75}" bottom="${m.bottom ?? 0.75}" header="${m.header ?? 0.3}" footer="${m.footer ?? 0.3}"/>`;
  }
  return '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';
}

function pageSetupXml(sheet) {
  const ps = sheet._pageSetup;
  if (!ps) return '';
  const attrs = [];
  if (ps.orientation) attrs.push(`orientation="${ps.orientation}"`);
  if (ps.paperSize !== undefined) attrs.push(`paperSize="${ps.paperSize}"`);
  if (ps.scale !== undefined) attrs.push(`scale="${ps.scale}"`);
  if (ps.fitToWidth !== undefined) attrs.push(`fitToWidth="${ps.fitToWidth}"`);
  if (ps.fitToHeight !== undefined) attrs.push(`fitToHeight="${ps.fitToHeight}"`);
  if (ps.firstPageNumber !== undefined) {
    attrs.push(`firstPageNumber="${ps.firstPageNumber}" useFirstPageNumber="1"`);
  }
  if (ps.horizontalDpi !== undefined) attrs.push(`horizontalDpi="${ps.horizontalDpi}"`);
  if (ps.verticalDpi !== undefined) attrs.push(`verticalDpi="${ps.verticalDpi}"`);
  if (!attrs.length) return '';
  return `<pageSetup ${attrs.join(' ')}/>`;
}

function headerFooterXml(sheet) {
  const hf = sheet._headerFooter;
  if (!hf) return '';
  const parts = [];
  if (hf.oddHeader) parts.push(`<oddHeader>${escapeXml(hf.oddHeader)}</oddHeader>`);
  if (hf.oddFooter) parts.push(`<oddFooter>${escapeXml(hf.oddFooter)}</oddFooter>`);
  if (hf.evenHeader) parts.push(`<evenHeader>${escapeXml(hf.evenHeader)}</evenHeader>`);
  if (hf.evenFooter) parts.push(`<evenFooter>${escapeXml(hf.evenFooter)}</evenFooter>`);
  if (hf.firstHeader) parts.push(`<firstHeader>${escapeXml(hf.firstHeader)}</firstHeader>`);
  if (hf.firstFooter) parts.push(`<firstFooter>${escapeXml(hf.firstFooter)}</firstFooter>`);
  if (!parts.length) return '';
  const df = hf.differentFirst ? ' differentFirst="1"' : '';
  const de = hf.differentOddEven ? ' differentOddEven="1"' : '';
  return `<headerFooter${df}${de}>${parts.join('')}</headerFooter>`;
}

function rowBreaksXml(sheet) {
  const brks = sheet._rowBreaks;
  if (!brks.length) return '';
  const items = brks.map(r => `<brk id="${r}" max="16383" man="1"/>`).join('');
  return `<rowBreaks count="${brks.length}" manualBreakCount="${brks.length}">${items}</rowBreaks>`;
}

function colBreaksXml(sheet) {
  const brks = sheet._colBreaks;
  if (!brks.length) return '';
  const items = brks.map(c => `<brk id="${c}" max="1048575" man="1"/>`).join('');
  return `<colBreaks count="${brks.length}" manualBreakCount="${brks.length}">${items}</colBreaks>`;
}

function cfvoXml(cfvo) {
  if (!cfvo) return '';
  const type = cfvo.type ?? 'num';
  const val = cfvo.val !== undefined ? ` val="${cfvo.val}"` : '';
  return `<cfvo type="${type}"${val}/>`;
}

function conditionalFormattingXml(sheet, ctx) {
  const rules = sheet._cfRules;
  if (!rules.length) return '';
  const groups = new Map();
  for (const r of rules) {
    const list = groups.get(r.sqref) ?? [];
    list.push(r);
    groups.set(r.sqref, list);
  }
  const parts = [];
  let priority = 1;
  for (const [sqref, ruleList] of groups) {
    const cfRules = ruleList.map((r) => {
      const p = priority++;
      const type = r.type;
      if (type === 'colorScale') {
        const minCfvo = cfvoXml(r.min ?? { type: 'min' });
        const midCfvo = r.mid ? cfvoXml(r.mid) : '';
        const maxCfvo = cfvoXml(r.max ?? { type: 'max' });
        const minColor = `<color rgb="${r.min?.color ?? 'FFF8696B'}"/>`;
        const midColor = r.mid ? `<color rgb="${r.mid.color}"/>` : '';
        const maxColor = `<color rgb="${r.max?.color ?? 'FF63BE7B'}"/>`;
        return `<cfRule type="colorScale" priority="${p}"><colorScale>${minCfvo}${midCfvo}${maxCfvo}${minColor}${midColor}${maxColor}</colorScale></cfRule>`;
      }
      if (type === 'dataBar') {
        const minV = cfvoXml(r.min ?? { type: 'min' });
        const maxV = cfvoXml(r.max ?? { type: 'max' });
        const color = r.color ?? 'FF638EC6';
        return `<cfRule type="dataBar" priority="${p}"><dataBar>${minV}${maxV}<color rgb="${color}"/></dataBar></cfRule>`;
      }
      if (type === 'iconSet') {
        const name = r.iconSet ?? '3TrafficLights1';
        const thresholds = r.thresholds ?? [
          { type: 'percent', val: 0 },
          { type: 'percent', val: 33 },
          { type: 'percent', val: 67 },
        ];
        const cfvos = thresholds.map((t) => cfvoXml(t)).join('');
        const reverse = r.reverse ? ' reverse="1"' : '';
        const showValue = r.showValue === false ? ' showValue="0"' : '';
        return `<cfRule type="iconSet" priority="${p}"><iconSet iconSet="${name}"${reverse}${showValue}>${cfvos}</iconSet></cfRule>`;
      }
      if (type === 'top10') {
        const dxfId = r.style ? ctx.styles.dxfId(r.style) : undefined;
        const dxfAttr = dxfId !== undefined ? ` dxfId="${dxfId}"` : '';
        const rank = r.rank ?? 10;
        const percent = r.percent ? ' percent="1"' : '';
        const bottom = r.bottom ? ' bottom="1"' : '';
        return `<cfRule type="top10" priority="${p}"${dxfAttr} rank="${rank}"${percent}${bottom}/>`;
      }
      if (type === 'aboveAverage') {
        const dxfId = r.style ? ctx.styles.dxfId(r.style) : undefined;
        const dxfAttr = dxfId !== undefined ? ` dxfId="${dxfId}"` : '';
        const below = r.aboveAverage === false ? ' aboveAverage="0"' : '';
        const eq = r.equalAverage ? ' equalAverage="1"' : '';
        const stdDev = r.stdDev ? ` stdDev="${r.stdDev}"` : '';
        return `<cfRule type="aboveAverage" priority="${p}"${dxfAttr}${below}${eq}${stdDev}/>`;
      }
      if (type === 'duplicateValues' || type === 'uniqueValues') {
        const dxfId = r.style ? ctx.styles.dxfId(r.style) : undefined;
        const dxfAttr = dxfId !== undefined ? ` dxfId="${dxfId}"` : '';
        return `<cfRule type="${type}" priority="${p}"${dxfAttr}/>`;
      }
      if (type === 'containsText' || type === 'notContainsText' || type === 'beginsWith' || type === 'endsWith') {
        const dxfId = r.style ? ctx.styles.dxfId(r.style) : undefined;
        const dxfAttr = dxfId !== undefined ? ` dxfId="${dxfId}"` : '';
        const text = escapeXml(r.text ?? '');
        const operatorMap = { containsText: 'containsText', notContainsText: 'notContains', beginsWith: 'beginsWith', endsWith: 'endsWith' };
        const op = operatorMap[type];
        const ref = sqref.split(':')[0] ?? 'A1';
        const formulaMap = { containsText: `NOT(ISERROR(SEARCH("${text}",${ref})))`, notContainsText: `ISERROR(SEARCH("${text}",${ref}))`, beginsWith: `LEFT(${ref},${text.length})="${text}"`, endsWith: `RIGHT(${ref},${text.length})="${text}"` };
        return `<cfRule type="${type}" priority="${p}"${dxfAttr} operator="${op}" text="${text}"><formula>${escapeXml(formulaMap[type])}</formula></cfRule>`;
      }
      if (type === 'containsBlanks' || type === 'notContainsBlanks' || type === 'containsErrors' || type === 'notContainsErrors') {
        const dxfId = r.style ? ctx.styles.dxfId(r.style) : undefined;
        const dxfAttr = dxfId !== undefined ? ` dxfId="${dxfId}"` : '';
        const ref = sqref.split(':')[0] ?? 'A1';
        const formulaMap = { containsBlanks: `LEN(TRIM(${ref}))=0`, notContainsBlanks: `LEN(TRIM(${ref}))>0`, containsErrors: `ISERROR(${ref})`, notContainsErrors: `NOT(ISERROR(${ref}))` };
        return `<cfRule type="${type}" priority="${p}"${dxfAttr}><formula>${escapeXml(formulaMap[type])}</formula></cfRule>`;
      }
      if (type === 'timePeriod') {
        const dxfId = r.style ? ctx.styles.dxfId(r.style) : undefined;
        const dxfAttr = dxfId !== undefined ? ` dxfId="${dxfId}"` : '';
        const period = r.timePeriod ?? 'today';
        return `<cfRule type="timePeriod" priority="${p}"${dxfAttr} timePeriod="${period}"/>`;
      }
      if (type === 'expression') {
        const dxfId = r.style ? ctx.styles.dxfId(r.style) : undefined;
        const dxfAttr = dxfId !== undefined ? ` dxfId="${dxfId}"` : '';
        return `<cfRule type="expression" priority="${p}"${dxfAttr}><formula>${escapeXml(r.formula ?? '')}</formula></cfRule>`;
      }
      // cellIs (default)
      const dxfId = r.style ? ctx.styles.dxfId(r.style) : undefined;
      const dxfAttr = dxfId !== undefined ? ` dxfId="${dxfId}"` : '';
      const op = r.operator ?? 'greaterThan';
      const f1 = r.formula !== undefined ? `<formula>${escapeXml(String(r.formula))}</formula>` : '';
      const f2 = r.formula2 !== undefined ? `<formula>${escapeXml(String(r.formula2))}</formula>` : '';
      return `<cfRule type="cellIs" priority="${p}"${dxfAttr} operator="${op}">${f1}${f2}</cfRule>`;
    });
    parts.push(`<conditionalFormatting sqref="${sqref}">${cfRules.join('')}</conditionalFormatting>`);
  }
  return parts.join('');
}

function tablePartsXml(tables, sheetRels) {
  if (!tables.length) return '';
  const refs = tables.map((t, i) => {
    const rId = sheetRels.add('table', `../tables/table${t._globalId}.xml`);
    return `<tablePart r:id="${rId}"/>`;
  });
  return `<tableParts count="${refs.length}">${refs.join('')}</tableParts>`;
}

function tableXml(t) {
  const ref = `${encodeCell(t.top, t.left)}:${encodeCell(t.bottom, t.right)}`;
  const cols = t.columnNames.map((name, i) =>
    `<tableColumn id="${i + 1}" name="${escapeXml(name)}"/>`
  ).join('');
  const totalRowAttrs = t.totalRow ? ' totalsRowCount="1"' : ' totalsRowShown="0"';
  const autoFilterRef = t.totalRow
    ? `${encodeCell(t.top, t.left)}:${encodeCell(t.bottom - 1, t.right)}`
    : ref;
  return XML_HEADER
    + `<table xmlns="${NS_MAIN}" id="${t._globalId}" name="${escapeXml(t.name)}" displayName="${escapeXml(t.name)}"`
    + ` ref="${ref}"${totalRowAttrs}>`
    + `<autoFilter ref="${autoFilterRef}"/>`
    + `<tableColumns count="${t.columnNames.length}">${cols}</tableColumns>`
    + `<tableStyleInfo name="${escapeXml(t.style)}" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>`
    + '</table>';
}

function worksheetXml(sheet, ctx, isFirst, sheetRels, legacyDrawingRId, drawingRId) {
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
    const outline = sheet._rowOutlineFor(row);
    if (outline) {
      rowAttrs.push(` outlineLevel="${outline.level}"`);
      if (outline.collapsed) rowAttrs.push(' collapsed="1"');
    }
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

  const hyperlinks = hyperlinksXml(sheet, sheetRels);
  const legacyDrawing = legacyDrawingRId ? `<legacyDrawing r:id="${legacyDrawingRId}"/>` : '';
  const tables = sheet._tables;
  const tableParts = tablePartsXml(tables, sheetRels);

  return XML_HEADER
    + `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">`
    + tabColorXml(sheet)
    + `<dimension ref="${dimension}"/>`
    + sheetViewXml(sheet, isFirst)
    + '<sheetFormatPr defaultRowHeight="15"/>'
    + colsXml(sheet, widths, ctx)
    + (rows.length ? `<sheetData>${rows.join('')}</sheetData>` : '<sheetData/>')
    + sheetProtectionXml(sheet)
    + autoFilterXml(sheet)
    + mergeCellsXml(sheet._mergeRefs)
    + conditionalFormattingXml(sheet, ctx)
    + dataValidationsXml(sheet)
    + hyperlinks
    + pageMarginsXml(sheet)
    + pageSetupXml(sheet)
    + headerFooterXml(sheet)
    + rowBreaksXml(sheet)
    + colBreaksXml(sheet)
    + (drawingRId ? `<drawing r:id="${drawingRId}"/>` : '')
    + legacyDrawing
    + tableParts
    + '</worksheet>';
}

function definedNamesXml(entries) {
  if (!entries.length) return '';
  const xml = entries.map((e) => {
    const attrs = [`name="${escapeXml(e.name)}"`];
    if (e.localSheetId !== undefined) attrs.push(`localSheetId="${e.localSheetId}"`);
    if (e.hidden) attrs.push('hidden="1"');
    if (e.comment) attrs.push(`comment="${escapeXml(e.comment)}"`);
    return `<definedName ${attrs.join(' ')}>${escapeXml(e.formula)}</definedName>`;
  }).join('');
  return `<definedNames>${xml}</definedNames>`;
}

function workbookProtectionXml(wb) {
  const p = wb._workbookProtection;
  if (!p) return '';
  const attrs = [];
  if (p.lockStructure) attrs.push('lockStructure="1"');
  if (p.lockWindows) attrs.push('lockWindows="1"');
  return `<workbookProtection ${attrs.join(' ')}/>`;
}

function workbookXml(sheets, date1904, definedNames, workbook) {
  const entries = sheets
    .map((s, i) => {
      const state = s.hidden ? ' state="hidden"' : '';
      return `<sheet name="${escapeXml(s.name)}" sheetId="${i + 1}"${state} r:id="rId${i + 1}"/>`;
    })
    .join('');
  return XML_HEADER
    + `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">`
    + (date1904 ? '<workbookPr date1904="1"/>' : '')
    + (workbook ? workbookProtectionXml(workbook) : '')
    + '<bookViews><workbookView activeTab="0"/></bookViews>'
    + `<sheets>${entries}</sheets>`
    + definedNamesXml(definedNames)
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

/** Collects relationships for a single worksheet part. */
class SheetRels {
  #rels = [];
  #counter = 0;

  /** Returns the generated rId. */
  add(kind, target, targetMode) {
    const rId = `rId${++this.#counter}`;
    this.#rels.push({ rId, kind, target, targetMode });
    return rId;
  }

  isEmpty() { return this.#rels.length === 0; }

  toXml() {
    const items = this.#rels.map((r) => {
      const type = `${REL_TYPE}/${r.kind}`;
      const mode = r.targetMode ? ` TargetMode="${r.targetMode}"` : '';
      return `<Relationship Id="${r.rId}" Type="${type}" Target="${escapeXml(r.target)}"${mode}/>`;
    }).join('');
    return `${XML_HEADER}<Relationships xmlns="${NS_PKG_REL}">${items}</Relationships>`;
  }
}

function commentsXml(sheet) {
  const authors = [];
  const authorIndex = new Map();
  const items = [];
  for (const cell of sheet._comments()) {
    const c = cell._comment;
    let aId = authorIndex.get(c.author);
    if (aId === undefined) {
      aId = authors.length;
      authors.push(c.author);
      authorIndex.set(c.author, aId);
    }
    const ref = encodeCell(cell.row, cell.col);
    const lines = c.text.split(/\r?\n/);
    const authorLine = c.showAuthor ? `<r><rPr><b/><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr>${textElement(c.author + ':\n')}</r>` : '';
    const body = lines.map((line, i) => {
      const prefix = i === 0 ? '' : '\n';
      return `<r><rPr><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr>${textElement(prefix + line)}</r>`;
    }).join('');
    items.push(`<comment ref="${ref}" authorId="${aId}"><text>${authorLine}${body}</text></comment>`);
  }
  if (!items.length) return null;
  return XML_HEADER
    + `<comments xmlns="${NS_MAIN}">`
    + `<authors>${authors.map((a) => `<author>${escapeXml(a)}</author>`).join('')}</authors>`
    + `<commentList>${items.join('')}</commentList>`
    + '</comments>';
}

function vmlDrawingXml(sheet) {
  // One <v:shape> per comment; attached via <x:ClientData ObjectType="Note"/>.
  // Each shape points to its anchor row/column with <x:Anchor>.
  const shapes = [];
  let shapeId = 1025;
  for (const cell of sheet._comments()) {
    const c = cell._comment;
    const row0 = cell.row - 1;
    const col0 = cell.col - 1;  // 0-based for VML/ClientData
    const widthPt = c.width;
    const heightPt = c.height;
    // Anchor: {startCol, startDx, startRow, startDy, endCol, endDx, endRow, endDy}
    // (dx/dy are in 1024ths of the cell). A typical note starts just right of
    // its anchor cell and spans a few rows/cols.
    const endCol = col0 + 2;
    const endRow = row0 + Math.max(3, Math.ceil(heightPt / 20));
    const anchor = `${col0 + 1}, 15, ${row0}, 10, ${endCol + 1}, 31, ${endRow}, 4`;
    const fill = (c.fill || '#FFFFE1').toLowerCase();
    shapes.push(
      `<v:shape id="_x0000_s${shapeId++}" type="#_x0000_t202" fillcolor="${fill}"`
      + ' o:insetmode="auto"'
      + ` style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:${widthPt}pt;height:${heightPt}pt;z-index:1;visibility:${c.visible ? 'visible' : 'hidden'}">`
      + `<v:fill color2="${fill}"/><v:shadow color="#000000" obscured="t"/><v:path o:connecttype="none"/>`
      + '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"/></v:textbox>'
      + `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${anchor}</x:Anchor>`
      + `<x:AutoFill>False</x:AutoFill><x:Row>${row0}</x:Row><x:Column>${col0}</x:Column>`
      + (c.visible ? '<x:Visible/>' : '')
      + '</x:ClientData>'
      + '</v:shape>'
    );
  }
  if (!shapes.length) return null;
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    + '<xml xmlns:v="urn:schemas-microsoft-com:vml"'
    + ' xmlns:o="urn:schemas-microsoft-com:office:office"'
    + ' xmlns:x="urn:schemas-microsoft-com:office:excel">'
    + '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>'
    + '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">'
    + '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>'
    + shapes.join('')
    + '</xml>';
}

function rootRelsXml() {
  return XML_HEADER
    + `<Relationships xmlns="${NS_PKG_REL}">`
    + `<Relationship Id="rId1" Type="${REL_TYPE}/officeDocument" Target="xl/workbook.xml"/>`
    + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
    + `<Relationship Id="rId3" Type="${REL_TYPE}/extended-properties" Target="docProps/app.xml"/>`
    + '</Relationships>';
}

const NS_CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

function imageAnchorXml(img, rId, id) {
  if (img.to) {
    return '<xdr:twoCellAnchor>'
      + `<xdr:from><xdr:col>${img.from.col - 1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${img.from.row - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`
      + `<xdr:to><xdr:col>${img.to.col - 1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${img.to.row - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>`
      + `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="Image ${id - 1}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>`
      + `<xdr:blipFill><a:blip xmlns:r="${NS_REL}" r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>`
      + '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
      + '<xdr:clientData/></xdr:twoCellAnchor>';
  }
  const cx = (img.width ?? 200) * EMU_PER_PX;
  const cy = (img.height ?? 200) * EMU_PER_PX;
  return '<xdr:twoCellAnchor editAs="oneCell">'
    + `<xdr:from><xdr:col>${img.from.col - 1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${img.from.row - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`
    + `<xdr:to><xdr:col>${img.from.col - 1}</xdr:col><xdr:colOff>${cx}</xdr:colOff><xdr:row>${img.from.row - 1}</xdr:row><xdr:rowOff>${cy}</xdr:rowOff></xdr:to>`
    + `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="Image ${id - 1}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>`
    + `<xdr:blipFill><a:blip xmlns:r="${NS_REL}" r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>`
    + '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
    + '<xdr:clientData/></xdr:twoCellAnchor>';
}

function chartAnchorXml(chart, rId, id) {
  return '<xdr:twoCellAnchor>'
    + `<xdr:from><xdr:col>${chart.from.col - 1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${chart.from.row - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`
    + `<xdr:to><xdr:col>${chart.to.col - 1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${chart.to.row - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>`
    + `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Chart ${id - 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>`
    + '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
    + `<a:graphic><a:graphicData uri="${NS_CHART}"><c:chart xmlns:c="${NS_CHART}" xmlns:r="${NS_REL}" r:id="${rId}"/></a:graphicData></a:graphic>`
    + '</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>';
}

function drawingXml(imageAnchors, chartAnchors) {
  return XML_HEADER
    + `<xdr:wsDr xmlns:xdr="${NS_DRW_SS}" xmlns:a="${NS_DRW}">`
    + imageAnchors.join('')
    + chartAnchors.join('')
    + '</xdr:wsDr>';
}

function chartTitleXml(title) {
  if (!title) return '<c:autoTitleDeleted val="1"/>';
  return '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>'
    + `<a:p><a:r><a:t>${escapeXml(title)}</a:t></a:r></a:p>`
    + '</c:rich></c:tx><c:overlay val="0"/></c:title>';
}

function seriesXml(ser, idx, chartType) {
  const parts = [`<c:idx val="${idx}"/><c:order val="${idx}"/>`];
  if (ser.name) {
    if (ser.name.includes('!')) parts.push(`<c:tx><c:strRef><c:f>${escapeXml(ser.name)}</c:f></c:strRef></c:tx>`);
    else parts.push(`<c:tx><c:v>${escapeXml(ser.name)}</c:v></c:tx>`);
  }
  if (chartType === 'scatter') {
    if (ser.categories) parts.push(`<c:xVal><c:numRef><c:f>${escapeXml(ser.categories)}</c:f></c:numRef></c:xVal>`);
    if (ser.values) parts.push(`<c:yVal><c:numRef><c:f>${escapeXml(ser.values)}</c:f></c:numRef></c:yVal>`);
  } else {
    if (ser.categories) parts.push(`<c:cat><c:strRef><c:f>${escapeXml(ser.categories)}</c:f></c:strRef></c:cat>`);
    if (ser.values) parts.push(`<c:val><c:numRef><c:f>${escapeXml(ser.values)}</c:f></c:numRef></c:val>`);
  }
  return `<c:ser>${parts.join('')}</c:ser>`;
}

function chartBodyXml(chart) {
  const type = chart.type;
  const series = chart.series.map((s, i) => seriesXml(s, i, type)).join('');
  const catAxId = 1, valAxId = 2;

  if (type === 'pie' || type === 'doughnut') {
    const tag = type === 'pie' ? 'c:pieChart' : 'c:doughnutChart';
    return `<${tag}><c:varyColors val="1"/>${series}</${tag}>`;
  }

  const axIds = `<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/>`;
  const catAx = `<c:catAx><c:axId val="${catAxId}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="${valAxId}"/></c:catAx>`;
  const valAx = `<c:valAx><c:axId val="${valAxId}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="${catAxId}"/></c:valAx>`;

  if (type === 'scatter') {
    const scatAx = `<c:valAx><c:axId val="${catAxId}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="${valAxId}"/></c:valAx>`;
    return `<c:scatterChart><c:scatterStyle val="lineMarker"/>${series}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:scatterChart>${scatAx}${valAx}`;
  }

  if (type === 'bar' || type === 'column') {
    const dir = type === 'bar' ? 'bar' : 'col';
    const grouping = chart.grouping ?? 'clustered';
    return `<c:barChart><c:barDir val="${dir}"/><c:grouping val="${grouping}"/>${series}${axIds}</c:barChart>${catAx}${valAx}`;
  }

  if (type === 'line') {
    const grouping = chart.grouping ?? 'standard';
    return `<c:lineChart><c:grouping val="${grouping}"/>${series}${axIds}</c:lineChart>${catAx}${valAx}`;
  }

  if (type === 'area') {
    const grouping = chart.grouping ?? 'standard';
    return `<c:areaChart><c:grouping val="${grouping}"/>${series}${axIds}</c:areaChart>${catAx}${valAx}`;
  }

  // fallback: bar
  return `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${series}${axIds}</c:barChart>${catAx}${valAx}`;
}

function chartXml(chart) {
  const legendPos = chart.legend && chart.legend !== 'none'
    ? `<c:legend><c:legendPos val="${chart.legend === 'top' ? 't' : chart.legend === 'left' ? 'l' : chart.legend === 'right' ? 'r' : 'b'}"/></c:legend>`
    : '';
  return XML_HEADER
    + `<c:chartSpace xmlns:c="${NS_CHART}" xmlns:a="${NS_DRW}" xmlns:r="${NS_REL}">`
    + '<c:chart>'
    + chartTitleXml(chart.title)
    + '<c:plotArea><c:layout/>'
    + chartBodyXml(chart)
    + '</c:plotArea>'
    + legendPos
    + '<c:plotVisOnly val="1"/>'
    + '</c:chart>'
    + '</c:chartSpace>';
}

class DrawingRelBuilder {
  #items = [];
  addImage(globalIndex, ext) {
    const rId = `rId${this.#items.length + 1}`;
    this.#items.push({ rId, target: `../media/image${globalIndex + 1}.${ext}` , type: 'image' });
    return rId;
  }
  addChart(globalChartIndex) {
    const rId = `rId${this.#items.length + 1}`;
    this.#items.push({ rId, target: `../charts/chart${globalChartIndex + 1}.xml`, type: 'chart' });
    return rId;
  }
  toXml() {
    const rels = this.#items.map(({ rId, target, type }) => {
      const relType = type === 'chart' ? `${REL_TYPE}/chart` : `${REL_TYPE}/image`;
      return `<Relationship Id="${rId}" Type="${relType}" Target="${target}"/>`;
    }).join('');
    return XML_HEADER + `<Relationships xmlns="${NS_PKG_REL}">${rels}</Relationships>`;
  }
}

function contentTypesXml(sheetCount, commentSheetIndexes, tableIds, drawingSheetIndexes, imageExtensions, chartCount) {
  const sheets = [];
  for (let i = 1; i <= sheetCount; i++) {
    sheets.push(`<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="${CT}.spreadsheetml.worksheet+xml"/>`);
  }
  const commentParts = commentSheetIndexes
    .map((i) => `<Override PartName="/xl/comments${i + 1}.xml" ContentType="${CT}.spreadsheetml.comments+xml"/>`)
    .join('');
  const tableParts = tableIds
    .map((id) => `<Override PartName="/xl/tables/table${id}.xml" ContentType="${CT}.spreadsheetml.table+xml"/>`)
    .join('');
  const drawingParts = drawingSheetIndexes
    .map((i) => `<Override PartName="/xl/drawings/drawing${i + 1}.xml" ContentType="${CT}.drawing+xml"/>`)
    .join('');
  const vmlDefault = commentSheetIndexes.length
    ? '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'
    : '';
  const imgMime = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif' };
  const imgDefaults = [...new Set(imageExtensions)].map((ext) =>
    `<Default Extension="${ext}" ContentType="${imgMime[ext] ?? 'image/png'}"/>`
  ).join('');
  return XML_HEADER
    + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    + '<Default Extension="xml" ContentType="application/xml"/>'
    + vmlDefault
    + imgDefaults
    + `<Override PartName="/xl/workbook.xml" ContentType="${CT}.spreadsheetml.sheet.main+xml"/>`
    + sheets.join('')
    + commentParts
    + tableParts
    + drawingParts
    + Array.from({ length: chartCount ?? 0 }, (_, i) => `<Override PartName="/xl/charts/chart${i + 1}.xml" ContentType="${CT}.drawingml.chart+xml"/>`).join('')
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
function buildWorkbookZip(workbook) {
  const sheets = workbook.sheets;
  const now = new Date();
  const ctx = { strings: new SharedStrings(), styles: new StyleRegistry(), date1904: workbook.date1904 };

  // Build per-sheet relationships and parts first (fills shared strings + styles).
  const sheetRelsList = sheets.map(() => new SheetRels());
  const commentSheetIndexes = [];
  const vmlParts = new Map();   // sheetIndex (0-based) → vml string
  const commentParts = new Map(); // sheetIndex → comments xml

  const allTables = [];
  const drawingSheetIndexes = [];
  const drawingParts = new Map();
  const drawingRelParts = new Map();
  const allImages = [];
  const imageExtensions = [];
  const allCharts = [];

  const sheetParts = sheets.map((sheet, i) => {
    const rels = sheetRelsList[i];
    let legacyRId = null;
    let drawRId = null;
    if (sheet._hasComments) {
      const vml = vmlDrawingXml(sheet);
      const cx = commentsXml(sheet);
      if (vml && cx) {
        commentSheetIndexes.push(i);
        commentParts.set(i, cx);
        vmlParts.set(i, vml);
        legacyRId = rels.add('vmlDrawing', `../drawings/vmlDrawing${i + 1}.vml`);
        rels.add('comments', `../comments${i + 1}.xml`);
      }
    }
    for (const t of sheet._tables) {
      t._globalId = allTables.length + 1;
      allTables.push(t);
    }
    const hasImages = sheet._images.length > 0;
    const hasCharts = sheet._charts.length > 0;
    if (hasImages || hasCharts) {
      drawingSheetIndexes.push(i);
      const dRels = new DrawingRelBuilder();
      let nextId = 2;
      const imgAnchors = sheet._images.map((img) => {
        const gi = allImages.length;
        allImages.push({ buffer: img.buffer, extension: img.extension, globalIndex: gi });
        imageExtensions.push(img.extension);
        const rId = dRels.addImage(gi, img.extension);
        return imageAnchorXml(img, rId, nextId++);
      });
      const chartAnchors = sheet._charts.map((chart) => {
        const ci = allCharts.length;
        allCharts.push(chart);
        const rId = dRels.addChart(ci);
        return chartAnchorXml(chart, rId, nextId++);
      });
      drawingParts.set(i, drawingXml(imgAnchors, chartAnchors));
      drawingRelParts.set(i, dRels.toXml());
      drawRId = rels.add('drawing', `../drawings/drawing${i + 1}.xml`);
    }
    return worksheetXml(sheet, ctx, i === 0, rels, legacyRId, drawRId);
  });

  const zip = new ZipWriter();
  zip.add('[Content_Types].xml', contentTypesXml(sheets.length, commentSheetIndexes, allTables.map((t) => t._globalId), drawingSheetIndexes, imageExtensions, allCharts.length));
  zip.add('_rels/.rels', rootRelsXml());
  zip.add('docProps/core.xml', corePropsXml(workbook.properties, now));
  zip.add('docProps/app.xml', appPropsXml(workbook.properties, sheets));
  const allDefinedNames = [...(workbook.definedNames || [])];
  sheets.forEach((sheet, i) => {
    if (sheet._printArea) {
      allDefinedNames.push({ name: '_xlnm.Print_Area', localSheetId: i, formula: sheet._printArea });
    }
    const pt = sheet._printTitles;
    if (pt) {
      const parts = [];
      if (pt.rows) parts.push(`${sheet.name}!${pt.rows}`);
      if (pt.cols) parts.push(`${sheet.name}!${pt.cols}`);
      if (parts.length) {
        allDefinedNames.push({ name: '_xlnm.Print_Titles', localSheetId: i, formula: parts.join(',') });
      }
    }
  });
  zip.add('xl/workbook.xml', workbookXml(sheets, workbook.date1904, allDefinedNames, workbook));
  zip.add('xl/_rels/workbook.xml.rels', workbookRelsXml(sheets.length));
  zip.add('xl/styles.xml', ctx.styles.toXml());
  sheetParts.forEach((xml, i) => zip.add(`xl/worksheets/sheet${i + 1}.xml`, xml));
  sheetRelsList.forEach((rels, i) => {
    if (!rels.isEmpty()) zip.add(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, rels.toXml());
  });
  for (const [i, xml] of commentParts) zip.add(`xl/comments${i + 1}.xml`, xml);
  for (const [i, xml] of vmlParts) zip.add(`xl/drawings/vmlDrawing${i + 1}.vml`, xml);
  for (const t of allTables) zip.add(`xl/tables/table${t._globalId}.xml`, tableXml(t));
  for (const [i, xml] of drawingParts) {
    zip.add(`xl/drawings/drawing${i + 1}.xml`, xml);
    zip.add(`xl/drawings/_rels/drawing${i + 1}.xml.rels`, drawingRelParts.get(i));
  }
  for (const img of allImages) zip.add(`xl/media/image${img.globalIndex + 1}.${img.extension}`, img.buffer);
  for (let ci = 0; ci < allCharts.length; ci++) zip.add(`xl/charts/chart${ci + 1}.xml`, chartXml(allCharts[ci]));
  zip.add('xl/sharedStrings.xml', ctx.strings.toXml());
  return zip;
}

export function writeXlsx(workbook) {
  return buildWorkbookZip(workbook).toUint8Array();
}

export async function writeXlsxAsync(workbook) {
  return buildWorkbookZip(workbook).toUint8ArrayAsync();
}

export const _internal = { worksheetXml, SharedStrings, estimateNumberWidth, SheetRels };
