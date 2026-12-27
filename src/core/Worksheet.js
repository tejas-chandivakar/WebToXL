import { Cell } from './Cell.js';
import { Formula } from './Formula.js';
import { Hyperlink } from './Hyperlink.js';
import { Comment } from './Comment.js';
import { decodeCell, encodeCell, lettersToColumn, MAX_ROWS, MAX_COLS } from '../utils/cellRef.js';
import { detectType } from '../format/detect.js';
import { normalizeFill, normalizeFont, normalizeBorder, normalizeAlignment, mergeStyle } from '../format/style.js';

const FORBIDDEN_NAME_CHARS = /[\[\]:*?/\\]/;

function excelPasswordHash(pwd) {
  let hash = 0;
  for (let i = pwd.length - 1; i >= 0; i--) {
    hash ^= pwd.charCodeAt(i);
    hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7FFF);
  }
  hash ^= pwd.length;
  hash ^= 0xCE4B;
  return hash.toString(16).toUpperCase().padStart(4, '0');
}

function detectImageType(buf) {
  if (buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4E && buf[3] === 0x47) return 'png';
  if (buf[0] === 0xFF && buf[1] === 0xD8) return 'jpeg';
  if (buf[0] === 0x47 && buf[1] === 0x49 && buf[2] === 0x46) return 'gif';
  return null;
}

function resolveColumn(c) {
  if (typeof c === 'number') return c;
  if (typeof c === 'string') return lettersToColumn(c);
  throw new TypeError('Column must be a 1-based number or letters');
}

/** Throws if the name is not a legal Excel sheet name. */
export function validateSheetName(name) {
  if (typeof name !== 'string' || name.trim() === '') throw new TypeError('Sheet name must be a non-empty string');
  if (name.length > 31) throw new RangeError(`Sheet name "${name}" is longer than 31 characters`);
  if (FORBIDDEN_NAME_CHARS.test(name)) throw new RangeError(`Sheet name "${name}" contains one of [ ] : * ? / \\`);
  if (name.startsWith("'") || name.endsWith("'")) throw new RangeError(`Sheet name "${name}" cannot start or end with an apostrophe`);
  if (name.toLowerCase() === 'history') throw new RangeError('"History" is reserved by Excel');
}

export class Worksheet {
  /** @type {Map<number, Map<number, Cell>>} row → (col → cell) */
  #rows = new Map();
  #maxRow = 0;
  #maxCol = 0;
  #minRow = Infinity;
  #minCol = Infinity;

  /** @type {{top:number,left:number,bottom:number,right:number}[]} */
  #merges = [];
  /** @type {Map<number, { width?:number, hidden?:boolean, style?:object }>} */
  #columns = new Map();
  /** @type {Map<number, { height?:number, hidden?:boolean, style?:object }>} */
  #rowProps = new Map();

  /** @type {object | null} freeze / split pane spec */
  #pane = null;
  /** @type {object} sheet-view flags */
  #view = { showGridLines: true, showRowColHeaders: true, zoomScale: null, rightToLeft: false, tabSelected: false, topLeftCell: null };
  #hidden = false;
  #tabColor = null;
  /** @type {string | null} auto-filter range */
  #autoFilter = null;
  /** @type {Array<{top:number,left:number,bottom:number,right:number,name:string,style:string|null,totalRow:boolean,columnNames:string[]}>} */
  #tables = [];
  /** @type {Array<{sqref:string,type:string,operator?:string,formula1?:string,formula2?:string,allowBlank?:boolean,showDropDown?:boolean,showInputMessage?:boolean,promptTitle?:string,prompt?:string,showErrorMessage?:boolean,errorTitle?:string,error?:string,errorStyle?:string}>} */
  #validations = [];
  /** @type {Array} conditional formatting rules */
  #cfRules = [];
  /** @type {Array<{buffer:Uint8Array,extension:string,from:{row:number,col:number},to?:{row:number,col:number},width?:number,height?:number}>} */
  #images = [];
  /** @type {Array} charts */
  #charts = [];
  /** @type {object|null} sheet protection */
  #protection = null;
  /** @type {object|null} page setup */
  #pageSetup = null;
  /** @type {object|null} header/footer */
  #headerFooter = null;
  /** @type {string|null} print area */
  #printArea = null;
  /** @type {{rows?:string,cols?:string}|null} print titles */
  #printTitles = null;
  /** @type {number[]} row page breaks (1-based) */
  #rowBreaks = [];
  /** @type {number[]} column page breaks (1-based) */
  #colBreaks = [];
  /** @type {Array<{min:number,max:number,level:number,collapsed?:boolean,hidden?:boolean}>} */
  #colOutline = [];
  /** @type {Map<number, {level:number,collapsed?:boolean}>} */
  #rowOutline = new Map();

  constructor(workbook, name) {
    validateSheetName(name);
    this.workbook = workbook;
    this.name = name;
  }

  // --- View, freeze, tab color, hidden ----------------------------------

  /**
   * Freezes rows above / columns left of the split.
   *   freeze({ row: 1 })                — freeze top row
   *   freeze({ col: 1 })                — freeze first column
   *   freeze({ row: 1, col: 1 })        — freeze header + leftmost column
   *   freeze({ row: 2, col: 1, topLeft: 'B3' })
   */
  freeze(spec = {}) {
    const row = Number(spec.row) || 0;
    const col = Number(spec.col) || 0;
    if (!row && !col) { this.#pane = null; return this; }
    const topLeft = spec.topLeft ?? encodeCell((row || 0) + 1, (col || 0) + 1);
    this.#pane = {
      type: 'frozen',
      xSplit: col, ySplit: row,
      topLeftCell: topLeft,
      activePane: col && row ? 'bottomRight' : col ? 'topRight' : 'bottomLeft',
    };
    return this;
  }

  /** Split (non-frozen) pane. Rare, but supported. */
  split(spec = {}) {
    const row = Number(spec.row) || 0;
    const col = Number(spec.col) || 0;
    this.#pane = {
      type: 'split',
      xSplit: col, ySplit: row,
      topLeftCell: spec.topLeft ?? null,
      activePane: 'bottomRight',
    };
    return this;
  }

  /** Hides this sheet. Pass false to show again. At least one sheet must stay visible. */
  hide(on = true) {
    this.#hidden = Boolean(on);
    return this;
  }
  get hidden() { return this.#hidden; }

  /** Tab color — css color, or null to clear. */
  tabColor(value) {
    this.#tabColor = value || null;
    return this;
  }

  /** Sheet view flags. Pass `{ showGridLines:false }` and so on. */
  view(spec = {}) {
    if ('showGridLines' in spec) this.#view.showGridLines = Boolean(spec.showGridLines);
    if ('showRowColHeaders' in spec) this.#view.showRowColHeaders = Boolean(spec.showRowColHeaders);
    if ('zoomScale' in spec) this.#view.zoomScale = spec.zoomScale ? Number(spec.zoomScale) : null;
    if ('rightToLeft' in spec) this.#view.rightToLeft = Boolean(spec.rightToLeft);
    if ('topLeftCell' in spec) this.#view.topLeftCell = spec.topLeftCell || null;
    return this;
  }

  /** Turns on an auto-filter over a range or the current used range. */
  autoFilter(range) {
    if (range === false) { this.#autoFilter = null; return this; }
    if (range === undefined || range === true) {
      const d = this.dimensions;
      if (!d) return this;
      this.#autoFilter = `${encodeCell(d.top, d.left)}:${encodeCell(d.bottom, d.right)}`;
    } else {
      this.#autoFilter = String(range);
    }
    return this;
  }

  /** Registers an Excel Table (ListObject) over a range. */
  addTable(range, options = {}) {
    const [a, b] = String(range).split(':');
    if (!b) throw new RangeError(`addTable needs a range like "A1:D20" (got "${range}")`);
    const tl = decodeCell(a); const br = decodeCell(b);
    const top = Math.min(tl.row, br.row);
    const bottom = Math.max(tl.row, br.row);
    const left = Math.min(tl.col, br.col);
    const right = Math.max(tl.col, br.col);
    const columnNames = [];
    for (let c = left; c <= right; c++) {
      const label = options.columns?.[c - left] ?? this.getValue(top, c) ?? `Column${c - left + 1}`;
      columnNames.push(String(label));
    }
    this.#tables.push({
      top, left, bottom, right,
      name: options.name ?? `Table${this.workbook._nextTableId()}`,
      style: options.style ?? 'TableStyleMedium2',
      totalRow: Boolean(options.totalRow),
      columnNames,
    });
    return this;
  }

  /**
   * Adds a data-validation rule.
   *   addValidation('A2:A100', { type:'list', values:['Low','Medium','High'] })
   *   addValidation('B2:B100', { type:'decimal', operator:'between', formula1:0, formula2:100 })
   *   addValidation('C2:C100', { type:'date', operator:'greaterThan', formula1:'2026-01-01' })
   */
  addValidation(sqref, spec = {}) {
    const type = spec.type ?? 'any';
    const rule = {
      sqref: String(sqref),
      type,
      operator: spec.operator,
      formula1: spec.formula1 !== undefined ? formatValidationValue(type, spec.formula1, spec.values) : undefined,
      formula2: spec.formula2 !== undefined ? formatValidationValue(type, spec.formula2) : undefined,
      allowBlank: spec.allowBlank !== false,
      showDropDown: spec.showDropDown === false ? true : false, // Excel inverts this flag
      showInputMessage: Boolean(spec.prompt),
      promptTitle: spec.promptTitle,
      prompt: spec.prompt,
      showErrorMessage: Boolean(spec.error),
      errorTitle: spec.errorTitle,
      error: spec.error,
      errorStyle: spec.errorStyle ?? 'stop',
    };
    if (type === 'list' && spec.values && !rule.formula1) {
      rule.formula1 = `"${spec.values.map((v) => String(v).replace(/"/g, '""')).join(',')}"`;
    }
    this.#validations.push(rule);
    return this;
  }

  /**
   * Adds a conditional formatting rule.
   *   addConditionalFormat('A1:A100', { type:'cellIs', operator:'greaterThan', formula:'50', style:{font:{bold:true,color:'FF9C0006'},fill:'FFC6EFCE'} })
   *   addConditionalFormat('B1:B100', { type:'colorScale', min:{color:'FFF8696B'}, max:{color:'FF63BE7B'} })
   *   addConditionalFormat('C1:C100', { type:'dataBar', color:'FF638EC6' })
   *   addConditionalFormat('D1:D100', { type:'iconSet', iconSet:'3TrafficLights1' })
   *   addConditionalFormat('E1:E100', { type:'top10', rank:10, style:{fill:'FFFFFF00'} })
   *   addConditionalFormat('F1:F100', { type:'duplicateValues', style:{fill:'FFFFC7CE'} })
   */
  addConditionalFormat(sqref, spec = {}) {
    this.#cfRules.push({ sqref: String(sqref), ...spec });
    return this;
  }

  /**
   * Adds an image to the worksheet.
   *   addImage(pngBuffer, { from: { row: 2, col: 1 }, width: 300, height: 200 })
   *   addImage(jpegBuffer, { type: 'jpeg', from: { row: 1, col: 3 }, to: { row: 10, col: 6 } })
   */
  addImage(buffer, options = {}) {
    const buf = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    const ext = options.type ?? detectImageType(buf);
    if (!ext) throw new TypeError('Cannot detect image type; specify options.type');
    const from = options.from ?? { row: 1, col: 1 };
    const img = { buffer: buf, extension: ext, from };
    if (options.to) img.to = options.to;
    else { img.width = options.width ?? 200; img.height = options.height ?? 200; }
    this.#images.push(img);
    return this;
  }

  /**
   * Adds a chart to the worksheet.
   *   addChart({ type:'bar', title:'Sales', from:{row:1,col:5}, to:{row:15,col:12},
   *     series:[{ name:'Sheet1!$B$1', categories:'Sheet1!$A$2:$A$5', values:'Sheet1!$B$2:$B$5' }] })
   */
  addChart(spec = {}) {
    const chart = {
      type: spec.type ?? 'bar',
      title: spec.title ?? null,
      from: spec.from ?? { row: 1, col: 1 },
      to: spec.to ?? { row: 15, col: 8 },
      series: spec.series ?? [],
      legend: spec.legend ?? 'bottom',
      style: spec.style ?? null,
      grouping: spec.grouping ?? null,
    };
    this.#charts.push(chart);
    return this;
  }

  /**
   * Protects the sheet. password is an optional legacy hash (Excel XOR).
   *   protect({ password: 'secret', sheet: true, objects: true, scenarios: true, formatCells: false })
   */
  protect(opts = {}) {
    this.#protection = { sheet: true, objects: true, scenarios: true, ...opts };
    if (opts.password) {
      this.#protection._hash = excelPasswordHash(opts.password);
      delete this.#protection.password;
    }
    return this;
  }

  /**
   * Page setup: orientation, paper size, margins, scaling, fit-to-page.
   *   pageSetup({ orientation: 'landscape', paperSize: 1, fitToWidth: 1, fitToHeight: 1 })
   */
  pageSetup(opts = {}) {
    this.#pageSetup = { ...this.#pageSetup, ...opts };
    return this;
  }

  /**
   * Header/footer text. Use &L, &C, &R for left/center/right.
   *   headerFooter({ oddHeader: '&CPage &P of &N', oddFooter: '&L&D &R&T' })
   */
  headerFooter(opts = {}) {
    this.#headerFooter = { ...this.#headerFooter, ...opts };
    return this;
  }

  /** Sets the print area. */
  printArea(range) { this.#printArea = range; return this; }

  /** Sets repeating rows/cols for printing. */
  printTitles(opts = {}) { this.#printTitles = opts; return this; }

  /** Adds a horizontal page break before the given row (1-based). */
  addRowPageBreak(row) { this.#rowBreaks.push(row); return this; }

  /** Adds a vertical page break before the given column (1-based). */
  addColPageBreak(col) { this.#colBreaks.push(typeof col === 'string' ? lettersToColumn(col) : col); return this; }

  /** Groups columns or rows. Level 1-7. */
  groupColumns(from, to, { level = 1, collapsed = false, hidden = false } = {}) {
    const a = resolveColumn(from), b = resolveColumn(to);
    this.#colOutline.push({ min: Math.min(a, b), max: Math.max(a, b), level, collapsed, hidden });
    return this;
  }
  groupRows(from, to, { level = 1, collapsed = false } = {}) {
    const a = Math.min(from, to), b = Math.max(from, to);
    for (let r = a; r <= b; r++) this.#rowOutline.set(r, { level, collapsed });
    return this;
  }

  /**
   * Merges a cell range. The top-left cell keeps its value; the rest are
   * cleared. Accepts "A1:B2" or (topRow, leftCol, bottomRow, rightCol).
   */
  merge(rangeOrTop, left, bottom, right) {
    let box;
    if (typeof rangeOrTop === 'string') {
      const [a, b] = rangeOrTop.split(':');
      if (!b) throw new RangeError(`Merge range needs two cells, e.g. "A1:B2" (got "${rangeOrTop}")`);
      const tl = decodeCell(a), br = decodeCell(b);
      box = { top: Math.min(tl.row, br.row), left: Math.min(tl.col, br.col), bottom: Math.max(tl.row, br.row), right: Math.max(tl.col, br.col) };
    } else {
      box = { top: rangeOrTop, left, bottom, right };
    }
    if (box.top === box.bottom && box.left === box.right) throw new RangeError('A merge must cover more than one cell');
    for (const m of this.#merges) {
      if (box.left <= m.right && box.right >= m.left && box.top <= m.bottom && box.bottom >= m.top) {
        throw new RangeError(`Merge ${this.#rangeRef(box)} overlaps existing merge ${this.#rangeRef(m)}`);
      }
    }
    this.#merges.push(box);
    // Clear covered cells apart from the anchor, and make sure the anchor exists.
    this.cell(box.top, box.left);
    for (let r = box.top; r <= box.bottom; r++) {
      for (let c = box.left; c <= box.right; c++) {
        if (r === box.top && c === box.left) continue;
        const existing = this.#rows.get(r)?.get(c);
        if (existing) existing.value = null;
      }
    }
    return this;
  }

  #rangeRef(box) {
    return `${encodeCell(box.top, box.left)}:${encodeCell(box.bottom, box.right)}`;
  }

  /** @internal merge ranges as A1:B2 strings */
  get _mergeRefs() {
    return this.#merges.map((m) => this.#rangeRef(m));
  }

  rename(newName) {
    this.workbook._checkNameFree(newName, this);
    this.name = newName;
    return this;
  }

  #resolve(rowOrRef, col) {
    if (typeof rowOrRef === 'string') return decodeCell(rowOrRef);
    const row = rowOrRef;
    if (!Number.isInteger(row) || row < 1 || row > MAX_ROWS) throw new RangeError(`Row must be 1..${MAX_ROWS}, got ${row}`);
    if (!Number.isInteger(col) || col < 1 || col > MAX_COLS) throw new RangeError(`Column must be 1..${MAX_COLS}, got ${col}`);
    return { row, col };
  }

  /**
   * Returns the cell, creating it if needed.
   * @param {string | number} rowOrRef "B3" or a 1-based row number
   * @param {number} [col] 1-based column when the first argument is a row
   */
  cell(rowOrRef, col) {
    const { row, col: c } = this.#resolve(rowOrRef, col);
    let rowMap = this.#rows.get(row);
    if (!rowMap) {
      rowMap = new Map();
      this.#rows.set(row, rowMap);
    }
    let cell = rowMap.get(c);
    if (!cell) {
      cell = new Cell(row, c);
      rowMap.set(c, cell);
      this.#maxRow = Math.max(this.#maxRow, row);
      this.#maxCol = Math.max(this.#maxCol, c);
      this.#minRow = Math.min(this.#minRow, row);
      this.#minCol = Math.min(this.#minCol, c);
    }
    return cell;
  }

  /**
   * Sets a value.
   *   ws.setValue('A1', 5)
   *   ws.setValue(1, 1, 5)
   *   ws.setValue('A1', '₹1,250', { detectTypes: true })
   *   ws.setValue('A1', 0.25, { numFmt: 'percent' })
   * Options: numFmt, detectTypes, plus any parse option (dateOrder, decimalSeparator...).
   */
  setValue(rowOrRef, ...args) {
    const cell = typeof rowOrRef === 'string' ? this.cell(rowOrRef) : this.cell(rowOrRef, args.shift());
    const [value, options] = args;
    this.#assign(cell, value, options);
    return this;
  }

  #assign(cell, value, options = {}) {
    const parse = { ...this.workbook.parseOptions, ...options };
    if (parse.detectTypes && typeof value === 'string') {
      const detected = detectType(value, parse);
      cell.value = detected.value;
      const fmt = options.numFmt ?? detected.numFmt;
      if (fmt) cell.numFmt = fmt;
    } else {
      cell.value = value;
      if (options.numFmt !== undefined) cell.numFmt = options.numFmt;
    }
  }

  /** Reads a value without creating the cell. */
  getValue(rowOrRef, col) {
    const { row, col: c } = this.#resolve(rowOrRef, col);
    const cell = this.#rows.get(row)?.get(c);
    return cell ? cell.value : null;
  }

  /**
   * Appends a row after the last used row. Returns the new row number.
   * Options: startColumn, detectTypes, numFmt (one format, or an array per column),
   * plus any parse option.
   */
  addRow(values, { startColumn = 1, numFmt, ...options } = {}) {
    if (!Array.isArray(values)) throw new TypeError('addRow expects an array of values');
    const row = this.#maxRow + 1;
    if (row > MAX_ROWS) throw new RangeError(`Sheet "${this.name}" is full (${MAX_ROWS} rows)`);
    values.forEach((value, i) => {
      if (value === undefined || value === null) return;
      const fmt = Array.isArray(numFmt) ? numFmt[i] : numFmt;
      this.#assign(this.cell(row, startColumn + i), value, fmt === undefined || fmt === null ? options : { ...options, numFmt: fmt });
    });
    // Keep blank rows counted, so the next addRow goes below them.
    if (row > this.#maxRow) this.#maxRow = row;
    return row;
  }

  /** Appends several rows. */
  addRows(rows, options) {
    for (const values of rows) this.addRow(values, options);
    return this;
  }

  /** Number of the last row used (0 when empty). */
  get rowCount() {
    return this.#maxRow;
  }

  /** Number of the last column used (0 when empty). */
  get columnCount() {
    return this.#maxCol;
  }

  /** Used range as { top, left, bottom, right }, or null when the sheet has no cells. */
  get dimensions() {
    if (this.#minRow === Infinity) return null;
    return { top: this.#minRow, left: this.#minCol, bottom: this.#maxRow, right: this.#maxCol };
  }

  /** @internal rows sorted by row number, each with cells sorted by column */
  *_sortedRows() {
    const rowNumbers = [...this.#rows.keys()].sort((a, b) => a - b);
    for (const r of rowNumbers) {
      const cells = [...this.#rows.get(r).values()]
        .filter((cell) => !cell.isEmptyForWriter)
        .sort((a, b) => a.col - b.col);
      if (cells.length) yield { row: r, cells, props: this.#rowProps.get(r) ?? null };
    }
  }

  // --- Formulas, links and comments --------------------------------------

  /**
   * Sets a formula.
   *   ws.setFormula('C1', 'SUM(A1:B1)', 0)
   *   ws.setFormula('C1', new Formula('AVERAGE(A1:B1)', 0, { type:'array', ref:'C1:C3' }))
   */
  setFormula(ref, expression, result) {
    const cell = this.cell(ref);
    cell.formula = expression instanceof Formula ? expression : new Formula(expression, result);
    return this;
  }

  /** Writes a shared formula across a range, anchored at the top-left cell. */
  sharedFormula(range, expression, resultsByOffset = {}) {
    const [a, b] = range.split(':');
    if (!b) throw new RangeError(`sharedFormula needs a range like "A1:A10" (got "${range}")`);
    const si = this.workbook._nextSharedFormulaId();
    const tl = decodeCell(a);
    const br = decodeCell(b);
    const top = Math.min(tl.row, br.row);
    const bottom = Math.max(tl.row, br.row);
    const left = Math.min(tl.col, br.col);
    const right = Math.max(tl.col, br.col);
    for (let r = top; r <= bottom; r++) {
      for (let c = left; c <= right; c++) {
        const cell = this.cell(r, c);
        const idx = `${r - top},${c - left}`;
        const result = resultsByOffset[idx] ?? resultsByOffset[`${r},${c}`] ?? null;
        if (r === top && c === left) {
          cell.formula = new Formula(expression, result, { type: 'shared', ref: `${a}:${b}`, si });
        } else {
          cell.formula = new Formula('', result, { type: 'shared', si });
        }
      }
    }
    return this;
  }

  /** Writes an array formula across a range, anchored at the top-left cell. */
  arrayFormula(range, expression, results = null) {
    const [a, b] = range.split(':');
    const ref = b ? `${a}:${b}` : a;
    const tl = decodeCell(a);
    const cell = this.cell(tl.row, tl.col);
    const firstResult = Array.isArray(results) && results.length ? results[0][0] ?? null : null;
    cell.formula = new Formula(expression, firstResult, { type: 'array', ref });
    if (Array.isArray(results)) {
      const br = decodeCell(b || a);
      for (let r = tl.row, ri = 0; r <= br.row; r++, ri++) {
        for (let c = tl.col, ci = 0; c <= br.col; c++, ci++) {
          if (r === tl.row && c === tl.col) continue;
          const v = results[ri]?.[ci];
          if (v !== undefined && v !== null) this.cell(r, c).value = v;
        }
      }
    }
    return this;
  }

  /** Attaches a hyperlink to a cell. */
  setLink(ref, target, options) {
    const cell = this.cell(ref);
    cell.hyperlink(target, options);
    return this;
  }

  /** Attaches a comment / note to a cell. */
  setComment(ref, text, options) {
    this.cell(ref).addComment(text, options);
    return this;
  }

  /** @internal yields every cell that carries a hyperlink */
  *_links() {
    for (const row of this.#rows.values()) {
      for (const cell of row.values()) if (cell._link) yield cell;
    }
  }

  /** @internal yields every cell that carries a comment */
  *_comments() {
    for (const row of this.#rows.values()) {
      for (const cell of row.values()) if (cell._comment) yield cell;
    }
  }

  /** @internal does this sheet have any comments? */
  get _hasComments() {
    for (const row of this.#rows.values()) {
      for (const cell of row.values()) if (cell._comment) return true;
    }
    return false;
  }

  // Internal accessors for the writer ------------------------------------
  get _pane() { return this.#pane; }
  get _viewFlags() { return this.#view; }
  get _tabColor() { return this.#tabColor; }
  get _autoFilter() { return this.#autoFilter; }
  get _tables() { return this.#tables; }
  get _validations() { return this.#validations; }
  get _cfRules() { return this.#cfRules; }
  get _images() { return this.#images; }
  get _charts() { return this.#charts; }
  get _protection() { return this.#protection; }
  get _pageSetup() { return this.#pageSetup; }
  get _headerFooter() { return this.#headerFooter; }
  get _printArea() { return this.#printArea; }
  get _printTitles() { return this.#printTitles; }
  get _rowBreaks() { return this.#rowBreaks; }
  get _colBreaks() { return this.#colBreaks; }
  get _colOutline() { return this.#colOutline; }
  _rowOutlineFor(row) { return this.#rowOutline.get(row) ?? null; }
  get _rowOutlineCount() { return this.#rowOutline.size; }

  // --- Column and row properties -----------------------------------------

  /**
   * Sets properties on a column (1-based number or letters).
   * `column(2, { width: 20 })` — character-unit width like Excel.
   * `column('B', { hidden: true })`
   * `column('C', { style: { font:{bold:true}, fill:'#EEE' } })`
   */
  column(col, props = {}) {
    const n = resolveColumn(col);
    if (!Number.isInteger(n) || n < 1 || n > MAX_COLS) throw new RangeError(`Column must be 1..${MAX_COLS}`);
    const current = this.#columns.get(n) ?? {};
    const next = { ...current };
    if (props.width !== undefined) {
      const w = Number(props.width);
      if (Number.isFinite(w) && w > 0) next.width = Math.min(w, 255);
    }
    if (props.hidden !== undefined) next.hidden = Boolean(props.hidden);
    if (props.style !== undefined) {
      next.style = props.style ? {
        font: normalizeFont(props.style.font),
        fill: normalizeFill(props.style.fill),
        border: normalizeBorder(props.style.border),
        alignment: normalizeAlignment(props.style.alignment),
        numFmt: props.style.numFmt ?? null,
      } : null;
    }
    this.#columns.set(n, next);
    return this;
  }

  /** Applies width or style to several columns at once. */
  columns(columnsOrSpec) {
    if (Array.isArray(columnsOrSpec)) {
      columnsOrSpec.forEach((spec, i) => { if (spec) this.column(i + 1, spec); });
    } else if (columnsOrSpec && typeof columnsOrSpec === 'object') {
      for (const [col, spec] of Object.entries(columnsOrSpec)) this.column(col, spec);
    }
    return this;
  }

  /** Sets properties on a 1-based row. */
  row(rowNumber, props = {}) {
    if (!Number.isInteger(rowNumber) || rowNumber < 1 || rowNumber > MAX_ROWS) {
      throw new RangeError(`Row must be 1..${MAX_ROWS}`);
    }
    const current = this.#rowProps.get(rowNumber) ?? {};
    const next = { ...current };
    if (props.height !== undefined) {
      const h = Number(props.height);
      if (Number.isFinite(h) && h > 0) next.height = Math.min(h, 409);
    }
    if (props.hidden !== undefined) next.hidden = Boolean(props.hidden);
    if (props.style !== undefined) {
      next.style = props.style ? {
        font: normalizeFont(props.style.font),
        fill: normalizeFill(props.style.fill),
        border: normalizeBorder(props.style.border),
        alignment: normalizeAlignment(props.style.alignment),
        numFmt: props.style.numFmt ?? null,
      } : null;
    }
    this.#rowProps.set(rowNumber, next);
    return this;
  }

  /**
   * Auto-fits a column's width from the longest value in it (character units).
   * @param {number|string} col
   * @param {{ min?:number, max?:number }} [opts]
   */
  autoFitColumn(col, opts = {}) {
    const n = resolveColumn(col);
    const min = opts.min ?? 4;
    const max = opts.max ?? 80;
    let width = min;
    for (const [rowIdx, row] of this.#rows) {
      const cell = row.get(n);
      if (!cell || cell.isEmpty) continue;
      if (this.#isMergedSecondary(rowIdx, n)) continue;
      const span = this.#mergeSpanCols(rowIdx, n);
      const v = cell.value;
      let text;
      if (v instanceof Date) {
        text = (cell.numFmt ?? '2026-01-01').length;
      } else if (typeof v === 'number' && cell.numFmt) {
        text = formatNumberForWidth(v, cell.numFmt);
      } else {
        text = String(v);
      }
      let len = typeof text === 'number' ? text : estimateStringWidth(String(text));
      const fontSize = cell._style?.font?.size;
      if (fontSize && fontSize > 11) len *= fontSize / 11;
      if (cell._style?.font?.bold) len *= 1.07;
      if (span > 1) len = len / span;
      if (len > width) width = len;
    }
    this.column(n, { width: Math.min(width + 2, max) });
    return this;
  }

  #isMergedSecondary(row, col) {
    for (const m of this.#merges) {
      if (row >= m.top && row <= m.bottom && col >= m.left && col <= m.right) {
        return !(row === m.top && col === m.left);
      }
    }
    return false;
  }

  #mergeSpanCols(row, col) {
    for (const m of this.#merges) {
      if (row >= m.top && row <= m.bottom && col >= m.left && col <= m.right) {
        return m.right - m.left + 1;
      }
    }
    return 1;
  }

  /** Auto-fits every used column. */
  autoFit(opts) {
    for (let c = this.#minCol; c <= this.#maxCol; c++) this.autoFitColumn(c, opts);
    return this;
  }

  /**
   * Applies alternating fills (zebra striping). Covers the current used range
   * unless startRow/endRow/startCol/endCol are given. Does not create cells,
   * but it does set styles on existing ones.
   *   banded({ odd:'#F7F7F7', even:'#FFFFFF' })
   *   banded({ odd:'#F0F7FF', header:{ fill:'#2563EB', font:{ color:'#FFFFFF', bold:true } } })
   */
  banded(spec = {}) {
    const dim = this.dimensions;
    if (!dim) return this;
    const startRow = spec.startRow ?? dim.top;
    const endRow = spec.endRow ?? dim.bottom;
    const startCol = spec.startCol ?? dim.left;
    const endCol = spec.endCol ?? dim.right;
    const headerStyle = spec.header ? expandStylePart(spec.header) : null;
    const oddStyle = spec.odd ? expandStylePart(spec.odd) : null;
    const evenStyle = spec.even ? expandStylePart(spec.even) : null;
    const hasHeader = headerStyle !== null;

    for (let r = startRow; r <= endRow; r++) {
      const row = this.#rows.get(r);
      if (!row) continue;
      let apply = null;
      if (hasHeader && r === startRow) apply = headerStyle;
      else {
        const dataRow = hasHeader ? r - startRow : r - startRow + 1;
        apply = (dataRow % 2 === 1 ? oddStyle : evenStyle);
      }
      if (!apply) continue;
      for (let c = startCol; c <= endCol; c++) {
        const cell = row.get(c);
        if (!cell || cell.isEmpty) continue;
        cell.applyStyle(apply);
      }
    }
    return this;
  }

  /** @internal row properties, for the writer */
  _rowProps(row) { return this.#rowProps.get(row) ?? null; }

  /** @internal column properties, for the writer */
  get _columnProps() { return this.#columns; }
}

function formatValidationValue(type, raw, values) {
  if (Array.isArray(values)) return undefined;
  if (type === 'date' && raw instanceof Date) {
    // Excel wants a serial number for date validation.
    const epoch = Date.UTC(1899, 11, 30);
    return String(Math.floor((raw.getTime() - epoch) / 86400000));
  }
  if (type === 'date' && typeof raw === 'string' && /^\d{4}-\d{2}-\d{2}/.test(raw)) {
    const d = new Date(raw);
    const epoch = Date.UTC(1899, 11, 30);
    return String(Math.floor((d.getTime() - epoch) / 86400000));
  }
  if (typeof raw === 'number') return String(raw);
  return String(raw);
}

function estimateStringWidth(text) {
  let w = 0;
  for (const ch of text) w += /[^\x00-\xff]/.test(ch) ? 1.8 : /[WMwm]/.test(ch) ? 1.4 : 1;
  return w;
}

function formatNumberForWidth(value, fmt) {
  if (fmt.includes('#') || fmt.includes('0')) {
    const decimals = (fmt.match(/\.(0+|#+)/) || ['', ''])[1].length;
    let s = value.toFixed(decimals);
    if (fmt.includes(',') || fmt.includes('#,##')) {
      const [int, dec] = s.split('.');
      s = int.replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (dec ? '.' + dec : '');
    }
    if (fmt.includes('%')) s += '%';
    if (fmt.includes('$') || fmt.includes('"$"')) s = '$' + s;
    return s;
  }
  if (fmt.includes('%')) return (value * 100).toFixed(0) + '%';
  return String(value);
}

function expandStylePart(spec) {
  if (typeof spec === 'string') return { fill: normalizeFill(spec) };
  if (!spec || typeof spec !== 'object') return null;
  if ('font' in spec || 'fill' in spec || 'border' in spec || 'alignment' in spec) {
    return {
      font: normalizeFont(spec.font),
      fill: normalizeFill(spec.fill),
      border: normalizeBorder(spec.border),
      alignment: normalizeAlignment(spec.alignment),
    };
  }
  return { fill: normalizeFill(spec) };
}
