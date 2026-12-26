import { Cell } from './Cell.js';
import { decodeCell, encodeCell, MAX_ROWS, MAX_COLS } from '../utils/cellRef.js';
import { detectType } from '../format/detect.js';

const FORBIDDEN_NAME_CHARS = /[\[\]:*?/\\]/;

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

  constructor(workbook, name) {
    validateSheetName(name);
    this.workbook = workbook;
    this.name = name;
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
        .filter((cell) => !cell.isEmpty)
        .sort((a, b) => a.col - b.col);
      if (cells.length) yield { row: r, cells };
    }
  }
}
