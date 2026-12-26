import { Cell } from './Cell.js';
import { decodeCell, MAX_ROWS, MAX_COLS } from '../utils/cellRef.js';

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

  constructor(workbook, name) {
    validateSheetName(name);
    this.workbook = workbook;
    this.name = name;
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

  /** Sets a value. `ws.setValue('A1', 5)` or `ws.setValue(1, 1, 5)` */
  setValue(rowOrRef, colOrValue, maybeValue) {
    if (typeof rowOrRef === 'string') this.cell(rowOrRef).value = colOrValue;
    else this.cell(rowOrRef, colOrValue).value = maybeValue;
    return this;
  }

  /** Reads a value without creating the cell. */
  getValue(rowOrRef, col) {
    const { row, col: c } = this.#resolve(rowOrRef, col);
    const cell = this.#rows.get(row)?.get(c);
    return cell ? cell.value : null;
  }

  /** Appends a row after the last used row. Returns the new row number. */
  addRow(values, { startColumn = 1 } = {}) {
    if (!Array.isArray(values)) throw new TypeError('addRow expects an array of values');
    const row = this.#maxRow + 1;
    if (row > MAX_ROWS) throw new RangeError(`Sheet "${this.name}" is full (${MAX_ROWS} rows)`);
    values.forEach((value, i) => {
      if (value !== undefined && value !== null) this.cell(row, startColumn + i).value = value;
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
