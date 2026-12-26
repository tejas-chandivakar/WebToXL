import { encodeCell } from '../utils/cellRef.js';
import { resolveFormat } from '../format/numFmt.js';

export const ERROR_VALUES = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A']);

/** Wraps an Excel error value such as #N/A, so it is not written as plain text. */
export class CellError {
  constructor(code) {
    if (!ERROR_VALUES.has(code)) throw new RangeError(`Unknown Excel error value: ${code}`);
    this.code = code;
  }
  toString() {
    return this.code;
  }
}

export const MAX_CELL_TEXT = 32_767;

/**
 * Normalizes a JS value into { type, value }. Returns null for an empty cell.
 * type: "string" | "number" | "boolean" | "date" | "error"
 */
export function normalizeValue(input) {
  if (input === null || input === undefined) return null;
  switch (typeof input) {
    case 'string':
      if (input.length > MAX_CELL_TEXT) {
        throw new RangeError(`Cell text is limited to ${MAX_CELL_TEXT} characters by Excel (got ${input.length})`);
      }
      return { type: 'string', value: input };
    case 'number':
      return Number.isFinite(input)
        ? { type: 'number', value: Object.is(input, -0) ? 0 : input }
        : { type: 'error', value: '#NUM!' };
    case 'boolean':
      return { type: 'boolean', value: input };
    case 'bigint':
      return Number.isSafeInteger(Number(input))
        ? { type: 'number', value: Number(input) }
        : { type: 'string', value: input.toString() }; // beyond 15-digit precision
    default:
      break;
  }
  if (input instanceof Date) {
    if (Number.isNaN(input.getTime())) return { type: 'error', value: '#VALUE!' };
    return { type: 'date', value: new Date(input.getTime()) };
  }
  if (input instanceof CellError) return { type: 'error', value: input.code };
  throw new TypeError(`Unsupported cell value of type ${Object.prototype.toString.call(input)}`);
}

export class Cell {
  #data = null;
  #numFmt = null;

  constructor(row, col, value) {
    this.row = row;
    this.col = col;
    if (value !== undefined) this.value = value;
  }

  /**
   * Number format: a preset name ("percent", "date", "thousands2"...) or an
   * Excel format code ("#,##0.00", "0.0%"). null means General (dates get a
   * date format automatically).
   */
  get numFmt() {
    return this.#numFmt;
  }

  set numFmt(format) {
    this.#numFmt = resolveFormat(format);
  }

  /** Fluent form of `numFmt`. */
  format(format) {
    this.numFmt = format;
    return this;
  }

  get address() {
    return encodeCell(this.row, this.col);
  }

  get value() {
    if (!this.#data) return null;
    if (this.#data.type === 'error') return new CellError(this.#data.value);
    if (this.#data.type === 'date') return new Date(this.#data.value.getTime());
    return this.#data.value;
  }

  set value(input) {
    this.#data = normalizeValue(input);
  }

  /** "string" | "number" | "boolean" | "date" | "error" | null */
  get type() {
    return this.#data ? this.#data.type : null;
  }

  get isEmpty() {
    return this.#data === null;
  }

  /** @internal normalized data for writers */
  get _data() {
    return this.#data;
  }
}
