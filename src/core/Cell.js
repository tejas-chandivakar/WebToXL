import { encodeCell } from '../utils/cellRef.js';
import { resolveFormat } from '../format/numFmt.js';
import {
  normalizeFont, normalizeFill, normalizeBorder, normalizeAlignment, mergeStyle,
} from '../format/style.js';
import { toArgb } from '../format/color.js';
import { Formula } from './Formula.js';
import { Hyperlink } from './Hyperlink.js';
import { Comment } from './Comment.js';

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
  /** @type {{ font?:object, fill?:object, border?:object, alignment?:object } | null} */
  #style = null;
  /** @type {Formula | null} */
  #formula = null;
  /** @type {Hyperlink | null} */
  #link = null;
  /** @type {Comment | null} */
  #comment = null;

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
    if (input instanceof Formula) {
      this.#formula = input;
      this.#data = input.result !== null ? normalizeValue(input.result) : null;
      return;
    }
    if (input instanceof Hyperlink) {
      this.#link = input;
      if (!this.#data) this.#data = normalizeValue(input.display ?? input.target);
      return;
    }
    this.#data = normalizeValue(input);
  }

  /** "string" | "number" | "boolean" | "date" | "error" | null */
  get type() {
    return this.#data ? this.#data.type : null;
  }

  get isEmpty() {
    return this.#data === null;
  }

  /** Current style, or null. */
  get style() {
    return this.#style;
  }

  /** Replaces the entire style. Pass null to clear it. */
  set style(spec) {
    if (!spec) { this.#style = null; return; }
    this.#style = mergeStyle(null, {
      font: normalizeFont(spec.font),
      fill: normalizeFill(spec.fill),
      border: normalizeBorder(spec.border),
      alignment: normalizeAlignment(spec.alignment),
    });
  }

  /** Merges a style patch into the current style. */
  applyStyle(patch) {
    if (!patch) return this;
    const normalized = {};
    if (patch.font !== undefined) normalized.font = normalizeFont(patch.font);
    if (patch.fill !== undefined) normalized.fill = normalizeFill(patch.fill);
    if (patch.border !== undefined) normalized.border = normalizeBorder(patch.border);
    if (patch.alignment !== undefined) normalized.alignment = normalizeAlignment(patch.alignment);
    this.#style = mergeStyle(this.#style, normalized);
    return this;
  }

  // --- Fluent font helpers -------------------------------------------------

  #patchFont(patch) {
    this.#style = mergeStyle(this.#style, { font: normalizeFont(patch) });
    return this;
  }

  bold(on = true) { return on ? this.#patchFont({ bold: true }) : this; }
  italic(on = true) { return on ? this.#patchFont({ italic: true }) : this; }
  strike(on = true) { return on ? this.#patchFont({ strike: true }) : this; }
  underline(kind = 'single') { return this.#patchFont({ underline: kind }); }
  color(value) {
    const c = toArgb(value);
    return c ? this.#patchFont({ color: c }) : this;
  }
  fontName(name) { return this.#patchFont({ name }); }
  fontSize(size) { return this.#patchFont({ size }); }
  font(spec) { return this.#patchFont(spec); }

  // --- Fill ---------------------------------------------------------------

  fill(spec) {
    this.#style = mergeStyle(this.#style, { fill: normalizeFill(spec) });
    return this;
  }

  // --- Borders ------------------------------------------------------------

  border(spec) {
    this.#style = mergeStyle(this.#style, { border: normalizeBorder(spec) });
    return this;
  }

  // --- Alignment ----------------------------------------------------------

  align(spec) {
    this.#style = mergeStyle(this.#style, { alignment: normalizeAlignment(spec) });
    return this;
  }
  wrap(on = true) {
    return this.align(on === false ? null : { wrapText: true });
  }
  rotate(degrees) { return this.align({ textRotation: degrees }); }
  indent(n) { return this.align({ indent: n }); }

  // --- Formulas -----------------------------------------------------------

  /** Current formula, or null. */
  get formula() {
    return this.#formula;
  }

  /** Attach a formula (string "=A1+B1" or `new Formula(...)`), with a cached result. */
  set formula(input) {
    if (input === null || input === undefined) { this.#formula = null; return; }
    this.#formula = input instanceof Formula ? input : new Formula(String(input));
    if (this.#formula.result !== null && this.#data === null) {
      this.#data = normalizeValue(this.#formula.result);
    }
  }

  /** Fluent form of `formula`. Optional cached result. */
  setFormula(expression, result) {
    this.formula = new Formula(expression, result);
    return this;
  }

  // --- Hyperlinks ---------------------------------------------------------

  get link() { return this.#link; }
  set link(input) {
    if (input === null || input === undefined) { this.#link = null; return; }
    this.#link = input instanceof Hyperlink ? input : new Hyperlink(String(input));
    if (this.#data === null) this.#data = normalizeValue(this.#link.display ?? this.#link.target);
  }

  /** Fluent form. Also styles as a blue underlined link. */
  hyperlink(target, options) {
    this.link = target instanceof Hyperlink ? target : new Hyperlink(target, options);
    // Link look — only if the cell hasn't been styled yet.
    if (!this.#style?.font?.color) this.color('#0563C1').underline();
    return this;
  }

  // --- Comments / notes ---------------------------------------------------

  get comment() { return this.#comment; }
  set comment(input) {
    if (input === null || input === undefined) { this.#comment = null; return; }
    this.#comment = input instanceof Comment ? input : new Comment(String(input));
  }

  /** Fluent form of `comment`. */
  addComment(text, options) {
    this.comment = text instanceof Comment ? text : new Comment(text, options);
    return this;
  }

  /** Applies a workbook-level named style. */
  useStyle(workbook, name) {
    const spec = workbook.getStyle(typeof workbook === 'string' ? workbook : name);
    if (spec) this.applyStyle(spec);
    return this;
  }

  get isEmptyForWriter() {
    return this.#data === null && this.#formula === null && this.#link === null && this.#comment === null && this.#style === null;
  }

  /** @internal normalized data for writers */
  get _data() {
    return this.#data;
  }

  /** @internal style for writers */
  get _style() {
    return this.#style;
  }

  /** @internal formula for writers */
  get _formula() { return this.#formula; }
  /** @internal hyperlink for writers */
  get _link() { return this.#link; }
  /** @internal comment for writers */
  get _comment() { return this.#comment; }

  /** @internal legacy writer field used by the HTML extractor (Phase 3 stashed it before Phase 5). */
  set _link(v) { this.link = v; }
}
