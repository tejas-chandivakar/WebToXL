import { Worksheet, validateSheetName } from './Worksheet.js';
import { writeXlsx, writeXlsxAsync } from '../xlsx/XlsxWriter.js';
import {
  normalizeFont, normalizeFill, normalizeBorder, normalizeAlignment,
} from '../format/style.js';

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

// A few ready-made styles to match Excel's own Good/Bad/Neutral set.
const BUILT_IN_NAMED_STYLES = Object.freeze({
  Good: { font: { color: '#006100', bold: true }, fill: '#C6EFCE' },
  Bad: { font: { color: '#9C0006', bold: true }, fill: '#FFC7CE' },
  Neutral: { font: { color: '#9C5700', bold: true }, fill: '#FFEB9C' },
  Note: { font: { color: '#000000' }, fill: '#FFFFCC' },
  Warning: { font: { color: '#FF0000', italic: true } },
  Title: { font: { name: 'Calibri Light', size: 18, color: '#1F4E78' } },
  Heading1: { font: { size: 15, color: '#1F4E78', bold: true }, border: { bottom: 'thick' } },
  Heading2: { font: { size: 13, color: '#1F4E78', bold: true }, border: { bottom: 'medium' } },
  Heading3: { font: { size: 11, color: '#1F4E78', bold: true } },
  Heading4: { font: { size: 11, color: '#1F4E78', italic: true } },
  Accent1: { fill: '#4472C4', font: { color: '#FFFFFF', bold: true } },
  Accent2: { fill: '#ED7D31', font: { color: '#FFFFFF', bold: true } },
  Accent3: { fill: '#A5A5A5', font: { color: '#FFFFFF', bold: true } },
  Accent4: { fill: '#FFC000', font: { color: '#FFFFFF', bold: true } },
  Accent5: { fill: '#5B9BD5', font: { color: '#FFFFFF', bold: true } },
  Accent6: { fill: '#70AD47', font: { color: '#FFFFFF', bold: true } },
});

export class Workbook {
  /** @type {Worksheet[]} */
  #sheets = [];
  /** @type {Map<string, object>} */
  #styles = new Map();
  /** @type {Array<{ name:string, formula:string, localSheetId?:number, comment?:string, hidden?:boolean }>} */
  #definedNames = [];
  #sharedFormulaCounter = 0;
  #tableCounter = 0;
  #workbookProtection = null;

  /**
   * @param {object} [options]
   * @param {object} [options.properties] title, subject, creator, keywords, description, company, created, modified
   * @param {boolean} [options.date1904] use the 1904 date system (old Mac Excel files)
   * @param {boolean} [options.detectTypes] turn text such as "₹1,250" or "26/12/2026" into numbers and dates
   * @param {'.'|','} [options.decimalSeparator] for type detection, default '.'
   * @param {'DMY'|'MDY'|'YMD'} [options.dateOrder] for ambiguous dates such as 05/06/2026, default 'DMY'
   */
  constructor({ properties, date1904 = false, ...parseOptions } = {}) {
    this.properties = { ...properties };
    this.date1904 = Boolean(date1904);
    /** Defaults for setValue / addRow type detection. */
    this.parseOptions = { detectTypes: false, ...parseOptions };
  }

  /**
   * Registers (or looks up) a named cell style.
   *   wb.registerStyle('Good', { font:{color:'#006100', bold:true}, fill:'#C6EFCE' })
   *   wb.getStyle('Good')  // returns the stored spec
   *   ws.cell('A1').useStyle(wb, 'Good')  — or via cell.applyStyle(wb.getStyle('Good'))
   */
  registerStyle(name, spec) {
    if (typeof name !== 'string' || !name) throw new TypeError('Style name must be a non-empty string');
    const normalized = {
      font: normalizeFont(spec?.font),
      fill: normalizeFill(spec?.fill),
      border: normalizeBorder(spec?.border),
      alignment: normalizeAlignment(spec?.alignment),
    };
    this.#styles.set(name, normalized);
    return normalized;
  }

  /** Looks up a style the workbook defined or one of the built-ins. */
  getStyle(name) {
    if (this.#styles.has(name)) return this.#styles.get(name);
    const builtIn = BUILT_IN_NAMED_STYLES[name];
    if (!builtIn) return null;
    return this.registerStyle(name, builtIn);
  }

  /** All style names available (user + built-ins). */
  get styleNames() {
    return [...new Set([...this.#styles.keys(), ...Object.keys(BUILT_IN_NAMED_STYLES)])];
  }

  /**
   * Adds a named range or constant.
   *   wb.defineName('TaxRate', 'Sheet1!$B$1')
   *   wb.defineName('Prices',  'Sheet1!$A$1:$A$100', { comment: 'Price column' })
   *   wb.defineName('Pi',      '3.14159265358979')
   *   wb.defineName('Local',   'Sheet2!$A$1', { sheet: 'Sheet2' })  // worksheet-scoped
   */
  defineName(name, formula, options = {}) {
    if (!/^[A-Za-z_\\][A-Za-z0-9_.\\]*$/.test(name)) {
      throw new RangeError(`Defined name "${name}" must start with a letter, underscore or backslash`);
    }
    if (name.length > 255) throw new RangeError(`Defined name is longer than 255 characters`);
    const entry = { name, formula: String(formula).replace(/^=+/, '') };
    if (options.comment) entry.comment = options.comment;
    if (options.hidden) entry.hidden = true;
    if (options.sheet !== undefined) {
      const idx = this.#sheets.findIndex((s) => s.name.toLowerCase() === String(options.sheet).toLowerCase());
      if (idx === -1) throw new RangeError(`defineName: sheet "${options.sheet}" not found`);
      entry.localSheetId = idx;
    }
    this.#definedNames.push(entry);
    return this;
  }

  /** The defined names in declaration order. */
  get definedNames() {
    return this.#definedNames.map((e) => ({ ...e }));
  }

  protect(opts = {}) {
    this.#workbookProtection = { lockStructure: true, ...opts };
    return this;
  }

  get _workbookProtection() { return this.#workbookProtection; }

  /** @internal issues shared-formula indexes */
  _nextSharedFormulaId() { return this.#sharedFormulaCounter++; }
  /** @internal issues Table ids */
  _nextTableId() { return ++this.#tableCounter; }

  /** @returns {Worksheet[]} a copy of the sheet list, in tab order */
  get sheets() {
    return [...this.#sheets];
  }

  /** @internal */
  _checkNameFree(name, except) {
    validateSheetName(name);
    const lower = name.toLowerCase();
    if (this.#sheets.some((s) => s !== except && s.name.toLowerCase() === lower)) {
      throw new RangeError(`A sheet named "${name}" already exists (names are case-insensitive)`);
    }
  }

  /** Adds a sheet. Without a name it becomes Sheet1, Sheet2, ... */
  addSheet(name) {
    if (name === undefined) {
      let n = this.#sheets.length + 1;
      while (this.getSheet(`Sheet${n}`)) n++;
      name = `Sheet${n}`;
    }
    this._checkNameFree(name);
    const sheet = new Worksheet(this, name);
    this.#sheets.push(sheet);
    return sheet;
  }

  /** Finds a sheet by name (case-insensitive) or 0-based index. */
  getSheet(nameOrIndex) {
    if (typeof nameOrIndex === 'number') return this.#sheets[nameOrIndex] ?? null;
    const lower = String(nameOrIndex).toLowerCase();
    return this.#sheets.find((s) => s.name.toLowerCase() === lower) ?? null;
  }

  removeSheet(nameOrIndex) {
    const sheet = this.getSheet(nameOrIndex);
    if (!sheet) return false;
    this.#sheets.splice(this.#sheets.indexOf(sheet), 1);
    return true;
  }

  /** Builds the .xlsx file. Works in browsers, Node.js, Deno and Bun. */
  toUint8Array() {
    if (this.#sheets.length === 0) throw new Error('A workbook needs at least one sheet; call addSheet() first');
    return writeXlsx(this);
  }

  /** Async version with DEFLATE compression (CompressionStream / zlib). */
  async toUint8ArrayAsync() {
    if (this.#sheets.length === 0) throw new Error('A workbook needs at least one sheet; call addSheet() first');
    return writeXlsxAsync(this);
  }

  /** Browser / modern runtimes: returns a Blob with the Excel MIME type. */
  toBlob() {
    if (typeof Blob === 'undefined') throw new Error('Blob is not available in this environment');
    return new Blob([this.toUint8Array()], { type: XLSX_MIME });
  }

  /** Async Blob that compresses through CompressionStream in browsers. */
  async toBlobAsync() {
    if (typeof Blob === 'undefined') throw new Error('Blob is not available in this environment');
    return new Blob([await this.toUint8ArrayAsync()], { type: XLSX_MIME });
  }

  /** Browser only: saves the file through a download link. */
  download(fileName = 'workbook.xlsx') {
    if (typeof document === 'undefined' || typeof URL === 'undefined') {
      throw new Error('download() needs a browser; use toUint8Array() in Node.js');
    }
    const name = /\.xlsx$/i.test(fileName) ? fileName : `${fileName}.xlsx`;
    const url = URL.createObjectURL(this.toBlob());
    const link = document.createElement('a');
    link.href = url;
    link.download = name;
    link.style.display = 'none';
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  /**
   * Browser only: saves the file through a download link. Uses the async
   * compression path, so without node:zlib the file is still deflated via
   * CompressionStream instead of stored uncompressed.
   */
  async downloadAsync(fileName = 'workbook.xlsx') {
    if (typeof document === 'undefined' || typeof URL === 'undefined') {
      throw new Error('downloadAsync() needs a browser');
    }
    const name = /\.xlsx$/i.test(fileName) ? fileName : `${fileName}.xlsx`;
    const url = URL.createObjectURL(await this.toBlobAsync());
    const link = document.createElement('a');
    link.href = url;
    link.download = name;
    link.style.display = 'none';
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
}
