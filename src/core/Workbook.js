import { Worksheet, validateSheetName } from './Worksheet.js';
import { writeXlsx } from '../xlsx/XlsxWriter.js';

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

export class Workbook {
  /** @type {Worksheet[]} */
  #sheets = [];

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

  /** Browser / modern runtimes: returns a Blob with the Excel MIME type. */
  toBlob() {
    if (typeof Blob === 'undefined') throw new Error('Blob is not available in this environment');
    return new Blob([this.toUint8Array()], { type: XLSX_MIME });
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
}
