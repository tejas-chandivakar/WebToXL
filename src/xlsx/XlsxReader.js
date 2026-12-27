import { ZipReader, hasSyncInflate } from '../zip/ZipReader.js';
import { parseStyles, classifyFormat } from './readStyles.js';
import { serialToDate } from '../utils/date.js';

function parseXml(text) {
  const tags = [];
  const re = /<(\/?)([\w:.]+)((?:\s+[\w:.-]+="[^"]*")*)\s*(\/?)>/g;
  let m;
  while ((m = re.exec(text)) !== null) {
    const [, closing, name, attrStr, selfClose] = m;
    const attrs = {};
    const ar = /\s([\w:.-]+)="([^"]*)"/g;
    let am;
    while ((am = ar.exec(attrStr)) !== null) attrs[am[1]] = am[2];
    const start = m.index;
    const end = m.index + m[0].length;
    if (closing) {
      tags.push({ type: 'close', name, start });
    } else if (selfClose) {
      tags.push({ type: 'self', name, attrs, start, end });
    } else {
      tags.push({ type: 'open', name, attrs, start, end });
    }
  }
  return tags;
}

function textBetween(xml, openEnd, closeStart) {
  return xml.substring(openEnd, closeStart).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&apos;/g, "'");
}

function findTag(tags, name, startIdx = 0) {
  for (let i = startIdx; i < tags.length; i++) {
    if (tags[i].name === name && tags[i].type !== 'close') return i;
  }
  return -1;
}

function findClose(tags, name, startIdx) {
  let depth = 0;
  for (let i = startIdx; i < tags.length; i++) {
    if (tags[i].name === name) {
      if (tags[i].type === 'open') depth++;
      else if (tags[i].type === 'close') { depth--; if (depth === 0) return i; }
      else return i;
    }
  }
  return -1;
}

function parseSharedStrings(xml) {
  if (!xml) return [];
  const tags = parseXml(xml);
  const strings = [];
  let i = 0;
  while (i < tags.length) {
    if (tags[i].name === 'si' && tags[i].type === 'open') {
      let text = '';
      const closeIdx = findClose(tags, 'si', i);
      for (let j = i + 1; j < closeIdx; j++) {
        if (tags[j].name === 't' && tags[j].type === 'open') {
          const nextClose = findClose(tags, 't', j);
          if (nextClose > j) text += textBetween(xml, tags[j].end, tags[nextClose].start);
          j = nextClose;
        }
      }
      strings.push(text);
      i = closeIdx + 1;
    } else {
      i++;
    }
  }
  return strings;
}

function parseWorkbook(xml) {
  const tags = parseXml(xml);
  const sheets = [];
  for (const t of tags) {
    if (t.name === 'sheet' && t.type === 'self') {
      sheets.push({ name: t.attrs.name, sheetId: t.attrs.sheetId, rId: t.attrs['r:id'], state: t.attrs.state });
    }
  }
  return { sheets };
}

function parseRels(xml) {
  const tags = parseXml(xml);
  const rels = new Map();
  for (const t of tags) {
    if (t.name === 'Relationship') {
      rels.set(t.attrs.Id, { target: t.attrs.Target, type: t.attrs.Type });
    }
  }
  return rels;
}

function decodeCol(letters) {
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return col;
}

function parseCellRef(ref) {
  const m = ref.match(/^([A-Z]+)(\d+)$/);
  if (!m) return null;
  return { col: decodeCol(m[1]), row: parseInt(m[2], 10) };
}

function parseSheet(xml, sharedStrings) {
  const tags = parseXml(xml);
  const rows = [];
  const merges = [];
  let maxCol = 0;
  let maxRow = 0;

  let i = 0;
  while (i < tags.length) {
    if (tags[i].name === 'row' && tags[i].type === 'open') {
      const rowNum = parseInt(tags[i].attrs.r, 10);
      if (rowNum > maxRow) maxRow = rowNum;
      const rowClose = findClose(tags, 'row', i);
      const cells = [];

      for (let j = i + 1; j < rowClose; j++) {
        if (tags[j].name === 'c' && (tags[j].type === 'open' || tags[j].type === 'self')) {
          const ref = tags[j].attrs.r;
          const type = tags[j].attrs.t;
          const style = tags[j].attrs.s;
          let value = null;
          let formula = null;

          if (tags[j].type === 'open') {
            const cClose = findClose(tags, 'c', j);
            for (let k = j + 1; k < cClose; k++) {
              if (tags[k].name === 'v' && tags[k].type === 'open') {
                const vClose = findClose(tags, 'v', k);
                value = textBetween(xml, tags[k].end, tags[vClose].start);
                k = vClose;
              } else if (tags[k].name === 'f' && tags[k].type === 'open') {
                const fClose = findClose(tags, 'f', k);
                formula = textBetween(xml, tags[k].end, tags[fClose].start);
                k = fClose;
              } else if (tags[k].name === 'is' && tags[k].type === 'open') {
                const isClose = findClose(tags, 'is', k);
                let inlineStr = '';
                for (let m = k + 1; m < isClose; m++) {
                  if (tags[m].name === 't' && tags[m].type === 'open') {
                    const tClose = findClose(tags, 't', m);
                    inlineStr += textBetween(xml, tags[m].end, tags[tClose].start);
                    m = tClose;
                  }
                }
                value = inlineStr;
                k = isClose;
              }
            }
            j = cClose;
          }

          if (type === 's' && value !== null) {
            value = sharedStrings[parseInt(value, 10)] ?? value;
          } else if (type === 'b') {
            value = value === '1';
          } else if (type !== 'str' && type !== 'inlineStr' && type !== 'e' && value !== null) {
            const n = Number(value);
            if (!Number.isNaN(n)) value = n;
          }

          const parsed = parseCellRef(ref);
          if (parsed && parsed.col > maxCol) maxCol = parsed.col;
          cells.push({ ref, value, formula, type, style: style ? parseInt(style, 10) : null });
        }
      }

      rows.push({ row: rowNum, cells });
      i = rowClose + 1;
    } else if (tags[i].name === 'mergeCell' && (tags[i].type === 'self' || tags[i].type === 'open')) {
      merges.push(tags[i].attrs.ref);
      i++;
    } else {
      i++;
    }
  }

  return { rows, merges, maxRow, maxCol };
}

export class XlsxReader {
  #zip;
  #sharedStrings;
  #workbook;
  #wbRels;
  #styles;     // { numFmtById: Map<number,string>, cellXfs: Array<{numFmtId}> }
  #date1904;   // boolean
  #cache = new Map(); // path -> pre-fetched text (populated by load())

  constructor(zip) {
    this.#zip = zip;
  }

  /**
   * Node.js: build a reader synchronously (needs node:zlib).
   * Throws in the browser with a message pointing at load().
   */
  static from(bytes) {
    if (!hasSyncInflate) {
      throw new Error(
        'XlsxReader.from() needs Node.js zlib. In the browser, use `await XlsxReader.load(bytes)` instead.',
      );
    }
    return new XlsxReader(new ZipReader(bytes));
  }

  /**
   * Universal entry point. Reads every XML part through the async path
   * (DecompressionStream in the browser, node:zlib in Node), caches the
   * strings, and resolves to a reader on which all existing sync methods
   * (sheetNames, readSheet, toJSON, toObjects, toHTML) work.
   */
  static async load(bytes) {
    const zip = new ZipReader(bytes);
    const reader = new XlsxReader(zip);
    await reader.#preload();
    return reader;
  }

  async #preload() {
    const need = ['xl/workbook.xml', 'xl/_rels/workbook.xml.rels'];
    for (const path of need) {
      if (this.#zip.has(path)) this.#cache.set(path, await this.#zip.readText(path));
    }
    for (const optional of ['xl/sharedStrings.xml', 'xl/styles.xml']) {
      if (this.#zip.has(optional)) this.#cache.set(optional, await this.#zip.readText(optional));
    }
    // Parse workbook now to discover sheet paths, then pre-read every sheet.
    const wbXml = this.#cache.get('xl/workbook.xml');
    if (wbXml) {
      const wb = parseWorkbook(wbXml);
      const relsXml = this.#cache.get('xl/_rels/workbook.xml.rels');
      const rels = relsXml ? parseRels(relsXml) : new Map();
      for (const sheet of wb.sheets) {
        const rel = rels.get(sheet.rId);
        if (!rel) continue;
        const target = rel.target.startsWith('/') ? rel.target.slice(1) : `xl/${rel.target}`;
        if (this.#zip.has(target) && !this.#cache.has(target)) {
          this.#cache.set(target, await this.#zip.readText(target));
        }
      }
    }
  }

  /** Internal: prefer the cached (async-fetched) string over sync re-read. */
  #text(path) {
    if (this.#cache.has(path)) return this.#cache.get(path);
    return this.#zip.readTextSync(path);
  }

  #init() {
    if (this.#workbook) return;
    const wbXml = this.#text('xl/workbook.xml');
    this.#workbook = parseWorkbook(wbXml);
    this.#date1904 = /date1904\s*=\s*["'](?:1|true)["']/i.test(wbXml);
    const relsXml = this.#text('xl/_rels/workbook.xml.rels');
    this.#wbRels = parseRels(relsXml);
    const ssPath = 'xl/sharedStrings.xml';
    this.#sharedStrings = this.#zip.has(ssPath) ? parseSharedStrings(this.#text(ssPath)) : [];
    const stylesPath = 'xl/styles.xml';
    this.#styles = this.#zip.has(stylesPath)
      ? parseStyles(this.#text(stylesPath))
      : parseStyles(null);
  }

  /** Whether the workbook uses the 1904 date system (old Mac files). */
  get date1904() { this.#init(); return this.#date1904; }

  get sheetNames() {
    this.#init();
    return this.#workbook.sheets.map(s => s.name);
  }

  /**
   * @param {string|number} nameOrIndex
   * @param {{ dates?: boolean }} [options]
   */
  readSheet(nameOrIndex = 0, options = {}) {
    this.#init();
    const sheet = typeof nameOrIndex === 'number'
      ? this.#workbook.sheets[nameOrIndex]
      : this.#workbook.sheets.find(s => s.name === nameOrIndex);
    if (!sheet) throw new Error(`Sheet not found: ${nameOrIndex}`);
    const rel = this.#wbRels.get(sheet.rId);
    if (!rel) throw new Error(`No relationship found for sheet ${sheet.name}`);
    const target = rel.target.startsWith('/') ? rel.target.slice(1) : `xl/${rel.target}`;
    const sheetXml = this.#text(target);
    const parsed = parseSheet(sheetXml, this.#sharedStrings);

    // Enrich cells with numFmt and kind, optionally converting date serials.
    const dates = options.dates !== false; // default true
    for (const row of parsed.rows) {
      for (const cell of row.cells) {
        const xf = cell.style != null ? this.#styles.cellXfs[cell.style] : null;
        const numFmtId = xf?.numFmtId ?? 0;
        const code = this.#styles.numFmtById.get(numFmtId) ?? 'General';
        cell.numFmt = code;

        if (cell.type === 'e') {
          cell.kind = 'error';
        } else if (cell.type === 'b') {
          cell.kind = 'boolean';
        } else if (cell.type === 's' || cell.type === 'str' || cell.type === 'inlineStr') {
          cell.kind = 'text';
        } else {
          cell.kind = classifyFormat(code, numFmtId);
          if (dates && cell.kind === 'date' && typeof cell.value === 'number') {
            cell.value = serialToDate(cell.value, { date1904: this.#date1904 });
          }
        }
      }
    }

    return parsed;
  }

  toJSON(nameOrIndex = 0) {
    const sheet = this.readSheet(nameOrIndex);
    const result = [];
    for (const r of sheet.rows) {
      const row = {};
      for (const c of r.cells) {
        row[c.ref] = c.formula ? { f: c.formula, v: c.value } : c.value;
      }
      result.push(row);
    }
    return result;
  }

  toObjects(nameOrIndex = 0) {
    const sheet = this.readSheet(nameOrIndex);
    if (sheet.rows.length === 0) return [];
    const headers = sheet.rows[0].cells.map(c => c.value);
    const data = [];
    for (let i = 1; i < sheet.rows.length; i++) {
      const obj = {};
      for (const c of sheet.rows[i].cells) {
        const parsed = parseCellRef(c.ref);
        if (parsed) {
          const headerIdx = parsed.col - (parseCellRef(sheet.rows[0].cells[0]?.ref)?.col ?? 1);
          if (headerIdx >= 0 && headerIdx < headers.length) {
            obj[headers[headerIdx]] = c.value;
          }
        }
      }
      data.push(obj);
    }
    return data;
  }

  toHTML(nameOrIndex = 0) {
    const sheet = this.readSheet(nameOrIndex);
    const name = typeof nameOrIndex === 'number'
      ? (this.#workbook.sheets[nameOrIndex]?.name ?? 'Sheet')
      : nameOrIndex;

    let html = `<table>\n<caption>${escHtml(name)}</caption>\n`;
    for (const r of sheet.rows) {
      html += '<tr>';
      for (const c of r.cells) {
        const val = c.value ?? '';
        html += `<td>${escHtml(String(val))}</td>`;
      }
      html += '</tr>\n';
    }
    html += '</table>';
    return html;
  }
}

function escHtml(s) {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
