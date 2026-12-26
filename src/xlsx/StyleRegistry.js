// Collects the distinct cell formats used in a workbook and gives each a
// cellXfs index. Phase 2 tracks number formats only; Phase 4 adds fonts,
// fills, borders and alignment to the same registry.

import { builtinFormatId } from '../format/numFmt.js';
import { XML_HEADER, escapeXml } from './xml.js';

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const FIRST_CUSTOM_FORMAT_ID = 164;

export class StyleRegistry {
  #customFormats = new Map(); // code → id
  #xfs = [0]; // numFmtId per xf; index 0 is the default "General" style
  #xfIndex = new Map([[0, 0]]); // numFmtId → xf index

  #formatId(code) {
    const builtin = builtinFormatId(code);
    if (builtin !== undefined) return builtin;
    let id = this.#customFormats.get(code);
    if (id === undefined) {
      id = FIRST_CUSTOM_FORMAT_ID + this.#customFormats.size;
      this.#customFormats.set(code, id);
    }
    return id;
  }

  /** Returns the cellXfs index (the cell's s="" attribute) for a format code. */
  styleIndex(numFmt) {
    if (!numFmt || numFmt === 'General') return 0;
    const fmtId = this.#formatId(numFmt);
    let index = this.#xfIndex.get(fmtId);
    if (index === undefined) {
      index = this.#xfs.length;
      this.#xfs.push(fmtId);
      this.#xfIndex.set(fmtId, index);
    }
    return index;
  }

  toXml() {
    const numFmts = [...this.#customFormats]
      .map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeXml(code)}"/>`)
      .join('');
    const xfs = this.#xfs
      .map((fmtId) => `<xf numFmtId="${fmtId}" fontId="0" fillId="0" borderId="0" xfId="0"${fmtId ? ' applyNumberFormat="1"' : ''}/>`)
      .join('');
    return XML_HEADER
      + `<styleSheet xmlns="${NS_MAIN}">`
      + (numFmts ? `<numFmts count="${this.#customFormats.size}">${numFmts}</numFmts>` : '')
      + '<fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>'
      + '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
      + '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
      + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
      + `<cellXfs count="${this.#xfs.length}">${xfs}</cellXfs>`
      + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
      + '<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'
      + '</styleSheet>';
  }
}
