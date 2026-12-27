// Collects the distinct cell formats used in a workbook and gives each a
// cellXfs index. Phase 4 upgraded this from "number formats only" to the full
// set: fonts, fills, borders, alignment and number formats. Each part is
// de-duplicated separately (so one bold font is written once even if many
// cells use it), then combined into cellXfs entries.

import { builtinFormatId } from '../format/numFmt.js';
import { styleKey } from '../format/style.js';
import { XML_HEADER, escapeXml } from './xml.js';

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const FIRST_CUSTOM_FORMAT_ID = 164;

const DEFAULT_FONT = Object.freeze({ name: 'Calibri', size: 11, family: 2, scheme: 'minor', themeColor: 1 });

export class StyleRegistry {
  #customFormats = new Map(); // code → id
  #fonts = [DEFAULT_FONT]; #fontIndex = new Map([['', 0]]);
  // Index 0 "none", index 1 "gray125" are required by Excel; fills start at 2.
  #fills = [{ patternType: 'none' }, { patternType: 'gray125' }];
  #fillIndex = new Map();
  #borders = [{}];
  #borderIndex = new Map([['', 0]]);
  #xfs = [{ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 }];
  #xfIndex = new Map([[this.#xfKey(0, 0, 0, 0, null), 0]]);
  #namedStyles = []; // [{ name, xfId }]
  #dxfs = []; #dxfIndex = new Map();

  #xfKey(numFmtId, fontId, fillId, borderId, alignment) {
    return `${numFmtId}|${fontId}|${fillId}|${borderId}|${alignment ? JSON.stringify(alignment) : ''}`;
  }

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

  #fontId(font) {
    const key = styleKey(font);
    if (!key) return 0;
    let id = this.#fontIndex.get(key);
    if (id === undefined) {
      id = this.#fonts.length;
      this.#fonts.push(font);
      this.#fontIndex.set(key, id);
    }
    return id;
  }

  #fillId(fill) {
    if (!fill) return 0;
    const key = styleKey(fill);
    let id = this.#fillIndex.get(key);
    if (id === undefined) {
      id = this.#fills.length;
      this.#fills.push(fill);
      this.#fillIndex.set(key, id);
    }
    return id;
  }

  #borderId(border) {
    const key = styleKey(border);
    if (!key) return 0;
    let id = this.#borderIndex.get(key);
    if (id === undefined) {
      id = this.#borders.length;
      this.#borders.push(border);
      this.#borderIndex.set(key, id);
    }
    return id;
  }

  /** @deprecated Use styleIndexFor({ numFmt }). Kept for Phase 2 compatibility. */
  styleIndex(numFmt) {
    return this.styleIndexFor({ numFmt });
  }

  /**
   * Returns a cellXfs index for a combined style.
   * @param {{ numFmt?:string|null, font?:object|null, fill?:object|null, border?:object|null, alignment?:object|null }} spec
   */
  styleIndexFor(spec = {}) {
    const { numFmt, font, fill, border, alignment } = spec;
    const numFmtId = numFmt && numFmt !== 'General' ? this.#formatId(numFmt) : 0;
    const fontId = this.#fontId(font);
    const fillId = this.#fillId(fill);
    const borderId = this.#borderId(border);
    if (numFmtId === 0 && fontId === 0 && fillId === 0 && borderId === 0 && !alignment) return 0;
    const key = this.#xfKey(numFmtId, fontId, fillId, borderId, alignment ?? null);
    let index = this.#xfIndex.get(key);
    if (index === undefined) {
      index = this.#xfs.length;
      this.#xfs.push({ numFmtId, fontId, fillId, borderId, alignment: alignment ?? null });
      this.#xfIndex.set(key, index);
    }
    return index;
  }

  dxfId(spec) {
    const key = JSON.stringify(spec);
    let id = this.#dxfIndex.get(key);
    if (id === undefined) {
      id = this.#dxfs.length;
      this.#dxfs.push(spec);
      this.#dxfIndex.set(key, id);
    }
    return id;
  }

  /** Registers a named cell style (e.g. "Good", "Warning") on top of an xf. */
  registerNamedStyle(name, spec) {
    const xfId = this.styleIndexFor(spec);
    this.#namedStyles.push({ name, xfId });
    return xfId;
  }

  toXml() {
    return XML_HEADER
      + `<styleSheet xmlns="${NS_MAIN}">`
      + this.#numFmtsXml()
      + this.#fontsXml()
      + this.#fillsXml()
      + this.#bordersXml()
      + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
      + this.#cellXfsXml()
      + this.#cellStylesXml()
      + this.#dxfsXml()
      + '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'
      + '</styleSheet>';
  }

  #numFmtsXml() {
    if (this.#customFormats.size === 0) return '';
    const entries = [...this.#customFormats]
      .map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeXml(code)}"/>`)
      .join('');
    return `<numFmts count="${this.#customFormats.size}">${entries}</numFmts>`;
  }

  #fontsXml() {
    const items = this.#fonts.map((f) => {
      if (f === DEFAULT_FONT) {
        return '<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>';
      }
      const parts = [];
      if (f.size) parts.push(`<sz val="${f.size}"/>`);
      if (f.bold) parts.push('<b/>');
      if (f.italic) parts.push('<i/>');
      if (f.strike) parts.push('<strike/>');
      if (f.underline) parts.push(f.underline === 'single' ? '<u/>' : `<u val="${f.underline}"/>`);
      if (f.vertAlign) parts.push(`<vertAlign val="${f.vertAlign}"/>`);
      if (f.color) parts.push(`<color rgb="${f.color}"/>`);
      if (f.name) parts.push(`<name val="${escapeXml(f.name)}"/>`);
      if (f.family !== undefined) parts.push(`<family val="${f.family}"/>`);
      if (f.scheme) parts.push(`<scheme val="${f.scheme}"/>`);
      return `<font>${parts.join('')}</font>`;
    });
    return `<fonts count="${items.length}">${items.join('')}</fonts>`;
  }

  #fillsXml() {
    const items = this.#fills.map((fill) => {
      if (fill.patternType === 'none') return '<fill><patternFill patternType="none"/></fill>';
      if (fill.patternType === 'gray125') return '<fill><patternFill patternType="gray125"/></fill>';
      let inner = `<patternFill patternType="${fill.patternType}">`;
      if (fill.fgColor) inner += `<fgColor rgb="${fill.fgColor}"/>`;
      if (fill.bgColor) inner += `<bgColor rgb="${fill.bgColor}"/>`;
      else if (fill.patternType === 'solid' && fill.fgColor) inner += '<bgColor indexed="64"/>';
      inner += '</patternFill>';
      return `<fill>${inner}</fill>`;
    });
    return `<fills count="${items.length}">${items.join('')}</fills>`;
  }

  #bordersXml() {
    const items = this.#borders.map((b) => {
      const side = (name) => {
        const s = b[name];
        if (!s || !s.style) return `<${name}/>`;
        const color = s.color ? `<color rgb="${s.color}"/>` : '';
        return `<${name} style="${s.style}">${color}</${name}>`;
      };
      const attrs = (b.diagonalUp ? ' diagonalUp="1"' : '') + (b.diagonalDown ? ' diagonalDown="1"' : '');
      return `<border${attrs}>${side('left')}${side('right')}${side('top')}${side('bottom')}${side('diagonal')}</border>`;
    });
    return `<borders count="${items.length}">${items.join('')}</borders>`;
  }

  #cellXfsXml() {
    const xfs = this.#xfs.map((xf) => {
      const flags = [];
      if (xf.numFmtId) flags.push(' applyNumberFormat="1"');
      if (xf.fontId) flags.push(' applyFont="1"');
      if (xf.fillId) flags.push(' applyFill="1"');
      if (xf.borderId) flags.push(' applyBorder="1"');
      if (xf.alignment) flags.push(' applyAlignment="1"');
      const align = xf.alignment ? this.#alignmentXml(xf.alignment) : '';
      const open = `<xf numFmtId="${xf.numFmtId}" fontId="${xf.fontId}" fillId="${xf.fillId}" borderId="${xf.borderId}" xfId="0"${flags.join('')}>`;
      return align ? `${open}${align}</xf>` : `<xf numFmtId="${xf.numFmtId}" fontId="${xf.fontId}" fillId="${xf.fillId}" borderId="${xf.borderId}" xfId="0"${flags.join('')}/>`;
    });
    return `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>`;
  }

  #alignmentXml(a) {
    const attrs = [];
    if (a.horizontal) attrs.push(` horizontal="${a.horizontal}"`);
    if (a.vertical) attrs.push(` vertical="${a.vertical}"`);
    if (a.wrapText) attrs.push(' wrapText="1"');
    if (a.shrinkToFit) attrs.push(' shrinkToFit="1"');
    if (a.textRotation !== undefined) attrs.push(` textRotation="${a.textRotation}"`);
    if (a.indent) attrs.push(` indent="${a.indent}"`);
    if (a.readingOrder) attrs.push(` readingOrder="${a.readingOrder}"`);
    return `<alignment${attrs.join('')}/>`;
  }

  #dxfsXml() {
    if (!this.#dxfs.length) return '<dxfs count="0"/>';
    const items = this.#dxfs.map((d) => {
      const parts = [];
      if (d.font) {
        const f = d.font; const fp = [];
        if (f.bold) fp.push('<b/>');
        if (f.italic) fp.push('<i/>');
        if (f.strike) fp.push('<strike/>');
        if (f.underline) fp.push(f.underline === 'single' ? '<u/>' : `<u val="${f.underline}"/>`);
        if (f.color) fp.push(`<color rgb="${f.color}"/>`);
        if (f.size) fp.push(`<sz val="${f.size}"/>`);
        if (f.name) fp.push(`<name val="${escapeXml(f.name)}"/>`);
        parts.push(`<font>${fp.join('')}</font>`);
      }
      if (d.fill) {
        const fg = d.fill.fgColor ?? d.fill;
        if (typeof fg === 'string') {
          parts.push(`<fill><patternFill><bgColor rgb="${fg}"/></patternFill></fill>`);
        } else if (fg.fgColor) {
          parts.push(`<fill><patternFill patternType="${fg.patternType ?? 'solid'}"><fgColor rgb="${fg.fgColor}"/>${fg.bgColor ? `<bgColor rgb="${fg.bgColor}"/>` : '<bgColor indexed="64"/>'}</patternFill></fill>`);
        }
      }
      if (d.border) {
        const side = (name) => {
          const s = d.border[name];
          if (!s || !s.style) return `<${name}/>`;
          const color = s.color ? `<color rgb="${s.color}"/>` : '';
          return `<${name} style="${s.style}">${color}</${name}>`;
        };
        parts.push(`<border>${side('left')}${side('right')}${side('top')}${side('bottom')}</border>`);
      }
      if (d.numFmt) {
        const fmtId = this.#formatId(d.numFmt);
        parts.push(`<numFmt numFmtId="${fmtId}" formatCode="${escapeXml(d.numFmt)}"/>`);
      }
      return `<dxf>${parts.join('')}</dxf>`;
    });
    return `<dxfs count="${items.length}">${items.join('')}</dxfs>`;
  }

  #cellStylesXml() {
    const items = [`<cellStyle name="Normal" xfId="0" builtinId="0"/>`];
    for (const { name } of this.#namedStyles) items.push(`<cellStyle name="${escapeXml(name)}" xfId="0"/>`);
    return `<cellStyles count="${items.length}">${items.join('')}</cellStyles>`;
  }
}
