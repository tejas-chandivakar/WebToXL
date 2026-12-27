// Parse xl/styles.xml so the reader can expose the number format code of
// each cell and classify it (number / date / percent / currency / text).
//
// Format id ranges per ECMA-376 §18.8.30:
//   14–22, 45–47  dates / times
//   9–10          percents
//   5–8, 37–44    currency / accounting
//   0–48 (except 23–36) are built-in and need not appear in <numFmts>.

export const BUILTIN_FORMATS = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '"$"#,##0_);("$"#,##0)',
  6: '"$"#,##0_);[Red]("$"#,##0)',
  7: '"$"#,##0.00_);("$"#,##0.00)',
  8: '"$"#,##0.00_);[Red]("$"#,##0.00)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'mm-dd-yy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yy h:mm',
  37: '#,##0_);(#,##0)',
  38: '#,##0_);[Red](#,##0)',
  39: '#,##0.00_);(#,##0.00)',
  40: '#,##0.00_);[Red](#,##0.00)',
  41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
};

export const BUILTIN_DATE_IDS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47]);
export const BUILTIN_PERCENT_IDS = new Set([9, 10]);
export const BUILTIN_CURRENCY_IDS = new Set([5, 6, 7, 8, 37, 38, 39, 40, 41, 42, 43, 44]);
export const BUILTIN_TEXT_IDS = new Set([49]);

/**
 * Strip format-code pieces that don't carry type information:
 *   - "..." string literals
 *   - \x single-char escapes
 *   - [...] brackets (colors, conditions, currency locale tags), EXCEPT
 *     elapsed-time bracket tokens [h], [hh], [m], [mm], [s], [ss] — those
 *     stay so elapsed formats still read as date/time.
 */
export function stripFormatCode(code) {
  if (typeof code !== 'string') return '';
  let out = '';
  for (let i = 0; i < code.length; ) {
    const c = code[i];
    if (c === '"') {
      i++;
      while (i < code.length && code[i] !== '"') i++;
      i++;
    } else if (c === '\\' && i + 1 < code.length) {
      i += 2;
    } else if (c === '[') {
      const close = code.indexOf(']', i);
      if (close < 0) break;
      const inner = code.substring(i + 1, close);
      if (/^(h+|m+|s+)$/i.test(inner)) out += inner;
      i = close + 1;
    } else {
      out += c;
      i++;
    }
  }
  return out;
}

/** True when the format code represents a date/time (including elapsed time). */
export function isDateFormatCode(code) {
  const bare = stripFormatCode(code);
  // d, y, h, s unambiguously mean date/time.
  // 'm' is ambiguous (month vs minute) but doesn't appear in standard number
  // formats, so treat any 'm' outside brackets/quotes as date/time too.
  return /[dyhsm]/i.test(bare);
}

/** Return 'number' | 'date' | 'percent' | 'currency' | 'text'. */
export function classifyFormat(code, numFmtId) {
  if (BUILTIN_TEXT_IDS.has(numFmtId) || code === '@') return 'text';
  if (BUILTIN_DATE_IDS.has(numFmtId)) return 'date';
  if (isDateFormatCode(code)) return 'date';
  if (BUILTIN_PERCENT_IDS.has(numFmtId)) return 'percent';
  if (BUILTIN_CURRENCY_IDS.has(numFmtId)) return 'currency';
  const bare = stripFormatCode(code);
  if (/%/.test(bare)) return 'percent';
  if (/[$£€¥₹]/.test(code)) return 'currency';
  // [$XXX-409] locale-tagged currency
  if (/\[\$[^\]]*\]/.test(code)) return 'currency';
  return 'number';
}

/**
 * Parse xl/styles.xml.
 *
 * @returns {{
 *   numFmtById: Map<number, string>,
 *   cellXfs: Array<{ numFmtId: number }>
 * }}
 */
export function parseStyles(xml) {
  const numFmtById = new Map();
  for (const [id, code] of Object.entries(BUILTIN_FORMATS)) {
    numFmtById.set(Number(id), code);
  }
  const cellXfs = [];
  if (!xml) return { numFmtById, cellXfs };

  // <numFmt numFmtId="164" formatCode="..."/>
  const numFmtRe = /<(?:[\w-]+:)?numFmt\b[^>]*\/?>/g;
  let m;
  while ((m = numFmtRe.exec(xml)) !== null) {
    const tag = m[0];
    const idMatch = tag.match(/\bnumFmtId=["']?(\d+)["']?/);
    const codeMatch = tag.match(/\bformatCode=(?:"([^"]*)"|'([^']*)')/);
    if (idMatch && codeMatch) {
      numFmtById.set(Number(idMatch[1]), decodeXmlEntities(codeMatch[1] ?? codeMatch[2]));
    }
  }

  // <cellXfs> ... <xf numFmtId="..." ... /> </cellXfs>
  const cellXfsMatch = xml.match(/<(?:[\w-]+:)?cellXfs\b[^>]*>([\s\S]*?)<\/(?:[\w-]+:)?cellXfs>/);
  if (cellXfsMatch) {
    const inner = cellXfsMatch[1];
    const xfRe = /<(?:[\w-]+:)?xf\b[^>]*\/?>/g;
    let xm;
    while ((xm = xfRe.exec(inner)) !== null) {
      const tag = xm[0];
      const idMatch = tag.match(/\bnumFmtId=["']?(\d+)["']?/);
      cellXfs.push({ numFmtId: idMatch ? Number(idMatch[1]) : 0 });
    }
  }

  return { numFmtById, cellXfs };
}

function decodeXmlEntities(s) {
  return s
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)));
}
