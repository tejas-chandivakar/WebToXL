// HTML entity decoding. Covers the named entities common in tabular content
// plus all numeric references; the full HTML5 named set is not needed here.

const NAMED = Object.freeze({
  amp: '&', lt: '<', gt: '>', quot: '"', apos: "'",
  nbsp: '\u00A0', ensp: '\u2002', emsp: '\u2003', thinsp: '\u2009',
  copy: '\u00A9', reg: '\u00AE', trade: '\u2122', deg: '\u00B0',
  hellip: '\u2026', mdash: '\u2014', ndash: '\u2013', minus: '\u2212',
  lsquo: '\u2018', rsquo: '\u2019', ldquo: '\u201C', rdquo: '\u201D',
  laquo: '\u00AB', raquo: '\u00BB', times: '\u00D7', divide: '\u00F7',
  cent: '\u00A2', pound: '\u00A3', yen: '\u00A5', euro: '\u20AC', rupee: '\u20B9',
  frac12: '\u00BD', frac14: '\u00BC', frac34: '\u00BE',
  sup2: '\u00B2', sup3: '\u00B3', middot: '\u00B7', bull: '\u2022',
  check: '\u2713', cross: '\u2717', larr: '\u2190', rarr: '\u2192',
  uarr: '\u2191', darr: '\u2193', harr: '\u2194', infin: '\u221E',
  plusmn: '\u00B1', le: '\u2264', ge: '\u2265', ne: '\u2260',
});

const REF = /&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z][a-zA-Z0-9]*);?/g;

function codePoint(code) {
  // Windows-1252 overrides for the C1 range, as browsers do.
  const WIN1252 = { 128: 0x20AC, 130: 0x201A, 131: 0x0192, 132: 0x201E, 133: 0x2026,
    134: 0x2020, 135: 0x2021, 136: 0x02C6, 137: 0x2030, 138: 0x0160, 139: 0x2039,
    140: 0x0152, 142: 0x017D, 145: 0x2018, 146: 0x2019, 147: 0x201C, 148: 0x201D,
    149: 0x2022, 150: 0x2013, 151: 0x2014, 152: 0x02DC, 153: 0x2122, 154: 0x0161,
    155: 0x203A, 156: 0x0153, 158: 0x017E, 159: 0x0178 };
  if (WIN1252[code]) code = WIN1252[code];
  if (code === 0 || code > 0x10FFFF || (code >= 0xD800 && code <= 0xDFFF)) return '\uFFFD';
  return String.fromCodePoint(code);
}

/** Decodes HTML entities in a text fragment. */
export function decodeEntities(text) {
  if (text.indexOf('&') === -1) return text;
  return text.replace(REF, (match, body) => {
    if (body[0] === '#') {
      const code = body[1] === 'x' || body[1] === 'X' ? parseInt(body.slice(2), 16) : parseInt(body.slice(1), 10);
      return Number.isNaN(code) ? match : codePoint(code);
    }
    const value = NAMED[body];
    return value ?? match; // leave unknown entities untouched
  });
}
