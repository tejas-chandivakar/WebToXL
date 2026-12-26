// Number formats: built-in IDs (ECMA-376 §18.8.30), named presets and builders
// for common custom formats.

/** Built-in format codes Excel knows by ID. These need no <numFmt> entry. */
export const BUILTIN_FORMATS = Object.freeze({
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'mm-dd-yy', // shown in the reader's short-date format
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yy h:mm', // shown in the reader's date + time format
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
});

const BUILTIN_BY_CODE = new Map(Object.entries(BUILTIN_FORMATS).map(([id, code]) => [code, Number(id)]));

/** Returns the built-in ID for a format code, or undefined. */
export function builtinFormatId(code) {
  return BUILTIN_BY_CODE.get(code);
}

/** Named presets accepted anywhere a format is expected. */
export const PRESETS = Object.freeze({
  general: 'General',
  integer: '0',
  decimal: '0.00',
  thousands: '#,##0',
  thousands0: '#,##0',
  thousands2: '#,##0.00',
  percent: '0%',
  percent0: '0%',
  percent1: '0.0%',
  percent2: '0.00%',
  scientific: '0.00E+00',
  fraction: '# ?/?',
  currency: '"$"#,##0.00',
  currency0: '"$"#,##0',
  accounting: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
  rupees: '"\u20B9"#,##0',
  rupees2: '"\u20B9"#,##0.00',
  indian: '[>=10000000]"\u20B9"##\\,##\\,##\\,##0;[>=100000]"\u20B9"##\\,##\\,##0;"\u20B9"#,##0',
  indian2: '[>=10000000]"\u20B9"##\\,##\\,##\\,##0.00;[>=100000]"\u20B9"##\\,##\\,##0.00;"\u20B9"#,##0.00',
  date: 'mm-dd-yy',
  datetime: 'm/d/yy h:mm',
  time: 'h:mm',
  timeSeconds: 'h:mm:ss',
  time12: 'h:mm AM/PM',
  duration: '[h]:mm:ss',
  text: '@',
});

export const DATE_FORMAT = PRESETS.date;
export const DATETIME_FORMAT = PRESETS.datetime;

/** Resolves a preset name or a format code into a format code. */
export function resolveFormat(format) {
  if (format === null || format === undefined) return null;
  if (typeof format !== 'string' || format === '') throw new TypeError('Number format must be a non-empty string');
  if (Object.hasOwn(PRESETS, format)) return PRESETS[format];
  if (format.length > 255) throw new RangeError('Number format codes are limited to 255 characters');
  if (splitSections(format).length > 4) throw new RangeError(`Number format "${format}" has more than 4 sections`);
  return format;
}

/** Splits a format code on ';' outside quotes, brackets and escapes. */
function splitSections(code) {
  const sections = [''];
  let quoted = false, bracket = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '\\' && !quoted) { sections[sections.length - 1] += ch + (code[++i] ?? ''); continue; }
    if (ch === '"') quoted = !quoted;
    else if (!quoted && ch === '[') bracket = true;
    else if (!quoted && ch === ']') bracket = false;
    else if (!quoted && !bracket && ch === ';') { sections.push(''); continue; }
    sections[sections.length - 1] += ch;
  }
  return sections;
}

const zeros = (n) => (n > 0 ? '.' + '0'.repeat(n) : '');
const quote = (text) => (text ? `"${String(text).replace(/"/g, '')}"` : '');

function checkDecimals(decimals) {
  if (!Number.isInteger(decimals) || decimals < 0 || decimals > 30) {
    throw new RangeError(`decimals must be an integer from 0 to 30, got ${decimals}`);
  }
}

/** Builders for custom formats. All return a format code string. */
export const numberFormat = Object.freeze({
  /** 1234.5 → "1,234.50" (thousands: true) or "1234.50" */
  decimal(decimals = 2, { thousands = true } = {}) {
    checkDecimals(decimals);
    return (thousands ? '#,##0' : '0') + zeros(decimals);
  },

  /** 0.125 → "12.5%" with decimals = 1 */
  percent(decimals = 0) {
    checkDecimals(decimals);
    return `0${zeros(decimals)}%`;
  },

  /**
   * "₹1,234.50", or "1.234,50 €" style with position: 'suffix'.
   * indian: true groups as 12,34,567.
   */
  currency(symbol = '$', { decimals = 2, position = 'prefix', indian = false, negativeRed = false } = {}) {
    checkDecimals(decimals);
    if (indian) return numberFormat.indian(decimals, { symbol });
    const sym = quote(symbol);
    const body = `#,##0${zeros(decimals)}`;
    const positive = position === 'suffix' ? `${body} ${sym}` : `${sym}${body}`;
    return negativeRed ? `${positive};[Red]-${positive}` : positive;
  },

  /** Accounting: symbol at the left edge, negatives in brackets, zero as "-". */
  accounting(symbol = '$', decimals = 2) {
    checkDecimals(decimals);
    const sym = quote(symbol);
    const body = `#,##0${zeros(decimals)}`;
    const dash = decimals > 0 ? `"-"${'?'.repeat(decimals)}` : '"-"';
    return `_(${sym}* ${body}_);_(${sym}* (${body});_(${sym}* ${dash}_);_(@_)`;
  },

  /**
   * Indian lakh/crore grouping: 1,23,45,678.
   * Excel allows only two conditions per format, so positive numbers up to
   * 99,99,99,999 group fully; larger and negative numbers below -99,999 fall
   * back to 3-digit grouping.
   */
  indian(decimals = 0, { symbol = '' } = {}) {
    checkDecimals(decimals);
    const sym = quote(symbol);
    const d = zeros(decimals);
    return `[>=10000000]${sym}##\\,##\\,##\\,##0${d};[>=100000]${sym}##\\,##\\,##0${d};${sym}##,##0${d}`;
  },

  /** Scientific: 12345 → "1.23E+04" */
  scientific(decimals = 2) {
    checkDecimals(decimals);
    return `0${zeros(decimals)}E+00`;
  },

  /** Fraction with up to `digits` digits in the denominator, e.g. 1 1/4 */
  fraction(digits = 1) {
    if (!Number.isInteger(digits) || digits < 1 || digits > 3) throw new RangeError('fraction digits must be 1..3');
    const q = '?'.repeat(digits);
    return `# ${q}/${q}`;
  },
});
