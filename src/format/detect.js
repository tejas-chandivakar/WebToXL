// Detects the real type of text as it appears on a web page:
// "₹1,25,000.50" → 125000.5 with an Indian currency format, "12.5%" → 0.125,
// "26/12/2026" → a Date, "00123" → text that keeps its zeros.

import { numberFormat, DATE_FORMAT, DATETIME_FORMAT, PRESETS } from './numFmt.js';

export const DEFAULT_PARSE_OPTIONS = Object.freeze({
  /** '.' → 1,234.56 (default) or ',' → 1.234,56 */
  decimalSeparator: '.',
  /** Order for ambiguous numeric dates such as 05/06/2026: 'DMY' | 'MDY' | 'YMD' */
  dateOrder: 'DMY',
  dates: true,
  booleans: true,
  percentages: true,
  currencies: true,
});

// Longest first, so "Rs." wins over "Rs".
const CURRENCY_SYMBOLS = ['USD', 'EUR', 'GBP', 'INR', 'JPY', 'Rs.', 'Rs', 'US$', '₹', '$', '€', '£', '¥', '₩', '₽', '₺', '₫', '฿', '₦', '₱', '₪', '₴']
  .sort((a, b) => b.length - a.length);

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const MONTH_FULL = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];

const SPACES = /[\u00A0\u2007\u202F\u2009]/g; // no-break and thin spaces used as separators
const MAX_SAFE_DIGITS = 15; // Excel keeps 15 significant digits

const text = (value) => ({ value, numFmt: null, type: 'string' });

function monthIndex(name) {
  const lower = name.toLowerCase().replace(/\.$/, '');
  if (lower === 'sept') return 8;
  const short = MONTHS.indexOf(lower.slice(0, 3));
  if (short === -1) return -1;
  // Accept "Dec" and "December", not "Decxyz".
  return lower.length === 3 || MONTH_FULL[short] === lower ? short : -1;
}

function fullYear(y) {
  if (y.length === 4) return Number(y);
  if (y.length === 2) {
    const n = Number(y);
    return n < 30 ? 2000 + n : 1900 + n; // Excel's two-digit-year rule
  }
  return NaN;
}

function parseTime(match, offset = 0) {
  let h = Number(match[offset]);
  const m = Number(match[offset + 1]);
  const s = match[offset + 2] !== undefined ? Number(match[offset + 2]) : 0;
  const ampm = match[offset + 3]?.replace(/\./g, '').toLowerCase();
  if (m > 59 || s > 59) return null;
  if (ampm) {
    if (h < 1 || h > 12) return null;
    if (ampm === 'pm' && h !== 12) h += 12;
    if (ampm === 'am' && h === 12) h = 0;
  } else if (h > 23) {
    return null;
  }
  return { h, m, s, seconds: match[offset + 2] !== undefined, ampm: Boolean(ampm) };
}

function buildDate(y, mo, d, time) {
  if (!(y >= 1000 && y <= 9999) || mo < 0 || mo > 11 || d < 1 || d > 31) return null;
  const date = new Date(y, mo, d, time?.h ?? 0, time?.m ?? 0, time?.s ?? 0);
  date.setFullYear(y); // years 0..99 are not remapped since y >= 1000
  // Reject impossible dates such as 31/02/2026 that JS would roll over.
  if (date.getFullYear() !== y || date.getMonth() !== mo || date.getDate() !== d) return null;
  return date;
}

const TIME = '(\\d{1,2}):(\\d{2})(?::(\\d{2}))?\\s*([AaPp]\\.?[Mm]\\.?)?';
const RE_ISO = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?(Z|[+-]\d{2}:?\d{2})?)?$/;
const RE_NUMERIC_DATE = new RegExp(`^(\\d{1,4})([/.\\-])(\\d{1,2})\\2(\\d{1,4})(?:[ T,]+${TIME})?$`);
const RE_DAY_MONTH = new RegExp(`^(\\d{1,2})(?:st|nd|rd|th)?[\\s\\-/]+([A-Za-z]{3,9}\\.?),?[\\s\\-/]+(\\d{2}|\\d{4})(?:[ ,]+${TIME})?$`);
const RE_MONTH_DAY = new RegExp(`^([A-Za-z]{3,9}\\.?)[\\s\\-]+(\\d{1,2})(?:st|nd|rd|th)?,?[\\s\\-]+(\\d{4})(?:[ ,]+${TIME})?$`);
const RE_TIME_ONLY = new RegExp(`^${TIME}$`);

function dateResult(date, time) {
  return { value: date, numFmt: time ? DATETIME_FORMAT : DATE_FORMAT, type: 'date' };
}

function parseDate(s, order) {
  let m = RE_ISO.exec(s);
  if (m) {
    if (m[7]) {
      // Explicit zone: convert to the reader's local wall-clock time.
      const date = new Date(s.replace(' ', 'T'));
      return Number.isNaN(date.getTime()) ? null : dateResult(date, true);
    }
    const time = m[4] !== undefined ? { h: +m[4], m: +m[5], s: m[6] !== undefined ? +m[6] : 0 } : null;
    if (time && (time.h > 23 || time.m > 59 || time.s > 59)) return null;
    const date = buildDate(+m[1], +m[2] - 1, +m[3], time);
    return date && dateResult(date, time);
  }

  m = RE_NUMERIC_DATE.exec(s);
  if (m) {
    const [, a, , b, c] = m;
    const time = m[5] !== undefined ? parseTime(m, 5) : null;
    if (m[5] !== undefined && !time) return null;
    let y, mo, d;
    if (a.length === 4) { // 2026/12/26
      if (c.length > 2) return null;
      [y, mo, d] = [Number(a), Number(b), Number(c)];
    } else {
      if (a.length > 2 || (c.length !== 2 && c.length !== 4)) return null;
      y = fullYear(c);
      const first = Number(a), second = Number(b);
      let dmy = order !== 'MDY';
      if (first > 12 && second <= 12) dmy = true;
      else if (second > 12 && first <= 12) dmy = false;
      [d, mo] = dmy ? [first, second] : [second, first];
    }
    const date = buildDate(y, mo - 1, d, time);
    return date && dateResult(date, time);
  }

  m = RE_DAY_MONTH.exec(s);
  if (m) {
    const mo = monthIndex(m[2]);
    const time = m[4] !== undefined ? parseTime(m, 4) : null;
    if (mo === -1 || (m[4] !== undefined && !time)) return null;
    const date = buildDate(fullYear(m[3]), mo, Number(m[1]), time);
    return date && dateResult(date, time);
  }

  m = RE_MONTH_DAY.exec(s);
  if (m) {
    const mo = monthIndex(m[1]);
    const time = m[4] !== undefined ? parseTime(m, 4) : null;
    if (mo === -1 || (m[4] !== undefined && !time)) return null;
    const date = buildDate(Number(m[3]), mo, Number(m[2]), time);
    return date && dateResult(date, time);
  }

  m = RE_TIME_ONLY.exec(s);
  if (m) {
    const time = parseTime(m, 1);
    if (!time) return null;
    const fraction = (time.h * 3600 + time.m * 60 + time.s) / 86400;
    const numFmt = time.ampm
      ? (time.seconds ? 'h:mm:ss AM/PM' : PRESETS.time12)
      : (time.seconds ? PRESETS.timeSeconds : PRESETS.time);
    return { value: fraction, numFmt, type: 'number' };
  }
  return null;
}

/**
 * Parses the numeric core (no sign, symbol or %).
 * Returns { value, decimals, grouping: 'none'|'thousands'|'indian' } or null.
 */
function parseNumberCore(core, decimalSeparator) {
  const dec = decimalSeparator === ',' ? ',' : '.';
  const grp = dec === ',' ? '\\.' : ',';
  const d = dec === ',' ? ',' : '\\.';
  const frac = `(?:${d}(\\d+))?`;

  let m, grouping = 'none', intPart, fracPart;
  if ((m = new RegExp(`^(\\d+)${frac}$`).exec(core))) {
    [intPart, fracPart] = [m[1], m[2]];
  } else if ((m = new RegExp(`^${d}(\\d+)$`).exec(core))) {
    [intPart, fracPart] = ['0', m[1]];
  } else if ((m = new RegExp(`^(\\d{1,3}(?:${grp}\\d{3})+)${frac}$`).exec(core))) {
    [intPart, fracPart, grouping] = [m[1].replace(/[.,]/g, ''), m[2], 'thousands'];
  } else if ((m = new RegExp(`^(\\d{1,3}(?: \\d{3})+)${frac}$`).exec(core))) {
    [intPart, fracPart, grouping] = [m[1].replace(/ /g, ''), m[2], 'thousands'];
  } else if (dec === '.' && (m = /^(\d{1,2}(?:,\d{2})+,\d{3})(?:\.(\d+))?$/.exec(core))) {
    [intPart, fracPart, grouping] = [m[1].replace(/,/g, ''), m[2], 'indian'];
  } else if ((m = /^(\d+(?:[.,]\d+)?)[eE]([+-]?\d+)$/.exec(core))) {
    const value = Number(`${m[1].replace(',', '.')}e${m[2]}`);
    return Number.isFinite(value) ? { value, decimals: 2, grouping: 'scientific' } : null;
  } else {
    return null;
  }

  const significant = (intPart.replace(/^0+/, '') + (fracPart ?? '')).replace(/0+$/, '');
  if (significant.length > MAX_SAFE_DIGITS) return { tooLong: true };
  const value = Number(`${intPart}.${fracPart ?? '0'}`);
  const decimals = Math.min(fracPart ? fracPart.length : 0, 30); // format codes allow up to 30
  return { value, decimals, grouping, intPart, fracPart };
}

function stripCurrency(s) {
  for (const sym of CURRENCY_SYMBOLS) {
    const isCode = /^[A-Z]/.test(sym);
    const head = s.slice(0, sym.length);
    if (isCode ? head.toUpperCase() === sym.toUpperCase() : head === sym) {
      const rest = s.slice(sym.length);
      // A letter code must be followed by a space, digit, sign or dot: "INR 500", "Rs.500".
      if (isCode && !/^[\s\d.\-+(]/.test(rest)) continue;
      return { symbol: sym, position: 'prefix', rest: rest.trimStart() };
    }
    const tail = s.slice(-sym.length);
    if (s.length > sym.length && (isCode ? tail.toUpperCase() === sym.toUpperCase() : tail === sym)) {
      const rest = s.slice(0, -sym.length);
      if (isCode && !/[\s\d]$/.test(rest)) continue;
      return { symbol: sym, position: 'suffix', rest: rest.trimEnd() };
    }
  }
  return null;
}

/**
 * Detects the type of a text value.
 * @param {string} input
 * @param {Partial<typeof DEFAULT_PARSE_OPTIONS>} [options]
 * @returns {{ value: string|number|boolean|Date|null, numFmt: string|null, type: string }}
 */
export function detectType(input, options = {}) {
  if (typeof input !== 'string') throw new TypeError('detectType expects a string');
  const opts = { ...DEFAULT_PARSE_OPTIONS, ...options };
  const s = input.replace(SPACES, ' ').replace(/\u2212/g, '-').trim();
  if (s === '') return { value: null, numFmt: null, type: 'empty' };

  if (opts.booleans && /^(true|false)$/i.test(s)) {
    return { value: s.toLowerCase() === 'true', numFmt: null, type: 'boolean' };
  }

  // Codes that only look numeric must stay text: 00123, +91 98765 43210, 1234567890123456.
  if (/^0\d+$/.test(s) || /^\+\d[\d\s-]{6,}$/.test(s) || /^\d{16,}$/.test(s)) {
    return { value: input, numFmt: PRESETS.text, type: 'string' };
  }

  if (opts.dates) {
    const date = parseDate(s, opts.dateOrder);
    if (date) return date;
  }

  // Sign, parentheses, currency and percent wrappers around the number.
  let rest = s, negative = false, currency = null, percent = false;
  if (/^\(.+\)$/.test(rest)) { negative = true; rest = rest.slice(1, -1).trim(); }
  if (/^[-+]/.test(rest)) { negative = rest[0] === '-'; rest = rest.slice(1).trimStart(); }
  if (opts.currencies) {
    currency = stripCurrency(rest);
    if (currency) {
      rest = currency.rest;
      if (/^[-+]/.test(rest)) { // "₹-500"
        if (negative) return text(input);
        negative = rest[0] === '-';
        rest = rest.slice(1).trimStart();
      }
    }
  }
  if (opts.percentages && rest.endsWith('%')) {
    percent = true;
    rest = rest.slice(0, -1).trimEnd();
  }
  if (currency && percent) return text(input);

  const num = parseNumberCore(rest, opts.decimalSeparator);
  if (!num) return text(input);
  if (num.tooLong) return { value: input, numFmt: PRESETS.text, type: 'string' };

  let value = negative ? -num.value : num.value;
  if (percent) value = Number((value / 100).toPrecision(15));
  if (Object.is(value, -0)) value = 0;

  let numFmt = null;
  if (percent) {
    numFmt = numberFormat.percent(num.decimals);
  } else if (currency) {
    numFmt = numberFormat.currency(currency.symbol, {
      decimals: num.decimals,
      position: currency.position,
      indian: num.grouping === 'indian',
    });
  } else if (num.grouping === 'indian') {
    numFmt = numberFormat.indian(num.decimals);
  } else if (num.grouping === 'thousands') {
    numFmt = numberFormat.decimal(num.decimals, { thousands: true });
  } else if (num.grouping === 'scientific') {
    numFmt = PRESETS.scientific;
  } else if (num.fracPart && num.fracPart.endsWith('0')) {
    numFmt = numberFormat.decimal(num.decimals, { thousands: false }); // keep "52.50"
  }
  return { value, numFmt, type: 'number' };
}
