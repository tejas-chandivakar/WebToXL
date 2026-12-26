// The style model: canonical shapes for font, fill, border and alignment.
//
// Every normalize* function returns either null (meaning "no override of the
// default") or a frozen object with only the fields that were set. The output
// is used as the cache key in StyleRegistry, so stable field order and only
// meaningful values matter — do not add defaults here.

import { toArgb } from './color.js';

export const BORDER_STYLES = new Set([
  'none', 'thin', 'medium', 'thick', 'hair', 'dotted', 'dashed',
  'dashDot', 'dashDotDot', 'double', 'mediumDashed',
  'mediumDashDot', 'mediumDashDotDot', 'slantDashDot',
]);

export const HORIZONTAL_ALIGN = new Set([
  'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed', 'general',
]);

export const VERTICAL_ALIGN = new Set(['top', 'center', 'bottom', 'justify', 'distributed']);

export const PATTERN_TYPES = new Set([
  'none', 'solid', 'darkDown', 'darkGray', 'darkGrid', 'darkHorizontal',
  'darkTrellis', 'darkUp', 'darkVertical', 'gray0625', 'gray125',
  'lightDown', 'lightGray', 'lightGrid', 'lightHorizontal',
  'lightTrellis', 'lightUp', 'lightVertical', 'mediumGray',
]);

export const UNDERLINE_STYLES = new Set(['single', 'double', 'singleAccounting', 'doubleAccounting']);

/** Ascending key order for cache-key stability. */
function sortedShallow(obj) {
  const out = {};
  for (const key of Object.keys(obj).sort()) out[key] = obj[key];
  return Object.freeze(out);
}

/**
 * Normalizes a font spec. Accepts shorthands:
 *   normalizeFont('bold')                       → { bold: true }
 *   normalizeFont({ name:'Arial', size:12 })
 *   normalizeFont({ color:'red', bold:true, underline:true })
 */
export function normalizeFont(input) {
  if (!input) return null;
  if (typeof input === 'string') {
    const key = input.toLowerCase();
    if (key === 'bold') return sortedShallow({ bold: true });
    if (key === 'italic') return sortedShallow({ italic: true });
    if (key === 'underline') return sortedShallow({ underline: 'single' });
    if (key === 'strike' || key === 'strikethrough') return sortedShallow({ strike: true });
    return null;
  }
  if (typeof input !== 'object') return null;
  const out = {};
  if (input.name) out.name = String(input.name).trim();
  if (input.size !== undefined) {
    const n = Number(input.size);
    if (Number.isFinite(n) && n > 0) out.size = Math.round(n * 2) / 2; // Excel stores half-points
  }
  if (input.color !== undefined) {
    const c = toArgb(input.color);
    if (c) out.color = c;
  }
  if (input.bold === true) out.bold = true;
  if (input.italic === true) out.italic = true;
  if (input.strike === true || input.strikethrough === true) out.strike = true;
  if (input.underline === true) out.underline = 'single';
  else if (typeof input.underline === 'string' && UNDERLINE_STYLES.has(input.underline)) out.underline = input.underline;
  if (input.vertAlign === 'superscript' || input.superscript === true) out.vertAlign = 'superscript';
  else if (input.vertAlign === 'subscript' || input.subscript === true) out.vertAlign = 'subscript';
  if (input.family !== undefined) {
    const f = Number(input.family);
    if (Number.isInteger(f) && f >= 0 && f <= 5) out.family = f;
  }
  if (input.scheme === 'minor' || input.scheme === 'major') out.scheme = input.scheme;
  return Object.keys(out).length ? sortedShallow(out) : null;
}

/**
 * Normalizes a fill spec.
 *   normalizeFill('#FFE699')
 *   normalizeFill({ color:'red' })               // solid
 *   normalizeFill({ patternType:'darkDown', fgColor:'red', bgColor:'white' })
 */
export function normalizeFill(input) {
  if (!input) return null;
  if (typeof input === 'string') {
    const c = toArgb(input);
    return c ? sortedShallow({ patternType: 'solid', fgColor: c }) : null;
  }
  if (typeof input !== 'object') return null;
  const out = {};
  const pattern = input.patternType ?? (input.color || input.fgColor ? 'solid' : 'none');
  if (!PATTERN_TYPES.has(pattern)) return null;
  out.patternType = pattern;
  const fg = toArgb(input.fgColor ?? input.color);
  if (fg) out.fgColor = fg;
  const bg = toArgb(input.bgColor);
  if (bg) out.bgColor = bg;
  if (out.patternType === 'none' && !out.fgColor && !out.bgColor) return null;
  return sortedShallow(out);
}

function normalizeBorderSide(input) {
  if (!input) return null;
  if (typeof input === 'string') {
    if (BORDER_STYLES.has(input) && input !== 'none') return sortedShallow({ style: input });
    return null;
  }
  if (typeof input !== 'object') return null;
  const style = input.style && BORDER_STYLES.has(input.style) && input.style !== 'none' ? input.style : null;
  if (!style) return null;
  const color = toArgb(input.color);
  return sortedShallow(color ? { style, color } : { style });
}

/**
 * Normalizes a border spec.
 *   normalizeBorder('thin')                       // all four sides
 *   normalizeBorder({ bottom: 'medium', top: { style:'thin', color:'#888' } })
 *   normalizeBorder({ all: 'thin', bottom: 'medium' })
 */
export function normalizeBorder(input) {
  if (!input) return null;
  if (typeof input === 'string' && BORDER_STYLES.has(input) && input !== 'none') {
    const side = sortedShallow({ style: input });
    return sortedShallow({ left: side, right: side, top: side, bottom: side });
  }
  if (typeof input !== 'object') return null;

  const base = input.all;
  const out = {};
  const defaultSide = base ? normalizeBorderSide(base) : null;
  for (const name of ['left', 'right', 'top', 'bottom', 'diagonal']) {
    const side = normalizeBorderSide(input[name]) ?? (name !== 'diagonal' ? defaultSide : null);
    if (side) out[name] = side;
  }
  if (input.diagonalUp === true) out.diagonalUp = true;
  if (input.diagonalDown === true) out.diagonalDown = true;
  if (!out.diagonal && (out.diagonalUp || out.diagonalDown)) delete out.diagonalUp, delete out.diagonalDown;
  return Object.keys(out).length ? sortedShallow(out) : null;
}

/**
 * Normalizes an alignment spec.
 *   normalizeAlignment('center')                                       // horizontal
 *   normalizeAlignment({ horizontal:'center', vertical:'middle', wrap:true })
 */
export function normalizeAlignment(input) {
  if (!input) return null;
  if (typeof input === 'string') {
    if (HORIZONTAL_ALIGN.has(input)) return sortedShallow({ horizontal: input });
    if (VERTICAL_ALIGN.has(input)) return sortedShallow({ vertical: input });
    return null;
  }
  if (typeof input !== 'object') return null;
  const out = {};
  const h = input.horizontal;
  if (typeof h === 'string' && HORIZONTAL_ALIGN.has(h)) out.horizontal = h;
  const v = input.vertical === 'middle' ? 'center' : input.vertical;
  if (typeof v === 'string' && VERTICAL_ALIGN.has(v)) out.vertical = v;
  if (input.wrapText === true || input.wrap === true) out.wrapText = true;
  if (input.shrinkToFit === true || input.shrink === true) out.shrinkToFit = true;
  if (input.textRotation !== undefined) {
    const r = Math.trunc(Number(input.textRotation));
    if (Number.isFinite(r)) {
      // Excel: 0..90 counter-clockwise, 91..180 clockwise (encoded as 90+n for -n).
      let rot = r;
      if (rot < 0) rot = 90 - rot; // -45 → 135
      if (rot >= 0 && rot <= 180) out.textRotation = rot;
    }
  }
  if (input.indent !== undefined) {
    const n = Math.trunc(Number(input.indent));
    if (Number.isInteger(n) && n > 0 && n <= 250) out.indent = n;
  }
  if (input.readingOrder !== undefined) {
    const n = Number(input.readingOrder);
    if (n === 1 || n === 2) out.readingOrder = n; // 1 LTR, 2 RTL
  } else if (input.rtl === true) out.readingOrder = 2;
  else if (input.ltr === true) out.readingOrder = 1;
  return Object.keys(out).length ? sortedShallow(out) : null;
}

/**
 * Merges a style patch into an existing style, producing a new frozen style.
 * null parts stay null; later parts win. Only font/fill/border/alignment live
 * here — the number format is tracked on Cell.numFmt.
 */
export function mergeStyle(base, patch) {
  if (!patch) return base;
  const out = { ...base };
  if (patch.font !== undefined) out.font = patch.font ? sortedShallow({ ...(base?.font ?? {}), ...patch.font }) : null;
  if (patch.fill !== undefined) out.fill = patch.fill;
  if (patch.border !== undefined) {
    if (!patch.border) out.border = null;
    else out.border = sortedShallow({ ...(base?.border ?? {}), ...patch.border });
  }
  if (patch.alignment !== undefined) {
    if (!patch.alignment) out.alignment = null;
    else out.alignment = sortedShallow({ ...(base?.alignment ?? {}), ...patch.alignment });
  }
  return Object.freeze(out);
}

/** Stable JSON key for a style value, for StyleRegistry de-duplication. */
export function styleKey(part) {
  if (!part) return '';
  return JSON.stringify(part);
}
