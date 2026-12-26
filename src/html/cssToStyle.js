// Maps a flat CSS declaration map into the WebToXL style-model shapes
// (font / fill / border / alignment). Nothing here is about selectors or
// inheritance — call this after css.js has produced a resolved map, or hand it
// what getComputedStyle returned.

const BORDER_STYLE_MAP = {
  none: null, hidden: null,
  solid: 'thin', dotted: 'dotted', dashed: 'dashed',
  double: 'double', groove: 'thin', ridge: 'thin', inset: 'thin', outset: 'thin',
};

function parseLength(raw, basePt = 11) {
  if (raw === undefined || raw === null) return null;
  const text = String(raw).trim();
  const m = /^(-?\d*\.?\d+)(px|pt|em|rem|%|in|cm|mm|pc)?$/.exec(text);
  if (!m) return null;
  const n = Number.parseFloat(m[1]);
  const unit = m[2] ?? 'px';
  switch (unit) {
    case 'pt': return n;
    case 'px': return n * 0.75;      // 1pt = 1.333px
    case 'em': case 'rem': return n * basePt;
    case '%': return basePt * n / 100;
    case 'in': return n * 72;
    case 'cm': return n * 28.3465;
    case 'mm': return n * 2.83465;
    case 'pc': return n * 12;
    default: return null;
  }
}

function pickFamily(fontFamily) {
  const first = String(fontFamily).split(',')[0].trim().replace(/^["']|["']$/g, '');
  return first || null;
}

function parseBorderShorthand(raw) {
  if (!raw) return null;
  const parts = String(raw).trim().split(/\s+(?![^(]*\))/);
  let width, style, color;
  for (const p of parts) {
    if (/^(none|hidden|solid|dotted|dashed|double|groove|ridge|inset|outset)$/i.test(p)) style = p.toLowerCase();
    else if (/^(thin|medium|thick|\d*\.?\d+(px|pt|em|rem))$/i.test(p)) width = p.toLowerCase();
    else if (/^(#|rgb|rgba|hsl|hsla|[a-z])/i.test(p)) color = p;
  }
  if (!style || BORDER_STYLE_MAP[style] === null) return null;
  // Pick Excel border weight from CSS width.
  let excelStyle = BORDER_STYLE_MAP[style] ?? 'thin';
  const widthPt = width === 'thin' ? 0.75 : width === 'medium' ? 1.5 : width === 'thick' ? 3 : parseLength(width) ?? 0.75;
  if (excelStyle === 'thin' && widthPt >= 2.5) excelStyle = 'thick';
  else if (excelStyle === 'thin' && widthPt >= 1.25) excelStyle = 'medium';
  return color ? { style: excelStyle, color } : { style: excelStyle };
}

/**
 * CSS props → { font, fill, border, alignment, width, height }. Returns
 * undefined fields rather than nulls, so a caller can detect "unset" vs
 * "explicitly cleared".
 */
export function cssToExcelStyle(css, { basePt = 11 } = {}) {
  if (!css || typeof css !== 'object') return {};
  const out = {};
  const font = {};
  const alignment = {};

  if (css.color) font.color = css.color;
  if (css['font-family']) {
    const name = pickFamily(css['font-family']);
    if (name) font.name = name;
  }
  if (css['font-size']) {
    const size = parseLength(css['font-size'], basePt);
    if (size) font.size = size;
  }
  const fontWeight = css['font-weight'];
  if (fontWeight) {
    const w = /^\d+$/.test(fontWeight) ? Number(fontWeight) : null;
    if (w !== null) { if (w >= 600) font.bold = true; }
    else if (/^(bold|bolder)$/i.test(fontWeight)) font.bold = true;
  }
  if (/italic|oblique/i.test(css['font-style'] ?? '')) font.italic = true;
  const deco = css['text-decoration'] ?? css['text-decoration-line'];
  if (deco) {
    if (/underline/i.test(deco)) font.underline = 'single';
    if (/line-through/i.test(deco)) font.strike = true;
  }
  const vAlignCss = css['vertical-align'];
  if (vAlignCss === 'super') font.vertAlign = 'superscript';
  else if (vAlignCss === 'sub') font.vertAlign = 'subscript';

  let fill;
  const bg = css['background-color'] ?? css.background;
  if (bg && !/transparent|none/i.test(bg)) fill = { color: bg };

  const border = {};
  const genericBorder = css.border ? parseBorderShorthand(css.border) : null;
  if (genericBorder) {
    border.left = genericBorder;
    border.right = genericBorder;
    border.top = genericBorder;
    border.bottom = genericBorder;
  }
  for (const side of ['left', 'right', 'top', 'bottom']) {
    const shorthand = css[`border-${side}`];
    const parsed = shorthand ? parseBorderShorthand(shorthand) : null;
    if (parsed) border[side] = parsed;
    const w = css[`border-${side}-width`], s = css[`border-${side}-style`], c = css[`border-${side}-color`];
    if (s || w || c) {
      const combined = parseBorderShorthand([w, s, c].filter(Boolean).join(' '));
      if (combined) border[side] = combined;
    }
  }

  const textAlign = (css['text-align'] ?? '').toLowerCase();
  if (['left', 'right', 'center', 'justify'].includes(textAlign)) alignment.horizontal = textAlign;
  const vAlign = (css['vertical-align'] ?? '').toLowerCase();
  if (['top', 'middle', 'bottom'].includes(vAlign)) alignment.vertical = vAlign === 'middle' ? 'center' : vAlign;
  const whiteSpace = (css['white-space'] ?? '').toLowerCase();
  if (whiteSpace === 'normal' || whiteSpace.startsWith('pre-wrap')) alignment.wrapText = true;
  if (/rtl/i.test(css.direction ?? '')) alignment.readingOrder = 2;
  const rotate = parseRotate(css.transform);
  if (rotate !== null) alignment.textRotation = rotate;
  const indent = parseLength(css['text-indent'], basePt);
  if (indent && indent > 0) alignment.indent = Math.min(Math.round(indent / 7), 15);

  if (Object.keys(font).length) out.font = font;
  if (fill) out.fill = fill;
  if (Object.keys(border).length) out.border = border;
  if (Object.keys(alignment).length) out.alignment = alignment;

  const widthRaw = css.width ?? css['min-width'];
  if (widthRaw) {
    const px = parseLengthPx(widthRaw);
    if (px !== null) out.width = pxToColumnUnits(px);
  }
  const heightRaw = css.height ?? css['min-height'];
  if (heightRaw) {
    const px = parseLengthPx(heightRaw);
    if (px !== null) out.height = pxToPoints(px);
  }
  return out;
}

function parseRotate(transform) {
  if (!transform) return null;
  const m = /rotate\s*\(\s*(-?\d*\.?\d+)\s*(deg|rad|grad|turn)?\s*\)/i.exec(transform);
  if (!m) return null;
  let deg = Number.parseFloat(m[1]);
  const unit = m[2] ?? 'deg';
  if (unit === 'rad') deg = deg * 180 / Math.PI;
  else if (unit === 'grad') deg = deg * 0.9;
  else if (unit === 'turn') deg = deg * 360;
  // Normalize to -90..90.
  while (deg > 180) deg -= 360;
  while (deg < -180) deg += 360;
  if (deg > 90) deg = 90;
  if (deg < -90) deg = -90;
  return Math.round(deg);
}

function parseLengthPx(raw) {
  const text = String(raw).trim();
  const m = /^(-?\d*\.?\d+)(px|pt|em|rem|in|cm|mm|pc)?$/.exec(text);
  if (!m) return null;
  const n = Number.parseFloat(m[1]);
  const unit = m[2] ?? 'px';
  switch (unit) {
    case 'px': return n;
    case 'pt': return n / 0.75;
    case 'in': return n * 96;
    case 'cm': return n * 37.8;
    case 'mm': return n * 3.78;
    case 'pc': return n * 16;
    default: return null;
  }
}

function pxToColumnUnits(px) {
  // Excel column width is roughly px / 7 for Calibri 11.
  return Math.max(4, Math.round((px / 7) * 100) / 100);
}

function pxToPoints(px) {
  return Math.round(px * 0.75 * 100) / 100;
}
