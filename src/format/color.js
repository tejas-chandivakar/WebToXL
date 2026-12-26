// Color utilities. Converts hex, rgb/rgba, hsl/hsla and CSS named colors into
// the eight-hex-digit ARGB form that Excel's styles.xml uses (e.g. FFFF0000
// for opaque red). Alpha is preserved; 'transparent' becomes null (meaning
// "no color").

const NAMED_COLORS = {
  aliceblue: 'F0F8FF', antiquewhite: 'FAEBD7', aqua: '00FFFF', aquamarine: '7FFFD4',
  azure: 'F0FFFF', beige: 'F5F5DC', bisque: 'FFE4C4', black: '000000',
  blanchedalmond: 'FFEBCD', blue: '0000FF', blueviolet: '8A2BE2', brown: 'A52A2A',
  burlywood: 'DEB887', cadetblue: '5F9EA0', chartreuse: '7FFF00', chocolate: 'D2691E',
  coral: 'FF7F50', cornflowerblue: '6495ED', cornsilk: 'FFF8DC', crimson: 'DC143C',
  cyan: '00FFFF', darkblue: '00008B', darkcyan: '008B8B', darkgoldenrod: 'B8860B',
  darkgray: 'A9A9A9', darkgrey: 'A9A9A9', darkgreen: '006400', darkkhaki: 'BDB76B',
  darkmagenta: '8B008B', darkolivegreen: '556B2F', darkorange: 'FF8C00', darkorchid: '9932CC',
  darkred: '8B0000', darksalmon: 'E9967A', darkseagreen: '8FBC8F', darkslateblue: '483D8B',
  darkslategray: '2F4F4F', darkslategrey: '2F4F4F', darkturquoise: '00CED1', darkviolet: '9400D3',
  deeppink: 'FF1493', deepskyblue: '00BFFF', dimgray: '696969', dimgrey: '696969',
  dodgerblue: '1E90FF', firebrick: 'B22222', floralwhite: 'FFFAF0', forestgreen: '228B22',
  fuchsia: 'FF00FF', gainsboro: 'DCDCDC', ghostwhite: 'F8F8FF', gold: 'FFD700',
  goldenrod: 'DAA520', gray: '808080', grey: '808080', green: '008000',
  greenyellow: 'ADFF2F', honeydew: 'F0FFF0', hotpink: 'FF69B4', indianred: 'CD5C5C',
  indigo: '4B0082', ivory: 'FFFFF0', khaki: 'F0E68C', lavender: 'E6E6FA',
  lavenderblush: 'FFF0F5', lawngreen: '7CFC00', lemonchiffon: 'FFFACD', lightblue: 'ADD8E6',
  lightcoral: 'F08080', lightcyan: 'E0FFFF', lightgoldenrodyellow: 'FAFAD2', lightgray: 'D3D3D3',
  lightgrey: 'D3D3D3', lightgreen: '90EE90', lightpink: 'FFB6C1', lightsalmon: 'FFA07A',
  lightseagreen: '20B2AA', lightskyblue: '87CEFA', lightslategray: '778899', lightslategrey: '778899',
  lightsteelblue: 'B0C4DE', lightyellow: 'FFFFE0', lime: '00FF00', limegreen: '32CD32',
  linen: 'FAF0E6', magenta: 'FF00FF', maroon: '800000', mediumaquamarine: '66CDAA',
  mediumblue: '0000CD', mediumorchid: 'BA55D3', mediumpurple: '9370DB', mediumseagreen: '3CB371',
  mediumslateblue: '7B68EE', mediumspringgreen: '00FA9A', mediumturquoise: '48D1CC', mediumvioletred: 'C71585',
  midnightblue: '191970', mintcream: 'F5FFFA', mistyrose: 'FFE4E1', moccasin: 'FFE4B5',
  navajowhite: 'FFDEAD', navy: '000080', oldlace: 'FDF5E6', olive: '808000',
  olivedrab: '6B8E23', orange: 'FFA500', orangered: 'FF4500', orchid: 'DA70D6',
  palegoldenrod: 'EEE8AA', palegreen: '98FB98', paleturquoise: 'AFEEEE', palevioletred: 'DB7093',
  papayawhip: 'FFEFD5', peachpuff: 'FFDAB9', peru: 'CD853F', pink: 'FFC0CB',
  plum: 'DDA0DD', powderblue: 'B0E0E6', purple: '800080', rebeccapurple: '663399',
  red: 'FF0000', rosybrown: 'BC8F8F', royalblue: '4169E1', saddlebrown: '8B4513',
  salmon: 'FA8072', sandybrown: 'F4A460', seagreen: '2E8B57', seashell: 'FFF5EE',
  sienna: 'A0522D', silver: 'C0C0C0', skyblue: '87CEEB', slateblue: '6A5ACD',
  slategray: '708090', slategrey: '708090', snow: 'FFFAFA', springgreen: '00FF7F',
  steelblue: '4682B4', tan: 'D2B48C', teal: '008080', thistle: 'D8BFD8',
  tomato: 'FF6347', turquoise: '40E0D0', violet: 'EE82EE', wheat: 'F5DEB3',
  white: 'FFFFFF', whitesmoke: 'F5F5F5', yellow: 'FFFF00', yellowgreen: '9ACD32',
};

const HEX3 = /^#?([0-9a-f])([0-9a-f])([0-9a-f])$/i;
const HEX4 = /^#?([0-9a-f])([0-9a-f])([0-9a-f])([0-9a-f])$/i;
const HEX6 = /^#?([0-9a-f]{6})$/i;
const HEX8 = /^#?([0-9a-f]{8})$/i;
const RGB_FN = /^rgba?\s*\(\s*([-+\d.%]+)\s*[,\s]\s*([-+\d.%]+)\s*[,\s]\s*([-+\d.%]+)(?:\s*[,/]\s*([-+\d.%]+))?\s*\)$/i;
const HSL_FN = /^hsla?\s*\(\s*([-+\d.]+)(deg|rad|grad|turn)?\s*[,\s]\s*([-+\d.]+)%\s*[,\s]\s*([-+\d.]+)%(?:\s*[,/]\s*([-+\d.%]+))?\s*\)$/i;

function parseChannel(raw, max) {
  if (raw.endsWith('%')) return clamp255(Math.round(Number.parseFloat(raw) * 255 / 100));
  return clamp255(Math.round(Number.parseFloat(raw)));

  function clamp255(n) { return Math.max(0, Math.min(255, Number.isFinite(n) ? n : 0)); }
}

function parseAlpha(raw) {
  if (raw === undefined) return 255;
  const v = raw.endsWith('%') ? Number.parseFloat(raw) / 100 : Number.parseFloat(raw);
  return Math.max(0, Math.min(255, Math.round(v * 255)));
}

function hslToRgb(h, s, l) {
  h = ((h % 360) + 360) % 360;
  s /= 100; l /= 100;
  const c = (1 - Math.abs(2 * l - 1)) * s;
  const x = c * (1 - Math.abs(((h / 60) % 2) - 1));
  const m = l - c / 2;
  let r = 0, g = 0, b = 0;
  if (h < 60)       { r = c; g = x; }
  else if (h < 120) { r = x; g = c; }
  else if (h < 180) { g = c; b = x; }
  else if (h < 240) { g = x; b = c; }
  else if (h < 300) { r = x; b = c; }
  else              { r = c; b = x; }
  return [
    Math.round((r + m) * 255),
    Math.round((g + m) * 255),
    Math.round((b + m) * 255),
  ];
}

function hex2(n) { return n.toString(16).padStart(2, '0').toUpperCase(); }

/**
 * Converts a color into Excel's ARGB hex form (eight uppercase hex digits).
 * Returns null for 'transparent', an empty/undefined value, or an unparseable
 * color (so callers can "leave this color unset").
 */
export function toArgb(input) {
  if (input === null || input === undefined || input === '') return null;
  if (typeof input !== 'string') return null;
  const text = input.trim();
  if (!text || /^transparent$/i.test(text) || /^none$/i.test(text) || /^currentcolor$/i.test(text)) return null;

  // Already in ARGB form from an earlier pass.
  if (HEX8.test(text)) return text.replace('#', '').toUpperCase();
  if (HEX6.test(text)) return 'FF' + text.replace('#', '').toUpperCase();
  let m;
  if ((m = HEX3.exec(text))) return 'FF' + (m[1] + m[1] + m[2] + m[2] + m[3] + m[3]).toUpperCase();
  if ((m = HEX4.exec(text))) {
    const a = m[1] + m[1], r = m[2] + m[2], g = m[3] + m[3], b = m[4] + m[4];
    return (a + r + g + b).toUpperCase();
  }
  if ((m = RGB_FN.exec(text))) {
    const r = parseChannel(m[1]);
    const g = parseChannel(m[2]);
    const b = parseChannel(m[3]);
    const a = parseAlpha(m[4]);
    return hex2(a) + hex2(r) + hex2(g) + hex2(b);
  }
  if ((m = HSL_FN.exec(text))) {
    let hue = Number.parseFloat(m[1]);
    const unit = m[2];
    if (unit === 'rad') hue = hue * 180 / Math.PI;
    else if (unit === 'grad') hue = hue * 0.9;
    else if (unit === 'turn') hue = hue * 360;
    const [r, g, b] = hslToRgb(hue, Number.parseFloat(m[3]), Number.parseFloat(m[4]));
    const a = parseAlpha(m[5]);
    return hex2(a) + hex2(r) + hex2(g) + hex2(b);
  }

  const named = NAMED_COLORS[text.toLowerCase()];
  if (named) return 'FF' + named;
  return null;
}

/** Strips the alpha channel. 'FFFF0000' → 'FF0000'. */
export function toRgb(input) {
  const argb = toArgb(input);
  return argb ? argb.slice(2) : null;
}

/** True when the ARGB color is dark (so light text would read on it). */
export function isDark(argb) {
  if (!argb) return false;
  const r = parseInt(argb.slice(2, 4), 16);
  const g = parseInt(argb.slice(4, 6), 16);
  const b = parseInt(argb.slice(6, 8), 16);
  // Rec. 709 luma
  return (0.2126 * r + 0.7152 * g + 0.0722 * b) < 140;
}

export const _internal = { NAMED_COLORS };
