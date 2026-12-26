// XML helpers for OOXML parts.

export const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

// Characters XML 1.0 does not allow at all (control chars, lone surrogates, U+FFFE/FFFF).
const INVALID_XML_CHARS = /[^\t\n\r\x20-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu;

export function stripInvalidXmlChars(text) {
  return String(text).replace(INVALID_XML_CHARS, '');
}

export function escapeXml(text) {
  return stripInvalidXmlChars(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/** Excel trims leading/trailing whitespace unless xml:space="preserve" is set. */
export function needsSpacePreserve(text) {
  return /^\s|\s$|\n|\t/.test(text);
}

/** <t> element for text content */
export function textElement(text) {
  const preserve = needsSpacePreserve(text) ? ' xml:space="preserve"' : '';
  return `<t${preserve}>${escapeXml(text)}</t>`;
}
