// Hyperlink on a cell. Three kinds:
//   - external:  http(s), ftp, mailto, tel, file   → stored in sheet's rels
//   - internal:  "Sheet2!B5"                         → stored inline (location=)
//   - defined name: "MyRange"                        → stored inline (location=)
//
// The classifier auto-detects which, so you only pass a target string.

const URL_SCHEME = /^(?:[a-z][a-z0-9+\-.]*:)/i;

export class Hyperlink {
  /**
   * @param {string} target   URL, "Sheet!A1" or a defined-name
   * @param {object} [options]
   * @param {string} [options.display]  text shown for the link (cell value overrides)
   * @param {string} [options.tooltip]  hover text
   */
  constructor(target, options = {}) {
    if (typeof target !== 'string' || !target) {
      throw new TypeError('Hyperlink target must be a non-empty string');
    }
    this.target = target.trim();
    this.display = options.display ?? null;
    this.tooltip = options.tooltip ?? null;
    this.kind = classify(this.target);
  }

  get isExternal() { return this.kind === 'external'; }
  get isInternal() { return this.kind === 'internal'; }
}

function classify(target) {
  // Full URL (http:, https:, ftp:, mailto:, tel:, file:, etc.)
  if (URL_SCHEME.test(target)) return 'external';
  // "Sheet1!A1" or "'My Sheet'!A1:B2" or bare "A1" — treat as internal.
  if (/!|^\$?[A-Za-z]{1,3}\$?\d+/.test(target)) return 'internal';
  // Bare www.something → external http
  if (/^www\./i.test(target)) return 'external';
  // Starts with a name character — defined name (internal location).
  return 'internal';
}

/** Returns the URL form (adds http:// for bare `www.…`). */
export function externalUrl(target) {
  if (/^www\./i.test(target)) return `http://${target}`;
  return target;
}

export function hyperlink(target, options) {
  return new Hyperlink(target, options);
}
