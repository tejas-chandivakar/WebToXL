// Formula value wrapper. Excel stores a formula and its cached result side by
// side; the cached value is what other spreadsheets see until they recalculate.

export class Formula {
  /**
   * @param {string} expression  the formula text, without the leading `=`
   * @param {*} [result]         cached value (number, string, boolean, Date, or null)
   * @param {object} [options]
   * @param {'shared' | 'array' | 'dataTable'} [options.type]
   * @param {string} [options.ref]  range the shared/array formula covers, e.g. "A1:A10"
   * @param {number} [options.si]   shared formula index
   */
  constructor(expression, result, options = {}) {
    if (typeof expression !== 'string') {
      throw new TypeError('Formula expression must be a string');
    }
    // Shared-formula follower cells carry an empty expression (they resolve via si).
    if (!expression && options.type !== 'shared') {
      throw new TypeError('Formula expression must be a non-empty string');
    }
    this.expression = expression.replace(/^=+/, '');
    this.result = result ?? null;
    this.type = options.type ?? null;
    this.ref = options.ref ?? null;
    this.si = options.si;
  }
}

/** Sugar for `new Formula(...)`. */
export function formula(expression, result, options) {
  return new Formula(expression, result, options);
}

/**
 * Builds a 1-based A1 reference. columnLetters helper lives in cellRef.js; we
 * import there instead of duplicating. (This function exists for composability
 * with Formula.result builders.)
 */
export function cached(value) {
  return value;
}
