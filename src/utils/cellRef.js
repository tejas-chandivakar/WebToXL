// A1-style reference helpers. Rows and columns are 1-based, as in Excel.

export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384; // XFD

function assertIndex(value, max, label) {
  if (!Number.isInteger(value) || value < 1 || value > max) {
    throw new RangeError(`${label} must be an integer from 1 to ${max}, got ${value}`);
  }
}

/** 1 → "A", 27 → "AA", 16384 → "XFD" */
export function columnToLetters(col) {
  assertIndex(col, MAX_COLS, 'Column');
  let letters = '';
  while (col > 0) {
    const rem = (col - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    col = Math.floor((col - 1) / 26);
  }
  return letters;
}

/** "A" → 1, "aa" → 27 */
export function lettersToColumn(letters) {
  if (!/^[A-Za-z]{1,3}$/.test(letters)) throw new RangeError(`Invalid column letters: ${letters}`);
  let col = 0;
  for (const ch of letters.toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  assertIndex(col, MAX_COLS, 'Column');
  return col;
}

/** (1, 1) → "A1" */
export function encodeCell(row, col) {
  assertIndex(row, MAX_ROWS, 'Row');
  return columnToLetters(col) + row;
}

/** "B3" or "$B$3" → { row: 3, col: 2 } */
export function decodeCell(ref) {
  const match = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(ref).trim());
  if (!match) throw new RangeError(`Invalid cell reference: ${ref}`);
  const row = Number(match[2]);
  assertIndex(row, MAX_ROWS, 'Row');
  return { row, col: lettersToColumn(match[1]) };
}
