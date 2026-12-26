// WebToXL: turn any web data into Excel.

export { Workbook, XLSX_MIME } from './core/Workbook.js';
export { Worksheet, validateSheetName } from './core/Worksheet.js';
export { Cell, CellError } from './core/Cell.js';
export {
  columnToLetters,
  lettersToColumn,
  encodeCell,
  decodeCell,
  MAX_ROWS,
  MAX_COLS,
} from './utils/cellRef.js';
export { dateToSerial } from './utils/date.js';
export { numberFormat, PRESETS as formatPresets, BUILTIN_FORMATS } from './format/numFmt.js';
export { detectType, DEFAULT_PARSE_OPTIONS } from './format/detect.js';

export const VERSION = '0.2.0';
