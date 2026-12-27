// WebToXL: turn any web data into Excel.

export { Workbook, XLSX_MIME } from './core/Workbook.js';
export { XlsxReader } from './xlsx/XlsxReader.js';
export { toCsv, toTsv, toMarkdown, toJsonRecords, toHtmlTable } from './export/csv.js';
export { FormulaEngine } from './calc/FormulaEngine.js';
export { SpreadsheetView } from './ui/SpreadsheetView.js';
export { Worksheet, validateSheetName } from './core/Worksheet.js';
export { Cell, CellError } from './core/Cell.js';
export { Formula, formula } from './core/Formula.js';
export { Hyperlink, hyperlink } from './core/Hyperlink.js';
export { Comment, comment } from './core/Comment.js';
export {
  columnToLetters,
  lettersToColumn,
  encodeCell,
  decodeCell,
  MAX_ROWS,
  MAX_COLS,
} from './utils/cellRef.js';
export { dateToSerial, serialToDate } from './utils/date.js';
export { numberFormat, PRESETS as formatPresets, BUILTIN_FORMATS } from './format/numFmt.js';
export { detectType, DEFAULT_PARSE_OPTIONS } from './format/detect.js';
export { toArgb, toRgb, isDark } from './format/color.js';
export {
  normalizeFont, normalizeFill, normalizeBorder, normalizeAlignment,
  BORDER_STYLES, HORIZONTAL_ALIGN, VERTICAL_ALIGN, PATTERN_TYPES,
} from './format/style.js';

// HTML input
import { htmlToWorkbook } from './html/build.js';
export { htmlToWorkbook, tableToSheet, writeTableToSheet } from './html/build.js';
export { extractTable } from './html/table.js';
export { parseHtml, HtmlNode } from './html/parse.js';
export { parseInlineStyle, collectStylesheet, matchedDeclarations } from './html/css.js';
export { cssToExcelStyle } from './html/cssToStyle.js';

// Array / JSON / CSV input
export {
  dataToWorkbook,
  csvToWorkbook,
  parseDelimited,
  writeAoaToSheet,
  writeObjectsToSheet,
} from './sources/data.js';

export const VERSION = '1.0.0';

/** Shortcut: HTML (selector in a browser, or markup) → .xlsx bytes. */
export function htmlToXlsx(input, options = {}) {
  return htmlToWorkbook(input, options).toUint8Array();
}
