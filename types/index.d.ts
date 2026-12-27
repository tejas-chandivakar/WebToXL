export declare const VERSION: string;
export declare const XLSX_MIME: string;

export declare class Workbook {
  constructor();
  addSheet(name: string): Worksheet;
  get sheets(): Worksheet[];
  protect(options?: WorkbookProtectionOptions): void;
  toUint8Array(): Uint8Array;
  toUint8ArrayAsync(): Promise<Uint8Array>;
  toBlobAsync(): Promise<Blob>;
  downloadAsync(fileName?: string): Promise<void>;
}

export interface WorkbookProtectionOptions {
  lockStructure?: boolean;
  lockWindows?: boolean;
  password?: string;
}

export declare class Worksheet {
  get name(): string;
  cell(ref: string): Cell;
  addRow(values: any[]): void;
  merge(range: string): void;
  setColumnWidth(col: number | string, width: number): void;
  setRowHeight(row: number, height: number): void;
  addImage(options: ImageOptions): void;
  addChart(options: ChartOptions): void;
  protect(options?: SheetProtectionOptions): void;
  pageSetup(options?: PageSetupOptions): void;
  headerFooter(options?: HeaderFooterOptions): void;
  printArea(range: string): void;
  printTitles(options?: PrintTitlesOptions): void;
  addRowPageBreak(row: number): void;
  addColPageBreak(col: number | string): void;
  freeze(options: FreezeOptions): void;
  split(options: SplitOptions): void;
  addTable(options: TableOptions): void;
  addValidation(options: ValidationOptions): void;
  conditionalFormat(range: string, rules: ConditionalRule[]): void;
  groupRows(start: number, end: number, options?: GroupOptions): void;
  groupCols(start: string, end: string, options?: GroupOptions): void;
}

export declare class Cell {
  get value(): any;
  set value(v: any);
  get row(): number;
  get col(): number;
  style(styles: CellStyle): Cell;
  setFormula(expression: string, result?: any): Cell;
  get formula(): Formula | null;
}

export declare class CellError {
  constructor(type: string);
  get type(): string;
}

export declare class Formula {
  constructor(expression: string, result?: any);
  get expression(): string;
  get result(): any;
}

export declare function formula(expression: string, result?: any): Formula;

export declare class Hyperlink {
  constructor(url: string, text?: string, tooltip?: string);
}

export declare function hyperlink(url: string, text?: string, tooltip?: string): Hyperlink;

export declare class Comment {
  constructor(text: string, author?: string);
}

export declare function comment(text: string, author?: string): Comment;

export interface CellStyle {
  font?: FontStyle;
  fill?: FillStyle;
  border?: BorderStyle;
  alignment?: AlignmentStyle;
  numFmt?: string;
}

export interface FontStyle {
  name?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  color?: string;
}

export interface FillStyle {
  type?: string;
  fgColor?: string;
  bgColor?: string;
}

export interface BorderStyle {
  top?: BorderSide;
  bottom?: BorderSide;
  left?: BorderSide;
  right?: BorderSide;
}

export interface BorderSide {
  style?: string;
  color?: string;
}

export interface AlignmentStyle {
  horizontal?: string;
  vertical?: string;
  wrapText?: boolean;
  textRotation?: number;
  indent?: number;
}

export interface ImageOptions {
  data: Uint8Array;
  type: 'png' | 'jpeg' | 'gif';
  from: { col: number; row: number };
  to?: { col: number; row: number };
  width?: number;
  height?: number;
}

export interface ChartOptions {
  type: 'bar' | 'column' | 'line' | 'pie' | 'doughnut' | 'area' | 'scatter';
  series: ChartSeries[];
  title?: string;
  from?: { col: number; row: number };
  to?: { col: number; row: number };
}

export interface ChartSeries {
  name?: string;
  categories?: string;
  values: string;
}

export interface SheetProtectionOptions {
  password?: string;
  sheet?: boolean;
  objects?: boolean;
  scenarios?: boolean;
  formatCells?: boolean;
  formatColumns?: boolean;
  formatRows?: boolean;
  insertColumns?: boolean;
  insertRows?: boolean;
  insertHyperlinks?: boolean;
  deleteColumns?: boolean;
  deleteRows?: boolean;
  selectLockedCells?: boolean;
  sort?: boolean;
  autoFilter?: boolean;
  pivotTables?: boolean;
  selectUnlockedCells?: boolean;
}

export interface PageSetupOptions {
  orientation?: 'portrait' | 'landscape';
  paperSize?: number;
  scale?: number;
  fitToWidth?: number;
  fitToHeight?: number;
  margins?: {
    top?: number; bottom?: number;
    left?: number; right?: number;
    header?: number; footer?: number;
  };
}

export interface HeaderFooterOptions {
  oddHeader?: string;
  oddFooter?: string;
  evenHeader?: string;
  evenFooter?: string;
  firstHeader?: string;
  firstFooter?: string;
  differentFirst?: boolean;
  differentOddEven?: boolean;
}

export interface PrintTitlesOptions {
  rows?: string;
  cols?: string;
}

export interface FreezeOptions {
  row?: number;
  col?: number;
}

export interface SplitOptions {
  xSplit?: number;
  ySplit?: number;
}

export interface TableOptions {
  ref: string;
  name: string;
  columns: Array<{ name: string; filterButton?: boolean }>;
  style?: string;
  totalsRow?: boolean;
}

export interface ValidationOptions {
  ref: string;
  type: 'list' | 'whole' | 'decimal' | 'textLength' | 'date' | 'time' | 'custom';
  operator?: string;
  formula1?: string;
  formula2?: string;
  showInputMessage?: boolean;
  inputTitle?: string;
  inputMessage?: string;
  showErrorMessage?: boolean;
  errorTitle?: string;
  errorMessage?: string;
  errorStyle?: 'stop' | 'warning' | 'information';
}

export interface ConditionalRule {
  type: 'cellIs' | 'colorScale' | 'dataBar' | 'iconSet' | 'containsText' | 'top10';
  operator?: string;
  formula?: string | string[];
  priority?: number;
  style?: CellStyle;
  colors?: string[];
  thresholds?: Array<{ type: string; value?: number }>;
  iconStyle?: string;
}

export interface GroupOptions {
  collapsed?: boolean;
}

// --- Reader ---
export type CellKind = 'number' | 'date' | 'percent' | 'currency' | 'text' | 'boolean' | 'error';

export interface ReadSheetOptions {
  dates?: boolean;
}

export interface ToObjectsOptions {
  headerRow?: number | 'auto';
  range?: string;
  skipEmptyRows?: boolean;
  defval?: any;
  dates?: boolean;
}

export declare class XlsxReader {
  static from(bytes: Uint8Array): XlsxReader;
  static load(bytes: Uint8Array): Promise<XlsxReader>;
  get sheetNames(): string[];
  readSheet(nameOrIndex?: string | number, options?: ReadSheetOptions): SheetData;
  detectHeaderRow(nameOrIndex?: string | number): number;
  toObjects(nameOrIndex?: string | number, options?: ToObjectsOptions): Record<string, any>[];
  toJSON(): Record<string, any>[];
  toHTML(): string;
}

export interface ReadCell {
  ref: string;
  value: any;
  formula: string | null;
  type: string | null;
  style: number | null;
  numFmt?: string;
  kind?: CellKind;
}

export interface SheetData {
  rows: Array<{ row: number; cells: ReadCell[] }>;
  merges: string[];
  maxRow: number;
  maxCol: number;
}

export declare function serialToDate(serial: number, options?: { date1904?: boolean }): Date;

// --- Export formats ---
export declare function toCsv(sheet: Worksheet, options?: CsvOptions): string;
export declare function toTsv(sheet: Worksheet, options?: CsvOptions): string;
export declare function toMarkdown(sheet: Worksheet): string;
export declare function toJsonRecords(sheet: Worksheet): Record<string, any>[];
export declare function toHtmlTable(sheet: Worksheet, options?: HtmlTableOptions): string;

export interface CsvOptions {
  delimiter?: string;
  bom?: boolean;
  lineEnding?: string;
}

export interface HtmlTableOptions {
  className?: string;
  caption?: string;
}

// --- Formula engine ---
export declare class FormulaEngine {
  constructor(getCellValue: (row: number, col: number) => any);
  calculate(expression: string): any;
  static registerFunction(name: string, fn: (args: any[]) => any): void;
  static get functions(): string[];
}

// --- Spreadsheet UI ---
export declare class SpreadsheetView {
  constructor(workbook: Workbook);
  get sheetNames(): string[];
  get activeSheet(): number;
  set activeSheet(idx: number);
  toHTML(options?: SpreadsheetViewOptions): string;
  toJSON(): { rows: Record<string, any>[]; sheetName: string; merges: string[] };
}

export interface SpreadsheetViewOptions {
  maxRows?: number;
  maxCols?: number;
  theme?: 'light' | 'dark';
}

// --- Utilities ---
export declare function columnToLetters(col: number): string;
export declare function lettersToColumn(letters: string): number;
export declare function encodeCell(row: number, col: number): string;
export declare function decodeCell(ref: string): { row: number; col: number };
export declare const MAX_ROWS: number;
export declare const MAX_COLS: number;
export declare function dateToSerial(date: Date): number;
export declare function numberFormat(pattern: string): any;
export declare const formatPresets: Record<string, string>;
export declare const BUILTIN_FORMATS: Record<number, string>;
export declare function detectType(value: any, options?: any): any;
export declare const DEFAULT_PARSE_OPTIONS: any;
export declare function toArgb(color: string): string;
export declare function toRgb(argb: string): string;
export declare function isDark(color: string): boolean;
export declare function normalizeFont(font: any): any;
export declare function normalizeFill(fill: any): any;
export declare function normalizeBorder(border: any): any;
export declare function normalizeAlignment(alignment: any): any;
export declare const BORDER_STYLES: string[];
export declare const HORIZONTAL_ALIGN: string[];
export declare const VERTICAL_ALIGN: string[];
export declare const PATTERN_TYPES: string[];
export declare function htmlToWorkbook(input: string | HTMLElement, options?: any): Workbook;
export declare function tableToSheet(input: string | HTMLElement, sheet?: Worksheet, options?: any): Worksheet;
export declare function writeTableToSheet(input: string | HTMLElement, sheet: Worksheet, options?: any): void;
export declare function extractTable(input: string | HTMLElement): any;
export declare function parseHtml(html: string): HtmlNode;
export declare class HtmlNode {}
export declare function parseInlineStyle(style: string): Record<string, string>;
export declare function collectStylesheet(html: string): any;
export declare function matchedDeclarations(node: any, stylesheet: any): any;
export declare function cssToExcelStyle(declarations: Record<string, string>): CellStyle;
export declare function dataToWorkbook(data: any[][], options?: any): Workbook;
export declare function csvToWorkbook(csv: string, options?: any): Workbook;
export declare function parseDelimited(text: string, options?: any): string[][];
export declare function writeAoaToSheet(sheet: Worksheet, data: any[][]): void;
export declare function writeObjectsToSheet(sheet: Worksheet, objects: Record<string, any>[]): void;
export declare function htmlToXlsx(input: string | HTMLElement, options?: any): Uint8Array;
export declare function validateSheetName(name: string): void;
