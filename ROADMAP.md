# WebToXL Roadmap

Clean-room implementation, written from the ECMA-376 (Office Open XML) specification.
Zero runtime dependencies. No code copied from ExcelJS, SheetJS or any other library.

Status: `[x]` done, `[ ]` pending.

---

## Phase 1: Core XLSX writer ✅
The foundation every later phase builds on.
- [x] Own ZIP writer (STORE method) with CRC-32
- [x] OOXML package parts: `[Content_Types].xml`, `_rels`, `workbook.xml`, `styles.xml`, `sharedStrings.xml`, `docProps`
- [x] Workbook → Worksheet → Cell model
- [x] Multiple sheets, sheet-name validation (31 chars, no `[]:*?/\`, unique)
- [x] Values: string, number, boolean, Date, null, error for NaN/Infinity
- [x] Shared strings with de-duplication
- [x] Excel 1900 date system (incl. the 1900 leap-year bug)
- [x] XML escaping and invalid-character removal
- [x] Unicode (Gujarati, Hindi, Arabic, emoji)
- [x] A1 reference helpers (A..XFD, 1..1,048,576)
- [x] Document properties (title, subject, creator, keywords, description, company)
- [x] Output: `Uint8Array`, `Blob`, browser `download()`

## Phase 2: Data types and number formats ✅
- [x] Number format registry with style de-duplication (built-in IDs + custom formats)
- [x] Currency, percentage, accounting, fraction, scientific builders
- [x] Indian lakh/crore format
- [x] Type detection from strings (number, ₹/$/€/Rs/INR currency, %, dates, times, booleans)
- [x] Locale-aware parsing (`1,00,000` vs `100,000`, `,` vs `.` decimal, space grouping)
- [x] Keep leading zeros / phone / 16+ digit codes as text
- [x] Dates: ISO, D/M/Y, M/D/Y, "26 Dec 2026", "December 26, 2026", with time; impossible dates stay text
- [x] 1904 date system option

## Phase 3: HTML parsing and input sources ✅
- [x] Zero-dependency HTML parser (works without a DOM) + real-DOM adapter
- [x] HTML entity decoding (named + numeric)
- [x] `<table>` from selector, element or HTML string
- [x] `thead` / `tbody` / `tfoot`, section order, loose `<tr>`
- [x] `colspan` / `rowspan` → merged cells, with occupancy tracking
- [x] `<br>` → line break; whitespace normalization
- [x] Type detection per cell (headers stay text)
- [x] `data-xl-*` declarative attributes: type, value, format, skip (cell and row), sheet
- [x] All tables on a page → separate sheets (caption / data-xl-sheet names)
- [x] JSON array of objects (explicit columns + formats), 2D array
- [x] CSV / TSV parsing (quotes, embedded newlines, auto delimiter, BOM)
- [x] Merged-cell API on Worksheet + `<mergeCells>` in the writer
- [ ] Nested tables, hidden elements (deferred)
- [ ] Form controls (`input`, `select`, `textarea`, checkbox) (deferred)
- [ ] Rich text runs inside a cell (deferred to Phase 4)
- [ ] DIV / CSS-grid / list layouts (deferred)
- [ ] Data-grid adapters (AG Grid, DataTables, Tabulator) (deferred)
- [ ] Clipboard paste HTML (deferred)
- [ ] Capturing `<a href>` (stored now; emitted in Phase 5)

## Phase 4: Styling engine (CSS → Excel) ✅
- [x] Style model + de-duplication (fonts, fills, borders, xfs)
- [x] Font: name, size, color, bold, italic, underline, strike, super/subscript
- [x] Fill: solid, pattern (gradient deferred — rarely used)
- [x] Borders: per side, all 14 styles, colors, diagonal
- [x] Alignment: horizontal, vertical, wrap, shrink, rotation, indent, RTL
- [x] Column width / row height, auto-fit
- [x] Color conversion (hex, rgb/rgba, hsl, named CSS)
- [x] `getComputedStyle` mapping (when a real DOM is available)
- [x] Fluent API (`cell.bold().fill('#FFE699')`)
- [x] Named cell styles (`wb.getStyle('Good')`), banded rows
- [ ] CSS gradient fills (deferred)

## Phase 5: Formulas, links and comments ✅
- [x] Formulas with cached values
- [x] Relative / absolute / cross-sheet references
- [x] Shared formulas, array formulas
- [x] Defined names (named ranges, workbook & worksheet scope)
- [x] Hyperlinks: URL, mailto, tel, file, internal cell, defined name
- [x] Notes (legacy comments) with authors, multi-line text
- [ ] Threaded conversation comments (deferred — Excel-only feature)
- [ ] Dynamic arrays (deferred — Excel 365 feature)

## Phase 6: Sheet features and data tools ✅
- [x] Freeze / split panes, zoom, gridlines, headings, RTL sheet
- [x] Hidden sheets, tab color
- [x] Row / column grouping (outline)
- [x] Auto filter
- [x] Excel Tables (ListObject) + table styles
- [x] Data validation (list, whole, decimal, date, text length, custom)
- [ ] Sort state (deferred)
- [ ] Hidden rows / columns (deferred — currently via column(n, {hidden:true}))
- [ ] Table total row formulas (deferred)
- [ ] Cascading validation (deferred)

## Phase 7: Conditional formatting ✅
- [x] Cell value rules (greaterThan, lessThan, between, equal, etc.) with dxf styling
- [x] Text rules (containsText, notContainsText, beginsWith, endsWith)
- [x] Color scales (2-color and 3-color gradients)
- [x] Data bars (min-max visualization)
- [x] Icon sets (arrows, traffic lights, flags, stars, etc.; reverse, showValue)
- [x] Duplicate / unique value highlighting
- [x] Top N / bottom N (count or percent)
- [x] Above / below average (with equalAverage, stdDev)
- [x] Time period rules (today, yesterday, lastWeek, thisMonth, etc.)
- [x] Blanks / errors rules (containsBlanks, notContainsBlanks, containsErrors, notContainsErrors)
- [x] Formula-based (expression) rules
- [x] Priority ordering, sqref grouping
- [x] Differential formatting (dxf) in styles.xml — font, fill, border, numFmt
- [ ] *(deferred)* stopIfTrue flag, extLst data-bar extensions

## Phase 8: Images and drawings ✅
- [x] PNG / JPEG / GIF embedding (magic-byte detection or explicit type)
- [x] One-cell anchor (position + pixel dimensions → EMU)
- [x] Two-cell anchor (from/to cell pairs)
- [x] Drawing XML (`xl/drawings/drawingN.xml`) with relationships
- [x] Media storage (`xl/media/imageN.ext`) with content types
- [x] Multiple images per sheet, images across multiple sheets
- [ ] *(deferred)* SVG / WebP → PNG conversion, absolute anchors, shapes, text boxes, background image, watermark, canvas/SVG capture, QR code / barcode

## Phase 9: Charts ✅
- [x] Column, bar, line, pie, doughnut, area, scatter charts
- [x] Chart title, legend (top/bottom/left/right/none)
- [x] Category + value axes (catAx, valAx) with orientation
- [x] Series with cell-ref or string names, categories, values
- [x] Drawing graphicFrame anchoring, chart relationships, content types
- [x] Multiple charts per sheet, charts across sheets
- [x] Grouping modes (clustered, stacked, standard)
- [ ] *(deferred)* Bubble, radar, combo charts, secondary axis, trendlines, data labels, series styles, chart sheets, sparklines, Chart.js/ECharts config

## Phase 10: Protection and print setup ✅
- [x] Sheet protection with password hash (Excel XOR legacy)
- [x] Workbook protection (lockStructure, lockWindows)
- [x] Page setup: orientation, paper size, margins, scaling, fit-to-page
- [x] Print area, print titles (repeating rows/cols)
- [x] Row and column page breaks
- [x] Header/footer with field codes (&L, &C, &R, &P, &N, &D, &T)
- [ ] *(deferred)* File encryption (Agile/AES), locked cells, hidden formulas, allow-edit ranges, header/footer images

## Phase 11: Compression and performance ✅
- [x] DEFLATE compression via Node.js zlib (sync) and CompressionStream (async browser)
- [x] Automatic method selection: DEFLATE when smaller, STORE fallback
- [x] Async API: `toUint8ArrayAsync()` for browser/non-blocking compression
- [ ] *(deferred)* ZIP64 for very large files, streaming writer, Web Worker support, benchmarks

## Phase 12: Reader (Excel → HTML / JSON) ✅
- [x] ZIP reader (STORE + DEFLATE) with CRC verification
- [x] Read sheet names, cell values (string, number, boolean), formulas, merges
- [x] Shared strings and inline strings support
- [x] Export: `toJSON()`, `toObjects()` (header-keyed), `toHTML()` (table markup)
- [x] Reads files from openpyxl and real Microsoft Excel
- [ ] *(deferred)* Read styles/images/charts, lossless round-trip, encrypted files

## Phase 13: Other formats ✅
- [x] CSV export (BOM, custom delimiter, proper escaping)
- [x] TSV export
- [x] JSON records export (header-keyed objects)
- [x] Markdown table export
- [x] HTML table export (with caption, className, XSS-safe escaping)
- [ ] *(deferred)* ODS, XLTX/XLSM, SpreadsheetML 2003, legacy XLS, PDF/PNG snapshot, template fill

## Phase 14: Formula calculation engine ✅
- [x] Tokenizer (numbers, strings, booleans, errors, refs, ranges, operators, functions)
- [x] Recursive-descent AST parser (precedence, unary, parens, calls)
- [x] Evaluator with cell ref resolution and range expansion
- [x] 40+ built-in functions: math (SUM, AVERAGE, MIN, MAX, ROUND, SQRT, etc.), logical (IF, AND, OR, NOT), string (LEN, LEFT, MID, TRIM, UPPER, etc.), lookup (VLOOKUP, INDEX, MATCH, SUMIF, COUNTIF), info (ISNUMBER, ISTEXT, ISBLANK, ISERROR)
- [x] Custom function registration (FormulaEngine.registerFunction)
- [ ] *(deferred)* Dependency graph, full recalculation, circular-reference detection

## Phase 15: Spreadsheet UI (optional module) ✅
- [x] SpreadsheetView class: Workbook → HTML preview (light/dark theme)
- [x] Column headers, row numbers, sticky header/corner, formula bar
- [x] Sheet tabs with active indicator
- [x] Merge cell support (rowspan/colspan)
- [x] toJSON() for headless data extraction
- [x] XSS-safe escaping, maxRows/maxCols limits
- [ ] *(deferred)* Interactive editing, copy/paste, undo/redo, keyboard navigation

## Phase 16: Developer experience and platforms ✅
- [x] TypeScript type declarations (types/index.d.ts)
- [x] CLI (`webtoxl input.html out.xlsx`) with HTML/CSV/JSON/MD/HTML output
- [x] Package: bin, types, exports with conditional types
- [ ] *(deferred)* ESM/CJS/UMD builds, plugin system, framework wrappers, edge runtimes

## Phase 17: Quality and release ✅
- [x] Round-trip validation (write → read → verify)
- [x] openpyxl compatibility validation
- [x] Edge cases: empty workbook, special chars, 1000-row dataset, async parity
- [x] Comprehensive example (examples/phase17-complete.js)
- [x] Package quality checks (all required fields, README covers all phases)
- [x] v1.0.0 release
- [ ] *(deferred)* OOXML schema validation in CI, documentation site, migration guides, npm publish

## Phase 18: Browser reader ✅
- [x] Bundler-safe zlib resolution via `#zlib` package imports (no top-level await)
- [x] `XlsxReader.load(bytes)` — async entry point, decompresses via DecompressionStream
- [x] `Workbook.toBlobAsync()` / `downloadAsync()` — browser-compatible compressed output
- [x] Parse styles.xml: numFmt, cellXfs, built-in format IDs (date/percent/currency/text)
- [x] Cell `numFmt` (format code string) and `kind` classification on every cell
- [x] `serialToDate()` — inverse of dateToSerial, 1900 and 1904 date systems
- [x] `toObjects()` rewrite: headerRow (number | 'auto'), range, skipEmptyRows, defval
- [x] `detectHeaderRow()` — heuristic scanning top 20 rows
- [x] XML parser hardening: namespace prefixes, single-quoted attrs, numeric entities
- [x] `<rPh>` phonetic run skipping, empty `<v/>`, missing `r` attribute inference
- [x] Clear error messages for .xls (OLE2), encrypted, and ZIP64 files
- [x] Streaming single-pass parseSheet (no intermediate tag array)
- [x] Benchmark: 100k × 10 in ~1.8s
- [x] .xlsx fixture files and reader-fixtures tests (301 tests total)
- [x] TypeScript types updated, README browser example
