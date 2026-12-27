// Spreadsheet model: xlsx/csv <-> JSON model sent to the webview.
//
// The extension host keeps the ExcelJS workbook (or parsed CSV) in memory and
// the webview only ever sees a WorkbookMeta (sheet structure + style table)
// plus windows of rows that it requests while scrolling. This keeps memory and
// postMessage payloads bounded for very large sheets.
//
// Conventions used by every type below:
//   - row / column indexes are 0-based (Excel row 1 = r 0, column A = c 0)
//   - sizes are CSS pixels at 100% zoom
//   - colors are '#RRGGBB' (alpha dropped); theme/indexed colors are resolved here

// ===== MODEL TYPES (shared with media/viewer.js — keep in sync) =====

/** Inclusive cell range. */
export interface Range {
  r0: number;
  c0: number;
  r1: number;
  c1: number;
}

export interface FontStyle {
  name?: string;
  /** Points. */
  size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: 'single' | 'double' | 'singleAccounting' | 'doubleAccounting';
  strike?: boolean;
  color?: string;
  vertAlign?: 'superscript' | 'subscript';
}

export type BorderLineStyle =
  | 'thin' | 'medium' | 'thick' | 'dotted' | 'dashed' | 'double' | 'hair'
  | 'mediumDashed' | 'dashDot' | 'mediumDashDot' | 'dashDotDot' | 'mediumDashDotDot' | 'slantDashDot';

export interface BorderEdge {
  style: BorderLineStyle;
  color?: string;
}

export interface CellStyle {
  font?: FontStyle;
  /** Background color (solid fill, or the foreground color of a pattern fill). */
  fill?: string;
  /** Non-solid pattern fills: pattern name + colors, rendered approximately. */
  pattern?: { type: string; fg?: string; bg?: string };
  /** Gradient fills: rendered as a CSS linear-gradient. */
  gradient?: { angle: number; stops: { position: number; color: string }[] };
  border?: {
    top?: BorderEdge;
    right?: BorderEdge;
    bottom?: BorderEdge;
    left?: BorderEdge;
    /** Diagonal lines (rendered with an SVG background when present). */
    diagonal?: BorderEdge & { up?: boolean; down?: boolean };
  };
  align?: {
    h?: 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed';
    v?: 'top' | 'middle' | 'bottom' | 'distributed' | 'justify';
    wrap?: boolean;
    shrink?: boolean;
    /** Indent level (1 level = 3 characters, ~9px... rendered as level * 9px). */
    indent?: number;
    /** Degrees, -90..90, or 'vertical' (stacked text, Excel's 255). */
    rotation?: number | 'vertical';
  };
  /** Excel number format code, e.g. '0.00%' ('General' when absent). */
  numFmt?: string;
}

/** One run of a rich-text cell. */
export interface RichRun {
  text: string;
  font?: FontStyle;
}

export type CellType =
  | 'n' // number
  | 's' // string
  | 'b' // boolean
  | 'd' // date (v is the Excel serial number)
  | 'e' // error, v is the error text e.g. '#DIV/0!'
  | 'z'; // empty cell that only carries a style

export interface CellData {
  /** Column index. */
  c: number;
  t: CellType;
  /** Raw value. Dates are Excel serial numbers (respecting the 1904 flag). */
  v?: string | number | boolean | null;
  /** Display text after applying the number format (what the grid shows). */
  w?: string;
  /** Formula text WITHOUT the leading '=' (shared formulas expanded). */
  f?: string;
  /**
   * `f` is a legacy array formula (entered with Ctrl+Shift+Enter): the formula bar shows it as {=f}. Every cell of a
   * multi-cell array range carries the range's formula with this flag. Dynamic-array formulas (Excel 365, spilling)
   * are shown without braces and do not set it.
   */
  array?: boolean;
  /** Index into WorkbookMeta.styles. Omitted = 0 (default style). */
  s?: number;
  /** Rich text runs (w/v still hold the plain text). */
  rt?: RichRun[];
  /** The number format repeats a character to fill the cell (accounting formats): how to lay `w` out. */
  fill?: FillLayout;
  /** Hyperlink target (external URL, or '#Sheet2!A1' for internal links). */
  link?: string;
  /** Plain text of the cell comment / note. */
  note?: string;
  /**
   * @deprecated No longer sent: per-cell copies made every reply huge (a whole-column
   * validation repeated its list in every cell). Lists are in SheetMeta.validations.
   */
  list?: string[];
  /** (v0.2.0, P5) Recalc state of a formula cell; absent = value is current (computed or cached and not dirty). */
  calc?: 'stale' | 'unsupported' | 'circular';
  /** (v0.2.0, P5) Conditional-format paint computed by the host for this cell (absent = no rule applies). */
  cf?: CfPaint;
}

/**
 * Layout of a value whose number format repeats a character to fill the cell (`*x`: the accounting format
 * `_("$"* #,##0.00_)`, the text format `@*-`). Like Excel, the grid shows `w.slice(0, at)` at the left edge and
 * `w.slice(at)` at the right edge, with `char` repeated in between; `w` itself holds no fill characters (copy, stats).
 */
export interface FillLayout {
  /** Position in `w` where the fill goes. */
  at: number;
  /** The character repeated; absent = a space (the usual accounting fill). */
  char?: string;
  /** '_x' paddings: [position in `w` (a space there), x] - the blank is as wide as x, e.g. ')' in `_)`. */
  pads?: [number, string][];
}

export interface RowData {
  r: number;
  /** Only non-empty (value or non-default style) cells, ascending by c. */
  cells: CellData[];
}

export interface ColInfo {
  /** Width in px. */
  w?: number;
  hidden?: boolean;
  /** Column default style index. */
  s?: number;
}

export interface RowInfo {
  /** Height in px. */
  h?: number;
  hidden?: boolean;
  /** Row default style index. */
  s?: number;
}

export interface CfValueObject {
  type: 'min' | 'max' | 'num' | 'percent' | 'percentile' | 'formula' | 'autoMin' | 'autoMax';
  value?: number | string;
}

/** Conditional-format rule, normalized from ExcelJS. Evaluated in the webview (phase 3). */
export interface CfRule {
  ranges: Range[];
  priority: number;
  type:
    | 'cellIs' | 'containsText' | 'notContainsText' | 'beginsWith' | 'endsWith'
    | 'top10' | 'aboveAverage' | 'duplicateValues' | 'uniqueValues'
    | 'colorScale' | 'dataBar' | 'iconSet' | 'expression' | 'containsBlanks' | 'notContainsBlanks'
    | 'containsErrors' | 'notContainsErrors' | 'timePeriod' | string;
  operator?: string;
  formulae?: string[];
  text?: string;
  rank?: number;
  percent?: boolean;
  bottom?: boolean;
  aboveAverage?: boolean;
  stopIfTrue?: boolean;
  /** Differential style applied when the rule matches (colors resolved). */
  style?: CellStyle;
  colorScale?: { cfvo: CfValueObject[]; colors: string[] };
  dataBar?: { cfvo: CfValueObject[]; color: string; gradient?: boolean; showValue?: boolean };
  iconSet?: { name: string; cfvo: CfValueObject[]; reverse?: boolean; showValue?: boolean };
}

export interface ImageAnchor {
  /** Top-left anchor cell plus offset in px inside that cell. */
  from: { r: number; c: number; dx: number; dy: number };
  /** Bottom-right anchor (two-cell anchor), if known. */
  to?: { r: number; c: number; dx: number; dy: number };
  /** Size in px (one-cell anchor), if known. */
  ext?: { w: number; h: number };
  /** data: URI of the image. */
  src: string;
}

/** A list (dropdown) data validation: the cells it covers and its items. */
export interface ListValidation {
  /** Cells with the validation (a whole column / row runs to r1 1048575 / c1 16383). */
  ranges: Range[];
  /** Display texts of the items (a literal "a,b,c" list or the cells of the source range, capped). */
  values: string[];
}

export interface SheetMeta {
  /** Position in WorkbookMeta.sheets; the identifier used in messages. */
  index: number;
  name: string;
  state: 'visible' | 'hidden' | 'veryHidden';
  tabColor?: string;
  /** Number of rows / columns in the used range (at least 1). */
  rowCount: number;
  colCount: number;
  defaultColWidth: number;
  defaultRowHeight: number;
  /** Sparse per-column / per-row info keyed by index. */
  cols: Record<number, ColInfo>;
  rows: Record<number, RowInfo>;
  merges: Range[];
  /** Frozen rows at the top / columns at the left (0 = none). */
  frozen: { rows: number; cols: number };
  showGridLines: boolean;
  /** Percent, 100 = normal. */
  zoom: number;
  rightToLeft?: boolean;
  conditionalFormats: CfRule[];
  images: ImageAnchor[];
  autoFilter?: Range;
  /** List data validations, one entry per distinct list (absent when the sheet has none). */
  validations?: ListValidation[];
  /** (v0.2.0, P2) Stable id; survives rename, reorder, undo. Optional only for type compatibility; the host always sets it. */
  id?: SheetId;
}

export interface WorkbookMeta {
  sheets: SheetMeta[];
  /** Deduplicated style table; styles[0] is the workbook default style. */
  styles: CellStyle[];
  /**
   * Index of the sheet that was active when the file was saved. It can be a hidden sheet (Excel opens the file on it,
   * unhiding it; the webview shows it revealed), never a very hidden one (then the first visible sheet, or the first
   * sheet when none is visible).
   */
  activeSheet: number;
  /** Workbook default font (Normal style), used for the grid base font. */
  defaultFont: { name: string; size: number };
  date1904: boolean;
}

/** Aggregates for the status bar. */
export interface SelectionStats {
  /** Non-empty cells. */
  count: number;
  /** Numeric cells. */
  numCount: number;
  sum: number;
  avg?: number;
  min?: number;
  max?: number;
  /**
   * Cells holding an error value (#DIV/0!, #N/A ...); they are counted in `count` too. Like Excel, the status bar then
   * shows only Count. Absent when there is none (always for CSV, whose fields are text).
   */
  errors?: number;
  /**
   * Sum / Average / Min / Max as Excel's status bar shows them: in the number format of the first numeric cell in the
   * order of `ranges` (range by range, each row by row; Excel 16 does the same: B9 0.0% then B10 #,##0.00 shows both
   * as percentages, 'B10,B9' as numbers), e.g. a date, a percentage or a currency. Absent when that cell has the
   * General format (the viewer formats plain numbers itself) and for CSV.
   */
  text?: { sum: string; avg?: string; min?: string; max?: string };
  /**
   * True when the selection holds more cells than getStats reads (its work cap): the values above cover only the
   * first `scanned` cells, row by row, and are lower bounds / partial aggregates. Absent when complete.
   */
  partial?: boolean;
  /** True when the host did not count (a big sheet: too many rows to load for this request). count / sum are then NOT figures (0.2.1). */
  unknown?: boolean;
  /** With `partial`: how many cells (present in the sheet) were read before stopping. */
  scanned?: number;
}

/** Result of parseCsv(). */
export interface CsvModel {
  delimiter: string;
  /** '\r\n' | '\n' | '\r' — the dominant line ending of the source. */
  newline: string;
  hasBom: boolean;
  /** Rows of raw field text (unquoted). */
  rows: string[][];
  /** True when the file ends with a line break. */
  trailingNewline: boolean;
  /**
   * (v0.2.0, additive) Space-separated text (delimiter ' '): a run of spaces is one separator and leading /
   * trailing spaces are not fields. Absent for every other delimiter. serializeCsv writes edited records with
   * single spaces (empty fields as "").
   */
  collapseSpaces?: boolean;
  /**
   * (v0.1.1, additive) Excel's delimiter directive when the text starts with one (after the BOM): the line as
   * written, e.g. 'sep=;\r\n'. It sets `delimiter` (unless parseCsv was given one) and is not a row; serializeCsv
   * writes it back. Absent = no directive.
   */
  sepLine?: string;
}

/** (v0.2.0) Stable sheet id: xlsx = 's' + the <sheet sheetId="n"> attribute of workbook.xml (= ExcelJS ws.id); csv = 'csv'. */
export type SheetId = string;

/** (v0.2.0, P5) Result of the conditional formats of one cell. `s` replaces CellData.s for painting (cell style + dxf merged). */
export interface CfPaint {
  s?: number;
  /** Colour-scale fill, '#rrggbb'. */
  fill?: string;
  bar?: { pct: number; color: string; negative?: boolean; gradient: boolean; showValue: boolean };
  icon?: { set: string; index: number; showValue: boolean };
}

// ----- edit intents -----
// (v0.2.0) What the webview asks the host to change. Declared once here (protocol frozen after track F, D-062) and
// shared with media/viewer.js as JSDoc typedefs. Shapes and limits are validated in parseWebviewMessage
// (src/viewerProvider.ts); the meaning is checked again by the phase's planner (planEdit / planCsvEdit / md checks).

/** What the webview asks for. Validated in parseWebviewMessage (shape + limits) and again by planEdit (meaning). */
export type EditIntent =
  // ---- values (xlsx P2, csv P3) ----
  | { kind: 'setCells'; sheetId: SheetId; cells: [r: number, c: number, text: string][] } // typing, paste, fill, replace one
  | { kind: 'clear'; sheetId: SheetId; ranges: Range[]; what: 'contents' | 'formats' | 'all' } // csv: 'contents' only
  // ---- structure (csv P3, xlsx P4) ----
  | { kind: 'insertRows' | 'deleteRows' | 'insertCols' | 'deleteCols'; sheetId: SheetId; at: number; count: number }
  | { kind: 'sort'; sheetId: SheetId; range: Range; key: number; desc: boolean; header: boolean } // key = absolute column
  | { kind: 'replaceAll'; query: FindQuery; replace: string } // scope inside the query
  // ---- xlsx only (P4) ----
  /** `outline`: the border sides of `delta` go on the outer edge of each range only (Excel's Outside Borders). */
  | { kind: 'style'; sheetId: SheetId; ranges: Range[]; delta: StyleDelta; outline?: boolean }
  | { kind: 'merge' | 'unmerge'; sheetId: SheetId; range: Range }
  | { kind: 'resize'; sheetId: SheetId; axis: 'row' | 'col'; index: number[]; size: number | null } // px; null = default/auto height
  | { kind: 'sheetAdd'; index: number; name?: string }
  | { kind: 'sheetRename'; sheetId: SheetId; name: string }
  | { kind: 'sheetDelete' | 'sheetDuplicate'; sheetId: SheetId }
  | { kind: 'sheetMove'; sheetId: SheetId; index: number }
  | { kind: 'sheetHide'; sheetId: SheetId; hidden: boolean }
  | { kind: 'tabColor'; sheetId: SheetId; argb: string | null }
  // ---- markdown (P6) ----
  /** `raw`: typed as Markdown text (Text edit), not made by the Edit mode editor. */
  /** `blocks` (after a move): the places of the blocks around it in the new text; the host checks that Markdown sees the same blocks. */
  | { kind: 'mdText'; edits: MdTextEdit[]; raw?: true; blocks?: [number, number][] };

export type EditKind = EditIntent['kind'];

export interface FindQuery {
  /** csv: always 'csv'. */
  scope: SheetId | 'workbook';
  /** At most 1,000 characters. */
  text: string;
  matchCase: boolean;
  regex: boolean;
  wholeCell: boolean;
  /** csv: 'values'. */
  lookIn: 'values' | 'formulas';
}

/** Applied in order on the cell's ORIGINAL xf (never on an ExcelJS style object). null = remove that property. */
export interface StyleDelta {
  bold?: boolean;
  italic?: boolean;
  underline?: 'single' | 'double' | null;
  strike?: boolean;
  /** 'FFRRGGBB'. */
  fontColor?: string | null;
  /** 'FFRRGGBB'. */
  fill?: string | null;
  border?: { top?: BorderSide; bottom?: BorderSide; left?: BorderSide; right?: BorderSide };
  hAlign?: 'left' | 'center' | 'right' | 'justify' | null;
  vAlign?: 'top' | 'center' | 'bottom' | null;
  wrap?: boolean;
  /** OOXML number format code, already escaped. */
  numFmt?: string;
  /** Set by typing a leading apostrophe. */
  quotePrefix?: boolean;
}

export type BorderSide = { style: 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double' | 'hair'; color?: string } | null;

// ===== IMPLEMENTATION =====
//
// Public API (phase-1 contract): loadWorkbook, GridSource, WorkbookModel /
// workbookToModel, CsvGridModel, parseCsv / serializeCsv, ThemePalette /
// parseThemeXml / resolveColor, detectLossyFeatures; v0.2.0 adds
// detectSsvDelimiter. Pure Node code - this module must never import `vscode`
// (it is unit-tested in plain Node).
//
// Sections:
//   LIBRARIES          third-party imports, local typing for untyped ssf
//   EDIT TYPES         (v0.2.0) file-side edit types: FileValue, CellPatch, PackageOp, BlockReason (host only)
//   EXCELJS INTERNALS  the (undocumented) slice of ExcelJS' object model we read
//   CONSTANTS          units, limits and builtin tables
//   COLORS             theme palette, tint maths, indexed palette, resolveColor
//   ADDRESSES          A1 helpers, range parsing, shared-formula translation; (v0.2.0) fx formula tokenizer adapter
//   NUMBER FORMATS     ssf wrapper with fast paths and caches
//   STYLES             ExcelJS style -> CellStyle conversion + dedupe table
//   LOADING            loadWorkbook (raw styles.xml side channel, internal links)
//   GRID SOURCE        interface implemented by both grid models
//   WORKBOOK MODEL     WorkbookModel / workbookToModel (meta, rows, stats)
//   SELECTION STATS    range-union walker + accumulator (xlsx and csv)
//   CSV                parseCsv / serializeCsv / detectSsvDelimiter / CsvGridModel
//   LOSSY FEATURES     detectLossyFeatures

// ===== LIBRARIES =====

import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import Papa from 'papaparse';
// Excel formula tokenizer, xlsx flavour (file syntax: [n] external workbook indexes, _xlfn. prefixes). See ADDRESSES
// `fx adapter`.
import { parseA1Ref as fxParseA1Ref, tokenize as fxTokenizeRaw, tokenTypes as FX_TOKEN } from '@borgar/fx/xlsx';
import type { MdTextEdit } from './markdown';

/** The part of ssf (SheetJS number formatter, untyped CommonJS) used here. */
interface SsfLib {
  format(fmt: string, value: unknown, opts?: { date1904?: boolean }): string;
  is_date(fmt: string): boolean;
}
const SSF = require('ssf') as SsfLib;

/** ExcelJS' <dataValidations> parser (an internal module; see patchValidationParser). */
interface XDataValidationsXformClass {
  prototype: { parseClose(this: { model?: object; _address?: unknown; _dataValidation?: XDataValidation }, name: string): boolean };
}
const DataValidationsXform = require('exceljs/lib/xlsx/xform/sheet/data-validations-xform') as XDataValidationsXformClass | undefined;

/** ExcelJS' Worksheet class (an internal module; see patchSheetNameCheck). */
interface XWorksheetClass {
  prototype: object;
}
const WorksheetClass = require('exceljs/lib/doc/worksheet') as XWorksheetClass | undefined;

/** ExcelJS' parser of one <comment> and its <t> parser (internal modules; see patchCommentParser). */
interface XParser {
  parser?: XParser;
  model?: unknown;
  parseOpen(node: { name: string }): boolean;
  parseText(text: string): void;
  parseClose(name: string): boolean;
}
interface XCommentParser extends XParser {
  model?: { note?: { texts?: XRichRun[] } };
  /** Set while inside <rPh> (phonetic text, not shown). */
  fvPhonetic?: boolean;
  /** The <t> parser of a note written without runs. */
  fvPlainText?: XParser;
}
/** ExcelJS' parser of <sheetFormatPr> (an internal module; see patchDisplayFixes). */
interface XSheetFormatParser {
  model?: { defaultColWidth?: number };
  parseOpen(node: { name: string; attributes?: Record<string, string | undefined> }): boolean;
}
const SheetFormatXform = require('exceljs/lib/xlsx/xform/sheet/sheet-format-properties-xform') as { prototype: XSheetFormatParser } | undefined;
const CommentXform = require('exceljs/lib/xlsx/xform/comment/comment-xform') as { prototype: XCommentParser } | undefined;
const TextXform = require('exceljs/lib/xlsx/xform/strings/text-xform') as (new () => XParser) | undefined;

/** ExcelJS' parser of one <c> cell (an internal module; see patchCellParser). */
interface XCellParser {
  parser?: unknown;
  model?: XCellLoadModel;
  /** The <c t="..."> attribute of the cell being parsed ('s', 'str', 'inlineStr', ...). */
  t?: string;
  parseOpen(node: { name: string; attributes?: Record<string, string | undefined> }): boolean;
  parseClose(name: string): boolean;
}
const CellXform = require('exceljs/lib/xlsx/xform/sheet/cell-xform') as { prototype: XCellParser } | undefined;

// ===== EDIT TYPES =====
// (v0.2.0) What an edit writes into the file. Host only (never sent to the webview). The save path (XLSX SAVE, P1)
// patches the loaded package with these operations; every phase that changes a workbook produces them.

/** A cell value as the file stores it. */
export type FileValue = { t: 'n'; v: number } | { t: 's'; v: string } | { t: 'b'; v: boolean } | { t: 'e'; v: string };

export interface CellPatch {
  /** null = clear contents (keep s). */
  value?: FileValue | null;
  /** FILE syntax (_xlfn. prefixes, English names, ','), without '='. */
  formula?: string;
  /** <v> of a formula cell; null = write no <v> (unsupported function, D-021). */
  cached?: FileValue | null;
  /** Derived xf appended to styles.xml (existing xfs never change). */
  style?: StyleDelta[];
  /**
   * (v0.2.2, P4 S2a; additive) The xf `style` starts from instead of the cell's own: 'default' = cellXfs 0 (Clear Formats:
   * the cell no longer takes its row / column format either); [r, c] = the xf the cell (r, c) of the same sheet has after
   * the patches of this operation before this one (merge: Excel gives every cell of the area the upper-left cell's format;
   * that cell comes first in the operation).
   */
  styleFrom?: 'default' | [r: number, c: number];
  /**
   * (v0.2.2 merge; additive) The whole border of the cell, after `style` / `styleFrom`: each line listed is a copy of the line
   * `from` that cell (r, c) of the same sheet had before this operation; a line that is not listed is removed.
   */
  edges?: CellEdges;
}

export type BorderLine = 'left' | 'right' | 'top' | 'bottom' | 'diagonal';
export type CellEdges = { [line in BorderLine]?: [r: number, c: number, from: BorderLine] };

/** `sheet` = the numeric <sheet sheetId> attribute (SheetId = 's' + sheet). Positions are those at edit time. */
export type PackageOp =
  | { kind: 'cells'; sheet: number; cells: [r: number, c: number, patch: CellPatch][] }
  | { kind: 'merge' | 'unmerge'; sheet: number; range: Range }
  | { kind: 'insertRows' | 'deleteRows' | 'insertCols' | 'deleteCols'; sheet: number; at: number; count: number }
  | { kind: 'sort'; sheet: number; range: Range; byRow: Int32Array } // new row range.r0+i <- old row range.r0+byRow[i]
  | { kind: 'rowProps'; sheet: number; rows: number[]; height?: number | null; style?: StyleDelta[] } // points
  | { kind: 'colProps'; sheet: number; cols: number[]; width?: number | null; style?: StyleDelta[] } // Excel char units
  | { kind: 'sheetAdd'; sheet: number; name: string; index: number }
  | { kind: 'sheetRename'; sheet: number; name: string }
  | { kind: 'sheetDelete'; sheet: number }
  | { kind: 'sheetDuplicate'; sheet: number; newSheet: number; name: string; index: number }
  | { kind: 'sheetMove'; sheet: number; index: number }
  | { kind: 'sheetState'; sheet: number; state: 'visible' | 'hidden' }
  | { kind: 'tabColor'; sheet: number; argb: string | null };

/** Why an edit is refused (editResult code 'blocked'); used by every phase's block rules. */
export interface BlockReason {
  code: 'ref' | 'array' | 'merge' | 'table' | 'rule' | 'name' | 'lossy' | 'protected' | 'unsupported' | 'sheet3d' | 'limit';
  /** Full user text (contract §3.4 style). */
  message: string;
  /** E.g. ['Data!H1', 'F!A2'] (first 12, then "+N more"). */
  where: string[];
}

// ===== EXCELJS INTERNALS =====
// ExcelJS 4.4 keeps its document in plain objects that are mostly absent from
// its public typings. Every property below was checked against
// node_modules/exceljs/lib: doc/cell.js (Cell._value, Value#type/model,
// Cell._comment), doc/row.js (_cells, height, hidden, style), doc/column.js,
// doc/worksheet.js (_rows, _columns, _merges, views, properties, getImages,
// dataValidations.model, conditionalFormattings), doc/anchor.js (native*),
// doc/workbook.js (_themes, media, definedNames), xlsx/xlsx.js (reconcile) and
// the xlsx/xform/** parsers that define the shape of style / rule models
// (sheet/data-validations-xform.js, comment/comment-xform.js and the
// doc/worksheet.js name setter are also wrapped while loading).

/** {argb} | {theme, tint} | {indexed}; `undefined` = automatic. */
interface XColor {
  argb?: string;
  theme?: number;
  tint?: number;
  indexed?: number;
  auto?: boolean;
}

interface XFont {
  name?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  /** `true` for <u/>, else 'single' | 'double' | 'singleAccounting' | 'doubleAccounting' | 'none'. */
  underline?: boolean | string;
  strike?: boolean;
  color?: XColor;
  vertAlign?: string;
}

interface XFill {
  type?: string; // 'pattern' | 'gradient'
  pattern?: string;
  fgColor?: XColor;
  bgColor?: XColor;
  gradient?: string; // 'angle' | 'path'
  degree?: number;
  stops?: { position?: number; color?: XColor }[];
}

interface XBorderEdge {
  style?: string;
  color?: XColor;
}

interface XBorder {
  top?: XBorderEdge;
  right?: XBorderEdge;
  bottom?: XBorderEdge;
  left?: XBorderEdge;
  diagonal?: XBorderEdge & { up?: boolean; down?: boolean };
  /** Border-wide default colour (style models built through the ExcelJS API). */
  color?: XColor;
}

interface XAlignment {
  horizontal?: string;
  vertical?: string;
  wrapText?: boolean;
  shrinkToFit?: boolean;
  indent?: number;
  textRotation?: number | string;
}

interface XStyle {
  /** Cell styles carry a string; dxf styles carry {id, formatCode}. */
  numFmt?: string | { formatCode?: string };
  font?: XFont;
  fill?: XFill;
  border?: XBorder;
  alignment?: XAlignment;
}

interface XRichRun {
  text?: unknown;
  font?: XFont;
}

interface XValueModel {
  address?: string;
  value?: unknown;
  text?: unknown;
  hyperlink?: string;
  formula?: string;
  sharedFormula?: string;
  result?: unknown;
  /** 'array' for an array formula (with `ref`, its range), 'shared' for a shared-formula master. */
  shareType?: string;
  ref?: string;
}

/** A cell as parsed from sheet XML, before ExcelJS turns it into a Cell (see patchCellParser). */
interface XCellLoadModel {
  /** The value type the parser found (VT). */
  type?: number;
  address?: string;
  shareType?: string;
  ref?: string;
  /** The <c cm="n"> attribute (ExcelJS drops it): 1-based cell-metadata record, e.g. a dynamic array. */
  cm?: string;
  /** Cell value (a string for t="str" / t="inlineStr", {richText} for inline runs). */
  value?: unknown;
  /** Cached result of a formula (a string for t="str"). */
  result?: unknown;
}

/** Cell value holder (NumberValue, FormulaValue, ...): `type` is a getter. */
interface XValue {
  readonly type: number;
  model: XValueModel;
}

interface XCell {
  _value: XValue;
  style?: XStyle;
  _comment?: { note?: string | { texts?: XRichRun[] } };
}

interface XRow {
  _cells: (XCell | undefined)[];
  style?: XStyle;
  height?: number;
  hidden?: boolean;
}

interface XColumn {
  width?: number;
  hidden?: boolean;
  style?: XStyle;
  readonly isCustomWidth?: boolean;
}

interface XAnchor {
  nativeCol?: number;
  nativeColOff?: number;
  nativeRow?: number;
  nativeRowOff?: number;
}

interface XImage {
  imageId?: number | string;
  range?: { tl?: XAnchor; br?: XAnchor; ext?: { width?: number; height?: number } };
}

interface XMedia {
  type?: string;
  extension?: string;
  buffer?: Uint8Array;
  base64?: string;
}

interface XView {
  state?: string;
  xSplit?: number;
  ySplit?: number;
  showGridLines?: boolean;
  zoomScale?: number;
  rightToLeft?: boolean;
}

interface XDataValidation {
  type?: string;
  operator?: string;
  formulae?: unknown[];
}

interface XCfvo {
  type?: string;
  value?: unknown;
}

interface XCfRule {
  type?: string;
  operator?: string;
  priority?: number;
  formulae?: unknown[];
  text?: string;
  rank?: number;
  percent?: boolean;
  bottom?: boolean;
  aboveAverage?: boolean;
  stopIfTrue?: boolean;
  timePeriod?: string;
  style?: XStyle;
  cfvo?: XCfvo[];
  color?: XColor | XColor[];
  gradient?: boolean;
  showValue?: boolean;
  iconSet?: string;
  reverse?: boolean;
}

interface XWorksheet {
  id?: number;
  name: string;
  state?: string;
  orderNo?: number;
  _rows: (XRow | undefined)[];
  _columns?: (XColumn | undefined)[] | null;
  _merges?: Record<string, { model?: { top?: number; left?: number; bottom?: number; right?: number } } | undefined>;
  properties?: { defaultRowHeight?: number; defaultColWidth?: number; tabColor?: XColor };
  views?: XView[];
  autoFilter?: unknown;
  dataValidations?: { model?: Record<string, XDataValidation | undefined> };
  conditionalFormattings?: { ref?: string; rules?: XCfRule[] }[];
  getImages?(): XImage[];
}

interface XWorkbook {
  readonly worksheets: XWorksheet[];
  views?: { activeTab?: number }[];
  properties?: { date1904?: boolean };
  _themes?: Record<string, string>;
  media?: XMedia[];
  definedNames?: { getRanges(name: string): { ranges?: string[] } };
}

/** ExcelJS Enums.ValueType. */
const VT = {
  Null: 0,
  Merge: 1,
  Number: 2,
  String: 3,
  Date: 4,
  Hyperlink: 5,
  Formula: 6,
  SharedString: 7,
  RichText: 8,
  Boolean: 9,
  Error: 10,
} as const;

// ===== CONSTANTS =====

const MAX_ROWS = 1_048_576;
const MAX_COLS = 16_384;
/** Longest sheet name Excel allows. */
const SHEET_NAME_MAX = 31;
/** Maximum digit width (px) of the default font (Calibri 11): Excel's column-width unit. */
const MDW = 7;
const DEFAULT_COL_WIDTH_PX = 64;
const DEFAULT_ROW_HEIGHT_PT = 15;
const EMU_PER_PX = 9525;
const MS_PER_DAY = 86_400_000;
/** getStats never visits more cells than this. */
const STATS_CELL_CAP = 2_000_000;
/** 10000-01-01: the first serial past the last date Excel can display (1900 system). */
const DATE_LIMIT_SERIAL = 2_958_466;
/** Serial of 1904-01-01 in the 1900 date system (1904 serial = 1900 serial - this). */
const DATE1904_OFFSET = 1462;
/** What Excel shows for a negative or too large date / time. */
const DATE_OVERFLOW_TEXT = '########';
/** Formatted date / time strings cached per format (the cache is reset when full). */
const DATE_CACHE_LIMIT = 8192;
/** Data-validation list values resolved from a range are capped to this many entries. */
const LIST_VALUES_CAP = 1000;
/** Validation keys read per sheet from workbooks built in memory (loaded ones keep their sqref). */
const VALIDATION_CELLS_CAP = 100_000;
/** A loaded validation range bigger than this stays one ExcelJS model key instead of one per cell. */
const VALIDATION_EXPAND_CAP = 10_000;
/** A hyperlink with a range ref is expanded to at most this many cells. */
const HYPERLINK_EXPAND_CAP = 10_000;
/** Column default styles are sent for columns up to colCount + this margin. */
const COL_STYLE_MARGIN = 256;

const ptToPx = (pt: number): number => Math.round((pt * 4) / 3);
const widthToPx = (chars: number): number => Math.round(chars * MDW);
/** The default column width (characters) that Excel makes from `baseColWidth`: whole 8 px steps, 64 px = 9.140625. */
function baseColWidthChars(base: number): number {
  const px = Math.ceil(((base > 0 && base < 256 ? base : 8) * MDW + 5) / 8) * 8;
  return Math.floor((px / MDW) * 256) / 256;
}

/** Excel's builtin number formats (en-US), by numFmtId. */
const BUILTIN_NUMFMTS: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '"$"#,##0_);\\("$"#,##0\\)',
  6: '"$"#,##0_);[Red]\\("$"#,##0\\)',
  7: '"$"#,##0.00_);\\("$"#,##0.00\\)',
  8: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'm/d/yyyy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yyyy h:mm',
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mm:ss.0',
  48: '##0.0E+0',
  49: '@',
};

/** ExcelJS' own builtin-format table has a few codes that differ from Excel's display. */
const EXCELJS_FORMAT_FIXES: Record<string, string> = {
  'mm-dd-yy': BUILTIN_NUMFMTS[14],
  'm/d/yy "h":mm': BUILTIN_NUMFMTS[22],
  'mmss.0': BUILTIN_NUMFMTS[47],
};

const BORDER_STYLES: ReadonlySet<string> = new Set<BorderLineStyle>([
  'thin', 'medium', 'thick', 'dotted', 'dashed', 'double', 'hair',
  'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot',
]);

const H_ALIGN: ReadonlySet<string> = new Set(['left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed']);
const V_ALIGN: ReadonlySet<string> = new Set(['top', 'middle', 'bottom', 'distributed', 'justify']);

/** Approximate ink coverage of Excel's pattern fills (fraction of the foreground colour). */
const PATTERN_DENSITY: Record<string, number> = {
  gray0625: 0.0625,
  gray125: 0.125,
  lightGray: 0.25,
  mediumGray: 0.5,
  darkGray: 0.75,
  lightHorizontal: 0.25,
  lightVertical: 0.25,
  lightDown: 0.25,
  lightUp: 0.25,
  lightGrid: 0.4375,
  lightTrellis: 0.375,
  darkHorizontal: 0.5,
  darkVertical: 0.5,
  darkDown: 0.5,
  darkUp: 0.5,
  darkGrid: 0.75,
  darkTrellis: 0.75,
};

// ===== COLORS =====

export interface ThemePalette {
  /** 12 entries: lt1 dk1 lt2 dk2 accent1..6 hlink folHlink in Excel index order ('#RRGGBB'). */
  colors: string[];
  /** Workbook-specific indexed palette (styles.xml <indexedColors>), when present. */
  indexed?: string[];
}

/** Theme slots in Excel's colour-index order (the theme XML lists dk1/lt1 and dk2/lt2 swapped). */
const THEME_SLOTS = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];

/** Office 2013-2022 theme, used when a workbook carries no theme part. */
const DEFAULT_THEME_COLORS = [
  '#FFFFFF', '#000000', '#E7E6E6', '#44546A', '#4472C4', '#ED7D31',
  '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#0563C1', '#954F72',
];

/** Excel's legacy 64-entry indexed palette (indexes 64 and up are SYSTEM_COLORS). */
const INDEXED_COLORS = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
].map((hex) => `#${hex}`);

/**
 * Indexes 64..81 are Windows system colours (64 = window text, 65 = window, then
 * button face / shadow / highlight / info background ...). Values are what Excel
 * paints with the default Windows 10/11 colours (checked against Excel 16).
 */
const SYSTEM_COLORS = [
  '000000', 'FFFFFF', '646464', 'F0F0F0', '000000', 'FFFFFF', 'A0A0A0', '0078D7', '000000',
  'C8C8C8', '373737', 'FFFFFF', '646464', '000000', 'FFFFFF', '000000', 'FFFFE1', '000000',
].map((hex) => `#${hex}`);

/** Parses the <a:clrScheme> of a theme part. Missing slots keep the Office defaults. */
export function parseThemeXml(xml: string | undefined): ThemePalette {
  const colors = DEFAULT_THEME_COLORS.slice();
  const scheme = xml ? xmlSection(xml, 'clrScheme') : undefined;
  if (scheme === undefined) {
    return { colors };
  }
  THEME_SLOTS.forEach((slot, index) => {
    const body = xmlSection(scheme, slot);
    if (body === undefined) {
      return;
    }
    const srgb = /<(?:\w+:)?srgbClr\b[^>]*?\bval\s*=\s*["']([0-9A-Fa-f]{6})["']/.exec(body);
    if (srgb) {
      colors[index] = `#${srgb[1].toUpperCase()}`;
      return;
    }
    const sys = /<(?:\w+:)?sysClr\b([^>]*)>/.exec(body);
    if (sys) {
      const attrs = parseXmlAttributes(sys[1]);
      const last = attrs.lastClr && /^[0-9A-Fa-f]{6}$/.test(attrs.lastClr) ? attrs.lastClr : undefined;
      if (last) {
        colors[index] = `#${last.toUpperCase()}`;
      } else if (attrs.val === 'windowText') {
        colors[index] = '#000000';
      } else if (attrs.val === 'window') {
        colors[index] = '#FFFFFF';
      }
    }
  });
  return { colors };
}

/**
 * Theme + tint / indexed / argb colour -> '#RRGGBB' (alpha dropped). Returns
 * undefined for automatic or unknown colours. Exported for unit tests.
 */
export function resolveColor(color: unknown, theme: ThemePalette): string | undefined {
  if (!color || typeof color !== 'object') {
    return undefined;
  }
  const c = color as XColor & { rgb?: unknown };
  let hex: string | undefined;
  if (typeof c.argb === 'string') {
    hex = normalizeHex(c.argb);
  } else if (typeof c.rgb === 'string') {
    hex = normalizeHex(c.rgb);
  } else if (typeof c.theme === 'number') {
    const value = theme.colors[c.theme];
    hex = value === undefined ? undefined : normalizeHex(value);
  } else if (typeof c.indexed === 'number') {
    hex = indexedColor(c.indexed, theme.indexed);
  }
  if (!hex) {
    return undefined;
  }
  return typeof c.tint === 'number' && c.tint !== 0 && Number.isFinite(c.tint) ? applyTint(hex, c.tint) : hex;
}

/** 'FFRRGGBB' | 'RRGGBB' | '#RRGGBB' -> '#RRGGBB'. */
function normalizeHex(value: string): string | undefined {
  let hex = value.trim().replace(/^#/, '');
  if (hex.length === 8) {
    hex = hex.slice(2);
  }
  return /^[0-9A-Fa-f]{6}$/.test(hex) ? `#${hex.toUpperCase()}` : undefined;
}

function indexedColor(index: number, custom: string[] | undefined): string | undefined {
  if (custom && index >= 0 && index < custom.length && custom[index]) {
    return custom[index];
  }
  if (index >= 0 && index < INDEXED_COLORS.length) {
    return INDEXED_COLORS[index];
  }
  return SYSTEM_COLORS[index - INDEXED_COLORS.length];
}

/** Scale of Windows' integer HLS (ColorRGBToHLS / ColorHLSToRGB), which Excel's tint maths runs in. */
const HLSMAX = 240;

/**
 * ECMA-376 tint, computed the way Excel does it: the colour is converted to
 * Windows' integer HLS (0..240), the luminance moves - tint < 0: L * (1 + tint);
 * tint > 0: L * (1 - tint) + (HLSMAX - HLSMAX * (1 - tint)), every product
 * truncated to an integer - and the result is converted back with integer
 * maths. This reproduces all of 720 theme + tint fills resolved by real Excel 16
 * (exact tints such as 0.4 and the k/32767 values Excel writes, 0.39997558...).
 */
function applyTint(hex: string, tint: number): string {
  const t = Math.max(-1, Math.min(1, tint));
  const [h, l, s] = rgbToHls(parseInt(hex.slice(1, 3), 16), parseInt(hex.slice(3, 5), 16), parseInt(hex.slice(5, 7), 16));
  // The epsilon keeps float noise (240 * 0.95 = 227.99999999999997) on the right side of the truncation.
  const floor = (x: number): number => Math.floor(x + 1e-9);
  const lum = t < 0 ? floor(l * (1 + t)) : floor(l * (1 - t)) + HLSMAX - floor(HLSMAX * (1 - t));
  const [r, g, b] = hlsToRgb(h, Math.max(0, Math.min(HLSMAX, lum)), s);
  return `#${toHex2(r / 255)}${toHex2(g / 255)}${toHex2(b / 255)}`;
}

/** Integer division as in C (all operands here are non-negative). */
const idiv = (a: number, b: number): number => Math.trunc(a / b);

/** Windows ColorRGBToHLS: 0..255 channels -> [hue, luminance, saturation], each 0..240. */
function rgbToHls(r: number, g: number, b: number): [number, number, number] {
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = idiv((max + min) * HLSMAX + 255, 510);
  if (max === min) {
    return [idiv(HLSMAX * 2, 3), l, 0]; // achromatic: the hue Windows reports
  }
  const d = max - min;
  const s = l <= HLSMAX / 2 ? idiv(idiv(max + min, 2) + d * HLSMAX, max + min) : idiv(idiv(510 - max - min, 2) + d * HLSMAX, 510 - max - min);
  const norm = (x: number): number => idiv(idiv(d, 2) + (max - x) * (HLSMAX / 6), d);
  let h = r === max ? norm(b) - norm(g) : g === max ? HLSMAX / 3 + norm(r) - norm(b) : (HLSMAX * 2) / 3 + norm(g) - norm(r);
  if (h < 0) h += HLSMAX;
  else if (h >= HLSMAX) h -= HLSMAX;
  return [h, l, s];
}

/** Windows ColorHLSToRGB: [hue, luminance, saturation] (0..240) -> 0..255 channels. */
function hlsToRgb(h: number, l: number, s: number): [number, number, number] {
  const toRgb = (v: number): number => idiv(v * 255 + HLSMAX / 2, HLSMAX);
  if (!s) {
    const grey = toRgb(l);
    return [grey, grey, grey];
  }
  const mid2 = l > HLSMAX / 2 ? s + l - idiv(s * l + HLSMAX / 2, HLSMAX) : idiv((s + HLSMAX) * l + HLSMAX / 2, HLSMAX);
  const mid1 = l * 2 - mid2;
  const hue = (x: number): number => {
    let v = x > HLSMAX ? x - HLSMAX : x < 0 ? x + HLSMAX : x;
    if (v > (HLSMAX * 2) / 3) return mid1;
    if (v > HLSMAX / 2) v = (HLSMAX * 2) / 3 - v;
    else if (v > HLSMAX / 6) return mid2;
    return idiv(v * (mid2 - mid1) + HLSMAX / 12, HLSMAX / 6) + mid1;
  };
  return [toRgb(hue(h + HLSMAX / 3)), toRgb(hue(h)), toRgb(hue(h - HLSMAX / 3))];
}

function toHex2(unit: number): string {
  return Math.max(0, Math.min(255, Math.round(unit * 255))).toString(16).padStart(2, '0').toUpperCase();
}

/** Mixes `fg` over `bg` with the given coverage (0..1). */
function blendColors(fg: string, bg: string, coverage: number): string {
  const channel = (i: number): string => {
    const a = parseInt(fg.slice(i, i + 2), 16);
    const b = parseInt(bg.slice(i, i + 2), 16);
    return toHex2((a * coverage + b * (1 - coverage)) / 255);
  };
  return `#${channel(1)}${channel(3)}${channel(5)}`;
}

/** True for colours Excel shows as "Automatic" text (none, auto, indexed 64). */
function isAutomaticColor(color: XColor | undefined): boolean {
  return !color || color.auto === true || color.indexed === 64 || (color.argb === undefined && color.theme === undefined && color.indexed === undefined);
}

// ===== ADDRESSES =====

// ----- fx adapter -----
// (v0.2.0) Formula text <-> tokens through @borgar/fx (xlsx flavour = file syntax: A1 references only, R1C1 off,
// [n] external workbook indexes, _xlfn. prefixes). Used by formula input (P2), reference shifting (P4, display and
// save, one grammar) and recalc (P5). Rules:
//   - the tokens cover the formula without gaps or overlaps: joining their text always gives the formula back
//     (fxJoin); text fx cannot read becomes an 'UNKNOWN' token (callers that rewrite a formula must block on it);
//   - a reference is re-spelled only where it changes (fxEmitRef): an unchanged prefix keeps its text (quotes,
//     case), an unchanged range end keeps its text ('a1', '$b$2'), an unchanged reference keeps all of it (B5:A1).
// Ported from ROUND\s2-editmodel\proto\lex-fx.js (E6 fuzz 90,000/90,000, E7 corpus 532/532).

/** A sheet / workbook prefix of a reference ('My Data'!, [1]Sheet1!, Sheet1:Sheet3!, [1]!), unescaped. */
export interface FxPrefix {
  /** The prefix was written in quotes ('Sheet1'!A1). */
  quoted: boolean;
  /** External workbook as written: '[1]' (file syntax: index into <externalReferences>), else null. */
  book: string | null;
  /** First (or only) sheet; null for a workbook-level name ([1]!Name). */
  sheet1: string | null;
  /** Last sheet of a 3D reference (Sheet1:Sheet3!A1), else null. */
  sheet2: string | null;
}

/**
 * The rectangle a reference names: 0-based, inclusive. Whole columns ('cols', A:C) run over every row and whole rows
 * ('rows', 2:4) over every column; their unused `$` flags are false.
 */
export interface FxArea {
  kind: 'cell' | 'area' | 'rows' | 'cols';
  r0: number;
  c0: number;
  r1: number;
  c1: number;
  $r0: boolean;
  $c0: boolean;
  $r1: boolean;
  $c1: boolean;
}

export interface FxRef extends FxArea {
  prefix: FxPrefix | null;
  /** Followed by the spill operator (A1#); the '#' is part of the token. */
  spill: boolean;
  /** Offset in the formula where the A1 part starts (after the prefix and its '!'). */
  bodyStart: number;
}

/**
 * One formula token: `formula.slice(start, end)` is its text. `type`: 'REF' (cell, range, whole rows / columns, with
 * `ref`), 'NAME' (defined name, `prefix` when qualified), 'STRUCT' (table reference, `prefix` when qualified), 'ERR'
 * (a qualified #REF!: Sheet1!#REF!, with `prefix`), 'UNKNOWN' (unreadable text), or fx's own token type for the rest
 * ('func', 'operator', 'number', 'string', 'bool', 'error', 'whitespace', 'newline', 'fx_prefix').
 */
export interface FxToken {
  type: string;
  start: number;
  end: number;
  ref?: FxRef;
  prefix?: FxPrefix | null;
  refError?: boolean;
}

const FX_TOKENIZE_OPTIONS = { withLocation: true, mergeRefs: true, negativeNumbers: false, allowTernary: false, r1c1: false };

/** "'[1]My ''x'''" -> {quoted, book '[1]', sheet1 "My 'x'"}; 'Sheet1:Sheet3' -> 3D. Text before the '!'. */
function fxParsePrefix(text: string): FxPrefix {
  const quoted = text.length >= 2 && text.startsWith("'") && text.endsWith("'");
  let inner = quoted ? text.slice(1, -1).replace(/''/g, "'") : text;
  let book: string | null = null;
  if (inner.startsWith('[')) {
    const close = inner.indexOf(']');
    if (close > 0) {
      book = inner.slice(0, close + 1);
      inner = inner.slice(close + 1);
    }
  }
  // Excel forbids ':' in sheet names, so a ':' separates the two ends of a 3D reference.
  const colon = inner.indexOf(':');
  const sheet1 = (colon >= 0 ? inner.slice(0, colon) : inner) || null;
  const sheet2 = colon >= 0 ? inner.slice(colon + 1) || null : null;
  return { quoted, book, sheet1, sheet2 };
}

/** fx range of a reference -> FxArea of `kind`. */
function fxToArea(
  range: { top: number | null; left: number | null; bottom?: number | null; right?: number | null; $top?: boolean | null; $left?: boolean | null; $bottom?: boolean | null; $right?: boolean | null },
  kind: FxArea['kind'],
): FxArea | undefined {
  const r0 = range.top ?? 0;
  const c0 = range.left ?? 0;
  const r1 = range.bottom ?? range.top ?? 0;
  const c1 = range.right ?? range.left ?? 0;
  if (kind === 'cols') {
    if (range.left == null) return undefined;
    return { kind, r0: 0, r1: MAX_ROWS - 1, c0, c1, $r0: false, $r1: false, $c0: !!range.$left, $c1: !!range.$right };
  }
  if (kind === 'rows') {
    if (range.top == null) return undefined;
    return { kind, r0, r1, c0: 0, c1: MAX_COLS - 1, $r0: !!range.$top, $r1: !!range.$bottom, $c0: false, $c1: false };
  }
  if (range.top == null || range.left == null) return undefined;
  return {
    kind,
    r0,
    c0,
    r1,
    c1,
    $r0: !!range.$top,
    $c0: !!range.$left,
    $r1: !!(range.$bottom ?? range.$top),
    $c1: !!(range.$right ?? range.$left),
  };
}

/**
 * Tokenizes a formula (with or without the leading '='). Never throws: if fx fails, or its tokens do not cover the
 * text exactly, the result is one 'UNKNOWN' token for the whole formula.
 */
/** Longest formula fxTokenize reads (Excel's limit). @borgar/fx is quadratic on some input (apostrophe runs), and a file's formula text is not limited. */
export const FX_MAX_FORMULA_CHARS = 8192;

/** Runs no real formula has (a sheet name is at most 31 characters): they make @borgar/fx quadratic. */
const FX_HOSTILE_RUN = /['[]{64,}|\.{64,}|(?:\d\.){64,}/;
/** Time budget shared by all calls: slow quote-heavy formulas add their time as debt; the debt shrinks with the clock. */
const FX_DEBT_LIMIT_MS = 1000;
const FX_SLOW_CALL_MS = 15;
let fxDebtMs = 0;
let fxDebtAt = 0;
function fxNow(): number {
  return typeof performance !== 'undefined' ? performance.now() : Date.now();
}

/** The formula with the body of every "text" literal blanked (same length): a dotted leader in a string is harmless. */
function fxMaskStrings(formula: string): string {
  if (formula.indexOf('"') < 0) return formula;
  return formula.replace(/"(?:[^"]|"")*"?/g, (m) => '"' + ' '.repeat(Math.max(0, m.length - 2)) + (m.length > 1 ? '"' : ''));
}

const FX_A1_CELL_RE = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})$/;

/** One plain A1 cell end ('C5', '$C$5'), or null when it is not one inside the grid (then fx parses it). */
function fxFastEnd(text: string): { r: number; c: number; $r: boolean; $c: boolean } | null {
  const m = FX_A1_CELL_RE.exec(text);
  if (!m) return null;
  const c = colToIndex(m[2]);
  const r = Number(m[4]) - 1;
  return c < MAX_COLS && r < MAX_ROWS ? { r, c, $r: m[3] === '$', $c: m[1] === '$' } : null;
}

/**
 * Speed (SPEC S1 test 7): the area of a plain 'C5' / 'C5:E10' body without fx's parser (same result; checked against
 * fx by the shift fuzz test). Null for anything else (whole rows / columns, reversed corners): fx parses it.
 */
function fxFastArea(body: string): FxArea | null {
  const colon = body.indexOf(':');
  const a = fxFastEnd(colon < 0 ? body : body.slice(0, colon));
  if (!a) return null;
  if (colon < 0) return { kind: 'cell', r0: a.r, c0: a.c, r1: a.r, c1: a.c, $r0: a.$r, $c0: a.$c, $r1: a.$r, $c1: a.$c };
  const b = fxFastEnd(body.slice(colon + 1));
  if (!b || b.r < a.r || b.c < a.c) return null;
  return { kind: 'area', r0: a.r, c0: a.c, r1: b.r, c1: b.c, $r0: a.$r, $c0: a.$c, $r1: b.$r, $c1: b.$c };
}

export function fxTokenize(formula: string): FxToken[] {
  if (!formula) return [];
  const whole: FxToken[] = [{ type: 'UNKNOWN', start: 0, end: formula.length }];
  if (formula.length > FX_MAX_FORMULA_CHARS || FX_HOSTILE_RUN.test(fxMaskStrings(formula))) return whole;
  // Shared budget: the adapter itself stops a workbook of crafted formulas from freezing the host. Only quote-heavy
  // text can be slow; once the debt is over the limit such a formula is opaque (one UNKNOWN token).
  // The clock is read for quote-heavy text only (speed): the debt shrinks by the time since its last change.
  const quoteHeavy = formula.length > 256 && (formula.match(/'/g)?.length ?? 0) > 8;
  const t0 = quoteHeavy ? fxNow() : 0;
  if (quoteHeavy) {
    fxDebtMs = Math.max(0, fxDebtMs - (t0 - fxDebtAt));
    fxDebtAt = t0;
    if (fxDebtMs > FX_DEBT_LIMIT_MS) return whole;
  }
  let raw: { type: string; value: string; loc?: number[] }[];
  try {
    raw = fxTokenizeRaw(formula, FX_TOKENIZE_OPTIONS);
  } catch {
    return whole;
  } finally {
    if (quoteHeavy) {
      const spent = fxNow() - t0;
      if (spent > FX_SLOW_CALL_MS) fxDebtMs += spent;
      fxDebtAt = fxNow();
    }
  }
  const out: FxToken[] = [];
  let pos = 0;
  for (let i = 0; i < raw.length; i++) {
    const t = raw[i];
    const start = t.loc?.[0];
    const end = t.loc?.[1];
    if (start !== pos || end === undefined || end - start !== t.value.length || !t.value || !formula.startsWith(t.value, start)) return whole;
    pos = end;
    const value = t.value;
    if (t.type === FX_TOKEN.REF_RANGE || t.type === FX_TOKEN.REF_BEAM) {
      const bang = value.lastIndexOf('!'); // the A1 part never contains '!'; a quoted sheet name may
      const body = value.slice(bang + 1);
      let area: FxArea | undefined = (t.type === FX_TOKEN.REF_RANGE && fxFastArea(body)) || undefined;
      if (!area) {
        const ref = fxParseA1Ref(value, { allowNamed: false, allowTernary: false });
        const range = ref && 'range' in ref ? ref.range : undefined;
        const kind: FxArea['kind'] =
          t.type === FX_TOKEN.REF_BEAM ? (range?.top == null ? 'cols' : 'rows') : body.includes(':') ? 'area' : 'cell';
        area = range ? fxToArea(range, kind) : undefined;
      }
      if (!area) {
        out.push({ type: 'UNKNOWN', start, end });
        continue;
      }
      let tokenEnd = end;
      let spill = false;
      const next = raw[i + 1];
      if (next && next.type === FX_TOKEN.OPERATOR && next.value === '#' && next.loc?.[0] === end && next.loc[1] === end + 1) {
        spill = true;
        tokenEnd = end + 1;
        pos = tokenEnd;
        i++;
      }
      const prefix = bang >= 0 ? fxParsePrefix(value.slice(0, bang)) : null;
      // One property order for every FxRef (speed: the shifter's functions then see one object shape).
      const ref: FxRef = {
        kind: area.kind, r0: area.r0, c0: area.c0, r1: area.r1, c1: area.c1, $r0: area.$r0, $c0: area.$c0, $r1: area.$r1, $c1: area.$c1,
        prefix, spill, bodyStart: start + bang + 1,
      };
      out.push({ type: 'REF', start, end: tokenEnd, ref });
    } else if (t.type === FX_TOKEN.REF_NAMED || t.type === FX_TOKEN.REF_STRUCT) {
      // A table reference's own brackets come after the prefix: split at the last '!' before the first '[' of the
      // table part ('[1]Sh'!Table1[Col], [@x]); a leading '[n]' is an external book.
      const bang = fxPrefixEnd(value);
      out.push({
        type: t.type === FX_TOKEN.REF_NAMED ? 'NAME' : 'STRUCT',
        start,
        end,
        prefix: bang > 0 ? fxParsePrefix(value.slice(0, bang)) : null,
      });
    } else if (
      (t.type === FX_TOKEN.CONTEXT || t.type === FX_TOKEN.CONTEXT_QUOTE) &&
      raw[i + 1]?.type === FX_TOKEN.OPERATOR &&
      raw[i + 1].value === '!' &&
      raw[i + 2]?.type === FX_TOKEN.ERROR &&
      raw[i + 2].value.toUpperCase() === '#REF!' &&
      raw[i + 1].loc?.[0] === end &&
      raw[i + 2].loc?.[0] === end + 1
    ) {
      // Sheet1!#REF! (a reference Excel already broke): one token, so a sheet rename can still rewrite its prefix.
      const errEnd = end + 1 + raw[i + 2].value.length;
      if (formula.slice(end + 1, errEnd) !== raw[i + 2].value) return whole;
      out.push({ type: 'ERR', start, end: errEnd, prefix: fxParsePrefix(value), refError: true });
      pos = errEnd;
      i += 2;
    } else if (t.type === FX_TOKEN.UNKNOWN) {
      out.push({ type: 'UNKNOWN', start, end });
    } else {
      out.push({ type: t.type, start, end });
    }
  }
  if (pos !== formula.length) return whole;
  return out;
}

/** Unquoted prefix of a name / table token: optional '[n]' book, sheet text, '!' ('[1]!Name', 'Sheet1!Name'). */
const FX_PLAIN_PREFIX_RE = /^(?:\[[^\]]*\])?[^[\]'!]*!/;

/**
 * Offset of the '!' that ends the prefix of a name / table token, or -1 when it has none. A table reference's own
 * brackets ('Table1[Col]', '[@x]', '[[#This Row],[a]]') never count as a prefix, nor does a '!' inside them.
 */
function fxPrefixEnd(value: string): number {
  if (value.startsWith("'")) {
    for (let i = 1; i < value.length; i++) {
      if (value[i] !== "'") continue;
      if (value[i + 1] === "'") {
        i++;
        continue;
      }
      return value[i + 1] === '!' ? i + 1 : -1;
    }
    return -1;
  }
  const m = FX_PLAIN_PREFIX_RE.exec(value);
  return m ? m[0].length - 1 : -1;
}

/** Joins the tokens' text: always equals the formula they came from. */
export function fxJoin(formula: string, tokens: readonly FxToken[]): string {
  let out = '';
  for (const t of tokens) out += formula.slice(t.start, t.end);
  return out;
}

/** Excel's rule for sheet names in references (checked against Excel's own output: 33 names, s2-editmodel E1). */
export function sheetNeedsQuotes(name: string): boolean {
  if (!/^[\p{L}_\\][\p{L}0-9_.\\]*$/u.test(name)) return true; // spaces, punctuation, leading digit or dot, digits of other scripts (Excel quotes x٤)
  if (/^(TRUE|FALSE)$/i.test(name)) return true;
  const a1 = /^([A-Za-z]{1,3})([0-9]+)$/.exec(name); // looks like a cell (column <= XFD)
  if (a1 && colToIndex(a1[1]) < MAX_COLS && +a1[2] >= 1 && +a1[2] <= MAX_ROWS) return true;
  if (/^(R|C|RC|R[0-9]+|C[0-9]+|R[0-9]*C[0-9]*)$/i.test(name)) return true; // looks like R1C1
  return false;
}

/** A sheet name as a reference prefix writes it (without the '!'): quoted only when Excel would. */
export function quoteSheetForRef(name: string): string {
  return sheetNeedsQuotes(name) ? `'${name.replace(/'/g, "''")}'` : name;
}

/** Prefix text including the '!'. `quoted` keeps quotes that were written; otherwise they follow sheetNeedsQuotes. */
export function fxPrefixText(p: FxPrefix): string {
  if (p.sheet1 === '' || p.sheet2 === '' || p.book === '') throw new RangeError('fx: empty sheet name in a reference prefix');
  const inner = (p.book ?? '') + (p.sheet1 ?? '') + (p.sheet2 ? ':' + p.sheet2 : '');
  const needs =
    p.quoted ||
    (p.book !== null && /[\\/ ']/.test(p.book)) ||
    (p.sheet1 !== null && sheetNeedsQuotes(p.sheet1)) ||
    (p.sheet2 !== null && sheetNeedsQuotes(p.sheet2));
  return (needs ? `'${inner.replace(/'/g, "''")}'` : inner) + '!';
}

/** Throws a RangeError for a coordinate that is not an integer inside the grid (the caller must write #REF! itself); swapped corners are put in order. */
function fxCheckedArea(a: FxArea): FxArea {
  const ok = (n: number, max: number) => Number.isInteger(n) && n >= 0 && n < max;
  const usesRow = a.kind !== 'cols';
  const usesCol = a.kind !== 'rows';
  const two = a.kind !== 'cell';
  if (
    (usesRow && !(ok(a.r0, MAX_ROWS) && (!two || ok(a.r1, MAX_ROWS)))) ||
    (usesCol && !(ok(a.c0, MAX_COLS) && (!two || ok(a.c1, MAX_COLS))))
  ) {
    throw new RangeError('fx: reference outside the grid');
  }
  const swapR = two && usesRow && a.r0 > a.r1;
  const swapC = two && usesCol && a.c0 > a.c1;
  if (!swapR && !swapC) return a;
  return {
    ...a,
    r0: swapR ? a.r1 : a.r0, r1: swapR ? a.r0 : a.r1, $r0: swapR ? a.$r1 : a.$r0, $r1: swapR ? a.$r0 : a.$r1,
    c0: swapC ? a.c1 : a.c0, c1: swapC ? a.c0 : a.c1, $c0: swapC ? a.$c1 : a.$c0, $c1: swapC ? a.$c0 : a.$c1,
  };
}

/** One end of a reference: 'B3', '$B$3', 'B' (cols), '3' (rows). */
function fxEndText(kind: FxArea['kind'], r: number, c: number, $r: boolean, $c: boolean): string {
  const col = (abs: boolean) => (abs ? '$' : '') + indexToCol(c);
  const row = (abs: boolean) => (abs ? '$' : '') + (r + 1);
  if (kind === 'cols') return col($c);
  if (kind === 'rows') return row($r);
  return col($c) + row($r);
}

/** Reference text of an area without prefix: 'A1', 'A1:B2', 'A:C', '2:4' (normalized, upper-case). */
export function fxAreaText(a: FxArea): string {
  const first = fxEndText(a.kind, a.r0, a.c0, a.$r0, a.$c0);
  return a.kind === 'cell' ? first : `${first}:${fxEndText(a.kind, a.r1, a.c1, a.$r1, a.$c1)}`;
}

const FX_END_RE = /^(\$?)([A-Za-z]{1,3})?(\$?)(\d{1,7})?$/;

function samePrefix(a: FxPrefix | null, b: FxPrefix | null): boolean {
  if (a === null || b === null) return a === b;
  return a.book === b.book && a.sheet1 === b.sheet1 && a.sheet2 === b.sheet2;
}

function sameArea(a: FxArea, b: FxArea): boolean {
  return (
    a.kind === b.kind && a.r0 === b.r0 && a.c0 === b.c0 && a.r1 === b.r1 && a.c1 === b.c1 &&
    a.$r0 === b.$r0 && a.$c0 === b.$c0 && a.$r1 === b.$r1 && a.$c1 === b.$c1
  );
}

/**
 * New text of a 'REF' token. `next.prefix` (null = no prefix) and `next.area` replace the token's prefix and range;
 * undefined keeps them. Unchanged parts keep their original spelling: the whole prefix text when the new prefix names
 * the same book and sheets, the whole range text when the area is unchanged, and otherwise each end whose row, column
 * and `$` flags are unchanged. The spill '#' is kept.
 */
export function fxEmitRef(formula: string, token: FxToken, next: { prefix?: FxPrefix | null; area?: FxArea }): string {
  const ref = token.ref;
  if (!ref) return formula.slice(token.start, token.end);
  const bodyEnd = token.end - (ref.spill ? 1 : 0);
  const oldPrefixText = formula.slice(token.start, ref.bodyStart);
  const oldBody = formula.slice(ref.bodyStart, bodyEnd);
  let prefixText = oldPrefixText;
  if (next.prefix !== undefined && !samePrefix(next.prefix, ref.prefix)) {
    prefixText = next.prefix === null ? '' : fxPrefixText(next.prefix);
  }
  let body = oldBody;
  const area = next.area && fxCheckedArea(next.area);
  if (area && !sameArea(area, ref)) {
    const ends = oldBody.split(':');
    const sameShape = area.kind === ref.kind && ends.length === (area.kind === 'cell' ? 1 : 2);
    /** The old text of end `k` when it already says (r, c, $r, $c), else the new text. */
    const keep = (k: 0 | 1, r: number, c: number, $r: boolean, $c: boolean): string => {
      if (sameShape && area.kind !== 'rows' && area.kind !== 'cols') {
        const e = plainEnd(ends[k], 0, ends[k].length); // fast exact read of a plain end ('C5', '$c$5')
        if (e) return e.r === r && e.c === c && e.$r === $r && e.$c === $c ? ends[k] : fxEndText(area.kind, r, c, $r, $c);
      }
      const m = sameShape ? FX_END_RE.exec(ends[k]) : null;
      if (m) {
        const hasCol = m[2] !== undefined;
        const hasRow = m[4] !== undefined;
        const colAbs = hasCol && m[1] === '$';
        const rowAbs = hasCol ? m[3] === '$' : m[1] === '$' || m[3] === '$';
        const colOk = area.kind === 'rows' ? !hasCol : hasCol && colToIndex(m[2]) === c && colAbs === $c;
        const rowOk = area.kind === 'cols' ? !hasRow : hasRow && parseInt(m[4], 10) - 1 === r && rowAbs === $r;
        if (colOk && rowOk) return ends[k];
      }
      return fxEndText(area.kind, r, c, $r, $c);
    };
    const first = keep(0, area.r0, area.c0, area.$r0, area.$c0);
    body = area.kind === 'cell' ? first : `${first}:${keep(1, area.r1, area.c1, area.$r1, area.$c1)}`;
  }
  return prefixText + body + (ref.spill ? '#' : '');
}

/** Rebuilds a formula from its tokens: `replace` returns new text for a token, or null to keep its text. */
export function fxEmit(formula: string, tokens: readonly FxToken[], replace: (token: FxToken) => string | null): string {
  let out = '';
  for (const t of tokens) out += replace(t) ?? formula.slice(t.start, t.end);
  return out;
}

// ----- formula syntax -----
// (v0.2.0, P2) Formula INPUT: what the user types in the cell editor (editor syntax: English function names, ',' as
// separator, no _xlfn. prefixes) -> what the file stores (file syntax: the same text with the _xlfn. prefixes Excel
// writes for functions newer than Excel 2007). Built on the fx adapter above. A formula that fx cannot parse is refused
// BEFORE it can reach the file: Excel would "repair" a workbook with a broken <f>.
// (The import sits here, not in LIBRARIES, so this section never touches lines other tracks edit.)
import { parse as fxParseAst } from '@borgar/fx/xlsx';

/** Functions Excel stores with a prefix (names newer than Excel 2007): NAME -> prefix. Checked against Excel's own files (see test). */
const FILE_FUNCTION_PREFIX: ReadonlyMap<string, string> = new Map(
  (
    'ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR ' +
    'BITRSHIFT BITXOR CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST COMBINA CONCAT ' +
    'CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL ENCODEURL ERF.PRECISE ERFC.PRECISE ' +
    'EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT ' +
    'FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS ' +
    'HYPGEOM.DIST IFNA IFS IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOWEEKNUM LOGNORM.DIST LOGNORM.INV ' +
    'MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NETWORKDAYS.INTL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE ' +
    'PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST QUARTILE.EXC ' +
    'QUARTILE.INC QUERYSTRING RANK.AVG RANK.EQ RRI SEC SECH SHEET SHEETS SKEW.P STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT ' +
    'T.INV T.INV.2T T.TEST TEXTAFTER TEXTBEFORE TEXTJOIN UNICHAR UNICODE VALUETOTEXT VAR.P VAR.S WEBSERVICE WEIBULL.DIST ' +
    'WORKDAY.INTL XLOOKUP XMATCH XOR Z.TEST'
  )
    .split(' ')
    .map((name): [string, string] => [name, '_xlfn.']),
);
// Functions the file stores with the worksheet-function namespace too (used by the spilling functions, which are refused
// for input below; kept for the tests that read Excel's own formulas back).
const FILE_FUNCTION_PREFIX_WS: ReadonlyMap<string, string> = new Map([['FILTER', '_xlfn._xlws.'], ['SORT', '_xlfn._xlws.']]);

/** Functions whose result spills into neighbouring cells (Excel 365): refused in new formulas (§5.3). */
const SPILLING_FUNCTIONS: ReadonlySet<string> = new Set(
  'SEQUENCE FILTER SORT SORTBY UNIQUE RANDARRAY TEXTSPLIT VSTACK HSTACK TOCOL TOROW TAKE DROP EXPAND WRAPROWS WRAPCOLS CHOOSEROWS CHOOSECOLS TRANSPOSE'.split(' '),
);
/** Functions whose parameters are written with special file prefixes (_xlpm.): refused in new formulas. */
const LAMBDA_FUNCTIONS: ReadonlySet<string> = new Set('LET LAMBDA MAP REDUCE SCAN BYROW BYCOL MAKEARRAY ISOMITTED'.split(' '));

export const FORMULA_PROBLEM_TEXT = "There's a problem with this formula.";
const FORMULA_LIMITS = { depth: 64, args: 255, text: 255 } as const;

export type FormulaCheck =
  | { ok: true; /** File syntax, without '='. */ file: string; /** Editor / display syntax, without '='. */ editor: string }
  | { ok: false; reason: 'invalid'; message: string }
  | { ok: false; reason: 'blocked'; block: BlockReason };

/** A name that looks like a cell reference outside the grid (A1048577, XFE1): refused, as Excel's formula bar would. */
const OUT_OF_GRID_NAME_RE = /^\$?[A-Za-z]{1,3}\$?\d{1,8}$/;

function hasLoneSurrogate(text: string): boolean {
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    if (c >= 0xd800 && c <= 0xdbff) {
      const d = text.charCodeAt(i + 1);
      if (d >= 0xdc00 && d <= 0xdfff) i++;
      else return true;
    } else if (c >= 0xdc00 && c <= 0xdfff) return true;
  }
  return false;
}

/**
 * Checks a formula typed into a cell (`body` = text after the '=') and converts it to file syntax. Refused as
 * 'invalid' (cell keeps its content): not parseable, unbalanced quotes / parentheses, a reference outside the grid or
 * to an unknown sheet, over Excel's limits (8,192 characters, 64 nesting levels, 255 arguments, 255 characters per
 * text constant). Refused as 'blocked': what FileStudio cannot write safely yet (spilling functions, LET / LAMBDA,
 * references to other workbooks, table references, spill references `A1#`). Unknown function names are allowed (the
 * cell shows #NAME? like in Excel). `sheetNames`: every sheet of the workbook (compared ignoring case).
 */
export function checkFormulaInput(body: string, sheetNames: readonly string[]): FormulaCheck {
  const invalid = (): FormulaCheck => ({ ok: false, reason: 'invalid', message: FORMULA_PROBLEM_TEXT });
  const blocked = (message: string): FormulaCheck => ({ ok: false, reason: 'blocked', block: { code: 'unsupported', message, where: [] } });
  if (!body.trim() || body.length > FX_MAX_FORMULA_CHARS || body.trimStart().startsWith('=')) return invalid();
  if (/[\u0000-\u0008\u000b-\u001f￾￿]/.test(body) || hasLoneSurrogate(body)) return invalid();
  const tokens = fxTokenize(body);
  if (tokens.some((t) => t.type === 'UNKNOWN')) return invalid();
  const known = new Set(sheetNames.map((n) => n.toLowerCase()));
  const text = (t: FxToken): string => body.slice(t.start, t.end);
  // fx's grammar is lenient at the ends: a formula starts with an operand, '(', '{' or a sign, and does not end on a binary operator.
  const significant = tokens.filter((t) => t.type !== 'whitespace' && t.type !== 'newline');
  const first = significant[0];
  const last = significant[significant.length - 1];
  if (first.type === 'operator' && !'({+-'.includes(text(first))) return invalid();
  if (last.type === 'operator' && !')}%#'.includes(text(last))) return invalid();
  const bounds = (a: FxArea): boolean => a.r0 >= 0 && a.c0 >= 0 && a.r1 < MAX_ROWS && a.c1 < MAX_COLS;
  // Meaning of every token (before the grammar check, so a blocked formula says why).
  for (const t of tokens) {
    if (t.type === 'func') {
      // _xlfn. / _xlws. are the file prefixes of newer functions: typed by hand they must not get past the checks.
      const name = text(t).toUpperCase().replace(/^(?:_XLFN\.|_XLWS\.)+/, '');
      if (SPILLING_FUNCTIONS.has(name)) return blocked("FileStudio can't create spilling (dynamic array) formulas yet. Enter this formula in Excel.");
      if (LAMBDA_FUNCTIONS.has(name)) return blocked("FileStudio can't create formulas with LET or LAMBDA yet. Enter this formula in Excel.");
    } else if (t.type === 'operator' && text(t) === '@') {
      return invalid();
    } else if (t.type === 'REF' && t.ref) {
      if (t.ref.spill) return blocked("FileStudio can't create spilling (dynamic array) formulas yet. Enter this formula in Excel.");
      if (!bounds(t.ref)) return invalid();
    } else if (t.type === 'STRUCT') {
      return blocked("FileStudio can't create formulas with table references yet. Enter this formula in Excel.");
    } else if (t.type === 'NAME' && !t.prefix && OUT_OF_GRID_NAME_RE.test(text(t))) {
      return invalid();
    } else if (t.type === 'string') {
      if (text(t).length - 2 - (text(t).match(/""/g)?.length ?? 0) > FORMULA_LIMITS.text) return invalid();
    } else if (t.type === 'number') {
      if (!Number.isFinite(Number(text(t)))) return invalid();
    }
    const prefix = t.ref ? t.ref.prefix : t.prefix;
    if ((t.type === 'REF' || t.type === 'NAME' || t.type === 'STRUCT' || t.type === 'ERR') && prefix) {
      if (prefix.book !== null) return blocked("FileStudio can't create formulas that refer to other workbooks yet. Enter this formula in Excel.");
      for (const sheet of [prefix.sheet1, prefix.sheet2]) if (sheet !== null && !known.has(sheet.toLowerCase())) return invalid();
    }
  }
  // Grammar (fx parser) and Excel's nesting limits.
  try {
    // The parser wants merged references and negative numbers as one token (unlike the adapter's own tokens).
    const raw = fxTokenizeRaw(body, { mergeRefs: true, negativeNumbers: true, allowTernary: false, r1c1: false });
    fxParseAst(raw);
    const stack: { func: boolean; args: number }[] = [];
    let prev = '';
    for (const r of raw) {
      if (r.type === 'operator') {
        if (r.value === '(' || r.value === '{') {
          stack.push({ func: r.value === '(' && prev === 'func', args: 1 });
          if (stack.length > FORMULA_LIMITS.depth) return invalid();
        } else if (r.value === ')' || r.value === '}') {
          stack.pop();
        } else if (r.value === ',' && stack.length) {
          const top = stack[stack.length - 1];
          if (++top.args > FORMULA_LIMITS.args && top.func) return invalid();
        }
      }
      if (r.type !== 'whitespace' && r.type !== 'newline') prev = r.type;
    }
  } catch {
    return invalid();
  }
  const file = fxEmit(body, tokens, (t) => {
    if (t.type !== 'func') return null;
    const name = text(t);
    if (/^_xl/i.test(name)) return null; // typed with its prefix: kept
    const upper = name.toUpperCase();
    return (FILE_FUNCTION_PREFIX.get(upper) ?? FILE_FUNCTION_PREFIX_WS.get(upper) ?? '') + upper;
  });
  return { ok: true, file, editor: file.includes('_xl') ? file.replace(/_xl(?:fn|ws|pm)\./g, '') : file };
}

/** 'A' -> 0, 'XFD' -> 16383; -1 when not letters. */
function colToIndex(letters: string): number {
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    const code = letters.charCodeAt(i) & ~32; // upper-case
    if (code < 65 || code > 90) {
      return -1;
    }
    n = n * 26 + (code - 64);
  }
  return n - 1;
}

/** 0 -> 'A', 16383 -> 'XFD'. */
function indexToCol(index: number): string {
  let n = index + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

const CELL_REF_RE = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/;
const COL_REF_RE = /^\$?([A-Za-z]{1,3})$/;
const ROW_REF_RE = /^\$?(\d{1,7})$/;

/** 'B3' / '$B$3' -> {r: 2, c: 1}. */
function decodeCell(ref: string): { r: number; c: number } | undefined {
  const m = CELL_REF_RE.exec(ref.trim());
  if (!m) {
    return undefined;
  }
  const c = colToIndex(m[1]);
  const r = parseInt(m[2], 10) - 1;
  return c >= 0 && c < MAX_COLS && r >= 0 && r < MAX_ROWS ? { r, c } : undefined;
}

/** 'A1', 'A1:C5', 'A:C', '2:4' (with or without $) -> inclusive 0-based Range. */
function decodeRange(ref: string): Range | undefined {
  const parts = ref.trim().split(':');
  if (parts.length === 1) {
    const cell = decodeCell(parts[0]);
    return cell ? { r0: cell.r, c0: cell.c, r1: cell.r, c1: cell.c } : undefined;
  }
  if (parts.length !== 2) {
    return undefined;
  }
  const a = decodeCell(parts[0]);
  const b = decodeCell(parts[1]);
  if (a && b) {
    return { r0: Math.min(a.r, b.r), c0: Math.min(a.c, b.c), r1: Math.max(a.r, b.r), c1: Math.max(a.c, b.c) };
  }
  const ca = COL_REF_RE.exec(parts[0].trim());
  const cb = COL_REF_RE.exec(parts[1].trim());
  if (ca && cb) {
    const c0 = colToIndex(ca[1]);
    const c1 = colToIndex(cb[1]);
    if (c0 < 0 || c1 < 0 || c0 >= MAX_COLS || c1 >= MAX_COLS) return undefined;
    return { r0: 0, c0: Math.min(c0, c1), r1: MAX_ROWS - 1, c1: Math.max(c0, c1) };
  }
  const ra = ROW_REF_RE.exec(parts[0].trim());
  const rb = ROW_REF_RE.exec(parts[1].trim());
  if (ra && rb) {
    const r0 = parseInt(ra[1], 10) - 1;
    const r1 = parseInt(rb[1], 10) - 1;
    if (r0 < 0 || r1 < 0 || r0 >= MAX_ROWS || r1 >= MAX_ROWS) return undefined;
    return { r0: Math.min(r0, r1), c0: 0, r1: Math.max(r0, r1), c1: MAX_COLS - 1 };
  }
  return undefined;
}

/** Space-separated list of refs (sqref) -> ranges. */
function parseSqref(sqref: unknown): Range[] {
  if (typeof sqref !== 'string') {
    return [];
  }
  const out: Range[] = [];
  for (const part of sqref.split(/\s+/)) {
    const range = part ? decodeRange(part) : undefined;
    if (range) {
      out.push(range);
    }
  }
  return out;
}

/** "'My Sheet'!$A$1:$B$2" -> {sheet: 'My Sheet', ref: '$A$1:$B$2'}. */
function splitSheetRef(text: string): { sheet?: string; ref: string } {
  const bang = text.lastIndexOf('!');
  if (bang < 0) {
    return { ref: text.trim() };
  }
  let sheet = text.slice(0, bang).trim();
  if (sheet.length >= 2 && sheet.startsWith("'") && sheet.endsWith("'")) {
    sheet = sheet.slice(1, -1).replace(/''/g, "'");
  }
  return { sheet, ref: text.slice(bang + 1).trim() };
}

/** Quotes a sheet name for use in a reference when Excel would. */
function quoteSheetName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !CELL_REF_RE.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

/** 'B2:C3' -> ['B2', 'B3', 'C2', 'C3'] (ExcelJS address style), capped. */
function expandAddresses(ref: string, cap: number): string[] {
  const range = decodeRange(ref);
  if (!range) {
    return [];
  }
  const out: string[] = [];
  for (let c = range.c0; c <= range.c1; c++) {
    const letters = indexToCol(c);
    for (let r = range.r0; r <= range.r1; r++) {
      if (out.length >= cap) {
        return out;
      }
      out.push(`${letters}${r + 1}`);
    }
  }
  return out;
}

/**
 * Formula tokens relevant to relative-reference translation. String literals,
 * quoted sheet names and [bracketed] parts (structured / external references)
 * are matched first so references inside them are left alone. The look-arounds
 * keep function names (LOG10), defined names and numbers (1E10) untouched.
 */
const FORMULA_REF_RE =
  /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|(?<![\p{L}\p{N}_.$])(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\p{L}\p{N}_(!.[])|(?<![\p{L}\p{N}_.$])(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\p{L}\p{N}_(!.[])|(?<![\p{L}\p{N}_.$:])(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\p{L}\p{N}_(!.[:])/gu;

/**
 * Moves every relative reference of `formula` by (dr, dc) - how Excel derives
 * the formula of a cell that shares the formula of a master cell.
 */
function translateFormula(formula: string, dr: number, dc: number): string {
  if (!dr && !dc) {
    return formula;
  }
  const moveCol = (letters: string, absolute: string): string | undefined => {
    const index = colToIndex(letters);
    const moved = absolute ? index : index + dc;
    return moved >= 0 && moved < MAX_COLS ? `${absolute}${indexToCol(moved)}` : undefined;
  };
  const moveRow = (digits: string, absolute: string): string | undefined => {
    const index = parseInt(digits, 10) - 1;
    const moved = absolute ? index : index + dr;
    return moved >= 0 && moved < MAX_ROWS ? `${absolute}${moved + 1}` : undefined;
  };
  return formula.replace(
    FORMULA_REF_RE,
    (match: string, cAbs?: string, col?: string, rAbs?: string, row?: string, caAbs?: string, colA?: string, cbAbs?: string, colB?: string, raAbs?: string, rowA?: string, rbAbs?: string, rowB?: string): string => {
      if (col !== undefined && row !== undefined) {
        if (colToIndex(col) >= MAX_COLS) return match; // e.g. a name like "ABCD1" - not a reference
        const c = moveCol(col, cAbs ?? '');
        const r = moveRow(row, rAbs ?? '');
        return c && r ? c + r : '#REF!';
      }
      if (colA !== undefined && colB !== undefined) {
        if (colToIndex(colA) >= MAX_COLS || colToIndex(colB) >= MAX_COLS) return match;
        const a = moveCol(colA, caAbs ?? '');
        const b = moveCol(colB, cbAbs ?? '');
        return a && b ? `${a}:${b}` : '#REF!';
      }
      if (rowA !== undefined && rowB !== undefined) {
        const a = moveRow(rowA, raAbs ?? '');
        const b = moveRow(rowB, rbAbs ?? '');
        return a && b ? `${a}:${b}` : '#REF!';
      }
      return match;
    },
  );
}

/** Formula text for display: no leading '=', no _xlfn./_xlws./_xlpm. storage prefixes. */
function displayFormula(formula: string): string {
  const text = formula.startsWith('=') ? formula.slice(1) : formula;
  return text.includes('_xl') ? text.replace(/_xl(?:fn|ws|pm)\./g, '') : text;
}

/** String literal | '[n]Sheet name'! | [n]Sheet1! or [n]! (a workbook-level name follows). */
const EXTERNAL_REF_RE = /"(?:[^"]|"")*"|'\[(\d+)\]((?:[^']|'')*)'!|\[(\d+)\]([\p{L}\p{N}_.]*)!/gu;

/**
 * Files store references to other workbooks by position in <externalReferences>
 * ([1]Sheet1!B2, '[1]My Sheet'!B2, [1]!Name); Excel's formula bar shows the
 * workbook instead: 'C:\Data\[Book.xlsx]Sheet1'!B2, 'C:\Data\Book.xlsx'!Name
 * ('[Book.xlsx]Sheet1'!B2 while its folder is unknown).
 */
function showExternalRefs(formula: string, books: readonly (ExternalBook | undefined)[]): string {
  if (!formula.includes('[')) {
    return formula;
  }
  return formula.replace(EXTERNAL_REF_RE, (match: string, quotedIndex?: string, quotedSheet?: string, index?: string, sheet?: string): string => {
    const book = books[Number(quotedIndex ?? index) - 1]; // a string literal has neither: NaN
    if (!book) {
      return match;
    }
    const name = quotedSheet !== undefined ? quotedSheet.replace(/''/g, "'") : sheet ?? '';
    const text = name ? `${book.dir}[${book.file}]${name}` : `${book.dir}${book.file}`;
    const plain = !book.dir && quoteSheetName(book.file) === book.file && (!name || quoteSheetName(name) === name);
    return plain ? `${text}!` : `'${text.replace(/'/g, "''")}'!`;
  });
}

// ----- reference shifting -----
// (v0.2.2, P4 S1) How references move when rows / columns are inserted or deleted, a sheet is renamed, deleted or
// moved, and how a formula is copied by (dr, dc): Excel's rules (contract §5.4, SPEC-0.2.2 §3), checked against Excel's
// own results (test/fixtures/shift-oracle). Pure functions on the fx adapter, used by the edit model (display) and by
// XLSX PATCH (file), so both always agree. What cannot move exactly like Excel returns a ShiftBlock (§5.5), never a
// guess. Nothing throws for file data; unchanged text comes back as the same string.

/** One structural change on one axis of one sheet (0-based). Delete band = [at, at + count - 1]. */
export interface AxisOp {
  sheet: string;
  axis: 'row' | 'col';
  at: number;
  count: number;
  insert: boolean;
}

/** `order` = tab order before the delete; `before` / `after` = tab order around a move. */
export type RefOp =
  | ({ kind: 'axis' } & AxisOp)
  | { kind: 'rename'; from: string; to: string }
  | { kind: 'sheetDelete'; sheet: string; order: readonly string[] }
  | { kind: 'sheetMove'; before: readonly string[]; after: readonly string[] };

/** Why a shift is refused (S2 turns it into a §5.5 message with `where`). */
export type ShiftBlockCode =
  | 'ref' | 'offSheet' | 'cut' | 'uneven' | 'table' | 'merge' | 'filter' | 'note' | 'threaded' | 'anchor'
  | 'sheet3d' | 'sheetInUse' | 'unreadable' | 'tooLong' | 'unknownContent';

/** `detail` = the reference text or site, for logs. */
export interface ShiftBlock {
  block: ShiftBlockCode;
  detail: string;
}

/** Where a formula lives (its no-prefix references point at `sheet`). */
export interface FormulaHost {
  sheet: string;
  r: number;
  c: number;
}

export type FormulaResult = { text: string; changed: boolean } | ShiftBlock;

/** One end of a drawing anchor: cell + EMU offset inside it. */
export interface AnchorEnd {
  r: number;
  c: number;
  rOff: number;
  cOff: number;
}

/** A drawing anchor: `kind` = the XML element (twoCellAnchor / oneCellAnchor / absoluteAnchor), `editAs` its attribute. */
export interface DrawingAnchor {
  kind: 'twoCell' | 'oneCell' | 'absolute';
  editAs?: 'twoCell' | 'oneCell' | 'absolute';
  from?: AnchorEnd;
  to?: AnchorEnd;
}

/** A shared formula group after an op. Cell index i: 0 = the old master, i > 0 = clones[i - 1]. */
export interface SharedGroupResult {
  /** New position of every cell (null = deleted). */
  at: ({ r: number; c: number } | null)[];
  /** The new master (first surviving cell, row-major); null when the whole group was deleted. */
  masterAt: { r: number; c: number } | null;
  /** Formula text of the new master. */
  master: string;
  /** Smallest range around the surviving cells. */
  ref: Range | null;
  /** True: every surviving cell equals fxTranslate(master); false: write each cell out (`written`). */
  keepShared: boolean;
  /** Only when !keepShared: new text of every surviving cell by index. */
  written?: Map<number, string>;
}

export function isShiftBlock(x: unknown): x is ShiftBlock {
  return typeof x === 'object' && x !== null && typeof (x as ShiftBlock).block === 'string';
}

function shiftBlock(block: ShiftBlockCode, detail: string): ShiftBlock {
  return { block, detail: detail.length > 80 ? `${detail.slice(0, 80)}…` : detail };
}

/** Excel compares sheet names ignoring case. */
function sameSheetName(a: string | null, b: string): boolean {
  return a !== null && a.toLowerCase() === b.toLowerCase();
}

function axisMax(op: AxisOp): number {
  return op.axis === 'row' ? MAX_ROWS : MAX_COLS;
}

function shiftRangeText(g: Range): string {
  const first = `${indexToCol(g.c0)}${g.r0 + 1}`;
  return g.r0 === g.r1 && g.c0 === g.c1 ? first : `${first}:${indexToCol(g.c1)}${g.r1 + 1}`;
}

/**
 * Excel's interval rule on the op's axis for [a, b]; `twoEnded`: a range (A1:B2, 2:4, C:C), not one cell. Insert:
 * x >= at moves by count; anything pushed past the grid end is 'offSheet' (Excel: #REF!). Delete [at, e]: a start in
 * the band becomes at, an end in the band at - 1; a range fully inside the band (or a cell in it) is 'deleted'
 * (Excel: #REF!). At the grid end (Excel oracle): a range whose end is the last row / column keeps that end, also
 * when the band contains it (C5:C1048576, 1048576:1048576 after a delete); a range over the whole axis never changes.
 */
export function shiftInterval(a: number, b: number, op: AxisOp, max: number, twoEnded = a !== b): { a: number; b: number } | 'deleted' | 'offSheet' {
  const { at, count } = op;
  if (count <= 0 || (twoEnded && a === 0 && b === max - 1)) return { a, b };
  const keepEnd = twoEnded && b === max - 1;
  if (op.insert) {
    const na = a >= at ? a + count : a;
    const nb = keepEnd ? b : b >= at ? b + count : b;
    return na > max - 1 || nb > max - 1 ? 'offSheet' : { a: na, b: nb };
  }
  const e = at + count - 1;
  if (a >= at && b <= e) return 'deleted';
  const na = a < at ? a : a > e ? a - count : at;
  const nb = keepEnd ? b : b < at ? b : b > e ? b - count : at - 1;
  return { a: na, b: nb };
}

/**
 * A reference rectangle after an axis op (the same object when unchanged). Row ops never touch A:C, column ops never
 * 2:4. A range that comes to span the whole axis is written like Excel writes it (A5:XFD5 -> 5:5, C1:C1048576 -> C:C).
 */
export function shiftArea(area: FxArea, op: AxisOp): FxArea | ShiftBlock {
  const rows = op.axis === 'row';
  if (op.count === 0 || area.kind === (rows ? 'cols' : 'rows')) return area;
  const a = rows ? area.r0 : area.c0;
  const b = area.kind === 'cell' ? a : rows ? area.r1 : area.c1;
  const max = axisMax(op);
  const res = shiftInterval(a, b, op, max, area.kind !== 'cell');
  if (res === 'deleted') return shiftBlock('ref', fxAreaText(area));
  if (res === 'offSheet') return shiftBlock('offSheet', fxAreaText(area));
  if (res.a === a && res.b === b) return area;
  const next: FxArea = rows ? { ...area, r0: res.a, r1: res.b } : { ...area, c0: res.a, c1: res.b };
  if (!rows && res.a === 0 && res.b === max - 1 && (area.kind === 'cols' || (area.r0 === 0 && area.r1 === MAX_ROWS - 1))) {
    // Excel writes a range that comes to cover the whole sheet as $1:$1048576 (oracle: D!B:XFD minus column A).
    return { kind: 'rows', r0: 0, r1: MAX_ROWS - 1, c0: 0, c1: max - 1, $r0: true, $r1: true, $c0: false, $c1: false };
  }
  if (area.kind === 'area' && res.a === 0 && res.b === max - 1) {
    return rows ? { ...next, kind: 'cols', $r0: false, $r1: false } : { ...next, kind: 'rows', $c0: false, $c1: false };
  }
  return next;
}

/** A cell after an axis op on its sheet: null = deleted; pushed past the grid end = 'offSheet' block. */
export function shiftPos(r: number, c: number, op: AxisOp): { r: number; c: number } | null | ShiftBlock {
  const rows = op.axis === 'row';
  const x = rows ? r : c;
  const res = shiftInterval(x, x, op, axisMax(op), false);
  if (res === 'deleted') return null;
  if (res === 'offSheet') return shiftBlock('offSheet', `${indexToCol(c)}${r + 1}`);
  return rows ? { r: res.a, c } : { r, c: res.a };
}

/** A range on the op sheet after an axis op: null = fully deleted; the same object when unchanged. */
export function shiftRange(g: Range, op: AxisOp): Range | null | ShiftBlock {
  const rows = op.axis === 'row';
  const a = rows ? g.r0 : g.c0;
  const b = rows ? g.r1 : g.c1;
  const res = shiftInterval(a, b, op, axisMax(op));
  if (res === 'deleted') return null;
  if (res === 'offSheet') return shiftBlock('offSheet', shiftRangeText(g));
  if (res.a === a && res.b === b) return g;
  return rows ? { ...g, r0: res.a, r1: res.b } : { ...g, c0: res.a, c1: res.b };
}

/** The sheet a reference points at (no prefix = the host); null for references that never move (external, 3D). */
function refTargetSheet(prefix: FxPrefix | null, host: string): string | null {
  if (!prefix) return host;
  if (prefix.book !== null || prefix.sheet2 !== null) return null;
  return prefix.sheet1;
}

/** Row op fast path: no number in the text is past row `at` (1-based), so no reference can move (letters never do on row ops). */
function rowsAllBefore(text: string, at: number): boolean {
  let n = 0;
  let digits = 0;
  for (let i = 0; i <= text.length; i++) {
    const d = i < text.length ? text.charCodeAt(i) - 48 : -1;
    if (d >= 0 && d <= 9) {
      n = n * 10 + d;
      digits++;
    } else if (digits) {
      if (digits > 7 || n > at) return false;
      n = 0;
      digits = 0;
    }
  }
  return true;
}

function finishFormula(text: string, out: string, changed: boolean): FormulaResult {
  if (!changed || out === text) return { text, changed: false };
  if (out.length > FX_MAX_FORMULA_CHARS) return shiftBlock('tooLong', out);
  return { text: out, changed: true };
}

/** Index range [lo, hi] of a 3D span in a tab order; null when an endpoint is not a sheet of that order. */
function span3d(prefix: FxPrefix, order: readonly string[]): { lo: number; hi: number } | null {
  const i1 = order.findIndex((n) => sameSheetName(prefix.sheet1, n));
  const i2 = order.findIndex((n) => sameSheetName(prefix.sheet2, n));
  return i1 < 0 || i2 < 0 ? null : { lo: Math.min(i1, i2), hi: Math.max(i1, i2) };
}

/** Sheet delete / move: block when the sheets a 3D reference spans would change (endpoint or member deleted, moved in or out). */
function span3dBlock(op: Extract<RefOp, { kind: 'sheetDelete' | 'sheetMove' }>, prefix: FxPrefix, detail: string): ShiftBlock | null {
  if (op.kind === 'sheetDelete') {
    const s = span3d(prefix, op.order);
    const d = op.order.findIndex((n) => sameSheetName(op.sheet, n));
    return !s || (d >= s.lo && d <= s.hi) ? shiftBlock('sheet3d', detail) : null;
  }
  const a = span3d(prefix, op.before);
  const b = span3d(prefix, op.after);
  if (!a || !b) return shiftBlock('sheet3d', detail);
  const members = (order: readonly string[], s: { lo: number; hi: number }) =>
    order.slice(s.lo, s.hi + 1).map((n) => n.toLowerCase()).sort().join('\u0000');
  return members(op.before, a) === members(op.after, b) ? null : shiftBlock('sheet3d', detail);
}

const FX_LEADING_BINARY_RE = /^(?:[*/^&=<>:,!]|<=|>=|<>)$/;
const FX_STRING_RE = /^"(?:[^"]|"")*"$/;

/**
 * The first token of broken syntax that fx reads without an UNKNOWN token ('=A5:', '=D!!A5', '=!A5', '=#REF!A5',
 * '=((A5)', '=SUM(A5)"'), or null. Excel never writes such text; the shifter blocks it ('unreadable', §5.5) instead
 * of moving the references in it.
 */
function fxBrokenToken(text: string, tokens: readonly FxToken[]): FxToken | null {
  let depth = 0;
  let prev: FxToken | null = null; // the previous token that is not white space
  for (const t of tokens) {
    const type = t.type;
    if (type === FX_TOKEN.WHITESPACE || type === FX_TOKEN.NEWLINE || type === FX_TOKEN.FX_PREFIX) continue;
    if (type === FX_TOKEN.CONTEXT || type === FX_TOKEN.CONTEXT_QUOTE) return t; // a prefix fx could not join to a reference
    if (type === FX_TOKEN.STRING && !FX_STRING_RE.test(text.slice(t.start, t.end))) return t;
    if (type === FX_TOKEN.OPERATOR) {
      const v = text.slice(t.start, t.end);
      if (v === '!' || (!prev && FX_LEADING_BINARY_RE.test(v))) return t;
      if (v === '(') depth++;
      else if (v === ')' && --depth < 0) return t;
    }
    if ((type === 'REF' || type === 'NAME') && prev && prev.type === FX_TOKEN.ERROR && prev.end === t.start) return t;
    prev = t;
  }
  if (!prev) return null;
  if (depth !== 0) return prev;
  if (prev.type === FX_TOKEN.OPERATOR && !/^[)%}#]$/.test(text.slice(prev.start, prev.end))) return prev;
  return null;
}

/** fxTokenize, or an 'unreadable' block when the text has an UNKNOWN token or broken syntax (fxBrokenToken). */
function shiftTokens(text: string): FxToken[] | ShiftBlock {
  const tokens = fxTokenize(text);
  const unknown = tokens.find((t) => t.type === 'UNKNOWN');
  const bad = unknown ?? fxBrokenToken(text, tokens);
  return bad ? shiftBlock('unreadable', text.slice(bad.start, bad.end)) : tokens;
}

/** New text of one token (null = keep its text). */
function rewriteToken(text: string, t: FxToken, op: RefOp, hostSheet: string): string | null | ShiftBlock {
  if (t.type !== 'REF' && t.type !== 'NAME' && t.type !== 'STRUCT' && t.type !== 'ERR' && t.type !== 'UNKNOWN') return null;
  const own = text.slice(t.start, t.end);
  if (t.type === 'UNKNOWN') {
    // fx could not read it: it may hold a reference to the op sheet.
    if (op.kind === 'axis') return sameSheetName(hostSheet, op.sheet) || text.includes('!') ? shiftBlock('unreadable', own) : null;
    // SPEC §3.2: the unreadable part may sit next to the prefix it belongs to ('D!R[1]C[1]'), so test the whole text.
    if (op.kind === 'rename') return text.toLowerCase().includes(op.from.toLowerCase()) ? shiftBlock('unreadable', own) : null;
    return shiftBlock('unreadable', own);
  }
  const prefix = t.ref ? t.ref.prefix : t.prefix ?? null;
  if (op.kind === 'axis') {
    // Names, tables and #REF! never move; their own definitions are sites of their own.
    if (!t.ref) return null;
    const target = refTargetSheet(prefix, hostSheet);
    if (target === null || !sameSheetName(target, op.sheet)) return null;
    const area = shiftArea(t.ref, op);
    if (isShiftBlock(area)) return shiftBlock(area.block, own);
    return area === t.ref ? null : fxEmitRef(text, t, { area });
  }
  if (!prefix || prefix.book !== null) return null; // external references never change
  if (op.kind === 'rename') {
    const first = sameSheetName(prefix.sheet1, op.from);
    const last = sameSheetName(prefix.sheet2, op.from);
    if (!first && !last) return null;
    if (!op.to) return shiftBlock('unreadable', own);
    const next: FxPrefix = { quoted: false, book: null, sheet1: first ? op.to : prefix.sheet1, sheet2: last ? op.to : prefix.sheet2 };
    if (t.ref) return fxEmitRef(text, t, { prefix: next });
    // NAME / STRUCT: prefix ends at its '!'; ERR = prefix + '!' + '#REF!'
    const cut = t.type === 'ERR' ? own.length - 5 : fxPrefixEnd(own) + 1;
    return fxPrefixText(next) + own.slice(cut);
  }
  if (prefix.sheet2 !== null) return span3dBlock(op, prefix, own);
  if (op.kind === 'sheetDelete' && sameSheetName(prefix.sheet1, op.sheet)) return shiftBlock('sheetInUse', own);
  return null;
}

/**
 * A cell formula (with or without '=') after an op. Axis: references to the op sheet (no prefix = the host sheet)
 * follow the interval rule, 3D and external references never move. Rename: every prefix naming the sheet (3D ends
 * too) gets the new name, quoted only when Excel would. Sheet delete: a reference to the deleted sheet or a changed
 * 3D span blocks; move: a changed 3D span blocks. Strings, INDIRECT text, names and table references never change.
 * Fast paths (no tokenizing): count 0; another sheet's formula without '!'; a row op below every number of the text.
 */
export function rewriteFormula(text: string, op: RefOp, host: FormulaHost): FormulaResult {
  if (op.kind === 'axis') {
    if (op.count === 0 || (!sameSheetName(host.sheet, op.sheet) && !text.includes('!'))) return { text, changed: false };
    if (op.axis === 'row' && rowsAllBefore(text, op.at)) return { text, changed: false };
  } else if (!text.includes('!') || (op.kind === 'rename' && op.from === op.to)) {
    return { text, changed: false };
  }
  let out = '';
  let last = 0; // text before `last` is in `out`
  let tokens = fxPlainRefs(text);
  if (!tokens) {
    tokens = fxTokenize(text);
    const bad = fxBrokenToken(text, tokens);
    if (bad) {
      const unknown = tokens.find((t) => t.type === 'UNKNOWN');
      // An UNKNOWN token keeps its own rules (rewriteToken: another sheet without '!' or a rename of another name passes).
      if (!unknown) return shiftBlock('unreadable', text.slice(bad.start, bad.end));
    }
  }
  for (const t of tokens) {
    const next = rewriteToken(text, t, op, host.sheet);
    if (next === null) continue;
    if (typeof next !== 'string') return next;
    out += text.slice(last, t.start) + next;
    last = t.end;
  }
  return last ? finishFormula(text, out + text.slice(last), true) : { text, changed: false };
}

/** Characters that end a word and are never part of a reference in a plain formula: + - * / ^ & = < > % ( ) , and space. */
function plainOperator(ch: number): boolean {
  return ch === 32 || (ch >= 37 && ch <= 47 && ch !== 39 && ch !== 46) || (ch >= 60 && ch <= 62) || ch === 94;
}

/** fxFastEnd on text[i, j) without a slice or a regex: { r, c, $r, $c } or null. */
function plainEnd(text: string, i: number, j: number): { r: number; c: number; $r: boolean; $c: boolean } | null {
  let k = i;
  const $c = text.charCodeAt(k) === 36;
  if ($c) k++;
  let c = 0;
  const c0 = k;
  for (let ch = text.charCodeAt(k) | 32; k < j && ch >= 97 && ch <= 122; ch = text.charCodeAt(++k) | 32) c = c * 26 + ch - 96;
  if (k === c0 || k - c0 > 3 || c > MAX_COLS) return null;
  const $r = text.charCodeAt(k) === 36;
  if ($r) k++;
  const r0 = k;
  let r = 0;
  for (let ch = text.charCodeAt(k); k < j && ch >= 48 && ch <= 57; ch = text.charCodeAt(++k)) r = r * 10 + ch - 48;
  if (k !== j || k === r0 || k - r0 > 7 || text.charCodeAt(r0) === 48 || r > MAX_ROWS) return null;
  return { r: r - 1, c: c - 1, $r, $c };
}

function plainWordChar(ch: number): boolean {
  return (ch >= 48 && ch <= 57) || ((ch | 32) >= 97 && (ch | 32) <= 122) || ch === 36 || ch === 95 || ch === 46;
}

/**
 * Speed (SPEC S1 test 7): the references of a plain formula, read without the fx tokenizer. Plain = cells and ordered
 * areas ('C5', '$C$5:E10'), optionally with a sheet prefix Excel writes without quotes ('Data!C5'), function names
 * directly before '(', numbers without an exponent, "strings", TRUE / FALSE, the operators of plainOperator and spaces.
 * Anything else (names, quoted / 3D / external prefixes, whole rows / columns, ':' chains, '#', '{', '@', newlines)
 * returns null and fx reads the formula. The REF tokens equal fxTokenize's (checked by the shift tests on generated
 * formulas, the samples and the oracle).
 */
export function fxPlainRefs(text: string): FxToken[] | null {
  const n = text.length;
  if (n > FX_MAX_FORMULA_CHARS) return null;
  const out: FxToken[] = [];
  let i = text.charCodeAt(0) === 61 ? 1 : 0; // '='
  // Broken syntax (unbalanced parentheses, a binary operator first, an operator last) goes to fx and fxBrokenToken.
  let depth = 0;
  let last = 0; // the last character that is not a space
  let first = true;
  while (i < n) {
    const ch = text.charCodeAt(i);
    if (ch !== 32) {
      if (first && (ch === 42 || ch === 47 || ch === 94 || ch === 38 || ch === 61 || ch === 60 || ch === 62 || ch === 44)) return null;
      first = false;
      last = ch;
    }
    if (plainOperator(ch)) {
      if (ch === 40) depth++;
      else if (ch === 41 && --depth < 0) return null;
      i++;
      continue;
    }
    if (ch >= 48 && ch <= 57) {
      // a number: digits, optionally '.' and digits; a letter, '$', '_' or '.' right after it is not plain (1E5, 1.)
      let j = i + 1;
      while (j < n && text.charCodeAt(j) >= 48 && text.charCodeAt(j) <= 57) j++;
      if (j < n && text.charCodeAt(j) === 46) {
        j++;
        const d = j;
        while (j < n && text.charCodeAt(j) >= 48 && text.charCodeAt(j) <= 57) j++;
        if (j === d) return null;
      }
      if (j < n && !plainOperator(text.charCodeAt(j))) return null;
      i = j;
      continue;
    }
    if (ch === 34) {
      // a string: "" inside it is one quote; it must be closed
      let j = i + 1;
      for (;;) {
        const q = text.indexOf('"', j);
        if (q < 0) return null;
        if (text.charCodeAt(q + 1) !== 34) {
          j = q + 1;
          break;
        }
        j = q + 2;
      }
      if (j < n && !plainOperator(text.charCodeAt(j))) return null;
      i = j;
      continue;
    }
    if (!plainWordChar(ch)) return null;
    let j = i + 1;
    while (j < n && plainWordChar(text.charCodeAt(j))) j++;
    if (j < n && text.charCodeAt(j) === 40) {
      // a function name ('(' right after it): a letter or '_', then letters, digits, '_', '.'
      if (ch === 36 || ch === 46 || (ch >= 48 && ch <= 57)) return null;
      for (let k = i + 1; k < j; k++) if (text.charCodeAt(k) === 36) return null;
      i = j;
      continue;
    }
    let prefix: FxPrefix | null = null;
    let bodyStart = i;
    if (j < n && text.charCodeAt(j) === 33) {
      // a sheet prefix Excel writes without quotes ('Data!'), then the reference
      const word = text.slice(i, j);
      if (ch === 36 || ch === 46 || word.includes('$') || sheetNeedsQuotes(word)) return null;
      prefix = { quoted: false, book: null, sheet1: word, sheet2: null };
      bodyStart = j + 1;
      j = bodyStart;
      while (j < n && plainWordChar(text.charCodeAt(j))) j++;
    } else if (j - i <= 5 && /^(?:TRUE|FALSE)$/i.test(text.slice(i, j))) {
      if (j < n && !plainOperator(text.charCodeAt(j))) return null;
      i = j;
      continue;
    }
    const a = plainEnd(text, bodyStart, j);
    if (!a) return null;
    let end = j;
    let b = a;
    if (j < n && text.charCodeAt(j) === 58) {
      end = j + 1;
      while (end < n && plainWordChar(text.charCodeAt(end))) end++;
      const e = plainEnd(text, j + 1, end);
      if (!e || e.r < a.r || e.c < a.c) return null;
      b = e;
    }
    if (end < n && (!plainOperator(text.charCodeAt(end)) || text.charCodeAt(end) === 40)) return null;
    const ref: FxRef = {
      kind: b === a ? 'cell' : 'area', r0: a.r, c0: a.c, r1: b.r, c1: b.c, $r0: a.$r, $c0: a.$c, $r1: b.$r, $c1: b.$c,
      prefix, spill: false, bodyStart,
    };
    out.push({ type: 'REF', start: i, end, ref });
    i = end;
    last = text.charCodeAt(end - 1);
  }
  if (depth !== 0 || (plainOperator(last) && last !== 41 && last !== 37 && last !== 32)) return null;
  return out;
}

/** = rewriteFormula with a rename. */
export function renameInFormula(text: string, from: string, to: string): FormulaResult {
  return rewriteFormula(text, { kind: 'rename', from, to }, { sheet: '', r: 0, c: 0 });
}

/** Sheet delete / move: the first 3D reference whose span would change, or null. */
export function sheetSpanChange(op: Extract<RefOp, { kind: 'sheetDelete' | 'sheetMove' }>, text: string): ShiftBlock | null {
  if (!text.includes('!')) return null;
  for (const t of fxTokenize(text)) {
    const own = text.slice(t.start, t.end);
    if (t.type === 'UNKNOWN') return shiftBlock('unreadable', own);
    const prefix = t.ref ? t.ref.prefix : t.prefix ?? null;
    if (!prefix || prefix.book !== null || prefix.sheet2 === null) continue;
    const block = span3dBlock(op, prefix, own);
    if (block) return block;
  }
  return null;
}

/**
 * The formula of a cell (dr, dc) away from the cell that holds `text`: relative parts move, `$` parts stay (how a
 * shared formula clone or a copied / sorted formula is derived). `onlyUnprefixed` (sort): references with a sheet
 * prefix stay. A part moved off the grid blocks ('ref'; Excel shows #REF!).
 */
export function fxTranslate(text: string, dr: number, dc: number, o?: { onlyUnprefixed?: boolean }): FormulaResult {
  if ((!dr && !dc) || !text) return { text, changed: false };
  const tokens = shiftTokens(text);
  if (isShiftBlock(tokens)) return tokens;
  let out = '';
  let changed = false;
  for (const t of tokens) {
    const own = text.slice(t.start, t.end);
    const a = t.ref;
    if (t.type !== 'REF' || !a || (o?.onlyUnprefixed && a.prefix)) {
      out += own;
      continue;
    }
    const next: FxArea = { kind: a.kind, r0: a.r0, c0: a.c0, r1: a.r1, c1: a.c1, $r0: a.$r0, $c0: a.$c0, $r1: a.$r1, $c1: a.$c1 };
    if (a.kind !== 'cols') {
      if (!a.$r0) next.r0 += dr;
      if (!a.$r1) next.r1 += dr;
    }
    if (a.kind !== 'rows') {
      if (!a.$c0) next.c0 += dc;
      if (!a.$c1) next.c1 += dc;
    }
    if (Math.min(next.r0, next.r1, next.c0, next.c1) < 0 || Math.max(next.r0, next.r1) >= MAX_ROWS || Math.max(next.c0, next.c1) >= MAX_COLS) {
      return shiftBlock('ref', own);
    }
    if (sameArea(next, a)) out += own;
    else {
      out += fxEmitRef(text, t, { area: next });
      changed = true;
    }
  }
  return finishFormula(text, out, changed);
}

/**
 * A shared formula group (master + clones on `sheet`) after an op: each surviving cell is expanded (fxTranslate),
 * rewritten (rewriteFormula) and compared with the translation of the new master. The group stays shared only when
 * every cell matches and the op is not an insert strictly inside the group's range (then each cell is written out).
 */
export function shiftSharedGroup(
  master: { text: string; r: number; c: number; ref: Range },
  clones: readonly { r: number; c: number }[],
  op: RefOp,
  sheet: string,
): SharedGroupResult | ShiftBlock {
  const cells = [{ r: master.r, c: master.c }, ...clones];
  const moves = op.kind === 'axis' && sameSheetName(sheet, op.sheet);
  const at: ({ r: number; c: number } | null)[] = [];
  const texts: (string | null)[] = [];
  for (let i = 0; i < cells.length; i++) {
    const p = cells[i];
    let q: { r: number; c: number } | null = p;
    if (moves && op.kind === 'axis') {
      const s = shiftPos(p.r, p.c, op);
      if (isShiftBlock(s)) return s;
      q = s;
    }
    at.push(q);
    if (q === null) {
      texts.push(null); // a deleted cell's formula does not matter
      continue;
    }
    const own = i === 0 ? master.text : fxTranslate(master.text, p.r - master.r, p.c - master.c);
    if (typeof own !== 'string' && isShiftBlock(own)) return own;
    const res = rewriteFormula(typeof own === 'string' ? own : own.text, op, { sheet, r: p.r, c: p.c });
    if (isShiftBlock(res)) return res;
    texts.push(res.text);
  }
  let m = -1;
  let box: Range | null = null;
  for (let i = 0; i < at.length; i++) {
    const p = at[i];
    if (!p) continue;
    const best = m >= 0 ? at[m] : null;
    if (!best || p.r < best.r || (p.r === best.r && p.c < best.c)) m = i;
    box = box
      ? { r0: Math.min(box.r0, p.r), c0: Math.min(box.c0, p.c), r1: Math.max(box.r1, p.r), c1: Math.max(box.c1, p.c) }
      : { r0: p.r, c0: p.c, r1: p.r, c1: p.c };
  }
  if (m < 0) return { at, masterAt: null, master: '', ref: null, keepShared: false };
  const mp = at[m] as { r: number; c: number };
  const mt = texts[m] as string;
  let keep = true;
  if (moves && op.kind === 'axis' && op.insert) {
    const rows = op.axis === 'row';
    const lo = rows ? master.ref.r0 : master.ref.c0;
    const hi = rows ? master.ref.r1 : master.ref.c1;
    if (lo < op.at && op.at <= hi) keep = false;
  }
  for (let i = 0; keep && i < at.length; i++) {
    const p = at[i];
    if (!p || i === m) continue;
    const tr = fxTranslate(mt, p.r - mp.r, p.c - mp.c);
    if (isShiftBlock(tr) || tr.text !== texts[i]) keep = false;
  }
  if (keep) return { at, masterAt: mp, master: mt, ref: box, keepShared: true };
  const written = new Map<number, string>();
  texts.forEach((s, i) => {
    if (s !== null) written.set(i, s);
  });
  return { at, masterAt: mp, master: mt, ref: box, keepShared: false, written };
}

/** An array (CSE) or spill range: an insert strictly inside it or a delete that cuts it partly blocks ('cut'); fully deleted = null. */
export function shiftArrayRef(ref: Range, op: AxisOp): Range | null | ShiftBlock {
  if (op.count === 0) return ref;
  const rows = op.axis === 'row';
  const lo = rows ? ref.r0 : ref.c0;
  const hi = rows ? ref.r1 : ref.c1;
  const e = op.at + op.count - 1;
  const cut = op.insert ? lo < op.at && op.at <= hi : !(e < lo || op.at > hi) && !(op.at <= lo && e >= hi);
  return cut ? shiftBlock('cut', shiftRangeText(ref)) : shiftRange(ref, op);
}

/**
 * Excel re-creates, splits or re-anchors a CF / DV rule with a range over the whole op axis (C:C on a row op, A7:XFD7 on
 * a column op), often adding #REF! rules (oracle review#0, full#0..#11): such ops block ('uneven').
 */
function wholeAxisRange(g: Range, op: AxisOp): boolean {
  return op.axis === 'row' ? g.r0 === 0 && g.r1 === MAX_ROWS - 1 : g.c0 === 0 && g.c1 === MAX_COLS - 1;
}

/**
 * A CF / DV sqref (space-separated) after an axis op on its sheet: deleted parts dropped ('' = all gone), unchanged
 * parts keep their text. A part over the whole op axis blocks ('uneven', see wholeAxisRange).
 */
export function shiftSqref(sqref: string, op: AxisOp): string | ShiftBlock {
  if (op.count === 0) return sqref;
  const out: string[] = [];
  let changed = false;
  for (const part of sqref.split(/\s+/)) {
    if (!part) continue;
    const g = decodeRange(part);
    if (!g) return shiftBlock('unreadable', part);
    if (wholeAxisRange(g, op)) return shiftBlock('uneven', part);
    const n = shiftRange(g, op);
    if (isShiftBlock(n)) return n;
    if (n !== null && n.r0 === g.r0 && n.c0 === g.c0 && n.r1 === g.r1 && n.c1 === g.c1) out.push(part);
    else {
      changed = true;
      if (n !== null) out.push(shiftRangeText(n));
    }
  }
  return changed ? out.join(' ') : sqref;
}

/** One reference's ends on the op axis for an anchored (CF / DV) formula: new [a, b] or a block. */
function anchoredEnds(
  ref: FxRef,
  op: AxisOp,
  sqref: readonly Range[],
  anchor: number,
  newAnchor: number,
  moves: boolean,
): { a: number; b: number } | ShiftBlock {
  const rows = op.axis === 'row';
  const max = axisMax(op);
  const cellKind = ref.kind === 'cell';
  const a = rows ? ref.r0 : ref.c0;
  const b = cellKind ? a : rows ? ref.r1 : ref.c1;
  const $a = rows ? ref.$r0 : ref.$c0;
  const $b = cellKind ? $a : rows ? ref.$r1 : ref.$c1;
  const da = a - anchor;
  const db = b - anchor;
  // Every host h of the sqref has its own targets h + d. Shift is linear between the band edges, so testing each
  // range's ends and the hosts next to the band edges (for the host and for its targets) covers every host.
  const hosts = new Set<number>();
  const edges = op.insert ? [op.at] : [op.at, op.at + op.count];
  for (const g of sqref) {
    const lo = rows ? g.r0 : g.c0;
    const hi = rows ? g.r1 : g.c1;
    const add = (h: number) => {
      if (h >= lo && h <= hi) hosts.add(h);
    };
    add(lo);
    add(hi);
    for (const p of edges) for (const d of [0, da, db]) {
      add(p - d - 1);
      add(p - d);
    }
  }
  let first: { a: number; b: number } | null = null;
  for (const h of hosts) {
    let h2 = h;
    if (moves) {
      const s = shiftInterval(h, h, op, max);
      if (typeof s === 'string') continue; // the host itself is deleted / pushed off
      h2 = s.a;
    }
    const ta = $a ? a : h + da;
    const tb = $b ? b : h + db;
    // Excel wraps a relative reference around the grid edge; such rules are not moved.
    if (ta < 0 || tb < 0 || ta >= max || tb >= max || ta > tb) return shiftBlock('uneven', '');
    const res = shiftInterval(ta, tb, op, max, !cellKind);
    if (res === 'deleted') return shiftBlock('ref', '');
    if (res === 'offSheet') return shiftBlock('offSheet', '');
    const v = { a: $a ? res.a : res.a - h2, b: $b ? res.b : res.b - h2 };
    if (!first) first = v;
    else if (first.a !== v.a || first.b !== v.b) return shiftBlock('uneven', ''); // Excel splits the rule
  }
  if (!first) return { a, b };
  const na = $a ? first.a : newAnchor + first.a;
  const nb = $b ? first.b : newAnchor + first.b;
  if (na < 0 || nb < 0 || na >= max || nb >= max) return shiftBlock('offSheet', '');
  return { a: na, b: nb };
}

/**
 * A CF / DV formula after an op. The formula is written for the top-left cell of the sqref (the anchor); each cell of
 * the sqref reads its relative references from its own position. After an axis op the rule stays one formula only if
 * every surviving cell keeps the same offset to its targets (§3.4): otherwise Excel splits the rule → 'uneven'; a
 * target in a deleted band → 'ref'. The text is written for the new anchor. A rule whose cells are all deleted is
 * returned unchanged (the caller drops it: shiftSqref gave '').
 */
export function shiftAnchoredFormula(text: string, sqref: readonly Range[], op: RefOp, sheet: string): FormulaResult {
  if (!sqref.length) return { text, changed: false };
  const top = { r: Math.min(...sqref.map((g) => g.r0)), c: Math.min(...sqref.map((g) => g.c0)) };
  if (op.kind !== 'axis') return rewriteFormula(text, op, { sheet, ...top });
  if (op.count === 0 || (!sameSheetName(sheet, op.sheet) && !text.includes('!'))) return { text, changed: false };
  const moves = sameSheetName(sheet, op.sheet);
  const rows = op.axis === 'row';
  let next: readonly Range[] = sqref;
  if (moves) {
    const kept: Range[] = [];
    for (const g of sqref) {
      if (wholeAxisRange(g, op)) return shiftBlock('uneven', shiftRangeText(g));
      const n = shiftRange(g, op);
      if (isShiftBlock(n)) return n;
      if (n) kept.push(n);
    }
    if (!kept.length) return { text, changed: false };
    next = kept;
  }
  const newTop = { r: Math.min(...next.map((g) => g.r0)), c: Math.min(...next.map((g) => g.c0)) };
  // On the other axis nothing moves, but the anchor does when a whole range of the sqref is deleted.
  const dOther = rows ? newTop.c - top.c : newTop.r - top.r;
  const tokens = shiftTokens(text);
  if (isShiftBlock(tokens)) return tokens;
  let out = '';
  let changed = false;
  for (const t of tokens) {
    const own = text.slice(t.start, t.end);
    const ref = t.ref;
    if (t.type !== 'REF' || !ref) {
      out += own;
      continue;
    }
    const area: FxArea = { kind: ref.kind, r0: ref.r0, c0: ref.c0, r1: ref.r1, c1: ref.c1, $r0: ref.$r0, $c0: ref.$c0, $r1: ref.$r1, $c1: ref.$c1 };
    if (dOther && ref.kind !== (rows ? 'rows' : 'cols')) {
      if (rows) {
        if (!ref.$c0) area.c0 += dOther;
        if (!ref.$c1) area.c1 += dOther;
      } else {
        if (!ref.$r0) area.r0 += dOther;
        if (!ref.$r1) area.r1 += dOther;
      }
      if (Math.min(area.r0, area.c0, area.r1, area.c1) < 0 || Math.max(area.r0, area.r1) >= MAX_ROWS || Math.max(area.c0, area.c1) >= MAX_COLS) {
        return shiftBlock('offSheet', own);
      }
    }
    const target = refTargetSheet(ref.prefix, sheet);
    if (target !== null && sameSheetName(target, op.sheet) && ref.kind !== (rows ? 'cols' : 'rows')) {
      const ends = anchoredEnds(ref, op, sqref, rows ? top.r : top.c, rows ? newTop.r : newTop.c, moves);
      if (isShiftBlock(ends)) return shiftBlock(ends.block, own);
      if (rows) [area.r0, area.r1] = [ends.a, ref.kind === 'cell' ? ends.a : ends.b];
      else [area.c0, area.c1] = [ends.a, ref.kind === 'cell' ? ends.a : ends.b];
    }
    if (sameArea(area, ref)) out += own;
    else {
      out += fxEmitRef(text, t, { area });
      changed = true;
    }
  }
  return finishFormula(text, out, changed);
}

/**
 * A defined name's formula after an op. Axis: only the `$` parts of references to the op sheet move; relative parts
 * stay (Excel); an absolute part that would be deleted blocks ('ref'; in a reference with relative parts each absolute
 * end counts on its own). A reference without a sheet prefix in a name depends on the active sheet: it blocks
 * ('unreadable'). Rename / sheet delete / move: as rewriteFormula.
 */
export function shiftName(text: string, op: RefOp, localSheet: string | null): FormulaResult {
  if (op.kind !== 'axis') return rewriteFormula(text, op, { sheet: localSheet ?? '', r: 0, c: 0 });
  if (op.count === 0 || !text) return { text, changed: false };
  const rows = op.axis === 'row';
  const tokens = shiftTokens(text);
  if (isShiftBlock(tokens)) return tokens;
  let out = '';
  let changed = false;
  for (const t of tokens) {
    const own = text.slice(t.start, t.end);
    const ref = t.ref;
    if (t.type !== 'REF' || !ref) {
      out += own;
      continue;
    }
    if (!ref.prefix) return shiftBlock('unreadable', own);
    const target = refTargetSheet(ref.prefix, '');
    const cellKind = ref.kind === 'cell';
    const $a = rows ? ref.$r0 : ref.$c0;
    const $b = cellKind ? $a : rows ? ref.$r1 : ref.$c1;
    if (target === null || !sameSheetName(target, op.sheet) || ref.kind === (rows ? 'cols' : 'rows') || (!$a && !$b)) {
      out += own;
      continue;
    }
    const a = rows ? ref.r0 : ref.c0;
    const b = cellKind ? a : rows ? ref.r1 : ref.c1;
    let na = a;
    let nb = b;
    const allAbs = ref.kind === 'area' ? ref.$r0 && ref.$r1 && ref.$c0 && ref.$c1 : $a && $b;
    if (allAbs && !cellKind) {
      const res = shiftInterval(a, b, op, axisMax(op), true);
      if (res === 'deleted') return shiftBlock('ref', own);
      if (res === 'offSheet') return shiftBlock('offSheet', own);
      [na, nb] = [res.a, res.b];
    } else {
      // A reference with relative parts: Excel moves each absolute end on its own, and one in a deleted band is
      // #REF! (oracle: D!$C5:$E$10 minus column C or row 10 -> #REF!, while D!$C$5:$E$10 shrinks).
      for (const end of cellKind ? [0] : [0, 1]) {
        if (!(end === 0 ? $a : $b)) continue;
        const p = shiftInterval(end === 0 ? a : b, end === 0 ? a : b, op, axisMax(op), false);
        if (p === 'deleted') return shiftBlock('ref', own);
        if (p === 'offSheet') return shiftBlock('offSheet', own);
        if (end === 0) na = p.a;
        else nb = p.a;
      }
      if (cellKind) nb = na;
    }
    if (na === a && nb === b) {
      out += own;
      continue;
    }
    const area: FxArea = { kind: ref.kind, r0: ref.r0, c0: ref.c0, r1: ref.r1, c1: ref.c1, $r0: ref.$r0, $c0: ref.$c0, $r1: ref.$r1, $c1: ref.$c1 };
    if (rows) [area.r0, area.r1] = [na, nb];
    else [area.c0, area.c1] = [na, nb];
    out += fxEmitRef(text, t, { area });
    changed = true;
  }
  return finishFormula(text, out, changed);
}

/** A merged range after an axis op: grows / shrinks / moves; null = dropped (fully deleted or one cell left). */
export function shiftMerge(g: Range, op: AxisOp): Range | null | ShiftBlock {
  const n = shiftRange(g, op);
  if (n === null || isShiftBlock(n)) return n;
  return n.r0 === n.r1 && n.c0 === n.c1 ? null : n;
}

/**
 * An autoFilter range and its filtered columns (`filterCols` = colId, relative to ref.c0) after an axis op. A deleted
 * column that has a filter, a deleted header row or a fully deleted range blocks ('filter'). `colIds`: old -> new colId.
 */
export function shiftAutoFilter(ref: Range, filterCols: readonly number[], op: AxisOp): { ref: Range; colIds: Map<number, number> } | ShiftBlock {
  const n = shiftRange(ref, op);
  if (isShiftBlock(n)) return n;
  // Deleting the header row removes the filter in Excel (oracle): blocked, like a deleted filtered column.
  const headerGone = op.axis === 'row' && !op.insert && op.at <= ref.r0 && ref.r0 <= op.at + op.count - 1;
  if (n === null || headerGone) return shiftBlock('filter', shiftRangeText(ref));
  const colIds = new Map<number, number>();
  for (const id of filterCols) {
    if (op.axis === 'row') {
      colIds.set(id, id);
      continue;
    }
    const s = shiftInterval(ref.c0 + id, ref.c0 + id, op, MAX_COLS);
    if (typeof s === 'string') return shiftBlock('filter', `${shiftRangeText(ref)} column ${id}`);
    colIds.set(id, s.a - n.c0);
  }
  return { ref: n, colIds };
}

/**
 * Frozen pane after an axis op: the frozen band [0, split - 1] follows the interval rule (Excel keeps one frozen row /
 * column when the whole band is deleted); a top-left cell at the split stays at the split, another one moves (a
 * deleted one goes to the band start). Cosmetic: never blocks.
 */
export function shiftPane(
  p: { xSplit: number; ySplit: number; topLeft: { r: number; c: number } },
  op: AxisOp,
): { xSplit: number; ySplit: number; topLeft: { r: number; c: number } } {
  if (op.count === 0) return p;
  const rows = op.axis === 'row';
  const max = axisMax(op);
  const split = rows ? p.ySplit : p.xSplit;
  let nextSplit = split;
  if (split > 0) {
    const s = shiftInterval(0, split - 1, op, max);
    nextSplit = s === 'deleted' ? 1 : s === 'offSheet' ? split : s.b + 1;
  }
  const x = rows ? p.topLeft.r : p.topLeft.c;
  const s = shiftInterval(x, x, op, max, false);
  const nx = split > 0 && x === split ? nextSplit : s === 'deleted' ? Math.min(op.at, max - 1) : s === 'offSheet' ? max - 1 : s.a;
  if (nextSplit === split && nx === x) return p;
  return rows
    ? { xSplit: p.xSplit, ySplit: nextSplit, topLeft: { r: nx, c: p.topLeft.c } }
    : { xSplit: nextSplit, ySplit: p.ySplit, topLeft: { r: p.topLeft.r, c: nx } };
}

/**
 * A drawing anchor after an axis op. twoCellAnchor: both ends follow the interval rule (editAs="oneCell": `from`
 * moves, the size is kept; "absolute": fixed). absoluteAnchor: fixed. oneCellAnchor: blocked until it is checked
 * against Excel (D-074 a). A deleted band that touches the picture blocks ('anchor'; Excel deletes or shrinks it).
 */
export function shiftAnchor(a: DrawingAnchor, op: AxisOp): DrawingAnchor | ShiftBlock {
  if (a.kind === 'absolute' || a.editAs === 'absolute' || op.count === 0) return a;
  if (a.kind === 'oneCell') return shiftBlock('anchor', 'oneCellAnchor');
  const { from, to } = a;
  if (!from || !to) return shiftBlock('anchor', 'twoCellAnchor without from / to');
  const rows = op.axis === 'row';
  const max = axisMax(op);
  const lo = rows ? from.r : from.c;
  const hi = rows ? to.r : to.c;
  // A 'to' corner with offset 0 lies on the boundary after the cell before it, and moves like that cell's end (oracle).
  const hiEnd = (rows ? to.rOff : to.cOff) === 0 && hi > lo ? hi - 1 : hi;
  const where = `${indexToCol(from.c)}${from.r + 1}:${indexToCol(to.c)}${to.r + 1}`;
  if (!op.insert && op.at <= hiEnd && op.at + op.count - 1 >= lo) return shiftBlock('anchor', where);
  const move = (x: number): number | null => {
    const s = shiftInterval(x, x, op, max, false);
    return typeof s === 'string' ? null : s.a;
  };
  const nlo = move(lo);
  const nEnd = nlo === null ? null : a.editAs === 'oneCell' ? hiEnd + (nlo - lo) : move(hiEnd);
  const nhi = nEnd === null ? null : nEnd + (hi - hiEnd);
  if (nlo === null || nhi === null || nhi > max - 1) return shiftBlock('offSheet', where);
  if (nlo === lo && nhi === hi) return a;
  const set = (e: AnchorEnd, v: number): AnchorEnd => (rows ? { ...e, r: v } : { ...e, c: v });
  return { ...a, from: set(from, nlo), to: set(to, nhi) };
}

/**
 * A note's VML box (x:Anchor: left column, offset, top row, offset, right column, offset, bottom row, offset) after
 * its cell moved by (dr, dc): the box moves with the cell and stays inside the grid with its size (Excel oracle).
 */
export function shiftNoteBox(box: readonly number[], dr: number, dc: number): number[] {
  const fit = (lo: number, hi: number, d: number, max: number): [number, number] => {
    let a = lo + d;
    let b = hi + d;
    if (a < 0) [a, b] = [0, b - a];
    if (b > max - 1) [a, b] = [Math.max(0, a - (b - max + 1)), max - 1];
    return [a, b];
  };
  const [c0, c1] = fit(box[0], box[4], dc, MAX_COLS);
  const [r0, r1] = fit(box[2], box[6], dr, MAX_ROWS);
  return [c0, box[1], r0, box[3], c1, box[5], r1, box[7]];
}

/** A table range after an axis op: a table entirely after the op moves, one entirely before it stays; an op that crosses it blocks ('table'). */
export function shiftTable(t: { ref: Range; header: boolean; totals: boolean }, op: AxisOp): Range | ShiftBlock {
  if (op.count === 0) return t.ref;
  const rows = op.axis === 'row';
  const lo = rows ? t.ref.r0 : t.ref.c0;
  const hi = rows ? t.ref.r1 : t.ref.c1;
  if (op.at > hi) return t.ref;
  const after = op.insert ? op.at <= lo : op.at + op.count - 1 < lo;
  const n = after ? shiftRange(t.ref, op) : null;
  return n === null ? shiftBlock('table', shiftRangeText(t.ref)) : n;
}

// ===== NUMBER FORMATS =====

/** Splits a format code into its ';' sections, honouring quotes, escapes and [..]. */
function splitFormatSections(fmt: string): string[] {
  const out: string[] = [];
  let start = 0;
  let quoted = false;
  let bracket = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (quoted) {
      if (ch === '"') quoted = false;
    } else if (bracket) {
      if (ch === ']') bracket = false;
    } else if (ch === '\\' || ch === '_' || ch === '*') {
      i++; // the next character is a literal / padding character
    } else if (ch === '"') {
      quoted = true;
    } else if (ch === '[') {
      bracket = true;
    } else if (ch === ';') {
      out.push(fmt.slice(start, i));
      start = i + 1;
    }
  }
  out.push(fmt.slice(start));
  return out;
}

/** Does the format change how text is displayed (a text section or an '@')? */
function formatAffectsText(fmt: string): boolean {
  const sections = splitFormatSections(fmt);
  if (sections.length >= 4) {
    return true;
  }
  return sections.some((section) => section.replace(/"[^"]*"|\\./g, '').includes('@'));
}

/**
 * Excel "General" for numbers: up to 11 characters (a minus sign not counted), else 6-digit scientific. Digits are
 * rounded half away from zero on the 15-digit decimal value, as Excel does (8238230.9475 -> '8238230.948', where
 * ssf's binary rounding gave '8238230.947'). Below 0.0001 a value is shown in full when 9 decimals hold it exactly
 * ('0.000012345'), else in scientific ('1.23456E-05'; 0.000099999999995 -> '1E-04').
 */
function formatGeneral(value: number): string {
  const abs = Math.abs(value);
  if (Number.isInteger(value) && abs < 1e11) {
    return String(value);
  }
  const dec = toDecimal15(abs);
  if (!dec.digits) {
    return '0';
  }
  const sign = value < 0 ? '-' : '';
  const e = dec.point - 1; // abs = d.ddd x 10^e
  if (e < 11 && (e >= -4 || dec.digits.length - dec.point <= 9)) {
    // 10 significant digits fit (9 decimals below 1); 10 or 11 integer digits leave no room for decimals, and
    // only a value that rounds to 12 integer digits goes scientific.
    const r = roundDecimal(dec, 0, Math.max(0, 9 - Math.max(e, 0)));
    if (r.int.length <= 11) {
      const frac = r.frac.replace(/0+$/, '');
      return `${sign}${r.int || '0'}${frac ? `.${frac}` : ''}`;
    }
  }
  let exp = e;
  let r = roundDecimal(dec, -exp, 5);
  if (r.int.length > 1) {
    exp++; // 9.999995E+20 -> 1E+21
    r = roundDecimal(dec, -exp, 5);
  }
  const frac = r.frac.replace(/0+$/, '');
  return `${sign}${r.int}${frac ? `.${frac}` : ''}E${exp < 0 ? '-' : '+'}${String(Math.abs(exp)).padStart(2, '0')}`;
}

// ----- numeric sections -----
//
// Number sections (everything but dates, times, fractions and text) are laid out
// here rather than by ssf, which loses the sign rules, Excel's 15-digit rounding,
// '?' and '#' decimals, grouping with optional decimals, scientific exponents and
// conditions. Rules were checked against real Excel 16 (fix-A nf-*.js oracle,
// ~3,500 format / value pairs).

/** Smallest normal double: Excel has no denormals and shows them as 0. */
const MIN_NORMAL = 2.2250738585072014e-308;

type DigitPlaceholder = '0' | '#' | '?';

/** One token of a number section; digit placeholders refer to their position in ints / decs / exps. */
type NumToken =
  | { k: 'lit'; v: string } // literal text ("..", \x, '%', [$€-407] currency ...)
  | { k: 'pad'; c: string } // '_x': a blank as wide as x (a space in the text, see FillLayout.pads)
  | { k: 'fill'; c: string } // '*x': x repeated to fill the cell (nothing in the text, see FillLayout)
  | { k: 'int'; i: number }
  | { k: 'dec'; i: number }
  | { k: 'exp'; i: number }
  | { k: 'dot' }
  | { k: 'e' } // the E+ / E- marker
  | { k: 'general' };

/** Collects the CellData.fill layout while a value is formatted (only for formats with a '*' fill). */
interface LayoutOut {
  fill?: FillLayout;
}

interface NumCondition {
  op: '<' | '<=' | '>' | '>=' | '=' | '<>';
  value: number;
}

interface NumSection {
  tokens: NumToken[];
  cond?: NumCondition;
  ints: DigitPlaceholder[];
  decs: DigitPlaceholder[];
  exps: DigitPlaceholder[];
  /** Thousands separators (a comma between integer placeholders). */
  group: boolean;
  /** Power of ten applied before display: +2 per '%', -3 per scaling comma ('0,' or '0.0,,'). */
  shift: number;
  /** Scientific: does the exponent always show its sign (E+) or only when negative (E-)? */
  sci?: { plus: boolean };
  /** Contains the 'General' keyword. */
  general: boolean;
  /** Has a '*x' repeat-to-fill (only the first one counts, as in Excel). */
  fill: boolean;
}

interface NumFormat {
  /** The number sections (1..3; the text section is not included). */
  sections: NumSection[];
  /** Some section has a '*x' fill: values get a FillLayout. */
  fill: boolean;
  /**
   * Per section: can values >= 0 end up there? A section that only ever gets
   * negative values (the 2nd of '0;(0)', or '[<0]..') shows |value| without a
   * minus; any other section shows negative values with a leading '-'.
   */
  signed: boolean[];
}

/** A number as Excel holds it: 15 significant decimal digits (no leading / trailing zeros; '' = 0). */
interface Decimal15 {
  digits: string;
  /** Number of digits before the decimal point (may be <= 0 or exceed digits.length). */
  point: number;
}

function toDecimal15(abs: number): Decimal15 {
  if (!(abs >= MIN_NORMAL) || !Number.isFinite(abs)) {
    return { digits: '', point: 0 };
  }
  const m = /^(\d+)(?:\.(\d*))?(?:e([+-]\d+))?$/.exec(abs.toPrecision(15));
  if (!m) {
    return { digits: '', point: 0 };
  }
  const all = m[1] + (m[2] ?? '');
  const lead = all.length - all.replace(/^0+/, '').length;
  return { digits: all.slice(lead).replace(/0+$/, ''), point: m[1].length + (m[3] ? parseInt(m[3], 10) : 0) - lead };
}

/**
 * Rounds `dec` * 10^shift half away from zero to `decimals` places, in decimal
 * (1.005 -> '1.01', 0.145 * 100 -> '15'). Returns the integer digits ('' for
 * zero) and exactly `decimals` fraction digits.
 */
function roundDecimal(dec: Decimal15, shift: number, decimals: number): { int: string; frac: string } {
  let digits = dec.digits;
  let point = dec.point + shift;
  const keep = point + decimals;
  if (!digits || keep < 0) {
    return { int: '', frac: '0'.repeat(decimals) };
  }
  if (keep < digits.length) {
    const up = digits.charCodeAt(keep) >= 53; // '5'
    digits = digits.slice(0, keep);
    if (up) {
      let i = digits.length - 1;
      while (i >= 0 && digits[i] === '9') i--;
      if (i < 0) {
        digits = `1${'0'.repeat(digits.length)}`;
        point++;
      } else {
        digits = `${digits.slice(0, i)}${String.fromCharCode(digits.charCodeAt(i) + 1)}${'0'.repeat(digits.length - i - 1)}`;
      }
    }
  }
  const int = point > 0 ? digits.slice(0, point).padEnd(point, '0') : '';
  const frac = (point >= 0 ? digits.slice(point) : '0'.repeat(-point) + digits).slice(0, decimals).padEnd(decimals, '0');
  return { int: /^0*$/.test(int) ? '' : int, frac };
}

/**
 * roundDecimal(toDecimal15(abs), shift, decimals) with a cheap float path: while
 * the result has at most 15 digits and the value is not within float noise of a
 * rounding boundary, Math.round gives the same digits.
 */
function roundFixed(abs: number, shift: number, decimals: number): { int: string; frac: string } {
  const scaled = abs * 10 ** (shift + decimals);
  if (scaled < 1e15) {
    const floor = Math.floor(scaled);
    const half = scaled - floor - 0.5;
    if (Math.abs(half) > 1e-9 + scaled * 1e-14) {
      const n = half > 0 ? floor + 1 : floor;
      if (!decimals) {
        return { int: n ? String(n) : '', frac: '' };
      }
      const text = String(n).padStart(decimals + 1, '0');
      const int = text.slice(0, -decimals);
      return { int: int === '0' ? '' : int, frac: text.slice(-decimals) };
    }
  }
  return roundDecimal(toDecimal15(abs), shift, decimals);
}

const NUM_CONDITION_RE = /^(<=|>=|<>|<|>|=)\s*(-?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?)$/;
const NUM_COLOR_RE = /^(?:black|white|red|green|blue|yellow|magenta|cyan|color\s*\d+)$/i;

/** Parses one number section; undefined for anything else (dates, fractions, '@', unknown codes, letters Excel rejects). */
function compileNumberSection(src: string): NumSection | undefined {
  const s: NumSection = { tokens: [], ints: [], decs: [], exps: [], group: false, shift: 0, general: false, fill: false };
  const commas: { at: number; zone: 'int' | 'dec' | 'exp' }[] = [];
  let zone: 'int' | 'dec' | 'exp' = 'int';
  const lit = (v: string): void => {
    const last = s.tokens[s.tokens.length - 1];
    if (last?.k === 'lit') last.v += v;
    else if (v) s.tokens.push({ k: 'lit', v });
  };
  for (let i = 0; i < src.length; ) {
    const ch = src[i];
    switch (ch) {
      case '"': {
        const end = src.indexOf('"', i + 1);
        if (end < 0) return undefined;
        lit(src.slice(i + 1, end));
        i = end + 1;
        break;
      }
      case '\\':
        lit(src[i + 1] ?? '');
        i += 2;
        break;
      case '_': // reserves the width of the next character
        s.tokens.push({ k: 'pad', c: src[i + 1] ?? ' ' });
        i += 2;
        break;
      case '*': // repeats the next character to fill the cell (laid out by the grid: CellData.fill)
        if (!s.fill) s.tokens.push({ k: 'fill', c: src[i + 1] ?? ' ' });
        s.fill = true;
        i += 2;
        break;
      case '[': {
        const end = src.indexOf(']', i);
        if (end < 0) return undefined;
        const body = src.slice(i + 1, end).trim();
        i = end + 1;
        const cond = NUM_CONDITION_RE.exec(body);
        if (cond) {
          s.cond = { op: cond[1] as NumCondition['op'], value: parseFloat(cond[2]) };
        } else if (body.startsWith('$')) {
          lit(body.slice(1).replace(/-[0-9A-Fa-f]*$/, '')); // [$€-407] -> '€', [$-409] -> ''
        } else if (!NUM_COLOR_RE.test(body)) {
          return undefined; // [h] elapsed time, [DBNum1] ...
        }
        break;
      }
      case '0':
      case '#':
      case '?': {
        const list = zone === 'int' ? s.ints : zone === 'dec' ? s.decs : s.exps;
        s.tokens.push({ k: zone, i: list.length });
        list.push(ch);
        i++;
        break;
      }
      case '.':
        if (zone === 'int') {
          s.tokens.push({ k: 'dot' });
          zone = 'dec';
        } else {
          lit('.');
        }
        i++;
        break;
      case ',':
        commas.push({ at: s.tokens.length, zone });
        i++;
        break;
      case '%':
        lit('%');
        s.shift += 2;
        i++;
        break;
      case 'E':
      case 'e':
        if ((src[i + 1] !== '+' && src[i + 1] !== '-') || s.sci) return undefined;
        s.sci = { plus: src[i + 1] === '+' };
        s.tokens.push({ k: 'e' });
        zone = 'exp';
        i += 2;
        break;
      default:
        if (/^general/i.test(src.slice(i, i + 7))) {
          s.tokens.push({ k: 'general' });
          s.general = true;
          i += 7;
          break;
        }
        // Date / time codes (y m d h s, e g b era years) and 'n' do not go with digits; '@' text, '/' fractions. Excel
        // takes any other letter as a literal ('0.0x', '0.0 °C', '#,##0 K'; it escapes them only when it saves).
        if (/[BDEGHMNSYbdeghmnsy@/]/.test(ch)) return undefined;
        lit(ch);
        i++;
        break;
    }
  }
  // A comma followed by more integer placeholders groups thousands; one after the
  // last placeholder of the number scales by 1000.
  for (const comma of commas) {
    const rest = s.tokens.slice(comma.at);
    if (comma.zone === 'int' && rest.some((t) => t.k === 'int')) s.group = true;
    else if (comma.zone !== 'exp' && !rest.some((t) => t.k === 'int' || t.k === 'dec')) s.shift -= 3;
  }
  if (s.general && s.ints.length + s.decs.length + s.exps.length) {
    return undefined;
  }
  return s;
}

/** True when the section holds a '@' text placeholder. */
function isTextSection(section: string): boolean {
  return section.replace(/"[^"]*"|\\.|_.|\*./g, '').includes('@');
}

/**
 * Text through a text section with a '*' fill (`@*-`, `* @`, `_(* @_)`): '@' is the value, quoted / escaped
 * characters are literals, '_x' a padding blank, [colour] / [$€-407] tags as in number sections. The fill character
 * itself is not part of the text; `layout` gets its position (ssf would keep one copy or drop it).
 */
function renderTextSection(section: string, value: string, layout?: LayoutOut): string {
  const fill: FillLayout | undefined = layout ? { at: 0 } : undefined;
  let text = '';
  let filled = false;
  for (let i = 0; i < section.length; ) {
    const ch = section[i];
    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      text += section.slice(i + 1, end < 0 ? section.length : end);
      i = end < 0 ? section.length : end + 1;
    } else if (ch === '\\') {
      text += section[i + 1] ?? '';
      i += 2;
    } else if (ch === '_' || ch === '*') {
      if (ch === '_' || !filled) text += layoutToken({ k: ch === '_' ? 'pad' : 'fill', c: section[i + 1] ?? ' ' }, text.length, fill);
      filled ||= ch === '*';
      i += 2;
    } else if (ch === '[') {
      const end = section.indexOf(']', i);
      const body = end < 0 ? '' : section.slice(i + 1, end);
      if (body.startsWith('$')) text += body.slice(1).replace(/-[0-9A-Fa-f]*$/, '');
      i = end < 0 ? section.length : end + 1;
    } else {
      text += ch === '@' ? value : ch;
      i++;
    }
  }
  if (fill && layout && filled) layout.fill = fill;
  return text;
}

/** Compiles a number format; undefined when a number section is not plain numeric (left to ssf). */
function compileNumberFormat(fmt: string): NumFormat | undefined {
  const raw = splitFormatSections(fmt);
  if (raw.length > 4) {
    return undefined;
  }
  // A last section with '@' (or the 4th) is the text section. A format that is only a text section shows numbers as General.
  const numeric = raw.length === 4 ? raw.slice(0, 3) : isTextSection(raw[raw.length - 1]) ? raw.slice(0, -1) : raw;
  const sections: NumSection[] = [];
  for (const src of numeric.length ? numeric : ['General']) {
    const section = compileNumberSection(src);
    if (!section) return undefined;
    sections.push(section);
  }
  const f: NumFormat = { sections, signed: [], fill: sections.some((section) => section.fill) };
  const probes = [0, 1, 1e300];
  for (const section of sections) {
    const t = section.cond?.value;
    if (t !== undefined) {
      const d = Math.max(1, Math.abs(t)) * 1e-9;
      probes.push(t, t - d, t + d);
    }
  }
  f.signed = sections.map((_, i) => probes.some((p) => p >= 0 && selectNumberSection(f, p) === i));
  return f;
}

function testCondition(c: NumCondition, v: number): boolean {
  switch (c.op) {
    case '<': return v < c.value;
    case '<=': return v <= c.value;
    case '>': return v > c.value;
    case '>=': return v >= c.value;
    case '=': return v === c.value;
    default: return v !== c.value;
  }
}

/** Index of the section that formats `v` (Excel's / ssf's rules, conditions included). */
function selectNumberSection(f: NumFormat, v: number): number {
  const n = f.sections.length;
  const c0 = f.sections[0].cond;
  const c1 = n > 1 ? f.sections[1].cond : undefined;
  if (c0 || c1) {
    if (c0 && testCondition(c0, v)) return 0;
    if (c1 && testCondition(c1, v)) return 1;
    return c0 && c1 ? (n > 2 ? 2 : 0) : n > 1 ? 1 : 0;
  }
  if (v < 0) return n > 1 ? 1 : 0;
  return v === 0 && n > 2 ? 2 : 0;
}

/** `layout` (formats with a '*' fill) receives where the fill and the '_x' paddings are in the returned text. */
function renderNumberFormat(f: NumFormat, value: number, layout?: LayoutOut): string {
  const index = selectNumberSection(f, value);
  const section = f.sections[index];
  const fill: FillLayout | undefined = layout && section.fill ? { at: 0 } : undefined;
  const { text, zero } = renderNumberSection(section, Math.abs(value), fill);
  // Like Excel, a value that displays as zero ('0' for -0.4) gets no minus.
  const minus = value < 0 && f.signed[index] && !zero;
  if (fill && layout) layout.fill = minus ? shiftFillLayout(fill, 1) : fill;
  return minus ? `-${text}` : text;
}

/** The layout of a text with `n` more characters in front of it. */
function shiftFillLayout(fill: FillLayout, n: number): FillLayout {
  return { ...fill, at: fill.at + n, ...(fill.pads ? { pads: fill.pads.map(([at, c]): [number, string] => [at + n, c]) } : {}) };
}

/** Text of a fill / padding token; records its position in `fill` (when given) as the text is built. */
function layoutToken(t: NumToken & { k: 'pad' | 'fill' }, at: number, fill: FillLayout | undefined): string {
  if (t.k === 'fill') {
    if (fill) {
      fill.at = at;
      if (t.c !== ' ') fill.char = t.c;
    }
    return '';
  }
  if (fill) (fill.pads ??= []).push([at, t.c]);
  return ' ';
}

/** Lays out |value| in one section; `zero` = every displayed digit is 0. */
function renderNumberSection(s: NumSection, abs: number, fill?: FillLayout): { text: string; zero: boolean } {
  if (s.general || !(s.ints.length + s.decs.length + s.exps.length)) {
    let text = '';
    for (const t of s.tokens) {
      if (t.k === 'pad' || t.k === 'fill') text += layoutToken(t, text.length, fill);
      else text += t.k === 'lit' ? t.v : t.k === 'general' ? formatGeneral(abs) : '';
    }
    return { text, zero: false };
  }
  let r: { int: string; frac: string };
  let expText = '';
  let zeroMantissa = false;
  if (s.sci) {
    // Scientific: the exponent is a multiple of the number of integer placeholders
    // (##0.0E+0 is engineering notation); a mantissa rounded past them moves up.
    const dec = toDecimal15(abs);
    const m = Math.max(1, s.ints.length);
    let e = 0;
    if (dec.digits) {
      e = Math.floor((dec.point + s.shift - 1) / m) * m;
      r = roundDecimal(dec, s.shift - e, s.decs.length);
      if (r.int.length > m) {
        e += m;
        r = roundDecimal(dec, s.shift - e, s.decs.length);
      }
    } else {
      r = { int: '', frac: '0'.repeat(s.decs.length) };
      zeroMantissa = true; // Excel shows 0 as 000.0E+0 for ##0.0E+0: every placeholder a '0'
    }
    expText = `${e < 0 ? '-' : s.sci.plus ? '+' : ''}${String(Math.abs(e)).padStart(s.exps.length, '0')}`;
  } else {
    r = roundFixed(abs, s.shift, s.decs.length);
  }
  // Integer digits fill the placeholders from the right; extra digits go before the first one.
  const n = s.ints.length;
  const slots = new Array<string>(n);
  for (let j = n - 1, d = r.int.length - 1; j >= 0; j--, d--) {
    const ph = s.ints[j];
    slots[j] = d >= 0 ? r.int[d] : zeroMantissa || ph === '0' ? '0' : ph === '?' ? ' ' : '';
  }
  let lead = r.int.length > n ? r.int.slice(0, r.int.length - n) : '';
  const seps = new Array<string>(n).fill('');
  if (s.group) {
    // Separator every 3 shown digits from the right; next to a '?' blank it is a blank too.
    const units: number[] = []; // lead digit k -> -1 - k, else the slot index
    for (let k = 0; k < lead.length; k++) units.push(-1 - k);
    for (let j = 0; j < n; j++) if (slots[j]) units.push(j);
    const charAt = (u: number): string => (u < 0 ? lead[-1 - u] : slots[u]);
    let grouped = '';
    units.forEach((u, idx) => {
      const sep = idx > 0 && (units.length - idx) % 3 === 0 ? (charAt(units[idx - 1]) === ' ' ? ' ' : ',') : '';
      if (u < 0) grouped += sep + charAt(u);
      else seps[u] = sep;
    });
    lead = grouped;
  }
  // Trailing zero decimals: '#' drops them, '?' turns them into blanks.
  const decChars = r.frac.split('');
  for (let j = decChars.length - 1; j >= 0 && decChars[j] === '0' && s.decs[j] !== '0'; j--) {
    decChars[j] = s.decs[j] === '?' ? ' ' : '';
  }
  let text = '';
  let leadDone = false;
  for (const t of s.tokens) {
    switch (t.k) {
      case 'lit':
        text += t.v;
        break;
      case 'pad':
      case 'fill':
        text += layoutToken(t, text.length, fill);
        break;
      case 'int':
        if (!leadDone) text += lead;
        leadDone = true;
        text += seps[t.i] + slots[t.i];
        break;
      case 'dot':
      case 'e':
        if (!leadDone) text += lead;
        leadDone = true;
        text += t.k === 'dot' ? '.' : `E${expText}`;
        break;
      case 'dec':
        text += decChars[t.i];
        break;
      default:
        break; // exponent digits are part of expText
    }
  }
  return { text, zero: !s.sci && !r.int && !/[1-9]/.test(r.frac) };
}

// ----- date / time sections -----

/** Characters ssf reads in a date section as codes ('a' only in AM/PM and A/P) or as plain literals. */
const SSF_DATE_CHARS: ReadonlySet<string> = new Set('yYmMdDhHsSeEbBaA0123456789#?@ ,$-+/():!^&\'~{}<>=€cfijklopqrtuvwxzP');

/**
 * A date / time format as ssf can read it. Excel takes every character that is not a code as a literal (and escapes
 * it when it saves the file: 'dd\.mm\.yyyy'), but ExcelJS, openpyxl and pandas store the code as it was typed
 * ('dd.mm.yyyy', 'yyyy-mm-ddThh:mm:ss', 'yyyy年m月d日'), and ssf throws on such literals ("bad second format: .").
 * In each date section, a '.' that does not start sub-seconds ('ss.00') and every character ssf knows neither as a
 * code nor as a literal (T, CJK, '|', ...) are quoted; the era code g / ggg is dropped (empty for the Gregorian
 * calendar, as Excel 16 shows it). Number and text sections are left as they are.
 */
function normalizeDateFormat(fmt: string): string {
  return splitFormatSections(fmt)
    .map((section) => {
      let date = false;
      try {
        date = !isTextSection(section) && SSF.is_date(section);
      } catch {
        // not a date section
      }
      return date ? normalizeDateSection(section) : section;
    })
    .join(';');
}

function normalizeDateSection(section: string): string {
  let out = '';
  let literal = '';
  const flush = (): void => {
    if (literal) out += `"${literal}"`;
    literal = '';
  };
  for (let i = 0; i < section.length; ) {
    const ch = section[i];
    if (ch === '"' || ch === '[') {
      const end = section.indexOf(ch === '"' ? '"' : ']', i + 1);
      const stop = end < 0 ? section.length : end + 1;
      flush();
      out += section.slice(i, stop);
      i = stop;
    } else if (ch === '\\' || ch === '_') {
      // '\x' literal, '_x' blank: ssf takes one UTF-16 unit for x, so a character outside the BMP is quoted / padded as a space
      const next = String.fromCodePoint(section.codePointAt(i + 1) ?? 32);
      flush();
      out += next.length === 1 ? section.slice(i, i + 2) : ch === '\\' ? `"${next}"` : '_ ';
      i += 1 + next.length;
    } else if (ch === '*') {
      // '*x' fill: dates get no fill layout, so x shows once, as ssf shows most fill characters ('* ' and '**' none)
      const next = i + 1 < section.length ? String.fromCodePoint(section.codePointAt(i + 1) ?? 32) : '';
      if (next === ' ' || next === '*' || next === '"') {
        flush();
        out += next === '"' ? '\\"' : `*${next}`; // kept: dropping it could join two codes ('dddd* d')
      } else {
        literal += next;
      }
      i += 1 + next.length;
    } else if (ch === '.' && section[i + 1] !== '0') {
      literal += '.';
      i++;
    } else if (/^general/i.test(section.slice(i, i + 7)) || section.startsWith('上午/下午', i)) {
      const n = ch === '上' ? 5 : 7;
      flush();
      out += section.slice(i, i + n);
      i += n;
    } else if (ch === 'g' || ch === 'G') {
      i++; // era
    } else if (ch === '.' || SSF_DATE_CHARS.has(ch)) {
      flush();
      out += ch;
      i++;
    } else {
      const cp = String.fromCodePoint(section.codePointAt(i) ?? 32);
      literal += cp;
      i += cp.length;
    }
  }
  flush();
  return out;
}

/** ssf's last serial (9999-12-31 0:00); Excel's last day goes on to 23:59:59.999. */
const SSF_LAST_SERIAL = 2_958_465;
/** Days in 400 Gregorian years: after them, months, days and weekdays repeat. */
const GREGORIAN_CYCLE_DAYS = 146_097;
/** NumberFormatter.lastDay: the marks put around [h] / [m] / [s] (control characters no format shows) and their units per day. */
const ELAPSED_MARKS = { h: '\u0001', m: '\u0002', s: '\u0003' };
const ELAPSED_PER_DAY = [24, 1_440, 86_400];

/**
 * Number formatting: number sections are laid out by compileNumberFormat /
 * renderNumberFormat, dates / times / fractions / text sections by ssf (dates
 * rounded and range-checked like Excel first). Compiled formats and formatted
 * dates are cached per format; formats ssf cannot parse fall back to General.
 */
class NumberFormatter {
  private readonly opts: { date1904: boolean };
  private readonly dateFlags = new Map<string, boolean>();
  private readonly textFlags = new Map<string, boolean>();
  private readonly compiled = new Map<string, NumFormat | null>();
  private readonly textFills = new Map<string, string | null>();
  /** Date formats as ssf reads them (normalizeDateFormat) + their sub-second digits. */
  private readonly dateFormats = new Map<string, { code: string; digits: number }>();
  private readonly dateCache = new Map<string, Map<number, string>>();
  private readonly broken = new Set<string>();

  constructor(date1904: boolean) {
    this.opts = { date1904 };
  }

  /**
   * True when the format displays a date and/or time. A format that compiles as a number format never does, even
   * when ssf thinks so: ssf reads the 'E' of an exponent after a literal ('0.00\ E+00', as Excel saves it) as a date code.
   */
  isDate(fmt: string): boolean {
    let flag = this.dateFlags.get(fmt);
    if (flag === undefined) {
      try {
        flag = fmt !== 'General' && !this.compile(fmt) && SSF.is_date(fmt);
      } catch {
        flag = false;
      }
      this.dateFlags.set(fmt, flag);
    }
    return flag;
  }

  /** Formats a number; with `layout`, a format with a '*' fill also reports where the fill goes (CellData.fill). */
  number(fmt: string, value: number, layout?: LayoutOut): string {
    if (fmt === 'General' || this.broken.has(fmt)) {
      return formatGeneral(value);
    }
    if (this.isDate(fmt)) {
      return this.date(fmt, value);
    }
    const compiled = this.compile(fmt);
    if (compiled) {
      return renderNumberFormat(compiled, value, layout);
    }
    try {
      return SSF.format(fmt, value, this.opts); // fractions
    } catch {
      this.checkBroken(fmt);
      return formatGeneral(value);
    }
  }

  /**
   * Date / time formats. Like Excel, the serial is first rounded to the precision
   * on display (whole seconds, or the decimals of 'ss.00') - so 23:59:59.6 shows
   * as the next day 0:00:00, a carry ssf drops. Negative serials exist only in the
   * 1904 date system ('-' + the positive value); past 9999-12-31 is '########'.
   * Values repeat a lot (one date per day), so results are cached per format.
   */
  private date(fmt: string, value: number): string {
    const { code, digits } = this.dateFormat(fmt);
    if (value < 0) {
      return this.opts.date1904 ? `-${this.date(fmt, -value)}` : DATE_OVERFLOW_TEXT;
    }
    const unit = 86_400 * 10 ** digits;
    const serial = Math.round(value * unit) / unit;
    if (!(serial < (this.opts.date1904 ? DATE_LIMIT_SERIAL - DATE1904_OFFSET : DATE_LIMIT_SERIAL))) {
      return DATE_OVERFLOW_TEXT;
    }
    let cache = this.dateCache.get(fmt);
    if (!cache) {
      this.dateCache.set(fmt, (cache = new Map()));
    }
    let text = cache.get(serial);
    if (text === undefined) {
      try {
        text = serial > SSF_LAST_SERIAL ? this.lastDay(code, serial) : SSF.format(code, serial, this.opts);
      } catch {
        this.checkBroken(fmt);
        return formatGeneral(value);
      }
      if (cache.size >= DATE_CACHE_LIMIT) cache.clear();
      cache.set(serial, text);
    }
    return text;
  }

  /** The format as ssf reads it (normalizeDateFormat) and its sub-second digits ('ss.00' -> 2). */
  private dateFormat(fmt: string): { code: string; digits: number } {
    let info = this.dateFormats.get(fmt);
    if (!info) {
      const code = normalizeDateFormat(fmt);
      const m = /\.(0+)/.exec(code.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, ''));
      info = { code, digits: m ? Math.min(3, m[1].length) : 0 };
      this.dateFormats.set(fmt, info);
    }
    return info;
  }

  /**
   * A time on 9999-12-31 (1900 system), past ssf's last serial (ssf returns ''). The value is formatted 400 and 800
   * years earlier - same month, day, weekday and time - and the characters that differ between the two texts (the
   * year digits 9599 / 9199) are the 9s of 9999. Elapsed times ([h], [m], [s]) count from serial 0, so each one is
   * formatted between two marks (quoted, so ssf reads the format the same way) and gets the hours / minutes /
   * seconds of the shift back.
   */
  private lastDay(code: string, serial: number): string {
    const marked = code.replace(/"[^"]*"|\\.|\[(h+|m+|s+)\]/gi, (all: string, unit?: string) => {
      const mark = unit ? ELAPSED_MARKS[unit.charAt(0).toLowerCase() as keyof typeof ELAPSED_MARKS] : '';
      return mark ? `"${mark}"${all}"${mark}"` : all;
    });
    const shifted = (days: number): string =>
      SSF.format(marked, serial - days, this.opts).replace(/([\u0001-\u0003])(\d+)\1/g, (_all, mark: string, count: string) =>
        String(Number(count) + days * ELAPSED_PER_DAY[mark.charCodeAt(0) - 1]),
      );
    const a = shifted(GREGORIAN_CYCLE_DAYS);
    const b = shifted(2 * GREGORIAN_CYCLE_DAYS);
    if (a.length !== b.length) {
      return a;
    }
    let text = '';
    for (let i = 0; i < a.length; i++) text += a[i] === b[i] ? a[i] : '9';
    return text;
  }

  /** Does a number shown with this format get a FillLayout ('*' fill in its number sections)? Dates do not. */
  numberHasFill(fmt: string): boolean {
    return fmt !== 'General' && !!this.compile(fmt)?.fill;
  }

  /** The text section of the format when it has a '*' fill (laid out here, not by ssf), else null. */
  textFillSection(fmt: string): string | null {
    let section = this.textFills.get(fmt);
    if (section === undefined) {
      const sections = splitFormatSections(fmt);
      const text = sections.length >= 4 ? sections[3] : isTextSection(sections[sections.length - 1]) ? sections[sections.length - 1] : undefined;
      section = text !== undefined && /\*./.test(text.replace(/"[^"]*"|\\.|_./g, '')) ? text : null;
      this.textFills.set(fmt, section);
    }
    return section;
  }

  private compile(fmt: string): NumFormat | null {
    let compiled = this.compiled.get(fmt);
    if (compiled === undefined) {
      compiled = compileNumberFormat(fmt) ?? null;
      this.compiled.set(fmt, compiled);
    }
    return compiled;
  }

  /** Formats text; with `layout`, a text section with a '*' fill also reports where the fill goes (CellData.fill). */
  text(fmt: string, value: string, layout?: LayoutOut): string {
    if (fmt === 'General' || fmt === '@' || this.broken.has(fmt)) {
      return value;
    }
    let affects = this.textFlags.get(fmt);
    if (affects === undefined) {
      affects = formatAffectsText(fmt);
      this.textFlags.set(fmt, affects);
    }
    if (!affects) {
      return value;
    }
    const fillSection = this.textFillSection(fmt);
    if (fillSection !== null) {
      return renderTextSection(fillSection, value, layout);
    }
    try {
      return SSF.format(fmt, value, this.opts);
    } catch {
      this.checkBroken(fmt);
      return value;
    }
  }

  /** After a failure: formats ssf cannot parse at all fall back to General from now on. */
  private checkBroken(fmt: string): void {
    try {
      SSF.format(this.isDate(fmt) ? this.dateFormat(fmt).code : fmt, 1, this.opts);
    } catch {
      this.broken.add(fmt);
    }
  }

}

// ===== STYLES =====

function isStyleEmpty(style: XStyle | undefined): boolean {
  return !style || (!style.numFmt && !style.font && !style.fill && !style.border && !style.alignment);
}

/** Deduplicated style table: identity cache first, JSON key second. styles[0] = default. */
class StyleTable {
  readonly styles: CellStyle[] = [{}];
  private readonly byKey = new Map<string, number>([['{}', 0]]);
  private readonly byObject = new Map<object, number>();

  constructor(private readonly convert: (style: XStyle) => CellStyle) {}

  /** Style-table index of an ExcelJS style object (0 = default). */
  indexOf(style: XStyle | undefined): number {
    if (!style) {
      return 0;
    }
    const known = this.byObject.get(style);
    if (known !== undefined) {
      return known;
    }
    if (isStyleEmpty(style)) {
      return 0; // empty objects are common (merged cells) and not worth caching
    }
    const index = this.add(this.convert(style));
    this.byObject.set(style, index);
    return index;
  }

  add(style: CellStyle): number {
    const key = JSON.stringify(style);
    let index = this.byKey.get(key);
    if (index === undefined) {
      index = this.styles.length;
      this.styles.push(style);
      this.byKey.set(key, index);
    }
    return index;
  }

  /**
   * Forgets the object-identity cache (indices stay valid). ExcelJS shares one
   * style object between cells and mutates it in place when a cell's font /
   * fill / numFmt is assigned, so cached identities can go stale after edits.
   */
  forgetObjects(): void {
    this.byObject.clear();
  }

  /** [index, style] pairs for the given indices (ascending, default excluded). */
  entries(indices: Iterable<number>): [number, CellStyle][] {
    return [...indices]
      .filter((i) => i > 0 && i < this.styles.length)
      .sort((a, b) => a - b)
      .map((i): [number, CellStyle] => [i, this.styles[i]]);
  }
}

/** Converts ExcelJS style models (cells, rows, columns, dxf) into CellStyle. */
class StyleConverter {
  constructor(
    private readonly palette: ThemePalette,
    private readonly defaultFont: { name: string; size: number },
    private readonly extras: WorkbookExtras | undefined,
  ) {}

  color(color: XColor | undefined): string | undefined {
    return resolveColor(color, this.palette);
  }

  /** Cell / row / column style. Values equal to the workbook default are omitted. */
  cellStyle(style: XStyle): CellStyle {
    const out: CellStyle = {};
    const font = style.font ? this.cellFont(style.font) : undefined;
    if (font) out.font = font;
    this.applyFill(out, style.fill, false);
    const border = this.border(style.border);
    if (border) out.border = border;
    const align = this.alignment(style.alignment);
    if (align) out.align = align;
    const numFmt = this.numFmt(style);
    if (numFmt !== 'General') out.numFmt = numFmt;
    return out;
  }

  /** Differential (conditional-format) style: only what the dxf specifies, colours kept as-is. */
  dxfStyle(style: XStyle): CellStyle | undefined {
    const out: CellStyle = {};
    if (style.font) {
      const f = style.font;
      const font: FontStyle = {};
      if (f.name) font.name = f.name;
      if (typeof f.size === 'number' && f.size > 0) font.size = f.size;
      if (f.bold) font.bold = true;
      if (f.italic) font.italic = true;
      const underline = normalizeUnderline(f.underline);
      if (underline) font.underline = underline;
      if (f.strike) font.strike = true;
      const color = this.color(f.color);
      if (color) font.color = color;
      if (f.vertAlign === 'superscript' || f.vertAlign === 'subscript') font.vertAlign = f.vertAlign;
      if (Object.keys(font).length) out.font = font;
    }
    this.applyFill(out, style.fill, true);
    const border = this.border(style.border);
    if (border) out.border = border;
    const align = this.alignment(style.alignment);
    if (align) out.align = align;
    const code = typeof style.numFmt === 'string' ? style.numFmt : style.numFmt?.formatCode;
    if (code && code !== 'General') out.numFmt = code;
    return Object.keys(out).length ? out : undefined;
  }

  /**
   * Font of a rich-text run, relative to the cell's own font: only properties that
   * differ are returned (the webview layers the run over the cell font).
   */
  runFont(run: XFont, cell: XFont | undefined): FontStyle | undefined {
    const out: FontStyle = {};
    const name = run.name || this.defaultFont.name;
    if (name !== (cell?.name || this.defaultFont.name)) out.name = name;
    const size = this.fontSize(run) ?? this.defaultFont.size;
    if (size !== ((cell && this.fontSize(cell)) ?? this.defaultFont.size)) out.size = size;
    if (!!run.bold !== !!cell?.bold) out.bold = !!run.bold;
    if (!!run.italic !== !!cell?.italic) out.italic = !!run.italic;
    if (!!run.strike !== !!cell?.strike) out.strike = !!run.strike;
    const underline = normalizeUnderline(run.underline);
    if (underline && underline !== normalizeUnderline(cell?.underline)) out.underline = underline;
    const vert = run.vertAlign === 'superscript' || run.vertAlign === 'subscript' ? run.vertAlign : undefined;
    if (vert && vert !== cell?.vertAlign) out.vertAlign = vert;
    const color = this.textColor(run.color);
    const cellColor = this.textColor(cell?.color);
    if (color !== cellColor) out.color = color ?? '#000000';
    return Object.keys(out).length ? out : undefined;
  }

  /** Text colour, undefined for "Automatic" (and plain black, which is what Automatic shows). */
  private textColor(color: XColor | undefined): string | undefined {
    if (isAutomaticColor(color)) {
      return undefined;
    }
    const hex = this.color(color);
    return hex === '#000000' ? undefined : hex;
  }

  /**
   * Exact font size: ExcelJS truncates sz to an integer, the raw styles.xml does
   * not. The raw size is used only while the ExcelJS font still has its loaded size.
   */
  private fontSize(font: XFont): number | undefined {
    const loaded = this.extras?.fontIndex.get(font);
    const raw = loaded && loaded.size === font.size ? this.extras?.raw?.fonts[loaded.index]?.size : undefined;
    const size = raw ?? font.size;
    return typeof size === 'number' && size > 0 ? size : undefined;
  }

  private cellFont(f: XFont): FontStyle | undefined {
    const out: FontStyle = {};
    if (f.name && f.name !== this.defaultFont.name) out.name = f.name;
    const size = this.fontSize(f);
    if (size !== undefined && size !== this.defaultFont.size) out.size = size;
    if (f.bold) out.bold = true;
    if (f.italic) out.italic = true;
    const underline = normalizeUnderline(f.underline);
    if (underline) out.underline = underline;
    if (f.strike) out.strike = true;
    const color = this.textColor(f.color);
    if (color) out.color = color;
    if (f.vertAlign === 'superscript' || f.vertAlign === 'subscript') out.vertAlign = f.vertAlign;
    return Object.keys(out).length ? out : undefined;
  }

  /**
   * Solid fills -> `fill`. Patterns -> `pattern` plus `fill` = the perceived colour
   * (fg blended over bg by pattern density). Gradients -> `gradient` (angle in
   * Excel degrees: 0 = left to right, 90 = top to bottom). In dxf fills the
   * colour of a solid fill lives in bgColor; a cell's solid fill paints fgColor
   * only, and like Excel a missing fgColor is the default foreground (black).
   */
  private applyFill(out: CellStyle, fill: XFill | undefined, dxf: boolean): void {
    if (!fill) {
      return;
    }
    if (fill.type === 'gradient') {
      const stops = (fill.stops ?? [])
        .map((stop) => ({
          position: Math.max(0, Math.min(1, typeof stop.position === 'number' ? stop.position : 0)),
          color: this.color(stop.color) ?? '#FFFFFF',
        }))
        .sort((a, b) => a.position - b.position);
      if (stops.length) {
        out.gradient = { angle: fill.gradient === 'path' ? 0 : fill.degree ?? 0, stops };
      }
      return;
    }
    const pattern = fill.pattern ?? (dxf ? 'solid' : 'none');
    if (pattern === 'none') {
      return;
    }
    const fg = isAutomaticColor(fill.fgColor) ? undefined : this.color(fill.fgColor);
    const bg = isAutomaticColor(fill.bgColor) ? undefined : this.color(fill.bgColor);
    if (pattern === 'solid') {
      // Cell fill: indexed 64 is black, 65 white, auto the window colour (= no fill); bgColor is ignored.
      // ExcelJS drops <fgColor auto="1"/>, so the raw styles.xml tells auto apart from a missing fgColor.
      let color: string | undefined;
      if (dxf) {
        color = bg ?? fg;
      } else if (fill.fgColor) {
        color = this.color(fill.fgColor);
      } else if (!this.hasAutoForeground(fill)) {
        color = SYSTEM_COLORS[0];
      }
      if (color) out.fill = color;
      return;
    }
    out.fill = blendColors(fg ?? '#000000', bg ?? '#FFFFFF', PATTERN_DENSITY[pattern] ?? 0.5);
    out.pattern = { type: pattern };
    if (fg) out.pattern.fg = fg;
    if (bg) out.pattern.bg = bg;
  }

  /** Was this (loaded, still colourless) fill written with <fgColor auto="1"/>? */
  private hasAutoForeground(fill: XFill): boolean {
    const index = this.extras?.fillIndex.get(fill);
    return index !== undefined && !!this.extras?.raw?.autoFgFills.has(index);
  }

  private border(border: XBorder | undefined): CellStyle['border'] | undefined {
    if (!border) {
      return undefined;
    }
    const out: NonNullable<CellStyle['border']> = {};
    const top = this.edge(border.top, border.color);
    if (top) out.top = top;
    const right = this.edge(border.right, border.color);
    if (right) out.right = right;
    const bottom = this.edge(border.bottom, border.color);
    if (bottom) out.bottom = bottom;
    const left = this.edge(border.left, border.color);
    if (left) out.left = left;
    const diagonal = border.diagonal;
    if (diagonal && (diagonal.up || diagonal.down)) {
      const edge = this.edge(diagonal, border.color);
      if (edge) {
        out.diagonal = { ...edge };
        if (diagonal.up) out.diagonal.up = true;
        if (diagonal.down) out.diagonal.down = true;
      }
    }
    return Object.keys(out).length ? out : undefined;
  }

  private edge(edge: XBorderEdge | undefined, fallback: XColor | undefined): BorderEdge | undefined {
    if (!edge || !edge.style || !BORDER_STYLES.has(edge.style)) {
      return undefined;
    }
    const out: BorderEdge = { style: edge.style as BorderLineStyle };
    const raw = edge.color ?? fallback;
    const color = isAutomaticColor(raw) ? undefined : this.color(raw);
    if (color) out.color = color;
    return out;
  }

  private alignment(a: XAlignment | undefined): CellStyle['align'] | undefined {
    if (!a) {
      return undefined;
    }
    const out: NonNullable<CellStyle['align']> = {};
    if (a.horizontal && H_ALIGN.has(a.horizontal)) out.h = a.horizontal as NonNullable<CellStyle['align']>['h'];
    const vertical = a.vertical === 'center' ? 'middle' : a.vertical;
    if (vertical && V_ALIGN.has(vertical)) out.v = vertical as NonNullable<CellStyle['align']>['v'];
    if (a.wrapText) out.wrap = true;
    if (a.shrinkToFit) out.shrink = true;
    if (typeof a.indent === 'number' && a.indent > 0) out.indent = Math.round(a.indent);
    if (a.textRotation === 'vertical' || a.textRotation === 255) {
      out.rotation = 'vertical';
    } else if (typeof a.textRotation === 'number' && a.textRotation !== 0) {
      const deg = a.textRotation > 90 && a.textRotation <= 180 ? 90 - a.textRotation : a.textRotation;
      if (deg >= -90 && deg <= 90 && deg !== 0) out.rotation = deg;
    }
    return Object.keys(out).length ? out : undefined;
  }

  /**
   * Effective number format of a cell style. Uses the original code from
   * styles.xml when the style object can be traced to its xf (ExcelJS strips
   * backslash escapes and maps builtin ids to non-Excel codes).
   */
  numFmt(style: XStyle): string {
    const extras = this.extras;
    const raw = extras?.raw;
    if (raw) {
      const loaded = extras.xfByStyle.get(style);
      // Only while the shared style object still carries the format it was loaded with.
      const id = loaded && loaded.numFmt === style.numFmt ? raw.xfNumFmtIds[loaded.xf] : undefined;
      if (id !== undefined) {
        const code = raw.numFmts.get(id) ?? BUILTIN_NUMFMTS[id];
        if (code) {
          return code;
        }
      }
    }
    const code = typeof style.numFmt === 'string' ? style.numFmt : style.numFmt?.formatCode;
    if (!code) {
      return 'General';
    }
    return extras?.strippedFormats.get(code) ?? EXCELJS_FORMAT_FIXES[code] ?? code;
  }
}

function normalizeUnderline(value: boolean | string | undefined): FontStyle['underline'] | undefined {
  if (value === true || value === 'single') return 'single';
  if (value === 'double' || value === 'singleAccounting' || value === 'doubleAccounting') return value;
  return undefined;
}

// ===== LOADING =====

/** Parts of xl/styles.xml that ExcelJS loses or alters while loading. */
interface RawStyles {
  /** Explicit <numFmt> codes by id (XML-decoded, escapes intact). */
  numFmts: Map<number, string>;
  /** numFmtId of each cellXfs entry. */
  xfNumFmtIds: number[];
  /** (v0.2.2) cellXfs indexes with quotePrefix="1" (text typed with a leading apostrophe). */
  xfQuotePrefix?: Set<number>;
  /** <fonts> entries (exact sizes; fonts[0] is the Normal style font). */
  fonts: { name?: string; size?: number }[];
  /** Indexes of <fills> entries with <fgColor auto="1"/> (ExcelJS drops the auto colour). */
  autoFgFills: Set<number>;
  /** Custom <indexedColors> palette. */
  indexedColors?: string[];
}

/**
 * A workbook that formulas reference as [n] (xl/externalLinks): where Excel's
 * formula bar says it is, e.g. dir 'C:\Data\' + file 'Book.xlsx'.
 */
interface ExternalBook {
  /** Folder or URL prefix with its trailing separator; '' when unknown. */
  dir: string;
  file: string;
}

/** An array formula of a loaded sheet: master cell, range, and whether it is an Excel 365 dynamic array. */
interface ArrayFormulaInfo {
  r: number;
  c: number;
  range: Range;
  dynamic: boolean;
}

/** Side-channel information captured by loadWorkbook for workbookToModel. */
interface WorkbookExtras {
  raw?: RawStyles;
  /** External workbooks by formula index - 1 (undefined: DDE / OLE links, unreadable parts). */
  externalBooks?: (ExternalBook | undefined)[];
  /** Array formulas per worksheet id (absent: none in the file). */
  arrayFormulas?: Map<number, ArrayFormulaInfo[]>;
  /** Threaded-comment text per worksheet id and cell (row * MAX_COLS + col), shown instead of the legacy note. */
  threadedNotes?: Map<number, Map<number, string>>;
  /** ExcelJS cell-style object -> cellXfs index (objects are shared per xf) + numFmt at load time. */
  xfByStyle: Map<object, { xf: number; numFmt: unknown }>;
  /** ExcelJS font object -> <fonts> index + size at load time. */
  fontIndex: Map<object, { index: number; size: unknown }>;
  /** ExcelJS fill object (shared per <fills> entry) -> its index. */
  fillIndex: Map<object, number>;
  /** ExcelJS' backslash-stripped format code -> original code. */
  strippedFormats: Map<string, string>;
  /** The bytes passed to loadWorkbook (see loadedBytes). */
  bytes?: Uint8Array;
  /** (v0.2.2) Structure protection and defined names from workbook.xml (absent: not readable, sheet operations fail closed). */
  workbookFacts?: WorkbookXmlFacts;
}

const workbookExtras = new WeakMap<object, WorkbookExtras>();

/** Shape of the intermediate model handed to XLSX#reconcile (xlsx/xlsx.js). */
interface XLoadModel {
  styles?: unknown;
  worksheets?: { id?: number; sheetNo?: string | number; hyperlinks?: XHyperlinkModel[]; rows?: { number?: number; cells?: XCellLoadModel[] }[]; cols?: { max?: number }[]; mergeCells?: string[] }[];
  worksheetRels?: Record<string, XRelationship[] | undefined>;
  /** Parsed comments parts by relationship target ('../comments1.xml'). */
  comments?: Record<string, { comments?: XCommentModel[] } | undefined>;
}

interface XCommentModel {
  ref?: string;
  note?: unknown;
}

interface XHyperlinkModel {
  address?: string;
  rId?: string;
  /** The `location` attribute (internal target), see hyperlink-xform.js. */
  target?: string;
  tooltip?: string;
}

interface XRelationship {
  Id: string;
  Type: string;
  Target: string;
  TargetMode?: string;
}

const HYPERLINK_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const COMMENTS_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
const THREADED_COMMENT_REL_TYPE = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
const PERSON_REL_TYPE = 'http://schemas.microsoft.com/office/2017/10/relationships/person';

/** Optional facts about the file loadWorkbook cannot know from its bytes. */
export interface LoadOptions {
  /**
   * Folder the file is in (e.g. 'C:\Data'): formulas that reference another workbook by a relative path show it in
   * this folder, as Excel does when the file does not record where it was saved (x15ac:absPath).
   */
  folder?: string;
}

/**
 * Loads an .xlsx with ExcelJS. Things ExcelJS drops are recovered on the way:
 * internal hyperlinks (<hyperlink location="Sheet2!A1"> without r:id become
 * '#Sheet2!A1' links, the same form ExcelJS writes), the raw styles.xml data
 * needed for exact number formats, font sizes and custom indexed palettes, and
 * the original sqref of data validations. Sheet names ExcelJS' API refuses
 * ("History", see patchSheetNameCheck) are taken as they are in the file,
 * notes are kept when written without runs or on cells absent from <sheetData>,
 * threaded comments are read (readThreadedComments), and the _xHHHH_ escapes
 * of inline strings and formula results are decoded (patchCellParser).
 * Numbers in unit formats with a literal 'm' stay numbers and <b val="0"/> is
 * read as not bold, `baseColWidth` gives the default column width (patchDisplayFixes); loadedBytes(workbook) is `data` itself.
 */
export async function loadWorkbook(data: Uint8Array, options?: LoadOptions): Promise<ExcelJS.Workbook> {
  const buffer = Buffer.isBuffer(data) ? data : Buffer.from(data.buffer, data.byteOffset, data.byteLength);
  assertZipContainer(buffer);
  patchValidationParser();
  patchSheetNameCheck();
  patchCommentParser();
  patchCellParser();
  patchDisplayFixes();
  const rawParts = readRawParts(buffer, options?.folder);
  const workbook = new ExcelJS.Workbook();
  (workbook as unknown as { _definedNames: LoadedNames })._definedNames = new LoadedNames();
  const captured: CapturedLoad = { arraysParsedBefore: arrayFormulasParsed };
  const restore = hookReconcile(workbook, captured);
  loadingWorkbooks.add(workbook);
  try {
    // ExcelJS types its input as an ArrayBuffer-like "Buffer"; at runtime it takes a Node Buffer.
    await workbook.xlsx.load(buffer as unknown as Parameters<typeof workbook.xlsx.load>[0]);
  } catch (err) {
    throw workbookReadError(err);
  } finally {
    loadingWorkbooks.delete(workbook);
    restore();
  }
  const { styles, externalBooks, hasWorkbookPart, dynamicArrayCells, threadedNotes, workbookFacts } = await rawParts;
  if (hasWorkbookPart === false) throw new Error(NO_WORKBOOK_PART_MESSAGE);
  try {
    attachOrphanNotes(workbook, captured.comments ?? []);
  } catch {
    // best effort only: the workbook itself loaded
  }
  const arrayFormulas = captured.arrays ? arrayFormulasById(captured.arrays, dynamicArrayCells) : undefined;
  workbookExtras.set(workbook, { ...buildExtras(styles, captured.styles), externalBooks, arrayFormulas, threadedNotes, workbookFacts, bytes: data });
  return workbook;
}

/**
 * (0.2.2) Replaces ExcelJS' defined names of a loaded workbook. ExcelJS makes one object per cell of every named range (a name over a
 * whole sheet uses all memory) in plain objects keyed by the sheet name of the file: a name on a sheet "__proto__" wrote into
 * Object.prototype of the extension host. Here the ranges stay text (definedNameRange is their only reader).
 */
class LoadedNames {
  private names = new Map<string, string[]>();
  get model(): { name: string; ranges: string[] }[] {
    return [...this.names].map(([name, ranges]) => ({ name, ranges }));
  }
  set model(value: { name: string; ranges?: string[] }[] | undefined) {
    this.names = new Map();
    for (const { name, ranges } of value ?? []) {
      const cells = (ranges ?? []).filter((text) => /[$]\w+[$]\d+/.test(text.split('!').pop() ?? ''));
      if (cells.length) this.names.set(name, cells);
    }
  }
  getRanges(name: string): { name: string; ranges: string[] } {
    return { name, ranges: this.names.get(name) ?? [] };
  }
  getNamesEx(): string[] {
    return [];
  }
}

/** ExcelJS makes one object per merged cell: more of them than this (a merge over a whole sheet) would use all memory. */
const MAX_MERGED_CELLS = 2_000_000;

/** A file with rows, columns or merged areas past what Excel allows (or memory holds) would block the extension host. */
class SheetSizeError extends Error {}

/** Refuses such a workbook before ExcelJS (columns, merged cells) and WorkbookModel (rows) go over it one by one. */
function checkSheetSizes(model: XLoadModel): void {
  let merged = 0; // of all sheets: they share the memory
  for (const sheet of model.worksheets ?? []) {
    for (const row of sheet?.rows ?? []) if ((row?.number ?? 0) > MAX_ROWS) throw new SheetSizeError('This workbook could not be read: a sheet has more rows than Excel allows (1,048,576).');
    for (const col of sheet?.cols ?? []) if ((col?.max ?? 0) > MAX_COLS) throw new SheetSizeError('This workbook could not be read: a sheet has more columns than Excel allows (16,384).');
    for (const ref of sheet?.mergeCells ?? []) {
      const g = decodeRange(ref);
      if (!g && (ref.match(/\d+/g) ?? []).some((n) => Number(n) > MAX_ROWS)) merged = Infinity;
      else if (g) merged += (Math.abs(g.r1 - g.r0) + 1) * (Math.abs(g.c1 - g.c0) + 1);
    }
    if (merged > MAX_MERGED_CELLS) throw new SheetSizeError('This workbook could not be read: the workbook has more merged cells than FileStudio can show (2,000,000).');
  }
}

/** What the reconcile hook captures from ExcelJS' intermediate load model. */
interface CapturedLoad {
  /** StylesXform (see buildExtras). */
  styles?: unknown;
  /**
   * Each worksheet's parsed notes, whether or not ExcelJS attaches them to a cell,
   * with the worksheet's load model (its `id` is only assigned during reconcile).
   */
  comments?: { sheet: { id?: number }; comments: XCommentModel[] }[];
  /** arrayFormulasParsed when this load started (unchanged at reconcile: the file has no array formula). */
  arraysParsedBefore: number;
  /** Each worksheet's array-formula cells (only collected when the file has some). */
  arrays?: { sheet: { id?: number }; cells: XCellLoadModel[] }[];
}

/** Array formulas (<f t="array">) parsed so far by any load (see patchCellParser). */
let arrayFormulasParsed = 0;
let cellParserPatched = false;

/**
 * ExcelJS drops the `cm` attribute of <c> (the cell-metadata record that marks an Excel 365 dynamic-array formula,
 * which the formula bar shows without the {} of a legacy array formula), and it decodes the _xHHHH_ escapes of
 * cell text (see decodeXstring) only in shared strings and rich-text runs. Its cell parser is wrapped once, for
 * good, to keep `cm` on the parsed cell model, to count array formulas (so the load only looks for them when there
 * are), and to decode the escapes of plain inline strings and string formula results (t="inlineStr" / t="str":
 * Excel stores ="x"&CHAR(13)&CHAR(10)&"y" as <v>x_x000D_\ny</v>).
 */
function patchCellParser(): void {
  const proto = CellXform?.prototype;
  const parseOpen = proto?.parseOpen;
  const parseClose = proto?.parseClose;
  if (cellParserPatched || !proto || typeof parseOpen !== 'function' || typeof parseClose !== 'function') {
    return;
  }
  cellParserPatched = true;
  proto.parseClose = function parseCloseDecodingText(this: XCellParser, name: string): boolean {
    const handled = parseClose.call(this, name);
    const model = this.model;
    // A cell with the default format and no content (<c r="B2"/>): ExcelJS takes it for a merged cell and drops it, and the grid
    // then shows the format of its row / column there.
    if (name === 'c' && model?.type === VT.Merge) model.type = VT.Null;
    if (name === 'c' && model && (this.t === 'str' || this.t === 'inlineStr')) {
      if (typeof model.value === 'string') model.value = decodeXstring(model.value);
      if (typeof model.result === 'string') model.result = decodeXstring(model.result);
    }
    return handled;
  };
  proto.parseOpen = function parseOpenWithMetadata(this: XCellParser, node): boolean {
    const nested = this.parser !== undefined;
    const handled = parseOpen.call(this, node);
    if (!nested && this.model) {
      if (node.name === 'c' && node.attributes?.cm) {
        this.model.cm = node.attributes.cm;
      } else if (node.name === 'f' && node.attributes?.t === 'array') {
        arrayFormulasParsed++;
      }
    }
    return handled;
  };
}

/**
 * Cell text as Excel reads it from the file (an ST_Xstring): each _xHHHH_ escape is the UTF-16 code unit HHHH, in
 * one left-to-right pass ('_x005F_x000D_' is the literal text '_x000D_'). Excel 16 takes the hex digits in either
 * case; ExcelJS' shared-string reader only upper case.
 */
function decodeXstring(text: string): string {
  return text.includes('_x') ? text.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex: string) => String.fromCharCode(parseInt(hex, 16))) : text;
}

/** The array-formula cells of every worksheet of the load model (a walk over all parsed cells). */
function collectArrayFormulas(model: XLoadModel): NonNullable<CapturedLoad['arrays']> {
  const out: NonNullable<CapturedLoad['arrays']> = [];
  for (const sheet of model.worksheets ?? []) {
    const cells: XCellLoadModel[] = [];
    for (const row of sheet?.rows ?? []) {
      for (const cell of row?.cells ?? []) {
        if (cell?.shareType === 'array' && typeof cell.address === 'string') cells.push(cell);
      }
    }
    if (cells.length && sheet) out.push({ sheet, cells });
  }
  return out;
}

/** Captured array-formula cells -> ArrayFormulaInfo per worksheet id; `cm` in `dynamicCells` = dynamic array. */
function arrayFormulasById(
  sheets: NonNullable<CapturedLoad['arrays']>,
  dynamicCells: ReadonlySet<number> | undefined,
): Map<number, ArrayFormulaInfo[]> {
  const out = new Map<number, ArrayFormulaInfo[]>();
  for (const { sheet, cells } of sheets) {
    if (typeof sheet.id !== 'number') continue;
    const list: ArrayFormulaInfo[] = [];
    for (const cell of cells) {
      const at = decodeCell(cell.address ?? '');
      if (!at) continue;
      const range = (cell.ref ? decodeRange(cell.ref) : undefined) ?? { r0: at.r, c0: at.c, r1: at.r, c1: at.c };
      list.push({ r: at.r, c: at.c, range, dynamic: cell.cm !== undefined && !!dynamicCells?.has(Number(cell.cm)) });
    }
    if (list.length) out.set(sheet.id, list);
  }
  return out;
}

/**
 * The notes of every worksheet, found the way ExcelJS' worksheet reconcile finds
 * them (comments relationship -> parsed part). The note objects are shared, so
 * they also carry what reconcile merges in from the VML drawing.
 */
function sheetComments(model: XLoadModel): NonNullable<CapturedLoad['comments']> {
  const out: NonNullable<CapturedLoad['comments']> = [];
  for (const sheet of model.worksheets ?? []) {
    const rel = model.worksheetRels?.[String(sheet?.sheetNo)]?.find((r) => r?.Type === COMMENTS_REL_TYPE);
    const comments = rel ? model.comments?.[rel.Target]?.comments : undefined;
    if (Array.isArray(comments) && comments.length) out.push({ sheet, comments });
  }
  return out;
}

/**
 * ExcelJS only attaches a note to a cell present in <sheetData>; Excel keeps a
 * note on an empty, unstyled cell without writing the cell. Such notes get their
 * cell (an empty one, as Excel shows it) after loading.
 */
function attachOrphanNotes(workbook: ExcelJS.Workbook, sheets: NonNullable<CapturedLoad['comments']>): void {
  for (const { sheet, comments } of sheets) {
    const id = sheet.id;
    const ws = typeof id === 'number' ? (workbook.getWorksheet(id) as unknown as (XWorksheet & { getCell(ref: string): { note: unknown } }) | undefined) : undefined;
    if (!ws) {
      continue;
    }
    for (const comment of comments) {
      const at = typeof comment?.ref === 'string' ? decodeCell(comment.ref) : undefined;
      if (at && comment.note && !ws._rows[at.r]?._cells[at.c]?._comment) {
        ws.getCell(`${indexToCol(at.c)}${at.r + 1}`).note = comment.note;
      }
    }
  }
}

let commentParserPatched = false;

/**
 * ExcelJS reads a note's text only from rich-text runs (<text><r><t>...); a
 * note written as a plain <text><t>...</t></text> - openpyxl's notes, Excel's
 * threaded-comment fallbacks - came out empty and was dropped. The <comment>
 * parser is wrapped once, for good, to read such a <t> as one plain run
 * (phonetic <rPh> text stays ignored, as before).
 */
function patchCommentParser(): void {
  const proto = CommentXform?.prototype;
  const { parseOpen, parseClose } = proto ?? {};
  if (commentParserPatched || !proto || !TextXform || typeof parseOpen !== 'function' || typeof parseClose !== 'function') {
    return;
  }
  commentParserPatched = true;
  const PlainText = TextXform;
  proto.parseOpen = function parseOpenPlainText(this: XCommentParser, node: { name: string }): boolean {
    if (!this.parser) {
      if (node.name === 'comment') {
        this.fvPhonetic = false;
      } else if (node.name === 'rPh') {
        this.fvPhonetic = true;
      } else if (node.name === 't' && !this.fvPhonetic && Array.isArray(this.model?.note?.texts)) {
        this.parser = this.fvPlainText ??= new PlainText();
        this.parser.parseOpen(node);
        return true;
      }
    }
    return parseOpen.call(this, node);
  };
  proto.parseClose = function parseClosePlainText(this: XCommentParser, name: string): boolean {
    if (name === 't' && this.parser && this.parser === this.fvPlainText) {
      this.model?.note?.texts?.push({ text: this.parser.model });
      this.parser = undefined;
      return true;
    }
    if (name === 'rPh' && !this.parser) {
      this.fvPhonetic = false;
    }
    return parseClose.call(this, name);
  };
}

/** Turns "not a zip" into a readable error (encrypted workbooks and .xls are OLE2 files). */
function assertZipContainer(buffer: Uint8Array): void {
  if (buffer.length >= 4 && buffer[0] === 0xd0 && buffer[1] === 0xcf && buffer[2] === 0x11 && buffer[3] === 0xe0) {
    throw new Error('This file is an OLE2 compound document: a password-protected workbook or a legacy .xls file. Only unencrypted .xlsx files can be opened.');
  }
  if (buffer.length < 4 || buffer[0] !== 0x50 || buffer[1] !== 0x4b) {
    throw new Error('This file is not a valid .xlsx workbook (it is not a zip package).');
  }
}

/** jszip (and the inflate code it uses) on a truncated or damaged package. */
const ZIP_DAMAGED_RE =
  /corrupted zip|central dir|end of data reached|invalid signature|size mismatch|crc32|missing \d+ bytes|is this a zip file|invalid (?:stored block|block type|distance|code|literal)|incorrect header check|unexpected end of (?:file|data)/i;
const ZIP_ENCRYPTED_RE = /encrypted zip/i;
const ZIP_COMPRESSION_RE = /compression/i;
/** sax (ExcelJS' XML parser) reports "<reason>\nLine: n\nColumn: n\nChar: c". */
const XML_ERROR_RE = /\nLine: -?\d+\s*\nColumn: -?\d+|unclosed root tag|non-whitespace before first tag|text data outside of root node/i;

/**
 * A zip package that starts like an .xlsx but cannot be read gets a readable reason, like non-zip input does
 * (assertZipContainer); the library's own text ("Corrupted zip: can't find end of central directory", "Cannot read
 * properties of undefined (reading 'sheets')") stays available as `cause` for the error details. Errors that are
 * already readable (ours, ExcelJS' explicit checks) are returned unchanged.
 */
function workbookReadError(err: unknown): unknown {
  const text = err instanceof Error ? err.message : String(err);
  let reason: string | undefined;
  if (ZIP_ENCRYPTED_RE.test(text)) {
    reason = 'This file is not a valid .xlsx workbook: its zip package is encrypted.';
  } else if (ZIP_DAMAGED_RE.test(text)) {
    reason = 'This file is not a valid .xlsx workbook: its zip package is damaged (truncated or corrupted), so it cannot be read.';
  } else if (ZIP_COMPRESSION_RE.test(text)) {
    reason = 'This file is not a valid .xlsx workbook: its zip package uses a compression method that cannot be read.';
  } else if (XML_ERROR_RE.test(text) || err instanceof TypeError || err instanceof RangeError) {
    // ExcelJS has no checks of its own: damaged XML surfaces as a parser error or as a TypeError further on.
    reason = 'This workbook could not be read: part of its content is damaged or is not valid spreadsheet XML.';
  }
  return reason === undefined ? err : new Error(reason, { cause: err });
}

/** A readable zip without xl/workbook.xml: some other zip-based file (e.g. a .docx) renamed to .xlsx. */
const NO_WORKBOOK_PART_MESSAGE =
  'This file is not a valid .xlsx workbook: its zip package has no workbook part (it may be another kind of file, such as a .docx, renamed to .xlsx).';

/** A loaded <dataValidation> rule with the sqref it was read from. */
interface LoadedValidation {
  sqref: string;
  rule: XDataValidation;
}

/** Sheet dataValidations.model (the object ExcelJS keeps per sheet) -> its rules in file order. */
const loadedValidations = new WeakMap<object, LoadedValidation[]>();
let validationParserPatched = false;

/**
 * ExcelJS expands every <dataValidation sqref> into one model key per cell (a
 * whole column is 1,048,576 keys: ~0.8 s and ~75 MB while loading) and reads
 * 'B:B' / '2:2' as 'A1' / 'A2'. Its parser is wrapped once, for good, to record
 * each rule with its original sqref (the grid model never walks the keys) and to
 * keep a part bigger than VALIDATION_EXPAND_CAP cells as ONE range key such as
 * 'B1:B1048576' - the form ExcelJS' writer saves back as that sqref. Smaller
 * parts are still expanded per cell by ExcelJS.
 */
function patchValidationParser(): void {
  const proto = DataValidationsXform?.prototype;
  const original = proto?.parseClose;
  if (validationParserPatched || !proto || typeof original !== 'function') {
    return;
  }
  validationParserPatched = true;
  proto.parseClose = function parseCloseKeepingSqref(name: string): boolean {
    if (name !== 'dataValidation') {
      return original.call(this, name);
    }
    try {
      const { model, _address: sqref, _dataValidation: rule } = this;
      if (model && rule && typeof sqref === 'string') {
        let rules = loadedValidations.get(model);
        if (!rules) loadedValidations.set(model, (rules = []));
        rules.push({ sqref, rule });
        const keys = model as Record<string, XDataValidation>;
        const expand: string[] = [];
        for (const part of sqref.split(/\s+/)) {
          const range = part ? decodeRange(part) : undefined;
          if (range && (range.r1 - range.r0 + 1) * (range.c1 - range.c0 + 1) > VALIDATION_EXPAND_CAP) {
            keys[`${indexToCol(range.c0)}${range.r0 + 1}:${indexToCol(range.c1)}${range.r1 + 1}`] = rule;
          } else if (part) {
            expand.push(part);
          }
        }
        if (!expand.length) {
          // what ExcelJS' parseClose does besides adding the keys
          if (!Array.isArray(rule.formulae) || !rule.formulae.length) {
            delete rule.formulae;
            delete rule.operator;
          }
          return true;
        }
        this._address = expand.join(' ');
      }
    } catch {
      // best effort only: never break loading
    }
    return original.call(this, name);
  };
}

/** Workbooks that loadWorkbook is loading right now (see patchSheetNameCheck). */
const loadingWorkbooks = new WeakSet<object>();
let sheetNameCheckPatched = false;

/**
 * ExcelJS' Worksheet name setter throws on names that are in real files: the
 * reserved "History" (pandas / openpyxl write it; Excel opens such a file
 * without complaint), names over 31 characters and case-insensitive duplicates
 * (Excel repairs those) - and the throw fails the whole workbook. The setter is
 * wrapped once, for good: while loadWorkbook loads a workbook, a non-empty name
 * from the file is kept as it is; every other call keeps ExcelJS' checks.
 */
function patchSheetNameCheck(): void {
  const proto = WorksheetClass?.prototype;
  const descriptor = proto ? Object.getOwnPropertyDescriptor(proto, 'name') : undefined;
  const original = descriptor?.set;
  if (sheetNameCheckPatched || !proto || !descriptor || typeof original !== 'function') {
    return;
  }
  sheetNameCheckPatched = true;
  Object.defineProperty(proto, 'name', {
    ...descriptor,
    set(this: { _workbook?: object; _name?: string }, name: unknown): void {
      if (typeof name === 'string' && name && this._workbook && loadingWorkbooks.has(this._workbook)) {
        this._name = name;
      } else {
        original.call(this, name);
      }
    },
  });
}

/** Wraps XLSX#reconcile on this workbook's XLSX instance; returns the undo. */
function hookReconcile(workbook: ExcelJS.Workbook, captured: CapturedLoad): () => void {
  const xlsx = workbook.xlsx as unknown as { reconcile?: (model: XLoadModel, options: unknown) => void };
  const original = xlsx.reconcile;
  if (typeof original !== 'function') {
    return () => undefined;
  }
  const ownProperty = Object.prototype.hasOwnProperty.call(xlsx, 'reconcile');
  xlsx.reconcile = function reconcileWithSideChannel(this: unknown, model: XLoadModel, options: unknown): void {
    checkSheetSizes(model);
    try {
      captured.styles = model.styles;
      captured.comments = sheetComments(model);
      injectInternalHyperlinks(model);
      if (arrayFormulasParsed !== captured.arraysParsedBefore) captured.arrays = collectArrayFormulas(model);
    } catch {
      // best effort only: never break loading
    }
    original.call(this, model, options);
  };
  return () => {
    if (ownProperty) {
      xlsx.reconcile = original;
    } else {
      delete xlsx.reconcile; // back to the prototype method
    }
  };
}

/**
 * ExcelJS only maps hyperlinks that have an r:id, to the relationship target
 * alone. A `location` (what follows '#': a sheet / cell, or the fragment Excel
 * splits off a URL such as https://example.com/page#section-2) gets a synthetic
 * relationship: '#<location>' without r:id, '<target>#<location>' with one.
 * Hyperlinks on ranges are expanded; ones whose r:id has no relationship are
 * dropped (ExcelJS would throw on them and fail the whole workbook).
 */
function injectInternalHyperlinks(model: XLoadModel): void {
  let counter = 0;
  for (const sheet of model.worksheets ?? []) {
    const links = sheet?.hyperlinks;
    if (!Array.isArray(links) || !links.length) {
      continue;
    }
    const key = String(sheet.sheetNo);
    const rels = model.worksheetRels ? (model.worksheetRels[key] ?? (model.worksheetRels[key] = [])) : undefined;
    const out: XHyperlinkModel[] = [];
    for (const link of links) {
      if (!link || typeof link.address !== 'string') {
        continue;
      }
      let rId = link.rId;
      const base = rId ? rels?.find((rel) => rel?.Id === rId) : undefined;
      if (rId && rels && !base) {
        continue;
      }
      // ExcelJS itself writes internal links as Target="#Sheet!A1" plus location="#Sheet!A1": already complete
      const location = typeof link.target === 'string' ? link.target.replace(/^#/, '') : '';
      if (location && rels && !base?.Target?.includes('#')) {
        rId = `rIdFileViewerLocation${++counter}`;
        rels.push({ Id: rId, Type: HYPERLINK_REL_TYPE, Target: `${base?.Target ?? ''}#${location}`, TargetMode: base ? base.TargetMode : 'Internal' });
      }
      if (!rId) {
        continue;
      }
      const addresses = link.address.includes(':') ? expandAddresses(link.address, HYPERLINK_EXPAND_CAP) : [link.address];
      for (const address of addresses) {
        out.push({ ...link, address, rId });
      }
    }
    sheet.hyperlinks = out;
  }
}

/**
 * Package parts read straight from the zip: styles.xml details, the external workbooks, the cell-metadata records
 * of dynamic arrays and the threaded comments. `hasWorkbookPart` is undefined when the zip itself cannot be read
 * (ExcelJS reports that).
 */
async function readRawParts(buffer: Uint8Array, folder?: string): Promise<{
  styles?: RawStyles;
  externalBooks?: (ExternalBook | undefined)[];
  dynamicArrayCells?: Set<number>;
  threadedNotes?: Map<number, Map<number, string>>;
  hasWorkbookPart?: boolean;
  workbookFacts?: WorkbookXmlFacts;
}> {
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch {
    return {};
  }
  // ExcelJS reads the workbook from this part name only (a leading '/' is tolerated).
  if (!zip.file('xl/workbook.xml') && !zip.file('/xl/workbook.xml')) return { hasWorkbookPart: false };
  const read = async <T>(parse: () => Promise<T>): Promise<T | undefined> => {
    try {
      return await parse();
    } catch {
      return undefined; // best effort only: ExcelJS reports broken packages itself
    }
  };
  const [styles, externalBooks, dynamicArrayCells, threadedNotes] = await Promise.all([
    read(async () => {
      const file = zip.file('xl/styles.xml');
      return file ? parseRawStyles(await file.async('string')) : undefined;
    }),
    read(() => readExternalBooks(zip, folder)),
    read(async () => {
      const file = zip.file('xl/metadata.xml');
      return file ? dynamicArrayMetadata(await file.async('string')) : undefined;
    }),
    read(() => readThreadedComments(zip)),
  ]);
  const workbookFacts = await read(async () => {
    const xml = await (zip.file('xl/workbook.xml') ?? zip.file('/xl/workbook.xml'))?.async('string');
    return xml === undefined ? undefined : readWorkbookFacts(xml);
  });
  return { styles, externalBooks, dynamicArrayCells, threadedNotes, hasWorkbookPart: true, workbookFacts };
}

/** (v0.2.2, P4 S2a) What the sheet operations check in workbook.xml (ExcelJS drops both). */
interface WorkbookXmlFacts {
  /** <workbookProtection lockStructure="1">: Excel refuses to add, move, hide or colour sheets. */
  lockStructure: boolean;
  /** Every <definedName> with its formula text (file syntax); (v0.2.2, S2b) `local` = its localSheetId. */
  names: DefinedName[];
  /** <calcPr fullCalcOnLoad="1">: the saved formula results can be out of date (FileStudio writes it with every edit). */
  recalc: boolean;
}

/** undefined when the part has XML comments or CDATA (the simple scan could misread it: callers fail closed). */
function readWorkbookFacts(xml: string): WorkbookXmlFacts | undefined {
  if (xml.includes('<!--') || xml.includes('<![CDATA[')) return undefined;
  const protection = [...xmlElements(xml, 'workbookProtection')][0];
  const lock = protection ? parseXmlAttributes(protection.attrs).lockStructure : undefined;
  const names: DefinedName[] = [];
  for (const element of xmlElements(xml, 'definedName')) {
    const attrs = parseXmlAttributes(element.attrs);
    const name: DefinedName = { name: attrs.name ?? '', text: decodeXmlEntities(element.inner ?? '') };
    if (attrs.localSheetId !== undefined) name.local = /^\d+$/.test(attrs.localSheetId) ? Number(attrs.localSheetId) : -1;
    names.push(name);
  }
  const calc = [...xmlElements(xml, 'calcPr')][0];
  const recalc = calc ? parseXmlAttributes(calc.attrs).fullCalcOnLoad : undefined;
  return { lockStructure: lock === '1' || lock === 'true', names, recalc: recalc === '1' || recalc === 'true' };
}

/**
 * xl/metadata.xml -> the 1-based <cellMetadata> records (`cm` of a cell) that mark a dynamic-array formula: a record
 * whose <rc t v> points at the XLDAPR metadata type and at a futureMetadata entry with fDynamic="1".
 */
function dynamicArrayMetadata(xml: string): Set<number> {
  const out = new Set<number>();
  const types = [...(xmlSection(xml, 'metadataTypes') ?? '').matchAll(/<(?:\w+:)?metadataType\b([^>]*?)\/?>/g)].map(
    (m) => parseXmlAttributes(m[1]).name,
  );
  const blocks = (section: string): string[] => [...xmlElements(section, 'bk')].map((m) => m.inner ?? '');
  const future = [...xmlElements(xml, 'futureMetadata')].find((m) => parseXmlAttributes(m.attrs).name === 'XLDAPR')?.inner;
  const dynamic = future !== undefined ? blocks(future).map((bk) => /\bfDynamic\s*=\s*["'](?:1|true)["']/.test(bk)) : [];
  blocks(xmlSection(xml, 'cellMetadata') ?? '').forEach((bk, i) => {
    for (const rc of bk.matchAll(/<(?:\w+:)?rc\b([^>]*?)\/?>/g)) {
      const { t, v } = parseXmlAttributes(rc[1]);
      if (types[Number(t) - 1] === 'XLDAPR' && dynamic[Number(v)]) out.add(i + 1);
    }
  });
  return out;
}

/**
 * The workbooks behind formula references like [1]Sheet1!B2, in
 * <externalReferences> order. Like Excel, the location is the externalBook's
 * absoluteUrl when present (Excel 2021+), else its target - a relative one taken
 * from the folder the workbook was saved in (x15ac:absPath), when recorded, else
 * from the folder it is in now (`folder`, LoadOptions).
 */
async function readExternalBooks(zip: JSZip, folder?: string): Promise<(ExternalBook | undefined)[] | undefined> {
  const workbookXml = await zip.file('xl/workbook.xml')?.async('string');
  const refs = workbookXml ? xmlSection(workbookXml, 'externalReferences') : undefined;
  if (!workbookXml || refs === undefined) {
    return undefined;
  }
  const absPathTag = /<(?:\w+:)?absPath\b([^>]*?)\/?>/.exec(workbookXml);
  const absPath = (absPathTag ? parseXmlAttributes(absPathTag[1]).url || undefined : undefined) ?? (folder || undefined);
  const workbookRels = await readRelationships(zip, 'xl/workbook.xml');
  const out: (ExternalBook | undefined)[] = [];
  for (const m of refs.matchAll(/<(?:\w+:)?externalReference\b([^>]*?)\/?>/g)) {
    const part = workbookRels.get(relationshipId(m[1]) ?? '');
    const path = part ? resolvePartPath('xl/workbook.xml', part) : undefined;
    const xml = path ? await zip.file(path)?.async('string') : undefined;
    const book = xml ? /<(?:\w+:)?externalBook\b([^>]*)>/.exec(xml) : undefined; // absent for DDE / OLE links
    if (!path || !xml || !book) {
      out.push(undefined);
      continue;
    }
    const rels = await readRelationships(zip, path);
    const absolute = /<(?:\w+:)?absoluteUrl\b([^>]*?)\/?>/.exec(xml);
    const target = (absolute ? rels.get(relationshipId(absolute[1]) ?? '') : undefined) ?? rels.get(relationshipId(book[1]) ?? '');
    out.push(target ? externalBookLocation(target, absPath) : undefined);
  }
  return out;
}

/** The r:id attribute (any prefix) of an element's attribute text. */
function relationshipId(attributes: string): string | undefined {
  const attrs = parseXmlAttributes(attributes);
  const key = Object.keys(attrs).find((name) => /^\w+:id$/.test(name));
  return key ? attrs[key] : undefined;
}

/** Relationship id -> target of a part's .rels (targets as written); only relationships of `type` when given. */
async function readRelationships(zip: JSZip, partPath: string, type?: string): Promise<Map<string, string>> {
  const slash = partPath.lastIndexOf('/');
  const xml = await zip.file(`${partPath.slice(0, slash + 1)}_rels/${partPath.slice(slash + 1)}.rels`)?.async('string');
  const out = new Map<string, string>();
  for (const m of xml?.matchAll(/<(?:\w+:)?Relationship\b([^>]*?)\/?>/g) ?? []) {
    const attrs = parseXmlAttributes(m[1]);
    if (attrs.Id && attrs.Target !== undefined && (type === undefined || attrs.Type === type)) out.set(attrs.Id, attrs.Target);
  }
  return out;
}

/**
 * Threaded comments (Excel 365) as note text, per worksheet id (sheetId) and cell (row * MAX_COLS + col): one
 * 'Author: text' line per comment, the thread's first comment, then its replies. Excel also writes a legacy note for
 * each thread whose text only tells older versions about it ("[Threaded comment] Your version of Excel allows you to
 * read this threaded comment; ..."); like Excel 365, the grid shows the thread instead.
 */
async function readThreadedComments(zip: JSZip): Promise<Map<number, Map<number, string>> | undefined> {
  if (!Object.keys(zip.files).some((name) => /^\/?xl\/threadedComments\//i.test(name))) {
    return undefined;
  }
  const workbookXml = await zip.file('xl/workbook.xml')?.async('string');
  if (!workbookXml) {
    return undefined;
  }
  const persons = new Map<string, string>();
  for (const target of (await readRelationships(zip, 'xl/workbook.xml', PERSON_REL_TYPE)).values()) {
    const xml = await zip.file(resolvePartPath('xl/workbook.xml', target))?.async('string');
    for (const m of xmlElements(xml ?? '', 'person')) {
      const { id, displayName } = parseXmlAttributes(m.attrs);
      if (id && displayName) persons.set(id, displayName);
    }
  }
  const workbookRels = await readRelationships(zip, 'xl/workbook.xml');
  const out = new Map<number, Map<number, string>>();
  for (const m of xmlElements(xmlSection(workbookXml, 'sheets') ?? '', 'sheet')) {
    const sheetId = parseInt(parseXmlAttributes(m.attrs).sheetId ?? '', 10);
    const target = workbookRels.get(relationshipId(m.attrs) ?? '');
    if (!Number.isFinite(sheetId) || !target) continue;
    const sheetPath = resolvePartPath('xl/workbook.xml', target);
    const threads = new Map<number, { root: boolean; line: string }[]>();
    for (const part of (await readRelationships(zip, sheetPath, THREADED_COMMENT_REL_TYPE)).values()) {
      const xml = await zip.file(resolvePartPath(sheetPath, part))?.async('string');
      for (const c of xmlElements(xml ?? '', 'threadedComment')) {
        const attrs = parseXmlAttributes(c.attrs);
        const at = decodeCell(attrs.ref ?? '');
        if (!at) continue;
        // line breaks normalized as an XML parser does (Excel writes CR LF inside the text)
        const raw = xmlSection(c.inner ?? '', 'text') ?? '';
        const text = decodeXmlEntities(raw.replace(/\r\n?/g, '\n'));
        const author = persons.get(attrs.personId ?? '');
        const key = at.r * MAX_COLS + at.c;
        let thread = threads.get(key);
        if (!thread) threads.set(key, (thread = []));
        thread.push({ root: !attrs.parentId, line: author ? `${author}: ${text}` : text });
      }
    }
    if (threads.size) {
      // the first comment of the thread first (Excel writes it first anyway), replies in file order
      const notes = new Map<number, string>();
      for (const [key, thread] of threads) {
        notes.set(key, [...thread.filter((c) => c.root), ...thread.filter((c) => !c.root)].map((c) => c.line).join('\n'));
      }
      out.set(sheetId, notes);
    }
  }
  return out.size ? out : undefined;
}

/** Zip path of a relationship target ('externalLinks/externalLink1.xml' from 'xl/workbook.xml'). */
function resolvePartPath(from: string, target: string): string {
  const parts = target.startsWith('/') ? [] : from.split('/').slice(0, -1);
  for (const segment of target.split('/')) {
    if (segment === '..') parts.pop();
    else if (segment && segment !== '.') parts.push(segment);
  }
  return parts.join('/');
}

/**
 * External workbook target -> the folder and file name Excel shows: URLs
 * percent-decoded ('https://host/Shared Documents/'), file: URIs and relative
 * targets as Windows paths ('C:\Data\', '\\server\share\'), '..' resolved.
 */
function externalBookLocation(target: string, absPath: string | undefined): ExternalBook {
  let path = target;
  try {
    path = decodeURI(target);
  } catch {
    // keep malformed escapes as written
  }
  // file:///C:/x.xlsx -> C:/x.xlsx; file://server/share/x.xlsx -> //server/share/x.xlsx
  path = path.replace(/^file:\/\/\/(?=[A-Za-z]:)/i, '').replace(/^file:(?=\/\/)/i, '');
  if (!/^[A-Za-z][\w+.-]*:\/\//.test(path)) {
    if (absPath && !/^(?:[A-Za-z]:|[\\/])/.test(path)) {
      const sep = absPath.includes('\\') ? '\\' : '/';
      path = `${absPath.replace(/[\\/]+$/, '')}${sep}${path}`; // relative to the folder the workbook was saved in
    }
    if (/^(?:[A-Za-z]:|[\\/]{2})|\\/.test(path)) path = windowsPath(path);
  }
  const cut = Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\'));
  return { dir: path.slice(0, cut + 1), file: path.slice(cut + 1) };
}

/**
 * Windows path with '\' separators and '.' / '..' segments resolved (a UNC '\\'
 * prefix kept; 'D:x' read as 'D:\x', as Excel does).
 */
function windowsPath(path: string): string {
  const out: string[] = [];
  for (const segment of path.replace(/^[\\/]+/, '').replace(/^([A-Za-z]:)(?![\\/])/, '$1\\').split(/[\\/]/)) {
    if (segment === '..') {
      if (out.length > 1) out.pop();
    } else if (segment && segment !== '.') {
      out.push(segment);
    }
  }
  return (/^[\\/]{2}/.test(path) ? '\\\\' : /^[\\/]/.test(path) ? '\\' : '') + out.join('\\');
}

function parseRawStyles(rawXml: string): RawStyles {
  const xml = maskXmlMarkup(rawXml, false);
  const numFmts = new Map<number, string>();
  for (const m of xml.matchAll(/<(?:\w+:)?numFmt\b([^>]*?)\/?>/g)) {
    const attrs = parseXmlAttributes(m[1]);
    const id = parseInt(attrs.numFmtId ?? '', 10);
    if (Number.isFinite(id) && attrs.formatCode !== undefined) {
      numFmts.set(id, attrs.formatCode);
    }
  }
  const xfNumFmtIds: number[] = [];
  const xfQuotePrefix = new Set<number>();
  const cellXfs = xmlSection(xml, 'cellXfs');
  if (cellXfs !== undefined) {
    for (const m of cellXfs.matchAll(/<(?:\w+:)?xf\b([^>]*?)\/?>/g)) {
      const attrs = parseXmlAttributes(m[1]);
      if (attrs.quotePrefix === '1' || attrs.quotePrefix === 'true') xfQuotePrefix.add(xfNumFmtIds.length);
      xfNumFmtIds.push(parseInt(attrs.numFmtId ?? '0', 10) || 0);
    }
  }
  const fonts: RawStyles['fonts'] = [];
  const fontsSection = xmlSection(xml, 'fonts');
  if (fontsSection !== undefined) {
    for (const m of fontsSection.matchAll(/<(?:\w+:)?font\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?font>)/g)) {
      const body = m[1] ?? '';
      const sz = /<(?:\w+:)?sz\b[^>]*?\bval\s*=\s*["']([^"']*)["']/.exec(body);
      const name = /<(?:\w+:)?name\b[^>]*?\bval\s*=\s*["']([^"']*)["']/.exec(body);
      const size = sz ? parseFloat(sz[1]) : NaN;
      fonts.push({ size: Number.isFinite(size) && size > 0 ? size : undefined, name: name ? decodeXmlEntities(name[1]) : undefined });
    }
  }
  const autoFgFills = new Set<number>();
  const fillsSection = xmlSection(xml, 'fills');
  if (fillsSection !== undefined) {
    let index = 0;
    for (const m of fillsSection.matchAll(/<(?:\w+:)?fill\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?fill>)/g)) {
      if (/<(?:\w+:)?fgColor\b[^>]*?\bauto\s*=\s*["'](?:1|true)["']/.test(m[1] ?? '')) autoFgFills.add(index);
      index++;
    }
  }
  let indexedColors: string[] | undefined;
  const indexed = xmlSection(xml, 'indexedColors');
  if (indexed !== undefined) {
    indexedColors = [];
    for (const m of indexed.matchAll(/<(?:\w+:)?rgbColor\b([^>]*?)\/?>/g)) {
      indexedColors.push(normalizeHex(parseXmlAttributes(m[1]).rgb ?? '') ?? '#000000');
    }
  }
  return { numFmts, xfNumFmtIds, xfQuotePrefix, fonts, autoFgFills, indexedColors };
}

function buildExtras(raw: RawStyles | undefined, stylesXform: unknown): WorkbookExtras {
  const extras: WorkbookExtras = { raw, xfByStyle: new Map(), fontIndex: new Map(), fillIndex: new Map(), strippedFormats: new Map() };
  // StylesXform (xlsx/xform/style/styles-xform.js): index.model[xfId] is the style
  // object shared by all cells with that xf; model.fonts[i] / model.fills[i] the
  // parsed fonts / fills (shared by every style that uses them).
  const sx = stylesXform as { index?: { model?: unknown }; model?: { fonts?: unknown; fills?: unknown } } | undefined;
  const models = sx?.index?.model;
  if (Array.isArray(models)) {
    models.forEach((model, xf) => {
      if (model && typeof model === 'object') extras.xfByStyle.set(model, { xf, numFmt: (model as XStyle).numFmt });
    });
  }
  const fonts = sx?.model?.fonts;
  if (Array.isArray(fonts)) {
    fonts.forEach((font, index) => {
      if (font && typeof font === 'object') extras.fontIndex.set(font, { index, size: (font as XFont).size });
    });
  }
  const fills = sx?.model?.fills;
  if (Array.isArray(fills)) {
    fills.forEach((fill, index) => {
      if (fill && typeof fill === 'object') extras.fillIndex.set(fill, index);
    });
  }
  raw?.numFmts.forEach((code) => {
    const stripped = code.replace(/\\(.)/g, '$1');
    if (!extras.strippedFormats.has(stripped)) extras.strippedFormats.set(stripped, code);
  });
  return extras;
}

/** Inner XML of the first <tag ...>...</tag> (any namespace prefix). */
function xmlSection(xml: string, tag: string): string | undefined {
  for (const element of xmlElements(xml, tag)) {
    if (element.inner !== undefined) return element.inner;
  }
  return undefined;
}

/**
 * The <tag ...>...</tag> and <tag .../> elements (any namespace prefix) in file order: the text between the tag name
 * and '>' (attributes), and the inner XML (undefined when self-closing). Parts come from the file, so this scans
 * forward in linear time (a lazy regex to the end tag is quadratic on many start tags without one) and stops at the
 * first start tag without its '>' or end tag, as an XML parser stops at malformed XML.
 */
function* xmlElements(xml: string, tag: string): Generator<{ attrs: string; inner: string | undefined }> {
  const start = new RegExp(`<(?:\\w+:)?${tag}(?=[\\s/>])`, 'g');
  const end = new RegExp(`</(?:\\w+:)?${tag}\\s*>`, 'g');
  for (let m = start.exec(xml); m; m = start.exec(xml)) {
    const close = xml.indexOf('>', start.lastIndex);
    if (close < 0) return;
    if (xml[close - 1] === '/') {
      yield { attrs: xml.slice(start.lastIndex, close - 1), inner: undefined };
      start.lastIndex = close + 1;
      continue;
    }
    end.lastIndex = close + 1;
    const e = end.exec(xml);
    if (!e) return;
    yield { attrs: xml.slice(start.lastIndex, close), inner: xml.slice(close + 1, e.index) };
    start.lastIndex = e.index + e[0].length;
  }
}

function parseXmlAttributes(source: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const m of source.matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
    out[m[1]] = decodeXmlEntities(m[2] ?? m[3] ?? '');
  }
  return out;
}

function decodeXmlEntities(text: string): string {
  if (!text.includes('&')) {
    return text;
  }
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_m, entity: string) => {
    switch (entity) {
      case 'amp': return '&';
      case 'lt': return '<';
      case 'gt': return '>';
      case 'quot': return '"';
      case 'apos': return "'";
      default:
        return String.fromCodePoint(entity[1] === 'x' ? parseInt(entity.slice(2), 16) : parseInt(entity.slice(1), 10));
    }
  });
}

// ----- display fixes (D-055) -----
// Two ExcelJS 4.4 misreads that matter once a cell can be edited (the editor starts from the shown value):
//  - a number whose custom format has a literal 'm' ('#,##0.00\ \m', '0\ \k\m') became a JS Date: ExcelJS strips the
//    backslashes (style/numfmt-xform.js) before utils.isDateFmt looks for date letters (sheet/cell-xform.js
//    reconcile). The serial lost precision, and values past the year 275760 became '#VALUE!'.
//  - <b val="0"/>, <i val="false"/>, <strike val="0"/> (any ST_OnOff "off" value) were read as set: BooleanXform
//    (simple/boolean-xform.js) ignores the attribute.
// The parsers are wrapped once, for good, like the other load patches.

/** ExcelJS' parser of <b>, <i>, <strike> ... (an internal module; see patchDisplayFixes). */
interface XBooleanParser {
  tag?: string;
  attr?: string;
  model?: unknown;
  parseOpen(node: { name: string; attributes?: Record<string, string | undefined> }): unknown;
}
const BooleanXform = require('exceljs/lib/xlsx/xform/simple/boolean-xform') as { prototype: XBooleanParser } | undefined;
/** ExcelJS' parser of one <numFmt> (an internal module; see patchDisplayFixes). */
interface XNumFmtParser {
  model?: { id?: number; formatCode?: string };
  parseOpen(node: { name: string; attributes?: Record<string, string | undefined> }): boolean;
}
const NumFmtXform = require('exceljs/lib/xlsx/xform/style/numfmt-xform') as { prototype: XNumFmtParser } | undefined;

/** The cell model and options ExcelJS' CellXform#reconcile works on (sheet/cell-xform.js). */
interface XReconcileCell {
  type?: number;
  value?: unknown;
  result?: unknown;
  styleId?: number;
}
interface XStylesForReconcile {
  model?: { styles?: ({ numFmtId?: number } | undefined)[]; numFmts?: ({ id?: number } | undefined)[] };
}
type XReconcile = (this: unknown, model: XReconcileCell, options: { styles?: XStylesForReconcile } | undefined) => void;

/** ST_OnOff "off" values (the attribute is case-sensitive in the schema; read leniently). */
const ON_OFF_FALSE_RE = /^(?:0|false|off)$/i;
/** Each parsed <numFmt> model -> its formatCode as written in the file (escapes intact). */
const rawFormatCodes = new WeakMap<object, string>();
/** Per StylesXform of a load: cellXfs index -> "keep the number" (its format is not a date format for FileStudio). */
const numberStyles = new WeakMap<object, { formatter: NumberFormatter; keep: Map<number, boolean> }>();
let displayFixesPatched = false;

/**
 * Wraps BooleanXform#parseOpen (an "off" val gives false, which FontXform then leaves unset), NumFmtXform#parseOpen
 * (records the file's format code) and CellXform#reconcile (a number or formula result keeps its numeric value when
 * ExcelJS would turn it into a Date but FileStudio's own formatter does not show that format as a date; the display
 * then formats the exact number, see StyleConverter numFmt and NumberFormatter.isDate).
 */
function patchDisplayFixes(): void {
  if (displayFixesPatched) return;
  displayFixesPatched = true;
  const bool = BooleanXform?.prototype;
  const boolOpen = bool?.parseOpen;
  if (bool && typeof boolOpen === 'function') {
    bool.parseOpen = function parseOpenOnOff(this: XBooleanParser, node): unknown {
      const handled = boolOpen.call(this, node);
      if (node.name === this.tag && ON_OFF_FALSE_RE.test(node.attributes?.[this.attr ?? 'val'] ?? '')) this.model = false;
      return handled;
    };
  }
  const numFmt = NumFmtXform?.prototype;
  const numFmtOpen = numFmt?.parseOpen;
  if (numFmt && typeof numFmtOpen === 'function') {
    numFmt.parseOpen = function parseOpenKeepingCode(this: XNumFmtParser, node): boolean {
      const handled = numFmtOpen.call(this, node);
      const code = node.attributes?.formatCode;
      if (handled && this.model && typeof this.model === 'object' && typeof code === 'string') {
        rawFormatCodes.set(this.model, code);
        // Longer than the 255 characters Excel allows: utils.isDateFmt takes quadratic time on it, for every cell (FileStudio uses the raw code).
        if (code.length > 255) this.model.formatCode = 'General';
      }
      return handled;
    };
  }
  const format = SheetFormatXform?.prototype;
  const formatOpen = format?.parseOpen;
  if (format && typeof formatOpen === 'function') {
    format.parseOpen = function parseOpenBaseWidth(this: XSheetFormatParser, node): boolean {
      const handled = formatOpen.call(this, node);
      const base = node.attributes?.baseColWidth;
      if (handled && base && this.model && !((this.model.defaultColWidth ?? 0) > 0)) this.model.defaultColWidth = baseColWidthChars(Number(base));
      return handled;
    };
  }
  const cell = CellXform?.prototype as unknown as { reconcile?: XReconcile } | undefined;
  const reconcile = cell?.reconcile;
  if (cell && typeof reconcile === 'function') {
    cell.reconcile = function reconcileKeepingNumbers(this: unknown, model, options): void {
      const type = model?.type;
      const value = model?.value;
      const result = model?.result;
      const keep =
        ((type === VT.Number && typeof value === 'number') || (type === VT.Formula && typeof result === 'number')) &&
        typeof model.styleId === 'number' &&
        styleKeepsNumber(options?.styles, model.styleId);
      reconcile.call(this, model, options);
      if (!keep) return;
      if (type === VT.Number) {
        model.type = VT.Number;
        model.value = value;
      } else {
        model.result = result;
      }
    };
  }
}

/** Whether cells with this cellXfs index keep their number: the xf's custom format is not a date for FileStudio. */
function styleKeepsNumber(styles: XStylesForReconcile | undefined, styleId: number): boolean {
  if (!styles || typeof styles !== 'object') return false;
  let cache = numberStyles.get(styles);
  if (!cache) {
    cache = { formatter: new NumberFormatter(false), keep: new Map() };
    numberStyles.set(styles, cache);
  }
  let keep = cache.keep.get(styleId);
  if (keep === undefined) {
    keep = false;
    const id = styles.model?.styles?.[styleId]?.numFmtId;
    const list = styles.model?.numFmts;
    if (typeof id === 'number' && Array.isArray(list)) {
      // the last <numFmt> with this id wins, as in StylesXform's index
      let code: string | undefined;
      for (const entry of list) {
        if (entry && entry.id === id) code = rawFormatCodes.get(entry) ?? code;
      }
      if (code !== undefined) keep = !cache.formatter.isDate(code);
    }
    cache.keep.set(styleId, keep);
  }
  return keep;
}

/**
 * The bytes a workbook was loaded from: the very object passed to loadWorkbook (never a copy, never changed), so the
 * host keeps exactly what the display model shows as the base of every save (contract §4.1 `base`, D-006).
 */
export function loadedBytes(workbook: ExcelJS.Workbook): Uint8Array | undefined {
  return workbookExtras.get(workbook)?.bytes;
}

// ===== GRID SOURCE =====

/** Anything the grid can display. Implemented by WorkbookModel (xlsx) and CsvGridModel (csv). */
export interface GridSource {
  getMeta(): WorkbookMeta;
  /** Rows [start, end) of sheet `sheet`. Rows with no cells may be omitted. New style-table entries discovered
   *  while converting are returned in `styles` (index, style) - the webview merges them into its table.
   *  Optional `c0` / `c1`: only the cells of columns c0..c1 (inclusive; e.g. copying one column of a large sheet). */
  getRows(sheet: number, start: number, end: number, c0?: number, c1?: number): { rows: RowData[]; styles: [number, CellStyle][] };
  getStats(sheet: number, ranges: Range[]): SelectionStats;
}

/** getRows' optional column window as [first, last] (inclusive, last may be Infinity); the whole row when absent. */
function columnWindow(c0: number | undefined, c1: number | undefined): [number, number] {
  const first = typeof c0 === 'number' && Number.isFinite(c0) ? Math.max(0, Math.floor(c0)) : 0;
  const last = typeof c1 === 'number' && Number.isFinite(c1) ? Math.floor(c1) : Infinity;
  return [first, last];
}

// ===== WORKBOOK MODEL =====

/** Per-sheet state of a WorkbookModel. */
interface SheetContext {
  ws: XWorksheet;
  index: number;
  /** (v0.2.0, P2) Stable sheet id ('s' + the <sheet sheetId> attribute); the position in `index` can change, this cannot. */
  id: SheetId;
  /** (v0.2.0, P2) Position -> id maps and the cell overlay of the sheet (EDITING); every read goes through it. */
  view: SheetView;
  /** (v0.2.0, P2) Every array / spill range of the sheet as loaded (dynamic ones too): value edits inside are blocked. */
  arrays: ArrayFormulaInfo[];
  /** (v0.2.0, P2) Lazy lookups of the loaded merges and tables, and the used range of the loaded sheet. */
  mergeIndex?: RangeIndex;
  tables?: LoadedTable[];
  loadedExtent?: { rowCount: number; colCount: number };
  /** (v0.2.2) Used range of the loaded cells and rows only (no merges, pictures, filter): the base of a moved view's extent. */
  cellExtent?: { rowCount: number; colCount: number };
  /** Resolved list values per validation formula. */
  lists: Map<string, string[] | undefined>;
  /** Masters of the sheet's dynamic-array formulas (row * MAX_COLS + col), shown without braces. */
  dynamicArrays: Set<number>;
  /** Legacy array formulas spanning several cells, by first row: their other cells show the formula too. */
  arrayRanges: ArrayFormulaInfo[];
  /** Threaded comments by cell (row * MAX_COLS + col): shown instead of the cell's legacy note. */
  threadedNotes?: ReadonlyMap<number, string>;
}

/** (v0.2.2) The sheet's name now (a rename is kept in the view; the loaded worksheet never changes). */
function sheetNameOf(ctx: SheetContext): string {
  return ctx.view.props.name ?? String(ctx.ws.name);
}

/**
 * ExcelJS workbook -> grid model. Sheet structure (meta) is computed eagerly;
 * cells are converted lazily, one requested window at a time.
 *
 * Style table: entries are appended as rows are converted. getMeta() returns
 * everything known so far; every getRows reply carries all style entries its
 * rows reference, so a reply is self-contained even if the webview dropped an
 * earlier one.
 */
export class WorkbookModel implements GridSource {
  readonly workbook: ExcelJS.Workbook;
  private readonly wb: XWorkbook;
  private readonly palette: ThemePalette;
  private readonly date1904: boolean;
  private readonly defaultFont: { name: string; size: number };
  private readonly formatter: NumberFormatter;
  private readonly converter: StyleConverter;
  private readonly styleTable: StyleTable;
  private readonly sharedFormulas = new WeakMap<object, string>();
  private readonly imageUris = new Map<string, string | undefined>();
  private readonly links = new Map<string, string>();
  private readonly externalBooks: readonly (ExternalBook | undefined)[];
  /** Array formulas found while loading, per worksheet id (see loadWorkbook). */
  private readonly arrayFormulas: ReadonlyMap<number, ArrayFormulaInfo[]> | undefined;
  /** Threaded comments found while loading, per worksheet id (see readThreadedComments). */
  private readonly threadedNotes: ReadonlyMap<number, ReadonlyMap<number, string>> | undefined;
  private sheets: SheetContext[] = [];
  private meta: Omit<WorkbookMeta, 'styles'> = { sheets: [], activeSheet: 0, defaultFont: { name: 'Calibri', size: 11 }, date1904: false };
  /** (v0.2.0, P2) Sheet position by id. */
  private sheetById = new Map<SheetId, number>();
  /**
   * (v0.2.0, P2) Set when the workbook's sheet ids cannot identify its sheets (two sheets with the same <sheet sheetId>, or
   * none): the model then refuses every edit (planEdit) and says why.
   */
  idProblem: string | undefined;
  /**
   * (v0.2.0, P2) Set by the host for facts only the package knows (a cell with `vm` = in-cell picture / linked data type,
   * a pivot range): returns the message of the block, or undefined. Asked for every cell a value edit changes.
   */
  extraCellBlock: ((sheet: SheetId, r: number, c: number) => string | undefined) | undefined;
  /** (v0.2.2, P4 S2b) Package facts for structural edits, set by the host; undefined = not checked (they are refused). */
  structureFacts: StructureFacts | undefined;
  /** (v0.2.2, S2b) Every sheet context of the session by id (deleted and undone ones too: undo / redo bring the same one back). */
  private allSheets = new Map<SheetId, SheetContext>();
  /** (v0.2.2, S2b) Defined names after edits; undefined = as loaded. */
  private names: DefinedName[] | undefined;
  /** (v0.2.2, S2b) Ids of the loaded worksheets, in workbook order (a localSheetId counts these). */
  private loadedIds: SheetId[] = [];

  constructor(workbook: ExcelJS.Workbook) {
    this.workbook = workbook;
    this.wb = workbook as unknown as XWorkbook;
    const extras = workbookExtras.get(workbook);
    this.date1904 = !!this.wb.properties?.date1904;
    this.palette = { ...parseThemeXml(pickTheme(this.wb._themes)), indexed: extras?.raw?.indexedColors };
    const normal = extras?.raw?.fonts[0];
    this.defaultFont = { name: normal?.name || 'Calibri', size: normal?.size || 11 };
    this.formatter = new NumberFormatter(this.date1904);
    this.externalBooks = extras?.externalBooks ?? [];
    this.arrayFormulas = extras?.arrayFormulas;
    this.threadedNotes = extras?.threadedNotes;
    this.converter = new StyleConverter(this.palette, this.defaultFont, extras);
    this.styleTable = new StyleTable((style) => this.converter.cellStyle(style));
    this.refresh();
  }

  getMeta(): WorkbookMeta {
    return {
      sheets: this.meta.sheets,
      styles: this.styleTable.styles.slice(),
      activeSheet: this.meta.activeSheet,
      defaultFont: { ...this.meta.defaultFont },
      date1904: this.meta.date1904,
    };
  }

  /** Recomputes the sheet structure from the workbook (after edits / sheet changes). */
  refresh(): WorkbookMeta {
    this.styleTable.forgetObjects();
    // Stable ids (EDITING): 's' + the sheetId attribute. A missing or repeated attribute cannot identify a sheet: such a
    // sheet gets a fresh id and the model refuses edits (idProblem) instead of addressing the wrong sheet.
    const ids = assignSheetIds(this.wb.worksheets);
    this.idProblem = ids.problem;
    for (const id of ids.ids) this.maxSheetNumber = Math.max(this.maxSheetNumber, Number(id.slice(1)) || 0);
    this.sheetById = new Map(ids.ids.map((id, index) => [id, index]));
    this.sheets = this.wb.worksheets.map((ws, index) => {
      const arrays = (typeof ws.id === 'number' ? this.arrayFormulas?.get(ws.id) : undefined) ?? [];
      return {
        ws,
        index,
        id: ids.ids[index],
        view: newSheetView(ids.ids[index], ws),
        arrays,
        lists: new Map(),
        dynamicArrays: new Set(arrays.filter((a) => a.dynamic).map((a) => a.r * MAX_COLS + a.c)),
        arrayRanges: arrays
          .filter((a) => !a.dynamic && (a.range.r0 !== a.range.r1 || a.range.c0 !== a.range.c1))
          .sort((a, b) => a.range.r0 - b.range.r0),
        threadedNotes: typeof ws.id === 'number' ? this.threadedNotes?.get(ws.id) : undefined,
      };
    });
    this.allSheets = new Map(this.sheets.map((ctx) => [ctx.id, ctx]));
    this.loadedIds = ids.ids;
    this.names = undefined;
    const sheets = this.sheets.map((ctx) => this.safeSheetMeta(ctx));
    this.meta = { sheets, activeSheet: this.findActiveSheet(sheets), defaultFont: { ...this.defaultFont }, date1904: this.date1904 };
    return this.getMeta();
  }

  // ----- editing support (v0.2.0): the EDITING section (planEdit / applyEdit / invertEdit) reads and changes the model through these -----

  /** Position of the sheet with this id, -1 when there is none. */
  sheetIndexOf(id: SheetId): number {
    return this.sheetById.get(id) ?? -1;
  }

  /** Id of the sheet at a position. */
  sheetIdAt(index: number): SheetId | undefined {
    return this.sheets[index]?.id;
  }

  /** Names of all sheets (hidden ones too), in tab order. */
  sheetNames(): string[] {
    return this.sheets.map((s) => sheetNameOf(s));
  }

  get usesDate1904(): boolean {
    return this.date1904;
  }

  /** The view (maps + overlay) of a sheet. */
  viewOf(id: SheetId): SheetView | undefined {
    return this.sheets[this.sheetById.get(id) ?? -1]?.view;
  }

  /** Meta of one sheet as the webview needs it now (after the used range changed). */
  sheetMeta(id: SheetId): SheetMeta | undefined {
    return this.meta.sheets[this.sheetById.get(id) ?? -1];
  }

  /**
   * Recomputes the meta of one sheet (used range, ...) after edits and returns it (undefined: no such sheet). The base
   * workbook never changes, so this is only needed when the view changed something the meta shows.
   */
  refreshSheet(id: SheetId): SheetMeta | undefined {
    const index = this.sheetById.get(id);
    const ctx = index === undefined ? undefined : this.sheets[index];
    if (!ctx || index === undefined) return undefined;
    ctx.lists.clear();
    const meta = this.safeSheetMeta(ctx);
    this.meta.sheets[index] = meta;
    return meta;
  }

  /** True when the sheet at this position loads its rows by window. */
  isLazyIndex(index: number): boolean {
    const ctx = this.sheets[index];
    return !!ctx && isLazyWorksheet(ctx.ws);
  }

  /** True when the sheet's rows are loaded by window (a big sheet): call ensureRows before reading cells. */
  isLazy(id: SheetId): boolean {
    const ctx = this.sheets[this.sheetById.get(id) ?? -1];
    return !!ctx && isLazyWorksheet(ctx.ws);
  }

  /** Loads the rows (0-based, inclusive) of a big sheet that are not loaded; no-op for other sheets. See ensureLazyRows. */
  ensureRows(sheet: number | SheetId, ranges: readonly { r0: number; r1: number }[], pin = false, forEdit = false, editCells?: readonly Range[], chunkRows?: number): Promise<void> {
    const index = typeof sheet === 'number' ? sheet : this.sheetById.get(sheet);
    const ctx = index === undefined ? undefined : this.sheets[index];
    return ctx && isLazyWorksheet(ctx.ws) ? ensureLazyRows(ctx.ws, ranges, pin, forEdit, editCells, chunkRows) : Promise.resolve();
  }

  /** List validations that read their values from rows of a big sheet that were not loaded yet (see prepareLazyLists). */
  private lazyListNeeds: LazyListNeed[] = [];
  /** List sources of big sheets that get no values (over the row budget, or refused); key `target:r0:r1`. */
  private lazyListSkip = new Set<string>();
  /** Rows of big sheets loaded so far for list sources (budget: lazyTuning.listRows). */
  private lazyListRows = 0;

  /**
   * Loads (and keeps) the rows that list validations read from on a big sheet, then recomputes those sheets' lists.
   * A list over more than LAZY_LIST_MAX_ROWS rows of a big sheet gives no dropdown (never a partial list). All lists
   * together load at most lazyTuning.listRows rows: many lists over a big sheet must not hold the open for minutes.
   */
  async prepareLazyLists(): Promise<void> {
    for (let pass = 0; pass < 3; pass++) {
      const needs = this.lazyListNeeds.splice(0);
      if (!needs.length) return;
      const owners = new Set<number>();
      const done = new Set<string>();
      for (const n of needs) {
        owners.add(n.owner);
        const key = lazyListKey(n);
        if (done.has(key) || this.lazyListSkip.has(key)) continue;
        done.add(key);
        if (this.lazyListRows + n.rows > lazyTuning.listRows) {
          this.lazyListSkip.add(key);
          continue;
        }
        this.lazyListRows += n.rows;
        try {
          await ensureLazyRows(this.sheets[n.target].ws, [{ r0: n.r0, r1: n.r1 }], true);
        } catch (err) {
          if (!(err instanceof LazyLimitError)) throw err;
          this.lazyListSkip.add(key);
        }
      }
      for (const index of owners) {
        const ctx = this.sheets[index];
        ctx.lists.clear();
        this.meta.sheets[index] = this.safeSheetMeta(ctx);
      }
    }
  }

  /** The cached lists of data validations read from cells: dropped after any edit (the next read looks again). */
  dropListCaches(): void {
    for (const ctx of this.sheets) ctx.lists.clear();
  }

  /** What planEdit needs to know about the cell at logical (r, c) of a sheet. */
  cellState(id: SheetId, r: number, c: number): CellState | undefined {
    const ctx = this.sheets[this.sheetById.get(id) ?? -1];
    if (!ctx) return undefined;
    const view = ctx.view;
    const rowId = view.contentMap.get(r);
    const colId = view.colMap.get(c);
    const key = cellKey(rowId, colId);
    const over = view.over.get(key);
    const brow = rowId < NEW_ROW_BASE ? ctx.ws._rows[rowId] : undefined;
    const base = colId < NEW_COL_BASE ? brow?._cells[colId] : undefined;
    const style = over?.s ?? this.baseStyleIndex(ctx, base, rowId, colId);
    const st = this.styleTable.styles[style];
    let value: FileValue | undefined;
    let formula: string | undefined;
    let sharedMaster = false;
    if (over && !isStyleOnly(over)) {
      if (over.f !== undefined) formula = over.f;
      if (over.t === 'e') value = typeof over.v === 'string' ? { t: 'e', v: over.v } : undefined;
      else if (over.t === 'z' || over.v === undefined || over.v === null) value = undefined;
      else if (typeof over.v === 'number') value = { t: 'n', v: over.v };
      else if (typeof over.v === 'boolean') value = { t: 'b', v: over.v };
      else value = { t: 's', v: over.v };
    } else if (base) {
      const xv = base._value;
      const m = xv.model;
      switch (xv.type) {
        case VT.Number:
          if (typeof m.value === 'number') value = { t: 'n', v: m.value };
          break;
        case VT.Date: {
          const serial = m.value instanceof Date ? this.dateSerial(m.value) : undefined;
          if (serial !== undefined) value = { t: 'n', v: serial };
          break;
        }
        case VT.String:
        case VT.SharedString:
          if (typeof m.value === 'string') value = { t: 's', v: m.value };
          break;
        case VT.RichText:
          value = { t: 's', v: richTextPlain(m.value) };
          break;
        case VT.Boolean:
          if (typeof m.value === 'boolean') value = { t: 'b', v: m.value };
          break;
        case VT.Error:
          value = { t: 'e', v: String((m.value as { error?: unknown } | undefined)?.error ?? '#VALUE!') };
          break;
        case VT.Hyperlink:
          value = typeof m.text === 'string' ? { t: 's', v: m.text } : typeof m.text === 'number' ? { t: 'n', v: m.text } : undefined;
          break;
        case VT.Formula: {
          value = this.resultValue(m.result);
          const moved = ctx.view.formulas?.get(key);
          if (moved !== undefined) {
            formula = moved;
            sharedMaster = m.shareType === 'shared';
          } else if (typeof m.formula === 'string' && m.formula) {
            formula = m.formula.startsWith('=') ? m.formula.slice(1) : m.formula;
            sharedMaster = m.shareType === 'shared';
          } else if (typeof m.sharedFormula === 'string') {
            const master = decodeCell(m.sharedFormula);
            const masterFormula = master ? ctx.ws._rows[master.r]?._cells[master.c]?._value?.model?.formula : undefined;
            if (master && typeof masterFormula === 'string') {
              formula = translateFormula(masterFormula.startsWith('=') ? masterFormula.slice(1) : masterFormula, rowId - master.r, colId - master.c);
            }
          }
          break;
        }
        default:
          break;
      }
    }
    return {
      rowId,
      colId,
      key,
      override: over,
      value,
      formula,
      style,
      numFmt: st.numFmt ?? 'General',
      wrap: !!st.align?.wrap,
      locked: this.cellLocked(ctx, base, rowId, colId),
      sharedMaster: sharedMaster && (!over || isStyleOnly(over)),
      hasHyperlink: !!base && base._value.type === VT.Hyperlink,
    };
  }

  /** A formula's cached result (ExcelJS value) as the file stores it; undefined when there is none. */
  private resultValue(result: unknown): FileValue | undefined {
    if (typeof result === 'number') return Number.isFinite(result) ? { t: 'n', v: result } : undefined;
    if (typeof result === 'string') return { t: 's', v: result };
    if (typeof result === 'boolean') return { t: 'b', v: result };
    if (result instanceof Date) {
      const serial = this.dateSerial(result);
      return serial === undefined ? undefined : { t: 'n', v: serial };
    }
    if (isErrorValue(result)) return { t: 'e', v: String((result as { error: unknown }).error) };
    return undefined;
  }

  /** Visits the cells inside `range` that exist (loaded or in the overlay), row by row, with their logical position. */
  forEachExistingCell(id: SheetId, range: Range, visit: (r: number, c: number) => void): void {
    const ctx = this.sheets[this.sheetById.get(id) ?? -1];
    if (!ctx) return;
    const view = ctx.view;
    const last = Math.min(range.r1, viewRowLimit(view) - 1);
    for (let r = range.r0; r <= last; r++) {
      this.visitRowCells(ctx, view.contentMap.get(r), range.c0, range.c1, (c) => {
        visit(r, c);
        return true;
      });
    }
  }

  /** Is the cell locked (the default) in the file's own style? Only matters on a protected sheet. */
  private cellLocked(ctx: SheetContext, base: XCell | undefined, rowId: number, colId: number): boolean {
    const own = (st: XStyle | undefined): boolean | undefined => (st as { protection?: { locked?: boolean } } | undefined)?.protection?.locked;
    const row = rowId < NEW_ROW_BASE ? ctx.ws._rows[rowId] : undefined;
    const column = colId < NEW_COL_BASE ? ctx.ws._columns?.[colId] : undefined;
    return (own(base?.style) ?? (base ? undefined : own(row?.style) ?? own(column?.style))) !== false;
  }

  /**
   * The array / spill range (legacy or dynamic) of the loaded sheet that holds the base cell (rowId, colId), at its
   * current position. Membership is by ids: inserting inside an array is refused, so its cells keep their ids.
   */
  arrayRangeAt(id: SheetId, rowId: number, colId: number): Range | undefined {
    const ctx = this.sheets[this.sheetById.get(id) ?? -1];
    const k = ctx ? ctx.arrays.findIndex((a) => rowId >= a.range.r0 && rowId <= a.range.r1 && colId >= a.range.c0 && colId <= a.range.c1) : -1;
    if (!ctx || k < 0) return undefined;
    const moved = ctx.view.objects.arrays;
    return moved ? moved.find((a) => a.rowId === ctx.arrays[k].r && a.colId === ctx.arrays[k].c)?.range : ctx.arrays[k].range;
  }

  /** (v0.2.2) The array / spill ranges of a sheet at their current positions. */
  arrayRangesOf(id: SheetId): Range[] {
    const ctx = this.ctxOf(id);
    return ctx ? this.objectsNow(ctx).arrays.map((a) => a.range) : [];
  }

  /** (v0.2.2) The tables of a sheet (name, range now). */
  tablesOf(id: SheetId): { name: string; range: Range }[] {
    const ctx = this.ctxOf(id);
    return ctx ? this.objectsNow(ctx).tables.map((t) => ({ name: t.name, range: t.range })) : [];
  }

  /** The merged area (loaded merges) that holds logical (r, c), if any. */
  mergeAt(id: SheetId, r: number, c: number): Range | undefined {
    const ctx = this.sheets[this.sheetById.get(id) ?? -1];
    if (!ctx) return undefined;
    ctx.mergeIndex ??= buildRangeIndex(ctx.view.objects.merges ?? this.sheetMerges(ctx.ws));
    return findInRangeIndex(ctx.mergeIndex, r, c);
  }

  /** The table whose header or totals row holds logical (r, c), if any. */
  tableCellAt(id: SheetId, r: number, c: number): { name: string; part: 'header' | 'totals' } | undefined {
    const ctx = this.sheets[this.sheetById.get(id) ?? -1];
    if (!ctx) return undefined;
    for (const t of this.objectsNow(ctx).tables) {
      if (c < t.range.c0 || c > t.range.c1) continue;
      if (t.header && r === t.range.r0) return { name: t.name, part: 'header' };
      if (t.totals && r === t.range.r1) return { name: t.name, part: 'totals' };
    }
    return undefined;
  }

  /** The sheet has "Protect Sheet" on (cells with the default locked state cannot be changed in Excel). */
  sheetProtected(id: SheetId): boolean {
    const ctx = this.sheets[this.sheetById.get(id) ?? -1];
    return !!(ctx?.ws as { sheetProtection?: { sheet?: boolean } | null } | undefined)?.sheetProtection?.sheet;
  }

  /**
   * Is logical row r a data row of the sheet's autofilter that is hidden (filtered out)? Excel's Clear Contents skips
   * such rows, so the user never loses data they cannot see. Rows added by edits are never hidden.
   */
  filterHidesRow(id: SheetId, r: number): boolean {
    const ctx = this.sheets[this.sheetById.get(id) ?? -1];
    if (!ctx) return false;
    const filter = this.autoFilterNow(ctx);
    if (!filter || r <= filter.r0 || r > filter.r1) return false;
    // Row properties (hidden) follow the row map; a row added by an edit is never hidden.
    const rowId = ctx.view.rowMap.get(r);
    const row = rowId < NEW_ROW_BASE ? ctx.ws._rows[rowId] : undefined;
    return !!(row as { hidden?: boolean } | undefined)?.hidden;
  }

  /**
   * The other cells of the shared formula whose master is at base cell (rowId, colId): [r, c, formula (file syntax), cached
   * value]. 'large' when the group is too big to separate in one edit. Cells already replaced by the overlay are left out.
   */
  sharedClones(id: SheetId, rowId: number, colId: number): { r: number; c: number; formula: string; cached: FileValue | null }[] | 'large' | undefined {
    const ctx = this.sheets[this.sheetById.get(id) ?? -1];
    const master = ctx?.ws._rows[rowId]?._cells[colId]?._value;
    if (!ctx || !master || master.type !== VT.Formula || master.model.shareType !== 'shared' || typeof master.model.formula !== 'string') return undefined;
    const ref = typeof master.model.ref === 'string' ? decodeRange(master.model.ref) : undefined;
    if (!ref) return undefined;
    if ((ref.r1 - ref.r0 + 1) * (ref.c1 - ref.c0 + 1) > SHARED_GROUP_CAP) return 'large';
    const address = `${indexToCol(colId)}${rowId + 1}`;
    const masterText = master.model.formula.startsWith('=') ? master.model.formula.slice(1) : master.model.formula;
    const view = ctx.view;
    const out: { r: number; c: number; formula: string; cached: FileValue | null }[] = [];
    for (let r = ref.r0; r <= Math.min(ref.r1, ctx.ws._rows.length - 1); r++) {
      const cells = ctx.ws._rows[r]?._cells;
      if (!cells) continue;
      for (let c = ref.c0; c <= Math.min(ref.c1, cells.length - 1); c++) {
        const xv = cells[c]?._value;
        if (!xv || xv.type !== VT.Formula || xv.model.sharedFormula !== address) continue;
        const own = view.over.get(cellKey(r, c));
        if (own && (own.f !== undefined || own.v !== undefined || own.t !== undefined)) continue; // already its own cell
        // (v0.2.2) After structural edits the clone is where its ids are now, with its rewritten formula; a deleted one is gone.
        const pr = view.contentMap.positionOf(r);
        const pc = view.colMap.positionOf(c);
        if (pr < 0 || pc < 0) continue;
        const formula = view.formulas?.get(cellKey(r, c)) ?? translateFormula(masterText, r - rowId, c - colId);
        out.push({ r: pr, c: pc, formula, cached: this.resultValue(xv.model.result) ?? null });
      }
    }
    return out;
  }

  /**
   * Style-table index of `base` with the deltas applied, in order (display only; the file derives its own xf from the
   * cell's xf with the same deltas, XLSX PATCH StylesPatch.deriveXf: the same properties change in the same way).
   */
  deriveStyle(base: number, deltas: readonly StyleDelta[]): number {
    const from = this.styleTable.styles[base] ?? {};
    const next = styleWithDeltas(from, deltas);
    return JSON.stringify(next) === JSON.stringify(from) ? base : this.styleTable.add(next);
  }

  /** (v0.2.2) The format cell (r, c) shows now (its own, or its row / column's). */
  lookOf(id: SheetId, r: number, c: number): CellStyle {
    return this.styleTable.styles[this.cellState(id, r, c)?.style ?? 0] ?? {};
  }

  /** (v0.2.2 merge) Style-table index of `base` with its border replaced by these lines. */
  styleWithBorder(base: number, lines: { [line in BorderLine]?: NonNullable<CellStyle['border']>[line] }): number {
    const { border, ...from } = this.styleTable.styles[base] ?? {};
    const kept = (['top', 'right', 'bottom', 'left', 'diagonal'] as const).filter((k) => lines[k]);
    if (!border && !kept.length) return base;
    const out: CellStyle = {};
    for (const key of ['font', 'fill', 'pattern', 'gradient', 'border', 'align', 'numFmt'] as const) {
      if (key === 'border') {
        if (kept.length) out.border = Object.fromEntries(kept.map((k) => [k, lines[k]])) as CellStyle['border'];
      } else if (from[key] !== undefined) {
        Object.assign(out, { [key]: from[key] });
      }
    }
    return this.styleTable.add(out);
  }

  /** (v0.2.2 merge) A border line cell (r, c) shows, and its colour as the file names it (`raw`; undefined = made by an edit). */
  borderLineOf(id: SheetId, r: number, c: number, line: BorderLine): { edge: NonNullable<CellStyle['border']>[BorderLine] & object; raw?: string } | undefined {
    const st = this.cellState(id, r, c);
    const edge = st && this.styleTable.styles[st.style].border?.[line];
    const ctx = this.ctxOf(id);
    if (!st || !edge || !ctx) return undefined;
    if (st.override?.s !== undefined) return { edge };
    const row = st.rowId < NEW_ROW_BASE ? ctx.ws._rows[st.rowId] : undefined;
    const cell = st.colId < NEW_COL_BASE ? row?._cells[st.colId] : undefined;
    let style = cell?.style;
    if (!cell) {
      if (ctx.view.rowProps.get(st.rowId)?.s !== undefined) return { edge };
      if (row && !isStyleEmpty(row.style)) style = row.style;
      else if (ctx.view.colProps.get(st.colId)?.s !== undefined) return { edge };
      else style = st.colId < NEW_COL_BASE ? ctx.ws._columns?.[st.colId]?.style : undefined;
    }
    const color = style?.border?.[line]?.color;
    const raw = color?.theme !== undefined ? `theme${color.theme}:${color.tint ?? 0}` : color?.argb ? `#${color.argb.slice(-6).toUpperCase()}` : color?.indexed !== undefined && color.indexed !== 64 ? `indexed${color.indexed}` : 'auto';
    return { edge, raw };
  }

  /** (v0.2.2 merge) Row r is not in the file at all: no cell, no height, no format (see leftEdgeRows). */
  rowIsBlank(id: SheetId, r: number): boolean {
    const ctx = this.ctxOf(id);
    if (!ctx) return true;
    const rowId = ctx.view.contentMap.get(r);
    if (ctx.view.rowProps.has(ctx.view.rowMap.get(r)) || (rowId < NEW_ROW_BASE && ctx.ws._rows[rowId])) return false;
    let blank = true;
    this.forEachExistingCell(id, { r0: r, c0: 0, r1: r, c1: MAX_COLS - 1 }, () => (blank = false));
    return blank;
  }

  /** Recomputes how far the overlay reaches and, when that changed the used range of the sheet, its meta. true = meta changed. */
  updateExtent(id: SheetId): boolean {
    const index = this.sheetById.get(id);
    const ctx = index === undefined ? undefined : this.sheets[index];
    const meta = index === undefined ? undefined : this.meta.sheets[index];
    if (!ctx || !meta) return false;
    if (viewMoved(ctx.view)) {
      const used = this.usedThroughView(ctx, meta.defaultColWidth, meta.defaultRowHeight);
      if (used.rowCount === meta.rowCount && used.colCount === meta.colCount) return false;
      this.meta.sheets[index as number] = { ...meta, ...used };
      return true;
    }
    const extent = viewExtent(ctx.view);
    // The used range grows with edits and goes back when the edit is undone; it never drops below the loaded one.
    const loaded = ctx.loadedExtent ?? (ctx.loadedExtent = this.loadedUsedRange(ctx));
    let rowCount = Math.max(loaded.rowCount, extent.rows);
    let colCount = Math.max(loaded.colCount, extent.cols);
    // (v0.2.2) Merges made by edits count like loaded ones (usedRange).
    for (const g of ctx.view.objects.merges ?? []) {
      rowCount = Math.max(rowCount, g.r1 + 1);
      colCount = Math.max(colCount, g.c1 + 1);
    }
    if (rowCount === meta.rowCount && colCount === meta.colCount) return false;
    this.meta.sheets[index as number] = { ...meta, rowCount, colCount };
    return true;
  }

  private loadedUsedRange(ctx: SheetContext): { rowCount: number; colCount: number } {
    const ws = ctx.ws;
    const props = ws.properties ?? {};
    const rowPx = typeof props.defaultRowHeight === 'number' && props.defaultRowHeight > 0 ? ptToPx(props.defaultRowHeight) : ptToPx(DEFAULT_ROW_HEIGHT_PT);
    const colPx = typeof props.defaultColWidth === 'number' && props.defaultColWidth > 0 ? widthToPx(props.defaultColWidth) : DEFAULT_COL_WIDTH_PX;
    try {
      return this.usedRange(ws, this.sheetMerges(ws), this.sheetImages(ws), decodeAutoFilter(ws.autoFilter), colPx, rowPx);
    } catch {
      return { rowCount: 1, colCount: 1 };
    }
  }

  // ----- formatting and sheet operations (v0.2.2, P4 S2a: EDITING `style`, `merge`, `resize`, `sheet ops`) -----

  /** Highest sheet number (the n of 's' + n) seen this session: a new sheet gets the next one, numbers are never reused. */
  private maxSheetNumber = 0;

  private ctxOf(id: SheetId): SheetContext | undefined {
    return this.sheets[this.sheetById.get(id) ?? -1];
  }

  /** The merged areas of a sheet now (edits included), sorted by top-left. */
  mergesOf(id: SheetId): Range[] {
    const ctx = this.ctxOf(id);
    return ctx ? (ctx.view.objects.merges ?? this.sheetMerges(ctx.ws)) : [];
  }

  /** Replaces the merged areas of a sheet (undefined = as loaded again). */
  setMerges(id: SheetId, merges: Range[] | undefined): void {
    const ctx = this.ctxOf(id);
    if (!ctx) throw new Error('setMerges: unknown sheet');
    if (merges === undefined) delete ctx.view.objects.merges;
    else ctx.view.objects.merges = merges.slice().sort((a, b) => a.r0 - b.r0 || a.c0 - b.c0);
    ctx.mergeIndex = undefined;
  }

  /** The own format (style-table index) of a row / column by id; undefined = it has none. */
  lineStyleOf(id: SheetId, axis: 'row' | 'col', lineId: number): number | undefined {
    const ctx = this.ctxOf(id);
    return ctx ? this.lineStyle(ctx, axis, lineId) : undefined;
  }

  /**
   * (0.2.3) Format and width of columns inserted at `at` (already in the map): a <col> range over both neighbours grows in the
   * file (shiftColsXml), so the new columns get what the neighbours share. undefined = the neighbours differ, or have nothing.
   */
  insertedColProps(id: SheetId, at: number, count: number): LineProps | undefined {
    const ctx = this.ctxOf(id);
    if (!ctx || at < 1 || at + count >= MAX_COLS) return undefined;
    const [left, right] = [at - 1, at + count].map((c) => {
      const colId = ctx.view.colMap.get(c);
      const column = colId < NEW_COL_BASE ? ctx.ws._columns?.[colId] : undefined;
      const set = ctx.view.colProps.get(colId)?.size;
      const width = column?.isCustomWidth ? column.width : undefined;
      return { s: this.lineStyle(ctx, 'col', colId), size: set ?? (set === undefined && width !== undefined ? widthToPx(width) : undefined), width: set === undefined ? width : undefined, hidden: !!column?.hidden };
    });
    if (left.hidden || right.hidden || left.s !== right.s || left.size !== right.size || left.width !== right.width) return undefined;
    return left.s === undefined && left.size === undefined ? undefined : { ...(left.s === undefined ? {} : { s: left.s }), ...(left.size === undefined ? {} : { size: left.size }) };
  }

  /** Positions of the rows / columns of a sheet that have their own format now (a format edit of a whole column / row crosses them). */
  styledLines(id: SheetId, axis: 'row' | 'col'): number[] {
    const ctx = this.ctxOf(id);
    if (!ctx) return [];
    const ids = new Set<number>();
    const lines: readonly ({ style?: XStyle } | undefined)[] = axis === 'row' ? (lazyAttrRows(ctx.ws) ?? ctx.ws._rows) : (ctx.ws._columns ?? []);
    lines.forEach((line, i) => {
      if (line && !isStyleEmpty(line.style)) ids.add(i);
    });
    for (const [lineId, p] of axis === 'row' ? ctx.view.rowProps : ctx.view.colProps) if (p.s !== undefined) ids.add(lineId);
    // Loaded indexes and prop keys are ids: after an insert / delete they sit at other positions, or at none (-1).
    const map = axis === 'row' ? ctx.view.rowMap : ctx.view.colMap;
    const out: number[] = [];
    for (const lineId of ids) {
      const p = map.positionOf(lineId);
      if (p >= 0) out.push(p);
    }
    return out.sort((a, b) => a - b);
  }

  /** Style-table index of cell format 0 of the file (what Clear Formats gives a cell). */
  defaultXfStyle(): number {
    const extras = workbookExtras.get(this.workbook);
    for (const [style, info] of extras?.xfByStyle ?? []) if (info.xf === 0) return this.styleTable.indexOf(style as XStyle);
    return 0;
  }

  /** Ranges of the conditional formats of a sheet. */
  conditionalRanges(id: SheetId): Range[] {
    const ctx = this.ctxOf(id);
    if (ctx?.view.objects.conditionalFormats) return ctx.view.objects.conditionalFormats.flatMap((rule) => rule.ranges);
    return (ctx?.ws.conditionalFormattings ?? []).flatMap((cf) => parseSqref(cf?.ref));
  }

  /** Ranges of the data validations of a sheet; undefined when there are too many to list (callers fail closed). */
  validationRanges(id: SheetId): Range[] | undefined {
    const moved = this.ctxOf(id)?.view.objects.validations;
    if (moved) return moved.flatMap((v) => v.ranges);
    const model = this.ctxOf(id)?.ws.dataValidations?.model;
    if (!model) return [];
    const loaded = loadedValidations.get(model);
    if (loaded) return loaded.flatMap(({ sqref }) => parseSqref(sqref.replace(/^range:/, '')));
    const out: Range[] = [];
    for (const key in model) {
      if (out.length >= VALIDATION_CELLS_CAP) return undefined;
      const g = decodeRange(key.replace(/^range:/, ''));
      if (!g) return undefined;
      out.push(g);
    }
    return out;
  }

  /** The cell at logical (r, c) has a note (legacy or threaded). */
  hasNote(id: SheetId, r: number, c: number): boolean {
    const ctx = this.ctxOf(id);
    if (!ctx) return false;
    const rowId = ctx.view.contentMap.get(r);
    const colId = ctx.view.colMap.get(c);
    if (ctx.threadedNotes?.has(rowId * MAX_COLS + colId)) return true;
    const cell = rowId < NEW_ROW_BASE && colId < NEW_COL_BASE ? ctx.ws._rows[rowId]?._cells[colId] : undefined;
    return !!cell && !!noteText(cell);
  }

  /** True when the sheet's autofilter hides a row now (formatting whole rows / columns would reach hidden cells). */
  filterHidesSomeRow(id: SheetId): boolean {
    const ctx = this.ctxOf(id);
    const filter = ctx ? this.autoFilterNow(ctx) : undefined;
    if (!ctx || !filter) return false;
    const rows = this.meta.sheets[ctx.index]?.rows ?? {};
    for (const key in rows) {
      const r = Number(key);
      if (r > filter.r0 && r <= filter.r1 && rows[r].hidden) return true;
    }
    return false;
  }

  /** Workbook facts from workbook.xml (structure protection, defined names); undefined = unknown (fail closed). */
  workbookFacts(): WorkbookXmlFacts | undefined {
    return workbookExtras.get(this.workbook)?.workbookFacts;
  }

  /** The file's tab order has sheets that are not worksheets (chart or dialog sheets): positions of the tabs differ from ours. */
  hasOtherSheetTypes(): boolean {
    return this.wb.worksheets.some((ws, i) => typeof ws.orderNo === 'number' && ws.orderNo !== i);
  }

  /** Tab order (sheet ids). */
  sheetOrder(): SheetId[] {
    return this.sheets.map((s) => s.id);
  }

  /** The next free sheet number (`after.newIds.sheet` of a sheetAdd). */
  nextSheetNumber(): number {
    return this.maxSheetNumber + 1;
  }

  /** Adds an empty worksheet 's' + n named `name` at tab position `index` (display only; the ExcelJS workbook is not changed). */
  addSheet(n: number, name: string, index: number): void {
    const Worksheet = WorksheetClass as unknown as (new (o: object) => XWorksheet) | undefined;
    if (!Worksheet) throw new Error('addSheet: ExcelJS worksheets are not available');
    const id: SheetId = `s${n}`;
    if (this.sheetById.has(id)) throw new Error(`addSheet: sheet ${id} exists`);
    // A private stand-in workbook: the name setter only checks names against it (ours are checked by the planner).
    const ws = new Worksheet({ id: n, name, workbook: { _worksheets: [] } });
    const ctx: SheetContext = { ws, index, id, view: newSheetView(id, ws), arrays: [], lists: new Map(), dynamicArrays: new Set(), arrayRanges: [] };
    if (this.sheets.some((s) => s.view.formulas)) ctx.view.formulas = new Map();
    this.allSheets.set(id, ctx);
    this.maxSheetNumber = Math.max(this.maxSheetNumber, n);
    this.placeSheets([...this.sheets.slice(0, index), ctx, ...this.sheets.slice(index)]);
  }

  /** Puts the sheets in this tab order; sheets not listed are taken out (the undo of a sheetAdd). */
  setSheetOrder(order: readonly SheetId[], active?: SheetId): void {
    const next = order.map((id) => this.allSheets.get(id));
    if (next.some((s) => !s)) throw new Error('setSheetOrder: unknown sheet');
    this.placeSheets(next as SheetContext[]);
    const at = active === undefined ? -1 : (this.sheetById.get(active) ?? -1);
    if (at >= 0) this.meta.activeSheet = at;
  }

  private placeSheets(next: SheetContext[]): void {
    const active = this.sheets[this.meta.activeSheet]?.id;
    const metaById = new Map(this.sheets.map((s, i) => [s.id, this.meta.sheets[i]]));
    this.sheets = next;
    this.sheetById = new Map(next.map((s, i) => [s.id, i]));
    next.forEach((s, i) => (s.index = i));
    this.meta.sheets = next.map((s) => {
      const meta = metaById.get(s.id);
      return meta ? { ...meta, index: s.index } : this.safeSheetMeta(s);
    });
    const at = active === undefined ? -1 : (this.sheetById.get(active) ?? -1);
    this.meta.activeSheet = at >= 0 ? at : Math.max(0, this.meta.sheets.findIndex((s) => s.state === 'visible'));
  }

  /** Sheet properties set by edits (tab state, tab colour); a copy. */
  sheetPropsOf(id: SheetId): SheetProps {
    return { ...this.ctxOf(id)?.view.props };
  }

  /** Replaces the edited sheet properties and refreshes the sheet's meta. */
  setSheetProps(id: SheetId, props: SheetProps): void {
    const ctx = this.ctxOf(id);
    if (!ctx) throw new Error('setSheetProps: unknown sheet');
    ctx.view.props = { ...props };
    this.refreshSheet(id);
  }

  // ----- structure (v0.2.2, P4 S2b: EDITING `structure`, `sort`, `sheet ops`, `replace all`) -----

  /** The autoFilter range of a sheet now (an edit's, else the loaded one). */
  private autoFilterNow(ctx: SheetContext): Range | undefined {
    const moved = ctx.view.objects.autoFilter;
    return moved !== undefined ? (moved ?? undefined) : decodeAutoFilter(ctx.ws.autoFilter);
  }

  /** Every position-carrying object of a sheet now: what edits set, else as loaded. */
  private objectsNow(ctx: SheetContext): SheetObjects {
    const o = ctx.view.objects;
    const ws = ctx.ws;
    let pane: SheetObjects['pane'] = null;
    const view = ws.views?.[0] as (XView & { topLeftCell?: unknown }) | undefined;
    if (o.pane === undefined && view?.state === 'frozen') {
      const ySplit = clampInt(view.ySplit, 0, MAX_ROWS);
      const xSplit = clampInt(view.xSplit, 0, MAX_COLS);
      const top = typeof view.topLeftCell === 'string' ? decodeCell(view.topLeftCell) : undefined;
      pane = { xSplit, ySplit, topLeft: top ? { r: top.r, c: top.c } : { r: ySplit, c: xSplit } };
    }
    return {
      merges: o.merges ?? this.sheetMerges(ws),
      arrays: o.arrays ?? ctx.arrays.map((a) => ({ range: a.range, rowId: a.r, colId: a.c, dynamic: a.dynamic })),
      conditionalFormats: o.conditionalFormats ?? this.sheetConditionalFormats(ws),
      validations: o.validations ?? this.loadedValidationRules(ws),
      autoFilter: o.autoFilter !== undefined ? o.autoFilter : (decodeAutoFilter(ws.autoFilter) ?? null),
      filterCols: o.filterCols !== undefined ? o.filterCols : (this.structureFacts?.filterColumns.get(ctx.id)?.slice() ?? null),
      pane: o.pane !== undefined ? o.pane : pane,
      images: o.images ?? this.sheetImageObjects(ws),
      tables: o.tables ?? (ctx.tables ??= loadedTables(ws)),
    };
  }

  /** Every data validation rule of the loaded sheet (all types), with its ranges. */
  private loadedValidationRules(ws: XWorksheet): SheetObjects['validations'] {
    const model = ws.dataValidations?.model;
    if (!model) return [];
    const rule = (r: XDataValidation | undefined): { type: string | undefined; formulae: string[] } => ({
      type: r?.type,
      formulae: (r?.formulae ?? []).filter((f) => f !== undefined && f !== null).map((f) => String(f)),
    });
    const loaded = loadedValidations.get(model);
    if (loaded) return loaded.map(({ sqref, rule: r }) => ({ ranges: parseSqref(sqref.replace(/^range:/, '')), ...rule(r) }));
    // A workbook built in memory: one key per cell, merged back into ranges per rule.
    const cells = new Map<string, { r: number; c: number }[]>();
    const ranges = new Map<string, Range[]>();
    const listOf = <T>(map: Map<string, T[]>, k: string): T[] => {
      let list = map.get(k);
      if (!list) map.set(k, (list = []));
      return list;
    };
    for (const key in model) {
      const g = decodeRange(key.replace(/^range:/, ''));
      if (!g) continue;
      const k = JSON.stringify(rule(model[key]));
      if (g.r0 === g.r1 && g.c0 === g.c1) listOf(cells, k).push({ r: g.r0, c: g.c0 });
      else listOf(ranges, k).push(g);
    }
    cells.forEach((list, k) => listOf(ranges, k).push(...mergeCellsIntoRanges(list)));
    return [...ranges].map(([k, list]) => ({ ranges: list, ...(JSON.parse(k) as { type: string | undefined; formulae: string[] }) }));
  }

  /** The objects of a sheet now (see SheetObjects); throws for an unknown sheet. */
  objectsOf(id: SheetId): SheetObjects {
    const ctx = this.ctxOf(id);
    if (!ctx) throw new Error('objectsOf: unknown sheet');
    return this.objectsNow(ctx);
  }

  /** Sets object fields of a sheet (a field set to undefined = as loaded again). */
  setObjects(id: SheetId, next: Partial<SheetObjects>): void {
    const ctx = this.allSheets.get(id);
    if (!ctx) throw new Error('setObjects: unknown sheet');
    const o = ctx.view.objects as Record<string, unknown>;
    for (const [k, v] of Object.entries(next)) {
      if (v === undefined) delete o[k];
      else o[k] = v;
    }
    ctx.mergeIndex = undefined;
    ctx.lists.clear();
  }

  /** Builds SheetView.formulas (and the loaded used range) of every sheet whose formulas are in memory (once; big lazy sheets have none to build). */
  ensureFormulaIndex(): void {
    for (const ctx of this.allSheets.values()) {
      if (ctx.view.formulas || isLazyWorksheet(ctx.ws)) continue;
      const map = new Map<number, string>();
      // Plain loops: 100,000 x 50 cells are walked on the first structural edit (forEach callbacks are ~3x slower).
      const rowsList = ctx.ws._rows;
      for (let r = 0; r < rowsList.length; r++) {
        const cellsList = rowsList[r]?._cells;
        if (!cellsList) continue;
        for (let c = 0; c < cellsList.length; c++) {
          const xv = cellsList[c]?._value;
          if (!xv || xv.type !== VT.Formula) continue;
          const m = xv.model;
          let text: string | undefined;
          if (typeof m.formula === 'string' && m.formula) text = m.formula.startsWith('=') ? m.formula.slice(1) : m.formula;
          else if (typeof m.sharedFormula === 'string') {
            const master = decodeCell(m.sharedFormula);
            const mf = master ? ctx.ws._rows[master.r]?._cells[master.c]?._value?.model?.formula : undefined;
            if (master && typeof mf === 'string') text = translateFormula(mf.startsWith('=') ? mf.slice(1) : mf, r - master.r, c - master.c);
          }
          if (text !== undefined) map.set(cellKey(r, c), text);
        }
      }
      ctx.view.formulas = map;
      // The first structural edit also needs the loaded used range (usedThroughView): ~25 ms on 100,000 x 50.
      ctx.cellExtent ??= this.usedRange(ctx.ws, [], [], undefined, DEFAULT_COL_WIDTH_PX, ptToPx(DEFAULT_ROW_HEIGHT_PT));
    }
  }

  /**
   * Visits the formulas of a sheet as they are now: loaded ones (SheetView.formulas; cells the overlay replaces are left
   * out) then typed ones (overlay; `o` = the entry). Call ensureFormulaIndex first.
   */
  forEachFormula(id: SheetId, visit: (key: number, rowId: number, colId: number, text: string, o: CellOverride | undefined) => void): void {
    const view = this.allSheets.get(id)?.view;
    if (!view) return;
    for (const [key, text] of view.formulas ?? []) {
      const o = view.over.get(key);
      if (o && !isStyleOnly(o)) continue;
      const rowId = Math.floor(key / CELL_KEY_COLS);
      visit(key, rowId, key - rowId * CELL_KEY_COLS, text, undefined);
    }
    for (const [key, o] of view.over) {
      if (o.f === undefined) continue;
      const rowId = Math.floor(key / CELL_KEY_COLS);
      visit(key, rowId, key - rowId * CELL_KEY_COLS, o.f, o);
    }
  }

  /** Sets (or removes, undefined) one SheetView.formulas entry; returns the one it replaced. */
  setFormulaEntry(id: SheetId, key: number, text: string | undefined): string | undefined {
    const view = this.allSheets.get(id)?.view;
    if (!view?.formulas) throw new Error('setFormulaEntry: no formula index');
    const prev = view.formulas.get(key);
    if (text === undefined) view.formulas.delete(key);
    else view.formulas.set(key, text);
    return prev;
  }

  /** Sets (or removes) one overlay entry of any sheet (deleted ones too); returns the one it replaced. */
  setOverrideById(id: SheetId, key: number, o: CellOverride | undefined): CellOverride | undefined {
    const view = this.allSheets.get(id)?.view;
    if (!view) throw new Error('setOverrideById: unknown sheet');
    const prev = view.over.get(key);
    const rowId = Math.floor(key / CELL_KEY_COLS);
    setOverride(view, rowId, key - rowId * CELL_KEY_COLS, o);
    return prev;
  }

  /** Defined names now (file syntax), or undefined when they could not be read (callers fail closed). */
  definedNamesNow(): DefinedName[] | undefined {
    if (this.names) return this.names;
    const extras = workbookExtras.get(this.workbook);
    if (extras) return extras.workbookFacts?.names;
    // A workbook built in memory (not loaded from a file): only an empty ExcelJS name list is known for sure.
    const model = (this.wb.definedNames as { model?: unknown[] } | undefined)?.model;
    return Array.isArray(model) && model.length ? undefined : [];
  }

  /** (v0.2.2) The defined names now: name and formula text (file syntax), in file order. */
  definedNames(): { name: string; text: string }[] {
    return (this.definedNamesNow() ?? []).map((n) => ({ name: n.name, text: n.text }));
  }

  /** The defined names an edit set (undefined = as loaded). */
  definedNamesEdited(): DefinedName[] | undefined {
    return this.names;
  }

  /** Replaces the defined names (undefined = as loaded). */
  setDefinedNames(names: DefinedName[] | undefined): void {
    this.names = names?.slice();
    this.links.clear();
    for (const ctx of this.sheets) ctx.lists.clear();
  }

  /** The loaded sheet a localSheetId names (its position in workbook.xml <sheets>, chart sheets counted), or undefined. */
  sheetIdOfLocal(local: number): SheetId | undefined {
    const index = this.wb.worksheets.findIndex((ws, i) => (typeof ws.orderNo === 'number' ? ws.orderNo : i) === local);
    return index < 0 ? undefined : this.loadedIds[index];
  }

  /** Column ids of the cells that exist in a content row (loaded or in the overlay), any order. */
  rowCellIds(id: SheetId, rowId: number): number[] {
    const ctx = this.ctxOf(id);
    if (!ctx) return [];
    const out: number[] = [];
    const cells = rowId < NEW_ROW_BASE ? ctx.ws._rows[rowId]?._cells : undefined;
    if (cells) for (let c = 0; c < cells.length; c++) if (cells[c]) out.push(c);
    const extra = ctx.view.overRows.get(rowId);
    if (extra) for (const c of extra) if (!cells?.[c]) out.push(c);
    return out;
  }

  /** = rowCellIds limited to the column ids of `set`, without building an array (structure checks visit 100,000 rows). */
  rowCellIdsIn(id: SheetId, rowId: number, set: ColSet, visit: (colId: number) => void): void {
    const ctx = this.ctxOf(id);
    if (!ctx) return;
    const cells = rowId < NEW_ROW_BASE ? ctx.ws._rows[rowId]?._cells : undefined;
    const extra = ctx.view.overRows.get(rowId);
    if (set.ids.length <= 16) {
      for (let k = 0; k < set.ids.length; k++) if (cells?.[set.ids[k]] || extra?.has(set.ids[k])) visit(set.ids[k]);
      return;
    }
    if (cells) for (let c = set.from; c < cells.length; c++) if (set.flag[c] && cells[c]) visit(c);
    if (extra) for (const c of extra) if (set.flag[c] && !cells?.[c]) visit(c);
  }

  /** Content row ids that have cells (loaded rows and overlay rows), any order. */
  contentRowIds(id: SheetId): number[] {
    const ctx = this.ctxOf(id);
    if (!ctx) return [];
    const out: number[] = [];
    ctx.ws._rows.forEach((row, r) => {
      if (row && row._cells.length) out.push(r);
    });
    for (const rowId of ctx.view.overRows.keys()) if (!ctx.ws._rows[rowId]?._cells.length) out.push(rowId);
    return out;
  }

  /** The loaded cell (rowId, colId) has a note (legacy or threaded). */
  noteById(id: SheetId, rowId: number, colId: number): boolean {
    const ctx = this.ctxOf(id);
    if (!ctx) return false;
    if (ctx.threadedNotes?.has(rowId * MAX_COLS + colId)) return true;
    const cell = rowId < NEW_ROW_BASE && colId < NEW_COL_BASE ? ctx.ws._rows[rowId]?._cells[colId] : undefined;
    return !!cell && !!noteText(cell);
  }

  /** The sheet shows threaded comments (structural edits are refused there until they are checked in Excel, D-074 a). */
  hasThreadedNotes(id: SheetId): boolean {
    return !!this.ctxOf(id)?.threadedNotes?.size;
  }

  /** The value a sort compares for the cell (rowId, colId): its content now (a formula: its cached result). */
  valueById(id: SheetId, rowId: number, colId: number): FileValue | undefined {
    const ctx = this.ctxOf(id);
    if (!ctx) return undefined;
    // overRows first: a Map.get with a small row id is much faster than one with a big cell key (sort: 100,000 rows).
    const o = ctx.view.overRows.get(rowId)?.has(colId) ? ctx.view.over.get(cellKey(rowId, colId)) : undefined;
    if (o && !isStyleOnly(o)) {
      if (o.t === 'e') return typeof o.v === 'string' ? { t: 'e', v: o.v } : undefined;
      if (o.t === 'z' || o.v === undefined || o.v === null) return undefined;
      return typeof o.v === 'number' ? { t: 'n', v: o.v } : typeof o.v === 'boolean' ? { t: 'b', v: o.v } : { t: 's', v: String(o.v) };
    }
    const cell = rowId < NEW_ROW_BASE && colId < NEW_COL_BASE ? ctx.ws._rows[rowId]?._cells[colId] : undefined;
    if (!cell) return undefined;
    const xv = cell._value;
    const m = xv.model;
    switch (xv.type) {
      case VT.Number:
        return typeof m.value === 'number' ? { t: 'n', v: m.value } : undefined;
      case VT.Date: {
        const serial = m.value instanceof Date ? this.dateSerial(m.value) : undefined;
        return serial === undefined ? undefined : { t: 'n', v: serial };
      }
      case VT.String:
      case VT.SharedString:
        return typeof m.value === 'string' ? { t: 's', v: m.value } : undefined;
      case VT.RichText:
        return { t: 's', v: richTextPlain(m.value) };
      case VT.Boolean:
        return typeof m.value === 'boolean' ? { t: 'b', v: m.value } : undefined;
      case VT.Error:
        return { t: 'e', v: String((m.value as { error?: unknown } | undefined)?.error ?? '#VALUE!') };
      case VT.Hyperlink:
        return typeof m.text === 'string' ? { t: 's', v: m.text } : typeof m.text === 'number' ? { t: 'n', v: m.text } : undefined;
      case VT.Formula:
        return this.resultValue(m.result);
      default:
        return undefined;
    }
  }

  /**
   * out[k] = the value of the loaded number cell (rowIds[k], colId) when it has no overlay entry, else NaN (ask
   * valueById). Sort keys of 100,000 rows without an object per row.
   */
  numbersById(id: SheetId, rowIds: ArrayLike<number>, colId: number, out: Float64Array): void {
    out.fill(NaN);
    const ctx = this.ctxOf(id);
    if (!ctx || colId >= NEW_COL_BASE) return;
    const rows = ctx.ws._rows;
    const overRows = ctx.view.overRows;
    for (let k = 0; k < rowIds.length; k++) {
      const rowId = rowIds[k];
      if (rowId >= NEW_ROW_BASE || overRows.get(rowId)?.has(colId)) continue;
      const xv = rows[rowId]?._cells[colId]?._value;
      if (xv && xv.type === VT.Number && typeof xv.model.value === 'number') out[k] = xv.model.value;
    }
  }

  /** Is the row at logical position r hidden (its own hidden flag or a 0 height)? */
  rowHiddenAt(id: SheetId, r: number): boolean {
    const ctx = this.ctxOf(id);
    if (!ctx) return false;
    const rowId = ctx.view.rowMap.get(r);
    const size = ctx.view.rowProps.get(rowId)?.size;
    if (size === 0) return true;
    const row = rowId < NEW_ROW_BASE ? ctx.ws._rows[rowId] : undefined;
    return !!row && (!!row.hidden || (size === undefined && row.height === 0));
  }

  /** Row ids (rowMap ids) where rowHiddenAt is true, in one pass (sort: no lookup per row of 100,000). */
  hiddenRowIds(id: SheetId): Set<number> {
    const out = new Set<number>();
    const ctx = this.ctxOf(id);
    if (!ctx) return out;
    const props = ctx.view.rowProps;
    for (const [rowId, p] of props) if (p.size === 0) out.add(rowId);
    ctx.ws._rows.forEach((row, rowId) => {
      if (row && (row.hidden || (row.height === 0 && props.get(rowId)?.size === undefined))) out.add(rowId);
    });
    return out;
  }

  /**
   * (0.2.2) Formula results shown now can be out of date: a value or formula was edited (nothing here calculates), rows or columns
   * moved (COUNTIF(A:A,A2) and ROW() keep their text, not their result), or the file asks for a full calculation.
   */
  resultsOutdated(): boolean {
    if (this.workbookFacts()?.recalc) return true;
    for (const { view } of this.sheets) {
      if (viewMoved(view)) return true;
      for (const o of view.over.values()) if (!isStyleOnly(o)) return true;
    }
    return false;
  }

  /**
   * (0.2.2, sort) The borders of the cells of content rows, columns c0..c1, as text per row ('' = none; rows with the same borders have
   * the same text). ExcelJS shares the style object of a format, so 100,000 rows need one look per object.
   */
  rowBorders(id: SheetId, rowIds: ArrayLike<number>, c0: number, c1: number): string[] {
    const ctx = this.ctxOf(id);
    if (!ctx) return [];
    const { view, ws } = ctx;
    let loaded = borderedSheets.get(ws);
    if (loaded === undefined) {
      loaded = (ws._columns ?? []).some((col) => col?.style?.border) || ws._rows.some((row) => !!row && (!!row.style?.border || row._cells.some((cell) => cell?.style?.border)));
      borderedSheets.set(ws, loaded);
    }
    if (!loaded && !this.styleTable.styles.some((style) => style.border)) return new Array<string>(rowIds.length).fill('');
    const byText = new Map<string, number>();
    const byStyle = new Map<number, number>();
    const byObject = new Map<object, number>();
    const ofIndex = (style: number): number => {
      let n = byStyle.get(style);
      if (n === undefined) {
        const border = this.styleTable.styles[style]?.border;
        const text = border ? JSON.stringify(Object.entries(border).map(([line, edge]) => [line, edge?.style, edge?.color]).sort()) : '';
        if (text && !byText.has(text)) byText.set(text, byText.size + 1);
        byStyle.set(style, (n = text ? (byText.get(text) as number) : 0));
      }
      return n;
    };
    const colIds = Array.from({ length: c1 - c0 + 1 }, (_, k) => view.colMap.get(c0 + k));
    const styledCols = this.styledLines(id, 'col').length > 0;
    const out: string[] = new Array(rowIds.length);
    for (let i = 0; i < rowIds.length; i++) {
      const rowId = rowIds[i];
      const row = rowId < NEW_ROW_BASE ? ws._rows[rowId] : undefined;
      const over = view.overRows.get(rowId);
      const styledLine = styledCols || (!!row && !isStyleEmpty(row.style)) || view.rowProps.get(rowId)?.s !== undefined;
      let text = '';
      for (const colId of colIds) {
        const cell = colId < NEW_COL_BASE ? row?._cells[colId] : undefined;
        const s = over?.has(colId) ? view.over.get(cellKey(rowId, colId))?.s : undefined;
        let n = 0;
        if (s !== undefined) n = ofIndex(s);
        else if (cell) {
          if (cell.style?.border) {
            const known = byObject.get(cell.style);
            n = known ?? ofIndex(this.baseStyleIndex(ctx, cell, rowId, colId));
            if (known === undefined) byObject.set(cell.style, n);
          }
        } else if (styledLine) n = ofIndex(this.baseStyleIndex(ctx, undefined, rowId, colId));
        if (n) text += `${colId}:${n} `;
      }
      out[i] = text;
    }
    return out;
  }

  /** The loaded cell at logical (r, c) holds rich text (a replace would drop its formatting runs). */
  isRichTextAt(id: SheetId, r: number, c: number): boolean {
    const st = this.cellState(id, r, c);
    const ctx = this.ctxOf(id);
    if (!st || !ctx || (st.override && !isStyleOnly(st.override))) return false;
    const cell = st.rowId < NEW_ROW_BASE && st.colId < NEW_COL_BASE ? ctx.ws._rows[st.rowId]?._cells[st.colId] : undefined;
    return cell?._value.type === VT.RichText;
  }

  /**
   * (v0.2.2) The loaded format of the cell at logical (r, c) has quotePrefix (text typed with a leading apostrophe);
   * undefined = FileStudio cannot tell (the cell or its format was changed by an edit, or the styles were not readable).
   */
  quotePrefixAt(id: SheetId, r: number, c: number): boolean | undefined {
    const st = this.cellState(id, r, c);
    const ctx = this.ctxOf(id);
    if (!st || !ctx || st.override) return undefined;
    const extras = workbookExtras.get(this.workbook);
    if (!extras) return false; // built in memory: no file formats
    const set = extras.raw?.xfQuotePrefix;
    if (!set) return undefined;
    const style = st.rowId < NEW_ROW_BASE && st.colId < NEW_COL_BASE ? ctx.ws._rows[st.rowId]?._cells[st.colId]?.style : undefined;
    const loaded = style ? extras.xfByStyle.get(style) : undefined;
    if (loaded) return set.has(loaded.xf);
    if (!style || !Object.keys(style).length) return set.has(0); // no s attribute (ExcelJS: no or an empty object): cell format 0
    return set.size ? undefined : false;
  }

  /** A number in this format reads differently in Excel's formula bar (a date, a time, a percentage). */
  numberEditsDifferently(fmt: string): boolean {
    return fmt !== 'General' && (this.formatter.isDate(fmt) || isPercentFormat(fmt));
  }

  /** Some big (lazy) sheet has formulas (or it could not tell): FileStudio cannot check or rewrite them. */
  lazyFormulas(): boolean {
    return this.sheets.some((ctx) => lazySheetHasFormula(ctx.ws) === true);
  }

  /** Raises the next new row / column id of a sheet (redo of an insert reuses the ids the plan chose). */
  claimIds(id: SheetId, axis: 'row' | 'col', end: number): void {
    const view = this.allSheets.get(id)?.view;
    if (!view) throw new Error('claimIds: unknown sheet');
    if (axis === 'row') view.nextRowId = Math.max(view.nextRowId, end);
    else view.nextColId = Math.max(view.nextColId, end);
  }

  /**
   * Puts a copy of sheet `src` named `name` with id 's' + n at tab position `index` (display only). The copy shares the
   * loaded worksheet (never changed) and gets copies of the view (maps, overlay, sizes, objects, formulas). Redo brings
   * back the copy made the first time (later edits of the copy were undone before).
   */
  duplicateSheet(src: SheetId, n: number, name: string, index: number): void {
    const id: SheetId = `s${n}`;
    if (this.sheetById.has(id)) throw new Error(`duplicateSheet: sheet ${id} exists`);
    let ctx = this.allSheets.get(id);
    if (!ctx) {
      const from = this.ctxOf(src);
      if (!from) throw new Error('duplicateSheet: unknown sheet');
      const v = from.view;
      const view: SheetView = {
        ...v,
        id,
        rowMap: v.rowMap.clone(),
        contentMap: v.contentMap.clone(),
        colMap: v.colMap.clone(),
        over: new Map(v.over),
        overRows: new Map([...v.overRows].map(([k, set]) => [k, new Set(set)])),
        rowProps: new Map(v.rowProps),
        colProps: new Map(v.colProps),
        objects: { ...this.objectsNow(from) },
        props: v.props.tabColor === undefined ? { name } : { name, tabColor: v.props.tabColor },
        formulas: v.formulas ? new Map(v.formulas) : undefined,
      };
      ctx = { ...from, index, id, view, lists: new Map(), mergeIndex: undefined, loadedExtent: undefined, cellExtent: undefined };
      this.allSheets.set(id, ctx);
    }
    this.maxSheetNumber = Math.max(this.maxSheetNumber, n);
    this.placeSheets([...this.sheets.slice(0, index), ctx, ...this.sheets.slice(index)]);
  }

  /** Used range of a sheet whose rows or columns moved: loaded cells through the maps, overlay cells and objects now. */
  private usedThroughView(ctx: SheetContext, colPx: number, rowPx: number): { rowCount: number; colCount: number } {
    const v = ctx.view;
    const base = (ctx.cellExtent ??= this.usedRange(ctx.ws, [], [], undefined, colPx, rowPx));
    let rows = Math.max(mapExtent(v.contentMap, base.rowCount), mapExtent(v.rowMap, base.rowCount));
    let cols = mapExtent(v.colMap, base.colCount);
    for (const [rowId, colIds] of v.overRows) {
      for (const colId of colIds) {
        const o = v.over.get(cellKey(rowId, colId));
        if (!o || !((o.t !== undefined && o.t !== 'z' && o.v !== undefined && o.v !== null) || o.f !== undefined || !!o.s)) continue;
        const r = v.contentMap.positionOf(rowId);
        const c = v.colMap.positionOf(colId);
        if (r < 0 || c < 0) continue;
        rows = Math.max(rows, r + 1);
        cols = Math.max(cols, c + 1);
      }
    }
    const o = this.objectsNow(ctx);
    const ext = this.objectsExtent(o.merges, o.images.filter((x) => x.anchor.src).map((x) => x.anchor), o.autoFilter ?? undefined, colPx, rowPx);
    return { rowCount: Math.max(1, rows, ext.rows), colCount: Math.max(1, cols, ext.cols) };
  }

  getRows(sheet: number, start: number, end: number, c0?: number, c1?: number): { rows: RowData[]; styles: [number, CellStyle][] } {
    const ctx = this.sheets[sheet];
    if (!ctx) {
      return { rows: [], styles: [] };
    }
    // (v0.2.0) A sheet with edits reads through its view; an unedited one keeps the loop below (identity fast path).
    if (!viewIsPlain(ctx.view)) return this.getRowsThroughView(ctx, start, end, c0, c1);
    const xrows = ctx.ws._rows;
    const lo = Math.max(0, Math.floor(start) || 0);
    const hi = Math.min(Math.floor(end) || 0, xrows.length, MAX_ROWS);
    const [colLo, colHi] = columnWindow(c0, c1);
    // Multi-cell legacy array formulas reaching into this window (their other cells show the formula too).
    const arrays = ctx.arrayRanges.length ? ctx.arrayRanges.filter((a) => a.range.r0 < hi && a.range.r1 >= lo) : [];
    const rows: RowData[] = [];
    const used = new Set<number>();
    for (let r = lo; r < hi; r++) {
      const row = xrows[r];
      if (!row) {
        continue;
      }
      const cells: CellData[] = [];
      const xcells = row._cells;
      const last = Math.min(xcells.length - 1, colHi);
      for (let c = colLo; c <= last; c++) {
        const cell = xcells[c];
        if (!cell) {
          continue;
        }
        const data = this.safeCellData(cell, r, c, ctx);
        if (data) {
          if (arrays.length && data.f === undefined) this.markArrayMember(data, r, c, arrays, ctx);
          cells.push(data);
          if (data.s) used.add(data.s);
        }
      }
      if (cells.length) {
        rows.push({ r, cells });
      }
    }
    return { rows, styles: this.styleTable.entries(used) };
  }

  // ----- reading through a sheet view (v0.2.0, EDITING) -----

  /** getRows for a sheet with edits: positions go through the view's maps, the overlay replaces and adds cells. */
  private getRowsThroughView(ctx: SheetContext, start: number, end: number, c0?: number, c1?: number): { rows: RowData[]; styles: [number, CellStyle][] } {
    const view = ctx.view;
    const lo = Math.max(0, Math.floor(start) || 0);
    const hi = Math.min(Math.floor(end) || 0, viewRowLimit(view), MAX_ROWS);
    const [colLo, colHi] = columnWindow(c0, c1);
    // Multi-cell legacy array formulas reaching into this window, at their current positions (master = top-left, by id).
    const arrays: ArrayFormulaInfo[] = !ctx.arrayRanges.length
      ? []
      : view.objects.arrays
        ? view.objects.arrays.filter((a) => !a.dynamic && (a.range.r0 !== a.range.r1 || a.range.c0 !== a.range.c1) && a.range.r0 < hi && a.range.r1 >= lo).map((a) => ({ r: a.rowId, c: a.colId, range: a.range, dynamic: false }))
        : ctx.arrayRanges.filter((a) => a.range.r0 < hi && a.range.r1 >= lo);
    const rows: RowData[] = [];
    const used = new Set<number>();
    for (let r = lo; r < hi; r++) {
      const rowId = view.contentMap.get(r);
      const cells: CellData[] = [];
      this.visitRowCells(ctx, rowId, colLo, colHi, (c, cell, colId, o) => {
        const styleOnly = !!o && isStyleOnly(o);
        const data = o && !styleOnly ? this.overrideCellData(ctx, cell, rowId, colId, c, o) : styleOnly ? this.styleOnlyCellData(ctx, cell, rowId, colId, c, o as CellOverride) : cell ? this.safeCellData(cell, rowId, colId, ctx) : undefined;
        if (data) {
          data.c = c;
          if ((!o || styleOnly) && arrays.length && data.f === undefined) this.markArrayMember(data, r, c, arrays, ctx, !!view.objects.arrays);
          cells.push(data);
          if (data.s) used.add(data.s);
        }
        return true;
      });
      if (cells.length) rows.push({ r, cells });
    }
    return { rows, styles: this.styleTable.entries(used) };
  }

  /**
   * Visits the cells of one content row that exist (in the base workbook or in the overlay) with logical column in
   * [colLo, colHi], ascending. `visit(c, base cell, column id, override)` returns false to stop.
   */
  private visitRowCells(
    ctx: SheetContext,
    rowId: number,
    colLo: number,
    colHi: number,
    visit: (c: number, cell: XCell | undefined, colId: number, o: CellOverride | undefined) => boolean,
  ): void {
    const view = ctx.view;
    const brow = rowId < NEW_ROW_BASE ? ctx.ws._rows[rowId] : undefined;
    const extra = view.overRows.get(rowId);
    if (!brow && !extra) return;
    const cells = brow?._cells ?? [];
    if (view.colMap.identity) {
      // Logical column = column id: the base cells in order, the overlay-only cells merged in.
      const ex = extra ? [...extra].filter((id) => id >= colLo && id <= colHi && !cells[id]).sort((a, b) => a - b) : [];
      let k = 0;
      const last = Math.min(cells.length - 1, colHi);
      for (let c = colLo; c <= last; c++) {
        while (k < ex.length && ex[k] < c) {
          if (!visit(ex[k], undefined, ex[k], view.over.get(cellKey(rowId, ex[k])))) return;
          k++;
        }
        const cell = cells[c];
        if (!cell) continue; // an overlay-only cell is visited through `ex`
        const o = extra?.has(c) ? view.over.get(cellKey(rowId, c)) : undefined;
        if (!visit(c, cell, c, o)) return;
      }
      for (; k < ex.length; k++) if (!visit(ex[k], undefined, ex[k], view.over.get(cellKey(rowId, ex[k])))) return;
      return;
    }
    // (v0.2.2) Moved columns: the existing cells of the row (by column id) at their positions, in position order.
    const found: [c: number, colId: number][] = [];
    for (let colId = 0; colId < cells.length; colId++) {
      if (!cells[colId]) continue;
      const c = view.colMap.positionOf(colId);
      if (c >= colLo && c <= colHi) found.push([c, colId]);
    }
    if (extra) {
      for (const colId of extra) {
        if (colId < cells.length && cells[colId]) continue;
        const c = view.colMap.positionOf(colId);
        if (c >= colLo && c <= colHi) found.push([c, colId]);
      }
    }
    found.sort((a, b) => a[0] - b[0]);
    for (const [c, colId] of found) {
      const cell = colId < NEW_COL_BASE ? cells[colId] : undefined;
      const o = extra?.has(colId) ? view.over.get(cellKey(rowId, colId)) : undefined;
      if (!visit(c, cell, colId, o)) return;
    }
  }

  /** Style index a cell has before any override: its own style, else the row's / column's default for a missing cell. */
  private baseStyleIndex(ctx: SheetContext, cell: XCell | undefined, rowId: number, colId: number): number {
    if (cell) return this.styleTable.indexOf(cell.style);
    return this.lineStyle(ctx, 'row', rowId) ?? this.lineStyle(ctx, 'col', colId) ?? 0;
  }

  /** (v0.2.2) The own format of a row / column (an edit's first, else the loaded one); undefined = it has none. */
  private lineStyle(ctx: SheetContext, axis: 'row' | 'col', id: number): number | undefined {
    const set = (axis === 'row' ? ctx.view.rowProps : ctx.view.colProps).get(id)?.s;
    if (set !== undefined) return set;
    const line = axis === 'row' ? (id < NEW_ROW_BASE ? ctx.ws._rows[id] : undefined) : id < NEW_COL_BASE ? ctx.ws._columns?.[id] : undefined;
    return line && !isStyleEmpty(line.style) ? this.styleTable.indexOf(line.style) : undefined;
  }

  /** A cell the overlay replaces: its content comes from the override, its style / note from the override / the base cell. */
  private overrideCellData(ctx: SheetContext, cell: XCell | undefined, rowId: number, colId: number, c: number, o: CellOverride): CellData | undefined {
    const s = o.s ?? this.baseStyleIndex(ctx, cell, rowId, colId);
    const fmt = this.styleTable.styles[s].numFmt ?? 'General';
    let out: CellData;
    if (o.f !== undefined) {
      out = o.v === undefined || o.v === null ? { c, t: 's', v: '', w: '' } : this.overrideValueCell(c, o, fmt);
      // Overrides keep the FILE syntax (_xlfn. prefixes); the grid shows the formula without them, as for loaded cells.
      out.f = displayFormula(o.f);
      if (o.calc) out.calc = o.calc;
      const link = this.normalizeLink(hyperlinkFormulaTarget(out.f));
      if (link) out.link = link;
    } else if (o.t === 'z' || o.v === undefined || o.v === null) {
      out = { c, t: 'z' };
    } else {
      out = this.overrideValueCell(c, o, fmt);
      // A hyperlink stays on its cell when the text is replaced (the link is a property of the cell).
      const link = cell && cell._value.type === VT.Hyperlink ? this.normalizeLink(cell._value.model.hyperlink) : undefined;
      if (link) out.link = link;
    }
    if (s) out.s = s;
    const note = ctx.threadedNotes?.get(rowId * MAX_COLS + colId) ?? (cell ? noteText(cell) : undefined);
    if (note) out.note = note;
    if (out.t === 'z' && !out.s && !out.note && !this.lineHasFormat(ctx, rowId, colId)) return undefined;
    return out;
  }

  /** (v0.2.2) A cell whose format an edit changed: the loaded content with the override's style (an empty cell shows only the style). */
  private styleOnlyCellData(ctx: SheetContext, cell: XCell | undefined, rowId: number, colId: number, c: number, o: CellOverride): CellData | undefined {
    const s = o.s ?? this.baseStyleIndex(ctx, cell, rowId, colId);
    // The loaded content, shown in the new style's number format.
    let out = cell ? this.safeCellData(cell, rowId, colId, ctx, s === this.styleTable.indexOf(cell.style) ? undefined : s) : undefined;
    if (!out) out = { c, t: 'z' };
    if (s) out.s = s;
    else delete out.s;
    // An empty cell in a formatted row / column is sent even with the default style: else the grid shows the line's format.
    if (out.t === 'z' && !out.s && !out.note && !this.lineHasFormat(ctx, rowId, colId)) return undefined;
    return out;
  }

  private lineHasFormat(ctx: SheetContext, rowId: number, colId: number): boolean {
    return !!this.lineStyle(ctx, 'row', rowId) || !!this.lineStyle(ctx, 'col', colId);
  }

  private overrideValueCell(c: number, o: CellOverride, fmt: string): CellData {
    if (o.t === 'e') return { c, t: 'e', v: String(o.v), w: String(o.v) };
    return this.valueCell(c, o.v, fmt, undefined);
  }

  /** Stats contribution of an overridden cell (same meaning as statValue). */
  private overrideStat(o: CellOverride): StatValue {
    if (o.f !== undefined) {
      if (o.t === 'e') return 'error';
      return typeof o.v === 'number' ? (Number.isFinite(o.v) ? o.v : 'error') : null;
    }
    if (o.t === 'z' || o.v === undefined || o.v === null) return undefined;
    if (o.t === 'e') return 'error';
    return typeof o.v === 'number' ? (Number.isFinite(o.v) ? o.v : 'error') : null;
  }

  /** A cell inside a multi-cell legacy array formula shows the range's formula, as Excel's formula bar does. */
  private markArrayMember(data: CellData, r: number, c: number, arrays: readonly ArrayFormulaInfo[], ctx: SheetContext, moved = false): void {
    for (const a of arrays) {
      const g = a.range;
      // `moved`: (a.r, a.c) are the master's ids and the range is at its current position (master = its top-left cell).
      if (r < g.r0 || r > g.r1 || c < g.c0 || c > g.c1 || (moved ? r === g.r0 && c === g.c0 : r === a.r && c === a.c)) continue;
      const master = ctx.ws._rows[a.r]?._cells[a.c]?._value;
      if (master?.model?.shareType !== 'array') return; // the master is gone (an edit since loading)
      const f = this.formulaText(master, a.r, a.c, ctx);
      if (f) {
        data.f = f;
        data.array = true;
      }
      return;
    }
  }

  getStats(sheet: number, ranges: Range[]): SelectionStats {
    const acc = new StatsAccumulator();
    const ctx = this.sheets[sheet];
    if (!ctx) {
      return acc.result();
    }
    if (!viewIsPlain(ctx.view)) return this.getStatsThroughView(ctx, ranges, acc);
    const xrows = ctx.ws._rows;
    forEachRangeRow(ranges, xrows.length, MAX_COLS, (r, c0, c1) => {
      const row = xrows[r];
      if (!row) {
        return true;
      }
      const cells = row._cells;
      const hi = Math.min(c1, cells.length - 1);
      for (let c = c0; c <= hi; c++) {
        if (!acc.tick()) {
          return false;
        }
        const cell = cells[c];
        if (cell) {
          acc.add(this.statValue(cell));
        }
      }
      return true;
    });
    if (acc.hasNumbers) {
      acc.numFmt = this.firstNumberFormat(ctx, ranges);
    }
    return acc.result((fmt, value) => this.formatter.number(fmt, value));
  }

  /** getStats for a sheet with edits (see getRowsThroughView). */
  private getStatsThroughView(ctx: SheetContext, ranges: Range[], acc: StatsAccumulator): SelectionStats {
    const view = ctx.view;
    forEachRangeRow(ranges, viewRowLimit(view), MAX_COLS, (r, c0, c1) => {
      let go = true;
      this.visitRowCells(ctx, view.contentMap.get(r), c0, c1, (_c, cell, _colId, o) => {
        if (!acc.tick()) return (go = false);
        acc.add(o && !isStyleOnly(o) ? this.overrideStat(o) : cell ? this.statValue(cell) : undefined);
        return true;
      });
      return go;
    });
    if (acc.hasNumbers) {
      acc.numFmt = this.firstNumberFormat(ctx, ranges);
    }
    return acc.result((fmt, value) => this.formatter.number(fmt, value));
  }

  /**
   * Number format of the first numeric cell in the selection's own order (range by range, each one row by row), in
   * which Excel 16 shows Sum / Average / Min / Max: 'D1,D4' with a date in D1 sums as a date, 'D4,D1' as D4's General.
   * Undefined when the search passes the stats' work cap.
   */
  private firstNumberFormat(ctx: SheetContext, ranges: readonly Range[]): string | undefined {
    if (!viewIsPlain(ctx.view)) return this.firstNumberFormatThroughView(ctx, ranges);
    const xrows = ctx.ws._rows;
    let work = 0;
    for (const g of ranges) {
      if (!g || ![g.r0, g.r1, g.c0, g.c1].every((n) => typeof n === 'number' && Number.isFinite(n))) {
        continue;
      }
      const r1 = Math.min(xrows.length - 1, Math.floor(Math.max(g.r0, g.r1)));
      const c0 = Math.max(0, Math.floor(Math.min(g.c0, g.c1)));
      const c1 = Math.min(MAX_COLS - 1, Math.floor(Math.max(g.c0, g.c1)));
      for (let r = Math.max(0, Math.floor(Math.min(g.r0, g.r1))); r <= r1; r++) {
        if (++work > STATS_CELL_CAP) {
          return undefined;
        }
        const cells = xrows[r]?._cells;
        if (!cells) {
          continue;
        }
        const hi = Math.min(c1, cells.length - 1);
        for (let c = c0; c <= hi; c++) {
          const cell = cells[c];
          if (++work > STATS_CELL_CAP) {
            return undefined;
          }
          if (cell && typeof this.statValue(cell) === 'number') {
            return this.statNumFmt(cell);
          }
        }
      }
    }
    return undefined;
  }

  private firstNumberFormatThroughView(ctx: SheetContext, ranges: readonly Range[]): string | undefined {
    const view = ctx.view;
    const limit = viewRowLimit(view);
    let work = 0;
    for (const g of ranges) {
      if (!g || ![g.r0, g.r1, g.c0, g.c1].every((n) => typeof n === 'number' && Number.isFinite(n))) {
        continue;
      }
      const r1 = Math.min(limit - 1, Math.floor(Math.max(g.r0, g.r1)));
      const c0 = Math.max(0, Math.floor(Math.min(g.c0, g.c1)));
      const c1 = Math.min(MAX_COLS - 1, Math.floor(Math.max(g.c0, g.c1)));
      for (let r = Math.max(0, Math.floor(Math.min(g.r0, g.r1))); r <= r1; r++) {
        if (++work > STATS_CELL_CAP) {
          return undefined;
        }
        const rowId = view.contentMap.get(r);
        let found: string | undefined;
        this.visitRowCells(ctx, rowId, c0, c1, (_c, cell, colId, o) => {
          if (++work > STATS_CELL_CAP) return false;
          if (o && !isStyleOnly(o)) {
            if (this.overrideStat(o) !== undefined && typeof this.overrideStat(o) === 'number') {
              found = this.styleTable.styles[o.s ?? this.baseStyleIndex(ctx, cell, rowId, colId)].numFmt ?? 'General';
              return false;
            }
          } else if (o && cell && typeof this.statValue(cell) === 'number') {
            found = this.styleTable.styles[o.s ?? this.baseStyleIndex(ctx, cell, rowId, colId)].numFmt ?? 'General';
            return false;
          } else if (cell && typeof this.statValue(cell) === 'number') {
            found = this.statNumFmt(cell);
            return false;
          }
          return true;
        });
        if (found !== undefined) return found;
        if (work > STATS_CELL_CAP) return undefined;
      }
    }
    return undefined;
  }

  // ----- sheet meta -----

  /** Sheet meta; a sheet with unexpected data degrades to a plain grid instead of failing the workbook. */
  private safeSheetMeta(ctx: SheetContext): SheetMeta {
    try {
      return this.buildSheetMeta(ctx);
    } catch {
      const ws = ctx.ws;
      let colCount = 1;
      ws._rows?.forEach((row) => {
        if (row?._cells && row._cells.length > colCount) colCount = row._cells.length;
      });
      return {
        index: ctx.index,
        id: ctx.id,
        name: ctx.view.props.name ?? String(ws.name ?? `Sheet${ctx.index + 1}`),
        state: ws.state === 'hidden' || ws.state === 'veryHidden' ? ws.state : 'visible',
        rowCount: Math.max(1, ws._rows?.length ?? 0),
        colCount: Math.min(MAX_COLS, colCount),
        defaultColWidth: DEFAULT_COL_WIDTH_PX,
        defaultRowHeight: ptToPx(DEFAULT_ROW_HEIGHT_PT),
        cols: {},
        rows: {},
        merges: [],
        frozen: { rows: 0, cols: 0 },
        showGridLines: true,
        zoom: 100,
        conditionalFormats: [],
        images: [],
      };
    }
  }

  private buildSheetMeta(ctx: SheetContext): SheetMeta {
    const ws = ctx.ws;
    const props = ws.properties ?? {};
    const defaultRowHeight = typeof props.defaultRowHeight === 'number' && props.defaultRowHeight > 0 ? ptToPx(props.defaultRowHeight) : ptToPx(DEFAULT_ROW_HEIGHT_PT);
    const defaultColWidth = typeof props.defaultColWidth === 'number' && props.defaultColWidth > 0 ? widthToPx(props.defaultColWidth) : DEFAULT_COL_WIDTH_PX;
    const view = ws.views?.[0];
    const merges = ctx.view.objects.merges?.slice() ?? this.sheetMerges(ws);
    const objects = ctx.view.objects;
    const images = objects.images ? objects.images.map((x) => x.anchor) : this.sheetImages(ws);
    const autoFilter = this.autoFilterNow(ctx);
    let rowCount: number;
    let colCount: number;
    if (viewMoved(ctx.view)) {
      // (v0.2.2) Rows / columns moved: the used range through the maps (loaded extent from the unmoved base).
      ({ rowCount, colCount } = this.usedThroughView(ctx, defaultColWidth, defaultRowHeight));
    } else {
      const used = this.usedRange(ws, merges, images, autoFilter, defaultColWidth, defaultRowHeight);
      ctx.loadedExtent = used;
      // Edited cells beyond the loaded used range extend it (the overlay of EDITING).
      const extent = viewExtent(ctx.view);
      rowCount = Math.max(used.rowCount, extent.rows);
      colCount = Math.max(used.colCount, extent.cols);
    }
    const pane = objects.pane;
    const meta: SheetMeta = {
      index: ctx.index,
      id: ctx.id,
      name: sheetNameOf(ctx),
      state: ws.state === 'hidden' || ws.state === 'veryHidden' ? ws.state : 'visible',
      rowCount,
      colCount,
      defaultColWidth,
      defaultRowHeight,
      cols: withLineProps(this.colInfos(ws, colCount, defaultColWidth), ctx.view.colProps, ctx.view.colMap, defaultColWidth, colCount + COL_STYLE_MARGIN),
      rows: withLineProps(this.rowInfos(ws, defaultRowHeight), ctx.view.rowProps, ctx.view.rowMap, defaultRowHeight, MAX_ROWS),
      merges,
      frozen: pane
        ? { rows: pane.ySplit, cols: pane.xSplit }
        : view?.state === 'frozen'
          ? { rows: clampInt(view.ySplit, 0, MAX_ROWS), cols: clampInt(view.xSplit, 0, MAX_COLS) }
          : { rows: 0, cols: 0 },
      showGridLines: view?.showGridLines !== false,
      zoom: typeof view?.zoomScale === 'number' && view.zoomScale > 0 ? Math.max(10, Math.min(400, view.zoomScale)) : 100,
      conditionalFormats: objects.conditionalFormats ?? this.sheetConditionalFormats(ws),
      images,
    };
    const tabColor = ctx.view.props.tabColor !== undefined ? ctx.view.props.tabColor : resolveColor(props.tabColor, this.palette);
    if (tabColor) meta.tabColor = tabColor;
    if (ctx.view.props.state) meta.state = ctx.view.props.state;
    if (view?.rightToLeft) meta.rightToLeft = true;
    if (autoFilter) meta.autoFilter = autoFilter;
    let validations: ListValidation[] = [];
    try {
      validations = this.sheetValidations(ctx);
    } catch {
      // unexpected validation data must not cost the sheet its structure
    }
    if (validations.length) meta.validations = validations;
    return meta;
  }

  private findActiveSheet(sheets: SheetMeta[]): number {
    const tab = this.wb.views?.[0]?.activeTab;
    let index = -1;
    if (typeof tab === 'number') {
      // workbook.xml activeTab counts every <sheet> (chartsheets too) - ExcelJS' orderNo does as well.
      index = this.sheets.findIndex((ctx) => ctx.ws.orderNo === tab);
      if (index < 0 && tab >= 0 && tab < sheets.length) index = tab;
    }
    // Excel opens a workbook whose active tab is a hidden sheet ON that sheet (it unhides it); a very hidden one never
    // (then the first visible sheet).
    if (index < 0 || (sheets[index]?.state !== 'visible' && sheets[index]?.state !== 'hidden')) {
      index = sheets.findIndex((s) => s.state === 'visible');
    }
    return Math.max(0, index);
  }

  /**
   * Used range: last row/column with a value, a non-default style, a comment or
   * row formatting, extended by merges, images and the auto-filter. (Worksheet's
   * actualRowCount counts rows rather than giving the last index.)
   */
  private usedRange(ws: XWorksheet, merges: Range[], images: ImageAnchor[], autoFilter: Range | undefined, colPx: number, rowPx: number): { rowCount: number; colCount: number } {
    let maxRow = 0;
    let maxCol = 0;
    const lazy = lazyUsed(ws); // a big sheet: from its row index (its rows are not all loaded)
    if (lazy) {
      maxRow = lazy.rows;
      maxCol = lazy.cols;
    }
    if (!lazy) ws._rows.forEach((row, r) => {
      if (!row) {
        return;
      }
      const last = lastUsedCell(row);
      if (last >= 0) {
        maxRow = Math.max(maxRow, r + 1);
        maxCol = Math.max(maxCol, last + 1);
      } else if (row.height !== undefined || row.hidden || !isStyleEmpty(row.style)) {
        maxRow = Math.max(maxRow, r + 1);
      }
    });
    const ext = this.objectsExtent(merges, images, autoFilter, colPx, rowPx);
    return { rowCount: Math.max(1, maxRow, ext.rows), colCount: Math.max(1, maxCol, ext.cols) };
  }

  /** How far merges, pictures and the autoFilter reach (rows / columns). */
  private objectsExtent(merges: readonly Range[], images: readonly ImageAnchor[], autoFilter: Range | undefined, colPx: number, rowPx: number): { rows: number; cols: number } {
    let maxRow = 0;
    let maxCol = 0;
    for (const m of merges) {
      maxRow = Math.max(maxRow, m.r1 + 1);
      maxCol = Math.max(maxCol, m.c1 + 1);
    }
    for (const img of images) {
      const end = img.to ?? {
        r: img.from.r + Math.max(0, Math.ceil((img.from.dy + (img.ext?.h ?? 0)) / rowPx) - 1),
        c: img.from.c + Math.max(0, Math.ceil((img.from.dx + (img.ext?.w ?? 0)) / colPx) - 1),
      };
      maxRow = Math.max(maxRow, Math.min(MAX_ROWS, end.r + 1));
      maxCol = Math.max(maxCol, Math.min(MAX_COLS, end.c + 1));
    }
    if (autoFilter) {
      maxRow = Math.max(maxRow, autoFilter.r1 + 1);
      maxCol = Math.max(maxCol, autoFilter.c1 + 1);
    }
    return { rows: maxRow, cols: maxCol };
  }

  private colInfos(ws: XWorksheet, colCount: number, defaultPx: number): Record<number, ColInfo> {
    const out: Record<number, ColInfo> = {};
    const columns = ws._columns ?? [];
    const n = Math.min(columns.length, MAX_COLS);
    for (let c = 0; c < n; c++) {
      const column = columns[c];
      if (!column) {
        continue;
      }
      const info: ColInfo = {};
      const width = column.width;
      if (column.isCustomWidth && typeof width === 'number' && Number.isFinite(width)) {
        const px = Math.max(0, widthToPx(width));
        if (px !== defaultPx) info.w = px;
        if (px === 0) info.hidden = true;
      }
      if (column.hidden) info.hidden = true;
      if (c < colCount + COL_STYLE_MARGIN && !isStyleEmpty(column.style)) {
        const s = this.styleTable.indexOf(column.style);
        if (s) info.s = s;
      }
      if (info.w !== undefined || info.hidden || info.s) {
        out[c] = info;
      }
    }
    return out;
  }

  private rowInfos(ws: XWorksheet, defaultPx: number): Record<number, RowInfo> {
    const out: Record<number, RowInfo> = {};
    (lazyAttrRows(ws) ?? ws._rows).forEach((row, r) => {
      if (!row) {
        return;
      }
      const info: RowInfo = {};
      if (typeof row.height === 'number' && Number.isFinite(row.height)) {
        const px = Math.max(0, ptToPx(row.height));
        if (px !== defaultPx) info.h = px;
        if (px === 0) info.hidden = true;
      }
      if (row.hidden) info.hidden = true;
      if (!isStyleEmpty(row.style)) {
        const s = this.styleTable.indexOf(row.style);
        if (s) info.s = s;
      }
      if (info.h !== undefined || info.hidden || info.s) {
        out[r] = info;
      }
    });
    return out;
  }

  private sheetMerges(ws: XWorksheet): Range[] {
    const out: Range[] = [];
    for (const merge of Object.values(ws._merges ?? {})) {
      const m = merge?.model;
      if (!m || !m.top || !m.left || !m.bottom || !m.right) {
        continue;
      }
      out.push({ r0: m.top - 1, c0: m.left - 1, r1: m.bottom - 1, c1: m.right - 1 });
    }
    return out.sort((a, b) => a.r0 - b.r0 || a.c0 - b.c0);
  }

  private sheetImages(ws: XWorksheet): ImageAnchor[] {
    return this.sheetImageObjects(ws).flatMap((x) => (x.anchor.src ? [x.anchor] : []));
  }

  /** (v0.2.2) Every picture of a sheet with its anchor kind; `src` '' = a format the webview cannot show (it is still on the sheet). */
  private sheetImageObjects(ws: XWorksheet): SheetObjects['images'] {
    let images: XImage[] = [];
    try {
      images = ws.getImages?.() ?? [];
    } catch {
      return [];
    }
    const out: SheetObjects['images'] = [];
    for (const image of images) {
      const range = image?.range;
      if (!range?.tl) {
        continue;
      }
      const src = this.imageUri(image.imageId) ?? '';
      const anchor: ImageAnchor = { from: anchorPoint(range.tl), src };
      if (range.br) anchor.to = anchorPoint(range.br);
      const w = range.ext?.width;
      const h = range.ext?.height;
      if (typeof w === 'number' && typeof h === 'number' && (w > 0 || h > 0)) {
        anchor.ext = { w: Math.round(w), h: Math.round(h) };
      }
      const editAs = (range as { editAs?: unknown }).editAs;
      out.push({ anchor, kind: range.br ? 'twoCell' : 'oneCell', editAs: editAs === 'oneCell' || editAs === 'absolute' || editAs === 'twoCell' ? editAs : undefined });
    }
    return out;
  }

  /** data: URI of a workbook medium (cached; formats browsers cannot show are skipped). */
  private imageUri(imageId: number | string | undefined): string | undefined {
    const key = String(imageId);
    if (this.imageUris.has(key)) {
      return this.imageUris.get(key);
    }
    let uri: string | undefined;
    const media = this.wb.media?.[Number(imageId)];
    const mime = media ? IMAGE_MIME[(media.extension ?? '').toLowerCase()] : undefined;
    if (media && mime) {
      if (media.buffer && media.buffer.length) {
        uri = `data:${mime};base64,${Buffer.from(media.buffer.buffer, media.buffer.byteOffset, media.buffer.byteLength).toString('base64')}`;
      } else if (typeof media.base64 === 'string' && media.base64) {
        uri = media.base64.startsWith('data:') ? media.base64 : `data:${mime};base64,${media.base64}`;
      }
    }
    this.imageUris.set(key, uri);
    return uri;
  }

  private sheetConditionalFormats(ws: XWorksheet): CfRule[] {
    const out: CfRule[] = [];
    let order = 0;
    for (const cf of ws.conditionalFormattings ?? []) {
      const ranges = parseSqref(cf?.ref);
      if (!ranges.length) {
        continue;
      }
      for (const rule of cf.rules ?? []) {
        if (rule) {
          out.push(this.cfRule(rule, ranges, ++order));
        }
      }
    }
    return out.sort((a, b) => a.priority - b.priority);
  }

  /**
   * ExcelJS rule -> CfRule. ExcelJS folds containsBlanks / notContainsBlanks /
   * containsErrors / notContainsErrors into type 'containsText' + operator; they
   * are unfolded again. For timePeriod rules `operator` holds the period
   * ('today', 'last7Days', ...).
   */
  private cfRule(rule: XCfRule, ranges: Range[], order: number): CfRule {
    let type: string = rule.type ?? 'expression';
    let operator = rule.operator;
    if (type === 'containsText' && operator && operator !== 'containsText') {
      type = operator;
      operator = undefined;
    }
    if (type === 'timePeriod') {
      operator = rule.timePeriod;
    }
    const out: CfRule = { ranges, priority: typeof rule.priority === 'number' && Number.isFinite(rule.priority) ? rule.priority : order, type };
    if (operator) out.operator = operator;
    const formulae = (rule.formulae ?? []).filter((f) => f !== undefined && f !== null).map((f) => String(f));
    if (formulae.length) out.formulae = formulae;
    if (type === 'containsText' || type === 'notContainsText' || type === 'beginsWith' || type === 'endsWith') {
      const text = typeof rule.text === 'string' ? rule.text : firstStringLiteral(formulae[0]);
      if (text !== undefined) out.text = text;
    }
    if (type === 'top10') {
      out.rank = typeof rule.rank === 'number' && Number.isFinite(rule.rank) ? rule.rank : 10;
      out.percent = !!rule.percent;
      out.bottom = !!rule.bottom;
    }
    if (type === 'aboveAverage') out.aboveAverage = rule.aboveAverage !== false;
    if (rule.stopIfTrue) out.stopIfTrue = true;
    if (rule.style) {
      const style = this.converter.dxfStyle(rule.style);
      if (style) out.style = style;
    }
    const cfvo = (rule.cfvo ?? []).map(normalizeCfvo);
    const colors = Array.isArray(rule.color) ? rule.color : rule.color ? [rule.color] : [];
    if (type === 'colorScale') {
      out.colorScale = { cfvo, colors: colors.map((c) => this.converter.color(c) ?? '#FFFFFF') };
    } else if (type === 'dataBar') {
      out.dataBar = {
        cfvo,
        color: this.converter.color(colors[0]) ?? '#638EC6',
        gradient: rule.gradient !== false,
        showValue: rule.showValue !== false,
      };
    } else if (type === 'iconSet') {
      out.iconSet = { name: rule.iconSet || '3TrafficLights', cfvo, reverse: !!rule.reverse, showValue: rule.showValue !== false };
    }
    return out;
  }

  // ----- cells -----

  private safeCellData(cell: XCell, r: number, c: number, ctx: SheetContext, s?: number): CellData | undefined {
    try {
      return this.cellData(cell, r, c, ctx, s);
    } catch {
      return undefined; // a malformed cell must not break the whole window
    }
  }

  /** One ExcelJS cell -> CellData; undefined when the cell carries nothing to show. `restyle`: (v0.2.2) a format edit's style index. */
  private cellData(cell: XCell, r: number, c: number, ctx: SheetContext, restyle?: number): CellData | undefined {
    const s = restyle ?? this.styleTable.indexOf(cell.style);
    const fmt = this.styleTable.styles[s].numFmt ?? 'General';
    const font = cell.style?.font;
    const xv = cell._value;
    const m = xv.model;
    let out: CellData;
    switch (xv.type) {
      case VT.Null:
      case VT.Merge:
        out = { c, t: 'z' };
        break;
      case VT.Formula: {
        const result = m.result;
        out = result === undefined || result === null ? { c, t: 's', v: '', w: '' } : this.valueCell(c, result, fmt, font);
        const f = this.formulaText(xv, r, c, ctx);
        if (f) {
          out.f = f;
          if (m.shareType === 'array' && !ctx.dynamicArrays.has(r * MAX_COLS + c)) out.array = true;
          const link = this.normalizeLink(hyperlinkFormulaTarget(f));
          if (link) out.link = link;
        }
        break;
      }
      case VT.Hyperlink: {
        out = this.valueCell(c, m.text ?? '', fmt, font);
        const link = this.normalizeLink(m.hyperlink);
        if (link) out.link = link;
        break;
      }
      default:
        // ExcelJS made a date-formatted number a Date; with another format (a format edit) it is the number again.
        if (restyle !== undefined && m.value instanceof Date) {
          const serial = this.dateSerial(m.value);
          out = serial === undefined ? { c, t: 'e', v: '#VALUE!', w: '#VALUE!' } : this.numberCell(c, serial, fmt);
        } else {
          out = this.valueCell(c, m.value, fmt, font);
        }
        break;
    }
    if (s) out.s = s;
    const note = ctx.threadedNotes?.get(r * MAX_COLS + c) ?? noteText(cell);
    if (note) out.note = note;
    if (out.t === 'z' && !out.s && !out.note && !this.lineHasFormat(ctx, r, c)) {
      return undefined;
    }
    return out;
  }

  /** Raw ExcelJS value (number, string, boolean, Date, {error}, {richText}, ...) -> CellData. */
  private valueCell(c: number, raw: unknown, fmt: string, font: XFont | undefined): CellData {
    switch (typeof raw) {
      case 'number':
        return this.numberCell(c, raw, fmt);
      case 'string': {
        if (fmt === 'General' || fmt === '@' || this.formatter.textFillSection(fmt) === null) {
          return { c, t: 's', v: raw, w: this.formatter.text(fmt, raw) };
        }
        const layout: LayoutOut = {};
        const cell: CellData = { c, t: 's', v: raw, w: this.formatter.text(fmt, raw, layout) };
        if (layout.fill) cell.fill = layout.fill;
        return cell;
      }
      case 'boolean':
        return { c, t: 'b', v: raw, w: raw ? 'TRUE' : 'FALSE' };
      case 'undefined':
        return { c, t: 'z' };
      default:
        break;
    }
    if (raw === null) {
      return { c, t: 'z' };
    }
    if (raw instanceof Date) {
      return this.dateCell(c, raw, fmt);
    }
    if (typeof raw === 'object') {
      const o = raw as { error?: unknown; richText?: unknown; text?: unknown; result?: unknown };
      if (o.error !== undefined) {
        const error = String(o.error);
        return { c, t: 'e', v: error, w: error };
      }
      if (Array.isArray(o.richText)) {
        return this.richCell(c, o.richText as XRichRun[], font);
      }
      if ('text' in o) {
        return this.valueCell(c, o.text, fmt, font); // nested hyperlink value
      }
      if ('result' in o) {
        return this.valueCell(c, o.result, fmt, font); // formula value object
      }
    }
    const text = String(raw);
    return { c, t: 's', v: text, w: text };
  }

  private numberCell(c: number, value: number, fmt: string): CellData {
    if (!Number.isFinite(value)) {
      return { c, t: 'e', v: '#NUM!', w: '#NUM!' };
    }
    if (!this.formatter.numberHasFill(fmt)) {
      return { c, t: this.formatter.isDate(fmt) ? 'd' : 'n', v: value, w: this.formatter.number(fmt, value) };
    }
    // Accounting-style format: the grid lays the text out around the repeated fill character.
    const layout: LayoutOut = {};
    const cell: CellData = { c, t: 'n', v: value, w: this.formatter.number(fmt, value, layout) };
    if (layout.fill) cell.fill = layout.fill;
    return cell;
  }

  /** ExcelJS turns date-formatted numbers into Dates (UTC wall clock); back to a serial. */
  private dateCell(c: number, date: Date, fmt: string): CellData {
    const serial = this.dateSerial(date);
    if (serial === undefined) {
      return { c, t: 'e', v: '#VALUE!', w: '#VALUE!' };
    }
    if (fmt === 'General') {
      const dateFmt = Number.isInteger(serial) ? BUILTIN_NUMFMTS[14] : BUILTIN_NUMFMTS[22];
      return { c, t: 'd', v: serial, w: this.formatter.number(dateFmt, serial) };
    }
    return this.numberCell(c, serial, fmt);
  }

  /**
   * Date -> Excel serial. ExcelJS rounded the serial to whole milliseconds, so the
   * epoch offset is added in integer milliseconds before the single division: that
   * gives back the closest double (0.6041666666666666 for 14:30, not ...78793).
   */
  private dateSerial(date: Date): number | undefined {
    const ms = date.getTime();
    if (!Number.isFinite(ms)) {
      return undefined;
    }
    const epochDays = this.date1904 ? 25569 - DATE1904_OFFSET : 25569;
    return (ms + epochDays * MS_PER_DAY) / MS_PER_DAY;
  }

  private richCell(c: number, runs: XRichRun[], cellFont: XFont | undefined): CellData {
    let text = '';
    let styled = false;
    const rt: RichRun[] = [];
    for (const run of runs) {
      const part = typeof run?.text === 'string' ? run.text : run?.text === undefined || run?.text === null ? '' : String(run.text);
      text += part;
      const font = run?.font ? this.converter.runFont(run.font, cellFont) : undefined;
      if (font) {
        styled = true;
        rt.push({ text: part, font });
      } else {
        rt.push({ text: part });
      }
    }
    const out: CellData = { c, t: 's', v: text, w: text };
    if (styled) out.rt = rt;
    return out;
  }

  /** Formula text; shared-formula dependents are translated from their master. */
  private formulaText(xv: XValue, r: number, c: number, ctx: SheetContext): string | undefined {
    const m = xv.model;
    // (v0.2.2) After structural edits: the rewritten text of the loaded formula (r, c are the cell's ids).
    const moved = ctx.view.formulas?.get(cellKey(r, c));
    if (moved !== undefined) return showExternalRefs(displayFormula(moved), this.externalBooks);
    if (typeof m.formula === 'string' && m.formula) {
      return showExternalRefs(displayFormula(m.formula), this.externalBooks);
    }
    if (typeof m.sharedFormula !== 'string') {
      return undefined;
    }
    const cached = this.sharedFormulas.get(xv);
    if (cached !== undefined) {
      return cached;
    }
    const master = decodeCell(m.sharedFormula);
    const masterFormula = master ? ctx.ws._rows[master.r]?._cells[master.c]?._value?.model?.formula : undefined;
    if (!master || typeof masterFormula !== 'string') {
      return undefined;
    }
    const text = showExternalRefs(displayFormula(translateFormula(masterFormula, r - master.r, c - master.c)), this.externalBooks);
    this.sharedFormulas.set(xv, text);
    return text;
  }

  /** External links as-is; internal ones as '#Sheet!A1' (defined names resolved, '$' dropped). */
  private normalizeLink(target: unknown): string | undefined {
    if (typeof target !== 'string' || !target) {
      return undefined;
    }
    if (!target.startsWith('#')) {
      return target;
    }
    const cached = this.links.get(target);
    if (cached !== undefined) {
      return cached;
    }
    let location = target.slice(1).trim();
    if (!location.includes('!')) {
      const named = this.definedNameRange(location);
      if (named) location = named;
    }
    let out = target;
    if (location.includes('!')) {
      const { sheet, ref } = splitSheetRef(location);
      out = `#${sheet === undefined ? '' : `${quoteSheetName(sheet)}!`}${ref.replace(/\$/g, '')}`;
    }
    this.links.set(target, out);
    return out;
  }

  private definedNameRange(name: string): string | undefined {
    try {
      const ranges = this.wb.definedNames?.getRanges(name)?.ranges;
      return ranges && ranges.length ? ranges[0] : undefined;
    } catch {
      return undefined;
    }
  }

  /**
   * Stats contribution: undefined = empty, null = non-numeric value, 'error' = a cell the grid shows as an error
   * (#N/A, #DIV/0! ..., also #NUM! for a non-finite number and #VALUE! for an unreadable date), number = numeric.
   */
  private statValue(cell: XCell): StatValue {
    const xv = cell._value;
    const m = xv.model;
    switch (xv.type) {
      case VT.Null:
      case VT.Merge:
        return undefined;
      case VT.Number:
        return typeof m.value === 'number' ? (Number.isFinite(m.value) ? m.value : 'error') : null;
      case VT.Date:
        return m.value instanceof Date ? this.dateSerial(m.value) ?? 'error' : null;
      case VT.Error:
        return 'error';
      case VT.Formula: {
        const result = m.result;
        if (typeof result === 'number') return Number.isFinite(result) ? result : 'error';
        if (result instanceof Date) return this.dateSerial(result) ?? 'error';
        if (isErrorValue(result)) return 'error';
        return null;
      }
      case VT.Hyperlink:
        return typeof m.text === 'number' && Number.isFinite(m.text) ? m.text : null;
      default:
        return null;
    }
  }

  /** Number format a numeric cell is shown in (as cellData: a date without a format shows as a date). */
  private statNumFmt(cell: XCell): string {
    const fmt = this.styleTable.styles[this.styleTable.indexOf(cell.style)].numFmt ?? 'General';
    if (fmt !== 'General') return fmt;
    const xv = cell._value;
    const date = xv.type === VT.Date ? xv.model.value : xv.type === VT.Formula ? xv.model.result : undefined;
    if (!(date instanceof Date)) return fmt;
    return Number.isInteger(this.dateSerial(date)) ? BUILTIN_NUMFMTS[14] : BUILTIN_NUMFMTS[22];
  }

  // ----- data validation -----

  /**
   * List validations of a sheet, one entry per distinct list. Loaded workbooks use
   * the rules recorded with their sqref while parsing (a whole-column rule is one
   * range, not a million cells); workbooks built in memory fall back to ExcelJS'
   * per-cell keys, merged back into ranges. Lists that cannot be resolved
   * (INDIRECT, external workbooks ...) are left out.
   */
  private sheetValidations(ctx: SheetContext): ListValidation[] {
    const model = ctx.ws.dataValidations?.model;
    const moved = ctx.view.objects.validations;
    if (!model && !moved) {
      return [];
    }
    const byFormula = new Map<string, Range[]>();
    const formulaOf = (rule: XDataValidation | undefined): string | undefined => {
      const f = rule?.type === 'list' ? rule.formulae?.[0] : undefined;
      return f === undefined || f === null ? undefined : String(f);
    };
    const add = (formula: string, ranges: Range[]): void => {
      const list = byFormula.get(formula);
      if (list) list.push(...ranges);
      else byFormula.set(formula, ranges);
    };
    const loaded = model ? loadedValidations.get(model) : undefined;
    if (moved) {
      // (v0.2.2) After structural edits: the rules at their current positions, with their rewritten formulas.
      for (const v of moved) if (v.type === 'list' && v.formulae[0] !== undefined && v.ranges.length) add(v.formulae[0], v.ranges.slice());
    } else if (!model) {
      return [];
    } else if (loaded) {
      for (const { sqref, rule } of loaded) {
        const formula = formulaOf(rule);
        const ranges = formula === undefined ? [] : parseSqref(sqref.replace(/^range:/, ''));
        if (formula !== undefined && ranges.length) add(formula, ranges);
      }
    } else {
      const cells = new Map<string, { r: number; c: number }[]>();
      let budget = VALIDATION_CELLS_CAP;
      for (const key in model) {
        if (--budget < 0) break;
        const formula = formulaOf(model[key]);
        const range = formula === undefined ? undefined : decodeRange(key.replace(/^range:/, ''));
        if (!range || formula === undefined) continue;
        if (range.r0 === range.r1 && range.c0 === range.c1) {
          const list = cells.get(formula);
          if (list) list.push({ r: range.r0, c: range.c0 });
          else cells.set(formula, [{ r: range.r0, c: range.c0 }]);
        } else {
          add(formula, [range]);
        }
      }
      cells.forEach((list, formula) => add(formula, mergeCellsIntoRanges(list)));
    }
    const out: ListValidation[] = [];
    const byValues = new Map<string, ListValidation>();
    byFormula.forEach((ranges, formula) => {
      const values = this.listValues(ctx, formula);
      if (!values) return;
      const key = JSON.stringify(values);
      const same = byValues.get(key);
      if (same) {
        same.ranges.push(...ranges);
      } else {
        const entry = { ranges, values };
        byValues.set(key, entry);
        out.push(entry);
      }
    });
    return out;
  }

  /**
   * Values of a list validation: a literal ("a,b,c"), a range (Sheet2!$A$1:$A$5,
   * same-sheet $A$1:$A$5) or a defined name. Other formulas (INDIRECT...) -> undefined.
   */
  private listValues(ctx: SheetContext, formula: string): string[] | undefined {
    if (ctx.lists.has(formula)) {
      return ctx.lists.get(formula);
    }
    let result: string[] | undefined;
    try {
      let f = formula.trim();
      if (f.startsWith('=')) f = f.slice(1).trim();
      if (f.startsWith('"')) {
        const literal = firstStringLiteral(f);
        result = literal === undefined ? undefined : literal.split(',').map((item) => item.trim());
      } else {
        result = this.rangeValues(ctx, f) ?? this.rangeValues(ctx, (this.names ? this.names.find((n) => n.local === undefined && n.name.toLowerCase() === f.toLowerCase())?.text : this.definedNameRange(f)) ?? '');
      }
    } catch (err) {
      if (err instanceof LazyListNeeds) {
        this.lazyListNeeds.push(err.need);
        return undefined; // not cached: the next read (after prepareLazyLists) finds the rows
      }
      result = undefined;
    }
    ctx.lists.set(formula, result);
    return result;
  }

  /** Display texts of a (sheet-qualified) range, row-major, empty cells skipped. */
  private rangeValues(ctx: SheetContext, text: string): string[] | undefined {
    if (!text) {
      return undefined;
    }
    const { sheet, ref } = splitSheetRef(text);
    if (sheet !== undefined && /^\[/.test(sheet)) {
      return undefined; // external workbook
    }
    const range = decodeRange(ref);
    if (!range) {
      return undefined;
    }
    const target = sheet === undefined ? ctx : this.sheets.find((s) => sheetNameOf(s).toLowerCase() === sheet.toLowerCase());
    if (!target) {
      return undefined;
    }
    const values: string[] = [];
    if (isLazyWorksheet(target.ws)) {
      // A big sheet loads its rows by window: a source list of few rows is loaded first (prepareLazyLists), a long one gives no list.
      const st = lazyRangeState(target.ws, range.r0, range.r1);
      if (st && st.rows > LAZY_LIST_MAX_ROWS) return undefined;
      if (st && st.missing > 0) {
        const need = { owner: ctx.index, target: target.index, r0: range.r0, r1: range.r1, rows: st.rows };
        if (this.lazyListSkip.has(lazyListKey(need))) return undefined;
        throw new LazyListNeeds(need);
      }
    }
    if (!viewIsPlain(target.view)) {
      // A source sheet with edits: the cells as the grid shows them now.
      const tv = target.view;
      const limit = Math.min(range.r1 + 1, viewRowLimit(tv));
      for (let r = range.r0; r < limit && values.length < LIST_VALUES_CAP; r++) {
        const rowId = tv.contentMap.get(r);
        this.visitRowCells(target, rowId, range.c0, range.c1, (c, cell, colId, o) => {
          const data = o ? this.overrideCellData(target, cell, rowId, colId, c, o) : cell ? this.safeCellData(cell, rowId, colId, target) : undefined;
          const display = data && data.t !== 'z' ? data.w ?? String(data.v ?? '') : '';
          if (display !== '') values.push(display);
          return values.length < LIST_VALUES_CAP;
        });
      }
      return values;
    }
    const xrows = target.ws._rows;
    const lastRow = Math.min(range.r1, xrows.length - 1);
    for (let r = range.r0; r <= lastRow && values.length < LIST_VALUES_CAP; r++) {
      const cells = xrows[r]?._cells;
      if (!cells) continue;
      const lastCol = Math.min(range.c1, cells.length - 1);
      for (let c = range.c0; c <= lastCol && values.length < LIST_VALUES_CAP; c++) {
        const cell = cells[c];
        const data = cell ? this.safeCellData(cell, r, c, target) : undefined;
        const display = data && data.t !== 'z' ? data.w ?? String(data.v ?? '') : '';
        if (display !== '') values.push(display);
      }
    }
    return values;
  }
}

/** ExcelJS workbook -> model (meta computed eagerly, rows converted lazily per window). */
export function workbookToModel(workbook: ExcelJS.Workbook): WorkbookModel {
  return new WorkbookModel(workbook);
}

const IMAGE_MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  jpe: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  webp: 'image/webp',
  ico: 'image/x-icon',
};

function pickTheme(themes: Record<string, string> | undefined): string | undefined {
  if (!themes) {
    return undefined;
  }
  return themes.theme1 ?? Object.values(themes).find((xml) => typeof xml === 'string');
}

/** Anchor in native coordinates (0-based cell + EMU offset) -> px offsets. */
function anchorPoint(anchor: XAnchor): { r: number; c: number; dx: number; dy: number } {
  return {
    r: Math.max(0, Math.floor(anchor.nativeRow ?? 0)),
    c: Math.max(0, Math.floor(anchor.nativeCol ?? 0)),
    dx: Math.round((anchor.nativeColOff ?? 0) / EMU_PER_PX),
    dy: Math.round((anchor.nativeRowOff ?? 0) / EMU_PER_PX),
  };
}

/** worksheet.autoFilter: 'A1:D10' (loaded) or {from, to} (API). */
function decodeAutoFilter(filter: unknown): Range | undefined {
  if (typeof filter === 'string') {
    return decodeRange(filter);
  }
  if (filter && typeof filter === 'object') {
    const f = filter as { from?: unknown; to?: unknown };
    const point = (p: unknown): { r: number; c: number } | undefined => {
      if (typeof p === 'string') return decodeCell(p);
      if (p && typeof p === 'object') {
        const q = p as { row?: number; column?: number };
        if (typeof q.row === 'number' && typeof q.column === 'number') return { r: q.row - 1, c: q.column - 1 };
      }
      return undefined;
    };
    const a = point(f.from);
    const b = point(f.to);
    if (a && b) {
      return { r0: Math.min(a.r, b.r), c0: Math.min(a.c, b.c), r1: Math.max(a.r, b.r), c1: Math.max(a.c, b.c) };
    }
  }
  return undefined;
}

/** Single cells -> rectangles: vertical runs per column, then equal runs of adjacent columns joined. */
function mergeCellsIntoRanges(cells: { r: number; c: number }[]): Range[] {
  const runs: Range[] = [];
  for (const { r, c } of cells.slice().sort((a, b) => a.c - b.c || a.r - b.r)) {
    const last = runs[runs.length - 1];
    if (last && last.c0 === c && r <= last.r1 + 1) last.r1 = Math.max(last.r1, r);
    else runs.push({ r0: r, c0: c, r1: r, c1: c });
  }
  const out: Range[] = [];
  const open = new Map<string, Range>(); // "r0:r1" -> the range that ends in the previous column
  for (const run of runs) {
    const key = `${run.r0}:${run.r1}`;
    const prev = open.get(key);
    if (prev && prev.c1 === run.c0 - 1) {
      prev.c1 = run.c0;
    } else {
      const range = { ...run };
      out.push(range);
      open.set(key, range);
    }
  }
  return out;
}

/** Index of the last cell carrying a value, a style or a comment; -1 if none. */
function lastUsedCell(row: XRow): number {
  const cells = row._cells;
  for (let c = cells.length - 1; c >= 0; c--) {
    const cell = cells[c];
    if (cell && (cell._value.type !== VT.Null || !isStyleEmpty(cell.style) || cell._comment)) {
      return c;
    }
  }
  return -1;
}

/** Plain text of a cell note (string or rich {texts}). */
function noteText(cell: XCell): string | undefined {
  const note = cell._comment?.note;
  if (typeof note === 'string') {
    return note || undefined;
  }
  if (note && Array.isArray(note.texts)) {
    const text = note.texts.map((t) => (typeof t?.text === 'string' ? t.text : '')).join('');
    return text || undefined;
  }
  return undefined;
}

/** Target of a `HYPERLINK("url", ...)` formula when the target is a string literal. */
function hyperlinkFormulaTarget(formula: string): string | undefined {
  const m = /^\s*HYPERLINK\(\s*"((?:[^"]|"")*)"\s*[,)]/i.exec(formula);
  return m ? m[1].replace(/""/g, '"') : undefined;
}

/** First "..." literal of a formula, unescaped. */
function firstStringLiteral(formula: string | undefined): string | undefined {
  if (!formula) {
    return undefined;
  }
  const m = /"((?:[^"]|"")*)"/.exec(formula);
  return m ? m[1].replace(/""/g, '"') : undefined;
}

const CFVO_TYPES: ReadonlySet<string> = new Set(['min', 'max', 'num', 'percent', 'percentile', 'formula', 'autoMin', 'autoMax']);

function normalizeCfvo(cfvo: XCfvo | undefined): CfValueObject {
  const type = cfvo?.type && CFVO_TYPES.has(cfvo.type) ? (cfvo.type as CfValueObject['type']) : 'num';
  const out: CfValueObject = { type };
  const value = cfvo?.value;
  if (typeof value === 'number' && Number.isFinite(value)) {
    out.value = value;
  } else if (typeof value === 'string' && value) {
    out.value = value;
  }
  return out;
}

function clampInt(value: unknown, min: number, max: number): number {
  return typeof value === 'number' && Number.isFinite(value) ? Math.max(min, Math.min(max, Math.round(value))) : min;
}

// ===== EDITING =====
// (v0.2.0, P2) Cell editing of xlsx workbooks in the extension host: the model, not the file. An edit is planned
// (planEdit: checks, one Edit with the file operations it needs), applied to the display model (applyEdit, also redo)
// and taken back (invertEdit). The ExcelJS model is never changed: every sheet has a VIEW over it - position -> id maps
// and a cell overlay - so undo restores exactly what an edit replaced (ids and overlay entries), nothing is copied.
// Sections: ids and index maps, sheet views, cell input (what a typed text means), plan, apply / invert.
// P4 adds structure, sort, styles and sheet operations as sub-sections at the end; P5 recalculation results.
// Not built here: SheetView.objects / .formulas and UndoData.formulas / .objects / .sheets (P4 adds them, additive).

// ----- ids and index maps -----

/** Row ids of rows that were not in the loaded sheet (inserted rows) start here; loaded rows keep their index as id. */
const NEW_ROW_BASE = 2 ** 21;
/** Column ids of inserted columns start here (a sheet has at most 16,384 columns). */
const NEW_COL_BASE = MAX_COLS;
const CELL_KEY_COLS = 2 ** 18;

/** Overlay key of a cell: rowId * 2**18 + colId (below 2**53; for a loaded cell (rowId, colId) is its base position). */
export function cellKey(rowId: number, colId: number): number {
  return rowId * CELL_KEY_COLS + colId;
}

/** A run of consecutive ids ({s, n}: s, s+1, ...) or an explicit list. */
export type IndexPiece = { s: number; n: number } | { ids: Int32Array };

const pieceLen = (pc: IndexPiece): number => ('ids' in pc ? pc.ids.length : pc.n);

/**
 * Logical position -> stable id, as pieces (identity runs or explicit id lists): moving rows costs a few pieces, not a
 * million numbers. splice returns the removed pieces: that is the whole undo data of an insert / delete / sort.
 */
export class IndexMap {
  pieces: IndexPiece[];
  /** Number of positions. */
  len: number;
  private pre: Float64Array | null = null;
  /** (v0.2.2) Id -> position lookup (runs sorted by first id, explicit ids in a map); rebuilt after a change. */
  private inv: { s: Float64Array; n: Float64Array; p: Float64Array; ids: Map<number, number> | null } | null = null;

  constructor(n: number) {
    this.pieces = n > 0 ? [{ s: 0, n }] : [];
    this.len = n;
  }

  /** Position p holds id p everywhere (nothing moved): readers use their plain loops. */
  get identity(): boolean {
    const pc = this.pieces.length === 1 ? this.pieces[0] : undefined;
    return !!pc && !('ids' in pc) && pc.s === 0 && pc.n === this.len;
  }

  private prefix(): Float64Array {
    if (this.pre) return this.pre;
    const pre = new Float64Array(this.pieces.length + 1);
    for (let i = 0; i < this.pieces.length; i++) pre[i + 1] = pre[i] + pieceLen(this.pieces[i]);
    return (this.pre = pre);
  }

  /** Id at position p. */
  get(p: number): number {
    if (!Number.isInteger(p) || p < 0 || p >= this.len) throw new RangeError(`IndexMap: position ${p} outside 0..${this.len - 1}`);
    if (this.pieces.length === 1) {
      const only = this.pieces[0];
      return 'ids' in only ? only.ids[p] : only.s + p;
    }
    const pre = this.prefix();
    let lo = 0;
    let hi = this.pieces.length - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (pre[mid] <= p) lo = mid;
      else hi = mid - 1;
    }
    const pc = this.pieces[lo];
    const off = p - pre[lo];
    return 'ids' in pc ? pc.ids[off] : pc.s + off;
  }

  /** Splits so that a piece boundary exists at p; returns the index of the piece starting at p. */
  private cut(p: number): number {
    const pre = this.prefix();
    let i = 0;
    while (i < this.pieces.length && pre[i + 1] <= p) i++;
    if (i >= this.pieces.length || pre[i] === p) return i;
    const pc = this.pieces[i];
    const off = p - pre[i];
    const a: IndexPiece = 'ids' in pc ? { ids: pc.ids.subarray(0, off) } : { s: pc.s, n: off };
    const b: IndexPiece = 'ids' in pc ? { ids: pc.ids.subarray(off) } : { s: pc.s + off, n: pc.n - off };
    this.pieces.splice(i, 1, a, b);
    this.pre = null;
    this.inv = null;
    return i + 1;
  }

  /** Removes [p, p + count) and puts `insert` there. Returns the removed pieces (the undo data). */
  splice(p: number, count: number, insert: readonly IndexPiece[]): IndexPiece[] {
    if (!Number.isInteger(p) || !Number.isInteger(count) || p < 0 || count < 0 || p + count > this.len) throw new RangeError(`IndexMap: splice(${p}, ${count}) outside 0..${this.len}`);
    const i = this.cut(p);
    const j = this.cut(p + count);
    const removed = this.pieces.splice(i, j - i, ...insert);
    this.len += insert.reduce((n, pc) => n + pieceLen(pc), 0) - count;
    this.pre = null;
    this.inv = null;
    this.coalesce(Math.max(0, i - 1), i + insert.length + 1);
    return removed;
  }

  /** Joins neighbouring identity runs ({s, n} + {s + n, m}) in [from, to): undoing an insert gives back one piece. */
  private coalesce(from: number, to: number): void {
    for (let i = Math.min(to, this.pieces.length - 1); i > from; i--) {
      const a = this.pieces[i - 1];
      const b = this.pieces[i];
      if (!('ids' in a) && !('ids' in b) && a.s + a.n === b.s) {
        this.pieces.splice(i - 1, 2, { s: a.s, n: a.n + b.n });
        this.pre = null;
      } else if (pieceLen(b) === 0) {
        this.pieces.splice(i, 1);
        this.pre = null;
      }
    }
  }

  /** (v0.2.2) Position of an id, -1 when no position holds it (a deleted row / column). */
  positionOf(id: number): number {
    if (this.identity) return id >= 0 && id < this.len ? id : -1;
    if (!this.inv) {
      const runs: [number, number, number][] = [];
      let ids: Map<number, number> | null = null;
      let pos = 0;
      for (const pc of this.pieces) {
        if ('ids' in pc) {
          ids ??= new Map();
          for (let k = 0; k < pc.ids.length; k++) ids.set(pc.ids[k], pos + k);
        } else if (pc.n) {
          runs.push([pc.s, pc.n, pos]);
        }
        pos += pieceLen(pc);
      }
      runs.sort((a, b) => a[0] - b[0]);
      this.inv = { s: Float64Array.from(runs, (x) => x[0]), n: Float64Array.from(runs, (x) => x[1]), p: Float64Array.from(runs, (x) => x[2]), ids };
    }
    const { s, n, p, ids } = this.inv;
    let lo = 0;
    let hi = s.length - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (s[mid] <= id) lo = mid + 1;
      else hi = mid - 1;
    }
    if (hi >= 0 && id < s[hi] + n[hi]) return p[hi] + (id - s[hi]);
    return ids?.get(id) ?? -1;
  }

  /** (v0.2.2) A copy that changes on its own (pieces are never changed in place, so they are shared). */
  clone(): IndexMap {
    const out = new IndexMap(0);
    out.pieces = this.pieces.slice();
    out.len = this.len;
    return out;
  }

  /** Explicit ids of positions [p0, p1]. */
  ids(p0: number, p1: number): Int32Array {
    const out = new Int32Array(p1 - p0 + 1);
    for (let p = p0; p <= p1; p++) out[p - p0] = this.get(p);
    return out;
  }
}

// ----- sheet views -----

/** What the overlay says about one cell: replaces the loaded cell's content (and style, when `s` is set). */
export interface CellOverride {
  /** Value (a number, text, boolean; for t 'e' the error text). Absent with `f`: the formula's result is not known. */
  v?: string | number | boolean | null;
  /** 'z' = cleared (contents gone, style kept); 'e' = error value; 'n' | 's' | 'b' = the type of `v`. */
  t?: CellType;
  /** Formula in FILE syntax (_xlfn. prefixes), without '='. */
  f?: string;
  /** Style-table index when the edit changed the style (a number format preset); absent = the cell's own style. */
  s?: number;
  /** Recalc state of a formula cell (P5): until a result is calculated a new formula is 'stale'. */
  calc?: 'stale' | 'unsupported' | 'circular';
}

/** One sheet of a WorkbookModel: ids of what is where, and the cells the user changed. */
export interface SheetView {
  id: SheetId;
  ws: XWorksheet;
  /** Row position -> row id (row properties follow this). */
  rowMap: IndexMap;
  /** Row position -> content row id (the cells of a row follow this one; a sort changes only this). */
  contentMap: IndexMap;
  /** Column position -> column id. */
  colMap: IndexMap;
  /** Cells changed by edits, by cellKey(rowId, colId). Entries are replaced, never changed in place. */
  over: Map<number, CellOverride>;
  /** rowId -> column ids with an override (derived from `over`; setOverride keeps it in step). */
  overRows: Map<number, Set<number>>;
  /** Largest row id ever in `over`: how far reads must look beyond the loaded rows. */
  maxOverRowId: number;
  /**
   * (v0.2.2, P4) Row / column properties set by edits, by row / column id: `h` / `w` in px (null = back to the default
   * size), `s` = style-table index of the row / column format. Absent = as loaded. Entries are replaced, never changed.
   */
  rowProps: Map<number, LineProps>;
  colProps: Map<number, LineProps>;
  /** (v0.2.2, P4) Position-carrying objects changed by edits; an absent field = as loaded. */
  objects: Partial<SheetObjects>;
  /** (v0.2.2, P4) Sheet properties changed by edits (tab state, tab colour '#RRGGBB' or null = none); absent = as loaded. */
  props: SheetProps;
  /**
   * (v0.2.2, P4 S2b) Formula of every loaded formula cell by cellKey (FILE syntax, shared clones expanded), built on the
   * first structural edit of the workbook; structural edits rewrite the entries (cells the overlay replaces keep theirs).
   */
  formulas?: Map<number, string>;
  /** (v0.2.2, P4 S2b) Next id for an inserted row / column (ids are never reused in a session). */
  nextRowId: number;
  nextColId: number;
}

/** (v0.2.2) Size (px; null = the default) and format of one row or column, as an edit set it. */
export interface LineProps {
  size?: number | null;
  s?: number;
}

/**
 * (v0.2.2) The objects of a sheet that sit at positions, at their current positions (S2a: merges; S2b: the rest, set
 * by structural edits). Cells, notes and hyperlinks follow their cell ids instead.
 */
export interface SheetObjects {
  merges: Range[];
  /** Array / spill ranges; rowId / colId = the master cell (its ids never change). */
  arrays: { range: Range; rowId: number; colId: number; dynamic: boolean }[];
  conditionalFormats: CfRule[];
  /** Every data validation rule (lists and the others), with its ranges. */
  validations: { ranges: Range[]; type: string | undefined; formulae: string[] }[];
  /** null = the sheet has no autoFilter. */
  autoFilter: Range | null;
  /** Filtered columns of the autoFilter (relative to its first column); null = not known (every column counts as filtered). */
  filterCols: number[] | null;
  /** Frozen panes (state 'frozen' only). */
  pane: { xSplit: number; ySplit: number; topLeft: { r: number; c: number } } | null;
  images: { anchor: ImageAnchor; kind: DrawingAnchor['kind']; editAs: DrawingAnchor['editAs'] }[];
  tables: { name: string; range: Range; header: boolean; totals: boolean }[];
}

export interface SheetProps {
  state?: 'visible' | 'hidden';
  tabColor?: string | null;
  /** (v0.2.2, S2b) The sheet name after a rename. */
  name?: string;
}

function newSheetView(id: SheetId, ws: XWorksheet): SheetView {
  return {
    id,
    ws,
    rowMap: new IndexMap(MAX_ROWS),
    contentMap: new IndexMap(MAX_ROWS),
    colMap: new IndexMap(MAX_COLS),
    over: new Map(),
    overRows: new Map(),
    maxOverRowId: -1,
    rowProps: new Map(),
    colProps: new Map(),
    objects: {},
    props: {},
    nextRowId: NEW_ROW_BASE,
    nextColId: NEW_COL_BASE,
  };
}

/** Has a loaded sheet a cell, row or column format with a border (rowBorders)? The loaded sheet never changes. */
const borderedSheets = new WeakMap<object, boolean>();

/** A style-only overlay entry: the content is the loaded cell's, only the style changed (format edits). */
function isStyleOnly(o: CellOverride): boolean {
  return o.t === undefined && o.f === undefined && o.v === undefined;
}

/** Nothing moved, nothing replaced: the loaded loops are exact (identity fast path of getRows / getStats). */
function viewIsPlain(view: SheetView): boolean {
  return view.over.size === 0 && view.rowMap.identity && view.contentMap.identity && view.colMap.identity;
}

/** (v0.2.2) Rows or columns moved (structural edits): positions are no longer the loaded ones. */
function viewMoved(view: SheetView): boolean {
  return !view.rowMap.identity || !view.contentMap.identity || !view.colMap.identity;
}

/** (v0.2.2) One past the last position of the map that holds an id below `limit` (a loaded row / column inside the used range). */
function mapExtent(map: IndexMap, limit: number): number {
  let pos = 0;
  let best = 0;
  for (const pc of map.pieces) {
    if ('ids' in pc) {
      for (let k = pc.ids.length - 1; k >= 0; k--) {
        if (pc.ids[k] < limit) {
          best = Math.max(best, pos + k + 1);
          break;
        }
      }
    } else if (pc.s < limit) {
      best = Math.max(best, pos + Math.min(pc.n, limit - pc.s));
    }
    pos += pieceLen(pc);
  }
  return best;
}

/** Rows a reader has to look at: the loaded rows, and further down the rows of overlay cells. */
function viewRowLimit(view: SheetView): number {
  return view.contentMap.identity ? Math.min(MAX_ROWS, Math.max(view.ws._rows.length, view.maxOverRowId + 1)) : MAX_ROWS;
}

/** The only place that changes `over` (and its row index): set an entry, or remove it (undefined). */
function setOverride(view: SheetView, rowId: number, colId: number, o: CellOverride | undefined): void {
  const key = cellKey(rowId, colId);
  if (o === undefined) {
    if (!view.over.delete(key)) return;
    const cols = view.overRows.get(rowId);
    if (cols) {
      cols.delete(colId);
      if (!cols.size) view.overRows.delete(rowId);
    }
    return;
  }
  view.over.set(key, o);
  let cols = view.overRows.get(rowId);
  if (!cols) view.overRows.set(rowId, (cols = new Set()));
  cols.add(colId);
  if (rowId > view.maxOverRowId) view.maxOverRowId = rowId;
}

/** Used range the overlay adds: rows / columns up to the last overlay cell that has content or a style (loaded ids = positions). */
function viewExtent(view: SheetView): { rows: number; cols: number } {
  let rows = 0;
  let cols = 0;
  if (!view.contentMap.identity || !view.colMap.identity) return { rows, cols };
  for (const [key, o] of view.over) {
    const filled = (o.t !== undefined && o.t !== 'z' && o.v !== undefined && o.v !== null) || o.f !== undefined || !!o.s;
    if (!filled) continue;
    const rowId = Math.floor(key / CELL_KEY_COLS);
    const colId = key - rowId * CELL_KEY_COLS;
    if (rowId + 1 > rows) rows = rowId + 1;
    if (colId + 1 > cols) cols = colId + 1;
  }
  return { rows, cols };
}

/**
 * 's' + the sheetId attribute (ExcelJS: worksheet.id). A missing / repeated / invalid id gets a fresh one so every sheet
 * still has a unique id, and `problem` says why edits are refused.
 */
function assignSheetIds(worksheets: readonly XWorksheet[]): { ids: SheetId[]; problem: string | undefined } {
  const seen = new Set<number>();
  let max = 0;
  for (const ws of worksheets) if (typeof ws.id === 'number' && Number.isInteger(ws.id) && ws.id > max) max = ws.id;
  let problem: string | undefined;
  const ids = worksheets.map((ws) => {
    let n = ws.id;
    if (typeof n !== 'number' || !Number.isInteger(n) || n < 1 || seen.has(n)) {
      problem = 'Two sheets of this workbook have the same internal id, so FileStudio cannot tell them apart safely. The workbook is read-only.';
      n = ++max;
    }
    seen.add(n);
    return `s${n}`;
  });
  return { ids, problem };
}

/** Rectangles with a lookup by cell (loaded merges): 256-row buckets, rectangles taller than 4,096 rows on a side list. */
interface RangeIndex {
  buckets: Map<number, Range[]>;
  tall: Range[];
}

function buildRangeIndex(list: readonly Range[]): RangeIndex {
  const idx: RangeIndex = { buckets: new Map(), tall: [] };
  for (const g of list) {
    if (g.r1 - g.r0 > 4096) {
      idx.tall.push(g);
      continue;
    }
    for (let b = g.r0 >> 8; b <= g.r1 >> 8; b++) {
      const bucket = idx.buckets.get(b);
      if (bucket) bucket.push(g);
      else idx.buckets.set(b, [g]);
    }
  }
  return idx;
}

function findInRangeIndex(idx: RangeIndex, r: number, c: number): Range | undefined {
  const inside = (g: Range): boolean => r >= g.r0 && r <= g.r1 && c >= g.c0 && c <= g.c1;
  return idx.buckets.get(r >> 8)?.find(inside) ?? idx.tall.find(inside);
}

/** A table of the loaded sheet (ExcelJS keeps its model in `table`). */
interface LoadedTable {
  name: string;
  range: Range;
  header: boolean;
  totals: boolean;
}

function loadedTables(ws: XWorksheet): LoadedTable[] {
  const out: LoadedTable[] = [];
  const tables = (ws as { tables?: Record<string, { table?: { name?: string; tableRef?: string; ref?: string; headerRow?: boolean; totalsRow?: boolean } } | undefined> }).tables;
  for (const name in tables ?? {}) {
    const t = tables?.[name]?.table;
    const range = typeof t?.tableRef === 'string' ? decodeRange(t.tableRef) : typeof t?.ref === 'string' ? decodeRange(t.ref) : undefined;
    // ExcelJS sets headerRow = (headerRowCount === '1'), so a table without the attribute (OOXML default: 1 header row) reads as
    // "no header". The header row is always treated as there (safe: a header-less table only loses edits of its first row).
    if (t && range) out.push({ name: t.name ?? name, range, header: true, totals: t.totalsRow === true });
  }
  return out;
}

/** Plain text of an ExcelJS rich-text value. */
function richTextPlain(value: unknown): string {
  const runs = (value as { richText?: { text?: unknown }[] } | undefined)?.richText;
  return Array.isArray(runs) ? runs.map((r) => (typeof r?.text === 'string' ? r.text : '')).join('') : '';
}

/** Most cells a shared-formula group may span to be separated in one edit (a bigger group is refused). */
const SHARED_GROUP_CAP = 2_000_000;

// ----- types of edits -----

/** What planEdit knows about one cell (positions are logical; ids are what the overlay uses). */
export interface CellState {
  rowId: number;
  colId: number;
  key: number;
  override: CellOverride | undefined;
  /** Effective content (undefined = empty); a formula cell: its cached result. */
  value: FileValue | undefined;
  /** Effective formula in FILE syntax (a shared formula's clones expanded), undefined = no formula. */
  formula: string | undefined;
  /** Effective style-table index and its number format ('General' when none) / wrap flag. */
  style: number;
  numFmt: string;
  wrap: boolean;
  /** The cell is locked (matters on a protected sheet). */
  locked: boolean;
  /** The cell is the master of a shared formula that is still shared (no overlay entry yet). */
  sharedMaster: boolean;
  hasHyperlink: boolean;
}

/** One user action = one Edit = one journal entry = one VS Code undo step (contract §2.2). */
export interface Edit {
  /** The state id this edit produces; the document assigns it when it commits (planEdit leaves 0). */
  id: number;
  kind: EditKind;
  sheetId: SheetId | null;
  /** The cells the edit touches (logical positions at edit time). */
  range: Range | null;
  /** VS Code undo label, e.g. "Edit B4". */
  label: string;
  /** Positions moved (rows / columns / sheets / sort) or merge / unmerge: bumps structureVersion. false for cell edits. */
  structural: boolean;
  /**
   * What the file needs, positions at edit time. Convention for `cells` edits: operations before the last one are
   * file-only fixes (separating a shared formula); the LAST operation holds the cells the user changed, and the display
   * (applyEdit) is derived from it.
   */
  after: { ops: PackageOp[]; newIds?: { rows?: [number, number]; cols?: [number, number]; sheet?: number } };
  /** Display-only restore data, filled by the first applyEdit; never written to the file. */
  before?: UndoData;
  /**
   * (v0.2.2, additive) The host asks the user before it commits the edit (contract §5.5 prompts): 'mergeClears' = a merge
   * removes values outside the upper-left cell.
   */
  confirm?: 'mergeClears' | 'sheetDelete';
}

/** Only what an edit changed (compact). P4 adds formulas / objects / sheets. */
export interface UndoData {
  /** Overlay entries before the edit (undefined = there was none). */
  cells?: [key: number, prev: CellOverride | undefined][];
  /** Index map pieces an edit replaced (structure, sort: P4). */
  maps?: { axis: 'rows' | 'content' | 'cols'; at: number; removed: IndexPiece[]; insertedCount: number }[];
  /** (v0.2.2) Row / column properties before the edit, by sheet and id (undefined = there was no entry). */
  props?: [sheet: SheetId, axis: 'row' | 'col', id: number, prev: LineProps | undefined][];
  /** (v0.2.2) Objects before the edit, by sheet (a field set to undefined = it was as loaded). */
  objects?: [sheet: SheetId, prev: Partial<SheetObjects>][];
  /** (v0.2.2) The sheet list before the edit (order, changed sheet properties). */
  sheets?: SheetListSnapshot;
  /** (v0.2.2, S2b) SheetView.formulas entries before a structural edit (undefined = there was none). */
  formulas?: [sheet: SheetId, key: number, prev: string | undefined][];
  /**
   * (v0.2.2, S2b) Insert / delete: undo first rewrites every SheetView.formulas entry with this inverse op, then sets the
   * `formulas` entries (kept only where the inverse does not give the text back). Keeps undo small (10,000 formulas).
   */
  formulaShift?: RefOp;
  /** (v0.2.2, S2b) Overlay entries before an edit that changes several sheets (formulas rewritten, Replace All). */
  overs?: [sheet: SheetId, key: number, prev: CellOverride | undefined][];
  /** (v0.2.2, S2b) The defined names before the edit (prev undefined = as loaded). */
  names?: { prev: DefinedName[] | undefined };
}

/** (v0.2.2) Tab order (sheet ids) and the sheet properties an edit replaced. */
export interface SheetListSnapshot {
  order: SheetId[];
  props?: [sheet: SheetId, prev: SheetProps][];
  /** (S2b) The active sheet before the edit (a deleted active sheet comes back active). */
  active?: SheetId;
}

/** (v0.2.2, S2b) A defined name as the file stores it (`local` = localSheetId: the sheet's position in workbook.xml). */
export interface DefinedName {
  name: string;
  text: string;
  local?: number;
}

/**
 * (v0.2.2, S2b) What the host knows from the package (S4 sets it from its scans): lossy-v2 labels (detectLossyFeatures),
 * content that holds cell positions FileStudio cannot move, by sheet (page breaks, scenarios, ...), and the filtered
 * columns of each autoFilter (relative to its first column; a sheet that is not listed = unknown). Undefined = not
 * checked: structural edits are refused (fail closed).
 */
export interface StructureFacts {
  lossy: readonly string[];
  positionContent: ReadonlyMap<SheetId, readonly string[]>;
  filterColumns: ReadonlyMap<SheetId, readonly number[]>;
  /** What the structure stages of the save refuse (scanStructureFacts sets them; absent = none): very large sheets, */
  largeSheets?: readonly SheetId[];
  /** content of the whole workbook they cannot follow ('threaded comments'), */
  workbookContent?: string;
  /** sheets with relationships (links, notes, printer settings: not duplicated), */
  sheetsWithRels?: ReadonlySet<SheetId>;
  /** the ranges of the pivot tables of a sheet (merge and Clear All are refused there), */
  pivotRanges?: ReadonlyMap<SheetId, readonly Range[]>;
  /** and the extLst / dataConsolidate elements of a sheet, which can name other sheets and are not rewritten. */
  foreignRefs?: ReadonlyMap<SheetId, readonly { local: string; xml: string }[]>;
}

/** The rows whose display changed: logical rows [start, end) of the sheet; `meta`: the sheet's meta changed (used range). */
export interface RowsChange {
  sheetId: SheetId | null;
  rows?: [start: number, end: number];
  structural: boolean;
  meta: boolean;
}

/** What planEdit answers: an Edit, or why there is none. */
export type PlanResult = Edit | { blocked: BlockReason[] } | { invalid: string } | { noop: true };

export const EDIT_TOO_LARGE_TEXT = 'This change is too large (max 1,000,000 cells).';
export const EDIT_NOT_AVAILABLE_TEXT = 'This action is not available.';
const EDIT_UNKNOWN_SHEET_TEXT = 'This sheet is no longer in the workbook.';
const EDIT_BAD_REQUEST_TEXT = 'This change is not valid.';
const EDIT_BAD_TEXT = 'The text contains a character Excel cannot store.';
const MAX_EDIT_CELLS = 1_000_000;
const MAX_CELL_TEXT = 32_767;
const MAX_EDIT_CHARS = 16 * 1024 * 1024;
const MAX_CLEAR_RANGES = 1000;

// ----- cell input -----
// What a typed text means (en-US, contract §5.2). Anything not recognised stays text: a text is never changed into a
// number by a guess, and a number with more than 15 significant digits stays text (Excel would round it silently).

/** Result of parseCellInput. */
export type CellInput =
  | { kind: 'empty' }
  /** `quotePrefix`: typed with a leading apostrophe (stored text, the apostrophe is not part of it). */
  | { kind: 'text'; text: string; quotePrefix: boolean }
  /** `numFmt`: preset applied when the cell is General (percent, currency, grouping, date, time). */
  | { kind: 'number'; value: number; numFmt?: string }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'error'; value: string }
  /** '=' + more: `body` is what follows the '='; checkFormulaInput decides whether it is acceptable. */
  | { kind: 'formula'; body: string };

const ERROR_LITERALS: ReadonlySet<string> = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A']);
const NUMBER_RE = /^(\()?([+-])?(\$)?([+-])?((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)([eE][+-]?\d+)?(%)?(\))?$/;
const ISO_DATE_RE = /^(\d{4})-(\d{1,2})-(\d{1,2})$/;
const US_DATE_RE = /^(\d{1,2})\/(\d{1,2})\/(\d{4}|\d{2})$/;
const TIME_RE = /^(\d{1,2}):(\d{2})(?::(\d{2})(\.\d{1,3})?)?(?:\s?([AaPp][Mm]))?$/;

/** Does the number format show a percent (a % outside quotes, escapes and [..] codes, first section)? */
export function isPercentFormat(fmt: string | undefined): boolean {
  if (!fmt) return false;
  const first = fmt.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '').split(';')[0];
  return first.includes('%');
}

/**
 * Cell text -> what to store. `cell.numFmt` is the number format of the cell ('General' / undefined = General, '@' = Text).
 * `cell.autoPercent`: typed into a cell (not pasted); Excel's automatic percent entry then reads a plain number of 1 or
 * more in a percent-formatted cell as a percent (5 -> 5%, 0.25 stays 25%).
 * Pure; no knowledge of the workbook beyond that and the date system.
 */
export function parseCellInput(text: string, cell: { numFmt?: string; date1904?: boolean; autoPercent?: boolean } = {}): CellInput {
  if (text === '') return { kind: 'empty' };
  const fmt = cell.numFmt ?? 'General';
  if (fmt === '@') return { kind: 'text', text, quotePrefix: false };
  if (text.startsWith("'")) return text.length === 1 ? { kind: 'empty' } : { kind: 'text', text: text.slice(1), quotePrefix: true };
  if (text.startsWith('=') && text.length > 1) return { kind: 'formula', body: text.slice(1) };
  const t = text.trim();
  if (t === '') return { kind: 'text', text, quotePrefix: false };
  if (/^(true|false)$/i.test(t)) return { kind: 'boolean', value: t.toLowerCase() === 'true' };
  const upper = t.toUpperCase();
  if (upper.startsWith('#') && ERROR_LITERALS.has(upper)) return { kind: 'error', value: upper };
  const num = parseNumberText(t);
  if (num && cell.autoPercent && isPercentFormat(fmt) && (!num.numFmt || num.numFmt.startsWith('#,##0')) && Math.abs(num.value) >= 1) {
    const scaled = Number(`${num.value}e-2`);
    return { kind: 'number', value: Number.isFinite(scaled) ? scaled : num.value / 100 };
  }
  if (num) return { kind: 'number', value: num.value, ...(num.numFmt ? { numFmt: num.numFmt } : {}) };
  const when = parseDateTimeText(t, !!cell.date1904);
  if (when) return { kind: 'number', value: when.value, numFmt: when.numFmt };
  return { kind: 'text', text, quotePrefix: false };
}

function parseNumberText(t: string): { value: number; numFmt?: string } | undefined {
  const m = NUMBER_RE.exec(t);
  if (!m) return undefined;
  const [, open, sign1, currency, sign2, body, exp, percent, close] = m;
  if (!!open !== !!close || (sign1 && sign2) || (open && (sign1 || sign2))) return undefined;
  if (currency && exp) return undefined;
  const grouped = body.includes(',');
  if (grouped && exp) return undefined;
  const mantissa = body.replace(/,/g, '');
  // Excel keeps 15 significant digits and writes zeros for the rest: such a number stays text here, so no digit is lost.
  if (mantissa.replace('.', '').replace(/^0+/, '').replace(/0+$/, '').length > 15) return undefined;
  const power = exp ? parseInt(exp.slice(1), 10) : 0;
  let value = Number(`${mantissa}e${power - (percent ? 2 : 0)}`);
  if (!Number.isFinite(value)) return undefined;
  if (open || sign1 === '-' || sign2 === '-') value = -value;
  if (value === 0) value = 0; // no negative zero
  const decimals = body.includes('.') ? body.length - body.indexOf('.') - 1 : 0;
  let numFmt: string | undefined;
  if (percent) numFmt = decimals ? '0.00%' : '0%';
  else if (currency) numFmt = decimals ? '"$"#,##0.00' : '"$"#,##0';
  else if (grouped) numFmt = decimals ? '#,##0.00' : '#,##0';
  return { value, ...(numFmt ? { numFmt } : {}) };
}

/** Days from 1899-12-30 for a valid calendar date; undefined when the date does not exist. 1900-02-29 is Excel's fake day 60. */
function excelDateSerial(y: number, mo: number, d: number, date1904: boolean): number | undefined {
  if (y < 1900 || y > 9999 || mo < 1 || mo > 12 || d < 1 || d > 31) return undefined;
  if (y === 1900 && mo === 2 && d === 29) return date1904 ? undefined : 60;
  const ms = Date.UTC(2000, mo - 1, d);
  const date = new Date(ms);
  date.setUTCFullYear(y);
  if (date.getUTCFullYear() !== y || date.getUTCMonth() !== mo - 1 || date.getUTCDate() !== d) return undefined;
  const days = Math.round(date.getTime() / MS_PER_DAY) + 25569; // 1970-01-01 = 25569
  const serial = days < 61 ? days - 1 : days; // before 1900-03-01 Excel's 1900 system skips the fake Feb 29
  if (date1904) return serial - DATE1904_OFFSET >= 0 ? serial - DATE1904_OFFSET : undefined;
  return serial;
}

function parseDateTimeText(t: string, date1904: boolean): { value: number; numFmt: string } | undefined {
  let datePart = t;
  let timePart: string | undefined;
  const split = /^(\S+?)(?:[ T](\d{1,2}:\d{2}.*))?$/.exec(t);
  if (split) {
    datePart = split[1];
    timePart = split[2];
  }
  let serial: number | undefined;
  if (timePart === undefined && TIME_RE.test(t)) {
    const time = parseTimeText(t);
    return time ? { value: time.fraction, numFmt: time.numFmt } : undefined;
  }
  const iso = ISO_DATE_RE.exec(datePart);
  const us = iso ? null : US_DATE_RE.exec(datePart);
  if (iso) serial = excelDateSerial(+iso[1], +iso[2], +iso[3], date1904);
  else if (us) {
    let y = +us[3];
    if (us[3].length === 2) y += y < 30 ? 2000 : 1900;
    serial = excelDateSerial(y, +us[1], +us[2], date1904);
  }
  if (serial === undefined) return undefined;
  if (timePart === undefined) return { value: serial, numFmt: BUILTIN_NUMFMTS[14] };
  const time = parseTimeText(timePart);
  return time ? { value: serial + time.fraction, numFmt: BUILTIN_NUMFMTS[22] } : undefined;
}

function parseTimeText(t: string): { fraction: number; numFmt: string } | undefined {
  const m = TIME_RE.exec(t);
  if (!m) return undefined;
  let hour = +m[1];
  const minute = +m[2];
  const second = m[3] === undefined ? 0 : +m[3] + (m[4] ? Number(m[4]) : 0);
  const ampm = m[5]?.toUpperCase();
  if (ampm) {
    if (hour < 1 || hour > 12) return undefined;
    hour = (hour % 12) + (ampm === 'PM' ? 12 : 0);
  }
  if (hour > 23 || minute > 59 || second >= 60) return undefined;
  const numFmt = ampm ? (m[3] === undefined ? BUILTIN_NUMFMTS[18] : BUILTIN_NUMFMTS[19]) : m[3] === undefined ? BUILTIN_NUMFMTS[20] : BUILTIN_NUMFMTS[21];
  return { fraction: (hour * 3600 + minute * 60 + second) / 86400, numFmt };
}

// ----- plan -----

/** Where the blocks of one edit are collected: one BlockReason per code and message, `where` capped at 12 (+ "+N more"). */
class BlockCollector {
  private readonly byKey = new Map<string, { code: BlockReason['code']; message: string; where: string[]; more: number }>();

  add(code: BlockReason['code'], message: string, where: string): void {
    const key = `${code}\n${message}`;
    let entry = this.byKey.get(key);
    if (!entry) this.byKey.set(key, (entry = { code, message, where: [], more: 0 }));
    if (entry.where.length < 12) entry.where.push(where);
    else entry.more++;
  }

  get any(): boolean {
    return this.byKey.size > 0;
  }

  result(): BlockReason[] {
    return [...this.byKey.values()].map((e) => ({ code: e.code, message: e.message, where: e.more ? [...e.where, `+${e.more} more`] : e.where }));
  }
}

const rangeText = (g: Range): string => (g.r0 === g.r1 && g.c0 === g.c1 ? `${indexToCol(g.c0)}${g.r0 + 1}` : `${indexToCol(g.c0)}${g.r0 + 1}:${indexToCol(g.c1)}${g.r1 + 1}`);

/** Plans a cell edit (setCells, clear contents); changes nothing (except that the style table may learn a derived style). */
function planCellEdit(m: WorkbookModel, i: EditIntent): PlanResult {
  if (i.kind !== 'setCells' && i.kind !== 'clear') return { blocked: [{ code: 'unsupported', message: EDIT_NOT_AVAILABLE_TEXT, where: [] }] };
  if (m.sheetIndexOf(i.sheetId) < 0) return { invalid: EDIT_UNKNOWN_SHEET_TEXT };
  if (m.idProblem) return { blocked: [{ code: 'unsupported', message: m.idProblem, where: [] }] };
  return i.kind === 'setCells' ? planSetCells(m, i) : planClear(m, i);
}

/** The blocks that apply to a value edit of one cell (array, table, protected sheet, host facts), added to `blocks`; true = the cell is blocked. */
function blockCell(m: WorkbookModel, sheetId: SheetId, sheetName: string, protectedSheet: boolean, r: number, c: number, st: CellState, blocks: BlockCollector): boolean {
  let hit = false;
  const where = (): string => `${quoteSheetForRef(sheetName)}!${indexToCol(c)}${r + 1}`;
  const array = m.arrayRangeAt(sheetId, st.rowId, st.colId);
  if (array) {
    blocks.add('array', `This cell is part of an array formula (${rangeText(array)}). Edit it in Excel.`, where());
    hit = true;
  }
  const table = m.tableCellAt(sheetId, r, c);
  if (table) {
    blocks.add('table', `${indexToCol(c)}${r + 1} is part of the ${table.part === 'header' ? 'header row' : 'totals row'} of table “${table.name}”. Change it in Excel.`, where());
    hit = true;
  }
  if (protectedSheet && st.locked) {
    blocks.add('protected', 'The sheet is protected in Excel.', where());
    hit = true;
  }
  const extra = m.extraCellBlock?.(sheetId, r, c);
  if (extra) {
    blocks.add('unsupported', extra, where());
    hit = true;
  }
  return hit;
}

/** File operations that separate a shared formula whose master is about to change: every other cell gets its own <f>. */
function separateSharedFormula(m: WorkbookModel, sheetId: SheetId, st: CellState, r: number, c: number, blocks: BlockCollector, into: Map<number, [number, number, CellPatch]>): void {
  const clones = m.sharedClones(sheetId, st.rowId, st.colId);
  if (clones === undefined) return;
  if (clones === 'large') {
    blocks.add('unsupported', 'This shared formula covers too many cells to change safely here. Edit it in Excel.', `${indexToCol(c)}${r + 1}`);
    return;
  }
  for (const k of clones) {
    // A translation that leaves the grid (#REF!) is not what Excel computes for the clone: refuse instead of writing it.
    if (k.formula.includes('#REF!')) {
      blocks.add('unsupported', 'A formula copied from this one cannot be separated safely here. Edit it in Excel.', `${indexToCol(k.c)}${k.r + 1}`);
      return;
    }
    into.set(cellKey(k.r, k.c), [k.r, k.c, { formula: k.formula, cached: k.cached }]);
  }
}

function sheetNumber(id: SheetId): number {
  return Number(id.slice(1));
}

function boxOf(cells: readonly [number, number, unknown][]): Range {
  let r0 = Infinity;
  let r1 = -1;
  let c0 = Infinity;
  let c1 = -1;
  for (const [r, c] of cells) {
    if (r < r0) r0 = r;
    if (r > r1) r1 = r;
    if (c < c0) c0 = c;
    if (c > c1) c1 = c;
  }
  return { r0, c0, r1, c1 };
}

function sortedCells<T extends [number, number, unknown]>(cells: Iterable<T>): T[] {
  return [...cells].sort((a, b) => a[0] - b[0] || a[1] - b[1]);
}

function planSetCells(m: WorkbookModel, i: Extract<EditIntent, { kind: 'setCells' }>): PlanResult {
  const sheetId = i.sheetId;
  const cells = i.cells;
  if (!Array.isArray(cells)) return { invalid: EDIT_BAD_REQUEST_TEXT };
  if (cells.length === 0) return { noop: true };
  if (cells.length > MAX_EDIT_CELLS) return { invalid: EDIT_TOO_LARGE_TEXT };
  const multi = cells.length > 1;
  const date1904 = m.usesDate1904;
  const names = m.sheetNames();
  const sheetName = names[m.sheetIndexOf(sheetId)];
  const protectedSheet = m.sheetProtected(sheetId);
  const blocks = new BlockCollector();
  const planned = new Map<number, [number, number, CellPatch]>();
  const separated = new Map<number, [number, number, CellPatch]>();
  const separatedMasters = new Set<number>();
  const formulas = new Map<string, FormulaCheck>();
  let chars = 0;
  for (const entry of multi ? lastWriteWins(cells) : cells) {
    if (!Array.isArray(entry) || entry.length !== 3 || typeof entry[2] !== 'string') return { invalid: EDIT_BAD_REQUEST_TEXT };
    let [r, c] = entry;
    const text = entry[2].includes('\r') ? entry[2].replace(/\r\n?/g, '\n') : entry[2];
    if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0 || r >= MAX_ROWS || c >= MAX_COLS) return { invalid: EDIT_BAD_REQUEST_TEXT };
    if (text.length > MAX_CELL_TEXT) return { invalid: `This text is too long for a cell (max ${MAX_CELL_TEXT.toLocaleString('en-US')} characters).` };
    if ((chars += text.length) > MAX_EDIT_CHARS) return { invalid: EDIT_TOO_LARGE_TEXT };
    if (hasLoneSurrogate(text)) return { invalid: EDIT_BAD_TEXT };
    // A merged cell holds its value in the top-left cell: a single edit goes there (Excel); in a block the other cells of the merge are skipped when empty and refuse the edit otherwise.
    const merge = m.mergeAt(sheetId, r, c);
    if (merge && (r !== merge.r0 || c !== merge.c0)) {
      if (!multi) {
        r = merge.r0;
        c = merge.c0;
      } else {
        if (text !== '') blocks.add('merge', `${rangeText(merge)} is a merged cell. Paste a block that matches the merged cells, or paste somewhere else.`, `${quoteSheetForRef(sheetName)}!${indexToCol(c)}${r + 1}`);
        continue;
      }
    }
    const st = m.cellState(sheetId, r, c);
    if (!st) return { invalid: EDIT_UNKNOWN_SHEET_TEXT };
    const input = parseCellInput(text, { numFmt: st.numFmt, date1904, autoPercent: !multi });
    const patch: CellPatch = {};
    const deltas: StyleDelta[] = [];
    switch (input.kind) {
      case 'empty':
        if (st.value === undefined && st.formula === undefined) continue;
        patch.value = null;
        break;
      case 'text': {
        const wantWrap = input.text.includes('\n') && !st.wrap;
        if (st.formula === undefined && st.value?.t === 's' && st.value.v === input.text && !wantWrap) continue;
        patch.value = { t: 's', v: input.text };
        if (wantWrap) deltas.push({ wrap: true });
        if (input.quotePrefix) deltas.push({ quotePrefix: true });
        break;
      }
      case 'number': {
        const preset = st.numFmt === 'General' && input.numFmt ? input.numFmt : undefined;
        if (st.formula === undefined && st.value?.t === 'n' && st.value.v === input.value && !preset) continue;
        patch.value = { t: 'n', v: input.value };
        if (preset) deltas.push({ numFmt: preset });
        break;
      }
      case 'boolean':
        if (st.formula === undefined && st.value?.t === 'b' && st.value.v === input.value) continue;
        patch.value = { t: 'b', v: input.value };
        break;
      case 'error':
        if (st.formula === undefined && st.value?.t === 'e' && st.value.v === input.value) continue;
        patch.value = { t: 'e', v: input.value };
        break;
      case 'formula': {
        let check = formulas.get(input.body);
        if (!check) formulas.set(input.body, (check = checkFormulaInput(input.body, names)));
        if (!check.ok) {
          if (check.reason === 'invalid') return { invalid: check.message };
          blocks.add(check.block.code, check.block.message, `${quoteSheetForRef(sheetName)}!${indexToCol(c)}${r + 1}`);
          continue;
        }
        if (st.formula === check.file) continue;
        patch.formula = check.file;
        patch.cached = null; // no <v> until the formula is calculated (P5): the cell shows 'stale'
        break;
      }
    }
    blockCell(m, sheetId, sheetName, protectedSheet, r, c, st, blocks);
    if (deltas.length) patch.style = deltas;
    if (st.sharedMaster && !separatedMasters.has(st.key)) {
      separatedMasters.add(st.key);
      separateSharedFormula(m, sheetId, st, r, c, blocks, separated);
    }
    planned.set(st.key, [r, c, patch]);
  }
  if (blocks.any) return { blocked: blocks.result() };
  if (!planned.size) return { noop: true };
  return buildCellsEdit(sheetId, 'setCells', planned, separated, planned.size === 1 ? `Edit ${rangeText(boxOf([...planned.values()]))}` : `Edit ${planned.size.toLocaleString('en-US')} cells`);
}

/** One entry per cell, the last one sent for it (the order of the rest is kept); malformed entries stay for the checks. */
function lastWriteWins<T>(cells: readonly T[]): T[] {
  const seen = new Set<number>();
  const out: T[] = [];
  for (let k = cells.length - 1; k >= 0; k--) {
    const e = cells[k] as unknown;
    if (Array.isArray(e) && Number.isInteger(e[0]) && Number.isInteger(e[1])) {
      const key = (e[0] as number) * MAX_COLS + (e[1] as number);
      if (seen.has(key)) continue;
      seen.add(key);
    }
    out.push(cells[k]);
  }
  return out.reverse();
}

function planClear(m: WorkbookModel, i: Extract<EditIntent, { kind: 'clear' }>): PlanResult {
  const sheetId = i.sheetId;
  if (i.what !== 'contents') return { blocked: [{ code: 'unsupported', message: EDIT_NOT_AVAILABLE_TEXT, where: [] }] };
  if (!Array.isArray(i.ranges)) return { invalid: EDIT_BAD_REQUEST_TEXT };
  if (i.ranges.length > MAX_CLEAR_RANGES) return { invalid: EDIT_TOO_LARGE_TEXT };
  const sheetName = m.sheetNames()[m.sheetIndexOf(sheetId)];
  const protectedSheet = m.sheetProtected(sheetId);
  const blocks = new BlockCollector();
  const planned = new Map<number, [number, number, CellPatch]>();
  const separated = new Map<number, [number, number, CellPatch]>();
  const separatedMasters = new Set<number>();
  for (const g of i.ranges) {
    if (!g || ![g.r0, g.c0, g.r1, g.c1].every((n) => Number.isInteger(n) && n >= 0) || g.r0 > g.r1 || g.c0 > g.c1 || g.r1 >= MAX_ROWS || g.c1 >= MAX_COLS) return { invalid: EDIT_BAD_REQUEST_TEXT };
    m.forEachExistingCell(sheetId, g, (r, c) => {
      if (m.filterHidesRow(sheetId, r)) return; // Excel: rows hidden by a filter keep their data
      const st = m.cellState(sheetId, r, c);
      if (!st || (st.value === undefined && st.formula === undefined) || planned.has(st.key)) return;
      if (blockCell(m, sheetId, sheetName, protectedSheet, r, c, st, blocks)) return;
      if (st.sharedMaster && !separatedMasters.has(st.key)) {
        separatedMasters.add(st.key);
        separateSharedFormula(m, sheetId, st, r, c, blocks, separated);
      }
      planned.set(st.key, [r, c, { value: null }]);
      if (planned.size > MAX_EDIT_CELLS) blocks.add('limit', EDIT_TOO_LARGE_TEXT, `${quoteSheetForRef(sheetName)}!${indexToCol(c)}${r + 1}`);
    });
  }
  if (blocks.any) return { blocked: blocks.result() };
  if (!planned.size) return { noop: true };
  const box = boxOf([...planned.values()]);
  const label = i.ranges.length === 1 ? `Clear ${rangeText(i.ranges[0])}` : 'Clear contents';
  return buildCellsEdit(sheetId, 'clear', planned, separated, planned.size === 1 ? `Clear ${rangeText(box)}` : label);
}

function buildCellsEdit(
  sheetId: SheetId,
  kind: 'setCells' | 'clear',
  planned: Map<number, [number, number, CellPatch]>,
  separated: Map<number, [number, number, CellPatch]>,
  label: string,
): Edit {
  // A cell the user changes needs no separate fix.
  for (const key of planned.keys()) separated.delete(key);
  const sheet = sheetNumber(sheetId);
  const ops: PackageOp[] = [];
  if (separated.size) ops.push({ kind: 'cells', sheet, cells: sortedCells(separated.values()) });
  ops.push({ kind: 'cells', sheet, cells: sortedCells(planned.values()) });
  return { id: 0, kind, sheetId, range: boxOf([...planned.values()]), label, structural: false, after: { ops } };
}

// ----- apply / invert -----

/** The overlay entry a cell patch stands for (the display side of the file operation), given the cell as it is now. */
function overrideOfPatch(m: WorkbookModel, st: CellState, patch: CellPatch): CellOverride {
  const o: CellOverride = {};
  const set = (v: FileValue): void => {
    o.t = v.t === 'n' ? 'n' : v.t === 's' ? 's' : v.t === 'b' ? 'b' : 'e';
    o.v = v.v;
  };
  if (patch.formula !== undefined) {
    o.f = patch.formula;
    if (patch.cached) set(patch.cached);
    else o.calc = 'stale';
  } else if (patch.value === null) {
    o.t = 'z';
  } else if (patch.value) {
    set(patch.value);
  } else {
    throw new Error('applyEdit: a cell patch without a value or formula is not supported yet');
  }
  if (patch.style?.length) {
    const s = m.deriveStyle(st.style, patch.style);
    if (s !== st.style || st.override?.s !== undefined) o.s = s;
  } else if (st.override?.s !== undefined) {
    o.s = st.override.s;
  }
  return o;
}

function cellsOpOf(e: Edit): Extract<PackageOp, { kind: 'cells' }> {
  const op = e.after.ops[e.after.ops.length - 1];
  if (!op || op.kind !== 'cells') throw new Error('applyEdit: the edit has no cell operation');
  return op;
}

function changeOf(m: WorkbookModel, e: Edit): RowsChange {
  const meta = e.sheetId ? m.updateExtent(e.sheetId) : false;
  m.dropListCaches();
  return { sheetId: e.sheetId, rows: e.range ? [e.range.r0, e.range.r1 + 1] : undefined, structural: false, meta };
}

/**
 * Applies an edit to the display model (the first time and for redo). Everything is validated before the first change:
 * a throw leaves the model as it was. The first run records the overlay entries it replaced in `e.before`.
 */
export function applyEdit(m: WorkbookModel, e: Edit): RowsChange {
  try {
    return applyEditNow(m, e);
  } finally {
    bumpEditSerial(m);
  }
}

/** (v0.2.2) Counts applyEdit / invertEdit calls per model: a P4 Edit planned before another edit was applied is stale. */
const editSerial = new WeakMap<WorkbookModel, number>();
/** The model's edit serial when a P4 Edit was planned. */
const plannedAt = new WeakMap<Edit, number>();
const bumpEditSerial = (m: WorkbookModel): void => void editSerial.set(m, (editSerial.get(m) ?? 0) + 1);

function applyEditNow(m: WorkbookModel, e: Edit): RowsChange {
  if (isP4Edit(e)) return applyP4(m, e);
  if (e.kind !== 'setCells' && e.kind !== 'clear') throw new Error(`applyEdit: unsupported edit kind '${e.kind}'`);
  const view = e.sheetId ? m.viewOf(e.sheetId) : undefined;
  if (!e.sheetId || !view) throw new Error('applyEdit: unknown sheet');
  const op = cellsOpOf(e);
  const writes: [rowId: number, colId: number, o: CellOverride][] = [];
  for (const [r, c, patch] of op.cells) {
    const st = m.cellState(e.sheetId, r, c);
    if (!st) throw new Error('applyEdit: unknown cell');
    writes.push([st.rowId, st.colId, overrideOfPatch(m, st, patch)]);
  }
  const record = e.before === undefined;
  const before: [number, CellOverride | undefined][] = [];
  for (const [rowId, colId, o] of writes) {
    if (record) before.push([cellKey(rowId, colId), view.over.get(cellKey(rowId, colId))]);
    setOverride(view, rowId, colId, o);
  }
  if (record) e.before = { cells: before };
  return changeOf(m, e);
}

/** Takes an applied edit back: the overlay entries it replaced come back exactly (e.before). */
export function invertEdit(m: WorkbookModel, e: Edit): RowsChange {
  try {
    return invertEditNow(m, e);
  } finally {
    bumpEditSerial(m);
  }
}

function invertEditNow(m: WorkbookModel, e: Edit): RowsChange {
  if (isP4Edit(e)) return invertP4(m, e);
  const view = e.sheetId ? m.viewOf(e.sheetId) : undefined;
  if (!e.sheetId || !view) throw new Error('invertEdit: unknown sheet');
  const cells = e.before?.cells;
  if (!cells) throw new Error('invertEdit: the edit was never applied');
  for (let k = cells.length - 1; k >= 0; k--) {
    const [key, prev] = cells[k];
    const rowId = Math.floor(key / CELL_KEY_COLS);
    setOverride(view, rowId, key - rowId * CELL_KEY_COLS, prev);
  }
  return changeOf(m, e);
}

// ----- P4 plan: dark launch -----
// (v0.2.2, P4 S2a) Formatting and sheet operations: style, clear formats / all, merge / unmerge, resize, sheetAdd,
// sheetMove, sheetHide, tabColor. SPEC-0.2.2 §1.2 "dark launch" ended with S4: planEdit plans these kinds, and the host
// offers them (XLSX_EDIT_KINDS) and refuses a kind it does not offer before planEdit. Excel facts behind
// the rules (COM probe, Excel 16 build 20625): merging gives every cell of the area the upper-left cell's format (its
// borders follow mergeEdges) and creates the missing ones; with an empty upper-left cell Excel moves another value there (blocked here); Clear Formats of
// a whole merged area unmerges it, of a part is refused; Clear All also removes notes, links and data validation;
// formatting a whole column creates the cells where a formatted row crosses it (and the other way round); the whole sheet
// sets every column and every formatted row. Every edit here is one Edit whose `after.ops` the display follows exactly
// (applyEdit) and whose `before` takes it back (invertEdit).

/** The P4 kinds planned here (S2a). */
const S2A_KINDS: ReadonlySet<string> = new Set(['style', 'merge', 'unmerge', 'resize', 'sheetAdd', 'sheetMove', 'sheetHide', 'tabColor']);

/** (v0.2.2) The P4 kinds of S2b: structure, sort, sheet rename / delete / duplicate, Replace All. */
const S2B_KINDS: ReadonlySet<string> = new Set(['insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'sheetRename', 'sheetDelete', 'sheetDuplicate', 'replaceAll']);

/**
 * Plans one edit; changes nothing (except that the style table may learn a derived style). See PlanResult. (v0.2.2 S4)
 * Plans every P4 kind: the host offers them (XLSX_EDIT_KINDS) and checks the kind first (SPEC-0.2.2 §1.2).
 */
export function planEdit(m: WorkbookModel, i: EditIntent): PlanResult {
  if (!i || typeof i !== 'object') return { invalid: EDIT_BAD_REQUEST_TEXT };
  if (i.kind === 'setCells') {
    // (S2b) A paste into rows a filter hides is refused.
    const filtered = pasteFilterBlock(m, i);
    if (filtered) return { blocked: filtered };
  }
  const clearFormats = i.kind === 'clear' && (i.what === 'formats' || i.what === 'all');
  if (!clearFormats && !S2A_KINDS.has(i.kind) && !S2B_KINDS.has(i.kind)) return planCellEdit(m, i);
  if ('sheetId' in i && m.sheetIndexOf(i.sheetId) < 0) return { invalid: EDIT_UNKNOWN_SHEET_TEXT };
  if (m.idProblem) return { blocked: [{ code: 'unsupported', message: m.idProblem, where: [] }] };
  const plan = planP4(m, i);
  if ('after' in plan) plannedAt.set(plan, editSerial.get(m) ?? 0);
  return plan;
}

/** The tests of S2 / S3 plan through this name (the same planner as planEdit since S4). */
export const planEditForTest = planEdit;

/** The planner of a P4 kind (or Clear Formats / Clear All). */
function planP4(m: WorkbookModel, i: EditIntent): PlanResult {
  switch (i.kind) {
    case 'clear':
      return planClearFormats(m, i);
    case 'style':
      return planStyle(m, i);
    case 'merge':
      return planMerge(m, i);
    case 'unmerge':
      return planUnmerge(m, i);
    case 'resize':
      return planResize(m, i);
    case 'sheetAdd':
    case 'sheetMove':
    case 'sheetHide':
    case 'tabColor':
      return planSheetOp(m, i);
    case 'insertRows':
    case 'deleteRows':
    case 'insertCols':
    case 'deleteCols':
      return planAxis(m, i);
    case 'sort':
      return planSort(m, i);
    case 'sheetRename':
      return planSheetRename(m, i);
    case 'sheetDelete':
      return planSheetDelete(m, i);
    case 'sheetDuplicate':
      return planSheetDuplicate(m, i);
    case 'replaceAll':
      return planReplaceAll(m, i);
    default:
      return { invalid: EDIT_BAD_REQUEST_TEXT };
  }
}

const isRange = (g: unknown): g is Range => {
  const x = g as Range | null;
  return !!x && [x.r0, x.c0, x.r1, x.c1].every((n) => Number.isInteger(n) && n >= 0) && x.r0 <= x.r1 && x.c0 <= x.c1 && x.r1 < MAX_ROWS && x.c1 < MAX_COLS;
};

const wholeColumns = (g: Range): boolean => g.r0 === 0 && g.r1 === MAX_ROWS - 1;
const wholeRows = (g: Range): boolean => g.c0 === 0 && g.c1 === MAX_COLS - 1;
const overlaps = (a: Range, b: Range): boolean => a.r0 <= b.r1 && a.r1 >= b.r0 && a.c0 <= b.c1 && a.c1 >= b.c0;
const inside = (a: Range, b: Range): boolean => a.r0 >= b.r0 && a.r1 <= b.r1 && a.c0 >= b.c0 && a.c1 <= b.c1;
const sameRange = (a: Range, b: Range): boolean => a.r0 === b.r0 && a.c0 === b.c0 && a.r1 === b.r1 && a.c1 === b.c1;

function sheetWhere(m: WorkbookModel, sheetId: SheetId, g: Range): string {
  return `${quoteSheetForRef(m.sheetNames()[m.sheetIndexOf(sheetId)])}!${rangeText(g)}`;
}

/** Rows of a big (lazy) sheet an edit may read at once (SPEC-0.2.2 §1.3: the 0.2.1 row-window rule). */
function lazyRowsBlock(m: WorkbookModel, sheetId: SheetId, ranges: readonly Range[]): BlockReason[] | undefined {
  if (!m.isLazy(sheetId)) return undefined;
  const rows = new Set<number>();
  for (const g of ranges) {
    if (g.r1 - g.r0 + 1 > lazyTuning.maxRequestRows) return [{ code: 'limit', message: LAZY_TOO_MANY_ROWS_TEXT, where: [sheetWhere(m, sheetId, g)] }];
    for (let r = g.r0; r <= g.r1 && rows.size <= lazyTuning.maxRequestRows; r++) rows.add(r);
  }
  return rows.size > lazyTuning.maxRequestRows ? [{ code: 'limit', message: LAZY_TOO_MANY_ROWS_TEXT, where: [sheetWhere(m, sheetId, ranges[0])] }] : undefined;
}

/** Grows a range until no merged area sticks out of it (Excel selects merged areas whole). */
export function expandToMerges(merges: readonly Range[], g: Range): Range {
  const out = { ...g };
  for (let changed = true; changed; ) {
    changed = false;
    for (const mg of merges) {
      if (!overlaps(mg, out) || inside(mg, out)) continue;
      out.r0 = Math.min(out.r0, mg.r0);
      out.c0 = Math.min(out.c0, mg.c0);
      out.r1 = Math.max(out.r1, mg.r1);
      out.c1 = Math.max(out.c1, mg.c1);
      changed = true;
    }
  }
  return out;
}

// ----- style -----

const ARGB_TEXT_RE = /^[0-9A-Fa-f]{8}$/;
const DELTA_KEYS: ReadonlySet<string> = new Set(['bold', 'italic', 'underline', 'strike', 'fontColor', 'fill', 'border', 'hAlign', 'vAlign', 'wrap', 'numFmt', 'quotePrefix']);
const BORDER_SIDE_STYLES: ReadonlySet<string> = new Set(['thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair']);
/** C0 controls (but tab / line feed / carriage return) and U+FFFE / U+FFFF: XML cannot hold them. */
const FORMAT_CODE_BAD_RE = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/;

/** A checked copy of a StyleDelta (colours in upper case), null when it changes nothing, or why it is not valid. */
function checkStyleDelta(d: unknown): StyleDelta | null | string {
  if (!d || typeof d !== 'object' || Array.isArray(d)) return EDIT_BAD_REQUEST_TEXT;
  const src = d as Record<string, unknown>;
  const out: StyleDelta = {};
  const colour = (v: unknown): string | null | undefined => (v === null ? null : typeof v === 'string' && ARGB_TEXT_RE.test(v) ? v.toUpperCase() : undefined);
  for (const key of Object.keys(src)) {
    const v = src[key];
    if (!DELTA_KEYS.has(key) || v === undefined) return EDIT_BAD_REQUEST_TEXT;
    switch (key) {
      case 'bold':
      case 'italic':
      case 'strike':
      case 'wrap':
      case 'quotePrefix':
        if (typeof v !== 'boolean') return EDIT_BAD_REQUEST_TEXT;
        out[key] = v;
        break;
      case 'underline':
        if (v !== null && v !== 'single' && v !== 'double') return EDIT_BAD_REQUEST_TEXT;
        out.underline = v;
        break;
      case 'fontColor':
      case 'fill': {
        const c = colour(v);
        if (c === undefined) return EDIT_BAD_REQUEST_TEXT;
        out[key] = c;
        break;
      }
      case 'hAlign':
        if (v !== null && v !== 'left' && v !== 'center' && v !== 'right' && v !== 'justify') return EDIT_BAD_REQUEST_TEXT;
        out.hAlign = v;
        break;
      case 'vAlign':
        if (v !== null && v !== 'top' && v !== 'center' && v !== 'bottom') return EDIT_BAD_REQUEST_TEXT;
        out.vAlign = v;
        break;
      case 'numFmt':
        if (typeof v !== 'string' || !v || v.length > 255 || FORMAT_CODE_BAD_RE.test(v) || hasLoneSurrogate(v)) return EDIT_BAD_REQUEST_TEXT;
        out.numFmt = v;
        break;
      case 'border': {
        if (!v || typeof v !== 'object' || Array.isArray(v)) return EDIT_BAD_REQUEST_TEXT;
        const border: NonNullable<StyleDelta['border']> = {};
        for (const [side, edge] of Object.entries(v as Record<string, unknown>)) {
          if (side !== 'top' && side !== 'bottom' && side !== 'left' && side !== 'right') return EDIT_BAD_REQUEST_TEXT;
          if (edge === null) {
            border[side] = null;
            continue;
          }
          const e = edge as { style?: unknown; color?: unknown } | undefined;
          if (!e || typeof e !== 'object' || typeof e.style !== 'string' || !BORDER_SIDE_STYLES.has(e.style) || Object.keys(e).some((k) => k !== 'style' && k !== 'color')) return EDIT_BAD_REQUEST_TEXT;
          const c = e.color === undefined ? undefined : colour(e.color);
          if (e.color !== undefined && !c) return EDIT_BAD_REQUEST_TEXT;
          border[side] = c ? { style: e.style as NonNullable<BorderSide>['style'], color: c } : { style: e.style as NonNullable<BorderSide>['style'] };
        }
        if (!Object.keys(border).length) return EDIT_BAD_REQUEST_TEXT;
        out.border = border;
        break;
      }
    }
  }
  return Object.keys(out).length ? out : null;
}

/** '#RRGGBB' of an 'AARRGGBB' colour (the grid drops alpha, as resolveColor does). */
const argbToHex = (argb: string): string => `#${argb.slice(2).toUpperCase()}`;

/**
 * A display style with deltas applied, as the file's xf will look (XLSX PATCH deriveXf): font flags / colour, solid fill or
 * none, border sides, alignment, wrap, number format. Keys in CellStyle order, empty parts dropped.
 */
function styleWithDeltas(from: CellStyle, deltas: readonly StyleDelta[]): CellStyle {
  const d = mergeStyleDeltas(deltas);
  const font: FontStyle = { ...from.font };
  const flag = (key: 'bold' | 'italic' | 'strike', on: boolean | undefined): void => {
    if (on === true) font[key] = true;
    else if (on === false) delete font[key];
  };
  flag('bold', d.bold);
  flag('italic', d.italic);
  flag('strike', d.strike);
  if (d.underline === null) delete font.underline;
  else if (d.underline) font.underline = d.underline;
  if (d.fontColor === null) delete font.color;
  else if (d.fontColor) font.color = argbToHex(d.fontColor);
  let fill = from.fill;
  let pattern = from.pattern;
  let gradient = from.gradient;
  if (d.fill !== undefined) {
    fill = d.fill === null ? undefined : argbToHex(d.fill);
    pattern = undefined;
    gradient = undefined;
  }
  const border: NonNullable<CellStyle['border']> = { ...from.border };
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const edge = d.border?.[side];
    if (edge === null) delete border[side];
    else if (edge) border[side] = edge.color ? { style: edge.style, color: argbToHex(edge.color) } : { style: edge.style };
  }
  const align: NonNullable<CellStyle['align']> = { ...from.align };
  if (d.hAlign === null) delete align.h;
  else if (d.hAlign) align.h = d.hAlign;
  if (d.vAlign === null) delete align.v;
  else if (d.vAlign) align.v = d.vAlign === 'center' ? 'middle' : d.vAlign;
  if (d.wrap === true) align.wrap = true;
  else if (d.wrap === false) delete align.wrap;
  let numFmt = from.numFmt;
  if (d.numFmt !== undefined) numFmt = d.numFmt === 'General' ? undefined : d.numFmt;
  const out: CellStyle = {};
  if (Object.keys(font).length) out.font = font;
  if (fill !== undefined) out.fill = fill;
  if (pattern) out.pattern = pattern;
  if (gradient) out.gradient = gradient;
  // Border sides in the converter's order, so an unchanged look keeps its style-table entry.
  const sides = (['top', 'right', 'bottom', 'left', 'diagonal'] as const).filter((k) => border[k] !== undefined);
  if (sides.length) out.border = Object.fromEntries(sides.map((k) => [k, border[k]])) as CellStyle['border'];
  if (Object.keys(align).length) out.align = align;
  if (numFmt !== undefined) out.numFmt = numFmt;
  return out;
}

/** The cells of the conditional formats and data validations Excel keeps in the sheet's extLst (the model does not hold them all). */
function extRuleRanges(m: WorkbookModel, sheetId: SheetId): { cf: Range[]; dv: Range[] } {
  const out = { cf: [] as Range[], dv: [] as Range[] };
  for (const { local, xml } of m.structureFacts?.foreignRefs?.get(sheetId) ?? []) {
    if (local !== 'extLst') continue;
    for (const [, kind, sqref] of xml.matchAll(/<(?:[\w.-]+:)?(conditionalFormatting|dataValidation)\b[^>]*>[\s\S]*?<(?:[\w.-]+:)?sqref\b[^>]*>([^<]*)</g)) {
      out[kind === 'dataValidation' ? 'dv' : 'cf'].push(...parseSqref(sqref.trim()));
    }
  }
  return out;
}

/** The runs of such a text have their own fonts, which win over the format of the cell. */
const RICH_TEXT_FORMAT_TEXT = 'This cell has text with mixed formatting. Change its font in Excel.';

function planStyle(m: WorkbookModel, i: Extract<EditIntent, { kind: 'style' }>): PlanResult {
  const sheetId = i.sheetId;
  const delta = checkStyleDelta(i.delta);
  if (typeof delta === 'string') return { invalid: delta };
  if (!Array.isArray(i.ranges) || !i.ranges.length || i.ranges.length > MAX_CLEAR_RANGES || !i.ranges.every(isRange)) return { invalid: EDIT_BAD_REQUEST_TEXT };
  if (delta === null) return { noop: true };
  const ranges = i.ranges.map((g) => ({ r0: g.r0, c0: g.c0, r1: g.r1, c1: g.c1 }));
  if (m.sheetProtected(sheetId)) return { blocked: [{ code: 'protected', message: 'The sheet is protected in Excel.', where: [sheetWhere(m, sheetId, ranges[0])] }] };
  const lazy = lazyRowsBlock(m, sheetId, ranges);
  if (lazy) return { blocked: lazy };
  const whole = ranges.some((g) => wholeColumns(g) || wholeRows(g));
  if (whole && m.filterHidesSomeRow(sheetId)) {
    return { blocked: [{ code: 'unsupported', message: 'A filter hides rows of this sheet. Clear the filter before formatting whole rows or columns.', where: [sheetWhere(m, sheetId, ranges[0])] }] };
  }
  if (whole && i.outline) return { blocked: [{ code: 'unsupported', message: 'Select cells, not whole rows or columns, to draw a border around them.', where: [sheetWhere(m, sheetId, ranges[0])] }] };
  const patch: CellPatch = { style: [delta] };
  /** `outline`: the sides of a cell that get the line (one shared patch for each combination); `top` / `bottom`: its row is an edge of range g. */
  const edgePatches = new Map<string, CellPatch>();
  const edgePatch = (g: Range, r: number, c: number, top: boolean, bottom: boolean): CellPatch | undefined => {
    const on = { top, bottom, left: c === g.c0, right: c === g.c1 };
    const before = cells.get(r * MAX_COLS + c)?.[2].style?.[0].border; // of a range that overlaps this one
    const sides = (['top', 'bottom', 'left', 'right'] as const).filter((side) => (on[side] || before?.[side] !== undefined) && delta.border?.[side] !== undefined);
    if (!sides.length) return undefined;
    const key = sides.join();
    let p = edgePatches.get(key);
    if (!p) edgePatches.set(key, (p = { style: [{ border: Object.fromEntries(sides.map((side) => [side, delta.border?.[side]])) }] }));
    return p;
  };
  const cells = new Map<number, [number, number, CellPatch]>();
  const rows = new Set<number>();
  const cols = new Set<number>();
  let tooMany = false;
  const set = (r: number, c: number, p: CellPatch): void => {
    const key = r * MAX_COLS + c;
    if (cells.has(key) && !i.outline) return;
    cells.set(key, [r, c, p]);
    if (cells.size > MAX_EDIT_CELLS) tooMany = true;
  };
  const add = (r: number, c: number): void => set(r, c, patch);
  const merges = m.mergesOf(sheetId);
  for (const g0 of ranges) {
    if (tooMany) break;
    const byCol = wholeColumns(g0);
    const byRow = wholeRows(g0);
    if (byCol || byRow) {
      // Excel: the row / column format, every existing cell, and (one axis only) the cells where a formatted line of the other axis crosses.
      m.forEachExistingCell(sheetId, g0, add);
      if (byCol) for (let c = g0.c0; c <= g0.c1; c++) cols.add(c);
      if (byCol && byRow) {
        for (const r of m.styledLines(sheetId, 'row')) rows.add(r);
      } else if (byCol) {
        for (const r of m.styledLines(sheetId, 'row')) for (let c = g0.c0; c <= g0.c1 && !tooMany; c++) add(r, c);
      } else {
        for (let r = g0.r0; r <= g0.r1; r++) rows.add(r);
        for (const c of m.styledLines(sheetId, 'col')) for (let r = g0.r0; r <= g0.r1 && !tooMany; r++) add(r, c);
      }
      continue;
    }
    const g = expandToMerges(merges, g0);
    if ((g.r1 - g.r0 + 1) * (g.c1 - g.c0 + 1) > MAX_EDIT_CELLS) return { invalid: EDIT_TOO_LARGE_TEXT };
    for (let r = g.r0; r <= g.r1 && !tooMany; r++) {
      if (m.filterHidesRow(sheetId, r)) continue; // Excel formats the visible cells of a filtered range
      // Excel (BorderAround): the hidden rows split the range into visible blocks, each with its own border.
      const top = i.outline && (r === g.r0 || m.filterHidesRow(sheetId, r - 1));
      const bottom = i.outline && (r === g.r1 || m.filterHidesRow(sheetId, r + 1));
      for (let c = g.c0; c <= g.c1; c++) {
        const p = i.outline ? edgePatch(g, r, c, !!top, !!bottom) : patch;
        if (p) set(r, c, p);
      }
    }
  }
  if (tooMany) return { invalid: EDIT_TOO_LARGE_TEXT };
  if (['bold', 'italic', 'strike', 'underline', 'fontColor'].some((key) => key in delta)) {
    const rich = new BlockCollector();
    for (const [r, c] of cells.values()) if (m.isRichTextAt(sheetId, r, c)) rich.add('unsupported', RICH_TEXT_FORMAT_TEXT, sheetWhere(m, sheetId, { r0: r, r1: r, c0: c, c1: c }));
    if (rich.any) return { blocked: rich.result() };
  }
  const sheet = sheetNumber(sheetId);
  const ops: PackageOp[] = [];
  if (cells.size) ops.push({ kind: 'cells', sheet, cells: sortedCells(cells.values()) });
  if (rows.size) ops.push({ kind: 'rowProps', sheet, rows: [...rows].sort((a, b) => a - b), style: [delta] });
  if (cols.size) ops.push({ kind: 'colProps', sheet, cols: [...cols].sort((a, b) => a - b), style: [delta] });
  if (!ops.length) return { noop: true };
  return { id: 0, kind: 'style', sheetId, range: boxOf(ranges.flatMap((g): [number, number, null][] => [[g.r0, g.c0, null], [g.r1, g.c1, null]])), label: 'Format cells', structural: false, after: { ops } };
}

/** Clear Formats / Clear All (`clear` with what 'formats' | 'all'). */
function planClearFormats(m: WorkbookModel, i: Extract<EditIntent, { kind: 'clear' }>): PlanResult {
  const sheetId = i.sheetId;
  const all = i.what === 'all';
  if (!Array.isArray(i.ranges) || !i.ranges.length || i.ranges.length > MAX_CLEAR_RANGES || !i.ranges.every(isRange)) return { invalid: EDIT_BAD_REQUEST_TEXT };
  const ranges = i.ranges.map((g) => ({ r0: g.r0, c0: g.c0, r1: g.r1, c1: g.c1 }));
  const sheetName = m.sheetNames()[m.sheetIndexOf(sheetId)];
  const protectedSheet = m.sheetProtected(sheetId);
  if (protectedSheet) return { blocked: [{ code: 'protected', message: 'The sheet is protected in Excel.', where: [sheetWhere(m, sheetId, ranges[0])] }] };
  const lazy = lazyRowsBlock(m, sheetId, ranges);
  if (lazy) return { blocked: lazy };
  const blocks = new BlockCollector();
  const where = (g: Range): string => `${quoteSheetForRef(sheetName)}!${rangeText(g)}`;
  const merges = m.mergesOf(sheetId);
  const unmerge: Range[] = [];
  const ext = extRuleRanges(m, sheetId);
  const cfRanges = [...m.conditionalRanges(sheetId), ...ext.cf];
  const loadedDv = all ? m.validationRanges(sheetId) : [];
  const dvRanges = loadedDv && all ? [...loadedDv, ...ext.dv] : loadedDv;
  const filter = m.sheetMeta(sheetId)?.autoFilter;
  if (filter) {
    // Excel removes the filter (and shows its rows) when its whole header row is cleared, also with several ranges.
    let c = filter.c0;
    for (let g: Range | undefined; c <= filter.c1 && (g = ranges.find((x) => x.r0 <= filter.r0 && x.r1 >= filter.r0 && x.c0 <= c && x.c1 >= c)); ) c = g.c1 + 1;
    if (c > filter.c1) blocks.add('unsupported', 'The range covers the header row of the filter, and Excel would remove the filter. Clear it in Excel.', where({ r0: filter.r0, r1: filter.r0, c0: filter.c0, c1: filter.c1 }));
  }
  for (const g of ranges) {
    // Row / column formats would have to go too: the patch operations cannot take a row / column format away.
    for (const [axis, lo, hi] of [['row', g.r0, g.r1], ['col', g.c0, g.c1]] as const) {
      if (axis === 'row' ? !wholeRows(g) : !wholeColumns(g)) continue;
      const styled = m.styledLines(sheetId, axis).find((n) => n >= lo && n <= hi);
      if (styled !== undefined) blocks.add('unsupported', 'FileStudio cannot clear the format of whole rows or columns. Do it in Excel.', where(axis === 'row' ? { r0: styled, r1: styled, c0: 0, c1: 0 } : { r0: 0, r1: 0, c0: styled, c1: styled }));
    }
    for (const mg of merges) {
      if (!overlaps(mg, g)) continue;
      if (inside(mg, g)) {
        if (!unmerge.some((u) => sameRange(u, mg))) unmerge.push(mg);
      } else {
        blocks.add('merge', `${rangeText(mg)} is a merged cell. Select all of it, or unmerge it first.`, where(mg));
      }
    }
    for (const p of (all && m.structureFacts?.pivotRanges?.get(sheetId)) || []) if (overlaps(p, g)) blocks.add('unsupported', `The range overlaps a pivot table (${rangeText(p)}). Clear it in Excel.`, where(p));
    for (const cf of cfRanges) if (overlaps(cf, g)) blocks.add('rule', 'The range has conditional formatting. Clear its formats in Excel.', where(cf));
    if (dvRanges === undefined) blocks.add('unsupported', 'The range has data validation. Use Clear All in Excel.', where(g));
    else for (const dv of dvRanges) if (overlaps(dv, g)) blocks.add('unsupported', 'The range has data validation. Use Clear All in Excel.', where(dv));
  }
  const planned = new Map<number, [number, number, CellPatch]>();
  const separated = new Map<number, [number, number, CellPatch]>();
  const separatedMasters = new Set<number>();
  let tooMany = false;
  const visit = (r: number, c: number): void => {
    if (tooMany || m.filterHidesRow(sheetId, r)) return; // Excel: rows hidden by a filter keep their data and format
    const st = m.cellState(sheetId, r, c);
    if (!st || planned.has(st.key)) return;
    const content = st.value !== undefined || st.formula !== undefined;
    if (all) {
      if (m.hasNote(sheetId, r, c)) blocks.add('unsupported', 'The range has notes. Use Clear All in Excel.', `${quoteSheetForRef(sheetName)}!${indexToCol(c)}${r + 1}`);
      if (st.hasHyperlink) blocks.add('unsupported', 'The range has links. Use Clear All in Excel.', `${quoteSheetForRef(sheetName)}!${indexToCol(c)}${r + 1}`);
      if (content && blockCell(m, sheetId, sheetName, false, r, c, st, blocks)) return;
      if (content && st.sharedMaster && !separatedMasters.has(st.key)) {
        separatedMasters.add(st.key);
        separateSharedFormula(m, sheetId, st, r, c, blocks, separated);
      }
    } else if (m.isRichTextAt(sheetId, r, c)) blocks.add('unsupported', RICH_TEXT_FORMAT_TEXT, `${quoteSheetForRef(sheetName)}!${indexToCol(c)}${r + 1}`);
    planned.set(st.key, [r, c, all && content ? { value: null, styleFrom: 'default' } : { styleFrom: 'default' }]);
    if (planned.size > MAX_EDIT_CELLS) {
      tooMany = true;
      blocks.add('limit', EDIT_TOO_LARGE_TEXT, `${quoteSheetForRef(sheetName)}!${indexToCol(c)}${r + 1}`);
    }
  };
  for (const g of ranges) {
    m.forEachExistingCell(sheetId, g, visit);
    // Excel: an empty cell that shows its row / column format gets the default format too (Excel writes the cell).
    if (blocks.any) continue; // blocked anyway: no need to walk long rows / columns
    for (const r of m.styledLines(sheetId, 'row')) if (r >= g.r0 && r <= g.r1) for (let c = g.c0; c <= g.c1 && !tooMany; c++) visit(r, c);
    for (const c of m.styledLines(sheetId, 'col')) if (c >= g.c0 && c <= g.c1) for (let r = g.r0; r <= g.r1 && !tooMany; r++) visit(r, c);
  }
  if (blocks.any) return { blocked: blocks.result() };
  if (!planned.size && !unmerge.length) return { noop: true };
  for (const key of planned.keys()) separated.delete(key);
  const sheet = sheetNumber(sheetId);
  const ops: PackageOp[] = unmerge.map((range) => ({ kind: 'unmerge', sheet, range }));
  if (separated.size) ops.push({ kind: 'cells', sheet, cells: sortedCells(separated.values()) });
  if (planned.size) ops.push({ kind: 'cells', sheet, cells: sortedCells(planned.values()) });
  const box = boxOf(ranges.flatMap((g): [number, number, null][] => [[g.r0, g.c0, null], [g.r1, g.c1, null]]));
  return { id: 0, kind: 'clear', sheetId, range: box, label: all ? 'Clear' : 'Clear formats', structural: unmerge.length > 0, after: { ops } };
}

// ----- merge -----

type MergeIntent = Extract<EditIntent, { kind: 'merge' | 'unmerge' }>;

const MERGE_EMPTY_ANCHOR_TEXT = 'The upper-left cell is empty, so Excel would move another value there. Put the value in the upper-left cell first.';

/** Line styles as Excel ranks them when two cells that touch draw the same line: the first one wins (COM probe, all pairs). */
const EDGE_RANK: readonly BorderLineStyle[] = [
  'double', 'thick', 'medium', 'mediumDashed', 'mediumDashDot', 'slantDashDot', 'mediumDashDotDot', 'thin', 'dashed', 'dotted', 'dashDot', 'dashDotDot', 'hair',
];

const MERGE_WHOLE_LINES_TEXT = 'FileStudio cannot merge whole rows or columns. Select only the cells to merge, or merge in Excel.';

type EdgeSource = [r: number, c: number, from: BorderLine];
type EdgeLine = NonNullable<ReturnType<WorkbookModel['borderLineOf']>>;

/** Does the line of the cell itself show, and not the line of the cell next to it? Same style: the darker colour (weights and ties as in Excel). */
function ownLineWins(own: EdgeLine, next: EdgeLine): boolean {
  const rank = EDGE_RANK.indexOf(own.edge.style) - EDGE_RANK.indexOf(next.edge.style);
  if (rank !== 0) return rank < 0;
  const rgb = (l: EdgeLine): number[] => [1, 3, 5].map((k) => parseInt((l.edge.color ?? '#000000').slice(k, k + 2), 16));
  const a = rgb(own);
  const b = rgb(next);
  const light = (x: number[]): number => 2 * x[0] + 5 * x[1] + x[2];
  if (light(a) !== light(b)) return light(a) < light(b);
  if (a[2] !== b[2]) return a[2] > b[2];
  return a[0] > b[0];
}

/**
 * The border a merge leaves (COM probe): no line inside the area; an outer edge stays when the same line (style and colour)
 * runs along the whole edge, drawn by the cells of the area or by the cells next to them; a diagonal stays when every cell has it.
 * undefined = no line on any outer edge, and no diagonal or the same one everywhere: Excel then leaves the border of the upper-left cell on every cell.
 */
function mergeEdges(m: WorkbookModel, sheetId: SheetId, g: Range): { [line in BorderLine]?: EdgeSource } | undefined {
  const same = (a: EdgeLine, b: EdgeLine): boolean =>
    a.edge.style === b.edge.style && (a.raw !== undefined && b.raw !== undefined ? a.raw === b.raw : a.edge.color === b.edge.color);
  const out: { [line in BorderLine]?: EdgeSource } = {};
  let outer = false; // some outer edge has a line, or only some cells have a diagonal
  const uniform = (line: BorderLine, n: number, sources: (k: number) => EdgeSource[]): void => {
    let first: { line: EdgeLine; src: EdgeSource } | undefined;
    let all = true;
    for (let k = 0; k < n && (all || !outer); k++) {
      let shown: { line: EdgeLine; src: EdgeSource } | undefined;
      for (const src of sources(k)) {
        const l = m.borderLineOf(sheetId, ...src);
        if (l && (!shown || !ownLineWins(shown.line, l))) shown = { line: l, src };
      }
      if (shown) outer = true;
      if (k === 0) first = shown;
      else if (!shown || !first || !same(first.line, shown.line)) all = false;
    }
    if (first && all) out[line] = first.src;
  };
  const rows = g.r1 - g.r0 + 1;
  const cols = g.c1 - g.c0 + 1;
  // Excel does not look at the left edge of the last rows when the sheet has nothing in them.
  let left = rows;
  while (left > 1 && m.rowIsBlank(sheetId, g.r0 + left - 1)) left--;
  uniform('left', left, (k) => [[g.r0 + k, g.c0, 'left'], ...(g.c0 > 0 ? [[g.r0 + k, g.c0 - 1, 'right'] as EdgeSource] : [])]);
  uniform('right', rows, (k) => [[g.r0 + k, g.c1, 'right'], ...(g.c1 < MAX_COLS - 1 ? [[g.r0 + k, g.c1 + 1, 'left'] as EdgeSource] : [])]);
  uniform('top', cols, (k) => [[g.r0, g.c0 + k, 'top'], ...(g.r0 > 0 ? [[g.r0 - 1, g.c0 + k, 'bottom'] as EdgeSource] : [])]);
  uniform('bottom', cols, (k) => [[g.r1, g.c0 + k, 'bottom'], ...(g.r1 < MAX_ROWS - 1 ? [[g.r1 + 1, g.c0 + k, 'top'] as EdgeSource] : [])]);
  const diagonal = m.borderLineOf(sheetId, g.r0, g.c0, 'diagonal');
  if (!diagonal && !outer) {
    for (let r = g.r0; r <= g.r1 && !outer; r++) for (let c = g.c0; c <= g.c1 && !outer; c++) outer = !!m.borderLineOf(sheetId, r, c, 'diagonal');
  }
  if (diagonal) {
    const flags = (l: EdgeLine): string => JSON.stringify([(l.edge as { up?: boolean }).up ?? false, (l.edge as { down?: boolean }).down ?? false]);
    let all = true;
    for (let r = g.r0; r <= g.r1 && all; r++) {
      for (let c = g.c0; c <= g.c1 && all; c++) {
        const l = m.borderLineOf(sheetId, r, c, 'diagonal');
        all = !!l && same(diagonal, l) && flags(diagonal) === flags(l);
      }
    }
    if (all) out.diagonal = [g.r0, g.c0, 'diagonal'];
    else outer = true;
  }
  return outer ? out : undefined;
}

function planMerge(m: WorkbookModel, i: MergeIntent): PlanResult {
  const sheetId = i.sheetId;
  if (!isRange(i.range)) return { invalid: EDIT_BAD_REQUEST_TEXT };
  const g: Range = { r0: i.range.r0, c0: i.range.c0, r1: i.range.r1, c1: i.range.c1 };
  if ((g.r0 === g.r1 && g.c0 === g.c1) || m.mergesOf(sheetId).some((mg) => sameRange(mg, g))) return { noop: true };
  if (wholeRows(g) || wholeColumns(g)) return { blocked: [{ code: 'unsupported', message: MERGE_WHOLE_LINES_TEXT, where: [sheetWhere(m, sheetId, g)] }] };
  if ((g.r1 - g.r0 + 1) * (g.c1 - g.c0 + 1) > MAX_EDIT_CELLS) return { invalid: EDIT_TOO_LARGE_TEXT };
  const sheetName = m.sheetNames()[m.sheetIndexOf(sheetId)];
  const where = (x: Range): string => `${quoteSheetForRef(sheetName)}!${rangeText(x)}`;
  if (m.sheetProtected(sheetId)) return { blocked: [{ code: 'protected', message: 'The sheet is protected in Excel.', where: [where(g)] }] };
  const lazy = lazyRowsBlock(m, sheetId, [g]);
  if (lazy) return { blocked: lazy };
  const blocks = new BlockCollector();
  const inner: Range[] = [];
  for (const mg of m.mergesOf(sheetId)) {
    if (!overlaps(mg, g)) continue;
    if (inside(mg, g)) inner.push(mg);
    else blocks.add('merge', `Cannot merge: the range overlaps merged cells (${rangeText(mg)}).`, where(mg));
  }
  for (const a of m.arrayRangesOf(sheetId)) if (overlaps(a, g)) blocks.add('array', `Cannot merge: the range overlaps an array formula (${rangeText(a)}).`, where(a));
  for (const t of m.tablesOf(sheetId)) if (overlaps(t.range, g)) blocks.add('table', `Cannot merge: the range overlaps table “${t.name}” (${rangeText(t.range)}).`, where(t.range));
  for (const p of m.structureFacts?.pivotRanges?.get(sheetId) ?? []) if (overlaps(p, g)) blocks.add('unsupported', `Cannot merge: the range overlaps a pivot table (${rangeText(p)}).`, where(p));
  // Excel keeps a rule only on the upper-left cell of the merged area (it cuts the other cells out of the rule's range).
  const ext = extRuleRanges(m, sheetId);
  const covers = (x: Range): boolean => overlaps(x, g) && (Math.min(x.r1, g.r1) > g.r0 || Math.min(x.c1, g.c1) > g.c0);
  for (const cf of [...m.conditionalRanges(sheetId), ...ext.cf]) if (covers(cf)) blocks.add('rule', 'Cells in the range have conditional formatting, and Excel would remove it from the merged cells. Merge in Excel.', where(cf));
  const dvRanges = m.validationRanges(sheetId);
  for (const dv of dvRanges ? [...dvRanges, ...ext.dv] : [g]) if (covers(dv)) blocks.add('rule', 'Cells in the range have data validation, and Excel would remove it from the merged cells. Merge in Excel.', where(dv));
  const anchor = m.cellState(sheetId, g.r0, g.c0);
  if (!anchor) return { invalid: EDIT_UNKNOWN_SHEET_TEXT };
  const anchorFilled = anchor.value !== undefined || anchor.formula !== undefined;
  const cells: [number, number, CellPatch][] = [];
  const existing = new Set<number>();
  let clears = false;
  m.forEachExistingCell(sheetId, g, (r, c) => {
    existing.add(r * MAX_COLS + c);
    if (r === g.r0 && c === g.c0) return;
    const st = m.cellState(sheetId, r, c);
    // Excel deletes the notes and links of the other cells; the patch operations cannot remove them yet.
    if (m.hasNote(sheetId, r, c) || st?.hasHyperlink) blocks.add('unsupported', 'Cells in the range have notes or links, and Excel would delete them. Merge in Excel.', `${quoteSheetForRef(sheetName)}!${indexToCol(c)}${r + 1}`);
    if (!st || (st.value === undefined && st.formula === undefined)) return;
    clears = true;
    blockCell(m, sheetId, sheetName, false, r, c, st, blocks);
    if (st.sharedMaster) blocks.add('unsupported', 'A shared formula starts in this range. Merge it in Excel.', `${quoteSheetForRef(sheetName)}!${indexToCol(c)}${r + 1}`);
  });
  if (clears && !anchorFilled) blocks.add('merge', MERGE_EMPTY_ANCHOR_TEXT, where({ r0: g.r0, c0: g.c0, r1: g.r0, c1: g.c0 }));
  if (blocks.any) return { blocked: blocks.result() };
  const lines = mergeEdges(m, sheetId, g);
  // The patches say nothing about the border when it is the one of the upper-left cell.
  const bordered = !!lines && (Object.keys(lines).length > 0 || (['left', 'right', 'top', 'bottom', 'diagonal'] as const).some((line) => m.borderLineOf(sheetId, g.r0, g.c0, line)));
  const edgesByPlace = new Map<string, CellEdges>(); // one object per kind of place (corner, side, inside)
  const edgesAt = (r: number, c: number): { edges?: CellEdges } => {
    if (!lines || !bordered) return {};
    const kept = (['left', 'right', 'top', 'bottom', 'diagonal'] as const).filter(
      (line) => lines[line] && (line === 'diagonal' || (line === 'left' ? c === g.c0 : line === 'right' ? c === g.c1 : line === 'top' ? r === g.r0 : r === g.r1)),
    );
    const key = kept.join();
    let edges = edgesByPlace.get(key);
    if (!edges) edgesByPlace.set(key, (edges = Object.fromEntries(kept.map((line) => [line, lines[line]])) as CellEdges));
    return { edges };
  };
  for (let r = g.r0; r <= g.r1; r++) {
    for (let c = g.c0; c <= g.c1; c++) {
      if (r === g.r0 && c === g.c0) {
        if (bordered) cells.push([r, c, edgesAt(r, c)]);
        continue;
      }
      const st = existing.has(r * MAX_COLS + c) ? m.cellState(sheetId, r, c) : undefined;
      const content = !!st && (st.value !== undefined || st.formula !== undefined);
      cells.push([r, c, { ...(content ? { value: null } : {}), styleFrom: [g.r0, g.c0], ...edgesAt(r, c) }]);
    }
  }
  const sheet = sheetNumber(sheetId);
  const ops: PackageOp[] = inner.map((range) => ({ kind: 'unmerge', sheet, range }));
  ops.push({ kind: 'cells', sheet, cells }, { kind: 'merge', sheet, range: g });
  const edit: Edit = { id: 0, kind: 'merge', sheetId, range: g, label: `Merge ${rangeText(g)}`, structural: true, after: { ops } };
  if (clears) edit.confirm = 'mergeClears';
  return edit;
}

function planUnmerge(m: WorkbookModel, i: MergeIntent): PlanResult {
  const sheetId = i.sheetId;
  if (!isRange(i.range)) return { invalid: EDIT_BAD_REQUEST_TEXT };
  const g = i.range;
  const hit = m.mergesOf(sheetId).filter((mg) => overlaps(mg, g));
  if (!hit.length) return { noop: true };
  if (m.sheetProtected(sheetId)) return { blocked: [{ code: 'protected', message: 'The sheet is protected in Excel.', where: [sheetWhere(m, sheetId, hit[0])] }] };
  const lazy = lazyRowsBlock(m, sheetId, hit);
  if (lazy) return { blocked: lazy };
  const sheet = sheetNumber(sheetId);
  const box = boxOf(hit.flatMap((x): [number, number, null][] => [[x.r0, x.c0, null], [x.r1, x.c1, null]]));
  return { id: 0, kind: 'unmerge', sheetId, range: box, label: `Unmerge ${rangeText(hit.length === 1 ? hit[0] : box)}`, structural: true, after: { ops: hit.map((range) => ({ kind: 'unmerge', sheet, range })) } };
}

// ----- resize -----

/** Excel's largest row height (409 points) and column width (255 characters), in px. */
const MAX_ROW_PX = 546;
const MAX_COL_PX = 1785;

function planResize(m: WorkbookModel, i: Extract<EditIntent, { kind: 'resize' }>): PlanResult {
  const sheetId = i.sheetId;
  const row = i.axis === 'row';
  if (i.axis !== 'row' && i.axis !== 'col') return { invalid: EDIT_BAD_REQUEST_TEXT };
  const max = row ? MAX_ROWS : MAX_COLS;
  if (!Array.isArray(i.index) || !i.index.length || i.index.length > max || !i.index.every((n) => Number.isInteger(n) && n >= 0 && n < max)) return { invalid: EDIT_BAD_REQUEST_TEXT };
  const size = i.size;
  if (size !== null && (!Number.isInteger(size) || size < 0 || size > (row ? MAX_ROW_PX : MAX_COL_PX))) return { invalid: EDIT_BAD_REQUEST_TEXT };
  const index = [...new Set(i.index)].sort((a, b) => a - b);
  const label = row ? 'Row height' : 'Column width';
  const where = (n: number): string => sheetWhere(m, sheetId, row ? { r0: n, r1: n, c0: 0, c1: 0 } : { r0: 0, r1: 0, c0: n, c1: n });
  if (size === 0) return { blocked: [{ code: 'unsupported', message: 'FileStudio cannot hide rows or columns. Hide them in Excel.', where: [where(index[0])] }] };
  if (m.sheetProtected(sheetId)) return { blocked: [{ code: 'protected', message: 'The sheet is protected in Excel.', where: [where(index[0])] }] };
  if (row && m.isLazy(sheetId) && index.length > lazyTuning.maxRequestRows) return { blocked: [{ code: 'limit', message: LAZY_TOO_MANY_ROWS_TEXT, where: [where(index[0])] }] };
  const meta = m.sheetMeta(sheetId);
  if (!meta) return { invalid: EDIT_UNKNOWN_SHEET_TEXT };
  const infos: Record<number, RowInfo | ColInfo> = row ? meta.rows : meta.cols;
  const def = row ? meta.defaultRowHeight : meta.defaultColWidth;
  const blocks = new BlockCollector();
  let changes = false;
  for (const n of index) {
    const info = infos[n] as (RowInfo & ColInfo) | undefined;
    if (info?.hidden) blocks.add('unsupported', `Hidden ${row ? 'rows' : 'columns'} cannot be resized here. Unhide them in Excel first.`, where(n));
    const now = (row ? info?.h : info?.w) ?? def;
    if (size === null ? (row ? info?.h : info?.w) !== undefined || hasOwnSize(m, sheetId, row, n) : now !== size) changes = true;
  }
  if (blocks.any) return { blocked: blocks.result() };
  if (!changes) return { noop: true };
  const sheet = sheetNumber(sheetId);
  // Rows in points (1 px = 0.75 pt at 96 dpi); columns in Excel character units (7 px per unit at Calibri 11, widthToPx), kept to 1/256.
  const op: PackageOp = row
    ? { kind: 'rowProps', sheet, rows: index, height: size === null ? null : (size * 3) / 4 }
    : { kind: 'colProps', sheet, cols: index, width: size === null ? null : Math.round((size / MDW) * 256) / 256 };
  return { id: 0, kind: 'resize', sheetId, range: null, label, structural: false, after: { ops: [op] } };
}

/** The row / column has a size of its own (loaded or set by an edit), even one equal to the default. */
function hasOwnSize(m: WorkbookModel, sheetId: SheetId, row: boolean, n: number): boolean {
  const view = m.viewOf(sheetId);
  if (!view) return false;
  const id = (row ? view.rowMap : view.colMap).get(n);
  const set = (row ? view.rowProps : view.colProps).get(id);
  if (set && set.size !== undefined) return set.size !== null;
  if (row) return id < NEW_ROW_BASE && typeof view.ws._rows[id]?.height === 'number';
  const column = id < NEW_COL_BASE ? view.ws._columns?.[id] : undefined;
  return !!column?.isCustomWidth;
}

// ----- sheet ops -----

/** Excel's sheet name rules (contract §5.5), one message per reason. */
function sheetNameBlockText(name: unknown, others: readonly string[]): string | undefined {
  if (typeof name !== 'string' || !name) return 'A sheet name cannot be empty.';
  if (name.length > SHEET_NAME_MAX) return `A sheet name can have at most ${SHEET_NAME_MAX} characters.`;
  if (/[[\]:*?/\\]/.test(name)) return 'A sheet name cannot contain these characters: [ ] : * ? / \\';
  if (/^'|'$/.test(name)) return 'A sheet name cannot start or end with an apostrophe.';
  if (hasLoneSurrogate(name) || FORMAT_CODE_BAD_RE.test(name)) return 'This sheet name has characters Excel does not allow.';
  const lower = name.toLowerCase();
  if (lower === 'history') return 'Excel keeps the sheet name “History” for its own use.';
  const same = others.find((n) => n.toLowerCase() === lower);
  return same === undefined ? undefined : `A sheet named “${same}” already exists.`;
}

const VERY_HIDDEN_TEXT = 'This sheet is very hidden. Excel shows it only through VBA.';
const STRUCTURE_PROTECTED_TEXT = 'The workbook structure is protected in Excel.';

function planSheetOp(m: WorkbookModel, i: Extract<EditIntent, { kind: 'sheetAdd' | 'sheetMove' | 'sheetHide' | 'tabColor' }>): PlanResult {
  const order = m.sheetOrder();
  const facts = m.workbookFacts();
  const block = (code: BlockReason['code'], message: string, where: string[] = []): PlanResult => ({ blocked: [{ code, message, where }] });
  // Checked first so that nothing else is said about a workbook Excel would not let change (fail closed when unreadable).
  const structureBlock = (): PlanResult | undefined => {
    if (!facts) return block('unsupported', 'FileStudio cannot read the workbook settings of this file, so sheet changes are not available.');
    return facts.lockStructure ? block('protected', STRUCTURE_PROTECTED_TEXT) : undefined;
  };
  switch (i.kind) {
    case 'sheetAdd': {
      if (!Number.isInteger(i.index) || i.index < 0 || i.index > order.length) return { invalid: EDIT_BAD_REQUEST_TEXT };
      const names = m.sheetNames();
      if (i.name !== undefined) {
        const problem = sheetNameBlockText(i.name, names);
        if (problem) return block('name', problem);
      }
      const structure = structureBlock();
      if (structure) return structure;
      if (m.hasOtherSheetTypes()) return block('unsupported', 'This workbook has chart sheets. Add or move sheets in Excel.');
      let name = i.name;
      if (name === undefined) {
        for (let k = names.length + 1; ; k++) {
          if (!sheetNameBlockText(`Sheet${k}`, names)) {
            name = `Sheet${k}`;
            break;
          }
        }
      }
      const n = m.nextSheetNumber();
      return { id: 0, kind: 'sheetAdd', sheetId: `s${n}`, range: null, label: 'Insert sheet', structural: true, after: { ops: [{ kind: 'sheetAdd', sheet: n, name, index: i.index }], newIds: { sheet: n } } };
    }
    case 'sheetMove': {
      if (!Number.isInteger(i.index) || i.index < 0 || i.index >= order.length) return { invalid: EDIT_BAD_REQUEST_TEXT };
      if (order.indexOf(i.sheetId) === i.index) return { noop: true };
      const structure = structureBlock();
      if (structure) return structure;
      if (m.hasOtherSheetTypes()) return block('unsupported', 'This workbook has chart sheets. Add or move sheets in Excel.');
      // (S2b) A 3D reference whose span the move changes blocks.
      const moveBlocks = sheetMoveBlocks(m, i.sheetId, i.index);
      if (moveBlocks) return { blocked: moveBlocks };
      return { id: 0, kind: 'sheetMove', sheetId: i.sheetId, range: null, label: 'Move sheet', structural: true, after: { ops: [{ kind: 'sheetMove', sheet: sheetNumber(i.sheetId), index: i.index }] } };
    }
    case 'sheetHide': {
      if (typeof i.hidden !== 'boolean') return { invalid: EDIT_BAD_REQUEST_TEXT };
      const metas = m.getMeta().sheets;
      const meta = metas[m.sheetIndexOf(i.sheetId)];
      if (meta.state === 'veryHidden') return block('unsupported', VERY_HIDDEN_TEXT, [quoteSheetForRef(meta.name)]);
      if ((meta.state === 'hidden') === i.hidden) return { noop: true };
      const structure = structureBlock();
      if (structure) return structure;
      if (i.hidden && !metas.some((s) => s.state === 'visible' && s.id !== i.sheetId)) return block('unsupported', 'A workbook needs at least one visible sheet.', [quoteSheetForRef(meta.name)]);
      return { id: 0, kind: 'sheetHide', sheetId: i.sheetId, range: null, label: i.hidden ? 'Hide sheet' : 'Unhide sheet', structural: false, after: { ops: [{ kind: 'sheetState', sheet: sheetNumber(i.sheetId), state: i.hidden ? 'hidden' : 'visible' }] } };
    }
    case 'tabColor': {
      if (i.argb !== null && (typeof i.argb !== 'string' || !ARGB_TEXT_RE.test(i.argb))) return { invalid: EDIT_BAD_REQUEST_TEXT };
      const argb = i.argb === null ? null : i.argb.toUpperCase();
      const now = m.getMeta().sheets[m.sheetIndexOf(i.sheetId)].tabColor;
      if ((argb === null && now === undefined) || (argb !== null && now === argbToHex(argb) && m.sheetPropsOf(i.sheetId).tabColor !== undefined)) return { noop: true };
      const structure = structureBlock();
      if (structure) return structure;
      return { id: 0, kind: 'tabColor', sheetId: i.sheetId, range: null, label: 'Tab colour', structural: false, after: { ops: [{ kind: 'tabColor', sheet: sheetNumber(i.sheetId), argb }] } };
    }
  }
}

// ----- structure blocks -----
// (v0.2.2, P4 S2b) The §5.5 structure rows (contract), SPEC-0.2.2 §1.3 (big sheets) and D-074 a (threaded comments,
// one-cell pictures). Every structural edit runs the same gate first: what the package holds that the edit model
// cannot move (StructureFacts, set by the host; undefined = not checked = refused), lossy-v2 content, big sheets,
// protection. Then the edit's own pass asks the S1 shifter for every reference site and refuses (never guesses)
// whatever Excel would turn into #REF!, split, cut or move differently.

/** How messages name the action. */
const STRUCTURE_WHAT: Readonly<Record<string, string>> = {
  insertRows: 'Inserting rows',
  deleteRows: 'Deleting rows',
  insertCols: 'Inserting columns',
  deleteCols: 'Deleting columns',
  sort: 'Sorting',
  sheetRename: 'Renaming sheets',
  sheetDelete: 'Deleting sheets',
  sheetDuplicate: 'Duplicating sheets',
  replaceAll: 'Replace All',
};

/** Lossy-v2 labels (detectLossyFeatures) of content that holds no cell positions: Excel does not change it either. */
const LOSSY_WITHOUT_POSITIONS: readonly string[] = ['Macros (VBA project)'];

const listText = (items: readonly string[]): string => (items.length < 2 ? items.join('') : `${items.slice(0, -1).join(', ')} and ${items[items.length - 1]}`);

interface GateOptions {
  /** The edit changes this sheet's cells: refused on a big (lazy) sheet. */
  lazySelf?: boolean;
  /** Formulas of every sheet must be checked: refused while a big sheet has formulas that are not in memory. */
  lazyOthers?: boolean;
  /** Refused on a protected sheet. */
  protect?: boolean;
  /** Refused on a sheet with content that holds positions FileStudio cannot move (StructureFacts.positionContent). */
  position?: boolean;
  /** Refused on a sheet with threaded comments (D-074 a). */
  threaded?: boolean;
  /** Refused with workbook structure protection (sheet operations). */
  structure?: boolean;
}

/** The common refusals of a structural edit of `sheets` (first one found, or undefined). */
function structureGate(m: WorkbookModel, kind: string, sheets: readonly SheetId[], o: GateOptions): BlockReason[] | undefined {
  const what = STRUCTURE_WHAT[kind] ?? 'This change';
  const one = (code: BlockReason['code'], message: string, where: string[] = []): BlockReason[] => [{ code, message, where }];
  const nameOf = (id: SheetId): string => quoteSheetForRef(m.sheetNames()[m.sheetIndexOf(id)] ?? '');
  const facts = m.structureFacts;
  if (!facts) return one('unsupported', `FileStudio has not checked this workbook for content that holds cell positions, so ${what.toLowerCase()} is not available.`);
  const lossy = facts.lossy.filter((l) => !LOSSY_WITHOUT_POSITIONS.includes(l));
  if (lossy.length) return one('lossy', `This workbook has ${listText(lossy.map((l) => l.toLowerCase()))} that may use these cells. ${what} is blocked so they are not broken.`);
  if (o.structure) {
    const wb = m.workbookFacts();
    if (!wb) return one('unsupported', `FileStudio cannot read the workbook settings of this file, so ${what.toLowerCase()} is not available.`);
    if (wb.lockStructure) return one('protected', STRUCTURE_PROTECTED_TEXT);
  }
  if (m.definedNamesNow() === undefined) return one('unsupported', `FileStudio cannot read the defined names of this file, so ${what.toLowerCase()} is not available.`);
  for (const id of sheets) {
    if (o.lazySelf && m.isLazy(id)) return one('limit', `${what} is not available for very large sheets yet.`, [nameOf(id)]);
  }
  if (o.lazyOthers && m.lazyFormulas()) return one('limit', `A very large sheet of this workbook has formulas FileStudio has not read. ${what} is not available.`);
  // The save cannot carry a very large sheet through a structural change of any sheet yet (buildXlsxHere).
  const large = m.sheetOrder().filter((id) => m.isLazy(id) || facts.largeSheets?.includes(id));
  if (large.length) return one('limit', `This workbook has a very large sheet. ${what} is not available in such a workbook yet.`, large.map(nameOf).slice(0, 12));
  for (const id of sheets) {
    if (o.protect && m.sheetProtected(id)) return one('protected', 'The sheet is protected in Excel.', [nameOf(id)]);
    const content = o.position ? facts.positionContent.get(id) : undefined;
    if (content?.length) return one('unsupported', `This sheet has ${listText([...content])} that FileStudio cannot move. ${what} is blocked.`, [nameOf(id)]);
    if (o.threaded && m.hasThreadedNotes(id)) return one('unsupported', `This sheet has threaded comments. ${what} is not available for them yet.`, [nameOf(id)]);
  }
  if (facts.workbookContent) return one('unsupported', `This workbook has ${facts.workbookContent}. ${what} is not available for it yet.`);
  return undefined;
}

/**
 * Content of a sheet that FileStudio does not rewrite (an extension such as a drop-down list that reads another sheet,
 * a data consolidation) and that refers to what `op` changes: the same check as the save (foreignRefProblem).
 */
function foreignRefBlock(m: WorkbookModel, kind: string, op: RefOp, sheets: readonly SheetId[]): BlockReason[] | undefined {
  const names = m.sheetNames();
  const hits = sheets.filter((id) => {
    const name = names[m.sheetIndexOf(id)];
    return (m.structureFacts?.foreignRefs?.get(id) ?? []).some((x) => foreignRefProblem(x.local, x.xml, op, name, name) !== undefined);
  });
  if (!hits.length) return undefined;
  const where = hits.map((id) => quoteSheetForRef(names[m.sheetIndexOf(id)]));
  return [{ code: 'unsupported', message: `A drop-down list, format rule or other extension refers to this sheet, and FileStudio cannot change it yet. ${STRUCTURE_WHAT[kind] ?? 'This change'} is blocked.`, where: where.slice(0, 12) }];
}

/**
 * Blocks whose `where` lists are sorted (tab order, then row, then column) before the first 12 are kept: the passes
 * visit loaded formulas before typed ones, and moved cells are no longer in row order.
 */
class SortedBlocks {
  private readonly hits: { code: BlockReason['code']; message: string; order: number[]; where: string }[] = [];

  add(code: BlockReason['code'], message: string, order: number[], where: string): void {
    this.hits.push({ code, message, order, where });
  }

  get any(): boolean {
    return this.hits.length > 0;
  }

  result(): BlockReason[] {
    const byKey = new Map<string, typeof this.hits>();
    for (const h of this.hits) {
      const key = `${h.code}\n${h.message}`;
      const list = byKey.get(key);
      if (list) list.push(h);
      else byKey.set(key, [h]);
    }
    const cmp = (a: number[], b: number[]): number => {
      for (let k = 0; k < Math.max(a.length, b.length); k++) if ((a[k] ?? -1) !== (b[k] ?? -1)) return (a[k] ?? -1) - (b[k] ?? -1);
      return 0;
    };
    const out = new BlockCollector();
    for (const list of byKey.values()) {
      const seen = new Set<string>();
      for (const h of list.sort((a, b) => cmp(a.order, b.order))) {
        if (seen.has(h.where)) continue;
        seen.add(h.where);
        out.add(h.code, h.message, h.where);
      }
    }
    return out.result();
  }
}

/** "Row 3" / "Rows 2-3" / "Column A" / "Columns A-B" (a band of an axis op); `lower`: "row 3". */
function bandText(axis: 'row' | 'col', at: number, count: number, lower = false): string {
  const name = (n: number): string => (axis === 'row' ? String(n + 1) : indexToCol(n));
  const word = axis === 'row' ? (count > 1 ? 'Rows' : 'Row') : count > 1 ? 'Columns' : 'Column';
  return `${lower ? word.toLowerCase() : word} ${name(at)}${count > 1 ? `-${name(at + count - 1)}` : ''}`;
}

const PUSH_OFF_TEXT = 'This would push cells off the end of the sheet.';
const PUSH_OFF_REFS_TEXT = 'This would push references of these formulas off the end of the sheet.';
const UNREADABLE_TEXT = 'FileStudio cannot read a formula that may use these cells. Change it in Excel first.';
const TOO_LONG_TEXT = `A formula would be longer than ${FX_MAX_FORMULA_CHARS.toLocaleString('en-US')} characters.`;

/** The display changes of a structural edit (positions at edit time), applied by applyStructureChange. */
interface StructureChange {
  /** SheetView.formulas entries: new text, undefined = the cell is deleted. */
  formulas: [sheet: SheetId, key: number, text: string | undefined][];
  /** Overlay entries replaced (typed formulas rewritten, deleted typed formulas removed). */
  overs: [sheet: SheetId, key: number, o: CellOverride | undefined][];
  /** Object fields of a sheet after the edit. */
  objects: [sheet: SheetId, next: Partial<SheetObjects>][];
  /** The defined names after the edit (undefined = unchanged). */
  names?: DefinedName[];
}

/** The change a plan computed, reused by the first applyEdit (redo computes it again from the same state). */
const plannedChanges = new WeakMap<Edit, StructureChange>();

const emptyChange = (): StructureChange => ({ formulas: [], overs: [], objects: [] });

/** Where a formula cell is now, for messages; [order, where]. */
function cellWhereById(m: WorkbookModel, sheetId: SheetId, rowId: number, colId: number): [number[], string] {
  const view = m.viewOf(sheetId);
  const index = m.sheetIndexOf(sheetId);
  const r = view ? view.contentMap.positionOf(rowId) : rowId;
  const c = view ? view.colMap.positionOf(colId) : colId;
  return [[index, 0, r, c], `${quoteSheetForRef(m.sheetNames()[index] ?? '')}!${indexToCol(Math.max(0, c))}${Math.max(0, r) + 1}`];
}

/**
 * Every reference site of the workbook through `rewrite` (cell formulas, conditional formats, validations, names):
 * changed texts go into `change`, refusals into `blocks` (`blockOf` turns a ShiftBlock into a code and message).
 * `skipCell`: cells that the edit deletes (their formulas do not matter). `sites`: what the rewrite of a CF / DV rule is.
 */
function referencePass(
  m: WorkbookModel,
  sheets: readonly SheetId[],
  change: StructureChange,
  blocks: SortedBlocks,
  rewrite: {
    cell: (text: string, host: string) => FormulaResult;
    rule: ((text: string, ranges: readonly Range[], host: string, id: SheetId) => FormulaResult) | undefined;
    name: ((text: string, local: string | null) => FormulaResult) | undefined;
  },
  blockOf: (b: ShiftBlock, site: 'cell' | 'cf' | 'dv' | 'name', where: string) => [BlockReason['code'], string] | undefined,
  skipCell?: (id: SheetId, rowId: number, colId: number) => boolean,
): void {
  const names = m.sheetNames();
  m.ensureFormulaIndex();
  for (const id of sheets) {
    const host = names[m.sheetIndexOf(id)];
    m.forEachFormula(id, (key, rowId, colId, text, o) => {
      if (skipCell?.(id, rowId, colId)) return;
      const res = rewrite.cell(text, host);
      if (isShiftBlock(res)) {
        const [order, where] = cellWhereById(m, id, rowId, colId);
        const b = blockOf(res, 'cell', where);
        if (b) blocks.add(b[0], b[1], order, where);
        return;
      }
      if (!res.changed) return;
      if (o) change.overs.push([id, key, { ...o, f: res.text }]);
      else change.formulas.push([id, key, res.text]);
    });
  }
  if (rewrite.rule) {
    for (const id of sheets) {
      const host = names[m.sheetIndexOf(id)];
      const objects = m.objectsOf(id);
      const where = (g: readonly Range[]): string => `${quoteSheetForRef(host)}!${g.map(rangeText).join(' ')}`;
      let cfChanged = false;
      const cfs = objects.conditionalFormats.map((rule, k) => {
        const next = { ...rule };
        const texts = [...(rule.formulae ?? [])];
        let changed = false;
        texts.forEach((f, j) => {
          const res = rewrite.rule?.(f, rule.ranges, host, id);
          if (!res) return;
          if (isShiftBlock(res)) {
            const b = blockOf(res, 'cf', where(rule.ranges));
            if (b) blocks.add(b[0], b[1], [m.sheetIndexOf(id), 1, k], where(rule.ranges));
          } else if (res.changed) {
            texts[j] = res.text;
            changed = true;
          }
        });
        if (changed) {
          next.formulae = texts;
          cfChanged = true;
        }
        return next;
      });
      let dvChanged = false;
      const dvs = objects.validations.map((v, k) => {
        const texts = [...v.formulae];
        let changed = false;
        texts.forEach((f, j) => {
          const res = rewrite.rule?.(f, v.ranges, host, id);
          if (!res) return;
          if (isShiftBlock(res)) {
            const b = blockOf(res, 'dv', where(v.ranges));
            if (b) blocks.add(b[0], b[1], [m.sheetIndexOf(id), 2, k], where(v.ranges));
          } else if (res.changed) {
            texts[j] = res.text;
            changed = true;
          }
        });
        if (!changed) return v;
        dvChanged = true;
        return { ...v, formulae: texts };
      });
      const next: Partial<SheetObjects> = {};
      if (cfChanged) next.conditionalFormats = cfs;
      if (dvChanged) next.validations = dvs;
      if (cfChanged || dvChanged) change.objects.push([id, next]);
    }
  }
  if (rewrite.name) {
    const list = m.definedNamesNow() ?? [];
    let changed = false;
    const out = list.map((n, k) => {
      const local = n.local === undefined ? null : (m.sheetIdOfLocal(n.local) ?? null);
      const localName = local === null ? null : (names[m.sheetIndexOf(local)] ?? null);
      const res = rewrite.name?.(n.text, localName);
      if (!res) return n;
      if (isShiftBlock(res)) {
        const b = blockOf(res, 'name', n.name);
        if (b) blocks.add(b[0], b[1], [Number.MAX_SAFE_INTEGER, k], n.name);
        return n;
      }
      if (!res.changed) return n;
      changed = true;
      return { ...n, text: res.text };
    });
    if (changed) change.names = out;
  }
}

// ----- structure -----
// (v0.2.2, P4 S2b) Insert / delete rows and columns (contract §5.4). Cells, notes, hyperlinks and row / column sizes
// follow their ids: the maps move (IndexMap.splice), nothing is copied. Every formula of every sheet (loaded:
// SheetView.formulas, typed: the overlay), every conditional format, validation and defined name goes through the S1
// shifter; merges, arrays, tables, the autoFilter, frozen panes and pictures move with it (SheetView.objects). Inserted
// cells are unformatted (a documented difference from Excel, which copies the neighbour format), but a column between two
// columns with the same column format gets it (insertedColProps). The last rows /
// columns leave the grid on an insert: that is refused when they hold anything.

type AxisKind = 'insertRows' | 'deleteRows' | 'insertCols' | 'deleteCols';

function axisOfKind(kind: AxisKind): { axis: 'row' | 'col'; insert: boolean } {
  return { axis: kind === 'insertRows' || kind === 'deleteRows' ? 'row' : 'col', insert: kind === 'insertRows' || kind === 'insertCols' };
}

function planAxis(m: WorkbookModel, i: Extract<EditIntent, { kind: AxisKind }>): PlanResult {
  const { axis, insert } = axisOfKind(i.kind);
  const max = axis === 'row' ? MAX_ROWS : MAX_COLS;
  const { at, count } = i;
  if (!Number.isInteger(at) || !Number.isInteger(count) || at < 0 || count < 1 || at + count > max) return { invalid: EDIT_BAD_REQUEST_TEXT };
  const gate = structureGate(m, i.kind, [i.sheetId], { lazySelf: true, lazyOthers: true, protect: true, position: true, threaded: true });
  if (gate) return { blocked: gate };
  if ((i.kind === 'deleteRows' || (i.kind === 'insertRows' && count > 1)) && m.filterHidesSomeRow(i.sheetId)) {
    // Excel deletes only the visible rows of a filtered range and inserts only as many rows as it shows: refused, like the paste.
    const blocks = new BlockCollector();
    const name = quoteSheetForRef(m.sheetNames()[m.sheetIndexOf(i.sheetId)]);
    const hidden = Object.keys((m.sheetMeta(i.sheetId) as SheetMeta).rows).map(Number).filter((r) => r >= at && r < at + count).sort((a, b) => a - b);
    for (const r of hidden) if (m.filterHidesRow(i.sheetId, r)) blocks.add('unsupported', `A filter hides some of these rows. Clear the filter before ${i.kind === 'deleteRows' ? 'deleting' : 'inserting'} rows.`, `${name}!${r + 1}:${r + 1}`);
    if (blocks.any) return { blocked: blocks.result() };
  }
  const op: RefOp = { kind: 'axis', sheet: m.sheetNames()[m.sheetIndexOf(i.sheetId)], axis, at, count, insert };
  const foreign = foreignRefBlock(m, i.kind, op, m.sheetOrder().filter((id) => id !== i.sheetId));
  if (foreign) return { blocked: foreign };
  const res = computeAxis(m, i.sheetId, axis, at, count, insert);
  if ('blocked' in res) return res;
  const view = m.viewOf(i.sheetId) as SheetView;
  const start = axis === 'row' ? view.nextRowId : view.nextColId;
  const word = axis === 'row' ? 'row' : 'column';
  const edit: Edit = {
    id: 0,
    kind: i.kind,
    sheetId: i.sheetId,
    range: null,
    label: `${insert ? 'Insert' : 'Delete'} ${count > 1 ? `${count.toLocaleString('en-US')} ${word}s` : word}`,
    structural: true,
    after: { ops: [{ kind: i.kind, sheet: sheetNumber(i.sheetId), at, count }], newIds: axis === 'row' ? { rows: [start, count] } : { cols: [start, count] } },
  };
  plannedChanges.set(edit, res);
  return edit;
}

/**
 * (v0.2.2) For the host's idle time after an xlsx load (S4): builds the formula index and the loaded used range, then plans
 * (and drops) an insert of row 1 on the sheet with the most formulas. The first real structural edit then runs on compiled
 * code: on 100,000 x 50 with 10,000 formulas it took 140-200 ms cold and ~60 ms warm. Changes nothing the user sees.
 */
export function prepareStructureEdits(m: WorkbookModel): void {
  m.ensureFormulaIndex();
  let best: SheetId | undefined;
  let most = 0;
  for (const id of m.sheetOrder()) {
    if (m.isLazy(id)) return; // structural edits are refused anyway
    let n = 0;
    m.forEachFormula(id, () => n++);
    if (n > most) [best, most] = [id, n];
  }
  if (best !== undefined) computeAxis(m, best, 'row', 0, 1, true);
}

/** Column ids for WorkbookModel.rowCellIdsIn: the list, a flag per id and the smallest id. */
type ColSet = { ids: ArrayLike<number>; flag: Uint8Array; from: number };

function colSet(ids: ArrayLike<number>): ColSet {
  let max = -1;
  let from = 0;
  for (let k = 0; k < ids.length; k++) {
    max = Math.max(max, ids[k]);
    from = k ? Math.min(from, ids[k]) : ids[k];
  }
  const flag = new Uint8Array(max + 1);
  for (let k = 0; k < ids.length; k++) flag[ids[k]] = 1;
  return { ids, flag, from };
}

/** The display change of an insert / delete on one axis of a sheet, or why it is refused. Reads the model as it is now. */
function computeAxis(m: WorkbookModel, sheetId: SheetId, axis: 'row' | 'col', at: number, count: number, insert: boolean): StructureChange | { blocked: BlockReason[] } {
  const view = m.viewOf(sheetId);
  if (!view) throw new Error('computeAxis: unknown sheet');
  const names = m.sheetNames();
  const index = m.sheetIndexOf(sheetId);
  const sheetName = names[index];
  const q = quoteSheetForRef(sheetName);
  const rows = axis === 'row';
  const max = rows ? MAX_ROWS : MAX_COLS;
  const e = at + count - 1;
  const aop: AxisOp = { sheet: sheetName, axis, at, count, insert };
  const op: RefOp = { kind: 'axis', ...aop };
  const blocks = new SortedBlocks();
  const change = emptyChange();
  const band = bandText(axis, at, count);
  const cellText = (r: number, c: number): string => `${q}!${indexToCol(c)}${r + 1}`;
  // Cells that would leave the grid (insert) or notes that would be deleted with their cells (delete).
  const map = rows ? view.contentMap : view.colMap;
  if (insert) {
    for (let p = max - count; rows && p < max; p++) {
      const id = map.get(p);
      {
        const cols = m.rowCellIds(sheetId, id);
        if (cols.length) {
          const c = Math.min(...cols.map((colId) => view.colMap.positionOf(colId)).filter((x) => x >= 0));
          if (Number.isFinite(c)) blocks.add('ref', PUSH_OFF_TEXT, [index, 0, p, c], cellText(p, c));
        }
      }
    }
    if (!rows) {
      const tail = colSet(view.colMap.ids(max - count, max - 1));
      for (const rowId of m.contentRowIds(sheetId)) {
        m.rowCellIdsIn(sheetId, rowId, tail, (colId) => {
          const r = view.contentMap.positionOf(rowId);
          const c = view.colMap.positionOf(colId);
          if (r >= 0) blocks.add('ref', PUSH_OFF_TEXT, [index, 0, r, c], cellText(r, c));
        });
      }
    }
  } else {
    const notesText = `${band} ${count > 1 ? 'have' : 'has'} notes. Delete ${count > 1 ? 'them' : 'it'} in Excel.`;
    if (rows) {
      for (let p = at; p <= e; p++) {
        const rowId = view.contentMap.get(p);
        for (const colId of m.rowCellIds(sheetId, rowId)) {
          if (!m.noteById(sheetId, rowId, colId)) continue;
          const c = view.colMap.positionOf(colId);
          if (c >= 0) blocks.add('unsupported', notesText, [index, 0, p, c], cellText(p, c));
        }
      }
    } else {
      const dead = colSet(view.colMap.ids(at, e));
      for (const rowId of m.contentRowIds(sheetId)) {
        m.rowCellIdsIn(sheetId, rowId, dead, (colId) => {
          if (!m.noteById(sheetId, rowId, colId)) return;
          const r = view.contentMap.positionOf(rowId);
          if (r >= 0) blocks.add('unsupported', notesText, [index, 0, r, view.colMap.positionOf(colId)], cellText(r, view.colMap.positionOf(colId)));
        });
      }
    }
  }
  // Formulas of every sheet, conditional formats, validations, names.
  const refText = `${band} ${count > 1 ? 'are' : 'is'} used by formulas. Deleting ${count > 1 ? 'them' : 'it'} would break these formulas. Clear the cells instead, or change the formulas first.`;
  const ruleText = (site: 'cf' | 'dv', where: string): string =>
    `The ${site === 'cf' ? 'conditional format' : 'data validation'} on ${where.slice(where.indexOf('!') + 1)} compares each ${rows ? 'row' : 'column'} with another ${rows ? 'row' : 'column'}. ${STRUCTURE_WHAT[`${insert ? 'insert' : 'delete'}${rows ? 'Rows' : 'Cols'}`]} here is not supported yet.`;
  const blockOf = (b: ShiftBlock, site: 'cell' | 'cf' | 'dv' | 'name', where: string): [BlockReason['code'], string] => {
    switch (b.block) {
      case 'ref':
      case 'uneven':
        return site === 'cf' || site === 'dv' ? ['rule', ruleText(site, where)] : ['ref', refText];
      case 'offSheet':
        return ['ref', PUSH_OFF_REFS_TEXT];
      case 'tooLong':
        return ['unsupported', TOO_LONG_TEXT];
      default:
        return ['unsupported', UNREADABLE_TEXT];
    }
  };
  const dead = (id: SheetId, rowId: number, colId: number): boolean => {
    if (insert || id !== sheetId) return false;
    const p = rows ? view.contentMap.positionOf(rowId) : view.colMap.positionOf(colId);
    return p >= at && p <= e;
  };
  referencePass(
    m,
    m.sheetOrder(),
    change,
    blocks,
    {
      cell: (text, host) => rewriteFormula(text, op, { sheet: host, r: 0, c: 0 }),
      rule: (text, ranges, host) => shiftAnchoredFormula(text, ranges, op, host),
      name: (text, local) => shiftName(text, op, local),
    },
    blockOf,
    dead,
  );
  // The deleted cells' formulas go (undo brings them back): later passes must not see them.
  if (!insert) {
    m.forEachFormula(sheetId, (key, rowId, colId, _text, o) => {
      if (!dead(sheetId, rowId, colId)) return;
      if (o) change.overs.push([sheetId, key, undefined]);
      else change.formulas.push([sheetId, key, undefined]);
    });
  }
  // Objects of the op sheet at their new positions.
  const ob = m.objectsOf(sheetId);
  const range = (g: Range): string => `${q}!${rangeText(g)}`;
  const next: Partial<SheetObjects> = {};
  const merges: Range[] = [];
  for (const g of ob.merges) {
    const n = shiftMerge(g, aop);
    if (isShiftBlock(n)) blocks.add('ref', PUSH_OFF_TEXT, [index, 3, g.r0, g.c0], range(g));
    else if (n) merges.push(n);
  }
  next.merges = merges;
  next.arrays = [];
  for (const a of ob.arrays) {
    const n = shiftArrayRef(a.range, aop);
    if (isShiftBlock(n)) {
      if (n.block === 'cut') blocks.add('array', `${rangeText(a.range)} is an array formula. Change the whole array in Excel.`, [index, 3, a.range.r0, a.range.c0], range(a.range));
      else blocks.add('ref', PUSH_OFF_TEXT, [index, 3, a.range.r0, a.range.c0], range(a.range));
    } else if (n) next.arrays.push({ ...a, range: n });
  }
  next.tables = [];
  for (const t of ob.tables) {
    const n = shiftTable({ ref: t.range, header: t.header, totals: t.totals }, aop);
    if (isShiftBlock(n)) {
      if (n.block === 'table') {
        const cross = insert ? band : bandText(axis, at, count);
        const verb = count > 1 ? 'cross' : 'crosses';
        blocks.add('table', `${cross} ${verb} table “${t.name}”. Insert or delete ${rows ? 'rows above or below' : 'columns left or right of'} the table.`, [index, 3, t.range.r0, t.range.c0], range(t.range));
      } else blocks.add('ref', PUSH_OFF_TEXT, [index, 3, t.range.r0, t.range.c0], range(t.range));
    } else next.tables.push({ ...t, range: n });
  }
  const sqrefOf = (ranges: readonly Range[], site: 'cf' | 'dv', k: number): Range[] | null => {
    const res = shiftSqref(ranges.map(rangeText).join(' '), aop);
    const where = `${q}!${ranges.map(rangeText).join(' ')}`;
    if (isShiftBlock(res)) {
      const b = blockOf(res, site, where);
      blocks.add(b[0], b[1], [index, site === 'cf' ? 1 : 2, k], where);
      return null;
    }
    return parseSqref(res);
  };
  // CF / DV formulas were rewritten by the pass (same order); their ranges move here.
  const cfNow = change.objects.find(([id, o]) => id === sheetId && o.conditionalFormats)?.[1].conditionalFormats ?? ob.conditionalFormats;
  next.conditionalFormats = [];
  cfNow.forEach((rule, k) => {
    const g = sqrefOf(rule.ranges, 'cf', k);
    if (g?.length) next.conditionalFormats?.push({ ...rule, ranges: g });
  });
  const dvNow = change.objects.find(([id, o]) => id === sheetId && o.validations)?.[1].validations ?? ob.validations;
  next.validations = [];
  dvNow.forEach((v, k) => {
    const g = sqrefOf(v.ranges, 'dv', k);
    if (g?.length) next.validations?.push({ ...v, ranges: g });
  });
  next.autoFilter = ob.autoFilter;
  next.filterCols = ob.filterCols;
  if (ob.autoFilter) {
    const f = ob.autoFilter;
    const cols = ob.filterCols ?? Array.from({ length: f.c1 - f.c0 + 1 }, (_, k) => k);
    const n = shiftAutoFilter(f, cols, aop);
    if (isShiftBlock(n)) {
      if (n.block === 'filter') {
        const header = rows && !insert && at <= f.r0 && f.r0 <= e;
        blocks.add('unsupported', header ? `${bandText('row', f.r0, 1)} is the header row of the filter. Clear the filter before deleting it.` : `${band} ${count > 1 ? 'have' : 'has'} a filter. Clear the filter before deleting ${count > 1 ? 'them' : 'it'}.`, [index, 3, f.r0, f.c0], range(f));
      } else blocks.add('ref', PUSH_OFF_TEXT, [index, 3, f.r0, f.c0], range(f));
    } else {
      next.autoFilter = n.ref;
      if (ob.filterCols) next.filterCols = ob.filterCols.map((k) => n.colIds.get(k) ?? k);
    }
  }
  next.pane = ob.pane ? shiftPane(ob.pane, aop) : null;
  next.images = [];
  for (const img of ob.images) {
    const a = img.anchor;
    const anchor: DrawingAnchor = {
      kind: img.kind,
      editAs: img.editAs,
      from: { r: a.from.r, c: a.from.c, rOff: a.from.dy, cOff: a.from.dx },
      to: a.to ? { r: a.to.r, c: a.to.c, rOff: a.to.dy, cOff: a.to.dx } : undefined,
    };
    const n = shiftAnchor(anchor, aop);
    if (isShiftBlock(n)) {
      if (n.block === 'anchor' && img.kind === 'oneCell') {
        blocks.add('unsupported', `A picture on this sheet is anchored to one cell. ${STRUCTURE_WHAT[`${insert ? 'insert' : 'delete'}${rows ? 'Rows' : 'Cols'}`]} is not supported for it yet.`, [index, 4, a.from.r, a.from.c], `${q}!${indexToCol(a.from.c)}${a.from.r + 1}`);
      } else if (n.block === 'anchor') {
        blocks.add('unsupported', `A picture is placed on ${bandText(axis, at, count, true)}. Move or delete the picture in Excel first.`, [index, 4, a.from.r, a.from.c], `${q}!${indexToCol(a.from.c)}${a.from.r + 1}`);
      } else blocks.add('ref', PUSH_OFF_TEXT, [index, 4, a.from.r, a.from.c], `${q}!${indexToCol(a.from.c)}${a.from.r + 1}`);
      continue;
    }
    const moved: ImageAnchor = { ...a, from: { ...a.from, r: n.from?.r ?? a.from.r, c: n.from?.c ?? a.from.c } };
    if (a.to && n.to) moved.to = { ...a.to, r: n.to.r, c: n.to.c };
    next.images.push({ ...img, anchor: moved });
  }
  if (blocks.any) return { blocked: blocks.result() };
  // The op sheet's object entry: the moved objects with the rewritten CF / DV formulas (replaces the pass's entry).
  change.objects = change.objects.filter(([id]) => id !== sheetId);
  change.objects.push([sheetId, next]);
  return change;
}

/** Splices the maps of an insert / delete (ids from `after.newIds`); returns the undo entries in the order they were done. */
function spliceAxis(view: SheetView, axis: 'row' | 'col', at: number, count: number, insert: boolean, start: number): NonNullable<UndoData['maps']> {
  const max = axis === 'row' ? MAX_ROWS : MAX_COLS;
  const out: NonNullable<UndoData['maps']> = [];
  const maps: ['rows' | 'content' | 'cols', IndexMap][] = axis === 'row' ? [['rows', view.rowMap], ['content', view.contentMap]] : [['cols', view.colMap]];
  for (const [name, map] of maps) {
    const fresh: IndexPiece[] = [{ s: start, n: count }];
    if (insert) {
      out.push({ axis: name, at: max - count, removed: map.splice(max - count, count, []), insertedCount: 0 });
      out.push({ axis: name, at, removed: map.splice(at, 0, fresh), insertedCount: count });
    } else {
      out.push({ axis: name, at, removed: map.splice(at, count, []), insertedCount: 0 });
      out.push({ axis: name, at: max - count, removed: map.splice(max - count, 0, fresh), insertedCount: count });
    }
  }
  return out;
}

/** Applies a StructureChange; records what it replaced into `before` (first run). */
function applyStructureChange(m: WorkbookModel, ch: StructureChange, before: UndoData | undefined, inverse?: RefOp): void {
  const hosts = new Map<SheetId, { sheet: string; r: number; c: number }>();
  const back = (id: SheetId, text: string): string | undefined => {
    let at = hosts.get(id);
    if (!at) hosts.set(id, (at = { sheet: m.sheetNames()[m.sheetIndexOf(id)], r: 0, c: 0 }));
    const res = rewriteFormula(text, inverse as RefOp, at);
    return isShiftBlock(res) ? undefined : res.text;
  };
  const done = new Map<SheetId, Set<number>>();
  for (const [id, key, text] of ch.formulas) {
    const prev = m.setFormulaEntry(id, key, text);
    if (!before) continue;
    if (inverse) {
      let keys = done.get(id);
      if (!keys) done.set(id, (keys = new Set()));
      keys.add(key);
      if (text !== undefined && prev !== undefined && back(id, text) === prev) continue;
    }
    (before.formulas ??= []).push([id, key, prev]);
  }
  if (before && inverse) {
    // The undo rewrite reaches every entry: keep the ones it would change although this edit did not.
    for (const id of m.sheetOrder()) {
      const keys = done.get(id);
      m.forEachFormula(id, (key, _rowId, _colId, text, o) => {
        if (!o && !keys?.has(key) && back(id, text) !== text) (before.formulas ??= []).push([id, key, text]);
      });
    }
    before.formulaShift = inverse;
  }
  for (const [id, key, o] of ch.overs) {
    const prev = m.setOverrideById(id, key, o);
    if (before) (before.overs ??= []).push([id, key, prev]);
  }
  for (const [id, next] of ch.objects) {
    const view = m.viewOf(id);
    if (!view) throw new Error('applyEdit: unknown sheet');
    if (before) {
      const prev: Partial<SheetObjects> = {};
      for (const k of Object.keys(next) as (keyof SheetObjects)[]) (prev as Record<string, unknown>)[k] = view.objects[k];
      (before.objects ??= []).push([id, prev]);
    }
    m.setObjects(id, next);
  }
  if (ch.names) {
    if (before) before.names = { prev: m.definedNamesEdited() };
    m.setDefinedNames(ch.names);
  }
}

// ----- sort -----
// (v0.2.2, P4 S2b) Sort (D-017, contract §5.4): the visible rows of the range change places through the content map
// (cells, styles, notes, hyperlinks move with their row; row heights, hidden rows, CF and DV stay). A moved formula is
// translated by its row offset, references with a sheet prefix stay (S1 fxTranslate onlyUnprefixed); references from
// outside into the range do not change (D-074 b). Order like Excel: numbers, text (case ignored), FALSE / TRUE, errors,
// blanks last in both directions; equal keys keep their order. Refused: merged cells, arrays, tables in the range, and
// other cells of the sorted rows outside the range (they would move with their row).

function planSort(m: WorkbookModel, i: Extract<EditIntent, { kind: 'sort' }>): PlanResult {
  const sheetId = i.sheetId;
  if (!isRange(i.range) || !Number.isInteger(i.key) || typeof i.desc !== 'boolean' || typeof i.header !== 'boolean') return { invalid: EDIT_BAD_REQUEST_TEXT };
  const g = i.range;
  if (i.key < g.c0 || i.key > g.c1) return { invalid: EDIT_BAD_REQUEST_TEXT };
  const gate = structureGate(m, 'sort', [sheetId], { lazySelf: true, lazyOthers: true, protect: true, position: true, threaded: true });
  if (gate) return { blocked: gate };
  const view = m.viewOf(sheetId) as SheetView;
  const meta = m.sheetMeta(sheetId) as SheetMeta;
  const end = Math.min(g.r1, meta.rowCount - 1);
  const start = i.header ? g.r0 + 1 : g.r0;
  if (start > end) return { noop: true };
  const body: Range = { r0: start, c0: g.c0, r1: end, c1: g.c1 };
  const names = m.sheetNames();
  const index = m.sheetIndexOf(sheetId);
  const q = quoteSheetForRef(names[index]);
  const blocks = new SortedBlocks();
  const ob = m.objectsOf(sheetId);
  for (const mg of ob.merges) if (overlaps(mg, body)) blocks.add('merge', `The sort range contains merged cells (${rangeText(mg)}).`, [index, 1, mg.r0, mg.c0], `${q}!${rangeText(mg)}`);
  for (const a of ob.arrays) if (overlaps(a.range, body)) blocks.add('array', `${rangeText(a.range)} is an array formula. Change the whole array in Excel.`, [index, 1, a.range.r0, a.range.c0], `${q}!${rangeText(a.range)}`);
  for (const t of ob.tables) if (overlaps(t.range, body)) blocks.add('table', `The sort range crosses table “${t.name}”. Sort the table in Excel.`, [index, 1, t.range.r0, t.range.c0], `${q}!${rangeText(t.range)}`);
  // Position of each column id (a sorted row's cells outside the range would move with it).
  const colPos = new Int32Array(view.nextColId).fill(-1);
  let p = 0;
  for (const pc of view.colMap.pieces) {
    if ('ids' in pc) for (let k = 0; k < pc.ids.length; k++) colPos[pc.ids[k]] = p + k;
    else for (let k = 0; k < pc.n; k++) colPos[pc.s + k] = p + k;
    p += 'ids' in pc ? pc.ids.length : pc.n;
  }
  const ids: number[] = [];
  for (let k = 0; k < colPos.length; k++) if (colPos[k] >= 0 && (colPos[k] < g.c0 || colPos[k] > g.c1)) ids.push(k);
  const outside = colSet(ids);
  const rowIds = idsOf(view.rowMap, start, end);
  const contentIds = idsOf(view.contentMap, start, end);
  const hidden = m.hiddenRowIds(sheetId);
  const visible: number[] = [];
  for (let r = start; r <= end; r++) {
    if (hidden.size && hidden.has(rowIds[r - start])) continue;
    visible.push(r);
    if (ids.length) m.rowCellIdsIn(sheetId, contentIds[r - start], outside, (colId) => {
      const c = colPos[colId];
      blocks.add('unsupported', 'Other cells of these rows are outside the sort range. Select all the columns of the data, or sort in Excel.', [index, 0, r, c], `${q}!${indexToCol(c)}${r + 1}`);
    });
  }
  if (blocks.any) return { blocked: blocks.result() };
  // Sort keys: rank (0 number, 1 text, 2 boolean, 3 error, 4 blank) and value.
  const keyCol = view.colMap.get(i.key);
  const n = visible.length;
  const rank = new Int8Array(n);
  const num = new Float64Array(n);
  const str: string[] = new Array(n);
  const keyRows = new Int32Array(n);
  for (let k = 0; k < n; k++) keyRows[k] = contentIds[visible[k] - start];
  m.numbersById(sheetId, keyRows, keyCol, num); // rank 0 already for plain numbers
  const odd: number[] = []; // text keys Excel may order differently (see below)
  const outdated = m.resultsOutdated();
  for (let k = 0; k < n; k++) {
    if (!Number.isNaN(num[k])) continue;
    const v = m.valueById(sheetId, keyRows[k], keyCol);
    if (outdated && v && m.cellState(sheetId, visible[k], i.key)?.formula !== undefined) {
      blocks.add('unsupported', 'FileStudio does not calculate formulas, so the results of these formulas can be out of date after an edit, an insert, a delete or a sort. Sort this range in Excel.', [index, 0, visible[k], i.key], `${q}!${indexToCol(i.key)}${visible[k] + 1}`);
    }
    if (!v) {
      rank[k] = 4;
      // A formula with no known result ("" is not kept by the loader, a new formula is not calculated): Excel sorts it by its result.
      if (m.cellState(sheetId, visible[k], i.key)?.formula !== undefined) blocks.add('unsupported', 'FileStudio does not know the result of this formula, so it cannot sort by it like Excel. Sort this range in Excel.', [index, 0, visible[k], i.key], `${q}!${indexToCol(i.key)}${visible[k] + 1}`);
    } else if (v.t === 'n') {
      rank[k] = 0;
      num[k] = v.v;
    } else if (v.t === 's') {
      // Excel: "" (a formula result) is text, the first of the texts; blanks are only cells with nothing.
      rank[k] = 1;
      // Excel compares only the first 255 characters (Excel COM): texts equal there keep their order.
      str[k] = v.v.slice(0, 255).toLowerCase();
      if (/[^A-Za-z0-9 ]/.test(v.v)) odd.push(k);
    } else if (v.t === 'b') {
      rank[k] = 2;
      num[k] = v.v ? 1 : 0;
    } else rank[k] = 3;
  }
  // Excel's text order is its own collation (punctuation first, hyphens ignored, accents with their letter): proven equal to
  // ours (case ignored, by code unit) only for ASCII letters, digits and spaces (probe xl2.ps1). Other texts are refused.
  if (blocks.any) return { blocked: blocks.result() };
  let texts = 0;
  for (let k = 0; k < n && texts < 2; k++) if (rank[k] === 1) texts++;
  if (texts > 1 && odd.length) {
    const keyName = indexToCol(i.key);
    for (const k of odd) blocks.add('unsupported', 'Excel sorts text with punctuation or accented letters in its own order. Sort this range in Excel.', [index, 0, visible[k], i.key], `${q}!${keyName}${visible[k] + 1}`);
    if (blocks.any) return { blocked: blocks.result() };
  }
  const order = sortOrder(rank, num, str, i.desc);
  const byRow = new Int32Array(end - g.r0 + 1);
  for (let k = 0; k < byRow.length; k++) byRow[k] = g.r0 + k;
  let moved = false;
  for (let k = 0; k < n; k++) {
    byRow[visible[k] - g.r0] = visible[order[k]];
    if (order[k] !== k) moved = true;
  }
  if (!moved) return { noop: true };
  // Excel moves the format of a formatted row's empty cells too, but only inside the range: neither the grid (rows move whole)
  // nor the save (it moves the cells in the file) can do that.
  if (m.styledLines(sheetId, 'row').length) {
    const styleAt = (r: number): number | undefined => m.lineStyleOf(sheetId, 'row', contentIds[r - start]);
    const named = new Set<number>();
    for (let r = start; r <= end; r++) {
      const from = byRow[r - g.r0];
      if (from === r || styleAt(from) === styleAt(r)) continue;
      const formatted = styleAt(r) !== undefined ? r : from;
      if (named.has(formatted)) continue;
      named.add(formatted);
      blocks.add('unsupported', 'A row with its own format would change places, and Excel would move only the format of the sorted cells. Sort this range in Excel.', [index, 0, formatted, g.c0], `${q}!${indexToCol(g.c0)}${formatted + 1}`);
    }
    if (blocks.any) return { blocked: blocks.result() };
  }
  // Excel sorts the fill, the font and the number format with the cells, but leaves the borders in place. Here rows move whole.
  const borders = m.rowBorders(sheetId, contentIds, g.c0, g.c1);
  for (let r = start; r <= end; r++) {
    const from = byRow[r - g.r0];
    if (from === r || borders[from - start] === borders[r - start]) continue;
    const named = borders[r - start] ? r : from;
    blocks.add('unsupported', 'Rows with different borders would change places, and Excel leaves the borders where they are. Sort this range in Excel.', [index, 0, named, g.c0], `${q}!${indexToCol(g.c0)}${named + 1}`);
  }
  if (blocks.any) return { blocked: blocks.result() };
  const range: Range = { r0: g.r0, c0: g.c0, r1: end, c1: g.c1 };
  const res = computeSort(m, sheetId, range, byRow);
  if ('blocked' in res) return res;
  const edit: Edit = { id: 0, kind: 'sort', sheetId, range: null, label: 'Sort', structural: true, after: { ops: [{ kind: 'sort', sheet: sheetNumber(sheetId), range, byRow: byRow.map((r) => r - g.r0) }] } };
  plannedChanges.set(edit, res);
  return edit;
}

/** = map.ids(p0, p1), by walking the pieces (map.ids does a search per position: too slow for 100,000 rows). */
function idsOf(map: IndexMap, p0: number, p1: number): Int32Array {
  if (p0 < 0 || p1 >= map.len) return map.ids(p0, p1); // throws like get
  const out = new Int32Array(p1 - p0 + 1);
  let p = 0; // position of the piece's first entry
  for (const pc of map.pieces) {
    const n = 'ids' in pc ? pc.ids.length : pc.n;
    for (let k = Math.max(p0 - p, 0); k < n && p + k <= p1; k++) out[p + k - p0] = 'ids' in pc ? pc.ids[k] : pc.s + k;
    p += n;
    if (p > p1) break;
  }
  return out;
}

/**
 * Positions 0..n-1 in sort order. rank: 0 number, 1 text, 2 boolean (num 0 / 1), 3 error, 4 blank. Ranks ascending
 * (descending: 3, 2, 1, 0), blanks last in both directions; equal keys keep their order (Excel's sort is stable).
 */
function sortOrder(rank: Int8Array, num: Float64Array, str: string[], desc: boolean): Int32Array {
  const parts: number[][] = [[], [], [], [], []];
  for (let k = 0; k < rank.length; k++) parts[rank[k]].push(k);
  const dir = desc ? -1 : 1;
  parts[1].sort((a, b) => (str[a] < str[b] ? -dir : str[a] > str[b] ? dir : a - b));
  const out = new Int32Array(rank.length);
  let p = 0;
  for (const r of desc ? [3, 2, 1, 0, 4] : [0, 1, 2, 3, 4]) {
    const ids = r === 0 || r === 2 ? radixByNumber(parts[r], num, desc) : parts[r];
    for (let k = 0; k < ids.length; k++) out[p++] = ids[k];
  }
  return out;
}

/** Stable LSD radix sort (4 passes of 16 bits) of positions by num[k]: 100,000 keys in a few ms (a comparator sort: ~100 ms). */
function radixByNumber(ids: number[], num: Float64Array, desc: boolean): ArrayLike<number> {
  const n = ids.length;
  if (n < 2) return ids;
  const dv = new DataView(new ArrayBuffer(8));
  const hi = new Uint32Array(n);
  const lo = new Uint32Array(n);
  for (let k = 0; k < n; k++) {
    dv.setFloat64(0, num[ids[k]] || 0); // -0 sorts as 0 (equal, like Excel)
    let h = dv.getUint32(0);
    let l = dv.getUint32(4);
    // IEEE bits -> unsigned order: negatives flip all bits, positives flip the sign bit; descending flips again.
    if (h >>> 31) {
      h = ~h >>> 0;
      l = ~l >>> 0;
    } else h = (h | 0x80000000) >>> 0;
    if (desc) {
      h = ~h >>> 0;
      l = ~l >>> 0;
    }
    hi[k] = h;
    lo[k] = l;
  }
  let src = new Int32Array(n);
  let dst = new Int32Array(n);
  for (let k = 0; k < n; k++) src[k] = k;
  const count = new Uint32Array(65537);
  for (let pass = 0; pass < 4; pass++) {
    const word = pass < 2 ? lo : hi;
    const shift = pass % 2 ? 16 : 0;
    count.fill(0);
    for (let k = 0; k < n; k++) count[((word[src[k]] >>> shift) & 0xffff) + 1]++;
    for (let d = 1; d < 65537; d++) count[d] += count[d - 1];
    for (let k = 0; k < n; k++) dst[count[(word[src[k]] >>> shift) & 0xffff]++] = src[k];
    [src, dst] = [dst, src];
  }
  const out = new Int32Array(n);
  for (let k = 0; k < n; k++) out[k] = ids[src[k]];
  return out;
}

/** Test-only: the sort order (sortOrder). */
export function sortOrderForTest(rank: Int8Array, num: Float64Array, str: string[], desc: boolean): Int32Array {
  return sortOrder(rank, num, str, desc);
}

/** The formulas a sort moves, translated by their row offset (references with a sheet prefix stay). */
function computeSort(m: WorkbookModel, sheetId: SheetId, range: Range, byRow: Int32Array): StructureChange | { blocked: BlockReason[] } {
  const view = m.viewOf(sheetId) as SheetView;
  m.ensureFormulaIndex();
  // Row offset by content row id (0 = not moved): a typed array, new rows (ids from NEW_ROW_BASE) in a Map.
  const before = idsOf(view.contentMap, range.r0, range.r0 + byRow.length - 1);
  let top = 0;
  for (let k = 0; k < before.length; k++) if (before[k] < NEW_ROW_BASE && before[k] > top) top = before[k];
  const offset = new Int32Array(top + 1);
  const newOffset = new Map<number, number>();
  for (let k = 0; k < byRow.length; k++) {
    if (byRow[k] === range.r0 + k) continue;
    const rowId = before[byRow[k] - range.r0];
    if (rowId < NEW_ROW_BASE) offset[rowId] = range.r0 + k - byRow[k];
    else newOffset.set(rowId, range.r0 + k - byRow[k]);
  }
  const change = emptyChange();
  const blocks = new SortedBlocks();
  m.forEachFormula(sheetId, (key, rowId, colId, text, o) => {
    const dr = (rowId < NEW_ROW_BASE ? offset[rowId] : newOffset.get(rowId)) ?? 0;
    if (!dr) return;
    const res = sortTranslate(text, dr);
    if (isShiftBlock(res)) {
      const [order, where] = cellWhereById(m, sheetId, rowId, colId);
      blocks.add('ref', 'Sorting would move a reference of these formulas off the sheet.', order, where);
      return;
    }
    if (!res.changed) return;
    if (o) change.overs.push([sheetId, key, { ...o, f: res.text }]);
    else change.formulas.push([sheetId, key, res.text]);
  });
  return blocks.any ? { blocked: blocks.result() } : change;
}

/**
 * = fxTranslate(text, dr, 0, { onlyUnprefixed: true }), faster (scale: 10,000 moved formulas): a plain formula
 * (fxPlainRefs) is read without the fx tokenizer; anything else, or a reference moved off the sheet, goes to fxTranslate.
 */
function sortTranslate(text: string, dr: number): FormulaResult {
  const plain = dr ? fxPlainRefs(text) : null;
  if (!plain) return fxTranslate(text, dr, 0, { onlyUnprefixed: true });
  let out = '';
  let last = 0; // text before `last` is in `out`
  for (const t of plain) {
    const a = t.ref;
    if (!a || a.prefix || (a.$r0 && a.$r1)) continue;
    const next: FxArea = { kind: a.kind, r0: a.$r0 ? a.r0 : a.r0 + dr, c0: a.c0, r1: a.$r1 ? a.r1 : a.r1 + dr, c1: a.c1, $r0: a.$r0, $c0: a.$c0, $r1: a.$r1, $c1: a.$c1 };
    if (Math.min(next.r0, next.r1) < 0 || Math.max(next.r0, next.r1) >= MAX_ROWS) return fxTranslate(text, dr, 0, { onlyUnprefixed: true });
    out += text.slice(last, t.start) + fxEmitRef(text, t, { area: next });
    last = t.end;
  }
  return last ? finishFormula(text, out + text.slice(last), true) : { text, changed: false };
}

/** Test-only: the sort translator (it must equal fxTranslate with onlyUnprefixed). */
export function sortTranslateForTest(text: string, dr: number): FormulaResult {
  return sortTranslate(text, dr);
}

/** New content ids of the sort range (from the map before the sort). */
function sortedIds(view: SheetView, range: Range, byRow: Int32Array): Int32Array {
  const before = idsOf(view.contentMap, range.r0, range.r0 + byRow.length - 1);
  const ids = new Int32Array(byRow.length);
  for (let k = 0; k < byRow.length; k++) ids[k] = before[byRow[k] - range.r0];
  return ids;
}

// ----- sheet ops (S2b) -----
// (v0.2.2, P4 S2b) Rename (every prefix naming the sheet: formulas, CF, DV, names), delete (refused while anything
// uses the sheet or a 3D span would change; the sheet's own local names go with it), duplicate (a copy of the view on
// the same loaded worksheet; refused for what the copy cannot carry yet) and the real 3D check of sheetMove.

function planSheetRename(m: WorkbookModel, i: Extract<EditIntent, { kind: 'sheetRename' }>): PlanResult {
  const names = m.sheetNames();
  const index = m.sheetIndexOf(i.sheetId);
  const from = names[index];
  if (i.name === from) return { noop: true };
  const problem = sheetNameBlockText(i.name, names.filter((_, k) => k !== index));
  if (problem) return { blocked: [{ code: 'name', message: problem, where: [] }] };
  const gate = structureGate(m, 'sheetRename', [i.sheetId], { lazyOthers: true, structure: true });
  if (gate) return { blocked: gate };
  if (m.hasOtherSheetTypes()) return { blocked: [{ code: 'unsupported', message: 'This workbook has chart sheets. Rename sheets in Excel.', where: [] }] };
  const foreign = foreignRefBlock(m, 'sheetRename', { kind: 'rename', from, to: i.name }, m.sheetOrder());
  if (foreign) return { blocked: foreign };
  const res = computeRename(m, from, i.name);
  if ('blocked' in res) return res;
  const edit: Edit = { id: 0, kind: 'sheetRename', sheetId: i.sheetId, range: null, label: 'Rename sheet', structural: true, after: { ops: [{ kind: 'sheetRename', sheet: sheetNumber(i.sheetId), name: i.name }] } };
  plannedChanges.set(edit, res);
  return edit;
}

function computeRename(m: WorkbookModel, from: string, to: string): StructureChange | { blocked: BlockReason[] } {
  const op: RefOp = { kind: 'rename', from, to };
  const change = emptyChange();
  const blocks = new SortedBlocks();
  referencePass(
    m,
    m.sheetOrder(),
    change,
    blocks,
    {
      cell: (text, host) => rewriteFormula(text, op, { sheet: host, r: 0, c: 0 }),
      rule: (text, ranges, host) => shiftAnchoredFormula(text, ranges, op, host),
      name: (text, local) => shiftName(text, op, local),
    },
    (b) => (b.block === 'tooLong' ? ['unsupported', TOO_LONG_TEXT] : ['unsupported', UNREADABLE_TEXT]),
  );
  return blocks.any ? { blocked: blocks.result() } : change;
}

function planSheetDelete(m: WorkbookModel, i: Extract<EditIntent, { kind: 'sheetDelete' | 'sheetDuplicate' }>): PlanResult {
  const metas = m.getMeta().sheets;
  const index = m.sheetIndexOf(i.sheetId);
  const meta = metas[index];
  const q = quoteSheetForRef(meta.name);
  const gate = structureGate(m, 'sheetDelete', [], { lazyOthers: true, structure: true });
  if (gate) return { blocked: gate };
  if (m.hasOtherSheetTypes()) return { blocked: [{ code: 'unsupported', message: 'This workbook has chart sheets. Delete sheets in Excel.', where: [] }] };
  if (meta.state === 'veryHidden') return { blocked: [{ code: 'unsupported', message: VERY_HIDDEN_TEXT, where: [q] }] };
  if (!metas.some((s, k) => k !== index && s.state === 'visible')) return { blocked: [{ code: 'unsupported', message: 'A workbook needs at least one visible sheet.', where: [q] }] };
  const foreign = foreignRefBlock(m, 'sheetDelete', { kind: 'sheetDelete', sheet: meta.name, order: m.sheetNames() }, m.sheetOrder().filter((id) => id !== i.sheetId));
  if (foreign) return { blocked: foreign };
  const res = computeSheetDelete(m, i.sheetId);
  if ('blocked' in res) return res;
  const edit: Edit = { id: 0, kind: 'sheetDelete', sheetId: i.sheetId, range: null, label: 'Delete sheet', structural: true, confirm: 'sheetDelete', after: { ops: [{ kind: 'sheetDelete', sheet: sheetNumber(i.sheetId) }] } };
  plannedChanges.set(edit, res);
  return edit;
}

function computeSheetDelete(m: WorkbookModel, sheetId: SheetId): StructureChange | { blocked: BlockReason[] } {
  const names = m.sheetNames();
  const name = names[m.sheetIndexOf(sheetId)];
  const op: RefOp = { kind: 'sheetDelete', sheet: name, order: names };
  const change = emptyChange();
  const blocks = new SortedBlocks();
  const inUse = `Sheet “${name}” is used by formulas. Change them before you delete the sheet.`;
  const own = (n: DefinedName): boolean => n.local !== undefined && m.sheetIdOfLocal(n.local) === sheetId;
  // A table goes with its sheet: a structured reference to it would become #REF! (same rule as stageDelete).
  const tables = m.objectsOf(sheetId).tables.map((t) => new RegExp(`(^|[^\\w.])${regexEscape(t.name)}\\[`, 'i'));
  const usesTable = (text: string): boolean => tables.some((re) => re.test(text));
  referencePass(
    m,
    m.sheetOrder().filter((id) => id !== sheetId),
    change,
    blocks,
    {
      cell: (text, host) => (usesTable(text) ? shiftBlock('sheetInUse', text) : rewriteFormula(text, op, { sheet: host, r: 0, c: 0 })),
      rule: (text, ranges, host) => (usesTable(text) ? shiftBlock('sheetInUse', text) : shiftAnchoredFormula(text, ranges, op, host)),
      name: undefined,
    },
    (b) => (b.block === 'sheetInUse' ? ['ref', inUse] : b.block === 'sheet3d' ? ['sheet3d', `Deleting this sheet would change ${b.detail}.`] : ['unsupported', UNREADABLE_TEXT]),
  );
  // Names: those of other sheets and the workbook must not use the sheet; the sheet's own names go with it (Excel).
  const list = m.definedNamesNow() ?? [];
  list.forEach((n, k) => {
    if (own(n)) return;
    const local = n.local === undefined ? null : (m.sheetIdOfLocal(n.local) ?? null);
    const res = usesTable(n.text) ? shiftBlock('sheetInUse', n.text) : shiftName(n.text, op, local === null ? null : (names[m.sheetIndexOf(local)] ?? null));
    if (!isShiftBlock(res)) return;
    blocks.add(res.block === 'sheet3d' ? 'sheet3d' : res.block === 'sheetInUse' ? 'ref' : 'unsupported', res.block === 'sheet3d' ? `Deleting this sheet would change ${res.detail}.` : res.block === 'sheetInUse' ? inUse : UNREADABLE_TEXT, [Number.MAX_SAFE_INTEGER, k], n.name);
  });
  if (blocks.any) return { blocked: blocks.result() };
  if (list.some(own)) change.names = list.filter((n) => !own(n));
  return change;
}

/** A free "Name (k)" copy name (Excel shortens the name to stay within 31 characters). */
function copyName(name: string, names: readonly string[]): string {
  const base = name.replace(/ \(\d+\)$/, '');
  for (let k = 2; ; k++) {
    const tail = ` (${k})`;
    const next = `${base.slice(0, SHEET_NAME_MAX - tail.length)}${tail}`;
    if (!sheetNameBlockText(next, names)) return next;
  }
}

function planSheetDuplicate(m: WorkbookModel, i: Extract<EditIntent, { kind: 'sheetDelete' | 'sheetDuplicate' }>): PlanResult {
  const sheetId = i.sheetId;
  const names = m.sheetNames();
  const index = m.sheetIndexOf(sheetId);
  const name = names[index];
  const q = quoteSheetForRef(name);
  const gate = structureGate(m, 'sheetDuplicate', [sheetId], { lazySelf: true, position: true, threaded: true, structure: true });
  if (gate) return { blocked: gate };
  if (m.hasOtherSheetTypes()) return { blocked: [{ code: 'unsupported', message: 'This workbook has chart sheets. Duplicate sheets in Excel.', where: [] }] };
  if (m.sheetMeta(sheetId)?.state === 'veryHidden') return { blocked: [{ code: 'unsupported', message: VERY_HIDDEN_TEXT, where: [q] }] };
  if (m.sheetMeta(sheetId)?.state === 'hidden') return { blocked: [{ code: 'unsupported', message: 'This sheet is hidden. Unhide it first.', where: [q] }] };
  const ob = m.objectsOf(sheetId);
  if (ob.tables.length) return { blocked: [{ code: 'unsupported', message: 'Sheets with tables or charts cannot be duplicated in FileStudio yet.', where: ob.tables.map((t) => `${q}!${rangeText(t.range)}`).slice(0, 12) }] };
  if (ob.images.length) return { blocked: [{ code: 'unsupported', message: 'Sheets with pictures cannot be duplicated in FileStudio yet.', where: [q] }] };
  if (m.structureFacts?.sheetsWithRels?.has(sheetId)) return { blocked: [{ code: 'unsupported', message: 'Sheets with links, notes, drawings or printer settings cannot be duplicated in FileStudio yet.', where: [q] }] };
  const own = (m.definedNamesNow() ?? []).filter((n) => n.local !== undefined && m.sheetIdOfLocal(n.local) === sheetId);
  if (own.length) return { blocked: [{ code: 'unsupported', message: 'This sheet has names of its own (such as a print area). Duplicate it in Excel.', where: own.map((n) => n.name).slice(0, 12) }] };
  // Excel gives the copy a sheet name for every workbook name that refers to the sheet (formulas there then read the copy).
  const refersHere = (text: string): boolean => {
    const res = renameInFormula(text, name, `${name}\u0001`);
    return isShiftBlock(res) || res.changed;
  };
  const named = (m.definedNamesNow() ?? []).filter((n) => n.local === undefined && refersHere(n.text));
  if (named.length) return { blocked: [{ code: 'unsupported', message: 'Workbook names refer to this sheet, and Excel would copy them as names of the new sheet. Duplicate it in Excel.', where: named.map((n) => n.name).slice(0, 12) }] };
  // References that name the sheet itself: Excel's rule for them in the copy is not checked yet (SPEC-0.2.2 §3.3).
  const blocks = new SortedBlocks();
  const self = (text: string): FormulaResult => {
    const res = renameInFormula(text, name, `${name}\u0001`);
    return isShiftBlock(res) || res.changed ? shiftBlock('sheetInUse', text) : { text, changed: false };
  };
  referencePass(m, [sheetId], emptyChange(), blocks, { cell: self, rule: self, name: undefined }, () => ['unsupported', 'Formulas in this sheet name the sheet itself. Duplicate it in Excel.']);
  if (blocks.any) return { blocked: blocks.result() };
  const n = m.nextSheetNumber();
  const copy = copyName(name, names);
  return {
    id: 0,
    kind: 'sheetDuplicate',
    sheetId: `s${n}`,
    range: null,
    label: 'Duplicate sheet',
    structural: true,
    after: { ops: [{ kind: 'sheetDuplicate', sheet: sheetNumber(sheetId), newSheet: n, name: copy, index: index + 1 }], newIds: { sheet: n } },
  };
}

/** sheetMove: refused when the move would change the sheets a 3D reference spans (contract §5.5). */
function sheetMoveBlocks(m: WorkbookModel, sheetId: SheetId, index: number): BlockReason[] | undefined {
  if (m.lazyFormulas()) return [{ code: 'limit', message: 'A very large sheet of this workbook has formulas FileStudio has not read. Move sheets in Excel.', where: [] }];
  if (m.definedNamesNow() === undefined) return [{ code: 'unsupported', message: 'FileStudio cannot read the defined names of this file, so moving sheets is not available.', where: [] }];
  const before = m.sheetNames();
  const after = before.slice();
  const [moved] = after.splice(m.sheetIndexOf(sheetId), 1);
  after.splice(index, 0, moved);
  const op: RefOp = { kind: 'sheetMove', before, after };
  const check = (text: string): FormulaResult => {
    if (!text.includes('!') || !text.includes(':')) return { text, changed: false };
    return sheetSpanChange(op, text) ?? { text, changed: false };
  };
  const blocks = new SortedBlocks();
  referencePass(m, m.sheetOrder(), emptyChange(), blocks, { cell: check, rule: check, name: check }, (b) =>
    b.block === 'sheet3d' ? ['sheet3d', `Moving this sheet would change ${b.detail}.`] : ['unsupported', UNREADABLE_TEXT],
  );
  return blocks.any ? blocks.result() : undefined;
}

// ----- replace all -----
// (v0.2.2, P4 S2b) Replace All: the matching cells of the scope become what typing the replaced text gives (planSetCells:
// numbers, dates, formulas re-parsed with checkFormulaInput; an invalid formula refuses the whole edit). 'formulas'
// looks at formula text ('=' + the formula) and constants; 'values' at constants only. Refused when the scope has a date
// or time constant, or a percentage the query could match (Excel searches their formula-bar text), or a replace would
// drop formatting runs (rich text), or the scope has more than REPLACE_MAX_CELLS cells (planning is synchronous). Rows a
// filter hides are skipped (as Clear Contents does).
// (0.2.2 S4) replaceAllSteps is the same plan as a generator: the host runs it in short slices inside the document
// queue (no cell limit then). The pattern follows Find's rules (xlsxFindPattern: the same matches, the regex guards).

const REPLACE_PATTERN_TEXT = 'This search pattern is not valid.';
/** Cells one Replace All may read: planning is synchronous (~1 µs a cell; 100,000 x 50 took 4-6 s). */
const REPLACE_MAX_CELLS = 500_000;
const REPLACE_DATE_TEXT = 'Replace All cannot search dates and times the way Excel shows them yet. Use Replace All in Excel.';
const REPLACE_PERCENT_TEXT = 'Replace All cannot search percentages the way Excel shows them yet. Use Replace All in Excel.';

/**
 * A number as Excel's formula bar shows it (what Find / Replace read): 15 significant digits, plain decimals, E notation
 * from 1E+21 and up to 1E-20 down (Excel COM, probe xl2.ps1). undefined = not proven (very small numbers with more digits).
 */
export function excelNumberText(v: number): string | undefined {
  if (v === 0) return '0';
  const sign = v < 0 ? '-' : '';
  const { digits, point } = toDecimal15(Math.abs(v));
  if (!digits) return undefined;
  const e = point - 1;
  if (e >= 21 || e <= -20) return `${sign}${digits[0]}${digits.length > 1 ? `.${digits.slice(1)}` : ''}E${e < 0 ? '-' : '+'}${String(Math.abs(e)).padStart(2, '0')}`;
  if (e <= -16 && digits.length > 2) return undefined;
  if (point <= 0) return `${sign}0.${'0'.repeat(-point)}${digits}`;
  if (point >= digits.length) return sign + digits + '0'.repeat(point - digits.length);
  return `${sign}${digits.slice(0, point)}.${digits.slice(point)}`;
}

const XLSX_WILDCARD_RE = /[*?~]/;

/**
 * The Find / Replace pattern for xlsx: csvFindPattern, plus Excel's wildcards when the query is not a regular expression.
 * `*` = any characters (as few as possible; at the end of the pattern: the rest of the text), `?` = one UTF-16 unit, `~` =
 * the next character itself (recorded from Excel: test/unit/helpers/xlsx-wildcards.json). media/viewer.js
 * findWildcardSource follows the same rules.
 */
export function xlsxFindPattern(q: FindQuery): { re: RegExp; maxCell: number } | { invalid: string } {
  if (q.regex || typeof q.text !== 'string' || q.text.length > CSV_FIND_MAX_LENGTH || !XLSX_WILDCARD_RE.test(q.text)) return csvFindPattern(q);
  const parts = ['']; // the text between the `*`
  for (let i = 0; i < q.text.length; i++) {
    let ch = q.text[i];
    if (ch === '*') {
      parts.push('');
      continue;
    }
    const any = ch === '?';
    if (ch === '~') ch = q.text[++i] ?? '';
    parts[parts.length - 1] += any ? '[\\s\\S]' : ch.replace(/[.*+?^${}()|[\]\\/]/, '\\$&');
  }
  const openEnd = parts.length > 1 && parts[parts.length - 1] === '';
  const middle = parts.slice(1).filter((part) => part !== '');
  let source = parts[0];
  if (!source && !middle.length && !openEnd) return { invalid: 'Type ~~ to find the character ~.' };
  // The nearest next part is always a right one, so it is fixed at once: (?=(...))\n does not backtrack. With "whole cell"
  // the last part must end the text.
  middle.forEach((part, k) => {
    source += q.wholeCell && !openEnd && k === middle.length - 1 ? `[\\s\\S]*${part}` : `(?=([\\s\\S]*?${part}))(?:\\${k + 1})`;
  });
  if (openEnd) source += source ? '[\\s\\S]*' : '[\\s\\S]+';
  if (q.wholeCell) source = `^(?:${source})$`;
  // Not in Unicode mode: `?` is one UTF-16 unit. A search that fails tries every start, so the cell length is bounded.
  return { re: new RegExp(source, q.matchCase ? 'g' : 'gi'), maxCell: middle.length && !q.wholeCell ? csvRegexCellLimit(1) : Infinity };
}

function planReplaceAll(m: WorkbookModel, i: Extract<EditIntent, { kind: 'replaceAll' }>): PlanResult {
  const steps = replaceAllSteps(m, i, REPLACE_MAX_CELLS);
  for (;;) {
    const step = steps.next();
    if (step.done) return step.value;
  }
}

/** Rows one forEachExistingCell call of replaceAllSteps reads; it yields after REPLACE_STEP_CELLS cells (or rows). */
const REPLACE_STEP_ROWS = 64;
const REPLACE_STEP_CELLS = 2048;

/**
 * (0.2.2 S4) The Replace All plan, in steps: yields every few thousand cells (after every cell when the
 * pattern can be slow: a finite maxCell), returns the PlanResult. `maxCells` read at most (more: blocked). The workbook must not change between steps (the host runs them inside the document queue).
 */
export function* replaceAllSteps(m: WorkbookModel, i: Extract<EditIntent, { kind: 'replaceAll' }>, maxCells = Infinity): Generator<void, PlanResult, void> {
  const q = i.query as FindQuery | undefined;
  if (!q || typeof q.text !== 'string' || !q.text || q.text.length > 1000 || typeof i.replace !== 'string' || i.replace.length > MAX_CELL_TEXT) return { invalid: EDIT_BAD_REQUEST_TEXT };
  if (q.lookIn !== 'values' && q.lookIn !== 'formulas') return { invalid: EDIT_BAD_REQUEST_TEXT };
  const sheets = q.scope === 'workbook' ? m.sheetOrder() : [q.scope];
  if (sheets.some((id) => m.sheetIndexOf(id) < 0)) return { invalid: EDIT_UNKNOWN_SHEET_TEXT };
  if (m.idProblem) return { blocked: [{ code: 'unsupported', message: m.idProblem, where: [] }] };
  const serial = editSerial.get(m) ?? 0; // applyEdit refuses the plan if the workbook changed while it was planned
  const found = xlsxFindPattern(q);
  if ('invalid' in found) return { invalid: q.regex || q.text ? found.invalid : REPLACE_PATTERN_TEXT };
  const { re, maxCell } = found;
  const stepCells = maxCell < Infinity ? 1 : REPLACE_STEP_CELLS;
  const pattern = q.regex || XLSX_WILDCARD_RE.test(q.text); // it can match a text that does not contain q.text
  for (const id of sheets) {
    if (m.isLazy(id)) return { blocked: [{ code: 'limit', message: 'Replace All is not available for very large sheets yet.', where: [quoteSheetForRef(m.sheetNames()[m.sheetIndexOf(id)])] }] };
  }
  const blocks = new BlockCollector();
  const reasons: BlockReason[] = [];
  const ops: PackageOp[] = [];
  let changed = 0;
  let seen = 0;
  const STOP = new Error('stop');
  for (const id of sheets) {
    const meta = m.sheetMeta(id) as SheetMeta;
    const name = quoteSheetForRef(meta.name);
    const cells: [number, number, string][] = [];
    let rowSeen = -1;
    let rowHidden = false;
    const visit = (r: number, c: number): void => {
      if (r !== rowSeen) {
        rowSeen = r;
        rowHidden = m.filterHidesRow(id, r);
      }
      if (rowHidden) return;
      const st = m.cellState(id, r, c);
      if (!st || (st.value === undefined && st.formula === undefined)) return;
      let subject: string;
      if (st.formula !== undefined) {
        if (q.lookIn !== 'formulas') return;
        subject = `=${displayFormula(st.formula)}`;
      } else {
        const v = st.value as FileValue;
        if (v.t === 'n' && m.numberEditsDifferently(st.numFmt)) {
          // Excel searches the formula-bar text (2024-01-02, 50%), not the serial. A date's text depends on the system's
          // date settings: every date blocks. A percentage ('%' is all that makes the format special) blocks when the
          // query could be in its text (digits . + - E %).
          if (m.numberEditsDifferently(st.numFmt.replace(/%/g, ''))) blocks.add('unsupported', REPLACE_DATE_TEXT, `${name}!${indexToCol(c)}${r + 1}`);
          else if (pattern || /^[0-9.eE+\-%]*$/.test(q.text)) blocks.add('unsupported', REPLACE_PERCENT_TEXT, `${name}!${indexToCol(c)}${r + 1}`);
          return;
        }
        const text = v.t === 'n' ? excelNumberText(v.v) : v.t === 'b' ? (v.v ? 'TRUE' : 'FALSE') : String(v.v);
        if (text === undefined) {
          // Its text has only digits . + - E: a query with another character cannot match it.
          if (pattern || /^[0-9.eE+\-]*$/.test(q.text)) blocks.add('unsupported', 'Replace All cannot read this number the way Excel shows it. Replace it in Excel.', `${name}!${indexToCol(c)}${r + 1}`);
          return;
        }
        subject = text;
      }
      if (subject.length > maxCell) {
        blocks.add('limit', `A value is too long for this ${q.regex ? 'regular expression' : 'search pattern'} (limit ${maxCell} characters). Simplify the pattern or use plain text.`, `${name}!${indexToCol(c)}${r + 1}`);
        return;
      }
      re.lastIndex = 0;
      if (!re.test(subject)) return;
      const where = `${name}!${indexToCol(c)}${r + 1}`;
      // Excel keeps a quote-prefixed text as text ('001' stays text); FileStudio re-reads the new text like typed text.
      let quoted = st.formula === undefined && st.value?.t === 's' ? m.quotePrefixAt(id, r, c) : false;
      re.lastIndex = 0;
      const next = q.regex ? subject.replace(re, i.replace) : subject.replace(re, () => i.replace);
      if (!q.regex && hasLoneSurrogate(next) && !hasLoneSurrogate(subject)) {
        blocks.add('unsupported', 'The wildcard ? would cut an emoji (one character stored as two) in half. Change the search text.', where);
        return;
      }
      if (quoted === undefined) {
        // An edited text that typing would not keep as text was typed with an apostrophe; otherwise it matters only when the new text would change type.
        if (parseCellInput(subject, { numFmt: st.numFmt }).kind !== 'text') quoted = true;
        else if (parseCellInput(next, { numFmt: st.numFmt }).kind === 'text') quoted = false;
        else {
          blocks.add('unsupported', 'FileStudio cannot tell if this text was typed with a leading apostrophe. Replace it in Excel.', where);
          return;
        }
      }
      if (st.formula === undefined && m.isRichTextAt(id, r, c)) {
        blocks.add('unsupported', 'This cell has text with mixed formatting. Replace it in Excel so the formatting is kept.', where);
        return;
      }
      if (next !== subject) cells.push([r, c, quoted && st.numFmt !== '@' ? `'${next}` : next]);
    };
    let stepAt = seen;
    const batch: [number, number][] = [];
    for (let r0 = 0; r0 < meta.rowCount; r0 += REPLACE_STEP_ROWS) {
      try {
        m.forEachExistingCell(id, { r0, c0: 0, r1: Math.min(r0 + REPLACE_STEP_ROWS, meta.rowCount) - 1, c1: meta.colCount - 1 }, (r, c) => {
          if (++seen > maxCells) throw STOP;
          batch.push([r, c]);
        });
      } catch (err) {
        if (err !== STOP) throw err;
        return { blocked: [{ code: 'limit', message: `Replace All is not available for more than ${maxCells.toLocaleString('en-US')} cells yet. Use Replace All in Excel.`, where: [name] }] };
      }
      let done = seen - batch.length;
      for (const [r, c] of batch) {
        visit(r, c);
        if (++done - stepAt >= stepCells) {
          stepAt = done;
          yield;
        }
      }
      batch.length = 0;
      if (r0 % (REPLACE_STEP_ROWS * 64) === 0) yield;
    }
    if (!cells.length) continue;
    yield; // planSetCells below runs as one step
    const plan = planSetCells(m, { kind: 'setCells', sheetId: id, cells });
    if ('invalid' in plan) return plan;
    if ('blocked' in plan) {
      reasons.push(...plan.blocked);
      continue;
    }
    if ('noop' in plan) continue;
    ops.push(...plan.after.ops);
    changed += (plan.after.ops[plan.after.ops.length - 1] as Extract<PackageOp, { kind: 'cells' }>).cells.length;
  }
  if (blocks.any || reasons.length) return { blocked: [...blocks.result(), ...reasons] };
  if (!ops.length) return { noop: true };
  const plan: Edit = {
    id: 0,
    kind: 'replaceAll',
    sheetId: q.scope === 'workbook' ? null : q.scope,
    range: null,
    label: changed === 1 ? 'Replace 1 cell' : `Replace ${changed.toLocaleString('en-US')} cells`,
    structural: false,
    after: { ops },
  };
  plannedAt.set(plan, serial);
  return plan;
}

// ----- paste over filtered rows -----

/** A paste (several cells) that reaches rows a filter hides is refused (contract §5.5; Excel pastes into them too). */
function pasteFilterBlock(m: WorkbookModel, i: Extract<EditIntent, { kind: 'setCells' }>): BlockReason[] | undefined {
  if (!Array.isArray(i.cells) || i.cells.length < 2 || m.sheetIndexOf(i.sheetId) < 0) return undefined;
  const blocks = new BlockCollector();
  const name = quoteSheetForRef(m.sheetNames()[m.sheetIndexOf(i.sheetId)]);
  const seen = new Set<number>();
  for (const entry of i.cells) {
    if (!Array.isArray(entry) || !Number.isInteger(entry[0]) || !Number.isInteger(entry[1]) || entry[0] < 0 || entry[0] >= MAX_ROWS) continue;
    const [r, c] = entry;
    if (seen.has(r * MAX_COLS + c) || !m.filterHidesRow(i.sheetId, r)) continue;
    seen.add(r * MAX_COLS + c);
    blocks.add('unsupported', 'Clear the filter before pasting into this range.', `${name}!${indexToCol(c)}${r + 1}`);
  }
  return blocks.any ? blocks.result() : undefined;
}

// ----- P4 apply / invert -----

/** Meta of a row / column map entry, merged with what edits set (S2a: positions = ids; S2b maps moved ids). */
function withLineProps<T extends RowInfo | ColInfo>(infos: Record<number, T>, props: ReadonlyMap<number, LineProps>, map: IndexMap, defaultPx: number, styleLimit: number): Record<number, T> {
  if (!map.identity) {
    // (S2b) Rows / columns moved: loaded infos are keyed by id (= loaded position); a deleted one is gone.
    const moved: Record<number, T> = {};
    for (const key in infos) {
      const p = map.positionOf(Number(key));
      if (p >= 0) moved[p] = infos[key];
    }
    infos = moved;
  }
  if (!props.size) return infos;
  const sizeKey = map.len === MAX_ROWS ? 'h' : 'w';
  for (const [lineId, p] of props) {
    const id = map.positionOf(lineId);
    if (id < 0) continue;
    const info = { ...infos[id] } as RowInfo & ColInfo;
    if (p.size !== undefined) {
      if (p.size === null || p.size === defaultPx) delete info[sizeKey];
      else info[sizeKey] = p.size;
    }
    if (p.s !== undefined) {
      if (p.s && id < styleLimit) info.s = p.s;
      else delete info.s;
    }
    if (info.h !== undefined || info.w !== undefined || info.hidden || info.s) infos[id] = info as T;
    else delete infos[id];
  }
  return infos;
}

const S2A_EDIT_KINDS: ReadonlySet<string> = new Set([...S2A_KINDS, ...S2B_KINDS]);

/** The sheet list before a sheet operation (order, active sheet). */
function sheetSnapshot(m: WorkbookModel): SheetListSnapshot {
  return { order: m.sheetOrder(), active: m.sheetIdAt(m.getMeta().activeSheet) };
}

/** The change a plan computed for this edit, or the same change computed again now (redo); a refusal now is a bug. */
function changeFor(e: Edit, compute: () => StructureChange | { blocked: BlockReason[] }): StructureChange {
  const planned = plannedChanges.get(e);
  plannedChanges.delete(e);
  const ch = planned ?? compute();
  if ('blocked' in ch) throw new Error(`applyEdit: the edit no longer applies (${ch.blocked[0]?.message ?? ''})`);
  return ch;
}

/** True for the edits applyEdit / invertEdit run through applyP4 / invertP4 (all file operations, not only the last). */
function isP4Edit(e: Edit): boolean {
  return S2A_EDIT_KINDS.has(e.kind) || (e.kind === 'clear' && e.after.ops.some((op) => op.kind !== 'cells' || op.cells.some(([, , p]) => p.styleFrom !== undefined)));
}

const sheetIdOfOp = (op: { sheet: number }): SheetId => `s${op.sheet}`;

/** The display overlay entry of a cell patch that may change only the format (P4), given the cell now and the style `styleFrom` names. */
function overrideOfFormatPatch(m: WorkbookModel, st: CellState, patch: CellPatch, fromStyle: number | undefined, borderOf: (base: number, edges: CellEdges) => number): CellOverride {
  const content = patch.value !== undefined || patch.formula !== undefined;
  let o: CellOverride;
  if (content) {
    o = overrideOfPatch(m, st, { ...patch, style: undefined, styleFrom: undefined, edges: undefined });
    delete o.s;
  } else {
    o = st.override && !isStyleOnly(st.override) ? { ...st.override } : {};
    delete o.s;
  }
  const base = patch.styleFrom === 'default' ? m.defaultXfStyle() : patch.styleFrom ? (fromStyle ?? st.style) : st.style;
  o.s = patch.style?.length ? m.deriveStyle(base, patch.style) : base;
  if (patch.edges) o.s = borderOf(o.s, patch.edges);
  return o;
}

/** Ops that move cells: cell positions of a later op in the same edit depend on them. */
const CELL_MOVING_OP_KINDS: ReadonlySet<string> = new Set(['insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'sheetDelete', 'sheetDuplicate', 'sheetAdd']);

/** Applies a P4 edit (first run records `e.before`, later runs are redo). */
function applyP4(m: WorkbookModel, e: Edit): RowsChange {
  const record = e.before === undefined;
  // The plan (cached change, new ids, cells) read the model as it was: another edit since then makes it stale.
  if (record && plannedAt.has(e) && plannedAt.get(e) !== (editSerial.get(m) ?? 0)) throw new Error('applyEdit: the workbook changed after this edit was planned. Plan it again.');
  // A throw must leave the model as it was: read every cell first (a lazy sheet throws LazyRowError for rows not loaded).
  if (!e.after.ops.some((op) => CELL_MOVING_OP_KINDS.has(op.kind))) {
    for (const op of e.after.ops) {
      if (op.kind !== 'cells') continue;
      const seen = new Set<CellEdges>();
      for (const [r, c, { edges }] of op.cells) {
        if (!m.cellState(sheetIdOfOp(op), r, c)) throw new Error('applyEdit: unknown cell');
        if (!edges || seen.has(edges)) continue;
        seen.add(edges);
        for (const src of Object.values(edges)) if (!m.cellState(sheetIdOfOp(op), src[0], src[1])) throw new Error('applyEdit: unknown cell');
      }
    }
  }
  const cellsBefore: [number, CellOverride | undefined][] = [];
  const props: NonNullable<UndoData['props']> = [];
  const objects: NonNullable<UndoData['objects']> = [];
  let sheets: SheetListSnapshot | undefined;
  const touched = new Set<SheetId>();
  let meta = false;
  const s2b: UndoData = {};
  const maps: NonNullable<UndoData['maps']> = [];
  const structure = S2B_KINDS.has(e.kind) && e.kind !== 'replaceAll';
  for (const op of e.after.ops) {
    switch (op.kind) {
      case 'insertRows':
      case 'deleteRows':
      case 'insertCols':
      case 'deleteCols': {
        const id = sheetIdOfOp(op);
        const view = m.viewOf(id);
        if (!view) throw new Error('applyEdit: unknown sheet');
        const { axis, insert } = axisOfKind(op.kind);
        const ids = axis === 'row' ? e.after.newIds?.rows : e.after.newIds?.cols;
        if (!ids) throw new Error('applyEdit: the edit has no new ids');
        const ch = changeFor(e, () => computeAxis(m, id, axis, op.at, op.count, insert));
        maps.push(...spliceAxis(view, axis, op.at, op.count, insert, ids[0]));
        m.claimIds(id, axis, ids[0] + ids[1]);
        const inverse: RefOp | undefined = e.after.ops.length === 1 ? { kind: 'axis', sheet: m.sheetNames()[m.sheetIndexOf(id)], axis, at: op.at, count: op.count, insert: !insert } : undefined;
        applyStructureChange(m, ch, record ? s2b : undefined, inverse);
        const lineProps = op.kind === 'insertCols' ? m.insertedColProps(id, op.at, op.count) : undefined;
        for (let k = 0; lineProps && k < op.count; k++) {
          if (record) props.push([id, 'col', ids[0] + k, undefined]);
          view.colProps.set(ids[0] + k, lineProps);
        }
        break;
      }
      case 'sort': {
        const id = sheetIdOfOp(op);
        const view = m.viewOf(id);
        if (!view) throw new Error('applyEdit: unknown sheet');
        const byRow = op.byRow.map((r) => r + op.range.r0); // the op holds rows relative to range.r0 (XLSX PATCH stageSort)
        const ch = changeFor(e, () => computeSort(m, id, op.range, byRow));
        const ids = sortedIds(view, op.range, byRow);
        maps.push({ axis: 'content', at: op.range.r0, removed: view.contentMap.splice(op.range.r0, ids.length, [{ ids }]), insertedCount: ids.length });
        applyStructureChange(m, ch, record ? s2b : undefined);
        break;
      }
      case 'sheetRename': {
        const id = sheetIdOfOp(op);
        const from = m.sheetNames()[m.sheetIndexOf(id)];
        const ch = changeFor(e, () => computeRename(m, from, op.name));
        sheets ??= sheetSnapshot(m);
        const prev = m.sheetPropsOf(id);
        if (!sheets.props?.some(([sid]) => sid === id)) (sheets.props ??= []).push([id, prev]);
        m.setSheetProps(id, { ...prev, name: op.name });
        applyStructureChange(m, ch, record ? s2b : undefined);
        break;
      }
      case 'sheetDelete': {
        const id = sheetIdOfOp(op);
        const ch = changeFor(e, () => computeSheetDelete(m, id));
        sheets ??= sheetSnapshot(m);
        m.setSheetOrder(m.sheetOrder().filter((s) => s !== id));
        applyStructureChange(m, ch, record ? s2b : undefined);
        break;
      }
      case 'sheetDuplicate':
        sheets ??= sheetSnapshot(m);
        m.ensureFormulaIndex();
        m.duplicateSheet(`s${op.sheet}`, op.newSheet, op.name, op.index);
        break;
      case 'cells': {
        const id = sheetIdOfOp(op);
        const view = m.viewOf(id);
        if (!view) throw new Error('applyEdit: unknown sheet');
        const done = new Map<number, number>(); // r * MAX_COLS + c -> style index this op gave it
        const writes: [number, number, CellOverride][] = [];
        // The lines are read before the writes below: as they were before this operation.
        const bordered = new Map<CellEdges, Map<number, number>>();
        const borderOf = (base: number, edges: CellEdges): number => {
          let byBase = bordered.get(edges);
          if (!byBase) bordered.set(edges, (byBase = new Map()));
          let s = byBase.get(base);
          if (s === undefined) {
            const lines = Object.fromEntries(Object.entries(edges).map(([line, src]) => [line, m.borderLineOf(id, ...src)?.edge]));
            byBase.set(base, (s = m.styleWithBorder(base, lines)));
          }
          return s;
        };
        for (const [r, c, patch] of op.cells) {
          const st = m.cellState(id, r, c);
          if (!st) throw new Error('applyEdit: unknown cell');
          let from: number | undefined;
          if (Array.isArray(patch.styleFrom)) {
            const [fr, fc] = patch.styleFrom;
            from = done.get(fr * MAX_COLS + fc) ?? m.cellState(id, fr, fc)?.style;
          }
          const o = patch.styleFrom !== undefined || patch.edges || (patch.style?.length && patch.value === undefined && patch.formula === undefined) ? overrideOfFormatPatch(m, st, patch, from, borderOf) : overrideOfPatch(m, st, patch);
          done.set(r * MAX_COLS + c, o.s ?? st.style);
          writes.push([st.rowId, st.colId, o]);
        }
        for (const [rowId, colId, o] of writes) {
          // Replace All changes several sheets: its overlay entries are kept with their sheet.
          if (record && e.kind === 'replaceAll') (s2b.overs ??= []).push([id, cellKey(rowId, colId), view.over.get(cellKey(rowId, colId))]);
          else if (record) cellsBefore.push([cellKey(rowId, colId), view.over.get(cellKey(rowId, colId))]);
          setOverride(view, rowId, colId, o);
        }
        touched.add(id);
        break;
      }
      case 'merge':
      case 'unmerge': {
        const id = sheetIdOfOp(op);
        const view = m.viewOf(id);
        if (!view) throw new Error('applyEdit: unknown sheet');
        if (record && !objects.some(([sid]) => sid === id)) objects.push([id, { merges: view.objects.merges?.slice() }]);
        const now = m.mergesOf(id);
        m.setMerges(id, op.kind === 'merge' ? [...now, op.range] : now.filter((g) => !sameRange(g, op.range)));
        touched.add(id);
        meta = true;
        break;
      }
      case 'rowProps':
      case 'colProps': {
        const id = sheetIdOfOp(op);
        const view = m.viewOf(id);
        if (!view) throw new Error('applyEdit: unknown sheet');
        const row = op.kind === 'rowProps';
        const map = row ? view.rowMap : view.colMap;
        const store = row ? view.rowProps : view.colProps;
        const lines = row ? (op as Extract<PackageOp, { kind: 'rowProps' }>).rows : (op as Extract<PackageOp, { kind: 'colProps' }>).cols;
        const size = row ? (op as Extract<PackageOp, { kind: 'rowProps' }>).height : (op as Extract<PackageOp, { kind: 'colProps' }>).width;
        for (const n of lines) {
          const lineId = map.get(n);
          const prev = store.get(lineId);
          if (record) props.push([id, row ? 'row' : 'col', lineId, prev]);
          const next: LineProps = { ...prev };
          if (size !== undefined) next.size = size === null ? null : row ? ptToPx(size) : widthToPx(size);
          if (op.style?.length) next.s = m.deriveStyle(m.lineStyleOf(id, row ? 'row' : 'col', lineId) ?? 0, op.style);
          store.set(lineId, next);
        }
        touched.add(id);
        meta = true;
        break;
      }
      case 'sheetAdd':
        sheets ??= sheetSnapshot(m);
        m.addSheet(op.sheet, op.name, op.index);
        meta = true;
        break;
      case 'sheetMove': {
        sheets ??= sheetSnapshot(m);
        const order = m.sheetOrder().filter((s) => s !== sheetIdOfOp(op));
        order.splice(op.index, 0, sheetIdOfOp(op));
        m.setSheetOrder(order);
        meta = true;
        break;
      }
      case 'sheetState':
      case 'tabColor': {
        const id = sheetIdOfOp(op);
        const prev = m.sheetPropsOf(id);
        sheets ??= sheetSnapshot(m);
        if (!sheets.props?.some(([sid]) => sid === id)) (sheets.props ??= []).push([id, prev]);
        m.setSheetProps(id, op.kind === 'sheetState' ? { ...prev, state: op.state } : { ...prev, tabColor: op.argb === null ? null : argbToHex(op.argb) });
        meta = true;
        break;
      }
      default:
        throw new Error(`applyEdit: unsupported operation '${(op as PackageOp).kind}'`);
    }
  }
  if (structure) {
    for (const id of m.sheetOrder()) touched.add(id);
    meta = true;
  }
  if (record) {
    const before: UndoData = {};
    if (cellsBefore.length) before.cells = cellsBefore;
    if (props.length) before.props = props;
    if (objects.length || s2b.objects?.length) before.objects = [...objects, ...(s2b.objects ?? [])];
    if (sheets) before.sheets = sheets;
    if (maps.length) before.maps = maps;
    if (s2b.formulas?.length) before.formulas = s2b.formulas;
    if (s2b.formulaShift) before.formulaShift = s2b.formulaShift;
    if (s2b.overs?.length) before.overs = s2b.overs;
    if (s2b.names) before.names = s2b.names;
    e.before = before;
  } else if (e.before) {
    // Redo: the maps hold other piece objects now; undo must put those back.
    if (maps.length) e.before.maps = maps;
  }
  return p4Change(m, e, touched, meta);
}

/** Takes an applied P4 edit back from `e.before`, in the reverse order of applyP4. */
function invertP4(m: WorkbookModel, e: Edit): RowsChange {
  const b = e.before;
  if (!b) throw new Error('invertEdit: the edit was never applied');
  const touched = new Set<SheetId>();
  let meta = false;
  // (S2b) In the reverse order of applyP4: names, objects, overlay entries, formula entries, maps, then the sheet list.
  if (b.names) m.setDefinedNames(b.names.prev);
  for (let k = (b.objects ?? []).length - 1; k >= 0; k--) {
    const [id, prev] = (b.objects ?? [])[k];
    m.setObjects(id, prev);
    touched.add(id);
    meta = true;
  }
  for (let k = (b.overs ?? []).length - 1; k >= 0; k--) {
    const [id, key, prev] = (b.overs ?? [])[k];
    m.setOverrideById(id, key, prev);
    touched.add(id);
  }
  if (b.formulaShift) {
    const op = b.formulaShift;
    const names = m.sheetNames();
    for (const id of m.sheetOrder()) {
      const host = names[m.sheetIndexOf(id)];
      const next: [number, string][] = [];
      m.forEachFormula(id, (key, _rowId, _colId, text, o) => {
        if (o) return;
        const res = rewriteFormula(text, op, { sheet: host, r: 0, c: 0 });
        if (!isShiftBlock(res) && res.changed) next.push([key, res.text]);
      });
      for (const [key, text] of next) m.setFormulaEntry(id, key, text);
    }
  }
  for (let k = (b.formulas ?? []).length - 1; k >= 0; k--) {
    const [id, key, prev] = (b.formulas ?? [])[k];
    m.setFormulaEntry(id, key, prev);
  }
  if (b.maps?.length) {
    const view = e.sheetId ? m.viewOf(e.sheetId) : undefined;
    if (!view) throw new Error('invertEdit: unknown sheet');
    for (let k = b.maps.length - 1; k >= 0; k--) {
      const { axis, at, removed, insertedCount } = b.maps[k];
      (axis === 'rows' ? view.rowMap : axis === 'content' ? view.contentMap : view.colMap).splice(at, insertedCount, removed);
    }
  }
  if (b.sheets) {
    m.setSheetOrder(b.sheets.order, b.sheets.active);
    for (const [id, prev] of b.sheets.props ?? []) m.setSheetProps(id, prev);
    meta = true;
  }
  for (let k = (b.props ?? []).length - 1; k >= 0; k--) {
    const [id, axis, lineId, prev] = (b.props ?? [])[k];
    const view = m.viewOf(id);
    if (!view) throw new Error('invertEdit: unknown sheet');
    const store = axis === 'row' ? view.rowProps : view.colProps;
    if (prev === undefined) store.delete(lineId);
    else store.set(lineId, prev);
    touched.add(id);
    meta = true;
  }
  const cells = b.cells ?? [];
  if (cells.length) {
    const id = e.after.ops.find((op) => op.kind === 'cells')?.sheet;
    const view = id === undefined ? undefined : m.viewOf(`s${id}`);
    if (!view) throw new Error('invertEdit: unknown sheet');
    for (let k = cells.length - 1; k >= 0; k--) {
      const [key, prev] = cells[k];
      const rowId = Math.floor(key / CELL_KEY_COLS);
      setOverride(view, rowId, key - rowId * CELL_KEY_COLS, prev);
    }
    touched.add(view.id);
  }
  return p4Change(m, e, touched, meta);
}

function p4Change(m: WorkbookModel, e: Edit, touched: Set<SheetId>, meta: boolean): RowsChange {
  if (S2B_KINDS.has(e.kind) && e.kind !== 'replaceAll') {
    for (const id of m.sheetOrder()) touched.add(id);
    meta = true;
  }
  m.dropListCaches();
  for (const id of touched) {
    if (meta) m.refreshSheet(id);
    else if (m.updateExtent(id)) meta = true;
  }
  return { sheetId: e.sheetId, rows: e.range ? [e.range.r0, e.range.r1 + 1] : undefined, structural: e.structural, meta };
}

// ===== SELECTION STATS =====

/** One cell's part in the stats: undefined = empty, null = not numeric, 'error' = an error value, number = numeric. */
type StatValue = number | null | undefined | 'error';

/** An ExcelJS error value ({ error: '#N/A' }), e.g. a formula's cached result. */
function isErrorValue(value: unknown): boolean {
  return typeof value === 'object' && value !== null && (value as { error?: unknown }).error !== undefined;
}

/** Aggregates Count / Sum / Average / Min / Max with a work cap (a capped result says so: `partial`). */
class StatsAccumulator {
  /** Number format of the selection's first numeric cell (set by the caller); Sum / Average / Min / Max are shown in it. */
  numFmt: string | undefined;
  private count = 0;
  private numCount = 0;
  private errors = 0;
  private sum = 0;
  private min = Infinity;
  private max = -Infinity;
  private work = 0;
  private stopped = false;

  /** Counts one visited cell slot; false once the cap is exceeded (the result is then partial). */
  tick(): boolean {
    if (++this.work <= STATS_CELL_CAP) return true;
    this.stopped = true;
    return false;
  }

  get hasNumbers(): boolean {
    return this.numCount > 0;
  }

  /** undefined = empty (ignored), null = non-empty but not numeric, 'error' = an error value, number = numeric. */
  add(value: StatValue): void {
    if (value === undefined) return;
    this.count++;
    if (value === null) return;
    if (value === 'error') {
      this.errors++;
      return;
    }
    this.numCount++;
    this.sum += value;
    if (value < this.min) this.min = value;
    if (value > this.max) this.max = value;
  }

  /** `format` (workbooks): formats a value in `numFmt` for SelectionStats.text. */
  result(format?: (fmt: string, value: number) => string): SelectionStats {
    const out: SelectionStats = { count: this.count, numCount: this.numCount, sum: this.sum };
    if (this.numCount) {
      out.avg = this.sum / this.numCount;
      out.min = this.min;
      out.max = this.max;
      const fmt = this.numFmt;
      if (format && fmt !== undefined && fmt !== 'General') {
        try {
          // Without the layout the grid uses: the padding of '_)' / '* ' formats is not wanted in the status bar.
          const text = (value: number): string => format(fmt, value).trim();
          out.text = { sum: text(this.sum), avg: text(out.avg), min: text(this.min), max: text(this.max) };
        } catch {
          // The numbers are still shown, in the viewer's own format.
        }
      }
    }
    if (this.errors) {
      out.errors = this.errors;
    }
    if (this.stopped) {
      out.partial = true;
      out.scanned = STATS_CELL_CAP;
    }
    return out;
  }
}

/**
 * Visits the union of `ranges` row by row as merged column spans, so overlapping
 * ranges are counted once. Ranges are clamped to [0, rowLimit) x [0, colLimit).
 * `visit` returns false to stop.
 */
function forEachRangeRow(ranges: readonly Range[] | undefined, rowLimit: number, colLimit: number, visit: (r: number, c0: number, c1: number) => boolean): void {
  const clean: Range[] = [];
  for (const g of ranges ?? []) {
    if (!g || ![g.r0, g.r1, g.c0, g.c1].every((n) => typeof n === 'number' && Number.isFinite(n))) {
      continue;
    }
    const r0 = Math.max(0, Math.floor(Math.min(g.r0, g.r1)));
    const r1 = Math.min(rowLimit - 1, Math.floor(Math.max(g.r0, g.r1)));
    const c0 = Math.max(0, Math.floor(Math.min(g.c0, g.c1)));
    const c1 = Math.min(colLimit - 1, Math.floor(Math.max(g.c0, g.c1)));
    if (r0 <= r1 && c0 <= c1) {
      clean.push({ r0, c0, r1, c1 });
    }
  }
  if (!clean.length) {
    return;
  }
  // Split the rows into bands where the set of covering ranges is constant.
  const cuts = [...new Set(clean.flatMap((g) => [g.r0, g.r1 + 1]))].sort((a, b) => a - b);
  for (let i = 0; i < cuts.length - 1; i++) {
    const top = cuts[i];
    const bottom = cuts[i + 1] - 1;
    const spans = clean
      .filter((g) => g.r0 <= top && g.r1 >= bottom)
      .map((g) => [g.c0, g.c1] as [number, number])
      .sort((a, b) => a[0] - b[0]);
    if (!spans.length) {
      continue;
    }
    const merged: [number, number][] = [];
    for (const span of spans) {
      const last = merged[merged.length - 1];
      if (last && span[0] <= last[1] + 1) {
        last[1] = Math.max(last[1], span[1]);
      } else {
        merged.push([span[0], span[1]]);
      }
    }
    for (let r = top; r <= bottom; r++) {
      for (const [c0, c1] of merged) {
        if (!visit(r, c0, c1)) {
          return;
        }
      }
    }
  }
}

// ===== CSV =====

/**
 * How the source quoted fields that did not need quoting: minimal quoting, or
 * one of the common "quote everything / every non-empty / every non-numeric
 * field" styles. Detected from the first records.
 */
type QuotePolicy = 'minimal' | 'all' | 'nonEmpty' | 'nonNumeric';

/**
 * What serializeCsv needs to reproduce the source byte for byte: the quoting
 * policy, plus the original text of every record that the policy does not
 * reproduce (e.g. one field quoted only because it has padding spaces). Raw
 * texts are keyed on the row array, so inserted / deleted rows do not shift
 * them, and are only used while they still decode to the row's current fields.
 */
interface CsvSource {
  policy: QuotePolicy;
  raw?: WeakMap<string[], string>;
}

/** Keyed on both the parsed model and its rows array (edits may copy one or the other). */
const csvSources = new WeakMap<object, CsvSource>();
const CSV_DELIMITERS = [',', ';', '\t', '|'];
/** Tie-break order when several delimiters split the sample equally well. */
const CSV_DELIMITER_PRIORITY = ['\t', ';', '|', ','];
const CSV_SCAN_LIMIT = 1 << 20;
const CSV_SAMPLE_RECORDS = 200;
const CSV_POLICY_SAMPLE_ROWS = 200;
const QUOTE_POLICIES: readonly QuotePolicy[] = ['minimal', 'all', 'nonNumeric', 'nonEmpty'];
const NUMERIC_TEXT_RE = /^[ \t]*[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?[ \t]*$/;
const GROUPED_NUMBER_RE = /^[ \t]*[-+]?\d{1,3}(?:,\d{3})+(?:\.\d+)?[ \t]*$/;
/**
 * Numbers in ';'-separated text, which comes from decimal-comma locales (Excel's list separator is ';' there): ','
 * is the decimal point and '.' groups thousands, for the whole file ('1.234,56', '999,00', '1.000' = 1000). A '.'
 * that is not a thousands group ('1.5') is text, as in those locales.
 */
const DECIMAL_COMMA_RE = /^[ \t]*[-+]?(?:\d+(?:,\d*)?|,\d+)(?:[eE][-+]?\d+)?[ \t]*$/;
const DOT_GROUPED_NUMBER_RE = /^[ \t]*[-+]?\d{1,3}(?:\.\d{3})+(?:,\d+)?[ \t]*$/;
const DECIMAL_COMMA_PERCENT_RE = /^[ \t]*[-+]?(?:\d+(?:,\d*)?|,\d+)%[ \t]*$/;
const PERCENT_TEXT_RE = /^[ \t]*[-+]?(?:\d+\.?\d*|\.\d+)%[ \t]*$/;
/**
 * Excel's delimiter directive: a first line 'sep=' + one character (any case, spaces around it and surrounding quotes
 * allowed, also as the whole file), checked against Excel 16. Group 1 = the delimiter; Excel skips spaces after '='
 * ('sep= ;' is ';'), and a space ('sep= ') hides the line but is not used as the delimiter.
 */
const CSV_SEP_LINE_RE = /^[ \t]*"?sep= *([^\r\n])"?[ \t]*(?:\r\n|\n|\r|$)/i;

/**
 * Parses CSV/TSV text with papaparse (Excel's rules where papaparse reads
 * malformed quoting differently, see readCsvRecords). Detects BOM, delimiter
 * (Excel's 'sep=' first line, else , ; tab |), dominant line ending and
 * trailing newline so serializeCsv can reproduce the file. `delimiter` fixes
 * the delimiter (PSV: '|'); a 'sep=' line is then still not a row.
 *
 * `delimiter: ' '` with `collapseSpaces` reads space-separated text like
 * Excel's "treat consecutive delimiters as one" (checked against Excel 16
 * OpenText): a run of spaces is one separator, spaces after the last field
 * are not a field, tabs are field text, and fields may be quoted (CSV rules:
 * `""` is an empty field, `"New York"` keeps its space). Two deliberate
 * differences from Excel's text import: spaces before the first field are not
 * an empty first field (right-aligned columns stay aligned), and a quoted
 * field may span lines like in Excel's CSV reader (so serializeCsv output
 * always reads back).
 *
 * `forView` skips what only serializeCsv needs (the quoting policy and the
 * original text of records it does not reproduce): a read-only view of a big
 * file parses faster.
 */
export function parseCsv(text: string, opts?: { delimiter?: string; collapseSpaces?: boolean; forView?: boolean }): CsvModel {
  let body = text;
  let hasBom = false;
  if (body.charCodeAt(0) === 0xfeff) {
    hasBom = true;
    body = body.slice(1);
  }
  // Excel's 'sep=;' first line names the delimiter and is not data (see CSV_SEP_LINE_RE).
  const sep = CSV_SEP_LINE_RE.exec(body);
  if (sep) {
    body = body.slice(sep[0].length);
  }
  const collapse = opts?.delimiter === ' ' && !!opts.collapseSpaces;
  const scan = scanCsv(body, collapse);
  const delimiter = opts?.delimiter || (sep?.[1] !== ' ' && sep?.[1]) || scan.delimiter;
  const newline = scan.newline;
  // Whether the last record is terminated by a line break (decided after parsing: an
  // unterminated quote can swallow the final line break into the last field).
  let trailingNewline = false;
  if (hasOtherLineBreaks(body, newline)) {
    // papaparse splits records on a single newline sequence: unify the stray ones first.
    body = unifyCsvNewlines(body, delimiter, newline);
  }
  let rows: string[][] = [];
  /** Offset just past each record (including its line break). */
  let ends: number[] = [];
  if (body.length) {
    ({ rows, ends } = readCsvRecords(body, delimiter, newline, collapse));
    const last = rows[rows.length - 1];
    if ((body.endsWith('\n') || body.endsWith('\r')) && last && last.length === 1 && last[0] === '') {
      rows.pop(); // the final line break reads as an empty record
      ends.pop();
      trailingNewline = true;
    }
  }
  const model: CsvModel = { delimiter, newline, hasBom, rows, trailingNewline };
  if (collapse) {
    model.collapseSpaces = true;
  }
  if (sep) {
    model.sepLine = sep[0];
  }
  const source = opts?.forView ? undefined : describeCsvSource(model, body, ends);
  if (source) {
    csvSources.set(model, source);
    csvSources.set(rows, source);
  }
  return model;
}

/** CsvModel -> text, keeping delimiter, BOM, newline style, quoting style and trailing newline. */
export function serializeCsv(model: CsvModel): string {
  const source = csvSources.get(model) ?? csvSources.get(model.rows);
  const policy = source?.policy ?? 'minimal';
  const delimiter = model.delimiter || ',';
  const collapse = delimiter === ' ' && !!model.collapseSpaces;
  const newline = model.newline || '\n';
  const lines = new Array<string>(model.rows.length);
  for (let i = 0; i < model.rows.length; i++) {
    const row = model.rows[i] ?? [];
    const raw = source?.raw?.get(row);
    lines[i] =
      raw !== undefined && rawRecordMatches(raw, row, delimiter, newline, collapse) ? raw : serializeCsvRow(row, delimiter, policy, collapse);
  }
  let out = (model.sepLine ?? '') + lines.join(newline);
  if (model.trailingNewline && model.rows.length) {
    out += newline;
  }
  return model.hasBom ? `\uFEFF${out}` : out;
}

/**
 * Delimiter of a .ssv file, from the first MB / 200 non-blank records: ';' when
 * semicolons split the sample consistently, else ' ' (space-separated: parse
 * with `collapseSpaces`). Consistently = most records hold the same number of
 * them (the rule parseCsv uses for .csv), or, in a ragged file, most records
 * hold some while runs of spaces do not split the records consistently.
 * Semicolons inside quoted fields do not count; a quote opens a field at the
 * start of a record or after ';' or a space. An empty sample is space-separated.
 */
export function detectSsvDelimiter(text: string): ';' | ' ' {
  const limit = Math.min(text.length, CSV_SCAN_LIMIT);
  /** Per sample record: ';' count, and separators when runs of spaces separate. */
  const semicolons: number[] = [];
  const spaceRuns: number[] = [];
  let semi = 0;
  let fields = 0;
  let inField = false;
  let inQuotes = false;
  let fieldStart = true;
  const endRecord = (): void => {
    if (fields && semicolons.length < CSV_SAMPLE_RECORDS) {
      semicolons.push(semi);
      spaceRuns.push(fields - 1);
    }
    semi = 0;
    fields = 0;
    inField = false;
    fieldStart = true;
  };
  for (let i = text.charCodeAt(0) === 0xfeff ? 1 : 0; i < limit && semicolons.length < CSV_SAMPLE_RECORDS; i++) {
    const ch = text.charCodeAt(i);
    if (inQuotes) {
      if (ch === 34) {
        if (text.charCodeAt(i + 1) === 34) i++;
        else inQuotes = false;
      }
      continue;
    }
    if (ch === 13 || ch === 10) {
      endRecord(); // the LF of a CRLF ends an empty record, which is not sampled
      continue;
    }
    if (ch === 32) {
      inField = false;
      fieldStart = true;
      continue;
    }
    if (!inField) {
      fields++;
      inField = true;
    }
    if (ch === 34 && fieldStart) {
      inQuotes = true;
    } else if (ch === 59) {
      semi++;
    }
    fieldStart = ch === 59;
  }
  endRecord();
  const records = semicolons.length;
  if (!records) {
    return ' ';
  }
  const required = requiredConsistency(records);
  if (splitConsistency(semicolons) >= required) {
    return ';';
  }
  const withSemicolons = semicolons.reduce((sum, n) => sum + (n > 0 ? 1 : 0), 0);
  return withSemicolons / records >= required && splitConsistency(spaceRuns) < required ? ';' : ' ';
}

function papaOptions(delimiter: string, newline: string): Papa.ParseConfig<string[]> {
  return {
    delimiter,
    newline: newline as '\r\n' | '\n' | '\r',
    quoteChar: '"',
    escapeChar: '"',
    header: false,
    dynamicTyping: false,
    skipEmptyLines: false,
  };
}

/** One record; space-separated (`collapse`) records use single spaces and a lone empty field is a blank line. */
function serializeCsvRow(row: readonly string[], delimiter: string, policy: QuotePolicy, collapse = false): string {
  if (collapse && row.length <= 1 && !row[0]) {
    return '';
  }
  let line = '';
  for (let j = 0; j < row.length; j++) {
    if (j) line += delimiter;
    line += quoteCsvField(row[j] ?? '', delimiter, policy, collapse);
  }
  return line;
}

/**
 * Quotes a field when it contains the delimiter, a quote, CR or LF (or when the policy asks). Space-separated
 * (`collapse`) text also quotes empty fields: unquoted, they would vanish into the run of spaces.
 */
function quoteCsvField(field: string, delimiter: string, policy: QuotePolicy, collapse = false): string {
  let quote =
    field.includes(delimiter) || field.includes('"') || field.includes('\n') || field.includes('\r') || (collapse && field === '');
  if (!quote && policy !== 'minimal') {
    quote = policy === 'all' || (policy === 'nonEmpty' ? field !== '' : !NUMERIC_TEXT_RE.test(field));
  }
  return quote ? `"${field.replace(/"/g, '""')}"` : field;
}

/**
 * Picks the quoting policy that reproduces most of the first records (minimal on
 * ties) and remembers the original text of every record it does not reproduce
 * (in space-separated text also every record aligned with extra spaces).
 * Returns undefined when plain minimal quoting reproduces the whole file.
 */
function describeCsvSource(model: CsvModel, body: string, ends: readonly number[]): CsvSource | undefined {
  const { rows, delimiter, newline } = model;
  const collapse = !!model.collapseSpaces;
  if (!rows.length || (!collapse && !body.includes('"'))) {
    return undefined; // nothing is quoted: minimal quoting reproduces every record
  }
  const lastIndex = rows.length - 1;
  const recordStart = (i: number): number => (i ? ends[i - 1] : 0);
  /** End of record i without its line break (every record but an unterminated last one has one). */
  const recordEnd = (i: number): number => {
    const start = recordStart(i);
    const end = ends[i];
    const terminated = i < lastIndex || model.trailingNewline;
    return terminated && end - newline.length >= start && body.startsWith(newline, end - newline.length) ? end - newline.length : end;
  };
  /** Compares without slicing: does `text` equal the source text of record i? */
  const reproduces = (i: number, text: string): boolean => {
    const start = recordStart(i);
    return recordEnd(i) - start === text.length && body.startsWith(text, start);
  };
  let policy: QuotePolicy = 'minimal';
  let best = -1;
  const sample = Math.min(rows.length, CSV_POLICY_SAMPLE_ROWS);
  for (const candidate of QUOTE_POLICIES) {
    let matches = 0;
    for (let i = 0; i < sample; i++) {
      if (reproduces(i, serializeCsvRow(rows[i], delimiter, candidate, collapse))) matches++;
    }
    if (matches > best) {
      best = matches;
      policy = candidate;
    }
    if (matches === sample) break;
  }
  let raw: WeakMap<string[], string> | undefined;
  for (let i = 0; i < rows.length; i++) {
    if (!reproduces(i, serializeCsvRow(rows[i], delimiter, policy, collapse))) {
      (raw ??= new WeakMap()).set(rows[i], body.slice(recordStart(i), recordEnd(i)));
    }
  }
  return policy === 'minimal' && !raw ? undefined : { policy, raw };
}

/** Does the original record text still decode to exactly these fields? */
function rawRecordMatches(raw: string, row: readonly string[], delimiter: string, newline: string, collapse: boolean): boolean {
  if (raw === '') {
    return row.length === 1 && row[0] === '';
  }
  const parsed = readCsvRecords(raw, delimiter, newline, collapse).rows;
  const fields = parsed.length === 1 ? parsed[0] : undefined;
  return !!fields && fields.length === row.length && fields.every((value, j) => value === row[j]);
}

/**
 * CSV text -> records, plus the offset just past each record (including its
 * line break). papaparse reads well-formed text; text papaparse reads unlike
 * Excel (see readsUnlikeExcel) and space-separated text go through
 * readCsvLikeExcel.
 */
function readCsvRecords(text: string, delimiter: string, newline: string, collapse: boolean): { rows: string[][]; ends: number[] } {
  if (collapse || readsUnlikeExcel(text, delimiter)) {
    return readCsvLikeExcel(text, delimiter, newline, collapse);
  }
  const rows: string[][] = [];
  const ends: number[] = [];
  Papa.parse<string[]>(text, {
    ...papaOptions(delimiter, newline),
    step: (result) => {
      rows.push(result.data);
      ends.push(result.meta.cursor);
    },
  });
  return { rows, ends };
}

/**
 * True when papaparse would read the text unlike Excel: a closing quote followed
 * by more text before the delimiter (`"12" monitor`, `"Smith" ,`) - papaparse
 * swallows the rest of the FILE into that field, or trims the spaces -; a quote
 * that never closes (papaparse keeps its '""' escapes); a leading byte-order mark
 * (one more than the stripped one: papaparse drops it, Excel keeps it in A1).
 * Unquoted line breaks are all `newline` here (see unifyCsvNewlines).
 */
function readsUnlikeExcel(text: string, delimiter: string): boolean {
  if (text.charCodeAt(0) === 0xfeff) {
    return true;
  }
  // Jumps from quote to quote: outside quoted fields every delimiter / line break is
  // a real one, so a quote opens a field exactly when one of them precedes it.
  for (let i = text.indexOf('"'); i >= 0; i = text.indexOf('"', i + 1)) {
    const prev = text.charCodeAt(i - 1);
    if (i && prev !== 13 && prev !== 10 && !text.startsWith(delimiter, i - delimiter.length)) {
      continue; // a quote inside unquoted text is a plain character (for both)
    }
    let close = text.indexOf('"', i + 1);
    while (close >= 0 && text.charCodeAt(close + 1) === 34) {
      close = text.indexOf('"', close + 2);
    }
    if (close < 0) {
      return true;
    }
    const next = text.charCodeAt(close + 1);
    if (close + 1 < text.length && next !== 13 && next !== 10 && !text.startsWith(delimiter, close + 1)) {
      return true;
    }
    i = close;
  }
  return false;
}

/**
 * Excel's CSV rules (checked against Excel 16): a field is quoted only when it
 * starts with '"'; inside, '""' is a quote and the next lone '"' ends the
 * quoting; any text after it up to the delimiter is kept as-is (`"12" monitor`
 * -> 12 monitor, `"b"c"d"` -> bc"d"); a quote that never closes takes the rest
 * of the text, line breaks included. Unquoted line breaks are all `newline`.
 * With `collapse` (space-separated, delimiter ' ') a run of spaces is one
 * separator and spaces at the start / end of a record separate nothing: a
 * blank or all-space record is one empty field, like an empty line.
 */
function readCsvLikeExcel(text: string, delimiter: string, newline: string, collapse = false): { rows: string[][]; ends: number[] } {
  const rows: string[][] = [];
  const ends: number[] = [];
  const n = text.length;
  const d0 = delimiter.charCodeAt(0);
  const skipSpaces = (from: number): number => {
    while (text.charCodeAt(from) === 32) from++;
    return from;
  };
  let fields: string[] = [];
  let i = collapse ? skipSpaces(0) : 0;
  for (;;) {
    let value = '';
    let j = i;
    if (text.charCodeAt(i) === 34) {
      let from = i + 1;
      for (;;) {
        const q = text.indexOf('"', from);
        if (q < 0) {
          value += text.slice(from);
          j = n;
          break;
        }
        value += text.slice(from, q);
        if (text.charCodeAt(q + 1) === 34) {
          value += '"';
          from = q + 2;
          continue;
        }
        j = q + 1;
        break;
      }
    }
    let k = j;
    for (; k < n; k++) {
      const ch = text.charCodeAt(k);
      if (ch === 13 || ch === 10 || (ch === d0 && text.startsWith(delimiter, k))) break;
    }
    fields.push(j === k ? value : value + text.slice(j, k));
    if (k < n && text.charCodeAt(k) !== 13 && text.charCodeAt(k) !== 10) {
      if (!collapse) {
        i = k + delimiter.length; // next field of the same record
        continue;
      }
      k = skipSpaces(k);
      if (k < n && text.charCodeAt(k) !== 13 && text.charCodeAt(k) !== 10) {
        i = k; // next field after the run of spaces
        continue;
      }
    }
    const end = k < n ? k + (text.startsWith(newline, k) ? newline.length : 1) : n;
    rows.push(fields);
    ends.push(end);
    if (end >= n) {
      if (k < n) {
        rows.push(['']); // like papaparse: a final line break is followed by an empty record
        ends.push(n);
      }
      break;
    }
    fields = [];
    i = collapse ? skipSpaces(end) : end;
  }
  return { rows, ends };
}

/**
 * One pass over the first MB: line-ending counts and per-record delimiter counts
 * (outside quotes). The delimiter is the candidate that splits the most records
 * consistently into >= 2 fields; ties prefer tab, ';', '|', then ','. With
 * `spaceSeparated` a quote opens a field after a space instead (only the line
 * endings are wanted then).
 */
function scanCsv(text: string, spaceSeparated = false): { delimiter: string; newline: string } {
  const limit = Math.min(text.length, CSV_SCAN_LIMIT);
  const codes = CSV_DELIMITERS.map((d) => d.charCodeAt(0));
  const perRecord: number[][] = CSV_DELIMITERS.map(() => []);
  let current = CSV_DELIMITERS.map(() => 0);
  let crlf = 0;
  let lf = 0;
  let cr = 0;
  let inQuotes = false;
  let fieldStart = true;
  let recordHasContent = false;
  const endRecord = (): void => {
    if (recordHasContent && perRecord[0].length < CSV_SAMPLE_RECORDS) {
      current.forEach((n, k) => perRecord[k].push(n));
    }
    current = CSV_DELIMITERS.map(() => 0);
    recordHasContent = false;
    fieldStart = true;
  };
  for (let i = 0; i < limit; i++) {
    const ch = text.charCodeAt(i);
    if (inQuotes) {
      if (ch === 34) {
        if (text.charCodeAt(i + 1) === 34) i++;
        else inQuotes = false;
      }
      continue;
    }
    if (ch === 13 || ch === 10) {
      if (ch === 13 && text.charCodeAt(i + 1) === 10) {
        crlf++;
        i++;
      } else if (ch === 10) {
        lf++;
      } else {
        cr++;
      }
      endRecord();
      continue;
    }
    recordHasContent = true;
    if (ch === 34 && fieldStart) {
      inQuotes = true;
      fieldStart = false;
      continue;
    }
    const k = codes.indexOf(ch);
    if (k >= 0) {
      current[k]++;
    }
    fieldStart = spaceSeparated ? ch === 32 : k >= 0;
  }
  endRecord();

  let newline = '\n';
  if (crlf >= lf && crlf >= cr && crlf > 0) newline = '\r\n';
  else if (lf >= cr && lf > 0) newline = '\n';
  else if (cr > 0) newline = '\r';

  let best: { delimiter: string; score: number } | undefined;
  for (const delimiter of CSV_DELIMITER_PRIORITY) {
    const counts = perRecord[CSV_DELIMITERS.indexOf(delimiter)];
    const consistency = splitConsistency(counts);
    if (counts.length && consistency >= requiredConsistency(counts.length) && (!best || consistency > best.score + 1e-9)) {
      best = { delimiter, score: consistency };
    }
  }
  return { delimiter: best?.delimiter ?? ',', newline };
}

/**
 * How consistently a delimiter splits sample records, from its count in each:
 * the share of records holding its most common non-zero count (0 when no
 * record holds it).
 */
function splitConsistency(counts: readonly number[]): number {
  const freq = new Map<number, number>();
  for (const n of counts) freq.set(n, (freq.get(n) ?? 0) + 1);
  let modeFreq = 0;
  for (const [n, f] of freq) {
    if (n > 0 && f > modeFreq) modeFreq = f;
  }
  return counts.length ? modeFreq / counts.length : 0;
}

/** The splitConsistency a delimiter needs over `records` sample records (all of them for one or two). */
function requiredConsistency(records: number): number {
  return records <= 2 ? 1 : 0.8;
}

/** Cheap native check: does the text contain line breaks other than `newline` (quoted or not)? */
function hasOtherLineBreaks(text: string, newline: string): boolean {
  if (newline === '\r\n') {
    return /(?:^|[^\r])\n|\r(?!\n)/.test(text);
  }
  return newline === '\n' ? text.includes('\r') : text.includes('\n');
}

/**
 * Rewrites every unquoted line break (CRLF, LF or CR) to `newline`. Line breaks
 * inside quoted fields are part of the value and are left untouched. Used for
 * files with mixed line endings, which then serialize with the dominant one.
 */
function unifyCsvNewlines(text: string, delimiter: string, newline: string): string {
  const parts: string[] = [];
  let start = 0;
  let inQuotes = false;
  let fieldStart = true;
  for (let i = 0; i < text.length; i++) {
    const ch = text.charCodeAt(i);
    if (inQuotes) {
      if (ch === 34) {
        if (text.charCodeAt(i + 1) === 34) i++;
        else inQuotes = false;
      }
      continue;
    }
    if (ch === 13 || ch === 10) {
      parts.push(text.slice(start, i), newline);
      if (ch === 13 && text.charCodeAt(i + 1) === 10) i++;
      start = i + 1;
      fieldStart = true;
      continue;
    }
    if (ch === 34 && fieldStart) {
      inQuotes = true;
      fieldStart = false;
      continue;
    }
    fieldStart = delimiter !== '' && text.startsWith(delimiter, i);
    if (fieldStart) i += delimiter.length - 1;
  }
  parts.push(text.slice(start));
  return parts.join('');
}

/** Numeric value of numeric-looking CSV text (Excel-like), else undefined. */
function csvNumber(text: string, delimiter: string): number | undefined {
  if (!text || text.length > 64) {
    return undefined;
  }
  const first = text.charCodeAt(0);
  if (!((first >= 48 && first <= 57) || first === 45 || first === 43 || first === 46 || first === 32 || first === 9)) {
    return undefined;
  }
  let value: number | undefined;
  if (delimiter === ';') {
    // decimal comma, '.' thousands groups (see DECIMAL_COMMA_RE)
    if (DECIMAL_COMMA_RE.test(text) || DOT_GROUPED_NUMBER_RE.test(text)) {
      value = Number(text.trim().replace(/\./g, '').replace(',', '.'));
    } else if (DECIMAL_COMMA_PERCENT_RE.test(text)) {
      value = Number(text.trim().slice(0, -1).replace(',', '.')) / 100;
    }
  } else if (NUMERIC_TEXT_RE.test(text)) {
    value = Number(text.trim());
  } else if (PERCENT_TEXT_RE.test(text)) {
    value = Number(text.trim().slice(0, -1)) / 100;
  } else if (GROUPED_NUMBER_RE.test(text)) {
    value = Number(text.trim().replace(/,/g, ''));
  }
  return value !== undefined && Number.isFinite(value) ? value : undefined;
}

/**
 * The sheet name Excel 16 gives a CSV file: its base name without the extension, '[' and ']' (not allowed in sheet
 * names) turned into '(' and ')', cut to 31 characters (never inside a surrogate pair).
 */
function csvSheetName(fileName: string): string {
  const base = fileName.replace(/^.*[\\/]/, '').replace(/\.[^.]*$/, '').replace(/\[/g, '(').replace(/\]/g, ')');
  const cut = base.length > SHEET_NAME_MAX && /[\uD800-\uDBFF]/.test(base[SHEET_NAME_MAX - 1]) ? SHEET_NAME_MAX - 1 : SHEET_NAME_MAX;
  return base.slice(0, cut) || 'Sheet1';
}

/**
 * CSV rows as a one-sheet grid. All cells are text, except numeric-looking
 * fields which are numbers (v) that keep their original text (w). With
 * `hasHeader` the first row stays text and is frozen. Column widths are sized
 * to the content of the first rows.
 */
export class CsvGridModel implements GridSource {
  readonly csv: CsvModel;
  readonly fileName: string;
  readonly hasHeader: boolean;
  private readonly meta: WorkbookMeta;

  constructor(csv: CsvModel, fileName: string, hasHeader = false) {
    this.csv = csv;
    this.fileName = fileName;
    this.hasHeader = hasHeader;
    const rows = csv.rows;
    let colCount = 0;
    for (const row of rows) {
      if (row.length > colCount) colCount = row.length;
    }
    // Blank lines (records with no text) at the end are not part of the used range, like Excel.
    let usedRows = rows.length;
    while (usedRows > 0 && rows[usedRows - 1].every((field) => !field)) usedRows--;
    const sheet: SheetMeta = {
      index: 0,
      name: csvSheetName(fileName),
      state: 'visible',
      rowCount: Math.max(1, usedRows),
      colCount: Math.max(1, colCount),
      defaultColWidth: DEFAULT_COL_WIDTH_PX,
      defaultRowHeight: ptToPx(DEFAULT_ROW_HEIGHT_PT),
      cols: csvColumnWidths(rows, colCount),
      rows: {},
      merges: [],
      frozen: { rows: hasHeader && usedRows > 1 ? 1 : 0, cols: 0 },
      showGridLines: true,
      zoom: 100,
      conditionalFormats: [],
      images: [],
    };
    this.meta = { sheets: [sheet], styles: [{}], activeSheet: 0, defaultFont: { name: 'Calibri', size: 11 }, date1904: false };
  }

  getMeta(): WorkbookMeta {
    return this.meta;
  }

  getRows(sheet: number, start: number, end: number, c0?: number, c1?: number): { rows: RowData[]; styles: [number, CellStyle][] } {
    const out: RowData[] = [];
    if (sheet !== 0) {
      return { rows: out, styles: [] };
    }
    const rows = this.csv.rows;
    const hi = Math.min(Math.floor(end) || 0, rows.length);
    const [colLo, colHi] = columnWindow(c0, c1);
    for (let r = Math.max(0, Math.floor(start) || 0); r < hi; r++) {
      const row = rows[r];
      if (!row) continue;
      const cells: CellData[] = [];
      const header = this.hasHeader && r === 0;
      const last = Math.min(row.length - 1, colHi);
      for (let c = colLo; c <= last; c++) {
        const text = row[c];
        if (text === undefined || text === null || text === '') continue;
        const n = header ? undefined : csvNumber(text, this.csv.delimiter);
        cells.push(n === undefined ? { c, t: 's', v: text, w: text } : { c, t: 'n', v: n, w: text });
      }
      if (cells.length) out.push({ r, cells });
    }
    return { rows: out, styles: [] };
  }

  getStats(sheet: number, ranges: Range[]): SelectionStats {
    const acc = new StatsAccumulator();
    if (sheet !== 0) {
      return acc.result();
    }
    const rows = this.csv.rows;
    // Every column the grid shows (a CSV file may be wider than Excel's 16,384 columns).
    forEachRangeRow(ranges, rows.length, this.meta.sheets[0].colCount, (r, c0, c1) => {
      const row = rows[r];
      if (!row) return true;
      const header = this.hasHeader && r === 0;
      const hi = Math.min(c1, row.length - 1);
      for (let c = c0; c <= hi; c++) {
        if (!acc.tick()) return false;
        const text = row[c];
        if (text === undefined || text === null || text === '') continue;
        const n = header ? undefined : csvNumber(text, this.csv.delimiter);
        acc.add(n === undefined ? null : n);
      }
      return true;
    });
    return acc.result();
  }
}

/**
 * Column widths from the first rows' content (px, default width when narrower). Calibri 11 digits are about 7.43 px
 * (MDW is 7): half a pixel of margin per character keeps long numbers (IDs) from turning into 1.23457E+13.
 */
function csvColumnWidths(rows: readonly string[][], colCount: number): Record<number, ColInfo> {
  const longest = new Array<number>(colCount).fill(0);
  const sample = Math.min(rows.length, 1000);
  for (let r = 0; r < sample; r++) {
    const row = rows[r];
    for (let c = 0; c < row.length; c++) {
      const text = row[c] ?? '';
      const nl = text.indexOf('\n');
      const len = Math.min(nl >= 0 ? nl : text.length, 60);
      if (len > longest[c]) longest[c] = len;
    }
  }
  const out: Record<number, ColInfo> = {};
  longest.forEach((len, c) => {
    const px = Math.min(480, Math.ceil(len * (MDW + 0.5) + 10));
    if (px > DEFAULT_COL_WIDTH_PX) out[c] = { w: px };
  });
  return out;
}

// ----- CSV EDITS -----
//
// (v0.2.0) Minimal text edits for an open CSV / TSV / PSV / SSV TextDocument (contract §2.4 + §8.3; port of the
// fuzz-tested s2-protocol prototype). The TextDocument is the source of truth: every planner returns sorted,
// non-overlapping CsvTextEdits for ONE WorkspaceEdit (= one undo step), and records that do not change keep their
// bytes. Offsets are UTF-16 code units of document.getText(): VS Code has already removed one BOM and unified the line
// breaks (the index still reads CRLF, CR and LF, so it never needs unifyCsvNewlines). Fields are read with
// readCsvLikeExcel's rules, so decodeCsvRecord(text, idx, r) equals parseCsv(text, { forView: true }).rows[r] for the
// pinned delimiter. Values are written exactly as typed (no type parsing: '=1+1' stays text); line breaks inside a
// value are written as the document EOL.

/** Record offsets of a delimited text. Only the first `count` entries of the three arrays are used. */
export interface CsvIndex {                       // offsets into document.getText() (after BOM; no newline unification)
  start: Int32Array; contentEnd: Int32Array; end: Int32Array;   // per record: first char, end of fields, end incl. line break
  count: number; sepLine: boolean; trailingNewline: boolean; unclosedQuoteRecord: number;   // -1 = none
  delimiter: string; collapse: boolean;           // pinned (collapse = runs of spaces, SSV)
}
export interface CsvTextEdit { start: number; end: number; text: string }  // one TextEdit; never splits CRLF / surrogates
/** An edit that must not run (contract §8.5). `message` is the full user text; nothing was changed. */
export class CsvEditBlocked extends Error {
  constructor(readonly code: 'unclosedQuote' | 'spaceColumns' | 'tooLarge' | 'sepLine' | 'bom', msg: string) {
    super(msg);
    this.name = 'CsvEditBlocked';
  }
}
/** How new values are quoted (csvQuotePolicy). Recompute it after the delimiter is re-pinned. */
export interface CsvQuotePolicy {
  /** True when value `v` written into column `c` gets quotes. */
  quote(c: number, v: string): boolean;
}

/** VS Code passes text documents to extensions only up to 50 MB of UTF-16 code units (VP EXTENSION_SYNC_LIMIT). */
const CSV_EDIT_MAX_CHARS = 50 * 1024 * 1024;
/** More changed records than this become one replace from the first to the last changed record (D-032). */
const CSV_EDIT_JOIN_RECORDS = 2000;
/** csvQuotePolicy reads the quoting of the first records only. */
const CSV_QUOTE_SAMPLE_RECORDS = 200;
/**
 * The number class of csvQuotePolicy: '.' or ',' decimals. A ';' file from a decimal-comma locale writes '1,5'; the
 * dot-only rule of serializeCsv's 'nonNumeric' policy (NUMERIC_TEXT_RE) would call it text and quote it.
 */
const CSV_NUMBER_CLASS_RE = /^[ \t]*[-+]?(?:\d+[.,]?\d*|[.,]\d+)(?:[eE][-+]?\d+)?[ \t]*$/;
/** Find & Replace limits (D-047). */
const CSV_FIND_MAX_LENGTH = 1000;
/** Replace All with a regular expression stops (and changes nothing) after this long. */
const CSV_REPLACE_BUDGET_MS = 10_000;
const CSV_TOO_LARGE_TEXT = 'This change would make the file larger than 50 MB (the extension limit).';
const CSV_SPACE_COLUMNS_TEXT = 'Columns cannot be inserted or deleted in a space-separated file.';

/** Raw span of one field: [s, e) in the text; `quoted` = it starts with '"'. */
interface CsvFieldSpan {
  s: number;
  e: number;
  quoted: boolean;
}

/** Offset of the first record: after a BOM still in the text (a file with two BOMs) and Excel's 'sep=' line. */
function csvBodyStart(text: string): number {
  const p = text.charCodeAt(0) === 0xfeff ? 1 : 0;
  const sep = CSV_SEP_LINE_RE.exec(p ? text.slice(p) : text);
  return p + (sep ? sep[0].length : 0);
}

/**
 * Reads one record from `i` (a record start) with readCsvLikeExcel's field rules and returns where its fields end
 * (before the line break; space-separated: after trailing spaces). `state.unclosed` is set when a quote never closes
 * (the record then runs to the end of the text). With `fields`, the raw span of every field is collected.
 */
function scanCsvRecord(text: string, i: number, delimiter: string, collapse: boolean, state: { unclosed: boolean }, fields?: CsvFieldSpan[]): number {
  const n = text.length;
  const d0 = delimiter.charCodeAt(0);
  const dl = delimiter.length;
  if (collapse) while (text.charCodeAt(i) === 32) i++;
  for (;;) {
    const s = i;
    let j = i;
    let quoted = false;
    if (text.charCodeAt(i) === 34) {
      quoted = true;
      let from = i + 1;
      for (;;) {
        const q = text.indexOf('"', from);
        if (q < 0) {
          j = n;
          state.unclosed = true;
          break;
        }
        if (text.charCodeAt(q + 1) === 34) {
          from = q + 2;
          continue;
        }
        j = q + 1;
        break;
      }
    }
    let k = j;
    for (; k < n; k++) {
      const ch = text.charCodeAt(k);
      if (ch === 13 || ch === 10 || (ch === d0 && (dl === 1 || text.startsWith(delimiter, k)))) break;
    }
    fields?.push({ s, e: k, quoted });
    if (k >= n) return k;
    const ch = text.charCodeAt(k);
    if (ch === 13 || ch === 10) return k;
    if (!collapse) {
      i = k + dl;
      continue;
    }
    let m = k;
    while (text.charCodeAt(m) === 32) m++;
    if (m < n && text.charCodeAt(m) !== 13 && text.charCodeAt(m) !== 10) {
      i = m;
      continue;
    }
    return m; // spaces after the last field separate nothing
  }
}

/** End of the record whose fields end at `k`: after its line break (CRLF, CR or LF), or the end of the text. */
function csvRecordEnd(text: string, k: number): number {
  if (k >= text.length) return text.length;
  return k + (text.charCodeAt(k) === 13 && text.charCodeAt(k + 1) === 10 ? 2 : 1);
}

/** Growable Int32Array triple for the record offsets. */
class CsvIndexBuilder {
  start: Int32Array;
  contentEnd: Int32Array;
  end: Int32Array;
  count = 0;
  constructor(capacity: number) {
    const cap = Math.max(1024, capacity);
    this.start = new Int32Array(cap);
    this.contentEnd = new Int32Array(cap);
    this.end = new Int32Array(cap);
  }
  private reserve(count: number): void {
    if (count <= this.start.length) return;
    const size = Math.max(count, this.start.length * 2);
    const grow = (a: Int32Array): Int32Array => {
      const b = new Int32Array(size);
      b.set(a.subarray(0, this.count));
      return b;
    };
    this.start = grow(this.start);
    this.contentEnd = grow(this.contentEnd);
    this.end = grow(this.end);
  }
  push(s: number, k: number, e: number): void {
    this.reserve(this.count + 1);
    this.start[this.count] = s;
    this.contentEnd[this.count] = k;
    this.end[this.count] = e;
    this.count++;
  }
  /** Appends records [from, to) of `idx` with every offset moved by `delta`, in bulk (448k records on 48 MB). */
  copy(idx: CsvIndex, from: number, to: number, delta: number): void {
    const n = to - from;
    if (n <= 0) return;
    this.reserve(this.count + n);
    const at = this.count;
    for (const [dst, src] of [[this.start, idx.start], [this.contentEnd, idx.contentEnd], [this.end, idx.end]]) {
      if (delta === 0) dst.set(src.subarray(from, to), at);
      else for (let i = 0; i < n; i++) dst[at + i] = src[from + i] + delta;
    }
    this.count += n;
  }
}

/**
 * Record index of a delimited text (document.getText()) for the pinned `delimiter` (' ' with `collapse` = runs of
 * spaces, SSV). Records cover the text after the BOM / 'sep=' line exactly; a final line break ends the last record
 * (`trailingNewline`), it does not start an empty one (as parseCsv). About 112 ms on 48 MB.
 */
export function indexCsv(text: string, delimiter: string, collapse: boolean): CsvIndex {
  const n = text.length;
  const bodyStart = csvBodyStart(text);
  const out = new CsvIndexBuilder(1024);
  const state = { unclosed: false };
  let unclosedQuoteRecord = -1;
  let trailingNewline = false;
  for (let i = bodyStart; i < n; ) {
    state.unclosed = false;
    const k = scanCsvRecord(text, i, delimiter, collapse, state);
    if (state.unclosed && unclosedQuoteRecord < 0) unclosedQuoteRecord = out.count;
    const e = csvRecordEnd(text, k);
    out.push(i, k, e);
    if (e >= n) {
      trailingNewline = k < n;
      break;
    }
    i = e;
  }
  return {
    start: out.start,
    contentEnd: out.contentEnd,
    end: out.end,
    count: out.count,
    sepLine: bodyStart > (text.charCodeAt(0) === 0xfeff ? 1 : 0),
    trailingNewline,
    unclosedQuoteRecord,
    delimiter,
    collapse,
  };
}

function csvFieldSpans(text: string, idx: CsvIndex, r: number): CsvFieldSpan[] {
  const fields: CsvFieldSpan[] = [];
  scanCsvRecord(text, idx.start[r], idx.delimiter, idx.collapse, { unclosed: false }, fields);
  return fields;
}

/** Field value: a quoted field loses its quotes ('""' = '"'); text after the closing quote is kept (Excel). */
function decodeCsvField(text: string, f: CsvFieldSpan): string {
  if (!f.quoted) return text.slice(f.s, f.e);
  let value = '';
  let from = f.s + 1;
  for (;;) {
    const q = text.indexOf('"', from);
    if (q < 0 || q >= f.e) return value + text.slice(from, f.e);
    value += text.slice(from, q);
    if (q + 1 < f.e && text.charCodeAt(q + 1) === 34) {
      value += '"';
      from = q + 2;
      continue;
    }
    return value + text.slice(q + 1, f.e);
  }
}

/** The field values of record r (= the view's row r). */
export function decodeCsvRecord(text: string, idx: CsvIndex, r: number): string[] {
  return csvFieldSpans(text, idx, r).map((f) => decodeCsvField(text, f));
}

/** A blank record: one empty field (an empty line; space-separated also an all-space line, or `""`). */
function csvBlankFields(text: string, fields: readonly CsvFieldSpan[]): boolean {
  return fields.length === 1 && decodeCsvField(text, fields[0]) === '';
}

function csvNeedsQuotes(v: string, idx: CsvIndex): boolean {
  return (
    v.includes(idx.delimiter) || v.includes('"') || v.includes('\n') || v.includes('\r') ||
    (idx.collapse && (v === '' || v.includes(' ') || v.includes('\t'))) ||
    v.endsWith(' ') || v.endsWith('\t') // files.trimTrailingWhitespace would cut it on save (a quoted value ends with a quote)
  );
}

function csvValueClass(v: string): 'empty' | 'num' | 'text' {
  return v === '' ? 'empty' : CSV_NUMBER_CLASS_RE.test(v) ? 'num' : 'text';
}

/**
 * The file's quoting style from its first 200 records: per (column, empty/number/text) class, then per class (at
 * least 3 fields decide; a tie or less = unquoted). A value is always quoted when it must be: the delimiter, '"' or a
 * line break inside (space-separated: also empty, space or tab).
 */
export function csvQuotePolicy(text: string, idx: CsvIndex): CsvQuotePolicy {
  const counts = new Map<string, { q: number; u: number }>();
  const add = (key: string, quoted: boolean): void => {
    let s = counts.get(key);
    if (!s) counts.set(key, (s = { q: 0, u: 0 }));
    if (quoted) s.q++;
    else s.u++;
  };
  const sample = Math.min(idx.count, CSV_QUOTE_SAMPLE_RECORDS);
  let oneColumn = true;
  for (let r = 0; r < sample; r++) {
    const fields = csvFieldSpans(text, idx, r);
    if (fields.length > 1) oneColumn = false;
    if (fields.length === 1 && fields[0].s === fields[0].e) continue; // an empty line says nothing
    fields.forEach((f, c) => {
      const v = decodeCsvField(text, f);
      if (csvNeedsQuotes(v, idx)) return; // quoted because it must be: says nothing about the style
      const cls = csvValueClass(v);
      add(`${c}:${cls}`, f.quoted);
      add(cls, f.quoted);
    });
  }
  const decide = (s: { q: number; u: number } | undefined): boolean | undefined => (s && s.q + s.u >= 3 ? s.q > s.u : undefined);
  return {
    quote(c: number, v: string): boolean {
      if (csvNeedsQuotes(v, idx)) return true;
      // no columns yet: the delimiter is detected again on the next change or open, so any candidate must be quoted
      if (oneColumn && !idx.collapse && /[,;\t|]/.test(v)) return true;
      const cls = csvValueClass(v);
      return decide(counts.get(`${c}:${cls}`)) ?? decide(counts.get(cls)) ?? false;
    },
  };
}

function encodeCsvField(v: string, c: number, policy: CsvQuotePolicy): string {
  return policy.quote(c, v) ? `"${v.replace(/"/g, '""')}"` : v;
}

/** True when offset k of s lies inside a CRLF or a surrogate pair. */
function csvSplitsPair(s: string, k: number): boolean {
  if (k <= 0 || k >= s.length) return false;
  const a = s.charCodeAt(k - 1);
  const b = s.charCodeAt(k);
  return (a === 13 && b === 10) || (a >= 0xd800 && a <= 0xdbff && b >= 0xdc00 && b <= 0xdfff);
}

/**
 * Shrinks the replace of text[start, end) by `insert` to the part that really changes (common prefix and suffix
 * kept). The result never starts or ends inside a CRLF or a surrogate pair (old or new text). null = no change.
 */
export function trimEdit(text: string, start: number, end: number, insert: string): CsvTextEdit | null {
  const oldLen = end - start;
  const max = Math.min(oldLen, insert.length);
  let a = 0;
  while (a < max && text.charCodeAt(start + a) === insert.charCodeAt(a)) a++;
  if (a === oldLen && a === insert.length) return null;
  while (a > 0 && (csvSplitsPair(text, start + a) || csvSplitsPair(insert, a))) a--;
  let b = 0;
  while (b < max - a && text.charCodeAt(end - 1 - b) === insert.charCodeAt(insert.length - 1 - b)) b++;
  while (b > 0 && (csvSplitsPair(text, end - b) || csvSplitsPair(insert, insert.length - b))) b--;
  return { start: start + a, end: end - b, text: insert.slice(a, insert.length - b) };
}

function csvTooLarge(): CsvEditBlocked {
  return new CsvEditBlocked('tooLarge', CSV_TOO_LARGE_TEXT);
}

/** Throws `tooLarge` when the text would grow past the extension limit (checked before big strings are built). */
function csvCheckGrowth(textLength: number, extra: number): void {
  if (textLength + extra > CSV_EDIT_MAX_CHARS) throw csvTooLarge();
}

/** Most columns a column edit may reach (Excel has 16,384): bounds the padding / insert work of one small message. */
const CSV_MAX_COLUMNS = 100000;
/** A column from an intent: like csvIndexArg, and not past CSV_MAX_COLUMNS. */
function csvColumnArg(x: number): number {
  if (csvIndexArg(x) > CSV_MAX_COLUMNS) throw csvTooLarge();
  return x;
}

/** A row / column / count from an intent: a non-negative safe integer (parseWebviewMessage checked it already). */
function csvIndexArg(x: number): number {
  if (!Number.isSafeInteger(x) || x < 0) throw new Error(`CSV edit: invalid row, column or count (${String(x)})`);
  return x;
}

function csvEolValue(v: string, eol: string): string {
  return v.includes('\r') || v.includes('\n') ? v.replace(/\r\n|\r|\n/g, eol) : v;
}

/** Sorts and merges edits that touch (same point / adjacent), so a WorkspaceEdit never gets two inserts at one place. */
function mergeTouchingEdits(edits: CsvTextEdit[]): CsvTextEdit[] {
  edits.sort((a, b) => a.start - b.start || a.end - b.end);
  const out: CsvTextEdit[] = [];
  for (const e of edits) {
    const last = out[out.length - 1];
    if (last && e.start <= last.end) {
      if (e.start < last.end) throw new Error('CSV edit planner: overlapping edits');
      last.text += e.text;
      last.end = e.end;
    } else {
      out.push({ ...e });
    }
  }
  return out;
}

/** More than CSV_EDIT_JOIN_RECORDS edits (sorted) -> one replace that keeps the untouched text between them. */
function joinCsvEdits(text: string, edits: CsvTextEdit[]): CsvTextEdit[] {
  if (edits.length <= CSV_EDIT_JOIN_RECORDS) return edits;
  const parts: string[] = [];
  for (let k = 0; k < edits.length; k++) {
    if (k) parts.push(text.slice(edits[k - 1].end, edits[k].start));
    parts.push(edits[k].text);
  }
  return [{ start: edits[0].start, end: edits[edits.length - 1].end, text: parts.join('') }];
}

/**
 * The edit of record r with `vals` (column -> new value, line breaks already in the document EOL) spliced in: only
 * changed fields are rewritten (neighbours keep their quoting); a column past the record end pads this record only;
 * '' on a missing field is a no-op. null = nothing changes.
 */
function csvRecordEdit(
  text: string,
  idx: CsvIndex,
  policy: CsvQuotePolicy,
  r: number,
  fields: readonly CsvFieldSpan[],
  vals: ReadonlyMap<number, string>,
): CsvTextEdit | null {
  const sep = idx.delimiter;
  const contentEnd = idx.contentEnd[r];
  const emptyLine = fields.length === 1 && fields[0].s === fields[0].e;
  let n = fields.length;
  let out = '';
  let pos = idx.start[r];
  let changed = false;
  for (const [c, v] of [...vals].sort((a, b) => a[0] - b[0])) {
    if (c < n) {
      if (decodeCsvField(text, fields[c]) === v) continue;
      out += text.slice(pos, fields[c].s) + encodeCsvField(v, c, policy);
      pos = fields[c].e;
      changed = true;
    } else if (v !== '') {
      // past the record end (ragged): pad this record only
      csvCheckGrowth(text.length, (c - n) * sep.length);
      if (pos < contentEnd) {
        out += text.slice(pos, contentEnd);
        pos = contentEnd;
      }
      // space-separated: the empty field of a blank line must become "" or it would vanish into the spaces
      if (idx.collapse && emptyLine && n === 1 && !changed) out += encodeCsvField('', 0, policy);
      for (let x = n; x < c; x++) out += sep + encodeCsvField('', x, policy);
      out += sep + encodeCsvField(v, c, policy);
      n = c + 1;
      changed = true;
    }
  }
  if (!changed) return null;
  out += text.slice(pos, contentEnd);
  // the last record cannot be empty without a final line break (it would vanish): write it as ""
  if (out === '' && r === idx.count - 1 && !idx.trailingNewline) out = '""';
  return trimEdit(text, idx.start[r], contentEnd, out);
}

/** One empty record as wide as `width` (space-separated, one column: an empty line). */
function csvBlankRecord(width: number, policy: CsvQuotePolicy, idx: CsvIndex): string {
  if (idx.collapse && width <= 1) return '';
  const parts: string[] = [];
  for (let c = 0; c < Math.max(1, width); c++) parts.push(encodeCsvField('', c, policy));
  return parts.join(idx.delimiter);
}

/** Number of fields of the header record (1 for an empty text). */
function csvHeaderWidth(text: string, idx: CsvIndex): number {
  return idx.count ? csvFieldSpans(text, idx, 0).length : 1;
}

/**
 * Records below the data (`rows` sorted, all >= idx.count): new records are as wide as the header (wider when a value
 * is further right), gaps become empty records, and the file keeps its "final line break or not".
 */
function csvAppendEdit(
  text: string,
  idx: CsvIndex,
  policy: CsvQuotePolicy,
  eol: string,
  rows: readonly number[],
  byRow: ReadonlyMap<number, ReadonlyMap<number, string>>,
): CsvTextEdit {
  const width = csvHeaderWidth(text, idx);
  const sep = idx.delimiter;
  const blank = csvBlankRecord(width, policy, idx) + eol;
  csvCheckGrowth(text.length, (rows[rows.length - 1] - idx.count) * blank.length);
  let s = '';
  let next = idx.count;
  for (const r of rows) {
    if (r > next) s += blank.repeat(r - next);
    const vals = byRow.get(r) ?? new Map<number, string>();
    let maxC = width - 1;
    for (const [c, v] of vals) if (v !== '' && c > maxC) maxC = c;
    csvCheckGrowth(text.length + s.length, maxC * sep.length);
    const parts: string[] = [];
    for (let c = 0; c <= maxC; c++) parts.push(encodeCsvField(vals.get(c) ?? '', c, policy));
    s += parts.join(sep) + eol;
    next = r + 1;
  }
  const at = text.length;
  const body = s.slice(0, s.length - eol.length);
  if (!idx.count) {
    // only a BOM / 'sep=' line before: a 'sep=' line without its line break would swallow the first record
    const last = text.charCodeAt(at - 1);
    const needsBreak = idx.sepLine && last !== 10 && last !== 13;
    return { start: at, end: at, text: (needsBreak ? eol : '') + body };
  }
  return { start: at, end: at, text: idx.trailingNewline ? s : eol + body };
}

function planCsvSetCells(
  text: string,
  idx: CsvIndex,
  policy: CsvQuotePolicy,
  eol: string,
  cells: readonly (readonly [number, number, string])[],
): CsvTextEdit[] {
  const byRow = new Map<number, Map<number, string>>();
  for (const [r, c, v] of cells) {
    if (typeof v !== 'string') throw new Error('CSV edit: a cell value is not text');
    let m = byRow.get(csvIndexArg(r));
    if (!m) byRow.set(r, (m = new Map()));
    m.set(csvColumnArg(c), csvEolValue(v, eol)); // the last value for a cell wins
  }
  const edits: CsvTextEdit[] = [];
  const appended: number[] = [];
  for (const [r, vals] of byRow) {
    if (r >= idx.count) {
      // rows below the data: only a value makes a record ('' there is a no-op)
      for (const v of vals.values()) {
        if (v !== '') {
          appended.push(r);
          break;
        }
      }
      continue;
    }
    const e = csvRecordEdit(text, idx, policy, r, csvFieldSpans(text, idx, r), vals);
    if (e) edits.push(e);
  }
  if (appended.length) edits.push(csvAppendEdit(text, idx, policy, eol, appended.sort((a, b) => a - b), byRow));
  return joinCsvEdits(text, mergeTouchingEdits(edits));
}

/** Clear contents: existing non-empty fields inside the ranges become ''. Rows / columns past the data are no-ops. */
function planCsvClear(text: string, idx: CsvIndex, policy: CsvQuotePolicy, ranges: readonly Range[]): CsvTextEdit[] {
  const rects = ranges.map((g) => ({
    r0: Math.min(csvIndexArg(g.r0), csvIndexArg(g.r1)),
    r1: Math.max(g.r0, g.r1),
    c0: Math.min(csvIndexArg(g.c0), csvIndexArg(g.c1)),
    c1: Math.max(g.c0, g.c1),
  }));
  // union of the row spans, clamped to the records
  const spans = rects
    .map((g) => [g.r0, Math.min(g.r1, idx.count - 1)] as [number, number])
    .filter(([a, b]) => a <= b)
    .sort((x, y) => x[0] - y[0]);
  const merged: [number, number][] = [];
  for (const [a, b] of spans) {
    const last = merged[merged.length - 1];
    if (last && a <= last[1] + 1) last[1] = Math.max(last[1], b);
    else merged.push([a, b]);
  }
  const edits: CsvTextEdit[] = [];
  for (const [a, b] of merged) {
    for (let r = a; r <= b; r++) {
      const fields = csvFieldSpans(text, idx, r);
      let vals: Map<number, string> | undefined;
      for (const g of rects) {
        if (r < g.r0 || r > g.r1) continue;
        const hi = Math.min(g.c1, fields.length - 1);
        for (let c = g.c0; c <= hi; c++) if (decodeCsvField(text, fields[c]) !== '') (vals ??= new Map()).set(c, '');
      }
      const e = vals && csvRecordEdit(text, idx, policy, r, fields, vals);
      if (e) edits.push(e);
    }
  }
  return joinCsvEdits(text, edits);
}

/** Empty records (as wide as the header) before record `at`. Rows below the data are virtual: nothing to insert. */
function planCsvInsertRows(text: string, idx: CsvIndex, policy: CsvQuotePolicy, eol: string, at: number, count: number): CsvTextEdit[] {
  if (!count || at >= idx.count) return [];
  const one = csvBlankRecord(csvHeaderWidth(text, idx), policy, idx) + eol;
  csvCheckGrowth(text.length, count * one.length);
  return [{ start: idx.start[at], end: idx.start[at], text: one.repeat(count) }];
}

/** Removes records [at, at + count) with their line breaks; the "no final line break" state is kept when possible. */
function planCsvDeleteRows(idx: CsvIndex, at: number, count: number): CsvTextEdit[] {
  const last = Math.min(idx.count, at + count) - 1;
  if (!count || at > last) return [];
  if (last === idx.count - 1 && !idx.trailingNewline) {
    if (at === 0) return [{ start: idx.start[0], end: idx.end[last], text: '' }];
    // also drop the line break before them, unless the new last record would then be empty (it would vanish:
    // the file then keeps that line break, so it ends with one)
    if (idx.contentEnd[at - 1] > idx.start[at - 1]) return [{ start: idx.contentEnd[at - 1], end: idx.end[last], text: '' }];
  }
  return [{ start: idx.start[at], end: idx.end[last], text: '' }];
}

/**
 * Rebuilds the span from the first to the last changed record as ONE replace (whole-file operations, D-032):
 * `fn` returns a record's new text or null (unchanged); untouched records and line breaks in between are kept.
 */
function csvPerRecord(text: string, idx: CsvIndex, fn: (r: number) => string | null): CsvTextEdit[] {
  let first = -1;
  let last = -1;
  let size = text.length;
  const pieces: string[] = [];
  for (let r = 0; r < idx.count; r++) {
    let rec = fn(r);
    if (rec === null) continue;
    if (rec === '' && r === idx.count - 1 && !idx.trailingNewline) rec = '""'; // see csvRecordEdit
    size += rec.length - (idx.contentEnd[r] - idx.start[r]);
    if (size > CSV_EDIT_MAX_CHARS) throw csvTooLarge();
    if (first < 0) first = r;
    else pieces.push(text.slice(idx.contentEnd[last], idx.start[r]));
    pieces.push(rec);
    last = r;
  }
  if (first < 0) return [];
  const e = trimEdit(text, idx.start[first], idx.contentEnd[last], pieces.join(''));
  return e ? [e] : [];
}

/** Empty columns before column `at` in every record that reaches it (shorter and blank records stay as they are). */
function planCsvInsertCols(text: string, idx: CsvIndex, policy: CsvQuotePolicy, at: number, count: number): CsvTextEdit[] {
  if (idx.collapse) throw new CsvEditBlocked('spaceColumns', CSV_SPACE_COLUMNS_TEXT);
  if (!count) return [];
  if (at + count > CSV_MAX_COLUMNS) throw csvTooLarge();
  csvCheckGrowth(text.length, count * idx.delimiter.length * Math.max(idx.count, 1)); // by multiplication, before any string is built
  let ins = '';
  for (let k = 0; k < count; k++) ins += encodeCsvField('', at + k, policy) + idx.delimiter;
  return csvPerRecord(text, idx, (r) => {
    const fields = csvFieldSpans(text, idx, r);
    if (fields.length <= at || csvBlankFields(text, fields)) return null;
    return text.slice(idx.start[r], fields[at].s) + ins + text.slice(fields[at].s, idx.contentEnd[r]);
  });
}

/**
 * Removes columns [at, at + count) from every record that has them (a record that loses all becomes blank). A blank
 * record (an empty line or `""`) stays as it is: its value does not change.
 */
function planCsvDeleteCols(text: string, idx: CsvIndex, at: number, count: number): CsvTextEdit[] {
  if (idx.collapse) throw new CsvEditBlocked('spaceColumns', CSV_SPACE_COLUMNS_TEXT);
  if (!count) return [];
  return csvPerRecord(text, idx, (r) => {
    const fields = csvFieldSpans(text, idx, r);
    const n = fields.length;
    if (n <= at || csvBlankFields(text, fields)) return null;
    const stop = at + count;
    const s0 = idx.start[r];
    if (stop < n) return text.slice(s0, fields[at].s) + text.slice(fields[stop].s, idx.contentEnd[r]);
    if (at > 0) return text.slice(s0, fields[at - 1].e) + text.slice(fields[n - 1].e, idx.contentEnd[r]);
    return '';
  });
}

/**
 * Sorts whole records by column `key` (D-034): record 0 (the header) and the 'sep=' line never move (the range is
 * clamped to start at row 2; `header` = the range's first row is a header too), trailing blank records are not
 * sorted, and records move as raw slices (byte-identical). Numbers (as the grid reads them) before text (case-
 * insensitive), blank keys last in both orders; stable.
 */
function planCsvSort(text: string, idx: CsvIndex, eol: string, range: Range, key: number, desc: boolean, header: boolean): CsvTextEdit[] {
  const lo = Math.min(csvIndexArg(range.r0), csvIndexArg(range.r1));
  const r0 = Math.max(lo + (header ? 1 : 0), 1);
  let r1 = Math.min(Math.max(range.r0, range.r1), idx.count - 1);
  while (r1 >= r0 && csvBlankFields(text, csvFieldSpans(text, idx, r1))) r1--;
  if (r1 - r0 < 1) return [];
  const collator = new Intl.Collator(undefined, { sensitivity: 'base' }); // accented letters sort with their base letter
  const keys: { r: number; blank: boolean; num: number | undefined; str: string }[] = [];
  for (let r = r0; r <= r1; r++) {
    const fields = csvFieldSpans(text, idx, r);
    const v = key < fields.length ? decodeCsvField(text, fields[key]) : '';
    const t = v.trim();
    const num = t === '' ? undefined : csvNumber(v, idx.delimiter);
    keys.push({ r, blank: t === '', num, str: num === undefined ? t : '' });
  }
  keys.sort((a, b) => {
    if (a.blank || b.blank) return a.blank === b.blank ? a.r - b.r : a.blank ? 1 : -1;
    let d: number;
    if (a.num !== undefined && b.num !== undefined) d = a.num - b.num;
    else if (a.num !== undefined || b.num !== undefined) d = a.num !== undefined ? -1 : 1;
    else d = collator.compare(a.str, b.str);
    return (desc ? -d : d) || a.r - b.r;
  });
  const parts = keys.map((k) => text.slice(idx.start[k.r], idx.contentEnd[k.r]));
  let joined = parts.join(eol);
  // an empty record moved to the very end of a file without a final line break would vanish: keep its line break
  if (r1 === idx.count - 1 && !idx.trailingNewline && parts[parts.length - 1] === '') joined += eol;
  const e = trimEdit(text, idx.start[r0], idx.contentEnd[r1], joined);
  return e ? [e] : [];
}

/** Nested quantifiers ((x+)+, (x*)*, (x+)*) or a repeated group whose alternatives overlap ((x|x)+): may backtrack forever. */
function csvRiskyPattern(src: string): boolean {
  interface Group {
    inner: boolean;
    altStart: number;
    alts: string[];
  }
  const stack: Group[] = [];
  let closed: Group | null = null; // the group that ended just before the current character
  // A literal prefix check cannot see that '.', a class, \w or a nested group also matches what another alternative
  // matches ((.|a)*!): with two or more alternatives such an alternative counts as overlapping. An escaped symbol is
  // the symbol ((/|\/)*). Case is ignored as the 'iu' flags fold it: upper then lower joins s/ſ, σ/ς, µ/μ, k/K.
  const overlapping = (alts: readonly string[]): boolean => {
    if (alts.length > 1 && alts.some((alt) => /[.[(]|\\[0-9A-Za-z]/.test(alt.replace(/\\[^0-9A-Za-z]/g, '_')))) return true;
    const low = alts.map((alt) => alt.replace(/\\([^0-9A-Za-z])/g, '$1').toUpperCase().toLowerCase());
    for (let a = 0; a < low.length; a++) {
      for (let b = a + 1; b < low.length; b++) if (low[a].startsWith(low[b]) || low[b].startsWith(low[a])) return true;
    }
    return false;
  };
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (ch === '\\') {
      i++;
      closed = null;
    } else if (ch === '[') {
      i++;
      if (src[i] === '^') i++;
      if (src[i] === ']') i++;
      while (i < src.length && src[i] !== ']') i += src[i] === '\\' ? 2 : 1;
      closed = null;
    } else if (ch === '(') {
      let body = i + 1;
      if (src[body] === '?') {
        if (src[body + 1] === '<' && src[body + 2] !== '=' && src[body + 2] !== '!') body = Math.max(body, src.indexOf('>', body) + 1);
        else body += src[body + 1] === '<' ? 3 : 2;
      }
      stack.push({ inner: false, altStart: body, alts: [] });
      i = body - 1;
      closed = null;
    } else if (ch === '|') {
      const top = stack[stack.length - 1];
      if (top) {
        top.alts.push(src.slice(top.altStart, i));
        top.altStart = i + 1;
      }
      closed = null;
    } else if (ch === ')') {
      const g = stack.pop();
      closed = null;
      if (g) {
        g.alts.push(src.slice(g.altStart, i));
        if (g.inner && stack.length) stack[stack.length - 1].inner = true;
        closed = g;
      }
    } else if (ch === '?') {
      // an optional part inside a group counts as a repeat ((a|b?){24}, (a?)+); a lazy '?' after a repeat is harmless
      if (stack.length) stack[stack.length - 1].inner = true;
      closed = null;
    } else if (ch === '*' || ch === '+' || ch === '{') {
      if (closed && (closed.inner || overlapping(closed.alts) || closed.alts.includes(''))) return true;
      if (stack.length) stack[stack.length - 1].inner = true;
      if (ch === '{') {
        const close = src.indexOf('}', i);
        if (close > i) i = close;
      }
      closed = null;
    } else {
      closed = null;
    }
  }
  return false;
}

/**
 * Repeating parts (* + {n,m}) of a regex source, outside classes and escapes. Many of them in a row backtrack in
 * polynomial time (a*a*a*b), which a pattern check cannot catch; csvRegexCellLimit bounds the cell length instead.
 */
function csvRegexQuantifiers(src: string): number {
  let n = 0;
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (ch === '\\') i++;
    else if (ch === '[') {
      i++;
      if (src[i] === '^') i++;
      if (src[i] === ']') i++;
      while (i < src.length && src[i] !== ']') i += src[i] === '\\' ? 2 : 1;
    } else if (ch === '*' || ch === '+' || (ch === '{' && /\d/.test(src[i + 1] ?? ''))) n++;
  }
  return n;
}

/** Optional parts (?) of a regex source; the lazy mark of a repeat and the ? of a group start do not count. */
function csvRegexOptionals(src: string): number {
  const bare = src.replace(/\\[\s\S]|\[\^?\]?(?:\\[\s\S]|[^\]\\])*\]/g, 'x').replace(/\(\?|(?:[*+?]|\{\d[^}]*\})\?/g, (m) => (m[0] === '?' ? '?' : ''));
  return bare.split('?').length - 1;
}

/** The longest cell a regex with `q` repeating parts may run on (a few tens of ms at most per cell; measured). */
function csvRegexCellLimit(q: number): number {
  return q <= 1 ? 2000 : q === 2 ? 300 : q === 3 ? 100 : 40;
}
const CSV_REGEX_MAX_QUANTIFIERS = 4;
/** Each optional part can double the time of one cell, whatever its length (a?a?a?...aaab: 18 parts 70 ms, 24 parts 480 ms). */
const CSV_REGEX_MAX_OPTIONALS = 12;

/**
 * Find & Replace query -> global RegExp (D-047): at most 1,000 characters, compiled in try, nested-quantifier
 * patterns refused. Unicode mode (a match never splits a surrogate pair); case-insensitive unless matchCase;
 * wholeCell = the whole value must match. `invalid` = the user message.
 */
export function csvFindPattern(q: FindQuery): { re: RegExp; maxCell: number } | { invalid: string } {
  if (typeof q.text !== 'string' || q.text === '') return { invalid: 'Type the text to find.' };
  if (q.text.length > CSV_FIND_MAX_LENGTH) return { invalid: 'The search text is too long (at most 1,000 characters).' };
  if (q.regex && csvRiskyPattern(q.text)) return { invalid: 'This pattern could take too long; simplify it.' };
  if (q.regex && csvRegexOptionals(q.text) > CSV_REGEX_MAX_OPTIONALS) return { invalid: 'This pattern has too many optional parts (?) and could take too long; simplify it.' };
  const quantifiers = q.regex ? csvRegexQuantifiers(q.text) : 0;
  if (quantifiers > CSV_REGEX_MAX_QUANTIFIERS) return { invalid: 'This pattern has too many repeating parts (* + {n}) and could take too long; simplify it.' };
  let source = q.regex ? q.text : q.text.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&');
  if (q.wholeCell) source = `^(?:${source})$`;
  try {
    const maxCell = q.regex ? csvRegexCellLimit(quantifiers) : Infinity;
    try {
      return { re: new RegExp(source, q.matchCase ? 'gu' : 'giu'), maxCell };
    } catch (unicodeError) {
      // unicode mode rejects escapes such as \- \@ and a literal '{' that VS Code's own Find accepts: try without it
      if (!q.regex) throw unicodeError;
      return { re: new RegExp(source, q.matchCase ? 'g' : 'gi'), maxCell };
    }
  } catch (error) {
    return { invalid: `This is not a valid regular expression: ${error instanceof Error ? error.message : String(error)}` };
  }
}

/**
 * Replace All, recomputed here over every value (never a list from the webview). Plain text: every match becomes
 * `replace` as typed; regex: JavaScript replacement patterns ($1, $&). Empty values are never changed.
 */
function planCsvReplaceAll(text: string, idx: CsvIndex, policy: CsvQuotePolicy, eol: string, query: FindQuery, replace: string): CsvTextEdit[] {
  const found = csvFindPattern(query);
  if ('invalid' in found) throw new Error(found.invalid);
  const { re, maxCell } = found;
  const rep = csvEolValue(String(replace), eol);
  const started = Date.now();
  const edits: CsvTextEdit[] = [];
  for (let r = 0; r < idx.count; r++) {
    const fields = csvFieldSpans(text, idx, r);
    let vals: Map<number, string> | undefined;
    for (let c = 0; c < fields.length; c++) {
      const v = decodeCsvField(text, fields[c]);
      if (v === '') continue;
      if (query.regex) {
        if (v.length > maxCell) {
          throw new Error(
            `Row ${r + 1} has a value of ${v.length.toLocaleString('en-US')} characters, too long for this regular expression (limit ${maxCell}); nothing was changed. Simplify the pattern or use plain text.`,
          );
        }
        if (Date.now() - started > CSV_REPLACE_BUDGET_MS) {
          throw new Error('Replace All took too long and was stopped; nothing was changed. Simplify the pattern.');
        }
      }
      re.lastIndex = 0;
      const next = query.regex ? v.replace(re, rep) : v.replace(re, () => rep);
      if (next !== v) (vals ??= new Map()).set(c, csvEolValue(next, eol));
    }
    const e = vals && csvRecordEdit(text, idx, policy, r, fields, vals);
    if (e) edits.push(e);
  }
  return joinCsvEdits(text, edits);
}

/** The first characters (at least `limit`, when the text is that long) of the text after `edits` (sorted, not overlapping). */
function csvResultHead(text: string, edits: readonly CsvTextEdit[], limit: number): string {
  let out = '';
  let pos = 0;
  for (const e of edits) {
    if (out.length >= limit) break;
    // an edit far into a large file: the head is already known (slicing up to it would copy megabytes)
    if (e.start - pos >= limit) return out + text.slice(pos, pos + limit);
    out += text.slice(pos, e.start) + e.text;
    pos = e.end;
  }
  return out + text.slice(pos, pos + limit);
}

/** True when the text after `edits` (sorted, not overlapping) starts with Excel's 'sep=X' line, which reads as the delimiter, not as a record. */
function csvMakesSepLine(text: string, edits: readonly CsvTextEdit[]): boolean {
  const LIMIT = 4096;
  const out = csvResultHead(text, edits, LIMIT);
  const body = out.charCodeAt(0) === 0xfeff ? out.slice(1) : out;
  if (body.length >= LIMIT && !/[\r\n]/.test(body)) return false; // cut inside a very long line: not a sep line
  return CSV_SEP_LINE_RE.test(body);
}

/**
 * The minimal text edits for one CSV edit intent (setCells, clear, insert/delete rows/cols, sort, replaceAll) on
 * document.getText() with its pinned index: sorted, non-overlapping, for ONE WorkspaceEdit. `eol` = document.eol (new
 * records and line breaks inside values). Throws CsvEditBlocked (§8.5: a quote never closed, column insert/delete in
 * a space-separated file, a result over 50 MB) or a plain Error (a kind that is not a CSV edit, bad numbers, an
 * invalid find pattern); nothing is changed then.
 */
export function planCsvEdit(text: string, idx: CsvIndex, policy: CsvQuotePolicy, eol: '\n' | '\r\n', i: EditIntent): CsvTextEdit[] {
  if (idx.unclosedQuoteRecord >= 0) {
    throw new CsvEditBlocked(
      'unclosedQuote',
      `Row ${idx.unclosedQuoteRecord + 1} opens a quote that is never closed; editing could change the rest of the file.`,
    );
  }
  let edits: CsvTextEdit[];
  switch (i.kind) {
    case 'setCells':
      edits = planCsvSetCells(text, idx, policy, eol, i.cells);
      break;
    case 'clear':
      edits = i.what === 'formats' ? [] : planCsvClear(text, idx, policy, i.ranges); // CSV has no formats
      break;
    case 'insertRows':
      edits = planCsvInsertRows(text, idx, policy, eol, csvIndexArg(i.at), csvIndexArg(i.count));
      break;
    case 'deleteRows':
      edits = planCsvDeleteRows(idx, csvIndexArg(i.at), csvIndexArg(i.count));
      break;
    case 'insertCols':
      edits = planCsvInsertCols(text, idx, policy, csvIndexArg(i.at), csvIndexArg(i.count));
      break;
    case 'deleteCols':
      edits = planCsvDeleteCols(text, idx, csvIndexArg(i.at), csvIndexArg(i.count));
      break;
    case 'sort':
      edits = planCsvSort(text, idx, eol, i.range, csvIndexArg(i.key), !!i.desc, !!i.header);
      break;
    case 'replaceAll':
      edits = planCsvReplaceAll(text, idx, policy, eol, i.query, i.replace);
      break;
    default:
      throw new Error(`CSV edit: '${i.kind}' is not available for delimited text`);
  }
  if (edits.length && !idx.sepLine && csvMakesSepLine(text, edits)) {
    throw new CsvEditBlocked(
      'sepLine',
      "This edit would make the first line 'sep=' plus one character. Excel and FileStudio read that line as the delimiter setting, not as data, so the row would disappear. Use a different value.",
    );
  }
  if (edits.length && text.charCodeAt(0) !== 0xfeff && csvResultHead(text, edits, 1).charCodeAt(0) === 0xfeff) {
    // VS Code reads a U+FEFF at the start of a file as a BOM: the character would vanish from the cell on reopen
    throw new CsvEditBlocked('bom', 'This edit would put the invisible character U+FEFF at the very start of the file. It would be read as a byte order mark and lost from the cell. Use a different value.');
  }
  let size = text.length;
  for (const e of edits) size += e.text.length - (e.end - e.start);
  if (size > CSV_EDIT_MAX_CHARS && size > text.length) throw csvTooLarge();
  return edits;
}

/** Largest record r with idx.start[r] <= x (-1 when x is before the first record). */
function csvRecordAt(idx: CsvIndex, x: number): number {
  let lo = 0;
  let hi = idx.count - 1;
  let found = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >>> 1;
    if (idx.start[mid] <= x) {
      found = mid;
      lo = mid + 1;
    } else {
      hi = mid - 1;
    }
  }
  return found;
}

/**
 * The index after `edits` (planned on the OLD text: sorted, non-overlapping) were applied; `text` is the NEW text.
 * Only the records the edits touch are re-scanned, later offsets are shifted (value edits: about 3 ms on 346k
 * records). Falls back to a full indexCsv when the re-scan does not end on an old record boundary, the edits touch
 * the BOM / 'sep=' line, or the lengths do not add up.
 */
export function shiftCsvIndex(idx: CsvIndex, edits: CsvTextEdit[], text: string): CsvIndex {
  const full = (): CsvIndex => indexCsv(text, idx.delimiter, idx.collapse);
  const n0 = idx.count;
  if (!n0 || idx.unclosedQuoteRecord >= 0) return full();
  const oldLength = idx.end[n0 - 1];
  const sorted = [...edits].sort((a, b) => a.start - b.start || a.end - b.end);
  if (!sorted.length) return text.length === oldLength ? idx : full();
  if (sorted[0].start < idx.start[0]) return full();
  // dirty regions: records [ra, rb] re-scanned; `before` / `after` = text growth before / after the region
  const regions: { ra: number; rb: number; before: number; after: number }[] = [];
  let growth = 0;
  let prevEnd = -1;
  for (const e of sorted) {
    if (e.start < prevEnd || e.end < e.start || e.end > oldLength) return full();
    prevEnd = e.end;
    const ra = csvRecordAt(idx, e.start);
    const rb = Math.max(ra, e.end > e.start ? csvRecordAt(idx, e.end - 1) : ra);
    const before = growth;
    growth += e.text.length - (e.end - e.start);
    const last = regions[regions.length - 1];
    if (last && ra <= last.rb) {
      last.rb = Math.max(last.rb, rb);
      last.after = growth;
    } else {
      regions.push({ ra, rb, before, after: growth });
    }
  }
  const n = text.length;
  if (oldLength + growth !== n) return full();
  const out = new CsvIndexBuilder(n0 + 64);
  const state = { unclosed: false };
  let trailingNewline = idx.trailingNewline;
  let r = 0;
  for (let g = 0; g < regions.length; g++) {
    const { ra, rb, before, after } = regions[g];
    out.copy(idx, r, ra, before);
    r = Math.max(r, ra);
    let pos = idx.start[ra] + before;
    const target = idx.end[rb] + after;
    if (pos >= n) return full();
    for (;;) {
      state.unclosed = false;
      const k = scanCsvRecord(text, pos, idx.delimiter, idx.collapse, state);
      if (state.unclosed) return full();
      const e = csvRecordEnd(text, k);
      out.push(pos, k, e);
      pos = e;
      if (e >= n) {
        // the text ends here: valid only when the last region reaches the old end too
        if (target !== n || g !== regions.length - 1) return full();
        trailingNewline = k < n;
        r = n0;
        break;
      }
      if (pos === target) {
        r = rb + 1;
        break;
      }
      if (pos > target) return full(); // the edit changed where later records split
    }
  }
  const shift = growth;
  out.copy(idx, r, n0, shift);
  return {
    start: out.start,
    contentEnd: out.contentEnd,
    end: out.end,
    count: out.count,
    sepLine: idx.sepLine,
    trailingNewline,
    unclosedQuoteRecord: -1,
    delimiter: idx.delimiter,
    collapse: idx.collapse,
  };
}

// ===== LOSSY FEATURES =====

const LOSSY = {
  charts: 'Charts',
  dialogSheets: 'Dialog sheets',
  macroSheets: 'Macro sheets (Excel 4.0)',
  pivots: 'Pivot tables',
  macros: 'Macros (VBA project)',
  slicers: 'Slicers / timelines',
  externalLinks: 'External links',
  threadedComments: 'Threaded comments',
  shapes: 'Shapes / text boxes',
  sparklines: 'Sparklines',
  x14Cf: 'Extended conditional formats (x14)',
  controls: 'Form controls / ActiveX',
  // lossy v2 (D-012): kept byte for byte by the surgical save, but their results go stale when cells change
  oleObjects: 'Embedded objects (OLE)',
  dataTables: 'What-if data tables',
  queryTables: 'Query tables / data connections',
  dataModel: 'Data model (Power Pivot)',
  richValues: 'Pictures in cells / linked data types',
} as const;

const LOSSY_ORDER: string[] = Object.values(LOSSY);

/**
 * Content FileStudio does not show and cannot update (lossy v2, contract §4.7, D-012): a workbook with any of it
 * opens read-only until the user accepts "Edit anyway". Nothing of it is removed on save (the surgical save copies
 * every part it does not edit byte for byte), but charts, pivots, links, data tables ... keep stale results.
 * Reads the raw zip: part names first, then drawings and (streamed) sheet XML. Returns the labels in a fixed order.
 */
export async function detectLossyFeatures(data: Uint8Array): Promise<string[]> {
  try {
    return await scanLossyFeatures(data);
  } catch (err) {
    throw workbookReadError(err);
  }
}

async function scanLossyFeatures(data: Uint8Array): Promise<string[]> {
  const zip = await JSZip.loadAsync(data);
  const found = new Set<string>();
  const names = Object.keys(zip.files).filter((name) => !zip.files[name].dir);
  const has = (re: RegExp): boolean => names.some((name) => re.test(name.replace(/^\//, '')));
  if (has(/^xl\/charts\/chart[^/]*\.xml$/i) || has(/^xl\/chartsheets\//i)) found.add(LOSSY.charts);
  // sheets that are not worksheets: ExcelJS loads neither, so they get no tab
  if (has(/^xl\/dialogsheets\//i)) found.add(LOSSY.dialogSheets);
  if (has(/^xl\/macrosheets\//i)) found.add(LOSSY.macroSheets);
  if (has(/^xl\/pivot(Tables|Cache)\//i)) found.add(LOSSY.pivots);
  if (has(/^xl\/vbaProject\.bin$/i)) found.add(LOSSY.macros);
  if (has(/^xl\/(slicers|slicerCaches|timelines|timelineCaches)\//i)) found.add(LOSSY.slicers);
  if (has(/^xl\/externalLinks\//i)) found.add(LOSSY.externalLinks);
  // shown as the cell's note when the threads can be read (readThreadedComments)
  if (has(/^xl\/threadedComments\//i) && !(await readThreadedComments(zip).catch(() => undefined))) {
    found.add(LOSSY.threadedComments);
  }
  if (has(/^xl\/(ctrlProps|activeX)\//i)) found.add(LOSSY.controls);
  if (has(/^xl\/embeddings\//i)) found.add(LOSSY.oleObjects);
  if (has(/^xl\/(queryTables\/|connections\.xml$)/i)) found.add(LOSSY.queryTables);
  if (has(/^xl\/model\//i)) found.add(LOSSY.dataModel);
  if (has(/^xl\/richData\//i)) found.add(LOSSY.richValues);
  let native: ZipPackage | undefined;
  try {
    native = parseZip(data);
  } catch {
    native = undefined; // jszip reads it (or reports the damage)
  }
  const sheetFlags = [LOSSY.sparklines, LOSSY.x14Cf, LOSSY.controls, LOSSY.oleObjects, LOSSY.dataTables, LOSSY.richValues];

  for (const name of names) {
    const path = name.replace(/^\//, '');
    if (/^xl\/drawings\/[^/]+\.xml$/i.test(path) && !found.has(LOSSY.shapes)) {
      if (drawingHasShapes(await zip.files[name].async('string'))) found.add(LOSSY.shapes);
    } else if (/^xl\/worksheets\/[^/]+\.xml$/i.test(path)) {
      const inspectSheet = (text: string): boolean => {
        if (text.includes('sparklineGroup')) found.add(LOSSY.sparklines);
        if (text.includes('x14:cfRule')) {
          for (const m of text.matchAll(/<x14:cfRule\b[^>]*?\btype\s*=\s*["']([^"']+)["']/g)) {
            if (!X14_CF_ROUND_TRIPPED.has(m[1])) found.add(LOSSY.x14Cf);
          }
        }
        if (/<(?:\w+:)?controls[\s>]/.test(text)) found.add(LOSSY.controls);
        if (/<(?:\w+:)?oleObjects[\s>]/.test(text)) found.add(LOSSY.oleObjects);
        if (text.includes('dataTable') && /<(?:\w+:)?f\s[^>]*?\bt\s*=\s*["']dataTable["']/.test(text)) found.add(LOSSY.dataTables);
        // vm = value metadata: a picture in a cell or a linked data type (rich value)
        if (text.includes('vm=') && /<(?:\w+:)?c\s[^>]*?\bvm\s*=/.test(text)) found.add(LOSSY.richValues);
        return sheetFlags.every((label) => found.has(label));
      };
      const markers = ['sparklineGroup', 'x14:cfRule', 'controls', 'oleObjects', 'dataTable', 'vm='];
      // A big part is unpacked with zlib (jszip's inflate is about six times slower) and searched in slices.
      const entry = native?.get(path);
      if (native && entry && entry.usize > lazyTuning.scanBytes) await scanBuffer(await readEntry(native, entry), inspectSheet, markers);
      else await scanZipEntry(zip.files[name], inspectSheet, markers);
    }
  }
  return LOSSY_ORDER.filter((label) => found.has(label));
}

/**
 * Does a drawing part hold shapes, text boxes, groups or connectors? Not counted:
 * the <mc:Fallback> stand-in shape Excel writes for older versions next to a
 * chartex chart or a slicer, and the twin shape of a form / ActiveX control
 * (marked with a14:compatExt, the id of its legacy VML shape) - those features
 * are reported as such.
 */
function drawingHasShapes(xml: string): boolean {
  const body = xml.replace(/<(?:\w+:)?Fallback\b(?:[^>]*\/>|[\s\S]*?<\/(?:\w+:)?Fallback>)/g, '');
  if (/<(?:\w+:)?(?:grpSp|cxnSp)\b/.test(body)) {
    return true;
  }
  for (const m of body.matchAll(/<(?:\w+:)?sp\b(?:[^>]*\/>|[\s\S]*?<\/(?:\w+:)?sp>)/g)) {
    if (!/<(?:\w+:)?compatExt\b/.test(m[0])) return true;
  }
  return false;
}

/** x14 rule types ExcelJS reads and writes itself (xlsx/xform/sheet/cf-ext): data bars and icon sets. */
const X14_CF_ROUND_TRIPPED: ReadonlySet<string> = new Set(['dataBar', 'iconSet']);

/** Like scanZipEntry for bytes already in memory: 4 MB slices (with 256 bytes of the previous one), skipped when no marker is in them. */
async function scanBuffer(buf: Buffer, inspect: (text: string) => boolean, markers: readonly string[]): Promise<void> {
  const needles = markers.map((m) => Buffer.from(m));
  const SLICE = 4 << 20;
  for (let pos = 0; pos < buf.length; pos += SLICE) {
    const part = buf.subarray(Math.max(0, pos - 256), Math.min(buf.length, pos + SLICE));
    if (needles.some((n) => part.includes(n)) && inspect(part.toString('latin1'))) return;
    await saveTick();
  }
}

/**
 * Streams a zip entry as text without building one big string. `inspect` sees
 * every chunk prefixed with the tail of the previous one (so short tags split
 * across chunks are still seen) and returns true to stop early.
 */
function scanZipEntry(file: JSZip.JSZipObject, inspect: (text: string) => boolean, markers?: readonly string[]): Promise<void> {
  return new Promise((resolve, reject) => {
    let tail = '';
    let done = false;
    // ZipObject#internalStream (jszip/lib/zipObject.js) is public at runtime but missing from the typings.
    // With `markers` the chunks are bytes: a chunk that holds none of the marker texts is skipped without decoding it (a
    // 200 MB worksheet is read in about a second instead of six); the others are decoded as Latin-1 (tags and attributes
    // are ASCII) and inspected as before.
    const bytes = markers !== undefined;
    const needles = (markers ?? []).map((m) => Buffer.from(m));
    const stream = (file as unknown as { internalStream(type: 'string' | 'uint8array'): JSZip.JSZipStreamHelper<string | Uint8Array> }).internalStream(bytes ? 'uint8array' : 'string');
    let tailBytes: Buffer = Buffer.alloc(0);
    stream
      .on('data', (chunk: string | Uint8Array) => {
        if (done) return;
        let text: string;
        if (typeof chunk === 'string') {
          text = tail + chunk;
          tail = text.slice(-256);
        } else {
          const buf = Buffer.concat([tailBytes, Buffer.from(chunk.buffer, chunk.byteOffset, chunk.byteLength)]);
          tailBytes = Buffer.from(buf.subarray(Math.max(0, buf.length - 256)));
          if (!needles.some((n) => buf.includes(n))) return;
          text = buf.toString('latin1');
        }
        if (inspect(text)) {
          done = true;
          stream.pause();
          resolve();
        }
      })
      .on('error', (error: Error) => {
        if (!done) {
          done = true;
          reject(error);
        }
      })
      .on('end', () => {
        if (!done) {
          done = true;
          resolve();
        }
      })
      .resume();
  });
}

// ----- lossy v2 texts -----

/** What happens to each kind of lossy content when cells change (the "Edit anyway" details, contract §4.7). */
const LOSSY_GROUPS: { labels: readonly string[]; effect: string }[] = [
  { labels: [LOSSY.charts, LOSSY.sparklines], effect: 'show the old numbers until the file is opened in Excel' },
  { labels: [LOSSY.pivots, LOSSY.slicers], effect: 'show the old numbers until you refresh them in Excel' },
  { labels: [LOSSY.externalLinks], effect: 'linked values stay as they were last saved until Excel updates the links' },
  { labels: [LOSSY.dataTables, LOSSY.queryTables, LOSSY.dataModel], effect: 'results stay old until Excel recalculates or refreshes them' },
  { labels: [LOSSY.richValues], effect: 'kept as they are; the cells that hold them cannot be changed in FileStudio' },
];

/** Banner of a workbook with lossy content (undefined: none). Replaces the 0.1.x "does not display" text. */
export function lossyBannerText(features: readonly string[]): string | undefined {
  if (features.length === 0) return undefined;
  return `Nothing in this file will be removed. FileStudio does not show these objects and cannot update them: ${features.join(', ')}.`;
}

/**
 * The "Edit anyway" question for a workbook with lossy content (EditState.canEditAnyway; the host shows `title` as a
 * modal with `details` as its detail text): what goes stale, per kind of content, and what stays blocked (§4.7, §5.5).
 */
export function lossyEditAnyway(features: readonly string[]): { title: string; details: string[] } {
  const details: string[] = [];
  const grouped = new Set<string>();
  for (const group of LOSSY_GROUPS) {
    const present = group.labels.filter((label) => features.includes(label));
    for (const label of present) grouped.add(label);
    if (present.length) details.push(`${present.join(', ')}: ${group.effect}.`);
  }
  const rest = features.filter((label) => !grouped.has(label));
  if (rest.length) details.push(`${rest.join(', ')}: kept as they are; FileStudio does not update them.`);
  details.push('Inserting or deleting rows and columns, sorting and sheet changes stay blocked for this file.');
  details.push('Nothing in this file will be removed.');
  return { title: 'This workbook has content that FileStudio cannot update. Edit it anyway?', details };
}

/**
 * Size limit for editing xlsx (0.2.0, user decision 2026-10-30). A save in the real extension host stays inside its
 * budget (save < 5 s, longest block < 250 ms) up to about 150,000 cells (measured: 150,000 cells 0.6 s / 157 ms;
 * 200,000: 0.7 s / 217-228 ms; 250,000: 1.0 s / 284 ms; 500,000: block 785 ms). The limit is set lower, to 100,000 cells or
 * 25 MB of unpacked XML in the parts a save rewrites (worksheets, shared strings, styles; see xlsxEditCostBytes), for margin
 * (see p1-save/decisions.md). Pictures and other parts a save copies raw do not count, and a small zip that unpacks to
 * hundreds of MB of text does. Above the limit the workbook is hard read-only; the lazy / streaming save is a 0.2.1 item.
 */
export const XLSX_EDIT_LIMITS = { cells: 100_000, bytes: 25 * 1024 * 1024 } as const;

/** Unpacked size of the parts a save rewrites (worksheets, shared strings, styles). A zip that cannot be read counts as its own size. */
export function xlsxEditCostBytes(base: Uint8Array): number {
  try {
    let n = 0;
    for (const e of parseZip(base).entries) if (/^xl\/(worksheets\/|sharedStrings|styles)/i.test(e.name)) n += e.usize;
    return n;
  } catch {
    return base.length;
  }
}

export const XLSX_TOO_LARGE_TEXT =
  'This file is too large to edit safely in this version. You can view, scroll and copy, but not edit. Editing large files comes in a later version. It is open read-only.';

/** (0.2.1) Text for a workbook with large sheets over its byte limit (XLSX_LAZY_EDIT_BYTES). */
export const XLSX_LAZY_TOO_LARGE_TEXT =
  'This file is too large to edit safely in this version (more than 25 MB of unpacked data in its sheets, strings and styles). You can view, scroll and copy, but not edit. Editing very large files comes in a later version. It is open read-only.';

/**
 * Reason text when the workbook is over its edit limit, or undefined. Sheets that load row by row (`isLazy`, 0.2.1) are
 * not counted in `cells` (they do not cost memory or time per cell); the byte limit is XLSX_LAZY_EDIT_BYTES for a workbook
 * with such a sheet, XLSX_EDIT_LIMITS.bytes for any other. `cells` = sum of used rows x columns of the other sheets.
 */
export function xlsxTooLargeReason(meta: WorkbookMeta, bytes: number, isLazy?: (index: number) => boolean): string | undefined {
  let cells = 0;
  let lazy = false;
  meta.sheets.forEach((sheet, i) => {
    if (isLazy?.(i)) lazy = true;
    else cells += sheet.rowCount * sheet.colCount;
  });
  if (cells > XLSX_EDIT_LIMITS.cells) return XLSX_TOO_LARGE_TEXT;
  if (bytes > (lazy ? XLSX_LAZY_EDIT_BYTES : XLSX_EDIT_LIMITS.bytes)) return lazy ? XLSX_LAZY_TOO_LARGE_TEXT : XLSX_TOO_LARGE_TEXT;
  return undefined;
}

export const XLSX_EDIT_BYTES_TOO_LARGE_TEXT =
  'This change would make the workbook too large to edit safely (the unpacked size of its sheets would pass the limit). It was not applied. Edit it in Excel.';

/** Worst case bytes of a text in the XML: 2 per unit (a margin), more for what is escaped ('&' 5, '<' '>' 4) or UTF-8 multi-byte (3). */
function xmlTextBytes(s: string): number {
  if (!/[&<>\u0080-\uffff]/.test(s)) return s.length * 2;
  let n = 0;
  for (let i = 0; i < s.length; i++) {
    const ch = s.charCodeAt(i);
    n += ch === 0x26 ? 5 : ch === 0x3c || ch === 0x3e ? 4 : ch > 0x7f ? 3 : 2;
  }
  return n;
}

/** A safe upper estimate of the bytes the cell patches of `ops` add to the unpacked parts (B1): the text of every cell + its XML. */
export function opsGrowthBytes(ops: readonly PackageOp[]): number {
  let n = 0;
  for (const op of ops) {
    if (op.kind !== 'cells') continue;
    for (const [, , patch] of op.cells) {
      const v = patch.value;
      const c = patch.cached;
      if (patch.value === null && !patch.formula && !Array.isArray(patch.styleFrom)) continue; // a clear removes the cell: no growth
      n += 96 + xmlTextBytes(patch.formula ?? '') + (v?.t === 's' ? xmlTextBytes(v.v) : 24) + (c?.t === 's' ? xmlTextBytes(c.v) : 0) + (patch.style ? 64 : 0);
    }
  }
  return n;
}

/** The text checks of the builder (writeCellValue / escapeXstring) for the cells of `ops`: undefined = ok, else the reason. */
export function opsTextProblem(ops: readonly PackageOp[]): string | undefined {
  for (const op of ops) {
    if (op.kind !== 'cells') continue;
    for (const [r, c, patch] of op.cells) {
      for (const v of [patch.value, patch.cached]) {
        if (v?.t !== 's' || typeof v.v !== 'string') continue;
        const where = `row ${r + 1}, column ${c + 1}`;
        if (v.v.length > XLSX_MAX_TEXT_CHARS) return `${where}: the text is longer than ${XLSX_MAX_TEXT_CHARS} characters`;
        if (LONE_SURROGATE_RE.test(v.v)) return `${where}: the text contains an invalid character`;
      }
    }
  }
  return undefined;
}

/**
 * The byte rule for an edit (B1): the parts a save rewrites, as they are in the file, plus what the applied edits add
 * (`appliedGrowth`, which goes down again with undo) plus this edit, must stay within the limit of the workbook.
 */
export function editGrowsBytesTooLarge(baseBytes: number, appliedGrowth: number, plan: Edit, lazy: boolean): string | undefined {
  const limit = lazy ? XLSX_LAZY_EDIT_BYTES : XLSX_EDIT_LIMITS.bytes;
  return baseBytes + appliedGrowth + opsGrowthBytes(plan.after.ops) > limit ? XLSX_EDIT_BYTES_TOO_LARGE_TEXT : undefined;
}

export const XLSX_ROW_STYLE_TOO_LARGE_TEXT =
  'The columns of this sheet have a format, so a format of the whole row must write a cell in each of these columns (more than 100,000 cells in use). Select only the cells you need. It was not applied.';

export const XLSX_EDIT_GROWS_TOO_LARGE_TEXT =
  'This change would make the workbook too large to edit safely in this version (more than 100,000 cells in use). It was not applied.';

/**
 * The size rule of xlsxTooLargeReason, checked for a planned edit: undefined when the workbook stays within
 * XLSX_EDIT_LIMITS.cells after the edit (or the edit does not grow the used range), else the reason to refuse it.
 * Without it one paste could grow a small workbook past the limit (slow saves, a file that reopens read-only).
 */
export function editGrowsTooLarge(m: WorkbookModel, plan: Edit): string | undefined {
  const sheet = plan.sheetId === null ? undefined : m.sheetMeta(plan.sheetId);
  if (!sheet || !plan.range || plan.kind === 'clear') return undefined;
  if (plan.sheetId !== null && m.isLazy(plan.sheetId)) return undefined; // a big sheet: the byte rule (editGrowsBytesTooLarge) applies
  let { r1, c1 } = plan.range;
  if (plan.kind === 'style') {
    // The range of a whole row / column reaches to the end of the sheet, but only its cells and formatted rows count as used.
    r1 = c1 = 0;
    for (const op of plan.after.ops) {
      if (op.kind === 'cells') for (const [r, c] of op.cells) [r1, c1] = [Math.max(r1, r), Math.max(c1, c)];
      else if (op.kind === 'rowProps') r1 = Math.max(r1, op.rows[op.rows.length - 1]);
    }
  }
  const rows = Math.max(sheet.rowCount, r1 + 1);
  const cols = Math.max(sheet.colCount, c1 + 1);
  if (rows === sheet.rowCount && cols === sheet.colCount) return undefined;
  let cells = rows * cols;
  for (let i = 0, id = m.sheetIdAt(0); id !== undefined; id = m.sheetIdAt(++i)) {
    const other = id === plan.sheetId || m.isLazy(id) ? undefined : m.sheetMeta(id);
    if (other) cells += other.rowCount * other.colCount;
  }
  if (cells <= XLSX_EDIT_LIMITS.cells) return undefined;
  const crossing = cols > sheet.colCount && plan.after.ops.some((op) => op.kind === 'rowProps');
  return crossing ? XLSX_ROW_STYLE_TOO_LARGE_TEXT : XLSX_EDIT_GROWS_TOO_LARGE_TEXT;
}

/** Text for a workbook the save path cannot patch (`reason` from checkPatchable); there is no "Edit anyway". */
export function hardReadOnlyText(reason: string): string {
  if (reason === XLSX_TOO_LARGE_TEXT || reason === XLSX_LAZY_TOO_LARGE_TEXT) return reason;
  return `FileStudio cannot edit this file safely: ${reason}. It is open read-only.`;
}

// ===== XLSX PACKAGE =====
//
// Surgical xlsx save, zip layer (P1, D-006; contract §2.3, §4.2). The bytes a document loaded stay the base of every
// save: parseZip reads the central directory, readEntry unpacks one part (size and CRC checked), and writeZip writes a
// new package in which every unchanged entry is a raw copy of its original bytes (local header, data, data
// descriptor; same order, same zip comment) and only rewritten parts are deflated again (zlib runs on the libuv
// thread pool; CRCs of big buffers are computed in 8 MB slices with yields). Anything that could not be written back
// byte-exactly (ZIP64, encryption, compression other than store/deflate, duplicate names, damage) is a ZipError:
// such a file is hard read-only (§4.7). The imports below belong to the save sections only.

import * as zlib from 'zlib';
import { SaxesParser } from 'saxes';
import { Worker, isMainThread, parentPort, workerData } from 'worker_threads';

const ZIP_LOCAL_SIG = 0x04034b50;
const ZIP_CENTRAL_SIG = 0x02014b50;
const ZIP_END_SIG = 0x06054b50;
const ZIP64_LOCATOR_SIG = 0x07064b50;
/** Parts larger than this are deflated with level 1 (about 10x faster; the size Excel writes), others with level 6. */
const ZIP_FAST_DEFLATE_BYTES = 4 << 20;
/** CRCs of big buffers are computed in slices of this size, with a yield to the event loop between slices. */
const ZIP_CRC_SLICE = 8 << 20;
/** DOS date 1980-01-01 for parts a save adds (deterministic output). */
const ZIP_DOS_DATE_1980 = 0x21;

/** Called at every cooperative yield of the save code; it may throw to cancel (for example a cancelled backup). */
export type SaveYieldHook = () => void;

/** The package cannot be written back byte-exactly (→ hard read-only). The message is a short reason in plain English. */
/** A part that declares more than this unpacked is refused (a small file must not allocate gigabytes). */
const ZIP_MAX_PART_BYTES = 512 * 1024 * 1024;

export class ZipError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'ZipError';
  }
}

/** One entry of the central directory. Offsets point into ZipPackage.buf. */
export interface ZipEntry {
  /** Part name (UTF-8 when flag bit 11 is set, else read as Latin-1; used for lookups only). */
  name: string;
  /** The name bytes as stored (a rewritten entry keeps them, so non-UTF-8 names stay byte-exact). */
  nameBytes: Buffer;
  flags: number;
  method: number;
  crc: number;
  csize: number;
  usize: number;
  /** Offset of the local header. */
  lho: number;
  /** Offset of the compressed data. */
  dataStart: number;
  /** End of the entry's raw span: the next local header or the central directory (data descriptor included). */
  spanEnd: number;
  /** The whole central-directory record (46 bytes + name + extra field + comment). */
  rec: Buffer;
}

export interface ZipPackage {
  buf: Buffer;
  /** Central-directory order. */
  entries: ZipEntry[];
  /** Local-header (file) order. */
  byOffset: ZipEntry[];
  cdOffset: number;
  /** Bytes before the first local header (normally none). */
  prefixEnd: number;
  comment: Buffer;
  /** Entry by part name, ignoring case (OPC part names are case-insensitive). */
  get(name: string): ZipEntry | undefined;
}

/** A Node Buffer view of the same bytes (no copy). */
function asNodeBuffer(data: Uint8Array): Buffer {
  return Buffer.isBuffer(data) ? data : Buffer.from(data.buffer, data.byteOffset, data.byteLength);
}

/** Short text of any thrown value (for messages and logs). */
function saveErrorText(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

const saveTick = (): Promise<void> => new Promise((resolve) => setImmediate(resolve));

/** Lets the event loop run once, then calls the hook (which may throw to cancel). */
async function saveYield(onYield?: SaveYieldHook): Promise<void> {
  await saveTick();
  onYield?.();
}

/** Longest stretch of save work between two yields (the budget is a 250 ms block at most, contract §4.8). */
const SAVE_SLICE_MS = 30;

/**
 * A step counter for long loops: `step()` returns a promise to await when the loop should yield — every `every`
 * steps, or earlier when SAVE_SLICE_MS passed since the last yield (the clock is read every 64 steps) — else undefined.
 */
function saveSlicer(onYield: SaveYieldHook | undefined, every: number): () => Promise<void> | undefined {
  let n = 0;
  let last = performance.now();
  const pause = async (): Promise<void> => {
    await saveYield(onYield);
    last = performance.now();
  };
  return (): Promise<void> | undefined => {
    n++;
    if (n % every === 0) return pause();
    if ((n & 63) === 0 && performance.now() - last >= SAVE_SLICE_MS) return pause();
    return undefined;
  };
}

let crcTable: Int32Array | undefined;

/**
 * CRC-32 of `data`, continuing from `prev`. Uses zlib.crc32 when the runtime has it (Node ≥ 20.15 / 22.2), else a
 * table (o.table forces the table, for tests).
 */
export function crc32(data: Uint8Array, prev = 0, o?: { table?: boolean }): number {
  if (!o?.table && typeof zlib.crc32 === 'function') {
    return zlib.crc32(data, prev) >>> 0;
  }
  if (!crcTable) {
    crcTable = new Int32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      crcTable[n] = c;
    }
  }
  let c = ~prev;
  for (let i = 0; i < data.length; i++) c = crcTable[(c ^ data[i]) & 0xff] ^ (c >>> 8);
  return ~c >>> 0;
}

/** crc32 over a big buffer in 8 MB slices, yielding to the event loop between slices. */
async function crc32Cooperative(data: Uint8Array, prev: number, onYield?: SaveYieldHook): Promise<number> {
  if (data.length <= ZIP_CRC_SLICE) {
    return crc32(data, prev);
  }
  for (let i = 0; i < data.length; i += ZIP_CRC_SLICE) {
    prev = crc32(data.subarray(i, Math.min(data.length, i + ZIP_CRC_SLICE)), prev);
    await saveYield(onYield);
  }
  return prev;
}

/**
 * Reads the central directory of an xlsx package. Throws ZipError for everything a save could not copy back
 * byte-exactly: ZIP64, multi-part zips, encrypted entries, compression other than store (0) / deflate (8),
 * duplicate part names (ignoring case), local headers that do not match the directory, overlapping entries.
 */
export function parseZip(data: Uint8Array): ZipPackage {
  const buf = asNodeBuffer(data);
  if (buf.length < 22) {
    throw new ZipError('it is not a zip package');
  }
  let eocd = -1;
  for (let i = buf.length - 22, min = Math.max(0, buf.length - 22 - 0xffff); i >= min; i--) {
    if (buf.readUInt32LE(i) === ZIP_END_SIG && i + 22 + buf.readUInt16LE(i + 20) === buf.length) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) {
    throw new ZipError('it is not a zip package (no end record)');
  }
  if (eocd >= 20 && buf.readUInt32LE(eocd - 20) === ZIP64_LOCATOR_SIG) {
    throw new ZipError('it is a ZIP64 package');
  }
  const disk = buf.readUInt16LE(eocd + 4);
  const cdDisk = buf.readUInt16LE(eocd + 6);
  const onDisk = buf.readUInt16LE(eocd + 8);
  const total = buf.readUInt16LE(eocd + 10);
  const cdSize = buf.readUInt32LE(eocd + 12);
  const cdOffset = buf.readUInt32LE(eocd + 16);
  if (total === 0xffff || onDisk === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
    throw new ZipError('it is a ZIP64 package');
  }
  if (disk !== 0 || cdDisk !== 0 || onDisk !== total) {
    throw new ZipError('it is a multi-part zip package');
  }
  const cdEnd = cdOffset + cdSize;
  if (cdEnd > eocd) {
    throw new ZipError('its zip directory is damaged');
  }
  const entries: ZipEntry[] = [];
  const byName = new Map<string, ZipEntry>();
  let p = cdOffset;
  for (let i = 0; i < total; i++) {
    if (p + 46 > cdEnd || buf.readUInt32LE(p) !== ZIP_CENTRAL_SIG) {
      throw new ZipError('its zip directory is damaged');
    }
    const flags = buf.readUInt16LE(p + 8);
    const method = buf.readUInt16LE(p + 10);
    const crc = buf.readUInt32LE(p + 16);
    const csize = buf.readUInt32LE(p + 20);
    const usize = buf.readUInt32LE(p + 24);
    const nameLen = buf.readUInt16LE(p + 28);
    const extraLen = buf.readUInt16LE(p + 30);
    const commentLen = buf.readUInt16LE(p + 32);
    const lho = buf.readUInt32LE(p + 42);
    const recEnd = p + 46 + nameLen + extraLen + commentLen;
    if (recEnd > cdEnd) {
      throw new ZipError('its zip directory is damaged');
    }
    const nameBytes = buf.subarray(p + 46, p + 46 + nameLen);
    const name = nameBytes.toString(flags & 0x800 ? 'utf8' : 'latin1');
    if (usize > ZIP_MAX_PART_BYTES && usize !== 0xffffffff) {
      throw new ZipError(`the part ${name} is too large to read safely (${Math.round(usize / 1048576)} MB unpacked)`);
    }
    if (flags & 0x41) {
      throw new ZipError(`the part ${name} is encrypted`);
    }
    if (csize === 0xffffffff || usize === 0xffffffff || lho === 0xffffffff) {
      throw new ZipError('it is a ZIP64 package');
    }
    if (method !== 0 && method !== 8) {
      throw new ZipError(`the part ${name} uses zip compression method ${method}`);
    }
    const key = name.toLowerCase();
    if (byName.has(key)) {
      throw new ZipError(`the part ${name} is in the package twice`);
    }
    if (lho + 30 > cdOffset || buf.readUInt32LE(lho) !== ZIP_LOCAL_SIG) {
      throw new ZipError(`the zip header of ${name} is damaged`);
    }
    const localNameLen = buf.readUInt16LE(lho + 26);
    const localExtraLen = buf.readUInt16LE(lho + 28);
    if (localNameLen !== nameLen || buf.compare(nameBytes, 0, nameLen, lho + 30, lho + 30 + nameLen) !== 0) {
      throw new ZipError(`the zip header of ${name} does not match the zip directory`);
    }
    const entry: ZipEntry = {
      name, nameBytes, flags, method, crc, csize, usize, lho,
      dataStart: lho + 30 + localNameLen + localExtraLen,
      spanEnd: cdOffset,
      rec: buf.subarray(p, recEnd),
    };
    entries.push(entry);
    byName.set(key, entry);
    p = recEnd;
  }
  const byOffset = entries.slice().sort((a, b) => a.lho - b.lho);
  for (let i = 0; i < byOffset.length; i++) {
    const entry = byOffset[i];
    entry.spanEnd = i + 1 < byOffset.length ? byOffset[i + 1].lho : cdOffset;
    if (entry.dataStart + entry.csize > entry.spanEnd) {
      throw new ZipError(`the part ${entry.name} overlaps the next part`);
    }
  }
  return {
    buf,
    entries,
    byOffset,
    cdOffset,
    prefixEnd: byOffset.length ? byOffset[0].lho : cdOffset,
    comment: buf.subarray(eocd + 22),
    get: (name: string) => byName.get(name.toLowerCase()),
  };
}

/**
 * Inflates one entry (thread pool) straight into a buffer of its declared size, computing the CRC per output chunk:
 * no big copy on the JS thread (a 200 MB sheet part would block it for a long time with a single concat).
 */
function inflateEntry(raw: Uint8Array, entry: ZipEntry): Promise<{ data: Buffer; crc: number }> {
  return new Promise((resolve, reject) => {
    // zlib writes into ONE output buffer of the declared size + 1 and emits views of it: in the VS Code extension host,
    // one 64 KB buffer per output chunk (3,000 for a 200 MB sheet) froze the host for seconds. More or fewer bytes → ZipError.
    let inflate: zlib.InflateRaw;
    try {
      inflate = zlib.createInflateRaw({ chunkSize: Math.max(zlib.constants.Z_MIN_CHUNK, entry.usize + 1) });
    } catch {
      reject(new ZipError(`the part ${entry.name} is too big`));
      return;
    }
    const chunks: Buffer[] = [];
    let filled = 0;
    let crc = 0;
    let done = false;
    const fail = (message: string): void => {
      if (done) return;
      done = true;
      inflate.destroy();
      reject(new ZipError(`the part ${entry.name} ${message}`));
    };
    inflate.on('data', (chunk: Buffer) => {
      if (done) return;
      if (filled + chunk.length > entry.usize) {
        fail('has the wrong size');
        return;
      }
      chunks.push(chunk);
      filled += chunk.length;
      crc = crc32(chunk, crc);
    });
    inflate.on('error', (err: Error) => fail(`cannot be unpacked (${err.message})`));
    inflate.on('end', () => {
      if (done) return;
      if (filled !== entry.usize) {
        fail('has the wrong size');
        return;
      }
      done = true;
      const first = chunks[0];
      // The chunks are back-to-back views of zlib's buffer: return one view; otherwise (never seen) copy them.
      const oneView = !!first && chunks.every((c, i) => c.buffer === first.buffer && (i === 0 || c.byteOffset === chunks[i - 1].byteOffset + chunks[i - 1].length));
      const data = oneView ? Buffer.from(first.buffer, first.byteOffset, filled) : Buffer.concat(chunks, filled);
      resolve({ data, crc });
    });
    const SLICE = 1 << 20;
    let pos = 0;
    const pump = (): void => {
      while (pos < raw.length && !done) {
        const slice = raw.subarray(pos, Math.min(raw.length, pos + SLICE));
        pos += slice.length;
        if (!inflate.write(slice)) {
          inflate.once('drain', pump);
          return;
        }
      }
      if (!done) inflate.end();
    };
    pump();
  });
}

/**
 * The unpacked bytes of one entry (inflate runs on the thread pool); size and CRC are checked (ZipError on a
 * mismatch). A stored entry is returned as a view of the package bytes: callers never modify what they read.
 */
export async function readEntry(zip: ZipPackage, entry: ZipEntry, onYield?: SaveYieldHook): Promise<Buffer> {
  const raw = zip.buf.subarray(entry.dataStart, entry.dataStart + entry.csize);
  if (entry.method === 0) {
    if (raw.length !== entry.usize) {
      throw new ZipError(`the part ${entry.name} has the wrong size`);
    }
    if ((await crc32Cooperative(raw, 0, onYield)) !== entry.crc) {
      throw new ZipError(`the part ${entry.name} is damaged (CRC)`);
    }
    return raw;
  }
  // A big deflated part is unpacked once per package (0.2.1): the open, the patch check, the build and the verify of one
  // save share it instead of unpacking 190 MB three or four times. The cache lives as long as the package bytes.
  const cached = entry.usize >= INFLATE_CACHE_MIN ? inflateCacheFor(zip, entry) : undefined;
  if (cached) {
    const out = await cached;
    if (inflatePinUsers > 0) inflatePins.add(out);
    await saveYield(onYield);
    return out;
  }
  const work = (async (): Promise<Buffer> => {
    const { data, crc } = await inflateEntry(raw, entry);
    if (crc !== entry.crc) throw new ZipError(`the part ${entry.name} is damaged (CRC)`);
    return data;
  })();
  if (entry.usize >= INFLATE_CACHE_MIN) {
    inflateCacheSet(zip, entry, work);
  }
  const out = await work;
  if (inflatePinUsers > 0 && entry.usize >= INFLATE_CACHE_MIN) inflatePins.add(out);
  if (out.length > ZIP_CRC_SLICE) await saveYield(onYield);
  return out;
}

/**
 * Deflated parts of at least this size are shared (see readEntry). The cache holds the unpacked bytes only weakly: a
 * document that keeps its big sheet (the row index of a lazy sheet) keeps it alive for the later patch check, build and
 * verify; for any other file the bytes are freed as soon as the caller that unpacked them is done.
 */
const INFLATE_CACHE_MIN = 4 << 20;
interface InflateSlot {
  crc: number;
  usize: number;
  /** While the unpack runs: everyone who asks meanwhile waits for the same promise. */
  pending?: Promise<Buffer>;
  ref?: WeakRef<Buffer>;
}
const inflateCache = new WeakMap<ArrayBufferLike, Map<string, InflateSlot>>();

function inflateCacheKey(zip: ZipPackage, entry: ZipEntry): string {
  return `${zip.buf.byteOffset}:${entry.dataStart}:${entry.name}`;
}

function inflateCacheFor(zip: ZipPackage, entry: ZipEntry): Promise<Buffer> | Buffer | undefined {
  const slot = inflateCache.get(zip.buf.buffer)?.get(inflateCacheKey(zip, entry));
  if (!slot || slot.crc !== entry.crc || slot.usize !== entry.usize) return undefined;
  return slot.pending ?? slot.ref?.deref();
}

function inflateCacheSet(zip: ZipPackage, entry: ZipEntry, work: Promise<Buffer>): void {
  let map = inflateCache.get(zip.buf.buffer);
  if (!map) inflateCache.set(zip.buf.buffer, (map = new Map()));
  const key = inflateCacheKey(zip, entry);
  const slot: InflateSlot = { crc: entry.crc, usize: entry.usize, pending: work };
  map.set(key, slot);
  work.then(
    (data) => {
      slot.pending = undefined;
      slot.ref = new WeakRef(data);
    },
    () => {
      if (map.get(key) === slot) map.delete(key); // a failed unpack is tried again next time
    },
  );
}

/**
 * While a build + verify runs (withInflatePins), the big parts readEntry unpacks are held here too: the cache holds them
 * only weakly, and a GC between the build and the verify of large.xlsx made the verify unpack the 191 MB sheet again.
 */
const inflatePins = new Set<Buffer>();
let inflatePinUsers = 0;

async function withInflatePins<T>(fn: () => Promise<T>): Promise<T> {
  inflatePinUsers++;
  try {
    return await fn();
  } finally {
    if (--inflatePinUsers === 0) inflatePins.clear();
  }
}

/**
 * One piece of a deflate stream (streaming, thread pool). `last` = the piece that ends the stream; any other piece ends with a
 * sync flush (byte aligned, no final-block bit), so independently deflated pieces can be joined into one valid deflate stream.
 */
function deflatePiece(parts: readonly Uint8Array[], level: number, last: boolean): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    const deflate = zlib.createDeflateRaw({ level, memLevel: 8, finishFlush: last ? zlib.constants.Z_FINISH : zlib.constants.Z_SYNC_FLUSH });
    const chunks: Buffer[] = [];
    deflate.on('data', (chunk: Buffer) => chunks.push(chunk));
    deflate.on('error', reject);
    deflate.on('end', () => resolve(Buffer.concat(chunks)));
    (async () => {
      for (const part of parts) {
        if (!deflate.write(part)) {
          await new Promise<void>((done) => deflate.once('drain', () => done()));
        }
      }
      deflate.end();
    })().catch((err: unknown) => {
      deflate.destroy();
      reject(err);
    });
  });
}

/** A part above this size is deflated in independent pieces, several at a time (0.2.1: a 190 MB sheet part with one thread took the longest of the save). */
export const zipDeflateTuning = { chunkedBytes: 16 << 20, pieceBytes: 8 << 20, parallel: 4 };

/**
 * Deflates a list of buffers as one part (thread pool). Level 6 up to 4 MB, level 1 above. Above `zipDeflateTuning.chunkedBytes`
 * the part is cut into pieces that are deflated at the same time and joined (the same technique as pigz); the result is one
 * ordinary deflate stream. The CRC is computed first, in slices that let the event loop run.
 */
async function deflateParts(parts: readonly Uint8Array[], onYield?: SaveYieldHook): Promise<{ data: Buffer; crc: number; usize: number }> {
  const usize = parts.reduce((n, part) => n + part.length, 0);
  const level = usize > ZIP_FAST_DEFLATE_BYTES ? 1 : 6;
  let crc = 0;
  for (const part of parts) crc = await crc32Cooperative(part, crc, onYield);
  if (usize <= zipDeflateTuning.chunkedBytes) return { data: await deflatePiece(parts, level, true), crc, usize };
  const pieces: Uint8Array[][] = [];
  let cur: Uint8Array[] = [];
  let curLen = 0;
  for (const part of parts) {
    for (let p = 0; p < part.length; ) {
      const take = Math.min(part.length - p, zipDeflateTuning.pieceBytes - curLen);
      cur.push(part.subarray(p, p + take));
      curLen += take;
      p += take;
      if (curLen === zipDeflateTuning.pieceBytes) {
        pieces.push(cur);
        cur = [];
        curLen = 0;
      }
    }
  }
  if (curLen > 0) pieces.push(cur); // usize > chunkedBytes: at least one piece exists, and the last one is never empty
  const results: Buffer[] = new Array<Buffer>(pieces.length);
  let next = 0;
  let failed = false;
  const worker = async (): Promise<void> => {
    try {
      for (;;) {
        const i = next++;
        if (i >= pieces.length || failed) return;
        results[i] = await deflatePiece(pieces[i], level, i === pieces.length - 1);
        await saveYield(onYield);
      }
    } catch (err) {
      failed = true; // cancelled or failed: the other workers take no new piece
      throw err;
    }
  };
  await Promise.all(Array.from({ length: Math.min(zipDeflateTuning.parallel, pieces.length) }, worker));
  return { data: Buffer.concat(results), crc, usize };
}

export interface ZipWriteResult {
  bytes: Buffer;
  /** Rewritten and added part names. */
  changed: string[];
  removed: string[];
  /** Entries copied as raw bytes. */
  identical: number;
}

/**
 * Writes a new package from `zip`. `changes`: part name → new content (a list of buffers, concatenated) or null
 * (remove the part). `o.added`: new parts, appended at the end. Every other entry is copied byte for byte (its local
 * header, data and data descriptor), in the original order; the central directory keeps its order and the zip
 * comment is kept. A rewritten entry keeps its name bytes, time, attributes and comment; it loses its data
 * descriptor and extra field (sizes and CRC are in the headers).
 */
export async function writeZip(
  zip: ZipPackage,
  changes: ReadonlyMap<string, readonly Uint8Array[] | null>,
  o?: { added?: readonly { name: string; parts: readonly Uint8Array[] }[]; onYield?: SaveYieldHook },
): Promise<ZipWriteResult> {
  const out: Buffer[] = [];
  let offset = 0;
  const push = (chunk: Buffer): void => {
    out.push(chunk);
    offset += chunk.length;
  };
  const changeOf = new Map<ZipEntry, readonly Uint8Array[] | null>();
  for (const [name, parts] of changes) {
    const entry = zip.get(name);
    if (!entry) throw new Error(`writeZip: the package has no part ${name}`);
    changeOf.set(entry, parts);
  }
  const writeNew = async (nameBytes: Buffer, parts: readonly Uint8Array[], base: ZipEntry | undefined): Promise<Buffer> => {
    const { data, crc, usize } = await deflateParts(parts, o?.onYield);
    const utf8 = base ? base.flags & 0x800 : /[^\x00-\x7f]/.test(nameBytes.toString('latin1')) ? 0x800 : 0;
    const flags = utf8 | (base ? base.flags & 0x0006 : 0); // keep the deflate-option bits; no data descriptor
    const local = Buffer.alloc(30 + nameBytes.length);
    local.writeUInt32LE(ZIP_LOCAL_SIG, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(flags, 6);
    local.writeUInt16LE(8, 8);
    local.writeUInt16LE(base ? base.rec.readUInt16LE(12) : 0, 10);
    local.writeUInt16LE(base ? base.rec.readUInt16LE(14) : ZIP_DOS_DATE_1980, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(usize, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    local.writeUInt16LE(0, 28);
    nameBytes.copy(local, 30);
    const lho = offset;
    push(local);
    push(data);
    const comment = base ? base.rec.subarray(46 + base.rec.readUInt16LE(28) + base.rec.readUInt16LE(30)) : Buffer.alloc(0);
    const rec = Buffer.alloc(46 + nameBytes.length + comment.length);
    rec.writeUInt32LE(ZIP_CENTRAL_SIG, 0);
    rec.writeUInt16LE(base ? base.rec.readUInt16LE(4) : 20, 4); // version made by
    rec.writeUInt16LE(20, 6);
    local.copy(rec, 8, 6, 28); // flags, method, time, date, crc, sizes, name length
    rec.writeUInt16LE(0, 30);
    rec.writeUInt16LE(comment.length, 32);
    rec.writeUInt16LE(0, 34);
    rec.writeUInt16LE(base ? base.rec.readUInt16LE(36) : 0, 36);
    rec.writeUInt32LE(base ? base.rec.readUInt32LE(38) : 0, 38);
    rec.writeUInt32LE(lho, 42);
    nameBytes.copy(rec, 46);
    comment.copy(rec, 46 + nameBytes.length);
    return rec;
  };
  const changed: string[] = [];
  const removed: string[] = [];
  let identical = 0;
  if (zip.prefixEnd > 0) push(zip.buf.subarray(0, zip.prefixEnd));
  const central = new Map<ZipEntry, Buffer>();
  for (const entry of zip.byOffset) {
    const parts = changeOf.get(entry);
    if (parts === null) {
      removed.push(entry.name);
    } else if (parts) {
      central.set(entry, await writeNew(entry.nameBytes, parts, entry));
      changed.push(entry.name);
    } else {
      const lho = offset;
      push(zip.buf.subarray(entry.lho, entry.spanEnd));
      const rec = Buffer.from(entry.rec);
      rec.writeUInt32LE(lho, 42);
      central.set(entry, rec);
      identical++;
    }
    if (offset > 0xffffffff) throw new ZipError('the saved package would need ZIP64');
  }
  const addedRecs: Buffer[] = [];
  const addedNames = new Set<string>();
  for (const add of o?.added ?? []) {
    const key = add.name.toLowerCase();
    if (zip.get(add.name) || addedNames.has(key)) throw new Error(`writeZip: the part ${add.name} exists already`);
    addedNames.add(key);
    addedRecs.push(await writeNew(Buffer.from(add.name, 'utf8'), add.parts, undefined));
    changed.push(add.name);
  }
  const count = central.size + addedRecs.length;
  const cdStart = offset;
  for (const entry of zip.entries) {
    const rec = central.get(entry);
    if (rec) push(rec);
  }
  for (const rec of addedRecs) push(rec);
  const cdSize = offset - cdStart;
  if (count >= 0xffff || offset > 0xffffffff) {
    throw new ZipError('the saved package would need ZIP64');
  }
  const end = Buffer.alloc(22);
  end.writeUInt32LE(ZIP_END_SIG, 0);
  end.writeUInt16LE(count, 8);
  end.writeUInt16LE(count, 10);
  end.writeUInt32LE(cdSize, 12);
  end.writeUInt32LE(cdStart, 16);
  end.writeUInt16LE(zip.comment.length, 20);
  push(end);
  push(zip.comment);
  return { bytes: Buffer.concat(out, offset), changed, removed, identical };
}

// ===== XLSX PATCH =====
//
// Byte-level patchers for the parts an edit touches (P1, D-006; rules in contract §4.3). Every byte outside the edited
// elements stays as it was: sheet XML is walked as a Buffer (an ASCII tag search is safe on UTF-8) and only the
// patched rows are decoded and re-emitted; sharedStrings and styles.xml are append-only (existing items never
// change); workbook.xml only gets calcPr fullCalcOnLoad="1"; calcChain is dropped with its relationship and content
// type. Whatever a patcher cannot do safely throws PatchError: the save fails and nothing is written.

/** A patcher refuses a change (unsafe or not supported). The save fails and nothing is written. */
export class PatchError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'PatchError';
  }
}

// ----- xml helpers -----

/** One attribute as written in the file: the value is still XML-escaped. */
interface XmlAttr {
  value: string;
  quote: '"' | "'";
}

/** A child element: local name, its start tag and its whole text. */
interface XmlChild {
  local: string;
  open: string;
  xml: string;
}

interface XmlElement {
  qname: string;
  attrs: Map<string, XmlAttr>;
  children: XmlChild[];
}

const XML_ATTR_RE = /([A-Za-z_][\w:.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
const XML_ENTITY_RE = /&(?:(lt|gt|amp|quot|apos)|#(\d+)|#x([0-9A-Fa-f]+));/g;
const XML_NAMED_ENTITIES: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };
/** Characters XML 1.0 does not allow (C0 controls except tab, LF, CR; U+FFFE; U+FFFF) and lone surrogates. */
const XML_INVALID_CHAR_RE = /[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/;
const LONE_SURROGATE_RE = /[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/;
const UTF8_STRICT = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

function regexEscape(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** Attributes of a start tag (`<name a="1" b='2'>`), in file order. */
function parseXmlAttrs(tag: string): Map<string, XmlAttr> {
  const attrs = new Map<string, XmlAttr>();
  const nameEnd = tag.search(/[\s/>]/);
  for (const m of tag.slice(nameEnd < 0 ? tag.length : nameEnd).matchAll(XML_ATTR_RE)) {
    attrs.set(m[1], m[2] !== undefined ? { value: m[2], quote: '"' } : { value: m[3] ?? '', quote: "'" });
  }
  return attrs;
}

/** Index of the ">" that ends the start tag at the beginning of `xml` (a ">" inside a quoted attribute value is skipped). */
function startTagEnd(xml: string): number {
  let quote = '';
  for (let i = 0; i < xml.length; i++) {
    const ch = xml[i];
    if (quote) {
      if (ch === quote) quote = '';
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === '>') {
      return i;
    }
  }
  return -1;
}

function emitXmlAttrs(attrs: ReadonlyMap<string, XmlAttr>): string {
  let out = '';
  for (const [name, attr] of attrs) out += ` ${name}=${attr.quote}${attr.value}${attr.quote}`;
  return out;
}

/** Sets an attribute (`value` already escaped); an existing attribute keeps its place and quote style. */
function setXmlAttr(attrs: Map<string, XmlAttr>, name: string, value: string): void {
  const quote = attrs.get(name)?.quote ?? '"';
  attrs.set(name, { value: quote === "'" ? value.replace(/'/g, '&apos;') : value, quote });
}

function xmlAttrText(attrs: ReadonlyMap<string, XmlAttr>, name: string): string | undefined {
  const attr = attrs.get(name);
  return attr === undefined ? undefined : xmlUnescape(attr.value);
}

function xmlUnescape(text: string): string {
  if (!text.includes('&')) return text;
  return text.replace(XML_ENTITY_RE, (match: string, named?: string, dec?: string, hex?: string): string => {
    if (named) return XML_NAMED_ENTITIES[named];
    const code = dec !== undefined ? parseInt(dec, 10) : parseInt(hex ?? '', 16);
    try {
      return String.fromCodePoint(code);
    } catch {
      return match;
    }
  });
}

/** Text content: `& < >`, and CR as a character reference (a raw CR would be read back as LF). */
function xmlEscapeText(text: string): string {
  return text.replace(/[&<>\r]/g, (ch) => (ch === '&' ? '&amp;' : ch === '<' ? '&lt;' : ch === '>' ? '&gt;' : '&#13;'));
}

/** Attribute value in double quotes (tab, LF, CR as character references: attribute values are normalised). */
function xmlEscapeAttr(text: string): string {
  return text.replace(/[&<>"\t\n\r]/g, (ch) =>
    ch === '&' ? '&amp;' : ch === '<' ? '&lt;' : ch === '>' ? '&gt;' : ch === '"' ? '&quot;' : `&#${ch.charCodeAt(0)};`);
}

/**
 * Cell text as an OOXML ST_Xstring, XML-escaped: a literal `_xHHHH_` is protected as `_x005F_xHHHH_`, control
 * characters (all C0 except tab and LF, so CR too) and U+FFFE / U+FFFF become `_xHHHH_` (upper-case hex, as Excel
 * writes and as decodeXstring reads them back). A lone surrogate is refused (it cannot be stored).
 */
function escapeXstring(text: string, where: string): string {
  if (LONE_SURROGATE_RE.test(text)) {
    throw new PatchError(`${where}: the text contains an invalid character`);
  }
  const escaped = text
    .replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_') // lookahead: '_x005F_x0041_' must not lose its shared underscore
    .replace(/[\x00-\x08\x0b-\x1f\ufffe\uffff]/g, (ch) => `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`);
  return xmlEscapeText(escaped);
}

/** xml:space="preserve" is needed for leading/trailing white space, tabs and line breaks. */
function needsSpacePreserve(text: string): boolean {
  return /^\s|\s$|[\n\t]/.test(text);
}

function isXmlNameEnd(code: number): boolean {
  return code === 0x20 || code === 0x3e || code === 0x2f || code === 0x09 || code === 0x0a || code === 0x0d;
}

/**
 * The same text with every XML comment and CDATA section (markers included) replaced by spaces, so the length and every
 * offset stay the same. The patchers search by text and byte; they search the masked text and cut the real one, so a
 * comment is kept exactly and a fake tag inside it is never found. strict: an unterminated comment or CDATA section, or
 * "--" inside a comment, throws a PatchError (fail closed); not strict: such a part is masked to its end.
 */
function maskXmlMarkup(text: string, strict: boolean, where = 'a part'): string {
  if (!text.includes('<!--') && !text.includes('<![CDATA[')) return text;
  let out = '';
  let pos = 0;
  for (;;) {
    const a = text.indexOf('<!--', pos);
    const b = text.indexOf('<![CDATA[', pos);
    const start = a < 0 ? b : b < 0 ? a : Math.min(a, b);
    if (start < 0) break;
    const isComment = start === a;
    const closeTag = isComment ? '-->' : ']]>';
    let end = text.indexOf(closeTag, start + (isComment ? 4 : 9));
    if (end < 0) {
      if (strict) throw new PatchError(`${where} has an XML comment or CDATA section that is not closed`);
      end = text.length;
    } else {
      if (strict && isComment && text.slice(start + 4, end).includes('--')) throw new PatchError(`${where} has an XML comment that is not well-formed`);
      end += closeTag.length;
    }
    out += text.slice(pos, start) + ' '.repeat(end - start);
    pos = end;
  }
  return out + text.slice(pos);
}

/** Root element prefix ('' or 'x:') of a part. */
function xmlRootPrefix(head: string, local: string, where: string): string {
  const m = new RegExp(`<([A-Za-z_][\\w.-]*:)?${local}[\\s>/]`).exec(head);
  if (!m) throw new PatchError(`${where} has no <${local}> element`);
  return m[1] ?? '';
}

/** Throws when a part is not UTF-8 (UTF-16 byte order mark or another declared encoding). */
function assertUtf8Head(data: Uint8Array, where: string): void {
  if (data.length >= 2 && ((data[0] === 0xff && data[1] === 0xfe) || (data[0] === 0xfe && data[1] === 0xff))) {
    throw new PatchError(`${where} is not UTF-8`);
  }
  const head = asNodeBuffer(data).toString('latin1', 0, Math.min(data.length, 256));
  const decl = /^(?:\xef\xbb\xbf)?<\?xml[^>]*\bencoding\s*=\s*["']([^"']+)["']/.exec(head);
  if (decl && !/^utf-?8$/i.test(decl[1])) {
    throw new PatchError(`${where} is not UTF-8 (${decl[1]})`);
  }
}

/** A whole small part as text (strict UTF-8; a byte order mark is kept so it is written back). */
function partText(data: Uint8Array, where: string): string {
  assertUtf8Head(data, where);
  try {
    return UTF8_STRICT.decode(data);
  } catch {
    throw new PatchError(`${where} is not valid UTF-8`);
  }
}

/** The child elements of an element body. Text between children must be white space. */
function splitXmlChildren(inner: string, where: string): XmlChild[] {
  const out: XmlChild[] = [];
  let p = 0;
  while (p < inner.length) {
    const lt = inner.indexOf('<', p);
    if (lt < 0 || inner.slice(p, lt).trim()) {
      if (inner.slice(p, lt < 0 ? inner.length : lt).trim()) throw new PatchError(`${where} has unexpected text`);
      if (lt < 0) break;
    }
    const gt = inner.indexOf('>', lt);
    const name = /^<([A-Za-z_][\w.-]*:)?([A-Za-z_][\w.-]*)/.exec(inner.slice(lt, gt + 1));
    if (gt < 0 || !name) throw new PatchError(`${where} is damaged`);
    let end = gt + 1;
    if (inner[gt - 1] !== '/') {
      const close = `</${name[1] ?? ''}${name[2]}>`;
      const at = inner.indexOf(close, gt);
      if (at < 0) throw new PatchError(`${where} is damaged`);
      end = at + close.length;
    }
    out.push({ local: name[2], open: inner.slice(lt, gt + 1), xml: inner.slice(lt, end) });
    p = end;
  }
  return out;
}

function parseXmlElement(xml: string, where: string): XmlElement {
  const gt = xml.indexOf('>');
  const open = xml.slice(0, gt + 1);
  const qname = /^<([^\s/>]+)/.exec(open)?.[1];
  if (gt < 0 || !qname) throw new PatchError(`${where} is damaged`);
  const inner = xml[gt - 1] === '/' ? '' : xml.slice(gt + 1, xml.lastIndexOf('</'));
  return { qname, attrs: parseXmlAttrs(open), children: splitXmlChildren(inner, where) };
}

function buildXmlElement(el: XmlElement): string {
  const body = el.children.map((child) => child.xml).join('');
  return body ? `<${el.qname}${emitXmlAttrs(el.attrs)}>${body}</${el.qname}>` : `<${el.qname}${emitXmlAttrs(el.attrs)}/>`;
}

/** Replaces (or removes, xml = null) the child `local`; a new child goes to its place in the schema order. */
function setXmlChild(el: XmlElement, local: string, xml: string | null, order: readonly string[]): void {
  const at = el.children.findIndex((child) => child.local === local);
  el.children = el.children.filter((child) => child.local !== local);
  if (xml === null) return;
  const child: XmlChild = { local, open: xml, xml };
  if (at >= 0) {
    el.children.splice(Math.min(at, el.children.length), 0, child);
    return;
  }
  const rank = order.indexOf(local);
  const before = el.children.findIndex((other) => order.indexOf(other.local) > rank);
  el.children.splice(before < 0 ? el.children.length : before, 0, child);
}

/**
 * Calls `found` for every occurrence of `needle` in buf[from, to), searching 8 MB windows with a yield between them
 * (one Buffer.indexOf over a 200 MB part would block the event loop too long).
 */
async function forEachOccurrence(buf: Buffer, needle: Buffer, from: number, to: number, onYield: SaveYieldHook | undefined, found: (at: number) => void): Promise<void> {
  const WINDOW = 8 << 20;
  for (let pos = from; pos < to; pos += WINDOW) {
    const window = buf.subarray(pos, Math.min(to, pos + WINDOW + needle.length - 1));
    for (let i = window.indexOf(needle); i >= 0 && i < WINDOW; i = window.indexOf(needle, i + 1)) found(pos + i);
    if (to - from > WINDOW) await saveYield(onYield);
  }
}

// ----- package map -----

interface XlsxRel {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

interface XlsxSheetRef {
  name: string;
  /** The <sheet sheetId> attribute (SheetId = 's' + sheetId). */
  sheetId: number;
  /** Zip entry name of the sheet part (undefined when the relationship or the part is missing). */
  part?: string;
  /** Relationship type (…/worksheet, …/chartsheet, …). */
  type: string;
}

interface XlsxPackage {
  zip: ZipPackage;
  wbPath: string;
  wbXml: string;
  wbRelsPath: string;
  wbRelsXml: string;
  ctXml: string;
  sheets: XlsxSheetRef[];
  sstPath?: string;
  stylesPath?: string;
  /** calcChain parts: the workbook relationship target and any part with the calcChain content type. */
  calcChainPaths: string[];
  /** Strict Open XML (purl.oclc.org namespaces): not patchable. */
  strict: boolean;
}

const CALC_CHAIN_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml';

function relsPartOf(part: string): string {
  const i = part.lastIndexOf('/');
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
}

/** Zip entry name of a relationship target (relative to `fromPart`, or absolute). */
function resolvePartTarget(fromPart: string, target: string): string {
  const joined = target.startsWith('/') ? target.slice(1) : fromPart.slice(0, fromPart.lastIndexOf('/') + 1) + target;
  const out: string[] = [];
  for (const seg of joined.split('/')) {
    if (seg === '..') out.pop();
    else if (seg !== '.' && seg !== '') out.push(seg);
  }
  return out.join('/');
}

/** The exact entry name for a part name (case-insensitive; percent-encoded names tried decoded too). */
function entryNameOf(zip: ZipPackage, name: string): string | undefined {
  const entry = zip.get(name);
  if (entry) return entry.name;
  try {
    return zip.get(decodeURIComponent(name))?.name;
  } catch {
    return undefined;
  }
}

function parseRels(text: string): XlsxRel[] {
  const rels: XlsxRel[] = [];
  for (const m of text.matchAll(/<(?:[\w.-]+:)?Relationship\b[^>]*>/g)) {
    const attrs = parseXmlAttrs(m[0]);
    rels.push({
      id: xmlAttrText(attrs, 'Id') ?? '',
      type: xmlAttrText(attrs, 'Type') ?? '',
      target: xmlAttrText(attrs, 'Target') ?? '',
      external: xmlAttrText(attrs, 'TargetMode') === 'External',
    });
  }
  return rels;
}

async function readPartText(zip: ZipPackage, name: string, onYield?: SaveYieldHook): Promise<string | undefined> {
  const entry = zip.get(name);
  return entry ? partText(await readEntry(zip, entry, onYield), name) : undefined;
}

/** Reads the package map: workbook, its relationships, sheets (sheetId → part), sharedStrings, styles, calcChain. */
async function openXlsxPackage(zip: ZipPackage, onYield?: SaveYieldHook): Promise<XlsxPackage> {
  const rootRels = await readPartText(zip, '_rels/.rels', onYield);
  if (rootRels === undefined) throw new PatchError('it has no package relationships (_rels/.rels)');
  const office = parseRels(rootRels).find((rel) => !rel.external && /\/officeDocument$/.test(rel.type));
  const wbPath = office && entryNameOf(zip, resolvePartTarget('', office.target));
  const wbXml = wbPath && (await readPartText(zip, wbPath, onYield));
  if (!wbPath || !wbXml) throw new PatchError('it has no workbook part');
  const wbRelsPath = entryNameOf(zip, relsPartOf(wbPath));
  const wbRelsXml = wbRelsPath && (await readPartText(zip, wbRelsPath, onYield));
  if (!wbRelsPath || !wbRelsXml) throw new PatchError('it has no workbook relationships');
  const ctXml = await readPartText(zip, '[Content_Types].xml', onYield);
  if (ctXml === undefined) throw new PatchError('it has no content types part');
  const P = xmlRootPrefix(wbXml, 'workbook', wbPath);
  const rootTag = new RegExp(`<${regexEscape(P)}workbook\\b[^>]*>`).exec(wbXml)?.[0] ?? '';
  const rels = parseRels(wbRelsXml).filter((rel) => !rel.external);
  const sheets: XlsxSheetRef[] = [];
  for (const m of wbXml.matchAll(new RegExp(`<${regexEscape(P)}sheet\\b[^>]*>`, 'g'))) {
    const attrs = parseXmlAttrs(m[0]);
    const ridName = [...attrs.keys()].find((key) => /(^|:)id$/.test(key));
    const rid = ridName ? xmlAttrText(attrs, ridName) : undefined;
    const rel = rid !== undefined ? rels.find((x) => x.id === rid) : undefined;
    sheets.push({
      name: xmlAttrText(attrs, 'name') ?? '',
      sheetId: Number(xmlAttrText(attrs, 'sheetId')),
      part: rel ? entryNameOf(zip, resolvePartTarget(wbPath, rel.target)) : undefined,
      type: rel?.type ?? '',
    });
  }
  const relPart = (suffix: string): string | undefined => {
    const rel = rels.find((x) => x.type.endsWith(suffix));
    return rel ? entryNameOf(zip, resolvePartTarget(wbPath, rel.target)) : undefined;
  };
  const calcChainPaths = new Set<string>();
  const chainRel = relPart('/calcChain');
  if (chainRel) calcChainPaths.add(chainRel);
  for (const m of ctXml.matchAll(/<(?:[\w.-]+:)?Override\b[^>]*>/g)) {
    const attrs = parseXmlAttrs(m[0]);
    const name = xmlAttrText(attrs, 'PartName');
    const entry = name && xmlAttrText(attrs, 'ContentType') === CALC_CHAIN_CONTENT_TYPE ? entryNameOf(zip, resolvePartTarget('', name)) : undefined;
    if (entry) calcChainPaths.add(entry);
  }
  return {
    zip, wbPath, wbXml, wbRelsPath, wbRelsXml, ctXml, sheets,
    sstPath: relPart('/sharedStrings'),
    stylesPath: relPart('/styles'),
    calcChainPaths: [...calcChainPaths],
    strict: /purl\.oclc\.org\/ooxml\/spreadsheetml\/main/.test(rootTag),
  };
}

// ----- sheet cells -----

/** Where <sheetData> is in a sheet part, plus the tag bytes used to walk it. */
interface SheetXmlLayout {
  P: string;
  where: string;
  sdOpen: number;
  sdOpenEnd: number;
  sdSelfClosing: boolean;
  /** Offset of </sheetData> (= sdOpenEnd when self-closing). */
  sdClose: number;
  rowTag: Buffer;
  rowEndTag: Buffer;
}

interface RowSpan {
  start: number;
  /** Offset just after the start tag. */
  openEnd: number;
  end: number;
  /** 0-based row index. */
  r: number;
  selfClosing: boolean;
  /** The start tag (ASCII). */
  tag: string;
}

interface CellSpan {
  c: number;
  start: number;
  end: number;
}

const ROW_NUMBER_RE = /\sr\s*=\s*["'](\d+)["']/;
const CELL_REF_ATTR_RE = /\sr\s*=\s*["']([A-Za-z]{1,3})(\d{1,7})["']/;

/** Offset of the next start tag `tag` (bytes of `<P:name`) in buf[from, end), or -1. */
function findStartTag(buf: Buffer, tag: Buffer, from: number, end: number): number {
  for (let pos = from; ;) {
    const window = buf.subarray(pos, end);
    const i = window.indexOf(tag);
    if (i < 0 || pos + i + tag.length >= end) return -1;
    if (isXmlNameEnd(buf[pos + i + tag.length])) return pos + i;
    pos += i + tag.length;
  }
}

/** Offset of the first `needle` in buf[from, end), or -1; big ranges are searched in 8 MB windows with a yield between. */
async function indexOfCooperative(buf: Buffer, needle: Buffer, from: number, onYield?: SaveYieldHook): Promise<number> {
  const WINDOW = 8 << 20;
  for (let pos = from; pos < buf.length; pos += WINDOW) {
    const i = buf.subarray(pos, Math.min(buf.length, pos + WINDOW + needle.length - 1)).indexOf(needle);
    if (i >= 0) return pos + i;
    if (buf.length - from > WINDOW) await saveYield(onYield);
  }
  return -1;
}

/**
 * Where <sheetData> is in a sheet part. The search for </sheetData> runs in windows with yields (one indexOf over a
 * 200 MB part blocks the event loop for 100-200 ms).
 */
async function sheetLayout(buf: Buffer, where: string, onYield?: SaveYieldHook): Promise<SheetXmlLayout> {
  assertUtf8Head(buf, where);
  const P = xmlRootPrefix(maskXmlMarkup(buf.toString('latin1', 0, Math.min(buf.length, 16384)), false), 'worksheet', where);
  // The locator walks bytes, not an XML tree: a comment in the head could hold a fake <sheetData> (the edit would go into
  // the comment). So a <sheetData> inside a comment or CDATA section of the head is skipped; comments stay as they are.
  const sdTag = Buffer.from(`<${P}sheetData`);
  let sdOpen = -1;
  for (let pos = 0; ;) {
    const sd = findStartTag(buf, sdTag, pos, buf.length);
    if (sd < 0) throw new PatchError(`${where} has no cell data (<sheetData>)`);
    let skipTo = -1;
    for (let p = pos; ;) {
      const window = buf.subarray(p, sd);
      const a = window.indexOf('<!--');
      const b = window.indexOf('<![CDATA[');
      const i = a < 0 ? b : b < 0 ? a : Math.min(a, b);
      if (i < 0) break;
      const isComment = i === a;
      const close = buf.indexOf(isComment ? '-->' : ']]>', p + i + (isComment ? 4 : 9));
      if (close < 0) throw new PatchError(`${where} has an XML comment or CDATA section that is not closed`);
      const end = close + 3;
      if (end > sd) {
        skipTo = end;
        break;
      }
      p = end;
    }
    if (skipTo < 0) {
      sdOpen = sd;
      break;
    }
    pos = skipTo;
  }
  maskXmlMarkup(buf.toString('latin1', 0, sdOpen), true, where);
  const gt = buf.indexOf(0x3e, sdOpen);
  if (gt < 0) throw new PatchError(`${where} is damaged`);
  const sdSelfClosing = buf[gt - 1] === 0x2f;
  const sdClose = sdSelfClosing ? gt + 1 : await indexOfCooperative(buf, Buffer.from(`</${P}sheetData>`), gt, onYield);
  if (sdClose < 0) throw new PatchError(`${where} is damaged (no </sheetData>)`);
  return { P, where, sdOpen, sdOpenEnd: gt + 1, sdSelfClosing, sdClose, rowTag: Buffer.from(`<${P}row`), rowEndTag: Buffer.from(`</${P}row>`) };
}

/**
 * Layout + row spans of a sheet part, by its buffer (the bytes never change): the build walks the original part, the check
 * walks the original and the new part; each walk of the 191 MB part of large.xlsx took 0.3-0.5 s. Same walk, same result.
 */
const sheetRowsMemo = new WeakMap<Buffer, { L: SheetXmlLayout; rows: RowSpan[] }>();

/** The row starting at `rs`. Rows without a row number are refused (§4.7: hard read-only). */
function readRowAt(buf: Buffer, L: SheetXmlLayout, rs: number): RowSpan {
  const gt = buf.indexOf(0x3e, rs);
  if (gt < 0 || gt >= L.sdClose) throw new PatchError(`${L.where} is damaged`);
  const selfClosing = buf[gt - 1] === 0x2f;
  let end = gt + 1;
  if (!selfClosing) {
    const close = buf.indexOf(L.rowEndTag, gt);
    if (close < 0 || close >= L.sdClose) throw new PatchError(`${L.where} is damaged (a row is not closed)`);
    end = close + L.rowEndTag.length;
  }
  const tag = buf.toString('latin1', rs, gt + 1);
  const m = ROW_NUMBER_RE.exec(tag);
  if (!m) throw new PatchError(`${L.where} has rows without a row number`);
  const r = parseInt(m[1], 10) - 1;
  if (!(r >= 0 && r < MAX_ROWS)) throw new PatchError(`${L.where} has an invalid row number (${m[1]})`);
  return { start: rs, openEnd: gt + 1, end, r, selfClosing, tag };
}

/** The cells of a row body (text between the row tags): column, offsets. Checks order and row numbers. */
function parseRowCells(body: string, P: string, r: number, where: string): CellSpan[] {
  const cells: CellSpan[] = [];
  const cTag = `<${P}c`;
  const cEnd = `</${P}c>`;
  let p = 0;
  let prevC = -1;
  for (;;) {
    const i = body.indexOf(cTag, p);
    if (i < 0) break;
    if (!isXmlNameEnd(body.charCodeAt(i + cTag.length))) {
      p = i + cTag.length;
      continue;
    }
    const gt = body.indexOf('>', i);
    if (gt < 0) throw new PatchError(`${where} is damaged (row ${r + 1})`);
    let end = gt + 1;
    if (body[gt - 1] !== '/') {
      const close = body.indexOf(cEnd, gt);
      if (close < 0) throw new PatchError(`${where} is damaged (row ${r + 1})`);
      end = close + cEnd.length;
    }
    const ref = CELL_REF_ATTR_RE.exec(body.slice(i, gt + 1));
    let c = prevC + 1;
    if (ref) {
      c = colToIndex(ref[1]);
      if (parseInt(ref[2], 10) - 1 !== r) throw new PatchError(`${where} has cell ${ref[1]}${ref[2]} inside row ${r + 1}`);
      if (c < 0 || c >= MAX_COLS) throw new PatchError(`${where} has an invalid cell reference (${ref[1]}${ref[2]})`);
    }
    if (c <= prevC || c >= MAX_COLS) throw new PatchError(`${where} has cells out of order in row ${r + 1}`);
    prevC = c;
    cells.push({ c, start: i, end });
    p = end;
  }
  return cells;
}

/** Style index of each column from <cols> (0 = none). */
function columnStyles(buf: Buffer, L: SheetXmlLayout): (c: number) => number {
  return columnStylesOfHead(buf.toString('latin1', 0, L.sdOpen), L.P);
}

/** columnStyles of a sheet head given as text (everything before <sheetData>). */
function columnStylesOfHead(text: string, P: string): (c: number) => number {
  const head = maskXmlMarkup(text, false);
  const cols: { min: number; max: number; style: number }[] = [];
  for (const m of head.matchAll(new RegExp(`<${regexEscape(P)}col\\b[^>]*>`, 'g'))) {
    const attrs = parseXmlAttrs(m[0]);
    const style = Number(xmlAttrText(attrs, 'style') ?? 0);
    if (style > 0) cols.push({ min: Number(xmlAttrText(attrs, 'min')), max: Number(xmlAttrText(attrs, 'max')), style });
  }
  return (c: number): number => cols.find((col) => c + 1 >= col.min && c + 1 <= col.max)?.style ?? 0;
}

function decodeRowText(buf: Buffer, row: RowSpan, where: string): string {
  try {
    return UTF8_STRICT.decode(buf.subarray(row.start, row.end));
  } catch {
    throw new PatchError(`${where} row ${row.r + 1} is not valid UTF-8`);
  }
}

/**
 * Builds the new XML of one cell from its old XML (undefined = no cell yet) and the cell's style inherited from its
 * row or column (used for a new cell). null = the cell is removed.
 */
type CellPatchFn = (oldXml: string | undefined, r: number, c: number, inheritS: number) => string | null;

/**
 * Changes the attributes of one row (rowProps, P4): gets the attributes of its start tag (only `r` for a row that does
 * not exist yet) and changes them in place.
 */
type RowTagFn = (attrs: Map<string, XmlAttr>) => void;

/** What patchSheetCells changes besides cells: row start tags, and the text before <sheetData> / after </sheetData>. */
interface SheetPatchExtras {
  rowTags?: ReadonlyMap<number, RowTagFn>;
  /** New text of buf[0, sdOpen) (sheetLayout: everything before <sheetData>). */
  head?: string;
  /** New text of buf[tailStart, end) (everything after </sheetData>, or after <sheetData/>). */
  tail?: string;
  /** Column styles for new cells (default: from the head in `buf`). */
  colStyle?: (c: number) => number;
}

/** Offset just after </sheetData> (or after a self-closing <sheetData/>). */
function sheetTailStart(L: SheetXmlLayout): number {
  return L.sdSelfClosing ? L.sdOpenEnd : L.sdClose + Buffer.byteLength(`</${L.P}sheetData>`);
}

/**
 * Patches the cells of one sheet part. `rows`: 0-based row → (0-based column → patch function). Returns the new
 * part as slices (unchanged regions are views of `buf`, no copy). All rows are walked (yielding every `yieldEvery`
 * rows or SAVE_SLICE_MS) so rows out of order anywhere in the part are refused. `x` (P4): row start tags, head, tail.
 */
async function patchSheetCells(
  buf: Buffer,
  L: SheetXmlLayout,
  rows: ReadonlyMap<number, ReadonlyMap<number, CellPatchFn>>,
  o: { yieldEvery: number; onYield?: SaveYieldHook },
  x: SheetPatchExtras = {},
): Promise<{ parts: Buffer[]; changed: boolean }> {
  const P = L.P;
  const colStyle = x.colStyle ?? columnStyles(buf, L);
  const tailStart = sheetTailStart(L);
  const headBuf = x.head === undefined ? undefined : Buffer.from(x.head, 'utf8');
  const tailBuf = x.tail === undefined ? undefined : Buffer.from(x.tail, 'utf8');
  const headChanged = headBuf !== undefined && buf.compare(headBuf, 0, headBuf.length, 0, L.sdOpen) !== 0;
  const tailChanged = tailBuf !== undefined && buf.compare(tailBuf, 0, tailBuf.length, tailStart, buf.length) !== 0;
  const wanted = [...new Set([...rows.keys(), ...(x.rowTags?.keys() ?? [])])].sort((a, b) => a - b);
  const newCells = (r: number, inherit: (c: number) => number): string => {
    const fns = rows.get(r);
    if (!fns) return '';
    let cells = '';
    for (const c of [...fns.keys()].sort((a, b) => a - b)) cells += fns.get(c)?.(undefined, r, c, inherit(c)) ?? '';
    return cells;
  };
  const newRow = (r: number): string => {
    const attrs = new Map<string, XmlAttr>([['r', { value: String(r + 1), quote: '"' }]]);
    x.rowTags?.get(r)?.(attrs);
    const custom = xmlAttrText(attrs, 'customFormat');
    const rowStyle = custom === '1' || custom === 'true' ? Number(xmlAttrText(attrs, 's') ?? 0) : undefined;
    const cells = newCells(r, rowStyle === undefined ? colStyle : () => rowStyle);
    if (!cells && attrs.size === 1) return '';
    return cells ? `<${P}row${emitXmlAttrs(attrs)}>${cells}</${P}row>` : `<${P}row${emitXmlAttrs(attrs)}/>`;
  };
  if (L.sdSelfClosing) {
    const rowsXml = wanted.map(newRow).join('');
    if (!rowsXml && !headChanged && !tailChanged) return { parts: [buf], changed: false };
    return {
      parts: [
        headBuf ?? buf.subarray(0, L.sdOpen),
        rowsXml ? Buffer.from(`<${P}sheetData>${rowsXml}</${P}sheetData>`, 'utf8') : buf.subarray(L.sdOpen, L.sdOpenEnd),
        tailBuf ?? buf.subarray(tailStart),
      ],
      changed: true,
    };
  }
  const out: Buffer[] = [];
  let changed = headChanged || tailChanged;
  let copyFrom = 0;
  if (headBuf) {
    out.push(headBuf);
    copyFrom = L.sdOpen;
  }
  let pos = L.sdOpenEnd;
  let prevR = -1;
  let wi = 0;
  const walked: RowSpan[] = [];
  const step = saveSlicer(o.onYield, o.yieldEvery);
  const emitNew = (r: number, at: number): void => {
    const xml = newRow(r);
    if (!xml) return;
    out.push(buf.subarray(copyFrom, at));
    copyFrom = at;
    out.push(Buffer.from(xml, 'utf8'));
    changed = true;
  };
  for (;;) {
    const rs = findStartTag(buf, L.rowTag, pos, L.sdClose);
    if (rs < 0) break;
    const row = readRowAt(buf, L, rs);
    if (row.r <= prevR) throw new PatchError(`${L.where} has rows out of order (row ${row.r + 1})`);
    prevR = row.r;
    walked.push(row);
    while (wi < wanted.length && wanted[wi] < row.r) emitNew(wanted[wi++], rs);
    if (wi < wanted.length && wanted[wi] === row.r) {
      const fns = rows.get(row.r);
      const oldXml = decodeRowText(buf, row, L.where);
      let rowXml = oldXml;
      let span = row;
      const tagFn = x.rowTags?.get(row.r);
      if (tagFn) {
        const attrs = parseXmlAttrs(row.tag);
        tagFn(attrs);
        const tag = `<${P}row${emitXmlAttrs(attrs)}${row.selfClosing ? '/>' : '>'}`;
        if (tag !== row.tag) {
          rowXml = tag + oldXml.slice(row.tag.length);
          span = { ...row, tag };
        }
      }
      const newXml = fns ? patchRowXml(rowXml, span, fns, P, colStyle, L.where) : rowXml;
      if (newXml !== oldXml) {
        out.push(buf.subarray(copyFrom, rs));
        out.push(Buffer.from(newXml, 'utf8'));
        copyFrom = row.end;
        changed = true;
      }
      wi++;
    }
    pos = row.end;
    const pause = step();
    if (pause) await pause;
  }
  while (wi < wanted.length) emitNew(wanted[wi++], L.sdClose);
  sheetRowsMemo.set(buf, { L, rows: walked });
  if (!changed) return { parts: [buf], changed: false };
  if (tailBuf) {
    out.push(buf.subarray(copyFrom, tailStart), tailBuf);
  } else {
    out.push(buf.subarray(copyFrom));
  }
  return { parts: out, changed };
}

/** Re-emits one row: unchanged cells keep their exact text; patched cells are replaced or inserted in column order. */
function patchRowXml(rowXml: string, row: RowSpan, fns: ReadonlyMap<number, CellPatchFn>, P: string, colStyle: (c: number) => number, where: string): string {
  const rowAttrs = parseXmlAttrs(row.tag);
  const custom = xmlAttrText(rowAttrs, 'customFormat');
  const rowStyle = custom === '1' || custom === 'true' ? Number(xmlAttrText(rowAttrs, 's') ?? 0) : undefined;
  const inherit = (c: number): number => rowStyle ?? colStyle(c);
  const pending = [...fns.keys()].sort((a, b) => a - b);
  const run = (c: number, oldXml: string | undefined): string => fns.get(c)?.(oldXml, row.r, c, inherit(c)) ?? '';
  if (row.selfClosing) {
    const cells = pending.map((c) => run(c, undefined)).join('');
    return cells ? `${row.tag.slice(0, -2).replace(/\s+$/, '')}>${cells}</${P}row>` : rowXml;
  }
  const open = row.tag.length;
  const close = rowXml.lastIndexOf(`</${P}row>`);
  const body = rowXml.slice(open, close);
  const cells = parseRowCells(body, P, row.r, where);
  let res = rowXml.slice(0, open);
  let from = 0;
  let k = 0;
  for (const cell of cells) {
    while (k < pending.length && pending[k] < cell.c) {
      res += body.slice(from, cell.start) + run(pending[k++], undefined);
      from = cell.start;
    }
    if (k < pending.length && pending[k] === cell.c) {
      res += body.slice(from, cell.start) + run(pending[k++], body.slice(cell.start, cell.end));
      from = cell.end;
    }
  }
  if (k < pending.length) {
    const tail = Math.max(from, cells.length ? cells[cells.length - 1].end : 0);
    res += body.slice(from, tail);
    from = tail;
    while (k < pending.length) res += run(pending[k++], undefined);
  }
  return res + body.slice(from) + rowXml.slice(close);
}

/** Multi-cell array or data-table formula ranges of a sheet part (their cells cannot be changed one by one). */
async function findArrayRanges(buf: Buffer, L: SheetXmlLayout, onYield?: SaveYieldHook): Promise<{ range: Range; ref: string }[]> {
  const out: { range: Range; ref: string }[] = [];
  const fTag = new RegExp(`^<${regexEscape(L.P)}f[\\s/>]`);
  for (const word of ['array', 'dataTable']) {
    await forEachOccurrence(buf, Buffer.from(word), L.sdOpenEnd, L.sdClose, onYield, (at) => {
      const lt = buf.lastIndexOf(0x3c, at);
      const gt = buf.indexOf(0x3e, at);
      if (lt < 0 || gt < 0 || gt - lt > 4096) return;
      const tag = buf.toString('utf8', lt, gt + 1);
      if (!fTag.test(tag)) return;
      const attrs = parseXmlAttrs(tag);
      const ref = xmlAttrText(attrs, 'ref');
      if (xmlAttrText(attrs, 't') !== word || !ref) return;
      const range = decodeRange(ref);
      if (!range) throw new PatchError(`${L.where} has an array formula with an invalid range (${ref})`);
      if (range.r0 !== range.r1 || range.c0 !== range.c1) out.push({ range, ref });
    });
  }
  return out;
}

/** Cells of the shared formula `si`: the master (has `ref`) and its clones. */
async function findSharedFormulaCells(buf: Buffer, L: SheetXmlLayout, si: string, onYield?: SaveYieldHook): Promise<{ r: number; c: number; master: boolean; formula: string }[]> {
  const out: { r: number; c: number; master: boolean; formula: string }[] = [];
  const fTag = new RegExp(`^<${regexEscape(L.P)}f[\\s/>]`);
  const cTag = Buffer.from(`<${L.P}c`);
  const seen = new Set<number>();
  // The needle is the attribute NAME only: XML allows spaces around '=' (`si = "0"`), parseXmlAttrs reads the value.
  for (const needle of ['si']) {
    await forEachOccurrence(buf, Buffer.from(needle), L.sdOpenEnd, L.sdClose, onYield, (at) => {
      const lt = buf.lastIndexOf(0x3c, at);
      if (seen.has(lt)) return;
      const gt = buf.indexOf(0x3e, at);
      if (lt < 0 || gt < 0 || !isXmlNameEnd(buf[at - 1])) return;
      const tag = buf.toString('utf8', lt, gt + 1);
      if (!fTag.test(tag)) return;
      const attrs = parseXmlAttrs(tag);
      if (xmlAttrText(attrs, 't') !== 'shared' || xmlAttrText(attrs, 'si') !== si) return;
      seen.add(lt);
      let cs = buf.lastIndexOf(cTag, lt);
      while (cs >= 0 && !isXmlNameEnd(buf[cs + cTag.length])) cs = buf.lastIndexOf(cTag, cs - 1);
      const cellTag = cs >= 0 ? buf.toString('latin1', cs, buf.indexOf(0x3e, cs) + 1) : '';
      const ref = CELL_REF_ATTR_RE.exec(cellTag);
      if (!ref) throw new PatchError(`${L.where} has a shared formula in a cell without a reference`);
      let formula = '';
      if (buf[gt - 1] !== 0x2f) {
        const close = buf.indexOf(`</${L.P}f>`, gt);
        formula = xmlUnescape(buf.toString('utf8', gt + 1, close));
      }
      out.push({ r: parseInt(ref[2], 10) - 1, c: colToIndex(ref[1]), master: attrs.has('ref'), formula });
    });
  }
  return out;
}

const VALUE_ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA']);
const CACHED_ERRORS = new Set([...VALUE_ERRORS, '#SPILL!', '#CALC!', '#FIELD!', '#BLOCKED!', '#CONNECT!', '#BUSY!', '#UNKNOWN!', '#EXTERNAL!', '#PYTHON!']);

/** What the cell patchers of one sheet share: prefix, lazy sharedStrings / styles, array ranges, de-share bookkeeping. */
interface CellPatchContext {
  P: string;
  where: string;
  /** undefined = the file has no sharedStrings part: strings are written inline. */
  sst(): SharedStringsPatch | undefined;
  styles(): StylesPatch;
  arrays: readonly { range: Range; ref: string }[];
  /** Shared-formula masters whose content a patch replaced (checked against their clones after the walk). */
  masters: { si: string; addr: string }[];
}

function numberText(value: number, where: string): string {
  if (typeof value !== 'number' || !Number.isFinite(value)) throw new PatchError(`${where}: not a finite number`);
  // Excel stores 0 for anything below its smallest normal number: refuse instead of changing the value silently.
  if (value !== 0 && Math.abs(value) < 2.2250738585072014e-308) throw new PatchError(`${where}: the number is too small for Excel`);
  return String(value);
}

/** Longest text of one Excel cell. */
const XLSX_MAX_TEXT_CHARS = 32_767;

/**
 * Why Excel would remove or repair this formula (file syntax), or undefined. Checks only what is certain: the length
 * limit, an unterminated quote and unbalanced parentheses (quotes and [brackets] are skipped).
 */
function formulaSyntaxProblem(formula: string): string | undefined {
  if (formula.length > FX_MAX_FORMULA_CHARS) return `the formula is longer than ${FX_MAX_FORMULA_CHARS} characters, the limit of Excel`;
  let depth = 0;
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      let j = i + 1;
      for (; j < formula.length; j++) {
        if (formula[j] !== ch) continue;
        if (formula[j + 1] === ch) j++; // a doubled quote is a quote character
        else break;
      }
      if (j >= formula.length) return 'the formula has a quote that is not closed';
      i = j;
    } else if (ch === '[') {
      let level = 1;
      i++;
      for (; i < formula.length && level > 0; i++) {
        if (formula[i] === '[') level++;
        else if (formula[i] === ']') level--;
      }
      i--;
    } else if (ch === '(') {
      depth++;
    } else if (ch === ')' && --depth < 0) {
      return 'the formula has a closing parenthesis without an opening one';
    }
  }
  return depth > 0 ? 'the formula has an opening parenthesis that is not closed' : undefined;
}

/** <v> (and the t attribute) for a value, or for the cached result of a formula (`cached` = true). */
function valueXml(value: FileValue, attrs: Map<string, XmlAttr>, ctx: CellPatchContext, where: string, cached: boolean): string {
  const P = ctx.P;
  switch (value.t) {
    case 'n':
      return `<${P}v>${numberText(value.v, where)}</${P}v>`;
    case 'b':
      if (typeof value.v !== 'boolean') throw new PatchError(`${where}: not a boolean`);
      setXmlAttr(attrs, 't', 'b');
      return `<${P}v>${value.v ? 1 : 0}</${P}v>`;
    case 'e':
      if (!(cached ? CACHED_ERRORS : VALUE_ERRORS).has(value.v)) throw new PatchError(`${where}: unknown error value ${String(value.v)}`);
      setXmlAttr(attrs, 't', 'e');
      return `<${P}v>${xmlEscapeText(value.v)}</${P}v>`;
    case 's': {
      if (typeof value.v !== 'string') throw new PatchError(`${where}: not a text`);
      if (value.v.length > XLSX_MAX_TEXT_CHARS) throw new PatchError(`${where}: the text is longer than ${XLSX_MAX_TEXT_CHARS} characters, the limit of one Excel cell`);
      if (cached) {
        setXmlAttr(attrs, 't', 'str');
        return `<${P}v>${escapeXstring(value.v, where)}</${P}v>`;
      }
      const sst = ctx.sst();
      if (sst) {
        setXmlAttr(attrs, 't', 's');
        return `<${P}v>${sst.add(value.v, where)}</${P}v>`;
      }
      setXmlAttr(attrs, 't', 'inlineStr');
      return `<${P}is><${P}t${needsSpacePreserve(value.v) ? ' xml:space="preserve"' : ''}>${escapeXstring(value.v, where)}</${P}t></${P}is>`;
    }
  }
  throw new PatchError(`${where}: unknown value type`);
}

/**
 * Applies one CellPatch to a cell (§4.3): value / clear keep `s`; a formula is written in file syntax with its
 * cached <v>; a cached-only patch keeps the <f> element bytes; style deltas derive a new xf from the cell's xf (a
 * new cell starts from its row/column style); `xf` = the cell format itself (resolveCellFormats). Refused: content changes of a cell with `vm` (picture / linked data
 * type) or inside a multi-cell array / data-table range. A shared-formula master is recorded for the de-share check.
 */
function applyCellPatch(oldXml: string | undefined, patch: CellPatch & { xf?: number }, r: number, c: number, inheritS: number, ctx: CellPatchContext): string | null {
  const P = ctx.P;
  const addr = indexToCol(c) + (r + 1);
  const where = `${ctx.where}!${addr}`;
  if (patch.value !== undefined && patch.formula !== undefined) throw new PatchError(`${where}: a value and a formula in one change`);
  const content = patch.value !== undefined || patch.formula !== undefined;
  let attrs = new Map<string, XmlAttr>();
  let inner = '';
  let children: XmlChild[] = [];
  if (oldXml !== undefined) {
    const gt = startTagEnd(oldXml);
    attrs = parseXmlAttrs(oldXml.slice(0, gt + 1));
    if (oldXml[gt - 1] !== '/') {
      inner = oldXml.slice(gt + 1, oldXml.length - `</${P}c>`.length);
      children = splitXmlChildren(inner, where);
    }
  }
  setXmlAttr(attrs, 'r', addr);
  const setStyle = (xf: number): void => {
    if (xf === 0) attrs.delete('s');
    else setXmlAttr(attrs, 's', String(xf));
  };
  if (patch.style?.length) {
    const base = oldXml !== undefined ? Number(xmlAttrText(attrs, 's') ?? 0) : inheritS;
    setStyle(ctx.styles().deriveXf(base, patch.style, where));
  } else if (patch.xf !== undefined) {
    setStyle(patch.xf);
  } else if (oldXml === undefined && inheritS > 0) {
    setStyle(inheritS);
  }
  const formulaChild = children.find((child) => child.local === 'f');
  const others = children.filter((child) => child.local !== 'f' && child.local !== 'v' && child.local !== 'is').map((child) => child.xml).join('');
  let body: string;
  if (content) {
    if (attrs.has('vm')) throw new PatchError(`${where} holds a picture or linked data type. Edit it in Excel.`);
    const array = ctx.arrays.find((a) => r >= a.range.r0 && r <= a.range.r1 && c >= a.range.c0 && c <= a.range.c1);
    if (array) throw new PatchError(`${where} is part of an array formula (${array.ref}). Edit it in Excel.`);
    if (formulaChild) {
      const fAttrs = parseXmlAttrs(formulaChild.open);
      if (xmlAttrText(fAttrs, 't') === 'shared' && fAttrs.has('ref')) ctx.masters.push({ si: xmlAttrText(fAttrs, 'si') ?? '', addr });
    }
    attrs.delete('t');
    attrs.delete('cm');
    attrs.delete('vm');
    if (patch.formula !== undefined) {
      const formula = patch.formula;
      if (typeof formula !== 'string' || !formula || formula.startsWith('=') || XML_INVALID_CHAR_RE.test(formula)) {
        throw new PatchError(`${where}: the formula must be in file syntax, without "=", and without control characters`);
      }
      const formulaProblem = formulaSyntaxProblem(formula);
      if (formulaProblem) throw new PatchError(`${where}: ${formulaProblem}`);
      body = `<${P}f>${xmlEscapeText(formula)}</${P}f>` + (patch.cached ? valueXml(patch.cached, attrs, ctx, where, true) : '');
    } else {
      body = patch.value ? valueXml(patch.value, attrs, ctx, where, false) : '';
    }
    body += others;
  } else if (patch.cached !== undefined) {
    if (!formulaChild) throw new PatchError(`${where} has no formula, so it cannot take a calculated value`);
    attrs.delete('t');
    body = formulaChild.xml + (patch.cached ? valueXml(patch.cached, attrs, ctx, where, true) : '') + others;
  } else {
    body = inner;
  }
  if (!body && !attrs.has('s') && inheritS === 0) return null; // an empty, unstyled cell is dropped
  const tag = `<${P}c${emitXmlAttrs(attrs)}`;
  return body ? `${tag}>${body}</${P}c>` : `${tag}/>`;
}

// ----- shared strings -----

/** sharedStrings.xml, append-only: new strings get new indexes; count / uniqueCount are updated. */
class SharedStringsPatch {
  private readonly P: string;
  private readonly baseCount: number;
  private readonly added: string[] = [];
  private readonly index = new Map<string, number>();

  constructor(private readonly text: string, private readonly where: string) {
    this.P = xmlRootPrefix(text, 'sst', where);
    let n = 0;
    const tag = `<${this.P}si`;
    for (let p = text.indexOf(tag); p >= 0; p = text.indexOf(tag, p + tag.length)) {
      if (isXmlNameEnd(text.charCodeAt(p + tag.length))) n++;
    }
    this.baseCount = n;
  }

  add(value: string, where: string): number {
    const known = this.index.get(value);
    if (known !== undefined) return known;
    const P = this.P;
    const i = this.baseCount + this.added.length;
    this.added.push(`<${P}si><${P}t${needsSpacePreserve(value) ? ' xml:space="preserve"' : ''}>${escapeXstring(value, where)}</${P}t></${P}si>`);
    this.index.set(value, i);
    return i;
  }

  get changed(): boolean {
    return this.added.length > 0;
  }

  toString(): string {
    const P = this.P;
    const m = new RegExp(`<${regexEscape(P)}sst\\b[^>]*>`).exec(this.text);
    if (!m) throw new PatchError(`${this.where} is damaged`);
    let open = m[0];
    open = open.replace(/(\suniqueCount\s*=\s*)(["'])\d*\2/, (_, pre: string, q: string) => `${pre}${q}${this.baseCount + this.added.length}${q}`);
    open = open.replace(/(\scount\s*=\s*)(["'])(\d*)\2/, (_, pre: string, q: string, n: string) => `${pre}${q}${Number(n) + this.added.length}${q}`);
    const after = m.index + m[0].length;
    if (open.endsWith('/>')) {
      return this.text.slice(0, m.index) + open.slice(0, -2).replace(/\s+$/, '') + '>' + this.added.join('') + `</${P}sst>` + this.text.slice(after);
    }
    const close = this.text.lastIndexOf(`</${P}sst>`);
    if (close < after) throw new PatchError(`${this.where} is damaged`);
    // New <si> go after the last existing <si>: the schema puts <extLst> last.
    const ext = this.text.slice(after, close).search(new RegExp(`<${regexEscape(P)}extLst\\b`));
    const at = ext >= 0 ? after + ext : close;
    return this.text.slice(0, m.index) + open + this.text.slice(after, at) + this.added.join('') + this.text.slice(at);
  }
}

// ----- styles -----

type StyleSectionName = 'numFmts' | 'fonts' | 'fills' | 'borders' | 'cellXfs';

interface StyleSection {
  start: number;
  openEnd: number;
  closeStart: number;
  end: number;
  open: string;
  items: string[];
  selfClosing: boolean;
}

const FONT_CHILD_ORDER = ['b', 'i', 'strike', 'condense', 'extend', 'outline', 'shadow', 'u', 'vertAlign', 'sz', 'color', 'name', 'family', 'charset', 'scheme'];
const BORDER_CHILD_ORDER = ['start', 'end', 'left', 'right', 'top', 'bottom', 'diagonal', 'vertical', 'horizontal'];
const XF_CHILD_ORDER = ['alignment', 'protection', 'extLst'];
const DELTA_BORDER_STYLES: ReadonlySet<string> = new Set(['thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair']);
const ARGB_RE = /^[0-9A-Fa-f]{8}$/;
/** Built-in number formats that may be used by id (locale-independent ones only). */
const BUILTIN_NUMFMT_IDS: Record<string, number> = { General: 0, '0': 1, '0.00': 2, '#,##0': 3, '#,##0.00': 4, '0%': 9, '0.00%': 10, '0.00E+00': 11, '# ?/?': 12, '# ??/??': 13, '@': 49 };
/** Excel refuses more cell formats than this. */
const MAX_CELL_XFS = 64000;

/** The children of a container element of styles.xml (for example the <font> items of <fonts>). */
function styleSection(text: string, masked: string, P: string, container: StyleSectionName, child: string, where: string): StyleSection | undefined {
  const m = new RegExp(`<${regexEscape(P)}${container}(?:\\s[^>]*?)?(/?)>`).exec(masked);
  if (!m) return undefined;
  const start = m.index;
  const openEnd = start + m[0].length;
  if (m[1] === '/') return { start, openEnd, closeStart: openEnd, end: openEnd, open: m[0], items: [], selfClosing: true };
  const closeTag = `</${P}${container}>`;
  const closeStart = masked.indexOf(closeTag, openEnd);
  if (closeStart < 0) throw new PatchError(`${where} is damaged (<${container}>)`);
  const body = text.slice(openEnd, closeStart);
  const maskedBody = masked.slice(openEnd, closeStart);
  const items: string[] = [];
  const tag = `<${P}${child}`;
  const endTag = `</${P}${child}>`;
  for (let p = 0; ;) {
    const i = maskedBody.indexOf(tag, p);
    if (i < 0) break;
    if (!isXmlNameEnd(maskedBody.charCodeAt(i + tag.length))) {
      p = i + tag.length;
      continue;
    }
    const gt = maskedBody.indexOf('>', i);
    const end = maskedBody[gt - 1] === '/' ? gt + 1 : maskedBody.indexOf(endTag, gt) + endTag.length;
    if (gt < 0 || end < gt) throw new PatchError(`${where} is damaged (<${child}>)`);
    items.push(body.slice(i, end));
    p = end;
  }
  return { start, openEnd, closeStart, end: closeStart + closeTag.length, open: m[0], items, selfClosing: false };
}

/** Later deltas override earlier ones property by property (every StyleDelta property is an absolute "set"). */
function mergeStyleDeltas(deltas: readonly StyleDelta[]): StyleDelta {
  const out: StyleDelta = {};
  for (const delta of deltas) {
    const border = delta.border ? { ...out.border, ...delta.border } : out.border;
    Object.assign(out, delta);
    if (border) out.border = border;
  }
  return out;
}

/** A border line of an xf (StylesPatch.borderLine): the element text, and for a diagonal its direction attributes. */
interface XfBorderLine {
  local: BorderLine;
  xml: string;
  up?: XmlAttr;
  down?: XmlAttr;
}

/** styles.xml, append-only: derived fonts / fills / borders / number formats / cell xfs are added (deduplicated). */
class StylesPatch {
  private readonly P: string;
  private readonly sec: Record<StyleSectionName, StyleSection | undefined>;
  private readonly added: Record<StyleSectionName, string[]> = { numFmts: [], fonts: [], fills: [], borders: [], cellXfs: [] };
  private readonly memo = new Map<string, number>();
  /** Highest numFmtId used anywhere in the part (numFmts, xfs, dxfs): a new custom format gets a higher id. */
  private readonly maxNumFmtId: number;

  /** The text with comments and CDATA blanked out (same offsets): every search runs on this, every cut on `text`. */
  private readonly masked: string;

  constructor(private readonly text: string, private readonly where: string) {
    const masked = (this.masked = maskXmlMarkup(text, true, where));
    let maxId = 163;
    for (const m of masked.matchAll(/\snumFmtId\s*=\s*["'](\d+)["']/g)) maxId = Math.max(maxId, Number(m[1]));
    this.maxNumFmtId = maxId;
    const P = (this.P = xmlRootPrefix(masked, 'styleSheet', where));
    this.sec = {
      numFmts: styleSection(text, masked, P, 'numFmts', 'numFmt', where),
      fonts: styleSection(text, masked, P, 'fonts', 'font', where),
      fills: styleSection(text, masked, P, 'fills', 'fill', where),
      borders: styleSection(text, masked, P, 'borders', 'border', where),
      cellXfs: styleSection(text, masked, P, 'cellXfs', 'xf', where),
    };
    if (!this.sec.fonts || !this.sec.fills || !this.sec.cellXfs) throw new PatchError(`${where} has no fonts, fills or cell formats`);
  }

  /** True when a comment or CDATA section sits inside a font, fill, border, numFmt or xf item (the item parser cannot read it). */
  hasMarkupInItems(): boolean {
    for (const name of Object.keys(this.sec) as StyleSectionName[]) {
      for (const item of this.sec[name]?.items ?? []) if (maskXmlMarkup(item, false) !== item) return true;
    }
    return false;
  }

  private count(name: StyleSectionName): number {
    return (this.sec[name]?.items.length ?? 0) + this.added[name].length;
  }

  private item(name: StyleSectionName, i: number): string | undefined {
    const base = this.sec[name]?.items ?? [];
    return i < base.length ? base[i] : this.added[name][i - base.length];
  }

  /** Index of an item with exactly this XML, appending it when there is none. */
  private push(name: StyleSectionName, xml: string): number {
    const base = this.sec[name]?.items ?? [];
    const found = base.indexOf(xml);
    if (found >= 0) return found;
    const added = this.added[name].indexOf(xml);
    if (added >= 0) return base.length + added;
    this.added[name].push(xml);
    return this.count(name) - 1;
  }

  /** The xf that is xf `base` with the deltas applied (in order). Existing xfs never change. */
  deriveXf(base: number, deltas: readonly StyleDelta[], where: string): number {
    const key = `${base}|${JSON.stringify(deltas)}`;
    const memo = this.memo.get(key);
    if (memo !== undefined) return memo;
    const P = this.P;
    const xfXml = Number.isInteger(base) && base >= 0 ? this.item('cellXfs', base) : undefined;
    if (xfXml === undefined) throw new PatchError(`${where}: the cell format ${base} does not exist`);
    const d = mergeStyleDeltas(deltas);
    const xf = parseXmlElement(xfXml, this.where);
    const idOf = (name: string): number => Number(xmlAttrText(xf.attrs, name) ?? 0);
    if (d.bold !== undefined || d.italic !== undefined || d.underline !== undefined || d.strike !== undefined || d.fontColor !== undefined) {
      const fontXml = this.item('fonts', idOf('fontId'));
      if (fontXml === undefined) throw new PatchError(`${where}: the font ${idOf('fontId')} does not exist`);
      const font = parseXmlElement(fontXml, this.where);
      const flag = (local: string, on: boolean | undefined): void => {
        if (on !== undefined) setXmlChild(font, local, on ? `<${P}${local}/>` : null, FONT_CHILD_ORDER);
      };
      flag('b', d.bold);
      flag('i', d.italic);
      flag('strike', d.strike);
      if (d.underline !== undefined) {
        if (d.underline !== null && d.underline !== 'single' && d.underline !== 'double') throw new PatchError(`${where}: unknown underline`);
        setXmlChild(font, 'u', d.underline === null ? null : d.underline === 'double' ? `<${P}u val="double"/>` : `<${P}u/>`, FONT_CHILD_ORDER);
      }
      if (d.fontColor !== undefined) {
        if (d.fontColor !== null && !ARGB_RE.test(d.fontColor)) throw new PatchError(`${where}: invalid font colour`);
        setXmlChild(font, 'color', d.fontColor === null ? null : `<${P}color rgb="${d.fontColor.toUpperCase()}"/>`, FONT_CHILD_ORDER);
      }
      setXmlAttr(xf.attrs, 'fontId', String(this.push('fonts', buildXmlElement(font))));
      setXmlAttr(xf.attrs, 'applyFont', '1');
    }
    if (d.fill !== undefined) {
      if (d.fill !== null && !ARGB_RE.test(d.fill)) throw new PatchError(`${where}: invalid fill colour`);
      let fillId: number;
      if (d.fill === null) {
        const first = this.item('fills', 0) ?? '';
        fillId = /patternType\s*=\s*["']none["']/.test(first) ? 0 : this.push('fills', `<${P}fill><${P}patternFill patternType="none"/></${P}fill>`);
      } else {
        fillId = this.push('fills', `<${P}fill><${P}patternFill patternType="solid"><${P}fgColor rgb="${d.fill.toUpperCase()}"/><${P}bgColor indexed="64"/></${P}patternFill></${P}fill>`);
      }
      setXmlAttr(xf.attrs, 'fillId', String(fillId));
      setXmlAttr(xf.attrs, 'applyFill', '1');
    }
    if (d.border) {
      const borderXml = this.item('borders', idOf('borderId'));
      if (borderXml === undefined) throw new PatchError(`${where}: the border ${idOf('borderId')} does not exist`);
      const border = parseXmlElement(borderXml, this.where);
      for (const side of ['left', 'right', 'top', 'bottom'] as const) {
        const value = d.border[side];
        if (value === undefined) continue;
        if (value !== null && (!DELTA_BORDER_STYLES.has(value.style) || (value.color !== undefined && !ARGB_RE.test(value.color)))) {
          throw new PatchError(`${where}: invalid border`);
        }
        const xml = value === null
          ? `<${P}${side}/>`
          : value.color
            ? `<${P}${side} style="${value.style}"><${P}color rgb="${value.color.toUpperCase()}"/></${P}${side}>`
            : `<${P}${side} style="${value.style}"/>`;
        setXmlChild(border, side, xml, BORDER_CHILD_ORDER);
      }
      setXmlAttr(xf.attrs, 'borderId', String(this.push('borders', buildXmlElement(border))));
      setXmlAttr(xf.attrs, 'applyBorder', '1');
    }
    if (d.hAlign !== undefined || d.vAlign !== undefined || d.wrap !== undefined) {
      const current = xf.children.find((child) => child.local === 'alignment');
      const align = current ? parseXmlAttrs(current.open) : new Map<string, XmlAttr>();
      if (d.hAlign !== undefined) {
        if (d.hAlign !== null && !['left', 'center', 'right', 'justify'].includes(d.hAlign)) throw new PatchError(`${where}: invalid alignment`);
        if (d.hAlign === null) align.delete('horizontal');
        else setXmlAttr(align, 'horizontal', d.hAlign);
      }
      if (d.vAlign !== undefined) {
        if (d.vAlign !== null && !['top', 'center', 'bottom'].includes(d.vAlign)) throw new PatchError(`${where}: invalid alignment`);
        if (d.vAlign === null) align.delete('vertical');
        else setXmlAttr(align, 'vertical', d.vAlign);
      }
      if (d.wrap !== undefined) {
        if (d.wrap) setXmlAttr(align, 'wrapText', '1');
        else align.delete('wrapText');
      }
      setXmlChild(xf, 'alignment', align.size ? `<${P}alignment${emitXmlAttrs(align)}/>` : null, XF_CHILD_ORDER);
      setXmlAttr(xf.attrs, 'applyAlignment', '1');
    }
    if (d.numFmt !== undefined) {
      setXmlAttr(xf.attrs, 'numFmtId', String(this.numFmtId(d.numFmt, where)));
      setXmlAttr(xf.attrs, 'applyNumberFormat', '1');
    }
    if (d.quotePrefix !== undefined) {
      if (d.quotePrefix) setXmlAttr(xf.attrs, 'quotePrefix', '1');
      else xf.attrs.delete('quotePrefix');
    }
    const index = this.push('cellXfs', buildXmlElement(xf));
    if (index >= MAX_CELL_XFS) throw new PatchError(`${where}: the file has too many cell formats`);
    this.memo.set(key, index);
    return index;
  }

  private borderOf(xf: XmlElement, where: string): XmlElement {
    const id = Number(xmlAttrText(xf.attrs, 'borderId') ?? 0);
    const xml = this.item('borders', id);
    if (xml === undefined) throw new PatchError(`${where}: the border ${id} does not exist`);
    return parseXmlElement(xml, this.where);
  }

  /** One line of the border of xf `index`, to be copied by withBorder; undefined = no line. */
  borderLine(index: number, line: BorderLine, where: string): XfBorderLine | undefined {
    const xfXml = this.item('cellXfs', index);
    if (xfXml === undefined) throw new PatchError(`${where}: the cell format ${index} does not exist`);
    const border = this.borderOf(parseXmlElement(xfXml, this.where), where);
    const child = border.children.find((c) => c.local === line);
    const style = child && xmlAttrText(parseXmlAttrs(child.open), 'style');
    if (!child || !style || style === 'none') return undefined;
    return line === 'diagonal' ? { local: line, xml: child.xml, up: border.attrs.get('diagonalUp'), down: border.attrs.get('diagonalDown') } : { local: line, xml: child.xml };
  }

  /** The xf that is xf `base` with its border replaced by these lines (none given = no border line). */
  withBorder(base: number, lines: { [line in BorderLine]?: XfBorderLine }, where: string): number {
    const key = `${base}|edges|${JSON.stringify(lines)}`;
    const memo = this.memo.get(key);
    if (memo !== undefined) return memo;
    const P = this.P;
    const xfXml = this.item('cellXfs', base);
    if (xfXml === undefined) throw new PatchError(`${where}: the cell format ${base} does not exist`);
    const xf = parseXmlElement(xfXml, this.where);
    const border = this.borderOf(xf, where);
    for (const line of ['left', 'right', 'top', 'bottom', 'diagonal'] as const) {
      const from = lines[line];
      const xml = from
        ? from.xml.replace(new RegExp(`^<${regexEscape(P + from.local)}(?=[\\s/>])`), `<${P}${line}`).replace(new RegExp(`</${regexEscape(P + from.local)}\\s*>$`), `</${P}${line}>`)
        : `<${P}${line}/>`;
      setXmlChild(border, line, xml, BORDER_CHILD_ORDER);
    }
    for (const [name, value] of [['diagonalUp', lines.diagonal?.up], ['diagonalDown', lines.diagonal?.down]] as const) {
      if (value) border.attrs.set(name, value);
      else border.attrs.delete(name);
    }
    setXmlAttr(xf.attrs, 'borderId', String(this.push('borders', buildXmlElement(border))));
    setXmlAttr(xf.attrs, 'applyBorder', '1');
    const index = this.push('cellXfs', buildXmlElement(xf));
    if (index >= MAX_CELL_XFS) throw new PatchError(`${where}: the file has too many cell formats`);
    this.memo.set(key, index);
    return index;
  }

  /**
   * Id of a number format code: an existing <numFmt> with that code, a built-in id, or a new id ≥ 164 that no part of
   * styles.xml uses yet (an xf may name a custom id that has no <numFmt>; reusing it would change those cells).
   */
  private numFmtId(code: string, where: string): number {
    if (typeof code !== 'string' || !code || code.length > 255 || XML_INVALID_CHAR_RE.test(code)) throw new PatchError(`${where}: invalid number format`);
    const items = (this.sec.numFmts?.items ?? []).concat(this.added.numFmts);
    const ids = new Set<number>();
    for (const item of items) {
      const attrs = parseXmlAttrs(item);
      const id = Number(xmlAttrText(attrs, 'numFmtId'));
      if (xmlAttrText(attrs, 'formatCode') === code && Number.isInteger(id)) return id;
      if (Number.isInteger(id)) ids.add(id);
    }
    const builtin = Object.hasOwn(BUILTIN_NUMFMT_IDS, code) ? BUILTIN_NUMFMT_IDS[code] : undefined;
    if (builtin !== undefined && !ids.has(builtin)) return builtin;
    const id = Math.max(this.maxNumFmtId, ...ids) + 1;
    this.added.numFmts.push(`<${this.P}numFmt numFmtId="${id}" formatCode="${xmlEscapeAttr(code)}"/>`);
    return id;
  }

  get changed(): boolean {
    return Object.values(this.added).some((list) => list.length > 0);
  }

  toString(): string {
    const P = this.P;
    let text = this.text;
    const withCount = (open: string, total: number): string =>
      /\scount\s*=/.test(open) ? open.replace(/(\scount\s*=\s*)(["'])\d*\2/, (_, pre: string, q: string) => `${pre}${q}${total}${q}`) : open.replace(/\s*(\/?)>$/, ` count="${total}"$1>`);
    // Apply from the end of the text backwards, so the offsets of earlier sections stay valid.
    const names = (Object.keys(this.sec) as StyleSectionName[]).filter((name) => this.sec[name] && this.added[name].length);
    names.sort((a, b) => (this.sec[b]?.start ?? 0) - (this.sec[a]?.start ?? 0));
    for (const name of names) {
      const s = this.sec[name];
      if (!s) continue;
      const open = withCount(s.open, s.items.length + this.added[name].length);
      const items = this.added[name].join('');
      text = s.selfClosing
        ? text.slice(0, s.start) + open.slice(0, -2).replace(/\s+$/, '') + '>' + items + `</${P}${name}>` + text.slice(s.end)
        : text.slice(0, s.start) + open + text.slice(s.openEnd, s.closeStart) + items + text.slice(s.closeStart);
    }
    if (!this.sec.numFmts && this.added.numFmts.length) {
      // Searched in the masked ORIGINAL: every edit above sits after the root start tag, so this offset is still right.
      const m = new RegExp(`<${regexEscape(P)}styleSheet\\b[^>]*>`).exec(this.masked);
      if (!m) throw new PatchError(`${this.where} is damaged`);
      const at = m.index + m[0].length;
      text = text.slice(0, at) + `<${P}numFmts count="${this.added.numFmts.length}">${this.added.numFmts.join('')}</${P}numFmts>` + text.slice(at);
    }
    return text;
  }
}

// ----- workbook -----

/** CT_Workbook children that come after <calcPr> (where a missing calcPr is inserted). */
const AFTER_CALC_PR = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'];

/** <calcPr fullCalcOnLoad="1"> with every other calc setting kept; calcPr is inserted in schema order when missing. */
function setFullCalcOnLoad(text: string, where: string): string {
  const P = xmlRootPrefix(text, 'workbook', where);
  const m = new RegExp(`<${regexEscape(P)}calcPr\\b[^>]*>`).exec(text);
  if (m) {
    const tag = m[0];
    const flag = /(\sfullCalcOnLoad\s*=\s*)(["'])([^"']*)\2/.exec(tag);
    if (flag && (flag[3] === '1' || flag[3] === 'true')) return text;
    const next = flag ? tag.replace(flag[0], `${flag[1]}${flag[2]}1${flag[2]}`) : tag.replace(/\s*(\/?)>$/, ' fullCalcOnLoad="1"$1>');
    return text.slice(0, m.index) + next + text.slice(m.index + tag.length);
  }
  let at = text.lastIndexOf(`</${P}workbook>`);
  if (at < 0) throw new PatchError(`${where} is damaged`);
  for (const name of AFTER_CALC_PR) {
    const i = text.search(new RegExp(`<${regexEscape(P)}${name}[\\s/>]`));
    if (i >= 0 && i < at) at = i;
  }
  return text.slice(0, at) + `<${P}calcPr fullCalcOnLoad="1"/>` + text.slice(at);
}

/** Removes the elements `<Name …/>` / `<Name …>…</Name>` (any prefix) for which `drop(attrs)` is true. */
function removeXmlElements(text: string, name: string, drop: (attrs: Map<string, XmlAttr>) => boolean): string {
  const re = new RegExp(`<((?:[\\w.-]+:)?)${name}\\b[^>]*?(?:/>|>[\\s\\S]*?</\\1${name}>)`, 'g');
  return text.replace(re, (element: string) => (drop(parseXmlAttrs(element.slice(0, element.indexOf('>') + 1))) ? '' : element));
}

/** [Content_Types].xml and workbook rels without the calcChain parts. */
function dropCalcChainRefs(ctXml: string, wbRelsXml: string, wbPath: string, chainPaths: readonly string[]): { ctXml: string; wbRelsXml: string } {
  const names = new Set(chainPaths.map((path) => path.toLowerCase()));
  return {
    ctXml: removeXmlElements(ctXml, 'Override', (attrs) => names.has(resolvePartTarget('', xmlAttrText(attrs, 'PartName') ?? '').toLowerCase())),
    wbRelsXml: removeXmlElements(wbRelsXml, 'Relationship', (attrs) =>
      xmlAttrText(attrs, 'TargetMode') !== 'External' && names.has(resolvePartTarget(wbPath, xmlAttrText(attrs, 'Target') ?? '').toLowerCase())),
  };
}

// ----- sheet head and tail -----
// (0.2.2 S3a) The P4 sheet-level ops change elements before <sheetData> (sheetPr, sheetViews, cols: the "head") and after
// </sheetData> (mergeCells: the "tail"). Both are small; they are edited as text and passed to patchSheetCells, so the
// rows in between are walked and copied once, as for cell edits.

/** A top-level element of a region of masked XML text: local name and [start, end) offsets. */
interface XmlSpan {
  local: string;
  start: number;
  end: number;
}

/**
 * The top-level elements in masked[from, to) (masked = maskXmlMarkup text). Elements with the same name nested inside
 * one another (mc:AlternateContent) are matched by depth. Text other than white space between them, or an element
 * that is not closed, throws a PatchError.
 */
function xmlTopElements(masked: string, from: number, to: number, where: string): XmlSpan[] {
  const out: XmlSpan[] = [];
  let p = from;
  while (p < to) {
    const lt = masked.indexOf('<', p);
    const stop = lt < 0 || lt >= to ? to : lt;
    if (masked.slice(p, stop).trim()) throw new PatchError(`${where} has unexpected text`);
    if (stop === to) break;
    const name = /^<([A-Za-z_][\w.-]*:)?([A-Za-z_][\w.-]*)/.exec(masked.slice(lt, lt + 256));
    const gt = startTagEnd(masked.slice(lt, to));
    if (!name || gt < 0) throw new PatchError(`${where} is damaged`);
    let end = lt + gt + 1;
    if (masked[lt + gt - 1] !== '/') {
      const qname = regexEscape((name[1] ?? '') + name[2]);
      const re = new RegExp(`<${qname}(?=[\\s/>])|</${qname}\\s*>`, 'g');
      re.lastIndex = end;
      let depth = 1;
      for (let m = re.exec(masked); m && m.index < to; m = re.exec(masked)) {
        if (m[0][1] === '/') {
          if (--depth === 0) {
            end = m.index + m[0].length;
            break;
          }
        } else {
          const tagEnd = startTagEnd(masked.slice(m.index, to));
          if (tagEnd < 0) break;
          if (masked[m.index + tagEnd - 1] !== '/') depth++;
        }
      }
      if (depth !== 0) throw new PatchError(`${where} is damaged (<${name[2]}> is not closed)`);
    }
    out.push({ local: name[2], start: lt, end });
    p = end;
  }
  return out;
}

/** Offset just after the root start tag (<worksheet …>) in a masked sheet head. */
function headChildrenStart(masked: string, P: string, where: string): number {
  const m = new RegExp(`<${regexEscape(P)}worksheet(?=[\\s/>])`).exec(masked);
  const gt = m ? startTagEnd(masked.slice(m.index)) : -1;
  if (!m || gt < 0) throw new PatchError(`${where} has no <worksheet> element`);
  return m.index + gt + 1;
}

/** buf[from, to) as strict UTF-8 text. */
function partSliceText(buf: Buffer, from: number, to: number, where: string): string {
  try {
    return UTF8_STRICT.decode(buf.subarray(from, to));
  } catch {
    throw new PatchError(`${where} is not valid UTF-8`);
  }
}

/** 'A1' or 'A1:B2'. */
function a1Range(g: Range): string {
  const a = `${indexToCol(g.c0)}${g.r0 + 1}`;
  return g.r0 === g.r1 && g.c0 === g.c1 ? a : `${a}:${indexToCol(g.c1)}${g.r1 + 1}`;
}

function rangesOverlap(a: Range, b: Range): boolean {
  return a.r0 <= b.r1 && b.r0 <= a.r1 && a.c0 <= b.c1 && b.c0 <= a.c1;
}

/** A range of an op: whole numbers inside the sheet, r0 <= r1, c0 <= c1 (PatchError otherwise). */
function checkOpRange(g: Range | undefined, where: string): Range {
  const ok = (v: unknown, max: number): boolean => Number.isInteger(v) && (v as number) >= 0 && (v as number) < max;
  if (!g || !ok(g.r0, MAX_ROWS) || !ok(g.r1, MAX_ROWS) || !ok(g.c0, MAX_COLS) || !ok(g.c1, MAX_COLS) || g.r0 > g.r1 || g.c0 > g.c1) {
    throw new PatchError(`${where}: the range of a change is not valid`);
  }
  return g;
}

// ----- merges -----

/** CT_Worksheet children that can come between </sheetData> and <mergeCells> (anything else comes after it). */
const BEFORE_MERGE_CELLS = ['sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews'];

/** The <mergeCell> ranges of a sheet tail (text after </sheetData>), with the element that holds them. */
function readMergeCells(tail: string, P: string, where: string): { el?: XmlSpan; kids: XmlSpan[]; end: number; list: { range: Range; xml: string }[] } {
  const masked = maskXmlMarkup(tail, true, where);
  const end = masked.lastIndexOf(`</${P}worksheet`);
  if (end < 0) throw new PatchError(`${where} is damaged (no </worksheet>)`);
  const kids = xmlTopElements(masked, 0, end, where);
  const els = kids.filter((k) => k.local === 'mergeCells');
  if (els.length > 1) throw new PatchError(`${where} has more than one <mergeCells> element`);
  const el = els[0];
  const list: { range: Range; xml: string }[] = [];
  if (el) {
    for (const m of masked.slice(el.start, el.end).matchAll(new RegExp(`<${regexEscape(P)}mergeCell(?=[\\s/>])`, 'g'))) {
      const at = el.start + (m.index ?? 0);
      const gt = startTagEnd(masked.slice(at, el.end));
      if (gt < 0) throw new PatchError(`${where} is damaged`);
      let stop = at + gt + 1;
      if (masked[at + gt - 1] !== '/') {
        const close = masked.indexOf(`</${P}mergeCell>`, stop);
        if (close < 0 || close > el.end) throw new PatchError(`${where} is damaged`);
        stop = close + `</${P}mergeCell>`.length;
      }
      const ref = xmlAttrText(parseXmlAttrs(masked.slice(at, at + gt + 1)), 'ref') ?? '';
      const range = decodeRange(ref);
      if (!range) throw new PatchError(`${where} has a merged range that is not valid (${ref})`);
      list.push({ range, xml: tail.slice(at, stop) });
    }
  }
  return { el, kids, end, list };
}

/**
 * The sheet tail with merge / unmerge ops applied in order: a merge that overlaps a merged range, or an unmerge of a
 * range that is not merged, throws a PatchError. Unchanged <mergeCell> elements keep their text; the last unmerge
 * removes <mergeCells>; a new <mergeCells> goes to its place in the schema order.
 */
function patchMergeCellsXml(tail: string, P: string, ops: readonly { kind: 'merge' | 'unmerge'; range: Range }[], where: string): string {
  const { el, kids, end, list } = readMergeCells(tail, P, where);
  const items: { range: Range; xml?: string }[] = [...list];
  for (const op of ops) {
    const g = op.range;
    if (op.kind === 'merge') {
      const other = items.find((m) => rangesOverlap(m.range, g));
      if (other) throw new PatchError(`${where}: ${a1Range(g)} overlaps the merged cells ${a1Range(other.range)}`);
      items.push({ range: g });
    } else {
      const i = items.findIndex((m) => m.range.r0 === g.r0 && m.range.c0 === g.c0 && m.range.r1 === g.r1 && m.range.c1 === g.c1);
      if (i < 0) throw new PatchError(`${where}: ${a1Range(g)} is not merged`);
      items.splice(i, 1);
    }
  }
  if (!el && !items.length) return tail;
  const body = items.map((m) => m.xml ?? `<${P}mergeCell ref="${a1Range(m.range)}"/>`).join('');
  const xml = items.length ? `<${P}mergeCells count="${items.length}">${body}</${P}mergeCells>` : '';
  if (el) return tail.slice(0, el.start) + xml + tail.slice(el.end);
  const after = kids.find((k) => !BEFORE_MERGE_CELLS.includes(k.local));
  const at = after ? after.start : end;
  return tail.slice(0, at) + xml + tail.slice(at);
}

/** Cells with content (<v>, <f> or <is>) inside `ranges`, per row (the non-anchor cells a merge clears). */
async function contentCellsIn(buf: Buffer, L: SheetXmlLayout, ranges: readonly Range[], onYield?: SaveYieldHook): Promise<Map<number, number[]>> {
  const out = new Map<number, number[]>();
  if (L.sdSelfClosing || !ranges.length) return out;
  const r0 = Math.min(...ranges.map((g) => g.r0));
  const r1 = Math.max(...ranges.map((g) => g.r1));
  const content = new RegExp(`<${regexEscape(L.P)}(?:v|f|is)[\\s/>]`);
  const step = saveSlicer(onYield, SAVE_YIELD_ROWS);
  for (let pos = L.sdOpenEnd; ;) {
    const rs = findStartTag(buf, L.rowTag, pos, L.sdClose);
    if (rs < 0) break;
    const row = readRowAt(buf, L, rs);
    if (row.r > r1) break;
    if (row.r >= r0 && !row.selfClosing) {
      const inRow = ranges.filter((g) => row.r >= g.r0 && row.r <= g.r1);
      if (inRow.length) {
        const text = decodeRowText(buf, row, L.where);
        const body = text.slice(row.tag.length, text.lastIndexOf(`</${L.P}row>`));
        for (const cell of parseRowCells(body, L.P, row.r, L.where)) {
          if (!inRow.some((g) => cell.c >= g.c0 && cell.c <= g.c1)) continue;
          if (!content.test(body.slice(cell.start, cell.end))) continue;
          const list = out.get(row.r);
          if (list) list.push(cell.c);
          else out.set(row.r, [cell.c]);
        }
      }
    }
    pos = row.end;
    const pause = step();
    if (pause) await pause;
  }
  return out;
}

// ----- format copies -----

/** Does the patch copy a format (Clear Formats, merge)? Such a patch needs the formats of other cells (resolveCellFormats). */
const copiesFormat = (patch: CellPatch): boolean => patch.styleFrom !== undefined || patch.edges !== undefined;

/** A row / column op that changes a format: a cell that is not in the file then takes the format the line has at that moment. */
const changesLineFormat = (op: PackageOp): op is RowPropsOp | ColPropsOp => (op.kind === 'rowProps' || op.kind === 'colProps') && !!op.style?.length;

/** The cells whose format is resolved (`targets`: the format copies; every edited cell when a line format changes too) or read, by row. */
function formatCopyCells(ops: readonly PackageOp[]): { targets: Set<number>; rows: Map<number, Set<number>> } {
  const targets = new Set<number>();
  const rows = new Map<number, Set<number>>();
  const add = (r: number, c: number): void => {
    let cols = rows.get(r);
    if (!cols) rows.set(r, (cols = new Set()));
    cols.add(c);
  };
  const lines = ops.some(changesLineFormat);
  for (const op of ops) {
    if (op.kind !== 'cells') continue;
    for (const [r, c, patch] of op.cells) {
      if (!lines && !copiesFormat(patch)) continue;
      targets.add(r * MAX_COLS + c);
      add(r, c);
      const sources = [...(Array.isArray(patch.styleFrom) ? [patch.styleFrom] : []), ...Object.values(patch.edges ?? {})];
      for (const [sr, sc] of sources) {
        if (!Number.isInteger(sr) || !Number.isInteger(sc) || sr < 0 || sr >= MAX_ROWS || sc < 0 || sc >= MAX_COLS) throw new PatchError(`a change has an invalid cell position (${sr}, ${sc})`);
        add(sr, sc);
      }
    }
  }
  return { targets, rows };
}

/** The own format (s) of these cells in a sheet part (a cell that is not in the file is not in the map), and the tags of their rows. */
async function readCellFormats(buf: Buffer, L: SheetXmlLayout, rows: ReadonlyMap<number, ReadonlySet<number>>, onYield?: SaveYieldHook): Promise<{ own: Map<number, number>; tags: Map<number, string> }> {
  const own = new Map<number, number>();
  const tags = new Map<number, string>();
  if (L.sdSelfClosing || !rows.size) return { own, tags };
  let last = -1;
  for (const r of rows.keys()) last = Math.max(last, r);
  const step = saveSlicer(onYield, SAVE_YIELD_ROWS);
  for (let pos = L.sdOpenEnd; ;) {
    const rs = findStartTag(buf, L.rowTag, pos, L.sdClose);
    if (rs < 0) break;
    const row = readRowAt(buf, L, rs);
    if (row.r > last) break;
    const cols = rows.get(row.r);
    if (cols) {
      tags.set(row.r, row.tag);
      for (const cell of rowCells(row.selfClosing ? '' : decodeRowText(buf, row, L.where), row, L.P, L.where)) {
        if (cols.has(cell.c)) own.set(row.r * MAX_COLS + cell.c, Number(xmlAttrText(parseXmlAttrs(cell.xml.slice(0, startTagEnd(cell.xml) + 1)), 's') ?? 0));
      }
    }
    pos = row.end;
    const pause = step();
    if (pause) await pause;
  }
  return { own, tags };
}

/** The row's own format (undefined = none), from the attributes of its tag. */
function rowFormatOf(attrs: Map<string, XmlAttr>): number | undefined {
  const custom = xmlAttrText(attrs, 'customFormat');
  return custom === '1' || custom === 'true' ? Number(xmlAttrText(attrs, 's') ?? 0) : undefined;
}

/**
 * The final cell format (xf) of every cell a format copy writes: the cell patches of the sheet are followed in order, so a
 * copy takes the format its source has at that moment (earlier edits included), and a cell that is not in the file the
 * format its row / column has at that moment.
 */
async function resolveCellFormats(
  buf: Buffer,
  L: SheetXmlLayout,
  ops: readonly PackageOp[],
  styles: () => StylesPatch,
  where: string,
  onYield?: SaveYieldHook,
): Promise<ReadonlyMap<number, number>> {
  const { targets, rows } = formatCopyCells(ops);
  const out = new Map<number, number>();
  if (!targets.size) return out;
  const file = await readCellFormats(buf, L, rows, onYield);
  const now = new Map<number, number>();
  const colStyle = columnStyles(buf, L);
  const rowNow = new Map<number, number | undefined>();
  const colNow = new Map<number, number>();
  const rowFormat = (r: number): number | undefined => (rowNow.has(r) ? rowNow.get(r) : rowFormatOf(parseXmlAttrs(file.tags.get(r) ?? '<row>')));
  const formatOf = (r: number, c: number): number => {
    const key = r * MAX_COLS + c;
    return now.get(key) ?? file.own.get(key) ?? rowFormat(r) ?? colNow.get(c) ?? colStyle(c);
  };
  const step = saveSlicer(onYield, SAVE_YIELD_ROWS);
  for (const op of ops) {
    if (changesLineFormat(op)) {
      const style = op.style as readonly StyleDelta[];
      if (op.kind === 'rowProps') for (const r of op.rows) rowNow.set(r, styles().deriveXf(rowFormat(r) ?? 0, style, where) || undefined);
      else for (const c of op.cols) colNow.set(c, styles().deriveXf(colNow.get(c) ?? colStyle(c), style, where));
      continue;
    }
    if (op.kind !== 'cells') continue;
    // The lines are read first: as they were before this operation.
    const lines = new Map<CellEdges, { [line in BorderLine]?: XfBorderLine }>();
    for (const [, , { edges }] of op.cells) {
      if (!edges || lines.has(edges)) continue;
      lines.set(edges, Object.fromEntries(Object.entries(edges).map(([line, [r, c, from]]) => [line, styles().borderLine(formatOf(r, c), from, where)])));
    }
    for (const [r, c, patch] of op.cells) {
      const key = r * MAX_COLS + c;
      if (!copiesFormat(patch) && !(patch.style?.length ? rows.get(r)?.has(c) : targets.has(key) && isContentPatch(patch) && !(patch.value === null && !patch.formula))) continue;
      let xf = patch.styleFrom === 'default' ? 0 : patch.styleFrom ? formatOf(patch.styleFrom[0], patch.styleFrom[1]) : formatOf(r, c);
      if (patch.style?.length) xf = styles().deriveXf(xf, patch.style, where);
      if (patch.edges) xf = styles().withBorder(xf, lines.get(patch.edges) ?? {}, where);
      now.set(key, xf);
      const pause = step();
      if (pause) await pause;
    }
  }
  for (const key of targets) {
    const xf = now.get(key);
    if (xf !== undefined) out.set(key, xf);
  }
  return out;
}

// ----- row and column props -----

/** Excel's largest row height (points) and column width (characters). */
const MAX_ROW_HEIGHT = 409;
const MAX_COL_WIDTH = 255;

type RowPropsOp = Extract<PackageOp, { kind: 'rowProps' }>;
type ColPropsOp = Extract<PackageOp, { kind: 'colProps' }>;

/** Checks the values of a rowProps / colProps op (PatchError). */
function checkPropsOp(op: RowPropsOp | ColPropsOp, where: string): void {
  const isRow = op.kind === 'rowProps';
  const list: unknown = isRow ? op.rows : op.cols;
  const max = isRow ? MAX_ROWS : MAX_COLS;
  if (!Array.isArray(list) || list.some((i) => !Number.isInteger(i) || i < 0 || i >= max)) throw new PatchError(`${where}: a change has an invalid ${isRow ? 'row' : 'column'}`);
  const size = isRow ? op.height : op.width;
  const limit = isRow ? MAX_ROW_HEIGHT : MAX_COL_WIDTH;
  if (size !== undefined && size !== null && !(typeof size === 'number' && Number.isFinite(size) && size >= 0 && size <= limit)) {
    throw new PatchError(`${where}: the ${isRow ? 'row height' : 'column width'} must be between 0 and ${limit}`);
  }
}

/** rowProps on the attributes of one <row>: ht + customHeight, and s + customFormat derived from the row style. */
function applyRowProps(attrs: Map<string, XmlAttr>, op: RowPropsOp, styles: () => StylesPatch, where: string): void {
  if (op.height === null) {
    attrs.delete('ht');
    attrs.delete('customHeight');
  } else if (op.height !== undefined) {
    setXmlAttr(attrs, 'ht', numberText(op.height, where));
    setXmlAttr(attrs, 'customHeight', '1');
  }
  if (op.style?.length) {
    const custom = xmlAttrText(attrs, 'customFormat');
    const base = custom === '1' || custom === 'true' ? Number(xmlAttrText(attrs, 's') ?? 0) : 0;
    const xf = styles().deriveXf(base, op.style, where);
    if (xf === 0) {
      attrs.delete('s');
      attrs.delete('customFormat');
    } else {
      setXmlAttr(attrs, 's', String(xf));
      setXmlAttr(attrs, 'customFormat', '1');
    }
  }
}

/** One <col> range while colProps ops are applied; `xml` = its text in the file (undefined = changed or new). */
interface ColSegment {
  min: number;
  max: number;
  attrs: Map<string, XmlAttr>;
  xml?: string;
  /** An op changed it (not only a split). */
  changed?: boolean;
}

/** The width attribute of a column with the default width: `defaultColWidth`, else as Excel makes it from `baseColWidth`. */
function defaultColWidthText(maskedHead: string): string {
  const tag = /<(?:[\w.-]+:)?sheetFormatPr(?=[\s/>])[^>]*>/.exec(maskedHead)?.[0];
  const attrs = tag ? parseXmlAttrs(tag) : undefined;
  const own = Number(attrs && xmlAttrText(attrs, 'defaultColWidth'));
  if (own > 0) return String(own);
  return String(baseColWidthChars(Number((attrs && xmlAttrText(attrs, 'baseColWidth')) || 8)));
}

/** The <cols> element of a sheet head (if any) and its <col> ranges, in order (PatchError when not valid). */
function readColSegments(head: string, P: string, where: string): { masked: string; el?: XmlSpan; segs: ColSegment[] } {
  const masked = maskXmlMarkup(head, true, where);
  const kids = xmlTopElements(masked, headChildrenStart(masked, P, where), masked.length, where);
  const els = kids.filter((k) => k.local === 'cols');
  if (els.length > 1) throw new PatchError(`${where} has more than one <cols> element`);
  const el = els[0];
  const segs: ColSegment[] = [];
  if (el) {
    for (const m of masked.slice(el.start, el.end).matchAll(new RegExp(`<${regexEscape(P)}col(?=[\\s/>])`, 'g'))) {
      const at = el.start + (m.index ?? 0);
      const gt = startTagEnd(masked.slice(at, el.end));
      if (gt < 0) throw new PatchError(`${where} is damaged`);
      let stop = at + gt + 1;
      if (masked[at + gt - 1] !== '/') {
        const close = masked.indexOf(`</${P}col>`, stop);
        if (close < 0 || close > el.end) throw new PatchError(`${where} is damaged`);
        stop = close + `</${P}col>`.length;
      }
      const attrs = parseXmlAttrs(masked.slice(at, at + gt + 1));
      const min = Number(xmlAttrText(attrs, 'min'));
      const max = Number(xmlAttrText(attrs, 'max'));
      const prev = segs[segs.length - 1];
      if (!Number.isInteger(min) || !Number.isInteger(max) || min < 1 || max < min || max > MAX_COLS || (prev && prev.max >= min)) {
        throw new PatchError(`${where} has column ranges (<col>) that are not valid or not in order`);
      }
      attrs.delete('min');
      attrs.delete('max');
      segs.push({ min, max, attrs, xml: head.slice(at, stop) });
    }
  }
  return { masked, el, segs };
}

/**
 * The sheet head with colProps ops applied: <col> ranges are split where a change starts or ends, changed pieces
 * get width + customWidth (or lose them for width null) and a derived style (then always with a width: Excel hides a <col> without one); equal neighbours are joined again and a
 * <col> left without attributes is dropped. Unchanged <col> elements keep their text. A missing <cols> is added just
 * before <sheetData> (its place in the schema order).
 */
function patchColsXml(head: string, P: string, ops: readonly ColPropsOp[], styles: () => StylesPatch, where: string): string {
  const read = readColSegments(head, P, where);
  const { masked, el } = read;
  let segs = read.segs;
  const change = (seg: ColSegment, op: ColPropsOp): void => {
    const { attrs } = seg;
    seg.changed = true;
    if (op.width === null) {
      attrs.delete('width');
      attrs.delete('customWidth');
    } else if (op.width !== undefined) {
      setXmlAttr(attrs, 'width', numberText(op.width, where));
      setXmlAttr(attrs, 'customWidth', '1');
    }
    if (op.style?.length) {
      const xf = styles().deriveXf(Number(xmlAttrText(attrs, 'style') ?? 0), op.style, where);
      if (xf === 0) attrs.delete('style');
      else setXmlAttr(attrs, 'style', String(xf));
    }
  };
  for (const op of ops) {
    // Runs of adjacent columns (1-based [a, b]): one split per run, not per column (all 16,384 columns are one run).
    const cols = [...new Set(op.cols)].sort((x, y) => x - y);
    for (let i = 0; i < cols.length;) {
      let j = i;
      while (j + 1 < cols.length && cols[j + 1] === cols[j] + 1) j++;
      const a = cols[i] + 1;
      const b = cols[j] + 1;
      i = j + 1;
      const next: ColSegment[] = [];
      let pos = a;
      const gap = (to: number): void => {
        if (pos > to) return;
        const seg: ColSegment = { min: pos, max: to, attrs: new Map() };
        change(seg, op);
        next.push(seg);
        pos = to + 1;
      };
      for (const s of segs) {
        if (s.max < a || pos > b) {
          next.push(s);
          continue;
        }
        if (s.min > b) {
          gap(b);
          next.push(s);
          continue;
        }
        gap(Math.min(b, s.min - 1));
        if (s.min < a) next.push({ min: s.min, max: a - 1, attrs: new Map(s.attrs), changed: s.changed });
        const mid: ColSegment = { min: Math.max(s.min, a), max: Math.min(s.max, b), attrs: new Map(s.attrs) };
        change(mid, op);
        next.push(mid);
        if (s.max > b) next.push({ min: b + 1, max: s.max, attrs: new Map(s.attrs), changed: s.changed });
        pos = mid.max + 1;
      }
      gap(b);
      segs = next;
    }
  }
  // Drop changed pieces without attributes; join equal neighbours when one of them changed.
  const joined: ColSegment[] = [];
  for (const s of segs) {
    if (!s.xml && !s.attrs.size) continue;
    if (s.changed && !s.attrs.has('width')) setXmlAttr(s.attrs, 'width', defaultColWidthText(masked));
    const prev = joined[joined.length - 1];
    if (prev && prev.max + 1 === s.min && (!prev.xml || !s.xml) && emitXmlAttrs(prev.attrs) === emitXmlAttrs(s.attrs)) {
      joined[joined.length - 1] = { min: prev.min, max: s.max, attrs: prev.attrs };
      continue;
    }
    joined.push(s);
  }
  const body = joined.map((s) => s.xml ?? `<${P}col min="${s.min}" max="${s.max}"${emitXmlAttrs(s.attrs)}/>`).join('');
  if (!el) return body ? `${head}<${P}cols>${body}</${P}cols>` : head;
  const open = masked.slice(el.start, el.end);
  const openEnd = startTagEnd(open);
  const keepOpen = open[openEnd - 1] === '/' ? `<${P}cols>` : head.slice(el.start, el.start + openEnd + 1);
  return head.slice(0, el.start) + (body ? `${keepOpen}${body}</${P}cols>` : '') + head.slice(el.end);
}

// ----- sheet ops -----

const WORKSHEET_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const WORKSHEET_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const RELATIONSHIPS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/**
 * <tabColor rgb> as the first child of <sheetPr> (CT_SheetPr order: tabColor, outlinePr, pageSetUpPr); a missing
 * <sheetPr> is added as the first child of <worksheet>; null removes the tab colour.
 */
function setTabColorXml(head: string, P: string, argb: string | null, where: string): string {
  if (argb !== null && !(typeof argb === 'string' && ARGB_RE.test(argb))) throw new PatchError(`${where}: invalid tab colour`);
  const masked = maskXmlMarkup(head, true, where);
  const from = headChildrenStart(masked, P, where);
  const pr = xmlTopElements(masked, from, masked.length, where).find((k) => k.local === 'sheetPr');
  const color = argb === null ? null : `<${P}tabColor rgb="${argb.toUpperCase()}"/>`;
  if (!pr) return color ? `${head.slice(0, from)}<${P}sheetPr>${color}</${P}sheetPr>${head.slice(from)}` : head;
  // The masked text: a comment inside <sheetPr> is dropped with the rewrite (none in a start tag, so attributes stay).
  const el = parseXmlElement(masked.slice(pr.start, pr.end), where);
  const had = el.children.some((child) => child.local === 'tabColor');
  if (!had && !color) return head;
  el.children = el.children.filter((child) => child.local !== 'tabColor');
  if (color) el.children.unshift({ local: 'tabColor', open: color, xml: color });
  return head.slice(0, pr.start) + buildXmlElement(el) + head.slice(pr.end);
}

/** tabSelected on the first <sheetView> (on), or removed from every <sheetView> (off). */
function setTabSelectedXml(head: string, P: string, on: boolean, where: string): string {
  const masked = maskXmlMarkup(head, true, where);
  let out = '';
  let last = 0;
  let first = true;
  for (const m of masked.matchAll(new RegExp(`<${regexEscape(P)}sheetView(?=[\\s/>])`, 'g'))) {
    const at = m.index ?? 0;
    const end = at + startTagEnd(masked.slice(at)) + 1;
    const tag = head.slice(at, end);
    const attrs = parseXmlAttrs(tag);
    const sel = xmlAttrText(attrs, 'tabSelected');
    let next: Map<string, XmlAttr> | undefined;
    if (on && first && sel !== '1' && sel !== 'true') {
      next = new Map<string, XmlAttr>([['tabSelected', { value: '1', quote: '"' }], ...[...attrs].filter(([k]) => k !== 'tabSelected')]);
    } else if (!on && attrs.has('tabSelected')) {
      next = new Map(attrs);
      next.delete('tabSelected');
    }
    first = false;
    if (!next) continue;
    out += head.slice(last, at) + `<${P}sheetView${emitXmlAttrs(next)}${tag.endsWith('/>') ? '/>' : '>'}`;
    last = end;
  }
  return last ? out + head.slice(last) : head;
}

/** Why Excel would refuse this sheet name (undefined = fine). `others` = the names of the other sheets. */
function sheetNameProblem(name: unknown, others: readonly string[]): string | undefined {
  if (typeof name !== 'string' || !name.length || name.length > 31) return 'a sheet name has 1 to 31 characters';
  if (/[[\]:*?/\\]/.test(name) || XML_INVALID_CHAR_RE.test(name)) return 'a sheet name cannot contain [ ] : * ? / \\';
  if (name.startsWith("'") || name.endsWith("'")) return "a sheet name cannot start or end with '";
  const upper = name.toUpperCase();
  if (upper === 'HISTORY') return '"History" is reserved by Excel';
  if (others.some((other) => other.toUpperCase() === upper)) return 'another sheet has this name';
  return undefined;
}

/** One <sheet> of workbook.xml while the sheet ops are applied. */
interface WbSheet {
  sheetId: number;
  name: string;
  state: string;
  attrs: Map<string, XmlAttr>;
  /** The element as in the file; undefined = changed or new (written from `attrs`). */
  xml?: string;
  /** Index before the ops; -1 = added. */
  orig: number;
  worksheet: boolean;
}

/** What the sheet ops (sheetAdd, sheetMove, sheetState) do to the workbook parts. */
interface WorkbookSheetPlan {
  /** Whether workbook.xml / rels / content types change at all. */
  changed: boolean;
  wbXml: string;
  wbRelsXml: string;
  ctXml: string;
  sheets: WbSheet[];
  /** New worksheets, in op order (their parts are added at the end of the zip in this order). */
  added: { sheetId: number; name: string; part: string }[];
  /** Tab order (names) before and after each sheetMove, for the 3D check. */
  moves: { before: string[]; after: string[] }[];
  /** Worksheets (sheetId) whose <sheetView tabSelected> is removed, and the one that gets it. */
  unselect: number[];
  select?: number;
  /** <workbookView> exists (a new sheet then gets <sheetView workbookViewId="0">). */
  hasView: boolean;
}

/**
 * Applies sheetAdd, sheetMove and sheetState to workbook.xml (+ rels and content types for new sheets): <sheets> order
 * and state; definedName localSheetId, workbookView activeTab and firstSheet follow their sheets; hiding the active
 * sheet makes the next visible sheet active (as Excel does). Refuses what Excel would not do (PatchError).
 * `reserved`: part names (lower case) a new sheet must not take although the package does not have them now.
 */
function planWorkbookSheets(pkg: XlsxPackage, ops: readonly PackageOp[], reserved?: ReadonlySet<string>): WorkbookSheetPlan {
  const where = pkg.wbPath;
  const text = pkg.wbXml;
  const masked = maskXmlMarkup(text, true, where);
  const P = xmlRootPrefix(masked, 'workbook', where);
  const open = new RegExp(`<${regexEscape(P)}sheets(?=[\\s/>])`).exec(masked);
  const openEnd = open ? open.index + startTagEnd(masked.slice(open.index)) + 1 : -1;
  const innerEnd = open ? masked.indexOf(`</${P}sheets>`, openEnd) : -1;
  if (!open || innerEnd < 0 || masked[openEnd - 2] === '/') throw new PatchError(`${where} has no sheets`);
  const original: WbSheet[] = xmlTopElements(masked, openEnd, innerEnd, where).map((k, i) => {
    if (k.local !== 'sheet') throw new PatchError(`${where} has an unexpected element in <sheets>`);
    const xml = text.slice(k.start, k.end);
    const attrs = parseXmlAttrs(xml.slice(0, startTagEnd(xml) + 1));
    const sheetId = Number(xmlAttrText(attrs, 'sheetId'));
    const ref = pkg.sheets.find((s) => s.sheetId === sheetId);
    return { sheetId, name: xmlAttrText(attrs, 'name') ?? '', state: xmlAttrText(attrs, 'state') ?? 'visible', attrs, xml, orig: i, worksheet: !!ref && WORKSHEET_REL_RE.test(ref.type) };
  });
  if (new Set(original.map((s) => s.sheetId)).size !== original.length || original.some((s) => !Number.isInteger(s.sheetId))) {
    throw new PatchError(`${where} has sheets without a unique sheet id`);
  }
  const sheets = [...original];
  const views = [...masked.matchAll(new RegExp(`<${regexEscape(P)}workbookView(?=[\\s/>])`, 'g'))].map((m) => {
    const at = m.index ?? 0;
    const end = at + startTagEnd(masked.slice(at)) + 1;
    const tag = text.slice(at, end);
    const attrs = parseXmlAttrs(tag);
    const sheetAt = (name: string): WbSheet | undefined => {
      const v = Number(xmlAttrText(attrs, name) ?? 0);
      return Number.isInteger(v) && v >= 0 && v < sheets.length ? sheets[v] : undefined;
    };
    return { at, end, tag, attrs, active: sheetAt('activeTab'), first: sheetAt('firstSheet') };
  });
  const startActive = views[0]?.active;
  const byId = (id: number): WbSheet => {
    const s = sheets.find((x) => x.sheetId === id);
    if (!s) throw new PatchError(`the workbook has no sheet with id ${id}`);
    return s;
  };
  let wbRelsXml = pkg.wbRelsXml;
  let ctXml = pkg.ctXml;
  const wbDir = pkg.wbPath.slice(0, pkg.wbPath.lastIndexOf('/') + 1);
  const firstPart = pkg.sheets.find((s) => s.part && WORKSHEET_REL_RE.test(s.type))?.part;
  const folder = firstPart ? firstPart.slice(0, firstPart.lastIndexOf('/') + 1) : `${wbDir}worksheets/`;
  const relIds = new Set(parseRels(wbRelsXml).map((rel) => rel.id));
  const added: WorkbookSheetPlan['added'] = [];
  const moves: WorkbookSheetPlan['moves'] = [];
  const unselect = new Set<number>();
  let changed = false;
  for (const op of ops) {
    if (op.kind === 'sheetAdd') {
      if (!Number.isInteger(op.sheet) || op.sheet < 1 || op.sheet > 0x7fffffff || sheets.some((s) => s.sheetId === op.sheet)) {
        throw new PatchError(`the new sheet id ${op.sheet} is not free`);
      }
      const problem = sheetNameProblem(op.name, sheets.map((s) => s.name));
      if (problem) throw new PatchError(`Excel does not allow the sheet name "${String(op.name)}": ${problem}`);
      if (!Number.isInteger(op.index) || op.index < 0 || op.index > sheets.length) throw new PatchError(`the position ${op.index} of the new sheet is outside the tabs`);
      let k = 1;
      while (pkg.zip.get(`${folder}sheet${k}.xml`) || reserved?.has(`${folder}sheet${k}.xml`.toLowerCase()) || added.some((a) => a.part.toLowerCase() === `${folder}sheet${k}.xml`.toLowerCase())) k++;
      const part = `${folder}sheet${k}.xml`;
      let n = 1;
      for (const id of relIds) {
        const m = /^rId(\d+)$/.exec(id);
        if (m) n = Math.max(n, Number(m[1]) + 1);
      }
      while (relIds.has(`rId${n}`)) n++;
      const rid = `rId${n}`;
      relIds.add(rid);
      const ridName = original.map((s) => [...s.attrs.keys()].find((key) => /(^|:)id$/.test(key))).find((key) => key !== undefined) ?? relsPrefixedId(text, where);
      const target = part.startsWith(wbDir) ? part.slice(wbDir.length) : `/${part}`;
      const relsP = xmlRootPrefix(wbRelsXml, 'Relationships', pkg.wbRelsPath);
      const relsClose = wbRelsXml.lastIndexOf(`</${relsP}Relationships>`);
      if (relsClose < 0) throw new PatchError(`${pkg.wbRelsPath} is damaged`);
      wbRelsXml = `${wbRelsXml.slice(0, relsClose)}<${relsP}Relationship Id="${rid}" Type="${WORKSHEET_REL_TYPE}" Target="${xmlEscapeAttr(target)}"/>${wbRelsXml.slice(relsClose)}`;
      const ctP = xmlRootPrefix(ctXml, 'Types', '[Content_Types].xml');
      const ctClose = ctXml.lastIndexOf(`</${ctP}Types>`);
      if (ctClose < 0) throw new PatchError('[Content_Types].xml is damaged');
      ctXml = `${ctXml.slice(0, ctClose)}<${ctP}Override PartName="/${xmlEscapeAttr(part)}" ContentType="${WORKSHEET_CONTENT_TYPE}"/>${ctXml.slice(ctClose)}`;
      const attrs = new Map<string, XmlAttr>([
        ['name', { value: xmlEscapeAttr(op.name), quote: '"' }],
        ['sheetId', { value: String(op.sheet), quote: '"' }],
        [ridName, { value: rid, quote: '"' }],
      ]);
      sheets.splice(op.index, 0, { sheetId: op.sheet, name: op.name, state: 'visible', attrs, orig: -1, worksheet: true });
      added.push({ sheetId: op.sheet, name: op.name, part });
      changed = true;
    } else if (op.kind === 'sheetMove') {
      const s = byId(op.sheet);
      if (!Number.isInteger(op.index) || op.index < 0 || op.index >= sheets.length) throw new PatchError(`the position ${op.index} is outside the tabs`);
      const from = sheets.indexOf(s);
      if (from === op.index) continue;
      const before = sheets.map((x) => x.name);
      sheets.splice(from, 1);
      sheets.splice(op.index, 0, s);
      moves.push({ before, after: sheets.map((x) => x.name) });
      changed = true;
    } else if (op.kind === 'sheetState') {
      const s = byId(op.sheet);
      if (op.state !== 'visible' && op.state !== 'hidden') throw new PatchError(`the sheet state "${String(op.state)}" is not supported`);
      if (s.state === 'veryHidden') throw new PatchError(`the sheet "${s.name}" is very hidden; FileStudio does not change it`);
      if (s.state === op.state) continue;
      if (op.state === 'hidden' && sheets.filter((x) => x.state === 'visible').length <= 1) throw new PatchError('A workbook needs at least one visible sheet.');
      s.state = op.state;
      if (op.state === 'visible') s.attrs.delete('state');
      else if (s.attrs.has('state')) setXmlAttr(s.attrs, 'state', 'hidden');
      else s.attrs = new Map([...s.attrs].flatMap((e): [string, XmlAttr][] => (e[0] === 'sheetId' ? [e, ['state', { value: 'hidden', quote: '"' }]] : [e]))); // Excel's order: name, sheetId, state, r:id
      s.xml = undefined;
      changed = true;
      if (op.state === 'hidden') {
        unselect.add(s.sheetId);
        const i = sheets.indexOf(s);
        const next = sheets.slice(i + 1).find((x) => x.state === 'visible') ?? sheets.slice(0, i).reverse().find((x) => x.state === 'visible');
        for (const view of views) if (view.active === s) view.active = next;
      }
    }
  }
  const hasView = views.length > 0;
  if (!changed) return { changed, wbXml: text, wbRelsXml, ctXml, sheets, added, moves, unselect: [], hasView };
  // workbook.xml edits, applied from the end so the offsets stay valid.
  const edits: { start: number; end: number; text: string }[] = [];
  const reordered = sheets.some((s, i) => s.orig !== i);
  if (reordered || sheets.some((s) => s.xml === undefined)) {
    edits.push({ start: openEnd, end: innerEnd, text: sheets.map((s) => s.xml ?? `<${P}sheet${emitXmlAttrs(s.attrs)}/>`).join('') });
  }
  if (reordered) {
    const newIndex = new Map<number, number>(sheets.map((s, i) => [s.orig, i]));
    const tags = [...masked.matchAll(new RegExp(`<${regexEscape(P)}definedName(?=[\\s/>])[^>]*>`, 'g'))];
    const withLocal = tags.filter((m) => /\slocalSheetId\s*=/.test(m[0])).length;
    // localSheetId anywhere else (an extension) would point at the wrong sheet after the reorder.
    if ((masked.match(/localSheetId/g) ?? []).length !== withLocal) throw new PatchError(`${where} uses sheet positions (localSheetId) where FileStudio does not expect them`);
    for (const m of tags) {
      const at = m.index ?? 0;
      const tag = text.slice(at, at + m[0].length);
      const attrs = parseXmlAttrs(tag);
      if (!attrs.has('localSheetId')) continue;
      const old = Number(xmlAttrText(attrs, 'localSheetId'));
      const next = newIndex.get(old);
      if (next === undefined || next === old) continue;
      setXmlAttr(attrs, 'localSheetId', String(next));
      edits.push({ start: at, end: at + tag.length, text: `<${P}definedName${emitXmlAttrs(attrs)}${tag.endsWith('/>') ? '/>' : '>'}` });
    }
  }
  for (const view of views) {
    const attrs = new Map(view.attrs);
    let viewChanged = false;
    for (const [name, sheet] of [['activeTab', view.active], ['firstSheet', view.first]] as const) {
      if (!sheet) continue;
      const next = sheets.indexOf(sheet);
      if (next === Number(xmlAttrText(attrs, name) ?? 0)) continue;
      setXmlAttr(attrs, name, String(next));
      viewChanged = true;
    }
    if (viewChanged) edits.push({ start: view.at, end: view.end, text: `<${P}workbookView${emitXmlAttrs(attrs)}${view.tag.endsWith('/>') ? '/>' : '>'}` });
  }
  let wbXml = text;
  for (const e of edits.sort((a, b) => b.start - a.start)) wbXml = wbXml.slice(0, e.start) + e.text + wbXml.slice(e.end);
  const endActive = views[0]?.active;
  const select = endActive && endActive !== startActive && endActive.worksheet ? endActive.sheetId : undefined;
  if (select !== undefined && startActive) unselect.add(startActive.sheetId);
  if (select !== undefined) unselect.delete(select);
  const unselectIds = [...unselect].filter((id) => sheets.find((s) => s.sheetId === id)?.worksheet);
  return { changed, wbXml, wbRelsXml, ctXml, sheets, added, moves, unselect: unselectIds, select, hasView };
}

/** The `prefix:id` attribute name for a new <sheet r:id>, from the relationships namespace of workbook.xml. */
function relsPrefixedId(wbXml: string, where: string): string {
  const decl = new RegExp(`xmlns:([\\w.-]+)\\s*=\\s*["']${regexEscape(RELATIONSHIPS_NS)}["']`).exec(wbXml);
  if (!decl) throw new PatchError(`${where} has no relationships namespace for a new sheet`);
  return `${decl[1]}:id`;
}

/** A new, empty worksheet part (as Excel writes one; the default row height comes from the workbook's Normal style). */
function newWorksheetXml(hasView: boolean): string {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<dimension ref="A1"/>${hasView ? '<sheetViews><sheetView workbookViewId="0"/></sheetViews>' : ''}<sheetData/>` +
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>';
}

/**
 * docProps/app.xml with the worksheet titles in the new order: only when a heading pair and TitlesOfParts list the
 * worksheets exactly as before (else it is left as it is: Excel does not read these titles, it writes them).
 */
function patchAppTitles(app: string, before: readonly string[], after: readonly string[]): string {
  const masked = maskXmlMarkup(app, false);
  const pairs = /<((?:[\w.-]+:)?)HeadingPairs>([\s\S]*?)<\/\1HeadingPairs>/.exec(masked);
  const titles = /<((?:[\w.-]+:)?)TitlesOfParts>([\s\S]*?)<\/\1TitlesOfParts>/.exec(masked);
  if (!pairs || !titles || !before.length) return app;
  const values = [...pairs[2].matchAll(/<((?:[\w.-]+:)?)(lpstr|i4)>([^<]*)<\/\1\2>/g)];
  const pairsStart = pairs.index + pairs[0].indexOf('>') + 1;
  const items = [...titles[2].matchAll(/<((?:[\w.-]+:)?)lpstr>([^<]*)<\/\1lpstr>/g)];
  const titlesStart = titles.index + titles[0].indexOf('>') + 1;
  const vector = /<((?:[\w.-]+:)?)vector\b[^>]*>/.exec(titles[2]);
  const sizeAttr = vector ? /(\ssize\s*=\s*["'])(\d+)(["'])/.exec(vector[0]) : null;
  if (!vector || !sizeAttr || Number(sizeAttr[2]) !== items.length) return app;
  let offset = 0;
  for (let i = 0; i + 1 < values.length; i += 2) {
    if (values[i][2] !== 'lpstr' || values[i + 1][2] !== 'i4') return app;
    const count = Number(values[i + 1][3]);
    if (!Number.isInteger(count) || count < 0) return app;
    const names = items.slice(offset, offset + count).map((m) => xmlUnescape(m[2]));
    if (count === before.length && names.length === count && names.every((name, k) => name === before[k])) {
      const first = items[offset];
      const last = items[offset + count - 1];
      const listStart = titlesStart + (first.index ?? 0);
      const listEnd = titlesStart + (last.index ?? 0) + last[0].length;
      const countAt = pairsStart + (values[i + 1].index ?? 0) + values[i + 1][0].indexOf('>') + 1;
      const vectorAt = titlesStart + (vector.index ?? 0);
      if (countAt > vectorAt) return app;
      const newVector = vector[0].replace(sizeAttr[0], `${sizeAttr[1]}${items.length - before.length + after.length}${sizeAttr[3]}`);
      const list = after.map((name) => `<${first[1]}lpstr>${xmlEscapeText(name)}</${first[1]}lpstr>`).join('');
      // From the end of the text: the titles, the vector size, the heading-pair count.
      let out = app.slice(0, listStart) + list + app.slice(listEnd);
      out = out.slice(0, vectorAt) + newVector + out.slice(vectorAt + vector[0].length);
      return out.slice(0, countAt) + String(after.length) + out.slice(countAt + values[i + 1][3].length);
    }
    offset += count;
  }
  return app;
}

/** The text of every cell formula of a sheet part that contains "!" (the 3D check of sheetMove). */
async function prefixedFormulas(buf: Buffer, L: SheetXmlLayout, out: string[], onYield?: SaveYieldHook): Promise<void> {
  if (L.sdSelfClosing) return;
  const fTag = Buffer.from(`<${L.P}f`);
  const fEnd = Buffer.from(`</${L.P}f>`);
  await forEachOccurrence(buf, fTag, L.sdOpenEnd, L.sdClose, onYield, (at) => {
    if (!isXmlNameEnd(buf[at + fTag.length])) return;
    const gt = buf.indexOf(0x3e, at);
    if (gt < 0 || buf[gt - 1] === 0x2f) return;
    const close = buf.indexOf(fEnd, gt);
    if (close < 0) return;
    const bang = buf.indexOf(0x21, gt);
    if (bang < 0 || bang > close) return;
    out.push(xmlUnescape(buf.toString('utf8', gt + 1, close)));
  });
}

// ----- references -----
// (0.2.2 S3b) Insert / delete rows and columns, sort, sheet rename / delete / duplicate move every reference of every
// part through the S1 shifter (ADDRESSES `// ----- reference shifting -----`): the same functions the display uses, run
// again on the file's own XML text (the save-time re-check, SPEC-0.2.2 S3). A ShiftBlock, or content these patchers do
// not know, is a PatchError: nothing is written, the edits are kept (contract §5.5).

/** Op kinds that run as a build stage of their own, on the bytes the ops before them made (op positions are those at edit time). */
const STRUCTURE_OP_KINDS: ReadonlySet<string> = new Set(['insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'sheetRename', 'sheetDelete', 'sheetDuplicate']);

type AxisPackageOp = Extract<PackageOp, { kind: 'insertRows' | 'deleteRows' | 'insertCols' | 'deleteCols' }>;
type SortPackageOp = Extract<PackageOp, { kind: 'sort' }>;

const SHIFT_BLOCK_TEXT: Record<ShiftBlockCode, string> = {
  ref: 'a reference would become #REF!',
  offSheet: 'cells or references would be pushed past the end of the sheet',
  cut: 'the change would cut an array formula',
  uneven: 'a conditional format or data validation rule would have to be split',
  table: 'the change crosses a table',
  merge: 'the change crosses merged cells',
  filter: 'the change would remove a filter',
  note: 'a note would be deleted',
  threaded: 'the workbook has threaded comments',
  anchor: 'a picture or drawing would be cut, or it is anchored to one cell',
  sheet3d: 'a 3D reference would change the sheets it spans',
  sheetInUse: 'it uses the sheet',
  unreadable: 'a formula cannot be read',
  tooLong: 'a formula would be longer than Excel allows',
  unknownContent: 'the sheet has content FileStudio cannot move',
};

function shiftError(b: ShiftBlock, where: string): PatchError {
  return new PatchError(`${where}: ${SHIFT_BLOCK_TEXT[b.block]}${b.detail ? ` (${b.detail})` : ''}`);
}

function cellWhere(sheet: string, r: number, c: number): string {
  return `${quoteSheetForRef(sheet)}!${indexToCol(c)}${r + 1}`;
}

/** Parts whose references the structural patchers cannot move (lossy v2 for structure, SPEC-0.2.2 §3.3). */
const STRUCTURE_LOSSY_PARTS: readonly [RegExp, string][] = [
  [/^xl\/(charts\/chart[^/]*\.xml$|chartsheets\/)/i, 'charts'],
  [/^xl\/pivot(Tables|Cache)\//i, 'pivot tables'],
  [/^xl\/(slicers|slicerCaches|timelines|timelineCaches)\//i, 'slicers or timelines'],
  [/^xl\/externalLinks\//i, 'external links'],
  [/^xl\/(queryTables\/|connections\.xml$)/i, 'query tables or data connections'],
  [/^xl\/model\//i, 'a data model'],
  [/^xl\/richData\//i, 'pictures in cells or linked data types'],
  [/^xl\/(ctrlProps|activeX)\//i, 'form controls'],
  [/^xl\/embeddings\//i, 'embedded objects'],
  [/^xl\/threadedComments\//i, 'threaded comments'],
  [/^xl\/(dialogsheets|macrosheets)\//i, 'dialog or macro sheets'],
];

/** The first such content of a package (its label), read by the save (buildStructureStage) and the planner's facts. */
function structureLossyProblem(zip: ZipPackage): string | undefined {
  for (const e of zip.entries) {
    const name = e.name.replace(/^\//, '');
    for (const [re, label] of STRUCTURE_LOSSY_PARTS) {
      if (re.test(name)) return label;
    }
  }
  return undefined;
}

/** The AxisOp of a package op on the sheet named `sheet` (PatchError when its numbers are not valid). */
function axisOpOf(op: AxisPackageOp, sheet: string): AxisOp {
  const axis = op.kind.endsWith('Rows') ? 'row' : 'col';
  const max = axis === 'row' ? MAX_ROWS : MAX_COLS;
  const insert = op.kind.startsWith('insert');
  if (!Number.isInteger(op.at) || !Number.isInteger(op.count) || op.count < 1 || op.at < 0 || op.at >= max || (!insert && op.at + op.count > max) || op.count > max) {
    throw new PatchError(`the ${axis === 'row' ? 'rows' : 'columns'} of a change are not valid`);
  }
  return { sheet, axis, at: op.at, count: op.count, insert };
}

/** A position after an op, for cosmetic places (selection, scroll position): a deleted one goes to the band start. */
function shiftPosClamped(r: number, c: number, op: AxisOp): { r: number; c: number } {
  const p = shiftPos(r, c, op);
  if (p === null) return op.axis === 'row' ? { r: Math.min(op.at, MAX_ROWS - 1), c } : { r, c: Math.min(op.at, MAX_COLS - 1) };
  if (isShiftBlock(p)) return op.axis === 'row' ? { r: MAX_ROWS - 1, c } : { r, c: MAX_COLS - 1 };
  return p;
}

/** A plain sqref (no rules attached: ignoredErrors, protectedRanges) after an axis op: deleted parts dropped ('' = all gone). */
function shiftPlainSqref(sqref: string, op: AxisOp, where: string): string {
  const out: string[] = [];
  let changed = false;
  for (const part of sqref.split(/\s+/)) {
    if (!part) continue;
    const g = decodeRange(part);
    if (!g) throw new PatchError(`${where} has a range that is not valid (${part})`);
    const n = shiftRange(g, op);
    if (isShiftBlock(n)) throw shiftError(n, where);
    if (n === g) out.push(part);
    else {
      changed = true;
      if (n) out.push(shiftRangeText(n));
    }
  }
  return changed ? out.join(' ') : sqref;
}

/** The <f> element of a cell's XML, or undefined. */
interface CellFormula {
  start: number;
  end: number;
  attrs: Map<string, XmlAttr>;
  text: string;
  selfClosing: boolean;
}

function cellFormulaOf(xml: string, P: string, where: string): CellFormula | undefined {
  const tag = `<${P}f`;
  for (let i = xml.indexOf(tag); i >= 0; i = xml.indexOf(tag, i + tag.length)) {
    if (!isXmlNameEnd(xml.charCodeAt(i + tag.length))) continue;
    const gt = startTagEnd(xml.slice(i));
    if (gt < 0) throw new PatchError(`${where} is damaged`);
    const open = xml.slice(i, i + gt + 1);
    const selfClosing = open.endsWith('/>');
    let end = i + gt + 1;
    let text = '';
    if (!selfClosing) {
      const close = xml.indexOf(`</${P}f>`, end);
      if (close < 0) throw new PatchError(`${where} is damaged`);
      text = xmlUnescape(xml.slice(end, close));
      end = close + `</${P}f>`.length;
    }
    return { start: i, end, attrs: parseXmlAttrs(open), text, selfClosing };
  }
  return undefined;
}

function formulaXml(P: string, attrs: ReadonlyMap<string, XmlAttr>, text: string): string {
  return text ? `<${P}f${emitXmlAttrs(attrs)}>${xmlEscapeText(text)}</${P}f>` : `<${P}f${emitXmlAttrs(attrs)}/>`;
}

/** A cell's XML with the r attribute set to `addr` (a cell without r gets one, first) and its <f> replaced by `fXml`. */
function rewriteCellXml(xml: string, P: string, addr: string | undefined, fXml: string | undefined, f: CellFormula | undefined): string {
  let out = xml;
  if (fXml !== undefined && f) out = out.slice(0, f.start) + fXml + out.slice(f.end);
  if (addr !== undefined) {
    const gt = startTagEnd(out);
    const tag = out.slice(0, gt + 1);
    const attrs = parseXmlAttrs(tag);
    if (xmlAttrText(attrs, 'r') !== addr) {
      const next = attrs.has('r') ? attrs : new Map<string, XmlAttr>([['r', { value: addr, quote: '"' }], ...attrs]);
      setXmlAttr(next, 'r', addr);
      out = `<${P}c${emitXmlAttrs(next)}${tag.endsWith('/>') ? '/>' : '>'}` + out.slice(gt + 1);
    }
  }
  return out;
}

/** The shared formula groups, array formulas and data tables of one sheet part. */
interface SheetFormulaIndex {
  shared: Map<string, { master?: { r: number; c: number; text: string; ref: Range; attrs: Map<string, XmlAttr> }; clones: { r: number; c: number }[] }>;
  arrays: { r: number; c: number; ref: Range }[];
  /** Where the first what-if data table formula is (lossy v2: structure is refused). */
  dataTable?: string;
  /** Text of every formula with its cell (normal, array and shared masters; clones are derived). */
  formulas: { r: number; c: number; text: string }[];
}

/** Walks every row of a sheet part (yielding) and calls `fn` with the row and its text (rows that contain `needle` only, when given). */
async function forEachSheetRow(buf: Buffer, L: SheetXmlLayout, o: { onYield?: SaveYieldHook; needle?: Buffer }, fn: (row: RowSpan, text: string) => void): Promise<void> {
  if (L.sdSelfClosing) return;
  const step = saveSlicer(o.onYield, SAVE_YIELD_ROWS);
  for (let pos = L.sdOpenEnd; ;) {
    const rs = findStartTag(buf, L.rowTag, pos, L.sdClose);
    if (rs < 0) break;
    const row = readRowAt(buf, L, rs);
    if (!o.needle || (!row.selfClosing && buf.subarray(row.openEnd, row.end).includes(o.needle))) fn(row, decodeRowText(buf, row, L.where));
    pos = row.end;
    const pause = step();
    if (pause) await pause;
  }
}

/** The cells of a row text: column, xml (for rows that are not self-closing). */
function rowCells(text: string, row: RowSpan, P: string, where: string): { c: number; xml: string; start: number; end: number; body: string }[] {
  if (row.selfClosing) return [];
  const body = text.slice(row.tag.length, text.lastIndexOf(`</${P}row>`));
  return parseRowCells(body, P, row.r, where).map((cell) => ({ c: cell.c, xml: body.slice(cell.start, cell.end), start: cell.start, end: cell.end, body }));
}

async function indexSheetFormulas(buf: Buffer, L: SheetXmlLayout, sheet: string, onYield?: SaveYieldHook): Promise<SheetFormulaIndex> {
  const index: SheetFormulaIndex = { shared: new Map(), arrays: [], formulas: [] };
  const P = L.P;
  await forEachSheetRow(buf, L, { onYield, needle: Buffer.from(`<${P}f`) }, (row, text) => {
    for (const cell of rowCells(text, row, P, L.where)) {
      const where = cellWhere(sheet, row.r, cell.c);
      const f = cellFormulaOf(cell.xml, P, where);
      if (!f) continue;
      const t = xmlAttrText(f.attrs, 't') ?? 'normal';
      if (t === 'dataTable') {
        index.dataTable ??= where;
      } else if (t === 'shared') {
        const si = xmlAttrText(f.attrs, 'si') ?? '';
        let group = index.shared.get(si);
        if (!group) index.shared.set(si, (group = { clones: [] }));
        const refText = xmlAttrText(f.attrs, 'ref');
        if (refText !== undefined) {
          const ref = decodeRange(refText);
          if (!ref || group.master) throw new PatchError(`${where} has a shared formula that is not valid`);
          group.master = { r: row.r, c: cell.c, text: f.text, ref, attrs: f.attrs };
          index.formulas.push({ r: row.r, c: cell.c, text: f.text });
        } else {
          group.clones.push({ r: row.r, c: cell.c });
        }
      } else {
        if (t === 'array') {
          const ref = decodeRange(xmlAttrText(f.attrs, 'ref') ?? '');
          if (!ref) throw new PatchError(`${where} has an array formula without a valid range`);
          index.arrays.push({ r: row.r, c: cell.c, ref });
        }
        if (f.text) index.formulas.push({ r: row.r, c: cell.c, text: f.text });
      }
    }
  });
  for (const [si, group] of index.shared) {
    if (!group.master) throw new PatchError(`the sheet "${sheet}" has a shared formula (si ${si}) without its first cell`);
  }
  return index;
}

/**
 * The new <f> of every shared-formula cell an op changes (old cell key r * MAX_COLS + c -> XML). Kept shared: only the
 * master's <f> changes (text, ref; a deleted master's first surviving clone becomes the master with the same
 * attributes); clones keep their bytes. Written out (an insert inside the group, or a clone that is no longer the
 * translation of the master): every surviving cell gets its own formula (SPEC-0.2.2 §3.3).
 */
function sharedFormulaPlan(index: SheetFormulaIndex, refOp: RefOp, moves: AxisOp | null, sheet: string, P: string, onBlock: (err: PatchError) => void): Map<number, string> {
  const plan = new Map<number, string>();
  for (const group of index.shared.values()) {
    const master = group.master as NonNullable<typeof group.master>;
    const res = shiftSharedGroup({ text: master.text, r: master.r, c: master.c, ref: master.ref }, group.clones, refOp, sheet);
    if (isShiftBlock(res)) {
      onBlock(shiftError(res, cellWhere(sheet, master.r, master.c)));
      continue;
    }
    const cells = [{ r: master.r, c: master.c }, ...group.clones];
    if (!res.masterAt) continue; // every cell is deleted
    const m = res.at.findIndex((p) => p === res.masterAt);
    if (res.keepShared) {
      let ref: Range | null = master.ref;
      if (moves) {
        const n = shiftRange(master.ref, moves);
        if (isShiftBlock(n)) throw shiftError(n, cellWhere(sheet, master.r, master.c));
        ref = n;
      }
      const box = res.ref as Range;
      if (!ref || box.r0 < ref.r0 || box.c0 < ref.c0 || box.r1 > ref.r1 || box.c1 > ref.c1) ref = box;
      if (m === 0 && res.master === master.text && a1Range(ref) === a1Range(master.ref)) continue;
      const attrs = new Map(master.attrs);
      setXmlAttr(attrs, 'ref', a1Range(ref));
      const at = cells[m];
      plan.set(at.r * MAX_COLS + at.c, formulaXml(P, attrs, res.master));
      continue;
    }
    const attrs = new Map([...master.attrs].filter(([k]) => k !== 't' && k !== 'ref' && k !== 'si'));
    for (const [i, text] of res.written ?? []) plan.set(cells[i].r * MAX_COLS + cells[i].c, formulaXml(P, attrs, text));
  }
  return plan;
}

/** New <f> XML of a normal or array formula after the op (undefined = unchanged). Shared cells: sharedFormulaPlan. */
function rewriteCellFormula(f: CellFormula, refOp: RefOp, host: FormulaHost, moves: AxisOp | null, P: string, where: string): string | undefined {
  const t = xmlAttrText(f.attrs, 't') ?? 'normal';
  if (t === 'shared') return undefined;
  if (t === 'dataTable') throw new PatchError(`${where} is a what-if data table; FileStudio cannot move it`);
  let attrs = f.attrs;
  let changed = false;
  if (t === 'array' && moves) {
    const ref = decodeRange(xmlAttrText(f.attrs, 'ref') ?? '');
    if (!ref) throw new PatchError(`${where} has an array formula without a valid range`);
    const n = shiftArrayRef(ref, moves);
    if (isShiftBlock(n)) throw shiftError(n, where);
    if (n && n !== ref) {
      attrs = new Map(f.attrs);
      setXmlAttr(attrs, 'ref', a1Range(n));
      changed = true;
    }
  }
  let text = f.text;
  if (text) {
    const res = rewriteFormula(text, refOp, host);
    if (isShiftBlock(res)) throw shiftError(res, where);
    if (res.changed) {
      text = res.text;
      changed = true;
    }
  }
  return changed ? formulaXml(P, attrs, text) : undefined;
}

/**
 * The new part for a sheet: `row(span, text)` returns a row's new text ('' removes it, undefined keeps its bytes),
 * `before(r)` text to put before row r (Infinity: at the end of <sheetData>), `head` / `tail` the new text before and
 * after <sheetData>. Returns undefined when nothing changed.
 */
async function rewriteSheetRows(
  buf: Buffer,
  L: SheetXmlLayout,
  fns: { row?: (row: RowSpan, text: string) => string | undefined; before?: (r: number) => string; head?: string; tail?: string },
  onYield?: SaveYieldHook,
): Promise<Buffer[] | undefined> {
  const P = L.P;
  const tailStart = sheetTailStart(L);
  const out: Buffer[] = [];
  let changed = false;
  const headBuf = fns.head === undefined ? undefined : Buffer.from(fns.head, 'utf8');
  const tailBuf = fns.tail === undefined ? undefined : Buffer.from(fns.tail, 'utf8');
  if (headBuf && buf.compare(headBuf, 0, headBuf.length, 0, L.sdOpen) !== 0) changed = true;
  if (tailBuf && buf.compare(tailBuf, 0, tailBuf.length, tailStart, buf.length) !== 0) changed = true;
  out.push(headBuf ?? buf.subarray(0, L.sdOpen));
  if (L.sdSelfClosing) {
    const rows = fns.before?.(Infinity) ?? '';
    if (rows) {
      out.push(Buffer.from(`<${P}sheetData>${rows}</${P}sheetData>`, 'utf8'));
      changed = true;
    } else {
      out.push(buf.subarray(L.sdOpen, L.sdOpenEnd));
    }
  } else {
    let copyFrom = L.sdOpen;
    let prevR = -1;
    const step = saveSlicer(onYield, SAVE_YIELD_ROWS);
    const insert = (at: number, text: string): void => {
      if (!text) return;
      out.push(buf.subarray(copyFrom, at), Buffer.from(text, 'utf8'));
      copyFrom = at;
      changed = true;
    };
    for (let pos = L.sdOpenEnd; ;) {
      const rs = findStartTag(buf, L.rowTag, pos, L.sdClose);
      if (rs < 0) break;
      const row = readRowAt(buf, L, rs);
      if (row.r <= prevR) throw new PatchError(`${L.where} has rows out of order (row ${row.r + 1})`);
      prevR = row.r;
      if (fns.before) insert(rs, fns.before(row.r));
      const next = fns.row?.(row, decodeRowText(buf, row, L.where));
      if (next !== undefined) {
        out.push(buf.subarray(copyFrom, rs), Buffer.from(next, 'utf8'));
        copyFrom = row.end;
        changed = true;
      }
      pos = row.end;
      const pause = step();
      if (pause) await pause;
    }
    if (fns.before) insert(L.sdClose, fns.before(Infinity));
    out.push(buf.subarray(copyFrom, tailStart));
  }
  out.push(tailBuf ?? buf.subarray(tailStart));
  return changed ? out : undefined;
}

/**
 * Re-emits a row: `tag` = its new start tag (undefined = as before), `cell(c, xml)` the new XML of a cell (null = removed,
 * undefined = as before). Text between cells is kept.
 */
function mapRowCells(text: string, row: RowSpan, P: string, where: string, tag: string | undefined, cell: (c: number, xml: string) => string | null | undefined): string {
  const startTag = tag ?? row.tag;
  if (row.selfClosing) return startTag;
  const close = text.lastIndexOf(`</${P}row>`);
  const body = text.slice(row.tag.length, close);
  let out = startTag;
  let from = 0;
  for (const span of parseRowCells(body, P, row.r, where)) {
    const next = cell(span.c, body.slice(span.start, span.end));
    if (next === undefined) continue;
    out += body.slice(from, span.start) + (next ?? '');
    from = span.end;
  }
  return out + body.slice(from) + text.slice(close);
}

/** Edits the top-level elements of a sheet head (from the root's children) or tail: `fn(local, xml)` returns new XML ('' removes, undefined keeps). */
function editTopElements(text: string, P: string, isHead: boolean, where: string, fn: (local: string, xml: string) => string | undefined): string {
  const masked = maskXmlMarkup(text, true, where);
  const from = isHead ? headChildrenStart(masked, P, where) : 0;
  const to = isHead ? masked.length : masked.lastIndexOf(`</${P}worksheet`);
  if (to < 0) throw new PatchError(`${where} is damaged (no </worksheet>)`);
  let out = '';
  let last = 0;
  for (const k of xmlTopElements(masked, from, to, where)) {
    const next = fn(k.local, text.slice(k.start, k.end));
    if (next === undefined) continue;
    out += text.slice(last, k.start) + next;
    last = k.end;
  }
  return last ? out + text.slice(last) : text;
}

/** Replaces the attributes of the start tag at the beginning of `xml` (same element name, same closing). */
function withStartTag(xml: string, change: (attrs: Map<string, XmlAttr>) => void): string {
  const gt = startTagEnd(xml);
  const tag = xml.slice(0, gt + 1);
  const name = /^<([^\s/>]+)/.exec(tag)?.[1] ?? '';
  const attrs = parseXmlAttrs(tag);
  const before = emitXmlAttrs(attrs);
  change(attrs);
  const after = emitXmlAttrs(attrs);
  return before === after ? xml : `<${name}${after}${tag.endsWith('/>') ? '/>' : '>'}` + xml.slice(gt + 1);
}

/** Rewrites the text of every child element `local` (a formula: <formula>, <formula1>, <formula2>) inside `xml`. */
function mapFormulaElements(xml: string, P: string, locals: readonly string[], fn: (text: string) => string): string {
  const re = new RegExp(`(<${regexEscape(P)}(${locals.join('|')})(?:\\s[^>]*)?>)([\\s\\S]*?)(</${regexEscape(P)}\\2>)`, 'g');
  return xml.replace(re, (all: string, open: string, _local: string, inner: string, close: string) => {
    const text = xmlUnescape(inner);
    const next = fn(text);
    return next === text ? all : open + xmlEscapeText(next) + close;
  });
}

/** Ranges of an sqref (PatchError when one is not valid). */
function sqrefRanges(sqref: string, where: string): Range[] {
  const out: Range[] = [];
  for (const part of sqref.split(/\s+/)) {
    if (!part) continue;
    const g = decodeRange(part);
    if (!g) throw new PatchError(`${where} has a range that is not valid (${part})`);
    out.push(g);
  }
  return out;
}

/**
 * A <conditionalFormatting> or <dataValidation> element after an op: formulas re-anchored (shiftAnchoredFormula, §3.4),
 * the sqref moved (only on the op sheet). '' = the element goes (all its cells were deleted).
 */
function shiftRuleElement(xml: string, P: string, kind: 'cf' | 'dv', refOp: RefOp, moves: AxisOp | null, sheet: string, where: string): string {
  const label = kind === 'cf' ? 'conditional format' : 'data validation';
  const gt = startTagEnd(xml);
  const attrs = parseXmlAttrs(xml.slice(0, gt + 1));
  const sqref = xmlAttrText(attrs, 'sqref') ?? '';
  const ranges = sqrefRanges(sqref, where);
  if (!ranges.length) return xml;
  const site = `${where} (${label} ${sqref})`;
  const shift = (text: string): string => {
    const res = shiftAnchoredFormula(text, ranges, refOp, sheet);
    if (isShiftBlock(res)) throw shiftError(res, site);
    return res.text;
  };
  let out = mapFormulaElements(xml, P, kind === 'cf' ? ['formula'] : ['formula1', 'formula2'], shift);
  if (kind === 'cf') {
    // Data bars, colour scales, icon sets: a threshold of type "formula" holds a formula in its val attribute.
    out = out.replace(new RegExp(`<${regexEscape(P)}cfvo\\b[^>]*>`, 'g'), (tag: string) => {
      const a = parseXmlAttrs(tag);
      const val = xmlAttrText(a, 'val');
      if (xmlAttrText(a, 'type') !== 'formula' || val === undefined) return tag;
      const next = shift(val);
      return next === val ? tag : withStartTag(tag, (m) => setXmlAttr(m, 'val', xmlEscapeAttr(next)));
    });
  }
  if (!moves) return out;
  const next = shiftSqref(sqref, moves);
  if (isShiftBlock(next)) throw shiftError(next, site);
  if (next === '') return '';
  return next === sqref ? out : withStartTag(out, (m) => setXmlAttr(m, 'sqref', next));
}

/** The children of an element mapped by `fn` (undefined keeps, '' removes); a `count` attribute follows; '' when none is left. */
function mapChildren(xml: string, where: string, fn: (child: XmlChild) => string | undefined): string {
  const masked = maskXmlMarkup(xml, true, where);
  const gt = startTagEnd(masked);
  if (gt < 0 || masked[gt - 1] === '/') return xml;
  const close = masked.lastIndexOf('</');
  let out = '';
  let last = gt + 1;
  let changed = false;
  let count = 0;
  for (const k of xmlTopElements(masked, gt + 1, close, where)) {
    const real = xml.slice(k.start, k.end);
    const next = fn({ local: k.local, open: real.slice(0, startTagEnd(real) + 1), xml: real });
    if (next === undefined) {
      count++;
      continue;
    }
    changed = true;
    if (next) count++;
    out += xml.slice(last, k.start) + next;
    last = k.end;
  }
  if (!changed) return xml;
  if (!count) return '';
  return withStartTag(xml.slice(0, gt + 1) + out + xml.slice(last), (a) => {
    if (a.has('count')) setXmlAttr(a, 'count', String(count));
  });
}

// ----- structure -----

/** Top-level worksheet elements the axis patcher knows (others, and the ones it refuses, block). */
const AXIS_SHEET_ELEMENTS: ReadonlySet<string> = new Set([
  'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'protectedRanges', 'autoFilter',
  'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup',
  'headerFooter', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'tableParts', 'ignoredErrors', 'extLst', 'customProperties',
]);
/** Elements that carry positions FileStudio does not move (SPEC-0.2.2 §3.3 "unknownContent"), with their user text. */
const AXIS_REFUSED_ELEMENTS: Readonly<Record<string, string>> = {
  rowBreaks: 'page breaks', colBreaks: 'page breaks', scenarios: 'scenarios', customSheetViews: 'custom views', dataConsolidate: 'a data consolidation',
  cellWatches: 'cell watches', smartTags: 'smart tags', controls: 'form controls', oleObjects: 'embedded objects', webPublishItems: 'web publish items',
  sortState: 'a saved sort', sheetProtection: 'protection (the sheet is protected)', AlternateContent: 'content for other Excel versions',
};

/** Refuses a sheet with content the axis / sort patchers cannot move (head and tail top-level elements, extLst entries). */
function checkSheetElements(head: string, tail: string, P: string, where: string): void {
  for (const [text, isHead] of [[head, true], [tail, false]] as const) {
    editTopElements(text, P, isHead, where, (local, xml) => {
      const refused = AXIS_REFUSED_ELEMENTS[local];
      if (refused) throw new PatchError(`${where} has ${refused}; FileStudio cannot move it yet`);
      if (!AXIS_SHEET_ELEMENTS.has(local)) throw new PatchError(`${where} has content FileStudio does not know (<${local}>)`);
      if (local === 'extLst' && /<(?:[\w.-]+:)?ext[\s>/]/.test(xml)) throw new PatchError(`${where} has an extension (extLst) FileStudio cannot move yet`);
      if (local === 'autoFilter' && /<(?:[\w.-]+:)?sortState[\s>/]/.test(xml)) throw new PatchError(`${where} has a saved sort in its filter; FileStudio cannot move it yet`);
      return undefined;
    });
  }
}

/** One worksheet of a structure stage. */
interface StageSheet {
  sheetId: number;
  name: string;
  part: string;
  buf: Buffer;
  L: SheetXmlLayout;
  where: string;
  relsPath?: string;
  rels: XlsxRel[];
}

/** One structural op being applied to one package (one build stage). */
interface StructureStage {
  zip: ZipPackage;
  pkg: XlsxPackage;
  onYield?: SaveYieldHook;
  changes: Map<string, readonly Uint8Array[] | null>;
  added: { name: string; parts: readonly Uint8Array[] }[];
  /** Part names of the loaded file (lower case): a new sheet does not take them, also when their sheet was deleted. */
  reserved?: ReadonlySet<string>;
  wbXml: string;
  wbRelsXml: string;
  ctXml: string;
  /** Worksheet names in tab order before / after the op (app.xml titles). */
  titlesBefore: string[];
  titlesAfter?: string[];
  sheets: StageSheet[];
  /** Reference blocks found so far: the stage fails at its end and lists them all (§5.5). */
  blocks: string[];
}

/** Runs `fn`; a PatchError is collected in st.blocks instead of stopping at the first place. */
function collectBlock<T>(st: StructureStage, fn: () => T): T | undefined {
  try {
    return fn();
  } catch (err) {
    if (!(err instanceof PatchError)) throw err;
    st.blocks.push(err.message);
    return undefined;
  }
}

/** The blocks of a stage as one message: the first 12 places, then "+N more" (contract §3.4). */
function blocksText(blocks: readonly string[]): string {
  return blocks.slice(0, 12).join('; ') + (blocks.length > 12 ? `; +${blocks.length - 12} more` : '');
}

async function loadStageSheets(zip: ZipPackage, pkg: XlsxPackage, onYield?: SaveYieldHook): Promise<StageSheet[]> {
  const out: StageSheet[] = [];
  for (const ref of pkg.sheets) {
    if (!WORKSHEET_REL_RE.test(ref.type)) continue;
    const entry = ref.part ? zip.get(ref.part) : undefined;
    if (!ref.part || !entry) throw new PatchError(`the part of the sheet "${sheetLabel(ref)}" is missing`);
    const buf = await readEntry(zip, entry, onYield);
    const where = `the sheet "${sheetLabel(ref)}"`;
    const L = await sheetLayout(buf, where, onYield);
    const relsPath = entryNameOf(zip, relsPartOf(ref.part));
    const relsXml = relsPath ? await readPartText(zip, relsPath, onYield) : undefined;
    out.push({ sheetId: ref.sheetId, name: ref.name, part: entry.name, buf, L, where, relsPath, rels: relsXml ? parseRels(relsXml).filter((rel) => !rel.external) : [] });
  }
  return out;
}

/** The part a sheet relationship of type `suffix` points at (first one), with its text. */
async function sheetRelPart(st: StructureStage, sheet: StageSheet, suffix: RegExp): Promise<{ path: string; text: string }[]> {
  const out: { path: string; text: string }[] = [];
  for (const rel of sheet.rels) {
    if (!suffix.test(rel.type)) continue;
    const path = entryNameOf(st.zip, resolvePartTarget(sheet.part, rel.target));
    if (!path) throw new PatchError(`${sheet.where} points at a missing part (${rel.target})`);
    out.push({ path, text: (await readPartText(st.zip, path, st.onYield)) ?? '' });
  }
  return out;
}

/**
 * Rewrites the formulas of one sheet for `refOp` (every op) and, when `moves` is set (the op sheet of an axis op), moves
 * its rows / cells and every position-carrying element of its head and tail. Registers the new part in st.changes.
 */
async function rewriteStageSheet(st: StructureStage, sheet: StageSheet, refOp: RefOp, moves: AxisOp | null): Promise<SheetFormulaIndex | undefined> {
  const { buf, L } = sheet;
  const P = L.P;
  // Another sheet's part without any "!" holds no formula reference to another sheet; a data consolidation or an
  // extension can name a sheet without "!", so those are checked too.
  if (!moves && !buf.includes(0x21) && !buf.includes('dataConsolidate') && !buf.includes('extLst')) return undefined;
  const head = partSliceText(buf, 0, L.sdOpen, sheet.where);
  const tail = partSliceText(buf, sheetTailStart(L), buf.length, sheet.where);
  if (moves) checkSheetElements(head, tail, P, sheet.where);
  const index = await indexSheetFormulas(buf, L, sheet.name, st.onYield);
  if (index.dataTable) throw new PatchError(`${index.dataTable} is a what-if data table; FileStudio cannot move it`);
  const plan = sharedFormulaPlan(index, refOp, moves, sheet.name, P, (err) => st.blocks.push(err.message));
  const rowAxis = moves?.axis === 'row';
  const fTag = `<${P}f`;
  const cellFn = (r: number, newR: number) => (c: number, xml: string): string | null | undefined => {
    let newC = c;
    if (moves && !rowAxis) {
      const p = shiftPos(r, c, moves);
      if (p === null) return null;
      if (isShiftBlock(p)) throw shiftError(p, cellWhere(sheet.name, r, c));
      newC = p.c;
    }
    const where = cellWhere(sheet.name, r, c);
    const f = xml.includes(fTag) ? cellFormulaOf(xml, P, where) : undefined;
    let fXml: string | undefined;
    if (f) fXml = plan.get(r * MAX_COLS + c) ?? collectBlock(st, () => rewriteCellFormula(f, refOp, { sheet: sheet.name, r, c }, moves, P, where));
    const addr = newR !== r || newC !== c ? `${indexToCol(newC)}${newR + 1}` : undefined;
    if (addr === undefined && fXml === undefined) return undefined;
    return rewriteCellXml(xml, P, addr, fXml, f);
  };
  const row = (span: RowSpan, text: string): string | undefined => {
    let newR = span.r;
    let tag: string | undefined;
    if (moves && rowAxis) {
      const p = shiftPos(span.r, 0, moves);
      if (p === null) return '';
      if (isShiftBlock(p)) throw new PatchError(`${sheet.where}: row ${span.r + 1} would be pushed past the end of the sheet`);
      newR = p.r;
    }
    if (newR !== span.r || (moves && !rowAxis && /\sspans\s*=/.test(span.tag))) {
      const attrs = parseXmlAttrs(span.tag);
      setXmlAttr(attrs, 'r', String(newR + 1));
      if (moves && !rowAxis) attrs.delete('spans'); // optional; the cells under it moved
      tag = `<${P}row${emitXmlAttrs(attrs)}${span.selfClosing ? '/>' : '>'}`;
    }
    if (!tag && !text.includes(fTag) && !(moves && !rowAxis)) return undefined;
    const next = mapRowCells(text, span, P, sheet.where, tag, cellFn(span.r, newR));
    return next === text ? undefined : next;
  };
  let newHead = head;
  let newTail = tail;
  if (moves) {
    newHead = shiftSheetHead(head, P, moves, sheet.where);
    newTail = shiftSheetTail(st, tail, P, refOp, moves, sheet.name, sheet.where);
  } else {
    newTail = editTopElements(tail, P, false, sheet.where, (local, xml) => {
      if (local === 'conditionalFormatting') return collectBlock(st, () => shiftRuleElement(xml, P, 'cf', refOp, null, sheet.name, sheet.where));
      if (local === 'dataValidations') {
        return mapChildren(xml, sheet.where, (child) => (child.local === 'dataValidation' ? collectBlock(st, () => shiftRuleElement(child.xml, P, 'dv', refOp, null, sheet.name, sheet.where)) : undefined));
      }
      const problem = foreignRefProblem(local, xml, refOp, sheet.name, sheet.where);
      if (problem) throw new PatchError(`${sheet.where} has ${problem}`);
      return undefined;
    });
  }
  const parts = await rewriteSheetRows(buf, L, { row, head: newHead === head ? undefined : newHead, tail: newTail === tail ? undefined : newTail }, st.onYield);
  if (parts) st.changes.set(sheet.part, parts);
  return index;
}

/** An extLst / dataConsolidate of the sheet `sheet` that refers to what `refOp` changes (not rewritten), else undefined. */
function foreignRefProblem(local: string, xml: string, refOp: RefOp, sheet: string, where: string): string | undefined {
  const changedSheet = refOpSheet(refOp);
  if (local === 'extLst') {
    if (extFormulasChange(xml, refOp, sheet)) return 'an extension (extLst) that refers to the changed sheet; FileStudio cannot change it yet';
    if (changedSheet !== null && unknownExtNames(xml, changedSheet, where)) return 'an extension (extLst) FileStudio does not know that may refer to the changed sheet; FileStudio cannot change it';
  } else if (local === 'dataConsolidate' && changedSheet !== null) {
    for (const m of xml.matchAll(/<(?:[\w.-]+:)?dataRef\b[^>]*>/g)) {
      if (sameSheetName(xmlAttrText(parseXmlAttrs(m[0]), 'sheet') ?? null, changedSheet)) return 'a data consolidation that refers to the changed sheet; FileStudio cannot move it yet';
    }
  }
  return undefined;
}

/** The sheet whose cells or name an op changes (null: a sheet move, which moves no cell). */
function refOpSheet(refOp: RefOp): string | null {
  return refOp.kind === 'axis' ? refOp.sheet : refOp.kind === 'rename' ? refOp.from : refOp.kind === 'sheetDelete' ? refOp.sheet : null;
}

/** x14 / x15 worksheet extensions whose references are formulas in <xm:f> (extFormulasChange checks them). */
const KNOWN_FORMULA_EXT_URIS: ReadonlySet<string> = new Set([
  '{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}', // x14 data validations
  '{78C0D931-6437-407D-A8EE-F0AAD7539E65}', // x14 conditional formats
  '{05C60535-1F16-4FD2-B633-F4F36F0B64E0}', // x14 sparklines
]);

/** Does an extension FileStudio does not know mention the sheet name anywhere (fail closed, contract §5.5)? */
function unknownExtNames(xml: string, sheet: string, where: string): boolean {
  const names = [sheet, sheet.replace(/'/g, "''")].map((n) => n.toLowerCase());
  let found = false;
  mapChildren(xml, where, (child) => {
    if (child.local !== 'ext') return undefined;
    const uri = (xmlAttrText(parseXmlAttrs(child.open), 'uri') ?? '').toUpperCase();
    const text = xmlUnescape(child.xml).toLowerCase();
    if (!KNOWN_FORMULA_EXT_URIS.has(uri) && names.some((n) => text.includes(n))) found = true;
    return undefined;
  });
  return found;
}

/**
 * Would the op change a formula inside another sheet's extLst (x14 data validations / conditional formats keep their
 * formulas in <xm:f>)? Those are not rewritten (SPEC-0.2.2 §3.3: lossy for structure), so the op is refused then.
 */
function extFormulasChange(xml: string, refOp: RefOp, sheet: string): boolean {
  for (const m of xml.matchAll(/<((?:[\w.-]+:)?)f>([\s\S]*?)<\/\1f>/g)) {
    const res = rewriteFormula(xmlUnescape(m[2]), refOp, { sheet, r: 0, c: 0 });
    if (isShiftBlock(res) || res.changed) return true;
  }
  return false;
}

/** The sheet head after an axis op: dimension, panes / selections / scroll position, <cols> ranges. */
function shiftSheetHead(head: string, P: string, op: AxisOp, where: string): string {
  const rows = op.axis === 'row';
  return editTopElements(head, P, true, where, (local, xml) => {
    if (local === 'dimension') {
      return withStartTag(xml, (attrs) => {
        const g = decodeRange(xmlAttrText(attrs, 'ref') ?? '');
        if (!g) return;
        const n = shiftRange(g, op);
        const next = n === null ? 'A1' : isShiftBlock(n) ? a1Range(rows ? { ...g, r1: MAX_ROWS - 1 } : { ...g, c1: MAX_COLS - 1 }) : a1Range(n);
        if (n !== g) setXmlAttr(attrs, 'ref', next);
      });
    }
    if (local === 'sheetViews') return shiftSheetViews(xml, P, op, where);
    if (local === 'cols') return shiftColsXml(xml, P, op, where);
    return undefined;
  });
}

function a1Cell(p: { r: number; c: number }): string {
  return `${indexToCol(p.c)}${p.r + 1}`;
}

/** <sheetViews> after an axis op: frozen panes (shiftPane), top-left cells, selections (cosmetic, never block). */
function shiftSheetViews(xml: string, P: string, op: AxisOp, where: string): string {
  if (/<(?:[\w.-]+:)?(pivotSelection|extLst)[\s>/]/.test(maskXmlMarkup(xml, true, where))) throw new PatchError(`${where} has a view FileStudio cannot move (pivot selection or extension)`);
  const cellAttr = (attrs: Map<string, XmlAttr>, name: string): void => {
    const p = decodeCell(xmlAttrText(attrs, name) ?? '');
    if (!p) return;
    const n = shiftPosClamped(p.r, p.c, op);
    if (n.r !== p.r || n.c !== p.c) setXmlAttr(attrs, name, a1Cell(n));
  };
  const re = new RegExp(`<${regexEscape(P)}(sheetView|pane|selection)(?=[\\s/>])[^>]*>`, 'g');
  return xml.replace(re, (tag: string, local: string) => withStartTag(tag, (attrs) => {
    if (local === 'sheetView') cellAttr(attrs, 'topLeftCell');
    else if (local === 'pane') {
      const state = xmlAttrText(attrs, 'state') ?? 'split';
      const tl = decodeCell(xmlAttrText(attrs, 'topLeftCell') ?? '') ?? { r: 0, c: 0 };
      if (state === 'frozen' || state === 'frozenSplit') {
        const x = Number(xmlAttrText(attrs, 'xSplit') ?? 0);
        const y = Number(xmlAttrText(attrs, 'ySplit') ?? 0);
        if (!Number.isInteger(x) || !Number.isInteger(y)) throw new PatchError(`${where} has a frozen pane that is not valid`);
        const n = shiftPane({ xSplit: x, ySplit: y, topLeft: tl }, op);
        if (n.xSplit !== x) setXmlAttr(attrs, 'xSplit', String(n.xSplit));
        if (n.ySplit !== y) setXmlAttr(attrs, 'ySplit', String(n.ySplit));
        if (attrs.has('topLeftCell') && (n.topLeft.r !== tl.r || n.topLeft.c !== tl.c)) setXmlAttr(attrs, 'topLeftCell', a1Cell(n.topLeft));
      } else {
        cellAttr(attrs, 'topLeftCell'); // a split pane (not frozen): its size is in twips, only the scroll position moves
      }
    } else {
      cellAttr(attrs, 'activeCell');
      const sqref = xmlAttrText(attrs, 'sqref');
      if (sqref !== undefined) {
        const parts = sqref.split(/\s+/).filter(Boolean).map((part) => {
          const g = decodeRange(part);
          if (!g) return part;
          const n = shiftRange(g, op);
          if (n === g) return part;
          if (n === null || isShiftBlock(n)) return a1Cell(shiftPosClamped(g.r0, g.c0, op));
          return a1Range(n);
        });
        const next = parts.join(' ');
        if (next !== sqref) setXmlAttr(attrs, 'sqref', next);
      }
    }
  }));
}

/** <cols> after a column op: each <col min max> range by the interval rule (a range pushed past XFD loses that part). Row ops: unchanged. */
function shiftColsXml(xml: string, P: string, op: AxisOp, where: string): string | undefined {
  if (op.axis !== 'col') return undefined;
  const re = new RegExp(`<${regexEscape(P)}col(?=[\\s/>])[^>]*>`, 'g');
  let empty = true;
  let seen = false;
  const out = xml.replace(re, (tag: string) => {
    seen = true;
    const attrs = parseXmlAttrs(tag);
    const min = Number(xmlAttrText(attrs, 'min'));
    const max = Number(xmlAttrText(attrs, 'max'));
    if (!Number.isInteger(min) || !Number.isInteger(max) || min < 1 || max < min || max > MAX_COLS) throw new PatchError(`${where} has column ranges (<col>) that are not valid`);
    let s = shiftInterval(min - 1, max - 1, op, MAX_COLS, true);
    if (s === 'offSheet') {
      // Only formatting is pushed off (cells pushed off block on their own): keep what still fits.
      const lo = min - 1 >= op.at ? min - 1 + op.count : min - 1;
      if (lo > MAX_COLS - 1) return '';
      s = { a: lo, b: MAX_COLS - 1 };
    }
    if (s === 'deleted') return '';
    empty = false;
    if (s.a === min - 1 && s.b === max - 1) return tag;
    const res = s;
    return withStartTag(tag, (m) => {
      setXmlAttr(m, 'min', String(res.a + 1));
      setXmlAttr(m, 'max', String(res.b + 1));
    });
  });
  return seen && empty ? '' : out;
}

/** The sheet tail after an axis op on this sheet: filter, merges, CF, DV, hyperlinks, ignored errors, protected ranges. */
function shiftSheetTail(st: StructureStage, tail: string, P: string, refOp: RefOp, op: AxisOp, sheet: string, where: string): string {
  return editTopElements(tail, P, false, where, (local, xml) => {
    switch (local) {
      case 'mergeCells':
        return mapChildren(xml, where, (child) => {
          if (child.local !== 'mergeCell') return undefined;
          const ref = xmlAttrText(parseXmlAttrs(child.open), 'ref') ?? '';
          const g = decodeRange(ref);
          if (!g) throw new PatchError(`${where} has a merged range that is not valid (${ref})`);
          const n = shiftMerge(g, op);
          if (isShiftBlock(n)) throw shiftError(n, `${where} (merged cells ${ref})`);
          if (n === null) return '';
          return n === g ? undefined : withStartTag(child.xml, (a) => setXmlAttr(a, 'ref', a1Range(n)));
        });
      case 'conditionalFormatting':
        return collectBlock(st, () => shiftRuleElement(xml, P, 'cf', refOp, op, sheet, where));
      case 'dataValidations':
        return mapChildren(xml, where, (child) => (child.local === 'dataValidation' ? collectBlock(st, () => shiftRuleElement(child.xml, P, 'dv', refOp, op, sheet, where)) : undefined));
      case 'hyperlinks':
        return mapChildren(xml, where, (child) => {
          if (child.local !== 'hyperlink') return undefined;
          const ref = xmlAttrText(parseXmlAttrs(child.open), 'ref') ?? '';
          const g = decodeRange(ref);
          if (!g) throw new PatchError(`${where} has a hyperlink with a range that is not valid (${ref})`);
          const n = shiftRange(g, op);
          if (isShiftBlock(n)) throw shiftError(n, `${where} (hyperlink ${ref})`);
          if (n === null) return ''; // deleted with its cells (its location text never changes)
          return n === g ? undefined : withStartTag(child.xml, (a) => setXmlAttr(a, 'ref', a1Range(n)));
        });
      case 'ignoredErrors':
        return mapChildren(xml, where, (child) => {
          if (child.local !== 'ignoredError') return undefined;
          const sqref = xmlAttrText(parseXmlAttrs(child.open), 'sqref') ?? '';
          const next = shiftPlainSqref(sqref, op, where);
          if (next === '') return '';
          return next === sqref ? undefined : withStartTag(child.xml, (a) => setXmlAttr(a, 'sqref', next));
        });
      case 'protectedRanges':
        return mapChildren(xml, where, (child) => {
          if (child.local !== 'protectedRange') return undefined;
          const sqref = xmlAttrText(parseXmlAttrs(child.open), 'sqref') ?? '';
          const next = shiftPlainSqref(sqref, op, where);
          if (next === '') return '';
          return next === sqref ? undefined : withStartTag(child.xml, (a) => setXmlAttr(a, 'sqref', next));
        });
      case 'autoFilter': {
        const attrs = parseXmlAttrs(xml.slice(0, startTagEnd(xml) + 1));
        const ref = xmlAttrText(attrs, 'ref') ?? '';
        const g = decodeRange(ref);
        if (!g) throw new PatchError(`${where} has a filter with a range that is not valid (${ref})`);
        const re = new RegExp(`<${regexEscape(P)}filterColumn(?=[\\s/>])[^>]*>`, 'g');
        const ids = [...xml.matchAll(re)].map((m) => Number(xmlAttrText(parseXmlAttrs(m[0]), 'colId')));
        if (ids.some((id) => !Number.isInteger(id) || id < 0)) throw new PatchError(`${where} has a filter column that is not valid`);
        const n = shiftAutoFilter(g, ids, op);
        if (isShiftBlock(n)) throw shiftError(n, `${where} (filter ${ref})`);
        let out = xml.replace(re, (tag: string) => withStartTag(tag, (a) => {
          const id = Number(xmlAttrText(a, 'colId'));
          const next = n.colIds.get(id);
          if (next !== undefined && next !== id) setXmlAttr(a, 'colId', String(next));
        }));
        if (n.ref !== g) out = withStartTag(out, (a) => setXmlAttr(a, 'ref', a1Range(n.ref)));
        return out;
      }
      default:
        return undefined;
    }
  });
}

/** Notes of the op sheet: <comment ref> moves with its cell; a note in a deleted band blocks ('note'). `map` gives the new cell. */
function moveCommentRefs(text: string, where: string, map: (r: number, c: number) => { r: number; c: number } | null | ShiftBlock): string {
  return text.replace(/<((?:[\w.-]+:)?)comment\b[^>]*>/g, (tag: string) => {
    const attrs = parseXmlAttrs(tag);
    const ref = xmlAttrText(attrs, 'ref') ?? '';
    const p = decodeCell(ref);
    if (!p) throw new PatchError(`${where} has a note with a cell reference that is not valid (${ref})`);
    const n = map(p.r, p.c);
    if (n === null) throw shiftError({ block: 'note', detail: ref }, where);
    if (isShiftBlock(n)) throw shiftError(n, `${where} (note ${ref})`);
    return n.r === p.r && n.c === p.c ? tag : withStartTag(tag, (a) => setXmlAttr(a, 'ref', a1Cell(n)));
  });
}

/** The VML of the op sheet's notes: x:Row / x:Column follow the cell, x:Anchor moves with it (shiftNoteBox). Other VML shapes block. */
function moveNoteShapes(vml: string, where: string, map: (r: number, c: number) => { r: number; c: number } | null | ShiftBlock): string {
  return vml.replace(/<((?:[\w.-]+:)?)ClientData\b([^>]*)>([\s\S]*?)<\/\1ClientData>/g, (all: string, x: string, attrText: string, inner: string) => {
    const type = /ObjectType\s*=\s*["']([^"']*)["']/.exec(attrText)?.[1];
    if (type !== 'Note') throw new PatchError(`${where} has a drawing object (${type ?? 'unknown'}) FileStudio cannot move yet`);
    const num = (local: string): RegExpExecArray | null => new RegExp(`<${regexEscape(x)}${local}>\\s*(\\d+)\\s*</${regexEscape(x)}${local}>`).exec(inner);
    const row = num('Row');
    const col = num('Column');
    if (!row || !col) throw new PatchError(`${where} has a note shape without its cell`);
    const r = Number(row[1]);
    const c = Number(col[1]);
    const n = map(r, c);
    if (n === null) throw shiftError({ block: 'note', detail: a1Cell({ r, c }) }, where);
    if (isShiftBlock(n)) throw shiftError(n, `${where} (note ${a1Cell({ r, c })})`);
    if (n.r === r && n.c === c) return all;
    let next = inner
      .replace(row[0], () => row[0].replace(row[1], String(n.r)))
      .replace(col[0], () => col[0].replace(col[1], String(n.c)));
    next = next.replace(new RegExp(`(<${regexEscape(x)}Anchor>)([\\s\\S]*?)(</${regexEscape(x)}Anchor>)`), (a: string, open: string, body: string, close: string) => {
      const nums = body.match(/-?\d+/g)?.map(Number) ?? [];
      if (nums.length !== 8) throw new PatchError(`${where} has a note box that is not valid`);
      const box = shiftNoteBox(nums, n.r - r, n.c - c);
      let k = 0;
      return open + body.replace(/-?\d+/g, () => String(box[k++])) + close;
    });
    return all.replace(inner, () => next);
  });
}

/** The drawing of the op sheet: twoCellAnchor ends move (shiftAnchor); oneCellAnchor and unknown content block. */
function shiftDrawingXml(text: string, op: AxisOp, where: string): string {
  const masked = maskXmlMarkup(text, true, where);
  const root = /<((?:[\w.-]+:)?)wsDr(?=[\s>/])/.exec(masked);
  if (!root) throw new PatchError(`${where} has a drawing FileStudio does not know`);
  const X = root[1];
  const openEnd = root.index + startTagEnd(masked.slice(root.index)) + 1;
  const close = masked.lastIndexOf(`</${X}wsDr>`);
  if (close < 0) return text; // <wsDr/>: nothing in it
  let out = '';
  let last = 0;
  for (const k of xmlTopElements(masked, openEnd, close, where)) {
    const xml = text.slice(k.start, k.end);
    if (k.local === 'absoluteAnchor') continue;
    if (k.local !== 'twoCellAnchor' && k.local !== 'oneCellAnchor') throw new PatchError(`${where} has drawing content FileStudio cannot move (<${k.local}>)`);
    const end = (local: string): { m: RegExpExecArray; e: AnchorEnd } | undefined => {
      const m = new RegExp(`<${regexEscape(X)}${local}>([\\s\\S]*?)</${regexEscape(X)}${local}>`).exec(xml);
      if (!m) return undefined;
      const n = (name: string): number => Number(new RegExp(`<${regexEscape(X)}${name}>\\s*(-?\\d+)\\s*</${regexEscape(X)}${name}>`).exec(m[1])?.[1] ?? NaN);
      const e = { c: n('col'), cOff: n('colOff'), r: n('row'), rOff: n('rowOff') };
      if (Object.values(e).some((v) => !Number.isInteger(v))) throw new PatchError(`${where} has a drawing anchor that is not valid`);
      return { m, e };
    };
    const from = end('from');
    const to = end('to');
    const editAs = /\seditAs\s*=\s*["'](\w+)["']/.exec(xml.slice(0, startTagEnd(xml) + 1))?.[1] as DrawingAnchor['editAs'] | undefined;
    const anchor: DrawingAnchor = { kind: k.local === 'twoCellAnchor' ? 'twoCell' : 'oneCell', editAs, from: from?.e, to: to?.e };
    const res = shiftAnchor(anchor, op);
    if (isShiftBlock(res)) throw shiftError(res, where);
    if (res === anchor) continue;
    const put = (part: { m: RegExpExecArray; e: AnchorEnd } | undefined, e: AnchorEnd | undefined, src: string): string => {
      if (!part || !e) return src;
      const body = part.m[1]
        .replace(new RegExp(`(<${regexEscape(X)}col>)\\s*-?\\d+\\s*(</${regexEscape(X)}col>)`), `$1${e.c}$2`)
        .replace(new RegExp(`(<${regexEscape(X)}row>)\\s*-?\\d+\\s*(</${regexEscape(X)}row>)`), `$1${e.r}$2`);
      return src.replace(part.m[0], () => part.m[0].replace(part.m[1], () => body));
    };
    out += text.slice(last, k.start) + put(to, res.to, put(from, res.from, xml));
    last = k.end;
  }
  return last ? out + text.slice(last) : text;
}

/** A table part: its ref, header / totals rows, sortState, and the formulas of its columns. */
function tableInfo(text: string, where: string): { tag: string; ref: Range; header: boolean; totals: boolean } {
  const tag = /<(?:[\w.-]+:)?table\b[^>]*>/.exec(text)?.[0];
  const attrs = tag ? parseXmlAttrs(tag) : undefined;
  const ref = attrs ? decodeRange(xmlAttrText(attrs, 'ref') ?? '') : undefined;
  if (!tag || !attrs || !ref) throw new PatchError(`${where} has no valid range`);
  const header = xmlAttrText(attrs, 'headerRowCount') !== '0';
  const totals = Number(xmlAttrText(attrs, 'totalsRowCount') ?? 0) > 0;
  return { tag, ref, header, totals };
}

/** Table names of a sheet (for the "table in use" check of sheetDelete). */
function tableNameOf(text: string): string | undefined {
  const tag = /<(?:[\w.-]+:)?table\b[^>]*>/.exec(text)?.[0];
  if (!tag) return undefined;
  const attrs = parseXmlAttrs(tag);
  return xmlAttrText(attrs, 'displayName') ?? xmlAttrText(attrs, 'name');
}

/** A table after an op: ref + autoFilter ref (the op sheet's tables, shiftTable) and its column formulas (every table). */
function shiftTableXml(text: string, refOp: RefOp, moves: AxisOp | null, sheet: string, where: string): string {
  const info = tableInfo(text, where);
  let out = text;
  if (moves) {
    const n = shiftTable({ ref: info.ref, header: info.header, totals: info.totals }, moves);
    if (isShiftBlock(n)) throw shiftError(n, where);
    if (n !== info.ref) {
      if (/<(?:[\w.-]+:)?sortState[\s>/]/.test(text)) throw new PatchError(`${where} has a saved sort; FileStudio cannot move it yet`);
      const nextTag = withStartTag(info.tag, (a) => setXmlAttr(a, 'ref', a1Range(n)));
      out = out.replace(info.tag, () => nextTag);
      out = out.replace(/<((?:[\w.-]+:)?)autoFilter\b[^>]*>/, (tag: string) => withStartTag(tag, (a) => {
        const g = decodeRange(xmlAttrText(a, 'ref') ?? '');
        if (!g) throw new PatchError(`${where} has a filter with a range that is not valid`);
        const m = shiftRange(g, moves);
        if (m === null || isShiftBlock(m)) throw new PatchError(`${where}: its filter cannot move`);
        if (m !== g) setXmlAttr(a, 'ref', a1Range(m));
      }));
    }
  }
  const P = /<((?:[\w.-]+:)?)table\b/.exec(text)?.[1] ?? '';
  return mapFormulaElements(out, P, ['calculatedColumnFormula', 'totalsRowFormula'], (formula) => {
    const res = rewriteFormula(formula, refOp, { sheet, r: info.ref.r0, c: info.ref.c0 });
    if (isShiftBlock(res)) throw shiftError(res, `${where} (column formula)`);
    return res.text;
  });
}

/** The <definedName> elements of workbook.xml: offsets of the element, its text, name and localSheetId. */
function definedNamesOf(wbXml: string, where: string): { start: number; end: number; textStart: number; textEnd: number; name: string; local?: number; tag: string }[] {
  const masked = maskXmlMarkup(wbXml, true, where);
  const out: { start: number; end: number; textStart: number; textEnd: number; name: string; local?: number; tag: string }[] = [];
  for (const m of masked.matchAll(/<((?:[\w.-]+:)?)definedName\b[^>]*?(?:\/>|>([\s\S]*?)<\/\1definedName>)/g)) {
    const start = m.index ?? 0;
    const tagEnd = start + startTagEnd(m[0]) + 1;
    const tag = wbXml.slice(start, tagEnd);
    const attrs = parseXmlAttrs(tag);
    const localText = xmlAttrText(attrs, 'localSheetId');
    const textEnd = m[2] === undefined ? tagEnd : tagEnd + m[2].length;
    out.push({ start, end: start + m[0].length, textStart: tagEnd, textEnd, name: xmlAttrText(attrs, 'name') ?? '', local: localText === undefined ? undefined : Number(localText), tag });
  }
  return out;
}

/** Defined names after an op (shiftName: `$` parts only on axis ops). `drop(local)`: names of a deleted sheet go; `remap` renumbers localSheetId. */
function rewriteDefinedNames(st: StructureStage, refOp: RefOp, o: { drop?: (local: number | undefined) => boolean; remap?: (local: number) => number } = {}): void {
  const where = st.pkg.wbPath;
  const names = definedNamesOf(st.wbXml, where);
  const order = st.pkg.sheets.map((s) => s.name);
  let out = st.wbXml;
  for (const n of names.reverse()) {
    if (o.drop?.(n.local)) {
      out = out.slice(0, n.start) + out.slice(n.end);
      continue;
    }
    const text = xmlUnescape(st.wbXml.slice(n.textStart, n.textEnd));
    const local = n.local === undefined ? null : order[n.local] ?? null;
    const res = shiftName(text, refOp, local);
    if (isShiftBlock(res)) {
      st.blocks.push(shiftError(res, `the defined name "${n.name}"`).message);
      continue;
    }
    let tag = n.tag;
    if (o.remap && n.local !== undefined) {
      const next = o.remap(n.local);
      if (next !== n.local) tag = withStartTag(tag, (a) => setXmlAttr(a, 'localSheetId', String(next)));
    }
    if (!res.changed && tag === n.tag) continue;
    const selfClosing = n.tag.endsWith('/>');
    const qname = /^<([^\s/>]+)/.exec(n.tag)?.[1] ?? 'definedName';
    const body = res.changed ? xmlEscapeText(res.text) : st.wbXml.slice(n.textStart, n.textEnd);
    const element = selfClosing && !res.changed ? tag : `${selfClosing ? tag.replace(/\s*\/>$/, '>') : tag}${body}</${qname}>`;
    out = out.slice(0, n.start) + element + out.slice(n.end);
  }
  st.wbXml = out;
}

/** The table, comment, VML and drawing parts of a sheet, edited for an axis op on it (moves) or only for its formulas. */
async function rewriteSheetParts(st: StructureStage, sheet: StageSheet, refOp: RefOp, moves: AxisOp | null): Promise<void> {
  for (const t of await sheetRelPart(st, sheet, /\/table$/)) {
    const next = collectBlock(st, () => shiftTableXml(t.text, refOp, moves, sheet.name, `the table ${t.path}`)) ?? t.text;
    if (next !== t.text) st.changes.set(t.path, [Buffer.from(next, 'utf8')]);
  }
  if (!moves) return;
  const map = (r: number, c: number): { r: number; c: number } | null | ShiftBlock => shiftPos(r, c, moves);
  for (const c of await sheetRelPart(st, sheet, /\/comments$/)) {
    const next = collectBlock(st, () => moveCommentRefs(c.text, `${sheet.where} (notes)`, map)) ?? c.text;
    if (next !== c.text) st.changes.set(c.path, [Buffer.from(next, 'utf8')]);
  }
  for (const v of await sheetRelPart(st, sheet, /\/vmlDrawing$/)) {
    // Header / footer pictures use legacyDrawingHF (its own VML without notes); a note VML is the legacyDrawing one.
    if (!/ClientData/.test(v.text)) continue;
    const next = collectBlock(st, () => moveNoteShapes(v.text, `${sheet.where} (notes)`, map)) ?? v.text;
    if (next !== v.text) st.changes.set(v.path, [Buffer.from(next, 'utf8')]);
  }
  for (const d of await sheetRelPart(st, sheet, /\/drawing$/)) {
    const next = collectBlock(st, () => shiftDrawingXml(d.text, moves, `${sheet.where} (drawing)`)) ?? d.text;
    if (next !== d.text) st.changes.set(d.path, [Buffer.from(next, 'utf8')]);
  }
}

/** insertRows / deleteRows / insertCols / deleteCols: the op sheet moves; formulas, names, CF / DV and tables of every sheet follow. */
async function stageAxisOp(st: StructureStage, op: AxisPackageOp): Promise<void> {
  const target = st.sheets.find((s) => s.sheetId === op.sheet);
  if (!target) {
    worksheetOf(st.pkg, op.sheet); // the right error (no such sheet / not a worksheet)
    throw new PatchError(`the sheet with id ${op.sheet} cannot be changed`);
  }
  const axis = axisOpOf(op, target.name);
  const refOp: RefOp = { kind: 'axis', ...axis };
  for (const sheet of st.sheets) {
    const moves = sheet === target ? axis : null;
    await rewriteStageSheet(st, sheet, refOp, moves);
    await rewriteSheetParts(st, sheet, refOp, moves);
    await saveYield(st.onYield);
  }
  rewriteDefinedNames(st, refOp);
}

// ----- sort -----

/** Checks a sort op: range inside the sheet, byRow a permutation of its rows. Returns the inverse (old row -> new row, relative). */
function checkSortOp(op: SortPackageOp, where: string): Int32Array {
  const g = checkOpRange(op.range, where);
  const n = g.r1 - g.r0 + 1;
  const by = op.byRow as ArrayLike<number> | undefined;
  const inverse = new Int32Array(n).fill(-1);
  if (!by || by.length !== n) throw new PatchError(`${where}: the sort order is not valid`);
  for (let i = 0; i < n; i++) {
    const s = by[i];
    if (!Number.isInteger(s) || s < 0 || s >= n || inverse[s] >= 0) throw new PatchError(`${where}: the sort order is not valid`);
    inverse[s] = i;
  }
  return inverse;
}

/**
 * sort: the cells of the range move by row with their styles; formulas translate by the row distance (references with a
 * sheet prefix stay, SPEC-0.2.2 §3.3); hyperlinks and notes of the range follow. Shared groups that touch the range are
 * written out. Refused: a merge, an array formula or a table in the range, a data table, a protected sheet.
 */
async function stageSort(st: StructureStage, op: SortPackageOp): Promise<void> {
  const sheet = st.sheets.find((s) => s.sheetId === op.sheet);
  if (!sheet) {
    worksheetOf(st.pkg, op.sheet);
    throw new PatchError(`the sheet with id ${op.sheet} cannot be sorted`);
  }
  const g = op.range;
  const inverse = checkSortOp(op, sheet.where);
  const P = sheet.L.P;
  const { buf, L } = sheet;
  const tail = partSliceText(buf, sheetTailStart(L), buf.length, sheet.where);
  if (/<(?:[\w.-]+:)?sheetProtection[\s>/]/.test(maskXmlMarkup(tail, true, sheet.where))) throw new PatchError(`${sheet.where} is protected`);
  // Rows without their own height are hidden on a zeroHeight sheet: refuse rather than work out which ones.
  if (/<(?:[\w.-]+:)?sheetFormatPr\b[^>]*\szeroHeight\s*=\s*["'](?:1|true)["']/.test(partSliceText(buf, 0, L.sdOpen, sheet.where))) {
    throw new PatchError(`${sheet.where} has rows that are hidden by default; FileStudio cannot sort it yet`);
  }
  for (const m of readMergeCells(tail, P, sheet.where).list) {
    if (rangesOverlap(m.range, g)) throw new PatchError(`${sheet.where}: the sort range ${a1Range(g)} has merged cells (${a1Range(m.range)})`);
  }
  for (const box of await tableHeaderBoxes(st.pkg, sheet.part, st.onYield, true)) {
    if (rangesOverlap(box, g)) throw new PatchError(`${sheet.where}: the sort range ${a1Range(g)} crosses the table at ${a1Range(box)}`);
  }
  const index = await indexSheetFormulas(buf, L, sheet.name, st.onYield);
  if (index.dataTable) throw new PatchError(`${index.dataTable} is a what-if data table; FileStudio cannot sort it`);
  for (const a of index.arrays) {
    if (rangesOverlap(a.ref, g)) throw new PatchError(`${sheet.where}: the sort range ${a1Range(g)} has an array formula (${a1Range(a.ref)})`);
  }
  // Shared groups with a cell in the range: every cell of the group gets its own formula.
  const written = new Map<number, string>();
  const inRange = (r: number, c: number): boolean => r >= g.r0 && r <= g.r1 && c >= g.c0 && c <= g.c1;
  for (const group of index.shared.values()) {
    const master = group.master as NonNullable<typeof group.master>;
    const cells = [{ r: master.r, c: master.c }, ...group.clones];
    if (!cells.some((p) => inRange(p.r, p.c))) continue;
    const attrs = new Map([...master.attrs].filter(([k]) => k !== 't' && k !== 'ref' && k !== 'si'));
    for (const p of cells) {
      const own = fxTranslate(master.text, p.r - master.r, p.c - master.c);
      if (isShiftBlock(own)) throw shiftError(own, cellWhere(sheet.name, p.r, p.c));
      written.set(p.r * MAX_COLS + p.c, formulaXml(P, attrs, own.text));
    }
  }
  const fTag = `<${P}f`;
  // The cells of the range by old row (relative), with their XML after de-sharing.
  const moved = new Map<number, { c: number; xml: string }[]>();
  const rowTexts = new Map<number, { span: RowSpan; text: string }>();
  /** A cell's XML at a new position: r attribute and formula (translated by dr). */
  const place = (xml: string, oldR: number, newR: number, c: number): string => {
    const where = cellWhere(sheet.name, oldR, c);
    let cur = xml;
    const shared = written.get(oldR * MAX_COLS + c);
    let f = cur.includes(fTag) ? cellFormulaOf(cur, P, where) : undefined;
    if (shared !== undefined && f) {
      cur = cur.slice(0, f.start) + shared + cur.slice(f.end);
      f = cellFormulaOf(cur, P, where);
    }
    let fXml: string | undefined;
    if (f && newR !== oldR && f.text) {
      const t = xmlAttrText(f.attrs, 't') ?? 'normal';
      if (t !== 'normal') throw new PatchError(`${where} has a formula FileStudio cannot sort`);
      const res = fxTranslate(f.text, newR - oldR, 0, { onlyUnprefixed: true });
      if (isShiftBlock(res)) throw shiftError(res, where);
      if (res.changed) fXml = formulaXml(P, f.attrs, res.text);
    }
    return rewriteCellXml(cur, P, newR !== oldR ? `${indexToCol(c)}${newR + 1}` : undefined, fXml, f);
  };
  const outside = (span: RowSpan, text: string): { c: number; xml: string }[] =>
    rowCells(text, span, P, sheet.where).filter((cell) => cell.c < g.c0 || cell.c > g.c1).map((cell) => {
      const shared = written.get(span.r * MAX_COLS + cell.c);
      const f = shared !== undefined ? cellFormulaOf(cell.xml, P, sheet.where) : undefined;
      return { c: cell.c, xml: shared !== undefined && f ? cell.xml.slice(0, f.start) + shared + cell.xml.slice(f.end) : cell.xml };
    });
  /** The sorted rows of the range, emitted once: before the first row after the range, or at the end of <sheetData>. */
  let emitted = false;
  const before = (r: number): string => {
    if (emitted || r <= g.r1) return '';
    emitted = true;
    let out = '';
    for (let i = 0; i <= g.r1 - g.r0; i++) {
      const R = g.r0 + i;
      const src = g.r0 + (op.byRow as ArrayLike<number>)[i];
      const own = rowTexts.get(R);
      const cells = [
        ...(own ? outside(own.span, own.text) : []),
        ...(moved.get(src) ?? []).map((cell) => ({ c: cell.c, xml: place(cell.xml, src, R, cell.c) })),
      ].sort((a, b) => a.c - b.c);
      const body = cells.map((cell) => cell.xml).join('');
      if (!own) {
        if (body) out += `<${P}row r="${R + 1}">${body}</${P}row>`;
        continue;
      }
      const oldBody = own.span.selfClosing ? '' : own.text.slice(own.span.tag.length, own.text.lastIndexOf(`</${P}row>`));
      if (body === oldBody) {
        out += own.text;
        continue;
      }
      const attrs = parseXmlAttrs(own.span.tag);
      attrs.delete('spans'); // optional; the cells of the row changed
      if (!body && [...attrs.keys()].every((k) => k === 'r')) continue;
      out += body ? `<${P}row${emitXmlAttrs(attrs)}>${body}</${P}row>` : `<${P}row${emitXmlAttrs(attrs)}/>`;
    }
    return out;
  };
  const row = (span: RowSpan, text: string): string | undefined => {
    if (span.r >= g.r0 && span.r <= g.r1 && inverse[span.r - g.r0] !== span.r - g.r0) {
      const hidden = xmlAttrText(parseXmlAttrs(span.tag), 'hidden');
      if (hidden === '1' || hidden === 'true') throw new PatchError(`${sheet.where}: the sort would move row ${span.r + 1}, which is hidden; hidden rows stay where they are`);
    }
    if (span.r < g.r0 || span.r > g.r1) {
      if (!written.size || !text.includes(fTag)) return undefined;
      const next = mapRowCells(text, span, P, sheet.where, undefined, (c, xml) => {
        const shared = written.get(span.r * MAX_COLS + c);
        if (shared === undefined) return undefined;
        const f = cellFormulaOf(xml, P, sheet.where);
        return f ? xml.slice(0, f.start) + shared + xml.slice(f.end) : undefined;
      });
      return next === text ? undefined : next;
    }
    rowTexts.set(span.r, { span, text });
    const list = rowCells(text, span, P, sheet.where).filter((cell) => cell.c >= g.c0 && cell.c <= g.c1).map((cell) => ({ c: cell.c, xml: cell.xml }));
    if (list.length) moved.set(span.r, list);
    return '';
  };
  const newRowOf = (r: number): number => (r >= g.r0 && r <= g.r1 ? g.r0 + inverse[r - g.r0] : r);
  const map = (r: number, c: number): { r: number; c: number } => (c >= g.c0 && c <= g.c1 ? { r: newRowOf(r), c } : { r, c });
  const newTail = editTopElements(tail, P, false, sheet.where, (local, xml) => {
    if (local !== 'hyperlinks') return undefined;
    return mapChildren(xml, sheet.where, (child) => {
      if (child.local !== 'hyperlink') return undefined;
      const ref = xmlAttrText(parseXmlAttrs(child.open), 'ref') ?? '';
      const h = decodeRange(ref);
      if (!h) throw new PatchError(`${sheet.where} has a hyperlink with a range that is not valid (${ref})`);
      if (!rangesOverlap(h, g)) return undefined;
      if (h.r0 !== h.r1 || h.c0 < g.c0 || h.c1 > g.c1) throw new PatchError(`${sheet.where}: the hyperlink ${ref} crosses the edge of the sort range`);
      const R = newRowOf(h.r0);
      return R === h.r0 ? undefined : withStartTag(child.xml, (a) => setXmlAttr(a, 'ref', a1Range({ ...h, r0: R, r1: R })));
    });
  });
  const parts = await rewriteSheetRows(buf, L, { row, before, tail: newTail === tail ? undefined : newTail }, st.onYield);
  if (parts) st.changes.set(sheet.part, parts);
  for (const c of await sheetRelPart(st, sheet, /\/comments$/)) {
    const next = moveCommentRefs(c.text, `${sheet.where} (notes)`, map);
    if (next !== c.text) st.changes.set(c.path, [Buffer.from(next, 'utf8')]);
  }
  for (const v of await sheetRelPart(st, sheet, /\/vmlDrawing$/)) {
    if (!/ClientData/.test(v.text)) continue;
    const next = moveNoteShapes(v.text, `${sheet.where} (notes)`, map);
    if (next !== v.text) st.changes.set(v.path, [Buffer.from(next, 'utf8')]);
  }
}

// ----- sheet ops (structure) -----

function workbookLocked(wbXml: string): boolean {
  const tag = /<(?:[\w.-]+:)?workbookProtection\b[^>]*>/.exec(wbXml)?.[0];
  if (!tag) return false;
  const v = xmlAttrText(parseXmlAttrs(tag), 'lockStructure');
  return v === '1' || v === 'true';
}

/** sheetRename: the <sheet name>, every formula / name / CF / DV / table formula that names the sheet, app.xml titles. */
async function stageRename(st: StructureStage, op: Extract<PackageOp, { kind: 'sheetRename' }>): Promise<void> {
  if (workbookLocked(st.wbXml)) throw new PatchError('the workbook structure is protected');
  const ref = st.pkg.sheets.find((s) => s.sheetId === op.sheet);
  if (!ref) throw new PatchError(`the workbook has no sheet with id ${op.sheet}`);
  const problem = sheetNameProblem(op.name, st.pkg.sheets.filter((s) => s !== ref).map((s) => s.name));
  if (problem) throw new PatchError(`Excel does not allow the sheet name "${String(op.name)}": ${problem}`);
  if (op.name === ref.name) return;
  const refOp: RefOp = { kind: 'rename', from: ref.name, to: op.name };
  for (const sheet of st.sheets) {
    await rewriteStageSheet(st, sheet, refOp, null);
    await rewriteSheetParts(st, sheet, refOp, null);
  }
  rewriteDefinedNames(st, refOp);
  const masked = maskXmlMarkup(st.wbXml, true, st.pkg.wbPath);
  for (const m of masked.matchAll(/<(?:[\w.-]+:)?sheet(?=[\s/>])[^>]*>/g)) {
    const tag = st.wbXml.slice(m.index ?? 0, (m.index ?? 0) + m[0].length);
    if (Number(xmlAttrText(parseXmlAttrs(tag), 'sheetId')) !== op.sheet) continue;
    st.wbXml = st.wbXml.slice(0, m.index) + withStartTag(tag, (a) => setXmlAttr(a, 'name', xmlEscapeAttr(op.name))) + st.wbXml.slice((m.index ?? 0) + m[0].length);
    break;
  }
  st.titlesAfter = st.titlesBefore.map((name) => (name === ref.name ? op.name : name));
}

/** A sheet's own parts: its rels part and every internal target (recursively through their rels) no other part still uses. */
async function sheetOwnedParts(zip: ZipPackage, sheetPart: string, onYield?: SaveYieldHook): Promise<string[]> {
  const owned = new Set<string>([sheetPart]);
  const relsOf = new Map<string, string>();
  const queue = [sheetPart];
  while (queue.length) {
    const p = queue.shift() as string;
    const rels = entryNameOf(zip, relsPartOf(p));
    if (!rels) continue;
    relsOf.set(p, rels);
    owned.add(rels);
    for (const rel of parseRels((await readPartText(zip, rels, onYield)) ?? '')) {
      if (rel.external) continue;
      const target = entryNameOf(zip, resolvePartTarget(p, rel.target));
      if (target && !owned.has(target)) {
        owned.add(target);
        queue.push(target);
      }
    }
  }
  // Targets of the relationships of every other part: those stay (with what they use).
  const used = new Set<string>();
  for (const e of zip.entries) {
    if (owned.has(e.name) || !/(^|\/)_rels\/[^/]*\.rels$/i.test(e.name)) continue;
    const source = e.name.replace(/(^|\/)_rels\/([^/]*)\.rels$/i, '$1$2');
    for (const rel of parseRels((await readPartText(zip, e.name, onYield)) ?? '')) {
      if (rel.external) continue;
      const target = entryNameOf(zip, resolvePartTarget(source, rel.target));
      if (target) used.add(target);
    }
  }
  const keep = [...used].filter((p) => owned.has(p) && p !== sheetPart);
  while (keep.length) {
    const p = keep.pop() as string;
    if (!owned.delete(p)) continue;
    const rels = relsOf.get(p);
    if (rels && owned.delete(rels)) {
      for (const rel of parseRels((await readPartText(zip, rels, onYield)) ?? '')) {
        const target = rel.external ? undefined : entryNameOf(zip, resolvePartTarget(p, rel.target));
        if (target && owned.has(target)) keep.push(target);
      }
    }
  }
  return [...owned];
}

/** Every formula-like text of a sheet (cells, CF, DV), for in-use checks. */
function sheetRuleFormulas(tail: string, P: string): string[] {
  const out: string[] = [];
  const re = new RegExp(`<${regexEscape(P)}(formula|formula1|formula2)(?:\\s[^>]*)?>([\\s\\S]*?)</${regexEscape(P)}\\1>`, 'g');
  for (const m of tail.matchAll(re)) out.push(xmlUnescape(m[2]));
  return out;
}

/** sheetDelete: refused when anything uses the sheet; else its parts go and workbook.xml, rels, content types, app.xml follow. */
async function stageDelete(st: StructureStage, op: Extract<PackageOp, { kind: 'sheetDelete' }>): Promise<void> {
  if (workbookLocked(st.wbXml)) throw new PatchError('the workbook structure is protected');
  const idx = st.pkg.sheets.findIndex((s) => s.sheetId === op.sheet);
  if (idx < 0) throw new PatchError(`the workbook has no sheet with id ${op.sheet}`);
  const ref = worksheetOf(st.pkg, op.sheet);
  const states = workbookSheetList(st.wbXml, st.pkg.wbPath);
  if (states[idx]?.state === 'veryHidden') throw new PatchError(`the sheet "${ref.name}" is very hidden; FileStudio does not change it`);
  if (states[idx]?.state === 'visible' && states.filter((s) => s.state === 'visible').length <= 1) throw new PatchError('A workbook needs at least one visible sheet.');
  const target = st.sheets.find((s) => s.sheetId === op.sheet) as StageSheet;
  const order = st.pkg.sheets.map((s) => s.name);
  const refOp: RefOp = { kind: 'sheetDelete', sheet: ref.name, order };
  // Tables of the deleted sheet must not be used anywhere else.
  const tables = (await sheetRelPart(st, target, /\/table$/)).map((t) => tableNameOf(t.text)).filter((n): n is string => !!n);
  const tableUse = (text: string, where: string): void => {
    for (const name of tables) {
      if (new RegExp(`(^|[^\\w.])${regexEscape(name)}\\[`, 'i').test(text)) throw new PatchError(`${where}: it uses the table ${name} of the sheet "${ref.name}"`);
    }
  };
  for (const sheet of st.sheets) {
    if (sheet === target) continue;
    const index = await rewriteStageSheet(st, sheet, refOp, null);
    await rewriteSheetParts(st, sheet, refOp, null);
    if (tables.length) {
      const all = index ?? (await indexSheetFormulas(sheet.buf, sheet.L, sheet.name, st.onYield));
      for (const f of all.formulas) tableUse(f.text, cellWhere(sheet.name, f.r, f.c));
      for (const text of sheetRuleFormulas(partSliceText(sheet.buf, sheetTailStart(sheet.L), sheet.buf.length, sheet.where), sheet.L.P)) tableUse(text, sheet.where);
      for (const t of await sheetRelPart(st, sheet, /\/table$/)) tableUse(xmlUnescape(t.text), `the table ${t.path}`);
    }
    // The pass above must not have changed anything: a reference to the deleted sheet blocks, nothing else moves.
    if (st.changes.size && !st.blocks.length) throw new PatchError(`${sheet.where}: deleting the sheet would change it`);
  }
  for (const n of definedNamesOf(st.wbXml, st.pkg.wbPath)) {
    if (n.local === idx) continue;
    const text = xmlUnescape(st.wbXml.slice(n.textStart, n.textEnd));
    tableUse(text, `the defined name "${n.name}"`);
  }
  // localSheetId anywhere else (an extension) would point at the wrong sheet after the delete.
  const masked = maskXmlMarkup(st.wbXml, true, st.pkg.wbPath);
  const withLocal = definedNamesOf(st.wbXml, st.pkg.wbPath).filter((n) => n.local !== undefined).length;
  if ((masked.match(/localSheetId/g) ?? []).length !== withLocal) throw new PatchError(`${st.pkg.wbPath} uses sheet positions (localSheetId) where FileStudio does not expect them`);
  rewriteDefinedNames(st, refOp, { drop: (local) => local === idx, remap: (local) => (local > idx ? local - 1 : local) });
  // workbook.xml: <sheet>, bookViews; rels; content types; the parts.
  const P = xmlRootPrefix(masked, 'workbook', st.pkg.wbPath);
  const wbMasked = maskXmlMarkup(st.wbXml, true, st.pkg.wbPath);
  let sheetEl: { start: number; end: number; rid?: string } | undefined;
  for (const m of wbMasked.matchAll(new RegExp(`<${regexEscape(P)}sheet(?=[\\s/>])[^>]*?(?:/>|>[\\s\\S]*?</${regexEscape(P)}sheet>)`, 'g'))) {
    const tag = st.wbXml.slice(m.index ?? 0, (m.index ?? 0) + startTagEnd(m[0]) + 1);
    const attrs = parseXmlAttrs(tag);
    if (Number(xmlAttrText(attrs, 'sheetId')) !== op.sheet) continue;
    const ridName = [...attrs.keys()].find((key) => /(^|:)id$/.test(key));
    sheetEl = { start: m.index ?? 0, end: (m.index ?? 0) + m[0].length, rid: ridName ? xmlAttrText(attrs, ridName) : undefined };
  }
  if (!sheetEl) throw new PatchError(`${st.pkg.wbPath} has no <sheet> for the sheet "${ref.name}"`);
  st.wbXml = st.wbXml.slice(0, sheetEl.start) + st.wbXml.slice(sheetEl.end);
  const remaining = states.filter((_, i) => i !== idx);
  const ids = st.pkg.sheets.map((s) => s.sheetId).filter((id) => id !== op.sheet);
  let select: number | undefined;
  let viewNo = 0;
  st.wbXml = st.wbXml.replace(new RegExp(`<${regexEscape(P)}workbookView(?=[\\s/>])[^>]*>`, 'g'), (tag: string) => withStartTag(tag, (a) => {
    const firstView = viewNo++ === 0;
    for (const name of ['activeTab', 'firstSheet']) {
      const v = Number(xmlAttrText(a, name) ?? 0);
      if (!Number.isInteger(v)) continue;
      let next = v > idx ? v - 1 : v;
      if (v === idx) {
        // Excel activates the next visible sheet (or the last visible one before it).
        let k = remaining.findIndex((s, i) => i >= idx && s.state === 'visible');
        if (k < 0) k = remaining.map((s) => s.state).lastIndexOf('visible');
        next = Math.max(0, k);
        if (name === 'activeTab' && firstView) select = ids[next];
      }
      if (next !== v) setXmlAttr(a, name, String(next));
    }
  }));
  if (select !== undefined) {
    const s = st.sheets.find((x) => x.sheetId === select);
    if (s) {
      const head = partSliceText(s.buf, 0, s.L.sdOpen, s.where);
      const next = setTabSelectedXml(head, s.L.P, true, s.where);
      if (next !== head) st.changes.set(s.part, await rewriteSheetRows(s.buf, s.L, { head: next }, st.onYield) ?? [s.buf]);
    }
  }
  if (sheetEl.rid !== undefined) {
    const rid = sheetEl.rid;
    st.wbRelsXml = removeXmlElements(st.wbRelsXml, 'Relationship', (a) => xmlAttrText(a, 'Id') === rid);
  }
  const owned = await sheetOwnedParts(st.zip, ref.part, st.onYield);
  const gone = new Set(owned.map((p) => p.toLowerCase()));
  st.ctXml = removeXmlElements(st.ctXml, 'Override', (a) => gone.has(resolvePartTarget('', xmlAttrText(a, 'PartName') ?? '').toLowerCase()));
  for (const p of owned) st.changes.set(p, null);
  st.titlesAfter = st.titlesBefore.filter((name) => name !== ref.name);
}

/** Does a .rels part have any relationship (a sheet with one is not duplicated)? */
const hasRelationships = (rels: string | undefined): boolean => /<(?:[\w.-]+:)?Relationship\b/.test(rels ?? '');

/**
 * sheetDuplicate: a copy of the sheet part (without tab selection) as a new sheet at `index` (sheetAdd rules for the
 * id, name, position). Refused while the copy would need more than its part: notes, drawings, tables, links (any
 * relationship), local defined names, or a reference to the source sheet by name (Excel's rule not proven yet, D-new-4).
 */
async function stageDuplicate(st: StructureStage, op: Extract<PackageOp, { kind: 'sheetDuplicate' }>): Promise<void> {
  if (workbookLocked(st.wbXml)) throw new PatchError('the workbook structure is protected');
  const idx = st.pkg.sheets.findIndex((s) => s.sheetId === op.sheet);
  const source = st.sheets.find((s) => s.sheetId === op.sheet);
  if (idx < 0 || !source) {
    worksheetOf(st.pkg, op.sheet);
    throw new PatchError(`the sheet with id ${op.sheet} cannot be duplicated`);
  }
  if (source.relsPath && hasRelationships(await readPartText(st.zip, source.relsPath, st.onYield))) {
    throw new PatchError(`${source.where} has notes, drawings, tables or links; it cannot be duplicated yet`);
  }
  if (workbookSheetList(st.wbXml, st.pkg.wbPath)[idx]?.state === 'veryHidden') throw new PatchError(`${source.where} is very hidden; FileStudio does not change it`);
  const local = definedNamesOf(st.wbXml, st.pkg.wbPath).filter((n) => n.local === idx);
  if (local.length) throw new PatchError(`${source.where} has local defined names (${local.map((n) => n.name).join(', ')}); it cannot be duplicated yet`);
  // Excel copies such a name as a local name of the copy (3D spans can become #REF!): not done yet, so refuse.
  const order = st.pkg.sheets.map((s) => s.name);
  const global = definedNamesOf(st.wbXml, st.pkg.wbPath).find((n) => n.local === undefined && nameRefersToSheet(xmlUnescape(st.wbXml.slice(n.textStart, n.textEnd)), source.name, order));
  if (global) throw new PatchError(`${source.where} is used by the defined name "${global.name}"; Excel would copy that name to the new sheet, which FileStudio cannot do yet`);
  const index = await indexSheetFormulas(source.buf, source.L, source.name, st.onYield);
  if (index.dataTable) throw new PatchError(`${index.dataTable} is a what-if data table; FileStudio cannot duplicate it`);
  const names = (text: string): boolean => {
    if (!text.includes('!')) return false;
    for (const t of fxTokenize(text)) {
      const prefix = t.ref ? t.ref.prefix : t.prefix ?? null;
      if (t.type === 'UNKNOWN' || (prefix && prefix.book === null && (sameSheetName(prefix.sheet1, source.name) || sameSheetName(prefix.sheet2, source.name)))) return true;
    }
    return false;
  };
  for (const f of index.formulas) {
    if (names(f.text)) throw new PatchError(`${cellWhere(source.name, f.r, f.c)} refers to its own sheet by name; it cannot be duplicated yet`);
  }
  const tail = partSliceText(source.buf, sheetTailStart(source.L), source.buf.length, source.where);
  for (const text of sheetRuleFormulas(tail, source.L.P)) {
    if (names(text)) throw new PatchError(`${quoteSheetForRef(source.name)}!: a rule refers to its own sheet by name; it cannot be duplicated yet`);
  }
  const plan = planWorkbookSheets({ ...st.pkg, wbXml: st.wbXml, wbRelsXml: st.wbRelsXml, ctXml: st.ctXml }, [{ kind: 'sheetAdd', sheet: op.newSheet, name: op.name, index: op.index }], st.reserved);
  st.wbXml = plan.wbXml;
  st.wbRelsXml = plan.wbRelsXml;
  st.ctXml = plan.ctXml;
  const head = partSliceText(source.buf, 0, source.L.sdOpen, source.where);
  const copyHead = setTabSelectedXml(head, source.L.P, false, source.where);
  const parts = copyHead === head ? [source.buf] : [Buffer.from(copyHead, 'utf8'), source.buf.subarray(source.L.sdOpen)];
  st.added.push({ name: plan.added[0].part, parts });
  st.titlesAfter = plan.sheets.filter((s) => s.worksheet).map((s) => s.name);
}

/** Does a defined name's text refer to `sheet` (its own prefix, or a 3D span over it in tab `order`)? Unreadable text: yes. */
function nameRefersToSheet(text: string, sheet: string, order: readonly string[]): boolean {
  if (!text.includes('!')) return false;
  const at = order.findIndex((n) => sameSheetName(sheet, n));
  for (const t of fxTokenize(text)) {
    if (t.type === 'UNKNOWN') return true;
    const prefix = t.ref ? t.ref.prefix : t.prefix ?? null;
    if (!prefix || prefix.book !== null) continue;
    if (sameSheetName(prefix.sheet1, sheet) || sameSheetName(prefix.sheet2, sheet)) return true;
    if (prefix.sheet2 === null) continue;
    const s = span3d(prefix, order);
    if (!s || (at >= s.lo && at <= s.hi)) return true;
  }
  return false;
}

/** One structural op on `base`: a new package (PatchError when anything cannot be done exactly like Excel). */
async function buildStructureStage(base: Uint8Array, op: PackageOp, onYield?: SaveYieldHook, reserved?: ReadonlySet<string>): Promise<Uint8Array> {
  const zip = parseZip(base);
  const pkg = await openXlsxPackage(zip, onYield);
  if (pkg.strict) throw new PatchError('it uses Strict Open XML');
  const lossy = structureLossyProblem(zip);
  if (lossy) throw new PatchError(`the workbook has ${lossy}; FileStudio cannot move their references yet`);
  const st: StructureStage = {
    zip, pkg, onYield, changes: new Map(), added: [], reserved, wbXml: pkg.wbXml, wbRelsXml: pkg.wbRelsXml, ctXml: pkg.ctXml, blocks: [],
    titlesBefore: pkg.sheets.filter((s) => WORKSHEET_REL_RE.test(s.type)).map((s) => s.name),
    sheets: await loadStageSheets(zip, pkg, onYield),
  };
  switch (op.kind) {
    case 'insertRows':
    case 'deleteRows':
    case 'insertCols':
    case 'deleteCols':
      await stageAxisOp(st, op);
      break;
    case 'sort':
      await stageSort(st, op);
      break;
    case 'sheetRename':
      await stageRename(st, op);
      break;
    case 'sheetDelete':
      await stageDelete(st, op);
      break;
    case 'sheetDuplicate':
      await stageDuplicate(st, op);
      break;
    default:
      throw new PatchError(`"${op.kind}" is not a structural change`);
  }
  if (st.blocks.length) throw new PatchError(blocksText(st.blocks));
  if (!st.changes.size && !st.added.length && st.wbXml === pkg.wbXml) return base;
  // workbook: full calculation on load, no calc chain (it lists cells by position); rels, content types, app.xml.
  const wbXml = setFullCalcOnLoad(st.wbXml, pkg.wbPath);
  if (wbXml !== pkg.wbXml) st.changes.set(pkg.wbPath, [Buffer.from(wbXml, 'utf8')]);
  let { ctXml, wbRelsXml } = st;
  if (pkg.calcChainPaths.length) {
    const dropped = dropCalcChainRefs(ctXml, wbRelsXml, pkg.wbPath, pkg.calcChainPaths);
    ctXml = dropped.ctXml;
    wbRelsXml = dropped.wbRelsXml;
    for (const path of pkg.calcChainPaths) st.changes.set(path, null);
  }
  if (ctXml !== pkg.ctXml) st.changes.set('[Content_Types].xml', [Buffer.from(ctXml, 'utf8')]);
  if (wbRelsXml !== pkg.wbRelsXml) st.changes.set(pkg.wbRelsPath, [Buffer.from(wbRelsXml, 'utf8')]);
  if (st.titlesAfter) {
    const appPath = await appPropsPath(zip, onYield);
    const app = appPath ? await readPartText(zip, appPath, onYield) : undefined;
    if (appPath && app !== undefined) {
      const next = patchAppTitles(app, st.titlesBefore, st.titlesAfter);
      if (next !== app) st.changes.set(appPath, [Buffer.from(next, 'utf8')]);
    }
  }
  return (await writeZip(zip, st.changes, { added: st.added, onYield })).bytes;
}

// ----- structure facts (v0.2.2 S4) -----

const EXT_ENTRY_RE = /<(?:[\w.-]+:)?ext[\s>/]/;
const SORT_STATE_RE = /<(?:[\w.-]+:)?sortState[\s>/]/;
const FILTER_COLUMN_RE = /<(?:[\w.-]+:)?filterColumn\b[^>]*?\bcolId\s*=\s*["'](\d+)["']/g;

/**
 * (v0.2.2 S4) The StructureFacts of a package, read from its own XML: per worksheet, the content the structure stage
 * refuses (the rules of checkSheetElements, so the block shows when the edit is planned, not only at save), and the
 * filtered columns of its autoFilter. `lossy` = the labels of detectLossyFeatures. Parts in `skipSheetParts` (big sheets
 * read row by row) are not read: they are not listed (filter unknown; structural edits of them are refused anyway).
 */
export async function scanStructureFacts(
  base: Uint8Array,
  lossy: readonly string[],
  o?: { skipSheetParts?: ReadonlySet<string>; onYield?: SaveYieldHook },
): Promise<StructureFacts> {
  const zip = parseZip(base);
  const pkg = await openXlsxPackage(zip, o?.onYield);
  const positionContent = new Map<SheetId, string[]>();
  const filterColumns = new Map<SheetId, number[]>();
  const largeSheets: SheetId[] = [];
  const sheetsWithRels = new Set<SheetId>();
  const foreignRefs = new Map<SheetId, { local: string; xml: string }[]>();
  const pivotRanges = new Map<SheetId, Range[]>();
  for (const ref of pkg.sheets) {
    if (!WORKSHEET_REL_RE.test(ref.type)) continue;
    const id: SheetId = `s${ref.sheetId}`;
    if (isLargeSheet(zip, ref)) largeSheets.push(id);
    const relsPath = ref.part ? entryNameOf(zip, relsPartOf(ref.part)) : undefined;
    const relsXml = relsPath ? await readPartText(zip, relsPath, o?.onYield) : undefined;
    if (hasRelationships(relsXml)) sheetsWithRels.add(id);
    for (const rel of relsXml && ref.part ? parseRels(relsXml) : []) {
      if (rel.external || !/\/pivotTable$/.test(rel.type)) continue;
      const pivotPath = entryNameOf(zip, resolvePartTarget(ref.part as string, rel.target));
      const xml = pivotPath ? await readPartText(zip, pivotPath, o?.onYield) : undefined;
      const location = /<(?:[\w.-]+:)?location\b[^>]*>/.exec(xml ?? '')?.[0];
      // A pivot table whose place cannot be read: the whole sheet counts (fail closed).
      const g = decodeRange((location && xmlAttrText(parseXmlAttrs(location), 'ref')) ?? '') ?? { r0: 0, c0: 0, r1: MAX_ROWS - 1, c1: MAX_COLS - 1 };
      pivotRanges.set(id, [...(pivotRanges.get(id) ?? []), g]);
    }
    const entry = ref.part ? zip.get(ref.part) : undefined;
    if (!entry) {
      positionContent.set(id, ['a missing part']);
      continue;
    }
    if (o?.skipSheetParts?.has(entry.name)) continue;
    const where = `the sheet "${sheetLabel(ref)}"`;
    const found = new Set<string>();
    let filters: number[] | undefined = [];
    try {
      const buf = await readEntry(zip, entry, o?.onYield);
      const L = await sheetLayout(buf, where, o?.onYield);
      const head = partSliceText(buf, 0, L.sdOpen, where);
      const tail = partSliceText(buf, sheetTailStart(L), buf.length, where);
      for (const [text, isHead] of [[head, true], [tail, false]] as const) {
        editTopElements(text, L.P, isHead, where, (local, xml) => {
          const refused = AXIS_REFUSED_ELEMENTS[local];
          if (local === 'extLst' || local === 'dataConsolidate') foreignRefs.set(id, [...(foreignRefs.get(id) ?? []), { local, xml }]);
          if (refused) found.add(refused);
          else if (!AXIS_SHEET_ELEMENTS.has(local)) found.add(`content FileStudio does not know (<${local}>)`);
          else if (local === 'extLst' && EXT_ENTRY_RE.test(xml)) found.add('an extension (extLst)');
          else if (local === 'autoFilter') {
            if (SORT_STATE_RE.test(xml)) found.add('a saved sort');
            for (const mt of xml.matchAll(FILTER_COLUMN_RE)) filters?.push(Number(mt[1]));
          }
          return undefined;
        });
      }
    } catch (err) {
      if (!(err instanceof PatchError)) throw err;
      found.add('content FileStudio cannot read');
      filters = undefined;
    }
    if (found.size) positionContent.set(id, [...found]);
    if (filters) filterColumns.set(id, [...new Set(filters)].sort((a, b) => a - b));
  }
  return { lossy: [...lossy], positionContent, filterColumns, largeSheets, workbookContent: structureLossyProblem(zip), sheetsWithRels, foreignRefs, pivotRanges };
}

// ===== XLSX SAVE =====
//
// Surgical xlsx save (P1, D-006; contract §2.3, §4.2). buildXlsx = the loaded bytes (`base`) + the PackageOps of the
// journal: only the touched parts are rewritten, every other zip entry is copied byte for byte. verifyXlsx checks the
// new bytes before anything is written (V1 zip, V2 XML, V3 read-back, V4 reload with the loader); checkPatchable tells
// at load whether a file can be saved this way at all (else it is hard read-only, §4.7). ExcelJS never writes a file.


export interface SaveReport {
  changedParts: string[];
  removedParts: string[];
  identicalParts: number;
  timings: Record<string, number>;
}

/**
 * What one saved cell must hold (V3/V4). The expected value and formula come from the display model (§4.2 step 4).
 * Content is checked when `value` or `formula` is given: `formula` absent = the cell has no formula; `value` with a
 * formula = its cached value (absent = not checked); `value: null` = no value. `styleIndex` = the xf index (s).
 */
export interface CellExpectation {
  sheet: number;
  r: number;
  c: number;
  value?: FileValue | null;
  formula?: string;
  styleIndex?: number;
  /** (v0.2.2) The format the grid shows for the cell (Clear Formats, merge); compared after the reload (V4). */
  look?: CellStyle;
}

/** One journal entry, for currentExpectations. */
export interface ExpectationStep {
  ops: readonly PackageOp[];
  /** The cells the entry wrote, at their positions after it. */
  expect: readonly CellExpectation[];
}

/**
 * What the file must hold after all `steps`: the last state of each edited cell, at the place where the later structural
 * ops moved it. A value is the one recorded at the edit. The text of a formula that a later op may have rewritten comes
 * from the display now (`formulaAt`). Cells and sheets that were deleted are dropped.
 */
export function currentExpectations(steps: readonly ExpectationStep[], formulaAt: (sheet: number, r: number, c: number) => string | undefined): CellExpectation[] {
  const keyOf = (e: { sheet: number; r: number; c: number }): string => `${e.sheet}:${e.r}:${e.c}`;
  let now = new Map<string, CellExpectation>();
  const rewritten = new Set<CellExpectation>();
  const remap = (move: (e: CellExpectation) => { r: number; c: number } | null): void => {
    const next = new Map<string, CellExpectation>();
    for (const e of now.values()) {
      const p = move(e);
      if (!p) continue;
      const to = p.r === e.r && p.c === e.c ? e : { ...e, r: p.r, c: p.c };
      if (to.formula !== undefined) rewritten.add(to);
      next.set(keyOf(to), to);
    }
    now = next;
  };
  for (const { ops, expect } of steps) {
    for (const op of ops) {
      if (op.kind === 'cells') {
        // Written without an expectation (the test API, a merge): what an earlier edit left there is not known any more.
        if (!expect.length) {
          for (const [r, c, p] of op.cells) {
            const key = keyOf({ sheet: op.sheet, r, c });
            const e = now.get(key);
            if (!e) continue;
            if (p.value !== undefined || p.formula !== undefined) now.delete(key);
            else if (e.look && (p.style?.length || copiesFormat(p))) {
              // A row / column format edit: the content is still the one expected, the format is not.
              const next = { ...e, look: undefined };
              if (rewritten.has(e)) rewritten.add(next);
              now.set(key, next);
            }
          }
        }
      } else if (op.kind === 'insertRows' || op.kind === 'deleteRows' || op.kind === 'insertCols' || op.kind === 'deleteCols') {
        const axis = axisOpOf(op, '');
        remap((e) => {
          if (e.sheet !== op.sheet) return e;
          const p = shiftPos(e.r, e.c, axis);
          return isShiftBlock(p) ? e : p;
        });
      } else if (op.kind === 'sort') {
        const g = op.range;
        const inverse = checkSortOp(op, 'the sorted sheet');
        remap((e) => (e.sheet === op.sheet && e.r >= g.r0 && e.r <= g.r1 && e.c >= g.c0 && e.c <= g.c1 ? { r: g.r0 + inverse[e.r - g.r0], c: e.c } : e));
      } else if (op.kind === 'sheetDelete') {
        remap((e) => (e.sheet === op.sheet ? null : e));
      } else if (op.kind === 'sheetRename') {
        remap((e) => e);
      }
    }
    for (const e of expect) {
      const prev = now.get(keyOf(e));
      // A format edit: the content is still the one an earlier edit wrote.
      const next = prev && e.value === undefined && e.formula === undefined ? { ...prev, look: e.look } : e;
      if (prev && next !== e && rewritten.has(prev)) rewritten.add(next);
      now.delete(keyOf(e));
      now.set(keyOf(e), next);
    }
  }
  return [...now.values()].map((e) => {
    const formula = rewritten.has(e) ? formulaAt(e.sheet, e.r, e.c) : undefined;
    return formula === undefined ? e : { ...e, formula };
  });
}

/** A check of the new bytes failed (§4.2 step 4): nothing is written, the edits are kept. */
export class SaveVerifyError extends Error {
  constructor(readonly step: 'V1' | 'V2' | 'V3' | 'V4', message: string) {
    super(`${step}: ${message}`);
    this.name = 'SaveVerifyError';
  }
}

/** Rewritten parts up to this size are parsed whole in V2; bigger cell-patched sheet parts are checked row by row. (An object so tests can lower it.) */
export const verifyTuning = { fullParseBytes: 32 << 20 };
/** V4 (reload with the loader) runs for files up to this size unless the caller says otherwise (D-008). */
export const VERIFY_DEEP_MAX_BYTES = 10 << 20;
/** V4 also needs a modest sharedStrings part: text-heavy workbooks compress 25:1, a 3.7 MB file can hold 95 MB of strings. */
export const VERIFY_DEEP_MAX_SST_BYTES = 32 << 20;

/**
 * Whether V4 (a synchronous ExcelJS reload) may run: the zip is small AND its parts are small once unpacked. A worksheet
 * part big enough to load row by row (lazyTuning.sheetBytes, 0.2.1) is not reloaded as a whole: that would block the host
 * for seconds (V1-V3 check it; its rows are checked cell by cell).
 */
export function deepVerifyAllowed(bytes: Uint8Array): boolean {
  if (bytes.length > VERIFY_DEEP_MAX_BYTES) return false;
  try {
    return !parseZip(bytes).entries.some(
      (e) => (/sharedStrings[^/]*$/i.test(e.name) && e.usize > VERIFY_DEEP_MAX_SST_BYTES) || (/^xl\/worksheets\/[^/]+\.xml$/i.test(e.name) && e.usize > lazyTuning.sheetBytes),
    );
  } catch {
    return false; // V1 reports a damaged zip
  }
}
/** Most rows walked between two yields to the event loop (a walk also yields after SAVE_SLICE_MS, see saveSlicer). */
const SAVE_YIELD_ROWS = 10_000;
/** Text decoded and parsed between two yields in V2. */
const VERIFY_PARSE_CHUNK = 256 << 10;

const WORKSHEET_REL_RE = /\/worksheet$/;

function saveNow(): number {
  return performance.now();
}

/** Cell content patch (value or formula), as opposed to style-only or cached-only patches. */
function isContentPatch(patch: CellPatch): boolean {
  return patch.value !== undefined || patch.formula !== undefined;
}

/**
 * Header cells of the tables of a sheet as {r0, r1, c0, c1} boxes (0-based, inclusive). Excel needs the header text to
 * equal the tableColumn name and repairs the file otherwise, so a content patch there is refused (defense in depth,
 * the edit layer blocks these cells too). `whole` (0.2.2 merge check): the whole table ranges instead.
 */
async function tableHeaderBoxes(pkg: XlsxPackage, sheetPart: string, onYield?: SaveYieldHook, whole = false): Promise<{ r0: number; r1: number; c0: number; c1: number }[]> {
  const out: { r0: number; r1: number; c0: number; c1: number }[] = [];
  const relsPath = entryNameOf(pkg.zip, relsPartOf(sheetPart));
  const relsXml = relsPath ? await readPartText(pkg.zip, relsPath, onYield) : undefined;
  if (!relsXml) return out;
  for (const rel of parseRels(relsXml)) {
    if (rel.external || !/\/table$/.test(rel.type)) continue;
    const tablePath = entryNameOf(pkg.zip, resolvePartTarget(sheetPart, rel.target));
    const xml = tablePath ? await readPartText(pkg.zip, tablePath, onYield) : undefined;
    const tag = xml ? /<(?:[\w.-]+:)?table\b[^>]*>/.exec(xml)?.[0] : undefined;
    if (!tag && !whole) continue;
    const attrs = parseXmlAttrs(tag ?? '');
    const m = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec((xmlAttrText(attrs, 'ref') ?? '').trim());
    if (!m) {
      if (whole) throw new PatchError(`the table part ${tablePath ?? rel.target} has no valid range`);
      continue;
    }
    const r0 = parseInt(m[2], 10) - 1;
    if (whole) {
      out.push({ r0, r1: parseInt(m[4] ?? m[2], 10) - 1, c0: colToIndex(m[1].toUpperCase()), c1: colToIndex((m[3] ?? m[1]).toUpperCase()) });
      continue;
    }
    const headerRows = xmlAttrText(attrs, 'headerRowCount') === undefined ? 1 : Number(xmlAttrText(attrs, 'headerRowCount'));
    if (!(headerRows > 0)) continue;
    out.push({ r0, r1: r0 + headerRows - 1, c0: colToIndex(m[1].toUpperCase()), c1: colToIndex((m[3] ?? m[1]).toUpperCase()) });
  }
  return out;
}

/**
 * Cells written outside the old <dimension ref>: widen it (Excel does not care, readers that trust the dimension do).
 * `head` = the text of the part before <sheetData>; returns it with the new ref (or unchanged).
 */
function widenDimension(head: string, P: string, rows: Map<number, Map<number, CellPatch[]>>): string {
  let r0 = Infinity;
  let r1 = -1;
  let c0 = Infinity;
  let c1 = -1;
  for (const [r, cols] of rows) {
    for (const [c, list] of cols) {
      if (!list.some((p) => isContentPatch(p) && p.value !== null)) continue;
      r0 = Math.min(r0, r);
      r1 = Math.max(r1, r);
      c0 = Math.min(c0, c);
      c1 = Math.max(c1, c);
    }
  }
  if (r1 < 0) return head;
  const re = new RegExp(`<${regexEscape(P)}dimension\\b[^>]*>`);
  const found = re.exec(maskXmlMarkup(head, false));
  if (!found) return head;
  const tag = head.slice(found.index, found.index + found[0].length);
  const attrs = parseXmlAttrs(tag);
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec((xmlAttrText(attrs, 'ref') ?? '').trim());
  if (!m) return head;
  const a0 = colToIndex(m[1].toUpperCase());
  const a1 = colToIndex((m[3] ?? m[1]).toUpperCase());
  const b0 = parseInt(m[2], 10) - 1;
  const b1 = parseInt(m[4] ?? m[2], 10) - 1;
  const n0 = Math.min(a0, c0);
  const n1 = Math.max(a1, c1);
  const q0 = Math.min(b0, r0);
  const q1 = Math.max(b1, r1);
  if (n0 === a0 && n1 === a1 && q0 === b0 && q1 === b1) return head;
  const ref = `${indexToCol(n0)}${q0 + 1}:${indexToCol(n1)}${q1 + 1}`;
  const newTag = tag.replace(/(\sref\s*=\s*)("[^"]*"|'[^']*')/, `$1"${ref}"`);
  return head.slice(0, found.index) + newTag + head.slice(found.index + tag.length);
}

function sheetLabel(sheet: XlsxSheetRef): string {
  return sheet.name || `sheet ${sheet.sheetId}`;
}

/** The worksheet with this sheetId (PatchError when there is none or it is not a worksheet, e.g. a chart sheet). */
function worksheetOf(pkg: XlsxPackage, sheetId: number): XlsxSheetRef & { part: string } {
  const sheet = pkg.sheets.find((s) => s.sheetId === sheetId);
  if (!sheet) throw new PatchError(`the workbook has no sheet with id ${sheetId}`);
  if (!WORKSHEET_REL_RE.test(sheet.type)) throw new PatchError(`the sheet "${sheetLabel(sheet)}" is not a worksheet`);
  if (!sheet.part || !pkg.zip.get(sheet.part)) throw new PatchError(`the part of the sheet "${sheetLabel(sheet)}" is missing`);
  return sheet as XlsxSheetRef & { part: string };
}

/**
 * The new package for `base` with `ops` applied (§4.2 step 3). Writes the kinds in PATCH_OP_KINDS (others throw
 * PatchError until 0.2.2 S3b). No ops, or ops that change nothing, return `base` itself: an unmodified workbook is never re-serialized.
 * Throws ZipError / PatchError when the package cannot be patched safely (nothing is written). Cooperative: yields
 * every `yieldEvery` rows, 8 MB of CRC and between parts; `onYield` runs at every yield and may throw to cancel.
 */
export async function buildXlsx(
  base: Uint8Array,
  ops: readonly PackageOp[],
  o?: { yieldEvery?: number; onYield?: SaveYieldHook },
): Promise<{ bytes: Uint8Array; report: SaveReport }> {
  if (!ops.length || !useSaveWorker(base)) return buildXlsxHere(base, ops, o);
  const reply = await runSaveWorker({ tag: SAVE_WORKER_TAG, kind: 'build', base, ops, yieldEvery: o?.yieldEvery }, o?.onYield, () => buildXlsxHere(base, ops, o));
  if (reply.here) return reply.here;
  if (!reply.report || (!reply.same && !reply.bytes)) throw new Error('the new file could not be built (no result)');
  return { bytes: reply.same ? base : (reply.bytes as Uint8Array), report: reply.report };
}

/** Op kinds buildXlsx writes (0.2.2 S3a: the sheet-level kinds; S3b: the structural kinds, STRUCTURE_OP_KINDS). */
const PATCH_OP_KINDS: ReadonlySet<string> = new Set(['cells', 'merge', 'unmerge', 'rowProps', 'colProps', 'tabColor', 'sheetState', 'sheetAdd', 'sheetMove', ...STRUCTURE_OP_KINDS]);
/** Op kinds that change workbook.xml (planWorkbookSheets). */
const WORKBOOK_OP_KINDS: ReadonlySet<string> = new Set(['sheetState', 'sheetAdd', 'sheetMove']);

/** The ops of one worksheet, grouped for one walk of its part. */
interface SheetOps {
  /** cells, merge and unmerge, in op order (a merge clears the cells written before it). */
  seq: Extract<PackageOp, { kind: 'cells' | 'merge' | 'unmerge' }>[];
  rowOps: RowPropsOp[];
  colOps: ColPropsOp[];
  /** cells, rowProps and colProps, in op order (resolveCellFormats). */
  formats: PackageOp[];
  tabColors: (string | null)[];
  /** tabSelected on (true) or off (false) after a sheet was hidden. */
  select?: boolean;
}

/**
 * buildXlsx on the calling thread. A journal with structural ops (STRUCTURE_OP_KINDS, 0.2.2 S3b) is built in stages:
 * each structural op on the bytes the ops before it made (their positions are those at edit time), each run of other
 * ops between them as one patch stage. Parts no stage touches are copied byte for byte by every stage.
 */
async function buildXlsxHere(
  base: Uint8Array,
  ops: readonly PackageOp[],
  o?: { yieldEvery?: number; onYield?: SaveYieldHook },
): Promise<{ bytes: Uint8Array; report: SaveReport }> {
  if (!ops.some((op) => STRUCTURE_OP_KINDS.has(op.kind))) return buildPatchStage(base, ops, o);
  const t0 = saveNow();
  for (const op of ops) if (!PATCH_OP_KINDS.has(op.kind)) throw new PatchError(`saving "${op.kind}" changes is not supported yet`);
  // Checked on the loaded file, like the planner (structureGate): a sheet that only grew in this session still saves.
  const baseZip = parseZip(base);
  const large = (await openXlsxPackage(baseZip, o?.onYield)).sheets.find((s) => isLargeSheet(baseZip, s));
  if (large) throw new PatchError(`the sheet "${sheetLabel(large)}" is very large; changing rows, columns or sheets is not available for very large sheets yet`);
  // A new sheet never takes the part name of a deleted one: V1 and V3s read a name of the base as that original part.
  const reserved = new Set(baseZip.entries.map((e) => e.name.toLowerCase()));
  let bytes = base;
  for (let i = 0; i < ops.length;) {
    if (STRUCTURE_OP_KINDS.has(ops[i].kind)) {
      bytes = await buildStructureStage(bytes, ops[i], o?.onYield, reserved);
      i++;
      continue;
    }
    let j = i;
    while (j < ops.length && !STRUCTURE_OP_KINDS.has(ops[j].kind)) j++;
    bytes = (await buildPatchStage(bytes, ops.slice(i, j), o, reserved)).bytes;
    i = j;
  }
  return { bytes, report: { ...zipDiffReport(base, bytes), timings: { total: saveNow() - t0 } } };
}

/** A worksheet part over the size that loads row by row (also one loaded whole because it has notes, links, ...). */
function isLargeSheet(zip: ZipPackage, ref: XlsxSheetRef): boolean {
  return WORKSHEET_REL_RE.test(ref.type) && !!ref.part && (zip.get(ref.part)?.usize ?? 0) > lazyTuning.sheetBytes;
}

/** Which parts of `bytes` differ from `base` (raw entry data), for the report of a staged build. */
function zipDiffReport(base: Uint8Array, bytes: Uint8Array): Omit<SaveReport, 'timings'> {
  const a = parseZip(base);
  if (bytes === base) return { changedParts: [], removedParts: [], identicalParts: a.entries.length };
  const b = parseZip(bytes);
  const changedParts: string[] = [];
  let identicalParts = 0;
  for (const e of b.entries) {
    const old = a.get(e.name);
    const same = old && old.crc === e.crc && old.csize === e.csize && a.buf.compare(b.buf, e.dataStart, e.dataStart + e.csize, old.dataStart, old.dataStart + old.csize) === 0;
    if (same) identicalParts++;
    else changedParts.push(e.name);
  }
  return { changedParts, removedParts: a.entries.filter((e) => !b.get(e.name)).map((e) => e.name), identicalParts };
}

/** One patch stage: the ops that are not structural, applied in one walk of each part they touch. */
async function buildPatchStage(
  base: Uint8Array,
  ops: readonly PackageOp[],
  o?: { yieldEvery?: number; onYield?: SaveYieldHook },
  reserved?: ReadonlySet<string>,
): Promise<{ bytes: Uint8Array; report: SaveReport }> {
  const t0 = saveNow();
  const timings: Record<string, number> = {};
  const lap = (name: string, from: number): number => {
    const now = saveNow();
    timings[name] = (timings[name] ?? 0) + (now - from);
    return now;
  };
  const unchanged = (identical: number): { bytes: Uint8Array; report: SaveReport } => {
    timings.total = saveNow() - t0;
    return { bytes: base, report: { changedParts: [], removedParts: [], identicalParts: identical, timings } };
  };
  if (!ops.length) {
    let identical = 0;
    try {
      identical = parseZip(base).entries.length;
    } catch {
      // Save As of a clean, unpatchable (hard read-only) file: base is written as it is.
    }
    return unchanged(identical);
  }
  const onYield = o?.onYield;
  const yieldEvery = Math.max(1, Math.floor(o?.yieldEvery ?? SAVE_YIELD_ROWS));
  let t = t0;
  for (const op of ops) if (!PATCH_OP_KINDS.has(op.kind)) throw new PatchError(`saving "${op.kind}" changes is not supported yet`);
  const zip = parseZip(base);
  const pkg = await openXlsxPackage(zip, onYield);
  if (pkg.strict) throw new PatchError('it uses Strict Open XML');
  // Sheet ops (workbook.xml); the sheets they add get a new part, made here.
  const plan = ops.some((op) => WORKBOOK_OP_KINDS.has(op.kind)) ? planWorkbookSheets(pkg, ops, reserved) : undefined;
  const newParts = new Map<number, Buffer>();
  const sheetRefs: XlsxSheetRef[] = [...pkg.sheets];
  for (const add of plan?.added ?? []) {
    sheetRefs.push({ name: add.name, sheetId: add.sheetId, part: add.part, type: WORKSHEET_REL_TYPE });
    newParts.set(add.sheetId, Buffer.from(newWorksheetXml(plan?.hasView ?? false), 'utf8'));
  }
  const sheetOf = (sheetId: number): XlsxSheetRef & { part: string } => {
    if (!newParts.has(sheetId)) return worksheetOf(pkg, sheetId);
    return sheetRefs.find((s) => s.sheetId === sheetId) as XlsxSheetRef & { part: string };
  };
  // Group the ops per sheet, in op order (later cell patches apply on top of earlier ones).
  const bySheet = new Map<number, SheetOps>();
  const work = (sheetId: number): SheetOps => {
    let w = bySheet.get(sheetId);
    if (!w) bySheet.set(sheetId, (w = { seq: [], rowOps: [], colOps: [], formats: [], tabColors: [] }));
    return w;
  };
  let needSst = false;
  let needStyles = false;
  for (const op of ops) {
    switch (op.kind) {
      case 'cells':
        work(op.sheet).seq.push(op);
        work(op.sheet).formats.push(op);
        for (const [r, c, patch] of op.cells) {
          if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || r >= MAX_ROWS || c < 0 || c >= MAX_COLS) {
            throw new PatchError(`a change has an invalid cell position (${r}, ${c})`);
          }
          if (patch.value && patch.value.t === 's') needSst = true;
          if (patch.style?.length || patch.edges) needStyles = true;
        }
        break;
      case 'merge':
      case 'unmerge': {
        const g = checkOpRange(op.range, `the sheet with id ${op.sheet}`);
        if (op.kind === 'merge' && g.r0 === g.r1 && g.c0 === g.c1) throw new PatchError(`${a1Range(g)} is one cell: there is nothing to merge`);
        work(op.sheet).seq.push(op);
        break;
      }
      case 'rowProps':
      case 'colProps':
        checkPropsOp(op, `the sheet with id ${op.sheet}`);
        if (op.style?.length) needStyles = true;
        work(op.sheet).formats.push(op);
        if (op.kind === 'rowProps') work(op.sheet).rowOps.push(op);
        else work(op.sheet).colOps.push(op);
        break;
      case 'tabColor':
        work(op.sheet).tabColors.push(op.argb);
        break;
      default:
        break; // sheet ops: planWorkbookSheets
    }
  }
  for (const id of plan?.unselect ?? []) work(id).select = false;
  if (plan?.select !== undefined) work(plan.select).select = true;
  // sheetMove: a 3D reference (Sheet1:Sheet3!A1) whose span the move changes is refused (S1 sheetSpanChange; the
  // rewrite of such references is not built). Cell formulas of every sheet, defined names and new formulas are checked.
  if (plan?.moves.length) {
    const texts: string[] = [];
    const wbMasked = maskXmlMarkup(pkg.wbXml, true, pkg.wbPath);
    for (const m of wbMasked.matchAll(/<((?:[\w.-]+:)?)definedName\b[^>]*>([\s\S]*?)<\/\1definedName>/g)) {
      const start = (m.index ?? 0) + m[0].indexOf('>') + 1;
      texts.push(xmlUnescape(pkg.wbXml.slice(start, start + m[2].length)));
    }
    for (const op of ops) if (op.kind === 'cells') for (const [, , patch] of op.cells) if (patch.formula) texts.push(patch.formula);
    for (const sheet of pkg.sheets) {
      const entry = sheet.part && WORKSHEET_REL_RE.test(sheet.type) ? zip.get(sheet.part) : undefined;
      if (!entry) continue;
      const buf = await readEntry(zip, entry, onYield);
      await prefixedFormulas(buf, await sheetLayout(buf, `the sheet "${sheetLabel(sheet)}"`, onYield), texts, onYield);
    }
    for (const move of plan.moves) {
      for (const text of texts) {
        const block = sheetSpanChange({ kind: 'sheetMove', before: move.before, after: move.after }, text);
        if (block) throw new PatchError(`moving the sheet would change the 3D reference ${block.detail} (not supported yet)`);
      }
    }
    t = lap('check3d', t);
  }
  let sst: SharedStringsPatch | undefined;
  if (needSst && pkg.sstPath) {
    sst = new SharedStringsPatch((await readPartText(zip, pkg.sstPath, onYield)) ?? '', pkg.sstPath);
  }
  let styles: StylesPatch | undefined;
  if (needStyles) {
    if (!pkg.stylesPath) throw new PatchError('it has no styles part');
    styles = new StylesPatch((await readPartText(zip, pkg.stylesPath, onYield)) ?? '', pkg.stylesPath);
  }
  const stylesOf = (): StylesPatch => {
    if (!styles) throw new PatchError('the style table was not loaded');
    return styles;
  };
  t = lap('open', t);
  const changes = new Map<string, readonly Uint8Array[] | null>();
  const addedParts = new Map<number, readonly Uint8Array[]>();
  for (const [sheetId, w] of bySheet) {
    const sheet = sheetOf(sheetId);
    const fresh = newParts.get(sheetId);
    const entry = fresh ? undefined : zip.get(sheet.part);
    if (!fresh && !entry) throw new PatchError(`the part of the sheet "${sheetLabel(sheet)}" is missing`);
    const buf = fresh ?? (await readEntry(zip, entry as ZipEntry, onYield));
    t = lap('inflate', t);
    const where = sheetLabel(sheet);
    const L = await sheetLayout(buf, `the sheet "${where}"`, onYield);
    const merges = w.seq.filter((op): op is Extract<PackageOp, { kind: 'merge' | 'unmerge' }> => op.kind !== 'cells');
    const mergeRanges = merges.filter((op) => op.kind === 'merge').map((op) => op.range);
    const arrays = await findArrayRanges(buf, L, onYield);
    if (mergeRanges.length) {
      // Excel refuses to merge over an array formula or a table.
      const tables = fresh ? [] : await tableHeaderBoxes(pkg, sheet.part, onYield, true);
      for (const g of mergeRanges) {
        const array = arrays.find((a) => rangesOverlap(a.range, g));
        if (array) throw new PatchError(`${where}!${a1Range(g)} overlaps the array formula ${array.ref}`);
        const table = tables.find((box) => rangesOverlap(box, g));
        if (table) throw new PatchError(`${where}!${a1Range(g)} overlaps the table at ${a1Range(table)}`);
      }
    }
    // Cell patches in op order; a merge clears the content of its non-anchor cells (contract §4.3).
    const rows = new Map<number, Map<number, CellPatch[]>>();
    const addPatch = (r: number, c: number, patch: CellPatch): void => {
      let cols = rows.get(r);
      if (!cols) rows.set(r, (cols = new Map()));
      let list = cols.get(c);
      if (!list) cols.set(c, (list = []));
      list.push(patch);
    };
    const filled = mergeRanges.length ? await contentCellsIn(buf, L, mergeRanges, onYield) : new Map<number, number[]>();
    for (const op of w.seq) {
      if (op.kind === 'cells') {
        for (const [r, c, patch] of op.cells) addPatch(r, c, patch);
      } else if (op.kind === 'merge') {
        const g = op.range;
        const clear = new Set<number>();
        for (const [r, cols] of filled) if (r >= g.r0 && r <= g.r1) for (const c of cols) if (c >= g.c0 && c <= g.c1) clear.add(r * MAX_COLS + c);
        for (const [r, cols] of rows) {
          if (r < g.r0 || r > g.r1) continue;
          for (const [c, list] of cols) if (c >= g.c0 && c <= g.c1 && list.some(isContentPatch)) clear.add(r * MAX_COLS + c);
        }
        clear.delete(g.r0 * MAX_COLS + g.c0);
        for (const key of clear) addPatch(Math.floor(key / MAX_COLS), key % MAX_COLS, { value: null });
      }
    }
    const contentCells = new Set<number>();
    for (const [r, cols] of rows) {
      for (const [c, list] of cols) if (list.some(isContentPatch)) contentCells.add(r * MAX_COLS + c);
    }
    if (contentCells.size && !fresh) {
      for (const box of await tableHeaderBoxes(pkg, sheet.part, onYield)) {
        for (const key of contentCells) {
          const r = Math.floor(key / MAX_COLS);
          const c = key % MAX_COLS;
          if (r >= box.r0 && r <= box.r1 && c >= box.c0 && c <= box.c1) {
            throw new PatchError(`${sheetLabel(sheet)}!${indexToCol(c)}${r + 1} is a table header cell (Excel needs it to match the table column name)`);
          }
        }
      }
    }
    const ctx: CellPatchContext = {
      P: L.P,
      where,
      sst: () => sst,
      styles: stylesOf,
      arrays: contentCells.size ? arrays : [],
      masters: [],
    };
    let formats: ReadonlyMap<number, number> = new Map(); // of the cells a format copy writes (set below, before the rows are walked)
    const fns = new Map<number, Map<number, CellPatchFn>>();
    for (const [r, cols] of rows) {
      const rowFns = new Map<number, CellPatchFn>();
      for (const [c, list] of cols) {
        rowFns.set(c, (oldXml, rr, cc, inheritS) => {
          let xml = oldXml;
          const xf = formats.get(rr * MAX_COLS + cc);
          for (const patch of list) {
            if (xf !== undefined && !isContentPatch(patch) && patch.cached === undefined) continue;
            xml = applyCellPatch(xml, xf === undefined ? patch : { ...patch, style: undefined }, rr, cc, inheritS, ctx) ?? undefined;
          }
          if (xf !== undefined) xml = applyCellPatch(xml, { xf }, rr, cc, inheritS, ctx) ?? undefined;
          return xml ?? null;
        });
      }
      fns.set(r, rowFns);
    }
    const rowTags = new Map<number, RowTagFn>();
    for (const op of w.rowOps) {
      for (const r of op.rows) {
        const before = rowTags.get(r);
        rowTags.set(r, (attrs) => {
          before?.(attrs);
          applyRowProps(attrs, op, stylesOf, where);
        });
      }
    }
    // Head (before <sheetData>) and tail (after it): dimension, cols, tab colour, tabSelected; merges.
    let head: string | undefined;
    let tail: string | undefined;
    if (w.colOps.length || w.tabColors.length || w.select !== undefined) {
      head = partSliceText(buf, 0, L.sdOpen, L.where);
      if (w.colOps.length) head = patchColsXml(head, L.P, w.colOps, stylesOf, L.where);
      for (const argb of w.tabColors) head = setTabColorXml(head, L.P, argb, L.where);
      if (w.select !== undefined) head = setTabSelectedXml(head, L.P, w.select, L.where);
    }
    if (merges.length) tail = patchMergeCellsXml(partSliceText(buf, sheetTailStart(L), buf.length, L.where), L.P, merges, L.where);
    formats = await resolveCellFormats(buf, L, w.formats, stylesOf, L.where, onYield);
    const res = await patchSheetCells(buf, L, fns, { yieldEvery, onYield }, {
      rowTags,
      head,
      tail,
      colStyle: w.colOps.length && head !== undefined ? columnStylesOfHead(head, L.P) : undefined,
    });
    // Defense in depth (D-068): a shared-formula master whose content changed must have no clone left that still
    // points at it (P2 de-shares at plan time; a clone without its own new content would lose its formula).
    for (const master of ctx.masters) {
      for (const cell of await findSharedFormulaCells(buf, L, master.si, onYield)) {
        if (!cell.master && !contentCells.has(cell.r * MAX_COLS + cell.c)) {
          throw new PatchError(
            `${ctx.where}!${master.addr} is the first cell of a shared formula that ${indexToCol(cell.c)}${cell.r + 1} still uses`,
          );
        }
      }
    }
    // Only a part that changed gets a wider <dimension> (an edit undone in the same journal keeps the original bytes).
    // parts[0] is the new head when one was given, else it starts with the original head.
    if (res.changed && rows.size) {
      const before = head ?? partSliceText(buf, 0, L.sdOpen, L.where);
      const widened = widenDimension(before, L.P, rows);
      if (widened !== before) {
        res.parts[0] = head !== undefined ? Buffer.from(widened, 'utf8') : Buffer.concat([Buffer.from(widened, 'utf8'), res.parts[0].subarray(L.sdOpen)]);
      }
    }
    if (fresh) addedParts.set(sheetId, res.parts);
    else if (res.changed) changes.set((entry as ZipEntry).name, res.parts);
    t = lap('sheets', t);
    await saveYield(onYield);
  }
  if (!changes.size && !plan?.changed) return unchanged(zip.entries.length);
  if (sst?.changed && pkg.sstPath) changes.set(pkg.sstPath, [Buffer.from(sst.toString(), 'utf8')]);
  if (styles?.changed && pkg.stylesPath) changes.set(pkg.stylesPath, [Buffer.from(styles.toString(), 'utf8')]);
  t = lap('sharedStringsStyles', t);
  // workbook: sheet ops; full calculation on load (cached values may be stale); the calc chain is dropped with its
  // relationship and content type (a stale chain makes Excel repair the file; s2-save negative control).
  const wbXml = setFullCalcOnLoad(plan?.changed ? plan.wbXml : pkg.wbXml, pkg.wbPath);
  if (wbXml !== pkg.wbXml) changes.set(pkg.wbPath, [Buffer.from(wbXml, 'utf8')]);
  let ctXml = plan?.changed ? plan.ctXml : pkg.ctXml;
  let wbRelsXml = plan?.changed ? plan.wbRelsXml : pkg.wbRelsXml;
  if (pkg.calcChainPaths.length) {
    const dropped = dropCalcChainRefs(ctXml, wbRelsXml, pkg.wbPath, pkg.calcChainPaths);
    ctXml = dropped.ctXml;
    wbRelsXml = dropped.wbRelsXml;
    for (const path of pkg.calcChainPaths) changes.set(path, null);
  }
  if (ctXml !== pkg.ctXml) changes.set('[Content_Types].xml', [Buffer.from(ctXml, 'utf8')]);
  if (wbRelsXml !== pkg.wbRelsXml) changes.set(pkg.wbRelsPath, [Buffer.from(wbRelsXml, 'utf8')]);
  if (plan?.changed) {
    const appPath = await appPropsPath(zip, onYield);
    const app = appPath ? await readPartText(zip, appPath, onYield) : undefined;
    if (appPath && app !== undefined) {
      const before = pkg.sheets.filter((s) => WORKSHEET_REL_RE.test(s.type)).map((s) => s.name);
      const after = plan.sheets.filter((s) => s.worksheet).map((s) => s.name);
      const next = patchAppTitles(app, before, after);
      if (next !== app) changes.set(appPath, [Buffer.from(next, 'utf8')]);
    }
  }
  t = lap('workbook', t);
  const added = (plan?.added ?? []).map((add) => ({ name: add.part, parts: addedParts.get(add.sheetId) ?? [newParts.get(add.sheetId) as Buffer] }));
  const written = await writeZip(zip, changes, { added, onYield });
  lap('zip', t);
  timings.total = saveNow() - t0;
  return {
    bytes: written.bytes,
    report: { changedParts: written.changed, removedParts: written.removed, identicalParts: written.identical, timings },
  };
}

/** docProps/app.xml (the extended-properties part of the package relationships), if there is one. */
async function appPropsPath(zip: ZipPackage, onYield?: SaveYieldHook): Promise<string | undefined> {
  const rootRels = await readPartText(zip, '_rels/.rels', onYield);
  const rel = rootRels ? parseRels(rootRels).find((x) => !x.external && /\/extended-properties$/.test(x.type)) : undefined;
  return rel ? entryNameOf(zip, resolvePartTarget('', rel.target)) : undefined;
}

// ----- verify -----

/** V2: the whole part is well-formed UTF-8 XML (saxes, fed in 256 KB pieces with yields in between). */
async function verifyXmlWellFormed(data: Uint8Array, where: string, onYield?: SaveYieldHook): Promise<void> {
  const parser = new SaxesParser({ xmlns: false });
  let error: string | undefined;
  parser.on('error', (err: Error) => {
    error ??= err.message;
  });
  const decoder = new TextDecoder('utf-8', { fatal: true });
  for (let i = 0; i < data.length && error === undefined; i += VERIFY_PARSE_CHUNK) {
    try {
      parser.write(decoder.decode(data.subarray(i, Math.min(data.length, i + VERIFY_PARSE_CHUNK)), { stream: true }));
    } catch (err) {
      error ??= saveErrorText(err);
    }
    if (data.length > VERIFY_PARSE_CHUNK) await saveYield(onYield);
  }
  if (error === undefined) {
    try {
      const rest = decoder.decode();
      if (rest) parser.write(rest);
      parser.close();
    } catch (err) {
      error ??= saveErrorText(err);
    }
  }
  if (error !== undefined) throw new SaveVerifyError('V2', `${where} is not well-formed XML (${error})`);
}

/** Row spans of a sheet part's <sheetData> (walks the whole part; yields every SAVE_YIELD_ROWS rows or SAVE_SLICE_MS). */
async function sheetRowSpans(buf: Buffer, L: SheetXmlLayout, onYield?: SaveYieldHook): Promise<RowSpan[]> {
  const rows: RowSpan[] = [];
  if (L.sdSelfClosing) return rows;
  const step = saveSlicer(onYield, SAVE_YIELD_ROWS);
  for (let pos = L.sdOpenEnd; ;) {
    const rs = findStartTag(buf, L.rowTag, pos, L.sdClose);
    if (rs < 0) break;
    const row = readRowAt(buf, L, rs);
    rows.push(row);
    pos = row.end;
    const pause = step();
    if (pause) await pause;
  }
  return rows;
}

/** (0.2.2) What the ops may change in one sheet part: rows, and top-level elements of its head / tail. */
interface SheetChangeSet {
  rows: Set<number>;
  /** Local names of head elements (before <sheetData>): cols, sheetPr, sheetViews. */
  head: Set<string>;
  /** Local names of tail elements (after </sheetData>): mergeCells. */
  tail: Set<string>;
}

/**
 * A sheet head or tail with the elements the ops may change taken out (mergeCells, cols), or reduced to what the ops
 * do not change (sheetPr without tabColor, sheetView without tabSelected); the <dimension ref> is blanked and returned.
 */
function sheetEdgeKey(text: string, P: string, isHead: boolean, allowed: ReadonlySet<string>, where: string): { key: string; dim?: string } {
  const masked = maskXmlMarkup(text, true, where);
  const from = isHead ? headChildrenStart(masked, P, where) : 0;
  const to = isHead ? masked.length : masked.lastIndexOf(`</${P}worksheet`);
  if (to < 0) throw new PatchError(`${where} is damaged (no </worksheet>)`);
  let key = text.slice(0, from);
  let last = from;
  let dim: string | undefined;
  for (const k of xmlTopElements(masked, from, to, where)) {
    key += text.slice(last, k.start);
    last = k.end;
    let el = text.slice(k.start, k.end);
    if (k.local === 'dimension') {
      dim = xmlAttrText(parseXmlAttrs(el), 'ref');
      el = el.replace(/(\sref\s*=\s*)("[^"]*"|'[^']*')/, '$1""');
    } else if (allowed.has(k.local)) {
      if (k.local === 'sheetViews') {
        el = el.replace(/(<(?:[\w.-]+:)?sheetView(?=[\s/>])[^>]*?)\s+tabSelected\s*=\s*("[^"]*"|'[^']*')/g, '$1');
      } else if (k.local === 'sheetPr') {
        const pr = parseXmlElement(masked.slice(k.start, k.end), where);
        pr.children = pr.children.filter((child) => child.local !== 'tabColor');
        el = pr.attrs.size || pr.children.length ? buildXmlElement(pr) : '';
      } else {
        el = '';
      }
    }
    key += el;
  }
  return { key: key + text.slice(last), dim };
}

/** V2 of the head and tail of a sheet part: equal to the original outside the elements the ops change. */
function verifySheetEdges(baseBuf: Buffer, LB: SheetXmlLayout, newBuf: Buffer, LN: SheetXmlLayout, edges: SheetChangeSet, where: string): void {
  const keys = (buf: Buffer, L: SheetXmlLayout): { head: { key: string; dim?: string }; tail: { key: string } } => ({
    head: sheetEdgeKey(partSliceText(buf, 0, L.sdOpen, where), L.P, true, edges.head, where),
    tail: sheetEdgeKey(partSliceText(buf, sheetTailStart(L), buf.length, where), L.P, false, edges.tail, where),
  });
  const a = keys(baseBuf, LB);
  const b = keys(newBuf, LN);
  if (a.head.key !== b.head.key || a.tail.key !== b.tail.key) throw new SaveVerifyError('V2', `${where} changed outside the edited rows`);
  if (a.head.dim !== b.head.dim && !/^[A-Z]{1,3}\d{1,7}(?::[A-Z]{1,3}\d{1,7})?$/.test(b.head.dim ?? '')) {
    throw new SaveVerifyError('V2', `${where} changed outside the edited rows`);
  }
}

/** The <sheet> elements of workbook.xml: sheetId and state, in tab order. */
function workbookSheetList(wbXml: string, where: string): { sheetId: number; state: string }[] {
  const masked = maskXmlMarkup(wbXml, true, where);
  return [...masked.matchAll(/<(?:[\w.-]+:)?sheet(?=[\s/>])[^>]*>/g)].map((m) => {
    const attrs = parseXmlAttrs(m[0]);
    return { sheetId: Number(xmlAttrText(attrs, 'sheetId')), state: xmlAttrText(attrs, 'state') ?? 'visible' };
  });
}

/**
 * V3 for the P4 sheet-level ops (0.2.2 S3a): read back from the new file what the ops wrote and compare it with what
 * the ops ask for, computed from the original file: sheet order and state, new sheets, merged ranges, tab colours,
 * row heights, column widths (and every column no op changed keeps its <col> attributes).
 */
async function verifyStructure(
  baseZip: ZipPackage,
  basePkg: XlsxPackage,
  zip: ZipPackage,
  ops: readonly PackageOp[],
  cache: ReadonlyMap<string, Buffer>,
  onYield?: SaveYieldHook,
): Promise<void> {
  const fail = (why: string): never => {
    throw new SaveVerifyError('V3', why);
  };
  try {
    const pkg = await openXlsxPackage(zip, onYield);
    if (ops.some((op) => WORKBOOK_OP_KINDS.has(op.kind))) {
      const expected = workbookSheetList(basePkg.wbXml, basePkg.wbPath);
      for (const op of ops) {
        if (op.kind === 'sheetAdd') {
          expected.splice(op.index, 0, { sheetId: op.sheet, state: 'visible' });
        } else if (op.kind === 'sheetMove') {
          const i = expected.findIndex((s) => s.sheetId === op.sheet);
          if (i >= 0) expected.splice(op.index, 0, ...expected.splice(i, 1));
        } else if (op.kind === 'sheetState') {
          const s = expected.find((x) => x.sheetId === op.sheet);
          if (s) s.state = op.state;
        }
      }
      const actual = workbookSheetList(pkg.wbXml, pkg.wbPath);
      if (JSON.stringify(actual) !== JSON.stringify(expected)) fail(`${pkg.wbPath}: the sheets are not in the expected order or state`);
      for (const op of ops) {
        if (op.kind === 'sheetAdd' && worksheetOf(pkg, op.sheet).name !== op.name) fail(`the new sheet "${op.name}" was not written`);
      }
    }
    // Per sheet: the expected merges, tab colour, row heights and column widths.
    const sheets = new Map<number, { merges: Extract<PackageOp, { kind: 'merge' | 'unmerge' }>[]; tab?: { argb: string | null }; rows: Map<number, number | null>; cols: Map<number, number | null>; touched: Set<number> }>();
    const of = (id: number) => {
      let w = sheets.get(id);
      if (!w) sheets.set(id, (w = { merges: [], rows: new Map(), cols: new Map(), touched: new Set() }));
      return w;
    };
    for (const op of ops) {
      if (op.kind === 'merge' || op.kind === 'unmerge') of(op.sheet).merges.push(op);
      else if (op.kind === 'tabColor') of(op.sheet).tab = { argb: op.argb };
      else if (op.kind === 'rowProps' && op.height !== undefined) for (const r of op.rows) of(op.sheet).rows.set(r, op.height);
      else if (op.kind === 'colProps') {
        const w = of(op.sheet);
        for (const c of op.cols) {
          w.touched.add(c);
          if (op.width !== undefined) w.cols.set(c, op.width);
        }
      }
    }
    for (const [sheetId, w] of sheets) {
      const sheet = worksheetOf(pkg, sheetId);
      const where = `the sheet "${sheetLabel(sheet)}"`;
      const entry = zip.get(sheet.part);
      if (!entry) return fail(`the part of ${where} is missing`);
      const buf = cache.get(entry.name) ?? (await readEntry(zip, entry, onYield));
      const L = await sheetLayout(buf, where, onYield);
      const head = partSliceText(buf, 0, L.sdOpen, where);
      const old = basePkg.sheets.find((s) => s.sheetId === sheetId);
      const oldEntry = old?.part ? baseZip.get(old.part) : undefined;
      const oldBuf = oldEntry ? await readEntry(baseZip, oldEntry, onYield) : undefined;
      const oldL = oldBuf ? await sheetLayout(oldBuf, where, onYield) : undefined;
      if (w.merges.length) {
        const list = oldBuf && oldL ? readMergeCells(partSliceText(oldBuf, sheetTailStart(oldL), oldBuf.length, where), oldL.P, where).list.map((m) => a1Range(m.range)) : [];
        for (const op of w.merges) {
          const ref = a1Range(op.range);
          if (op.kind === 'merge') list.push(ref);
          else if (list.includes(ref)) list.splice(list.indexOf(ref), 1);
          else fail(`${where}: ${ref} is not merged`);
        }
        const actual = readMergeCells(partSliceText(buf, sheetTailStart(L), buf.length, where), L.P, where).list.map((m) => a1Range(m.range));
        if (actual.sort().join() !== list.sort().join()) fail(`${where}: the merged cells are not the expected ones`);
      }
      if (w.tab) {
        const masked = maskXmlMarkup(head, true, where);
        const pr = xmlTopElements(masked, headChildrenStart(masked, L.P, where), masked.length, where).find((k) => k.local === 'sheetPr');
        const tag = pr ? new RegExp(`<${regexEscape(L.P)}tabColor(?=[\\s/>])[^>]*>`).exec(masked.slice(pr.start, pr.end))?.[0] : undefined;
        const rgb = tag ? xmlAttrText(parseXmlAttrs(tag), 'rgb') : undefined;
        if (w.tab.argb === null ? tag !== undefined : rgb?.toUpperCase() !== w.tab.argb.toUpperCase()) fail(`${where}: the tab colour is not the expected one`);
      }
      if (w.rows.size) {
        const spans = sheetRowsMemo.get(buf)?.rows ?? (await sheetRowSpans(buf, L, onYield));
        const byRow = new Map(spans.map((row) => [row.r, row]));
        for (const [r, h] of w.rows) {
          const row = byRow.get(r);
          const attrs = row ? parseXmlAttrs(row.tag) : new Map<string, XmlAttr>();
          const ht = xmlAttrText(attrs, 'ht');
          const custom = xmlAttrText(attrs, 'customHeight');
          const ok = h === null ? ht === undefined : ht !== undefined && Number(ht) === Number(numberText(h, where)) && (custom === '1' || custom === 'true');
          if (!ok) fail(`${where}: the height of row ${r + 1} is not the expected one`);
        }
      }
      if (w.touched.size) {
        const segs = readColSegments(head, L.P, where).segs;
        const oldSegs = oldBuf && oldL ? readColSegments(partSliceText(oldBuf, 0, oldL.sdOpen, where), oldL.P, where).segs : [];
        const at = (list: readonly ColSegment[], col: number): ColSegment | undefined => list.find((s) => s.min <= col && col <= s.max);
        for (const [c, width] of w.cols) {
          const attrs = at(segs, c + 1)?.attrs ?? new Map<string, XmlAttr>();
          const got = xmlAttrText(attrs, 'width');
          const custom = xmlAttrText(attrs, 'customWidth');
          const ok = width === null ? got === undefined || (custom === undefined && got === defaultColWidthText(maskXmlMarkup(head, true, where))) : got !== undefined && Number(got) === Number(numberText(width, where)) && (custom === '1' || custom === 'true');
          if (!ok) fail(`${where}: the width of column ${indexToCol(c)} is not the expected one`);
        }
        // Columns no op changed: same attributes as before (checked once per piece between range edges).
        const edges = new Set<number>([1]);
        for (const s of [...segs, ...oldSegs]) edges.add(s.min).add(s.max + 1);
        for (const c of w.touched) edges.add(c + 1).add(c + 2);
        for (const col of [...edges].sort((x, y) => x - y)) {
          if (col > MAX_COLS || w.touched.has(col - 1)) continue;
          if (emitXmlAttrs(at(segs, col)?.attrs ?? new Map()) !== emitXmlAttrs(at(oldSegs, col)?.attrs ?? new Map())) {
            fail(`${where}: column ${indexToCol(col - 1)} changed but no edit changes it`);
          }
        }
      }
      await saveYield(onYield);
    }
  } catch (err) {
    if (err instanceof PatchError || err instanceof ZipError) throw new SaveVerifyError('V3', saveErrorText(err));
    throw err;
  }
}

/**
 * V2 for a big sheet part that only had cell patches: every patched row is parsed alone (well-formed), the rows are
 * in order, and the part without the patched rows is byte-identical to the base part without them (so every splice
 * point is a row element boundary and nothing else moved). Self-closing <sheetData/> in the base → full parse.
 */
async function verifySheetRows(
  baseBuf: Buffer,
  newBuf: Buffer,
  patchedRows: ReadonlySet<number>,
  where: string,
  onYield?: SaveYieldHook,
  edges?: SheetChangeSet,
): Promise<void> {
  // (0.2.2) Ops that change the head (cols, sheetPr, sheetViews) or the tail (mergeCells): those are compared by
  // verifySheetEdges; the rows in between are compared here.
  const edgesChange = edges && (edges.head.size || edges.tail.size) ? edges : undefined;
  let baseRows: RowSpan[];
  let newRows: RowSpan[];
  let LB: SheetXmlLayout;
  let LN: SheetXmlLayout;
  try {
    const memoB = sheetRowsMemo.get(baseBuf);
    LB = memoB ? { ...memoB.L, where } : await sheetLayout(baseBuf, where, onYield);
    if (LB.sdSelfClosing) {
      await verifyXmlWellFormed(newBuf, where, onYield);
      if (edgesChange) verifySheetEdges(baseBuf, LB, newBuf, await sheetLayout(newBuf, where, onYield), edgesChange, where);
      return;
    }
    baseRows = memoB?.rows ?? (await sheetRowSpans(baseBuf, LB, onYield));
    LN = await sheetLayout(newBuf, where, onYield);
    if (edgesChange) {
      verifySheetEdges(baseBuf, LB, newBuf, LN, edgesChange, where);
      await verifyXmlWellFormed(Buffer.concat([newBuf.subarray(0, LN.sdOpen), newBuf.subarray(sheetTailStart(LN))]), `${where} (outside <sheetData>)`, onYield);
    }
    newRows = await sheetRowSpans(newBuf, LN, onYield);
    sheetRowsMemo.set(newBuf, { L: LN, rows: newRows }); // V3 reads the edited cells from these rows
  } catch (err) {
    if (err instanceof PatchError) throw new SaveVerifyError('V2', saveErrorText(err));
    throw err;
  }
  // The <dimension ref> in the head may be widened by the patch (widenDimension): only its ref may differ, and the new
  // ref must be a plain range. Everything else of the head is compared byte by byte below.
  const dimOf = (buf: Buffer, L: SheetXmlLayout): { start: number; end: number; tag: string } | undefined => {
    const head = maskXmlMarkup(buf.toString('latin1', 0, L.sdOpen), false);
    const m = new RegExp(`<${regexEscape(L.P)}dimension\\b[^>]*>`).exec(head);
    return m ? { start: m.index, end: m.index + m[0].length, tag: m[0] } : undefined;
  };
  const dimB = dimOf(baseBuf, LB);
  const dimN = dimOf(newBuf, LN);
  let dimSkip = false;
  if (!edgesChange && dimB && dimN && dimB.tag !== dimN.tag) {
    const withoutRef = (tag: string): string => tag.replace(/(\sref\s*=\s*)("[^"]*"|'[^']*')/, '$1""');
    const ref = /\sref\s*=\s*"([^"]*)"/.exec(dimN.tag)?.[1] ?? '';
    if (withoutRef(dimB.tag) !== withoutRef(dimN.tag) || !/^[A-Z]{1,3}\d{1,7}(?::[A-Z]{1,3}\d{1,7})?$/.test(ref)) {
      throw new SaveVerifyError('V2', `${where} changed outside the edited rows`);
    }
    dimSkip = true;
  }
  let prevR = -1;
  for (const row of newRows) {
    if (row.r <= prevR) throw new SaveVerifyError('V2', `${where} has rows out of order (row ${row.r + 1})`);
    prevR = row.r;
    if (patchedRows.has(row.r)) await verifyXmlWellFormed(newBuf.subarray(row.start, row.end), `${where} row ${row.r + 1}`, onYield);
  }
  /** The part as a list of [start, end) spans without the patched rows. */
  const kept = (rows: readonly RowSpan[], size: number, dim: { start: number; end: number } | undefined, L: SheetXmlLayout): [number, number][] => {
    const out: [number, number][] = [];
    let from = edgesChange ? L.sdOpen : 0;
    if (dimSkip && dim) {
      out.push([0, dim.start]);
      from = dim.end;
    }
    for (const row of rows) {
      if (!patchedRows.has(row.r)) continue;
      out.push([from, row.start]);
      from = row.end;
    }
    out.push([from, edgesChange ? sheetTailStart(L) : size]);
    return out;
  };
  const a = kept(baseRows, baseBuf.length, dimB, LB);
  const b = kept(newRows, newBuf.length, dimN, LN);
  // Compare the two span lists as one byte stream each.
  let ia = 0;
  let ib = 0;
  let pa = a[0][0];
  let pb = b[0][0];
  let compared = 0;
  for (;;) {
    while (ia < a.length && pa >= a[ia][1]) pa = ++ia < a.length ? a[ia][0] : 0;
    while (ib < b.length && pb >= b[ib][1]) pb = ++ib < b.length ? b[ib][0] : 0;
    if (ia >= a.length || ib >= b.length) {
      if (ia < a.length || ib < b.length) throw new SaveVerifyError('V2', `${where} changed outside the edited rows`);
      return;
    }
    const n = Math.min(a[ia][1] - pa, b[ib][1] - pb, 8 << 20);
    if (baseBuf.compare(newBuf, pb, pb + n, pa, pa + n) !== 0) throw new SaveVerifyError('V2', `${where} changed outside the edited rows`);
    pa += n;
    pb += n;
    compared += n;
    if (compared >= 8 << 20) {
      compared = 0;
      await saveYield(onYield);
    }
  }
}

/** The text of an <si> / <is> body: all <t> runs, without phonetic (<rPh>) text, unescaped and _xHHHH_-decoded. */
function xstringItemText(xml: string, P: string): string {
  const body = xml.replace(new RegExp(`<${regexEscape(P)}rPh\\b[\\s\\S]*?</${regexEscape(P)}rPh>`, 'g'), '');
  let text = '';
  for (const m of body.matchAll(new RegExp(`<${regexEscape(P)}t(?:\\s[^>]*)?(?:/>|>([\\s\\S]*?)</${regexEscape(P)}t>)`, 'g'))) {
    text += m[1] ?? '';
  }
  return decodeXstring(xmlUnescape(text));
}

/** One cell as found in the saved XML (V3). */
interface SavedCell {
  s: number;
  formula?: string;
  /** The <f> is a clone of a shared formula (<f t="shared" si="n"/>, no text of its own; kept byte for byte). */
  sharedClone?: boolean;
  /** undefined = no value. */
  value?: FileValue;
}

/** Reads the <c> element text of a saved cell (strings through `sstText`). */
function readSavedCell(xml: string, P: string, where: string, sstText: (i: number) => string): SavedCell {
  const gt = xml.indexOf('>');
  const attrs = parseXmlAttrs(xml.slice(0, gt + 1));
  const out: SavedCell = { s: Number(xmlAttrText(attrs, 's') ?? 0) };
  if (xml[gt - 1] === '/') return out;
  const children = splitXmlChildren(xml.slice(gt + 1, xml.length - `</${P}c>`.length), where);
  const t = xmlAttrText(attrs, 't') ?? 'n';
  const f = children.find((child) => child.local === 'f');
  if (f) {
    const fAttrs = parseXmlAttrs(f.open);
    out.formula = f.open.endsWith('/>') ? '' : xmlUnescape(f.xml.slice(f.open.length, f.xml.length - `</${P}f>`.length));
    if (xmlAttrText(fAttrs, 't') === 'shared' && !fAttrs.has('ref')) out.sharedClone = true;
  }
  const is = children.find((child) => child.local === 'is');
  const v = children.find((child) => child.local === 'v');
  if (t === 'inlineStr' && is) {
    out.value = { t: 's', v: xstringItemText(is.xml, P) };
  } else if (v) {
    const raw = v.open.endsWith('/>') ? '' : xmlUnescape(v.xml.slice(v.open.length, v.xml.length - `</${P}v>`.length));
    switch (t) {
      case 's':
        out.value = { t: 's', v: sstText(Number(raw)) };
        break;
      case 'str':
        out.value = { t: 's', v: decodeXstring(raw) };
        break;
      case 'b':
        out.value = { t: 'b', v: raw.trim() === '1' || raw.trim() === 'true' };
        break;
      case 'e':
        out.value = { t: 'e', v: raw };
        break;
      case 'n':
        out.value = { t: 'n', v: raw.trim() === '' ? NaN : Number(raw) };
        break;
      default:
        throw new SaveVerifyError('V3', `${where} has the unexpected cell type "${t}"`);
    }
  }
  return out;
}

function fileValueText(value: FileValue | null | undefined): string {
  return value === undefined ? 'nothing' : value === null ? 'no value' : `${value.t}:${JSON.stringify(value.v)}`;
}

function sameFileValue(a: FileValue | null | undefined, b: FileValue | null | undefined): boolean {
  if (!a || !b) return !a && !b;
  return a.t === b.t && (a.t === 'n' ? a.v === b.v || (Number.isNaN(a.v) && Number.isNaN(b.v as number)) : a.v === b.v);
}

/**
 * V3 of format edits: a cell whose patches change only the format still has the content of the base file, byte for byte (no
 * expected value can say that: the grid does not know every digit of a date-time, for example).
 */
async function verifyKeptContent(baseZip: ZipPackage, basePkg: XlsxPackage, zip: ZipPackage, ops: readonly PackageOp[], cache: ReadonlyMap<string, Buffer>, onYield?: SaveYieldHook): Promise<void> {
  const bySheet = new Map<number, Map<number, Set<number>>>();
  const written = new Set<string>();
  for (const op of ops) {
    if (op.kind !== 'cells') continue;
    let rows = bySheet.get(op.sheet);
    if (!rows) bySheet.set(op.sheet, (rows = new Map()));
    for (const [r, c, p] of op.cells) {
      if (p.value !== undefined || p.formula !== undefined || p.cached !== undefined) written.add(`${op.sheet}:${r}:${c}`);
      else if (rows.get(r)?.add(c) === undefined) rows.set(r, new Set([c]));
    }
  }
  const read = async (pkgZip: ZipPackage, name: string, rows: ReadonlyMap<number, ReadonlySet<number>>, where: string, from?: ReadonlyMap<string, Buffer>): Promise<Map<number, string>> => {
    const entry = pkgZip.get(name) as ZipEntry;
    const buf = from?.get(entry.name) ?? (await readEntry(pkgZip, entry, onYield));
    const L = await sheetLayout(buf, where, onYield);
    const out = new Map<number, string>();
    if (L.sdSelfClosing) return out;
    let last = -1;
    for (const r of rows.keys()) last = Math.max(last, r);
    const step = saveSlicer(onYield, SAVE_YIELD_ROWS);
    for (let pos = L.sdOpenEnd; ;) {
      const rs = findStartTag(buf, L.rowTag, pos, L.sdClose);
      if (rs < 0) break;
      const row = readRowAt(buf, L, rs);
      if (row.r > last) break;
      const cols = row.selfClosing ? undefined : rows.get(row.r);
      for (const { c, xml } of cols ? rowCells(decodeRowText(buf, row, where), row, L.P, where) : []) {
        if (!cols?.has(c)) continue;
        const gt = startTagEnd(xml);
        const inner = xml[gt - 1] === '/' ? '' : xml.slice(gt + 1, xml.lastIndexOf('</'));
        if (inner) out.set(row.r * MAX_COLS + c, `${xmlAttrText(parseXmlAttrs(xml.slice(0, gt + 1)), 't') ?? 'n'} ${inner}`);
      }
      pos = row.end;
      const pause = step();
      if (pause) await pause;
    }
    return out;
  };
  try {
    for (const [id, rows] of bySheet) {
      const old = basePkg.sheets.find((s) => s.sheetId === id);
      if (!rows.size || !old?.part) continue;
      const where = `the sheet "${sheetLabel(old)}"`;
      const before = await read(baseZip, old.part, rows, where);
      const after = await read(zip, old.part, rows, where, cache);
      for (const [r, cols] of rows) {
        for (const c of cols) {
          if (written.has(`${id}:${r}:${c}`) || before.get(r * MAX_COLS + c) === after.get(r * MAX_COLS + c)) continue;
          throw new SaveVerifyError('V3', `${where}: the content of ${indexToCol(c)}${r + 1} changed, but only its format was edited`);
        }
      }
    }
  } catch (err) {
    if (err instanceof PatchError || err instanceof ZipError) throw new SaveVerifyError('V3', saveErrorText(err));
    throw err;
  }
}

/** Shared strings of the saved package, read once and indexed lazily (V3). */
function sharedStringReader(text: string | undefined, where: string): ((i: number) => string) & { prepare(onYield?: SaveYieldHook): Promise<void> } {
  let items: string[] | undefined;
  let P = '';
  /** Splits the table into its <si> items; yields (a generator pause) about every SAVE_SLICE_MS so a caller can let the event loop run. */
  function* split(source: string): Generator<void, string[]> {
    P = xmlRootPrefix(source, 'sst', 'sharedStrings');
    const out: string[] = [];
    const tag = `<${P}si`;
    const end = `</${P}si>`;
    let last = performance.now();
    for (let p = source.indexOf(tag); p >= 0; p = source.indexOf(tag, p + tag.length)) {
      if (!isXmlNameEnd(source.charCodeAt(p + tag.length))) continue;
      const gt = source.indexOf('>', p);
      const close = source[gt - 1] === '/' ? gt + 1 : source.indexOf(end, gt) + end.length;
      out.push(source.slice(p, close));
      p = close - tag.length;
      if ((out.length & 255) === 0 && performance.now() - last >= SAVE_SLICE_MS) {
        yield;
        last = performance.now();
      }
    }
    return out;
  }
  const read = (i: number): string => {
    if (text === undefined) throw new SaveVerifyError('V3', `${where}: a cell uses a shared string but the file has none`);
    if (!items) {
      const gen = split(text);
      let step = gen.next();
      while (!step.done) step = gen.next();
      items = step.value;
    }
    const item = Number.isInteger(i) ? items[i] : undefined;
    if (item === undefined) throw new SaveVerifyError('V3', `${where}: shared string ${i} does not exist`);
    return xstringItemText(item, P);
  };
  const prepare = async (onYield?: SaveYieldHook): Promise<void> => {
    if (text === undefined || items) return;
    const gen = split(text);
    let step = gen.next();
    while (!step.done) {
      await saveYield(onYield);
      step = gen.next();
    }
    items = step.value;
  };
  return Object.assign(read, { prepare });
}

/**
 * V3 of the format copies (Clear Formats, merge): the cell patches are followed by name, not by format index: cells that must
 * have the same format (copied from the same place, same changes since) have the same xf in the new file, a cell whose
 * formats were cleared has xf 0, and a copy of a format of the original file has that xf.
 */
async function verifyFormatCopies(baseZip: ZipPackage, basePkg: XlsxPackage, zip: ZipPackage, ops: readonly PackageOp[], cache: ReadonlyMap<string, Buffer>, onYield?: SaveYieldHook): Promise<void> {
  const sheets = new Set(ops.flatMap((op) => (op.kind === 'cells' && op.cells.some(([, , p]) => copiesFormat(p)) ? [op.sheet] : [])));
  if (!sheets.size) return;
  try {
    const pkg = await openXlsxPackage(zip, onYield);
    for (const id of sheets) {
      const own = ops.filter((op) => (op.kind === 'cells' || changesLineFormat(op)) && op.sheet === id);
      const { rows } = formatCopyCells(own);
      const { targets } = formatCopyCells(own.filter((op) => op.kind === 'cells'));
      const old = basePkg.sheets.find((s) => s.sheetId === id);
      const oldEntry = old?.part ? baseZip.get(old.part) : undefined;
      const sheet = worksheetOf(pkg, id);
      const entry = zip.get(sheet.part) as ZipEntry;
      const where = `the sheet "${sheetLabel(sheet)}"`;
      const oldBuf = oldEntry ? await readEntry(baseZip, oldEntry, onYield) : undefined;
      const before = oldBuf ? (await readCellFormats(oldBuf, await sheetLayout(oldBuf, where, onYield), rows, onYield)).own : new Map<number, number>();
      const buf = cache.get(entry.name) ?? (await readEntry(zip, entry, onYield));
      const L = await sheetLayout(buf, where, onYield);
      const after = await readCellFormats(buf, L, rows, onYield);
      const colStyle = columnStyles(buf, L);
      const names = new Map<number, string>();
      let lineChanges = 0;
      const nameOf = (r: number, c: number): string => names.get(r * MAX_COLS + c) ?? (before.has(r * MAX_COLS + c) ? `xf ${before.get(r * MAX_COLS + c)}` : `new ${r},${c} ${lineChanges}`);
      for (const op of own) {
        if (op.kind !== 'cells') {
          lineChanges++; // a cell that is not in the file has another format from here on
          continue;
        }
        const lines = new Map<CellEdges, string>();
        for (const [, , { edges }] of op.cells) if (edges && !lines.has(edges)) lines.set(edges, JSON.stringify(Object.entries(edges).map(([line, [r, c, from]]) => [line, nameOf(r, c), from]).sort()));
        for (const [r, c, patch] of op.cells) {
          if (!copiesFormat(patch) && !(patch.style?.length && rows.get(r)?.has(c))) continue;
          let name = patch.styleFrom === 'default' ? 'xf 0' : patch.styleFrom ? nameOf(patch.styleFrom[0], patch.styleFrom[1]) : nameOf(r, c);
          if (patch.style?.length) name = `[${name}] ${JSON.stringify(patch.style)}`;
          if (patch.edges) name = `[${name}] ${lines.get(patch.edges)}`;
          names.set(r * MAX_COLS + c, name);
        }
      }
      const byName = new Map<string, number>();
      for (const key of targets) {
        const r = Math.floor(key / MAX_COLS);
        const c = key % MAX_COLS;
        const name = names.get(key) as string;
        const tag = after.tags.get(r);
        const got = after.own.get(key) ?? (tag === undefined ? undefined : rowFormatOf(parseXmlAttrs(tag))) ?? colStyle(c);
        const want = /^xf \d+$/.test(name) ? Number(name.slice(3)) : (byName.get(name) ?? got);
        byName.set(name, got);
        if (got !== want) throw new SaveVerifyError('V3', `${where}: ${indexToCol(c)}${r + 1} has the cell format ${got}, expected ${want}`);
      }
    }
  } catch (err) {
    if (err instanceof PatchError || err instanceof ZipError) throw new SaveVerifyError('V3', saveErrorText(err));
    throw err;
  }
}

/** V3: every expected cell is in the new sheet XML with the expected value / formula / style index. */
async function verifyReadBack(zip: ZipPackage, expect: readonly CellExpectation[], cache: ReadonlyMap<string, Buffer>, onYield?: SaveYieldHook): Promise<void> {
  if (!expect.length) return;
  let pkg: XlsxPackage;
  try {
    pkg = await openXlsxPackage(zip, onYield);
  } catch (err) {
    if (err instanceof PatchError || err instanceof ZipError) throw new SaveVerifyError('V3', saveErrorText(err));
    throw err;
  }
  let sstText: string | undefined;
  if (pkg.sstPath) sstText = cache.get(pkg.sstPath)?.toString('utf8') ?? (await readPartText(zip, pkg.sstPath, onYield));
  const sstAt = sharedStringReader(sstText, 'sharedStrings');
  await sstAt.prepare(onYield).catch((err: unknown) => {
    // A table that cannot be split is reported by the first cell that needs it (same text as before).
    if (err instanceof SaveVerifyError || err instanceof PatchError) return;
    throw err;
  });
  const bySheet = new Map<number, CellExpectation[]>();
  for (const e of expect) {
    const list = bySheet.get(e.sheet);
    if (list) list.push(e);
    else bySheet.set(e.sheet, [e]);
  }
  for (const [sheetId, list] of bySheet) {
    let sheet: XlsxSheetRef & { part: string };
    let L: SheetXmlLayout;
    let buf: Buffer;
    const wanted = new Map<number, Map<number, string>>();
    for (const e of list) wanted.set(e.r, new Map());
    try {
      sheet = worksheetOf(pkg, sheetId);
      const entry = zip.get(sheet.part);
      if (!entry) throw new PatchError(`the part of sheet ${sheetId} is missing`);
      buf = cache.get(entry.name) ?? (await readEntry(zip, entry, onYield));
      const memo = sheetRowsMemo.get(buf);
      L = memo ? { ...memo.L, where: `the sheet "${sheetLabel(sheet)}"` } : await sheetLayout(buf, `the sheet "${sheetLabel(sheet)}"`, onYield);
      let last = -1;
      for (const r of wanted.keys()) last = Math.max(last, r);
      const step = saveSlicer(onYield, SAVE_YIELD_ROWS);
      for (let pos = L.sdOpenEnd, i = 0; !L.sdSelfClosing; i++) {
        let row: RowSpan;
        if (memo) {
          if (i >= memo.rows.length) break;
          row = memo.rows[i];
        } else {
          const rs = findStartTag(buf, L.rowTag, pos, L.sdClose);
          if (rs < 0) break;
          row = readRowAt(buf, L, rs);
        }
        const cells = wanted.get(row.r);
        if (cells && !row.selfClosing) {
          const text = decodeRowText(buf, row, L.where);
          const body = text.slice(row.tag.length, text.lastIndexOf(`</${L.P}row>`));
          for (const span of parseRowCells(body, L.P, row.r, L.where)) cells.set(span.c, body.slice(span.start, span.end));
        }
        if (row.r >= last) break;
        pos = row.end;
        const pause = step();
        if (pause) await pause;
      }
    } catch (err) {
      if (err instanceof PatchError || err instanceof ZipError) throw new SaveVerifyError('V3', saveErrorText(err));
      throw err;
    }
    const checkStep = saveSlicer(onYield, 2000);
    for (const e of list) {
      const pause = checkStep();
      if (pause) await pause;
      const where = `${sheetLabel(sheet)}!${indexToCol(e.c)}${e.r + 1}`;
      const xml = wanted.get(e.r)?.get(e.c);
      const got: SavedCell = xml === undefined ? { s: 0 } : readSavedCell(xml, L.P, where, sstAt);
      if (e.styleIndex !== undefined && got.s !== e.styleIndex) {
        throw new SaveVerifyError('V3', `${where} has style ${got.s}, expected ${e.styleIndex}`);
      }
      if (e.value === undefined && e.formula === undefined) continue;
      // A shared-formula clone has no formula text of its own: only a cached-value patch can leave it in place (its <f>
      // bytes are kept); the expanded formula is compared by V4.
      const formulaOk = got.sharedClone ? e.formula !== undefined : (got.formula ?? undefined) === e.formula;
      if (!formulaOk) {
        throw new SaveVerifyError('V3', `${where} has the formula ${JSON.stringify(got.formula ?? null)}, expected ${JSON.stringify(e.formula ?? null)}`);
      }
      if (e.value !== undefined && !sameFileValue(got.value, e.value)) {
        throw new SaveVerifyError('V3', `${where} holds ${fileValueText(got.value ?? null)}, expected ${fileValueText(e.value)}`);
      }
    }
  }
}

/** (0.2.2 S3b) One cell as V3s compares it: style, type + value text, formula (shared clones expanded). */
interface ReplayCell {
  s: number;
  t: string;
  v?: string;
  f?: string;
  /** The style is not known from the ops (a new cell takes its row / column style, a style delta derives a new xf). */
  anyStyle?: boolean;
}

interface ReplayRule {
  sqref: string;
  formulas: string[];
}

/** A worksheet as V3s replays it: cells and every reference site the structural ops move. */
interface ReplaySheet {
  id: number;
  name: string;
  state: string;
  cells: Map<number, ReplayCell>;
  merges: string[];
  cf: ReplayRule[];
  dv: ReplayRule[];
  links: { ref: string; location?: string }[];
  notes: string[];
  /** Row start-tag attributes without r / spans (rows that have any), by row. */
  rows: Map<number, string>;
  /** <col> ranges (1-based) with their other attributes. */
  cols: { min: number; max: number; attrs: string }[];
  sheetPr: string;
  /** Head and tail elements no op changes (REPLAY_OWN_ELEMENTS excluded), in file order. */
  other: string[];
  anchors: DrawingAnchor[];
  /** Parts of the model the journal changes in ways the replay does not model (rowProps, colProps, tabColor, a new sheet). */
  skip: Set<'rows' | 'cols' | 'sheetPr' | 'all'>;
}

/** Head / tail elements the ops rewrite and V3s models on their own (or that only hold view state): not in ReplaySheet.other. */
const REPLAY_OWN_ELEMENTS: ReadonlySet<string> = new Set([
  'sheetPr', 'dimension', 'sheetViews', 'cols', 'mergeCells', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'ignoredErrors',
  'protectedRanges', 'autoFilter',
]);

/** Normalized attributes of a start tag without `drop` (order-free, for comparison). */
function replayAttrs(tag: string, drop: readonly string[]): string {
  return [...parseXmlAttrs(tag)].filter(([k]) => !drop.includes(k)).map(([k, v]) => `${k}=${v.value}`).sort().join(' ');
}

/** The anchors of a drawing part (twoCellAnchor / oneCellAnchor / absoluteAnchor) in file order. */
function replayAnchors(text: string, where: string): DrawingAnchor[] {
  const out: DrawingAnchor[] = [];
  for (const m of text.matchAll(/<((?:[\w.-]+:)?)(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b([^>]*)>([\s\S]*?)<\/\1\2>/g)) {
    const X = regexEscape(m[1]);
    const end = (local: string): AnchorEnd | undefined => {
      const body = new RegExp(`<${X}${local}>([\\s\\S]*?)</${X}${local}>`).exec(m[4])?.[1];
      if (body === undefined) return undefined;
      const n = (name: string): number => Number(new RegExp(`<${X}${name}>\\s*(-?\\d+)\\s*</${X}${name}>`).exec(body)?.[1] ?? NaN);
      const e = { r: n('row'), c: n('col'), rOff: n('rowOff'), cOff: n('colOff') };
      if (Object.values(e).some((v) => !Number.isInteger(v))) throw new PatchError(`${where} has a drawing anchor that is not valid`);
      return e;
    };
    const editAs = /\seditAs\s*=\s*["'](\w+)["']/.exec(m[3])?.[1] as DrawingAnchor['editAs'] | undefined;
    out.push({ kind: m[2] === 'twoCellAnchor' ? 'twoCell' : m[2] === 'oneCellAnchor' ? 'oneCell' : 'absolute', editAs, from: end('from'), to: end('to') });
  }
  return out;
}

interface ReplayBook {
  sheets: ReplaySheet[];
  /** Defined names: `local` = the sheet id of a local name. */
  names: { name: string; local?: number; text: string }[];
}

/** Reads a package into the V3s model (`cache`: rewritten parts already unpacked). */
async function readReplayBook(zip: ZipPackage, pkg: XlsxPackage, cache: ReadonlyMap<string, Buffer>, onYield?: SaveYieldHook): Promise<ReplayBook> {
  const read = async (name: string): Promise<Buffer | undefined> => {
    const entry = zip.get(name);
    return entry ? cache.get(entry.name) ?? (await readEntry(zip, entry, onYield)) : undefined;
  };
  let sstText: string | undefined;
  if (pkg.sstPath) sstText = (await read(pkg.sstPath))?.toString('utf8');
  const sst = sharedStringReader(sstText, 'sharedStrings');
  await sst.prepare(onYield);
  const states = workbookSheetList(pkg.wbXml, pkg.wbPath);
  const book: ReplayBook = { sheets: [], names: [] };
  for (let i = 0; i < pkg.sheets.length; i++) {
    const ref = pkg.sheets[i];
    if (!WORKSHEET_REL_RE.test(ref.type)) continue;
    const where = `the sheet "${sheetLabel(ref)}"`;
    const buf = ref.part ? await read(ref.part) : undefined;
    if (!buf || !ref.part) throw new PatchError(`the part of ${where} is missing`);
    const L = await sheetLayout(buf, where, onYield);
    const P = L.P;
    const sheet: ReplaySheet = {
      id: ref.sheetId, name: ref.name, state: states[i]?.state ?? 'visible', cells: new Map(), merges: [], cf: [], dv: [], links: [], notes: [],
      rows: new Map(), cols: [], sheetPr: '', other: [], anchors: [], skip: new Set(),
    };
    const masters = new Map<string, { r: number; c: number; text: string }>();
    const clones: { si: string; key: number; r: number; c: number }[] = [];
    await forEachSheetRow(buf, L, { onYield }, (row, text) => {
      const rowAttrs = replayAttrs(row.tag, ['r', 'spans']);
      if (rowAttrs) sheet.rows.set(row.r, rowAttrs);
      for (const cell of rowCells(text, row, P, where)) {
        const at = cellWhere(ref.name, row.r, cell.c);
        const saved = readSavedCell(cell.xml, P, at, sst);
        const attrs = parseXmlAttrs(cell.xml.slice(0, startTagEnd(cell.xml) + 1));
        const t = xmlAttrText(attrs, 't') ?? 'n';
        const out: ReplayCell = { s: saved.s, t: t === 'inlineStr' ? 's' : t };
        if (saved.value) out.v = saved.value.t === 'n' ? (Number.isNaN(saved.value.v) ? '' : String(saved.value.v)) : String(saved.value.v);
        const f = cell.xml.includes(`<${P}f`) ? cellFormulaOf(cell.xml, P, at) : undefined;
        const key = row.r * MAX_COLS + cell.c;
        if (f) {
          const ft = xmlAttrText(f.attrs, 't');
          if (ft === 'shared') {
            const si = xmlAttrText(f.attrs, 'si') ?? '';
            if (f.attrs.has('ref')) masters.set(si, { r: row.r, c: cell.c, text: f.text });
            else clones.push({ si, key, r: row.r, c: cell.c });
            out.f = f.text;
          } else {
            out.f = f.text;
          }
        }
        sheet.cells.set(key, out);
      }
    });
    for (const clone of clones) {
      const m = masters.get(clone.si);
      const res = m ? fxTranslate(m.text, clone.r - m.r, clone.c - m.c) : undefined;
      const cell = sheet.cells.get(clone.key) as ReplayCell;
      cell.f = !res || isShiftBlock(res) ? '#UNREADABLE' : res.text;
    }
    editTopElements(partSliceText(buf, 0, L.sdOpen, where), P, true, where, (local, xml) => {
      if (local === 'sheetPr') sheet.sheetPr = xml;
      else if (local === 'cols') {
        for (const m of xml.matchAll(new RegExp(`<${regexEscape(P)}col(?=[\\s/>])[^>]*>`, 'g'))) {
          const a = parseXmlAttrs(m[0]);
          sheet.cols.push({ min: Number(xmlAttrText(a, 'min')), max: Number(xmlAttrText(a, 'max')), attrs: replayAttrs(m[0], ['min', 'max']) });
        }
      } else if (!REPLAY_OWN_ELEMENTS.has(local)) sheet.other.push(xml);
      return undefined;
    });
    const tail = partSliceText(buf, sheetTailStart(L), buf.length, where);
    editTopElements(tail, P, false, where, (local, xml) => {
      if (!REPLAY_OWN_ELEMENTS.has(local)) sheet.other.push(xml);
      if (local === 'mergeCells') {
        for (const m of xml.matchAll(new RegExp(`<${regexEscape(P)}mergeCell\\b[^>]*>`, 'g'))) sheet.merges.push(xmlAttrText(parseXmlAttrs(m[0]), 'ref') ?? '');
      } else if (local === 'conditionalFormatting' || local === 'dataValidations') {
        const list = local === 'conditionalFormatting' ? [xml] : [...xml.matchAll(new RegExp(`<${regexEscape(P)}dataValidation\\b[\\s\\S]*?(?:/>|</${regexEscape(P)}dataValidation>)`, 'g'))].map((m) => m[0]);
        for (const el of list) {
          const formulas: string[] = [];
          mapFormulaElements(el, P, local === 'conditionalFormatting' ? ['formula'] : ['formula1', 'formula2'], (text) => {
            formulas.push(text);
            return text;
          });
          for (const m of el.matchAll(new RegExp(`<${regexEscape(P)}cfvo\\b[^>]*>`, 'g'))) {
            const a = parseXmlAttrs(m[0]);
            if (xmlAttrText(a, 'type') === 'formula') formulas.push(xmlAttrText(a, 'val') ?? '');
          }
          const rule = { sqref: xmlAttrText(parseXmlAttrs(el.slice(0, startTagEnd(el) + 1)), 'sqref') ?? '', formulas };
          (local === 'conditionalFormatting' ? sheet.cf : sheet.dv).push(rule);
        }
      } else if (local === 'hyperlinks') {
        for (const m of xml.matchAll(new RegExp(`<${regexEscape(P)}hyperlink\\b[^>]*>`, 'g'))) {
          const a = parseXmlAttrs(m[0]);
          sheet.links.push({ ref: xmlAttrText(a, 'ref') ?? '', location: xmlAttrText(a, 'location') });
        }
      }
      return undefined;
    });
    const relsPath = entryNameOf(zip, relsPartOf(ref.part));
    const relsBuf = relsPath ? await read(relsPath) : undefined;
    for (const rel of relsBuf ? parseRels(relsBuf.toString('utf8')) : []) {
      if (rel.external || !/\/(comments|drawing)$/.test(rel.type)) continue;
      const text = (await read(resolvePartTarget(ref.part, rel.target)))?.toString('utf8') ?? '';
      if (/\/drawing$/.test(rel.type)) {
        sheet.anchors.push(...replayAnchors(text, `${where} (drawing)`));
        continue;
      }
      for (const m of text.matchAll(/<(?:[\w.-]+:)?comment\b[^>]*>/g)) sheet.notes.push(xmlAttrText(parseXmlAttrs(m[0]), 'ref') ?? '');
    }
    book.sheets.push(sheet);
    await saveYield(onYield);
  }
  for (const n of definedNamesOf(pkg.wbXml, pkg.wbPath)) {
    const local = n.local === undefined ? undefined : pkg.sheets[n.local]?.sheetId ?? -1;
    book.names.push({ name: n.name, local, text: xmlUnescape(pkg.wbXml.slice(n.textStart, n.textEnd)) });
  }
  return book;
}

function replayFail(why: string): never {
  throw new SaveVerifyError('V3', why);
}

/** A cell after a cell patch (V3s replay of a 'cells' op). */
function replayCellPatch(cell: ReplayCell | undefined, patch: CellPatch, from?: ReplayCell): ReplayCell | undefined {
  const out: ReplayCell = cell ? { ...cell } : { s: 0, t: 'n', anyStyle: true };
  if (patch.styleFrom !== undefined) {
    // Clear Formats: cell format 0. A copy: the format of its source (not known when that cell is not in the file).
    out.s = patch.styleFrom === 'default' ? 0 : (from?.s ?? 0);
    if (patch.styleFrom === 'default' || (from && !from.anyStyle)) delete out.anyStyle;
    else out.anyStyle = true;
  }
  if (patch.edges) out.anyStyle = true;
  if (patch.style?.length) out.anyStyle = true;
  const put = (value: FileValue | null | undefined, cached: boolean): void => {
    delete out.v;
    out.t = 'n';
    if (!value) return;
    out.t = value.t === 's' ? (cached ? 'str' : 's') : value.t;
    out.v = value.t === 'b' ? (value.v ? 'true' : 'false') : String(value.v);
  };
  if (patch.formula !== undefined) {
    out.f = patch.formula;
    put(patch.cached, true);
  } else if (patch.value !== undefined) {
    delete out.f;
    put(patch.value, false);
  } else if (patch.cached !== undefined) {
    put(patch.cached, true);
  }
  return out.v === undefined && out.f === undefined && !out.anyStyle && out.s === 0 ? undefined : out;
}

/** The V3s replay of one op on the model (every reference moves through the S1 shifter, independent of the XML patchers). */
function replayOp(book: ReplayBook, op: PackageOp): void {
  const byId = (id: number): ReplaySheet => book.sheets.find((s) => s.id === id) ?? replayFail(`the sheet with id ${id} is missing`);
  const ok = <T>(res: T | ShiftBlock, where: string): T => (isShiftBlock(res) ? replayFail(`${where}: ${SHIFT_BLOCK_TEXT[res.block]} (${res.detail})`) : res);
  const rules = (sheet: ReplaySheet, refOp: RefOp, moves: AxisOp | null): void => {
    for (const key of ['cf', 'dv'] as const) {
      const next: ReplayRule[] = [];
      for (const rule of sheet[key]) {
        const ranges = rule.sqref.split(/\s+/).filter(Boolean).map((p) => decodeRange(p) ?? replayFail(`${sheet.name}: a rule range is not valid`));
        const formulas = rule.formulas.map((f) => ok(shiftAnchoredFormula(f, ranges, refOp, sheet.name), sheet.name).text);
        const sqref = moves ? ok(shiftSqref(rule.sqref, moves), sheet.name) : rule.sqref;
        if (sqref !== '') next.push({ sqref, formulas });
      }
      sheet[key] = next;
    }
  };
  const formulas = (sheet: ReplaySheet, refOp: RefOp, moves: AxisOp | null, sortMap?: (r: number, c: number) => number): void => {
    const next = new Map<number, ReplayCell>();
    for (const [key, cell] of sheet.cells) {
      const r = Math.floor(key / MAX_COLS);
      const c = key % MAX_COLS;
      let p: { r: number; c: number } | null = { r, c };
      if (sortMap) p = { r: sortMap(r, c), c };
      else if (moves) p = ok(shiftPos(r, c, moves), cellWhere(sheet.name, r, c));
      if (!p) continue;
      let f = cell.f;
      if (f) {
        if (sortMap) f = p.r === r ? f : ok(fxTranslate(f, p.r - r, 0, { onlyUnprefixed: true }), cellWhere(sheet.name, r, c)).text;
        else f = ok(rewriteFormula(f, refOp, { sheet: sheet.name, r, c }), cellWhere(sheet.name, r, c)).text;
      }
      next.set(p.r * MAX_COLS + p.c, f === cell.f ? cell : { ...cell, f });
    }
    sheet.cells = next;
  };
  const names = (refOp: RefOp): void => {
    for (const n of book.names) {
      const local = n.local === undefined ? null : book.sheets.find((s) => s.id === n.local)?.name ?? null;
      n.text = ok(shiftName(n.text, refOp, local), `the defined name "${n.name}"`).text;
    }
  };
  switch (op.kind) {
    case 'cells': {
      const sheet = byId(op.sheet);
      for (const [r, c, patch] of op.cells) {
        const key = r * MAX_COLS + c;
        const from = Array.isArray(patch.styleFrom) ? sheet.cells.get(patch.styleFrom[0] * MAX_COLS + patch.styleFrom[1]) : undefined;
        const cell = replayCellPatch(sheet.cells.get(key), patch, from);
        if (cell) sheet.cells.set(key, cell);
        else sheet.cells.delete(key);
      }
      return;
    }
    case 'merge':
    case 'unmerge': {
      const sheet = byId(op.sheet);
      const ref = a1Range(op.range);
      if (op.kind === 'unmerge') {
        sheet.merges = sheet.merges.filter((m) => m !== ref);
        return;
      }
      sheet.merges.push(ref);
      const g = op.range;
      for (const [key, cell] of sheet.cells) {
        const r = Math.floor(key / MAX_COLS);
        const c = key % MAX_COLS;
        if (r < g.r0 || r > g.r1 || c < g.c0 || c > g.c1 || (r === g.r0 && c === g.c0) || (cell.v === undefined && cell.f === undefined)) continue;
        const next = replayCellPatch(cell, { value: null });
        if (next) sheet.cells.set(key, next);
        else sheet.cells.delete(key);
      }
      return;
    }
    case 'insertRows':
    case 'deleteRows':
    case 'insertCols':
    case 'deleteCols': {
      const target = byId(op.sheet);
      const axis = axisOpOf(op, target.name);
      const refOp: RefOp = { kind: 'axis', ...axis };
      for (const sheet of book.sheets) {
        const moves = sheet === target ? axis : null;
        formulas(sheet, refOp, moves);
        rules(sheet, refOp, moves);
        if (!moves) continue;
        sheet.merges = sheet.merges.flatMap((m) => {
          const n = ok(shiftMerge(decodeRange(m) ?? replayFail(`${sheet.name}: merged cells ${m}`), moves), sheet.name);
          return n ? [a1Range(n)] : [];
        });
        sheet.links = sheet.links.flatMap((l) => {
          const n = ok(shiftRange(decodeRange(l.ref) ?? replayFail(`${sheet.name}: hyperlink ${l.ref}`), moves), sheet.name);
          return n ? [{ ...l, ref: a1Range(n) }] : [];
        });
        sheet.notes = sheet.notes.map((ref) => {
          const p = decodeCell(ref) ?? replayFail(`${sheet.name}: note ${ref}`);
          const n = ok(shiftPos(p.r, p.c, moves), sheet.name) ?? replayFail(`${sheet.name}: the note ${ref} would be deleted`);
          return a1Cell(n);
        });
        if (moves.axis === 'row') {
          const rows = new Map<number, string>();
          for (const [r, attrs] of sheet.rows) {
            const n = ok(shiftPos(r, 0, moves), sheet.name);
            if (n) rows.set(n.r, attrs);
          }
          sheet.rows = rows;
        } else {
          sheet.cols = sheet.cols.flatMap((col) => {
            let s = shiftInterval(col.min - 1, col.max - 1, moves, MAX_COLS, true);
            if (s === 'offSheet') {
              const lo = col.min - 1 >= moves.at ? col.min - 1 + moves.count : col.min - 1;
              if (lo > MAX_COLS - 1) return [];
              s = { a: lo, b: MAX_COLS - 1 };
            }
            return s === 'deleted' ? [] : [{ ...col, min: s.a + 1, max: s.b + 1 }];
          });
        }
        sheet.anchors = sheet.anchors.map((a) => ok(shiftAnchor(a, moves), `${sheet.name} (drawing)`));
      }
      names(refOp);
      return;
    }
    case 'sort': {
      const sheet = byId(op.sheet);
      const g = op.range;
      const inverse = checkSortOp(op, sheet.name);
      const map = (r: number, c: number): number => (r >= g.r0 && r <= g.r1 && c >= g.c0 && c <= g.c1 ? g.r0 + inverse[r - g.r0] : r);
      for (let r = g.r0; r <= g.r1; r++) {
        if (inverse[r - g.r0] !== r - g.r0 && replayRowHidden(sheet, r)) replayFail(`${sheet.name}: the sort moves the hidden row ${r + 1}`);
      }
      formulas(sheet, { kind: 'rename', from: '', to: '' }, null, map);
      sheet.links = sheet.links.map((l) => {
        const h = decodeRange(l.ref);
        if (!h || !rangesOverlap(h, g)) return l;
        const R = map(h.r0, h.c0);
        return { ...l, ref: a1Range({ ...h, r0: R, r1: R }) };
      });
      sheet.notes = sheet.notes.map((ref) => {
        const p = decodeCell(ref);
        return p ? a1Cell({ r: map(p.r, p.c), c: p.c }) : ref;
      });
      return;
    }
    case 'sheetRename': {
      const sheet = byId(op.sheet);
      if (sheet.name === op.name) return;
      const refOp: RefOp = { kind: 'rename', from: sheet.name, to: op.name };
      for (const s of book.sheets) {
        formulas(s, refOp, null);
        rules(s, refOp, null);
      }
      names(refOp);
      sheet.name = op.name;
      return;
    }
    case 'sheetDelete': {
      const sheet = byId(op.sheet);
      book.sheets = book.sheets.filter((s) => s !== sheet);
      book.names = book.names.filter((n) => n.local !== sheet.id);
      return;
    }
    case 'sheetDuplicate': {
      const src = byId(op.sheet);
      const order = book.sheets.map((s) => s.name);
      const global = book.names.find((n) => n.local === undefined && nameRefersToSheet(n.text, src.name, order));
      if (global) replayFail(`the defined name "${global.name}" refers to the duplicated sheet "${src.name}"`);
      const copy: ReplaySheet = {
        ...src, id: op.newSheet, name: op.name, state: 'visible', cells: new Map(src.cells), merges: [...src.merges], cf: src.cf.map((x) => ({ ...x })),
        dv: src.dv.map((x) => ({ ...x })), links: [...src.links], notes: [...src.notes], rows: new Map(src.rows), cols: [...src.cols], other: [...src.other],
        anchors: [...src.anchors], skip: new Set(src.skip),
      };
      book.sheets.splice(op.index, 0, copy);
      return;
    }
    case 'sheetAdd':
      book.sheets.splice(op.index, 0, {
        id: op.sheet, name: op.name, state: 'visible', cells: new Map(), merges: [], cf: [], dv: [], links: [], notes: [],
        rows: new Map(), cols: [], sheetPr: '', other: [], anchors: [], skip: new Set(['all']),
      });
      return;
    case 'sheetMove': {
      const sheet = byId(op.sheet);
      book.sheets.splice(book.sheets.indexOf(sheet), 1);
      book.sheets.splice(op.index, 0, sheet);
      return;
    }
    case 'sheetState':
      byId(op.sheet).state = op.state;
      return;
    case 'rowProps':
      byId(op.sheet).skip.add('rows');
      return;
    case 'colProps':
      byId(op.sheet).skip.add('cols');
      return;
    case 'tabColor':
      byId(op.sheet).skip.add('sheetPr');
      return;
    default:
      return;
  }
}

/** Is row r hidden in the model (hidden="1", or every row without its own height on a zeroHeight sheet)? */
function replayRowHidden(sheet: ReplaySheet, r: number): boolean {
  const attrs = sheet.rows.get(r) ?? '';
  if (/(?:^| )hidden=(?:1|true)(?: |$)/.test(attrs)) return true;
  return sheet.other.some((x) => /^<(?:[\w.-]+:)?sheetFormatPr\b[^>]*\szeroHeight\s*=\s*["'](?:1|true)["']/.test(x));
}

function sameReplayCell(e: ReplayCell | undefined, a: ReplayCell | undefined): boolean {
  const x = e ?? { s: 0, t: 'n' };
  const y = a ?? { s: 0, t: 'n' };
  if ((x.f ?? '') !== (y.f ?? '') || (x.v ?? null) !== (y.v ?? null)) return false;
  if (x.v !== undefined && x.t !== y.t) return false;
  return !!x.anyStyle || x.s === y.s;
}

/**
 * V3s (0.2.2 S3b): the journal is replayed on a model of the ORIGINAL file (cells, formulas with shared clones expanded,
 * merges, CF, DV, hyperlinks, notes, defined names, sheet list) with the S1 functions alone, and compared with the
 * same model read from the NEW file. The XML patchers (row re-emission, shared groups, splicing) are not used, so
 * a wrong byte anywhere in a moved value, a rewritten formula or a moved site is caught. `added`: the parts that are
 * new in the file; they must be exactly the parts of the sheets the journal adds.
 */
async function verifyReplay(
  baseZip: ZipPackage,
  basePkg: XlsxPackage,
  zip: ZipPackage,
  ops: readonly PackageOp[],
  cache: ReadonlyMap<string, Buffer>,
  added: readonly string[],
  onYield?: SaveYieldHook,
): Promise<void> {
  try {
    const expected = await readReplayBook(baseZip, basePkg, new Map(), onYield);
    const baseIds = new Set(expected.sheets.map((s) => s.id));
    for (const op of ops) {
      replayOp(expected, op);
      await saveYield(onYield);
    }
    const pkg = await openXlsxPackage(zip, onYield);
    const actual = await readReplayBook(zip, pkg, cache, onYield);
    const list = (b: ReplayBook): string => JSON.stringify(b.sheets.map((s) => [s.id, s.name, s.state]));
    if (list(expected) !== list(actual)) replayFail(`${pkg.wbPath}: the sheets are not the expected ones (${list(actual)}, expected ${list(expected)})`);
    const newParts = expected.sheets.filter((s) => !baseIds.has(s.id)).map((s) => worksheetOf(pkg, s.id).part.toLowerCase()).sort();
    if (JSON.stringify(newParts) !== JSON.stringify(added.map((p) => p.toLowerCase()).sort())) replayFail('the new parts are not the parts of the new sheets');
    const names = (b: ReplayBook): string => JSON.stringify(b.names.map((n) => [n.name, n.local ?? null, n.text]).sort());
    if (names(expected) !== names(actual)) replayFail(`${pkg.wbPath}: the defined names are not the expected ones`);
    for (let i = 0; i < expected.sheets.length; i++) {
      const e = expected.sheets[i];
      const a = actual.sheets[i];
      const where = `the sheet "${e.name}"`;
      for (const key of new Set([...e.cells.keys(), ...a.cells.keys()])) {
        if (!sameReplayCell(e.cells.get(key), a.cells.get(key))) {
          const at = cellWhere(e.name, Math.floor(key / MAX_COLS), key % MAX_COLS);
          replayFail(`${at} is ${JSON.stringify(a.cells.get(key) ?? null)}, expected ${JSON.stringify(e.cells.get(key) ?? null)}`);
        }
      }
      const sorted = (x: string[]): string => JSON.stringify([...x].sort());
      if (sorted(e.merges) !== sorted(a.merges)) replayFail(`${where}: the merged cells are not the expected ones`);
      if (JSON.stringify(e.cf) !== JSON.stringify(a.cf)) replayFail(`${where}: the conditional formats are not the expected ones`);
      if (JSON.stringify(e.dv) !== JSON.stringify(a.dv)) replayFail(`${where}: the data validations are not the expected ones`);
      if (sorted(e.links.map((l) => JSON.stringify(l))) !== sorted(a.links.map((l) => JSON.stringify(l)))) replayFail(`${where}: the hyperlinks are not the expected ones`);
      if (sorted(e.notes) !== sorted(a.notes)) replayFail(`${where}: the notes are not the expected ones`);
      if (!e.skip.has('all')) {
        if (!e.skip.has('rows')) {
          for (const r of new Set([...e.rows.keys(), ...a.rows.keys()])) {
            if (e.rows.get(r) !== a.rows.get(r)) replayFail(`${where}: row ${r + 1} has the attributes "${a.rows.get(r) ?? ''}", expected "${e.rows.get(r) ?? ''}"`);
          }
        }
        const cols = (x: ReplaySheet): string => JSON.stringify([...x.cols].sort((p, q) => p.min - q.min));
        if (!e.skip.has('cols') && cols(e) !== cols(a)) replayFail(`${where}: the column widths and formats (<cols>) are not the expected ones`);
        if (!e.skip.has('sheetPr') && e.sheetPr !== a.sheetPr) replayFail(`${where}: the sheet properties (<sheetPr>) changed`);
        if (JSON.stringify(e.other) !== JSON.stringify(a.other)) replayFail(`${where}: page setup or other sheet content changed`);
        if (JSON.stringify(e.anchors) !== JSON.stringify(a.anchors)) replayFail(`${where}: the drawing anchors are not the expected ones`);
      }
      await saveYield(onYield);
    }
  } catch (err) {
    if (err instanceof PatchError || err instanceof ZipError) throw new SaveVerifyError('V3', saveErrorText(err));
    throw err;
  }
}

/** Op kinds that change no tab selection: with only these, V1 knows which sheet parts a structural journal may change. */
const V1_NARROW_KINDS: ReadonlySet<string> = new Set([
  'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'sheetRename', 'cells', 'merge', 'unmerge', 'rowProps', 'colProps', 'tabColor',
]);

/**
 * V1 of a structural journal: the parts it may change and remove (the own parts of the base sheets it deletes). A sheet
 * an op names may change with its tables, notes and drawings. Another sheet (and its table) may change only when it can
 * hold a reference to another sheet ("!"); with sheet ops that move the tab selection every sheet may change. app.xml too.
 */
async function learnStructuralParts(zip: ZipPackage, pkg: XlsxPackage, ops: readonly PackageOp[], changed: Set<string>, removed: Set<string>, onYield?: SaveYieldHook): Promise<void> {
  const narrow = ops.every((op) => V1_NARROW_KINDS.has(op.kind));
  const named = new Set(ops.map((op) => (op as { sheet?: number }).sheet));
  const mayRefer = async (path: string): Promise<boolean> => {
    const entry = zip.get(path);
    return !!entry && (await readEntry(zip, entry, onYield)).includes(0x21);
  };
  for (const sheet of pkg.sheets) {
    if (!sheet.part || !WORKSHEET_REL_RE.test(sheet.type)) continue;
    const own = !narrow || named.has(sheet.sheetId);
    if (own || (await mayRefer(sheet.part))) changed.add(sheet.part.toLowerCase());
    const rels = entryNameOf(zip, relsPartOf(sheet.part));
    for (const rel of rels ? parseRels((await readPartText(zip, rels, onYield)) ?? '') : []) {
      if (rel.external || !/\/(table|comments|vmlDrawing|drawing)$/.test(rel.type)) continue;
      const target = entryNameOf(zip, resolvePartTarget(sheet.part, rel.target));
      if (target && (own || (/\/table$/.test(rel.type) && (await mayRefer(target))))) changed.add(target.toLowerCase());
    }
  }
  const app = await appPropsPath(zip, onYield);
  if (app) changed.add(app.toLowerCase());
  for (const op of ops) {
    if (op.kind !== 'sheetDelete') continue;
    const sheet = pkg.sheets.find((s) => s.sheetId === op.sheet);
    if (!sheet?.part || !zip.get(sheet.part)) continue;
    for (const p of await sheetOwnedParts(zip, sheet.part, onYield)) removed.add(p.toLowerCase());
  }
}

/** Two display styles with the same content (the order of their keys does not matter). */
function sameLook(a: CellStyle, b: CellStyle): boolean {
  const flat = (x: unknown): unknown =>
    x && typeof x === 'object' ? (Array.isArray(x) ? x.map(flat) : Object.entries(x).filter(([, v]) => v !== undefined).sort(([p], [q]) => (p < q ? -1 : 1)).map(([k, v]) => [k, flat(v)])) : x;
  return JSON.stringify(flat(a)) === JSON.stringify(flat(b));
}

/** V4: the new bytes load with the loader and every expected cell shows the expected value / formula (D-008). */
async function verifyDeep(bytes: Uint8Array, expect: readonly CellExpectation[]): Promise<void> {
  if (!expect.length) return;
  let model: WorkbookModel;
  try {
    model = workbookToModel(await loadWorkbook(bytes));
  } catch (err) {
    throw new SaveVerifyError('V4', `the saved file cannot be read back (${saveErrorText(err)})`);
  }
  const worksheets = model.workbook.worksheets;
  for (const e of expect) {
    const index = worksheets.findIndex((ws) => ws.id === e.sheet);
    const where = `${index >= 0 ? worksheets[index].name : `sheet ${e.sheet}`}!${indexToCol(e.c)}${e.r + 1}`;
    if (index < 0) throw new SaveVerifyError('V4', `${where}: the sheet is missing after reload`);
    if (e.look && !sameLook(e.look, model.lookOf(model.sheetOrder()[index], e.r, e.c))) {
      throw new SaveVerifyError('V4', `${where} does not have the expected cell format after reload`);
    }
    if (e.value === undefined && e.formula === undefined) continue;
    const cell = model.getRows(index, e.r, e.r + 1, e.c, e.c).rows.find((row) => row.r === e.r)?.cells.find((x) => x.c === e.c);
    // Cases where the loader shows something else for correct XML (V3 still checks the XML): not comparable here.
    if (cell?.link !== undefined) continue; // hyperlink cells: the loader drops the formula / shows the link text
    if (model.getMeta().sheets[index]?.merges.some((m) => e.r >= m.r0 && e.r <= m.r1 && e.c >= m.c0 && e.c <= m.c1 && !(e.r === m.r0 && e.c === m.c0))) continue; // merged non-anchor cell
    if (e.value && e.value.t === 'n' && cell?.t === 'e' && cell.v === '#VALUE!') continue; // a huge number in a date format
    if (e.value && e.value.t === 's' && e.value.v === '') continue; // an empty string value reads back as an empty cell
    const formula = e.formula === undefined ? undefined : displayFormula(e.formula);
    // The grid shows an array formula on every cell of its range; the file and the edit model have it on the first one.
    const arrayMember = formula === undefined && model.objectsOf(model.sheetOrder()[index]).arrays.some(({ range: g }) => e.r >= g.r0 && e.r <= g.r1 && e.c >= g.c0 && e.c <= g.c1 && !(e.r === g.r0 && e.c === g.c0));
    if (!arrayMember && (cell?.f || undefined) !== (formula || undefined)) {
      throw new SaveVerifyError('V4', `${where} shows the formula ${JSON.stringify(cell?.f ?? null)} after reload, expected ${JSON.stringify(formula ?? null)}`);
    }
    if (e.value === undefined) continue;
    const empty = !cell || cell.t === 'z' || (formula !== undefined && cell.t === 's' && cell.v === '');
    let same: boolean;
    if (e.value === null) {
      same = empty;
    } else if (e.value.t === 'n') {
      const v = cell?.v;
      same = typeof v === 'number' && (cell?.t === 'n' ? v === e.value.v : cell?.t === 'd' && Math.abs(v - e.value.v) <= 1e-8 * Math.max(1, Math.abs(v)));
    } else if (e.value.t === 's') {
      same = cell?.t === 's' && cell.v === e.value.v;
    } else {
      same = cell?.t === e.value.t && cell.v === e.value.v;
    }
    if (!same) {
      throw new SaveVerifyError('V4', `${where} shows ${cell ? `${cell.t}:${JSON.stringify(cell.v ?? null)}` : 'nothing'} after reload, expected ${fileValueText(e.value)}`);
    }
  }
}

/**
 * Checks the bytes buildXlsx made from `base` and `ops` before they are written (§4.2 step 4). Throws SaveVerifyError
 * (nothing may be written) when: V1 the zip does not parse, an entry is missing / added / reordered, an entry that
 * `ops` cannot change is not byte-identical, a rewritten entry does not inflate to its size + CRC, or a removed part
 * is still referenced; V2 a rewritten XML part is not well-formed (big cell-patched sheet parts: each patched row is
 * parsed and the rest must equal the base); V3 an expected cell is not in the new XML as expected; V4 (`o.deep`,
 * default: file ≤ 10 MB) the loader does not show the expected cells.
 */
export async function verifyXlsx(
  base: Uint8Array,
  bytes: Uint8Array,
  ops: readonly PackageOp[],
  expect: CellExpectation[],
  o?: { deep: boolean; onYield?: SaveYieldHook },
): Promise<void> {
  const deep = o?.deep ?? deepVerifyAllowed(bytes);
  if (!useSaveWorker(base)) return verifyXlsxHere(base, bytes, ops, expect, deep, o?.onYield);
  await runSaveWorker({ tag: SAVE_WORKER_TAG, kind: 'verify', base, bytes, ops, expect, deep }, o?.onYield, () => verifyXlsxHere(base, bytes, ops, expect, deep, o?.onYield));
}

/**
 * buildXlsx, then verifyXlsx of the result (same checks V1-V4), as ONE job: in one save worker when the file needs one, so
 * the big parts of `base` are unpacked once for both (two workers unpacked the 191 MB sheet of large.xlsx twice).
 * `onVerify` runs when the check starts. No ops, or ops that change nothing: `base` itself, not checked (nothing to write).
 */
export async function buildAndVerifyXlsx(
  base: Uint8Array,
  ops: readonly PackageOp[],
  expect: CellExpectation[],
  o: { deep: boolean; onYield?: SaveYieldHook; onVerify?: () => void },
): Promise<{ bytes: Uint8Array; report: SaveReport }> {
  if (!ops.length || !useSaveWorker(base)) return buildAndVerifyHere(base, ops, expect, o);
  const job: SaveJob = { tag: SAVE_WORKER_TAG, kind: 'buildVerify', base, ops, expect, deep: o.deep };
  const reply = await runSaveWorker(job, o.onYield, () => buildAndVerifyHere(base, ops, expect, o), o.onVerify);
  if (reply.here) return reply.here;
  if (!reply.report || (!reply.same && !reply.bytes)) throw new Error('the new file could not be built (no result)');
  return { bytes: reply.same ? base : (reply.bytes as Uint8Array), report: reply.report };
}

/** buildAndVerifyXlsx on the calling thread. */
function buildAndVerifyHere(
  base: Uint8Array,
  ops: readonly PackageOp[],
  expect: CellExpectation[],
  o: { deep: boolean; onYield?: SaveYieldHook; onVerify?: () => void },
): Promise<{ bytes: Uint8Array; report: SaveReport }> {
  return withInflatePins(async () => {
    const built = await buildXlsxHere(base, ops, { onYield: o.onYield });
    if (built.bytes !== base) {
      o.onVerify?.();
      await verifyXlsxHere(base, built.bytes, ops, expect, o.deep, o.onYield);
    }
    return built;
  });
}

// ----- save worker -----

/**
 * The script a worker thread loads to run buildXlsx and verifyXlsx: a bundle of this module (dist/sheetWorker.js, set
 * by the host). On the host thread they blocked it for seconds: V4 is an ExcelJS reload, and for large.xlsx the
 * garbage collection of the 191 MB parts they unpack and patch took 7-12 s in one piece. Unset = they run on the
 * calling thread (same code, same checks).
 */
export const saveWorker: { script?: string; onFallback?: (why: string) => void } = {};

/**
 * One worker at a time (Save All and hot-exit backups save many documents at once; each worker holds its own copies of the
 * file and its unpacked parts). A package below `minBytes` unpacked stays on the calling thread: a worker start costs
 * 0.3-0.8 s and a small file blocks nothing.
 */
export const saveWorkerTuning = { maxRunning: 1, minBytes: 4 << 20 };
/** Counters for tests. */
export const saveWorkerStats = { running: 0, peak: 0, started: 0 };
const saveWorkerWaiting: (() => void)[] = [];

function useSaveWorker(base: Uint8Array): boolean {
  if (!saveWorker.script) return false;
  if (base.length >= saveWorkerTuning.minBytes) return true;
  try {
    let unpacked = 0;
    for (const e of parseZip(base).entries) unpacked += e.usize;
    return unpacked >= saveWorkerTuning.minBytes;
  } catch {
    return false; // damaged: the calling thread reports it (V1 / ZipError)
  }
}

/** Waits for a worker slot; `onYield` keeps running while waiting (a cancel ends the wait). Returns the release. */
async function saveWorkerSlot(onYield?: SaveYieldHook): Promise<() => void> {
  if (saveWorkerStats.running < saveWorkerTuning.maxRunning) {
    saveWorkerStats.running++;
  } else {
    await new Promise<void>((resolve, reject) => {
      const turn = (): void => {
        clearInterval(timer);
        resolve();
      };
      const timer = setInterval(() => {
        try {
          onYield?.();
        } catch (err) {
          clearInterval(timer);
          saveWorkerWaiting.splice(saveWorkerWaiting.indexOf(turn), 1);
          reject(err);
        }
      }, SAVE_SLICE_MS);
      saveWorkerWaiting.push(turn); // the slot is handed over: `running` stays the same
    });
  }
  saveWorkerStats.peak = Math.max(saveWorkerStats.peak, saveWorkerStats.running);
  return () => {
    const next = saveWorkerWaiting.shift();
    if (next) next();
    else saveWorkerStats.running--;
  };
}

/** Marks the workerData of a save worker: this module is also part of the host bundle and must not act in other workers. */
const SAVE_WORKER_TAG = 'filestudio-save-xlsx';

type SaveJob = { tag: typeof SAVE_WORKER_TAG; base: Uint8Array; ops: readonly PackageOp[] } & (
  | { kind: 'build'; yieldEvery?: number }
  | { kind: 'verify'; bytes: Uint8Array; expect: CellExpectation[]; deep: boolean }
  | { kind: 'buildVerify'; expect: CellExpectation[]; deep: boolean }
);

type SaveReply =
  | { ready: true }
  | { phase: 'verify' }
  | { ok: true; same?: boolean; bytes?: Uint8Array; report?: SaveReport }
  | { ok: false; step?: SaveVerifyError['step']; text: string; name?: string; stack?: string };
type SaveOk = Extract<SaveReply, { ok: true }>;

/** A copy in shared memory: passing it to a worker copies nothing more (a structured clone of 2 x 44 MB blocked ~300 ms). */
function sharedCopy(data: Uint8Array): Uint8Array {
  const out = new Uint8Array(new SharedArrayBuffer(data.length));
  out.set(data);
  return out;
}

/**
 * Runs one job in a new worker (after its turn, see saveWorkerSlot). `onYield` runs every SAVE_SLICE_MS and may throw to
 * cancel (the worker is stopped). A worker that fails before it reports ready (missing or broken script) runs the job
 * on this thread once (`here`, logged through saveWorker.onFallback); one that fails later fails closed.
 */
async function runSaveWorker<T>(job: SaveJob, onYield: SaveYieldHook | undefined, here: () => Promise<T>, onVerify?: () => void): Promise<SaveOk & { here?: T }> {
  const release = await saveWorkerSlot(onYield);
  let worker: Worker | undefined;
  let timer: ReturnType<typeof setInterval> | undefined;
  let ready = false;
  let checking = job.kind === 'verify'; // a buildVerify job checks after its {phase: 'verify'} message
  // Fail closed: a worker that fails or stops without an answer is a failed build / check (nothing is written).
  const failed = (why: string): Error =>
    checking ? new SaveVerifyError('V1', `the new file could not be checked (${why})`) : new Error(`the new file could not be built (${why})`);
  try {
    // Shared memory copies, made only when it is this job's turn (a queued job holds no copy).
    const shared: SaveJob = job.kind === 'verify' ? { ...job, base: sharedCopy(job.base), bytes: sharedCopy(job.bytes) } : { ...job, base: sharedCopy(job.base) };
    const w = new Worker(saveWorker.script as string, { workerData: shared });
    worker = w;
    saveWorkerStats.started++;
    const answer = await new Promise<SaveOk | { notStarted: string }>((resolve, reject) => {
      timer = setInterval(() => {
        try {
          onYield?.();
        } catch (err) {
          reject(err);
        }
      }, SAVE_SLICE_MS);
      w.on('message', (reply: SaveReply) => {
        if ('ready' in reply) ready = true;
        else if ('phase' in reply) {
          checking = true;
          onVerify?.();
        } else if (reply.ok) resolve(reply);
        else reject(saveWorkerError(reply));
      });
      w.once('error', (err) => (ready ? reject(failed(saveErrorText(err))) : resolve({ notStarted: saveErrorText(err) })));
      w.once('exit', (code) => (ready ? reject(failed(`exit code ${code}`)) : resolve({ notStarted: `exit code ${code}` })));
    });
    if (!('notStarted' in answer)) return answer;
    clearInterval(timer);
    saveWorker.onFallback?.(answer.notStarted);
    return { ok: true, here: await here() };
  } finally {
    clearInterval(timer);
    void worker?.terminate();
    release();
  }
}

/** The error a worker reported, with its class (by name) and the worker's stack. */
function saveWorkerError(reply: Extract<SaveReply, { ok: false }>): Error {
  const classes: Record<string, new (message: string) => Error> = { PatchError, ZipError, LazyLimitError };
  const Cls = reply.name ? classes[reply.name] : undefined;
  const err = reply.step ? new SaveVerifyError(reply.step, reply.text) : Cls ? new Cls(reply.text) : new Error(reply.text);
  if (reply.stack) err.stack = `${err.stack}\n-- in the save worker:\n${reply.stack}`;
  return err;
}

async function saveWorkerMain(job: SaveJob): Promise<void> {
  parentPort?.postMessage({ ready: true } satisfies SaveReply);
  try {
    if (job.kind === 'verify') {
      await verifyXlsxHere(job.base, job.bytes, job.ops, job.expect, job.deep);
      parentPort?.postMessage({ ok: true } satisfies SaveReply);
      return;
    }
    const built =
      job.kind === 'build'
        ? await buildXlsxHere(job.base, job.ops, { yieldEvery: job.yieldEvery })
        : await buildAndVerifyHere(job.base, job.ops, job.expect, { deep: job.deep, onVerify: () => parentPort?.postMessage({ phase: 'verify' } satisfies SaveReply) });
    if (built.bytes === job.base) {
      parentPort?.postMessage({ ok: true, same: true, report: built.report } satisfies SaveReply);
      return;
    }
    // An exact-size copy of its own, moved (not copied) to the host.
    const bytes = new Uint8Array(built.bytes);
    parentPort?.postMessage({ ok: true, bytes, report: built.report } satisfies SaveReply, [bytes.buffer]);
  } catch (err) {
    parentPort?.postMessage(
      (err instanceof SaveVerifyError
        ? { ok: false, step: err.step, text: err.message.slice(err.step.length + 2), stack: err.stack }
        : { ok: false, text: saveErrorText(err), name: err instanceof Error ? err.name : undefined, stack: err instanceof Error ? err.stack : undefined }) satisfies SaveReply,
    );
  }
}

if (!isMainThread && (workerData as { tag?: unknown } | null)?.tag === SAVE_WORKER_TAG) {
  // setImmediate: the whole module (constants defined further down) is evaluated before the job runs.
  setImmediate(() => void saveWorkerMain(workerData as SaveJob));
}

/** verifyXlsx on the calling thread. */
async function verifyXlsxHere(
  base: Uint8Array,
  bytes: Uint8Array,
  ops: readonly PackageOp[],
  expect: CellExpectation[],
  deep: boolean,
  onYield?: SaveYieldHook,
): Promise<void> {
  let baseZip: ZipPackage;
  let zip: ZipPackage;
  try {
    baseZip = parseZip(base);
  } catch (err) {
    throw new SaveVerifyError('V1', `the original file is not a valid zip package (${saveErrorText(err)})`);
  }
  try {
    zip = parseZip(bytes);
  } catch (err) {
    throw new SaveVerifyError('V1', `the new file is not a valid zip package (${saveErrorText(err)})`);
  }
  // ----- V1: entry set, order, raw bytes -----
  const allowedChanged = new Set<string>();
  const allowedRemoved = new Set<string>();
  /** Per changed sheet part: the rows the ops patch, and the elements of its head / tail they may change. */
  const patchedRows = new Map<string, SheetChangeSet>();
  /** Parts the sheet ops add, in order (writeZip appends them after the original parts). */
  let addedParts: string[] = [];
  let basePkg: XlsxPackage | undefined;
  const structural = ops.some((op) => STRUCTURE_OP_KINDS.has(op.kind));
  if (ops.length) {
    try {
      basePkg = await openXlsxPackage(baseZip, onYield);
    } catch (err) {
      if (err instanceof PatchError || err instanceof ZipError) throw new SaveVerifyError('V1', saveErrorText(err));
      throw err;
    }
    const pkg = basePkg;
    let plan: WorkbookSheetPlan | undefined;
    try {
      for (const op of ops) if (!PATCH_OP_KINDS.has(op.kind)) throw new SaveVerifyError('V1', `"${op.kind}" changes cannot be checked yet`);
      if (structural) await learnStructuralParts(baseZip, pkg, ops, allowedChanged, allowedRemoved, onYield);
      else plan = ops.some((op) => WORKBOOK_OP_KINDS.has(op.kind)) ? planWorkbookSheets(pkg, ops) : undefined;
      const added = new Set((plan?.added ?? []).map((a) => a.sheetId));
      addedParts = (plan?.added ?? []).map((a) => a.part);
      const changeSet = (sheetId: number): SheetChangeSet | undefined => {
        if (structural) return undefined; // rows move: V2 parses every rewritten part whole, V3s replays the journal
        if (added.has(sheetId)) return undefined; // a new part: V2 parses it whole
        const part = worksheetOf(pkg, sheetId).part.toLowerCase();
        allowedChanged.add(part);
        let set = patchedRows.get(part);
        if (!set) patchedRows.set(part, (set = { rows: new Set(), head: new Set(), tail: new Set() }));
        return set;
      };
      for (const op of ops) {
        if (op.kind === 'cells') {
          const set = changeSet(op.sheet);
          if (set) for (const [r] of op.cells) set.rows.add(r);
        } else if (op.kind === 'merge' || op.kind === 'unmerge') {
          const set = changeSet(op.sheet);
          set?.tail.add('mergeCells');
          if (set && op.kind === 'merge') for (let r = op.range.r0; r <= op.range.r1; r++) set.rows.add(r);
        } else if (op.kind === 'rowProps') {
          const set = changeSet(op.sheet);
          if (set) for (const r of op.rows) set.rows.add(r);
        } else if (op.kind === 'colProps') {
          changeSet(op.sheet)?.head.add('cols');
        } else if (op.kind === 'tabColor') {
          changeSet(op.sheet)?.head.add('sheetPr');
        }
      }
      for (const id of [...(plan?.unselect ?? []), ...(plan?.select === undefined ? [] : [plan.select])]) changeSet(id)?.head.add('sheetViews');
    } catch (err) {
      if (err instanceof PatchError) throw new SaveVerifyError('V1', saveErrorText(err));
      throw err;
    }
    for (const path of [basePkg.sstPath, basePkg.stylesPath, basePkg.wbPath, basePkg.wbRelsPath, '[Content_Types].xml']) {
      if (path) allowedChanged.add(path.toLowerCase());
    }
    if (plan?.changed) {
      const app = await appPropsPath(baseZip, onYield);
      if (app) allowedChanged.add(app.toLowerCase());
    }
    for (const path of basePkg.calcChainPaths) allowedRemoved.add(path.toLowerCase());
  }
  if (baseZip.comment.compare(zip.comment) !== 0) throw new SaveVerifyError('V1', 'the zip comment changed');
  if (baseZip.buf.compare(zip.buf, 0, zip.prefixEnd, 0, baseZip.prefixEnd) !== 0) {
    throw new SaveVerifyError('V1', 'the bytes before the first part changed');
  }
  // A structural journal: the new parts are the ones the base does not have (V3s checks they are the new sheets' parts).
  if (structural) addedParts = zip.entries.filter((e) => !baseZip.get(e.name)).map((e) => e.name);
  const rewritten = new Map<string, Buffer>();
  const removed: string[] = [];
  for (const e of baseZip.entries) {
    const n = zip.get(e.name);
    if (!n) {
      if (!allowedRemoved.has(e.name.toLowerCase())) throw new SaveVerifyError('V1', `the part ${e.name} is missing`);
      removed.push(e.name);
      continue;
    }
    const same = n.method === e.method && n.crc === e.crc && n.usize === e.usize && n.csize === e.csize &&
      n.spanEnd - n.lho === e.spanEnd - e.lho && baseZip.buf.compare(zip.buf, n.lho, n.spanEnd, e.lho, e.spanEnd) === 0 &&
      n.nameBytes.equals(e.nameBytes);
    if (same) continue;
    if (!allowedChanged.has(e.name.toLowerCase())) throw new SaveVerifyError('V1', `the part ${e.name} changed but must stay byte-identical`);
    try {
      rewritten.set(n.name, await readEntry(zip, n, onYield));
    } catch (err) {
      if (err instanceof ZipError) throw new SaveVerifyError('V1', saveErrorText(err));
      throw err; // cancelled (onYield)
    }
  }
  const expectedOrder = [...baseZip.entries.filter((e) => zip.get(e.name)).map((e) => e.name), ...addedParts];
  if (zip.entries.length !== expectedOrder.length) throw new SaveVerifyError('V1', 'the new file has parts the original does not have');
  if (zip.entries.some((e, i) => e.name !== expectedOrder[i])) throw new SaveVerifyError('V1', 'the order of the zip directory changed');
  const expectedLocal = [...baseZip.byOffset.filter((e) => zip.get(e.name)).map((e) => e.name), ...addedParts];
  if (zip.byOffset.some((e, i) => e.name !== expectedLocal[i])) throw new SaveVerifyError('V1', 'the order of the parts changed');
  for (const name of addedParts) {
    const n = zip.get(name);
    try {
      if (n) rewritten.set(n.name, await readEntry(zip, n, onYield));
    } catch (err) {
      if (err instanceof ZipError) throw new SaveVerifyError('V1', saveErrorText(err));
      throw err;
    }
  }
  if (removed.length && basePkg) {
    // A removed part must not be referenced any more (content type override, workbook relationship).
    const ct = rewritten.get('[Content_Types].xml')?.toString('utf8') ?? (await readPartText(zip, '[Content_Types].xml', onYield)) ?? '';
    const relsEntry = zip.get(basePkg.wbRelsPath);
    const rels = (relsEntry && (rewritten.get(relsEntry.name)?.toString('utf8') ?? (await readPartText(zip, relsEntry.name, onYield)))) ?? '';
    const gone = new Set(removed.map((name) => name.toLowerCase()));
    for (const m of ct.matchAll(/<(?:[\w.-]+:)?Override\b[^>]*>/g)) {
      const name = xmlAttrText(parseXmlAttrs(m[0]), 'PartName');
      if (name && gone.has(resolvePartTarget('', name).toLowerCase())) throw new SaveVerifyError('V1', `the removed part ${name} still has a content type`);
    }
    for (const rel of parseRels(rels)) {
      if (!rel.external && gone.has(resolvePartTarget(basePkg.wbPath, rel.target).toLowerCase())) {
        throw new SaveVerifyError('V1', `the removed part ${rel.target} is still referenced by the workbook`);
      }
    }
  }
  // ----- V2: rewritten XML parts are well-formed -----
  for (const [name, data] of rewritten) {
    if (!/\.(xml|rels)$/i.test(name)) continue;
    const set = patchedRows.get(name.toLowerCase());
    // Up to fullParseBytes the whole part is parsed. A patched sheet part (any size): the rows the patch did not touch
    // (and its head and tail outside the elements the ops change) must also equal the original byte for byte.
    if (data.length <= verifyTuning.fullParseBytes || !set) await verifyXmlWellFormed(data, name, onYield);
    if (set) {
      const baseEntry = baseZip.get(name);
      if (!baseEntry) throw new SaveVerifyError('V2', `${name} has no original`);
      await verifySheetRows(await readEntry(baseZip, baseEntry, onYield), data, set.rows, name, onYield, set);
    }
  }
  // ----- V3: read back the edited cells and the structure the ops wrote -----
  await verifyReadBack(zip, expect, rewritten, onYield);
  if (basePkg && !structural) {
    await verifyFormatCopies(baseZip, basePkg, zip, ops, rewritten, onYield);
    await verifyKeptContent(baseZip, basePkg, zip, ops, rewritten, onYield);
  }
  if (basePkg && structural) await verifyReplay(baseZip, basePkg, zip, ops, rewritten, addedParts, onYield);
  else if (basePkg && ops.some((op) => op.kind !== 'cells')) await verifyStructure(baseZip, basePkg, zip, ops, rewritten, onYield);
  // ----- V4: reload with the loader (small files) -----
  if (deep) await verifyDeep(bytes, expect);
}

// ----- patchable check -----

/** Hard read-only scan of one worksheet part (§4.7): rows with numbers and in order, cells inside their row and in order. */
async function scanSheetPart(buf: Buffer, where: string, yieldEvery: number, onYield?: SaveYieldHook): Promise<void> {
  const L = await sheetLayout(buf, where, onYield);
  if (L.sdSelfClosing) return;
  const gapOk = (from: number, to: number): boolean => {
    if (to <= from) return true;
    return /^(?:\s|<!--[\s\S]*?-->)*$/.test(buf.toString('latin1', from, to));
  };
  let pos = L.sdOpenEnd;
  let prevR = -1;
  const step = saveSlicer(onYield, yieldEvery);
  for (;;) {
    const rs = findStartTag(buf, L.rowTag, pos, L.sdClose);
    if (!gapOk(pos, rs < 0 ? L.sdClose : rs)) throw new PatchError(`${where} has cells outside a row`);
    if (rs < 0) break;
    const row = readRowAt(buf, L, rs);
    if (row.r <= prevR) throw new PatchError(`${where} has rows out of order (row ${row.r + 1})`);
    prevR = row.r;
    if (!row.selfClosing) {
      const inner = buf.toString('latin1', row.openEnd, row.end - L.rowEndTag.length);
      // The patcher walks bytes, not an XML tree: a comment or CDATA section inside a row could hide a fake <c> or </row>.
      if (inner.includes('<!--') || inner.includes('<![CDATA[')) throw new PatchError(`${where} has an XML comment or CDATA section inside a row (row ${row.r + 1})`);
      parseRowCells(inner, L.P, row.r, where);
    }
    pos = row.end;
    const pause = step();
    if (pause) await pause;
  }
}

/**
 * Whether the save path can patch this package (§4.7 hard read-only; reason = plain text for "FileStudio cannot
 * edit this file safely: <reason>. It is open read-only."): ZIP64, encrypted entries, compression other than
 * store/deflate, duplicate part names, damaged zip, Strict Open XML, parts that are not UTF-8, and — unless
 * `scanSheets` is false — every worksheet part is scanned for rows without numbers, rows out of order and cells
 * outside their row or out of order. Cooperative (for the background check after load); `onYield` may throw to cancel.
 * `skipSheetParts`: worksheet parts (zip names) whose rows were indexed one by one at load (lazyPartsOf); see the comment at the loop.
 */
export async function checkPatchable(
  base: Uint8Array,
  o?: { scanSheets?: boolean; skipSheetParts?: ReadonlySet<string>; yieldEvery?: number; onYield?: SaveYieldHook },
): Promise<{ ok: true } | { ok: false; reason: string }> {
  const state = { cancelled: false };
  const userYield = o?.onYield;
  const onYield: SaveYieldHook | undefined = userYield
    ? (): void => {
      try {
        userYield();
      } catch (err) {
        state.cancelled = true;
        throw err;
      }
    }
    : undefined;
  const yieldEvery = Math.max(1, Math.floor(o?.yieldEvery ?? SAVE_YIELD_ROWS));
  try {
    const zip = parseZip(base);
    const pkg = await openXlsxPackage(zip, onYield);
    if (pkg.strict) return { ok: false, reason: 'it uses Strict Open XML' };
    for (const path of [pkg.sstPath, pkg.stylesPath]) {
      const entry = path ? zip.get(path) : undefined;
      if (entry) {
        const text = partText(await readEntry(zip, entry, onYield), entry.name);
        if (path === pkg.sstPath && (text.includes('<!--') || text.includes('<![CDATA['))) {
          return { ok: false, reason: 'its shared strings contain an XML comment or CDATA section' };
        }
        // The styles patcher masks comments and CDATA; a comment that is not closed or not well-formed is refused.
        if (path === pkg.stylesPath) {
          maskXmlMarkup(text, true, 'its styles');
          // A comment BETWEEN items is kept as it is; one INSIDE an item cannot be read by the item parser: refused now, not at save.
          let inItem = false;
          try {
            inItem = new StylesPatch(text, 'its styles').hasMarkupInItems();
          } catch {
            inItem = false; // other damage is judged where it always was: when a style edit needs the part
          }
          if (inItem) return { ok: false, reason: 'its styles contain an XML comment or CDATA section inside a style item' };
        }
      }
    }
    if (o?.scanSheets !== false) {
      for (const sheet of pkg.sheets) {
        if (!WORKSHEET_REL_RE.test(sheet.type)) continue;
        const entry = sheet.part ? zip.get(sheet.part) : undefined;
        if (!entry) return { ok: false, reason: `the part of the sheet "${sheetLabel(sheet)}" is missing` };
        // A big sheet that was indexed row by row at open (lazyPartsOf) has had this exact check: the index walk found every
        // row with its number, in order, nothing but white space between rows and no XML comment or CDATA; the cells of a
        // row are checked when that row is edited (lazyRowCells). Unpacking 190 MB again for it is not needed.
        if (o?.skipSheetParts?.has(entry.name)) continue;
        await scanSheetPart(await readEntry(zip, entry, onYield), `the sheet "${sheetLabel(sheet)}"`, yieldEvery, onYield);
        await saveYield(onYield);
      }
    }
    return { ok: true };
  } catch (err) {
    if (state.cancelled) throw err;
    if (err instanceof ZipError || err instanceof PatchError) return { ok: false, reason: err.message };
    return { ok: false, reason: `it could not be checked (${saveErrorText(err)})` };
  }
}

// ===== XLSX LAZY =====
//
// Big sheets (0.2.1). A worksheet part of more than lazyTuning.sheetBytes unpacked is not loaded into ExcelJS as a whole (35 s,
// 2.5 GB for 5 million cells). Instead its XML is kept as bytes with a row index, and the rows on screen are parsed by the
// same loadWorkbook code in small windows ("ensureLazyRows"). The FILE is never written from this display model: the save
// patches the original bytes (buildXlsx), so a display bug cannot damage the file. A sheet that is not simple enough
// (arrays, comments, relations, XML comments, odd rows ...) is NOT lazy: it loads as before (fail closed).

/** Sizes of the lazy load. Tests lower them to exercise window loads and eviction with small files. */
export const lazyTuning = { sheetBytes: 3 * 1024 * 1024, chunkRows: 100, keepRows: 6000, maxRequestRows: 10_000, sstBytes: 2 * 1024 * 1024, scanBytes: 4 << 20, listRows: 2000 };
/**
 * Unpacked size of the rewritten parts up to which a workbook with a lazy sheet may be edited (byte guard, B1). Measured
 * (real host code, busy 15 GB PC): a sheet of 19 MB XML = 500,000 cells opens in 1.1 s, first edit 0.6 s, save 2.2 s,
 * longest block 53 ms. large.xlsx (191 MB) opens in about 3 s but its save takes 40-50 s on that PC, so it stays read-only:
 * raise this number only after a measured run of large.xlsx meets the budgets (save < 5 s, block < 250 ms; see p9-bigsave).
 */
export const XLSX_LAZY_EDIT_BYTES = 25 * 1024 * 1024;
/** Counts of window loads that used a cut shared string table or the whole one (tests, diagnostics). */
export const lazyCounters = { sstTrimmed: 0, sstWhole: 0 };
const LAZY_MAX_ATTR_ROWS = 20_000;
/** A row without cells counts in the used range like in the full load: it has a height, is hidden, or has its own non-default style (fix r2). */
function lazyRowIsUsed(tag: string): boolean {
  const attr = (name: string): string | undefined => new RegExp('\\s' + name + '\\s*=\\s*"([^"]*)"').exec(tag)?.[1];
  const on = (v: string | undefined): boolean => v === '1' || v === 'true';
  if (attr('ht') !== undefined || on(attr('hidden'))) return true;
  const s = attr('s');
  return on(attr('customFormat')) && s !== undefined && Number(s) !== 0;
}
const LAZY_MAX_MASTERS = 5000;
const LAZY_MAX_PINNED_ROWS = 30_000;
const EMPTY_WORKSHEET = Buffer.from(
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>',
);

export const LAZY_TOO_MANY_ROWS_TEXT = `This change reaches more than ${(10_000).toLocaleString('en-US')} rows of a large sheet. Change fewer rows at a time.`;
export const LAZY_TOO_MANY_EDITS_TEXT = 'Too many rows of this large sheet were changed without saving. Close and reopen the file, then continue.';
export const LAZY_SHARED_TEXT = 'This cell is the first cell of a shared formula that covers too many rows of a large sheet to change safely here. Edit it in Excel.';

/** A read reached a row that is not loaded (a bug guard: the caller must load rows first). */
export class LazyRowError extends Error {
  constructor(row: number) {
    super(`row ${row + 1} of a large sheet is not loaded`);
    this.name = 'LazyRowError';
  }
}

/** A request is refused with a text for the user (not a bug). */
export class LazyLimitError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'LazyLimitError';
  }
}

interface LazyShared {
  /** Every part of the package except the lazy worksheet parts, by entry name. */
  parts: Map<string, Buffer>;
  /** Entry names of all worksheet parts (replaced by an empty sheet in window loads). */
  sheetParts: Set<string>;
  /** A big shared string table is cut down per window (0.2.1, p11): index of its <si> items. Undefined = used as it is. */
  sst?: LazySst;
}

/** Byte index of a shared string table: its text before the first item, after the last, and the span of every <si>. */
interface LazySst {
  path: string;
  buf: Buffer;
  head: Buffer;
  tail: Buffer;
  n: number;
  start: Float64Array;
  end: Float64Array;
}

interface LazySheet {
  shared: LazyShared;
  part: string;
  sheetId: number;
  buf: Buffer;
  head: Buffer;
  tail: Buffer;
  /** Index of the rows: 0-based row number and byte span of each <row>, in file order. */
  n: number;
  num: Int32Array;
  start: Float64Array;
  end: Float64Array;
  /** 0-based row -> index + 1 (0 = no such row). */
  slot: Int32Array;
  lastRow: number;
  usedRows: number;
  usedCols: number;
  /** Shared formula masters: si -> { index of the master row, last row of its range }. */
  masters: Map<number, { idx: number; r1: number; c0: number }>;
  /** (v0.2.2) A cell of the sheet has a formula (<f>); undefined = not scanned yet. Its formulas are not in memory (SPEC-0.2.2 §1.3). */
  hasFormula: boolean | undefined;
  /** Rows that carry row properties (height, hidden, style), as ExcelJS read them from the stub. */
  attr: (XRow | undefined)[];
  /** The loaded rows (what ws._rows shows), their last use, and the rows that must stay loaded. */
  target: (XRow | undefined)[];
  loaded: number;
  stamps: Map<number, number>;
  pinned: Set<number>;
  seq: number;
}

const lazySheets = new WeakMap<object, LazySheet>();

/** True when the worksheet is lazy (its rows are loaded by window). */
export function isLazyWorksheet(ws: object): boolean {
  return lazySheets.has(ws);
}

const LAZY_NEEDLES = ['<!--', '<![CDATA[', ' cm="', ' vm="', 't="array"'].map((s) => Buffer.from(s));
/** Start of a cell formula tag (a lazy sheet has no tag prefix): '<f' + '>', '/' or white space. */
const LAZY_FORMULA_NEEDLE = Buffer.from('<f');

/**
 * (v0.2.2) Does this lazy worksheet have a formula? undefined = not a lazy sheet (its formulas are in memory). The rows are
 * scanned on the first call (one pass, ~130 ms on 190 MB), not at load: only structural edits ask (load time stays as in 0.2.1).
 */
export function lazySheetHasFormula(ws: object): boolean | undefined {
  const lz = lazySheets.get(ws);
  if (!lz) return undefined;
  if (lz.hasFormula === undefined) {
    // An <f inside a text value is escaped as &lt;f, so any '<f' tag in the rows is a formula.
    lz.hasFormula = false;
    const end = lz.n ? lz.end[lz.n - 1] : 0;
    for (let at = lz.n ? lz.buf.indexOf(LAZY_FORMULA_NEEDLE, lz.start[0]) : -1; at >= 0 && at < end; at = lz.buf.indexOf(LAZY_FORMULA_NEEDLE, at + 2)) {
      const next = lz.buf[at + 2];
      if (next === 0x3e || next === 0x2f || next === 0x20 || next === 0x09 || next === 0x0a || next === 0x0d) {
        lz.hasFormula = true;
        break;
      }
    }
  }
  return lz.hasFormula;
}

/** Index of the first row whose number is >= r (0-based), or n. */
function lazyFirstAtOrAfter(lz: LazySheet, r: number): number {
  let lo = 0;
  let hi = lz.n;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (lz.num[mid] < r) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** "A2:A99" -> its range (0-based), or undefined. */
function parseA1Range(text: string): Range | undefined {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/.exec(text.trim());
  if (!m) return undefined;
  const c0 = colToIndex(m[1]);
  const r0 = Number(m[2]) - 1;
  const c1 = m[3] ? colToIndex(m[3]) : c0;
  const r1 = m[4] ? Number(m[4]) - 1 : r0;
  return r0 >= 0 && r1 >= r0 && c1 >= c0 ? { r0, c0, r1, c1 } : undefined;
}

/** Index + checks for one worksheet part. A string = why the sheet cannot be lazy. */
async function indexLazySheet(
  shared: LazyShared,
  part: string,
  sheetId: number,
  buf: Buffer,
  onYield?: SaveYieldHook,
): Promise<{ lz: LazySheet; stubRows: Buffer } | string> {
  try {
    const L = await sheetLayout(buf, part, onYield);
    if (L.P !== '' || L.sdSelfClosing) return 'its tags have a prefix or it has no rows';
    for (const needle of LAZY_NEEDLES) {
      if ((await indexOfCooperative(buf, needle, L.sdOpenEnd, onYield)) >= 0) return `it contains ${needle.toString('latin1')}`;
    }
    const rowsMax = MAX_ROWS;
    const num = new Int32Array(rowsMax);
    const start = new Float64Array(rowsMax);
    const end = new Float64Array(rowsMax);
    let n = 0;
    let pos = L.sdOpenEnd;
    let prevR = -1;
    let usedRows = 0;
    let usedCols = 0;
    const stubParts: Buffer[] = [];
    const step = saveSlicer(onYield, 4000);
    for (;;) {
      const rs = findStartTag(buf, L.rowTag, pos, L.sdClose);
      for (let g = pos; g < (rs < 0 ? L.sdClose : rs); g++) {
        const ch = buf[g];
        if (ch !== 0x20 && ch !== 0x0a && ch !== 0x0d && ch !== 0x09) return 'it has something between its rows';
      }
      if (rs < 0) break;
      const row = readRowAt(buf, L, rs);
      if (row.r <= prevR) return `its rows are out of order (row ${row.r + 1})`;
      if (row.tag.includes("'")) return 'it uses single quotes';
      prevR = row.r;
      num[n] = row.r;
      start[n] = row.start;
      end[n] = row.end;
      n++;
      // Row properties: anything but r / spans / dyDescent. The row is kept in the stub without cells.
      const rest = row.tag
        .replace(/\s(?:r|spans|x14ac:dyDescent)\s*=\s*"[^"]*"/g, '')
        .replace(/^<row/, '')
        .replace(/\/?>$/, '')
        .trim();
      if (rest !== '') {
        if (stubParts.length >= LAZY_MAX_ATTR_ROWS) return 'it has too many rows with their own formatting';
        stubParts.push(Buffer.from(row.selfClosing ? row.tag : `${row.tag.slice(0, -1)}/>`, 'latin1'));
        if (lazyRowIsUsed(row.tag)) usedRows = Math.max(usedRows, row.r + 1);
      }
      if (!row.selfClosing) {
        const first = buf.indexOf('<c', row.openEnd);
        if (first >= 0 && first < row.end) {
          if (!/^<c\s(?:[^>]*?\s)?r="[A-Z]{1,3}\d+"/.test(buf.toString('latin1', first, Math.min(first + 60, row.end)))) return `a cell of row ${row.r + 1} has no reference`;
          let hiEnd = row.end;
          for (let k = buf.lastIndexOf('<c ', row.end - 1); k >= first; k = buf.lastIndexOf('<c ', k - 1)) {
            const text = buf.toString('latin1', k, Math.min(hiEnd, k + 400));
            hiEnd = k;
            if (!/<v[ >]|<f[ >/]|<is[ >]|\ss="[1-9]/.test(text)) continue;
            const ref = /^<c\s(?:[^>]*?\s)?r="([A-Z]{1,3})\d+"/.exec(text);
            if (!ref) return `a cell of row ${row.r + 1} has no reference`;
            usedCols = Math.max(usedCols, colToIndex(ref[1]) + 1);
            usedRows = Math.max(usedRows, row.r + 1);
            break;
          }
        }
      }
      pos = row.end;
      const pause = step();
      if (pause) await pause;
    }
    if (n === 0) return 'it has no rows';
    // Shared formulas: the master rows (the formula with ref), found by one pass over the part.
    const masters = new Map<number, { idx: number; r1: number; c0: number }>();
    const childSi = new Set<number>();
    const sharedNeedle = Buffer.from('t="shared"');
    for (let p = L.sdOpenEnd; ;) {
      const i = await indexOfCooperative(buf, sharedNeedle, p, onYield);
      if (i < 0 || i >= L.sdClose) break;
      const open = buf.lastIndexOf('<f', i);
      const close = buf.indexOf('>', i);
      const tag = buf.toString('latin1', open, close + 1);
      const si = /\ssi="(\d+)"/.exec(tag);
      if (!si || open < L.sdOpenEnd || !/^<f[\s>]/.test(tag)) return 'it has a shared formula it cannot read';
      const ref = /\sref="([^"]*)"/.exec(tag);
      if (ref) {
        let lo = 0;
        let hi = n - 1;
        while (lo < hi) {
          const mid = (lo + hi + 1) >> 1;
          if (start[mid] <= open) lo = mid;
          else hi = mid - 1;
        }
        const range = parseA1Range(ref[1]);
        if (!range) return 'it has a shared formula range it cannot read';
        masters.set(Number(si[1]), { idx: lo, r1: range.r1, c0: range.c0 });
        if (masters.size > LAZY_MAX_MASTERS) return 'it has too many shared formulas';
      } else {
        childSi.add(Number(si[1]));
      }
      p = close + 1;
      if (p >= L.sdClose) break;
      const pause = step();
      if (pause) await pause;
    }
    for (const si of childSi) if (!masters.has(si)) return 'a shared formula has no first cell';
    // (v0.2.2) Shared formulas: the sheet has formulas. Otherwise lazySheetHasFormula scans the rows when first asked.
    const hasFormula = masters.size > 0 ? true : undefined;
    const slot = new Int32Array(prevR + 2);
    for (let i = 0; i < n; i++) slot[num[i]] = i + 1;
    const lz: LazySheet = {
      shared,
      part,
      sheetId,
      buf,
      head: Buffer.from(buf.subarray(0, L.sdOpenEnd)),
      tail: Buffer.from(buf.subarray(L.sdClose)),
      n,
      num: num.slice(0, n),
      start: start.slice(0, n),
      end: end.slice(0, n),
      slot,
      lastRow: prevR + 1,
      usedRows,
      usedCols,
      masters,
      hasFormula,
      attr: [],
      target: [],
      loaded: 0,
      stamps: new Map(),
      pinned: new Set(),
      seq: 0,
    };
    return { lz, stubRows: Buffer.concat(stubParts) };
  } catch (err) {
    if (err instanceof PatchError || err instanceof ZipError) return err.message;
    throw err;
  }
}

const EMPTY_SST = Buffer.from(
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"/>',
);

/** Index of the <si> items of a shared string table (cooperative). A string = why it cannot be cut per window. */
async function indexLazySst(path: string, buf: Buffer, onYield?: SaveYieldHook): Promise<LazySst | string> {
  const open = buf.indexOf('<sst');
  const openEnd = open < 0 ? -1 : buf.indexOf('>', open);
  const close = buf.lastIndexOf('</sst>');
  if (open < 0 || openEnd < 0 || close < openEnd || buf[openEnd - 1] === 0x2f) return 'its shared strings cannot be read';
  for (const needle of ['<!--', '<![CDATA[']) if ((await indexOfCooperative(buf, Buffer.from(needle), openEnd, onYield)) >= 0) return `its shared strings contain ${needle}`;
  let start = new Float64Array(1024);
  let end = new Float64Array(1024);
  let n = 0;
  const step = saveSlicer(onYield, 4000);
  const siNeedle = Buffer.from('<si');
  let pos = openEnd + 1;
  let firstStart = -1;
  let lastEnd = openEnd + 1;
  for (;;) {
    const i = buf.indexOf(siNeedle, pos);
    if (i < 0 || i >= close) break;
    for (let g = pos; g < i; g++) {
      const ch = buf[g];
      if (ch !== 0x20 && ch !== 0x0a && ch !== 0x0d && ch !== 0x09) return 'its shared strings have text between the items';
    }
    const next = buf[i + 3];
    let e: number;
    if (next === 0x3e) {
      e = buf.indexOf('</si>', i);
      if (e < 0 || e >= close) return 'its shared strings cannot be read';
      e += 5;
    } else if (next === 0x2f && buf[i + 4] === 0x3e) {
      e = i + 5;
    } else {
      return 'its shared strings have an item it cannot read';
    }
    if (n === start.length) {
      const s2 = new Float64Array(n * 2);
      s2.set(start);
      start = s2;
      const e2 = new Float64Array(n * 2);
      e2.set(end);
      end = e2;
    }
    if (firstStart < 0) firstStart = i;
    start[n] = i;
    end[n] = e;
    n++;
    pos = e;
    lastEnd = e;
    const pause = step();
    if (pause) await pause;
  }
  for (let g = lastEnd; g < close; g++) {
    const ch = buf[g];
    if (ch !== 0x20 && ch !== 0x0a && ch !== 0x0d && ch !== 0x09) return 'its shared strings have text between the items';
  }
  return { path, buf, head: Buffer.from(buf.subarray(0, firstStart < 0 ? openEnd + 1 : firstStart)), tail: Buffer.from(buf.subarray(close)), n, start: start.slice(0, n), end: end.slice(0, n) };
}

const SST_CELL_RE = /(<c\b[^>]*?\st="s"[^>]*>\s*<v>)(\d+)(<\/v>)/g;
/** Every spelling of a t attribute that can mean "s": spaces around =, either quote, a character reference, a prefix. */
const SST_TYPE_RE = /\bt\s*=\s*(?:"(?:s|[^"]*&[^"]*)"|'(?:s|[^']*&[^']*)')/g;

/**
 * The window body with the string indexes of its cells renumbered, and the shared string table that holds only those
 * strings (copied byte for byte). Undefined when the window cannot be cut safely (the caller then uses the whole table).
 */
function trimLazySst(sst: LazySst, body: Buffer): { body: Buffer; sst: Buffer } | undefined {
  const text = body.toString('latin1');
  // A type spelling that SST_CELL_RE does not renumber (t = "s", t='s', t="&#115;", x:t="s") makes the counts differ.
  const typed = text.match(SST_TYPE_RE)?.length ?? 0;
  const ids: number[] = [];
  const seen = new Set<number>();
  let found = 0;
  let bad = false;
  text.replace(SST_CELL_RE, (_m, _a: string, id: string) => {
    found++;
    const k = Number(id);
    if (!(k < sst.n)) bad = true;
    else if (!seen.has(k)) {
      seen.add(k);
      ids.push(k);
    }
    return '';
  });
  if (bad || found !== typed) return undefined;
  ids.sort((x, y) => x - y);
  const renumber = new Map<number, number>();
  ids.forEach((k, j) => renumber.set(k, j));
  const newBody = found === 0 ? body : Buffer.from(text.replace(SST_CELL_RE, (_m, a: string, id: string, z: string) => `${a}${renumber.get(Number(id))}${z}`), 'latin1');
  const pieces: Buffer[] = [sst.head];
  for (const k of ids) pieces.push(sst.buf.subarray(sst.start[k], sst.end[k]));
  pieces.push(sst.tail);
  return { body: newBody, sst: Buffer.concat(pieces) };
}

function lazyZip(parts: Iterable<[string, Buffer]>): Promise<Buffer> {
  const zip = new JSZip();
  for (const [name, data] of parts) zip.file(name, data, { binary: true });
  return zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' });
}

/** ws._rows of a lazy sheet: reading a row that exists but is not loaded fails loudly instead of showing it empty. */
function lazyRowsProxy(lz: LazySheet): (XRow | undefined)[] {
  lz.target.length = lz.lastRow;
  return new Proxy(lz.target, {
    get(t, p, receiver): unknown {
      if (typeof p === 'string' && p.length > 0 && p.length < 9 && /^\d+$/.test(p)) {
        const r = Number(p);
        const row = t[r];
        if (row !== undefined) return row;
        if (r < lz.slot.length && lz.slot[r] !== 0) throw new LazyRowError(r);
        return undefined;
      }
      return Reflect.get(t, p, receiver) as unknown;
    },
  });
}

/**
 * Like loadWorkbook, but a worksheet part that is big and simple enough is not parsed: only its head, tail and the
 * row properties are (a "stub"); its rows are loaded by ensureLazyRows. Same result as loadWorkbook when no sheet
 * qualifies. `onYield` is called between slices of work.
 */
export async function loadWorkbookLazy(data: Uint8Array, options?: LoadOptions, onYield?: SaveYieldHook, why?: (sheetPart: string, reason: string) => void): Promise<ExcelJS.Workbook> {
  const buffer = Buffer.isBuffer(data) ? data : Buffer.from(data.buffer, data.byteOffset, data.byteLength);
  let zip: ZipPackage;
  let pkg: XlsxPackage;
  let candidates: XlsxSheetRef[];
  try {
    zip = parseZip(buffer);
    if (!zip.entries.some((e) => e.usize > lazyTuning.sheetBytes && /^xl\/worksheets\//i.test(e.name))) return loadWorkbook(data, options);
    pkg = await openXlsxPackage(zip, onYield);
    if (pkg.strict) return loadWorkbook(data, options);
    candidates = pkg.sheets.filter((s) => WORKSHEET_REL_RE.test(s.type) && !!s.part && (zip.get(s.part)?.usize ?? 0) > lazyTuning.sheetBytes);
  } catch {
    return loadWorkbook(data, options);
  }
  if (!candidates.length) return loadWorkbook(data, options);
  // Every window load parses the shared strings again: a big string table makes each window slow, so such a file loads as a whole.
  // (p11) A big string table is cut per window (only the strings of the rows in the window are copied), so it no longer blocks lazy loading.
  const sstEntry = pkg.sstPath ? zip.get(pkg.sstPath) : undefined;
  const sstSize = sstEntry?.usize ?? 0;
  let sstIndex: LazySst | undefined;
  if (sstEntry && sstSize > lazyTuning.sstBytes) {
    const idx = await indexLazySst(sstEntry.name, await readEntry(zip, sstEntry, onYield), onYield);
    if (typeof idx === 'string') {
      for (const sheet of candidates) why?.(sheet.part as string, idx);
      return loadWorkbook(data, options);
    }
    sstIndex = idx;
  }
  const shared: LazyShared = { parts: new Map(), sheetParts: new Set(pkg.sheets.map((s) => s.part).filter((p): p is string => !!p)), sst: sstIndex };
  const lazyParts = new Set<string>();
  const found: { lz: LazySheet; stubRows: Buffer }[] = [];
  for (const sheet of candidates) {
    const entry = zip.get(sheet.part as string);
    if (!entry) continue;
    // A relation of the sheet (comments, drawings, hyperlinks, tables, ...) is not handled by window loads.
    if (zip.get(relsPartOf(entry.name))) {
      why?.(entry.name, 'the sheet has relations (comments, drawings, hyperlinks or tables)');
      continue;
    }
    const res = await indexLazySheet(shared, entry.name, sheet.sheetId, await readEntry(zip, entry, onYield), onYield);
    if (typeof res === 'string') {
      why?.(entry.name, res);
      continue;
    }
    found.push(res);
    lazyParts.add(entry.name);
  }
  if (!found.length) return loadWorkbook(data, options);
  for (const e of zip.entries) {
    if (e.name.endsWith('/') || lazyParts.has(e.name)) continue;
    // The big string table was read for its index already: one copy in memory, not two.
    shared.parts.set(e.name, sstIndex && e.name === sstIndex.path ? sstIndex.buf : await readEntry(zip, e, onYield));
  }
  const stubParts = new Map(shared.parts);
  // The lazy stubs have no cells; a sheet that loads as a whole still reads the full table.
  const allLazy = pkg.sheets.every((s) => !s.part || !WORKSHEET_REL_RE.test(s.type) || lazyParts.has(zip.get(s.part)?.name ?? s.part));
  if (sstIndex && allLazy) stubParts.set(sstIndex.path, EMPTY_SST);
  for (const { lz, stubRows } of found) stubParts.set(lz.part, Buffer.concat([lz.head, stubRows, lz.tail]));
  const workbook = await loadWorkbook(await lazyZip(stubParts), options);
  for (const { lz } of found) {
    const ws = (workbook as unknown as XWorkbook).worksheets.find((w) => w.id === lz.sheetId);
    if (!ws) throw new Error('lazy load: the stub of a sheet was not found');
    lz.attr = ws._rows;
    ws._rows = lazyRowsProxy(lz);
    lazySheets.set(ws, lz);
  }
  return workbook;
}

/** The package of one window load: the other worksheets are empty, this one has `body` as its rows. */
function lazyWindowParts(lz: LazySheet, body: Buffer): Map<string, Buffer> {
  const parts = new Map<string, Buffer>();
  const trimmed = lz.shared.sst ? trimLazySst(lz.shared.sst, body) : undefined;
  if (lz.shared.sst) lazyCounters[trimmed ? 'sstTrimmed' : 'sstWhole']++;
  if (trimmed) body = trimmed.body;
  for (const [name, bytes] of lz.shared.parts) {
    if (/^xl\/(media|embeddings|printerSettings|worksheets\/_rels)\//i.test(name)) continue;
    parts.set(name, lz.shared.sheetParts.has(name) ? EMPTY_WORKSHEET : bytes);
  }
  for (const name of lz.shared.sheetParts) if (!parts.has(name)) parts.set(name, EMPTY_WORKSHEET);
  parts.set(lz.part, Buffer.concat([lz.head, body, lz.tail]));
  if (trimmed && lz.shared.sst) parts.set(lz.shared.sst.path, trimmed.sst);
  return parts;
}

/**
 * Loads the rows (0-based, inclusive) of a lazy worksheet that are not loaded yet. `pin`: keep them loaded (edited rows:
 * undo and redo read them). `forEdit`: also the rows of the shared formula that starts in a requested row.
 * Throws LazyLimitError (a text for the user) when the request is too big. `chunkRows`: rows parsed at once (every chunk
 * loads a small workbook, so a reader of the whole sheet asks for bigger chunks).
 */
export async function ensureLazyRows(ws: object, ranges: readonly { r0: number; r1: number }[], pin = false, forEdit = false, editCells?: readonly Range[], chunkRows = lazyTuning.chunkRows): Promise<void> {
  const lz = lazySheets.get(ws);
  if (!lz) return;
  const seq = ++lz.seq;
  const set = new Set<number>(); // indexes of the rows
  for (const g of ranges) {
    const r0 = Math.max(0, Math.floor(g.r0));
    const r1 = Math.min(lz.lastRow - 1, Math.floor(g.r1));
    for (let i = lazyFirstAtOrAfter(lz, r0); r1 >= r0 && i < lz.n && lz.num[i] <= r1; i++) {
      set.add(i);
      if (set.size > lazyTuning.maxRequestRows) throw new LazyLimitError(LAZY_TOO_MANY_ROWS_TEXT);
    }
  }
  // Rows the edit writes besides the edited cells' rows: a shared formula group of an edited master, and master rows.
  const written = new Set<number>();
  if (forEdit) {
    for (const i of [...set]) {
      for (const m of lz.masters.values()) {
        if (m.idx !== i) continue;
        // Only an edit of the master cell itself needs the group (when the edited cells are known).
        if (editCells && !editCells.some((g) => g.r0 <= lz.num[i] && lz.num[i] <= g.r1 && g.c0 <= m.c0 && m.c0 <= g.c1)) continue;
        if (m.r1 - lz.num[i] > lazyTuning.maxRequestRows) throw new LazyLimitError(LAZY_SHARED_TEXT);
        for (let j = i + 1; j < lz.n && lz.num[j] <= m.r1; j++) {
          set.add(j);
          written.add(j);
        }
      }
    }
    if (set.size > lazyTuning.maxRequestRows) throw new LazyLimitError(LAZY_TOO_MANY_ROWS_TEXT);
    // A copy of a shared formula needs its master row loaded (and kept) too: planEdit reads it (fix r2).
    if (lz.masters.size) {
      const masterIdx = new Set<number>();
      for (const i of set) {
        const rowText = lz.buf.subarray(lz.start[i], lz.end[i]).toString('latin1');
        if (!rowText.includes('t="shared"')) continue;
        for (const m of rowText.matchAll(/<f\b[^>]*\bt="shared"[^>]*>/g)) {
          const si = /\ssi="(\d+)"/.exec(m[0]);
          const master = si && !/\sref="/.test(m[0]) ? lz.masters.get(Number(si[1])) : undefined;
          if (master) masterIdx.add(master.idx);
        }
      }
      for (const i of masterIdx) {
        set.add(i);
        written.add(i);
      }
    }
  }
  const needed = [...set].sort((x, y) => x - y);
  if (forEdit) {
    // Only rows the edit writes are checked: a damaged row between two edited rows is read by the planner, never changed.
    const checked = (i: number): boolean => !editCells || written.has(i) || editCells.some((g) => g.r0 <= lz.num[i] && lz.num[i] <= g.r1);
    let last = performance.now();
    for (const i of needed) {
      if (checked(i)) lazyRowCells(lz, i);
      if (performance.now() - last >= SAVE_SLICE_MS) {
        await saveTick();
        last = performance.now();
      }
    }
  }
  if (pin) {
    const fresh = needed.filter((i) => !lz.pinned.has(lz.num[i])).length;
    if (lz.pinned.size + fresh > LAZY_MAX_PINNED_ROWS) throw new LazyLimitError(LAZY_TOO_MANY_EDITS_TEXT);
  }
  const missing: number[] = [];
  for (const i of needed) {
    const r = lz.num[i];
    lz.stamps.delete(r);
    lz.stamps.set(r, seq);
    if (pin) lz.pinned.add(r);
    if (lz.target[r] === undefined) missing.push(i);
  }
  for (let k = 0; k < missing.length; ) {
    let e = k + 1;
    while (e < missing.length && missing[e] === missing[e - 1] + 1 && e - k < chunkRows) e++;
    await loadLazyChunk(lz, missing[k], missing[e - 1] + 1, seq);
    k = e;
    if (k < missing.length) await new Promise<void>((resolve) => setImmediate(resolve)); // let the host answer other messages between chunks (fix r2)
  }
  evictLazyRows(lz, seq);
}

/** Parses rows [a, b) (indexes) with the master rows of their shared formulas in front, and adopts them. */
async function loadLazyChunk(lz: LazySheet, a: number, b: number, seq: number): Promise<void> {
  const window = lz.buf.subarray(lz.start[a], lz.end[b - 1]);
  const lead: number[] = [];
  if (lz.masters.size) {
    const seen = new Set<number>();
    for (const m of window.toString('latin1').matchAll(/<f\b[^>]*\bt="shared"[^>]*>/g)) {
      const si = /\ssi="(\d+)"/.exec(m[0]);
      if (!si || /\sref="/.test(m[0])) continue;
      const id = Number(si[1]);
      if (seen.has(id)) continue;
      seen.add(id);
      const master = lz.masters.get(id);
      if (!master) throw new Error('a shared formula has no first cell');
      if (master.idx >= b) throw new Error('a shared formula starts below its copies');
      if (master.idx < a && !lead.includes(master.idx)) lead.push(master.idx);
    }
  }
  lead.sort((x, y) => x - y);
  const body = Buffer.concat([...lead.map((i) => lz.buf.subarray(lz.start[i], lz.end[i])), window]);
  const wb = await loadWorkbook(await lazyZip(lazyWindowParts(lz, body)));
  const ws = (wb as unknown as XWorkbook).worksheets.find((w) => w.id === lz.sheetId);
  if (!ws) throw new Error('lazy load: the window sheet was not found');
  const adopt = (i: number, keep: boolean): void => {
    const r = lz.num[i];
    const row = ws._rows[r];
    if (keep && lz.target[r] !== undefined) lz.pinned.add(r);
    if (!row || lz.target[r] !== undefined) return;
    lz.target[r] = row;
    lz.loaded++;
    lz.stamps.set(r, seq);
    if (keep) lz.pinned.add(r);
  };
  for (const i of lead) adopt(i, true);
  for (let i = a; i < b; i++) adopt(i, false);
}

function evictLazyRows(lz: LazySheet, seq: number): void {
  if (lz.loaded <= lazyTuning.keepRows) return;
  for (const [r, stamp] of lz.stamps) {
    if (lz.loaded <= lazyTuning.keepRows || stamp >= seq - 32) break;
    if (lz.pinned.has(r)) continue;
    lz.stamps.delete(r);
    if (lz.target[r] !== undefined) {
      lz.target[r] = undefined;
      lz.loaded--;
    }
  }
}

/** Whole-sheet facts of a lazy sheet from its index (WorkbookModel: used range). */
function lazyUsed(ws: object): { rows: number; cols: number } | undefined {
  const lz = lazySheets.get(ws);
  return lz ? { rows: lz.usedRows, cols: lz.usedCols } : undefined;
}

/** A list validation needs these rows of a big sheet (0-based, inclusive) before its values can be read. */
interface LazyListNeed {
  owner: number;
  target: number;
  r0: number;
  r1: number;
  /** Rows of the sheet that exist in [r0, r1]. */
  rows: number;
}
function lazyListKey(n: LazyListNeed): string {
  return `${n.target}:${n.r0}:${n.r1}`;
}
class LazyListNeeds extends Error {
  constructor(readonly need: LazyListNeed) {
    super('list values need rows of a large sheet');
    this.name = 'LazyListNeeds';
  }
}
/** Most rows of a big sheet a list validation may read (more: no dropdown, never a partial list). */
const LAZY_LIST_MAX_ROWS = 2000;

/** How many rows of a lazy worksheet exist in [r0, r1] (0-based) and how many of them are not loaded. */
function lazyRangeState(ws: object, r0: number, r1: number): { rows: number; missing: number } | undefined {
  const lz = lazySheets.get(ws);
  if (!lz) return undefined;
  let rows = 0;
  let missing = 0;
  for (let i = lazyFirstAtOrAfter(lz, Math.max(0, r0)); i < lz.n && lz.num[i] <= r1; i++) {
    rows++;
    if (lz.target[lz.num[i]] === undefined) missing++;
    if (rows > LAZY_LIST_MAX_ROWS) break;
  }
  return { rows, missing };
}

/** The rows with their own properties of a lazy sheet (WorkbookModel: row infos). */
function lazyAttrRows(ws: object): (XRow | undefined)[] | undefined {
  return lazySheets.get(ws)?.attr;
}

/** The zip part names of the lazy worksheets of the workbook (their rows were indexed one by one at load). */
export function lazyPartsOf(workbook: ExcelJS.Workbook | undefined): Set<string> {
  const parts = new Set<string>();
  if (!workbook) return parts;
  for (const ws of (workbook as unknown as XWorkbook).worksheets) {
    const lz = lazySheets.get(ws);
    if (lz) parts.add(lz.part);
  }
  return parts;
}

/**
 * The per-row part of the patch check for a row about to be edited in a lazy sheet: its cells are inside the row and
 * in order (what scanSheetPart checks for every row of a sheet that is not lazy). Throws LazyLimitError.
 */
function lazyRowCells(lz: LazySheet, i: number): void {
  const text = lz.buf.toString('latin1', lz.start[i], lz.end[i]);
  const open = text.indexOf('>');
  if (open < 0 || text[open - 1] === '/') return; // a row without cells
  const close = text.lastIndexOf('</row>');
  if (close < open) throw new LazyLimitError(`Row ${lz.num[i] + 1} is not in a form FileStudio can edit safely. Your file is not changed.`);
  try {
    parseRowCells(text.slice(open + 1, close), '', lz.num[i], 'the sheet');
  } catch (err) {
    if (err instanceof PatchError) throw new LazyLimitError(`Row ${lz.num[i] + 1} is not in a form FileStudio can edit safely (${err.message}). Your file is not changed.`);
    throw err;
  }
}

/** Test hook: the parts shared by the lazy sheets of a workbook (one of its worksheets). */
export function lazySharedOf(ws: object): LazyShared | undefined {
  return lazySheets.get(ws)?.shared;
}

/** How many worksheets of the workbook are lazy. */
export function lazySheetCount(workbook: ExcelJS.Workbook): number {
  let n = 0;
  for (const ws of (workbook as unknown as XWorkbook).worksheets) if (lazySheets.has(ws)) n++;
  return n;
}
