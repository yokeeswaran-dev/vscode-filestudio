// Custom editor providers for FileStudio.
//
//   SheetEditorProvider  - .xlsx  (CustomEditorProvider, ExcelJS workbook + edit stack)
//   TextViewerProvider   - .csv/.tsv/.psv/.ssv/.md (CustomTextEditorProvider, TextDocument is the source of truth)
//   DocxViewerProvider   - .docx  (EngineEditorProvider)
//   PdfViewerProvider    - .pdf   (EngineEditorProvider; pdf.js renders in the webview)
//   PptxViewerProvider   - .pptx  (EngineEditorProvider; slides are sent one at a time)
//
// All of them share getHtml() (strict CSP + nonce) and the message protocol below.

import type { CalcMarks, CellExpectation, CellStyle, PackageOp, Range, RowData, SaveReport, SelectionStats, WorkbookMeta } from './renderers/sheet';
import type { TaskMarker, TocEntry } from './renderers/markdown';
import type { PptxDeckMeta, PptxSlide, PptxSourceView } from './renderers/pptx';
import type { BorderSide, CondFormatInput, Edit, EditIntent, EditKind, FindQuery, NameInput, RowsChange, SheetId, SheetMeta, StyleDelta, ValidationInput } from './renderers/sheet';
import type { MdBlock, MdTextEdit } from './renderers/markdown';

import { execFile } from 'child_process';
import { createHash, randomBytes } from 'crypto';
import { constants as fsConstants, existsSync } from 'fs';
import { access, open as openFileHandle, stat as statPath } from 'fs/promises';
import * as fsp from 'fs/promises';
import * as os from 'os';
import * as path from 'path';
import * as vscode from 'vscode';
import {
  applyEdit,
  buildAndVerifyXlsx,
  checkPatchable,
  lazyPartsOf,
  CsvEditBlocked,
  CsvGridModel,
  csvDuplicateRows,
  csvFindPattern,
  xlsxFindPattern,
  csvQuotePolicy,
  excelNumberText,
  lazyTuning,
  replaceAllSteps,
  decodeCsvRecord,
  detectLossyFeatures,
  hardReadOnlyText,
  invertEdit,
  planEdit,
  xlsxTooLargeReason,
  editGrowsTooLarge,
  editGrowsBytesTooLarge,
  opsGrowthBytes,
  opsTextProblem,
  LazyLimitError,
  LazyRowError,
  expandToMerges,

  loadWorkbookLazy,
  xlsxEditCostBytes,
  lossyEditAnyway,
  SaveVerifyError,
  deepVerifyAllowed,
  saveWorker,
  detectSsvDelimiter,
  indexCsv,
  loadWorkbook,
  parseCsv,
  AUTOSUM_LAZY_ROWS,
  csvFillCells,
  csvMoveCells,
  planCsvEdit,
  shiftCsvIndex,
  workbookToModel,
  type CsvIndex,
  type CsvModel,
  type CsvQuotePolicy,
  type CsvToolOp,
  type CsvTextEdit,
  type GridSource,
  type PlanResult,
  type WorkbookModel,
} from './renderers/sheet';
// (v0.2.2 S4) xlsx structure edits: the host offers the P4 kinds, reads the structure facts and warms the planner.
import { CHART_LEGENDS, CHART_TYPES, chartRows, drawingRows, drawViews, loadDrawings, loadSparks, MAX_PICTURE_CHARS, PICTURE_MIMES, pictureUri, sparkRows, sparkViews, SPARK_TYPES, staleFeatures, type DrawIntent, type DrawPlace, type DrawView, type SparkView } from './renderers/sheet';
import { currentExpectations, ModelCalc, prepareStructureEdits, scanStructureFacts, withResultExpectations, XLSX_EDIT_LIMITS, XLSX_LAZY_EDIT_BYTES } from './renderers/sheet';
import { applyMdTextEdits, markdownAnchors, markdownBlocks, markdownFrontMatter, markdownHeadings, markdownLinks, type MdFrontChange, type MdFrontField, planMdFrontMatter, markdownWeight, MD_WEIGHT_LIMIT, mdLinkText, planMdFootnote, planMdTidyTable, planMdToc, renderMarkdown, verifyMdEdit, type RenderResult } from './renderers/markdown';
import { openDocxEngine, renderDocx, type DocxResult } from './renderers/docx';
import { checkPdf, PDF_HEADER_SEARCH_BYTES } from './renderers/pdf';
import { openPptxEngine, renderPptx, type PptxDocument as PptxDeck } from './renderers/pptx';
import {
  checkEngineBuild,
  engineOpShape,
  EngineRefusal,
  isEngineRefusal,
  type EditEngine,
  type EngineFormat,
  type EngineLoader,
  type EngineRunOptions,
  type EngineSnapshot,
  type EngineStep,
} from './renderers/engine';
import { finishMdExport, mdExportPage, mdLinkFrom, pictureDataUrl } from './renderers/md-export';
import { csvColumnFacts, csvColumnValues, CsvExportError, csvFilterKey, csvHiddenRows, exportCsv, type ColumnFacts, type CsvColumnFilter, type CsvExportFormat } from './renderers/csv-tools';

// ===== MESSAGE PROTOCOL (shared with media/viewer.js — keep in sync) =====

export type ViewKind = 'sheet' | 'csv' | 'markdown' | 'docx' | 'pdf' | 'pptx';

/** Delimited-text flavour of a 'csv' view, chosen by file extension (.csv auto-detects its delimiter). */
export type DelimitedFormat = 'csv' | 'tsv' | 'psv' | 'ssv';
/**
 * The mode a Markdown panel shows. 'wysiwyg' is the id of the mode users see as "Edit" (the id is kept so the protocol and
 * saved webview state stay valid). 'text' (0.2.4) is "Text edit": the Markdown source in this panel.
 */
export type MarkdownMode = 'preview' | 'wysiwyg' | 'text';
/** What `setMode` may ask for: a mode, or 'vscode' = switch this tab to VS Code's plain text editor. */
export type MarkdownModeRequest = MarkdownMode | 'vscode';

// ----- editing (v0.2.0) -----
// Declared once by track F (contract §2.7, D-062); later phases add handlers only. The host is the authority: every
// `edit` is checked again on the host (SHARED: EDIT GATE) and answered with exactly one `editResult`.

/** Why an edit was not applied (or why a document is not editable). Texts: EDIT_TEXT (SHARED: EDIT GATE). */
export type EditRejectCode = 'stale' | 'readOnly' | 'disabled' | 'lossy' | 'fidelity' | 'blocked' | 'invalid' | 'failed' | 'internal';

/** Whether a document can be edited now; sent in `init` / `invalidate` / `markdownUpdate` and as `editState`. */
export interface EditState {
  editable: boolean;
  /** Why not editable. */
  code?: EditRejectCode;
  /** User text, shown in the banner / status line. */
  reason?: string;
  /** lossy (xlsx) / fidelity (csv, Markdown WYSIWYG): the host offers "Edit anyway" (a modal it shows itself). */
  canEditAnyway?: { title: string; details: string[] };
  /** Intents this document supports now (the webview shows only these actions). */
  kinds?: EditKind[];
}

/** Replaces rows [start, end) of a sheet in the webview's row cache. */
export interface RowsPatch {
  sheetId: SheetId;
  start: number;
  end: number;
  rows: RowData[];
  styles: [number, CellStyle][];
}

/**
 * (0.2.1) Rows [start, end) of a sheet changed, but their new content is not sent: the webview drops them from its row cache and
 * asks (getRows) for the ones it shows. Used for edits over many rows, whose reply would block the host for seconds.
 */
export interface RowsStale {
  sheetId: SheetId;
  start: number;
  end: number;
  /** (0.2.5) Only the conditional formats of these rows may have changed: the webview keeps showing them until the new ones arrive. */
  keep?: true;
}

/** See `limits` of the Markdown init. */
export interface MdLimits {
  wysiwyg: boolean;
  reason?: string;
  weight?: number;
  text?: boolean;
}

/** (0.2.2) Settings of the Markdown Preview the webview applies itself (breaks, linkify, typographer change the html). */
export interface MdPreviewSettings {
  /** markdown.preview.lineHeight, when it is not VS Code's default (then FileStudio's own line heights are used). */
  lineHeight?: number;
  /** markdown.preview.fontSize (px) and fontFamily, only when the user set them (then FileStudio's own font is not used). */
  fontSize?: number;
  fontFamily?: string;
  /** fileStudio.markdown.doubleClickToTextEdit is on. */
  doubleClickToTextEdit?: boolean;
  /** (0.2.3) The "Full width" button of the toolbar is on: no reading column. */
  fullWidth?: boolean;
  /** (0.2.4) The width (px) of the contents panel, when the user changed it. */
  tocWidth?: number;
}

/** Every modal question the host asks (`ask()`); integration tests answer them through the test API. */
export type AskId =
  | 'editAnyway'
  | 'bakFailed'
  | 'diskChangedOnSave'
  | 'mergeClears'
  | 'validation'
  | 'dedupe'
  | 'sheetDelete'
  | 'fidelity'
  | 'ownerFile'
  | 'inPlaceNoBackup'
  | 'externalChange';

/** Extension -> webview. */
export type HostMessage =
  | {
      type: 'init';
      kind: 'sheet' | 'csv';
      fileName: string;
      meta: WorkbookMeta;
      readOnly: boolean;
      /** Banner text shown above the grid (e.g. lossy features), if any. */
      banner?: string;
      /** kind 'csv' only: which delimited format and the delimiter actually used (' ' = runs of spaces). */
      delimited?: { format: DelimitedFormat; delimiter: string };
      /** (v0.2.0) Host version of the document (one counter per document; +1 on every content change). */
      version?: number;
      /** (v0.2.0) Whether the grid may be edited; `readOnly` stays `!editState.editable`. */
      editState?: EditState;
      /** (0.2.3) kind 'sheet' only: the user chose a white page in dark themes. */
      whitePage?: boolean;
      /** (0.2.5) kind 'csv' only: the host answers `filter`, `columnFacts` and `csvExport` (also for a read-only file). */
      csvTools?: true;
    }
  | {
      type: 'init';
      kind: 'markdown';
      fileName: string;
      html: string;
      toc: TocEntry[];
      source: string;
      mode: MarkdownMode;
      /** TextDocument.version the html was rendered from. */
      version: number;
      /**
       * VS Code treats the document as read-only (a git: version, files.readonlyInclude, files.readonlyFromPermissions
       * with a read-only file): task checkboxes are disabled, and a toggleTask is refused. Also in markdownUpdate, which
       * follows a change of this state while the file is open (a settings change).
       */
      readOnly?: boolean;
      /** (v0.2.0) Whether FileStudio may change the document (task toggles, WYSIWYG); `readOnly` = `!editState.editable`. */
      editState?: EditState;
      /** (v0.2.0, P6) Top-level blocks of `source` for the WYSIWYG editor. */
      blocks?: MdBlock[];
      /** (v0.2.0, P6) Line break of the document. */
      eol?: '\n' | '\r\n';
      /** (v0.2.0, P6) Whether WYSIWYG can be used for this document (and why not). `weight` (0.2.1): how costly the editor finds it. `text` false (0.2.4): too large for Text edit too. */
      limits?: MdLimits;
      /** (v0.2.0, P6) Webview URI base for relative resources in WYSIWYG mode. */
      resourceBase?: string;
      /** (0.2.2) The settings the Preview follows; also in markdownUpdate. */
      preview?: MdPreviewSettings;
      /** (0.2.2) Only on the way back from Text edit: the source line the text editor showed at the top. */
      startLine?: number;
      /** (0.2.2) Only on the way back from Text edit: the mode the user left in (`mode` is Preview when Edit is off now). */
      returnMode?: MarkdownMode;
      /** (0.2.2) The answer to `reloadPage`: a second failure shows the Preview instead of loading the page again. */
      reloaded?: true;
    }
  | {
      type: 'init';
      kind: 'docx';
      fileName: string;
      html: string;
      /** Conversion warnings from mammoth (shown collapsed). */
      warnings: string[];
      /** (0.2.5) docx, pdf, pptx: only when the format can be edited (then the page may offer Edit). */
      editState?: EditState;
    }
  | {
      /**
       * PDF view. `source.uri` is a webview URI of the file (pdf.js range-loads it; preferred for file: documents);
       * `source.data` carries the bytes when the document cannot be served as a webview resource (git:, virtual FS).
       */
      type: 'init';
      kind: 'pdf';
      fileName: string;
      source: { uri: string } | { data: Uint8Array };
      fileSize: number;
      banner?: string;
      editState?: EditState;
    }
  | {
      /** PPTX view: deck outline only; slides are fetched with getSlide. */
      type: 'init';
      kind: 'pptx';
      fileName: string;
      deck: PptxDeckMeta;
      banner?: string;
      editState?: EditState;
    }
  | {
      /** Reply to getSlide (`reqId` / `index` echo the request). */
      type: 'slide';
      reqId: number;
      index: number;
      slide: PptxSlide;
    }
  | {
      /**
       * Reply to getRows. `styles` carries style-table entries first used by these rows. With `c0` / `c1` (echoed
       * from the request) the rows hold only the cells of those columns: not for the grid's row cache.
       */
      type: 'rows';
      reqId: number;
      sheet: number;
      start: number;
      end: number;
      c0?: number;
      c1?: number;
      rows: RowData[];
      styles: [number, CellStyle][];
      /** (v0.2.0) Document version the rows were read from (the webview drops older ones). */
      version?: number;
      /** (v0.2.0) Sheet the rows belong to (the webview drops rows of a sheet it did not ask for). */
      sheetId?: SheetId;
    }
  /**
   * (0.2.5) The pictures and charts of a sheet: after its first rows, and again when they change. `media`: the pictures this
   * panel does not have yet, by id (a data: URI, or the index of the same picture in the sheet's `meta.images`).
   */
  | { type: 'drawings'; sheetId: SheetId; version: number; items: DrawView[]; sparks?: SparkView[]; media?: Record<string, string | number> }
  /**
   * Reply to getStats. Besides the numbers, `stats.errors` counts error cells (then the status bar shows only Count,
   * like Excel) and `stats.text` has Sum / Average / Min / Max in the number format of the first numeric cell (dates,
   * percentages, currency; absent for General). See SelectionStats in renderers/sheet.ts.
   */
  | { type: 'stats'; reqId: number; stats: SelectionStats }
  | {
      /** Data changed (CSV text edited elsewhere, file reloaded): drop the row cache, re-request visible rows. */
      type: 'invalidate';
      meta?: WorkbookMeta;
      /**
       * xlsx reload: the lossy-content banner of the reloaded file (null = none), so it follows content added or
       * removed on disk (a chart). Absent = keep the banner as it is (CSV).
       */
      banner?: string | null;
      /** (v0.2.0) Host version of the document after the change. */
      version?: number;
      /** (v0.2.0) Edit state after the change. */
      editState?: EditState;
      /** (v0.2.2) The change is this panel's own structural edit: its open cell editor and queued edits stay. */
      editId?: number;
    }
  /**
   * `readOnly`: as in the markdown init (sent again with every update, so a change of the state reaches the view).
   * (v0.2.0) `editState`, `blocks`, `eol`: as in the markdown init; `html` may be '' while the panel is in WYSIWYG.
   */
  | {
      type: 'markdownUpdate';
      /** (0.2.4) Set in Text edit, where html is ''. */
      mode?: 'text';
      html: string;
      toc: TocEntry[];
      source: string;
      version: number;
      readOnly?: boolean;
      editState?: EditState;
      blocks?: MdBlock[];
      eol?: '\n' | '\r\n';
      /** (v0.2.0, P6) As in the markdown init (additive, decisions P6-12). */
      limits?: { wysiwyg: boolean; reason?: string };
      resourceBase?: string;
      preview?: MdPreviewSettings;
    }
  /**
   * A link to the document itself was followed (`readme.md#usage` in readme.md, `file:///C:/x/self.docx#intro` in
   * self.docx): scroll the markdown / docx view to `fragment` (decoded; '' = the top), like an in-page `#usage` link.
   * (0.2.2) Also sent to the view a link to another Markdown file opened. `line`: the source line a `#L10` link means, used
   * when the document has no such heading. `opened`: the link opened this view, so there is no earlier place to go back to.
   */
  | { type: 'scrollToFragment'; fragment: string; line?: number; opened?: true }
  | {
      /**
       * Answer to every toggleTask (`line` / `version` echo the request). `applied`: the document now has the requested
       * state (the edit was made, or it already had it); its rendering (markdownUpdate) is sent or follows. Otherwise
       * the toggle was refused (`reason`, e.g. the document changed since the click, or it is read-only) and the
       * checkbox should show the document's state again. `documentVersion`: TextDocument.version after handling the toggle.
       */
      type: 'toggleTaskResult';
      line: number;
      version: number;
      applied: boolean;
      documentVersion: number;
      reason?: string;
    }
  | {
      type: 'error';
      message: string;
      detail?: string;
      /** csv/md: offer "Reopen as Text". xlsx/docx/pdf/pptx: offer "Reveal in Explorer" instead. */
      canReopenAsText: boolean;
    }
  // ---------- (v0.2.0) editing: declared by track F, handled by P1-P6 ----------
  /** Answer to one `edit` (exactly one per edit): applied, with the new version and the changed rows. */
  | {
      type: 'editResult';
      editId: number;
      accepted: true;
      version: number;
      patches?: RowsPatch[];
      /** (0.2.1, additive) Rows changed by a big edit: the webview drops them from its row cache and asks for the visible ones again (see RowsStale). */
      stale?: RowsStale[];
      /** (P2, additive) Meta of the sheets whose used range changed (replaces them by id, like `patch.sheets`). */
      sheets?: SheetMeta[];
      select?: { sheetId: SheetId; range: Range };
      /** (0.2.5) csvTool: what was done, for the status line. */
      done?: string;
      /** (0.2.2, additive) xlsx Replace All: how many cells it changed. */
      replaced?: number;
      /** (0.2.5) docx, pptx, pdf: what the engine changed (absent: nothing). */
      change?: unknown;
    }
  /** Answer to one `edit`: not applied; the webview rolls back its overlay and shows `reason` in the status line. */
  | {
      type: 'editResult';
      editId: number;
      accepted: false;
      code: EditRejectCode;
      reason: string;
      version: number;
      where?: string[];
      /** (0.2.4, additive) md Text edit: the characters the encoding of the file cannot hold. The page sends the rest without them. */
      lost?: string[];
    }
  /**
   * Content changed by another panel, undo/redo or recalc. `sheets` replaces those sheets' meta (by id) without
   * dropping the row cache.
   */
  | { type: 'patch'; version: number; patches: RowsPatch[]; stale?: RowsStale[]; sheets?: SheetMeta[]; styles?: [number, CellStyle][] }
  | { type: 'editState'; state: EditState }
  /** (0.2.2) Markdown: a font setting changed in Edit mode, or (0.2.3) Full width in another panel. Not a markdownUpdate: that one could cross an edit on its way. */
  | { type: 'previewSettings'; preview: MdPreviewSettings }
  /**
   * (0.2.5) Recalculation: `busy` (sent when it takes longer than RECALC_NOTICE_MS) with the formulas done so far; at the end
   * the first cell of a circular reference, or `failed` (the edit stays, the formulas are marked).
   */
  | { type: 'recalcState'; busy: boolean; done?: number; total?: number; circular?: string; failed?: boolean; stopped?: true }
  /** P3/P4: answer to `find`. */
  | {
      type: 'findResult';
      reqId: number;
      version: number;
      matches: { sheetId: SheetId; r: number; c: number }[];
      total: number;
      /** (0.2.2, additive) An xlsx 'next' / 'prev' stops at its match: `total` was not counted ('all' counts). */
      totalUnknown?: true;
      truncated: boolean;
      error?: string;
    }
  /** P4: answer to `filter`. */
  | {
      type: 'filterResult';
      reqId: number;
      version: number;
      sheetId: SheetId;
      values?: { text: string; count: number }[];
      hidden?: [start: number, end: number][];
      truncated?: boolean;
      /** The request could not be read (a read is never left unanswered). */
      error?: string;
    }
  /** (0.2.5) csv: answer to `columnFacts`. */
  | { type: 'columnFactsResult'; reqId: number; col: number; facts?: ColumnFacts; error?: string }
  /** P4 auto-fit: answer to `measure` (the longest texts of a row / column). */
  | { type: 'columnTexts'; reqId: number; version: number; sheetId: SheetId; axis: 'row' | 'col'; index: number; texts: { text: string; s?: number }[]; error?: string }
  /** P6 WYSIWYG: send pending typing now (answered by `edit` messages, then `flushed`). */
  | { type: 'flushRequest'; id: number }
  /**
   * (0.2.5) docx, pptx, pdf: answer to `startEdit` (the engine's model and the ops it takes, or why the file stays view-only). Also
   * sent when the editor must replace its state: after a refused edit, a revert, a reload from disk.
   */
  | { type: 'editModel'; version: number; model: unknown; ops: string[]; error?: undefined }
  | { type: 'editModel'; version: number; error: { code: EditRejectCode; reason: string } }
  /** (0.2.5) docx, pptx, pdf: another panel's edit, or an undo / redo (to every panel in the editor). */
  | { type: 'engineChange'; version: number; change: unknown; origin: 'edit' | 'undo' | 'redo' }
  /** (0.2.5) Answer to `engineRead`. */
  | { type: 'engineReadResult'; reqId: number; version: number; result?: unknown; error?: string }
  /** (0.2.5) pptx: answer to `pickSlides`: the slides of the chosen file, or why they cannot be used. Nothing comes when no file was chosen. */
  | { type: 'slideSource'; name: string; source?: PptxSourceView; error?: string }
  /** (0.2.5) Answer to `mdTool`: what happened, or why nothing did. The new text comes as a `markdownUpdate`. */
  | { type: 'mdToolResult'; text: string; refused?: boolean }
  /** (0.2.5) Answer to `mdFront`: the fields of the front matter for the form, or why there is no form. */
  | { type: 'mdFrontFields'; version: number; fields: MdFrontField[]; reason?: string }
  /** (0.2.5) Answer to `mdCheckLinks`: what leads nowhere. `web`: links to web pages, `skipped`: other places that were not looked at, `late`: places that did not answer in time. */
  | { type: 'mdLinkReport'; broken: { line: number; href: string; picture: boolean; why: string }[]; checked: number; web: number; skipped: number; late?: number; problem?: string }
  /** (0.2.5) The document as HTML with numbered pictures: the page cleans it, draws its diagrams and answers with `mdExported`. */
  | { type: 'mdExportRender'; id: number; html: string }
  /** (0.2.5) Answer to `addPicture`: the link to put at the caret (`markdown`: the same as source), or only `text` (refused; '' = cancelled). */
  | { type: 'mdPicture'; text: string; link?: { src: string; alt: string; markdown: string } }
  /** (0.2.2 M6) Only to the tab of one Mermaid diagram (openDiagramTab): the diagram to show, instead of an `init`. */
  | { type: 'diagram'; fileName: string; index: number; source: string };

/** Webview -> extension. */
export type WebviewMessage =
  | { type: 'ready' }
  /**
   * Rows [start, end) of a sheet. Optional `c0` / `c1`: only the cells of columns c0..c1 (inclusive), e.g. to copy
   * a few columns of a large sheet without converting every cell of its rows.
   */
  | { type: 'getRows'; reqId: number; sheet: number; start: number; end: number; c0?: number; c1?: number; sheetId?: SheetId }
  /** (v0.2.0) `sheetId` (getRows too): the host resolves the sheet by id when given; `sheet` stays for 0.1.2. */
  | { type: 'getStats'; reqId: number; sheet: number; ranges: Range[]; sheetId?: SheetId }
  /** (0.2.3) xlsx: the "White page" button. The choice is kept for every workbook. */
  | { type: 'setWhitePage'; on: boolean }
  /** External URL (http/https/mailto), a path relative to the document, or a workspace file. */
  | { type: 'openLink'; href: string }
  /**
   * Markdown task checkbox toggled; `line` is the 0-based source line from data-line, `version` the TextDocument.version
   * of the rendering it was clicked in. Always answered with toggleTaskResult.
   */
  | { type: 'toggleTask'; line: number; checked: boolean; version: number }
  /** PPTX: one slide of the deck (0-based). Answered with 'slide' (or 'error' for a bad index / parse failure). */
  | { type: 'getSlide'; reqId: number; index: number }
  | { type: 'reopenAsText' }
  | { type: 'revealInExplorer' }
  | { type: 'log'; level: 'info' | 'warn' | 'error'; message: string }
  // ---------- (v0.2.0) editing: declared by track F, handled by P1-P6 ----------
  /**
   * One user action = one edit = one VS Code undo step. Always answered with exactly one `editResult` (same `editId`).
   * `then: 'save'`: save the document after the edit was applied (Ctrl+S while the cell editor is open).
   */
  | { type: 'edit'; editId: number; baseVersion: number; intent: EditIntent; then?: 'save' }
  /** "Edit anyway" was clicked: the host shows its own modal (lossy xlsx / fidelity csv, md); this is never consent. */
  | { type: 'editAnyway' }
  /** P3/P4: find cells (answered with `findResult`). */
  | { type: 'find'; reqId: number; query: FindQuery; from?: { sheetId: SheetId; r: number; c: number }; direction: 'next' | 'prev' | 'all' }
  /**
   * P4: list a column's values (no `keep`, no `drop`), filter to `keep`, or clear the filter (`keep` null). (0.2.2, additive)
   * `drop`: hide only these values (the value list was cut, so `keep` cannot name every value that stays).
   */
  | { type: 'filter'; reqId: number; sheetId: SheetId; col: number; keep?: string[] | null; drop?: string[] }
  /** (0.2.5) csv: counts and sums of a column (answered with `columnFactsResult`). */
  | { type: 'columnFacts'; reqId: number; col: number }
  /** (0.2.5) csv: save the table as a new file. The host asks where. */
  | { type: 'csvExport'; format: CsvExportFormat }
  /** P4 auto-fit: the longest texts of a row / column (answered with `columnTexts`). */
  | { type: 'measure'; reqId: number; sheetId: SheetId; axis: 'row' | 'col'; index: number }
  /** P6 WYSIWYG; P2 grid while an edit is in flight (D-067). The host runs it after the queued edits. */
  | { type: 'command'; id: 'undo' | 'redo' | 'save' }
  /** (0.2.1 B5) The user typed into the xlsx cell editor: the tab is marked unsaved, so closing it asks first. Never changes the file. */
  | { type: 'draftTyped' }
  /**
   * P6: switch the Markdown mode of this panel; 'vscode' reopens this tab in VS Code's text editor (also 'text' when this panel
   * cannot show Text edit). `line` (these two only): the source line at the top of the panel; the text editor shows it at the top.
   */
  | { type: 'setMode'; mode: MarkdownModeRequest; line?: number }
  /** (0.2.3) Markdown: the "Full width" button. The choice is kept for every Markdown file. */
  | { type: 'setFullWidth'; on: boolean }
  /** (0.2.4) Markdown: the width (px) of the contents panel, kept for every Markdown file; null = the normal one. */
  | { type: 'setTocWidth'; width: number | null }
  /** (0.2.4) A program file of the page did not load (startScript, or a later file of the PDF view): load the page again, once. */
  | { type: 'startFailed' }
  /** (0.2.2) The editor of Edit (or of Text edit: `mode`) did not load: load the page again and open it at `line`. A page cannot load a broken module twice. */
  | { type: 'reloadPage'; line?: number; mode?: 'text' }
  /** P6 WYSIWYG: answer to `flushRequest`, sent after the flush's edit message. */
  /** `ok` false (0.2.4): some typing is still only in the page (its edit was refused, or is not answered yet). */
  | { type: 'flushed'; id: number; ok?: false }
  /** (0.2.1 D5) Save a Mermaid diagram as an image: `data` is the SVG text, or the PNG bytes as base64. The host asks where. */
  | { type: 'saveDiagram'; format: 'svg' | 'png'; name: string; data: string }
  /** (0.2.5) Save a chart of a worksheet as a picture: `data` is the PNG as base64. The host asks where. */
  | { type: 'saveChart'; name: string; data: string }
  /** (0.2.5) Edit / Text edit: write or update the table of contents, or tidy the table, at `line` (0-based). After a flush; answered with `mdToolResult`. */
  | { type: 'mdTool'; op: 'toc' | 'tidyTable' | 'footnote'; line: number; ch?: number }
  /** (0.2.5) Save as HTML: the host shows the save dialog, then asks the page with `mdExportRender`. */
  | { type: 'mdExport' }
  /** (0.2.5) Looks whether the files and headings that the links and pictures name are there. Answered with `mdLinkReport`. */
  | { type: 'mdCheckLinks' }
  /** (0.2.5) The front matter as a form: ask for its fields, write the changed ones (answered with `mdToolResult`). */
  | { type: 'mdFront' }
  | { type: 'mdFrontSave'; version: number; changes: MdFrontChange[] }
  | { type: 'mdExported'; id: number; html: string }
  /** (0.2.5) Edit / Text edit: a picture for the document. With `data` (base64): a pasted one; without: the host shows the open dialog. Answered with `mdPicture`. */
  | { type: 'addPicture'; name?: string; data?: string }
  /** (0.2.2 M6) Show a Mermaid diagram in its own tab: its number in the document (1 = the first) and its source. */
  | { type: 'openDiagram'; index: number; source: string }
  /** (0.2.5) docx, pptx, pdf: the Edit switch (answered with `editModel`), and back to the Preview (an `init` follows when it is out of date). */
  | { type: 'startEdit' }
  | { type: 'stopEdit' }
  /** (0.2.5) docx, pptx, pdf: a question to the engine that changes nothing (answered with `engineReadResult`). */
  | { type: 'engineRead'; reqId: number; query: Record<string, unknown> }
  /** (0.2.5) pdf: save these pages (ids of the edit model) as a new PDF. The host asks where. */
  | { type: 'extractPages'; pages: string[] }
  /** (0.2.5) pptx: asks for another presentation to take slides from (`slideSource`). */
  | { type: 'pickSlides' }
  /** (0.2.5) pptx: a slide (from 1) as a PNG, to be saved where the user wants it. */
  | { type: 'saveSlidePicture'; slide: number; data: Uint8Array }
  /** (0.2.5) pptx: the slide show starts or ends. A page cannot fill the screen itself: the host takes VS Code's Zen Mode for it. */
  | { type: 'present'; on: boolean; /** At the end: VS Code was in Zen Mode before the show. */ keep?: true }
  /** (0.2.5) pdf: save each part as a new PDF. The host asks for the folder and makes the names. */
  | { type: 'splitPages'; parts: { pages: string[]; title?: string }[] }
  /** (0.2.5) pdf: a picture of one page (its number, PNG), or the text of the pages, as a file. The host asks where. */
  | { type: 'savePdfAs'; format: 'png'; page: number; data: Uint8Array }
  | { type: 'savePdfAs'; format: 'txt'; text: string };

// ===== IMPLEMENTATION =====

// ===== SHARED: VIEW TYPES & COMMANDS =====

/** viewType of every custom editor contributed in package.json. */
export const VIEW_TYPES = {
  sheet: 'fileStudio.sheet',
  csv: 'fileStudio.csv',
  markdown: 'fileStudio.markdown',
  docx: 'fileStudio.docx',
  pdf: 'fileStudio.pdf',
  pptx: 'fileStudio.pptx',
} as const satisfies Record<ViewKind, string>;

export type ViewType = (typeof VIEW_TYPES)[ViewKind];

const KIND_BY_EXTENSION: ReadonlyMap<string, ViewKind> = new Map<string, ViewKind>([
  ['.xlsx', 'sheet'],
  ['.csv', 'csv'],
  ['.tsv', 'csv'],
  ['.psv', 'csv'],
  ['.ssv', 'csv'],
  ['.md', 'markdown'],
  ['.markdown', 'markdown'],
  ['.docx', 'docx'],
  ['.pdf', 'pdf'],
  ['.pptx', 'pptx'],
  ['.pptm', 'pptx'],
  ['.ppsx', 'pptx'],
  ['.ppsm', 'pptx'],
  ['.potx', 'pptx'],
  ['.potm', 'pptx'],
]);

/** File extension of a resource, lower-case with the dot ('' when it has none). */
function extensionOf(uri: vscode.Uri): string {
  return path.posix.extname(uri.path).toLowerCase();
}

/** Which viewer handles a file, judged by its extension (case-insensitive). */
export function viewKindForUri(uri: vscode.Uri): ViewKind | undefined {
  return KIND_BY_EXTENSION.get(extensionOf(uri));
}

/** Custom editor viewType for a file (used by the `fileStudio.openWith` command), or undefined if unsupported. */
export function viewTypeForUri(uri: vscode.Uri): ViewType | undefined {
  const kind = viewKindForUri(uri);
  return kind === undefined ? undefined : VIEW_TYPES[kind];
}

/** Display name of a resource (last path segment). */
export function fileNameOf(uri: vscode.Uri): string {
  return path.posix.basename(uri.path) || uri.toString(true);
}

function isTextViewerTab(tab: vscode.Tab, uri: vscode.Uri): boolean {
  const input = tab.input;
  return (
    input instanceof vscode.TabInputCustom &&
    (input.viewType === VIEW_TYPES.csv || input.viewType === VIEW_TYPES.markdown) &&
    input.uri.toString() === uri.toString()
  );
}

function tabGroupFor(viewColumn: vscode.ViewColumn | undefined): vscode.TabGroup {
  const groups = vscode.window.tabGroups;
  return (viewColumn !== undefined && groups.all.find((g) => g.viewColumn === viewColumn)) || groups.activeTabGroup;
}

/**
 * Replaces the FileStudio editor of a CSV/TSV/PSV/SSV/Markdown file with VS Code's text editor (in the same editor
 * group, in place: closing a dirty tab could revert it). The TextDocument is shared, so unsaved changes carry over.
 * Binary formats (xlsx/docx/pdf/pptx) are refused. Typing a Markdown panel has not sent yet is asked for first: the swap
 * destroys the page. When it does not come, the tab stays open and a message says so (false).
 */
export async function reopenAsText(uri: vscode.Uri, viewColumn?: vscode.ViewColumn): Promise<boolean> {
  const kind = viewKindForUri(uri);
  if (kind === 'sheet' || kind === 'docx' || kind === 'pdf' || kind === 'pptx') {
    void vscode.window.showInformationMessage(
      `"${fileNameOf(uri)}" is a binary file. Reopen as Text is available for CSV, TSV, PSV, SSV and Markdown files.`,
    );
    return false;
  }
  const column = tabGroupFor(viewColumn).viewColumn;
  for (const [session, flush] of mdFlushers) {
    if (session.panel.viewColumn !== column || !isSameFile(session.uri, uri) || (await flush())) continue;
    void vscode.window.showWarningMessage(MD_TEXT_EDIT_NOT_FLUSHED);
    return false;
  }
  const ours = tabGroupFor(column).tabs.find((tab) => isTextViewerTab(tab, uri));
  if (ours) {
    // Closing a dirty FileStudio tab asks Save / Don't Save, and "Don't Save" reverts the shared TextDocument.
    // VS Code's own "Reopen Editor With Text Editor" swaps the editor in place: no prompt, unsaved changes kept.
    await vscode.commands.executeCommand('vscode.openWith', uri, (ours.input as vscode.TabInputCustom).viewType, column);
    const active = vscode.window.tabGroups.activeTabGroup.activeTab;
    if (active && isTextViewerTab(active, uri)) {
      await vscode.commands.executeCommand('workbench.action.reopenTextEditor');
      return true;
    }
  }
  await vscode.commands.executeCommand('vscode.openWith', uri, 'default', column);
  return true;
}

/**
 * Reveals a document in the OS file manager (falls back to the VS Code explorer for non-file schemes). A Git version
 * of a file (`git:` URI, e.g. the left side of "Open Changes") reveals its working file.
 */
export async function revealInOS(uri: vscode.Uri): Promise<void> {
  const target = gitVersionOf(uri)?.workingFile ?? uri;
  try {
    await vscode.commands.executeCommand(target.scheme === 'file' ? 'revealFileInOS' : 'revealInExplorer', target);
  } catch (err) {
    logError(`Could not reveal ${target.toString(true)}`, err);
  }
}

// ===== SHARED: HTML SHELL & CSP =====

/** Random nonce for the script tag (base64 of 16 random bytes). */
export function createNonce(): string {
  return randomBytes(16).toString('base64');
}

/**
 * The webview Content-Security-Policy. 'unsafe-inline' styles are required by KaTeX, mermaid and inline cell styles.
 * Remote (https:) images and media are allowed in the markdown preview only (badges, hosted pictures); workbook,
 * Word and slide content is embedded as data: URIs. The PDF view also runs the pdf.js worker, which the webview
 * creates from a blob: URL of the worker script shipped in dist/ (`worker-src blob:`; the file itself is fetched
 * through connect-src). Frames, form submission and <base> are refused by the policy itself, not only by the
 * sanitizer and the webview's event handlers.
 */
export function buildCsp(cspSource: string, nonce: string, kind: ViewKind): string {
  const remote = kind === 'markdown' ? ' https:' : '';
  const workers = kind === 'pdf' ? 'worker-src blob:; ' : '';
  return (
    `default-src 'none'; img-src ${cspSource} data: blob:${remote}; media-src ${cspSource} data:${remote}; ` +
    `style-src ${cspSource} 'unsafe-inline'; font-src ${cspSource} data:; script-src 'nonce-${nonce}' ${cspSource}; ` +
    `connect-src ${cspSource}; ${workers}frame-src 'none'; child-src 'none'; form-action 'none'; base-uri 'none';`
  );
}

export function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/** Minimal escaping for a double-quoted attribute value (keeps the CSP's single quotes readable). */
function escapeAttribute(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/"/g, '&quot;');
}

/** Folders every webview may load from: the bundled viewer (dist/) and our stylesheet (media/). */
function baseResourceRoots(extensionUri: vscode.Uri): vscode.Uri[] {
  return [vscode.Uri.joinPath(extensionUri, 'dist'), vscode.Uri.joinPath(extensionUri, 'media')];
}

function webviewOptions(localResourceRoots: vscode.Uri[]): vscode.WebviewOptions {
  return { enableScripts: true, enableCommandUris: false, localResourceRoots };
}

/**
 * Runs before dist/viewer.js. A tab that closes while its files load leaves them cut short in VS Code's cache, and every
 * new page of the same editor gets them again: then this clears the cache and asks the host for a new page. The two
 * custom properties are the last rules of the style sheets; viewer.js takes the API only when all its files are whole.
 */
function startScript(): string {
  return `(() => {
  const api = acquireVsCodeApi();
  const style = getComputedStyle(document.documentElement);
  const styled = 'again' in document.body.dataset || ['--fv-lib-css', '--fv-main-css'].every((name) => style.getPropertyValue(name));
  let started = false;
  globalThis.acquireVsCodeApi = () => {
    started = true;
    return styled ? api : { postMessage() {}, getState() {}, setState() {} };
  };
  const again = async () => {
    try {
      for (const name of await caches.keys()) if (name.startsWith('vscode-resource-cache')) await caches.delete(name);
    } catch {}
    api.postMessage({ type: 'startFailed' });
  };
  if (!styled) return void again();
  for (const type of ['load', 'error']) document.addEventListener(type, (event) => event.target.type === 'module' && !started && again(), true);
})();`;
}

/**
 * The static page every viewer starts from. `#app` shows a loading message until media/viewer.js takes over; if the
 * script never runs, a hint appears after a few seconds (pure CSS) so the panel is never silently blank. The hint is
 * visibility-hidden until then, so screen readers do not announce the failure text on every open.
 */
export function getHtml(webview: vscode.Webview, extensionUri: vscode.Uri, kind: ViewKind, fileName = ''): string {
  const nonce = createNonce();
  const csp = buildCsp(webview.cspSource, nonce, kind);
  const asset = (...segments: string[]): string =>
    escapeAttribute(webview.asWebviewUri(vscode.Uri.joinPath(extensionUri, ...segments)).toString());
  const name = escapeHtml(fileName || 'file');

  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta http-equiv="Content-Security-Policy" content="${escapeAttribute(csp)}">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>${name}</title>
<link rel="stylesheet" href="${asset('dist', 'viewer.css')}">
<link rel="stylesheet" href="${asset('media', 'viewer.css')}">
<style>
  .fv-boot-hint { visibility: hidden; animation: fv-boot-reveal 0s linear 10s forwards; }
  @keyframes fv-boot-reveal { to { visibility: visible; } }
</style>
</head>
<body data-kind="${kind}">
<div id="app">
  <div class="fv-boot" role="status" aria-live="polite">
    <p class="fv-boot-message">Loading ${name}…</p>
    <p class="fv-boot-hint">Still loading. Large files can take a while; if nothing appears, the viewer could not start. See the "FileStudio" output channel (View &gt; Output) for details, or reopen the file with another editor.</p>
  </div>
</div>
<noscript><p class="fv-boot">FileStudio needs JavaScript to display ${name}.</p></noscript>
<script nonce="${nonce}">${startScript()}</script>
<script type="module" nonce="${nonce}" src="${asset('dist', 'viewer.js')}"></script>
</body>
</html>`;
}

// ===== SHARED: MESSAGING & LINKS =====

/** If the webview has not sent 'ready' this long after becoming visible, the viewer script most likely failed. */
const READY_TIMEOUT_MS = 10_000;
/** Index bound for rows/columns/sheets in requests (CSV files may exceed Excel's 1,048,576 rows). */
const MAX_INDEX = 0x7fffffff;
const MAX_ROWS_PER_REQUEST = 10_000;
const MAX_STATS_RANGES = 1_024;
const MAX_HREF_LENGTH = 8_192;
/** (0.2.1 D5) Largest diagram image the webview may send to be saved (the SVG text, or the PNG as base64). */
const MAX_DIAGRAM_IMAGE_LENGTH = 32 * 1024 * 1024;
/** (0.2.5) Largest picture that is put beside a Markdown file. */
const MD_PICTURE_MAX_BYTES = 20 * 1024 * 1024;
/** (0.2.2 M6) Longest diagram source for the diagram tab (Mermaid itself draws at most 50,000 characters). */
const MAX_DIAGRAM_SOURCE_LENGTH = 200_000;
const MAX_LOG_LENGTH = 10_000;
/** (0.2.2) setMode text: a `line` at or above this is dropped. */
const MD_MAX_LINE = 10_000_000;

type MessageOf<T extends WebviewMessage['type']> = Extract<WebviewMessage, { type: T }>;

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/** Integer in [min, max] (truncated and clamped), or undefined when `value` is not a finite number. */
function toInt(value: unknown, min: number, max: number): number | undefined {
  if (typeof value !== 'number' || !Number.isFinite(value)) return undefined;
  return Math.min(max, Math.max(min, Math.trunc(value)));
}

function toRange(value: unknown): Range | undefined {
  if (!isRecord(value)) return undefined;
  const r0 = toInt(value.r0, 0, MAX_INDEX);
  const c0 = toInt(value.c0, 0, MAX_INDEX);
  const r1 = toInt(value.r1, 0, MAX_INDEX);
  const c1 = toInt(value.c1, 0, MAX_INDEX);
  if (r0 === undefined || c0 === undefined || r1 === undefined || c1 === undefined) return undefined;
  return { r0: Math.min(r0, r1), c0: Math.min(c0, c1), r1: Math.max(r0, r1), c1: Math.max(c0, c1) };
}

// ----- edit messages (v0.2.0, contract §2.7) -----
// Shape and limits of every editing message. Unlike the read requests above, numbers in an `edit` are never clamped
// or truncated (row -1 must not become row 0): a value out of range makes the whole edit `invalid`. The meaning is
// checked again by the phase's planner (planEdit / planCsvEdit / Markdown checks).

/** Limits of `parseWebviewMessage` for editing messages (contract §2.7). */
export const EDIT_LIMITS = {
  /** Cells in one setCells. */
  cells: 1_000_000,
  /** Characters of one cell value: xlsx (Excel's limit) and csv. */
  xlsxValueChars: 32_767,
  csvValueChars: 1024 * 1024,
  /** All text of one edit together. */
  totalChars: 16 * 1024 * 1024,
  ranges: 1_000,
  /** Rows / columns inserted or deleted at once (Excel's row count). */
  count: 1_048_576,
  /** FindQuery.text and the replace text. */
  findChars: 1_000,
  /** Markdown text edits in one mdText, and their characters (oldText + text). */
  mdEdits: 256,
  mdChars: 4 * 1024 * 1024,
  sheetNameChars: 31,
  /** OOXML number format codes (Excel's limit). */
  numFmtChars: 255,
  /** Values in one filter `keep` list. */
  filterValues: 1_000_000,
  /** Largest row height / column width in px. */
  sizePx: 65_535,
} as const;

/** Excel's last row / column (0-based): a bound for xlsx (kind 'sheet') positions. */
const XLSX_MAX_ROW = 1_048_575;
const XLSX_MAX_COL = 16_383;
/** xlsx: 's' + the <sheet sheetId> attribute; csv: 'csv' (SheetId, contract §2.1). */
const SHEET_ID_RE = /^(?:s[0-9]{1,10}|csv)$/;
const ARGB_RE = /^[0-9A-F]{8}$/i;
/** C0 and C1 control characters and DEL (not allowed in sheet names). */
const CONTROL_CHAR_RE = /[\u0000-\u001F\u007F-\u009F\uFFFE\uFFFF]/;
/** C0 controls and U+FFFE / U+FFFF: not allowed in XML text (numFmt is written into styles.xml). */
const XML_INVALID_RE = /[\u0000-\u001F\uFFFE\uFFFF]/;
/** A UTF-16 surrogate without its partner: UTF-8 would silently store U+FFFD instead (D-071). */
const LONE_SURROGATE_RE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;
const BORDER_STYLES = ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair'] as const;

/** A refused editing message: `message` is the user text of the `editResult` (code 'invalid'). */
class EditShapeError extends Error {}

function badEdit(reason: string = EDIT_TEXT.invalid): never {
  throw new EditShapeError(reason);
}

/** An integer in [0, max] exactly as sent (no truncation, no clamping), or undefined. */
function toIndex(value: unknown, max: number): number | undefined {
  return typeof value === 'number' && Number.isInteger(value) && value >= 0 && value <= max ? value : undefined;
}

function toSheetId(value: unknown): SheetId | undefined {
  return typeof value === 'string' && SHEET_ID_RE.test(value) ? value : undefined;
}

function editIndex(value: unknown, max: number): number {
  return toIndex(value, max) ?? badEdit();
}

function editBool(value: unknown): boolean {
  return typeof value === 'boolean' ? value : badEdit();
}

/** A sheet id; when the view kind is known, 'csv' for a CSV view and s<n> for a workbook view (nothing else). */
function editSheetId(value: unknown, kind?: ViewKind): SheetId {
  const id = toSheetId(value) ?? badEdit();
  if (kind === 'csv' ? id !== 'csv' : kind === 'sheet' && id === 'csv') badEdit();
  return id;
}

function editEnum<T extends string>(value: unknown, values: readonly T[]): T {
  return typeof value === 'string' && (values as readonly string[]).includes(value) ? (value as T) : badEdit();
}

function editArgb(value: unknown): string {
  return typeof value === 'string' && ARGB_RE.test(value) ? value : badEdit();
}

/** Text budget of one message (EDIT_LIMITS.totalChars) and whether its text goes into an xlsx file. */
interface EditTextBudget {
  chars: number;
  readonly xlsx: boolean;
}

/** A string of at most `max` characters, counted against the message budget; text written to a file has no lone surrogate (it would become U+FFFD). */
function editText(value: unknown, max: number, budget: EditTextBudget, tooLong: string): string {
  if (typeof value !== 'string') badEdit();
  if (value.length > max) badEdit(EDIT_TEXT.tooLarge(tooLong));
  budget.chars += value.length;
  if (budget.chars > EDIT_LIMITS.totalChars) badEdit(EDIT_TEXT.tooLarge('16 million characters of text'));
  if (LONE_SURROGATE_RE.test(value)) badEdit(EDIT_TEXT.loneSurrogate);
  return value;
}

/** Sheet name: 1-31 characters, no control characters (Excel's other name rules are the planner's). */
function editSheetName(value: unknown, budget: EditTextBudget): string {
  const name = editText(value, EDIT_LIMITS.sheetNameChars, budget, '31 characters in a sheet name');
  if (name.length === 0 || CONTROL_CHAR_RE.test(name)) badEdit(EDIT_TEXT.badSheetName);
  return name;
}

/** Row/column bounds of the document kind: Excel's grid for xlsx, MAX_INDEX otherwise (CSV may have more rows). */
function gridBounds(kind: ViewKind | undefined): { maxRow: number; maxCol: number } {
  return kind === 'sheet' ? { maxRow: XLSX_MAX_ROW, maxCol: XLSX_MAX_COL } : { maxRow: MAX_INDEX, maxCol: MAX_INDEX };
}

function editRange(value: unknown, kind: ViewKind | undefined): Range {
  if (!isRecord(value)) badEdit();
  const { maxRow, maxCol } = gridBounds(kind);
  const r0 = editIndex(value.r0, maxRow);
  const c0 = editIndex(value.c0, maxCol);
  const r1 = editIndex(value.r1, maxRow);
  const c1 = editIndex(value.c1, maxCol);
  return { r0: Math.min(r0, r1), c0: Math.min(c0, c1), r1: Math.max(r0, r1), c1: Math.max(c0, c1) };
}

function editRanges(value: unknown, kind: ViewKind | undefined): Range[] {
  if (!Array.isArray(value) || value.length === 0) badEdit();
  if (value.length > EDIT_LIMITS.ranges) badEdit(EDIT_TEXT.tooLarge('1,000 ranges'));
  return Array.from(value, (item) => editRange(item, kind)); // (Array.from visits holes; map would skip them)
}

/** The rule of a conditional format; its values are checked by the planner. */
function editCondFormat(value: unknown, budget: EditTextBudget): CondFormatInput {
  if (!isRecord(value)) badEdit();
  const out: CondFormatInput = {
    type: editEnum(value.type, ['cellIs', 'containsText', 'notContainsText', 'beginsWith', 'endsWith', 'duplicateValues', 'uniqueValues', 'top10', 'aboveAverage', 'timePeriod', 'colorScale', 'dataBar', 'iconSet'] as const),
  };
  if (value.look !== undefined) {
    if (!isRecord(value.look)) badEdit();
    const { fill, color, bold, italic } = value.look;
    out.look = { ...(fill === undefined ? {} : { fill: editArgb(fill) }), ...(color === undefined ? {} : { color: editArgb(color) }), ...(bold !== undefined && editBool(bold) ? { bold: true } : {}), ...(italic !== undefined && editBool(italic) ? { italic: true } : {}) };
  }
  for (const key of ['operator', 'period', 'icons'] as const) if (value[key] !== undefined) out[key] = editText(value[key], 40, budget, '40 characters');
  if (value.text !== undefined) out.text = editText(value.text, 1000, budget, '1,000 characters in a rule');
  if (value.values !== undefined) {
    if (!Array.isArray(value.values) || value.values.length > 2) badEdit();
    out.values = Array.from(value.values, (x) => editText(x, 8192, budget, '8,192 characters in a formula'));
  }
  if (value.colors !== undefined) {
    if (!Array.isArray(value.colors) || value.colors.length > 3) badEdit();
    out.colors = Array.from(value.colors, editArgb);
  }
  if (value.rank !== undefined) out.rank = editIndex(value.rank, 1_000_000);
  for (const key of ['percent', 'bottom', 'below', 'reverse'] as const) if (value[key] !== undefined && editBool(value[key])) out[key] = true;
  return out;
}

/** The rule of a data validation; its values are checked by the planner, which says what is wrong with them. */
function editValidation(value: unknown, budget: EditTextBudget): ValidationInput {
  if (!isRecord(value) || !Array.isArray(value.values) || value.values.length > 2) badEdit();
  const message = (part: unknown): { title: string; text: string } => {
    if (!isRecord(part)) badEdit();
    return { title: editText(part.title, 255, budget, '32 characters in a title'), text: editText(part.text, 4096, budget, '255 characters in a message') };
  };
  return {
    type: editEnum(value.type, ['none', 'list', 'whole', 'decimal', 'date', 'time', 'textLength', 'custom'] as const),
    ...(value.operator === undefined ? {} : { operator: editEnum(value.operator, ['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'] as const) }),
    values: Array.from(value.values, (x) => editText(x, 8192, budget, '8,192 characters in a formula')),
    blank: editBool(value.blank),
    ...(value.noButton === undefined || !editBool(value.noButton) ? {} : { noButton: true as const }),
    ...(value.error === undefined ? {} : { error: { style: editEnum((value.error as { style?: unknown } | null)?.style, ['stop', 'warning', 'information'] as const), ...message(value.error) } }),
    ...(value.prompt === undefined ? {} : { prompt: message(value.prompt) }),
  };
}

/**
 * FindQuery shape. `compileRegex`: a regular expression must compile (with the 'u' flag, else without it) — for replaceAll; a `find`
 * with a bad pattern is passed on, so its handler can answer `findResult.error` (a read is never left unanswered).
 */
function editFindQuery(value: unknown, budget: EditTextBudget, compileRegex: boolean, kind?: ViewKind): FindQuery {
  if (!isRecord(value)) badEdit();
  const scope = value.scope === 'workbook' ? 'workbook' : editSheetId(value.scope, kind);
  const text = editText(value.text, EDIT_LIMITS.findChars, budget, '1,000 characters to find');
  const query: FindQuery = {
    scope,
    text,
    matchCase: editBool(value.matchCase),
    regex: editBool(value.regex),
    wholeCell: editBool(value.wholeCell),
    lookIn: editEnum(value.lookIn, ['values', 'formulas'] as const),
  };
  if (compileRegex && query.regex) {
    try {
      try {
        new RegExp(text, 'u');
      } catch {
        new RegExp(text); // ordinary patterns (-, x{, a]) are valid only without 'u'; the matcher uses the flags that compile
      }
    } catch {
      badEdit(EDIT_TEXT.badPattern);
    }
  }
  return query;
}

function editBorderSide(value: unknown): BorderSide {
  if (value === null) return null;
  if (!isRecord(value)) badEdit();
  const side: NonNullable<BorderSide> = { style: editEnum(value.style, BORDER_STYLES) };
  if (value.color !== undefined) side.color = editArgb(value.color);
  return side;
}

/** StyleDelta with only the known properties (unknown ones are dropped), each of the right type. */
function editStyleDelta(value: unknown, budget: EditTextBudget): StyleDelta {
  if (!isRecord(value)) badEdit();
  const delta: StyleDelta = {};
  for (const key of ['bold', 'italic', 'strike', 'wrap', 'quotePrefix'] as const) {
    if (value[key] !== undefined) delta[key] = editBool(value[key]);
  }
  if (value.underline !== undefined) delta.underline = value.underline === null ? null : editEnum(value.underline, ['single', 'double'] as const);
  if (value.fontName !== undefined) delta.fontName = editText(value.fontName, 31, budget, '31 characters in a font name');
  if (value.fontSize !== undefined) {
    if (typeof value.fontSize !== 'number' || !(value.fontSize >= 1 && value.fontSize <= 409)) badEdit();
    delta.fontSize = value.fontSize;
  }
  if (value.fontColor !== undefined) delta.fontColor = value.fontColor === null ? null : editArgb(value.fontColor);
  if (value.fill !== undefined) delta.fill = value.fill === null ? null : editArgb(value.fill);
  if (value.hAlign !== undefined) {
    delta.hAlign = value.hAlign === null ? null : editEnum(value.hAlign, ['left', 'center', 'right', 'justify'] as const);
  }
  if (value.vAlign !== undefined) delta.vAlign = value.vAlign === null ? null : editEnum(value.vAlign, ['top', 'center', 'bottom'] as const);
  if (value.numFmt !== undefined) {
    delta.numFmt = editText(value.numFmt, EDIT_LIMITS.numFmtChars, budget, '255 characters in a number format');
    if (XML_INVALID_RE.test(delta.numFmt)) badEdit();
  }
  if (value.border !== undefined) {
    if (!isRecord(value.border)) badEdit();
    const border: NonNullable<StyleDelta['border']> = {};
    for (const side of ['top', 'bottom', 'left', 'right'] as const) {
      if (value.border[side] !== undefined) border[side] = editBorderSide(value.border[side]);
    }
    delta.border = border;
  }
  return delta;
}

/** mdText edits: sorted by offset, not overlapping, `oldText` as long as its range, at most 256 edits / 4 Mi chars. */
function editMdTextEdits(value: unknown, budget: EditTextBudget): MdTextEdit[] {
  if (!Array.isArray(value) || value.length === 0) badEdit();
  if (value.length > EDIT_LIMITS.mdEdits) badEdit(EDIT_TEXT.tooLarge('256 text changes at once'));
  const edits: MdTextEdit[] = [];
  let chars = 0;
  for (const item of value) {
    if (!isRecord(item)) badEdit();
    const start = editIndex(item.start, MAX_INDEX);
    const end = editIndex(item.end, MAX_INDEX);
    if (end < start || typeof item.oldText !== 'string' || typeof item.text !== 'string') badEdit();
    if (item.oldText.length !== end - start) badEdit();
    if (LONE_SURROGATE_RE.test(item.text)) badEdit(EDIT_TEXT.loneSurrogate);
    chars += item.oldText.length + item.text.length;
    if (chars > EDIT_LIMITS.mdChars) badEdit(EDIT_TEXT.tooLarge('4 million characters'));
    const prev = edits[edits.length - 1];
    // Sorted and not overlapping; two insertions at the same offset have no defined order.
    if (prev && (start < prev.end || (start === prev.end && prev.start === prev.end && start === end))) badEdit();
    budget.chars += item.oldText.length + item.text.length;
    if (budget.chars > EDIT_LIMITS.totalChars) badEdit(EDIT_TEXT.tooLarge('16 million characters of text'));
    edits.push({ start, end, oldText: item.oldText, text: item.text });
  }
  return edits;
}

/** A place of a picture or chart: cells inside the grid, finite px of a sensible size. */
function editPlace(value: unknown, kind: ViewKind | undefined): DrawPlace {
  if (!isRecord(value)) badEdit();
  const { maxRow, maxCol } = gridBounds(kind);
  const px = (v: unknown, min: number): number => (typeof v === 'number' && v >= min && v <= 100_000_000 ? v : badEdit());
  const end = (v: unknown): DrawPlace['from'] => (isRecord(v) ? { r: editIndex(v.r, maxRow), c: editIndex(v.c, maxCol), dx: px(v.dx, 0), dy: px(v.dy, 0) } : badEdit());
  const [from, to] = [end(value.from), end(value.to)];
  if (to.r < from.r || to.c < from.c) badEdit(); // Excel cannot open a file with such an anchor
  return { from, to, x: px(value.x, 0), y: px(value.y, 0), w: px(value.w, 1), h: px(value.h, 1) };
}

/** Text of a drawing: one kind of line end, no other control character. */
function editDrawText(value: unknown, max: number, budget: EditTextBudget, tooLong: string): string {
  const text = editText(value, max, budget, tooLong).replace(/\r\n?/g, '\n').trim();
  return XML_INVALID_RE.test(text.replace(/[\n\t]/g, '')) ? badEdit() : text;
}

/** (0.2.5) The change of a drawing intent. */
function editDrawing(value: unknown, kind: ViewKind | undefined, budget: EditTextBudget): DrawIntent {
  if (!isRecord(value)) badEdit();
  if (value.t === 'addPicture') {
    const data = editText(value.data, MAX_PICTURE_CHARS, budget, '10 MB in one picture');
    if (!data || data.length % 4 || !/^[A-Za-z0-9+/]+={0,2}$/.test(data)) badEdit();
    return { t: 'addPicture', mime: editEnum(value.mime, PICTURE_MIMES), data, name: editDrawText(value.name, 255, budget, '255 characters in a name'), place: editPlace(value.place, kind) };
  }
  if (value.t === 'addChart') return { t: 'addChart', chart: editEnum(value.chart, CHART_TYPES), range: editRange(value.range, kind), place: editPlace(value.place, kind) };
  if (value.t === 'addSparks') {
    const range = (text: unknown): string => editDrawText(text, 1000, budget, '1,000 characters in a range');
    return { t: 'addSparks', spark: editEnum(value.spark, SPARK_TYPES), data: range(value.data), at: range(value.at) };
  }
  if (value.t === 'clearSparks') return { t: 'clearSparks', range: editRange(value.range, kind) };
  const key = typeof value.key === 'string' && /^(s\d{1,10}-\d{1,9}|n\d{1,9})$/.test(value.key) ? value.key : badEdit();
  switch (value.t) {
    case 'place':
      return { t: 'place', key, place: editPlace(value.place, kind) };
    case 'paste':
      return { t: 'paste', key, place: editPlace(value.place, kind) };
    case 'delete':
      return { t: 'delete', key };
    case 'alt':
      return { t: 'alt', key, text: editDrawText(value.text, 2000, budget, '2,000 characters in an alternative text') };
    case 'chart': {
      const op: Extract<DrawIntent, { t: 'chart' }> = { t: 'chart', key };
      if (value.chart !== undefined) op.chart = editEnum(value.chart, CHART_TYPES);
      if (value.title !== undefined) op.title = editDrawText(value.title, 1000, budget, '1,000 characters in a title');
      if (value.legend !== undefined) op.legend = editEnum(value.legend, CHART_LEGENDS);
      if (value.range !== undefined) op.range = editDrawText(value.range, 1000, budget, '1,000 characters in a data range');
      return op;
    }
    default:
      return badEdit();
  }
}

/** The places of blocks after a move. */
function editMdBlocks(value: unknown): [number, number][] {
  if (!Array.isArray(value) || value.length > 100_000) badEdit();
  return value.map((item: unknown): [number, number] => {
    if (!Array.isArray(item) || item.length !== 2) badEdit();
    return [editIndex(item[0], MAX_INDEX), editIndex(item[1], MAX_INDEX)];
  });
}

/** Intent kinds each view can send (a message for another document kind is `invalid`). Views not listed: none. */
const SHEET_INTENTS: ReadonlySet<string> = new Set([
  'setCells', 'clear', 'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'style', 'merge', 'unmerge',
  'resize', 'sheetAdd', 'sheetRename', 'sheetDelete', 'sheetDuplicate', 'sheetMove', 'sheetHide', 'tabColor', 'fill', 'formatPaint', 'autoSum', 'freeze', 'hideLines', 'link', 'note', 'moveCells', 'validation', 'condFormat', 'name', 'drawing', 'dedupe', 'changeText',
]);
const CSV_INTENTS: ReadonlySet<string> = new Set(['setCells', 'clear', 'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'fill', 'moveCells', 'csvTool']);
/** Characters of the separator of Split column / Join columns. */
const CSV_SEPARATOR_CHARS = 100;
/** Columns one sort may use. */
const CSV_SORT_KEYS = 8;
const MD_INTENTS: ReadonlySet<string> = new Set(['mdText']);
/** (0.2.5) The formats with an edit engine: one intent each, `<format>Edit`. */
function isEngineFormat(kind: ViewKind | undefined): kind is EngineFormat {
  return kind === 'docx' || kind === 'pptx' || kind === 'pdf';
}
function intentAllowedIn(kind: ViewKind | undefined, intent: string): boolean {
  if (kind === undefined) return true; // shape check only
  if (isEngineFormat(kind)) return intent === `${kind}Edit`;
  const allowed = kind === 'sheet' ? SHEET_INTENTS : kind === 'csv' ? CSV_INTENTS : kind === 'markdown' ? MD_INTENTS : undefined;
  return allowed?.has(intent) ?? false;
}

function editSortKeys(value: unknown, max: number): { col: number; desc: boolean }[] {
  if (!Array.isArray(value) || value.length === 0 || value.length > max) badEdit();
  return value.map((k: unknown) => (isRecord(k) ? { col: editIndex(k.col, MAX_INDEX), desc: editBool(k.desc) } : badEdit()));
}

/** (0.2.5) The op of a csvTool intent. */
function editCsvTool(value: unknown, budget: EditTextBudget): CsvToolOp {
  if (!isRecord(value)) badEdit();
  const at = (): number => editIndex(value.at, MAX_INDEX);
  const count = (): number => editIndex(value.count, MAX_INDEX) || badEdit();
  const sep = (empty: boolean): string => {
    const text = editText(value.sep, CSV_SEPARATOR_CHARS, budget, '100 characters in a separator');
    return (text === '' && !empty) || /[\r\n]/.test(text) ? badEdit() : text;
  };
  switch (value.t) {
    case 'dupRows':
    case 'dupCols':
      return { t: value.t, at: at(), count: count() };
    case 'moveRows':
    case 'moveCols':
      return { t: value.t, at: at(), count: count(), to: editIndex(value.to, MAX_INDEX) };
    case 'dedupe':
      return { t: 'dedupe' };
    case 'text':
      if (value.how === 'fill') {
        const fill = value.value === undefined ? undefined : editText(value.value, EDIT_LIMITS.findChars, budget, '1,000 characters to fill in');
        return { t: 'text', ranges: editRanges(value.ranges, 'csv'), how: 'fill', ...(fill === undefined ? {} : { value: fill }) };
      }
      return { t: 'text', ranges: editRanges(value.ranges, 'csv'), how: editEnum(value.how, ['trim', 'upper', 'lower'] as const) };
    case 'number':
      return { t: 'number', header: editBool(value.header) };
    case 'sort':
      return { t: 'sort', keys: editSortKeys(value.keys, CSV_SORT_KEYS), header: editBool(value.header) };
    case 'splitCol':
      return { t: 'splitCol', col: editIndex(value.col, MAX_INDEX), sep: sep(false) };
    case 'joinCols':
      return { t: 'joinCols', at: at(), count: count(), sep: sep(true) };
    default:
      return badEdit();
  }
}

/** One EditIntent (contract §2.2) with every §2.7 limit; throws EditShapeError. */
function editIntentOf(value: unknown, kind: ViewKind | undefined, budget: EditTextBudget): EditIntent {
  if (!isRecord(value) || typeof value.kind !== 'string') badEdit();
  if (!intentAllowedIn(kind, value.kind)) badEdit();
  const { maxRow, maxCol } = gridBounds(kind);
  switch (value.kind) {
    case 'setCells': {
      const sheetId = editSheetId(value.sheetId, kind);
      if (!Array.isArray(value.cells) || value.cells.length === 0) badEdit();
      if (value.cells.length > EDIT_LIMITS.cells) badEdit(EDIT_TEXT.tooLarge('1,000,000 cells'));
      const [maxChars, tooLong] = budget.xlsx
        ? [EDIT_LIMITS.xlsxValueChars, '32,767 characters in one cell']
        : [EDIT_LIMITS.csvValueChars, '1,048,576 characters in one cell'];
      const cells: [r: number, c: number, text: string][] = new Array(value.cells.length);
      for (let i = 0; i < value.cells.length; i++) {
        const cell: unknown = value.cells[i];
        if (!Array.isArray(cell) || cell.length !== 3) badEdit();
        cells[i] = [editIndex(cell[0], maxRow), editIndex(cell[1], maxCol), editText(cell[2], maxChars, budget, tooLong)];
      }
      return { kind: 'setCells', sheetId, cells, ...(value.values === true && kind === 'sheet' ? { values: true } : {}) };
    }
    case 'clear': {
      const sheetId = editSheetId(value.sheetId, kind);
      const ranges = editRanges(value.ranges, kind);
      const what = editEnum(value.what, ['contents', 'formats', 'all'] as const);
      if (kind === 'csv' && what !== 'contents') badEdit(); // a CSV cell has no format
      return { kind: 'clear', sheetId, ranges, what };
    }
    case 'insertRows':
    case 'deleteRows':
    case 'insertCols':
    case 'deleteCols': {
      const count = editIndex(value.count, kind === 'csv' ? MAX_INDEX : EDIT_LIMITS.count); // (a CSV may have more rows than Excel)
      if (count === 0) badEdit();
      return { kind: value.kind, sheetId: editSheetId(value.sheetId, kind), at: editIndex(value.at, kind === 'sheet' ? (value.kind.endsWith('Rows') ? maxRow : maxCol) + 1 : MAX_INDEX), count };
    }
    case 'sort':
      return {
        kind: 'sort',
        sheetId: editSheetId(value.sheetId, kind),
        range: editRange(value.range, kind),
        key: editIndex(value.key, maxCol),
        desc: editBool(value.desc),
        header: editBool(value.header),
        ...(value.more === undefined ? {} : { more: kind === 'sheet' ? editSortKeys(value.more, CSV_SORT_KEYS - 1) : badEdit() }),
      };
    case 'dedupe':
      return { kind: 'dedupe', sheetId: editSheetId(value.sheetId, kind), range: editRange(value.range, kind), header: editBool(value.header) };
    case 'changeText':
      return { kind: 'changeText', sheetId: editSheetId(value.sheetId, kind), ranges: editRanges(value.ranges, kind), how: editEnum(value.how, ['trim', 'upper', 'lower', 'proper'] as const) };
    case 'replaceAll': {
      const query = editFindQuery(value.query, budget, true, kind);
      return { kind: 'replaceAll', query, replace: editText(value.replace, EDIT_LIMITS.findChars, budget, '1,000 characters to replace with') };
    }
    case 'style':
      return {
        kind: 'style',
        sheetId: editSheetId(value.sheetId, kind),
        ranges: editRanges(value.ranges, kind),
        delta: editStyleDelta(value.delta, budget),
        ...(value.outline === true ? { outline: true } : {}),
      };
    case 'merge':
    case 'unmerge':
      return { kind: value.kind, sheetId: editSheetId(value.sheetId, kind), range: editRange(value.range, kind) };
    case 'resize': {
      const sheetId = editSheetId(value.sheetId, kind);
      const axis = editEnum(value.axis, ['row', 'col'] as const);
      if (!Array.isArray(value.index) || value.index.length === 0) badEdit();
      if (value.index.length > EDIT_LIMITS.count) badEdit(EDIT_TEXT.tooLarge('1,048,576 rows or columns'));
      const max = axis === 'row' ? maxRow : maxCol;
      const index = Array.from(value.index as unknown[], (item) => editIndex(item, max));
      let size: number | null = null;
      if (value.size !== null) {
        if (typeof value.size !== 'number' || !Number.isFinite(value.size) || value.size < 0 || value.size > EDIT_LIMITS.sizePx) badEdit();
        size = value.size;
      }
      return { kind: 'resize', sheetId, axis, index, size };
    }
    case 'fill': {
      const to = editRange(value.to, kind);
      if ((to.r1 - to.r0 + 1) * (to.c1 - to.c0 + 1) > EDIT_LIMITS.cells) badEdit(EDIT_TEXT.tooLarge('1,000,000 cells'));
      return { kind: 'fill', sheetId: editSheetId(value.sheetId, kind), from: editRange(value.from, kind), to, mode: editEnum(value.mode, ['auto', 'copy', 'series'] as const) };
    }
    case 'formatPaint': {
      const to = editRange(value.to, kind);
      if ((to.r1 - to.r0 + 1) * (to.c1 - to.c0 + 1) > EDIT_LIMITS.cells) badEdit(EDIT_TEXT.tooLarge('1,000,000 cells'));
      return { kind: 'formatPaint', sheetId: editSheetId(value.sheetId, kind), from: editRange(value.from, kind), to };
    }
    case 'autoSum':
      return { kind: 'autoSum', sheetId: editSheetId(value.sheetId, kind), range: editRange(value.range, kind) };
    case 'freeze':
      return { kind: 'freeze', sheetId: editSheetId(value.sheetId, kind), rows: editIndex(value.rows, maxRow), cols: editIndex(value.cols, maxCol) };
    case 'hideLines': {
      const axis = editEnum(value.axis, ['row', 'col'] as const);
      const max = axis === 'row' ? maxRow : maxCol;
      if (!Array.isArray(value.lines) || value.lines.length === 0 || value.lines.length > EDIT_LIMITS.ranges) badEdit();
      const lines = value.lines.map((l: unknown): [number, number] => (Array.isArray(l) && l.length === 2 ? [editIndex(l[0], max), editIndex(l[1], max)] : badEdit()));
      return { kind: 'hideLines', sheetId: editSheetId(value.sheetId, kind), axis, lines, hidden: editBool(value.hidden) };
    }
    case 'link':
      return {
        kind: 'link', sheetId: editSheetId(value.sheetId, kind), r: editIndex(value.r, maxRow), c: editIndex(value.c, maxCol),
        target: value.target === null ? null : editText(value.target, 4096, budget, '4,096 characters in a link'),
        ...(value.text === undefined ? {} : { text: editText(value.text, EDIT_LIMITS.xlsxValueChars, budget, '32,767 characters in one cell') }),
      };
    case 'note':
      return {
        kind: 'note', sheetId: editSheetId(value.sheetId, kind), r: editIndex(value.r, maxRow), c: editIndex(value.c, maxCol),
        text: value.text === null ? null : editText(value.text, EDIT_LIMITS.xlsxValueChars, budget, '32,767 characters in one note'),
      };
    case 'validation':
      return { kind: 'validation', sheetId: editSheetId(value.sheetId, kind), ranges: editRanges(value.ranges, kind), rule: value.rule === null ? null : editValidation(value.rule, budget) };
    case 'condFormat':
      return {
        kind: 'condFormat', sheetId: editSheetId(value.sheetId, kind), at: value.at === -1 ? -1 : editIndex(value.at, 1_000_000),
        ranges: value.rule === null ? [] : editRanges(value.ranges, kind), rule: value.rule === null ? null : editCondFormat(value.rule, budget),
      };
    case 'name': {
      const at = value.at === -1 ? -1 : editIndex(value.at, 1_000_000);
      let rule: NameInput | null = null;
      if (value.rule !== null) {
        if (!isRecord(value.rule) || (value.rule.local !== undefined && value.rule.local !== true)) badEdit();
        rule = {
          name: editText(value.rule.name, 255, budget, '255 characters in a name'),
          refersTo: editText(value.rule.refersTo, 8193, budget, '8,192 characters in a name'),
          ...(value.rule.local ? { local: true } : {}),
        };
      }
      return { kind: 'name', sheetId: editSheetId(value.sheetId, kind), at, rule };
    }
    case 'moveCells':
      return { kind: 'moveCells', sheetId: editSheetId(value.sheetId, kind), from: editRange(value.from, kind), r: editIndex(value.r, maxRow), c: editIndex(value.c, maxCol) };
    case 'drawing':
      return { kind: 'drawing', sheetId: editSheetId(value.sheetId, kind), op: editDrawing(value.op, kind, budget) };
    case 'sheetAdd': {
      const intent: Extract<EditIntent, { kind: 'sheetAdd' }> = { kind: 'sheetAdd', index: editIndex(value.index, MAX_INDEX) };
      if (value.name !== undefined) intent.name = editSheetName(value.name, budget);
      return intent;
    }
    case 'sheetRename':
      return { kind: 'sheetRename', sheetId: editSheetId(value.sheetId, kind), name: editSheetName(value.name, budget) };
    case 'sheetDelete':
    case 'sheetDuplicate':
      return { kind: value.kind, sheetId: editSheetId(value.sheetId, kind) };
    case 'sheetMove':
      return { kind: 'sheetMove', sheetId: editSheetId(value.sheetId, kind), index: editIndex(value.index, MAX_INDEX) };
    case 'sheetHide':
      return { kind: 'sheetHide', sheetId: editSheetId(value.sheetId, kind), hidden: editBool(value.hidden) };
    case 'tabColor':
      return { kind: 'tabColor', sheetId: editSheetId(value.sheetId, kind), argb: value.argb === null ? null : editArgb(value.argb) };
    case 'csvTool':
      return { kind: 'csvTool', sheetId: editSheetId(value.sheetId, kind), op: editCsvTool(value.op, budget) };
    case 'mdText':
      return { kind: 'mdText', edits: editMdTextEdits(value.edits, budget), ...(value.raw === true ? { raw: true } : {}), ...(value.blocks === undefined ? {} : { blocks: editMdBlocks(value.blocks) }) };
    case 'docxEdit':
    case 'pptxEdit':
    case 'pdfEdit': {
      const shape = engineOpShape(value.op); // the engine checks the meaning (EditEngine.parse)
      return shape.ok ? { kind: value.kind, op: shape.op } : badEdit(shape.reason);
    }
    default:
      return badEdit(); // unknown kind
  }
}

/** parseEditMessage: the edit, or why it was refused (`editId` when the message names one; it is answered `invalid`). */
export type EditParseResult = { ok: true; msg: MessageOf<'edit'> } | { ok: false; reason: string; editId?: number };

/**
 * Validates an `edit` message (shape + every §2.7 limit). `kind` is the view the message came from: xlsx ('sheet')
 * positions are bounded by Excel's grid and xlsx text may not contain a lone surrogate. Never throws.
 */
export function parseEditMessage(raw: unknown, kind?: ViewKind): EditParseResult {
  const editId = isRecord(raw) ? toIndex(raw.editId, Number.MAX_SAFE_INTEGER) : undefined;
  try {
    if (!isRecord(raw) || raw.type !== 'edit' || editId === undefined) return badEdit();
    const baseVersion = editIndex(raw.baseVersion, Number.MAX_SAFE_INTEGER);
    if (raw.then !== undefined && raw.then !== 'save') badEdit();
    const intent = editIntentOf(raw.intent, kind, { chars: 0, xlsx: kind === 'sheet' });
    const msg: MessageOf<'edit'> = { type: 'edit', editId, baseVersion, intent };
    if (raw.then === 'save') msg.then = 'save';
    return { ok: true, msg };
  } catch (err) {
    if (err instanceof EditShapeError) return { ok: false, reason: err.message, editId };
    // A bug in the validation itself (not a bad message): refuse the edit, never let it through.
    return { ok: false, reason: EDIT_TEXT.internal, editId };
  }
}

function parseFindMessage(raw: Record<string, unknown>): MessageOf<'find'> | undefined {
  const reqId = toInt(raw.reqId, 0, Number.MAX_SAFE_INTEGER);
  if (reqId === undefined) return undefined;
  try {
    const query = editFindQuery(raw.query, { chars: 0, xlsx: false }, false);
    const direction = editEnum(raw.direction, ['next', 'prev', 'all'] as const);
    const msg: MessageOf<'find'> = { type: 'find', reqId, query, direction };
    if (raw.from !== undefined) {
      if (!isRecord(raw.from)) return undefined;
      msg.from = { sheetId: editSheetId(raw.from.sheetId), r: editIndex(raw.from.r, MAX_INDEX), c: editIndex(raw.from.c, MAX_INDEX) };
    }
    return msg;
  } catch {
    return undefined;
  }
}

function parseFilterMessage(raw: Record<string, unknown>): MessageOf<'filter'> | undefined {
  const reqId = toInt(raw.reqId, 0, Number.MAX_SAFE_INTEGER);
  const sheetId = toSheetId(raw.sheetId);
  const col = toIndex(raw.col, MAX_INDEX);
  if (reqId === undefined || sheetId === undefined || col === undefined) return undefined;
  const msg: MessageOf<'filter'> = { type: 'filter', reqId, sheetId, col };
  const texts = (value: unknown): string[] | undefined => {
    if (!Array.isArray(value) || value.length > EDIT_LIMITS.filterValues) return undefined;
    let chars = 0;
    for (const item of value) {
      if (typeof item !== 'string') return undefined;
      chars += item.length;
      if (chars > EDIT_LIMITS.totalChars) return undefined;
    }
    return value.slice() as string[];
  };
  if (raw.keep !== undefined && raw.drop !== undefined) return undefined;
  if (raw.keep === null) msg.keep = null;
  else if (raw.keep !== undefined && !(msg.keep = texts(raw.keep))) return undefined;
  if (raw.drop !== undefined && !(msg.drop = texts(raw.drop))) return undefined;
  return msg;
}

/**
 * Validates a message posted by the webview. Unknown types and malformed payloads yield undefined; numbers are
 * truncated and clamped, row windows and range lists are bounded, strings are length-limited. (v0.2.0) Editing
 * messages are validated exactly (contract §2.7, EDIT_LIMITS); `kind` is the view the message came from (xlsx
 * limits apply to 'sheet'). A refused `edit` is answered `invalid` by the session (parseEditMessage tells why).
 */
export function parseWebviewMessage(raw: unknown, kind?: ViewKind): WebviewMessage | undefined {
  if (!isRecord(raw) || typeof raw.type !== 'string') return undefined;
  switch (raw.type) {
    case 'ready':
    case 'startFailed':
    case 'reopenAsText':
    case 'revealInExplorer':
      return { type: raw.type };
    case 'getRows': {
      const reqId = toInt(raw.reqId, 0, Number.MAX_SAFE_INTEGER);
      const sheet = toInt(raw.sheet, 0, MAX_INDEX);
      const start = toInt(raw.start, 0, MAX_INDEX);
      if (reqId === undefined || sheet === undefined || start === undefined) return undefined;
      const end = Math.min(Math.max(toInt(raw.end, 0, MAX_INDEX) ?? start, start), start + MAX_ROWS_PER_REQUEST);
      const msg: MessageOf<'getRows'> = { type: 'getRows', reqId, sheet, start, end };
      // Optional column window: both bounds or none (a malformed window falls back to whole rows).
      const c0 = toInt(raw.c0, 0, MAX_INDEX);
      const c1 = toInt(raw.c1, 0, MAX_INDEX);
      if (c0 !== undefined && c1 !== undefined) {
        msg.c0 = Math.min(c0, c1);
        msg.c1 = Math.max(c0, c1);
      }
      if (raw.sheetId !== undefined) {
        const sheetId = toSheetId(raw.sheetId);
        if (sheetId === undefined) return undefined; // a malformed id: dropped (the session logs it)
        msg.sheetId = sheetId;
      }
      return msg;
    }
    case 'setWhitePage':
      return typeof raw.on === 'boolean' ? { type: 'setWhitePage', on: raw.on } : undefined;
    case 'getStats': {
      const reqId = toInt(raw.reqId, 0, Number.MAX_SAFE_INTEGER);
      const sheet = toInt(raw.sheet, 0, MAX_INDEX);
      if (reqId === undefined || sheet === undefined || !Array.isArray(raw.ranges)) return undefined;
      const ranges: Range[] = [];
      for (const item of raw.ranges.slice(0, MAX_STATS_RANGES)) {
        const range = toRange(item);
        if (range) ranges.push(range);
      }
      const msg: MessageOf<'getStats'> = { type: 'getStats', reqId, sheet, ranges };
      if (raw.sheetId !== undefined) {
        const sheetId = toSheetId(raw.sheetId);
        if (sheetId === undefined) return undefined;
        msg.sheetId = sheetId;
      }
      return msg;
    }
    case 'openLink':
      return typeof raw.href === 'string' && raw.href.length > 0 && raw.href.length <= MAX_HREF_LENGTH
        ? { type: 'openLink', href: raw.href }
        : undefined;
    case 'toggleTask': {
      // Exact integers only (a message that changes a file is never clamped or truncated).
      const line = toIndex(raw.line, MAX_INDEX);
      const version = toIndex(raw.version, Number.MAX_SAFE_INTEGER);
      if (line === undefined || version === undefined || typeof raw.checked !== 'boolean') return undefined;
      return { type: 'toggleTask', line, checked: raw.checked, version };
    }
    case 'getSlide': {
      // Like row indexes: truncated and clamped to >= 0. An index past the deck is answered by the provider.
      const reqId = toInt(raw.reqId, 0, Number.MAX_SAFE_INTEGER);
      const index = toInt(raw.index, 0, MAX_INDEX);
      if (reqId === undefined || index === undefined) return undefined;
      return { type: 'getSlide', reqId, index };
    }
    case 'log': {
      if (typeof raw.message !== 'string') return undefined;
      const level = raw.level === 'warn' || raw.level === 'error' ? raw.level : 'info';
      return { type: 'log', level, message: raw.message.slice(0, MAX_LOG_LENGTH) };
    }
    // ----- (v0.2.0) editing messages: declared by track F (contract §2.7); handlers come with P1-P6 -----
    case 'edit': {
      const parsed = parseEditMessage(raw, kind);
      return parsed.ok ? parsed.msg : undefined;
    }
    case 'editAnyway':
      return { type: 'editAnyway' };
    case 'find':
      return parseFindMessage(raw);
    case 'filter':
      return parseFilterMessage(raw);
    case 'columnFacts': {
      const reqId = toInt(raw.reqId, 0, Number.MAX_SAFE_INTEGER);
      const col = toIndex(raw.col, MAX_INDEX);
      return kind === 'csv' && reqId !== undefined && col !== undefined ? { type: 'columnFacts', reqId, col } : undefined;
    }
    case 'csvExport':
      return kind === 'csv' && (raw.format === 'xlsx' || raw.format === 'json' || raw.format === 'md') ? { type: 'csvExport', format: raw.format } : undefined;
    case 'measure': {
      const reqId = toInt(raw.reqId, 0, Number.MAX_SAFE_INTEGER);
      const sheetId = toSheetId(raw.sheetId);
      const index = toIndex(raw.index, MAX_INDEX);
      if (reqId === undefined || sheetId === undefined || index === undefined) return undefined;
      return raw.axis === 'row' || raw.axis === 'col' ? { type: 'measure', reqId, sheetId, axis: raw.axis, index } : undefined;
    }
    case 'command':
      return raw.id === 'undo' || raw.id === 'redo' || raw.id === 'save' ? { type: 'command', id: raw.id } : undefined;
    case 'draftTyped':
      return kind === 'sheet' || isEngineFormat(kind) ? { type: 'draftTyped' } : undefined;
    case 'startEdit':
    case 'stopEdit':
      return isEngineFormat(kind) ? { type: raw.type } : undefined;
    case 'engineRead': {
      const reqId = toIndex(raw.reqId, Number.MAX_SAFE_INTEGER);
      const query = engineOpShape(raw.query);
      return isEngineFormat(kind) && reqId !== undefined && query.ok ? { type: 'engineRead', reqId, query: query.op } : undefined;
    }
    case 'extractPages': {
      const { pages } = raw;
      return kind === 'pdf' && isPageList(pages) ? { type: 'extractPages', pages: [...pages] } : undefined;
    }
    case 'splitPages': {
      const { parts } = raw;
      if (kind !== 'pdf' || !Array.isArray(parts) || !parts.length || parts.length > 500) return undefined;
      const valid = parts.every((part) => isPageList(part?.pages) && (part.title === undefined || (typeof part.title === 'string' && part.title.length <= 1000)));
      return valid ? { type: 'splitPages', parts: parts.map(({ pages, title }) => ({ pages: [...pages], ...(title === undefined ? {} : { title }) })) } : undefined;
    }
    case 'savePdfAs': {
      if (kind !== 'pdf') return undefined;
      const { data, text } = raw;
      if (raw.format === 'txt') return typeof text === 'string' && text.length > 0 && text.length <= MAX_DIAGRAM_IMAGE_LENGTH ? { type: 'savePdfAs', format: 'txt', text } : undefined;
      const page = toInt(raw.page, 1, 1_000_000);
      const valid = raw.format === 'png' && page !== undefined && data instanceof Uint8Array && data.length <= MAX_DIAGRAM_IMAGE_LENGTH && pictureExtensions(data)?.[0] === 'png';
      return valid ? { type: 'savePdfAs', format: 'png', page, data } : undefined;
    }
    case 'pickSlides':
      return kind === 'pptx' ? { type: 'pickSlides' } : undefined;
    case 'saveSlidePicture': {
      const { data } = raw;
      const slide = toInt(raw.slide, 1, 1_000_000);
      const valid = kind === 'pptx' && slide !== undefined && data instanceof Uint8Array && data.length <= MAX_DIAGRAM_IMAGE_LENGTH && pictureExtensions(data)?.[0] === 'png';
      return valid ? { type: 'saveSlidePicture', slide, data } : undefined;
    }
    case 'present':
      return kind === 'pptx' && typeof raw.on === 'boolean' ? { type: 'present', on: raw.on, ...(raw.keep === true ? { keep: true } : {}) } : undefined;
    case 'setMode': {
      if (raw.mode === 'preview' || raw.mode === 'wysiwyg') return { type: 'setMode', mode: raw.mode };
      if (raw.mode !== 'text' && raw.mode !== 'vscode') return undefined;
      const line = raw.line;
      const valid = typeof line === 'number' && Number.isInteger(line) && line >= 0 && line < MD_MAX_LINE;
      return valid ? { type: 'setMode', mode: raw.mode, line } : { type: 'setMode', mode: raw.mode };
    }
    case 'setFullWidth':
      return kind === 'markdown' && typeof raw.on === 'boolean' ? { type: 'setFullWidth', on: raw.on } : undefined;
    case 'setTocWidth': {
      const width = raw.width === null ? null : toInt(raw.width, MD_TOC_WIDTH_MIN, MD_TOC_WIDTH_MAX);
      return kind === 'markdown' && width !== undefined ? { type: 'setTocWidth', width } : undefined;
    }
    case 'reloadPage': {
      if (kind !== 'markdown') return undefined;
      const line = toInt(raw.line, 0, MD_MAX_LINE - 1);
      return { type: 'reloadPage', ...(line === undefined ? {} : { line }), ...(raw.mode === 'text' ? { mode: 'text' } : {}) };
    }
    case 'flushed': {
      const id = toIndex(raw.id, Number.MAX_SAFE_INTEGER);
      return id === undefined ? undefined : { type: 'flushed', id, ...(raw.ok === false ? { ok: false } : {}) };
    }
    case 'saveDiagram':
      return kind === 'markdown' &&
        (raw.format === 'svg' || raw.format === 'png') &&
        typeof raw.name === 'string' &&
        typeof raw.data === 'string' &&
        raw.data.length > 0 &&
        raw.data.length <= MAX_DIAGRAM_IMAGE_LENGTH
        ? { type: 'saveDiagram', format: raw.format, name: raw.name.slice(0, 200), data: raw.data }
        : undefined;
    case 'saveChart':
      return kind === 'sheet' && typeof raw.name === 'string' && typeof raw.data === 'string' && raw.data.length > 0 && raw.data.length <= MAX_DIAGRAM_IMAGE_LENGTH
        ? { type: 'saveChart', name: raw.name.slice(0, 100).replace(/[\ud800-\udbff]$/, ''), data: raw.data } // (not half an emoji)
        : undefined;
    case 'mdTool': {
      const line = toIndex(raw.line, MAX_INDEX);
      if (kind !== 'markdown' || line === undefined) return undefined;
      if (raw.op === 'footnote') {
        const ch = toIndex(raw.ch, MAX_INDEX);
        return ch === undefined ? undefined : { type: 'mdTool', op: raw.op, line, ch };
      }
      return raw.op === 'toc' || raw.op === 'tidyTable' ? { type: 'mdTool', op: raw.op, line } : undefined;
    }
    case 'mdExport':
    case 'mdCheckLinks':
    case 'mdFront':
      return kind === 'markdown' ? { type: raw.type } : undefined;
    case 'mdFrontSave': {
      const version = toIndex(raw.version, MAX_INDEX);
      if (kind !== 'markdown' || version === undefined || !Array.isArray(raw.changes) || raw.changes.length > 500) return undefined;
      const changes: MdFrontChange[] = [];
      for (const c of raw.changes as { name?: unknown; value?: unknown }[]) {
        if (!c || typeof c.name !== 'string' || !c.name || c.name.length > 200) return undefined;
        if (c.value !== null && (typeof c.value !== 'string' || c.value.length > 10_000)) return undefined;
        changes.push({ name: c.name, value: c.value });
      }
      return { type: 'mdFrontSave', version, changes };
    }
    case 'mdExported': {
      const id = toIndex(raw.id, MAX_INDEX);
      return kind === 'markdown' && id !== undefined && typeof raw.html === 'string' && raw.html.length <= MD_EXPORT_MAX_CHARS ? { type: 'mdExported', id, html: raw.html } : undefined;
    }
    case 'addPicture':
      if (kind !== 'markdown') return undefined;
      if (raw.data === undefined) return { type: 'addPicture' };
      return typeof raw.data === 'string' && raw.data.length <= Math.ceil(MD_PICTURE_MAX_BYTES / 3) * 4
        ? { type: 'addPicture', name: typeof raw.name === 'string' ? raw.name.slice(0, 200) : '', data: raw.data }
        : undefined;
    case 'openDiagram': {
      const index = toIndex(raw.index, MAX_INDEX);
      return kind === 'markdown' && index && typeof raw.source === 'string' && raw.source.length > 0 && raw.source.length <= MAX_DIAGRAM_SOURCE_LENGTH
        ? { type: 'openDiagram', index, source: raw.source }
        : undefined;
    }
    default:
      return undefined;
  }
}

/**
 * The bytes of a diagram image from the webview, or undefined when they are not what `format` says: an SVG document that
 * cannot run script when opened in a browser, or a PNG (its 8-byte signature). The host does not trust the page to have checked.
 */
export function decodeDiagramImage(format: 'svg' | 'png', data: string): Uint8Array | undefined {
  if (format === 'svg') {
    if (!/^\s*(<\?xml[^>]*\?>\s*)?<svg[\s>]/i.test(data)) return undefined;
    // script elements, embedded documents, animations that can set a link, forms and meta refresh, with any namespace
    // prefix (XML names can have non-ASCII characters)
    if (/<([^\s<>/=:'"!?]+:)?(script|iframe|embed|object|set|animate\w*|form|button|input|meta)[\s>/]/i.test(data)) return undefined;
    // Each start tag with its quoted values: a raw '>' is allowed in a value, a raw '<' is not (so a scan stops at the next '<').
    for (const tag of data.matchAll(/<[^\s<>/!?](?:[^<>"']|"[^"<]*"|'[^'<]*')*>/g)) {
      const attrs = tag[0].replace(/^<[^\s/>]*/, '');
      for (const m of attrs.matchAll(/([^\s=>"'/]+)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>"']+))/g)) {
        const name = m[1].slice(m[1].lastIndexOf(':') + 1).toLowerCase();
        if (name.startsWith('on')) return undefined; // event handler
        if (name !== 'href' && name !== 'src' && name !== 'action' && name !== 'formaction') continue;
        // Links and sources: web, mail and raster data: URLs, or a fragment / relative URL: no ':' before the first '/',
        // '?' or '#' (that would be a scheme), checked after the entities are decoded (an entity could hide a scheme).
        const decoded = decodeXmlReferences(m[2] ?? m[3] ?? m[4] ?? '');
        if (decoded === undefined) return undefined;
        const value = decoded.replace(/[\s\u0000-\u001f]/g, '');
        if (!/^(https?:|mailto:|data:image\/(png|jpe?g|gif|webp)[;,])/i.test(value) && /^[^/?#]*:/.test(value)) return undefined;
      }
    }
    return new TextEncoder().encode(data);
  }
  const bytes = new Uint8Array(Buffer.from(data, 'base64'));
  const signature = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
  return bytes.length > signature.length && signature.every((b, i) => bytes[i] === b) ? bytes : undefined;
}

/**
 * An attribute value with its character references decoded (numeric, and the five XML names, also without ';' as HTML
 * reads them), or undefined for any other name (HTML knows names such as "&colon;") or a code point that does not exist.
 */
function decodeXmlReferences(value: string): string | undefined {
  const names: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  let ok = true;
  const out = value.replace(/&(#x[0-9a-f]+|#[0-9]+|[a-z][a-z0-9]*);?/gi, (_, ref: string) => {
    if (ref[0] !== '#') return names[ref.toLowerCase()] ?? ((ok = false), '');
    const code = ref[1] === 'x' || ref[1] === 'X' ? parseInt(ref.slice(2), 16) : parseInt(ref.slice(1), 10);
    if (!(code > 0 && code <= 0x10ffff)) return (ok = false), '';
    return String.fromCodePoint(code);
  });
  return ok ? out : undefined;
}

/** One error line for users: the error message without the stack. */
function errorMessageOf(err: unknown): string {
  if (err instanceof Error) return err.message || err.name;
  return typeof err === 'string' ? err : String(err);
}

/**
 * Full error text for the collapsible detail / logs (stack when available), followed by its causes: the renderers
 * throw readable messages and keep the library's technical error as `cause`.
 */
function errorDetailOf(err: unknown): string {
  let detail = '';
  let current: unknown = err;
  for (let depth = 0; depth < 4 && current !== undefined; depth++) {
    const text = current instanceof Error ? current.stack || `${current.name}: ${current.message}` : errorMessageOf(current);
    detail += depth === 0 ? text : `\nCaused by: ${text}`;
    current = current instanceof Error ? current.cause : undefined;
  }
  return detail;
}

/**
 * (v0.2.0) Optional handlers of a view for the editing messages of contract §2.7. A view sets the ones its phase
 * implements (`session.editHandlers = { onEdit: … }`, a one-line hook); a missing handler means "not available yet":
 * an `edit` is answered `blocked` "This action is not available.", any other message is logged and dropped.
 * `onEdit` must answer with exactly one `editResult` before the promise it returns settles (the session answers
 * `internal` for an edit that is still unanswered then, and drops a second answer).
 */
export interface ViewEditHandlers {
  /** The document's current host version (used when the session itself rejects an edit). Default 0. */
  version?(): number;
  onEdit?(msg: MessageOf<'edit'>): unknown;
  onEditAnyway?(msg: MessageOf<'editAnyway'>): unknown;
  onFind?(msg: MessageOf<'find'>): unknown;
  onFilter?(msg: MessageOf<'filter'>): unknown;
  onMeasure?(msg: MessageOf<'measure'>): unknown;
  onCommand?(msg: MessageOf<'command'>): unknown;
  onDraftTyped?(msg: MessageOf<'draftTyped'>): unknown;
  onSetMode?(msg: MessageOf<'setMode'>): unknown;
  onFlushed?(msg: MessageOf<'flushed'>): unknown;
  /** (0.2.5) After an `edit` that could not be read was refused. */
  onInvalidEdit?(): unknown;
  onStartEdit?(msg: MessageOf<'startEdit'>): unknown;
  onStopEdit?(msg: MessageOf<'stopEdit'>): unknown;
  onEngineRead?(msg: MessageOf<'engineRead'>): unknown;
}

/** Every open session (the test API finds a document's first panel here). */
const liveSessions = new Set<ViewerSession>();

/**
 * One webview panel showing one document. Validates incoming messages, tracks the ready handshake (and logs when it
 * never happens), remembers what the webview currently shows and ties listeners to the panel's lifetime.
 */
class ViewerSession implements vscode.Disposable {
  readonly fileName: string;
  /** What the webview displays: nothing yet (loading), a successful init, or the error view. */
  shown: 'nothing' | 'content' | 'error' = 'nothing';
  /** (v0.2.0) The view's handlers for the editing messages (see ViewEditHandlers). */
  editHandlers: ViewEditHandlers = {};
  /**
   * (v0.2.0) Edits received and not answered yet (each gets exactly one editResult). `epoch` = the webview life
   * (counted up by every 'ready'): a reloaded webview restarts its editIds, so an answer from an older life is dropped
   * and a new edit with the same id waits until the old one is closed. `closed` settles when the entry is removed.
   */
  private readonly openEdits = new Map<number, { epoch: number; closed: Promise<void>; close: () => void }>();
  private epoch = 0;
  /** (v0.2.0, test API) Lists that collect every message posted while a test message is handled. */
  private readonly captures = new Set<HostMessage[]>();

  private ready = false;
  private disposed = false;
  private readyTimer: ReturnType<typeof setTimeout> | undefined;
  private waitingForVisibility = false;
  /** (0.2.4) The page was loaded again after 'startFailed' (only once: a second failure would repeat for ever). */
  private startedAgain = false;
  private readonly disposables: vscode.Disposable[] = [];

  constructor(
    readonly panel: vscode.WebviewPanel,
    readonly uri: vscode.Uri,
    readonly kind: ViewKind,
    private readonly handler: (msg: WebviewMessage) => unknown,
  ) {
    this.fileName = fileNameOf(uri);
    this.disposables.push(
      panel.webview.onDidReceiveMessage((raw: unknown) => this.receive(raw)),
      panel.onDidChangeViewState(() => {
        if (this.waitingForVisibility && panel.visible && !this.ready) {
          this.waitingForVisibility = false;
          this.armReadyTimer();
        }
      }),
      panel.onDidDispose(() => this.dispose()),
    );
    liveSessions.add(this);
    this.armReadyTimer();
  }

  get webview(): vscode.Webview {
    return this.panel.webview;
  }

  /** True once the webview script has installed its listeners and reported 'ready'. */
  get isReady(): boolean {
    return this.ready && !this.disposed;
  }

  get isDisposed(): boolean {
    return this.disposed;
  }

  /** Loads the page again; nothing is posted until the new page reports 'ready'. */
  reload(html: string): void {
    this.ready = false;
    this.armReadyTimer();
    this.panel.webview.html = html;
  }

  /** Disposes `disposable` together with the panel. */
  onDispose(disposable: vscode.Disposable): void {
    if (this.disposed) disposable.dispose();
    else this.disposables.push(disposable);
  }

  post(msg: HostMessage): void {
    if (this.disposed) return;
    if (msg.type === 'editResult' && !this.settleEdit(msg)) return;
    for (const capture of this.captures) capture.push(msg);
    if (msg.type === 'init') this.shown = 'content';
    else if (msg.type === 'error') this.shown = 'error';
    try {
      Promise.resolve(this.panel.webview.postMessage(msg)).then(
        (delivered) => {
          if (!delivered && !this.disposed) getLog().debug(`[${this.kind}] '${msg.type}' not delivered to ${this.fileName}`);
        },
        (err: unknown) => logError(`[${this.kind}] Could not post '${msg.type}' to ${this.fileName}`, err),
      );
    } catch (err) {
      logError(`[${this.kind}] Could not post '${msg.type}' to ${this.fileName}`, err);
    }
  }

  /**
   * Shows the error view (with "Reopen as Text" for csv/md, "Reveal in Explorer" for xlsx/docx/pdf/pptx) and logs
   * `err` with its detail. `alreadyLogged`: `err` is a load / parse failure that its owner logged when it happened, so
   * showing it (again, e.g. after a webview reload or for a row request) adds no second error entry for one failure.
   */
  postError(summary: string, err?: unknown, alreadyLogged = false): void {
    const where = `[${this.kind}] ${summary} (${this.uri.toString(true)})`;
    if (err !== undefined && alreadyLogged) getLog().debug(`${where}: shown in the viewer (logged when it occurred)`);
    else if (err !== undefined) logError(where, err);
    else getLog().error(where);
    this.post({
      type: 'error',
      message: err === undefined ? summary : `${summary}: ${errorMessageOf(err)}`,
      detail: err === undefined ? undefined : errorDetailOf(err),
      canReopenAsText: this.kind === 'csv' || this.kind === 'markdown',
    });
  }

  dispose(): void {
    if (this.disposed) return;
    this.disposed = true;
    liveSessions.delete(this);
    this.clearReadyTimer();
    for (const disposable of this.disposables.splice(0)) {
      try {
        disposable.dispose();
      } catch (err) {
        logError(`[${this.kind}] Error while disposing the viewer of ${this.fileName}`, err);
      }
    }
  }

  /**
   * (v0.2.0, test API) Handles `raw` as if the webview had posted it; resolves with the messages posted to this panel
   * while it was handled.
   */
  async deliverForTest(raw: unknown): Promise<HostMessage[]> {
    const captured: HostMessage[] = [];
    this.captures.add(captured);
    try {
      await this.receive(raw);
    } finally {
      this.captures.delete(captured);
    }
    return captured;
  }

  /** (0.2.2 S4, test API) Records every message posted to this panel into `list` until the returned function is called. */
  recordForTest(list: HostMessage[]): () => void {
    this.captures.add(list);
    return () => void this.captures.delete(list);
  }

  /** Answers an edit with a rejection (the status line shows `reason`; never the error view, contract §0 rule 6). */
  rejectEdit(editId: number, code: EditRejectCode, reason: string, where?: string[], lost?: string[]): void {
    const version = this.editHandlers.version?.() ?? 0;
    this.post({ type: 'editResult', editId, accepted: false, code, reason, version, ...(where ? { where } : {}), ...(lost?.length ? { lost } : {}) });
  }

  private receive(raw: unknown): Promise<void> {
    if (this.disposed) return Promise.resolve();
    let msg: WebviewMessage | undefined;
    if (isRecord(raw) && raw.type === 'edit') {
      const openId = toIndex(raw.editId, Number.MAX_SAFE_INTEGER);
      const open = openId === undefined ? undefined : this.openEdits.get(openId);
      if (open) {
        if (open.epoch !== this.epoch) return open.closed.then(() => this.receive(raw)); // the old webview's edit
        // A buggy webview reused an id: the new message must not take the first edit's one answer.
        getLog().error(`[${this.kind}] Ignored an 'edit' with editId ${openId} that is still open from the viewer of ${this.fileName}`);
        return Promise.resolve();
      }
      // An edit is never dropped silently: a malformed one is answered 'invalid' (the webview rolls back its overlay).
      const parsed = parseEditMessage(raw, this.kind);
      if (!parsed.ok) {
        if (parsed.editId === undefined) {
          getLog().info(`[${this.kind}] Ignored an 'edit' message without a valid editId from the viewer of ${this.fileName}`);
        } else {
          this.openEdit(parsed.editId);
          this.rejectEdit(parsed.editId, 'invalid', parsed.reason);
          return Promise.resolve(this.editHandlers.onInvalidEdit?.()).then(() => undefined);
        }
        return Promise.resolve();
      }
      msg = parsed.msg;
    } else {
      msg = parseWebviewMessage(raw, this.kind);
    }
    if (!msg) {
      this.answerRead(raw, EDIT_TEXT.badRequest);
      const type = isRecord(raw) && typeof raw.type === 'string' ? `'${raw.type.slice(0, 64)}'` : 'malformed';
      getLog().debug(`[${this.kind}] Ignored ${type} message from the viewer of ${this.fileName}`);
      return Promise.resolve();
    }
    if (msg.type === 'startFailed') {
      if (this.startedAgain) return Promise.resolve();
      this.startedAgain = true;
      getLog().info(`[${this.kind}] ${this.fileName}: a program file of the viewer did not load; loading the page again`);
      const html = this.panel.webview.html;
      const nonce = createNonce(); // VS Code ignores the same HTML
      this.reload(html.replace(/nonce(="|-)[\w+/=-]+/g, `nonce$1${nonce}`).replace('<body ', '<body data-again '));
      return Promise.resolve();
    }
    if (msg.type === 'ready') {
      // A (re)loaded webview starts from the static loading page again.
      this.ready = true;
      this.epoch++;
      this.shown = 'nothing';
      this.waitingForVisibility = false;
      this.clearReadyTimer();
    }
    const message = msg;
    const epoch = this.epoch;
    if (message.type === 'edit') this.openEdit(message.editId);
    return Promise.resolve()
      .then(() => this.route(message))
      .catch((err: unknown) => {
        if (this.disposed) return;
        if (message.type === 'ready') this.postError(`Could not open "${this.fileName}"`, err);
        else logError(`[${this.kind}] Handling '${message.type}' failed for ${this.fileName}`, err);
      })
      .then(() => {
        // Every edit gets exactly one answer, also when its handler failed or did not answer.
        if (message.type !== 'edit' || this.disposed) return;
        const open = this.openEdits.get(message.editId);
        if (!open || open.epoch !== epoch) return;
        if (epoch !== this.epoch) {
          this.closeEdit(message.editId); // the webview that sent it is gone: nobody to tell
          return;
        }
        getLog().error(`[${this.kind}] Edit ${message.editId} of ${this.fileName} was not answered by its handler`);
        this.rejectEdit(message.editId, 'internal', EDIT_TEXT.internal);
      });
  }

  /** (v0.2.0) Editing messages go to the view's optional handlers (editHandlers); everything else to `handler`. */
  private route(msg: WebviewMessage): unknown {
    const h = this.editHandlers;
    switch (msg.type) {
      case 'edit':
        if (h.onEdit) return h.onEdit(msg);
        this.rejectEdit(msg.editId, 'blocked', EDIT_TEXT.notAvailable);
        return undefined;
      case 'editAnyway':
        return h.onEditAnyway ? h.onEditAnyway(msg) : this.notAvailable(msg);
      case 'find':
        return h.onFind ? h.onFind(msg) : this.answerRead(msg, EDIT_TEXT.notAvailable);
      case 'filter':
        return h.onFilter ? h.onFilter(msg) : this.answerRead(msg, EDIT_TEXT.notAvailable);
      case 'measure':
        return h.onMeasure ? h.onMeasure(msg) : this.answerRead(msg, EDIT_TEXT.notAvailable);
      case 'command':
        return h.onCommand ? h.onCommand(msg) : this.notAvailable(msg);
      case 'draftTyped':
        return h.onDraftTyped ? h.onDraftTyped(msg) : this.notAvailable(msg);
      case 'setMode':
        return h.onSetMode ? h.onSetMode(msg) : this.notAvailable(msg);
      case 'flushed':
        return h.onFlushed ? h.onFlushed(msg) : this.notAvailable(msg);
      case 'startEdit':
        return h.onStartEdit ? h.onStartEdit(msg) : this.notAvailable(msg);
      case 'stopEdit':
        return h.onStopEdit ? h.onStopEdit(msg) : this.notAvailable(msg);
      case 'engineRead':
        return h.onEngineRead ? h.onEngineRead(msg) : this.answerRead(msg, EDIT_TEXT.notAvailable);
      default:
        return this.handler(msg);
    }
  }

  /** A find / filter / measure that cannot be read, or that this view has no handler for, is answered with an error: the webview is waiting for it. */
  private answerRead(raw: unknown, error: string): void {
    if (!isRecord(raw)) return;
    const reqId = toInt(raw.reqId, 0, Number.MAX_SAFE_INTEGER);
    if (reqId === undefined) return;
    const version = this.editHandlers.version?.() ?? 0;
    const sheetId = toSheetId(raw.sheetId) ?? '';
    if (raw.type === 'engineRead') this.post({ type: 'engineReadResult', reqId, version, error });
    else if (raw.type === 'find') this.post({ type: 'findResult', reqId, version, matches: [], total: 0, truncated: false, error });
    else if (raw.type === 'filter') this.post({ type: 'filterResult', reqId, version, sheetId, error });
    else if (raw.type === 'measure') {
      this.post({ type: 'columnTexts', reqId, version, sheetId, axis: raw.axis === 'row' ? 'row' : 'col', index: 0, texts: [], error });
    }
  }

  private notAvailable(msg: WebviewMessage): void {
    getLog().info(`[${this.kind}] Ignored '${msg.type}' from the viewer of ${this.fileName}: not available in this view yet`);
  }

  private openEdit(editId: number): void {
    let close = (): void => undefined;
    const closed = new Promise<void>((resolve) => (close = resolve));
    this.openEdits.set(editId, { epoch: this.epoch, closed, close });
  }

  private closeEdit(editId: number): void {
    const open = this.openEdits.get(editId);
    this.openEdits.delete(editId);
    open?.close();
  }

  /** Called for every editResult before it is posted: false (dropped, logged) for a second answer to one edit. */
  private settleEdit(msg: Extract<HostMessage, { type: 'editResult' }>): boolean {
    const open = this.openEdits.get(msg.editId);
    if (!open) {
      getLog().error(`[${this.kind}] Dropped a second answer to edit ${msg.editId} of ${this.fileName}`);
      return false;
    }
    this.closeEdit(msg.editId);
    if (open.epoch !== this.epoch) {
      getLog().info(`[${this.kind}] Dropped the answer to edit ${msg.editId} of ${this.fileName}: the viewer was reloaded since`);
      return false;
    }
    if (!msg.accepted) {
      // Every rejection is logged (contract §3.4); the user sees it in the status line.
      getLog().info(`[${this.kind}] Edit ${msg.editId} of ${this.fileName} not applied (${msg.code}): ${msg.reason}`);
    }
    return true;
  }

  private armReadyTimer(): void {
    this.clearReadyTimer();
    this.readyTimer = setTimeout(() => {
      this.readyTimer = undefined;
      if (this.ready || this.disposed) return;
      if (!this.panel.visible) {
        // Hidden webviews may not load until shown; restart the clock when the panel becomes visible.
        this.waitingForVisibility = true;
        return;
      }
      getLog().warn(
        `[${this.kind}] The viewer of ${this.uri.toString(true)} did not report 'ready' within ` +
          `${READY_TIMEOUT_MS / 1000} s; dist/viewer.js probably failed to load or threw during start-up ` +
          `(run "Developer: Open Webview Developer Tools" for details).`,
      );
    }, READY_TIMEOUT_MS);
  }

  private clearReadyTimer(): void {
    if (this.readyTimer !== undefined) clearTimeout(this.readyTimer);
    this.readyTimer = undefined;
  }
}

/** Messages every viewer understands the same way. */
async function handleCommonMessage(
  session: ViewerSession,
  msg: WebviewMessage,
  policy: Omit<LinkPolicy, 'documentUri'>,
): Promise<void> {
  switch (msg.type) {
    case 'openLink':
      await openLink(msg.href, { ...policy, documentUri: session.uri });
      return;
    case 'reopenAsText':
      if (session.kind === 'csv' || session.kind === 'markdown') await reopenAsText(session.uri, session.panel.viewColumn);
      else getLog().warn(`[${session.kind}] Reopen as Text is not offered for ${session.fileName}; request ignored`);
      return;
    case 'revealInExplorer':
      await revealInOS(session.uri);
      return;
    case 'log':
      getLog()[msg.level](`[webview:${session.kind}] ${session.fileName}: ${msg.message}`);
      return;
    default:
      getLog().debug(`[${session.kind}] Ignored '${msg.type}' message (not applicable to this viewer)`);
  }
}

// ----- links -----

const EXTERNAL_LINK_SCHEMES: ReadonlySet<string> = new Set(['http', 'https', 'mailto']);
const SCHEME_RE = /^([a-zA-Z][a-zA-Z0-9+.-]*):/;
/** Drive letter + separator. The separator may still be encoded: markdown-it writes `C:\docs` as `C:%5Cdocs`. */
const WINDOWS_ABSOLUTE_RE = /^[a-zA-Z]:(?:[\\/]|%5c)/i;

/** Lower-case URI scheme of a link, or undefined for relative / absolute file-system paths. */
function linkScheme(href: string): string | undefined {
  if (WINDOWS_ABSOLUTE_RE.test(href)) return undefined;
  const match = SCHEME_RE.exec(href);
  return match ? match[1].toLowerCase() : undefined;
}

/**
 * A `file:` link as a Uri. Word stores local hyperlinks as `file:///C:\dir\Other.docx` (Windows separators, spaces
 * often unencoded): backslashes in the path are separators, not part of a name.
 */
function fileLinkUri(link: string): vscode.Uri {
  const hashAt = link.indexOf('#');
  const main = hashAt >= 0 ? link.slice(0, hashAt) : link;
  return vscode.Uri.parse(main.replace(/\\/g, '/') + (hashAt >= 0 ? link.slice(hashAt) : ''), true);
}

/** Splits `path?query#fragment` (all parts still encoded). */
function splitHref(href: string): { path: string; query: string; fragment: string } {
  const hashAt = href.indexOf('#');
  const fragment = hashAt >= 0 ? href.slice(hashAt + 1) : '';
  const rest = hashAt >= 0 ? href.slice(0, hashAt) : href;
  const queryAt = rest.indexOf('?');
  return {
    path: queryAt >= 0 ? rest.slice(0, queryAt) : rest,
    query: queryAt >= 0 ? rest.slice(queryAt + 1) : '',
    fragment,
  };
}

function safeDecode(text: string): string {
  try {
    return decodeURIComponent(text);
  } catch {
    return text;
  }
}

/**
 * Resolves a link/image path (as written in the document, still URI-encoded, without query/fragment) to a URI:
 * relative paths against the document's folder, `/x` against the document's workspace folder, Windows absolute
 * and UNC paths as files. Backslashes are accepted as separators (Excel links often use them).
 */
function resolveLocalPath(rawPath: string, documentUri: vscode.Uri): vscode.Uri | undefined {
  if (!rawPath) return undefined;
  const unescaped = safeDecode(rawPath);
  const isUnc = unescaped.startsWith('\\\\');
  const decoded = unescaped.replace(/\\/g, '/');
  if (WINDOWS_ABSOLUTE_RE.test(decoded) || isUnc) return vscode.Uri.file(decoded);
  if (decoded.startsWith('//')) return undefined; // protocol-relative URL: not a local path
  const firstFolder = vscode.workspace.workspaceFolders?.[0]?.uri;
  if (documentUri.scheme === 'untitled') {
    // An unsaved document has no folder: resolve against the first workspace folder, if any.
    return firstFolder ? vscode.Uri.joinPath(firstFolder, decoded) : undefined;
  }
  const base = documentUri.with({ query: '', fragment: '' });
  if (decoded.startsWith('/')) {
    const folder = vscode.workspace.getWorkspaceFolder(base);
    return folder ? vscode.Uri.joinPath(folder.uri, decoded) : base.with({ path: decoded });
  }
  return vscode.Uri.joinPath(base, '..', decoded);
}

/**
 * Line fragments as VS Code's Markdown links accept them -> editor selection (1-based): `#L10` or `#10` (line 10),
 * `#L10,5` (line 10, column 5), `#L10-L20`, `#L10,5-L20,2`. A reversed range is swapped; line 0 is not a line. A range
 * end without a column includes that whole line (`#L10-L20` selects lines 10 to 20, like GitHub's highlight).
 */
function selectionFromFragment(fragment: string): vscode.Range | undefined {
  const match = /^L?(\d+)(?:,(\d+))?(?:-L?(\d+)(?:,(\d+))?)?$/i.exec(fragment);
  if (!match || Number(match[1]) === 0 || Number(match[3]) === 0) return undefined;
  const point = (line: string, column: string | undefined) => ({
    line: Number(line) - 1,
    column: column === undefined ? undefined : Math.max(0, Number(column) - 1),
  });
  let start = point(match[1], match[2]);
  if (match[3] === undefined) return new vscode.Range(start.line, start.column ?? 0, start.line, start.column ?? 0);
  let end = point(match[3], match[4]);
  if (end.line < start.line || (end.line === start.line && (end.column ?? 0) < (start.column ?? 0))) {
    [start, end] = [end, start];
  }
  return end.column === undefined
    ? new vscode.Range(start.line, start.column ?? 0, end.line + 1, 0)
    : new vscode.Range(start.line, start.column ?? 0, end.line, end.column);
}

function displayPath(uri: vscode.Uri): string {
  return uri.scheme === 'file' ? uri.fsPath : uri.toString(true);
}

/**
 * A heading fragment of a link to a Markdown file (`other.md#install-steps`) -> the heading's line, found with the
 * renderer's slugs (the preview's ids: exact, then case-insensitive, also with GitHub's `user-content-` prefix).
 */
async function headingFromFragment(target: vscode.Uri, fragment: string): Promise<vscode.Range | undefined> {
  if (!fragment || viewKindForUri(target) !== 'markdown') return undefined;
  let text: string;
  try {
    text = (await vscode.workspace.openTextDocument(target)).getText(); // the open (maybe unsaved) text if there is one
  } catch {
    return undefined; // unreadable / too large for the extension host: open it at the top
  }
  const toc = markdownHeadings(text);
  const ids = [fragment, fragment.replace(/^user-content-/i, '')];
  const entry =
    toc.find((t) => ids.includes(t.slug)) ?? toc.find((t) => ids.some((id) => id.toLowerCase() === t.slug.toLowerCase()));
  return entry ? new vscode.Range(entry.line, 0, entry.line, 0) : undefined;
}

/** A missing file. Other stat failures are not "not found", e.g. a UNC host refused by `security.allowedUNCHosts`. */
function isFileNotFound(err: unknown): boolean {
  return err instanceof vscode.FileSystemError && err.code === 'FileNotFound';
}

/**
 * Opens a local target: directories are revealed in the explorer, files open in their default editor. Like VS Code's
 * Markdown links, a fragment is first the heading it names in a Markdown file (`#l2` -> `## L2`), else a line
 * (`#L10`, `#10`, `#L10,5`, `#L10-L20`). A Markdown file goes to `openMarkdown` when given.
 */
async function openLocalTarget(target: vscode.Uri, fragment: string, openMarkdown?: LinkPolicy['openMarkdown']): Promise<void> {
  let stat: vscode.FileStat;
  try {
    stat = await vscode.workspace.fs.stat(target);
  } catch (err) {
    if (isFileNotFound(err)) {
      void vscode.window.showWarningMessage(`FileStudio could not find "${displayPath(target)}".`);
      return;
    }
    // VS Code's own reason, e.g. "UNC host 'server' access is not allowed. Please update the
    // 'security.allowedUNCHosts' setting if you want to allow this host." (the file may well exist).
    getLog().warn(`Could not open link target ${target.toString(true)}: ${errorMessageOf(err)}`);
    void vscode.window.showWarningMessage(`FileStudio could not open "${displayPath(target)}": ${errorMessageOf(err)}`);
    return;
  }
  if (stat.type & vscode.FileType.Directory) {
    await vscode.commands.executeCommand('revealInExplorer', target);
    return;
  }
  if (openMarkdown && viewKindForUri(target) === 'markdown') {
    await openMarkdown(target, fragment);
    return;
  }
  const selection = (await headingFromFragment(target, fragment)) ?? selectionFromFragment(fragment);
  await vscode.commands.executeCommand('vscode.open', target, selection ? { selection } : undefined);
}

function reportBlockedLink(href: string, reason: string): void {
  getLog().warn(`Blocked link "${href.slice(0, 200)}": ${reason}`);
  void vscode.window.showWarningMessage(`FileStudio did not open the link: ${reason}.`);
}

/**
 * Opens an http/https/mailto URL in the browser / mail client exactly as written. It is normalized the way a browser
 * normalizes an href (WHATWG URL: spaces and non-ASCII percent-encoded, existing escapes kept) and handed to VS Code
 * as a string. A Uri would be opened as encodeURI(uri.toString(true)), which decodes and re-encodes every escape
 * (`?q=C%23` -> `C%2523`, `a%26b` -> `a&b`, `C%2B%2B` -> `C++`).
 */
async function openExternalUrl(link: string): Promise<void> {
  let url: string;
  try {
    url = new URL(link).href;
  } catch {
    reportBlockedLink(link, 'it is not a valid web address');
    return;
  }
  // Typed as Uri, but the extension host accepts a string and the opener then uses it as is.
  await vscode.env.openExternal(url as unknown as vscode.Uri);
}

/** How a viewer follows links (see openLink). */
interface LinkPolicy {
  documentUri: vscode.Uri;
  /** `file:` URIs and relative / absolute paths open inside VS Code (else only http/https/mailto). */
  allowLocal: boolean;
  /** A local link to the document itself (`readme.md#usage` in readme.md): handled by the viewer, not opened again. */
  onSameDocument?: (fragment: string) => void;
  /** (0.2.2) Opens a link to another Markdown file (absent: like any other file). */
  openMarkdown?: (target: vscode.Uri, fragment: string) => Promise<void>;
}

/**
 * Follows a link clicked in a viewer. http/https/mailto open externally; with `allowLocal`, `file:` URIs and
 * relative/absolute paths open inside VS Code (a link to the document itself goes to `onSameDocument` when given).
 * Every other scheme (notably `command:`) is refused.
 */
export async function openLink(href: string, policy: LinkPolicy): Promise<void> {
  const link = href.trim();
  if (!link || link.startsWith('#')) return; // in-page anchors are handled by the webview
  try {
    const scheme = linkScheme(link);
    let target: vscode.Uri | undefined;
    let fragment: string;
    if (scheme !== undefined) {
      if (EXTERNAL_LINK_SCHEMES.has(scheme)) {
        await openExternalUrl(link);
        return;
      }
      if (scheme !== 'file' || !policy.allowLocal) {
        reportBlockedLink(link, `"${scheme}:" links are not allowed`);
        return;
      }
      const uri = fileLinkUri(link);
      target = uri.with({ query: '', fragment: '' });
      fragment = uri.fragment;
    } else {
      if (!policy.allowLocal) {
        reportBlockedLink(link, 'only http, https and mailto links can be opened from this document');
        return;
      }
      const parts = splitHref(link);
      target = resolveLocalPath(parts.path, policy.documentUri);
      fragment = safeDecode(parts.fragment);
      if (!target) {
        reportBlockedLink(link, 'the link target is not a local path');
        return;
      }
    }
    if (policy.onSameDocument && isSameFile(target, policy.documentUri)) {
      policy.onSameDocument(fragment);
      return;
    }
    await openLocalTarget(target, fragment, policy.openMarkdown);
  } catch (err) {
    logError(`Could not open link "${link.slice(0, 200)}"`, err);
    void vscode.window.showErrorMessage(`FileStudio could not open the link: ${errorMessageOf(err)}`);
  }
}

// ===== SHARED: EDIT GATE =====
// (v0.2.0, track F; contract §3) The extension host is the authority for every change FileStudio makes to a file.
// Building blocks for every editable view: one serial queue per document, the kill switch (4 settings, read on every
// call), the read-only check, checkEditable (§3.2 steps 1-3), the reject texts (§3.4), ask() for every modal prompt
// (§3.6; answered by the test API in tests), checkTextFidelity (§8.6) and a registry of open documents whose edit
// state follows the settings (one config listener). The document-specific steps (version rule, planning, applying)
// belong to the phase that owns the document (P1/P2 xlsx, P3 csv, P6 Markdown WYSIWYG). Turning editing off stops
// only NEW edits: save, revert, undo/redo and backup of a dirty document never check the kill switch (D-075).

// ----- texts (contract §3.4) -----

/** User texts of rejected edits and of not-editable states (status line, aria-live; every rejection is also logged). */
export const EDIT_TEXT = {
  disabled: (setting: string): string => `Editing is turned off (setting ${setting}).`,
  /** `why`: 'files.readonlyInclude', 'Git version', 'no write permission', 'read-only file system'. */
  readOnly: (why: string): string => `This file is read-only (${why}).`,
  failed: 'VS Code did not apply the change. The file was not changed.',
  stale: 'The file changed while you were editing. Your change was not applied; the view was refreshed.',
  lossy: 'This file has content FileStudio cannot show or update. Choose "Edit anyway" to edit it.',
  fidelity: 'Saving in VS Code would also change parts of this file you did not edit. Choose "Edit anyway" to edit it.',
  fidelityTitle: 'Saving in VS Code changes parts of this file you did not edit.',
  fidelityPending: 'FileStudio is still checking this file; try again in a moment.',
  checking: 'Checking the file…',
  fidelityUnreadable: 'FileStudio could not check how VS Code will save this file.',
  invalid: 'FileStudio could not read this change. Nothing was changed.',
  tooLarge: (limit: string): string => `This change is too large (max ${limit}).`,
  badFormula: "There's a problem with this formula.",
  badPattern: 'There is a problem with this search pattern.',
  badRequest: 'FileStudio could not read this request.',
  badSheetName: 'This sheet name cannot be used.',
  loneSurrogate: 'The text has an unpaired surrogate character and cannot be saved.',
  internal: 'Internal check failed. Nothing was changed.',
  poisoned: 'An internal error happened. Your file on disk was not changed. Use Revert File to reload.',
  notAvailable: 'This action is not available.',
} as const;

// ----- serial queue (contract §3.1) -----

/**
 * Runs jobs one at a time, in the order they were added (FIFO). A job that throws or rejects does not stop the
 * queue: its own promise rejects and the next job starts. One queue per document runs edits, VS Code undo/redo
 * callbacks, save, revert, disk reloads and Markdown task toggles (contract §3.1); reads do not wait.
 */
export class SerialQueue {
  private tail: Promise<void> = Promise.resolve();
  private waiting = 0;

  /** Jobs added and not finished yet (running included). */
  get size(): number {
    return this.waiting;
  }

  run<T>(job: () => T | Promise<T>): Promise<T> {
    this.waiting++;
    const result = this.tail.then(job);
    const done = (): void => {
      this.waiting--;
    };
    this.tail = result.then(done, done);
    return result;
  }
}

// ----- prompts (contract §3.6) -----

/**
 * Every modal question FileStudio asks goes through here (contract §0 rule 7). In ExtensionMode.Test the answer comes
 * from the test API queue (TEST API `answer`); with no queued answer it is undefined (= Cancel), so a test never waits
 * on a dialog. A queued answer that is not one of `buttons` also counts as Cancel. Every question is logged.
 */
export async function ask(
  id: AskId,
  message: string,
  options: { modal: boolean; detail?: string },
  ...buttons: string[]
): Promise<string | undefined> {
  if (testApiEnabled) {
    const queued = testAnswers.get(id);
    const hasAnswer = queued !== undefined && queued.length > 0;
    const answer = hasAnswer ? queued.shift() : undefined;
    const chosen = answer !== undefined && buttons.includes(answer) ? answer : undefined;
    getLog().info(
      `[test] ask('${id}') "${message}" -> ${chosen === undefined ? 'Cancel' : `"${chosen}"`}` +
        (hasAnswer ? '' : ' (no queued answer)'),
    );
    return chosen;
  }
  const answer = await vscode.window.showWarningMessage(message, options, ...buttons);
  getLog().info(`Asked (${id}) "${message}" -> ${answer === undefined ? 'Cancel' : `"${answer}"`}`);
  return answer;
}

// ----- kill switch and read-only (contract §3.2 steps 1-2) -----

/** The document formats FileStudio can change. */
export type EditFormat = 'xlsx' | 'csv' | 'markdown' | EngineFormat;

/** The editing settings (contract §11): the master switch and one per format. */
export const EDIT_SETTINGS = [
  'fileStudio.editing.enabled',
  'fileStudio.xlsx.editing',
  'fileStudio.csv.editing',
  'fileStudio.markdown.editing',
  'fileStudio.docx.editing',
  'fileStudio.pptx.editing',
  'fileStudio.pdf.editing',
] as const;

/**
 * The setting that turns editing of `f` off for `uri` (the master switch first), or undefined when editing is on.
 * Read on every call (no cache). Only an explicit `false` turns editing off (the default is true).
 */
export function disabledEditSetting(f: EditFormat, uri: vscode.Uri): string | undefined {
  const config = vscode.workspace.getConfiguration('fileStudio', uri);
  // Off for any value but true: a hand-edited "false", 0 or null must not leave editing on. Unset (undefined) = on.
  const off = (v: unknown): boolean => v !== undefined && v !== true;
  if (off(config.get<unknown>('editing.enabled'))) return 'fileStudio.editing.enabled';
  if (off(config.get<unknown>(`${f}.editing`))) return `fileStudio.${f}.editing`;
  return undefined;
}

/** Kill switch (contract §3.1): `fileStudio.editing.enabled` && `fileStudio.<f>.editing`, read on every call. */
export function editingEnabled(f: EditFormat, uri: vscode.Uri): boolean {
  return disabledEditSetting(f, uri) === undefined;
}

/**
 * Why VS Code's own editor treats `uri` as read-only (filesConfigurationService.isReadonly), or undefined: a read-only
 * file system ('Git version' for git:), then `files.readonlyInclude`, or `files.readonlyFromPermissions` with a file
 * that cannot be written ('no write permission'), both unless `files.readonlyExclude` matches. Like VS Code, a glob
 * matches the path relative to the workspace folder or the absolute path. "Set Active Editor Read-only in Session" is
 * not visible to extensions (an edit is then refused by VS Code: EDIT_TEXT.failed). `target`: the TextDocument when
 * there is one; otherwise (xlsx) a minimal {uri, languageId} object stands in for it in languages.match (F WP7 checks
 * this in a real VS Code).
 */
export async function readonlyReasonOf(uri: vscode.Uri, target?: vscode.TextDocument): Promise<string | undefined> {
  if (vscode.workspace.fs.isWritableFileSystem(uri.scheme) === false) {
    return uri.scheme === 'git' ? 'Git version' : 'read-only file system';
  }
  const document = target ?? ({ uri, languageId: '' } as unknown as vscode.TextDocument);
  const files = vscode.workspace.getConfiguration('files', uri);
  const folder = vscode.workspace.getWorkspaceFolder(uri);
  const matches = (setting: string): boolean =>
    Object.entries(files.get<Record<string, boolean>>(setting) ?? {}).some(
      ([glob, on]) =>
        on === true &&
        (vscode.languages.match({ pattern: glob }, document) > 0 ||
          (folder !== undefined && vscode.languages.match({ pattern: new vscode.RelativePattern(folder, glob) }, document) > 0)),
    );
  if (matches('readonlyInclude')) return matches('readonlyExclude') ? undefined : 'files.readonlyInclude';
  // files.readonlyFromPermissions is window-scoped: read it without a resource (as VS Code does), or the extension
  // host logs "Accessing a window scoped configuration for a resource is not expected".
  if (uri.scheme === 'file' && vscode.workspace.getConfiguration('files').get<boolean>('readonlyFromPermissions') === true) {
    try {
      await access(uri.fsPath, fsConstants.W_OK);
    } catch (err) {
      // A file that is gone is not read-only: VS Code shows it as deleted, and a save writes it again.
      if ((err as NodeJS.ErrnoException)?.code !== 'ENOENT') return matches('readonlyExclude') ? undefined : 'no write permission';
    }
  }
  return undefined;
}

/** `isReadonlyDocument` generalised to a Uri (contract §3.1). */
export async function isReadonlyResource(uri: vscode.Uri): Promise<boolean> {
  return (await readonlyReasonOf(uri)) !== undefined;
}

// ----- gate (contract §3.1, §3.2) -----

export type GateResult = { ok: true } | { ok: false; code: EditRejectCode; reason: string };

/** The document's own state for the gate (contract §3.1), kept by the phase that owns the document. */
export interface DocGateState {
  /** xlsx: an undo/redo/rollback step failed (contract §3.5). */
  poisoned?: boolean;
  /** xlsx: lossy features, "Edit anyway" accepted or not. */
  lossy?: { accepted: boolean };
  /** csv / Markdown WYSIWYG: checkTextFidelity result (pending = not finished yet = not editable, D-072). */
  fidelity?: { pending?: boolean; ok: boolean; accepted: boolean; blocked?: string };
  /** A hard block (unpatchable package, unclosed quote, …): user text. */
  block?: string;
}

/** §3.2 step 3 (synchronous): document state → poisoned, hard blocks (before lossy: no "Edit anyway" for a hard read-only file), lossy, fidelity (pending first). */
export function documentGate(s: DocGateState): GateResult {
  if (s.poisoned) return { ok: false, code: 'internal', reason: EDIT_TEXT.poisoned };
  if (s.block !== undefined) return { ok: false, code: 'blocked', reason: s.block };
  if (s.lossy && !s.lossy.accepted) return { ok: false, code: 'lossy', reason: EDIT_TEXT.lossy };
  if (s.fidelity) {
    if (s.fidelity.pending) return { ok: false, code: 'fidelity', reason: EDIT_TEXT.fidelityPending };
    if (s.fidelity.blocked !== undefined) return { ok: false, code: 'blocked', reason: s.fidelity.blocked };
    if (!s.fidelity.ok && !s.fidelity.accepted) return { ok: false, code: 'fidelity', reason: EDIT_TEXT.fidelity };
  }
  return { ok: true };
}

/**
 * §3.2 steps 1-3 for one edit or toggle (call it inside the document queue): kill switch (sync) → read-only (async)
 * → document state. The kill switch is read again after the read-only await, so a setting turned off meanwhile still
 * wins. The caller then runs step 4 (version rule → plan → apply) synchronously, with no await in between.
 * Never rejects: a check that fails unexpectedly refuses the edit ('internal').
 */
export async function checkEditable(
  f: EditFormat,
  uri: vscode.Uri,
  s: DocGateState = {},
  target?: vscode.TextDocument,
): Promise<GateResult> {
  try {
    let off = disabledEditSetting(f, uri);
    if (off !== undefined) return { ok: false, code: 'disabled', reason: EDIT_TEXT.disabled(off) };
    const readOnly = await readonlyReasonOf(uri, target);
    off = disabledEditSetting(f, uri);
    if (off !== undefined) return { ok: false, code: 'disabled', reason: EDIT_TEXT.disabled(off) };
    if (readOnly !== undefined) return { ok: false, code: 'readOnly', reason: EDIT_TEXT.readOnly(readOnly) };
    return documentGate(s);
  } catch (err) {
    logError(`Could not check whether ${uri.toString(true)} can be edited`, err);
    return { ok: false, code: 'internal', reason: EDIT_TEXT.internal };
  }
}

/** EditState for a gate result: editable with `kinds`, or not editable with the code and reason (and no kinds). */
export function editStateOf(result: GateResult, kinds: EditKind[]): EditState {
  return result.ok ? { editable: true, kinds } : { editable: false, code: result.code, reason: result.reason, kinds: [] };
}

/** xlsx and CSV until their editing phases land (contract §14 F): view-only exactly as 0.1.2, no banner or message. */
export function viewOnlyEditState(): EditState {
  return { editable: false, kinds: [] };
}

function sameEditState(a: EditState | undefined, b: EditState | undefined): boolean {
  return a !== undefined && b !== undefined && JSON.stringify(a) === JSON.stringify(b);
}

// ----- text fidelity (contract §8.6, D-035, D-072) -----

/** Largest file checkTextFidelity reads (VS Code gives extensions at most 50 MB of text anyway). */
const FIDELITY_MAX_BYTES = 50 * 1024 * 1024;

/** Result of checkTextFidelity (the caller stores it in DocGateState.fidelity and its EditState). */
export interface TextFidelity {
  /** Saving in VS Code writes back exactly the bytes on disk (or there is nothing on disk to change: untitled). */
  ok: boolean;
  /** Never editable: the text was decoded with the wrong encoding (user text, no "Edit anyway"). */
  blocked?: string;
  /** Not ok and not blocked: what VS Code's save would change, for the "Edit anyway" question and the banner. */
  canEditAnyway?: { title: string; details: string[] };
}

/** VS Code API newer than @types/vscode 1.90 (engine ^1.123): workspace.encode / decode and TextDocument.encoding. */
interface TextCodecApi {
  encode(text: string, options: { encoding: string }): Thenable<Uint8Array>;
  decode(content: Uint8Array, options: { encoding: string }): Thenable<string>;
}

/**
 * Text an edit inserts that the document's file encoding cannot hold (for example a CJK character in a windows1252 file):
 * VS Code would save it as '?'. Returns the user message and these characters, or undefined when every character survives a round trip
 * (always for UTF encodings and for plain ASCII). When the codec API is missing the open-time check already blocked editing.
 */
async function unencodableText(document: vscode.TextDocument, edits: readonly { text: string }[]): Promise<{ reason: string; lost: string[]; encoding: string } | undefined> {
  const encoding = (document as unknown as { encoding?: unknown }).encoding;
  if (typeof encoding !== 'string' || /^utf/i.test(encoding)) return undefined;
  const inserted = edits.map((e) => e.text).join('');
  if (/^[\x00-\x7f]*$/.test(inserted)) return undefined;
  const codec = vscode.workspace as unknown as Partial<TextCodecApi>;
  if (typeof codec.encode !== 'function' || typeof codec.decode !== 'function') return undefined;
  let lost: string[] = [];
  try {
    const encode = codec.encode.bind(codec);
    const decode = codec.decode.bind(codec);
    const saved = async (text: string): Promise<string> => decode(await encode(text, { encoding }), { encoding });
    if ((await saved(inserted)) === inserted) return undefined;
    const chars = [...new Set(inserted.replace(/[\x00-\x7f]/g, ''))];
    const back = (await saved(chars.join('\n'))).split('\n');
    if (back.length === chars.length) lost = chars.filter((ch, i) => back[i] !== ch);
  } catch (err) {
    getLog().info(`[csv] Could not check the encoding of an edit: ${errorMessageOf(err)}`);
  }
  const reason = `This file is saved as ${encoding}, which cannot hold every character of this edit (they would be saved as "?"). Remove those characters, or save the file as UTF-8 first ("Save with Encoding").`;
  return { reason, lost, encoding };
}

function fidelityChanges(details: string[]): TextFidelity {
  return { ok: false, canEditAnyway: { title: EDIT_TEXT.fidelityTitle, details } };
}

function plural(n: number, word: string): string {
  return `${n.toLocaleString('en-US')} ${word}${n === 1 ? '' : 's'}`;
}

/** Line breaks in `text` by kind. */
function countLineBreaks(text: string): { crlf: number; lf: number; cr: number } {
  let crlf = 0;
  let lf = 0;
  let cr = 0;
  for (let i = 0; i < text.length; i++) {
    const ch = text.charCodeAt(i);
    if (ch === 13) {
      if (text.charCodeAt(i + 1) === 10) {
        crlf++;
        i++;
      } else cr++;
    } else if (ch === 10) lf++;
  }
  return { crlf, lf, cr };
}

function countChar(text: string, code: number): number {
  let n = 0;
  for (let i = 0; i < text.length; i++) if (text.charCodeAt(i) === code) n++;
  return n;
}

/** Byte sequence of U+FFFD / of a BOM in `encoding` (undefined: the encoding cannot store it). */
function encodedMark(encoding: string, mark: 'replacement' | 'bom'): number[] | undefined {
  const enc = encoding.toLowerCase();
  if (enc === 'utf8' || enc === 'utf8bom') return mark === 'replacement' ? [0xef, 0xbf, 0xbd] : [0xef, 0xbb, 0xbf];
  if (enc === 'utf16le') return mark === 'replacement' ? [0xfd, 0xff] : [0xff, 0xfe];
  if (enc === 'utf16be') return mark === 'replacement' ? [0xff, 0xfd] : [0xfe, 0xff];
  return undefined;
}

function startsWithAt(bytes: Uint8Array, at: number, seq: number[]): boolean {
  for (let k = 0; k < seq.length; k++) if (bytes[at + k] !== seq[k]) return false;
  return true;
}

/** U+FFFD characters really stored in the bytes (UTF-16: at character boundaries only). */
function countReplacementBytes(bytes: Uint8Array, encoding: string): number {
  const seq = encodedMark(encoding, 'replacement');
  if (!seq) return 0;
  const step = seq.length === 2 ? 2 : 1;
  let n = 0;
  for (let i = 0; i + seq.length <= bytes.length; i += step) if (startsWithAt(bytes, i, seq)) n++;
  return n;
}

/** Byte order marks at the very start of the bytes. */
function countLeadingBoms(bytes: Uint8Array, encoding: string): number {
  const seq = encodedMark(encoding, 'bom');
  if (!seq) return 0;
  let n = 0;
  while (startsWithAt(bytes, n * seq.length, seq)) n++;
  return n;
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

/** Lines that end in spaces or tabs (VS Code's trimTrailingWhitespace). A plain loop: no array of matches, linear. */
function countTrailingWhitespaceLines(text: string): number {
  let n = 0;
  let inRun = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text.charCodeAt(i);
    if (ch === 32 || ch === 9) inRun = true;
    else {
      if (inRun && (ch === 10 || ch === 13)) n++;
      inRun = false;
    }
  }
  return inRun ? n + 1 : n;
}

/**
 * What VS Code's save participants will change in `text` with the user's settings (read for the document, so the
 * `[csv]` / `[markdown]` language overrides apply): trailing whitespace, a missing final newline, extra final newlines.
 */
function saveSettingChanges(document: vscode.TextDocument, text: string): string[] {
  const files = vscode.workspace.getConfiguration('files', document);
  const details: string[] = [];
  if (files.get<unknown>('trimTrailingWhitespace') === true) {
    const lines = countTrailingWhitespaceLines(text);
    if (lines > 0) {
      details.push(`VS Code will remove spaces at the end of ${plural(lines, 'line')} (setting files.trimTrailingWhitespace).`);
    }
  }
  if (files.get<unknown>('insertFinalNewline') === true && text.length > 0 && !/[\r\n]$/.test(text) && !/(?:^|[\r\n])[ \t]+$/.test(text)) {
    // (VS Code adds nothing when the last line is only spaces or tabs.)
    details.push('VS Code will add a line break at the end of the file (setting files.insertFinalNewline).');
  }
  if (files.get<unknown>('trimFinalNewlines') === true) {
    // VS Code's rule (checked in 1.142): only truly empty lines are trimmed (a line of spaces stays and stops the
    // trimming); a file of line breaks only becomes empty. The last "line" after the final line break is not extra.
    // Scans from the end: no array of lines for a big file.
    let blank = 0;
    let e = text.length;
    for (;;) {
      const prev = e > 0 ? text.charCodeAt(e - 1) : -1;
      if (e > 0 && prev !== 10 && prev !== 13) break; // a line with text
      blank++; // the line that ends at e is empty
      if (e === 0) break;
      e -= prev === 10 && e >= 2 && text.charCodeAt(e - 2) === 13 ? 2 : 1;
    }
    const extra = blank - 1;
    if (extra > 0) {
      details.push(`VS Code will remove ${plural(extra, 'empty line')} at the end of the file (setting files.trimFinalNewlines).`);
    }
  }
  return details;
}

/**
 * Checks whether saving `document` in VS Code writes back the bytes on disk unchanged (contract §8.6, D-035, D-072):
 * CSV and Markdown WYSIWYG call it (P3, P6) once per open and again after a non-own change that leaves the document
 * clean; Markdown task toggles are exempt. `untitled:` → ok. The file's bytes are compared with
 * `workspace.encode(getText(), {encoding: document.encoding})`; a difference is explained (mixed / CR-only line
 * breaks with counts; several leading BOMs are the same bytes), and VS Code's save settings are counted (trim trailing whitespace,
 * insert / trim final newlines). Replacement characters that are not in the bytes (wrong encoding) → `blocked`.
 * Unreadable bytes, a file over 50 MB or a VS Code without the encoding API → not ok with "Edit anyway"
 * (EDIT_TEXT.fidelityUnreadable). A document already dirty is judged by the line breaks on disk only.
 */
export async function checkTextFidelity(document: vscode.TextDocument): Promise<TextFidelity> {
  const uri = document.uri;
  if (uri.scheme === 'untitled') return { ok: true };
  const text = document.getText();
  const { version, isDirty } = document;
  let details: string[];
  try {
    details = saveSettingChanges(document, text);
  } catch (err) {
    logError(`[fidelity] Could not read the save settings for ${uri.toString(true)}`, err);
    return fidelityChanges([EDIT_TEXT.fidelityUnreadable]);
  }
  const codec = vscode.workspace as unknown as Partial<TextCodecApi>;
  const encoding = (document as unknown as { encoding?: unknown }).encoding;
  let disk: Uint8Array;
  let diskText: string;
  try {
    if (typeof codec.encode !== 'function' || typeof codec.decode !== 'function' || typeof encoding !== 'string') {
      throw new Error('this VS Code has no text encoding API');
    }
    const stat = await vscode.workspace.fs.stat(uri);
    if (stat.size > FIDELITY_MAX_BYTES) throw new Error('the file is larger than 50 MB');
    disk = await vscode.workspace.fs.readFile(uri);
    const encoded = isDirty ? undefined : await codec.encode(text, { encoding });
    // Typing, Undo or a save came meanwhile: the text and the bytes are not of the same moment.
    if (document.version !== version || document.isDirty !== isDirty) return await checkTextFidelity(document);
    if (encoded) {
      // VS Code strips every leading BOM from the text but writes them all back on save (checked in 1.142): a file with
      // several BOMs is the same bytes when only the extra BOMs differ.
      const boms = countLeadingBoms(disk, encoding);
      const bomLength = encodedMark(encoding, 'bom')?.length ?? 0;
      if (sameBytes(encoded, disk) || (boms > 1 && sameBytes(encoded, disk.subarray((boms - 1) * bomLength)))) {
        return details.length === 0 ? { ok: true } : fidelityChanges(details);
      }
    }
    diskText = await codec.decode(disk, { encoding });
  } catch (err) {
    getLog().info(`[fidelity] Could not check how VS Code will save ${uri.toString(true)}: ${errorMessageOf(err)}`);
    return fidelityChanges([EDIT_TEXT.fidelityUnreadable, ...details]);
  }
  // Wrong encoding: decoding put replacement characters where the bytes have none; a save would write U+FFFD there.
  if (countChar(diskText, 0xfffd) > countReplacementBytes(disk, encoding)) {
    return {
      ok: false,
      blocked:
        `FileStudio cannot edit this file safely: it is not valid ${encoding} text. ` +
        'Use "Reopen with Encoding" in VS Code to open it with the right encoding.',
    };
  }
  const explained: string[] = [];
  const breaks = countLineBreaks(diskText);
  const toCrlf = document.eol === vscode.EndOfLine.CRLF;
  const target = toCrlf ? 'CRLF' : 'LF';
  const changes: [number, string][] = toCrlf
    ? [
        [breaks.lf, 'LF'],
        [breaks.cr, 'CR'],
      ]
    : [
        [breaks.crlf, 'CRLF'],
        [breaks.cr, 'CR'],
      ];
  for (const [count, from] of changes) {
    if (count > 0) explained.push(`VS Code will change ${plural(count, 'line break')} (${from} → ${target}).`);
  }
  // A clean document whose bytes differ for no reason found above: still not the same bytes.
  if (!isDirty && explained.length === 0) {
    explained.push(`VS Code will save some characters differently (encoding ${encoding}).`);
  }
  const all = [...explained, ...details];
  return all.length === 0 ? { ok: true } : fidelityChanges(all);
}

// ----- open documents and the config listener (contract §3.6) -----

/** What a view registers for its document (the first panel's spec is used; all panels of a document share it). */
export interface EditGateDocSpec {
  format: EditFormat;
  uri: vscode.Uri;
  /** The document's edit state now (gate checks + the document's own state). */
  computeEditState(): EditState | Promise<EditState>;
  /** For the test API `state()`: the document's host version and dirty flag (0 / false when absent). */
  version?(): number;
  dirty?(): boolean;
}

/** One open document known to the edit gate, shared by all its panels. */
export class EditGateDoc {
  /** The document's queue for F's Markdown task toggles (xlsx and CSV keep their queue in SheetDocument / CsvDocState). */
  readonly queue = new SerialQueue();
  /** The last edit state computed (undefined before the first refresh). */
  state: EditState | undefined;
  /** One callback per attached panel. */
  readonly listeners = new Set<(state: EditState) => void>();
  private refreshes = 0;

  constructor(
    readonly key: string,
    readonly spec: EditGateDocSpec,
  ) {}

  /**
   * Computes the edit state again (settings and read-only state are read now) and calls every panel's callback when
   * it changed (not for the first state: each view sends that in its init). Resolves with the fresh state; never rejects (a failing computation gives a not-editable 'internal'
   * state, so nothing is changed by mistake).
   */
  async refresh(): Promise<EditState> {
    const seq = ++this.refreshes;
    let state: EditState;
    try {
      state = await this.spec.computeEditState();
    } catch (err) {
      logError(`Could not compute the edit state of ${this.spec.uri.toString(true)}`, err);
      state = { editable: false, code: 'internal', reason: EDIT_TEXT.internal, kinds: [] };
    }
    if (seq === this.refreshes && !sameEditState(state, this.state)) {
      const first = this.state === undefined; // the views send the first state in their init
      this.state = state;
      for (const listener of first ? [] : [...this.listeners]) {
        try {
          listener(state);
        } catch (err) {
          logError(`Could not send the edit state of ${this.spec.uri.toString(true)}`, err);
        }
      }
    }
    return state;
  }
}

/** A panel's attachment to its document's EditGateDoc; dispose it with the panel. */
export interface EditGateHandle extends vscode.Disposable {
  readonly doc: EditGateDoc;
}

const editGateDocs = new Map<string, EditGateDoc>();
let editConfigListener: vscode.Disposable | undefined;

/**
 * Attaches one panel to the EditGateDoc of its document (made by the first panel, removed with the last one).
 * `onState` runs whenever the document's edit state changes (a setting, the read-only state, the document's own
 * state) and sends it to the panel (`editState`, or the view's own update message).
 */
export function attachEditGateDoc(spec: EditGateDocSpec, onState: (state: EditState) => void): EditGateHandle {
  const key = `${spec.format}:${spec.uri.toString()}`;
  let doc = editGateDocs.get(key);
  if (!doc) {
    doc = new EditGateDoc(key, spec);
    editGateDocs.set(key, doc);
    void doc.refresh();
  }
  doc.listeners.add(onState);
  watchEditSettings();
  const attached = doc;
  let disposed = false;
  return {
    doc: attached,
    dispose: () => {
      if (disposed) return;
      disposed = true;
      attached.listeners.delete(onState);
      if (attached.listeners.size === 0 && editGateDocs.get(key) === attached) editGateDocs.delete(key);
      if (editGateDocs.size === 0) {
        editConfigListener?.dispose();
        editConfigListener = undefined;
      }
    },
  };
}

/**
 * The one configuration listener (contract §3.6): a change of an editing setting or a read-only setting recomputes
 * the edit state of every open document it affects and sends it to the document's panels. Exists while documents are
 * attached. The settings are still read again for every edit.
 */
function watchEditSettings(): void {
  if (editConfigListener) return;
  editConfigListener = vscode.workspace.onDidChangeConfiguration((e) => {
    const settings: readonly string[] = [...EDIT_SETTINGS, ...READONLY_SETTINGS];
    for (const doc of [...editGateDocs.values()]) {
      if (settings.some((setting) => e.affectsConfiguration(setting, doc.spec.uri))) void doc.refresh();
    }
  });
}

// ===== SHARED: DEBOUNCE & FILE WATCHING =====

interface Debounced extends vscode.Disposable {
  schedule(): void;
  cancel(): void;
}

function debounce(fn: () => void, delayMs: number): Debounced {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const cancel = (): void => {
    if (timer !== undefined) clearTimeout(timer);
    timer = undefined;
  };
  return {
    schedule() {
      cancel();
      timer = setTimeout(() => {
        timer = undefined;
        fn();
      }, delayMs);
    },
    cancel,
    dispose: cancel,
  };
}

/** Writers emit several events per save (truncate, write, rename): reload once they have settled. */
const DISK_RELOAD_DEBOUNCE_MS = 300;

/** Size + modification time of a file: the state a document was loaded from or last saved as. */
interface DiskStamp {
  readonly size: number;
  readonly mtime: number;
}

/** The file's current stamp, or undefined when it cannot be read (deleted, not a file system resource). */
async function diskStampOf(uri: vscode.Uri): Promise<DiskStamp | undefined> {
  try {
    const stat = await vscode.workspace.fs.stat(uri);
    return { size: stat.size, mtime: stat.mtime };
  } catch {
    return undefined;
  }
}

/** Nothing to reload: the file is gone (keep the last state) or still has the known stamp (own write, repeated event). */
function isUnchanged(current: DiskStamp | undefined, known: DiskStamp | undefined): boolean {
  return current === undefined || (known !== undefined && current.size === known.size && current.mtime === known.mtime);
}

/** Same resource; paths compare case-insensitively on Windows and macOS (file events may differ in case). */
function isSameFile(a: vscode.Uri, b: vscode.Uri): boolean {
  if (a.scheme !== b.scheme || a.authority.toLowerCase() !== b.authority.toLowerCase()) return false;
  if (a.path === b.path) return true;
  return a.scheme === 'file' && process.platform !== 'linux' && a.path.toLowerCase() === b.path.toLowerCase();
}

/**
 * Calls `reload` when another program creates or changes the file: VS Code reloads TextDocuments itself, but not the
 * binary custom documents (xlsx/docx). Debounced, and never run twice at the same time. The folder is watched without
 * recursion and events are matched by path, so file names with glob characters (`[1].xlsx`) need no escaping.
 * Deletion is ignored: the viewer keeps showing the last state, and a re-created file arrives as a create event.
 */
function watchForDiskChanges(uri: vscode.Uri, reload: () => Promise<unknown>): vscode.Disposable {
  if (uri.scheme === 'untitled') return { dispose: () => undefined };
  let running: Promise<unknown> = Promise.resolve();
  const scheduled = debounce(() => {
    running = running
      .then(reload)
      .catch((err: unknown) => logError(`Could not reload ${uri.toString(true)} after it changed on disk`, err));
  }, DISK_RELOAD_DEBOUNCE_MS);
  let watcher: vscode.FileSystemWatcher;
  try {
    const folder = vscode.Uri.joinPath(uri, '..');
    watcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(folder, '*'), false, false, true);
  } catch (err) {
    logError(`Could not watch ${uri.toString(true)} for changes on disk`, err);
    return scheduled;
  }
  const onEvent = (changed: vscode.Uri): void => {
    if (isSameFile(changed, uri)) scheduled.schedule();
  };
  const listeners = [watcher.onDidCreate(onEvent), watcher.onDidChange(onEvent)];
  return {
    dispose: () => {
      scheduled.dispose();
      for (const listener of listeners) listener.dispose();
      watcher.dispose();
    },
  };
}

// ===== SHARED: READING DOCUMENT FILES =====

/** Every .xlsx / .docx / .pptx is a ZIP package: it starts with a local file header ("PK\x03\x04"). */
function isZipPackage(data: Uint8Array): boolean {
  return data.length >= 4 && data[0] === 0x50 && data[1] === 0x4b && data[2] === 0x03 && data[3] === 0x04;
}

/** A Git version of a file: what VS Code's Git extension writes into a `git:` URI query (toGitUri: path + ref). */
interface GitVersion {
  /** The file in the working tree. */
  readonly workingFile: vscode.Uri;
  /** 'HEAD', a commit, '~' (the staged version), '~1'..'~3' (merge stages) or '' (the index). */
  readonly ref: string;
}

function gitVersionOf(uri: vscode.Uri): GitVersion | undefined {
  if (uri.scheme !== 'git') return undefined;
  try {
    const query: unknown = JSON.parse(uri.query);
    if (!isRecord(query) || typeof query.path !== 'string' || typeof query.ref !== 'string') return undefined;
    if (query.submoduleOf !== undefined) return undefined; // a submodule diff, not a file
    return { workingFile: vscode.Uri.file(query.path), ref: query.ref };
  } catch {
    return undefined;
  }
}

/** The part of VS Code's Git extension API used here (`vscode.git` exports). */
interface GitExtensionExports {
  getAPI(version: 1): { readonly git: { readonly path: string } };
}

/** Upper bound for a document read from Git. */
const MAX_GIT_BLOB_BYTES = 1024 * 1024 * 1024;

function execFileBytes(file: string, args: string[], cwd: string): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    execFile(file, args, { cwd, encoding: 'buffer', maxBuffer: MAX_GIT_BLOB_BYTES, windowsHide: true }, (err, stdout) =>
      err ? reject(err) : resolve(stdout),
    );
  });
}

async function isDirectory(fsPath: string): Promise<boolean> {
  try {
    return (await statPath(fsPath)).isDirectory();
  } catch {
    return false;
  }
}

/**
 * The committed bytes of a Git version, read with `git cat-file blob` (which never converts content) by the git
 * executable of VS Code's Git extension. Undefined when that extension is not available, and in Restricted Mode (the
 * Git extension does not run there either, and git must not run in an untrusted repository).
 */
async function readGitBlob(version: GitVersion): Promise<Uint8Array | undefined> {
  if (!vscode.workspace.isTrusted) return undefined;
  const gitExtension = vscode.extensions.getExtension<GitExtensionExports>('vscode.git');
  let gitPath: string | undefined;
  try {
    gitPath = gitExtension?.isActive ? gitExtension.exports.getAPI(1).git.path : undefined;
  } catch {
    return undefined; // Git is disabled (git.enabled: false)
  }
  if (!gitPath) return undefined;
  // The Git extension's refs: '~' = the index if the file is staged, else HEAD (equal to the index then); '~N' = merge
  // stage N; '' = the index.
  const ref = version.ref;
  const revisions = ref === '~' ? ['', 'HEAD'] : /^~\d$/.test(ref) ? [`:${ref[1]}`] : [ref];
  if (revisions.some((revision) => revision.startsWith('-'))) return undefined; // a ref must never become an option
  // git runs in the nearest folder that still exists: the file's folder may be deleted or renamed in the working tree
  // (Open Changes / Timeline of a deleted file); the path is then relative to that folder, with '/' separators.
  let cwd = path.dirname(version.workingFile.fsPath);
  while (!(await isDirectory(cwd))) {
    const parent = path.dirname(cwd);
    if (parent === cwd) throw new Error(`no folder of ${version.workingFile.fsPath} exists`);
    cwd = parent;
  }
  const name = path.relative(cwd, version.workingFile.fsPath).split(path.sep).join('/');
  let lastError: unknown;
  for (const revision of revisions) {
    try {
      return await execFileBytes(gitPath, ['cat-file', 'blob', `${revision}:./${name}`], cwd);
    } catch (err) {
      lastError = err;
    }
  }
  throw lastError;
}

/**
 * Reads a workbook / document / presentation / PDF; `isExpected` checks that the bytes are of that format. A Git
 * version ("Open Changes", Timeline, "Open File (HEAD)") comes from VS Code's Git extension, which runs
 * `git show --textconv`: when a diff driver converts the file type (Git for Windows maps *.docx and *.pdf to
 * `astextplain`), that is plain text, not the file. Such a version is read as committed instead.
 */
async function readDocumentBytes(uri: vscode.Uri, isExpected: (data: Uint8Array) => boolean): Promise<Uint8Array> {
  const data = await vscode.workspace.fs.readFile(uri);
  const version = gitVersionOf(uri);
  if (!version || isExpected(data)) return data;
  try {
    const blob = await readGitBlob(version);
    if (blob) {
      getLog().info(`${uri.toString(true)}: Git converted the file to text (textconv); read the committed file instead`);
      return blob;
    }
  } catch (err) {
    getLog().warn(`Could not read ${version.workingFile.fsPath} (ref "${version.ref}") from Git: ${errorMessageOf(err)}`);
  }
  return data;
}

// ===== SHEET (XLSX) =====

type Workbook = Awaited<ReturnType<typeof loadWorkbook>>;

const EMPTY_STATS: Readonly<SelectionStats> = Object.freeze({ count: 0, numCount: 0, sum: 0 });

function sameUri(a: vscode.Uri, b: vscode.Uri): boolean {
  return a.toString() === b.toString() || isSameFile(a, b); // case-insensitive paths on Windows and macOS (D-F12)
}

function lossyBanner(features: readonly string[], what: 'workbook' | 'presentation' = 'workbook'): string | undefined {
  if (features.length === 0) return undefined;
  return `This ${what} contains content that FileStudio does not display: ${features.join(', ')}.`;
}

// ----- safe write (contract §4.4) -----

/** The file system calls the safe write and the save checks use (node fs/promises). Tests pass a faulty copy (ENOSPC, EXDEV ...). */
export type SafeFs = Pick<
  typeof fsp,
  'open' | 'rename' | 'unlink' | 'copyFile' | 'realpath' | 'stat' | 'readFile' | 'writeFile' | 'access' | 'mkdir' | 'readdir'
>;

/** Seam for tests only: lowers the sizes of the row-by-row load of big sheets so that small files use it. */
export { lazyCounters, lazyTuning } from './renderers/sheet';

/** Seams for tests only (nothing in the product sets them): a faulty file system, a pause after the verify step. */
export const sheetSaveHooks: {
  fs: SafeFs;
  /** Runs after build + verify, before the write (contract §14 P1: an external change in this window must be caught). */
  afterVerify?: () => void | Promise<void>;
  /** The next restore of a hot-exit backup fails its check (V1-V3 of the rebuilt file). */
  failBackupVerify?: boolean;
} = { fs: fsp };

/** Seam for tests only: how long a save runs before the "Saving…" message shows (ms). */
export const savingNotice = { afterMs: 1000 };

/**
 * (0.2.1) A save that takes longer than `savingNotice.afterMs` shows "Saving “name”…" with the step it is in (status bar progress),
 * so a big workbook does not look frozen. `say` names the step; `done` ends the message (call it in a finally).
 */
function startSavingNotice(name: string): { say(step: string): void; done(): void } {
  let current = 'starting';
  let report: ((step: string) => void) | undefined;
  let release: () => void = () => undefined;
  const finished = new Promise<void>((resolve) => {
    release = resolve;
  });
  const timer = setTimeout(() => {
    void Promise.resolve(
      vscode.window.withProgress({ location: vscode.ProgressLocation.Window, title: `FileStudio: Saving “${name}”` }, (progress) => {
        report = (step) => progress.report({ message: step });
        report(current);
        return finished;
      }),
    ).then(undefined, () => undefined);
  }, savingNotice.afterMs);
  return {
    say(step: string): void {
      current = step;
      report?.(step);
    },
    done(): void {
      clearTimeout(timer);
      release();
    },
  };
}

/** What writeFileSafely left behind. `finish()` deletes the in-place pre-image once the caller has read the file back. */
export interface SafeWriteResult {
  inPlace: boolean;
  /** Path of the copy of the file as it was before an in-place write (kept until `finish`). */
  preImage?: string;
  finish(): Promise<void>;
}

function errnoCode(err: unknown): string | undefined {
  return (err as NodeJS.ErrnoException | undefined)?.code;
}

const openElsewhereText = (name: string, program = 'Excel'): string => `“${name}” is open in another program (for example ${program}). Close it there, then save again.`;

function randomTag(): string {
  return randomBytes(6).toString('hex');
}

async function writeAllAt(handle: fsp.FileHandle, bytes: Uint8Array): Promise<void> {
  let offset = 0;
  while (offset < bytes.length) {
    const { bytesWritten } = await handle.write(bytes, offset, bytes.length - offset, offset);
    if (bytesWritten <= 0) throw new Error('The file system accepted no more data.');
    offset += bytesWritten;
  }
}

/**
 * Writes `bytes` to `target` so that a crash never leaves a half-written file (contract §4.4). Default: a temp file
 * in the folder of the real file (symlinks stay intact), fsync, the Zone.Identifier stream and the mode bits copied,
 * rename over the target. In place only for a hard link, a folder without write rights, or EXDEV; then a pre-image of
 * the CURRENT file is made first and written back when the write fails. Other schemes use `workspace.fs.writeFile`.
 */
export async function writeFileSafely(
  target: vscode.Uri,
  bytes: Uint8Array,
  o: { storageDir?: string; fs?: SafeFs; program?: string } = {},
): Promise<SafeWriteResult> {
  if (target.scheme !== 'file') {
    await vscode.workspace.fs.writeFile(target, bytes);
    return { inPlace: false, finish: async () => undefined };
  }
  const fs = o.fs ?? sheetSaveHooks.fs;
  let real = target.fsPath;
  let st: Awaited<ReturnType<SafeFs['stat']>> | undefined;
  try {
    real = await fs.realpath(real);
    st = await fs.stat(real);
  } catch (err) {
    if (errnoCode(err) !== 'ENOENT') throw err;
  }
  const posix = process.platform !== 'win32';
  if (st && st.nlink > 1) return writeInPlace(fs, real, bytes, o.storageDir, o.program);

  const dir = path.dirname(real);
  const name = path.basename(real);
  await removeStaleTemps(fs, dir, name);
  const tmp = path.join(dir, `.~${name.slice(0, 40)}.fs-${randomTag()}.tmp`); // a short name: a 250-character file name must not break the temp name
  let handle: fsp.FileHandle | undefined;
  try {
    try {
      handle = await fs.open(tmp, 'wx', st && posix ? Number(st.mode) & 0o7777 : undefined);
    } catch (err) {
      // No right to create files in the folder: the file itself may still be writable.
      if (st && ['EACCES', 'EPERM', 'EROFS'].includes(errnoCode(err) ?? '')) return writeInPlace(fs, real, bytes, o.storageDir, o.program);
      throw err;
    }
    await writeAllAt(handle, bytes);
    await handle.sync();
    if (st && posix) await handle.chmod(Number(st.mode) & 0o7777); // a 0600 workbook must not become 0644
    await handle.close();
    handle = undefined;
    // The new file got the folder's permissions and no Hidden / System flag: if the real file has others, write it in place.
    if (st && process.platform === 'win32' && new Set(await Promise.all([real, tmp].map(windowsMetadataOf))).size > 1) {
      await fs.unlink(tmp).catch(() => undefined);
      return writeInPlace(fs, real, bytes, o.storageDir, o.program);
    }
    if (st && process.platform === 'win32') await copyZoneIdentifier(fs, real, tmp);
    try {
      await renameWithRetry(fs, tmp, real);
    } catch (err) {
      if (st && errnoCode(err) === 'EXDEV') {
        await fs.unlink(tmp).catch(() => undefined);
        return writeInPlace(fs, real, bytes, o.storageDir, o.program);
      }
      const code = errnoCode(err);
      if (code === 'EPERM' || code === 'EBUSY' || code === 'EACCES') {
        logError(`[sheet] Could not replace ${name}`, err);
        throw new Error(openElsewhereText(name, o.program));
      }
      throw err;
    }
  } catch (err) {
    if (handle) await handle.close().catch(() => undefined);
    await fs.unlink(tmp).catch(() => undefined);
    throw err;
  }
  return { inPlace: false, finish: async () => undefined };
}

/** A crash between the temp write and the rename leaves `.~name.fs-<tag>.tmp`: remove those of this file older than 10 minutes. Never fails the save. */
async function removeStaleTemps(fs: SafeFs, dir: string, name: string): Promise<void> {
  try {
    const re = new RegExp(`^\\.~${regexEscapeText(name.slice(0, 40))}\\.fs-[0-9a-f]{12}\\.tmp$`);
    for (const entry of await fs.readdir(dir)) {
      if (!re.test(entry)) continue;
      const file = path.join(dir, entry);
      const st = await fs.stat(file);
      if (st.isFile() && Date.now() - st.mtimeMs > 10 * 60 * 1000) await fs.unlink(file);
    }
  } catch {
    // Best effort.
  }
}

function regexEscapeText(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

const preImageText = (found: readonly string[]): string => `A copy of the file from before the last save was found: ${found.join(', ')}. You can restore it by renaming it.`;

/** Pre-images (`.~name.fs-<tag>.prev`) an interrupted in-place write left next to `file` or in the storage folder. */
async function findPreImages(file: string, storageDir: string | undefined): Promise<string[]> {
  const found: string[] = [];
  const name = path.basename(file);
  const looks = (entry: string, inDir: boolean): boolean =>
    inDir ? entry.startsWith(`.~${name}.fs-`) && entry.endsWith('.prev') : entry.endsWith(`-${name}.prev`);
  for (const [dir, inDir] of [[path.dirname(file), true], [storageDir, false]] as const) {
    if (!dir) continue;
    try {
      for (const entry of await fsp.readdir(dir)) if (looks(entry, inDir)) found.push(path.join(dir, entry));
    } catch {
      // No such folder.
    }
  }
  return found;
}

/**
 * Windows only: the file's explicit (not inherited) ACL entries, incl. an integrity label, and its Hidden / System flags,
 * as one text. A temp file + rename keeps them only when a new file in the same folder gets the same ones (for example the
 * High label every file of an elevated VS Code gets), so the caller compares the real file with its temp file. A tool that
 * fails for both files (no permissions in this file system) gives the same text, but a time limit never does: what the file
 * has is not known then.
 */
async function windowsMetadataOf(file: string): Promise<string> {
  const run = (cmd: string, ...args: string[]): Promise<string> =>
    new Promise((resolve, reject) => {
      execFile(cmd, [file, ...args], { windowsHide: true, timeout: 5000 }, (err, out) => (err ? reject(err) : resolve(String(out))));
    });
  const saved = path.join(os.tmpdir(), `fs-acl-${randomTag()}.txt`);
  const unknown = (err: unknown): string => ((err as { killed?: boolean }).killed ? `not known: ${file}` : 'not told');
  const entries = async (): Promise<string> => {
    // /save writes account ids (SDDL). Plain icacls asks the domain for the names: 10-25 s when it cannot be reached.
    await run('icacls', '/save', saved);
    // Line 1 is the file name, line 2 the entries: (type;flags;rights;;;account). Flag ID = inherited.
    const acl = (await fsp.readFile(saved, 'utf16le')).split(/\r?\n/)[1] ?? '';
    return acl.split(/(?=\(\w+;\w*;)/).filter((entry) => entry.startsWith('(') && !/^\(\w+;(?:\w\w)*ID/.test(entry)).sort().join('|');
  };
  // The flags are before the path. The path itself is in the console code page: it can differ from `file`.
  const flags = async (): Promise<string> => (/^(.*?)(?:[a-z]:|\\\\)/i.exec(await run('attrib'))?.[1].toUpperCase().match(/[HS]/g) ?? []).join('');
  try {
    // Both tools at the same time: starting a program takes 0.2 to 1 s on a busy PC.
    return (await Promise.all([entries().catch(unknown), flags().catch(unknown)])).join('|');
  } finally {
    await fsp.unlink(saved).catch(() => undefined);
  }
}

/** Rename over the target; a short lock (antivirus, sync client, preview pane) gives EPERM/EBUSY/EACCES on Windows: retry a few times. */
async function renameWithRetry(fs: SafeFs, from: string, to: string): Promise<void> {
  const delays = process.platform === 'win32' ? [100, 200, 300, 400] : [];
  for (let i = 0; ; i++) {
    try {
      await fs.rename(from, to);
      return;
    } catch (err) {
      const code = errnoCode(err);
      if (i >= delays.length || !(code === 'EPERM' || code === 'EBUSY' || code === 'EACCES')) throw err;
      await new Promise((resolve) => setTimeout(resolve, delays[i]));
    }
  }
}

/** The "downloaded from the internet" mark of the old file (NTFS alternate stream) goes to the new file too. */
async function copyZoneIdentifier(fs: SafeFs, from: string, to: string): Promise<void> {
  try {
    const mark = await fs.readFile(`${from}:Zone.Identifier`);
    await fs.writeFile(`${to}:Zone.Identifier`, mark);
  } catch {
    // No mark, or a file system without streams.
  }
}

/** Errors of an in-place write after which the old bytes were written back: the file has its old content (but a new mtime on Linux). */
const restoredWrites = new WeakSet<object>();

/** On the disk, not only in the cache: without power in the middle of the write this copy is all there is. Never fails. */
async function syncFile(fs: SafeFs, file: string): Promise<void> {
  const handle = await fs.open(file, 'r+').catch(() => undefined); // (a read-only folder share, for example)
  await handle?.sync().catch(() => undefined);
  await handle?.close().catch(() => undefined);
}

async function writeInPlace(
  fs: SafeFs,
  real: string,
  bytes: Uint8Array,
  storageDir: string | undefined,
  program?: string,
): Promise<SafeWriteResult> {
  const dir = path.dirname(real);
  const name = path.basename(real);
  // The pre-image is a copy of the CURRENT file: an old .bak holds an older version and does not protect this write.
  let preImage: string | undefined;
  const candidates = [path.join(dir, `.~${name}.fs-${randomTag()}.prev`)];
  if (storageDir) candidates.push(path.join(storageDir, `${randomTag()}-${name}.prev`));
  for (const candidate of candidates) {
    try {
      if (path.dirname(candidate) === storageDir) await fs.mkdir(storageDir, { recursive: true });
      await fs.copyFile(real, candidate, fsConstants.COPYFILE_EXCL);
      await syncFile(fs, candidate);
      preImage = candidate;
      break;
    } catch {
      // Try the next place.
    }
  }
  if (!preImage) {
    const answer = await ask(
      'inPlaceNoBackup',
      `FileStudio cannot keep a safety copy while saving “${name}” in place. Save anyway?`,
      { modal: true },
      'Save',
    );
    if (answer !== 'Save') throw new vscode.CancellationError();
  }
  let handle: fsp.FileHandle | undefined;
  try {
    handle = await fs.open(real, 'r+');
  } catch (err) {
    // Nothing was written: the file is as it was and needs no copy.
    if (preImage) await fs.unlink(preImage).catch(() => undefined);
    if (!['EPERM', 'EBUSY', 'EACCES'].includes(errnoCode(err) ?? '')) throw err;
    logError(`[sheet] Could not open ${name} to write it in place`, err);
    throw new Error(openElsewhereText(name, program));
  }
  try {
    await writeAllAt(handle, bytes);
    await handle.truncate(bytes.length);
    await handle.sync();
    await handle.close();
    handle = undefined;
  } catch (err) {
    if (handle) await handle.close().catch(() => undefined);
    if (preImage) {
      try {
        await fs.copyFile(preImage, real);
        await fs.unlink(preImage).catch(() => undefined);
        if (typeof err === 'object' && err !== null) restoredWrites.add(err);
      } catch (restoreErr) {
        logError(`[sheet] Could not write the pre-image ${preImage} back to ${real}`, restoreErr);
        throw new Error(`${errorMessageOf(err)} The original file is saved at ${preImage}.`);
      }
    }
    throw err;
  }
  const kept = preImage;
  return {
    inPlace: true,
    ...(kept ? { preImage: kept } : {}),
    finish: async () => {
      if (kept) await fs.unlink(kept).catch(() => undefined);
    },
  };
}

/** Owner / lock files that other programs leave next to an open workbook (Excel `~$`, LibreOffice `.~lock.`). */
async function ownerFileOf(fs: SafeFs, uri: vscode.Uri): Promise<string | undefined> {
  if (uri.scheme !== 'file') return undefined;
  const dir = path.dirname(uri.fsPath);
  const name = path.basename(uri.fsPath);
  for (const candidate of new Set([`~$${name}`, `~$${name.slice(2)}`, `.~lock.${name}#`])) {
    try {
      await fs.stat(path.join(dir, candidate));
      return candidate;
    } catch {
      // Not there.
    }
  }
  return undefined;
}

/** A user text when `uri` cannot be written now (read-only attribute, or open in another program), else undefined. */
async function writeBlockOf(fs: SafeFs, uri: vscode.Uri, program = 'Excel'): Promise<string | undefined> {
  if (uri.scheme !== 'file') return undefined;
  const name = path.basename(uri.fsPath);
  try {
    await fs.access(uri.fsPath, fsConstants.W_OK);
  } catch (err) {
    if (errnoCode(err) === 'ENOENT') return undefined;
    return `“${name}” is read-only (no write permission). Use Save As to keep your edits.`;
  }
  try {
    const handle = await fs.open(uri.fsPath, 'r+');
    await handle.close();
  } catch (err) {
    const code = errnoCode(err);
    if (code === 'EACCES') return `“${name}” cannot be written (no write permission). Use Save As to keep your edits.`;
    if (code === 'EBUSY' || code === 'EPERM' || code === 'ETXTBSY') {
      return `“${name}” is open in another program (for example ${program}). Close it there, then save again.`;
    }
  }
  return undefined;
}

// ----- save steps shared by every document FileStudio writes itself (xlsx, docx, pptx, pdf) -----

/** The document a save step works for. */
interface SaveOwner {
  uri: vscode.Uri;
  fileName: string;
  /** Log tag. */
  tag: string;
  /** A program that may have the file open, for messages. */
  program: string;
  /** The `fileStudio.<…>` setting that turns the .bak copy off. */
  backupSetting: string;
  storageDir: string | undefined;
}

/** §4.2 step 2 / 4b for the disk stamp: asks when the file changed since `known`; returns the stamp that was accepted. */
async function confirmDiskStamp(o: SaveOwner, known: DiskStamp | undefined, force: boolean): Promise<DiskStamp | undefined> {
  const current = await diskStampOf(o.uri);
  if (current === undefined && known !== undefined && o.uri.scheme === 'file') {
    const answer = await ask(
      'diskChangedOnSave',
      `“${o.fileName}” was deleted or moved after you opened it. Saving creates it again at the old place.`,
      { modal: true },
      'Recreate',
      'Save As…',
    );
    if (answer === 'Save As…') void vscode.commands.executeCommand('workbench.action.files.saveAs');
    if (answer !== 'Recreate') throw new vscode.CancellationError();
    return undefined;
  }
  const changed = current !== undefined && (force || (known !== undefined && !sameStamp(current, known)));
  if (!changed) return current;
  const answer = await ask(
    'diskChangedOnSave',
    `“${o.fileName}” changed on disk after you opened it. Saving replaces that version.`,
    { modal: true },
    'Overwrite',
    'Save As…',
  );
  if (answer === 'Save As…') void vscode.commands.executeCommand('workbench.action.files.saveAs');
  if (answer !== 'Overwrite') throw new vscode.CancellationError();
  return current;
}

/** §4.2 step 2 / 4b for the own file: read-only, locked, owner file. Throws a user error or CancellationError. */
async function checkOwnFile(o: SaveOwner, seen: { owner: boolean }): Promise<void> {
  const why = await readonlyReasonOf(o.uri);
  if (why !== undefined) throw new Error(`“${o.fileName}” is read-only (${why}). Use Save As to keep your edits.`);
  const block = await writeBlockOf(sheetSaveHooks.fs, o.uri, o.program);
  if (block !== undefined) throw new Error(block);
  const owner = await ownerFileOf(sheetSaveHooks.fs, o.uri);
  if (owner !== undefined && !seen.owner) {
    seen.owner = true; // asked once per save (steps 2 and 4b)
    const answer = await ask(
      'ownerFile',
      `“${o.fileName}” may be open in another program (found ${owner}). If it is, that program can later overwrite your changes.`,
      { modal: true },
      'Save',
    );
    if (answer !== 'Save') throw new vscode.CancellationError();
  }
}

/**
 * Steps 6-7: safe write, then read back and compare length + SHA-256. A mismatch is an error (the document stays dirty);
 * `onOwnStamp` then gets the new stamp of the own file, so a retry does not ask about an external change.
 */
async function writeAndVerify(
  o: SaveOwner,
  target: vscode.Uri,
  bytes: Uint8Array,
  onOwnStamp: (stamp: DiskStamp | undefined) => void,
): Promise<{ stamp: DiskStamp | undefined }> {
  const own = sameUri(target, o.uri);
  const name = fileNameOf(target);
  const result = await writeFileSafely(target, bytes, { program: o.program, ...(o.storageDir ? { storageDir: o.storageDir } : {}) });
  let back: Uint8Array | undefined;
  let readError: unknown;
  try {
    back = target.scheme === 'file' ? new Uint8Array(await sheetSaveHooks.fs.readFile(target.fsPath)) : await vscode.workspace.fs.readFile(target);
  } catch (err) {
    readError = err;
  }
  const stamp = await diskStampOf(target);
  if (back === undefined || back.length !== bytes.length || sha256Of(back) !== sha256Of(bytes)) {
    const expected = sha256Of(bytes);
    const actual = back === undefined ? `unreadable (${errorMessageOf(readError)})` : sha256Of(back);
    getLog().error(`[${o.tag}] Read-back of ${name} differs: wrote ${bytes.length} bytes sha256 ${expected}; found ${back?.length ?? '?'} bytes sha256 ${actual}`);
    if (own) onOwnStamp(stamp);
    let original = result.preImage;
    if (original === undefined && own) {
      const bak = target.with({ path: `${target.path}.bak` });
      original = await vscode.workspace.fs.stat(bak).then(() => fileNameOf(bak), () => undefined);
    }
    throw new Error(
      `FileStudio saved “${name}” but the file on disk does not match what was written. Your edits are kept; save again or use Save As. ` +
        (original !== undefined ? `The original is in ${original}.` : 'No copy of the original was kept.'),
    );
  }
  await result.finish();
  return { stamp };
}

/** Copies the original to `<name>.bak` before the first save (never overwritten). True: done, do not try again for this document. */
async function writeBak(o: SaveOwner): Promise<boolean> {
  if (!vscode.workspace.getConfiguration('fileStudio', o.uri).get<boolean>(o.backupSetting, true)) return true;
  const bak = o.uri.with({ path: `${o.uri.path}.bak` });
  try {
    let exists = false;
    let isFolder = false;
    try {
      const st = await vscode.workspace.fs.stat(bak);
      isFolder = (st.type & vscode.FileType.Directory) !== 0;
      exists = !isFolder;
    } catch {
      // No backup yet.
    }
    if (isFolder) throw new Error(`“${fileNameOf(bak)}” is a folder`);
    if (exists) {
      getLog().info(`[${o.tag}] ${displayPath(bak)} already exists; keeping it`);
    } else if (o.uri.scheme === 'file') {
      if (!(await sheetSaveHooks.fs.stat(o.uri.fsPath).then(() => true, () => false))) return false; // deleted outside: nothing to keep
      await sheetSaveHooks.fs.copyFile(o.uri.fsPath, bak.fsPath, fsConstants.COPYFILE_EXCL);
      getLog().info(`[${o.tag}] Wrote backup ${displayPath(bak)}`);
    } else {
      await vscode.workspace.fs.copy(o.uri, bak, { overwrite: false });
    }
    return true;
  } catch (err) {
    if (errnoCode(err) === 'EEXIST') return true; // another program made it just now: keep it
    logError(`[${o.tag}] Could not write backup ${displayPath(bak)}`, err);
    const answer = await ask(
      'bakFailed',
      `Could not create the backup “${fileNameOf(bak)}” (${errorMessageOf(err)}). Save without a backup?`,
      { modal: true },
      'Save',
    );
    if (answer !== 'Save') throw new vscode.CancellationError(); // asked again at the next save
    return true;
  }
}

/**
 * The reload chosen in the external-change warning (contract §4.2). VS Code keeps its own "dirty" mark for the editor and
 * only its own Revert File command clears it. In real VS Code that command ignores a Uri for a custom editor and works
 * on the ACTIVE editor (tested, decisions.md 29), so the panel is revealed first, and the command is sent only while
 * this document's own panel is the active one: it can never revert another file's edits. When the command did not
 * reach the document (no panel, panel not active, command failed), the caller reverts it; the tab may then show a
 * dirty mark with nothing to write (the next save writes nothing and clears it).
 */
async function revertActiveEditor(panels: ReadonlySet<vscode.WebviewPanel>, what: { fileName: string; tag: string }): Promise<void> {
  const panel = [...panels].find((p) => p.active) ?? [...panels][0];
  if (!panel) return;
  try {
    if (!panel.active) panel.reveal(undefined, false);
    for (let i = 0; i < 20 && !panel.active; i++) await new Promise((resolve) => setTimeout(resolve, 50));
    if (panel.active) await vscode.commands.executeCommand('workbench.action.files.revert');
  } catch (err) {
    logError(`[${what.tag}] VS Code could not revert ${what.fileName}; reverting it directly`, err);
  }
}

/** VS Code's own undo / redo / save of the active editor, only while it shows `document`. */
async function runEditorCommand(document: { uri: vscode.Uri; fileName: string }, viewType: string, tag: string, id: 'undo' | 'redo' | 'save'): Promise<void> {
  const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
  const active = input instanceof vscode.TabInputCustom && isSameFile(input.uri, document.uri) && input.viewType === viewType;
  if (!active) {
    getLog().info(`[${tag}] '${id}' for ${document.fileName} not run: this editor is not the active tab`);
    vscode.window.setStatusBarMessage(`FileStudio: ${id} was not run because this editor is not the active tab.`, 5000);
    return;
  }
  try {
    await vscode.commands.executeCommand(id === 'save' ? 'workbench.action.files.save' : id);
  } catch (err) {
    logError(`[${tag}] '${id}' failed for ${document.fileName}`, err);
  }
}

// ----- SheetDocument -----

/** Package changes of one user action (contract §4.1). P2 fills `apply`/`invert` (display) and `after.expect`. */
export interface JournalEdit {
  id: number;
  label: string;
  /** Changes which cell a position means (structure, merge): raises `structureVersion` (contract §3.3). */
  structural?: boolean;
  after: { ops: PackageOp[]; expect: CellExpectation[] };
  /** Redo on the display model; throws = poison (§3.5). Returns the rows it changed (the other panels get a `patch`). */
  apply?(): RowsChange | void | Promise<RowsChange | void>;
  /** Undo on the display model; throws = poison. */
  invert?(): RowsChange | void | Promise<RowsChange | void>;
}

/** The intents the xlsx editor implements (P2: cells; P4 S4: structure, sort, formatting, merge, sheet operations, Replace All). */
const XLSX_EDIT_KINDS: readonly EditKind[] = [
  'setCells', 'clear', 'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'style', 'merge', 'unmerge',
  'resize', 'sheetAdd', 'sheetRename', 'sheetDelete', 'sheetDuplicate', 'sheetMove', 'sheetHide', 'tabColor', 'fill', 'formatPaint', 'autoSum', 'freeze', 'hideLines', 'link', 'note', 'moveCells', 'validation', 'condFormat', 'name', 'drawing', 'dedupe', 'changeText',
];

/** The kinds offered now (host tests narrow them through sheetEditHooks.kinds to prove the host's own kind check). */
function xlsxEditKinds(): readonly EditKind[] {
  return sheetEditHooks.kinds ?? XLSX_EDIT_KINDS;
}

/** The sidecar next to a hot-exit backup (contract §4.6); v 2 = the fields of a BackupManifest. */
interface BackupSidecar {
  v: 1 | 2;
  lossyAccepted: boolean;
  sourceStamp: DiskStamp | null;
  divergedFromDisk: boolean;
  /** (0.2.5) The formulas that were marked as not calculated. */
  marks?: CalcMarks;
}

/**
 * (0.2.1) A hot-exit backup is this manifest (JSON, at the backup's own path) + `<backup>.base`, a byte copy of the
 * workbook the edits apply to. Not a zip: a version that does not know it fails to restore it and says so (never silent).
 */
interface BackupManifest extends BackupSidecar {
  v: 2;
  ops: PackageOp[];
  expect: CellExpectation[];
}

interface LoadedSheet {
  data: Uint8Array;
  workbook: Workbook;
  model: WorkbookModel;
  lossy: string[];
  stamp: DiskStamp | undefined;
  fromBackup: boolean;
  sidecar?: BackupSidecar;
}

function sameStamp(a: DiskStamp | undefined, b: DiskStamp | undefined): boolean {
  return a !== undefined && b !== undefined && a.size === b.size && a.mtime === b.mtime;
}

function sha256Of(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex');
}

/** The cells a list of ops writes, as V3 expectations (used where the display model gives none: the test API). */
export function expectationsOfOps(ops: readonly PackageOp[]): CellExpectation[] {
  const byCell = new Map<string, CellExpectation>();
  for (const op of ops) {
    if (op.kind !== 'cells') continue;
    for (const [r, c, patch] of op.cells) {
      const key = `${op.sheet}:${r}:${c}`;
      if (patch.value === undefined && patch.formula === undefined) continue; // style / cached-only: nothing to read back
      const e: CellExpectation = { sheet: op.sheet, r, c };
      if (patch.formula !== undefined) {
        e.formula = patch.formula;
        if (patch.cached !== undefined) e.value = patch.cached;
      } else {
        e.value = patch.value;
      }
      byCell.set(key, e);
    }
  }
  return [...byCell.values()];
}

/**
 * An .xlsx file opened in the spreadsheet editor (contract §4). Loading starts on construction and never rejects:
 * failures are kept in `loadError` so the webview can show them. The file on disk is always `base` (the loaded bytes)
 * plus the package ops of `journal[0..pos)`; ExcelJS only displays. Everything that changes state runs in `queue`.
 * P1 has no edit UI: the test API pushes edits; P2 wires the real ones through `commit`.
 */
export class SheetDocument implements vscode.CustomDocument {
  /** Every webview panel currently showing this document. */
  readonly panels = new Set<vscode.WebviewPanel>();

  private readonly _onDidChange = new vscode.EventEmitter<vscode.CustomDocumentEditEvent<SheetDocument>>();
  /** Edit events, forwarded to VS Code via SheetEditorProvider.onDidChangeCustomDocument. */
  readonly onDidChange = this._onDidChange.event;
  private readonly _onDidDispose = new vscode.EventEmitter<void>();
  readonly onDidDispose = this._onDidDispose.event;
  private readonly _onDidChangeState = new vscode.EventEmitter<void>();
  /** The document's own edit state changed (poisoned, lossy accepted, hard read-only found, reloaded). */
  readonly onDidChangeState = this._onDidChangeState.event;
  /** Set by the provider: every panel shows the reloaded workbook (after a revert chosen from the external-change warning). */
  onReloaded: (() => void) | undefined;
  /** Set by the provider: an undo / redo changed these rows; every panel gets a `patch` (own edits are answered by the provider). */
  onContentChange: ((change: RowsChange, version: number) => void) | undefined;

  readonly queue = new SerialQueue();

  private _loading: Promise<void>;
  /** The first load only. Jobs that run in the queue wait for this one, never for `_loading`: a queued reload is `_loading` and waits behind them. */
  private readonly initialLoad: Promise<void>;
  private _workbook: Workbook | undefined;
  private _model: WorkbookModel | undefined;
  private _loadError: unknown;
  private _lossyFeatures: string[] = [];
  /** With the ones that cell edits cannot make out of date (sparklines). */
  private allFeatures: string[] = [];

  /** Exact bytes loaded (disk or hot-exit backup); changes only on reload / revert (contract §4.1). */
  private base: Uint8Array = new Uint8Array(0);
  private journal: JournalEdit[] = [];
  private pos = 0;
  private stateId = 0;
  private savedStateId = 0;
  private nextStateId = 1;
  /** The state id at `pos` 0 (0 at open; a new id after every revert / reload). */
  private baseStateId = 0;
  private generation = 0;
  private version = 0;
  private structureVersion = 0;
  /** Restored from hot exit, or the disk changed while dirty and the user kept the edits. */
  private divergedFromDisk = false;
  /** The file as we last read or wrote it; a watcher event with the same stamp is not an external change. */
  private diskStamp: DiskStamp | undefined;
  /** A restored backup without a readable sidecar: every save asks `diskChangedOnSave` until one save succeeds. */
  private stampUnknown = false;
  private lossyAccepted = false;
  private lossyAcceptedList: string[] = [];
  private poisoned = false;
  private hardReadOnlyReason: string | undefined;
  /** Over the size limit (set at load): no edit is recorded, so nothing can write the file. */
  private tooLarge = false;
  /** Unpacked bytes of the parts a save rewrites, as in the file (the byte rule of edits, B1), and whether a sheet loads row by row. */
  private baseCostBytes = 0;
  private hasLazySheet = false;
  private readonly growthOf = new WeakMap<JournalEdit, number>();
  private scan: Promise<void> | undefined;
  private warnedStamp: DiskStamp | undefined;
  /** Our own write to the file, if one is in progress (its watcher events must not trigger a reload). */
  private ownWrite: Promise<void> = Promise.resolve();
  private bakAttempted = false;
  private disposed = false;
  /** The report of the last save of the own file (test API `lastSaveReport`). */
  lastSaveReport: SaveReport | undefined;

  /** Opens `uri`, restoring from the hot-exit backup (falling back to the file) or untitled data when given. */
  static open(uri: vscode.Uri, openContext: vscode.CustomDocumentOpenContext, storageDir?: string): SheetDocument {
    if (openContext.untitledDocumentData) return new SheetDocument(uri, [openContext.untitledDocumentData], storageDir);
    if (openContext.backupId) return new SheetDocument(uri, [vscode.Uri.parse(openContext.backupId), uri], storageDir);
    return new SheetDocument(uri, [uri], storageDir);
  }

  private constructor(
    readonly uri: vscode.Uri,
    sources: (vscode.Uri | Uint8Array)[],
    private readonly storageDir: string | undefined,
  ) {
    this._loading = this.initialLoad = this.loadInitial(sources);
  }

  get fileName(): string {
    return fileNameOf(this.uri);
  }

  private get saveOwner(): SaveOwner {
    return { uri: this.uri, fileName: this.fileName, tag: 'sheet', program: 'Excel', backupSetting: 'xlsx.backupOnSave', storageDir: this.storageDir };
  }

  /** Settles (never rejects) when the current load / reload has finished. */
  get loading(): Promise<void> {
    return this._loading;
  }

  get workbook(): Workbook | undefined {
    return this._workbook;
  }

  get model(): WorkbookModel | undefined {
    return this._model;
  }

  /** Why the workbook could not be loaded (undefined after a successful load). */
  get loadError(): unknown {
    return this._loadError;
  }

  get lossyFeatures(): readonly string[] {
    return this._lossyFeatures;
  }

  /** Banner for a workbook over the size limit (hard read-only), else undefined. */
  get tooLargeBanner(): string | undefined {
    return this.tooLarge ? this.hardReadOnlyReason : undefined;
  }

  get hasUnsavedChanges(): boolean {
    return this.stateId !== this.savedStateId || this.divergedFromDisk;
  }

  /** For the edit gate (contract §3.1): the document's own state. */
  get gateState(): DocGateState {
    return {
      ...(this.poisoned ? { poisoned: true } : {}),
      ...(this._lossyFeatures.length ? { lossy: { accepted: this.lossyAccepted } } : {}),
      ...(this.hardReadOnlyReason !== undefined ? { block: hardReadOnlyText(this.hardReadOnlyReason) } : {}),
    };
  }

  /** Host version numbers (contract §3.3): `version` counts every change of the display, `structureVersion` the structural ones. */
  get versions(): { version: number; structureVersion: number } {
    return { version: this.version, structureVersion: this.structureVersion };
  }

  /** State of the journal, for the test API and the host tests. */
  get testState(): { stateId: number; savedStateId: number; generation: number; poisoned: boolean; pos: number; journalLength: number; diverged: boolean } {
    return {
      stateId: this.stateId,
      savedStateId: this.savedStateId,
      generation: this.generation,
      poisoned: this.poisoned,
      pos: this.pos,
      journalLength: this.journal.length,
      diverged: this.divergedFromDisk,
    };
  }

  /**
   * The edit state this document has now (contract §3.6): the kill switch and read-only checks (read again), then the
   * document's own state. Editable xlsx documents offer the cell intents P2 implements.
   */
  async computeEditState(): Promise<EditState> {
    await this._loading; // the state of a document that is still loading is not known yet
    if (this._loadError !== undefined || !this._model) return viewOnlyEditState();
    const result = await checkEditable('xlsx', this.uri, this.gateState);
    return {
      ...editStateOf(result, [...xlsxEditKinds()]),
      ...(!result.ok && result.code === 'lossy' ? { canEditAnyway: lossyEditAnyway(this._lossyFeatures) } : {}),
    };
  }

  /** "Edit anyway" can be offered now: lossy content that was not accepted yet, and nothing harder blocks the file. */
  get canAcceptLossy(): boolean {
    const gate = documentGate(this.gateState);
    return !gate.ok && gate.code === 'lossy';
  }

  /** "Edit anyway" was accepted for this document (all panels). */
  acceptLossy(): void {
    this.lossyAccepted = true;
    this.lossyAcceptedList = [...this._lossyFeatures];
    this.changed();
  }

  /** Starts (once per load) the check of every worksheet part (contract §4.7); resolves when it is done. Never rejects. */
  ensureScan(): Promise<void> {
    if (!this.scan) {
      const generation = this.generation;
      this.scan = checkPatchable(this.base, { skipSheetParts: lazyPartsOf(this._workbook) }).then(
        (result) => {
          if (generation === this.generation && !result.ok) {
            this.hardReadOnlyReason = result.reason;
            getLog().warn(`[sheet] ${this.fileName} cannot be edited safely: ${result.reason}`);
            this.changed();
          }
        },
        (err: unknown) => logError(`[sheet] Could not check ${this.fileName} for safe editing`, err),
      );
    }
    return this.scan;
  }

  /** Marks the document poisoned (contract §3.5): an undo/redo/rollback step failed; save and backup stay allowed. */
  poison(why: unknown): void {
    this.poisoned = true;
    logError(`[sheet] ${this.fileName} is poisoned; edits stop, the file on disk is not changed`, why);
    this.changed();
  }

  /**
   * Records an edit whose display change has been applied (call it inside `queue`, contract §4.1): truncates the
   * journal at `pos`, pushes, bumps the versions and gives VS Code one undo step.
   */
  commit(e: Omit<JournalEdit, 'id'>): JournalEdit {
    if (this.hardReadOnlyReason !== undefined) throw new Error(hardReadOnlyText(this.hardReadOnlyReason)); // too large, or the scan found it unpatchable
    if (this.poisoned) throw new Error(EDIT_TEXT.poisoned); // contract §3.5: a poisoned document takes no new edits
    void this.lazyScan(); // the first edit starts the check of every worksheet part (callers await it first: edit gate, test API; save and backup wait for it too)
    const edit: JournalEdit = { ...e, id: this.nextStateId++ };
    this.journal.length = this.pos;
    this.journal.push(edit);
    this.pos++;
    this.stateId = edit.id;
    this.version++;
    if (edit.structural) this.structureVersion = this.version;
    const generation = this.generation;
    this._onDidChange.fire({
      document: this,
      label: edit.label,
      undo: () => this.queueStep('undo', edit, generation),
      redo: () => this.queueStep('redo', edit, generation),
    });
    // A content-change event (no undo/redo) sets VS Code's sticky changed flag until save/revert. Without it VS Code's own
    // undo stack can land on its save point again (save, undo, new edit) and show the tab clean while this document is dirty.
    this._onDidChange.fire({ document: this } as unknown as vscode.CustomDocumentEditEvent<SheetDocument>);
    this.changed();
    return edit;
  }

  /** Queues a VS Code undo / redo; whether a save is around is read now, when VS Code asks (not when the step runs). */
  private queueStep(direction: 'undo' | 'redo', edit: JournalEdit, generation: number): Promise<void> {
    const duringSave = this.saves > 0;
    return this.queue.run(() => this.step(direction, edit, generation, duringSave));
  }

  /** One VS Code undo / redo of `edit` (in the queue). A closure that no longer fits changes nothing and says so. */
  private async step(direction: 'undo' | 'redo', edit: JournalEdit, generation: number, duringSave: boolean): Promise<void> {
    const fits =
      generation === this.generation &&
      (direction === 'undo' ? this.journal[this.pos - 1] === edit : this.journal[this.pos] === edit);
    if (!fits) {
      this.stepRefused('This undo step belongs to an earlier version of the file (reloaded or reverted). Nothing was changed.');
      return;
    }
    if (this.poisoned) {
      this.stepRefused(EDIT_TEXT.poisoned);
      return;
    }
    let change: RowsChange | void;
    try {
      change = direction === 'undo' ? await edit.invert?.() : await edit.apply?.();
    } catch (err) {
      this.poison(err);
      this.stepRefused(EDIT_TEXT.poisoned);
      return;
    }
    this.pos += direction === 'undo' ? -1 : 1;
    this.stateId = this.pos > 0 ? this.journal[this.pos - 1].id : this.baseStateId;
    this.version++;
    if (edit.structural) this.structureVersion = this.version;
    if (change) this.onContentChange?.(change, this.version);
    this.changed();
    // A step asked for while a save was running: VS Code sets its save point when the save call has RETURNED to it (a moment
    // after this step ends), which also clears the changed flag. A mark fired now would be cleared, so it is fired again
    // after short delays while this document still has unsaved changes. A step with no save around it needs nothing.
    if (duringSave) this.fireDirtyMarkLater();
  }

  private fireDirtyMarkLater(): void {
    for (const ms of [150, 600, 2000]) {
      const timer = setTimeout(() => {
        if (this.hasUnsavedChanges) this.fireDirtyMark();
        else if (this.draftPending && !this.disposed) this._onDidChange.fire({ document: this } as unknown as vscode.CustomDocumentEditEvent<SheetDocument>);
      }, ms);
      timer.unref?.();
    }
  }

  private stepRefused(message: string): void {
    getLog().info(`[sheet] undo/redo of ${this.fileName} did nothing: ${message}`);
    void vscode.window.showInformationMessage(message);
    if (this.hasUnsavedChanges) this.fireDirtyMark();
  }

  /**
   * VS Code computes "dirty" from its own edit stack (contract §4.1, D-067). When it could say "clean" while this
   * document still has unsaved work, one no-op edit keeps it dirty until the next save or revert. Its undo and redo do
   * nothing, and fire another no-op while the document is dirty.
   */
  /**
   * Keeps VS Code's tab dirty without adding an undo step: a no-op edit on top of real edits would swallow every Ctrl+Z
   * (its undo only fires another no-op), and after an Undo it would take the Redo away. With real edits in the journal, also
   * undone ones, only the content-change event is sent (as commit() does); without any the no-op edit is used.
   */
  private fireDirtyMark(): void {
    if (this.disposed) return;
    if (this.journal.length === 0) this.fireNoopEdit();
    else this._onDidChange.fire({ document: this } as unknown as vscode.CustomDocumentEditEvent<SheetDocument>);
  }

  private fireNoopEdit(): void {
    if (this.disposed) return;
    const again = (): void => {
      if (this.hasUnsavedChanges) this.fireNoopEdit();
    };
    this._onDidChange.fire({ document: this, label: 'Unsaved changes', undo: again, redo: again });
  }

  /**
   * A reload that failed while the document still has unsaved edits (a half-written file on disk). VS Code clears the tab's
   * dirty mark when Revert File was asked, also when revertCustomDocument rejects (seen in VS Code 1.123), so the tab would
   * show "clean" and closing it would drop the edits that are still here: one no-op edit keeps it dirty (D-067 rule).
   */
  keepDirtyMark(): void {
    if (this.hasUnsavedChanges) this.fireNoopEdit();
  }

  /**
   * (0.2.1 B5) The user typed into a cell editor that is not committed yet. Closing the tab with the mouse would drop that
   * text without a question, because the document is not dirty. One no-op edit makes VS Code's tab dirty, so it asks
   * (Save / Don't Save / Cancel). Nothing is written for it: with no real change a save writes nothing (saveNow step 1).
   * Not needed when real edits already make the document dirty. Save asks the editor to commit the draft first (flushDrafts).
   */
  markDraftTyped(): void {
    if (this.disposed || !editingEnabled('xlsx', this.uri)) return;
    this.draftPending = true;
    // A save is running: its markSaved() must keep this draft, and save() marks the tab dirty again after it returns.
    if (this.saves > 0) this.draftTypedInSave = true;
    if (this.hasUnsavedChanges) return;
    // Only the content-change event (no undo step): a no-op edit would sit under the next real edit and swallow the first Ctrl+Z
    // after a save (as fireDirtyMark explains). VS Code keeps this dirty mark until the next save or revert, also after an undo
    // back to the start (real VS Code test B5 r1); the save writes nothing.
    this._onDidChange.fire({ document: this } as unknown as vscode.CustomDocumentEditEvent<SheetDocument>);
  }

  /** (0.2.1 B5) A cell editor with typed text was reported and no save has asked for it yet: Save first asks the editor to commit it. */
  draftPending = false;
  /** (0.2.1) draftTyped came while a save ran: that save did not ask the editor for the text, so it stays pending. */
  private draftTypedInSave = false;

  private changed(): void {
    if (!this.disposed) this._onDidChangeState.fire();
  }

  // ----- save, save as, revert -----

  /** Writes the document to its own file (contract §4.2). Runs in the queue; stays dirty on any failure. */
  /** Saves that were asked for and have not ended (queued or running); see step(). */
  private saves = 0;

  save(token: vscode.CancellationToken): Promise<void> {
    this.saves++;
    return this.queue
      .run(() => this.saveNow(token))
      .then(() => {
        // An edit or a typed cell draft that came in while this save ran is committed around the moment the save returns, and
        // VS Code's save point then clears the tab's dirty mark (p11 R2 T6w): mark it again later, as step() does.
        this.fireDirtyMarkLater();
      })
      .finally(() => {
        this.saves--;
        if (this.saves === 0) this.draftTypedInSave = false; // a failed save leaves draftPending as it was
      });
  }

  saveAs(target: vscode.Uri, token: vscode.CancellationToken): Promise<void> {
    if (sameUri(target, this.uri)) return this.save(token);
    return this.queue.run(() => this.saveAsNow(target, token));
  }

  /** `base` + the ops of journal[0..pos), checked (V1-V4); nothing is written. */
  private async buildAndVerify(
    snapshot: { base: Uint8Array; ops: PackageOp[]; expect: CellExpectation[] },
    token: vscode.CancellationToken,
    isBackup = false,
    say?: (step: string) => void,
  ): Promise<{ bytes: Uint8Array; report: SaveReport }> {
    const onYield = (): void => {
      if (token.isCancellationRequested) throw new vscode.CancellationError();
    };
    const name = this.fileName;
    await this.refuseUnsafeEdits(snapshot.ops);
    let built: { bytes: Uint8Array; report: SaveReport };
    try {
      say?.('step 1 of 3: building the new file');
      // One job (one worker for a big file): the big parts of `base` are unpacked once for the build and the check.
      built = await buildAndVerifyXlsx(snapshot.base, snapshot.ops, snapshot.expect, {
        deep: !isBackup && deepVerifyAllowed(snapshot.base),
        onYield,
        onVerify: () => say?.('step 2 of 3: checking the new file'),
      });
    } catch (err) {
      if (err instanceof vscode.CancellationError) throw err;
      logError(`[sheet] Could not build ${name} safely`, err);
      const why = err instanceof SaveVerifyError ? `check ${err.step} failed` : errorMessageOf(err);
      throw new Error(`FileStudio could not save “${name}” safely (${why}). Your edits are kept. Details are in the FileStudio output.`);
    }
    return built;
  }

  /** The scan result decides: edits that were journaled before it ended (restored backup, direct commit) are not written. */
  private async refuseUnsafeEdits(ops: readonly PackageOp[]): Promise<void> {
    await this.lazyScan();
    if (ops.length > 0 && this.hardReadOnlyReason !== undefined) {
      logError(`[sheet] ${this.fileName} has edits but cannot be edited safely`, new Error(this.hardReadOnlyReason));
      throw new Error(`${hardReadOnlyText(this.hardReadOnlyReason)} The unsaved edits cannot be saved or backed up. Your file on disk is not changed.`);
    }
  }

  private snapshot(): { base: Uint8Array; ops: PackageOp[]; expect: CellExpectation[]; generation: number; stateId: number } {
    const applied = this.journal.slice(0, this.pos);
    // The recalculated results come last, at the positions now. A poisoned display is not trusted: the file keeps its old results.
    const calc = (!this.poisoned && this._model?.calc?.fileResults()) || [];
    return {
      base: this.base,
      ops: [...applied.flatMap((e) => e.after.ops), ...calc.map((x) => x.op)],
      expect: withResultExpectations(currentExpectations(applied.map((e) => e.after), (sheet, r, c) => this._model?.cellState(`s${sheet}`, r, c)?.formula), calc),
      generation: this.generation,
      stateId: this.stateId,
    };
  }

  private async saveNow(token: vscode.CancellationToken): Promise<void> {
    await this.initialLoad;
    // Step 1: nothing to write.
    if (!this.hasUnsavedChanges) {
      getLog().info(`[sheet] Save of ${this.fileName} skipped: no changes, the file on disk is left untouched`);
      this.markSaved();
      return;
    }
    if (this._loadError !== undefined) {
      throw new Error(`“${this.fileName}” could not be loaded, so it cannot be saved: ${errorMessageOf(this._loadError)}`);
    }
    // Step 2: preflight.
    const seen = { owner: false };
    let accepted = await confirmDiskStamp(this.saveOwner, this.diskStamp, this.stampUnknown);
    await checkOwnFile(this.saveOwner, seen);
    if (token.isCancellationRequested) throw new vscode.CancellationError();
    const notice = startSavingNotice(this.fileName);
    try {
      // Steps 3-4: build and verify.
      const snap = this.snapshot();
      const { bytes, report } = await this.buildAndVerify(snap, token, false, notice.say);
      await sheetSaveHooks.afterVerify?.();
      // Step 4b: steps 3-4 can take seconds; look again right before writing.
      accepted = await confirmDiskStamp(this.saveOwner, accepted, false);
      await checkOwnFile(this.saveOwner, seen);
      if (token.isCancellationRequested) throw new vscode.CancellationError();
      // Step 5: .bak (the disk stamp was just checked). Steps 6-7: write, read back.
      notice.say('step 3 of 3: writing the file');
      if (!this.bakAttempted) this.bakAttempted = await writeBak(this.saveOwner);
      const write = writeAndVerify(this.saveOwner, this.uri, bytes, (stamp) => (this.diskStamp = stamp));
      this.ownWrite = write.then(
        () => undefined,
        () => undefined,
      );
      let written: { stamp: DiskStamp | undefined };
      try {
        written = await write;
      } catch (err) {
        // The old bytes are back, but copying them gave the file a new mtime: a retry must not ask about an external change.
        if (typeof err === 'object' && err !== null && restoredWrites.has(err)) this.diskStamp = await diskStampOf(this.uri);
        throw err;
      }
      // Step 8.
      this.lastSaveReport = report;
      this.stampUnknown = false;
      this.diskStamp = written.stamp;
    } finally {
      notice.done();
    }
    this.markSaved();
    this.changed();
  }

  private async saveAsNow(target: vscode.Uri, token: vscode.CancellationToken): Promise<void> {
    await this.initialLoad;
    if (this._loadError !== undefined) {
      throw new Error(`“${this.fileName}” could not be loaded, so it cannot be saved: ${errorMessageOf(this._loadError)}`);
    }
    const snap = this.snapshot();
    const notice = startSavingNotice(fileNameOf(target));
    let bytes: Uint8Array;
    try {
      ({ bytes } = await this.buildAndVerify(snap, token, false, notice.say));
    } finally {
      notice.done();
    }
    await sheetSaveHooks.afterVerify?.();
    // Step 4b for the TARGET: no disk-stamp check (VS Code already asked before replacing a file).
    const fs = sheetSaveHooks.fs;
    const block = await writeBlockOf(fs, target);
    if (block !== undefined) throw new Error(block);
    if (token.isCancellationRequested) throw new vscode.CancellationError();
    await writeAndVerify(this.saveOwner, target, bytes, (stamp) => (this.diskStamp = stamp));
  }

  private markSaved(): void {
    this.draftPending ||= this.draftTypedInSave;
    this.draftTypedInSave = false;
    this.savedStateId = this.stateId;
    this.divergedFromDisk = false;
  }

  /** Discards in-memory state and reloads the file from disk (contract §4.2). A failed reload changes nothing and throws. */
  revert(): Promise<void> {
    const run = this.queue.run(() => this.reloadNow());
    this._loading = run.then(
      () => undefined,
      () => undefined,
    );
    return run;
  }

  private async reloadNow(): Promise<void> {
    const loaded = await this.readLoaded([this.uri]); // throws: nothing was changed
    this.generation++;
    const keepLossy = this.lossyAccepted && sameList(this.lossyAcceptedList, loaded.lossy);
    this.install(loaded);
    this.journal = [];
    this.pos = 0;
    this.baseStateId = this.nextStateId++;
    this.stateId = this.savedStateId = this.baseStateId;
    this.version++;
    this.structureVersion = this.version;
    this.poisoned = false;
    this.divergedFromDisk = false;
    this.stampUnknown = false;
    this.lossyAccepted = keepLossy;
    this.lossyAcceptedList = keepLossy ? [...loaded.lossy] : [];
    this.diskStamp = loaded.stamp;
    this.warnedStamp = undefined;
    this._loadError = undefined;
    this.startScanIfEditing();
    this.changed();
  }

  /**
   * Called (debounced) by the file watcher. Clean: reloads when the file differs from what was last loaded or saved.
   * Dirty: a non-modal warning (once per disk version) with "Reload from Disk" / "Keep My Edits" (contract §4.2).
   * Returns whether it reloaded.
   */
  async reloadIfChangedOnDisk(): Promise<boolean> {
    await this._loading;
    await this.ownWrite;
    let current = await diskStampOf(this.uri);
    if (this.disposed || isUnchanged(current, this.diskStamp)) return false;
    if (!this.hasUnsavedChanges) {
      // The check and the reload run in ONE queue step: an edit queued before it is seen as unsaved work, never wiped.
      const run = this.queue.run(async () => {
        current = await diskStampOf(this.uri);
        if (this.disposed || isUnchanged(current, this.diskStamp) || this.hasUnsavedChanges) return false;
        getLog().info(`[sheet] ${this.fileName} changed on disk; reloading`);
        await this.reloadNow();
        return true;
      });
      this._loading = run.then(
        () => undefined,
        () => undefined,
      );
      const reloaded = await run;
      if (reloaded) return !this.disposed;
      if (this.disposed || isUnchanged(current, this.diskStamp)) return false;
    }
    if (this.hasUnsavedChanges) {
      if (!sameStamp(current, this.warnedStamp)) {
        this.warnedStamp = current;
        getLog().warn(`[sheet] ${this.fileName} changed on disk; not reloaded because it has unsaved changes`);
        void this.askExternalChange();
      }
      return false;
    }
    return false;
  }

  private async askExternalChange(): Promise<void> {
    // The answer may come late: it counts only while the document is still in the state in which the message was shown.
    const generation = this.generation;
    const stateId = this.stateId;
    const unchanged = (): boolean => this.generation === generation && this.stateId === stateId && this.hasUnsavedChanges;
    try {
      const answer = await ask(
        'externalChange',
        `“${this.fileName}” was changed on disk by another program. Your unsaved edits are kept.`,
        { modal: false },
        'Reload from Disk (discard my edits)',
        'Keep My Edits',
      );
      if (answer !== undefined && !unchanged()) {
        getLog().info(`[sheet] The answer to the "changed on disk" message of ${this.fileName} came too late (the document changed meanwhile); ignored`);
      } else if (answer === 'Reload from Disk (discard my edits)') {
        await this.revertThroughVsCode();
        this.onReloaded?.();
      } else if (answer === 'Keep My Edits') {
        await this.queue.run(() => {
          if (!unchanged()) return;
          this.divergedFromDisk = true; // the next save asks about the disk version (step 2)
          this.fireDirtyMark();
          this.changed();
        });
      }
    } catch (err) {
      logError(`[sheet] Could not handle the change of ${this.fileName} on disk`, err);
    }
  }

  /** Reload chosen in the external-change warning (see revertActiveEditor). */
  private async revertThroughVsCode(): Promise<void> {
    const generation = this.generation;
    await revertActiveEditor(this.panels, this.saveOwner);
    if (this.generation === generation) await this.revert(); // else the command ran revertCustomDocument
  }

  // ----- hot exit (contract §4.6) -----

  /**
   * Hot-exit backup. It builds no workbook (0.2.1: that was a 191 MB build + check after the first edit of large.xlsx):
   * it writes a byte copy of `base` and the edits (BackupManifest); the restore builds the file and checks it (V1-V3).
   * Only the snapshot is taken in the queue: the 44 MB write runs outside it so edits are not delayed (D-068).
   */
  async backup(destination: vscode.Uri, token: vscode.CancellationToken): Promise<vscode.CustomDocumentBackup> {
    await this.initialLoad;
    if (this._loadError !== undefined) throw new Error(`“${this.fileName}” could not be loaded, so it cannot be backed up.`);
    const baseUri = destination.with({ path: `${destination.path}.base` });
    const sidecarUri = destination.with({ path: `${destination.path}.json` });
    const remove = async (): Promise<void> => {
      for (const target of [destination, sidecarUri, baseUri]) {
        try {
          await vscode.workspace.fs.delete(target);
        } catch {
          // Already gone.
        }
      }
    };
    const snap = await this.queue.run(() => ({ ...this.snapshot(), marks: this._model?.calc?.marks(), lossyAccepted: this.lossyAccepted, diskStamp: this.diskStamp, diverged: this.divergedFromDisk }));
    await this.refuseUnsafeEdits(snap.ops);
    // The build refuses these texts, and a restore that fails keeps the edits only as JSON: refuse now, as 0.2.0 did.
    const textProblem = opsTextProblem(snap.ops);
    if (textProblem !== undefined) throw new Error(`“${this.fileName}” could not be backed up: ${textProblem}.`);
    const manifest: BackupManifest = {
      v: 2,
      lossyAccepted: snap.lossyAccepted,
      sourceStamp: snap.diskStamp ?? null,
      divergedFromDisk: snap.diverged,
      ...(snap.marks ? { marks: snap.marks } : {}),
      ops: snap.ops,
      expect: snap.expect,
    };
    // JSON must carry every value exactly; one it cannot (never seen: NaN, -0, typed arrays) makes a built backup.
    let exact = true;
    const text = JSON.stringify(manifest, (_key, v: unknown) => {
      if ((typeof v === 'number' && (!Number.isFinite(v) || Object.is(v, -0))) || ArrayBuffer.isView(v)) exact = false;
      return v;
    });
    if (token.isCancellationRequested) throw new vscode.CancellationError();
    try {
      if (exact) {
        await vscode.workspace.fs.writeFile(baseUri, snap.base);
        await vscode.workspace.fs.writeFile(destination, new TextEncoder().encode(text)); // last: a backup without it is not used
      } else {
        // The 0.2.0 form: a built and checked workbook + sidecar, dropped after writing (it must not stay in memory).
        const bytes = (await this.buildAndVerify(snap, token, true)).bytes;
        if (token.isCancellationRequested) throw new vscode.CancellationError();
        const sidecar: BackupSidecar = { v: 1, lossyAccepted: manifest.lossyAccepted, sourceStamp: manifest.sourceStamp, divergedFromDisk: manifest.divergedFromDisk, marks: manifest.marks };
        await vscode.workspace.fs.writeFile(destination, bytes);
        await vscode.workspace.fs.writeFile(sidecarUri, new TextEncoder().encode(JSON.stringify(sidecar)));
      }
      if (snap.generation !== this.generation) throw new vscode.CancellationError(); // reverted meanwhile: the backup is stale
    } catch (err) {
      await remove();
      throw err;
    }
    return { id: destination.toString(), delete: remove };
  }

  get isDisposed(): boolean {
    return this.disposed;
  }

  dispose(): void {
    if (this.disposed) return;
    this.disposed = true;
    sheetDocs.delete(this.uri.toString());
    this._onDidDispose.fire();
    this._onDidDispose.dispose();
    this._onDidChange.dispose();
    this._onDidChangeState.dispose();
    this.panels.clear();
  }

  // ----- loading -----

  /** A new load: forget the last check. The check itself starts lazily (`lazyScan`): not while a large workbook is still opening. */
  private startScanIfEditing(): void {
    this.scan = undefined;
    // Too large to save within budget: hard read-only now, no scan, no edit (size limit of 0.2.0; streaming save = 0.2.1).
    const model = this._model;
    this.baseCostBytes = xlsxEditCostBytes(this.base);
    this.hasLazySheet = !!model && model.getMeta().sheets.some((_, i) => model.isLazyIndex(i));
    this.hardReadOnlyReason = model ? xlsxTooLargeReason(model.getMeta(), this.baseCostBytes, (i) => model.isLazyIndex(i)) : undefined;
    this.tooLarge = this.hardReadOnlyReason !== undefined;
    if (this.tooLarge) this.scan = Promise.resolve();
    this.prepareWhenIdle();
  }

  // ----- structure facts and the idle warm-up (v0.2.2 S4) -----

  private factsScan: Promise<void> | undefined;
  private factsModel: WorkbookModel | undefined;

  /**
   * Reads the StructureFacts of the loaded file once per load (lossy content, content that holds positions, filtered
   * columns), so the planner blocks what the save would refuse. Never rejects: a failed read leaves the facts unset, and
   * the planner then refuses structural edits (fail closed).
   */
  ensureStructureFacts(): Promise<void> {
    const model = this._model;
    if (!model || model.structureFacts) return Promise.resolve();
    if (this.factsModel !== model || !this.factsScan) {
      this.factsModel = model;
      this.factsScan = scanStructureFacts(this.base, this.allFeatures, { skipSheetParts: lazyPartsOf(this._workbook) }).then(
        (facts) => {
          if (this._model === model) model.structureFacts = facts;
        },
        (err: unknown) => logError(`[sheet] Could not read the structure facts of ${this.fileName}; structural edits stay blocked`, err),
      );
    }
    return this.factsScan;
  }

  private drawingsRead: Promise<void> | undefined;
  private drawingsModel: WorkbookModel | undefined;

  /** (0.2.5) Reads the pictures and charts of the loaded file once per load. Never rejects: without them no object can be shown or edited. */
  ensureDrawings(): Promise<void> {
    const model = this._model;
    if (!model) return Promise.resolve();
    if (this.drawingsModel !== model || !this.drawingsRead) {
      this.drawingsModel = model;
      const { base } = this;
      this.drawingsRead = loadDrawings(base).then(
        async (loaded) => {
          // Only then the worksheet parts are unpacked for them.
          loaded.sparks = this.allFeatures.length > this._lossyFeatures.length ? await loadSparks(base).catch((err: unknown) => void logError(`[sheet] Could not read the sparklines of ${this.fileName}`, err)) : new Map();
          model.setLoadedDrawings(loaded);
        },
        (err: unknown) => logError(`[sheet] Could not read the pictures and charts of ${this.fileName}`, err),
      );
    }
    return this.drawingsRead;
  }

  /** (0.2.5) The picture as a data: URI. */
  pictureUri(picture: Parameters<typeof pictureUri>[1]): Promise<string | undefined> {
    return pictureUri(this.base, picture);
  }

  /** After a load, in idle time: builds the formula index and warms the planner (S2 note), in the queue, so no edit waits on it twice. */
  private prepareWhenIdle(): void {
    const model = this._model;
    if (!model || this.tooLarge || !editingEnabled('xlsx', this.uri)) return;
    const timer = setTimeout(() => {
      void this.queue.run(() => {
        if (this.disposed || this._model !== model) return;
        try {
          prepareStructureEdits(model);
        } catch (err) {
          logError(`[sheet] Could not prepare structure edits of ${this.fileName}`, err);
        }
      });
    }, sheetEditHooks.prepareDelayMs ?? STRUCTURE_PREPARE_IDLE_MS);
    timer.unref?.();
  }

  /** Bytes the applied edits add to the unpacked parts (an upper estimate; goes down with undo, up with redo). */
  appliedGrowthBytes(): number {
    let n = 0;
    for (let i = 0; i < this.pos; i++) {
      const e = this.journal[i];
      let g = this.growthOf.get(e);
      if (g === undefined) {
        g = opsGrowthBytes(e.after.ops);
        this.growthOf.set(e, g);
      }
      n += g;
    }
    return n;
  }

  /** The byte rule for a planned edit (B1): undefined = allowed, else the reason. */
  editBytesTooLarge(plan: Edit): string | undefined {
    return editGrowsBytesTooLarge(this.baseCostBytes, this.appliedGrowthBytes() + (this._model?.calc?.resultBytes() ?? 0), plan, this.hasLazySheet);
  }

  /** (0.2.5) Characters the text results of a recalculation may add before the file passes the byte rule (3 bytes per character). */
  resultTextBudget(): number {
    const limit = this.hasLazySheet ? XLSX_LAZY_EDIT_BYTES : XLSX_EDIT_LIMITS.bytes;
    return Math.max(0, limit - this.baseCostBytes - this.appliedGrowthBytes() - (this._model?.calc?.resultBytes() ?? 0)) / 3;
  }

  /** (0.2.5) The circular reference the panels show now. */
  circularShown: string | undefined;
  /** (0.2.5) The panels were told that a calculation passed its time limit. */
  stoppedShown = false;

  /** Starts the patch check at the first edit, save or backup (when editing is on). */
  lazyScan(): Promise<void> | undefined {
    return editingEnabled('xlsx', this.uri) ? this.ensureScan() : undefined;
  }

  private install(l: LoadedSheet): void {
    this.base = l.data;
    this._workbook = l.workbook;
    this._model = l.model;
    this.allFeatures = l.lossy;
    this._lossyFeatures = staleFeatures(l.lossy);
  }

  private async loadInitial(sources: (vscode.Uri | Uint8Array)[]): Promise<void> {
    sheetDocs.set(this.uri.toString(), this);
    try {
      let loaded: LoadedSheet | undefined;
      const backup = sources.length > 1 && sources[0] instanceof vscode.Uri ? sources[0] : undefined;
      if (backup) {
        try {
          loaded = await this.readBackup(backup);
          const patchable = await checkPatchable(loaded.data, { skipSheetParts: lazyPartsOf(loaded.workbook) });
          if (!patchable.ok) throw new Error(patchable.reason);
        } catch (err) {
          loaded = undefined;
          await this.keepFailedBackup(backup, err);
        }
      }
      loaded ??= await this.readLoaded(backup ? [this.uri] : sources);
      this.install(loaded);
      this.diskStamp = loaded.fromBackup ? loaded.sidecar?.sourceStamp ?? undefined : loaded.stamp;
      this.divergedFromDisk = loaded.fromBackup;
      if (loaded.fromBackup) {
        this.stampUnknown = loaded.sidecar === undefined || loaded.sidecar.sourceStamp === null; // no stamp to compare: ask until one save succeeds
        this.lossyAccepted = loaded.sidecar?.lossyAccepted === true && loaded.lossy.length > 0;
        this.lossyAcceptedList = this.lossyAccepted ? [...loaded.lossy] : [];
        if (loaded.sidecar?.marks) loaded.model.calc?.restoreMarks(loaded.sidecar.marks);
        this.circularShown = loaded.model.calc?.circular();
      }
      this._loadError = undefined;
      getLog().info(`[sheet] Loaded ${this.uri.toString(true)}${loaded.lossy.length ? ` (not displayed: ${loaded.lossy.join(', ')})` : ''}`);
      this.startScanIfEditing();
      // The restored edits are unsaved work VS Code knows nothing about: keep its dirty mark (D-067).
      if (loaded.fromBackup) queueMicrotask(() => this.fireNoopEdit());
    } catch (err) {
      this._workbook = undefined;
      this._model = undefined;
      this._lossyFeatures = [];
      this.allFeatures = [];
      this._loadError = err ?? new Error('Unknown error');
      if (this.uri.scheme === 'file') {
        // A crash during an in-place write leaves a damaged file and a pre-image: tell the user where the good copy is.
        const prev = await findPreImages(this.uri.fsPath, this.storageDir);
        if (prev.length > 0) {
          this._loadError = new Error(`${errorMessageOf(err)} ${preImageText(prev)}`);
        }
      }
      logError(`[sheet] Could not load ${this.uri.toString(true)}`, err);
    }
  }

  /** Reads a hot-exit backup: a manifest + base copy (0.2.1: the edits are built and checked here) or a workbook + sidecar. */
  private async readBackup(backup: vscode.Uri): Promise<LoadedSheet> {
    const raw = await vscode.workspace.fs.readFile(backup);
    if (raw[0] !== 0x7b) return this.readLoaded([backup]); // '{' starts a manifest; a workbook starts with 'PK'
    const m = parseBackupManifest(raw);
    let bytes = await vscode.workspace.fs.readFile(backup.with({ path: `${backup.path}.base` }));
    if (m.ops.length > 0) {
      if (sheetSaveHooks.failBackupVerify) {
        sheetSaveHooks.failBackupVerify = false;
        throw new SaveVerifyError('V2', 'test hook: the backup failed its check');
      }
      bytes = (await buildAndVerifyXlsx(bytes, m.ops, m.expect, { deep: false })).bytes;
    }
    const loaded = await this.readLoaded([bytes]);
    return { ...loaded, sidecar: { v: 2, lossyAccepted: m.lossyAccepted, sourceStamp: m.sourceStamp, divergedFromDisk: m.divergedFromDisk, marks: m.marks } };
  }

  /** Reads and parses the first readable source. Changes nothing in the document; throws when nothing can be installed. */
  private async readLoaded(sources: (vscode.Uri | Uint8Array)[]): Promise<LoadedSheet> {
    // Stamp before reading: a write racing the read then shows up as a change at the next watcher event.
    const stamp = await diskStampOf(this.uri);
    const { data, source } = await readFirstAvailable(sources);
    const fromBackup = !(source instanceof vscode.Uri && sameUri(source, this.uri));
    let lossyError: unknown;
    // Relative links to other workbooks are shown in the file's folder (Excel's formula bar does the same).
    const folder = this.uri.scheme === 'file' ? path.dirname(this.uri.fsPath) : undefined;
    const [workbook, lossy] = await Promise.all([
      loadWorkbookLazy(data, { folder }, undefined, (part, reason) => getLog().info(`[sheet] ${this.fileName}: ${part} loads as a whole sheet: ${reason}`)),
      detectLossyFeatures(data).catch((err: unknown): string[] => {
        lossyError = err ?? new Error('Unknown error');
        return [];
      }),
    ]);
    // Only worth a log line when the workbook itself loaded (otherwise the load error says it all).
    if (lossyError !== undefined) logError(`[sheet] Could not inspect ${this.fileName} for unsupported features`, lossyError);
    const model = workbookToModel(workbook);
    model.calc = new ModelCalc(model, data);
    // A list validation that reads its values from a big sheet needs those rows loaded first.
    await model.prepareLazyLists().catch((err: unknown) => logError(`[sheet] Could not load the rows of the list validations of ${this.fileName}`, err));
    let sidecar: BackupSidecar | undefined;
    if (fromBackup && source instanceof vscode.Uri) sidecar = await readSidecar(source);
    return { data, workbook, model, lossy, stamp, fromBackup, ...(sidecar ? { sidecar } : {}) };
  }

  /** A hot-exit backup that cannot be used is never dropped silently: a copy is kept and the user is told (contract §4.6). */
  private async keepFailedBackup(backup: vscode.Uri, err: unknown): Promise<void> {
    logError(`[sheet] The backup ${backup.toString(true)} of ${this.fileName} could not be restored`, err);
    let where = `A copy of the backup is at ${backup.fsPath}.`;
    try {
      const bytes = await vscode.workspace.fs.readFile(backup);
      const folder = path.join(this.storageDir ?? path.join(os.tmpdir(), 'FileStudio'), 'restore-failed');
      await fsp.mkdir(folder, { recursive: true });
      const target = path.join(folder, `${this.fileName.replace(/\.xlsx$/i, '')}-${new Date().toISOString().replace(/[:.]/g, '-')}.xlsx`);
      if (bytes[0] === 0x7b) {
        // A manifest: the edits exist only as this list; keep it next to the workbook it applies to.
        const edits = target.replace(/\.xlsx$/, '-edits.json');
        await fsp.writeFile(edits, bytes);
        where = `The unsaved changes are kept as a list of edits (JSON) at ${edits}. The workbook copy could not be kept.`;
        await fsp.writeFile(target, await vscode.workspace.fs.readFile(backup.with({ path: `${backup.path}.base` })));
        where = `The unsaved changes are kept as a list of edits (JSON) at ${edits}. A copy of the workbook from before the unsaved changes is at ${target}.`;
      } else {
        await fsp.writeFile(target, bytes);
        where = `A copy of the backup is at ${target}.`;
      }
    } catch (copyErr) {
      logError('[sheet] Could not copy the failed backup', copyErr);
    }
    void vscode.window.showWarningMessage(`FileStudio could not restore the unsaved changes of “${this.fileName}”. ${where}`);
  }
}

function sameList(a: readonly string[], b: readonly string[]): boolean {
  return a.length === b.length && a.every((v, i) => v === b[i]);
}

/** The marks of a backup (undefined: a backup from before 0.2.5, or none). */
function calcMarksOf(m: Partial<CalcMarks> | undefined): CalcMarks | undefined {
  return m && Array.isArray(m.cells) ? { all: m.all === true, cells: m.cells } : undefined;
}

/** The manifest of a 0.2.1 hot-exit backup; throws when it is not one. */
function parseBackupManifest(raw: Uint8Array): BackupManifest {
  const m = JSON.parse(new TextDecoder().decode(raw)) as Partial<BackupManifest>;
  if (m.v !== 2 || !Array.isArray(m.ops) || !Array.isArray(m.expect) || typeof m.lossyAccepted !== 'boolean' || typeof m.divergedFromDisk !== 'boolean') {
    throw new Error('the backup manifest is damaged');
  }
  const s = m.sourceStamp;
  const sourceStamp = s && typeof s.size === 'number' && typeof s.mtime === 'number' ? { size: s.size, mtime: s.mtime } : null;
  return { v: 2, lossyAccepted: m.lossyAccepted, divergedFromDisk: m.divergedFromDisk, sourceStamp, marks: calcMarksOf(m.marks), ops: m.ops, expect: m.expect };
}

async function readSidecar(backup: vscode.Uri): Promise<BackupSidecar | undefined> {
  try {
    const raw = JSON.parse(new TextDecoder().decode(await vscode.workspace.fs.readFile(backup.with({ path: `${backup.path}.json` })))) as Partial<BackupSidecar>;
    if (raw.v !== 1 || typeof raw.lossyAccepted !== 'boolean') return undefined;
    const s = raw.sourceStamp;
    const stamp = s && typeof s.size === 'number' && typeof s.mtime === 'number' ? { size: s.size, mtime: s.mtime } : null;
    return { v: 1, lossyAccepted: raw.lossyAccepted, sourceStamp: stamp, divergedFromDisk: raw.divergedFromDisk === true, marks: calcMarksOf(raw.marks) };
  } catch {
    return undefined;
  }
}

/** Open documents by uri (the test API reaches them here). */
const sheetDocs = new Map<string, SheetDocument>();

/** Reads the first source that can be read (e.g. a backup, then the original file). */
async function readFirstAvailable(
  sources: (vscode.Uri | Uint8Array)[],
): Promise<{ data: Uint8Array; source: vscode.Uri | Uint8Array }> {
  let lastError: unknown = new Error('No source to read from');
  for (const source of sources) {
    if (source instanceof Uint8Array) return { data: source, source };
    try {
      return { data: await readDocumentBytes(source, isZipPackage), source };
    } catch (err) {
      lastError = err;
      if (source !== sources[sources.length - 1]) logError(`Could not read ${source.toString(true)}; trying the next source`, err);
    }
  }
  throw lastError;
}

// ----- grid requests (shared by xlsx and csv) -----

/** `loadError`: why there is no `source` (logged by the document / view that failed to load or parse it). */
function answerGetRows(
  session: ViewerSession,
  source: GridSource | undefined,
  msg: MessageOf<'getRows'>,
  loadError?: unknown,
  /** xlsx (v0.2.0): the position of the sheet asked for by id (-1 = no such sheet now) and the fields the answer carries. */
  byId?: { index: number; version: number },
): void {
  if (!source) {
    session.postError(`"${session.fileName}" could not be displayed`, loadError, true);
    return;
  }
  const columns = msg.c0 === undefined ? {} : { c0: msg.c0, c1: msg.c1 };
  const reply = (rows: RowData[], styles: [number, CellStyle][]): void =>
    session.post({
      type: 'rows',
      reqId: msg.reqId,
      sheet: msg.sheet,
      start: msg.start,
      end: msg.end,
      ...columns,
      rows,
      styles,
      ...(byId ? { version: byId.version, ...(msg.sheetId !== undefined ? { sheetId: msg.sheetId } : {}) } : {}),
    });
  try {
    const { rows, styles } = source.getRows(byId ? byId.index : msg.sheet, msg.start, msg.end, msg.c0, msg.c1);
    reply(rows, styles);
  } catch (err) {
    if (isStaleSheetRequest(source, msg.sheet)) {
      // In flight across a reload that removed the sheet: the webview already has the new meta; answer empty.
      getLog().debug(`[${session.kind}] getRows for missing sheet ${msg.sheet} of ${session.fileName} answered empty`);
      reply([], []);
      return;
    }
    session.postError(`Could not read rows ${msg.start + 1}-${msg.end} of sheet ${msg.sheet + 1}`, err);
  }
}

/** Only consulted after a failure, so getMeta() stays off the hot path. */
function isStaleSheetRequest(source: GridSource, sheet: number): boolean {
  try {
    return sheet >= source.getMeta().sheets.length;
  } catch {
    return false;
  }
}

/** Status-bar aggregates. A failure only empties the status bar (logged), it does not replace the grid. */
function answerGetStats(session: ViewerSession, source: GridSource | undefined, msg: MessageOf<'getStats'>, index?: number): void {
  let stats: SelectionStats = { ...EMPTY_STATS };
  if (source) {
    try {
      stats = source.getStats(index ?? msg.sheet, msg.ranges);
    } catch (err) {
      logError(`[${session.kind}] Could not compute selection statistics for ${session.fileName}`, err);
    }
  }
  session.post({ type: 'stats', reqId: msg.reqId, stats });
}

// ----- edit answers (xlsx) -----

/** The sheet and rows an edit reads (the cells of a setCells, the ranges of a clear); undefined for other edits. */
function editRowRanges(intent: EditIntent): { sheetId: SheetId; ranges: { r0: number; r1: number }[] } | undefined {
  if (intent.kind === 'setCells') {
    let r0 = Infinity;
    let r1 = -1;
    for (const [r] of intent.cells) {
      r0 = Math.min(r0, r);
      r1 = Math.max(r1, r);
    }
    return { sheetId: intent.sheetId, ranges: intent.cells.length ? [{ r0, r1 }] : [] };
  }
  if (intent.kind === 'clear') return { sheetId: intent.sheetId, ranges: intent.ranges.map((g) => ({ r0: Math.min(g.r0, g.r1), r1: Math.max(g.r0, g.r1) })) };
  // (S4) Formatting a big sheet reads the cells of its rows too (SPEC-0.2.2 §1.3: the row-window rule).
  const boxes = formatBoxes(intent);
  // A merge also reads the borders of the cells above and below it.
  const more = intent.kind === 'merge' ? 1 : 0;
  if (boxes) return { sheetId: (intent as { sheetId: SheetId }).sheetId, ranges: boxes.map((g) => ({ r0: Math.max(0, g.r0 - more), r1: g.r1 + more })) };
  return undefined;
}

/** (S4) The ranges a style / merge / unmerge reads and writes; undefined for other edits. */
function formatBoxes(intent: EditIntent): Range[] | undefined {
  if (intent.kind === 'style') return intent.ranges.map((g) => ({ r0: Math.min(g.r0, g.r1), r1: Math.max(g.r0, g.r1), c0: Math.min(g.c0, g.c1), c1: Math.max(g.c0, g.c1) }));
  if (intent.kind === 'merge' || intent.kind === 'unmerge') {
    const g = intent.range;
    return [{ r0: Math.min(g.r0, g.r1), r1: Math.max(g.r0, g.r1), c0: Math.min(g.c0, g.c1), c1: Math.max(g.c0, g.c1) }];
  }
  if (intent.kind === 'fill') return [intent.to];
  if (intent.kind === 'changeText') return intent.ranges;
  if (intent.kind === 'formatPaint') return [intent.from, intent.to];
  if (intent.kind === 'link' || intent.kind === 'note') return [{ r0: intent.r, r1: intent.r, c0: intent.c, c1: intent.c }];
  if (intent.kind === 'autoSum') {
    const g = intent.range;
    // One row can take the sum of the numbers above it; the sums of several rows can go below them.
    return [{ ...g, r0: g.r0 === g.r1 ? Math.max(0, g.r0 - AUTOSUM_LAZY_ROWS) : g.r0, r1: Math.min(EDIT_LIMITS.count - 1, g.r1 + 1) }];
  }
  return undefined;
}

/** The cells an edit writes (one box per cell, or the ranges of a clear), so a shared formula group is loaded only when its first cell is edited. */
function editCellBoxes(intent: EditIntent): Range[] | undefined {
  if (intent.kind === 'setCells') return intent.cells.map(([r, c]) => ({ r0: r, r1: r, c0: c, c1: c }));
  if (intent.kind === 'clear') return intent.ranges.map((g) => ({ r0: Math.min(g.r0, g.r1), r1: Math.max(g.r0, g.r1), c0: Math.min(g.c0, g.c1), c1: Math.max(g.c0, g.c1) }));
  return formatBoxes(intent);
}

/** Loads (and keeps) the rows of a big sheet that an edit reads. Throws LazyLimitError when it reaches too many rows. */
async function ensureEditRows(model: WorkbookModel, intent: EditIntent): Promise<void> {
  const need = editRowRanges(intent);
  if (!need || !model.isLazy(need.sheetId) || need.ranges.length === 0) return;
  const merges = model.getMeta().sheets.find((sh) => sh.id === need.sheetId)?.merges ?? [];
  if (intent.kind === 'unmerge') {
    // Only the merged areas change, not the whole range (it can be a column).
    const hit = merges.filter((mg) => formatBoxes(intent)?.some((g) => mg.r0 <= g.r1 && mg.r1 >= g.r0 && mg.c0 <= g.c1 && mg.c1 >= g.c0));
    if (hit.length) await model.ensureRows(need.sheetId, hit, true, true, hit);
    return;
  }
  // The planner looks at the whole box of the cells (merges, tables, arrays), so every row of the box is loaded,
  // plus the first row of a merged area that touches the box (the planner moves an edit to its top-left cell).
  const ranges = need.ranges.slice();
  const cellsOut = editCellBoxes(intent) ?? [];
  // A format reaches every cell of the merged areas it touches: all their rows (planStyle grows its ranges the same way).
  for (const g of intent.kind === 'style' || intent.kind === 'formatPaint' ? (formatBoxes(intent) ?? []) : []) {
    const box = expandToMerges(merges, g);
    ranges.push(box);
    cellsOut.push(box);
  }
  for (const mg of merges) {
    if (need.ranges.some((g) => mg.r0 <= g.r1 && mg.r1 >= g.r0 && (mg.r0 < g.r0 || mg.r1 > g.r1))) ranges.push({ r0: mg.r0, r1: mg.r0 });
    // The planner may write the top-left cell of a merged area the edit touches: its row is written too.
    if (cellsOut.some((g) => mg.r0 <= g.r1 && mg.r1 >= g.r0 && mg.c0 <= g.c1 && mg.c1 >= g.c0)) cellsOut.push({ r0: mg.r0, r1: mg.r0, c0: mg.c0, c1: mg.c0 });
  }
  await model.ensureRows(need.sheetId, ranges, true, true, cellsOut);
}

/** Rows a status-bar figure reads; false when a big sheet's selection is too big to load (no figures then). */
async function ensureStatsRows(model: WorkbookModel, index: number, ranges: Range[]): Promise<boolean> {
  try {
    await model.ensureRows(index, ranges.map((g) => ({ r0: Math.min(g.r0, g.r1), r1: Math.max(g.r0, g.r1) })));
    return true;
  } catch (err) {
    if (err instanceof LazyLimitError) return false;
    throw err;
  }
}

/**
 * Test hooks. `afterApply`: runs on the planned edit after its display change was applied and before it is journaled (host
 * tests corrupt the ops to prove check V3). `kinds`: (S4) the kinds the host offers instead of XLSX_EDIT_KINDS.
 * `prepareDelayMs`: (S4) the idle wait before prepareStructureEdits after a load.
 */
export const sheetEditHooks: { afterApply?: (plan: Edit) => void; kinds?: readonly EditKind[]; prepareDelayMs?: number } = {};

/** A change of more rows than this on a lazy sheet, or this many rows with new results, is sent as a stale range, not as rows (rowsPatchOf). */
const STALE_ROWS_OVER = 400;

/**
 * The rows an edit changed, as `RowsPatch`es (plus the sheet meta when its used range changed). The edit is already recorded:
 * rows that cannot be read here (not loaded between two ranges of a big sheet) are sent as stale, this never throws.
 */
function rowsPatchOf(model: WorkbookModel, change: RowsChange): { patches?: RowsPatch[]; stale?: RowsStale[]; sheets?: SheetMeta[] } {
  const out: { patches?: RowsPatch[]; stale?: RowsStale[]; sheets?: SheetMeta[] } = {};
  const id = change.sheetId;
  if (id === null) return out;
  const index = model.sheetIndexOf(id);
  if (index < 0) return out;
  if (change.rows && change.rows[1] - change.rows[0] > STALE_ROWS_OVER && model.isLazyIndex(index)) {
    // Formatting thousands of rows for the reply blocks the host for seconds (1.2-2.5 s for 7,000 rows of a big sheet): the webview
    // gets the range as stale and reads back only the rows it shows (0.2.1).
    out.stale = [{ sheetId: id, start: change.rows[0], end: change.rows[1] }];
  } else if (change.rows && change.rows[1] > change.rows[0]) {
    try {
      // A format of whole columns reaches the end of the sheet, and conditional formats can paint each empty row there.
      const sheet = model.sheetMeta(id);
      const end = sheet?.cfRows ? Math.min(change.rows[1], Math.max(change.rows[0], sheet.rowCount) + STALE_ROWS_OVER) : change.rows[1];
      const { rows, styles } = model.getRows(index, change.rows[0], end);
      out.patches = [{ sheetId: id, start: change.rows[0], end, rows, styles }];
      if (end < change.rows[1]) out.stale = [{ sheetId: id, start: end, end: change.rows[1] }];
    } catch (err) {
      if (!(err instanceof LazyRowError)) logError('[sheet] Could not read the rows an edit changed', err);
      out.stale = [{ sheetId: id, start: change.rows[0], end: change.rows[1] }];
    }
  }
  const results = resultSpans(change);
  for (const { sheetId, rows, count } of results) {
    if (count > STALE_ROWS_OVER) {
      (out.stale ??= []).push({ sheetId, start: rows[0][0], end: rows[rows.length - 1][1] });
      continue;
    }
    for (const span of rows) {
      const start = span[0];
      const at = model.sheetIndexOf(sheetId);
      try {
        const { rows: list, styles } = model.getRows(at, start, span[1]);
        (out.patches ??= []).push({ sheetId, start, end: span[1], rows: list, styles });
      } catch (err) {
        if (!(err instanceof LazyRowError)) logError('[sheet] Could not read the rows with new results', err);
        (out.stale ??= []).push({ sheetId, start, end: span[1] });
      }
    }
  }
  if (change.meta) {
    try {
      const meta = model.refreshSheet(id);
      if (meta) out.sheets = [meta];
    } catch (err) {
      logError('[sheet] Could not read the sheet an edit changed', err);
    }
  }
  // What the changed rows and the rows with new results (as one range for each sheet) can change elsewhere.
  const changed: [SheetId, readonly [number, number], boolean][] = results.map(({ sheetId, rows }) => [sheetId, [Math.min(...rows.map((x) => x[0])), Math.max(...rows.map((x) => x[1]))], rows.length === 1]);
  if (change.rows) changed.unshift([id, change.rows, true]);
  for (const [sheetId, rows, whole] of changed) {
    const [start, end] = rows;
    try {
      const paint = model.conditionalRowsAfter(sheetId, rows).filter((x) => x.sheetId !== sheetId || !whole || x.rows[0] < start || x.rows[1] > end);
      // A big sheet: the patch was painted without the operand rows that are not loaded.
      if (out.patches && model.conditionalRows(model.sheetIndexOf(sheetId), start, end).length) paint.push({ sheetId, rows: [start, end] });
      if (paint.length) out.stale = [...(out.stale ?? []), ...paint.map((x): RowsStale => ({ sheetId: x.sheetId, start: x.rows[0], end: x.rows[1], keep: true }))];
      const lists = model.listsAfterEdit(sheetId, rows);
      if (lists.length) out.sheets = [...(out.sheets ?? []).filter((x) => !lists.some((y) => y.id === x.id)), ...lists];
    } catch (err) {
      logError('[sheet] Could not read the conditional formats and lists an edit changed', err);
    }
  }
  return out;
}

/** (0.2.5) The other rows with new formula results, by sheet, without the rows the edit itself changed. */
function resultSpans(change: RowsChange): { sheetId: SheetId; rows: [number, number][]; count: number }[] {
  const bySheet = new Map<SheetId, [number, number][]>();
  for (const { sheetId, rows } of change.more ?? []) {
    if (sheetId === change.sheetId && change.rows && rows[0] >= change.rows[0] && rows[1] <= change.rows[1]) continue;
    const list = bySheet.get(sheetId);
    if (list) list.push(rows);
    else bySheet.set(sheetId, [rows]);
  }
  return [...bySheet].map(([sheetId, rows]) => ({ sheetId, rows, count: rows.reduce((n, [a, b]) => n + b - a, 0) }));
}

/**
 * What the file must hold after `plan` (check V3, contract §4.2), read from the DISPLAY model after the edit was applied:
 * a cell the user changed has the value the grid shows, or the formula (its cached value is not checked until P5).
 * Those cells are in the last operation (a merge adds its area after them), of each sheet for a Replace All over the workbook.
 * A cell that takes the format of another cell (merge, Clear formats) has the format the grid shows too. The content of a cell
 * with only a new format is not expected here: the grid does not know it exactly (verifyKeptContent compares it with the file).
 */
function displayExpectations(model: WorkbookModel, plan: Edit): CellExpectation[] {
  const { ops } = plan.after;
  const last = ops[ops.length - 1]?.kind;
  if (last !== 'cells' && last !== 'merge') return [];
  const lastOf = new Map<number, Extract<PackageOp, { kind: 'cells' }>>();
  for (const op of ops) if (op.kind === 'cells') lastOf.set(op.sheet, op);
  const out: CellExpectation[] = [];
  for (const op of lastOf.values()) {
    for (const [r, c, patch] of op.cells) {
      const st = model.cellState(`s${op.sheet}`, r, c);
      if (!st) continue;
      const look = patch.styleFrom !== undefined || patch.edges ? { look: model.lookOf(`s${op.sheet}`, r, c) } : {};
      if (patch.value === undefined && patch.formula === undefined) out.push({ sheet: op.sheet, r, c, ...look });
      else out.push(st.formula !== undefined ? { sheet: op.sheet, r, c, formula: st.formula, ...look } : { sheet: op.sheet, r, c, value: st.value ?? null, ...look });
    }
  }
  return out;
}

// ----- structure edits (v0.2.2 S4) -----

/** Kinds that move cells or sheets: every panel gets `invalidate {meta, version}` (contract §5.1). */
const INVALIDATE_KINDS: ReadonlySet<EditKind> = new Set<EditKind>([
  'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'sheetAdd', 'sheetRename', 'sheetDelete', 'sheetDuplicate', 'sheetMove', 'moveCells', 'name', 'dedupe',
]);
/** Kinds that change a sheet's meta in place (sizes, tab colour, hidden, merges): `patch {sheets}` (contract §5.1). */
const SHEETS_PATCH_KINDS: ReadonlySet<EditKind> = new Set<EditKind>(['resize', 'tabColor', 'sheetHide', 'merge', 'unmerge', 'freeze', 'hideLines', 'validation', 'condFormat']);

/** A display change, with how the other panels follow it (S4). */
type SheetChange = RowsChange & { invalidate?: boolean };

/** The change of an edit of `kind`, marked for the broadcast. */
function sheetChangeOf(kind: EditKind, change: RowsChange): SheetChange {
  if (INVALIDATE_KINDS.has(kind)) return { ...change, invalidate: true };
  if (SHEETS_PATCH_KINDS.has(kind)) return { ...change, meta: true };
  return change;
}

/** Cell edits (values, Clear contents) need no structure facts; every other kind does (StructureFacts, fail closed). */
function needsStructureFacts(intent: EditIntent): boolean {
  return intent.kind !== 'setCells' && intent.kind !== 'fill' && !(intent.kind === 'clear' && intent.what === 'contents');
}

/** (0.2.5) A calculation shorter than this says nothing; a longer one tells its progress this often. */
const RECALC_NOTICE_MS = 150;

/** (0.2.5) Wait after a change before the charts are read again. */
const DRAWINGS_WAIT_MS = 60;

const EDIT_CANCELLED_TEXT = 'Cancelled. Nothing was changed.';

/** Asks the question of an edit that needs one (contract §5.5 prompts, D-018); true = go on. */
async function confirmSheetEdit(model: WorkbookModel, plan: Edit): Promise<boolean> {
  if (plan.confirm === 'mergeClears') {
    return (await ask('mergeClears', 'Merging keeps only the upper-left value. The other values are removed.', { modal: true }, 'Merge')) === 'Merge';
  }
  if (plan.confirm === 'validation' && plan.question) {
    const { title, text } = plan.question;
    return (await ask('validation', title || text, { modal: true, detail: `${title ? `${text}\n\n` : ''}Keep this value?` }, 'Keep')) === 'Keep';
  }
  if (plan.confirm === 'sheetDelete') {
    const name = plan.sheetId ? model.sheetNames()[model.sheetIndexOf(plan.sheetId)] : undefined;
    return (await ask('sheetDelete', `Delete sheet “${name ?? ''}”? You can undo this.`, { modal: true }, 'Delete')) === 'Delete';
  }
  return true;
}

/** Wait after a load before the planner is warmed (prepareStructureEdits), so opening stays fast. */
const STRUCTURE_PREPARE_IDLE_MS = 1500;

// ----- find, filter, measure (xlsx; 0.2.2 S4 part B, SPEC-0.2.2 §S4, §1.3) -----
// Reads of the grid that do not wait for the edit queue (answered only when the editor offers the matching edit kind). They read
// through the sheet view (what the panel shows) in windows of rows and give the event loop back after a short slice, so a
// big workbook never blocks the host. Find: the count ('all') and the move ('next' / 'prev') of a panel run side by side;
// a new one stops the older one of its kind, a new query stops both; a big (lazy) sheet loads its rows window by window
// and the search stops after the time budget. Filter is view-only (D-042): each panel keeps its own filters here; the
// document is never changed. Measure gives the widest texts (estimated) of a row / column; the webview measures them.

/** Test hook: slice length, time budgets, rows per window (big sheets: about lazyStepCells cells, at most lazyStepRows rows), list sizes. */
export const xlsxFindTuning = { sliceMs: 12, budgetMs: 10_000, replaceBudgetMs: 10_000, rowsPerStep: 500, lazyStepCells: 5000, lazyStepRows: 2000, maxValues: 10_000, measureTexts: 200 };
/** Test hook: called each time Replace All gives the event loop back while it plans. */
export const sheetReplaceHooks: { onSlice?: () => void } = {};

const XLSX_FIND_MAX_MATCHES = 10_000;
const XLSX_READ_TEXT = {
  lazyStopped: 'Find stopped: this sheet is very large.',
  stopped: 'The search took too long and was stopped. Showing the matches found so far.',
  newer: 'Find stopped: a newer search started.',
  skippedLong: 'Some values are too long for this regular expression and were skipped.',
  skippedLongWildcard: 'Some values are too long for a search with * and were skipped.',
  filterLazy: 'Filter is not available for very large sheets yet.',
  filterStopped: 'The filter took too long and was stopped; this view was not changed.',
  measureStopped: 'Auto-fit stopped: this sheet is very large.',
  replaceFiltered: 'Replace All would also change the rows hidden by the filter in this view. Clear the filter first.',
  replaceFilterPending: 'The filter in this view is still being applied. Wait a moment, then try Replace All again.',
  replaceStopped: 'Replace All took too long and was stopped; nothing was changed. Simplify the pattern.',
} as const;

/** Does the host offer this kind now? A read that belongs to a kind it does not offer is answered with an error. */
function xlsxOffers(kind: EditKind): boolean {
  return xlsxEditKinds().includes(kind);
}

const yieldToHost = (): Promise<void> => new Promise((resolve) => setImmediate(resolve));

type XlsxCell = RowData['cells'][number];
type WalkEnd = 'done' | 'found' | 'budget' | 'cancelled' | 'changed';
interface SheetWalk {
  sheetId: SheetId;
  /** Rows [r0, r1), columns c0..c1 (all when undefined). */
  r0: number;
  r1: number;
  c0?: number;
  c1?: number;
  /** From the last cell to the first. */
  reverse?: boolean;
  /** One cell can take milliseconds (a regular expression): the clock is checked after every cell, not every row. */
  slow?: boolean;
  deadline: number;
  live: () => boolean;
}

/** The text of a cell as the grid shows it. */
const shownText = (cell: XlsxCell): string => cell.w ?? (cell.v === null || cell.v === undefined ? '' : String(cell.v));

/**
 * Reads the cells of a sheet window by window and calls `visit` per cell (true = stop, 'found'). A big sheet's windows are
 * loaded first (not kept). `live` false = stop ('cancelled'); a version change = 'changed'.
 */
async function walkSheetRows(
  document: SheetDocument,
  model: WorkbookModel,
  walk: SheetWalk,
  visit: (r: number, cell: XlsxCell, styles: Map<number, CellStyle>) => boolean | void,
): Promise<WalkEnd> {
  const { sheetId, r0, r1, reverse, deadline, live } = walk;
  const version = document.versions.version;
  const lazy = model.isLazy(sheetId);
  const cols = Math.max(1, model.sheetMeta(sheetId)?.colCount ?? 1);
  const step = Math.max(1, lazy ? Math.min(xlsxFindTuning.lazyStepRows, Math.max(100, Math.floor(xlsxFindTuning.lazyStepCells / cols))) : xlsxFindTuning.rowsPerStep);
  const stopped = (): WalkEnd | undefined => {
    if (!live()) return 'cancelled';
    if (document.model !== model || document.versions.version !== version) return 'changed';
    return Date.now() > deadline ? 'budget' : undefined;
  };
  let sliceStart = performance.now();
  const sliceUsed = (): boolean => performance.now() - sliceStart >= xlsxFindTuning.sliceMs;
  /** Gives the event loop back, then checks everything again (also after the last cell). */
  const pause = async (): Promise<WalkEnd | undefined> => {
    await yieldToHost();
    sliceStart = performance.now();
    return stopped();
  };
  for (let k = 0; k < r1 - r0; k += step) {
    const a = reverse ? Math.max(r0, r1 - k - step) : r0 + k;
    const b = reverse ? r1 - k : Math.min(r1, a + step);
    if (lazy) await model.ensureRows(sheetId, [{ r0: a, r1: b - 1 }], false, false, undefined, step);
    let end = stopped();
    if (end) return end;
    const index = model.sheetIndexOf(sheetId);
    if (index < 0) return 'changed';
    const read = model.getRows(index, a, b, walk.c0, walk.c1);
    const styles = new Map(read.styles);
    for (const row of reverse ? read.rows.reverse() : read.rows) {
      for (const cell of reverse ? row.cells.reverse() : row.cells) {
        if (visit(row.r, cell, styles)) return 'found';
        if (walk.slow && sliceUsed() && (end = await pause())) return end;
      }
      if (sliceUsed() && (end = await pause())) return end;
    }
    if (sliceUsed() && (end = await pause())) return end; // a window without rows takes time too
  }
  return 'done';
}

/** The text Excel's Find reads: the shown text ('values'), or the formula / the formula-bar text of a constant ('formulas'). */
function xlsxFindText(model: WorkbookModel, cell: XlsxCell, styles: Map<number, CellStyle>, lookIn: FindQuery['lookIn']): string {
  const shown = shownText(cell);
  if (lookIn === 'values') return shown;
  if (cell.f !== undefined) return `=${cell.f}`;
  if (typeof cell.v === 'number') {
    const fmt = styles.get(cell.s ?? 0)?.numFmt ?? 'General';
    // a date or percentage reads differently in the formula bar (locale): its shown text is the best we know
    return model.numberEditsDifferently(fmt) ? shown : (excelNumberText(cell.v) ?? shown);
  }
  if (typeof cell.v === 'boolean') return cell.v ? 'TRUE' : 'FALSE';
  return shown;
}

/** A part of the search: the cells of rows [r0, r1) that `accept` takes (all when undefined). */
interface FindPart {
  sheetId: SheetId;
  r0: number;
  r1: number;
  accept?: (r: number, c: number) => boolean;
}

/** What a find reads, in order: 'next' from the cell after `from` to the end, then round to `from` itself; 'prev' the other way. */
function findParts(model: WorkbookModel, scope: SheetId[], order: SheetId[], msg: MessageOf<'find'>): FindPart[] {
  const rowsIn = (id: SheetId): number => model.sheetMeta(id)?.rowCount ?? 0;
  const whole = (ids: SheetId[]): FindPart[] => ids.map((sheetId) => ({ sheetId, r0: 0, r1: rowsIn(sheetId) }));
  const back = msg.direction === 'prev';
  const from = msg.from;
  if (msg.direction === 'all' || !from) return whole(back ? [...scope].reverse() : scope);
  const pos = order.indexOf(from.sheetId);
  const before = scope.filter((id) => order.indexOf(id) < pos);
  const after = scope.filter((id) => order.indexOf(id) > pos);
  const count = rowsIn(from.sheetId);
  const cut = Math.min(from.r, count);
  const cutEnd = Math.min(from.r + 1, count);
  const cmp = (r: number, c: number): number => r - from.r || c - from.c;
  const own = (r0: number, r1: number, accept: FindPart['accept']): FindPart[] => (scope.includes(from.sheetId) ? [{ sheetId: from.sheetId, r0, r1, accept }] : []);
  return back
    ? [...own(0, cutEnd, (r, c) => cmp(r, c) < 0), ...whole(before.reverse()), ...whole(after.reverse()), ...own(cut, count, (r, c) => cmp(r, c) >= 0)]
    : [...own(cut, count, (r, c) => cmp(r, c) > 0), ...whole(after), ...whole(before), ...own(0, cutEnd, (r, c) => cmp(r, c) <= 0)];
}

/** The running finds of each panel: the count ('all') and the move ('next' / 'prev') belong to one search and run side by side. */
interface XlsxFindRun {
  query: string;
  stopped: boolean;
}
const xlsxFindRuns = new WeakMap<ViewerSession, { all?: XlsxFindRun; move?: XlsxFindRun }>();

/** `find` for xlsx (contract §8.4 rules with the xlsx options): answers exactly one findResult. */
async function answerXlsxFind(document: SheetDocument, session: ViewerSession, msg: MessageOf<'find'>): Promise<void> {
  const run: XlsxFindRun = { query: JSON.stringify(msg.query), stopped: false };
  const slot = msg.direction === 'all' ? 'all' : 'move';
  const runs = xlsxFindRuns.get(session) ?? {};
  xlsxFindRuns.set(session, runs);
  for (const key of ['all', 'move'] as const) {
    const other = runs[key];
    if (other && (key === slot || other.query !== run.query)) other.stopped = true;
  }
  runs[slot] = run;
  const reply = (r: Partial<Extract<HostMessage, { type: 'findResult' }>>): void =>
    session.post({ type: 'findResult', reqId: msg.reqId, version: document.versions.version, matches: [], total: 0, truncated: false, ...r });
  try {
    if (!xlsxOffers('replaceAll')) return reply({ error: EDIT_TEXT.notAvailable });
    await document.loading;
    const query = msg.query;
    const found = xlsxFindPattern(query);
    if ('invalid' in found) return reply({ error: found.invalid });
    const { re, maxCell } = found;
    const values = query.lookIn === 'values';
    const deadline = Date.now() + xlsxFindTuning.budgetMs;
    const live = (): boolean => !run.stopped && !session.isDisposed;
    for (;;) {
      // Read again on every start: a reload replaces the model, an edit can change the sheets.
      const model = document.model;
      if (!model) return reply({ error: EDIT_TEXT.internal });
      const version = document.versions.version;
      const meta = model.getMeta();
      const order = meta.sheets.map((s) => s.id as SheetId);
      if (query.scope !== 'workbook' && !order.includes(query.scope)) return reply({ error: EDIT_TEXT.badRequest });
      // Search all sheets skips hidden ones (Excel does not open them); a hidden sheet that is the scope itself is searched.
      const scope = query.scope === 'workbook' ? meta.sheets.filter((s) => s.state === 'visible').map((s) => s.id as SheetId) : [query.scope];
      const matches: { sheetId: SheetId; r: number; c: number }[] = [];
      let total = 0;
      let skippedLong = false;
      let end: WalkEnd = 'done';
      let lazyHit = false;
      for (const { sheetId, r0, r1, accept } of findParts(model, scope, order, msg)) {
        const sm = model.sheetMeta(sheetId);
        if (!sm) continue;
        const panelHides = panelHiddenRow(document, session, sheetId);
        let rowSeen = -1;
        let rowSkipped = false;
        const walk: SheetWalk = { sheetId, r0, r1, reverse: msg.direction === 'prev', slow: maxCell < Infinity, deadline, live };
        end = await walkSheetRows(document, model, walk, (r, cell, styles) => {
          if (r !== rowSeen) {
            rowSeen = r;
            // Excel: rows that a filter hides are never found; other hidden rows and columns only by their formulas
            rowSkipped = model.filterHidesRow(sheetId, r) || panelHides(r) || (values && !!sm.rows[r]?.hidden);
          }
          if (rowSkipped || (values && sm.cols[cell.c]?.hidden) || (accept && !accept(r, cell.c))) return;
          const text = xlsxFindText(model, cell, styles, query.lookIn);
          if (text === '') return; // like Replace All: an empty value is never a match
          if (text.length > maxCell) {
            skippedLong = true;
            return;
          }
          re.lastIndex = 0;
          if (!re.test(text)) return;
          total++;
          if (matches.length < XLSX_FIND_MAX_MATCHES) matches.push({ sheetId, r, c: cell.c });
          return msg.direction !== 'all'; // a move stops at its match
        });
        if (end === 'done' && (document.model !== model || document.versions.version !== version)) end = 'changed'; // between two parts
        if (end !== 'done') {
          lazyHit = model.isLazy(sheetId);
          break;
        }
      }
      if (end === 'changed') continue; // an edit or a reload while searching: search the new state
      if (end === 'cancelled') return reply({ truncated: true, error: XLSX_READ_TEXT.newer });
      const partial = end === 'budget';
      const error = partial
        ? lazyHit ? XLSX_READ_TEXT.lazyStopped : XLSX_READ_TEXT.stopped
        : !skippedLong ? undefined : query.regex ? XLSX_READ_TEXT.skippedLong : XLSX_READ_TEXT.skippedLongWildcard;
      return reply({
        matches,
        total,
        ...(msg.direction !== 'all' && end !== 'done' ? { totalUnknown: true as const } : {}),
        truncated: partial || skippedLong || (msg.direction === 'all' && total > matches.length),
        ...(error ? { error } : {}),
      });
    }
  } catch (err) {
    if (err instanceof LazyLimitError) return reply({ truncated: true, error: err.message });
    logError(`[sheet] Find failed for ${document.fileName}`, err);
    reply({ error: EDIT_TEXT.internal });
  } finally {
    if (runs[slot] === run) delete runs[slot];
  }
}

/** One filtered column: the rows whose text is in `texts` are the shown ones (`keep`) or the hidden ones. */
interface XlsxColumnFilter {
  keep: boolean;
  texts: Set<string>;
}
/** The filters of one panel (view-only, D-042) and the rows they hide. Dropped when the structure changes (the webview drops them on invalidate). */
interface XlsxPanelFilters {
  structureVersion: number;
  sheets: Map<SheetId, { cols: Map<number, XlsxColumnFilter>; hidden: [number, number][] }>;
}
const xlsxPanelFilters = new WeakMap<ViewerSession, XlsxPanelFilters>();
function panelFiltersNow(document: SheetDocument, session: ViewerSession): XlsxPanelFilters | undefined {
  const state = xlsxPanelFilters.get(session);
  return state && state.structureVersion === document.versions.structureVersion ? state : undefined;
}
/** Does this panel filter a sheet that Replace All would change? Excel replaces only in the shown rows. */
function panelFiltersScope(document: SheetDocument, session: ViewerSession, scope: FindQuery['scope']): boolean {
  const state = panelFiltersNow(document, session);
  if (!state) return false;
  return scope === 'workbook' ? state.sheets.size > 0 : state.sheets.has(scope);
}
/** Is a row hidden by the filters of this panel? */
function panelHiddenRow(document: SheetDocument, session: ViewerSession, sheetId: SheetId): (r: number) => boolean {
  const rows = new Set<number>();
  for (const [a, b] of panelFiltersNow(document, session)?.sheets.get(sheetId)?.hidden ?? []) for (let r = a; r < b; r++) rows.add(r);
  return (r) => rows.has(r);
}
/** One filter request of a panel at a time, in order (each answer carries the hidden rows of all its filters). */
const xlsxFilterChains = new WeakMap<ViewerSession, Promise<void>>();
/** The sheets of the filters a panel asked for that are not answered yet (noted when the request arrives). */
const xlsxFiltersPending = new WeakMap<ViewerSession, SheetId[]>();
function filterPendingIn(session: ViewerSession, scope: FindQuery['scope']): boolean {
  const pending = xlsxFiltersPending.get(session) ?? [];
  return scope === 'workbook' ? pending.length > 0 : pending.includes(scope);
}

function answerXlsxFilter(document: SheetDocument, session: ViewerSession, msg: MessageOf<'filter'>): Promise<void> {
  const pending = xlsxFiltersPending.get(session) ?? [];
  xlsxFiltersPending.set(session, pending);
  const applies = msg.keep !== undefined || msg.drop !== undefined;
  if (applies) pending.push(msg.sheetId);
  const next = (xlsxFilterChains.get(session) ?? Promise.resolve())
    .then(() => runXlsxFilter(document, session, msg))
    .finally(() => {
      if (applies) pending.splice(pending.indexOf(msg.sheetId), 1);
    });
  xlsxFilterChains.set(session, next);
  return next;
}

/** Excel's filter treats these texts as one value: case and spaces at the ends do not matter (Excel COM; also ß = ss). */
const filterKey = (text: string): string => text.replace(/^ +| +$/g, '').toUpperCase();

/**
 * The rows [r0, r1) a filter works on: the file's filter range without its header, plus the rows below it up to the first
 * empty one (Excel extends the range when a filter is applied: content in the columns of the range or next to them).
 * Without a filter in the file: every row below row 1.
 */
async function filterRows(document: SheetDocument, model: WorkbookModel, sm: SheetMeta, walk: Omit<SheetWalk, 'r0' | 'r1'>): Promise<{ r0: number; r1: number; end: WalkEnd }> {
  const range = sm.autoFilter;
  if (!range) return { r0: 1, r1: sm.rowCount, end: 'done' };
  let r1 = Math.min(range.r1 + 1, sm.rowCount);
  const below: SheetWalk = { ...walk, r0: r1, r1: sm.rowCount, c0: Math.max(0, range.c0 - 1), c1: range.c1 + 1 };
  const end = await walkSheetRows(document, model, below, (r, cell) => {
    if (r < r1 || (cell.f === undefined && (cell.v === null || cell.v === undefined))) return;
    if (r === r1) r1++;
    else return true; // the row before is empty
    return false;
  });
  return { r0: range.r0 + 1, r1, end: end === 'found' ? 'done' : end };
}

async function runXlsxFilter(document: SheetDocument, session: ViewerSession, msg: MessageOf<'filter'>): Promise<void> {
  const reply = (r: Partial<Extract<HostMessage, { type: 'filterResult' }>>): void =>
    session.post({ type: 'filterResult', reqId: msg.reqId, version: document.versions.version, sheetId: msg.sheetId, ...r });
  try {
    if (!xlsxOffers('sort')) return reply({ error: EDIT_TEXT.notAvailable });
    await document.loading;
    const walk = { sheetId: msg.sheetId, deadline: Date.now() + xlsxFindTuning.budgetMs, live: (): boolean => !session.isDisposed };
    const chosen = msg.keep ?? msg.drop;
    const listOnly = msg.keep === undefined && msg.drop === undefined;
    for (;;) {
      // Read again on every start: an edit or a reload during the scan starts it again.
      const model = document.model;
      if (!model) return reply({ error: EDIT_TEXT.internal });
      const version = document.versions.version;
      const sm = model.sheetMeta(msg.sheetId);
      if (!sm) return reply({ error: EDIT_TEXT.badRequest });
      if (model.isLazy(msg.sheetId)) return reply({ error: XLSX_READ_TEXT.filterLazy });
      // The new filters are stored only when the whole scan is done: a filter that fails changes nothing.
      const cols = new Map(panelFiltersNow(document, session)?.sheets.get(msg.sheetId)?.cols);
      if (chosen) cols.set(msg.col, { keep: !msg.drop, texts: new Set(chosen.map(filterKey)) });
      else if (!listOnly) cols.delete(msg.col);
      const range = await filterRows(document, model, sm, walk);
      const { r0, r1 } = range;
      let end = range.end;
      const texts = new Map<number, Map<number, string>>(); // column -> row -> shown text
      const numbers = new Map<string, number>(); // the value of a text that is a number, by filterKey
      for (const col of listOnly ? [msg.col] : cols.keys()) {
        if (end !== 'done') break;
        const rows = new Map<number, string>();
        texts.set(col, rows);
        end = await walkSheetRows(document, model, { ...walk, r0, r1, c0: col, c1: col }, (r, cell) => {
          const text = shownText(cell);
          rows.set(r, text);
          if (listOnly && typeof cell.v === 'number') numbers.set(filterKey(text), cell.v);
        });
      }
      if (end === 'cancelled') return;
      if (end === 'budget') return reply({ error: XLSX_READ_TEXT.filterStopped });
      if (end === 'changed' || document.model !== model || document.versions.version !== version) continue;
      if (listOnly) return reply(filterValues(texts.get(msg.col) as Map<number, string>, numbers, r0, r1));
      // A row is hidden when one filtered column does not keep its text (Excel: filters of several columns are AND).
      const hidden: [number, number][] = [];
      for (let r = r0; r < r1; r++) {
        let hide = false;
        for (const [col, filter] of cols) if (filter.texts.has(filterKey(texts.get(col)?.get(r) ?? '')) !== filter.keep) hide = true;
        if (!hide) continue;
        const last = hidden[hidden.length - 1];
        if (last && last[1] === r) last[1] = r + 1;
        else hidden.push([r, r + 1]);
      }
      const state = panelFiltersNow(document, session) ?? { structureVersion: document.versions.structureVersion, sheets: new Map() };
      xlsxPanelFilters.set(session, state);
      if (cols.size) state.sheets.set(msg.sheetId, { cols, hidden });
      else state.sheets.delete(msg.sheetId);
      return reply({ hidden });
    }
  } catch (err) {
    logError(`[sheet] Filter failed for ${document.fileName}`, err);
    reply({ error: EDIT_TEXT.internal });
  }
}

/** The value list of a filter dialog in Excel's order: numbers by value, then texts A to Z, blanks last. */
function filterValues(texts: Map<number, string>, numbers: Map<string, number>, r0: number, r1: number): { values: { text: string; count: number }[]; truncated?: true } {
  const counts = new Map<string, { text: string; count: number }>();
  for (let r = r0; r < r1; r++) {
    const text = texts.get(r) ?? '';
    const key = filterKey(text);
    const seen = counts.get(key);
    if (seen) seen.count++;
    else counts.set(key, { text: key === '' ? '' : text, count: 1 });
  }
  const rank = (key: string): number => (key === '' ? 2 : numbers.has(key) ? 0 : 1);
  const list = [...counts].sort(
    ([a], [b]) => rank(a) - rank(b) || (numbers.has(a) && numbers.has(b) ? (numbers.get(a) as number) - (numbers.get(b) as number) : a.localeCompare(b, 'en', { sensitivity: 'base' })),
  );
  const values = list.slice(0, xlsxFindTuning.maxValues).map(([, value]) => value);
  return { values, ...(list.length > values.length ? { truncated: true as const } : {}) };
}

const NARROW_CHARS = 'iljftrI.,:;\'`|!()[]{} -"/\\';
const WIDE_CHARS = 'WMmw@%\u2014\u2026';
/** Estimated width of a line in em (like Calibri): only to choose the texts that the webview measures exactly. */
function estimatedWidth(line: string): number {
  let em = 0;
  for (let i = 0; i < line.length; i++) {
    const code = line.charCodeAt(i);
    if (code >= 0x1100) em += 1; // CJK, Hangul, full-width forms; an emoji is two units
    else if (NARROW_CHARS.includes(line[i])) em += 0.28;
    else if (WIDE_CHARS.includes(line[i])) em += 0.88;
    else em += code >= 65 && code <= 90 ? 0.6 : 0.51;
  }
  return em;
}

/** `measure` (auto-fit): the widest texts of a column (or the tallest of a row) with their style; merged areas are skipped, as in Excel. */
async function answerXlsxMeasure(document: SheetDocument, session: ViewerSession, msg: MessageOf<'measure'>): Promise<void> {
  const reply = (r: Partial<Extract<HostMessage, { type: 'columnTexts' }>>): void =>
    session.post({ type: 'columnTexts', reqId: msg.reqId, version: document.versions.version, sheetId: msg.sheetId, axis: msg.axis, index: msg.index, texts: [], ...r });
  try {
    if (!xlsxOffers('resize')) return reply({ error: EDIT_TEXT.notAvailable });
    await document.loading;
    const model = document.model;
    if (!model) return reply({ error: EDIT_TEXT.internal });
    const sm = model.sheetMeta(msg.sheetId);
    if (!sm) return reply({ error: EDIT_TEXT.badRequest });
    const col = msg.axis === 'col';
    const spans = sm.merges.filter((g) => (col ? g.c0 <= msg.index && msg.index <= g.c1 && g.c1 > g.c0 : g.r0 <= msg.index && msg.index <= g.r1 && g.r1 > g.r0));
    let best = new Map<string, { text: string; s?: number; score: number }>(); // one entry per style + text
    /** Keeps only the best ones (the webview measures these exactly). */
    const cut = (): void => {
      best = new Map([...best].sort(([, a], [, b]) => b.score - a.score).slice(0, xlsxFindTuning.measureTexts));
    };
    const walk: SheetWalk = {
      sheetId: msg.sheetId,
      r0: col ? 0 : msg.index,
      r1: col ? sm.rowCount : msg.index + 1,
      ...(col ? { c0: msg.index, c1: msg.index } : {}),
      deadline: Date.now() + xlsxFindTuning.budgetMs,
      live: () => !session.isDisposed,
    };
    const end = await walkSheetRows(document, model, walk, (r, cell, styles) => {
      if (col && sm.rows[r]?.hidden) return; // Excel fits the shown rows
      if (spans.some((g) => g.r0 <= r && r <= g.r1 && g.c0 <= cell.c && cell.c <= g.c1)) return;
      const text = shownText(cell);
      const key = `${cell.s ?? 0} ${text}`;
      if (text === '' || best.has(key)) return;
      const font = styles.get(cell.s ?? 0)?.font;
      const size = (font?.size ?? 11) * (font?.bold ? 1.1 : 1);
      const lines = text.split('\n');
      const units = col ? lines.reduce((max, line) => Math.max(max, estimatedWidth(line)), 0) : lines.length;
      best.set(key, { text, ...(cell.s ? { s: cell.s } : {}), score: units * size });
      if (best.size > xlsxFindTuning.measureTexts * 4) cut();
    });
    if (end === 'budget') return reply({ error: XLSX_READ_TEXT.measureStopped });
    if (end !== 'done') return reply({ error: EDIT_TEXT.stale });
    cut();
    return reply({ texts: [...best.values()].map(({ text, s }) => (s ? { text, s } : { text })) });
  } catch (err) {
    if (err instanceof LazyLimitError) return reply({ error: err.message });
    logError(`[sheet] Measure failed for ${document.fileName}`, err);
    reply({ error: EDIT_TEXT.internal });
  }
}

/** (0.2.5) The status text of Remove duplicates, Trim and Change case (no `plan`: nothing had to change). */
function editDone(intent: EditIntent, plan?: Edit): { done?: string } {
  if (intent.kind === 'dedupe') return { done: plan ? `${plan.label.replace('Remove', 'Removed')}.` : 'There are no duplicate rows.' };
  if (intent.kind !== 'changeText') return {};
  const op = plan?.after.ops[0];
  const n = op?.kind === 'cells' ? op.cells.length : 0;
  return { done: n ? `Changed ${n.toLocaleString('en-US')} ${n === 1 ? 'cell' : 'cells'}.` : 'No text had to change.' };
}

/** The `replaced` count of a Replace All's editResult; nothing for another edit. */
function replacedCells(plan: Edit): { replaced?: number } {
  if (plan.kind !== 'replaceAll') return {};
  return { replaced: plan.after.ops.reduce((n, op) => n + (op.kind === 'cells' ? op.cells.length : 0), 0) };
}

/** (0.2.3) Where VS Code keeps the choice of the "White page" button (globalState). */
const WHITE_PAGE_KEY = 'sheet.whitePage';

export class SheetEditorProvider implements vscode.CustomEditorProvider<SheetDocument> {
  static readonly viewType = VIEW_TYPES.sheet;

  private readonly _onDidChangeCustomDocument = new vscode.EventEmitter<
    vscode.CustomDocumentEditEvent<SheetDocument>
  >();
  readonly onDidChangeCustomDocument = this._onDidChangeCustomDocument.event;

  private readonly sessions = new Map<vscode.WebviewPanel, ViewerSession>();
  /** The panel's attachment to the document's edit gate (its `doc.refresh()` gives the fresh edit state). */
  private readonly gates = new Map<vscode.WebviewPanel, EditGateHandle>();

  /**
   * `storageUri`: the extension's global storage (pre-images of in-place saves, failed hot-exit backups).
   * `memory`: keeps the choice of the "White page" button.
   */
  constructor(
    private readonly extensionUri: vscode.Uri,
    private readonly storageUri?: vscode.Uri,
    private readonly memory?: vscode.Memento,
  ) {
    // The save builds and checks the new file in a worker thread on this bundle; without it, on the host thread.
    const script = vscode.Uri.joinPath(extensionUri, 'dist', 'sheetWorker.js').fsPath;
    if (existsSync(script)) saveWorker.script = script;
    saveWorker.onFallback = (why) => getLog().warn(`[sheet] The save worker could not start (${why}); this save builds and checks the file on the extension host thread`);
  }

  openCustomDocument(
    uri: vscode.Uri,
    openContext: vscode.CustomDocumentOpenContext,
    _token: vscode.CancellationToken,
  ): SheetDocument {
    const document = SheetDocument.open(uri, openContext, this.storageUri?.fsPath);
    document.onReloaded = () => this.refreshPanels(document);
    document.onContentChange = (change, version) => {
      this.broadcastChange(document, change, version, undefined);
      this.postRecalcEnd(document);
    };
    const forward = document.onDidChange((e) => this._onDidChangeCustomDocument.fire(e));
    const watcher = watchForDiskChanges(uri, async () => {
      if (await document.reloadIfChangedOnDisk()) this.refreshPanels(document);
    });
    document.onDidDispose(() => {
      forward.dispose();
      watcher.dispose();
    });
    return document;
  }

  resolveCustomEditor(document: SheetDocument, panel: vscode.WebviewPanel, _token: vscode.CancellationToken): void {
    panel.webview.options = webviewOptions(baseResourceRoots(this.extensionUri));
    panel.webview.html = getHtml(panel.webview, this.extensionUri, 'sheet', document.fileName);

    const session: ViewerSession = new ViewerSession(panel, document.uri, 'sheet', (msg) =>
      this.onMessage(document, session, msg),
    );
    document.panels.add(panel);
    this.sessions.set(panel, session);
    // (v0.2.0) Edit gate registry: the document computes its state (kill switch, read-only, poisoned, lossy, hard read-only).
    const gate = {
      format: 'xlsx',
      uri: document.uri,
      computeEditState: () => document.computeEditState(),
      version: () => document.versions.version,
      dirty: () => document.hasUnsavedChanges,
    } as const;
    const handle = attachEditGateDoc(gate, (state) => session.post({ type: 'editState', state }));
    this.gates.set(panel, handle);
    session.editHandlers = {
      version: () => document.versions.version,
      onEdit: (msg) => this.onEdit(document, session, msg),
      onEditAnyway: () => this.onEditAnyway(document),
      onCommand: (msg) => this.onCommand(document, msg),
      onFlushed: (msg) => this.onSheetFlushed(document, msg),
      onFind: (msg) => answerXlsxFind(document, session, msg),
      onFilter: (msg) => answerXlsxFilter(document, session, msg),
      onMeasure: (msg) => answerXlsxMeasure(document, session, msg),
      onDraftTyped: () => {
        document.markDraftTyped();
        // (0.2.1 B8) The patch check is the cost of a cold first edit (80-150 ms near the size limit): the user is typing now,
        // so it runs in the background. A workbook that is only opened or read still never starts it (R2-4).
        void document.lazyScan();
        void document.model?.calc?.prepare(); // reads the cells the recalculation needs (once)
      },
    };
    session.onDispose(handle);
    session.onDispose(document.onDidChangeState(() => void handle.doc.refresh()));
    session.onDispose({
      dispose: () => {
        document.panels.delete(panel);
        this.sessions.delete(panel);
        this.gates.delete(panel);
      },
    });
  }

  async saveCustomDocument(document: SheetDocument, cancellation: vscode.CancellationToken): Promise<void> {
    if (document.draftPending) await this.flushDrafts(document);
    return document.save(cancellation);
  }

  /** Sheet flushes in flight: the id of a flushRequest -> the function that ends the wait. */
  private readonly sheetFlushes = new Map<number, () => void>();
  private sheetFlushId = 0;

  /**
   * (0.2.1 B5) Save (also from the close prompt) with a cell editor open: the editor commits its text first, so the draft is
   * saved too. Waits for the edit to be done, at most SHEET_FLUSH_TIMEOUT_MS; a silent editor never blocks the save.
   */
  private async flushDrafts(document: SheetDocument): Promise<void> {
    document.draftPending = false;
    const waits: Promise<void>[] = [];
    for (const panel of document.panels) {
      const session = this.sessions.get(panel);
      if (!session || !session.isReady) continue;
      const id = ++this.sheetFlushId;
      waits.push(
        new Promise<void>((resolve) => {
          const timer = setTimeout(() => {
            this.sheetFlushes.delete(id);
            getLog().warn(`[sheet] ${document.fileName}: the editor did not answer the flush request in time`);
            resolve();
          }, SHEET_FLUSH_TIMEOUT_MS);
          this.sheetFlushes.set(id, () => {
            clearTimeout(timer);
            resolve();
          });
          session.post({ type: 'flushRequest', id });
        }),
      );
    }
    await Promise.all(waits);
  }

  /** `flushed` comes after the flush's edit message: answered when every edit queued so far is done. */
  private async onSheetFlushed(document: SheetDocument, msg: MessageOf<'flushed'>): Promise<void> {
    const done = this.sheetFlushes.get(msg.id);
    if (!done) return;
    this.sheetFlushes.delete(msg.id);
    await document.loading;
    await document.queue.run(() => undefined);
    done();
  }

  saveCustomDocumentAs(
    document: SheetDocument,
    destination: vscode.Uri,
    cancellation: vscode.CancellationToken,
  ): Promise<void> {
    return document.saveAs(destination, cancellation);
  }

  async revertCustomDocument(document: SheetDocument, _cancellation: vscode.CancellationToken): Promise<void> {
    try {
      await document.revert();
    } catch (err) {
      document.keepDirtyMark();
      throw err;
    }
    this.refreshPanels(document);
    if (document.loadError !== undefined) {
      throw new Error(`Could not reload "${document.fileName}": ${errorMessageOf(document.loadError)}`);
    }
  }

  backupCustomDocument(
    document: SheetDocument,
    context: vscode.CustomDocumentBackupContext,
    cancellation: vscode.CancellationToken,
  ): Promise<vscode.CustomDocumentBackup> {
    return document.backup(context.destination, cancellation);
  }

  private async onMessage(document: SheetDocument, session: ViewerSession, msg: WebviewMessage): Promise<void> {
    switch (msg.type) {
      case 'ready':
        // 'ready' may arrive before or after the load finishes: waiting on the load promise covers both orders.
        await document.loading;
        await this.sendInit(document, session);
        return;
      case 'saveChart': {
        const bytes = decodeDiagramImage('png', msg.data);
        if (!bytes) return void vscode.window.showErrorMessage('FileStudio could not save the chart: the picture is not valid. Nothing was saved.');
        const file = msg.name.replace(/[\\/:*?"<>|\u0000-\u001f]+/g, '-').replace(/^[\s.]+|[\s.]+$/g, '') || 'Chart';
        return saveAsNewFile(document.uri, { ext: 'png', name: 'PNG picture', what: 'a picture', file }, async () => bytes);
      }
      case 'getRows': {
        await document.loading;
        // (v0.2.0) A request with a `sheetId` is resolved by id (the tab may have moved); the position stays for 0.1.2.
        const model = document.model;
        const index = msg.sheetId !== undefined && model ? model.sheetIndexOf(msg.sheetId) : msg.sheet;
        // A big sheet loads the rows asked for first (a window of 60 rows takes about 50 ms).
        if (model && index >= 0 && Number.isFinite(msg.start) && Number.isFinite(msg.end)) {
          try {
            await model.ensureShownRows(index, msg.start, msg.end);
          } catch (err) {
            logError(`[sheet] Could not load rows ${msg.start + 1}-${msg.end} of ${document.fileName}`, err);
            session.postError(`Could not read rows ${msg.start + 1}-${msg.end}`, err);
            return;
          }
        }
        answerGetRows(session, model, msg, document.loadError, { index, version: document.versions.version });
        if (msg.sheetId !== undefined && index >= 0 && !this.drawingsOf(session).sent.has(msg.sheetId)) {
          this.drawingsOf(session).sent.set(msg.sheetId, '[]');
          void this.pushDrawings(document, session);
        }
        return;
      }
      case 'setWhitePage':
        void this.memory?.update(WHITE_PAGE_KEY, msg.on);
        return;
      case 'getStats': {
        await document.loading;
        const model = document.model;
        const statsIndex = msg.sheetId !== undefined && model ? model.sheetIndexOf(msg.sheetId) : undefined;
        if (model && !(await ensureStatsRows(model, statsIndex ?? msg.sheet, msg.ranges))) {
          session.post({ type: 'stats', reqId: msg.reqId, stats: { ...EMPTY_STATS, unknown: true } }); // too many rows of a big sheet: no figures, and the viewer must not read 0 as a count
          return;
        }
        answerGetStats(session, model, msg, statsIndex);
        return;
      }
      default:
        await handleCommonMessage(session, msg, { allowLocal: true });
    }
  }

  /** The edit state for `init` / `invalidate`: fresh (settings and read-only state are read now). */
  private async editStateFor(document: SheetDocument, panel: vscode.WebviewPanel): Promise<EditState> {
    const handle = this.gates.get(panel);
    try {
      return handle ? await handle.doc.refresh() : await document.computeEditState();
    } catch (err) {
      logError(`[sheet] Could not compute the edit state of ${document.fileName}`, err);
      return viewOnlyEditState();
    }
  }

  // ----- edits (contract §3.2, §3.3) -----

  /**
   * One `edit` from a panel: in the document's queue, gate -> version rule -> plan -> apply -> journal -> answer. Exactly
   * one `editResult` for the sender (also on every failure path), then a `patch` to every other panel. `then: 'save'`
   * saves after the edit, outside the queue (the save is a queue job itself).
   */
  private async onEdit(document: SheetDocument, session: ViewerSession, msg: MessageOf<'edit'>): Promise<void> {
    await document.loading; // outside the queue: a queued reload is behind this edit, not in front of it
    const accepted = await document.queue.run(() => (msg.intent.kind === 'replaceAll' && xlsxOffers('replaceAll') ? this.applySheetReplaceAll(document, session, msg) : this.applySheetEdit(document, session, msg)));
    if (accepted && msg.then === 'save') await this.runVsCodeCommand(document, 'save');
  }

  private rejectSheetEdit(
    document: SheetDocument,
    session: ViewerSession,
    msg: MessageOf<'edit'>,
    code: EditRejectCode,
    reason: string,
    where?: string[],
    refresh = false,
  ): false {
    getLog().info(`[sheet] Edit ${msg.editId} of ${document.fileName} refused (${code}): ${reason}`);
    session.rejectEdit(msg.editId, code, reason, where);
    if (refresh) void this.refreshAfterReload(document, session);
    return false;
  }

  /** Returns true when the edit was applied (or changed nothing). */
  private async applySheetEdit(document: SheetDocument, session: ViewerSession, msg: MessageOf<'edit'>): Promise<boolean> {
    const reject = (code: EditRejectCode, reason: string, where?: string[], refresh = false): false =>
      this.rejectSheetEdit(document, session, msg, code, reason, where, refresh);
    try {
      const model = document.model;
      if (!model) return reject('internal', EDIT_TEXT.internal);
      // (S4) Defense in depth: a kind the host does not offer is refused before planEdit (SPEC-0.2.2 §1.2).
      if (!xlsxEditKinds().includes(msg.intent.kind)) return reject('blocked', EDIT_TEXT.notAvailable);
      // The check of every worksheet part (§4.7) is finished before the edit is judged.
      await document.lazyScan();
      // (S4) What the planner must know from the file (lossy content, page breaks, filters) before a structural edit.
      if (needsStructureFacts(msg.intent)) {
        await document.ensureStructureFacts();
        await document.ensureDrawings(); // a change that moves rows must find the objects it moves
      }
      // A big sheet: the rows the edit reads are loaded (and kept loaded for undo / redo) before the synchronous steps below.
      try {
        await ensureEditRows(model, msg.intent);
        const chartData = msg.intent.kind === 'drawing' ? drawingRows(model, msg.intent.sheetId, msg.intent.op) : undefined;
        if (chartData) await model.ensureRows(chartData.sheet, [chartData.range]);
        if (msg.intent.kind === 'drawing' && msg.intent.op.t === 'paste') {
          await document.ensureDrawings();
          const picture = model.drawItem(msg.intent.op.key)?.picture;
          if (picture && !picture.data) picture.data = (await document.pictureUri(picture))?.split(',')[1];
          if ((picture?.data?.length ?? 0) > MAX_PICTURE_CHARS) return reject('blocked', 'This picture is too large (max 10 MB).');
        }
      } catch (err) {
        if (err instanceof LazyLimitError) return reject('blocked', err.message);
        throw err;
      }
      const gate = await checkEditable('xlsx', document.uri, document.gateState);
      if (!gate.ok) {
        for (const panel of document.panels) void this.gates.get(panel)?.doc.refresh(); // the panels learn why
        return reject(gate.code, gate.reason);
      }
      // No await from here to the end of the commit (contract §3.2 step 4): the checks hold when the edit is made.
      if (msg.baseVersion < document.versions.structureVersion) return reject('stale', EDIT_TEXT.stale, undefined, true);
      const plan = planEdit(model, msg.intent);
      if ('noop' in plan) {
        session.post({ type: 'editResult', editId: msg.editId, accepted: true, version: document.versions.version, ...editDone(msg.intent) });
        return true;
      }
      if ('invalid' in plan) return reject('invalid', plan.invalid);
      if ('blocked' in plan) {
        return reject('blocked', plan.blocked.map((b) => b.message).join(' '), plan.blocked.flatMap((b) => b.where));
      }
      const tooLarge = editGrowsTooLarge(model, plan) ?? document.editBytesTooLarge(plan); // cells grown past the open-time rule; unpacked bytes (B1)
      if (tooLarge) return reject('blocked', tooLarge);
      if (plan.confirm) return await this.confirmAndCommit(document, session, msg, model, plan, reject);
      return await this.commitSheetEdit(document, session, msg, model, plan, reject);
    } catch (err) {
      logError(`[sheet] Edit ${msg.editId} of ${document.fileName} failed`, err);
      return reject('internal', EDIT_TEXT.internal);
    }
  }

  /**
   * (S4) A merge that removes values, a sheet delete: asks first, still in the document's queue (contract §3.6). Cancel
   * changes nothing. The question is an await: the gate is checked again, and the plan is used only if nothing changed.
   */
  private async confirmAndCommit(
    document: SheetDocument,
    session: ViewerSession,
    msg: MessageOf<'edit'>,
    model: WorkbookModel,
    plan: Edit,
    reject: (code: EditRejectCode, reason: string, where?: string[], refresh?: boolean) => false,
  ): Promise<boolean> {
    const version = document.versions.version;
    if (!(await confirmSheetEdit(model, plan))) return reject('blocked', EDIT_CANCELLED_TEXT);
    const gate = await checkEditable('xlsx', document.uri, document.gateState);
    if (!gate.ok) return reject(gate.code, gate.reason);
    // No await from here to the commit. Edits, undo and reloads run in this queue, so the model can only be the same.
    if (document.model !== model || document.versions.version !== version) return reject('stale', EDIT_TEXT.stale, undefined, true);
    return this.commitSheetEdit(document, session, msg, model, plan, reject);
  }

  /** Applies and records a planned edit without a pause, then calculates (still in the document's queue), then answers. */
  private async commitSheetEdit(
    document: SheetDocument,
    session: ViewerSession,
    msg: MessageOf<'edit'>,
    model: WorkbookModel,
    plan: Edit,
    reject: (code: EditRejectCode, reason: string, where?: string[], refresh?: boolean) => false,
  ): Promise<boolean> {
    let change: SheetChange;
    try {
      change = sheetChangeOf(plan.kind, applyEdit(model, plan)); // validates before its first change: a throw leaves the display as it was
    } catch (err) {
      logError(`[sheet] The display could not apply edit ${msg.editId} of ${document.fileName}`, err);
      return reject('internal', EDIT_TEXT.internal);
    }
    try {
      const expect = displayExpectations(model, plan);
      sheetEditHooks.afterApply?.(plan);
      document.commit({
        label: plan.label,
        structural: plan.structural,
        after: { ops: plan.after.ops, expect },
        apply: () => sheetChangeOf(plan.kind, applyEdit(model, plan)),
        invert: () => sheetChangeOf(plan.kind, invertEdit(model, plan)),
      });
    } catch (err) {
      // Not journaled (poisoned, or the file cannot be edited safely): take the display change back.
      try {
        invertEdit(model, plan);
      } catch (rollback) {
        document.poison(rollback);
      }
      logError(`[sheet] Edit ${msg.editId} of ${document.fileName} was not recorded`, err);
      return reject('blocked', errorMessageOf(err));
    }
    const { version } = document.versions;
    const failed = await this.recalculate(document, model, plan, change);
    if (change.invalidate) {
      // (S4) Cells or sheets moved: the sender too drops its rows and reads the new meta (contract §5.1).
      // Its own invalidate names the edit, so what the user typed meanwhile is kept.
      session.post({ type: 'editResult', editId: msg.editId, accepted: true, version, ...replacedCells(plan), ...editDone(msg.intent, plan) });
      this.broadcastInvalidate(document, model, version, { session, editId: msg.editId });
    } else {
      const rows = rowsPatchOf(model, change);
      session.post({ type: 'editResult', editId: msg.editId, accepted: true, version, ...rows, ...editDone(msg.intent, plan) });
      this.broadcastChange(document, change, version, session, rows);
    }
    this.postRecalcEnd(document, failed);
    return true;
  }

  /** Documents whose panels were told that a calculation runs. */
  private readonly calculating = new WeakSet<SheetDocument>();

  /**
   * (0.2.5) Calculates the formulas an applied and recorded edit changed; the results are part of its undo step. A failure
   * never loses the edit: the formulas are marked and the next edit calculates everything. Returns true when it failed.
   */
  private async recalculate(document: SheetDocument, model: WorkbookModel, plan: Edit, change: SheetChange): Promise<boolean> {
    if (!model.calc) return false;
    let next = performance.now() + RECALC_NOTICE_MS;
    const onProgress = (done: number, total: number): void => {
      if (document.isDisposed) throw new vscode.CancellationError(); // closed: nobody needs the results
      if (performance.now() < next) return;
      next = performance.now() + RECALC_NOTICE_MS;
      this.calculating.add(document);
      this.postToPanels(document, { type: 'recalcState', busy: true, done, total });
    };
    try {
      const wasOff = model.calc.off;
      Object.assign(change, await model.calc.recalculate(plan, { textBudget: document.resultTextBudget(), onProgress }));
      if (model.calc.off !== wasOff) getLog().info(`[sheet] ${document.fileName} is not calculated: ${model.calc.off}`);
      return model.calc.tooSlow && model.calc.off !== wasOff;
    } catch (err) {
      if (!document.isDisposed) logError(`[sheet] Could not calculate the formulas of ${document.fileName}; they are marked as not calculated`, err);
      Object.assign(change, model.calc.markAll(plan));
      return true;
    }
  }

  /** The end of a calculation, or of an undo / redo: sent when the panels saw it run, it failed, or what the status bar says changes. */
  private postRecalcEnd(document: SheetDocument, failed = false): void {
    const circular = document.model?.calc?.circular();
    const stopped = document.model?.calc?.tooSlow === true;
    if (!this.calculating.delete(document) && !failed && circular === document.circularShown && stopped === document.stoppedShown) return;
    document.circularShown = circular;
    document.stoppedShown = stopped;
    this.postToPanels(document, { type: 'recalcState', busy: false, ...(circular ? { circular } : {}), ...(stopped ? { stopped } : {}), ...(failed ? { failed } : {}) });
  }

  // ----- pictures and charts (0.2.5) -----

  /** What each panel has: the objects of the sheets it showed (as JSON) and the ids of the pictures it received. */
  private readonly panelDrawings = new WeakMap<ViewerSession, { sent: Map<SheetId, string>; media: Set<string>; model?: WorkbookModel }>();
  private readonly drawingTimers = new WeakMap<SheetDocument, ReturnType<typeof setTimeout>>();

  private drawingsOf(session: ViewerSession): { sent: Map<SheetId, string>; media: Set<string>; model?: WorkbookModel } {
    let has = this.panelDrawings.get(session);
    if (!has) this.panelDrawings.set(session, (has = { sent: new Map(), media: new Set() }));
    return has;
  }

  /** After a change of cells or objects: the panels get the objects that look different now (typing in a row waits a moment). */
  private refreshDrawings(document: SheetDocument): void {
    clearTimeout(this.drawingTimers.get(document));
    const timer = setTimeout(() => {
      for (const panel of document.panels) {
        const session = this.sessions.get(panel);
        if (session?.isReady && session.shown === 'content') void this.pushDrawings(document, session);
      }
    }, DRAWINGS_WAIT_MS);
    timer.unref?.();
    this.drawingTimers.set(document, timer);
  }

  /** Sends the objects of the sheets this panel showed, where they changed. */
  private async pushDrawings(document: SheetDocument, session: ViewerSession): Promise<void> {
    const model = document.model;
    if (!model) return;
    try {
      await document.ensureDrawings();
      const has = this.drawingsOf(session);
      if (has.model !== model) has.media.clear(); // the ids of inserted pictures start again after a reload
      has.model = model;
      for (const sheetId of [...has.sent.keys()]) {
        const items = model.drawingsOf(sheetId) ?? [];
        const groups = model.sparksOf(sheetId) ?? [];
        if (!items.length && !groups.length && has.sent.get(sheetId) === '[]') continue;
        // Each in its own request: many sparklines must not take the rows of the charts.
        for (const wanted of [chartRows(model, items), sparkRows(model, groups)]) {
          for (const [id, ranges] of wanted) {
            await model.ensureRows(id, ranges).catch((err: unknown) => {
              if (!(err instanceof LazyLimitError)) throw err; // too many rows: the chart shows the values stored in the file
            });
          }
        }
        const version = document.versions.version;
        const views = drawViews(model, sheetId);
        const sparks = sparkViews(model, sheetId);
        const json = JSON.stringify(sparks.length ? [views, sparks] : views);
        if (has.sent.get(sheetId) === json) continue;
        const images = model.getMeta().sheets.find((s) => s.id === sheetId)?.images ?? [];
        const media: Record<string, string | number> = {};
        for (const view of views) {
          const picture = view.src !== undefined && !has.media.has(view.src) && !(view.src in media) && items.find((it) => it.key === view.key)?.picture;
          const uri = picture && (await document.pictureUri(picture));
          if (!uri) continue;
          const same = images.findIndex((x) => x.src === uri);
          media[picture.id] = same >= 0 ? same : uri;
        }
        if (document.isDisposed || document.model !== model || this.drawingsOf(session) !== has) return;
        if (document.versions.version !== version) return this.refreshDrawings(document); // an edit came in between
        for (const id of Object.keys(media)) has.media.add(id);
        has.sent.set(sheetId, json);
        session.post({ type: 'drawings', sheetId, version, items: views, ...(sparks.length ? { sparks } : {}), ...(Object.keys(media).length ? { media } : {}) });
      }
    } catch (err) {
      logError(`[sheet] Could not show the pictures and charts of ${document.fileName}`, err);
    }
  }

  private postToPanels(document: SheetDocument, msg: HostMessage): void {
    for (const panel of document.panels) {
      const session = this.sessions.get(panel);
      if (session?.isReady && session.shown === 'content') session.post(msg);
    }
  }

  /** (S4) `invalidate {meta, version}` to every panel of the document (structural edits, their undo / redo); `own`: the panel that made the edit. */
  private broadcastInvalidate(document: SheetDocument, model: WorkbookModel, version: number, own?: { session: ViewerSession; editId: number }): void {
    this.refreshDrawings(document);
    try {
      model.listsAfterEdit(null); // Replace All changes cells of any sheet, without their rows
    } catch (err) {
      logError('[sheet] Could not read the lists an edit changed', err);
    }
    let meta: WorkbookMeta;
    try {
      meta = model.getMeta();
    } catch (err) {
      logError(`[sheet] Could not read the sheets of ${document.fileName}`, err);
      return;
    }
    for (const panel of document.panels) {
      const other = this.sessions.get(panel);
      if (!other || !other.isReady || other.shown !== 'content') continue;
      xlsxPanelFilters.delete(other); // the webview drops its filters on this message
      other.post({ type: 'invalidate', meta, version, ...(own?.session === other ? { editId: own.editId } : {}) });
    }
  }

  /** A `patch` to every panel of the document except `except` (the sender, who got an editResult). */
  private broadcastChange(document: SheetDocument, change: RowsChange, version: number, except: ViewerSession | undefined, known?: ReturnType<typeof rowsPatchOf>): void {
    const model = document.model;
    if (!model) return;
    if ((change as SheetChange).invalidate) return this.broadcastInvalidate(document, model, version);
    this.refreshDrawings(document);
    let rows: ReturnType<typeof rowsPatchOf>;
    try {
      rows = known ?? rowsPatchOf(model, change);
    } catch (err) {
      logError(`[sheet] Could not read the changed rows of ${document.fileName}`, err);
      rows = {};
    }
    for (const panel of document.panels) {
      const other = this.sessions.get(panel);
      if (!other || other === except || !other.isReady || other.shown !== 'content') continue;
      other.post({ type: 'patch', version, patches: rows.patches ?? [], ...(rows.stale ? { stale: rows.stale } : {}), ...(rows.sheets ? { sheets: rows.sheets } : {}) });
    }
  }

  /** Documents whose "Edit anyway" question is open now. */
  private readonly askingEditAnyway = new WeakSet<SheetDocument>();

  /** "Edit anyway" (lossy workbook): the host asks itself; the message is never consent (contract §4.7). */
  private async onEditAnyway(document: SheetDocument): Promise<void> {
    await document.loading;
    if (!document.canAcceptLossy) {
      getLog().info(`[sheet] "Edit anyway" for ${document.fileName} ignored: nothing to accept`);
      for (const panel of document.panels) void this.gates.get(panel)?.doc.refresh();
      return;
    }
    // One question at a time per document: a repeated message while it is open is ignored.
    if (this.askingEditAnyway.has(document)) return;
    const features = [...document.lossyFeatures];
    const info = lossyEditAnyway(features);
    this.askingEditAnyway.add(document);
    let answer: string | undefined;
    try {
      answer = await ask(
        'editAnyway',
        info.title,
        { modal: true, detail: `${info.details.join('\n')}\n\nDo you want to edit this file anyway?` },
        'Edit anyway',
      );
    } finally {
      this.askingEditAnyway.delete(document);
    }
    if (answer !== 'Edit anyway') return;
    await document.queue.run(() => {
      // The file may have been reloaded meanwhile: accept only what was asked about.
      if (!document.canAcceptLossy || !sameList(features, document.lossyFeatures)) return;
      getLog().info(`[sheet] "Edit anyway" accepted for ${document.fileName} (this session)`);
      document.acceptLossy();
    });
  }

  /** `command` (Ctrl+Z / Ctrl+Y / Ctrl+S held back while an edit was in flight, D-067): runs behind the queued edits. */
  private async onCommand(document: SheetDocument, msg: MessageOf<'command'>): Promise<void> {
    await document.queue.run(() => undefined); // every edit queued before the command is done
    await this.runVsCodeCommand(document, msg.id);
  }

  /** VS Code's own undo / redo / save of the active editor (the closures run in the queue themselves: never call this inside it). */
  private runVsCodeCommand(document: SheetDocument, id: 'undo' | 'redo' | 'save'): Promise<void> {
    return runEditorCommand(document, VIEW_TYPES.sheet, 'sheet', id);
  }

  private async sendInit(document: SheetDocument, session: ViewerSession): Promise<void> {
    xlsxPanelFilters.delete(session); // a new view starts without filters
    this.panelDrawings.delete(session);
    const model = document.model;
    if (!model) {
      // SheetDocument.load logged the failure once; every panel and every 'ready' only shows it.
      session.postError(`Could not open "${document.fileName}"`, document.loadError, true);
      return;
    }
    try {
      const panel = [...document.panels].find((p) => this.sessions.get(p) === session);
      const editState = panel ? await this.editStateFor(document, panel) : viewOnlyEditState();
      session.post({
        type: 'init',
        kind: 'sheet',
        fileName: document.fileName,
        meta: model.getMeta(),
        readOnly: !editState.editable,
        banner: document.tooLargeBanner ?? lossyBanner(document.lossyFeatures),
        version: document.versions.version,
        editState,
        ...(this.memory?.get<unknown>(WHITE_PAGE_KEY) === true ? { whitePage: true } : {}),
      });
      if (document.circularShown || document.stoppedShown) session.post({ type: 'recalcState', busy: false, circular: document.circularShown, ...(document.stoppedShown ? { stopped: true } : {}) });
    } catch (err) {
      session.postError(`Could not open "${document.fileName}"`, err);
    }
  }

  /** After a revert or a change on disk: every panel of the document shows the reloaded workbook. */
  private refreshPanels(document: SheetDocument): void {
    this.postRecalcEnd(document); // a circular reference of the edits that are gone
    this.refreshDrawings(document);
    for (const panel of document.panels) {
      const session = this.sessions.get(panel);
      if (session) void this.refreshAfterReload(document, session);
    }
  }

  /**
   * Grids get 'invalidate' with the new meta (sheet, selection and scroll are kept) and the reloaded file's banner;
   * error views get a fresh init.
   */
  private async refreshAfterReload(document: SheetDocument, session: ViewerSession): Promise<void> {
    if (!session.isReady) return; // the pending 'ready' will send init from the reloaded workbook
    const model = document.model;
    if (!model || session.shown !== 'content') {
      await this.sendInit(document, session);
      return;
    }
    try {
      const panel = [...document.panels].find((p) => this.sessions.get(p) === session);
      const editState = panel ? await this.editStateFor(document, panel) : viewOnlyEditState();
      session.post({
        type: 'invalidate',
        meta: model.getMeta(),
        banner: document.tooLargeBanner ?? lossyBanner(document.lossyFeatures) ?? null,
        version: document.versions.version,
        editState,
      });
    } catch (err) {
      session.postError(`Could not reload "${document.fileName}"`, err);
    }
  }

  // ----- Replace All in slices (0.2.2 S4 part B) -----

  /**
   * Replace All: planned in short slices (replaceAllSteps) inside the document queue, so a big scope does not block the
   * host; no edit, undo or reload runs meanwhile (they wait in the queue). Then the same checks and commit as applySheetEdit.
   */
  private async applySheetReplaceAll(document: SheetDocument, session: ViewerSession, msg: MessageOf<'edit'>): Promise<boolean> {
    const reject = (code: EditRejectCode, reason: string, where?: string[], refresh = false): false =>
      this.rejectSheetEdit(document, session, msg, code, reason, where, refresh);
    try {
      const model = document.model;
      if (!model || msg.intent.kind !== 'replaceAll') return reject('internal', EDIT_TEXT.internal);
      await document.lazyScan();
      await document.ensureStructureFacts();
      if (msg.baseVersion < document.versions.structureVersion) return reject('stale', EDIT_TEXT.stale, undefined, true);
      // A filter sent before this edit counts. Never wait for it here: it can wait for a reload that waits for this queue job.
      if (filterPendingIn(session, msg.intent.query.scope)) return reject('blocked', XLSX_READ_TEXT.replaceFilterPending);
      if (panelFiltersScope(document, session, msg.intent.query.scope)) return reject('blocked', XLSX_READ_TEXT.replaceFiltered);
      const version = document.versions.version;
      const steps = replaceAllSteps(model, msg.intent);
      const found = xlsxFindPattern(msg.intent.query);
      // Only a pattern can be slow (a finite maxCell).
      const deadline = 'maxCell' in found && found.maxCell < Infinity ? Date.now() + xlsxFindTuning.replaceBudgetMs : Infinity;
      let plan: PlanResult;
      let sliceStart = performance.now();
      for (;;) {
        const step = steps.next();
        if (step.done) {
          plan = step.value;
          break;
        }
        if (performance.now() - sliceStart >= xlsxFindTuning.sliceMs) {
          if (Date.now() > deadline) return reject('blocked', XLSX_READ_TEXT.replaceStopped);
          sheetReplaceHooks.onSlice?.();
          await yieldToHost();
          sliceStart = performance.now();
        }
      }
      const gate = await checkEditable('xlsx', document.uri, document.gateState);
      if (!gate.ok) {
        for (const panel of document.panels) void this.gates.get(panel)?.doc.refresh();
        return reject(gate.code, gate.reason);
      }
      // No await from here to the end of the commit. The queue keeps every other change out; this proves it.
      if (document.model !== model || document.versions.version !== version) return reject('stale', EDIT_TEXT.stale, undefined, true);
      if ('noop' in plan) {
        session.post({ type: 'editResult', editId: msg.editId, accepted: true, version: document.versions.version, replaced: 0 });
        return true;
      }
      if ('invalid' in plan) return reject('invalid', plan.invalid);
      if ('blocked' in plan) return reject('blocked', plan.blocked.map((b) => b.message).join(' '), plan.blocked.flatMap((b) => b.where));
      const tooLarge = editGrowsTooLarge(model, plan) ?? document.editBytesTooLarge(plan);
      if (tooLarge) return reject('blocked', tooLarge);
      return await this.commitSheetEdit(document, session, msg, model, plan, reject);
    } catch (err) {
      logError(`[sheet] Replace All ${msg.editId} of ${document.fileName} failed`, err);
      return reject('internal', EDIT_TEXT.internal);
    }
  }
}

// ===== TEXT (CSV / MARKDOWN) =====

/** Re-parse / re-render delay after the TextDocument changes. */
const TEXT_DEBOUNCE_MS = 150;

/** Save as HTML: the page's answer, and all pictures together (characters). */
const MD_EXPORT_MAX_CHARS = 64 * 1024 * 1024;
const MD_EXPORT_TIMEOUT_MS = 120_000;

/** Extensions whose relative references in markdown are loaded through the webview (images, media). */
const MARKDOWN_MEDIA_EXTENSIONS: ReadonlySet<string> = new Set([
  '.png', '.jpg', '.jpeg', '.jpe', '.jfif', '.gif', '.svg', '.webp', '.bmp', '.ico', '.avif', '.apng', '.tif', '.tiff',
  '.mp4', '.webm', '.ogg', '.ogv', '.mp3', '.wav', '.m4a', '.mov', '.vtt',
]);

/** Content changes of one TextDocument (dirty-flag-only events, e.g. after save, are skipped). */
function onTextDocumentChanged(document: vscode.TextDocument, listener: () => void): vscode.Disposable {
  const key = document.uri.toString();
  return vscode.workspace.onDidChangeTextDocument((e) => {
    if (e.contentChanges.length > 0 && e.document.uri.toString() === key) listener();
  });
}

function textKindFor(uri: vscode.Uri, fallback: 'csv' | 'markdown'): 'csv' | 'markdown' {
  const kind = viewKindForUri(uri);
  return kind === 'csv' || kind === 'markdown' ? kind : fallback;
}

/**
 * Serves `.csv`/`.tsv`/`.psv`/`.ssv` (kind 'csv') and `.md` (kind 'markdown') files; the kind follows the file
 * extension, with the kind this instance was registered for as fallback. The TextDocument stays the source of truth.
 */
export class TextViewerProvider implements vscode.CustomTextEditorProvider {
  /** (0.2.1) The message about an old fileStudio.markdown.defaultMode value was shown (once per session). */
  private oldModeOffered = false;

  constructor(
    private readonly extensionUri: vscode.Uri,
    private readonly defaultKind: 'csv' | 'markdown',
    memory?: vscode.Memento,
  ) {
    if (memory) mdMemory = memory;
  }

  resolveCustomTextEditor(
    document: vscode.TextDocument,
    panel: vscode.WebviewPanel,
    _token: vscode.CancellationToken,
  ): void {
    const kind = textKindFor(document.uri, this.defaultKind);
    const roots =
      kind === 'markdown' ? markdownResourceRoots(this.extensionUri, document.uri) : baseResourceRoots(this.extensionUri);
    panel.webview.options = webviewOptions(roots);
    panel.webview.html = getHtml(panel.webview, this.extensionUri, kind, fileNameOf(document.uri));
    if (kind === 'csv') new CsvView(document, panel);
    else {
      new MarkdownView(document, panel, this.extensionUri);
      if (!this.oldModeOffered) this.oldModeOffered = offerMarkdownModeUpdate(document.uri);
    }
  }
}

// ----- text files VS Code does not pass to a custom text editor -----

/**
 * VS Code passes a text document to extensions only up to 50 MB of text (TextModel._MODEL_SYNC_LIMIT, in UTF-16 code
 * units). On a larger file a custom text editor is never resolved and VS Code shows "The editor could not be opened
 * due to an unexpected error". UTF-8 needs at least one byte per code unit, so smaller files are always synced.
 */
const EXTENSION_SYNC_LIMIT = 50 * 1024 * 1024;

/**
 * Replaces FileStudio tabs (CSV/TSV/PSV/SSV/Markdown) whose file VS Code cannot give the extension as a text document
 * with VS Code's text editor, and says why: files over the 50 MB extension limit, and files VS Code considers binary
 * (a NUL byte near the start, e.g. a workbook saved as .csv). Our tab would only show VS Code's "The editor could not
 * be opened due to an unexpected error"; the text editor explains the file and offers "Open Anyway". Also checks the
 * tabs already open at activation (opening such a tab is what activates us).
 */
export function watchUnreadableTextTabs(): vscode.Disposable {
  /** Files being checked -> whether another event for them came meanwhile (a click: "opened", then "changed" active). */
  const checking = new Map<string, boolean>();
  const check = (tab: vscode.Tab): void => {
    const input = tab.input;
    if (!(input instanceof vscode.TabInputCustom)) return;
    if (input.viewType !== VIEW_TYPES.csv && input.viewType !== VIEW_TYPES.markdown) return;
    const key = input.uri.toString();
    if (checking.has(key)) {
      checking.set(key, true);
      return;
    }
    checking.set(key, false);
    void reopenIfUnreadable(input.uri, tab).finally(() => {
      const again = checking.get(key);
      checking.delete(key);
      if (again && tab.group.tabs.includes(tab)) check(tab);
    });
  };
  for (const group of vscode.window.tabGroups.all) for (const tab of group.tabs) check(tab);
  return vscode.window.tabGroups.onDidChangeTabs((e) => {
    for (const tab of [...e.opened, ...e.changed]) check(tab);
  });
}

/** VS Code's reason from an openTextDocument failure ("cannot open <uri>. Detail: <reason>"). */
function openFailureReason(err: unknown): string {
  const message = errorMessageOf(err);
  return /\bDetail: (.+)$/s.exec(message)?.[1].trim() || message;
}

async function reopenIfUnreadable(uri: vscode.Uri, tab: vscode.Tab): Promise<void> {
  const key = uri.toString();
  if (vscode.workspace.textDocuments.some((d) => d.uri.toString() === key)) return; // synced: our editor works
  const stamp = await diskStampOf(uri);
  if (!stamp) return;
  const tooLarge = stamp.size > EXTENSION_SYNC_LIMIT;
  // VS Code resolves only the editor a group shows, so only that tab is probed (again when a tab becomes active);
  // a tab of a file over the size limit always is. Tab properties are live: read after the await.
  if (!tooLarge && !tab.isActive) return;
  const size = `${(stamp.size / (1024 * 1024)).toFixed(1)} MB`;
  let reason: string;
  try {
    // Throws exactly when the custom editor cannot work: "Files above 50MB cannot be synchronized with extensions",
    // "File seems to be binary and cannot be opened as text".
    await vscode.workspace.openTextDocument(uri);
    return; // a text document (also: over 50 MB on disk, but fewer than 50 M characters once decoded)
  } catch (err) {
    reason = openFailureReason(err);
    getLog().warn(`${uri.toString(true)} (${size}) cannot be shown by FileStudio: ${errorMessageOf(err)}`);
  }
  // Not reopenAsText: focusing this tab asks VS Code to open the custom editor again, which fails with a modal
  // "Unable to open" dialog. The tab has no unsaved changes (its document never reached us), so closing it is safe.
  const column = tab.group.viewColumn;
  await vscode.commands.executeCommand('vscode.openWith', uri, 'default', column);
  const stale = tabGroupFor(column).tabs.filter((t) => isTextViewerTab(t, uri));
  if (stale.length > 0) {
    try {
      await vscode.window.tabGroups.close(stale, true);
    } catch (err) {
      logError(`Could not close the FileStudio tab of ${uri.toString(true)}`, err);
    }
  }
  void vscode.window.showWarningMessage(
    tooLarge
      ? `"${fileNameOf(uri)}" (${size}) is too large for FileStudio: VS Code passes text files of up to 50 MB to ` +
          'extensions. It was opened in the text editor instead.'
      : `FileStudio cannot show "${fileNameOf(uri)}": VS Code does not open it as text (${reason}). It was opened ` +
          'in the text editor instead.',
  );
}

// ----- csv / tsv / psv / ssv -----

/** Delimited-text format of a file, by extension (any other file served as kind 'csv' is read as CSV). */
function delimitedFormatOf(uri: vscode.Uri): DelimitedFormat {
  switch (extensionOf(uri)) {
    case '.tsv':
      return 'tsv';
    case '.psv':
      return 'psv';
    case '.ssv':
      return 'ssv';
    default:
      return 'csv';
  }
}

/**
 * Parses delimited text: TSV on tabs, PSV on '|', SSV on ';' or on runs of spaces (whichever detectSsvDelimiter finds
 * in the text, so an edit can switch it), CSV on the delimiter the parser detects. A `chosen` delimiter (Change
 * Delimiter) wins over all of these.
 */
function parseDelimited(text: string, format: DelimitedFormat, chosen?: string): CsvModel {
  // forView: the view never writes the text back, so the parser skips what only saving needs
  if (chosen !== undefined) {
    return parseCsv(text, chosen === ' ' ? { delimiter: ' ', collapseSpaces: true, forView: true } : { delimiter: chosen, forView: true });
  }
  switch (format) {
    case 'tsv':
      return parseCsv(text, { delimiter: '\t', forView: true });
    case 'psv':
      return parseCsv(text, { delimiter: '|', forView: true });
    case 'ssv':
      return detectSsvDelimiter(text) === ';'
        ? parseCsv(text, { delimiter: ';', forView: true })
        : parseCsv(text, { delimiter: ' ', collapseSpaces: true, forView: true });
    default:
      return parseCsv(text, { forView: true });
  }
}

/** Delimiters chosen with `fileStudio.changeDelimiter`, by document URI, for this session (none = detect / by format). */
const chosenDelimiters = new Map<string, string>();
/** CsvViews to re-parse when a delimiter is chosen (called with the document URI string). */
const chosenDelimiterListeners = new Set<(key: string) => void>();

const DELIMITER_CHOICES: readonly { label: string; description: string; delimiter: string | undefined }[] = [
  { label: 'Detect automatically', description: 'by file type and content', delimiter: undefined },
  { label: 'Comma', description: ',', delimiter: ',' },
  { label: 'Semicolon', description: ';', delimiter: ';' },
  { label: 'Tab', description: '\\t', delimiter: '\t' },
  { label: 'Pipe', description: '|', delimiter: '|' },
  { label: 'Spaces', description: 'runs of spaces', delimiter: ' ' },
];

/**
 * `fileStudio.changeDelimiter`: a quick pick of delimiters; every FileStudio view of the file re-parses with the
 * choice. It lasts until VS Code is closed; the file itself is not changed.
 */
export async function changeDelimiter(uri: vscode.Uri): Promise<void> {
  const key = uri.toString();
  const current = chosenDelimiters.get(key);
  const pick = await vscode.window.showQuickPick(
    DELIMITER_CHOICES.map((choice) => ({
      ...choice,
      detail: choice.delimiter === current ? 'Current choice' : undefined,
    })),
    { placeHolder: `Split the columns of "${fileNameOf(uri)}" on` },
  );
  if (!pick || pick.delimiter === current) return;
  if (pick.delimiter === undefined) chosenDelimiters.delete(key);
  else chosenDelimiters.set(key, pick.delimiter);
  for (const listener of chosenDelimiterListeners) listener(key);
}

// ----- CSV DOCUMENT STATE (v0.2.0, P3; contract §8) -----

/** The edit kinds a delimited-text document supports (contract §8.2). The grid offers exactly these. */
const CSV_EDIT_KINDS: EditKind[] = ['setCells', 'clear', 'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'fill', 'moveCells', 'csvTool'];
/** A `findResult` lists at most this many matches (`truncated` says there were more). */
const CSV_FIND_MAX_MATCHES = 10_000;
/** Find stops after this long and answers with the matches found so far (contract §8.4). */
const CSV_FIND_BUDGET_MS = 2000;
/** A value edit is a "light" edit (patches, no full re-index) up to this many edits and changed records. */
const CSV_LIGHT_MAX_EDITS = 2000;
const CSV_PATCH_MAX_RECORDS = 5000;
const CSV_LIGHT_MAX_CHARS = 2_000_000;

/** Fidelity check state of one document (SHARED: EDIT GATE `checkTextFidelity`, contract §8.6). */
interface CsvFidelityState {
  /** True until the check has finished: the gate refuses every edit (`fidelity`, D-072). */
  pending: boolean;
  result?: TextFidelity;
  /** "Edit anyway" was chosen for the result in `result` (per document session). */
  accepted: boolean;
}

/** Index of the record that contains offset `x` (the last record that starts at or before it); -1 before the first. */
function csvRecordAtOffset(idx: CsvIndex, x: number): number {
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

/** `text` with the sorted, non-overlapping `edits` (offsets of `text`) applied. */
function spliceCsvText(text: string, edits: readonly CsvTextEdit[]): string {
  const parts: string[] = [];
  let at = 0;
  for (const e of edits) {
    parts.push(text.slice(at, e.start), e.text);
    at = e.end;
  }
  parts.push(text.slice(at));
  return parts.join('');
}

/** (0.2.5) The status text of a finished csvTool. `changed` = it wrote something; `removed` = how many rows are gone. */
function csvToolDoneText(op: CsvToolOp, changed: boolean, removed = 0): string {
  const n = (count: number, word: string): string => `${count.toLocaleString('en-US')} ${word}${count === 1 ? '' : 's'}`;
  switch (op.t) {
    case 'dupRows':
      return `Duplicated ${n(op.count, 'row')}.`;
    case 'dupCols':
      return `Duplicated ${n(op.count, 'column')}.`;
    case 'moveRows':
      return `Moved ${n(op.count, 'row')} ${op.to < op.at ? 'up' : 'down'}.`;
    case 'moveCols':
      return `Moved ${n(op.count, 'column')} ${op.to < op.at ? 'left' : 'right'}.`;
    case 'dedupe':
      return changed ? `Removed ${n(removed, 'duplicate row')}.` : 'There are no duplicate rows.';
    case 'number':
      return changed ? 'Numbered the rows in a new first column.' : 'There are no rows to number.';
    case 'text':
      if (op.how === 'fill') return changed ? 'Filled the empty cells.' : op.value === undefined ? 'No empty cell of the selection has a value above it. Row 1 is not copied down.' : 'There are no empty cells in the selection.';
      if (!changed) return op.how === 'trim' ? 'There are no spaces to remove in the selected cells.' : 'The selected cells are in this case already.';
      return op.how === 'trim' ? 'Removed the spaces at the start and end of the selected cells.' : `Changed the selected cells to ${op.how === 'upper' ? 'upper' : 'lower'} case.`;
    case 'sort':
      return changed ? `Sorted by ${n(op.keys.length, 'column')}.${op.header ? ' Row 1 stays on top.' : ''}` : 'The rows are in this order already.';
    case 'splitCol':
      return changed ? 'Split the column.' : 'No cell of this column has this separator. Nothing was changed.';
    case 'joinCols':
      return changed ? `Joined ${n(op.count, 'column')}.` : 'There is nothing to join in these columns.';
  }
}

/** True when two decoded records have the same fields. */
function sameCsvRecord(a: readonly string[], b: readonly string[]): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

/**
 * One open delimited-text document, shared by all its CsvView panels (contract §8.1). The TextDocument stays the
 * source of truth: every edit is planned as minimal text edits (planCsvEdit), applied with ONE workspace.applyEdit
 * (= one VS Code undo step) and then followed by a patch of the changed rows. The delimiter is pinned at the first
 * parse (only Change Delimiter re-pins it). `version` counts every content change; the webview must send the version
 * it saw, and a different one is `stale` (strict rule, SPEC B). Our own change comes back as a document event with
 * `expectVersion`; every other change is external (re-index, `invalidate`).
 */
class CsvDocState {
  readonly queue = new SerialQueue();
  readonly views = new Set<CsvView>();
  readonly format: DelimitedFormat;
  /** The pinned delimiter (' ' = runs of spaces); '' before the first parse. */
  delimiter = '';
  /** The pin came from detection on a file with no real columns yet (empty, one column): a text change detects again. */
  private repinOnChange = false;
  collapse = false;
  /** Host version of the document: +1 on every content change (own edit, undo/redo, external change, Change Delimiter). */
  version = 1;
  model: CsvGridModel | undefined;
  parseError: unknown;
  fidelity: CsvFidelityState = { pending: true, accepted: false };
  /** The document's edit-gate entry (set by the first panel). */
  gate: EditGateDoc | undefined;
  readonly gateSpec: EditGateDocSpec;
  private index: CsvIndex | undefined;
  private policy: CsvQuotePolicy | undefined;
  /** The document text at `textVersion` (the cache is dropped by every change that is not ours). */
  private text: string | undefined;
  private textVersion = -1;
  /** The index / model must be rebuilt from the document (it changed in a way we did not apply ourselves). */
  private dirty = true;
  private indexProblem: string | undefined;
  private expectVersion: number | undefined;
  private echoed = false;
  /** A change that is not ours came; if the document is clean when it settles, the file was reloaded (check again). */
  private reloadSuspected = false;
  private checkSeq = 0;
  private disposed = false;
  private readonly key: string;
  private readonly notify: Debounced;
  private readonly subscriptions: vscode.Disposable[] = [];

  private static readonly states = new Map<string, CsvDocState>();

  static acquire(document: vscode.TextDocument): CsvDocState {
    const key = document.uri.toString();
    let state = CsvDocState.states.get(key);
    if (!state || state.document !== document || state.disposed) {
      state = new CsvDocState(document);
      CsvDocState.states.set(key, state);
    }
    return state;
  }

  private constructor(readonly document: vscode.TextDocument) {
    this.key = document.uri.toString();
    this.format = delimitedFormatOf(document.uri);
    this.gateSpec = {
      format: 'csv',
      uri: document.uri,
      computeEditState: () => this.computeEditState(),
      version: () => this.version,
      dirty: () => document.isDirty,
    };
    this.notify = debounce(() => this.refreshViews(), TEXT_DEBOUNCE_MS);
    this.subscriptions.push(this.notify, vscode.workspace.onDidChangeTextDocument((e) => this.onDocumentChanged(e)));
    // "Change Delimiter" for this file: pin the delimiter again (in the queue, so no edit runs half-way).
    const onChosen = (key: string): void => {
      if (key === this.key) void this.queue.run(() => this.repin()).catch((err: unknown) => logError(`[csv] Change Delimiter failed for ${this.key}`, err));
    };
    chosenDelimiterListeners.add(onChosen);
    this.subscriptions.push({ dispose: () => chosenDelimiterListeners.delete(onChosen) });
    // Parse right after the HTML is handed over, so the model is usually ready when the webview asks for it.
    const initialParse = setTimeout(() => this.ensureIndexed(), 0);
    this.subscriptions.push({ dispose: () => clearTimeout(initialParse) });
    this.startFidelityCheck();
  }

  release(view: CsvView): void {
    this.views.delete(view);
    if (this.views.size > 0) return;
    this.disposed = true;
    if (CsvDocState.states.get(this.key) === this) CsvDocState.states.delete(this.key);
    for (const subscription of this.subscriptions.splice(0)) subscription.dispose();
  }

  // ----- text, index and model -----

  private readText(): string {
    if (this.text === undefined || this.textVersion !== this.document.version) {
      this.text = this.document.getText();
      this.textVersion = this.document.version;
    }
    return this.text;
  }

  private quotePolicy(text: string, index: CsvIndex): CsvQuotePolicy {
    return (this.policy ??= csvQuotePolicy(text, index));
  }

  /** Installs `csv` (parsed from `text`) as the model and builds the index for it. */
  private install(text: string, csv: CsvModel): void {
    const model = new CsvGridModel(csv, fileNameOf(this.document.uri));
    model.getMeta().sheets[0].id = 'csv';
    const index = indexCsv(text, this.delimiter, this.collapse);
    this.indexProblem = undefined;
    if (index.count !== csv.rows.length) {
      // The index and the grid model must agree on the records; if they ever do not, nothing is edited.
      this.indexProblem = 'FileStudio could not read this file safely enough to edit it.';
      getLog().error(`[csv] Index (${index.count} records) and grid (${csv.rows.length} rows) disagree for ${this.key}`);
    }
    this.model = model;
    this.index = index;
    this.policy = undefined;
    this.parseError = undefined;
  }

  /** Parses the document again when it changed outside our own edits (synchronous; also covers the debounce gap). */
  ensureIndexed(): void {
    if (!this.dirty || this.disposed) return;
    this.dirty = false;
    const text = this.readText();
    try {
      const chosen = this.delimiter === '' ? chosenDelimiters.get(this.key) : this.delimiter;
      const csv = parseDelimited(text, this.format, chosen);
      if (this.delimiter === '') {
        this.delimiter = csv.delimiter; // pinned at the first parse (contract §8.1)
        this.repinOnChange = chosen === undefined && !csv.rows.slice(0, 50).some((r) => r.length > 1);
        this.collapse = csv.delimiter === ' ';
      }
      this.install(text, csv);
    } catch (err) {
      this.model = undefined;
      this.index = undefined;
      this.parseError = err ?? new Error('Unknown error');
      logError(`[csv] Could not parse ${this.document.uri.toString(true)}`, err);
    }
  }

  /** Why no edit can be made now (a hard block, contract §8.5), or undefined. */
  private blockMessage(): string | undefined {
    if (this.parseError !== undefined) return 'FileStudio could not read this file, so it cannot be edited.';
    if (this.indexProblem !== undefined) return this.indexProblem;
    const quote = this.index?.unclosedQuoteRecord ?? -1;
    if (quote >= 0) return `Row ${quote + 1} opens a quote that is never closed; editing could change the rest of the file.`;
    return undefined;
  }

  // ----- edit state -----

  private gateState(): DocGateState {
    const f = this.fidelity;
    return {
      fidelity: { pending: f.pending, ok: f.result?.ok ?? false, accepted: f.accepted, ...(f.result?.blocked === undefined ? {} : { blocked: f.result.blocked }) },
      block: this.blockMessage(),
    };
  }

  private async computeEditState(): Promise<EditState> {
    this.ensureIndexed();
    const gate = await checkEditable('csv', this.document.uri, this.gateState(), this.document);
    if (!gate.ok && gate.code === 'fidelity' && this.fidelity.pending) {
      return { editable: false, code: 'fidelity', reason: EDIT_TEXT.checking, kinds: [] };
    }
    const state = editStateOf(gate, CSV_EDIT_KINDS);
    const anyway = this.fidelity.result?.canEditAnyway;
    if (!gate.ok && gate.code === 'fidelity' && anyway) state.canEditAnyway = anyway;
    return state;
  }

  /** The edit state last computed (the init and every invalidate carry it). */
  currentEditState(): EditState {
    return this.gate?.state ?? viewOnlyEditState();
  }

  // ----- save-fidelity check (contract §8.6) -----

  /** Runs checkTextFidelity; until it finishes, the document is not editable (D-072). */
  private startFidelityCheck(): void {
    const seq = ++this.checkSeq;
    const previous = this.fidelity.result;
    this.fidelity = { ...this.fidelity, pending: true };
    void this.gate?.refresh();
    void (async () => {
      const delay = testApiEnabled ? Number(process.env.FILESTUDIO_TEST_FIDELITY_DELAY_MS) : 0;
      if (delay > 0) await new Promise((resolve) => setTimeout(resolve, delay));
      let result: TextFidelity;
      try {
        result = await checkTextFidelity(this.document);
      } catch (err) {
        logError(`[csv] Fidelity check failed for ${this.key}`, err);
        result = { ok: false, canEditAnyway: { title: EDIT_TEXT.fidelityTitle, details: [EDIT_TEXT.fidelityUnreadable] } };
      }
      if (seq !== this.checkSeq || this.disposed) return;
      // An earlier "Edit anyway" only holds for the same list of changes.
      const same =
        previous !== undefined &&
        previous.ok === result.ok &&
        previous.blocked === result.blocked &&
        JSON.stringify(previous.canEditAnyway) === JSON.stringify(result.canEditAnyway);
      this.fidelity = { pending: false, result, accepted: same && this.fidelity.accepted };
      getLog().info(
        `[csv] ${fileNameOf(this.document.uri)}: ${result.ok ? 'saving in VS Code keeps the file as it is' : (result.blocked ?? (result.canEditAnyway?.details.join(' ') ?? 'saving changes the file'))}`,
      );
      await this.gate?.refresh();
    })().catch((err: unknown) => logError(`[csv] Could not finish the fidelity check of ${this.key}`, err));
  }

  /** "Edit anyway" was clicked: the host asks itself; the click is never consent (contract §3.6). */
  async editAnyway(): Promise<void> {
    const f = this.fidelity;
    const offer = f.result?.canEditAnyway;
    if (f.pending || !offer || f.result?.blocked !== undefined || f.accepted) {
      getLog().info(`[csv] 'editAnyway' for ${this.key} ignored: nothing to accept`);
      return;
    }
    const answer = await ask('fidelity', offer.title, { modal: true, detail: offer.details.join('\n') }, 'Edit anyway');
    if (answer !== 'Edit anyway' || this.fidelity !== f) return;
    this.fidelity = { ...f, accepted: true };
    await this.gate?.refresh();
  }

  // ----- changes of the document -----

  private onDocumentChanged(e: vscode.TextDocumentChangeEvent): void {
    if (e.document.uri.toString() !== this.key || e.contentChanges.length === 0) return; // dirty-flag-only events are skipped
    if (this.expectVersion !== undefined && e.document.version === this.expectVersion && e.reason === undefined) {
      this.echoed = true; // our own edit (contract §8.2 echo rule); applied by the edit flow
      return;
    }
    this.externalChange();
    // A change that leaves the document clean is a reload from disk or a Revert: check the file again (D-072). The
    // dirty flag reaches the extension host a moment after the text, so it is read when the debounce fires.
    this.reloadSuspected = true;
  }

  /** Something other than our own edit changed the text: new version now, re-index when the debounce fires (or earlier, on demand). */
  private externalChange(): void {
    if (this.repinOnChange) {
      this.delimiter = ''; // the file had no columns when the delimiter was pinned: look again (0.2.0 did on every parse)
      this.repinOnChange = false;
    }
    this.version++;
    this.dirty = true;
    this.text = undefined;
    this.notify.schedule();
  }

  /** Debounced (150 ms): tell every panel. */
  private refreshViews(): void {
    if (this.disposed) return;
    if (![...this.views].some((v) => v.session.panel.visible)) {
      // every panel is hidden: no parse now (a big file would block the host while the user types in the text editor);
      // the panels mark themselves stale and the first one shown parses (CsvView.refresh -> shown)
      for (const view of [...this.views]) view.refresh(false);
      return;
    }
    this.shown();
    void this.gate?.refresh();
    for (const view of [...this.views]) view.refresh(false);
  }

  /** A panel is visible: parse what changed meanwhile and run the save-fidelity re-check a reload asked for. */
  shown(): void {
    this.ensureIndexed();
    if (this.reloadSuspected) {
      this.reloadSuspected = false;
      if (!this.document.isDirty) this.startFidelityCheck();
    }
  }

  /** Change Delimiter (in the queue): pin again, new version, new init; edits planned before are stale. */
  private repin(): void {
    this.delimiter = ''; // the next parse takes the chosen delimiter (or detects one)
    this.dirty = true;
    this.text = undefined;
    this.version++;
    this.ensureIndexed();
    void this.gate?.refresh();
    for (const view of [...this.views]) view.refresh(true);
  }

  // ----- edits (contract §8.2) -----

  edit(view: CsvView, msg: MessageOf<'edit'>): Promise<void> {
    return this.queue.run(() => this.runEdit(view, msg));
  }

  private async runEdit(view: CsvView, msg: MessageOf<'edit'>): Promise<void> {
    const document = this.document;
    this.ensureIndexed();
    // §3.2 steps 1-3: kill switch, read-only, document state.
    const gate = await checkEditable('csv', document.uri, this.gateState(), document);
    if (!gate.ok) {
      view.session.rejectEdit(msg.editId, gate.code, gate.reason);
      if (gate.code === 'disabled' || gate.code === 'readOnly') void this.gate?.refresh(); // the panels follow the setting
      return;
    }
    if (msg.intent.kind === 'csvTool' && msg.intent.op.t === 'dedupe' && !(await this.confirmDedupe(view, msg))) return;
    const heavy = this.wholeFileTitle(msg.intent);
    if (heavy === undefined) await this.planAndApply(view, msg);
    else await vscode.window.withProgress({ location: vscode.ProgressLocation.Window, title: heavy }, () => this.planAndApply(view, msg));
    if (msg.then === 'save' && view.lastAccepted === msg.editId) await this.save(`edit ${msg.editId}`);
  }

  /** (0.2.5) Says how many rows Remove duplicate rows deletes and asks. False = answered already (none, or cancelled). */
  private async confirmDedupe(view: CsvView, msg: MessageOf<'edit'>): Promise<boolean> {
    const index = this.index;
    if (!index || index.unclosedQuoteRecord >= 0 || msg.baseVersion !== this.version) return true; // planAndApply refuses it with the reason
    const count = csvDuplicateRows(this.readText(), index).length;
    if (count === 0) {
      view.accepted(msg.editId, this.version, [], csvToolDoneText({ t: 'dedupe' }, false));
      return false;
    }
    const rows = count === 1 ? '1 duplicate row' : `${count.toLocaleString('en-US')} duplicate rows`;
    const answer = await ask('dedupe', `Remove ${rows}?`, { modal: true, detail: 'A row is a duplicate when all its values are the same as in an earlier row. The first one stays. You can undo this.' }, 'Remove');
    if (answer === 'Remove') return true;
    view.accepted(msg.editId, this.version, [], 'Cancelled. Nothing was changed.');
    return false;
  }

  private async save(why: string): Promise<void> {
    try {
      await vscode.workspace.save(this.document.uri);
    } catch (err) {
      logError(`[csv] Could not save ${this.key} (${why})`, err);
    }
  }

  /** The progress title of a whole-file operation (sort, column insert / delete, Replace All, big writes), or undefined. */
  private wholeFileTitle(i: EditIntent): string | undefined {
    const n = (count: number): string => count.toLocaleString('en-US');
    const rows = this.index?.count ?? 0;
    switch (i.kind) {
      case 'sort':
        return `Sorting ${n(rows)} rows…`;
      case 'insertCols':
      case 'deleteCols':
        return `Updating ${n(rows)} rows…`;
      case 'replaceAll':
        return `Replacing in ${n(rows)} rows…`;
      case 'setCells':
        return i.cells.length > CSV_LIGHT_MAX_EDITS ? `Writing ${n(i.cells.length)} cells…` : undefined;
      case 'clear': {
        let area = 0;
        for (const r of i.ranges) area += (r.r1 - r.r0 + 1) * (r.c1 - r.c0 + 1);
        return area > CSV_LIGHT_MAX_EDITS ? `Clearing ${n(area)} cells…` : undefined;
      }
      case 'csvTool':
        return i.op.t === 'dupRows' || i.op.t === 'moveRows' ? undefined : `${i.op.t === 'sort' ? 'Sorting' : 'Updating'} ${n(rows)} rows…`;
      default:
        return undefined;
    }
  }

  /** The records an intent writes into, for the guard (at most ~2,000 of them; a sample for big ranges). */
  private targetRecords(i: EditIntent, count: number): number[] {
    const set = new Set<number>();
    const ranges = i.kind === 'clear' ? i.ranges : i.kind === 'csvTool' && i.op.t === 'text' ? i.op.ranges : undefined;
    if (i.kind === 'setCells') {
      for (const [r] of i.cells) if (r < count) set.add(r);
    } else if (ranges) {
      for (const range of ranges) {
        for (let r = range.r0; r <= Math.min(range.r1, count - 1) && set.size < CSV_LIGHT_MAX_EDITS; r++) set.add(r);
        if (range.r1 >= count - 1 && count > 0) set.add(count - 1);
      }
    } else if (count > 0) {
      set.add(0);
      set.add(count - 1);
    }
    return [...set];
  }

  /**
   * §3.2 step 4-5. Everything up to the `applyEdit` call is synchronous (no await between the version check and the
   * call), so an edit planned for version N never lands on text of version N+1.
   */
  private async planAndApply(view: CsvView, msg: MessageOf<'edit'>): Promise<void> {
    const document = this.document;
    const session = view.session;
    const reject = (code: EditRejectCode, reason: string): void => session.rejectEdit(msg.editId, code, reason);
    const off = disabledEditSetting('csv', document.uri); // read again: the setting may have changed while we waited
    if (off !== undefined) return reject('disabled', EDIT_TEXT.disabled(off));
    this.ensureIndexed();
    const again = documentGate(this.gateState());
    if (!again.ok) return reject(again.code, again.reason);
    const model = this.model;
    const index = this.index;
    if (!model || !index) return reject('internal', EDIT_TEXT.internal);
    if (msg.baseVersion !== this.version) {
      reject('stale', EDIT_TEXT.stale);
      view.refresh(false, true); // "the view was refreshed"
      return;
    }
    if (!CSV_EDIT_KINDS.includes(msg.intent.kind)) return reject('blocked', EDIT_TEXT.notAvailable);
    if (msg.intent.kind === 'replaceAll' && view.filter.cols.size) return reject('blocked', XLSX_READ_TEXT.replaceFiltered);
    if (msg.intent.kind === 'fill' || msg.intent.kind === 'moveCells') {
      try {
        const cells = msg.intent.kind === 'fill' ? csvFillCells(model.csv.rows, msg.intent) : csvMoveCells(model.csv.rows, msg.intent);
        msg = { ...msg, intent: { kind: 'setCells', sheetId: msg.intent.sheetId, cells } };
      } catch (err) {
        return reject('invalid', errorMessageOf(err));
      }
    }
    const intent = msg.intent;

    const text = this.readText();
    const eol = document.eol === vscode.EndOfLine.CRLF ? '\r\n' : '\n';
    let edits: CsvTextEdit[];
    try {
      edits = planCsvEdit(text, index, this.quotePolicy(text, index), eol, intent, view.filter.hidden);
    } catch (err) {
      if (err instanceof CsvEditBlocked) return reject('blocked', err.message);
      if (err instanceof Error && err.constructor === Error) return reject('invalid', err.message);
      logError(`[csv] Could not plan an edit of ${this.key}`, err);
      return reject('internal', EDIT_TEXT.internal);
    }
    const unholdable = await unencodableText(document, edits);
    if (unholdable !== undefined) return reject('blocked', unholdable.reason);
    // Guard: the records we are about to change must read the same from the index as in the grid the user sees.
    const rows = model.csv.rows;
    const mismatch =
      rows.length !== index.count ||
      this.targetRecords(intent, index.count).some((r) => !sameCsvRecord(decodeCsvRecord(text, index, r), rows[r]));
    if (mismatch) {
      getLog().error(`[csv] Edit ${msg.editId} of ${this.key}: the index and the grid disagree; nothing was changed`);
      this.dirty = true;
      this.text = undefined;
      this.notify.schedule();
      return reject('internal', EDIT_TEXT.internal);
    }
    if (edits.length === 0) {
      view.accepted(msg.editId, this.version, [], intent.kind === 'csvTool' ? csvToolDoneText(intent.op, false) : undefined); // nothing to write (a no-op edit, e.g. '' into a cell that does not exist)
      return;
    }
    const we = new vscode.WorkspaceEdit();
    for (const e of edits) {
      const a = document.positionAt(e.start);
      const b = document.positionAt(e.end);
      we.replace(document.uri, new vscode.Range(a.line, a.character, b.line, b.character), e.text);
    }
    const expect = document.version + 1;
    this.expectVersion = expect;
    this.echoed = false;
    let applied = false;
    try {
      applied = await vscode.workspace.applyEdit(we);
    } catch (err) {
      logError(`[csv] Could not apply edit ${msg.editId} to ${this.key}`, err);
    }
    const own = applied && this.echoed && document.version === expect;
    this.expectVersion = undefined;
    if (!applied) {
      // VS Code refused (for example read-only in this session): the file was not changed; show the document again.
      this.dirty = true;
      this.text = undefined;
      reject('failed', EDIT_TEXT.failed);
      this.refreshViews();
      return;
    }
    if (!own) {
      // The change did not come back as expected (or another change landed meanwhile): treat it like an external change.
      getLog().warn(`[csv] Edit ${msg.editId} of ${this.key} was applied but its change event did not match; refreshing`);
      this.externalChange();
      view.accepted(msg.editId, this.version, []);
      return;
    }
    this.afterOwnEdit(view, msg, text, index, edits);
  }

  /** The document now holds our edit: bring the index and the model up to date and tell every panel. */
  private afterOwnEdit(view: CsvView, msg: MessageOf<'edit'>, text: string, oldIndex: CsvIndex, edits: CsvTextEdit[]): void {
    const document = this.document;
    const { intent } = msg;
    const light = (intent.kind === 'setCells' || intent.kind === 'clear' || (intent.kind === 'csvTool' && intent.op.t === 'text')) && this.tryLightUpdate(view, msg, text, oldIndex, edits);
    if (light) return;
    // Structural kinds, sort, Replace All, big edits: read the text again and rebuild everything.
    this.text = document.getText();
    this.textVersion = document.version;
    this.version++;
    this.dirty = true;
    this.ensureIndexed();
    void this.gate?.refresh();
    view.accepted(msg.editId, this.version, undefined, intent.kind === 'csvTool' ? csvToolDoneText(intent.op, true, oldIndex.count - (this.index?.count ?? 0)) : undefined);
    for (const v of [...this.views]) v.refresh(false, v === view, v === view ? msg.editId : undefined);
  }

  /**
   * Value edit: splice the cached text, re-scan only the touched records, shift the later offsets, update `model.rows`
   * (column widths stay) and send patches. False when anything does not add up (the caller rebuilds everything).
   */
  private tryLightUpdate(view: CsvView, msg: MessageOf<'edit'>, text: string, oldIndex: CsvIndex, edits: CsvTextEdit[]): boolean {
    const model = this.model;
    const document = this.document;
    if (!model || edits.length > CSV_LIGHT_MAX_EDITS) return false;
    let size = 0;
    for (const e of edits) size += e.end - e.start + e.text.length;
    if (size > CSV_LIGHT_MAX_CHARS) return false;
    const newText = spliceCsvText(text, edits);
    // Check what VS Code really wrote at every edit against what we expect (it unifies line breaks, for example).
    let growth = 0;
    const spans: [number, number][] = [];
    for (const e of edits) {
      const ns = e.start + growth;
      const ne = ns + e.text.length;
      growth += e.text.length - (e.end - e.start);
      const a = document.positionAt(ns);
      const b = document.positionAt(ne);
      if (document.getText(new vscode.Range(a.line, a.character, b.line, b.character)) !== e.text) {
        getLog().warn(`[csv] VS Code wrote something else than planned in ${this.key}; rebuilding from the document`);
        return false;
      }
      spans.push([ns, ne]);
    }
    const newIndex = shiftCsvIndex(oldIndex, edits, newText);
    if (newIndex.count < oldIndex.count || newIndex.unclosedQuoteRecord >= 0) return false;
    // The records touched by the edits, in the new index.
    const touched = new Set<number>();
    let lo = Infinity;
    let hi = -1;
    for (const [ns, ne] of spans) {
      const ra = Math.max(0, csvRecordAtOffset(newIndex, ns));
      const rb = Math.max(ra, csvRecordAtOffset(newIndex, Math.max(ns, ne - 1)));
      if (rb - ra > CSV_PATCH_MAX_RECORDS) return false;
      for (let r = ra; r <= rb; r++) touched.add(r);
      lo = Math.min(lo, ra);
      hi = Math.max(hi, rb);
    }
    const added = newIndex.count - oldIndex.count;
    if (added > 0) {
      if (hi !== newIndex.count - 1) return false; // records appear only at the end for a value edit
      for (let r = oldIndex.count; r < newIndex.count; r++) touched.add(r);
      lo = Math.min(lo, oldIndex.count);
    }
    if (hi < 0 || hi - lo + 1 > CSV_PATCH_MAX_RECORDS) return false;
    const rows = model.csv.rows;
    const sheet = model.getMeta().sheets[0];
    const before = [sheet.rowCount, sheet.colCount];
    for (const r of touched) {
      const record = decodeCsvRecord(newText, newIndex, r);
      rows[r] = record;
      if (record.length > sheet.colCount) sheet.colCount = record.length;
    }
    rows.length = newIndex.count;
    let used = rows.length;
    while (used > 0 && rows[used - 1].every((field) => !field)) used--;
    sheet.rowCount = Math.max(1, used);
    const dimsChanged = sheet.rowCount !== before[0] || sheet.colCount !== before[1];
    this.text = newText;
    this.textVersion = document.version;
    this.index = newIndex;
    this.version++;
    const patch: RowsPatch = { sheetId: 'csv', start: lo, end: hi + 1, ...model.getRows(0, lo, hi + 1) };
    view.accepted(msg.editId, this.version, [patch], msg.intent.kind === 'csvTool' ? csvToolDoneText(msg.intent.op, true) : undefined, dimsChanged ? sheet : undefined); // not as a patch: that reads as a change from outside and drops queued edits
    for (const other of this.views) {
      if (other === view) continue;
      if (other.canReceivePatches()) {
        other.session.post({ type: 'patch', version: this.version, patches: [patch], ...(dimsChanged ? { sheets: [sheet] } : {}) });
      } else {
        other.stale = true; // hidden: gets the whole state when shown
      }
    }
    return true;
  }

  // ----- commands from the grid while an edit is in flight (§2.7 `command`, D-067) -----

  command(view: CsvView, msg: MessageOf<'command'>): Promise<void> {
    return this.queue.run(async () => {
      if (msg.id === 'save') {
        await this.save('command');
        return;
      }
      // VS Code runs undo / redo for the active editor only: another tab must not change this document by mistake.
      if (view.session.panel.active === false) {
        getLog().info(`[csv] '${msg.id}' for ${this.key} ignored: this editor is not the active tab`);
        return;
      }
      await vscode.commands.executeCommand(msg.id);
    });
  }

  // ----- Find (contract §8.4) -----

  /** Host search over the grid's values (never over the text); does not wait for the queue. */
  find(view: CsvView, msg: MessageOf<'find'>): void {
    const reply = (r: Partial<Extract<HostMessage, { type: 'findResult' }>>): void =>
      view.session.post({ type: 'findResult', reqId: msg.reqId, version: this.version, matches: [], total: 0, truncated: false, ...r });
    try {
      this.ensureIndexed();
      const model = this.model;
      if (!model) return reply({ error: EDIT_TEXT.internal });
      const found = csvFindPattern(msg.query);
      if ('invalid' in found) return reply({ error: found.invalid });
      const { re, maxCell } = found;
      let skippedLong = false;
      type Hit = { sheetId: SheetId; r: number; c: number };
      const all: Hit[] = [];
      let first: Hit | undefined;
      let last: Hit | undefined;
      let after: Hit | undefined; // the first match after `from`
      let before: Hit | undefined; // the last match before `from`
      let total = 0;
      let partial = false;
      const from = msg.from;
      const started = Date.now();
      const rows = model.csv.rows;
      const hidden = view.filter.hidden;
      let h = 0;
      scan: for (let r = 0; r < rows.length; r++) {
        if (!msg.query.regex && (r & 255) === 0 && Date.now() - started > CSV_FIND_BUDGET_MS) {
          partial = true;
          break scan;
        }
        while (h < hidden.length && hidden[h][1] <= r) h++;
        if (h < hidden.length && hidden[h][0] <= r) continue; // hidden by this panel's filter
        const row = rows[r];
        for (let c = 0; c < row.length; c++) {
          const v = row[c];
          if (v === '' || typeof v !== 'string') continue; // like Replace All: an empty value is never a match
          if (msg.query.regex) {
            // a pattern check cannot catch every slow regex: bound the cell length and check the clock per cell
            if (Date.now() - started > CSV_FIND_BUDGET_MS) {
              partial = true;
              break scan;
            }
            if (v.length > maxCell) {
              skippedLong = true;
              continue;
            }
          }
          re.lastIndex = 0;
          if (!re.test(v)) continue;
          total++;
          const hit: Hit = { sheetId: 'csv', r, c };
          first ??= hit;
          last = hit;
          if (from) {
            if (r < from.r || (r === from.r && c < from.c)) before = hit;
            else if (!after && (r > from.r || c > from.c)) after = hit;
          }
          if (msg.direction === 'all' && all.length < CSV_FIND_MAX_MATCHES) all.push(hit);
        }
      }
      const pick = msg.direction === 'next' ? (from ? (after ?? (partial ? undefined : first)) : first) /* a stopped scan must not wrap to the top */ : msg.direction === 'prev' ? (from ? (before ?? last) : last) : undefined;
      const matches = msg.direction === 'all' ? all : pick ? [pick] : [];
      reply({
        matches,
        total,
        truncated: partial || skippedLong || (msg.direction === 'all' && total > all.length),
        ...(partial
          ? { error: 'The search took too long and was stopped. Showing the matches found so far.' }
          : skippedLong
            ? { error: 'Some values are too long for this regular expression and were skipped.' }
            : {}),
      });
    } catch (err) {
      logError(`[csv] Find failed for ${this.key}`, err);
      reply({ error: EDIT_TEXT.internal });
    }
  }

  // ----- filter, facts, save as (0.2.5): they read the model and never change the document -----

  /** The column filter of one panel, like the one of a workbook (runXlsxFilter); row 1 is the header. */
  filter(view: CsvView, msg: MessageOf<'filter'>): void {
    const reply = (r: Partial<Extract<HostMessage, { type: 'filterResult' }>>): void => view.session.post({ type: 'filterResult', reqId: msg.reqId, version: this.version, sheetId: 'csv', ...r });
    this.ensureIndexed();
    if (!this.model || msg.sheetId !== 'csv') return reply({ error: EDIT_TEXT.internal });
    const { rows } = this.model.csv;
    const rowCount = Math.min(this.model.getMeta().sheets[0].rowCount, rows.length);
    const chosen = msg.keep ?? msg.drop;
    if (msg.keep === undefined && msg.drop === undefined) return reply(csvColumnValues(rows, rowCount, msg.col, this.delimiter, xlsxFindTuning.maxValues));
    const cols = new Map(view.filter.cols);
    if (chosen) cols.set(msg.col, { keep: !msg.drop, texts: new Set(chosen.map(csvFilterKey)) });
    else cols.delete(msg.col);
    const hidden = cols.size ? csvHiddenRows(rows, rowCount, cols) : [];
    view.filter = { cols, hidden };
    reply({ hidden });
  }

  columnFacts(view: CsvView, msg: MessageOf<'columnFacts'>): void {
    this.ensureIndexed();
    const model = this.model;
    const { reqId, col } = msg;
    if (!model) return view.session.post({ type: 'columnFactsResult', reqId, col, error: EDIT_TEXT.internal });
    const { rows } = model.csv;
    const facts = csvColumnFacts(rows, Math.min(model.getMeta().sheets[0].rowCount, rows.length), col, this.delimiter, view.filter.hidden);
    view.session.post({ type: 'columnFactsResult', reqId, col, facts });
  }

  async export(format: CsvExportFormat): Promise<void> {
    const FORMATS = {
      xlsx: { name: 'Excel workbook', what: 'an Excel workbook' },
      json: { name: 'JSON', what: 'JSON' },
      md: { name: 'Markdown', what: 'a Markdown table' },
    };
    const { name, what } = FORMATS[format];
    await saveAsNewFile(this.document.uri, { ext: format, name, what }, async () => {
      this.ensureIndexed();
      const model = this.model;
      if (!model) throw new CsvExportError(this.blockMessage() ?? EDIT_TEXT.internal);
      const sheet = model.getMeta().sheets[0];
      return exportCsv(format, model.csv.rows.slice(), sheet.rowCount, this.delimiter, sheet.name, yieldToHost);
    });
  }
}

/**
 * Asks where to save a new file made from a document (never over the document itself or a file that is open), builds its bytes
 * and writes them. The save dialog asks before it replaces a file.
 */
async function saveAsNewFile(source: vscode.Uri, kind: { ext: string; name: string; what: string; file?: string; note?: () => string }, build: (target: vscode.Uri) => Promise<Uint8Array>): Promise<void> {
  const { ext, name, what } = kind;
  const { dir, name: own } = path.posix.parse(source.path);
  const base = kind.file ?? own;
  try {
    let target = await vscode.window.showSaveDialog({
      defaultUri: source.with({ path: path.posix.join(dir, `${base}.${ext}`), query: '', fragment: '' }),
      filters: { [name]: [ext] },
      saveLabel: 'Save',
      title: `Save a copy as ${what}`,
    });
    if (!target) return;
    if (!target.path.toLowerCase().endsWith(`.${ext}`)) {
      target = target.with({ path: `${target.path}.${ext}` });
      // The dialog asked about the name without the extension.
      if (await vscode.workspace.fs.stat(target).then(() => true, () => false)) throw new CsvExportError(`${path.posix.basename(target.path)} already exists. Choose another name.`);
    }
    const file = target;
    const open = vscode.window.tabGroups.all.some((g) => g.tabs.some((t) => {
      const uri = (t.input as { uri?: unknown } | undefined)?.uri;
      return uri instanceof vscode.Uri && sameUri(uri, file);
    }));
    if (sameUri(source, file) || open) throw new CsvExportError(`${path.posix.basename(file.path)} is open. Close it, or choose another name.`);
    await vscode.window.withProgress({ location: vscode.ProgressLocation.Window, title: `Saving ${path.posix.basename(file.path)}…` }, async () => {
      const bytes = await build(file);
      await vscode.workspace.fs.writeFile(file, bytes);
    });
    // Not awaited: the message can stay open for hours, and the save is done.
    void Promise.resolve(vscode.window.showInformationMessage(`Saved a copy as ${path.posix.basename(file.path)}.${kind.note?.() ?? ''}`, 'Open'))
      .then((answer) => (answer === 'Open' ? vscode.commands.executeCommand('vscode.open', file) : undefined))
      .catch((err: unknown) => logError(`Could not open ${file.toString(true)}`, err));
  } catch (err) {
    if (!(err instanceof CsvExportError)) logError(`Could not save ${source.toString(true)} as ${what}`, err);
    void vscode.window.showErrorMessage(`FileStudio did not save the copy: ${errorMessageOf(err)}`);
  }
}

// ----- csv view -----

/**
 * One CSV/TSV/PSV/SSV panel. The document-wide work (parse, index, edits, versions, find) is in CsvDocState, shared by
 * all panels of the document; the panel answers grid requests and tells its webview what changed.
 */
class CsvView {
  readonly session: ViewerSession;
  /** The text changed (or the state did) while the panel was hidden: it is refreshed when shown again. */
  stale = false;
  /** The editId of the last edit this panel had accepted (used by `then: 'save'`). */
  lastAccepted = -1;
  /** (0.2.5) The column filter of this panel and the rows it hides. The webview drops its filters on an init or invalidate, so this goes with them. */
  filter: { cols: Map<number, CsvColumnFilter>; hidden: [number, number][] } = { cols: new Map(), hidden: [] };
  private readonly state: CsvDocState;
  private readonly gate: EditGateHandle;
  /** Delimiter announced in the last init: the webview shows it, so a different one needs a new init. */
  private initDelimiter: string | undefined;

  constructor(document: vscode.TextDocument, panel: vscode.WebviewPanel) {
    this.state = CsvDocState.acquire(document);
    const state = this.state;
    this.session = new ViewerSession(panel, document.uri, 'csv', (msg) => this.onMessage(msg));
    state.views.add(this);
    // (v0.2.0) The document's edit gate entry (settings listener, read-only state, test API); its state is ours.
    this.gate = attachEditGateDoc(state.gateSpec, (editState) => {
      if (this.session.isReady) this.session.post({ type: 'editState', state: editState });
    });
    state.gate = this.gate.doc;
    this.session.editHandlers = {
      version: () => state.version,
      onEdit: (msg) => state.edit(this, msg),
      onEditAnyway: () => state.editAnyway(),
      onFind: (msg) => state.find(this, msg),
      onFilter: (msg) => state.filter(this, msg),
      onCommand: (msg) => state.command(this, msg),
    };
    this.session.onDispose(this.gate);
    this.session.onDispose({ dispose: () => state.release(this) });
    // A big file blocks the extension host for seconds per parse: a hidden panel refreshes when it is shown again.
    this.session.onDispose(
      panel.onDidChangeViewState(() => {
        if (panel.visible && this.stale) this.refresh(false);
      }),
    );
  }

  /** True when the webview is loaded and visible (a hidden one is refreshed as a whole when shown). */
  canReceivePatches(): boolean {
    return this.session.isReady && this.session.panel.visible && this.session.shown === 'content' && this.initDelimiter === this.state.delimiter;
  }

  /** The grid's rows are served from the model, at the host version the model belongs to. */
  private answerRows(msg: MessageOf<'getRows'>): void {
    this.state.ensureIndexed();
    const model = this.state.model;
    if (!model) {
      this.session.postError(`"${this.session.fileName}" could not be displayed`, this.state.parseError, true);
      return;
    }
    try {
      const { rows, styles } = model.getRows(msg.sheet, msg.start, msg.end, msg.c0, msg.c1);
      const columns = msg.c0 === undefined ? {} : { c0: msg.c0, c1: msg.c1 };
      this.session.post({
        type: 'rows',
        reqId: msg.reqId,
        sheet: msg.sheet,
        start: msg.start,
        end: msg.end,
        ...columns,
        rows,
        styles,
        version: this.state.version,
        sheetId: 'csv',
      });
    } catch (err) {
      this.session.postError(`Could not read rows ${msg.start + 1}-${msg.end} of sheet ${msg.sheet + 1}`, err);
    }
  }

  private onMessage(msg: WebviewMessage): Promise<void> | void {
    switch (msg.type) {
      case 'ready':
        getLog().info(`[csv] ${this.session.fileName}: viewer ready`); // tests wait for this line (the webview is loaded)
        this.state.ensureIndexed();
        // The first edit state is known before the init is sent (the gate's listeners only report later changes).
        return this.gate.doc.refresh().then((computed) => this.sendInit(this.gate.doc.state ?? computed));
      case 'getRows':
        this.answerRows(msg);
        return;
      case 'getStats':
        this.state.ensureIndexed();
        answerGetStats(this.session, this.state.model, msg);
        return;
      case 'columnFacts':
        return this.state.columnFacts(this, msg);
      case 'csvExport':
        return this.state.export(msg.format);
      default:
        return handleCommonMessage(this.session, msg, { allowLocal: true });
    }
  }

  private sendInit(editState: EditState = this.state.currentEditState()): void {
    const state = this.state;
    state.ensureIndexed();
    if (!state.model) {
      this.session.postError(`Could not parse "${this.session.fileName}"`, state.parseError, true); // logged by ensureIndexed
      return;
    }
    this.filter = { cols: new Map(), hidden: [] };
    try {
      this.session.post({
        type: 'init',
        kind: 'csv',
        fileName: this.session.fileName,
        meta: state.model.getMeta(),
        readOnly: !editState.editable,
        delimited: { format: state.format, delimiter: state.delimiter },
        csvTools: true,
        version: state.version,
        editState,
      });
      this.initDelimiter = state.delimiter;
      this.stale = false;
    } catch (err) {
      this.session.postError(`Could not display "${this.session.fileName}"`, err);
    }
  }

  /** Answers an accepted edit (exactly one per edit). `patches` undefined = the whole view follows (`invalidate`). */
  accepted(editId: number, version: number, patches: RowsPatch[] | undefined, done?: string, sheet?: SheetMeta): void {
    this.lastAccepted = editId;
    this.session.post({ type: 'editResult', editId, accepted: true, version, ...(patches ? { patches } : {}), ...(sheet ? { sheets: [sheet] } : {}), ...(done ? { done } : {}) });
  }

  /**
   * The document changed: a new init when the view never showed content or `forceInit` (Change Delimiter), else
   * `invalidate` (drop the row cache, ask for the visible rows again). A hidden panel waits until it is shown, unless
   * `now` (the sender of an edit is visible by definition).
   */
  refresh(forceInit: boolean, now = false, editId?: number): void {
    this.stale = !this.session.panel.visible && !now;
    if (this.stale) return;
    this.state.shown();
    if (!this.session.isReady) return; // 'ready' will send init from the current text
    const state = this.state;
    if (!state.model || this.session.shown !== 'content' || forceInit || state.delimiter !== this.initDelimiter) {
      this.sendInit();
      return;
    }
    this.filter = { cols: new Map(), hidden: [] };
    try {
      this.session.post({ type: 'invalidate', meta: state.model.getMeta(), version: state.version, editState: state.currentEditState(), ...(editId === undefined ? {} : { editId }) });
    } catch (err) {
      this.session.postError(`Could not display "${this.session.fileName}"`, err);
    }
  }
}

// ----- markdown -----

/** A task marker as the renderer records its position (TaskMarker.column is the character between the brackets). */
const TASK_MARKER_TEXT_RE = /^\[[ xX]\]$/;

function markdownMode(uri: vscode.Uri): MarkdownMode {
  const mode = vscode.workspace.getConfiguration('fileStudio', uri).get<string>('markdown.defaultMode');
  // 0.2.1: the values are 'preview' and 'edit'. Old values keep working: 'wysiwyg' (old name of Edit) = 'edit';
  // 'split' (the split view was removed) = 'preview'. Anything else = 'preview'.
  return mode === 'edit' || mode === 'wysiwyg' ? 'wysiwyg' : 'preview';
}

/** (0.2.1) Old values of fileStudio.markdown.defaultMode and the value with the same meaning now. */
const MD_OLD_MODE_VALUES: Record<string, string> = { split: 'preview', wysiwyg: 'edit' };
const MD_MODE_SCOPES = [
  { field: 'globalValue', target: vscode.ConfigurationTarget.Global, name: 'user settings' },
  { field: 'workspaceValue', target: vscode.ConfigurationTarget.Workspace, name: 'workspace settings' },
  { field: 'workspaceFolderValue', target: vscode.ConfigurationTarget.WorkspaceFolder, name: 'folder settings' },
] as const;

/** The settings scopes of `uri` where fileStudio.markdown.defaultMode has an old value. */
function oldMarkdownModeScopes(uri: vscode.Uri) {
  const info = vscode.workspace.getConfiguration('fileStudio', uri).inspect<string>('markdown.defaultMode');
  return MD_MODE_SCOPES.flatMap((scope) => {
    // Without a .code-workspace file, the folder value is the workspace value (the same .vscode/settings.json).
    if (scope.target === vscode.ConfigurationTarget.WorkspaceFolder && !vscode.workspace.workspaceFile) return [];
    const value = info?.[scope.field];
    return typeof value === 'string' && Object.hasOwn(MD_OLD_MODE_VALUES, value) ? [{ ...scope, value }] : [];
  });
}

/**
 * (0.2.1) When fileStudio.markdown.defaultMode has an old value, says so once with an "Update setting" button. The
 * settings files are changed only after the click (data safety: they can be tracked files), in the scopes that still
 * have an old value then. Returns whether the message was shown.
 */
function offerMarkdownModeUpdate(uri: vscode.Uri): boolean {
  const found = oldMarkdownModeScopes(uri);
  if (!found.length) return false;
  const why = (value: string) =>
    value === 'split'
      ? 'the split view was removed; this value opens Preview, the new value is "preview"'
      : `its new name is "${MD_OLD_MODE_VALUES[value]}"`;
  const where = found.map((s) => `"${s.value}" in your ${s.name} (${why(s.value)})`).join(' and ');
  const message = `FileStudio: the setting fileStudio.markdown.defaultMode has the old value ${where}. It still works.`;
  void vscode.window.showInformationMessage(message, 'Update setting').then(async (choice) => {
    if (choice !== 'Update setting') return;
    try {
      const config = vscode.workspace.getConfiguration('fileStudio', uri);
      for (const s of oldMarkdownModeScopes(uri)) await config.update('markdown.defaultMode', MD_OLD_MODE_VALUES[s.value], s.target);
    } catch (err) {
      void vscode.window.showErrorMessage(`FileStudio could not update the setting: ${errorMessageOf(err)}`);
    }
  });
  return true;
}

/** Settings that make VS Code treat a file as read-only (re-checked when one of them changes). */
const READONLY_SETTINGS = ['files.readonlyInclude', 'files.readonlyExclude', 'files.readonlyFromPermissions'];

/** dist + media, plus the document's folder and all workspace folders (for relative images). */
function markdownResourceRoots(extensionUri: vscode.Uri, documentUri: vscode.Uri): vscode.Uri[] {
  const roots = baseResourceRoots(extensionUri);
  if (documentUri.scheme !== 'untitled') {
    roots.push(vscode.Uri.joinPath(documentUri.with({ query: '', fragment: '' }), '..'));
  }
  for (const folder of vscode.workspace.workspaceFolders ?? []) roots.push(folder.uri);
  return roots;
}

/**
 * RenderOptions.resolveResource for markdown. Images and other media (judged by extension) become webview URIs
 * (query/fragment dropped, path decoded, resolved against the document). Everything else — links to documents,
 * folders, other files — is left unchanged (undefined): the webview posts 'openLink' with the original href.
 */
function resolveMarkdownResource(href: string, documentUri: vscode.Uri, webview: vscode.Webview): string | undefined {
  const scheme = linkScheme(href);
  if (scheme === 'file') {
    try {
      const uri = vscode.Uri.parse(href, true).with({ query: '', fragment: '' });
      return MARKDOWN_MEDIA_EXTENSIONS.has(path.posix.extname(uri.path).toLowerCase())
        ? webview.asWebviewUri(uri).toString()
        : undefined;
    } catch {
      return undefined;
    }
  }
  if (scheme !== undefined) return undefined; // absolute URL / data: / other schemes are not ours to rewrite
  const { path: rawPath } = splitHref(href);
  if (!MARKDOWN_MEDIA_EXTENSIONS.has(path.posix.extname(safeDecode(rawPath)).toLowerCase())) return undefined;
  const target = resolveLocalPath(rawPath, documentUri);
  return target ? webview.asWebviewUri(target).toString() : undefined;
}

// ----- markdown: preview settings, links to other Markdown files (0.2.2) -----

const MD_DOUBLE_CLICK_SETTING = 'fileStudio.markdown.doubleClickToTextEdit';
/** VS Code's default of markdown.preview.lineHeight: FileStudio then keeps its own line heights (the look of Edit mode). */
const MD_DEFAULT_LINE_HEIGHT = 1.6;
/** Settings an open Preview follows; Edit mode follows only the font. */
const MD_FONT_SETTINGS = ['markdown.preview.fontSize', 'markdown.preview.fontFamily'];
const MD_PREVIEW_SETTINGS = [
  'markdown.preview.breaks',
  'markdown.preview.linkify',
  'markdown.preview.typographer',
  'markdown.preview.lineHeight',
  ...MD_FONT_SETTINGS,
  MD_DOUBLE_CLICK_SETTING,
];

/** (0.2.3) Where VS Code keeps the choice of the "Full width" button (globalState), and the open views that follow it. */
let mdMemory: vscode.Memento | undefined;
const MD_FULL_WIDTH_KEY = 'markdown.fullWidth';
/** (0.2.4) The width of the contents panel, kept and followed in the same way. */
const MD_TOC_WIDTH_KEY = 'markdown.tocWidth';
const MD_TOC_WIDTH_MIN = 100;
const MD_TOC_WIDTH_MAX = 1000;
const mdWidthFollowers = new Set<() => void>();

/** The options of one Preview rendering, from VS Code's own Markdown preview settings. */
function mdRenderSettings(uri: vscode.Uri): { breaks: boolean; linkify: boolean; typographer: boolean } {
  const config = vscode.workspace.getConfiguration('markdown.preview', uri);
  return {
    breaks: config.get<boolean>('breaks', false) === true,
    linkify: config.get<boolean>('linkify', true) !== false,
    typographer: config.get<boolean>('typographer', false) === true,
  };
}

/** The value of a markdown.preview setting that the user set in any scope; undefined for VS Code's default. */
function mdUserSetting(document: vscode.TextDocument, key: string): unknown {
  const config = vscode.workspace.getConfiguration('markdown.preview', document);
  const set = config.inspect(key);
  const values = [set?.globalValue, set?.workspaceValue, set?.workspaceFolderValue, set?.globalLanguageValue, set?.workspaceLanguageValue, set?.workspaceFolderLanguageValue];
  return values.some((value) => value !== undefined) ? config.get<unknown>(key) : undefined;
}

function mdPreviewSettings(document: vscode.TextDocument): MdPreviewSettings {
  const { uri } = document;
  const fontSize = mdUserSetting(document, 'fontSize');
  const family = mdUserSetting(document, 'fontFamily');
  const fontFamily = typeof family === 'string' ? family.trim() : '';
  const lineHeight = vscode.workspace.getConfiguration('markdown.preview', uri).get<unknown>('lineHeight');
  const tocWidth = mdMemory?.get<unknown>(MD_TOC_WIDTH_KEY);
  return {
    // 0.6 is the smallest line height of VS Code's own preview too.
    ...(typeof lineHeight === 'number' && Number.isFinite(lineHeight) && lineHeight !== MD_DEFAULT_LINE_HEIGHT ? { lineHeight: Math.max(0.6, lineHeight) } : {}),
    ...(typeof fontSize === 'number' && Number.isFinite(fontSize) ? { fontSize: Math.min(72, Math.max(6, fontSize)) } : {}),
    ...(fontFamily && fontFamily.length <= 500 ? { fontFamily } : {}),
    ...(vscode.workspace.getConfiguration('fileStudio', uri).get<boolean>('markdown.doubleClickToTextEdit') === true ? { doubleClickToTextEdit: true } : {}),
    ...(mdMemory?.get<unknown>(MD_FULL_WIDTH_KEY) === true ? { fullWidth: true } : {}),
    ...(typeof tocWidth === 'number' && Number.isFinite(tocWidth) ? { tocWidth } : {}),
  };
}

/** A followed link whose view was not there yet: the next MarkdownView of `uri` starts in Preview at its heading. */
let mdLinkPending: { uri: vscode.Uri; message: Extract<HostMessage, { type: 'scrollToFragment' }>; at: number } | undefined;
/** After this time a view was opened by something else, not by the link. */
const MD_LINK_PENDING_MS = 10_000;

function mdLinkTake(uri: vscode.Uri): Extract<HostMessage, { type: 'scrollToFragment' }> | undefined {
  const link = mdLinkPending;
  if (!link || !isSameFile(link.uri, uri)) return undefined;
  mdLinkPending = undefined;
  return Date.now() - link.at < MD_LINK_PENDING_MS ? link.message : undefined;
}

/** The part of the link policy that follows markdown.preview.openMarkdownLinks: the Preview and the tab of a diagram. */
function mdLinkOpener(uri: vscode.Uri): Pick<LinkPolicy, 'openMarkdown'> {
  const inEditor = vscode.workspace.getConfiguration('markdown.preview', uri).get<string>('openMarkdownLinks') === 'inEditor';
  return inEditor ? {} : { openMarkdown: openMarkdownInPreview };
}

/** Opens a linked Markdown file in FileStudio, at the linked heading or line (markdown.preview.openMarkdownLinks = inPreview). */
async function openMarkdownInPreview(target: vscode.Uri, fragment: string): Promise<void> {
  const line = selectionFromFragment(fragment)?.start.line;
  const link = { uri: target, message: { type: 'scrollToFragment' as const, fragment, ...(line === undefined ? {} : { line }) }, at: Date.now() };
  mdLinkPending = link;
  try {
    await vscode.commands.executeCommand('vscode.openWith', target, VIEW_TYPES.markdown);
  } catch (err) {
    if (mdLinkPending === link) mdLinkPending = undefined;
    throw err;
  }
  if (mdLinkPending !== link) return; // a new view took it
  // The file was open in this group already: VS Code showed that tab. (Otherwise its view is still to be made.)
  const column = vscode.window.tabGroups.activeTabGroup.viewColumn;
  const shown = [...liveSessions].find((s) => !s.isDisposed && s.kind === 'markdown' && s.isReady && s.panel.viewColumn === column && isSameFile(s.uri, target));
  if (!shown) return;
  mdLinkPending = undefined;
  if (fragment) shown.post(link.message);
}

/** The link `href` of a document for its HTML file `target`; undefined when it stays as it is. */
function mdExportLink(href: string, document: vscode.Uri, target: vscode.Uri): string | undefined {
  const { path: rawPath } = splitHref(href);
  if (!rawPath || linkScheme(href) !== undefined || WINDOWS_ABSOLUTE_RE.test(href) || /^[\\/]{2}/.test(safeDecode(rawPath))) return undefined;
  const to = resolveLocalPath(rawPath, document);
  if (!to || /^[\\/]{2}/.test(to.path)) return undefined;
  const hasDrive = (uri: vscode.Uri): boolean => /^\/[a-z]:/i.test(uri.path);
  if (hasDrive(document) && !hasDrive(to)) return undefined; // file:///x would lose the drive, file:///.//x is another computer
  const folder = (uri: vscode.Uri): string => vscode.Uri.joinPath(uri, '..').toString();
  if (!/^[\\/]/.test(safeDecode(rawPath)) && folder(target) === folder(document)) return undefined;
  const near = to.scheme === target.scheme && to.authority === target.authority ? mdLinkFrom(target.path, to.path) : undefined;
  const link = near ?? (to.scheme === 'file' ? to.toString().replace(/^(file:\/\/[^/]*\/[a-z])%3A/i, '$1:') : undefined);
  return link === undefined ? undefined : link + href.slice(rawPath.length);
}

// ----- markdown: check links (0.2.5) -----

type LinkReport = Extract<HostMessage, { type: 'mdLinkReport' }>;
const MD_LINKS_MAX = 5000;
const MD_LINKS_SHOWN = 500;
/** A linked Markdown file above this size is not read: only the file itself is looked for. */
const MD_LINKS_FILE_BYTES = 2 * 1024 * 1024;
/** How long one place, and the whole check, may take. Changed only by tests. */
export const mdLinkTuning = { askMs: 3000, totalMs: 15_000 };

/** Looks for the files and headings that the links and pictures of a document name. No web address and no other computer is asked. */
async function mdCheckLinks(document: vscode.TextDocument): Promise<Omit<LinkReport, 'type'>> {
  const all = markdownLinks(document.getText());
  const report = { broken: [] as LinkReport['broken'], checked: 0, web: 0, skipped: Math.max(0, all.length - MD_LINKS_MAX), late: 0 };
  const end = Date.now() + mdLinkTuning.totalMs;
  /** A drive that is gone can keep the file system waiting for minutes. */
  const inTime = async <T>(work: Promise<T>): Promise<T | 'late'> => {
    let timer: NodeJS.Timeout | undefined;
    const late = new Promise<'late'>((resolve) => (timer = setTimeout(() => resolve('late'), Math.max(0, Math.min(mdLinkTuning.askMs, end - Date.now())))));
    return Promise.race([work, late]).finally(() => clearTimeout(timer));
  };
  const driveOf = (uri: vscode.Uri): string => /^\/[a-z]:/i.exec(uri.path)?.[0].toLowerCase() ?? '';
  const drives = new Set([document.uri, ...(vscode.workspace.workspaceFolders ?? []).map((f) => f.uri)].map(driveOf));
  const own = markdownAnchors(document.getText());
  const files = new Map<string, Promise<string | undefined>>();
  const anchors = new Map<string, Promise<Set<string> | undefined | 'late'>>();
  /** A symbolic link can lead to another computer: it is read, not followed. The way to the document itself is in use already. */
  const leadsAway = async (file: string, left = 40): Promise<boolean> => {
    const parts = file.split(path.sep);
    for (let i = 2; i <= parts.length; i++) {
      const at = parts.slice(0, i).join(path.sep);
      if (document.uri.fsPath.startsWith(at + path.sep)) continue;
      const link = (await fsp.readlink(at).catch(() => undefined))?.replace(/^\\\\\?\\(?=[a-z]:)/i, '');
      if (link === undefined) continue;
      const to = path.resolve(path.dirname(at), link, ...parts.slice(i));
      return !left || /^[\\/]{2}/.test(link) || !drives.has(driveOf(vscode.Uri.file(to))) || leadsAway(to, left - 1);
    }
    return false;
  };
  const missing = async (uri: vscode.Uri): Promise<string | undefined> => {
    try {
      const away = uri.scheme === 'file' && (await inTime(leadsAway(uri.fsPath)));
      if (away) return away === 'late' ? 'late' : 'skipped';
      return (await inTime(Promise.resolve(vscode.workspace.fs.stat(uri)))) === 'late' ? 'late' : undefined;
    } catch (err) {
      return isFileNotFound(err) ? 'There is no such file.' : undefined; // not allowed to look: not a broken link
    }
  };
  const anchorsOf = async (uri: vscode.Uri): Promise<Set<string> | undefined> => {
    const open = vscode.workspace.textDocuments.find((d) => sameUri(d.uri, uri));
    if (open) return markdownAnchors(open.getText());
    if ((await vscode.workspace.fs.stat(uri)).size > MD_LINKS_FILE_BYTES) return undefined;
    return markdownAnchors(new TextDecoder().decode(await vscode.workspace.fs.readFile(uri)));
  };
  const once = <T>(map: Map<string, Promise<T>>, uri: vscode.Uri, run: (uri: vscode.Uri) => Promise<T>): Promise<T> => {
    const key = uri.toString();
    const kept = map.get(key) ?? run(uri);
    map.set(key, kept);
    return kept;
  };
  const leads = (names: Set<string>, fragment: string): boolean => {
    const name = fragment.replace(/^user-content-/i, '').toLowerCase();
    return !name || name === 'top' || names.has(name) || selectionFromFragment(fragment) !== undefined;
  };
  const check = async ({ href, picture }: (typeof all)[number]): Promise<string | undefined | 'web' | 'skipped' | 'late'> => {
    const scheme = linkScheme(href);
    if (href.startsWith('//') || /^(https?|mailto|tel|ftp)$/.test(scheme ?? '')) return 'web';
    if (scheme === 'data' && picture) return undefined;
    if (scheme !== undefined && scheme !== 'file') return 'skipped';
    if (href.startsWith('#')) return leads(own, safeDecode(href.slice(1))) ? undefined : 'This file has no such heading.';
    let target: vscode.Uri | undefined;
    let fragment = safeDecode(/#(.*)$/s.exec(href)?.[1] ?? '');
    if (scheme === 'file') {
      try {
        const uri = fileLinkUri(href);
        fragment = uri.fragment;
        target = uri.with({ query: '', fragment: '' });
      } catch {
        return 'This is not a file address.';
      }
    } else {
      const { path: rawPath } = splitHref(href);
      if (!rawPath) return undefined;
      target = resolveLocalPath(rawPath, document.uri);
    }
    // Asking for a file of another computer would send it the name of the user.
    if (!target || (target.authority && target.authority !== document.uri.authority) || /^[\\/]{2}/.test(target.path)) return 'skipped';
    if (!drives.has(driveOf(target))) return 'skipped'; // another drive letter can be a share of another computer
    const why = await once(files, target, missing);
    if (why || !fragment || picture || viewKindForUri(target) !== 'markdown') return why;
    const names = await once(anchors, target, (uri) => inTime(anchorsOf(uri))).catch(() => undefined);
    if (names === 'late') return 'late';
    return !names || leads(names, fragment) ? undefined : 'That file has no such heading.';
  };
  const links = all.slice(0, MD_LINKS_MAX);
  for (let i = 0; i < links.length; i += 20) {
    if (Date.now() >= end) {
      report.late += links.length - i;
      break;
    }
    const part = links.slice(i, i + 20);
    (await Promise.all(part.map(check))).forEach((answer, k) => {
      if (answer === 'web' || answer === 'skipped' || answer === 'late') return void report[answer]++;
      report.checked++;
      if (answer) report.broken.push({ line: part[k].line, href: safeDecode(part[k].href).slice(0, 300), picture: part[k].picture, why: answer });
    });
  }
  report.broken.sort((a, b) => a.line - b.line);
  report.broken.length = Math.min(report.broken.length, MD_LINKS_SHOWN);
  return report;
}

// ----- markdown: the way back from Text edit (0.2.2) -----

/** Where a Markdown file was left with Text edit. In memory only: never written to disk or globalState. */
interface MdReturn {
  mode: MarkdownMode;
  /** The source line at the top (of the panel at Text edit; of the text editor when the way back starts). */
  line?: number;
  /** The line Text edit revealed in the text editor (clamped to the document). */
  revealed?: number;
  /** The editor group of the swapped tab: other groups do not get the key and the status item. */
  column?: vscode.ViewColumn;
  /** The way back runs: the next MarkdownView of this file takes the entry. */
  back: boolean;
}

/** By document URI. A second Text edit overwrites the entry. */
const mdReturn = new Map<string, MdReturn>();
const MD_RETURN_CONTEXT = 'fileStudio.markdownReturn';
/** In a remote window the extension host's platform is not the keyboard's: both keys are named. */
function mdReturnKey(): string {
  if (vscode.env.remoteName) return 'Ctrl+Shift+V, Cmd+Shift+V on macOS';
  return process.platform === 'darwin' ? 'Cmd+Shift+V' : 'Ctrl+Shift+V';
}
let mdReturnItem: vscode.StatusBarItem | undefined;

/**
 * The context key and the "Back to Preview / Edit" status item follow the active tab: only a plain text tab of the file
 * in the group of the swapped tab (a diff shows the same URI on its right side, but the way back cannot replace it).
 */
function mdReturnRefresh(): void {
  const group = vscode.window.tabGroups.activeTabGroup;
  const input = group.activeTab?.input;
  const uri = input instanceof vscode.TabInputText ? input.uri : undefined;
  const found = uri ? mdReturn.get(uri.toString()) : undefined;
  const entry = found && (found.column === undefined || found.column === group.viewColumn) ? found : undefined;
  void Promise.resolve(vscode.commands.executeCommand('setContext', MD_RETURN_CONTEXT, entry !== undefined)).catch((err: unknown) =>
    logError('[markdown] Could not set the context key of the way back', err),
  );
  if (!entry || !uri) {
    mdReturnItem?.hide();
    return;
  }
  mdReturnItem ??= vscode.window.createStatusBarItem('fileStudio.markdownReturn', vscode.StatusBarAlignment.Right, 100);
  const label = { preview: 'Preview', wysiwyg: 'Edit', text: 'Text edit' }[entry.mode];
  const words = `FileStudio: show this file in ${label} again (${mdReturnKey()})`;
  mdReturnItem.name = 'FileStudio: Back to Preview / Edit';
  mdReturnItem.text = `$(${entry.mode === 'preview' ? 'eye' : 'edit'}) Back to ${label}`;
  mdReturnItem.tooltip = words;
  // The accessible name starts with the visible words (WCAG 2.5.3, voice control "click Back to Preview").
  mdReturnItem.accessibilityInformation = { label: `Back to ${label}: ${words}` };
  mdReturnItem.command = { title: `Back to ${label}`, command: 'fileStudio.openWith', arguments: [uri] };
  mdReturnItem.show();
}

function mdReturnForget(key: string): void {
  if (mdReturn.delete(key)) mdReturnRefresh();
}

/**
 * fileStudio.openWith calls this before it brings FileStudio back in place of the active text tab of `uri`: the
 * entry (if Text edit made one) takes the top line of the text editor and is marked for the next MarkdownView.
 * Returns the function that ends the way back (the entry is deleted, whether a view took it or not).
 */
export function markdownReturnStart(uri: vscode.Uri): () => void {
  const key = uri.toString();
  const entry = mdReturn.get(key);
  if (!entry) return () => undefined;
  const editor = vscode.window.activeTextEditor;
  const ranges = editor?.document.uri.toString() === key ? editor.visibleRanges : [];
  // The line Text edit revealed is still in view (the user did not scroll it away): keep it. The first visible line is
  // up to 5 lines above it (sticky scroll headers), so taking that line would move up on every round trip.
  const revealed = entry.revealed;
  const kept = revealed !== undefined && ranges.some((range) => range.start.line <= revealed && revealed <= range.end.line);
  const top = ranges[0]?.start.line;
  if (kept) entry.line = revealed;
  else if (top !== undefined) entry.line = top;
  entry.back = true;
  return () => {
    if (mdReturn.get(key) === entry) mdReturnForget(key);
  };
}

/** The MarkdownView made by the way back takes the entry (once). */
function mdReturnTake(uri: vscode.Uri): MdReturn | undefined {
  const key = uri.toString();
  const entry = mdReturn.get(key);
  if (!entry?.back) return undefined;
  mdReturnForget(key);
  return entry;
}

/** Deletes an entry when its text tab or its document closes; follows the active text editor. Registered by activate(). */
export function watchMarkdownReturn(): vscode.Disposable {
  const subscriptions = [
    vscode.window.onDidChangeActiveTextEditor(() => mdReturnRefresh()),
    vscode.workspace.onDidCloseTextDocument((document) => mdReturnForget(document.uri.toString())),
    vscode.window.tabGroups.onDidChangeTabs((e) => {
      // The active tab can change without a new active text editor (text tab <-> diff of the same file).
      if (mdReturn.size) mdReturnRefresh();
      for (const tab of e.closed) {
        if (!(tab.input instanceof vscode.TabInputText)) continue;
        const key = tab.input.uri.toString();
        // The way back swaps this tab itself and ends the entry when it is done.
        if (mdReturn.get(key)?.back) continue;
        const open = vscode.window.tabGroups.all.some((group) =>
          group.tabs.some((other) => other.input instanceof vscode.TabInputText && other.input.uri.toString() === key),
        );
        if (!open) mdReturnForget(key);
      }
    }),
  ];
  return {
    dispose: () => {
      for (const subscription of subscriptions) subscription.dispose();
      mdReturnItem?.dispose();
      mdReturnItem = undefined;
      mdReturn.clear();
    },
  };
}

/**
 * After Text edit: the text editor of `uri` shows `line` at the top, with the cursor at its start. The editor of the
 * swapped tab may reach the extension a moment after the swap, so this waits for it (up to a second).
 */
async function mdRevealLine(uri: vscode.Uri, line: number, column: vscode.ViewColumn | undefined): Promise<number | undefined> {
  const key = uri.toString();
  // Only the editor in the group of the swapped tab: a text editor of the file in another group keeps its cursor.
  const find = (): vscode.TextEditor | undefined =>
    [vscode.window.activeTextEditor, ...vscode.window.visibleTextEditors].find(
      (e) => e?.document.uri.toString() === key && (column === undefined || e.viewColumn === column),
    );
  const editor =
    find() ??
    (await new Promise<vscode.TextEditor | undefined>((resolve) => {
      const done = (found: vscode.TextEditor | undefined): void => {
        clearTimeout(timer);
        subscription.dispose();
        resolve(found);
      };
      const subscription = vscode.window.onDidChangeActiveTextEditor((e) => {
        if (e?.document.uri.toString() === key && (column === undefined || e.viewColumn === column)) done(e);
      });
      const timer = setTimeout(() => done(find()), 1_000);
    }));
  if (!editor) return undefined;
  const target = new vscode.Position(Math.min(line, Math.max(0, editor.document.lineCount - 1)), 0);
  editor.selection = new vscode.Selection(target, target);
  // VS Code keeps up to 5 lines above the line for its sticky scroll headers (editor.stickyScroll): the line is the first
  // one below them.
  editor.revealRange(new vscode.Range(target, target), vscode.TextEditorRevealType.AtTop);
  return target.line;
}

// ----- markdown: WYSIWYG, Split, commands (v0.2.0, P6; contract §9) -----

/** WYSIWYG is off above this many characters or top-level blocks (contract §9.3). */
const MD_WYSIWYG_MAX_CHARS = 200_000;
const MD_WYSIWYG_MAX_BLOCKS = 3_000;
/** (0.2.4) Text edit in the panel is off above this many characters: the whole text replaced by another one still fits in one edit (EDIT_LIMITS.mdChars). */
const MD_TEXT_MAX_CHARS = 2_000_000;
/** (0.2.4) A change from outside reaches Text edit after this pause (nothing is rendered for it). */
const MD_TEXT_UPDATE_MS = 20;
/** (0.2.4) Text edit: above this many characters the headings are read again only after this pause in the typing. */
const MD_HEADINGS_LARGE_CHARS = 300_000;
const MD_HEADINGS_PAUSE_MS = 2_000;
const MD_TOO_LARGE = 'This file is too large for Edit mode. Use Text edit to change the Markdown source.';
/** (0.2.1, B2) Above the weight limit (tables and lists count more than paragraphs, see markdownWeight) WYSIWYG is off too. */
const MD_TOO_HEAVY = `This file is too heavy for Edit mode (limit ${MD_WEIGHT_LIMIT.toLocaleString('en-US')} weight points: a paragraph is 1, a table row about 1.5). Use Text edit to change the Markdown source.`;
const MD_OTHER_PARTS = 'This change would also change other parts of the file; it was not applied.';
const MD_MOVE_REFUSED = 'It cannot go there: in the file it would become a part of the text beside it. Nothing was moved.';
/** `onWillSaveTextDocument` waits this long for the webview's last typing; then the save goes on without it. */
const MD_FLUSH_TIMEOUT_MS = 1_000;
/** (0.2.1 B5) How long Save waits for a cell editor to commit its draft. */
const SHEET_FLUSH_TIMEOUT_MS = 2_000;
/** After a change that leaves the document clean (a reload from disk), the fidelity check runs again after this pause. */
const MD_FIDELITY_RECHECK_MS = 300;
const MD_NOT_SAVED_YET = 'FileStudio: Your last typing was not saved yet.';
const MD_TEXT_EDIT_NOT_FLUSHED = "FileStudio: Your last typing is not in the file yet, so the tab stays open. Try VS Code's text editor again.";

/** Result of checkTextFidelity as the Markdown view keeps it (contract §8.6, D-072). */
interface MdFidelity {
  /** The first check has not finished: not editable (D-072). A re-check keeps the old verdict (edits wait for it). */
  pending: boolean;
  ok: boolean;
  /** "Edit anyway" was chosen for this document session. */
  accepted: boolean;
  blocked?: string;
  canEditAnyway?: { title: string; details: string[] };
}

/** What all panels of one Markdown document share: the fidelity verdict. (The queue lives in its EditGateDoc.) */
interface MdDocState {
  fidelity: MdFidelity;
  /** Number of the newest fidelity check (an older one that finishes later is dropped). */
  seq: number;
  started: boolean;
  /** A re-check is scheduled or running: edits wait for it (never judged against a stale verdict). */
  recheck?: { timer: ReturnType<typeof setTimeout> | undefined; done: Promise<void>; finish: () => void };
  /** Recomputes the edit state of the document and tells its panels (set by the panels). */
  refreshers: Set<() => Promise<unknown>>;
}

const mdDocStates = new WeakMap<vscode.TextDocument, MdDocState>();

function mdDocState(document: vscode.TextDocument): MdDocState {
  let state = mdDocStates.get(document);
  if (!state) {
    state = { fidelity: { pending: true, ok: false, accepted: false }, seq: 0, started: false, refreshers: new Set() };
    mdDocStates.set(document, state);
  }
  return state;
}

async function refreshMdDocument(state: MdDocState): Promise<void> {
  const first = [...state.refreshers][0];
  if (first) await first();
}

/** Runs checkTextFidelity and stores the verdict. An earlier "Edit anyway" is kept only when the verdict did not change. */
async function runMdFidelityCheck(document: vscode.TextDocument, state: MdDocState): Promise<void> {
  const seq = ++state.seq;
  let result: TextFidelity;
  try {
    result = await checkTextFidelity(document);
  } catch (err) {
    logError(`[markdown] The fidelity check of ${document.uri.toString(true)} failed`, err);
    result = { ok: false, canEditAnyway: { title: EDIT_TEXT.fidelityTitle, details: [EDIT_TEXT.fidelityUnreadable] } };
  }
  if (seq !== state.seq) return; // a newer check is on its way
  const before = state.fidelity;
  const same =
    !before.pending &&
    before.ok === result.ok &&
    before.blocked === result.blocked &&
    JSON.stringify(before.canEditAnyway) === JSON.stringify(result.canEditAnyway);
  state.fidelity = {
    pending: false,
    ok: result.ok,
    accepted: same ? before.accepted : false,
    ...(result.blocked === undefined ? {} : { blocked: result.blocked }),
    ...(result.canEditAnyway === undefined ? {} : { canEditAnyway: result.canEditAnyway }),
  };
  if (!same) getLog().info(`[markdown] ${document.uri.toString(true)}: save check ${result.ok ? 'ok' : result.blocked ? 'blocked' : 'needs "Edit anyway"'}`);
  await refreshMdDocument(state);
}

/** The first check of a document (started by its first panel). */
function startMdFidelityCheck(document: vscode.TextDocument, state: MdDocState): void {
  if (state.started) return;
  state.started = true;
  void runMdFidelityCheck(document, state);
}

/**
 * A content change that leaves the document clean was not typed in an editor: VS Code reloaded the file from disk (or
 * Revert File). The save check runs again; edits wait for it (D-072).
 */
function scheduleMdFidelityRecheck(document: vscode.TextDocument, state: MdDocState): void {
  if (!state.started) return;
  let recheck = state.recheck;
  if (!recheck) {
    let finish: () => void = () => undefined;
    const done = new Promise<void>((resolve) => (finish = resolve));
    recheck = { timer: undefined, done, finish };
    state.recheck = recheck;
  }
  if (recheck.timer !== undefined) clearTimeout(recheck.timer);
  const current = recheck;
  current.timer = setTimeout(() => {
    current.timer = undefined;
    runMdFidelityCheck(document, state)
      .catch((err: unknown) => logError('[markdown] The fidelity re-check failed', err))
      .finally(() => {
        if (current.timer !== undefined) return; // another change came while the check ran: its timer finishes it
        if (state.recheck === current) state.recheck = undefined;
        current.finish();
      });
  }, MD_FIDELITY_RECHECK_MS);
}

/**
 * The edit state of a Markdown document: kill switch and read-only state (task toggles and WYSIWYG), then the save
 * fidelity (WYSIWYG only; task toggles are exempt). Fidelity pending / not accepted / blocked keep `editable: true`
 * (the checkboxes work) but leave `kinds` empty with the `code` and the reason, so only WYSIWYG is read-only.
 */
async function markdownEditState(document: vscode.TextDocument): Promise<EditState> {
  const gate = await checkEditable('markdown', document.uri, {}, document);
  if (!gate.ok) return editStateOf(gate, []);
  const fidelity = mdDocState(document).fidelity;
  const text = documentGate({ fidelity });
  if (text.ok) return { editable: true, kinds: ['mdText'] };
  return {
    editable: true,
    kinds: [],
    code: text.code,
    reason: fidelity.pending ? EDIT_TEXT.checking : text.reason,
    ...(!fidelity.pending && !fidelity.accepted && fidelity.canEditAnyway ? { canEditAnyway: fidelity.canEditAnyway } : {}),
  };
}

/** Whether WYSIWYG can be used for `source` (size limits only; `blockCount` when known). */
function mdLimitsOf(source: string, blockCount?: number, weight?: number): MdLimits {
  if (source.length > MD_WYSIWYG_MAX_CHARS || (blockCount !== undefined && blockCount > MD_WYSIWYG_MAX_BLOCKS)) {
    return { wysiwyg: false, reason: MD_TOO_LARGE, ...(source.length > MD_TEXT_MAX_CHARS ? { text: false } : {}) };
  }
  if (weight !== undefined && weight > MD_WEIGHT_LIMIT) return { wysiwyg: false, reason: MD_TOO_HEAVY, weight };
  return weight === undefined ? { wysiwyg: true } : { wysiwyg: true, weight };
}

/** (0.2.2) The mode of each Markdown panel, for the test API. */
const mdViewModes = new WeakMap<ViewerSession, () => MarkdownMode>();

/** (0.2.4) Sends the typing a Markdown panel still holds; false when it did not arrive in time. Used before its tab is swapped (reopenAsText). */
const mdFlushers = new Map<ViewerSession, () => Promise<boolean>>();

/** (0.2.4) Whether Text edit can be shown in the panel: not with the kill switch. A read-only file is shown, not editable. */
function mdTextShown(state: EditState): boolean {
  return state.editable || state.code === 'readOnly';
}

/** Whether the edit state allows showing the WYSIWYG editor (read-only while the save check is open: "Edit anyway"). */
function mdWysiwygShown(state: EditState): boolean {
  return state.editable && (state.kinds?.includes('mdText') === true || state.code === 'fidelity');
}

// ----- markdown: save a diagram (0.2.1, D5), show it in its own tab (0.2.2, M6) -----

/**
 * The webview sends a Mermaid diagram as an image (SVG text or PNG bytes). The user picks the file; it always gets the
 * right extension, is checked to be what it claims to be, and never goes over the Markdown file itself. Nothing in the
 * Markdown document changes.
 */
async function saveDiagramImage(documentUri: vscode.Uri, msg: MessageOf<'saveDiagram'>): Promise<void> {
  const ext = msg.format;
  const bytes = decodeDiagramImage(msg.format, msg.data);
  if (!bytes) {
    void vscode.window.showErrorMessage('FileStudio could not save the diagram: the image is not valid. Nothing was saved.');
    return;
  }
  const name = msg.name.replace(/[\\/:*?"<>|\u0000-\u001f]+/g, '-').replace(/\.(svg|png)$/i, '').trim() || 'diagram';
  let target = await vscode.window.showSaveDialog({
    defaultUri: vscode.Uri.joinPath(documentUri, '..', `${name}.${ext}`),
    filters: ext === 'svg' ? { 'SVG image': ['svg'] } : { 'PNG image': ['png'] },
    saveLabel: 'Save diagram',
    title: `Save the diagram as ${ext.toUpperCase()}`,
  });
  if (!target) return;
  try {
    if (!target.path.toLowerCase().endsWith(`.${ext}`)) {
      // The save dialog asked about the name without the extension: a file with the extension may already exist.
      target = target.with({ path: `${target.path}.${ext}` });
      const exists = await vscode.workspace.fs.stat(target).then(
        () => true,
        () => false,
      );
      if (exists) {
        void vscode.window.showErrorMessage(`FileStudio did not save the diagram: ${path.posix.basename(target.path)} already exists. Choose another name.`);
        return;
      }
    }
    if (target.toString() === documentUri.toString()) {
      void vscode.window.showErrorMessage('FileStudio did not save the diagram: it would replace the Markdown file.');
      return;
    }
    await vscode.workspace.fs.writeFile(target, bytes);
    void vscode.window.showInformationMessage(`Diagram saved as ${path.posix.basename(target.path)}.`);
  } catch (err) {
    logError(`[markdown] Could not save a diagram of ${documentUri.toString(true)}`, err);
    void vscode.window.showErrorMessage(`FileStudio could not save the diagram: ${errorMessageOf(err)}`);
  }
}

// ----- markdown: add a picture (0.2.5) -----

/** The file extensions of a picture by its first bytes (the first one is for a new file); undefined = not a picture Markdown shows everywhere. */
function pictureExtensions(bytes: Uint8Array): string[] | undefined {
  const head = Buffer.from(bytes.subarray(0, 12)).toString('latin1');
  if (head.startsWith('\x89PNG\r\n\x1a\n')) return ['png'];
  if (head.startsWith('\xff\xd8\xff')) return ['jpg', 'jpeg', 'jpe', 'jfif'];
  if (/^GIF8[79]a/.test(head)) return ['gif'];
  if (/^RIFF[^]{4}WEBP$/.test(head)) return ['webp'];
  return undefined;
}

/** A path as the address of a Markdown link: letters and digits stay, everything with a meaning in a link, in Markdown or in HTML is encoded. */
function mdPictureAddress(relative: string, ascii: boolean): string {
  const unsafe = ascii ? /[^\w.~/-]/gu : /[^\p{L}\p{M}\p{N}_.~/-]/gu;
  return relative.replace(unsafe, (ch) => [...Buffer.from(ch)].map((b) => `%${b.toString(16).toUpperCase().padStart(2, '0')}`).join(''));
}

/** Pictures are written one after another: a virtual file system cannot "create only when new", so two at once could take the same name. */
const pictureQueue = new SerialQueue();

/** Writes a new file in the folder; a name that is taken gets a number. Never replaces a file, also when two are written at once. */
async function writeNewPicture(folder: vscode.Uri, base: string, ext: string, bytes: Uint8Array): Promise<vscode.Uri> {
  for (let n = 0; n < 1000; n++) {
    const target = vscode.Uri.joinPath(folder, `${base}${n ? `-${n}` : ''}.${ext}`);
    if (target.scheme !== 'file') {
      const taken = await vscode.workspace.fs.stat(target).then(
        () => true,
        () => false,
      );
      if (taken) continue;
      await vscode.workspace.fs.writeFile(target, bytes);
      return target;
    }
    let file;
    try {
      file = await openFileHandle(target.fsPath, 'wx');
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code === 'EEXIST') continue;
      throw err;
    }
    try {
      await file.writeFile(bytes);
      await file.close();
    } catch (err) {
      await file.close().catch(() => {});
      await fsp.unlink(target.fsPath).catch(() => {}); // the half written file is ours
      throw err;
    }
    return target;
  }
  throw new Error('there are too many pictures with this name in the folder');
}

/** The pasted or picked picture as a link. A picked file that is in the workspace folder of the document, or below its own folder, is linked where it is. */
async function addMdPicture(
  document: vscode.TextDocument,
  msg: MessageOf<'addPicture'>,
  refused: () => Promise<string | undefined>,
): Promise<Omit<Extract<HostMessage, { type: 'mdPicture' }>, 'type'>> {
  const reason = await refused();
  if (reason) return { text: reason };
  const folder = vscode.Uri.joinPath(document.uri.with({ query: '', fragment: '' }), '..');
  const tooLarge = `The picture is larger than ${MD_PICTURE_MAX_BYTES / 1024 / 1024} MB. Nothing was added.`;
  let bytes: Uint8Array;
  let name = msg.name ?? '';
  let picked: vscode.Uri | undefined;
  if (msg.data === undefined) {
    picked = (
      await vscode.window.showOpenDialog({
        defaultUri: folder,
        canSelectMany: false,
        filters: { Pictures: ['png', 'jpg', 'jpeg', 'gif', 'webp'] },
        openLabel: 'Insert picture',
        title: 'Insert a picture',
      })
    )?.[0];
    if (!picked) return { text: '' };
    if ((await vscode.workspace.fs.stat(picked)).size > MD_PICTURE_MAX_BYTES) return { text: tooLarge };
    bytes = await vscode.workspace.fs.readFile(picked);
    name = path.posix.basename(picked.path);
  } else bytes = Buffer.from(msg.data, 'base64');
  if (bytes.length > MD_PICTURE_MAX_BYTES) return { text: tooLarge };
  const extensions = pictureExtensions(bytes);
  if (!extensions) return { text: 'This is not a PNG, JPEG, GIF or WebP picture. Nothing was added.' };
  const again = picked && (await refused()); // the dialog may have been open for a long time
  if (again) return { text: again };

  const relativeTo = (uri: vscode.Uri): string | undefined => {
    if (uri.scheme !== folder.scheme || uri.authority !== folder.authority) return undefined;
    if (uri.scheme !== 'file') return path.posix.relative(folder.path, uri.path);
    const relative = path.relative(folder.fsPath, uri.fsPath);
    return path.isAbsolute(relative) ? undefined : relative.split(path.sep).join('/');
  };
  const home = vscode.workspace.getWorkspaceFolder(document.uri);
  const near = picked && relativeTo(picked);
  const linked = near && (!near.startsWith('../') || (home && home === vscode.workspace.getWorkspaceFolder(picked!)));
  const parts = /^(.*?)(?:\.([^.]*))?$/s.exec(name)!;
  let relative: string;
  let text: string;
  if (linked) {
    relative = near;
    text = `Added a link to “${name}”.`;
  } else {
    const base = parts[1]
      .replace(/[\\/:*?"<>|\p{C}]+/gu, '-')
      .slice(0, 100)
      .replace(/^[. ]+|[. ]+$/g, '')
      .replace(/^(?:con|prn|aux|nul|com\d|lpt\d)(?=\.|$)/i, '$&-');
    const ext = extensions.find((e) => e === parts[2]?.toLowerCase()) ?? extensions[0];
    const saved = path.posix.basename((await pictureQueue.run(() => writeNewPicture(folder, base || 'image', ext, bytes))).path);
    relative = saved;
    text = `Picture saved as “${saved}” beside this file. Undo removes the link, not the file.`;
  }
  const make = (ascii: boolean): { src: string; alt: string; markdown: string } => {
    const src = mdPictureAddress(relative, ascii);
    const alt = parts[1].replace(ascii ? /[^\x20-\x7b\x7d\x7e]+/g : /[|\p{C}]+/gu, ' ').trim() || 'image';
    return { src, alt, markdown: `![${mdLinkText(alt)}](${src})` };
  };
  const link = make(false);
  return { text, link: (await unencodableText(document, [{ text: link.markdown }])) ? make(true) : link };
}

/**
 * The open diagram tabs, by document and diagram number. `source` is what the tab shows: a snapshot. An edit of the
 * Markdown text does not change it, and it stays open when the Markdown tab closes; "Open in a new tab" on the same
 * diagram shows the tab again, with the diagram as it is then.
 */
const diagramTabs = new Map<string, { session: ViewerSession; source: string }>();

/** Shows one Mermaid diagram in its own tab: the page and the policy of the Preview, no folder but the bundled ones, nothing to edit. */
function openDiagramTab(extensionUri: vscode.Uri, documentUri: vscode.Uri, msg: MessageOf<'openDiagram'>, column: vscode.ViewColumn | undefined): void {
  const key = `${documentUri.toString()}#${msg.index}`;
  const fileName = fileNameOf(documentUri);
  const send = (tab: { session: ViewerSession; source: string }): void =>
    tab.session.post({ type: 'diagram', fileName, index: msg.index, source: tab.source });
  const open = diagramTabs.get(key);
  if (open) {
    if (open.source !== msg.source) {
      open.source = msg.source;
      if (open.session.isReady) send(open);
    }
    open.session.panel.reveal();
    return;
  }
  const title = `Diagram ${msg.index} - ${fileName}`;
  const panel = vscode.window.createWebviewPanel('fileStudio.diagram', title, column ?? vscode.ViewColumn.Active, {
    ...webviewOptions(baseResourceRoots(extensionUri)),
    retainContextWhenHidden: true,
  });
  const session = new ViewerSession(panel, documentUri, 'markdown', (m) => {
    if (m.type === 'ready') return send(tab);
    if (m.type === 'saveDiagram') return saveDiagramImage(documentUri, m);
    return handleCommonMessage(session, m, { allowLocal: true, ...mdLinkOpener(documentUri) });
  });
  const tab = { session, source: msg.source };
  diagramTabs.set(key, tab);
  session.onDispose({ dispose: () => diagramTabs.delete(key) });
  panel.webview.html = getHtml(panel.webview, extensionUri, 'markdown', title);
}

/** One Markdown preview panel: renders on 'ready', re-renders (debounced) on change, applies task toggles and WYSIWYG edits. */
class MarkdownView {
  private readonly session: ViewerSession;
  private readonly rerender: Debounced;
  /** (0.2.4) The same for Text edit, which draws nothing: only the text and the headings are sent. */
  private readonly sendText: Debounced;
  /** (0.2.4) Text edit in a large file: finding the headings takes a while on this thread, so it waits for a longer pause. */
  private readonly headings: Debounced;
  /** (0.2.4) The characters of the last flush that the encoding of the file cannot hold, for the user ('' = none). */
  private lost = '';
  /** (0.2.4) `setMode` was received and is not done yet: the page may already hold typing of the new mode. */
  private switching = false;
  /**
   * Our own change that is on its way (a task toggle or a WYSIWYG edit): the text the document will have. The change
   * event that brings exactly this text is ours (compared by text, not by "+1": two panels, undo and typing between
   * cannot mix it up). A toggle pushes the new rendering at once; a WYSIWYG edit is answered first, then pushed.
   */
  private own: { text: string; kind: 'toggle' | 'md' } | undefined;
  /**
   * Task checkboxes of the last rendering sent to the webview, by line, and the version it was made from. The webview
   * only knows versions it got from us, so a toggle for the current version is checked against exactly what it showed.
   */
  private rendered: { version: number; tasks: Map<number, TaskMarker> } | undefined;
  /**
   * (v0.2.0) Whether FileStudio may change the document (SHARED: EDIT GATE: kill switch, VS Code's read-only state).
   * Not editable: task toggles are refused and the webview disables them (`readOnly` = !editable).
   */
  private editState: EditState = { editable: true, kinds: [] };
  /** The document's edit gate entry, shared by all its panels (queue, state, settings listener). */
  private readonly gate: EditGateHandle;
  /** The first edit-state check; 'ready' waits for it, so the init already says whether the checkboxes work. */
  private readonly firstEditStateCheck: Promise<EditState>;
  /** Set when the first check is done: later changes of the state go to the webview at once. */
  private editStateKnown = false;
  /** (v0.2.0, P6) What this panel shows (the toolbar choice); starts with fileStudio.markdown.defaultMode. */
  private mode: MarkdownMode;
  /** (0.2.2) Set when the way back from Text edit made this view; the first init carries it, then it is cleared. */
  private back: MdReturn | undefined;
  /** (0.2.2) The Edit mode editor did not load and the page is loaded again; the next init says so, then it is cleared. */
  private reloaded = false;
  /** (0.2.2) Set when a link opened this view: the heading or line to show after the first init. */
  private link: Extract<HostMessage, { type: 'scrollToFragment' }> | undefined;
  private readonly docState: MdDocState;
  /** The size limits of the last rendering (an edit is refused when WYSIWYG is not allowed for the document any more). */
  private limits: MdLimits = { wysiwyg: true };
  /** WYSIWYG: flush requests the webview has not answered yet. */
  private flushId = 0;
  private readonly flushes = new Map<number, (ok: boolean) => void>();
  /** The save as HTML that runs, and what takes the page's answer ('' = it failed). */
  private exporting: { id: number; done: (html: string) => void } | undefined;
  private exportId = 0;
  /** WYSIWYG: `edit` jobs queued or running (a `flushed` waits for them). */
  private readonly editJobs = new Set<Promise<void>>();

  constructor(
    private readonly document: vscode.TextDocument,
    panel: vscode.WebviewPanel,
    private readonly extensionUri: vscode.Uri,
  ) {
    this.session = new ViewerSession(panel, document.uri, 'markdown', (msg) => this.onMessage(msg));
    // (0.2.2) Made by the way back from Text edit: the mode and the line the user left in.
    this.back = mdReturnTake(document.uri);
    this.link = mdLinkTake(document.uri);
    this.mode = this.back?.mode ?? (this.link ? 'preview' : markdownMode(document.uri));
    if (this.back) getLog().info(`[markdown] ${this.session.fileName}: back from Text edit (mode ${this.back.mode}, top line ${this.back.line ?? 'not known'})`);
    mdViewModes.set(this.session, () => this.mode);
    this.docState = mdDocState(document);
    if (this.docState.refreshers.size === 0) {
      // The first panel of this document (again): the save check is made once per open, so start from "pending".
      this.docState.fidelity = { pending: true, ok: false, accepted: false };
      this.docState.started = false;
      this.docState.seq++;
    }
    this.rerender = debounce(() => this.pushUpdate(), TEXT_DEBOUNCE_MS);
    this.session.onDispose(this.rerender);
    this.sendText = debounce(() => this.pushUpdate(), MD_TEXT_UPDATE_MS);
    this.session.onDispose(this.sendText);
    this.headings = debounce(() => this.pushUpdate(), MD_HEADINGS_PAUSE_MS);
    this.session.onDispose(this.headings);
    mdFlushers.set(this.session, async () => !this.mayHoldTyping() || (await this.requestFlush()));
    this.session.onDispose({ dispose: () => mdFlushers.delete(this.session) });
    this.session.onDispose(onTextDocumentChanged(document, () => this.onDocumentChanged()));
    this.session.onDispose(vscode.workspace.onDidChangeConfiguration((e) => this.onPreviewSettings(e)));
    mdWidthFollowers.add(this.sendPreviewSettings);
    this.session.onDispose({ dispose: () => mdWidthFollowers.delete(this.sendPreviewSettings) });
    // (v0.2.0) Kill switch + read-only through the edit gate; its one settings listener re-checks every open document.
    this.gate = attachEditGateDoc(
      {
        format: 'markdown',
        uri: document.uri,
        computeEditState: () => markdownEditState(document),
        version: () => document.version,
        dirty: () => document.isDirty,
      },
      (state) => this.setEditState(state, this.editStateKnown),
    );
    this.session.onDispose(this.gate);
    const refresh = (): Promise<unknown> => this.gate.doc.refresh();
    this.docState.refreshers.add(refresh);
    this.session.onDispose({ dispose: () => this.docState.refreshers.delete(refresh) });
    this.session.editHandlers = {
      version: () => document.version,
      onEdit: (msg) => this.onEdit(msg),
      onEditAnyway: () => this.onEditAnyway(),
      onCommand: (msg) => this.onCommand(msg),
      onSetMode: (msg) => this.onSetMode(msg),
      onFlushed: (msg) => this.onFlushed(msg),
    };
    // Edit mode: Save All / auto save ask the editor to flush.
    this.session.onDispose(vscode.workspace.onWillSaveTextDocument((e) => this.onWillSave(e)));
    // "Save with Encoding" may have given the file an encoding that holds what is still only in the page.
    this.session.onDispose(vscode.workspace.onDidSaveTextDocument((saved) => void (saved === document && this.lost && this.mayHoldTyping() && this.requestFlush())));
    this.session.onDispose(onTextDocumentChanged(document, () => this.onCleanChange()));
    this.session.onDispose({ dispose: () => this.endFlushes() });
    this.session.onDispose({ dispose: () => this.exporting?.done('') });
    startMdFidelityCheck(document, this.docState);
    this.firstEditStateCheck = this.refreshEditState(false);
  }

  private onMessage(msg: WebviewMessage): Promise<void> | void {
    switch (msg.type) {
      case 'ready':
        this.exporting?.done(''); // the page that was asked is gone
        return this.firstEditStateCheck.then(() => this.sendInit());
      case 'toggleTask':
        return this.toggleTask(msg);
      case 'setFullWidth':
        void mdMemory?.update(MD_FULL_WIDTH_KEY, msg.on);
        for (const follow of mdWidthFollowers) if (follow !== this.sendPreviewSettings) follow();
        return;
      case 'setTocWidth':
        void mdMemory?.update(MD_TOC_WIDTH_KEY, msg.width ?? undefined);
        for (const follow of mdWidthFollowers) if (follow !== this.sendPreviewSettings) follow();
        return;
      case 'saveDiagram':
        return saveDiagramImage(this.document.uri, msg);
      case 'mdTool':
      case 'mdFrontSave':
        return this.gate.doc.queue.run(() => this.runTool(msg)).catch((err) => {
          logError(`[markdown] Could not run "${msg.type === 'mdTool' ? msg.op : 'front matter'}" on ${this.session.fileName}`, err);
          this.session.post({ type: 'mdToolResult', text: EDIT_TEXT.internal, refused: true }); // the page waits for an answer
        });
      case 'mdExport':
        return this.exportHtml();
      case 'mdCheckLinks':
        return this.checkLinks();
      case 'mdFront': {
        const front = markdownFrontMatter(this.document.getText());
        this.session.post({ type: 'mdFrontFields', version: this.document.version, fields: [], ...front });
        return;
      }
      case 'mdExported':
        if (this.exporting?.id === msg.id) this.exporting.done(msg.html);
        return;
      case 'addPicture':
        return this.addPicture(msg);
      case 'openDiagram':
        return openDiagramTab(this.extensionUri, this.document.uri, msg, this.session.panel.viewColumn);
      case 'reloadPage':
        this.mode = msg.mode ?? 'wysiwyg';
        getLog().warn(`[markdown] ${this.session.fileName}: the editor of ${this.mode === 'text' ? 'Text edit' : 'Edit mode'} did not load; loading the page again`);
        this.back = { mode: this.mode, line: msg.line, back: false, column: this.session.panel.viewColumn };
        this.reloaded = true;
        return this.session.reload(getHtml(this.session.webview, this.extensionUri, 'markdown', this.session.fileName));
      default:
        // A link to this very document (readme.md#usage) scrolls the preview instead of opening the source.
        return handleCommonMessage(this.session, msg, {
          allowLocal: true,
          onSameDocument: (fragment) => this.session.post({ type: 'scrollToFragment', fragment }),
          ...mdLinkOpener(this.document.uri),
        });
    }
  }

  // ----- rendering -----

  /**
   * What the webview gets for the current text. In WYSIWYG mode the HTML is left out ('') and the blocks go along;
   * otherwise the HTML. A mode that cannot be used now (too large, editing off, wrong encoding) falls back to Preview.
   */
  private render(): MdPayload | undefined {
    const source = this.document.getText();
    const version = this.document.version;
    try {
      let limits = mdLimitsOf(source);
      let blocks: MdBlock[] | undefined;
      // The block count is needed in WYSIWYG and when the file has more lines than the block limit (every block has at
      // least one line of its own, so a file with fewer lines is always under the limit: Preview opens without
      // parsing the document for blocks nobody asked for).
      const countBlocks = this.mode === 'wysiwyg' || (this.mode === 'preview' && this.document.lineCount > MD_WYSIWYG_MAX_BLOCKS);
      if (limits.wysiwyg && countBlocks) {
        blocks = markdownBlocks(source, { contextCheck: this.mode === 'wysiwyg' });
        limits = mdLimitsOf(source, blocks.filter((block) => block.kind !== 'gap').length, markdownWeight(source, blocks));
        if (!limits.wysiwyg) blocks = undefined;
      }
      if (this.mode === 'wysiwyg' && !(limits.wysiwyg && mdWysiwygShown(this.editState))) {
        getLog().info(`[markdown] ${this.session.fileName}: Edit mode is not available (${limits.reason ?? this.editState.reason ?? 'editing is off'}); showing the preview`);
        this.mode = 'preview';
        blocks = undefined;
      }
      if (this.mode === 'text' && !(limits.text !== false && mdTextShown(this.editState))) this.mode = 'preview';
      this.limits = limits;
      const eol: '\n' | '\r\n' = this.document.eol === vscode.EndOfLine.CRLF ? '\r\n' : '\n';
      const base: Pick<MdPayload, 'source' | 'version' | 'eol' | 'limits' | 'resourceBase' | 'preview'> = {
        source,
        version,
        eol,
        limits,
        preview: mdPreviewSettings(this.document),
        ...(this.document.uri.scheme === 'untitled' ? {} : { resourceBase: resourceBaseOf(this.document.uri, this.session.webview) }),
      };
      if (this.mode === 'wysiwyg') {
        this.rendered = undefined;
        return { ...base, html: '', toc: markdownHeadings(source), blocks: blocks ?? [] };
      }
      if (this.mode === 'text') {
        this.rendered = undefined;
        return { ...base, mode: 'text', html: '', toc: markdownHeadings(source) };
      }
      const result = renderMarkdown(source, {
        ...mdRenderSettings(this.document.uri),
        resolveResource: (href: string) => resolveMarkdownResource(href, this.document.uri, this.session.webview),
      });
      this.rendered = { version, tasks: new Map((result.tasks ?? []).map((task) => [task.line, task])) };
      return { ...base, html: result.html, toc: result.toc };
    } catch (err) {
      this.session.postError(`Could not render "${this.session.fileName}"`, err);
      return undefined;
    }
  }

  private sendInit(): void {
    const rendered = this.render();
    if (!rendered) return;
    const back = this.back;
    this.back = undefined;
    const reloaded = this.reloaded;
    this.reloaded = false;
    this.session.post({
      type: 'init',
      kind: 'markdown',
      fileName: this.session.fileName,
      ...rendered,
      mode: this.mode,
      readOnly: !this.editState.editable,
      editState: this.editState,
      ...(back?.line === undefined ? {} : { startLine: back.line }),
      ...(back ? { returnMode: back.mode } : {}),
      ...(reloaded ? { reloaded } : {}),
    });
    const link = this.link;
    this.link = undefined;
    if (link?.fragment) this.session.post({ ...link, opened: true });
  }

  private readonly sendPreviewSettings = (): void => {
    if (this.session.isReady) this.session.post({ type: 'previewSettings', preview: mdPreviewSettings(this.document) });
  };

  /** (0.2.2) A preview setting changed. Edit mode uses only the font: the switch to Preview renders with the other ones. */
  private onPreviewSettings(e: vscode.ConfigurationChangeEvent): void {
    const changed = (settings: string[]): boolean => settings.some((setting) => e.affectsConfiguration(setting, this.document));
    if (this.mode !== 'preview') {
      if (changed(MD_FONT_SETTINGS)) this.sendPreviewSettings();
      return;
    }
    if (!changed(MD_PREVIEW_SETTINGS)) return;
    this.rerender.cancel();
    this.pushUpdate();
  }

  /**
   * Checks again whether FileStudio may change the document (kill switch, read-only; SHARED: EDIT GATE). With `push`,
   * a change goes to the webview at once (a settings change, a file made read-only since the last check), so its task
   * checkboxes follow. Resolves with the state just computed; never rejects.
   */
  private async refreshEditState(push: boolean): Promise<EditState> {
    const state = await this.gate.doc.refresh();
    this.setEditState(this.gate.doc.state ?? state, push);
    this.editStateKnown = true;
    return state;
  }

  private setEditState(state: EditState, push: boolean): void {
    if (JSON.stringify(state) === JSON.stringify(this.editState)) return;
    const wasEditable = this.editState.editable;
    this.editState = state;
    if (state.editable !== wasEditable) {
      const name = this.session.fileName;
      getLog().info(
        state.editable
          ? `[markdown] ${name} can be changed again (no longer read-only)`
          : state.code === 'readOnly'
            ? `[markdown] ${name} is read-only: its task checkboxes are disabled`
            : `[markdown] ${name}: ${state.reason ?? 'not editable'} Its task checkboxes are disabled.`,
      );
    }
    // Only the state changed: a small message, not a second rendering of the whole document (0.2.0 fix round).
    if (push && this.session.isReady) this.session.post({ type: 'editState', state });
  }

  /** Sends the current rendering: a cheap markdownUpdate when content is shown, otherwise a full init. */
  private pushUpdate(): void {
    this.headings.cancel();
    if (!this.session.isReady) return; // 'ready' will render the current text
    if (this.session.shown !== 'content') {
      this.sendInit();
      return;
    }
    const rendered = this.render();
    if (!rendered) return;
    this.session.post({
      type: 'markdownUpdate',
      ...rendered,
      readOnly: !this.editState.editable,
      editState: this.editState,
    });
  }

  private onDocumentChanged(): void {
    const own = this.own;
    if (own !== undefined && this.document.getText() === own.text) {
      if (own.kind === 'toggle') {
        // Our own toggle: the checkbox is already in its new state; send the new version right away so a quick second
        // toggle is not rejected as stale.
        this.own = undefined;
        this.rerender.cancel();
        this.pushUpdate();
      }
      // A WYSIWYG edit: applyMdEdit answers the edit first, then sends the update.
      return;
    }
    if (this.mode === 'text') this.sendText.schedule();
    else this.rerender.schedule();
  }

  /** A change that leaves the document clean was not typed in an editor (reload from disk, Revert): check the save again. */
  private onCleanChange(): void {
    if (!this.document.isDirty) scheduleMdFidelityRecheck(this.document, this.docState);
  }

  // ----- toolbar mode, Text edit -----

  private async onSetMode(msg: MessageOf<'setMode'>): Promise<void> {
    if (msg.mode === 'vscode') return this.openInVsCode(msg.line);
    let off = false;
    this.switching = true;
    try {
      // The settings and the read-only state are read again now: a mode that is off must not be shown.
      await this.refreshEditState(false);
      // Text edit without a place in the panel (kill switch, a very large file) is VS Code's own text editor.
      off = msg.mode === 'text' && !(mdLimitsOf(this.document.getText()).text !== false && mdTextShown(this.editState));
      if (!off) this.mode = msg.mode;
    } finally {
      this.switching = false;
    }
    if (off) return this.openInVsCode(msg.line);
    // Always answered with the current rendering (the mode may fall back to Preview: the update says why).
    this.rerender.cancel();
    this.pushUpdate();
  }

  /**
   * The SAME tab becomes VS Code's text editor (like Reopen as Text, which asks for the last typing first); the TextDocument is
   * shared, so nothing is lost. The user comes back with "Open with FileStudio" (0.2.2: Ctrl+Shift+V or the status bar item, in
   * the mode and at the line they left).
   */
  private async openInVsCode(line: number | undefined): Promise<void> {
    const uri = this.session.uri;
    const column = this.session.panel.viewColumn;
    const entry: MdReturn = { mode: this.mode, line, back: false, column };
    const key = uri.toString();
    const before = mdReturn.get(key);
    mdReturn.set(key, entry);
    if (!(await reopenAsText(uri, column))) {
      if (before) mdReturn.set(key, before);
      else mdReturn.delete(key);
      return;
    }
    if (line !== undefined) entry.revealed = await mdRevealLine(uri, line, column);
    mdReturnRefresh();
  }

  // ----- WYSIWYG edits -----

  private onEdit(msg: MessageOf<'edit'>): Promise<void> {
    // In the document's queue: edits, task toggles, undo / redo / save of all panels run one at a time (contract §3.1).
    const job = this.gate.doc.queue.run(() => this.applyMdEdit(msg));
    this.editJobs.add(job);
    const forget = (): void => {
      this.editJobs.delete(job);
    };
    job.then(forget, forget);
    return job;
  }

  /** Answers a rejected edit; the webview rolls back and (for the reasons that need it) reloads from the source. */
  private rejectMdEdit(msg: MessageOf<'edit'>, code: EditRejectCode, reason: string, refresh: boolean, lost?: string[]): void {
    getLog().info(`[markdown] Edit ${msg.editId} of ${this.session.fileName} refused (${code}): ${reason}`);
    this.session.rejectEdit(msg.editId, code, reason, undefined, lost);
    if (refresh) {
      this.rerender.cancel();
      this.pushUpdate();
    }
  }

  /**
   * Applies one WYSIWYG edit (contract §9.3) and always answers it with exactly one editResult: gate (kill switch,
   * read-only, fidelity), then synchronously version -> oldText -> line breaks -> verify -> one WorkspaceEdit.
   */
  private async applyMdEdit(msg: MessageOf<'edit'>): Promise<void> {
    const document = this.document;
    if (msg.intent.kind !== 'mdText') {
      this.rejectMdEdit(msg, 'invalid', EDIT_TEXT.invalid, false);
      return;
    }
    const { edits, raw } = msg.intent;
    const state = this.docState;
    // A re-check after a reload from disk is running: the edit is judged against its verdict (D-072).
    while (state.recheck) await state.recheck.done;
    const gate = await checkEditable('markdown', document.uri, { fidelity: state.fidelity }, document);
    if (!gate.ok) {
      this.rejectMdEdit(msg, gate.code, gate.reason, gate.code === 'fidelity' || gate.code === 'blocked');
      return;
    }
    const lost = await unencodableText(document, edits);
    if (lost !== undefined && !raw) {
      // Edit takes these characters out of its text and sends the rest again (mdwDropLost in viewer.js).
      const reason = lost.lost.length
        ? `Not in the file: ${lost.lost.slice(0, 5).join(' ')}${lost.lost.length > 5 ? ' …' : ''}, because it is saved as ${lost.encoding}, which cannot hold it. To use it, save the file as UTF-8 ("Save with Encoding").`
        : lost.reason;
      this.rejectMdEdit(msg, 'blocked', reason, false, lost.lost);
      return;
    }
    if (lost !== undefined) {
      this.lost = lost.lost.slice(0, 5).join(' ') + (lost.lost.length > 5 ? ' …' : '');
      const reason = this.lost
        ? `Not in the file: ${this.lost} (underlined), because it is saved as ${lost.encoding}. The rest of your typing is in the file. Remove what is underlined, or save the file as UTF-8 ("Save with Encoding").`
        : lost.reason;
      this.rejectMdEdit(msg, 'blocked', reason, false, lost.lost);
      return;
    }
    // No await from here to the applyEdit call (contract §3.2 step 4): the version check must hold when the edit is made.
    if (msg.baseVersion !== document.version) {
      this.rejectMdEdit(msg, 'stale', EDIT_TEXT.stale, true);
      return;
    }
    const text = document.getText();
    if (!raw && (text.length > MD_WYSIWYG_MAX_CHARS || !this.limits.wysiwyg)) {
      this.rejectMdEdit(msg, 'blocked', text.length > MD_WYSIWYG_MAX_CHARS ? MD_TOO_LARGE : (this.limits.reason ?? MD_TOO_LARGE), true);
      return;
    }
    for (const edit of edits) {
      if (edit.start < 0 || edit.end < edit.start || edit.end > text.length || text.slice(edit.start, edit.end) !== edit.oldText) {
        this.rejectMdEdit(msg, 'invalid', EDIT_TEXT.invalid, true);
        return;
      }
    }
    // VS Code stores the document's line break; the editor works with "\n" (or what it read): normalise the new text.
    const eol = document.eol === vscode.EndOfLine.CRLF ? '\r\n' : '\n';
    const fixed = edits.map((edit) => ({ ...edit, text: edit.text.replace(/\r\n|\r|\n/g, eol) }));
    let newText: string;
    try {
      newText = applyMdTextEdits(text, fixed);
    } catch (err) {
      getLog().info(`[markdown] Edit ${msg.editId} of ${this.session.fileName}: ${errorMessageOf(err)}`);
      this.rejectMdEdit(msg, 'invalid', EDIT_TEXT.invalid, true);
      return;
    }
    // (Text the user typed may change anything; the check is for what the Edit mode editor writes.)
    const verdict = raw ? { ok: true as const } : verifyMdEdit(text, fixed, newText, msg.intent.blocks);
    if (!verdict.ok) {
      getLog().warn(
        `[markdown] Edit ${msg.editId} of ${this.session.fileName} would change other parts of the file (` +
          verdict.bad.slice(0, 5).map((b) => `${b.kind} at line ${b.line + 1}`).join(', ') +
          '): refused',
      );
      this.rejectMdEdit(msg, 'blocked', msg.intent.blocks ? MD_MOVE_REFUSED : MD_OTHER_PARTS, true);
      return;
    }
    const workspaceEdit = new vscode.WorkspaceEdit();
    for (const edit of fixed) {
      workspaceEdit.replace(document.uri, new vscode.Range(document.positionAt(edit.start), document.positionAt(edit.end)), edit.text);
    }
    this.own = { text: newText, kind: 'md' };
    let applied = false;
    try {
      applied = await vscode.workspace.applyEdit(workspaceEdit);
    } catch (err) {
      logError(`[markdown] Could not apply edit ${msg.editId} to ${this.session.fileName}`, err);
    }
    this.own = undefined;
    if (!applied) {
      this.rejectMdEdit(msg, 'failed', EDIT_TEXT.failed, true);
      return;
    }
    if (document.getText() !== newText) {
      getLog().warn(`[markdown] Edit ${msg.editId} of ${this.session.fileName}: the document text is not the expected result`);
      if (raw) this.pushUpdate(); // before the answer: Text edit counts on "accepted" = exactly this text
    }
    this.session.post({ type: 'editResult', editId: msg.editId, accepted: true, version: document.version });
    if (raw && this.mode === 'text') {
      // Text edit has the text already: only the headings wait for a pause.
      (newText.length > MD_HEADINGS_LARGE_CHARS ? this.headings : this.rerender).schedule();
      return this.saveAfterEdit(msg);
    }
    // The rendering of a large document takes a while on this thread: first let what is waiting (keystrokes, other
    // extensions) have its turn, so the check of the edit and the rendering are two short pauses, not one long one. The
    // rendering is made from the document as it is then (a change in between is shown by it, nothing is lost).
    await new Promise<void>((resolve) => setImmediate(resolve));
    this.rerender.cancel();
    this.pushUpdate();
    await this.saveAfterEdit(msg);
  }

  private async saveAfterEdit(msg: MessageOf<'edit'>): Promise<void> {
    if (msg.then !== 'save') return;
    try {
      await this.document.save();
    } catch (err) {
      logError(`[markdown] Could not save ${this.session.fileName} after the edit`, err);
    }
  }

  // ----- tools and pictures (0.2.5) -----

  /** Table of contents / tidy a table: one WorkspaceEdit made here. For the page it is a change from outside, so it comes as an update. */
  private async runTool(msg: MessageOf<'mdTool' | 'mdFrontSave'>): Promise<void> {
    const document = this.document;
    const answer = (text: string, refused?: true): void => this.session.post({ type: 'mdToolResult', text, refused });
    while (this.docState.recheck) await this.docState.recheck.done;
    const gate = await checkEditable('markdown', document.uri, { fidelity: this.docState.fidelity }, document);
    if (!gate.ok) return answer(gate.reason, true);
    const { version } = document;
    const eol = document.eol === vscode.EndOfLine.CRLF ? '\r\n' : '\n';
    if (msg.type === 'mdFrontSave' && msg.version !== version) return answer(EDIT_TEXT.stale, true);
    const plan = msg.type === 'mdFrontSave' ? planMdFrontMatter(document.getText(), msg.changes, eol) : msg.op === 'footnote' ? planMdFootnote(document.getText(), msg.line, msg.ch ?? 0, eol) : (msg.op === 'toc' ? planMdToc : planMdTidyTable)(document.getText(), msg.line, eol);
    if ('reason' in plan) return answer(plan.reason, true);
    if (!plan.edits.length) return answer(plan.done);
    const lost = await unencodableText(document, plan.edits);
    if (lost) return answer(lost.reason, true);
    if (document.version !== version) return answer(EDIT_TEXT.stale, true);
    const edit = new vscode.WorkspaceEdit();
    for (const e of plan.edits) edit.replace(document.uri, new vscode.Range(document.positionAt(e.start), document.positionAt(e.end)), e.text);
    let applied = false;
    try {
      applied = await vscode.workspace.applyEdit(edit);
    } catch (err) {
      logError(`[markdown] Could not run "${msg.type === 'mdTool' ? msg.op : 'front matter'}" on ${this.session.fileName}`, err);
    }
    if (applied) {
      this.rerender.cancel();
      this.sendText.cancel();
      this.pushUpdate();
    }
    if (applied) answer(plan.done);
    else answer(EDIT_TEXT.failed, true);
  }

  private async checkLinks(): Promise<void> {
    try {
      const flushed = !this.mayHoldTyping() || (await this.requestFlush());
      const report = flushed ? await mdCheckLinks(this.document) : { broken: [], checked: 0, web: 0, skipped: 0, problem: 'Your last typing is not in the file yet. Try again.' };
      this.session.post({ type: 'mdLinkReport', ...report });
    } catch (err) {
      logError(`[markdown] Could not check the links of ${this.session.fileName}`, err);
      this.session.post({ type: 'mdLinkReport', broken: [], checked: 0, web: 0, skipped: 0, problem: EDIT_TEXT.internal });
    }
  }

  /** The document as one HTML file: cleaned and drawn by the page (DOMPurify, Mermaid), checked again and completed here. */
  private async exportHtml(): Promise<void> {
    if (this.exporting) return;
    const { document } = this;
    const id = ++this.exportId;
    this.exporting = { id, done: () => {} };
    let note = '';
    try {
      await saveAsNewFile(document.uri, { ext: 'html', name: 'HTML', what: 'an HTML file', note: () => note }, async (target) => {
        if (this.mayHoldTyping() && !(await this.requestFlush())) throw new CsvExportError('Your last typing is not in the file yet. Try again.');
        if (this.session.isDisposed) throw new CsvExportError('The file was closed.');
        const base = `https://${randomBytes(12).toString('hex')}.invalid/`; // not a name that the document can know
        const local: string[] = [];
        const { html, toc } = renderMarkdown(document.getText(), {
          ...mdRenderSettings(document.uri),
          resolveResource: (href) => (MARKDOWN_MEDIA_EXTENSIONS.has(path.posix.extname(safeDecode(href)).toLowerCase()) ? base + (local.push(href) - 1) : undefined),
        });
        const clean = await new Promise<string>((resolve, reject) => {
          const timer = setTimeout(() => reject(new CsvExportError('The page took too long to draw.')), MD_EXPORT_TIMEOUT_MS);
          this.exporting = {
            id,
            done: (answer) => {
              clearTimeout(timer);
              if (answer) resolve(answer);
              else reject(new CsvExportError(this.session.isDisposed ? 'The file was closed.' : 'The page could not be drawn.'));
            },
          };
          this.session.post({ type: 'mdExportRender', id, html });
        });
        const pictures = new Map<string, Promise<string | undefined>>();
        let size = 0;
        const body = await finishMdExport(clean, {
          base,
          link: (index) => local[index],
          relink: (href) => mdExportLink(href, document.uri, target),
          picture: async (index) => {
            const href = local[index];
            if (href === undefined) return undefined;
            if (!pictures.has(href)) pictures.set(href, this.exportPicture(href));
            const data = await pictures.get(href);
            size += data?.length ?? 0;
            if (size > MD_EXPORT_MAX_CHARS) throw new CsvExportError('Its pictures are too large for one file (64 MB together).');
            return data;
          },
        });
        const many = (n: number): string => (n === 1 ? '1 picture' : `${n} pictures`);
        if (body.web) note += ` ${many(body.web)} from the web ${body.web === 1 ? 'is a link' : 'are links'} in it.`;
        if (body.missing) note += ` ${many(body.missing)} could not be put in it.`;
        return new TextEncoder().encode(mdExportPage(toc.find((t) => t.level === 1)?.text || path.posix.parse(document.uri.path).name, body.html));
      });
    } finally {
      this.exporting = undefined;
    }
  }

  /** A local picture for the HTML file: only from the folders that the preview itself may show pictures of. */
  private async exportPicture(href: string): Promise<string | undefined> {
    const uri = resolveLocalPath(href, this.document.uri);
    if (!uri) return undefined;
    const plain = (p: string): string => (process.platform === 'win32' ? path.posix.normalize(p).toLowerCase() : path.posix.normalize(p));
    const file = plain(uri.path);
    const roots = markdownResourceRoots(this.extensionUri, this.document.uri).slice(baseResourceRoots(this.extensionUri).length);
    if (!roots.some((root) => root.scheme === uri.scheme && root.authority === uri.authority && file.startsWith(plain(root.path).replace(/\/?$/, '/')))) return undefined;
    try {
      const { size } = await vscode.workspace.fs.stat(uri);
      return size > MD_EXPORT_MAX_CHARS ? undefined : pictureDataUrl(await vscode.workspace.fs.readFile(uri));
    } catch {
      return undefined;
    }
  }

  /** The picture file is written here, never by the page; the page then puts the link at the caret (a normal edit: gate, undo). */
  private async addPicture(msg: MessageOf<'addPicture'>): Promise<void> {
    const document = this.document;
    try {
      const refused = async (): Promise<string | undefined> => {
        if (this.session.isDisposed) return 'The file was closed.'; // no page to put the link in: no picture file either
        if (document.uri.scheme === 'untitled') return 'Save this file first: the picture is put in the same folder.';
        if (!vscode.workspace.isTrusted) return 'Pictures cannot be added in Restricted Mode. Trust this workspace first.';
        const gate = await checkEditable('markdown', document.uri, { fidelity: this.docState.fidelity }, document);
        return gate.ok ? undefined : gate.reason;
      };
      const done = await addMdPicture(document, msg, refused);
      this.session.post({ type: 'mdPicture', ...done });
    } catch (err) {
      logError(`[markdown] Could not add a picture to ${this.session.fileName}`, err);
      this.session.post({ type: 'mdPicture', text: `The picture could not be added: ${errorMessageOf(err)}` });
    }
  }

  /** "Edit anyway" for a file VS Code would not save byte for byte: the host asks itself; the message is never consent. */
  private async onEditAnyway(): Promise<void> {
    const state = this.docState;
    const before = state.fidelity;
    if (before.pending || before.ok || before.accepted || before.blocked !== undefined || !before.canEditAnyway) {
      getLog().info(`[markdown] "Edit anyway" for ${this.session.fileName} ignored: nothing to accept`);
      await this.gate.doc.refresh();
      return;
    }
    const answer = await ask(
      'fidelity',
      before.canEditAnyway.title,
      { modal: true, detail: `${before.canEditAnyway.details.join('\n')}\n\nDo you want to edit this file in FileStudio anyway?` },
      'Edit anyway',
    );
    if (answer !== 'Edit anyway' || state.fidelity !== before) return; // not accepted, or the verdict changed meanwhile
    state.fidelity = { ...before, accepted: true };
    getLog().info(`[markdown] "Edit anyway" accepted for ${this.session.fileName} (this session)`);
    await this.gate.doc.refresh();
  }

  // ----- keys (undo / redo / save) and flush -----

  private onCommand(msg: MessageOf<'command'>): Promise<void> {
    // Behind every edit already queued: never dropped, never reordered (contract §9.5).
    return this.gate.doc.queue.run(() => this.runCommand(msg.id));
  }

  /** True when the tab the user is looking at is this custom editor (VS Code's undo / save act on the active editor). */
  private isActiveTab(): boolean {
    const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
    return (
      input instanceof vscode.TabInputCustom &&
      isSameFile(input.uri, this.document.uri) &&
      (input.viewType === VIEW_TYPES.markdown || input.viewType === VIEW_TYPES.csv)
    );
  }

  private async runCommand(id: 'undo' | 'redo' | 'save'): Promise<void> {
    if (!this.isActiveTab()) {
      getLog().info(`[markdown] '${id}' for ${this.session.fileName} not run: this editor is not the active tab`);
      vscode.window.setStatusBarMessage(`FileStudio: ${id} was not run because this editor is not the active tab.`, 5000);
      return;
    }
    try {
      if (id === 'save') await this.document.save();
      else await vscode.commands.executeCommand(id);
    } catch (err) {
      logError(`[markdown] '${id}' failed for ${this.session.fileName}`, err);
    }
  }

  /** Can the page hold typing it has not sent yet? */
  private mayHoldTyping(): boolean {
    return (this.mode !== 'preview' || this.switching) && this.session.isReady && this.session.shown === 'content';
  }

  /** Save All / auto save: the editor of Edit or Text edit sends its pending typing first (contract §9.3). */
  private onWillSave(e: vscode.TextDocumentWillSaveEvent): void {
    if (e.document !== this.document || !this.mayHoldTyping()) return;
    e.waitUntil(this.flush(e.reason === vscode.TextDocumentSaveReason.Manual));
  }

  /** Save: waits for the webview's pending typing (see requestFlush); resolves with nothing to add. */
  private async flush(manual: boolean): Promise<vscode.TextEdit[]> {
    if (await this.requestFlush()) return [];
    if (this.lost && manual) {
      void vscode.window.showWarningMessage(
        `FileStudio: "${this.session.fileName}" is saved without ${this.lost}, because its encoding cannot hold it. It is underlined in Text edit. To keep it, save the file as UTF-8 ("Save with Encoding").`,
      );
    } else vscode.window.setStatusBarMessage(MD_NOT_SAVED_YET, 6000);
    return [];
  }

  /** Asks the webview to send its pending typing; true after its `flushed`, false when it says that some is left and after the time limit. */
  private requestFlush(): Promise<boolean> {
    this.lost = ''; // the page tries what it still has once more
    const id = ++this.flushId;
    return new Promise<boolean>((resolve) => {
      const timer = setTimeout(() => {
        this.flushes.delete(id);
        getLog().warn(`[markdown] ${this.session.fileName}: the editor did not answer the flush request in time`);
        resolve(false);
      }, MD_FLUSH_TIMEOUT_MS);
      this.flushes.set(id, (ok) => {
        clearTimeout(timer);
        resolve(ok);
      });
      this.session.post({ type: 'flushRequest', id });
    });
  }

  /** `flushed` comes after the flush's edit message: it is answered when that edit (and every earlier one) is done. */
  private onFlushed(msg: MessageOf<'flushed'>): Promise<void> | void {
    const done = this.flushes.get(msg.id);
    if (!done) return;
    this.flushes.delete(msg.id);
    return Promise.allSettled([...this.editJobs]).then(() => done(msg.ok !== false));
  }

  private endFlushes(): void {
    for (const done of [...this.flushes.values()]) done(true);
    this.flushes.clear();
  }

  // ----- task toggles -----

  /**
   * Applies a task toggle and always answers with toggleTaskResult. Only a checkbox the renderer produced for the
   * version on screen can edit the document, and only the marker character the renderer located for it: never a
   * line guessed by a pattern, nor a checkbox written in raw HTML.
   */
  private toggleTask(msg: MessageOf<'toggleTask'>): Promise<void> {
    // (v0.2.0) In the document's queue: toggles from all its panels run one at a time (contract §3.1).
    return this.gate.doc.queue.run(() => this.applyToggle(msg));
  }

  private async applyToggle(msg: MessageOf<'toggleTask'>): Promise<void> {
    const document = this.document;
    const where = `line ${msg.line + 1} of ${this.session.fileName}`;
    // Checked again at the click (SHARED: EDIT GATE): the kill switch, then VS Code's read-only state (the file may
    // have been made read-only since: VS Code's own editor refuses edits to a read-only document, and an edit applied
    // anyway would change it in memory only, not dirty, never saved). A refusal answers here, never with the error view.
    const state = await this.refreshEditState(true);
    if (!state.editable) {
      const reason = state.code === 'readOnly' ? 'the document is read-only' : (state.reason ?? EDIT_TEXT.internal);
      getLog().info(`[markdown] Task toggle on ${where} refused: ${reason}`);
      this.answerToggle(msg, false, reason);
      return;
    }
    // No await from here to the applyEdit call: the version check must hold when the edit is made (contract §3.2).
    if (msg.version !== document.version) {
      // The webview clicked an older rendering; the change already scheduled the one it is missing.
      getLog().info(`[markdown] Task toggle on ${where} ignored: the document changed (v${msg.version} -> v${document.version})`);
      this.answerToggle(msg, false, 'the document changed since the click');
      return;
    }
    const task = this.rendered?.version === msg.version ? this.rendered.tasks.get(msg.line) : undefined;
    const text = task && msg.line < document.lineCount ? document.lineAt(msg.line).text : '';
    if (!task || !TASK_MARKER_TEXT_RE.test(text.slice(task.column - 1, task.column + 2))) {
      getLog().warn(`[markdown] Task toggle on ${where} ignored: the preview shows no task there`);
      this.answerToggle(msg, false, 'no task checkbox on that line');
      return;
    }
    if ((text[task.column] !== ' ') === msg.checked) {
      this.answerToggle(msg, true); // already in the requested state
      return;
    }
    const edit = new vscode.WorkspaceEdit();
    const mark = msg.checked ? 'x' : ' ';
    edit.replace(document.uri, new vscode.Range(msg.line, task.column, msg.line, task.column + 1), mark);
    const whole = document.getText();
    const at = document.offsetAt(new vscode.Position(msg.line, task.column));
    this.own = { text: whole.slice(0, at) + mark + whole.slice(at + 1), kind: 'toggle' };
    let applied = false;
    try {
      applied = await vscode.workspace.applyEdit(edit);
    } catch (err) {
      logError(`[markdown] Could not toggle the task on ${where}`, err);
    }
    if (!applied) {
      this.own = undefined;
      getLog().warn(`[markdown] Task toggle on ${where} was not applied`);
      this.answerToggle(msg, false, 'the edit could not be applied');
      return;
    }
    this.own = undefined;
    this.answerToggle(msg, true); // the new rendering went out with the document change (onDocumentChanged)
  }

  private answerToggle(msg: MessageOf<'toggleTask'>, applied: boolean, reason?: string): void {
    this.session.post({
      type: 'toggleTaskResult',
      line: msg.line,
      version: msg.version,
      applied,
      documentVersion: this.document.version,
      ...(reason === undefined ? {} : { reason }),
    });
  }
}

/** The fields of a Markdown init / markdownUpdate that come from the document text (see MarkdownView.render). */
interface MdPayload {
  /** (0.2.4) Only of Text edit: a page that has gone back to the Preview must not take the '' for its html. */
  mode?: 'text';
  html: string;
  toc: TocEntry[];
  source: string;
  version: number;
  blocks?: MdBlock[];
  eol: '\n' | '\r\n';
  limits: MdLimits;
  resourceBase?: string;
  preview?: MdPreviewSettings;
}

/** Webview URI of the document's folder (with a final "/"): WYSIWYG shows relative images from there (display only). */
function resourceBaseOf(uri: vscode.Uri, webview: vscode.Webview): string {
  const folder = webview.asWebviewUri(vscode.Uri.joinPath(uri.with({ query: '', fragment: '' }), '..')).toString();
  return folder.endsWith('/') ? folder : `${folder}/`;
}

// ===== EDITABLE FILE DOCUMENTS (DOCX / PPTX / PDF) =====
// (0.2.5) One document, save path and provider for the three formats. Viewing works as before: the file is turned into what
// the panels show, once for all panels, and again when another program changes it. Editing starts only when a panel asks for it
// (startEdit): then the format's edit engine (src/renderers/engine.ts) opens the bytes. The host owns the queue, the undo
// steps, the versions and the file; a file that was not edited is never written.

/** The engines of the formats that can be edited. A format without one is view-only: no edit state is sent for it. */
const ENGINES: Partial<Record<EngineFormat, EngineLoader>> = {
  docx: openDocxEngine,
  pptx: openPptxEngine,
  // Loaded with the first edit: opening a file does not wait for it.
  pdf: async (base, context) => (await import('./renderers/pdf-edit')).openPdfEngine(base, context),
};

/** Seam for tests: engines that replace ENGINES (null = none), and how long the Preview of an edited document waits. */
export const engineHooks: { loaders: Partial<Record<EngineFormat, EngineLoader | null>>; previewDelayMs: number } = { loaders: {}, previewDelayMs: 500 };

function engineLoaderOf(format: EngineFormat): EngineLoader | undefined {
  const test = engineHooks.loaders[format];
  return test === undefined ? ENGINES[format] : (test ?? undefined);
}

const ENGINE_PROGRAMS: Record<EngineFormat, string> = { docx: 'Word', pptx: 'PowerPoint', pdf: 'a PDF reader' };
const ENGINE_FLUSH_TIMEOUT_MS = 2000;

/** What a document's loader gives: `ok` = it can be shown. */
interface FileOutcome {
  ok: boolean;
}

/** The unsaved state of an edited document as a new file (rejects when it cannot be built). */
type CurrentBytes = () => Promise<Uint8Array>;

interface EngineJournalStep {
  id: number;
  step: EngineStep;
}

/** Next to a hot-exit backup (`<backup>.json`): what the file was, and the hash of the backup itself. */
interface EngineSidecar {
  v: 1;
  sourceStamp: DiskStamp | null;
  sha256: string;
}

/** One panel of an EngineDocument. */
interface EngineView<T> {
  readonly session: ViewerSession;
  readonly send: (outcome: T, editState: EditState | undefined) => void;
  readonly gate: EditGateHandle | undefined;
  /** The panel shows the editor (it got an editModel). */
  editing: boolean;
  /** Edits made on an older version are stale: something else changed the document since. */
  minBase: number;
  /** Version of the last editModel. A stale edit from before it needs no new one: the page has it already. */
  modelAt: number;
  /** The content of its last init (undefined: none since 'ready'). */
  shown: Promise<T> | undefined;
}

/**
 * A docx / pptx / pdf file. `loader` turns the file (or the bytes it is given: the edited state) into what the panels show and
 * must not reject (failures are part of its result). Everything that changes state runs in `queue`.
 */
export class EngineDocument<T extends FileOutcome> implements vscode.CustomDocument {
  readonly queue = new SerialQueue();
  readonly views = new Set<EngineView<T>>();

  private readonly _onDidChange = new vscode.EventEmitter<vscode.CustomDocumentEditEvent<EngineDocument<T>>>();
  /** Edit events for VS Code (undo steps, and content changes that only mark the tab as unsaved). */
  readonly onDidChange = this._onDidChange.event;
  private readonly _onDidReload = new vscode.EventEmitter<void>();
  /** Fired after the file was read again (changed on disk, reverted). */
  readonly onDidReload = this._onDidReload.event;
  private readonly _onDidStep = new vscode.EventEmitter<{ change: unknown; origin: 'undo' | 'redo' }>();
  readonly onDidStep = this._onDidStep.event;
  private readonly _onDidChangeState = new vscode.EventEmitter<void>();
  /** The state changed (edited, saved, poisoned, reloaded). */
  readonly onDidChangeState = this._onDidChangeState.event;
  private readonly watcher: vscode.Disposable;

  private readonly initialLoad: Promise<void>;
  private _loading: Promise<T>;
  /** The state id `_loading` shows. */
  private contentStateId = 0;
  /** The bytes the engine opened; undefined until editing starts (or a backup was restored). */
  private base: Uint8Array | undefined;
  private _engine: EditEngine | undefined;
  /** Why the engine refused the file. */
  private blocked: string | undefined;
  private journal: EngineJournalStep[] = [];
  private pos = 0;
  private stateId = 0;
  private savedStateId = 0;
  private baseStateId = 0;
  private nextStateId = 1;
  private generation = 0;
  private _version = 0;
  private poisoned = false;
  /** Restored from hot exit, or the disk changed while dirty and the user kept the edits. */
  private divergedFromDisk = false;
  /** The file as last read or written; a watcher event with the same stamp is not a change. */
  private diskStamp: DiskStamp | undefined;
  private stampUnknown = false;
  private warnedStamp: DiskStamp | undefined;
  private ownWrite: Promise<unknown> = Promise.resolve();
  private bakAttempted = false;
  private saves = 0;
  private reverting = 0;
  /** Typed text a page has not sent yet: a save asks for it first. */
  draftPending = false;
  /** A save asks the pages for it now: a letter typed after the answer is not in that save. */
  flushing = false;
  private draftTypedInSave = false;
  private disposed = false;

  constructor(
    readonly uri: vscode.Uri,
    readonly format: EngineFormat,
    private readonly loader: (uri: vscode.Uri, bytes?: CurrentBytes) => Promise<T>,
    private readonly options: { backupId?: string; storageDir?: string } = {},
  ) {
    const { backupId } = options;
    this._loading = backupId === undefined ? this.load() : this.restore(vscode.Uri.parse(backupId));
    this.initialLoad = this._loading.then(
      () => undefined,
      () => undefined,
    );
    this.watcher = watchForDiskChanges(uri, () => this.reloadIfChangedOnDisk());
    engineDocs.set(uri.toString(), this);
  }

  get fileName(): string {
    return fileNameOf(this.uri);
  }

  /** What the panels show now (settles, never rejects). */
  get loading(): Promise<T> {
    return this._loading;
  }

  get engine(): EditEngine | undefined {
    return this._engine;
  }

  /** +1 on every change, and on every refused edit (see EngineEditorProvider.applyEdit). */
  get version(): number {
    return this._version;
  }

  get hasUnsavedChanges(): boolean {
    return this.stateId !== this.savedStateId || this.divergedFromDisk;
  }

  get gateState(): DocGateState {
    // Rule: files that can hold macros are never written, whatever is in them.
    const macros = /\.(?:pptm|ppsm|potm|docm|dotm)$/i.test(this.uri.path) ? 'Files that can contain macros are view-only in FileStudio.' : undefined;
    const block = macros ?? this.blocked;
    return { ...(this.poisoned ? { poisoned: true } : {}), ...(block !== undefined ? { block } : {}) };
  }

  get testState(): { stateId: number; savedStateId: number; generation: number; poisoned: boolean; pos: number; journalLength: number; diverged: boolean; engineOpen: boolean } {
    const { stateId, savedStateId, generation, poisoned, pos } = this;
    return { stateId, savedStateId, generation, poisoned, pos, journalLength: this.journal.length, diverged: this.divergedFromDisk, engineOpen: this._engine !== undefined };
  }

  private get saveOwner(): SaveOwner {
    const tag = this.format;
    return { uri: this.uri, fileName: this.fileName, tag, program: ENGINE_PROGRAMS[tag], backupSetting: `${tag}.backupOnSave`, storageDir: this.options.storageDir };
  }

  async computeEditState(): Promise<EditState> {
    if (!(await this._loading).ok || !engineLoaderOf(this.format)) return viewOnlyEditState();
    return editStateOf(await checkEditable(this.format, this.uri, this.gateState), [`${this.format}Edit`]);
  }

  dispose(): void {
    if (this.disposed) return;
    this.disposed = true;
    if (engineDocs.get(this.uri.toString()) === this) engineDocs.delete(this.uri.toString());
    this.watcher.dispose();
    void this.queue.run(() => this.closeEngine()); // after a save or backup that still runs
    for (const emitter of [this._onDidChange, this._onDidReload, this._onDidStep, this._onDidChangeState]) emitter.dispose();
  }

  // ----- content -----

  private async load(): Promise<T> {
    this.diskStamp = await diskStampOf(this.uri); // before reading, like SheetDocument.load
    const outcome = await this.loader(this.uri);
    const found = outcome.ok || this.uri.scheme !== 'file' ? [] : await findPreImages(this.uri.fsPath, this.options.storageDir);
    if (!found.length) return outcome;
    const { error, reason } = outcome as { error?: unknown; reason?: string };
    return { ...outcome, ...(reason === undefined ? { error: new Error(`${errorMessageOf(error)} ${preImageText(found)}`) } : { reason: `${reason} ${preImageText(found)}` }) };
  }

  /** Makes `loading` show the current state when it shows an older one (an edited document in a Preview panel). */
  refreshContent(): void {
    if (this.contentStateId === this.stateId) return;
    this.contentStateId = this.stateId;
    this._loading = this.hasUnsavedChanges ? this.loader(this.uri, () => this.currentBytes()) : this.loader(this.uri);
  }

  private async currentBytes(): Promise<Uint8Array> {
    const never = { isCancellationRequested: false, onCancellationRequested: () => ({ dispose: () => undefined }) };
    const state = await this.queue.run(() => this.snapshot());
    return this.build(state, 'backup', never);
  }

  // ----- engine -----

  /** Opens the engine (in the queue). Throws EngineRefusal for a file that stays view-only, any other error when it cannot be read. */
  async openEngine(): Promise<EditEngine> {
    if (this._engine) return this._engine;
    if (this.blocked !== undefined) throw new EngineRefusal('blocked', this.blocked);
    const loader = engineLoaderOf(this.format);
    if (!loader) throw new EngineRefusal('blocked', EDIT_TEXT.notAvailable);
    let base = this.base;
    if (!base) {
      const stamp = await diskStampOf(this.uri);
      base = await readDocumentBytes(this.uri, this.format === 'pdf' ? (bytes) => checkPdf(bytes.subarray(0, PDF_HEADER_SEARCH_BYTES)).error === undefined : isZipPackage);
      if (!isUnchanged(stamp, this.diskStamp)) {
        // The file changed after it was shown and before the watcher said so: show what will be edited.
        this.diskStamp = stamp;
        this._loading = this.loader(this.uri);
        if (!(await this._loading).ok) throw new Error('the file changed on disk and cannot be opened');
      }
    }
    try {
      const engine = await loader(base, {
        fileName: this.fileName,
        log: (level, message) => getLog()[level](`[${this.format}] ${this.fileName}: ${message}`),
      });
      this.base = base;
      this._engine = engine;
      return engine;
    } catch (err) {
      if (isEngineRefusal(err)) {
        getLog().info(`[${this.format}] ${this.fileName} stays view-only: ${err.message}`);
        this.blocked = err.message;
        this.changed();
      }
      throw err;
    }
  }

  private closeEngine(): void {
    const engine = this._engine;
    this._engine = undefined;
    try {
      engine?.dispose?.();
    } catch (err) {
      logError(`[${this.format}] Could not close the editor of ${this.fileName}`, err);
    }
  }

  poison(why: unknown): void {
    this.poisoned = true;
    logError(`[${this.format}] ${this.fileName} is poisoned; edits stop, the file on disk is not changed`, why);
    this.changed();
  }

  /** A new version without a change: edits the page made on a refused edit are stale. */
  bumpVersion(): number {
    return ++this._version;
  }

  /** Records a step the engine has applied (in the queue): one undo step of VS Code. */
  commit(step: EngineStep): void {
    const entry: EngineJournalStep = { id: this.nextStateId++, step };
    this.journal.length = this.pos;
    this.journal.push(entry);
    this.pos++;
    this.stateId = entry.id;
    this._version++;
    const { generation } = this;
    this._onDidChange.fire({
      document: this,
      label: step.label.slice(0, 100),
      undo: () => this.queueStep('undo', entry, generation),
      redo: () => this.queueStep('redo', entry, generation),
    });
    this.fireContentChange(); // VS Code's undo stack alone can show the tab clean while the document is dirty (see SheetDocument.commit)
    this.changed();
  }

  private queueStep(direction: 'undo' | 'redo', entry: EngineJournalStep, generation: number): Promise<void> {
    const duringSave = this.saves > 0;
    return this.queue.run(() => this.step(direction, entry, generation, duringSave));
  }

  private async step(direction: 'undo' | 'redo', entry: EngineJournalStep, generation: number, duringSave: boolean): Promise<void> {
    const engine = this._engine;
    if (generation !== this.generation || !engine || (direction === 'undo' ? this.journal[this.pos - 1] : this.journal[this.pos]) !== entry) {
      this.stepRefused('This undo step belongs to an earlier version of the file (reloaded or reverted). Nothing was changed.');
      return;
    }
    if (this.poisoned) {
      this.stepRefused(EDIT_TEXT.poisoned);
      return;
    }
    let change: unknown;
    try {
      change = await engine[direction](entry.step);
    } catch (err) {
      this.poison(err);
      this.stepRefused(EDIT_TEXT.poisoned);
      return;
    }
    this.pos += direction === 'undo' ? -1 : 1;
    this.stateId = this.pos > 0 ? this.journal[this.pos - 1].id : this.baseStateId;
    this._version++;
    if (!this.disposed) this._onDidStep.fire({ change, origin: direction });
    this.changed();
    if (duringSave) this.markDirtyLater();
  }

  private stepRefused(message: string): void {
    getLog().info(`[${this.format}] undo/redo of ${this.fileName} did nothing: ${message}`);
    void vscode.window.showInformationMessage(message);
    if (this.hasUnsavedChanges) this.fireDirtyMark();
  }

  // ----- VS Code's dirty mark (the reasons are in SheetDocument: commit, fireDirtyMark, fireDirtyMarkLater) -----

  private fireContentChange(): void {
    if (!this.disposed) this._onDidChange.fire({ document: this } as unknown as vscode.CustomDocumentEditEvent<EngineDocument<T>>);
  }

  private fireNoopEdit(): void {
    if (this.disposed) return;
    const again = (): void => {
      if (this.hasUnsavedChanges) this.fireNoopEdit();
    };
    this._onDidChange.fire({ document: this, label: 'Unsaved changes', undo: again, redo: again });
  }

  private fireDirtyMark(): void {
    if (this.journal.length === 0) this.fireNoopEdit();
    else this.fireContentChange();
  }

  /** VS Code clears its mark a moment after a save returned to it: set it again for changes that came in meanwhile. */
  private markDirtyLater(): void {
    for (const ms of [150, 600, 2000]) {
      const timer = setTimeout(() => {
        if (this.reverting) return; // VS Code marked the tab clean when the revert was asked for, it does not wait for it
        if (this.hasUnsavedChanges) this.fireDirtyMark();
        else if (this.draftPending) this.fireContentChange();
      }, ms);
      timer.unref?.();
    }
  }

  /** After a revert that failed: VS Code shows the tab clean, but the edits are still here. */
  keepDirtyMark(): void {
    if (this.hasUnsavedChanges) this.fireNoopEdit();
  }

  /** The user types text that is not sent yet: the tab is marked, so closing it asks. Writes nothing. */
  markDraftTyped(): void {
    if (this.disposed || !editingEnabled(this.format, this.uri)) return;
    this.draftPending = true;
    if (this.saves > 0 || this.flushing) this.draftTypedInSave = true;
    if (!this.hasUnsavedChanges) this.fireContentChange();
  }

  private changed(): void {
    if (!this.disposed) this._onDidChangeState.fire();
  }

  // ----- save, save as, revert -----

  /** The state now; `engineState` undefined = exactly `base`. Call it in the queue. */
  private snapshot(): { base: Uint8Array | undefined; engineState: EngineSnapshot | undefined } {
    return { base: this.base, engineState: this.pos > 0 ? this._engine?.snapshot() : undefined };
  }

  /** The new file, checked by the host and by the engine; nothing is written. */
  private async build(
    state: { base: Uint8Array | undefined; engineState: EngineSnapshot | undefined },
    purpose: 'save' | 'backup',
    token: vscode.CancellationToken,
    say?: (step: string) => void,
  ): Promise<Uint8Array> {
    const { base, engineState } = state;
    if (!base) throw new Error(`“${this.fileName}” has no loaded content to save.`);
    if (!engineState) return base;
    const run: EngineRunOptions = {
      purpose,
      onYield: () => {
        if (token.isCancellationRequested) throw new vscode.CancellationError();
      },
    };
    try {
      say?.('step 1 of 3: building the new file');
      const built = await engineState.build(run);
      say?.('step 2 of 3: checking the new file');
      await checkEngineBuild(this.format, base, built, run.onYield);
      await engineState.verify(built.bytes, run);
      return built.bytes;
    } catch (err) {
      if (err instanceof vscode.CancellationError) throw err;
      logError(`[${this.format}] Could not build ${this.fileName} safely`, err);
      throw new Error(`FileStudio could not save “${this.fileName}” safely (${errorMessageOf(err)}). Your edits are kept. Details are in the FileStudio output.`);
    }
  }

  save(token: vscode.CancellationToken): Promise<void> {
    this.saves++;
    return this.queue
      .run(() => this.saveNow(token))
      .then(() => this.markDirtyLater())
      .finally(() => {
        this.saves--;
        if (this.saves === 0) this.draftTypedInSave = false;
      });
  }

  private async saveNow(token: vscode.CancellationToken): Promise<void> {
    await this.initialLoad;
    if (!this.hasUnsavedChanges) {
      getLog().info(`[${this.format}] Save of ${this.fileName} skipped: no changes, the file on disk is left untouched`);
      this.markSaved();
      return;
    }
    // The steps and their order are those of SheetDocument.saveNow (contract §4.2).
    const owner = this.saveOwner;
    const seen = { owner: false };
    let accepted = await confirmDiskStamp(owner, this.diskStamp, this.stampUnknown);
    await checkOwnFile(owner, seen);
    const notice = startSavingNotice(this.fileName);
    try {
      const bytes = await this.build(this.snapshot(), 'save', token, notice.say);
      await sheetSaveHooks.afterVerify?.();
      accepted = await confirmDiskStamp(owner, accepted, false); // the build can take seconds: look again
      await checkOwnFile(owner, seen);
      if (token.isCancellationRequested) throw new vscode.CancellationError();
      notice.say('step 3 of 3: writing the file');
      if (!this.bakAttempted) this.bakAttempted = await writeBak(owner);
      const write = writeAndVerify(owner, this.uri, bytes, (stamp) => (this.diskStamp = stamp));
      this.ownWrite = write.catch(() => undefined);
      try {
        this.diskStamp = (await write).stamp;
      } catch (err) {
        if (typeof err === 'object' && err !== null && restoredWrites.has(err)) this.diskStamp = await diskStampOf(this.uri);
        throw err;
      }
      this.stampUnknown = false;
    } finally {
      notice.done();
    }
    this.markSaved();
    this.changed();
  }

  private markSaved(): void {
    this.draftPending ||= this.draftTypedInSave;
    this.draftTypedInSave = false;
    this.savedStateId = this.stateId;
    this.divergedFromDisk = false;
  }

  /** Save As: the edited state, or an exact copy of a file that was not edited. */
  saveAs(target: vscode.Uri, token: vscode.CancellationToken): Promise<void> {
    if (sameUri(target, this.uri)) return this.save(token);
    return this.queue.run(async () => {
      await this.initialLoad;
      const state = this.snapshot();
      state.base ??= await readDocumentBytes(this.uri, () => true);
      const notice = startSavingNotice(fileNameOf(target));
      let bytes: Uint8Array;
      try {
        bytes = await this.build(state, 'save', token, notice.say);
      } finally {
        notice.done();
      }
      const block = await writeBlockOf(sheetSaveHooks.fs, target, ENGINE_PROGRAMS[this.format]);
      if (block !== undefined) throw new Error(block);
      if (token.isCancellationRequested) throw new vscode.CancellationError();
      await writeAndVerify(this.saveOwner, target, bytes, () => undefined);
    });
  }

  /** Discards the edits and reads the file again. When it cannot be shown, nothing changes and this throws. */
  async revert(): Promise<void> {
    this.reverting++;
    try {
      await this.queue.run(() => this.reloadNow());
    } finally {
      this.reverting--;
    }
  }

  private async reloadNow(): Promise<void> {
    await this.initialLoad;
    const stamp = await diskStampOf(this.uri); // before reading, like SheetDocument.load
    const loading = this.loader(this.uri);
    if (this.hasUnsavedChanges && !(await loading).ok) throw new Error(`Could not reload "${this.fileName}": the file on disk cannot be opened.`);
    this._loading = loading;
    this.diskStamp = stamp;
    this.closeEngine();
    this.base = undefined;
    this.blocked = undefined;
    this.journal = [];
    this.pos = 0;
    this.generation++;
    this._version++;
    this.baseStateId = this.stateId = this.savedStateId = this.contentStateId = this.nextStateId++;
    this.poisoned = this.divergedFromDisk = this.stampUnknown = this.draftPending = false;
    this.warnedStamp = undefined;
    await loading;
    if (this.disposed) return;
    this.changed();
    this._onDidReload.fire();
  }

  /** Called (debounced) by the file watcher: reloads a clean document, asks for one with unsaved edits. */
  private async reloadIfChangedOnDisk(): Promise<void> {
    await this.initialLoad;
    await this.ownWrite;
    if (this.disposed || isUnchanged(await diskStampOf(this.uri), this.diskStamp)) return;
    await this.queue.run(async () => {
      const current = await diskStampOf(this.uri);
      if (this.disposed || isUnchanged(current, this.diskStamp)) return;
      if (!this.hasUnsavedChanges) {
        getLog().info(`[${this.format}] ${this.fileName} changed on disk; reloading`);
        await this.reloadNow();
      } else if (!sameStamp(current, this.warnedStamp)) {
        this.warnedStamp = current;
        getLog().warn(`[${this.format}] ${this.fileName} changed on disk; not reloaded because it has unsaved changes`);
        void this.askExternalChange();
      }
    });
  }

  private async askExternalChange(): Promise<void> {
    const { generation, stateId } = this;
    const unchanged = (): boolean => this.generation === generation && this.stateId === stateId && this.hasUnsavedChanges;
    try {
      const answer = await ask(
        'externalChange',
        `“${this.fileName}” was changed on disk by another program. Your unsaved edits are kept.`,
        { modal: false },
        'Reload from Disk (discard my edits)',
        'Keep My Edits',
      );
      if (answer === undefined) return;
      if (!unchanged()) {
        getLog().info(`[${this.format}] The answer to the "changed on disk" message of ${this.fileName} came too late (the document changed meanwhile); ignored`);
      } else if (answer === 'Keep My Edits') {
        await this.queue.run(() => {
          if (!unchanged()) return;
          this.divergedFromDisk = true; // the next save asks about the disk version
          this.fireDirtyMark();
          this.changed();
        });
      } else {
        await revertActiveEditor(new Set([...this.views].map((v) => v.session.panel)), this.saveOwner);
        if (this.generation === generation) await this.revert(); // else VS Code's command did it
      }
    } catch (err) {
      logError(`[${this.format}] Could not handle the change of ${this.fileName} on disk`, err);
    }
  }

  // ----- hot exit -----

  /** Writes the current state as a built and checked file + EngineSidecar. The build runs outside the queue: typing goes on. */
  async backup(destination: vscode.Uri, token: vscode.CancellationToken): Promise<vscode.CustomDocumentBackup> {
    await this.initialLoad;
    const sidecarUri = destination.with({ path: `${destination.path}.json` });
    const remove = async (): Promise<void> => {
      for (const target of [destination, sidecarUri]) await Promise.resolve(vscode.workspace.fs.delete(target)).catch(() => undefined);
    };
    const { generation, stamp, ...state } = await this.queue.run(() => ({ ...this.snapshot(), generation: this.generation, stamp: this.diskStamp }));
    state.base ??= await readDocumentBytes(this.uri, () => true); // only a typed draft: nothing was edited yet
    const bytes = await this.build(state, 'backup', token);
    if (token.isCancellationRequested) throw new vscode.CancellationError();
    try {
      const sidecar: EngineSidecar = { v: 1, sourceStamp: stamp ?? null, sha256: sha256Of(bytes) };
      await vscode.workspace.fs.writeFile(sidecarUri, new TextEncoder().encode(JSON.stringify(sidecar)));
      await vscode.workspace.fs.writeFile(destination, bytes);
      if (generation !== this.generation) throw new vscode.CancellationError(); // reverted meanwhile: the backup is stale
    } catch (err) {
      await remove();
      throw err;
    }
    return { id: destination.toString(), delete: remove };
  }

  /** The first load from a hot-exit backup. One that cannot be used is kept as a copy, and the file itself is opened. */
  private async restore(backup: vscode.Uri): Promise<T> {
    try {
      const bytes = await vscode.workspace.fs.readFile(backup);
      const sidecar = JSON.parse(new TextDecoder().decode(await vscode.workspace.fs.readFile(backup.with({ path: `${backup.path}.json` })))) as Partial<EngineSidecar>;
      if (sidecar.v !== 1 || sidecar.sha256 !== sha256Of(bytes)) throw new Error('the backup is damaged');
      const outcome = await this.loader(this.uri, () => Promise.resolve(bytes));
      if (!outcome.ok) throw new Error('the backup cannot be opened');
      const s = sidecar.sourceStamp;
      this.base = bytes;
      this.divergedFromDisk = true;
      this.diskStamp = s && typeof s.size === 'number' && typeof s.mtime === 'number' ? { size: s.size, mtime: s.mtime } : undefined;
      this.stampUnknown = this.diskStamp === undefined;
      queueMicrotask(() => this.fireNoopEdit()); // unsaved work VS Code knows nothing about
      return outcome;
    } catch (err) {
      await this.keepFailedBackup(backup, err);
      return this.load();
    }
  }

  private async keepFailedBackup(backup: vscode.Uri, err: unknown): Promise<void> {
    logError(`[${this.format}] The backup ${backup.toString(true)} of ${this.fileName} could not be restored`, err);
    let where = backup.fsPath;
    try {
      const folder = path.join(this.options.storageDir ?? path.join(os.tmpdir(), 'FileStudio'), 'restore-failed');
      await fsp.mkdir(folder, { recursive: true });
      const { name, ext } = path.parse(this.fileName);
      const target = path.join(folder, `${name}-${new Date().toISOString().replace(/[:.]/g, '-')}${ext}`);
      await fsp.writeFile(target, await vscode.workspace.fs.readFile(backup));
      where = target;
    } catch (copyErr) {
      logError(`[${this.format}] Could not copy the failed backup`, copyErr);
    }
    void vscode.window.showWarningMessage(`FileStudio could not restore the unsaved changes of “${this.fileName}”. A copy of the backup is at ${where}.`);
  }
}

/** Open docx / pptx / pdf documents by uri (the test API reaches them here). */
const engineDocs = new Map<string, Pick<EngineDocument<FileOutcome>, 'testState' | 'version' | 'hasUnsavedChanges'>>();

/** The shared part of the docx, pptx and pdf editors: panels, edits, save, revert and backup. Subclasses load and show the format. */
abstract class EngineEditorProvider<T extends FileOutcome> implements vscode.CustomEditorProvider<EngineDocument<T>> {
  private readonly _onDidChangeCustomDocument = new vscode.EventEmitter<vscode.CustomDocumentEditEvent<EngineDocument<T>>>();
  readonly onDidChangeCustomDocument = this._onDidChangeCustomDocument.event;
  /** flushRequest id -> ends the wait. */
  private readonly flushes = new Map<number, () => void>();
  private flushId = 0;

  /** `storageUri`: the extension's global storage (copies kept during in-place saves, backups that could not be restored). */
  constructor(
    protected readonly extensionUri: vscode.Uri,
    private readonly storageUri?: vscode.Uri,
  ) {}

  protected abstract readonly format: EngineFormat;
  protected abstract loadFile(uri: vscode.Uri, bytes?: CurrentBytes): Promise<T>;
  abstract resolveCustomEditor(document: EngineDocument<T>, panel: vscode.WebviewPanel, token: vscode.CancellationToken): void;

  /** Asks for the place of a new file and writes it. An open file is never the target. Undefined: the user stopped. */
  protected async saveNew(document: EngineDocument<T>, ending: string, ext: string, dialog: vscode.SaveDialogOptions, data: Uint8Array): Promise<vscode.Uri | undefined> {
    const { dir, name } = path.posix.parse(document.uri.path);
    let target = await vscode.window.showSaveDialog({ defaultUri: document.uri.with({ path: path.posix.join(dir, `${name}${ending}.${ext}`), query: '', fragment: '' }), ...dialog });
    if (!target) return undefined;
    if (!target.path.toLowerCase().endsWith(`.${ext}`)) {
      target = target.with({ path: `${target.path}.${ext}` });
      // The dialog asked about the name without the extension.
      if (await vscode.workspace.fs.stat(target).then(() => true, () => false)) throw new EngineRefusal('blocked', `${path.posix.basename(target.path)} already exists. Choose another name.`);
    }
    if ([...engineDocs.keys()].some((open) => sameUri(vscode.Uri.parse(open), target!))) throw new EngineRefusal('blocked', 'The file is open here. Choose another name.');
    await vscode.workspace.fs.writeFile(target, data);
    return target;
  }

  openCustomDocument(uri: vscode.Uri, openContext: vscode.CustomDocumentOpenContext): EngineDocument<T> {
    const document = new EngineDocument<T>(uri, this.format, (u, bytes) => this.loadFile(u, bytes), {
      backupId: openContext?.backupId,
      storageDir: this.storageUri?.fsPath,
    });
    document.onDidChange((e) => this._onDidChangeCustomDocument.fire(e));
    document.onDidReload(() => {
      for (const view of document.views) {
        if (view.session.isReady) void (view.editing ? this.startEdit(document, view) : this.sendContent(document, view));
      }
    });
    document.onDidStep(({ change, origin }) => this.postChange(document, change, origin));
    let timer: ReturnType<typeof setTimeout> | undefined;
    document.onDidChangeState(() => {
      for (const view of document.views) void view.gate?.doc.refresh();
      // Preview panels follow the edits a short time after the last one.
      clearTimeout(timer);
      timer = setTimeout(() => {
        for (const view of document.views) if (view.session.isReady && !view.editing) void this.sendContent(document, view);
      }, engineHooks.previewDelayMs);
      timer.unref?.();
    });
    return document;
  }

  async saveCustomDocument(document: EngineDocument<T>, token: vscode.CancellationToken): Promise<void> {
    if (document.draftPending) {
      document.flushing = true;
      await this.flushDrafts(document).finally(() => (document.flushing = false));
    }
    return document.save(token);
  }

  async saveCustomDocumentAs(document: EngineDocument<T>, destination: vscode.Uri, token: vscode.CancellationToken): Promise<void> {
    if (document.draftPending) await this.flushDrafts(document);
    return document.saveAs(destination, token);
  }

  async revertCustomDocument(document: EngineDocument<T>, _token: vscode.CancellationToken): Promise<void> {
    try {
      await document.revert();
    } catch (err) {
      document.keepDirtyMark();
      throw err;
    }
  }

  backupCustomDocument(document: EngineDocument<T>, context: vscode.CustomDocumentBackupContext, token: vscode.CancellationToken): Promise<vscode.CustomDocumentBackup> {
    return document.backup(context.destination, token);
  }

  /**
   * Connects a panel. `send` posts the init (or the error page) for an outcome. Returns what the panel's 'ready' must call. The
   * init is sent again after a reload, and when a Preview panel should follow the edits of another panel.
   */
  protected connect(document: EngineDocument<T>, session: ViewerSession, send: EngineView<T>['send']): () => Promise<void> {
    const gate = engineLoaderOf(document.format)
      ? attachEditGateDoc(
          {
            format: document.format,
            uri: document.uri,
            computeEditState: () => document.computeEditState(),
            version: () => document.version,
            dirty: () => document.hasUnsavedChanges,
          },
          (state) => {
            if (session.isReady && session.shown === 'content') session.post({ type: 'editState', state });
          },
        )
      : undefined;
    const view: EngineView<T> = { session, send, gate, editing: false, minBase: 0, modelAt: 0, shown: undefined };
    document.views.add(view);
    if (gate) {
      session.onDispose(gate);
      session.editHandlers = {
        version: () => document.version,
        onEdit: async (msg) => {
          const accepted = await document.queue.run(() => this.applyEdit(document, view, msg));
          if (accepted && msg.then === 'save') await this.runCommand(document, 'save');
        },
        onInvalidEdit: () => document.queue.run(() => this.resync(document, view)),
        onStartEdit: () => this.startEdit(document, view),
        onStopEdit: async () => {
          await document.queue.run(() => undefined); // the edits before it are done
          view.editing = false;
          await this.sendContent(document, view);
        },
        onEngineRead: (msg) => this.answerRead(document, view, msg),
        onCommand: async (msg) => {
          await document.queue.run(() => undefined);
          await this.runCommand(document, msg.id);
        },
        onDraftTyped: () => {
          if (view.editing) document.markDraftTyped();
        },
        onFlushed: async (msg) => {
          await document.queue.run(() => undefined); // the edit sent before it is done
          this.flushes.get(msg.id)?.();
        },
      };
    }
    session.onDispose({ dispose: () => void document.views.delete(view) });
    return () => {
      view.editing = false; // a page that loads starts in the Preview
      view.shown = undefined;
      return this.sendContent(document, view);
    };
  }

  /** Posts the content of the current state, unless the panel shows it already or is in the editor. */
  private async sendContent(document: EngineDocument<T>, view: EngineView<T>): Promise<void> {
    for (;;) {
      document.refreshContent();
      const { loading } = document;
      const outcome = await loading;
      const editState = await view.gate?.doc.refresh();
      if (view.session.isDisposed || !view.session.isReady || view.editing || view.shown === loading) return;
      if (loading !== document.loading) continue; // superseded by a newer one
      view.shown = loading;
      view.send(outcome, editState);
      return;
    }
  }

  /** One after the other: VS Code drops an undo that comes while the one before still runs (Ctrl+Z held down). */
  private commands: Promise<void> = Promise.resolve();
  private runCommand(document: EngineDocument<T>, id: 'undo' | 'redo' | 'save'): Promise<void> {
    return (this.commands = this.commands.then(() => runEditorCommand(document, VIEW_TYPES[document.format], document.format, id)));
  }

  // ----- editing -----

  /** Opens the engine and sends the panel its model, or the reason why the file stays view-only. */
  private startEdit(document: EngineDocument<T>, view: EngineView<T>): Promise<void> {
    return document.queue.run(async () => {
      const refuse = (code: EditRejectCode, reason: string): void => {
        const wasEditing = view.editing;
        view.editing = false;
        view.session.post({ type: 'editModel', version: document.version, error: { code, reason } });
        if (wasEditing) void this.sendContent(document, view); // a reload ended the editing: the Preview needs the new content
      };
      try {
        if (!(await document.loading).ok) return refuse('blocked', 'This file could not be opened, so it cannot be edited.');
        const gate = await checkEditable(document.format, document.uri, document.gateState);
        if (!gate.ok) return refuse(gate.code, gate.reason);
        await document.openEngine();
        if (view.editing) document.bumpVersion(); // asked again: what the page sends before the new model came is stale
        await this.sendModel(document, view);
      } catch (err) {
        if (isEngineRefusal(err)) return refuse('blocked', err.message);
        logError(`[${document.format}] Could not open ${document.fileName} for editing`, err);
        refuse('internal', `This file cannot be edited: ${errorMessageOf(err)}`);
      }
    });
  }

  /** In the queue. */
  private async sendModel(document: EngineDocument<T>, view: EngineView<T>): Promise<void> {
    const { engine, version } = document;
    if (!engine) return;
    const model = await engine.model();
    view.editing = true;
    view.minBase = view.modelAt = version;
    view.session.post({ type: 'editModel', version, model, ops: [...engine.ops] });
  }

  /** After a refused edit the page shows a wrong state: a new version (edits it made on that state are stale) and the model. */
  private async resync(document: EngineDocument<T>, view: EngineView<T>): Promise<void> {
    if (!view.editing || view.session.isDisposed) return;
    document.bumpVersion();
    await this.sendModel(document, view).catch((err: unknown) => logError(`[${document.format}] Could not send the content of ${document.fileName} to its editor`, err));
  }

  /** One `edit`, in the queue: gate, stale rule, engine, undo step, exactly one answer. True when it was applied. */
  private async applyEdit(document: EngineDocument<T>, view: EngineView<T>, msg: MessageOf<'edit'>): Promise<boolean> {
    const { session } = view;
    const reject = async (code: EditRejectCode, reason: string): Promise<false> => {
      session.rejectEdit(msg.editId, code, reason);
      if (msg.baseVersion >= view.modelAt) await this.resync(document, view);
      return false;
    };
    const { intent } = msg;
    const { engine } = document;
    if (!engine || !view.editing || !('op' in intent)) return reject('blocked', EDIT_TEXT.notAvailable);
    const gate = await checkEditable(document.format, document.uri, document.gateState);
    if (!gate.ok) return reject(gate.code, gate.reason);
    const stale = msg.baseVersion < view.minBase;
    if (stale && (msg.baseVersion < view.modelAt || !engine.rebases)) return reject('stale', EDIT_TEXT.stale);
    let step: EngineStep | null;
    try {
      const op = engine.parse(intent.op);
      if (stale && !engine.rebases?.(op)) return reject('stale', EDIT_TEXT.stale);
      step = await engine.apply(op);
    } catch (err) {
      if (isEngineRefusal(err)) return reject(err.code, err.message);
      logError(`[${document.format}] Edit ${msg.editId} of ${document.fileName} failed`, err);
      return reject('internal', EDIT_TEXT.internal);
    }
    if (step) document.commit(step);
    session.post({ type: 'editResult', editId: msg.editId, accepted: true, version: document.version, ...(step ? { change: step.change } : {}) });
    if (step) this.postChange(document, step.change, 'edit', view);
    return true;
  }

  /** A change the other editing panels did not make themselves: what they send on an older version is stale. */
  private postChange(document: EngineDocument<T>, change: unknown, origin: 'edit' | 'undo' | 'redo', except?: EngineView<T>): void {
    for (const view of document.views) {
      if (view === except || !view.editing) continue;
      view.minBase = document.version;
      view.session.post({ type: 'engineChange', version: document.version, change, origin });
    }
  }

  private answerRead(document: EngineDocument<T>, view: EngineView<T>, msg: MessageOf<'engineRead'>): Promise<void> {
    return document.queue.run(async () => {
      const answer = (r: { result: unknown } | { error: string }): void =>
        view.session.post({ type: 'engineReadResult', reqId: msg.reqId, version: document.version, ...r });
      const { engine } = document;
      if (!view.editing || !engine?.read) return answer({ error: EDIT_TEXT.notAvailable });
      try {
        answer({ result: await engine.read(msg.query) });
      } catch (err) {
        if (!(isEngineRefusal(err))) logError(`[${document.format}] Could not answer a question about ${document.fileName}`, err);
        answer({ error: isEngineRefusal(err) ? err.message : EDIT_TEXT.badRequest });
      }
    });
  }

  /** Before a save: the editors send their typed text. A page that does not answer never blocks the save. */
  private async flushDrafts(document: EngineDocument<T>): Promise<void> {
    document.draftPending = false;
    await Promise.all(
      [...document.views]
        .filter((view) => view.editing && view.session.isReady)
        .map(
          (view) =>
            new Promise<void>((resolve) => {
              const id = ++this.flushId;
              const end = (): void => {
                clearTimeout(timer);
                this.flushes.delete(id);
                resolve();
              };
              const timer = setTimeout(() => {
                getLog().warn(`[${document.format}] ${document.fileName}: the editor did not answer the flush request in time`);
                end();
              }, ENGINE_FLUSH_TIMEOUT_MS);
              this.flushes.set(id, end);
              view.session.post({ type: 'flushRequest', id });
            }),
        ),
    );
  }
}

// ===== DOCX =====

type DocxOutcome = { ok: true; result: DocxResult } | { ok: false; error: unknown };

async function renderDocxFile(uri: vscode.Uri, bytes?: CurrentBytes): Promise<DocxOutcome> {
  try {
    const data = bytes ? await bytes() : await readDocumentBytes(uri, isZipPackage);
    const result = await renderDocx(data);
    if (data.length === 0) {
      getLog().info(`[docx] ${uri.toString(true)} is empty (0 bytes): shown as an empty document, as Word opens it`);
    }
    if (result.warnings.length > 0) {
      getLog().info(`[docx] ${result.warnings.length} conversion warning(s) for ${uri.toString(true)}`);
    }
    return { ok: true, result };
  } catch (err) {
    return { ok: false, error: err ?? new Error('Unknown error') };
  }
}

/** .docx view: the document's conversion is sent when the webview is ready, and again after a reload. */
export class DocxViewerProvider extends EngineEditorProvider<DocxOutcome> {
  static readonly viewType = VIEW_TYPES.docx;
  protected readonly format = 'docx';
  protected readonly loadFile = renderDocxFile;

  resolveCustomEditor(document: EngineDocument<DocxOutcome>, panel: vscode.WebviewPanel, _token: vscode.CancellationToken): void {
    const fileName = fileNameOf(document.uri);
    panel.webview.options = webviewOptions(baseResourceRoots(this.extensionUri));
    panel.webview.html = getHtml(panel.webview, this.extensionUri, 'docx', fileName);

    // Word documents link to other files with absolute (file:///C:\...) or relative paths: they open in VS Code like
    // Markdown links (same checks: no command:/other schemes, directories revealed); a link to the document itself
    // (self.docx#bookmark) scrolls the page.
    const session: ViewerSession = new ViewerSession(panel, document.uri, 'docx', async (msg) => {
      if (msg.type === 'ready') await sendContent();
      else {
        await handleCommonMessage(session, msg, {
          allowLocal: true,
          onSameDocument: (fragment) => session.post({ type: 'scrollToFragment', fragment }),
        });
      }
    });
    const sendContent = this.connect(document, session, (outcome, editState) => {
      if (outcome.ok) {
        const { html, warnings } = outcome.result;
        session.post({ type: 'init', kind: 'docx', fileName, html, warnings, ...(editState ? { editState } : {}) });
      } else {
        session.postError(`Could not open "${fileName}"`, outcome.error);
      }
    });
  }
}

// ===== PDF =====

/** What a PDF panel is initialised from, or why the file cannot be shown. */
type PdfOutcome =
  | {
      ok: true;
      fileSize: number;
      /** PDF version from the header ('1.7'), if readable. */
      version: string | undefined;
      /** The file's bytes, for resources that are not local files (git:, virtual file systems). */
      data: Uint8Array | undefined;
    }
  | {
      ok: false;
      /** Why the bytes are not a PDF (checkPdf), shown as is; otherwise `error` (the file could not be read). */
      reason?: string;
      error?: unknown;
    };

/** The first `length` bytes of a local file (fewer when it is shorter) and its size, without reading the rest. */
async function readFileHead(fsPath: string, length: number): Promise<{ head: Uint8Array; size: number }> {
  const handle = await openFileHandle(fsPath, 'r');
  try {
    const { size } = await handle.stat();
    const buffer = new Uint8Array(Math.min(length, size));
    const { bytesRead } = await handle.read(buffer, 0, buffer.length, 0);
    return { head: buffer.subarray(0, bytesRead), size };
  } finally {
    await handle.close();
  }
}

/**
 * Checks a PDF's header. The edited state (`bytes`) goes to the webview as it is. A local file is only opened for its first bytes: pdf.js fetches it from its webview URI with
 * range requests, so a large file is never read whole by the extension host. Other resources are read whole (their
 * bytes go to the webview).
 */
async function loadPdfFile(uri: vscode.Uri, bytes?: CurrentBytes): Promise<PdfOutcome> {
  try {
    let head: Uint8Array;
    let fileSize: number;
    let data: Uint8Array | undefined;
    if (!bytes && uri.scheme === 'file') {
      ({ head, size: fileSize } = await readFileHead(uri.fsPath, PDF_HEADER_SEARCH_BYTES));
    } else {
      const isPdf = (bytes: Uint8Array): boolean => checkPdf(bytes.subarray(0, PDF_HEADER_SEARCH_BYTES)).error === undefined;
      data = bytes ? await bytes() : await readDocumentBytes(uri, isPdf);
      // The bytes go to the webview in init. A Node Buffer (what git, and so the Git file system, returns) would arrive
      // as { type: 'Buffer', data: [...] }: VS Code's postMessage serializer meets Buffer.toJSON before its typed-array
      // handling. A plain Uint8Array (a copy) is transferred as bytes.
      if (Buffer.isBuffer(data)) data = new Uint8Array(data);
      head = data.subarray(0, PDF_HEADER_SEARCH_BYTES);
      fileSize = data.byteLength;
    }
    const check = checkPdf(head);
    if (check.error !== undefined) return { ok: false, reason: check.error };
    getLog().info(`[pdf] Loaded ${uri.toString(true)} (PDF ${check.version ?? 'version unknown'}, ${fileSize} bytes)`);
    return { ok: true, fileSize, version: check.version, data };
  } catch (err) {
    return { ok: false, error: err ?? new Error('Unknown error') };
  }
}

/** Ids of pages from the edit model of a PDF. */
const isPageList = (pages: unknown): pages is string[] => Array.isArray(pages) && pages.length > 0 && pages.length <= 20_000 && pages.every((id) => typeof id === 'string' && id.length <= 16);

/** A title of the file as a part of a file name: no path, nothing Windows does not take. */
const fileNamePart = (title: string | undefined): string => {
  const text = (title ?? '').replace(/[\x00-\x1f\x7f-\x9f\u200e\u200f\u202a-\u202e\u2066-\u2069\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
  const short = Array.from(text).slice(0, 60).join('').replace(/[. ]+$/, '');
  return short ? ` ${short}` : '';
};

/**
 * PDF view. The host checks the header; pdf.js loads and renders the file in the webview, from its webview
 * URI for local files (the file's folder is a resource root of that panel), otherwise from the bytes sent in init.
 * Links in the PDF that leave the document arrive as openLink (the docx policy: web/mail links and local files).
 */
export class PdfViewerProvider extends EngineEditorProvider<PdfOutcome> {
  static readonly viewType = VIEW_TYPES.pdf;
  protected readonly format = 'pdf';
  protected readonly loadFile = loadPdfFile;

  resolveCustomEditor(
    document: EngineDocument<PdfOutcome>,
    panel: vscode.WebviewPanel,
    _token: vscode.CancellationToken,
  ): void {
    const fileName = fileNameOf(document.uri);
    const roots = baseResourceRoots(this.extensionUri);
    if (document.uri.scheme === 'file') roots.push(vscode.Uri.joinPath(document.uri.with({ query: '', fragment: '' }), '..'));
    panel.webview.options = webviewOptions(roots);
    panel.webview.html = getHtml(panel.webview, this.extensionUri, 'pdf', fileName);

    const session: ViewerSession = new ViewerSession(panel, document.uri, 'pdf', async (msg) => {
      if (msg.type === 'ready') await sendContent();
      else if (msg.type === 'extractPages') await this.extractPages(document, msg.pages);
      else if (msg.type === 'splitPages') await this.splitPages(document, msg.parts);
      else if (msg.type === 'savePdfAs') await this.savePart(document, msg);
      else await handleCommonMessage(session, msg, { allowLocal: true });
    });
    const sendContent = this.connect(document, session, (outcome, editState) => {
      if (!outcome.ok) {
        if (outcome.reason !== undefined) session.postError(`Could not open "${fileName}": ${outcome.reason}`);
        else session.postError(`Could not open "${fileName}"`, outcome.error);
        return;
      }
      const source = outcome.data ? { data: outcome.data } : { uri: panel.webview.asWebviewUri(document.uri).toString() };
      session.post({ type: 'init', kind: 'pdf', fileName, source, fileSize: outcome.fileSize, ...(editState ? { editState } : {}) });
    });
  }

  /** A picture of a page or the text, made by the page. */
  private async savePart(document: EngineDocument<PdfOutcome>, msg: MessageOf<'savePdfAs'>): Promise<void> {
    const what = msg.format === 'png' ? `page ${msg.page}` : 'the text';
    try {
      const target = msg.format === 'png'
        ? await this.saveNew(document, `-page-${msg.page}`, 'png', { filters: { 'PNG picture': ['png'] }, saveLabel: 'Save Picture', title: `Save ${what} as a picture` }, msg.data)
        : await this.saveNew(document, '', 'txt', { filters: { Text: ['txt'] }, saveLabel: 'Save Text', title: 'Save the text of the PDF' }, new TextEncoder().encode(msg.text));
      if (target) void vscode.window.showInformationMessage(`Saved ${what} as ${path.posix.basename(target.path)}.`);
    } catch (err) {
      if (!isEngineRefusal(err)) logError(`[pdf] Could not save ${what} of ${document.fileName}`, err);
      void vscode.window.showErrorMessage(`FileStudio did not save ${what}: ${errorMessageOf(err)}`);
    }
  }

  /** Writes some pages, as they are now, into a new PDF. */
  private async extractPages(document: EngineDocument<PdfOutcome>, pages: string[]): Promise<void> {
    try {
      const { data } = await document.queue.run(async () => {
        if (!document.engine?.read) throw new EngineRefusal('blocked', EDIT_TEXT.notAvailable);
        return (await document.engine.read({ kind: 'extract', pages })) as { data: Uint8Array };
      });
      const title = pages.length === 1 ? 'Save the page as a new PDF' : `Save ${pages.length} pages as a new PDF`;
      const target = await this.saveNew(document, '-pages', 'pdf', { filters: { PDF: ['pdf'] }, saveLabel: 'Save Pages', title }, data);
      if (!target) return;
      const answer = await vscode.window.showInformationMessage(`Saved ${pages.length === 1 ? '1 page' : `${pages.length} pages`} as ${path.posix.basename(target.path)}.`, 'Open');
      if (answer === 'Open') await vscode.commands.executeCommand('vscode.openWith', target, VIEW_TYPES.pdf);
    } catch (err) {
      if (!isEngineRefusal(err)) logError(`[pdf] Could not save pages of ${document.fileName}`, err);
      void vscode.window.showErrorMessage(`FileStudio did not save the pages: ${errorMessageOf(err)}`);
    }
  }

  /** Writes parts of the PDF, as they are now, as new files into a folder the user picks. A file that is there already is never replaced. */
  private async splitPages(document: EngineDocument<PdfOutcome>, parts: { pages: string[]; title?: string }[]): Promise<void> {
    let done = 0;
    try {
      const { dir, name } = path.posix.parse(document.uri.path);
      const [folder] = (await vscode.window.showOpenDialog({ canSelectFiles: false, canSelectFolders: true, defaultUri: document.uri.with({ path: dir, query: '', fragment: '' }), openLabel: 'Save Here', title: `Choose the folder for ${parts.length === 1 ? 'the new file' : `${parts.length} new files`}` })) ?? [];
      if (!folder) return;
      const digits = Math.max(2, String(parts.length).length);
      const targets = parts.map(({ title }, i) => vscode.Uri.joinPath(folder, `${name}-${String(i + 1).padStart(digits, '0')}${fileNamePart(title)}.pdf`));
      const isThere = (target: vscode.Uri): Promise<boolean> => Promise.resolve(vscode.workspace.fs.stat(target)).then(() => true, () => false);
      for (const target of targets) if (await isThere(target)) throw new EngineRefusal('blocked', `${path.posix.basename(target.path)} is in this folder already. Choose another folder.`);
      await vscode.window.withProgress({ location: vscode.ProgressLocation.Notification, title: 'Splitting the PDF', cancellable: true }, async (progress, token) => {
        // (edits wait: all files are parts of the same version)
        await document.queue.run(async () => {
          for (const [i, { pages }] of parts.entries()) {
            if (token.isCancellationRequested) return;
            if (!document.engine?.read) throw new EngineRefusal('blocked', EDIT_TEXT.notAvailable);
            const { data } = (await document.engine.read({ kind: 'extract', pages })) as { data: Uint8Array };
            if (await isThere(targets[i])) throw new EngineRefusal('blocked', `${path.posix.basename(targets[i].path)} is in this folder already.`);
            await vscode.workspace.fs.writeFile(targets[i], data);
            done++;
            progress.report({ message: `${done} of ${parts.length}`, increment: 100 / parts.length });
          }
        });
      });
      const text = `Saved ${done === 1 ? '1 file' : `${done} files`} in ${path.posix.basename(folder.path) || folder.fsPath}.`;
      void vscode.window.showInformationMessage(done < parts.length ? `Stopped. ${text}` : text);
    } catch (err) {
      if (!isEngineRefusal(err)) logError(`[pdf] Could not split ${document.fileName}`, err);
      void vscode.window.showErrorMessage(`FileStudio did not split the PDF${done ? ` completely (${done} of ${parts.length} files are saved)` : ''}: ${errorMessageOf(err)}`);
    }
  }
}

// ===== PPTX =====

const SLIDE_SOURCE_MAX_BYTES = 200 * 1024 * 1024;
/** In the memory of the window: a slide show put VS Code into Zen Mode. */
const ZEN_KEY = 'fileStudio.pptx.showInZenMode';

type PptxOutcome = { ok: true; deck: PptxDeck } | { ok: false; error: unknown };

/** Parses the deck once (renderPptx throws readable messages, keeping the library's error as `cause`). */
async function loadPptxFile(uri: vscode.Uri, bytes?: CurrentBytes): Promise<PptxOutcome> {
  try {
    const deck = await renderPptx(bytes ? await bytes() : await readDocumentBytes(uri, isZipPackage));
    const { slideCount, lossy } = deck.meta;
    getLog().info(
      `[pptx] Loaded ${uri.toString(true)} (${slideCount} slide${slideCount === 1 ? '' : 's'}` +
        `${lossy.length ? `; not displayed: ${lossy.join(', ')}` : ''})`,
    );
    return { ok: true, deck };
  } catch (err) {
    return { ok: false, error: err ?? new Error('Unknown error') };
  }
}

/**
 * Presentation view. init carries the deck outline (slide size, titles, hidden flags); the webview asks for
 * each slide it draws with getSlide (thumbnails included), so a deck with many large pictures is not sent at once.
 */
export class PptxViewerProvider extends EngineEditorProvider<PptxOutcome> {
  static readonly viewType = VIEW_TYPES.pptx;
  protected readonly format = 'pptx';
  protected readonly loadFile = loadPptxFile;
  /** The panel whose slide show has VS Code in Zen Mode. */
  private presenting: vscode.WebviewPanel | undefined;
  /** The changes of the window, one after another. */
  private windowChange = Promise.resolve();

  /** `memory`: of the window. VS Code opens a window again in Zen Mode, but without the show. */
  constructor(extensionUri: vscode.Uri, storageUri?: vscode.Uri, private readonly memory?: vscode.Memento) {
    super(extensionUri, storageUri);
  }

  private sources = 0;

  /** A slide as a picture, made by the page. */
  private async savePicture(document: EngineDocument<PptxOutcome>, { slide, data }: MessageOf<'saveSlidePicture'>): Promise<void> {
    try {
      const target = await this.saveNew(document, `-slide-${slide}`, 'png', { filters: { 'PNG picture': ['png'] }, saveLabel: 'Save Picture', title: `Save slide ${slide} as a picture` }, data);
      if (target) void vscode.window.showInformationMessage(`Saved slide ${slide} as ${path.posix.basename(target.path)}.`);
    } catch (err) {
      if (!isEngineRefusal(err)) logError(`[pptx] Could not save slide ${slide} of ${document.fileName} as a picture`, err);
      void vscode.window.showErrorMessage(`FileStudio did not save slide ${slide}: ${errorMessageOf(err)}`);
    }
  }

  /** The user chooses another presentation; its slides are shown to be chosen from. The file is only read. */
  private async pickSlides(document: EngineDocument<PptxOutcome>, session: ViewerSession): Promise<void> {
    if (!document.engine?.read) return;
    let name = '';
    try {
      const [picked] =
        (await vscode.window.showOpenDialog({
          defaultUri: vscode.Uri.joinPath(document.uri.with({ query: '', fragment: '' }), '..'),
          canSelectMany: false,
          filters: { Presentations: ['pptx', 'ppsx', 'potx', 'pptm'] },
          openLabel: 'Show Slides',
          title: 'Insert slides from another presentation',
        })) ?? [];
      if (!picked) return;
      name = path.posix.basename(picked.path);
      if ((await vscode.workspace.fs.stat(picked)).size > SLIDE_SOURCE_MAX_BYTES) throw new EngineRefusal('blocked', `The file is larger than ${SLIDE_SOURCE_MAX_BYTES / 1024 / 1024} MB.`);
      const data = await vscode.workspace.fs.readFile(picked);
      const id = `s${++this.sources}`;
      const source = await document.queue.run(async () => {
        if (!document.engine?.read) throw new EngineRefusal('blocked', EDIT_TEXT.notAvailable);
        return (await document.engine.read({ kind: 'source', id, data })) as PptxSourceView;
      });
      session.post({ type: 'slideSource', name, source });
    } catch (err) {
      if (!isEngineRefusal(err)) logError(`[pptx] Could not read slides for ${document.fileName}`, err);
      session.post({ type: 'slideSource', name, error: errorMessageOf(err) });
    }
  }

  /** Zen Mode is the only full screen an extension can leave again without knowing how the window was before. */
  private present(panel: vscode.WebviewPanel, on: boolean, keep = false): Promise<void> {
    if (on === (this.presenting === panel)) return Promise.resolve();
    this.presenting = on ? panel : undefined;
    return this.changeWindow(on ? panel : undefined, keep);
  }

  /** `panel`: the one with the show; without: the show is over. `keep`: Zen Mode stays on. */
  private changeWindow(panel: vscode.WebviewPanel | undefined, keep = false): Promise<void> {
    return (this.windowChange = this.windowChange.then(() => this.setZenMode(panel, keep)));
  }

  private async setZenMode(panel: vscode.WebviewPanel | undefined, keep: boolean): Promise<void> {
    if (panel && this.presenting !== panel) return; // over before it began
    try {
      if (keep) {
        await this.memory?.update(ZEN_KEY, undefined);
        if (vscode.workspace.getConfiguration('zenMode').get('centerLayout') === true) await vscode.commands.executeCommand('workbench.action.toggleCenteredLayout'); // the margins were there
        return;
      }
      await vscode.commands.executeCommand('workbench.action.exitZenMode');
      await this.memory?.update(ZEN_KEY, panel ? true : undefined);
      if (!panel) return;
      await vscode.commands.executeCommand('workbench.action.toggleZenMode');
      // Zen Mode puts wide margins beside a single editor.
      if (vscode.workspace.getConfiguration('zenMode').get('centerLayout') === true) await vscode.commands.executeCommand('workbench.action.toggleCenteredLayout');
      if (this.presenting === panel) panel.reveal(undefined, false); // the keys go to the slides
    } catch (err) {
      logError('[pptx] Could not change the window for the slide show', err);
    }
  }

  resolveCustomEditor(
    document: EngineDocument<PptxOutcome>,
    panel: vscode.WebviewPanel,
    _token: vscode.CancellationToken,
  ): void {
    const fileName = fileNameOf(document.uri);
    if (!this.presenting && this.memory?.get(ZEN_KEY)) void this.changeWindow(undefined);
    panel.webview.options = webviewOptions(baseResourceRoots(this.extensionUri));
    panel.webview.html = getHtml(panel.webview, this.extensionUri, 'pptx', fileName);
    /**
     * Most slides of any deck sent to this panel. A getSlide past the current deck but below this was sent for a deck
     * the panel showed before a reload removed slides; the new deck's init replaces it, so it gets no answer (an error
     * would replace the new deck). Beyond every deck the panel was shown, the index is simply invalid.
     */
    let slidesShown = 0;

    const sendSlide = async (msg: MessageOf<'getSlide'>): Promise<void> => {
      const outcome = await document.loading;
      if (!outcome.ok) {
        session.postError(`Could not open "${fileName}"`, outcome.error);
        return;
      }
      const { slideCount } = outcome.deck.meta;
      if (msg.index >= slideCount) {
        if (msg.index < slidesShown) {
          getLog().debug(`[pptx] getSlide ${msg.index + 1} of ${fileName} is for the deck before a reload; not answered`);
          return;
        }
        session.postError(
          `Could not display slide ${msg.index + 1}: "${fileName}" has ${slideCount} slide${slideCount === 1 ? '' : 's'}`,
        );
        return;
      }
      let slide: PptxSlide;
      try {
        slide = outcome.deck.getSlide(msg.index);
      } catch (err) {
        session.postError(`Could not display slide ${msg.index + 1} of "${fileName}"`, err);
        return;
      }
      session.post({ type: 'slide', reqId: msg.reqId, index: msg.index, slide });
    };

    const session: ViewerSession = new ViewerSession(panel, document.uri, 'pptx', async (msg) => {
      switch (msg.type) {
        case 'ready':
          await sendContent();
          return;
        case 'getSlide':
          await sendSlide(msg);
          return;
        case 'pickSlides':
          await this.pickSlides(document, session);
          return;
        case 'saveSlidePicture':
          await this.savePicture(document, msg);
          return;
        case 'present':
          await this.present(panel, msg.on, msg.keep);
          return;
        default:
          await handleCommonMessage(session, msg, { allowLocal: true });
      }
    });
    session.onDispose({ dispose: () => void this.present(panel, false) });
    const sendContent = this.connect(document, session, (outcome, editState) => {
      if (!outcome.ok) {
        session.postError(`Could not open "${fileName}"`, outcome.error);
        return;
      }
      const deck = outcome.deck.meta;
      session.post({ type: 'init', kind: 'pptx', fileName, deck, banner: lossyBanner(deck.lossy, 'presentation'), ...(editState ? { editState } : {}) });
      slidesShown = Math.max(slidesShown, deck.slideCount);
    });
  }
}

// ===== TEST API =====
// (v0.2.0, track F; contract §13.3) What integration tests use to drive FileStudio: deliver webview messages, read a
// document's state and answer modal prompts (ask). activate() returns it only when VS Code runs extension tests
// (ExtensionMode.Test); in normal use it does not exist and ask() shows real dialogs.

export interface FileStudioTestApi {
  version: 1;
  /**
   * Deliver a WebviewMessage as if from the first panel of that document; resolves with the messages posted back to it while
   * handling. (0.2.2 S4) `panel`: from the n-th open panel of that document instead (0 = the first; split editors).
   */
  post(uri: string, msg: WebviewMessage, panel?: number): Promise<HostMessage[]>;
  /** (0.2.2 S4) Records what the host posts to every open panel of the document; `stop()` gives one list per panel (as `post` counts them). */
  record?(uri: string): { stop(): HostMessage[][] };
  /** (0.2.2 S4) The sheets of an open workbook now, in tab order (structural edits address them by id). */
  sheets?(uri: string): { id: SheetId; name: string; state: string }[];
  /** Host state of an open document (`version` 0 / `dirty` false until the owning phase registers them). */
  state(uri: string): {
    version: number;
    dirty: boolean;
    editState?: EditState;
    stateId?: number;
    savedStateId?: number;
    generation?: number;
    poisoned?: boolean;
    /** The panel that post() delivers to has said 'ready' (an edit sent before that is answered to a webview that is gone). */
    viewReady: boolean;
    /** (0.2.2 S4) The same for every open panel of the document, in `post` order (split editors). */
    viewsReady?: boolean[];
    /** (0.2.2) Markdown: the mode of that panel (the webview tells the host when it is in another mode). */
    markdownMode?: MarkdownMode;
  };
  /** Queue answers for the next ask() prompts (button text, or undefined = Cancel). */
  answer(id: AskId, button: string | undefined): void;
  /** P1: push one Edit with these package ops into the SheetDocument journal (display apply = no-op). */
  pushPackageOps?(uri: string, ops: PackageOp[], label?: string): Promise<void>;
  /** (0.2.5) Connects an edit engine for documents opened from now on (null = none, undefined = the product's own). */
  setEngine?(format: EngineFormat, loader: EngineLoader | null | undefined): void;
  /** P1: the report of the last save of this workbook. */
  lastSaveReport?(uri: string): SaveReport | undefined;
}

/** True once activate() created the test API (ExtensionMode.Test): ask() then answers from `testAnswers`. */
let testApiEnabled = false;
/** Answers queued by FileStudioTestApi.answer, per prompt id, used in order. */
const testAnswers = new Map<AskId, (string | undefined)[]>();

/** Creates the test API (only for ExtensionMode.Test; see extension.ts). */
export function createTestApi(): FileStudioTestApi {
  testApiEnabled = true;
  const key = (uri: string): string => vscode.Uri.parse(uri, true).toString();
  return {
    version: 1,
    post(uri: string, msg: WebviewMessage, panel = 0): Promise<HostMessage[]> {
      const target = key(uri);
      const session = [...liveSessions].filter((s) => !s.isDisposed && s.uri.toString() === target)[panel];
      if (!session) return Promise.reject(new Error(`No FileStudio panel shows ${uri}${panel ? ` (panel ${panel})` : ''}`));
      return session.deliverForTest(msg);
    },
    record(uri: string): { stop(): HostMessage[][] } {
      const target = key(uri);
      const lists: HostMessage[][] = [];
      const stops = [...liveSessions]
        .filter((s) => !s.isDisposed && s.uri.toString() === target)
        .map((s) => {
          const list: HostMessage[] = [];
          lists.push(list);
          return s.recordForTest(list);
        });
      return {
        stop(): HostMessage[][] {
          for (const stop of stops) stop();
          return lists;
        },
      };
    },
    sheets(uri: string): { id: SheetId; name: string; state: string }[] {
      const model = sheetDocs.get(key(uri))?.model;
      if (!model) throw new Error(`FileStudio has no open workbook ${uri}`);
      return model.getMeta().sheets.map((sh) => ({ id: sh.id ?? '', name: sh.name, state: sh.state }));
    },
    state(uri: string) {
      const target = key(uri);
      const doc = [...editGateDocs.values()].find((d) => d.spec.uri.toString() === target);
      const sheet = sheetDocs.get(target);
      const engineDoc = engineDocs.get(target);
      if (!doc && !sheet && !engineDoc) throw new Error(`FileStudio has no open document ${uri}`);
      const s = sheet?.testState ?? engineDoc?.testState;
      const view = [...liveSessions].find((v) => !v.isDisposed && v.uri.toString() === target);
      const markdownMode = view ? mdViewModes.get(view)?.() : undefined;
      return {
        version: doc?.spec.version?.() ?? sheet?.versions.version ?? engineDoc?.version ?? 0,
        dirty: doc?.spec.dirty?.() ?? sheet?.hasUnsavedChanges ?? engineDoc?.hasUnsavedChanges ?? false,
        ...(doc?.state ? { editState: doc.state } : {}),
        ...(s ? { stateId: s.stateId, savedStateId: s.savedStateId, generation: s.generation, poisoned: s.poisoned } : {}),
        viewReady: view?.isReady ?? false,
        viewsReady: [...liveSessions].filter((v) => !v.isDisposed && v.uri.toString() === target).map((v) => v.isReady),
        ...(markdownMode ? { markdownMode } : {}),
      };
    },
    async pushPackageOps(uri: string, ops: PackageOp[], label = 'Test edit'): Promise<void> {
      const sheet = sheetDocs.get(key(uri));
      if (!sheet) throw new Error(`FileStudio has no open workbook ${uri}`);
      await sheet.loading;
      await sheet.lazyScan(); // the scan result is known before the edit is accepted
      await sheet.queue.run(() => {
        sheet.commit({ label, after: { ops, expect: expectationsOfOps(ops) } });
      });
    },
    setEngine(format: EngineFormat, loader: EngineLoader | null | undefined): void {
      engineHooks.loaders[format] = loader;
    },
    lastSaveReport(uri: string): SaveReport | undefined {
      return sheetDocs.get(key(uri))?.lastSaveReport;
    },
    answer(id: AskId, button: string | undefined): void {
      const queue = testAnswers.get(id) ?? [];
      queue.push(button);
      testAnswers.set(id, queue);
    },
  };
}

// ===== LOGGING =====

let outputChannel: vscode.LogOutputChannel | undefined;

/** The shared "FileStudio" output channel (created on first use). */
export function getLog(): vscode.LogOutputChannel {
  if (!outputChannel) outputChannel = vscode.window.createOutputChannel('FileStudio', { log: true });
  return outputChannel;
}

export function disposeLog(): void {
  outputChannel?.dispose();
  outputChannel = undefined;
}

function logError(message: string, err: unknown): void {
  getLog().error(`${message}: ${errorDetailOf(err)}`);
}