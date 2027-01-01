// (0.2.5) Pictures and charts of a worksheet: reading the drawing parts, planning edits of them, writing them into the
// package (the drawing stage of buildXlsx) and checking what was written. Pure module (no `vscode` import).
// A sheet's drawing is a list of items in file order (= z-order). Every item keeps its place in the list, also the ones
// FileStudio does not know (shapes, groups): they are kept as they are, and only what an edit changes is written.
import {
  PatchError,
  SaveVerifyError,
  RELATIONSHIPS_NS,
  chartPartsOf,
  decodeRange,
  entryNameOf,
  indexToCol,
  isShiftBlock,
  maskXmlMarkup,
  openXlsxPackage,
  parseRels,
  parseXmlAttrs,
  parseZip,
  partSliceText,
  quoteSheetForRef,
  readEntry,
  readPartText,
  relsPartOf,
  resolvePartTarget,
  rewriteFormula,
  setXmlAttr,
  sheetLayout,
  sheetTailStart,
  startTagEnd,
  verifyXmlWellFormed,
  withStartTag,
  worksheetOf,
  writeZip,
  xmlAttrText,
  xmlEscapeAttr,
  xmlEscapeText,
  xmlTopElements,
  xmlUnescape,
  type AnchorEnd,
  type BlockReason,
  type CellData,
  type Edit,
  type EditIntent,
  type PackageOp,
  type PlanResult,
  type Range,
  type RefOp,
  type RowData,
  type SaveYieldHook,
  type SheetId,
  type ShiftBlock,
  type WorkbookModel,
  type ZipPackage,
} from './sheet';
import { shapeView, shapeXml, type ShapeView } from './sheet-shapes';
import { patchSparks, planSparks, verifySparks, type SparkGroup, type SparkIntent, type SparkOp } from './sheet-spark';

interface SsfLib {
  format(fmt: string, value: number, opts?: { date1904?: boolean }): string;
}
// eslint-disable-next-line @typescript-eslint/no-require-imports
const SSF = require('ssf') as SsfLib;

// ===== TYPES =====

export type ChartType = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter';
export type ChartLegend = 'b' | 't' | 'l' | 'r' | 'none';
export const CHART_TYPES: readonly ChartType[] = ['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter'];
export const CHART_LEGENDS: readonly ChartLegend[] = ['b', 't', 'l', 'r', 'none'];
export const PICTURE_MIMES = ['image/png', 'image/jpeg', 'image/gif'] as const;
/** Characters of base64 in one picture (10 MB). */
export const MAX_PICTURE_CHARS = Math.ceil((10 * 1024 * 1024) / 3) * 4;
const MAX_SERIES = 255;
export const MAX_CHART_CELLS = 50_000;
/** A drawing or chart part above this is not read (the objects of that sheet cannot be edited). */
const MAX_PART_BYTES = 16 * 1024 * 1024;
const EMU = 9525;

/** Where an item is, in the units of the file (EMU). */
export interface DrawAnchor {
  kind: 'twoCell' | 'oneCell' | 'absolute';
  editAs?: 'twoCell' | 'oneCell' | 'absolute';
  from?: AnchorEnd;
  to?: AnchorEnd;
  x?: number;
  y?: number;
  cx?: number;
  cy?: number;
}

/** A reference of a series with the values the file stored for it. */
interface ChartRef {
  f?: string;
  points: Map<number, string>;
  count: number;
  format?: string;
  numeric: boolean;
}

interface ChartSeries {
  plot: string;
  secondary: boolean;
  name?: { f?: string; text: string };
  cat?: ChartRef;
  val?: ChartRef;
  color: string;
  pointColors: Map<number, string>;
  line: boolean;
  labels: { value: boolean; percent: boolean; category: boolean; series: boolean; format?: string } | null;
}

export interface ChartInfo {
  /** Element name of the first plot group ('barChart', ...), '' when there is none. */
  plot: string;
  type: ChartType | '';
  groups: number;
  grouping?: string;
  barDir?: string;
  hole?: string;
  marker: boolean;
  /** '' = an automatic title. */
  title?: string;
  titleSize?: number;
  legend: ChartLegend | 'tr';
  axisFormat?: string;
  axisFormat2?: string;
  gridlines: boolean;
  fontSize?: number;
  showHidden: boolean;
  pivot: boolean;
  series: ChartSeries[];
}

/** How a picture is cut and turned. */
interface PictureLook {
  crop?: number[];
  rot?: number;
  flipH?: boolean;
  flipV?: boolean;
}

export interface DrawItem {
  /** Names the item for the whole session (positions change). */
  key: string;
  kind: 'picture' | 'chart' | 'other';
  name: string;
  descr: string;
  anchor: DrawAnchor;
  picture?: { id: string; mime: string; data?: string } & PictureLook;
  chart?: { xml: string; info: ChartInfo };
  /** The XML of a shape, line or text box ('other'): only shown. */
  shape?: string;
  /** The XML of the item while nothing changed it (only the save check compares it). */
  raw?: string;
}

/** One change of a drawing; `index` = the position in the drawing at edit time. */
export type DrawOp =
  | { t: 'add'; key: string; name: string; descr: string; anchor: DrawAnchor; picture?: { mime: string; data: string; look?: PictureLook; size?: [cx: number, cy: number] }; chart?: string }
  | { t: 'place'; index: number; anchor: DrawAnchor }
  | { t: 'delete'; index: number }
  | { t: 'alt'; index: number; text: string }
  | { t: 'chart'; index: number; xml: string };
export type DrawingOp = { kind: 'drawing'; sheet: number; op: DrawOp | SparkOp };

type PxEnd = { r: number; c: number; dx: number; dy: number };

/** A place in the grid in px at 100% zoom: the cells of both corners with offsets, and the box from the top left of A1. */
export interface DrawPlace {
  from: PxEnd;
  to: PxEnd;
  x: number;
  y: number;
  w: number;
  h: number;
}

/** What the webview asks for. */
export type DrawIntent =
  | SparkIntent
  | { t: 'addPicture'; mime: string; data: string; name: string; place: DrawPlace }
  | { t: 'addChart'; chart: ChartType; range: Range; place: DrawPlace }
  | { t: 'place'; key: string; place: DrawPlace }
  | { t: 'paste'; key: string; place: DrawPlace }
  | { t: 'delete'; key: string }
  | { t: 'alt'; key: string; text: string }
  | { t: 'chart'; key: string; chart?: ChartType; title?: string; legend?: ChartLegend; range?: string };

/** One item as the webview draws it (px at 100% zoom). */
export interface DrawView {
  key: string;
  kind: 'picture' | 'chart' | 'shape';
  name: string;
  alt: string;
  shape?: ShapeView;
  from?: PxEnd;
  to?: PxEnd;
  /** An absolute position. */
  at?: { x: number; y: number };
  ext?: { w: number; h: number };
  /** Id of the picture in `media` (of this message or an earlier one); absent = a format a browser cannot show. */
  src?: string;
  crop?: number[];
  rot?: number;
  flipH?: boolean;
  flipV?: boolean;
  chart?: Record<string, unknown>;
  type?: ChartType | '';
  title?: string;
  legend?: ChartLegend | 'tr';
  range?: string;
  /** Why type and data range cannot be changed here. */
  fixed?: string;
  /** The chart of a pivot table: only its place and text can change. */
  pivot?: true;
}

// ===== XML TREE =====
// Small parts only: elements with their offsets in the text, so an edit cuts and puts text and keeps the rest exactly.

export interface XNode {
  local: string;
  prefix: string;
  start: number;
  /** End of the start tag. */
  open: number;
  /** Start of the end tag (= `open` for <a/>). */
  close: number;
  end: number;
  kids: XNode[];
}

export function parseTree(xml: string, where: string): XNode {
  const masked = maskXmlMarkup(xml, true, where);
  if (/<!DOCTYPE/i.test(masked)) throw new PatchError(`${where} has a document type`);
  const top: XNode = { local: '', prefix: '', start: 0, open: 0, close: xml.length, end: xml.length, kids: [] };
  const stack = [top];
  const re = /<(\/?)((?:[A-Za-z_][\w.-]*:)?)([A-Za-z_][\w.-]*)((?:[^<>"']|"[^"]*"|'[^']*')*)>/g;
  for (let m = re.exec(masked); m; m = re.exec(masked)) {
    const at = m.index;
    const end = at + m[0].length;
    if (m[1]) {
      const n = stack.pop();
      if (!n || !stack.length || n.local !== m[3] || n.prefix !== m[2]) throw new PatchError(`${where} is damaged`);
      n.close = at;
      n.end = end;
      continue;
    }
    const node: XNode = { local: m[3], prefix: m[2], start: at, open: end, close: end, end, kids: [] };
    stack[stack.length - 1].kids.push(node);
    if (!m[4].endsWith('/')) stack.push(node);
    if (stack.length > 200) throw new PatchError(`${where} is nested too deeply`);
  }
  if (stack.length !== 1 || top.kids.length !== 1) throw new PatchError(`${where} is damaged`);
  return top.kids[0];
}

export const kid = (n: XNode | undefined, ...path: string[]): XNode | undefined => path.reduce<XNode | undefined>((x, local) => x?.kids.find((k) => k.local === local), n);
export const kidsOf = (n: XNode | undefined, local: string): XNode[] => (n?.kids ?? []).filter((k) => k.local === local);
export function* deep(n: XNode): Generator<XNode> {
  for (const k of n.kids) {
    yield k;
    yield* deep(k);
  }
}
const find = (n: XNode | undefined, local: string): XNode | undefined => {
  if (n) for (const k of deep(n)) if (k.local === local) return k;
  return undefined;
};
const attrsAt = (xml: string, n: XNode): ReturnType<typeof parseXmlAttrs> => parseXmlAttrs(xml.slice(n.start, n.open));
export const attr = (xml: string, n: XNode | undefined, name: string): string | undefined => (n ? xmlAttrText(attrsAt(xml, n), name) : undefined);
export const textOf = (xml: string, n: XNode | undefined): string => (n ? xmlUnescape(xml.slice(n.open, n.close)) : '');
/** `val` of a child element. */
const val = (xml: string, n: XNode | undefined, local: string): string | undefined => attr(xml, kid(n, local), 'val');
const flag = (xml: string, n: XNode | undefined, local: string): boolean => {
  const k = kid(n, local);
  return !!k && !['0', 'false'].includes(attr(xml, k, 'val') ?? '1');
};
export const cut = (xml: string, n: XNode): string => xml.slice(n.start, n.end);

export type TextEdit = [from: number, to: number, text: string];

/** Text with pieces replaced (they do not overlap). */
export function splice(xml: string, edits: TextEdit[]): string {
  const out: string[] = [];
  let last = xml.length;
  for (const [a, b, text] of [...edits].sort((x, y) => y[0] - x[0] || y[1] - x[1])) {
    out.push(xml.slice(b, last), text);
    last = a;
  }
  return out.concat(xml.slice(0, last)).reverse().join('');
}

/** The edit that puts `add` before the end of `n` (which can be <n/>). */
function inside(xml: string, n: XNode, add: string): TextEdit {
  if (n.end !== n.open || xml[n.open - 2] !== '/') return [n.close, n.close, add];
  return [n.open - 2, n.open, `>${add}</${n.prefix}${n.local}>`];
}

// ===== READING CHARTS =====

const KNOWN_PLOTS: Readonly<Record<string, ChartType>> = {
  barChart: 'column', bar3DChart: 'column', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area',
  pieChart: 'pie', pie3DChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter',
};
const CATEGORY_PLOTS: ReadonlySet<string> = new Set(['barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'areaChart', 'area3DChart']);
const AXES: ReadonlySet<string> = new Set(['catAx', 'valAx', 'dateAx', 'serAx']);

const realFormat = (f: string | undefined): string | undefined => (f && f.trim() && f.trim().toLowerCase() !== 'general' ? f : undefined);

function readRef(xml: string, n: XNode | undefined): ChartRef | undefined {
  const src = n?.kids.find((k) => ['numRef', 'strRef', 'multiLvlStrRef', 'numLit', 'strLit'].includes(k.local));
  if (!src) return undefined;
  const cache = src.local.endsWith('Lit') ? src : src.kids.find((k) => k.local.endsWith('Cache'));
  const points = new Map<number, string>();
  let count = Number(val(xml, cache, 'ptCount')) || 0;
  for (const pt of kidsOf(src.local === 'multiLvlStrRef' ? kid(cache, 'lvl') : cache, 'pt')) {
    const idx = Number(attr(xml, pt, 'idx'));
    if (!Number.isInteger(idx) || idx < 0 || idx >= MAX_CHART_CELLS) continue;
    points.set(idx, textOf(xml, kid(pt, 'v')));
    count = Math.max(count, idx + 1);
  }
  const f = kid(src, 'f');
  return { f: f ? textOf(xml, f).trim() : undefined, points, count: Math.min(MAX_CHART_CELLS, count), format: realFormat(textOf(xml, kid(cache, 'formatCode'))), numeric: src.local.startsWith('num') };
}

/** The solid colour of a fill: '#RRGGBB' or 'accent1'; '' = none. */
function solidOf(xml: string, spPr: XNode | undefined): string {
  const fill = kid(spPr, 'solidFill') ?? kid(spPr, 'ln', 'solidFill');
  const rgb = val(xml, fill, 'srgbClr');
  if (rgb && /^[0-9a-f]{6}$/i.test(rgb)) return `#${rgb.toUpperCase()}`;
  const scheme = val(xml, fill, 'schemeClr');
  return scheme && /^accent[1-6]$/.test(scheme) ? scheme : '';
}

function readLabels(xml: string, n: XNode | undefined, format: string | undefined): ChartSeries['labels'] {
  if (!n || flag(xml, n, 'delete')) return null;
  const labels = { value: flag(xml, n, 'showVal'), percent: flag(xml, n, 'showPercent'), category: flag(xml, n, 'showCatName'), series: flag(xml, n, 'showSerName') };
  if (!labels.value && !labels.percent && !labels.category && !labels.series) return null;
  const own = kid(n, 'numFmt');
  const f = (own && attr(xml, own, 'sourceLinked') !== '1' ? realFormat(attr(xml, own, 'formatCode')) : undefined) ?? format;
  return f ? { ...labels, format: f } : labels;
}

/** Text size in points of the first text properties with a size. */
function sizeOf(xml: string, n: XNode | undefined): number | undefined {
  if (!n) return undefined;
  for (const k of deep(n)) {
    const sz = k.local === 'defRPr' || k.local === 'rPr' ? Number(attr(xml, k, 'sz')) : 0;
    if (sz > 0) return sz / 100;
  }
  return undefined;
}

/** The text of a rich title: one line per paragraph. */
function richText(xml: string, n: XNode): string {
  return kidsOf(n, 'p').map((p) => p.kids.map((r) => (r.local === 'br' ? '\n' : textOf(xml, kid(r, 't')))).join('')).join('\n');
}

const plotOf = (area: XNode | undefined): XNode | undefined => area?.kids.find((k) => /Chart$/.test(k.local));

export function readChart(xml: string, where = 'the chart'): ChartInfo {
  const root = parseTree(xml, where);
  const chart = kid(root, 'chart');
  const area = kid(chart, 'plotArea');
  if (root.local !== 'chartSpace' || !chart || !area) throw new PatchError(`${where} is not a chart`);
  const groups = area.kids.filter((k) => /Chart$/.test(k.local) && kid(k, 'ser'));
  const first = groups[0] ?? plotOf(area);
  const axIds = (g: XNode): string[] => kidsOf(g, 'axId').map((a) => attr(xml, a, 'val') ?? '');
  const series: ChartSeries[] = [];
  for (const g of groups) {
    const secondary = g !== first && axIds(g).join() !== axIds(first as XNode).join();
    for (const s of kidsOf(g, 'ser').slice(0, MAX_SERIES)) {
      const tx = kid(s, 'tx');
      const nameRef = readRef(xml, tx);
      const literal = kid(tx, 'v');
      const value = readRef(xml, kid(s, 'val') ?? kid(s, 'yVal'));
      series.push({
        plot: g.local,
        secondary,
        name: nameRef ? { f: nameRef.f, text: [...nameRef.points.values()].join(' ') } : literal ? { text: textOf(xml, literal) } : undefined,
        cat: readRef(xml, kid(s, 'cat') ?? kid(s, 'xVal')),
        val: value,
        color: solidOf(xml, kid(s, 'spPr')),
        pointColors: new Map(kidsOf(s, 'dPt').map((p) => [Number(val(xml, p, 'idx')), solidOf(xml, kid(p, 'spPr'))])),
        line: g.local === 'scatterChart' && !kid(s, 'spPr', 'ln', 'noFill') && val(xml, g, 'scatterStyle') !== 'marker',
        labels: readLabels(xml, kid(s, 'dLbls') ?? kid(g, 'dLbls'), value?.format),
      });
    }
  }
  const barDir = val(xml, first, 'barDir');
  const type = KNOWN_PLOTS[first?.local ?? ''] ?? '';
  const valueAxis = (g: XNode | undefined): XNode | undefined => {
    const own = area.kids.filter((k) => k.local === 'valAx' && g && axIds(g).includes(val(xml, k, 'axId') ?? ''));
    return own.find((k) => (barDir === 'bar' ? ['b', 't'] : ['l', 'r']).includes(val(xml, k, 'axPos') ?? '')) ?? own[0];
  };
  const axisFormat = (g: XNode | undefined, s: ChartSeries | undefined): string | undefined => {
    const fmt = kid(valueAxis(g), 'numFmt');
    return !fmt || attr(xml, fmt, 'sourceLinked') === '1' ? s?.val?.format : realFormat(attr(xml, fmt, 'formatCode'));
  };
  const second = series.find((s) => s.secondary);
  const title = flag(xml, chart, 'autoTitleDeleted') ? undefined : kid(chart, 'title');
  // No title element: Excel still shows the name of the only series (of the first one in a pie) unless it was deleted.
  const auto = !title && !!kid(chart, 'autoTitleDeleted') && !flag(xml, chart, 'autoTitleDeleted') && (series.length === 1 || type === 'pie') && !!series[0]?.name;
  const tx = kid(title, 'tx');
  const rich = kid(tx, 'rich');
  const legend = kid(chart, 'legend');
  return {
    plot: first?.local ?? '',
    type: type === 'column' && barDir === 'bar' ? 'bar' : type,
    groups: groups.length,
    grouping: val(xml, first, 'grouping'),
    barDir,
    hole: val(xml, first, 'holeSize'),
    marker: first?.local === 'lineChart' && flag(xml, first, 'marker') && !kidsOf(first, 'ser').every((s) => val(xml, kid(s, 'marker'), 'symbol') === 'none'),
    title: title ? (rich ? richText(xml, rich) : [...(readRef(xml, tx)?.points.values() ?? [])].join(' ')).trim() : auto ? '' : undefined,
    titleSize: sizeOf(xml, title),
    legend: legend ? ((val(xml, legend, 'legendPos') ?? 'r') as ChartInfo['legend']) : 'none',
    axisFormat: axisFormat(first, series[0]),
    axisFormat2: second ? axisFormat(groups.find((g) => g !== first && g.local === second.plot && axIds(g).join() !== axIds(first as XNode).join()), second) : undefined,
    gridlines: !!kid(valueAxis(first), 'majorGridlines'),
    fontSize: sizeOf(xml, kid(root, 'txPr')) ?? sizeOf(xml, area.kids.find((k) => AXES.has(k.local) && kid(k, 'txPr'))) ?? sizeOf(xml, legend),
    showHidden: !!kid(chart, 'plotVisOnly') && !flag(xml, chart, 'plotVisOnly'),
    pivot: !!kid(root, 'pivotSource'),
    series,
  };
}

// ===== CHART DATA FROM THE CELLS =====

/** The areas of a reference; undefined = not a plain reference to cells of this workbook. */
export function refAreas(m: WorkbookModel, f: string, follow = true): { sheet: SheetId; range: Range }[] | undefined {
  const out: { sheet: SheetId; range: Range }[] = [];
  const inner = /^\((.*)\)$/s.exec(f.trim())?.[1] ?? f.trim();
  const parts = inner.match(/(?:'(?:[^']|'')*'|[^,'])+/g) ?? [];
  if (!parts.length || parts.length > 100) return undefined;
  for (const part of parts) {
    const p = /^(?:'((?:[^']|'')+)'|([^'!:,()]+))!(.+)$/s.exec(part.trim());
    const sheet = p ? m.sheetIdAt(m.sheetNames().findIndex((n) => n.toLowerCase() === (p[1]?.replace(/''/g, "'") ?? p[2]).toLowerCase())) : undefined;
    const range = p && sheet ? decodeRange(p[3].replace(/\$/g, '')) : undefined;
    if (sheet && range) {
      out.push({ sheet, range });
      continue;
    }
    if (!follow || parts.length > 1) return undefined;
    const name = (p ? p[3] : part).trim().toLowerCase();
    const defs = (m.definedNamesNow() ?? []).filter((d) => d.name.toLowerCase() === name && (d.local === undefined || m.sheetIdOfLocal(d.local) === sheet));
    return defs.length ? refAreas(m, (defs.find((d) => d.local !== undefined) ?? defs[0]).text, false) : undefined;
  }
  return out;
}

/** The rows of big sheets that the charts read (WorkbookModel.ensureRows). */
export function chartRows(m: WorkbookModel, items: readonly DrawItem[]): Map<SheetId, Range[]> {
  const out = new Map<SheetId, Range[]>();
  for (const it of items) {
    for (const s of it.chart?.info.series ?? []) {
      for (const f of [s.name?.f, s.cat?.f, s.val?.f]) {
        for (const a of (f && refAreas(m, f)) || []) if (m.isLazy(a.sheet)) out.set(a.sheet, [...(out.get(a.sheet) ?? []), clip(m, a.sheet, a.range)]);
      }
    }
  }
  return out;
}

/** The cells a typed data range names; `sheetId` = the sheet of the chart, for a range without a sheet name. */
export function typedRange(m: WorkbookModel, sheetId: SheetId, text: string): { sheet: SheetId; range: Range } | undefined {
  const areas = refAreas(m, text, false) ?? refAreas(m, `${quoteSheetForRef(m.sheetNames()[m.sheetIndexOf(sheetId)])}!${text}`, false);
  return areas?.length === 1 ? areas[0] : undefined;
}

/** The rows of a big sheet that the planner reads for this change. */
export function drawingRows(m: WorkbookModel, sheetId: SheetId, op: DrawIntent): { sheet: SheetId; range: Range } | undefined {
  const at = op.t === 'addChart' ? { sheet: sheetId, range: op.range } : op.t === 'chart' && op.range !== undefined ? typedRange(m, sheetId, op.range) : undefined;
  return at && m.isLazy(at.sheet) ? { sheet: at.sheet, range: clip(m, at.sheet, at.range) } : undefined;
}

/** A whole column or row: only what is in use (its empty end is not part of the chart either). */
export function clip(m: WorkbookModel, sheet: SheetId, g: Range): Range {
  const meta = m.sheetMeta(sheet);
  return { ...g, r1: g.r1 === 1_048_575 ? Math.max(g.r0, (meta?.rowCount ?? 1) - 1) : g.r1, c1: g.c1 === 16_383 ? Math.max(g.c0, (meta?.colCount ?? 1) - 1) : g.c1 };
}

interface CellPoint {
  /** null = empty. */
  v: string | number | null;
  text: string;
}
interface CellPoints {
  points: CellPoint[];
  format?: string;
  /** Rows and columns of the first area. */
  rows: number;
  cols: number;
}

function pointOf(cell: CellData | undefined): CellPoint {
  const v = cell?.v;
  if (!cell || v === undefined || v === null || v === '') return { v: null, text: '' };
  if (cell.t === 'e') return { v: null, text: String(v) };
  return { v: typeof v === 'number' ? v : String(v), text: cell.w ?? String(v) };
}

/** The cells of a reference now; undefined = they cannot be read here (then the stored values are used). */
export function cellPoints(m: WorkbookModel, f: string, showHidden: boolean): CellPoints | undefined {
  const areas = refAreas(m, f)?.map((a) => ({ sheet: a.sheet, range: clip(m, a.sheet, a.range) }));
  if (!areas || areas.reduce((n, { range: g }) => n + (g.r1 - g.r0 + 1) * (g.c1 - g.c0 + 1), 0) > MAX_CHART_CELLS) return undefined;
  const points: CellPoint[] = [];
  let format: string | undefined;
  for (const { sheet, range: g } of areas) {
    let rows: RowData[];
    try {
      rows = m.getRows(m.sheetIndexOf(sheet), g.r0, g.r1 + 1, g.c0, g.c1).rows;
    } catch {
      return undefined; // rows of a big sheet that are not in memory
    }
    const cols = m.sheetMeta(sheet)?.cols;
    const byRow = new Map(rows.map((r) => [r.r, new Map(r.cells.map((c) => [c.c, c]))]));
    for (let r = g.r0; r <= g.r1; r++) {
      if (!showHidden && m.rowHiddenAt(sheet, r)) continue;
      for (let c = g.c0; c <= g.c1; c++) {
        if (!showHidden && cols?.[c]?.hidden) continue;
        const p = pointOf(byRow.get(r)?.get(c));
        points.push(p);
        if (format === undefined && typeof p.v === 'number') format = realFormat(m.lookOf(sheet, r, c).numFmt) ?? '';
      }
    }
  }
  const { range: g } = areas[0];
  return { points, format: format || undefined, rows: g.r1 - g.r0 + 1, cols: g.c1 - g.c0 + 1 };
}

/** The stored values of a reference. */
function cachedPoints(ref: ChartRef, date1904: boolean): CellPoints {
  const points: CellPoint[] = [];
  for (let i = 0; i < ref.count; i++) {
    const text = ref.points.get(i);
    const n = text === undefined || text.trim() === '' ? NaN : Number(text);
    let shown = text ?? '';
    if (ref.numeric && ref.format && Number.isFinite(n)) {
      try {
        shown = SSF.format(ref.format, n, { date1904 });
      } catch {
        // shown as the plain number
      }
    }
    points.push({ v: text === undefined ? null : ref.numeric && Number.isFinite(n) ? n : text, text: shown });
  }
  return { points, format: ref.numeric ? ref.format : undefined, rows: points.length, cols: 1 };
}

/** The values a chart shows now: from the cells, else as the file stored them. */
function livePoints(m: WorkbookModel, ref: ChartRef | undefined, showHidden: boolean): CellPoints | undefined {
  return ref && ((ref.f && cellPoints(m, ref.f, showHidden)) || cachedPoints(ref, m.usesDate1904));
}

/** Category labels: of several columns (rows) the one next to the values, like the lowest line of Excel's axis. */
function labelsOf(p: CellPoints | undefined, n: number): string[] {
  if (!p) return [];
  if (p.points.length > n && p.rows > 1 && p.cols > 1 && p.points.length === p.rows * p.cols) {
    if (p.rows === n) return Array.from({ length: n }, (_, i) => p.points[i * p.cols + p.cols - 1].text);
    return p.points.slice((p.rows - 1) * p.cols).map((x) => x.text);
  }
  return p.points.map((x) => x.text);
}

/** The chart in the shape the chart drawing of the webview takes (the same as a chart of a presentation). */
export function chartElement(m: WorkbookModel, info: ChartInfo): Record<string, unknown> {
  const accents = m.accentColors();
  const colour = (c: string, i: number): string => (c.startsWith('accent') ? accents[Number(c.slice(6)) - 1] : c) || accents[i % 6];
  const combo = info.groups > 1 && info.series.every((s) => CATEGORY_PLOTS.has(s.plot));
  const series = combo ? info.series : info.series.filter((s) => s.plot === info.plot);
  const names = series.map((s) => (s.name?.f && cellPoints(m, s.name.f, true)?.points.map((p) => p.text).filter(Boolean).join(' ')) || s.name?.text || '');
  const values = series.map((s) => livePoints(m, s.val, info.showHidden));
  const number = (p: CellPoint | undefined): number | null => (!p || p.v === null ? null : typeof p.v === 'number' ? p.v : 0);
  const linked = info.axisFormat === info.series[0]?.val?.format; // the axis shows the format of the cells
  const el: Record<string, unknown> = {
    chartType: info.plot,
    barDir: info.barDir,
    grouping: info.grouping,
    holeSize: info.hole,
    marker: info.marker,
    legend: info.legend,
    gridlines: info.gridlines,
    fontSize: info.fontSize ?? 10,
    titleSize: info.titleSize ?? 14,
    valueFormat: linked ? values[0]?.format : info.axisFormat,
    valueFormat2: info.axisFormat2,
    dataLabels: series.map((s, i) => s.labels && { ...s.labels, format: s.labels.format ?? values[i]?.format }),
  };
  if (info.title !== undefined) el.title = info.title || ((series.length === 1 || info.type === 'pie') && names[0]) || 'Chart Title';
  if (info.plot === 'scatterChart' || info.plot === 'bubbleChart') {
    const xs = series.map((s, i) => {
      const x = livePoints(m, s.cat, info.showHidden)?.points;
      const counted = !x || x.some((p) => typeof p.v === 'string'); // texts as X values: Excel counts 1, 2, 3
      return (values[i]?.points ?? []).map((_, k) => (counted ? k + 1 : (x[k]?.v ?? null)));
    });
    el.data = [xs[0] ?? [], ...values.map((v) => (v?.points ?? []).map(number))];
    el.xs = xs;
    el.lines = series.map((s) => s.line);
    el.seriesNames = names;
    el.colors = series.map((s, i) => colour(s.color, i));
    return el;
  }
  const count = Math.max(0, ...values.map((v) => v?.points.length ?? 0));
  let shown: string[] | undefined;
  for (let i = 0; i < series.length && !shown?.length; i++) shown = labelsOf(livePoints(m, series[i].cat, info.showHidden), values[i]?.points.length ?? 0);
  const xlabels = Object.fromEntries(Array.from({ length: count }, (_, k) => [k, shown?.length ? (shown[k] ?? '') : String(k + 1)]));
  el.data = series.map((_, i) => ({ key: names[i], values: Array.from({ length: count }, (__, k) => ({ x: String(k), y: number(values[i]?.points[k]) })), xlabels }));
  el.colors =
    info.type === 'pie' || info.type === 'doughnut'
      ? Array.from({ length: Math.min(count, 1000) }, (_, k) => colour(series[0]?.pointColors.get(k) ?? '', k))
      : series.map((s, i) => colour(s.color, i));
  if (combo) {
    el.seriesTypes = series.map((s) => s.plot);
    el.secondary = series.map((s) => s.secondary);
  }
  return el;
}

const absRange = (g: Range): string => {
  const a = `$${indexToCol(g.c0)}$${g.r0 + 1}`;
  const b = `$${indexToCol(g.c1)}$${g.r1 + 1}`;
  return a === b ? a : `${a}:${b}`;
};

/** One range that holds the names, categories and values of a chart (the "Data range" box shows it); '' = more than one. */
function chartRange(m: WorkbookModel, info: ChartInfo): string {
  let sheet: SheetId | undefined;
  let box: Range | undefined;
  for (const s of info.series) {
    for (const f of [s.name?.f, s.cat?.f, s.val?.f]) {
      if (!f) continue;
      const areas = refAreas(m, f);
      if (areas?.length !== 1 || (sheet && areas[0].sheet !== sheet)) return '';
      const g = areas[0].range;
      sheet = areas[0].sheet;
      box = box ? { r0: Math.min(box.r0, g.r0), c0: Math.min(box.c0, g.c0), r1: Math.max(box.r1, g.r1), c1: Math.max(box.c1, g.c1) } : g;
    }
  }
  return sheet && box ? `${quoteSheetForRef(m.sheetNames()[m.sheetIndexOf(sheet)])}!${absRange(box).replace(/\$/g, '')}` : '';
}

// ===== WRITING CHARTS =====

const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

/** One series read from a range. */
interface SeriesData {
  name?: { f: string; text: string };
  cat?: { f: string; data: CellPoints };
  val: { f: string; data: CellPoints };
}

/** How Excel reads a selected range: a first row / column of texts names the series and the categories. A text = why not. */
function seriesOfRange(m: WorkbookModel, sheet: SheetId, range: Range, type: ChartType): SeriesData[] | string {
  const g = clip(m, sheet, range);
  const [rows, cols] = [g.r1 - g.r0 + 1, g.c1 - g.c0 + 1];
  if (rows * cols > MAX_CHART_CELLS) return `The data range is too large (max ${MAX_CHART_CELLS.toLocaleString('en-US')} cells).`;
  const q = quoteSheetForRef(m.sheetNames()[m.sheetIndexOf(sheet)]);
  const read = (x: Range): { f: string; data: CellPoints } => {
    const f = `${q}!${absRange(x)}`;
    return { f, data: cellPoints(m, f, true) ?? { points: [], rows: 0, cols: 0 } };
  };
  const all = read(g).data.points;
  if (!all.length) return 'The cells of the data range could not be read.';
  const cell = (r: number, c: number): CellPoint => all[r * cols + c];
  const isLabel = (r: number, c: number): boolean => typeof cell(r, c).v !== 'number' || m.isDateFormat(m.lookOf(sheet, g.r0 + r, g.c0 + c).numFmt ?? 'General');
  const labels = (list: [number, number][]): boolean => list.some(([r, c]) => cell(r, c).v !== null) && list.every(([r, c]) => isLabel(r, c));
  const corner = cell(0, 0).v === null;
  const down = Array.from({ length: Math.max(1, rows - 1) }, (_, i): [number, number] => [rows > 1 ? i + 1 : 0, 0]);
  const across = Array.from({ length: Math.max(1, cols - 1) }, (_, i): [number, number] => [0, cols > 1 ? i + 1 : 0]);
  // A scatter chart always takes its X values from the first column.
  const headCol = cols > 1 && ((corner && rows > 1) || type === 'scatter' || labels(down));
  const headRow = rows > 1 && ((corner && cols > 1) || labels(across));
  const body: Range = { ...g, r0: g.r0 + (headRow ? 1 : 0), c0: g.c0 + (headCol ? 1 : 0) };
  const byCol = type === 'scatter' ? rows > 1 : body.r1 - body.r0 >= body.c1 - body.c0;
  const n = byCol ? body.c1 - body.c0 + 1 : body.r1 - body.r0 + 1;
  if (n > MAX_SERIES) return `A chart can have at most ${MAX_SERIES} series. Select fewer cells.`;
  const catBox: Range | undefined = byCol ? (headCol ? { ...body, c0: g.c0, c1: g.c0 } : undefined) : headRow ? { ...body, r0: g.r0, r1: g.r0 } : undefined;
  const cat = catBox && read(catBox);
  const out: SeriesData[] = [];
  for (let i = 0; i < n; i++) {
    const at = (byCol ? body.c0 : body.r0) + i;
    const nameBox: Range | undefined = byCol ? (headRow ? { r0: g.r0, r1: g.r0, c0: at, c1: at } : undefined) : headCol ? { r0: at, r1: at, c0: g.c0, c1: g.c0 } : undefined;
    const name = nameBox && read(nameBox);
    out.push({ name: name && { f: name.f, text: name.data.points[0]?.text ?? '' }, cat, val: read(byCol ? { ...body, c0: at, c1: at } : { ...body, r0: at, r1: at }) });
  }
  if (!out.some((s) => s.val.data.points.some((p) => typeof p.v === 'number'))) return 'There are no numbers in these cells. Select the cells with the numbers of the chart.';
  return out;
}

/** Characters XML cannot store become U+FFFD (a stored label only: Excel reads the cell again). */
const xmlSafe = (text: string): string => text.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, '\ufffd');

/** The XML of chart parts; C = the prefix of the chart namespace in the part (some writers use none). */
class ChartXml {
  constructor(private readonly C: string) {}

  e(name: string, body: string): string {
    return body ? `<${this.C}${name}>${body}</${this.C}${name}>` : `<${this.C}${name}/>`;
  }
  v(name: string, value: string | number): string {
    return `<${this.C}${name} val="${value}"/>`;
  }
  private points(p: CellPoints, numeric: boolean): string {
    const pt = (x: CellPoint, i: number): string => (x.v === null || (numeric && typeof x.v !== 'number') ? '' : `<${this.C}pt idx="${i}">${this.e('v', xmlEscapeText(xmlSafe(numeric ? String(x.v) : x.text)))}</${this.C}pt>`);
    return this.v('ptCount', p.points.length) + p.points.map(pt).join('');
  }
  private num(r: { f: string; data: CellPoints }): string {
    return this.e('numRef', this.e('f', xmlEscapeText(r.f)) + this.e('numCache', this.e('formatCode', xmlEscapeText(r.data.format ?? 'General')) + this.points(r.data, true)));
  }
  private str(r: { f: string; data: CellPoints }): string {
    return this.e('strRef', this.e('f', xmlEscapeText(r.f)) + this.e('strCache', this.points(r.data, false)));
  }
  /** Categories and values of a series. */
  data(type: ChartType, s: SeriesData): string {
    const p = s.cat?.data.points ?? [];
    const numeric = p.some((x) => x.v !== null) && p.every((x) => typeof x.v !== 'string');
    const cat = s.cat ? this.e(type === 'scatter' ? 'xVal' : 'cat', numeric ? this.num(s.cat) : this.str(s.cat)) : '';
    return cat + this.e(type === 'scatter' ? 'yVal' : 'val', this.num(s.val));
  }
  name(s: SeriesData): string {
    return s.name ? this.e('tx', this.str({ f: s.name.f, data: { points: [{ v: s.name.text || null, text: s.name.text }], rows: 1, cols: 1 } })) : '';
  }
  private look(body: string): string {
    return `<${this.C}spPr xmlns:a="${A_NS}">${body}</${this.C}spPr>`;
  }
  /** A series: `name`, `labels` and `data` are XML. */
  series(type: ChartType, i: number, x: { name: string; data: string; color?: string; labels?: string }): string {
    const fill = `<a:solidFill>${x.color || `<a:schemeClr val="accent${(i % 6) + 1}"/>`}</a:solidFill>`;
    const look: Record<ChartType, string> = {
      column: this.look(fill) + this.v('invertIfNegative', 0),
      bar: this.look(fill) + this.v('invertIfNegative', 0),
      area: this.look(fill),
      line: this.look(`<a:ln w="28575" cap="rnd">${fill}<a:round/></a:ln>`) + this.e('marker', this.v('symbol', 'none')),
      scatter: this.look('<a:ln w="19050"><a:noFill/></a:ln>') + this.e('marker', this.v('symbol', 'circle') + this.v('size', 5) + this.look(fill)),
      pie: '',
      doughnut: '',
    };
    return this.e('ser', this.v('idx', i) + this.v('order', i) + x.name + look[type] + (x.labels ?? '') + x.data + (type === 'line' || type === 'scatter' ? this.v('smooth', 0) : ''));
  }
  fresh(type: ChartType, i: number, s: SeriesData): string {
    return this.series(type, i, { name: this.name(s), data: this.data(type, s) });
  }
  private axis(kind: 'catAx' | 'valAx', id: string, cross: string, pos: string, grid: boolean, between: string): string {
    const line = this.look('<a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln>');
    return this.e(kind,
      this.v('axId', id) + this.e('scaling', this.v('orientation', 'minMax')) + this.v('delete', 0) + this.v('axPos', pos) + (grid ? this.e('majorGridlines', line) : '') +
      `<${this.C}numFmt formatCode="General" sourceLinked="1"/>` + this.v('majorTickMark', 'none') + this.v('minorTickMark', 'none') + this.v('tickLblPos', 'nextTo') + line + this.v('crossAx', cross) + this.v('crosses', 'autoZero') +
      (kind === 'catAx' ? this.v('auto', 1) + this.v('lblAlgn', 'ctr') + this.v('lblOffset', 100) + this.v('noMultiLvlLbl', 0) : this.v('crossBetween', between)));
  }
  axes(type: ChartType, [a, b]: readonly [string, string]): string {
    if (type === 'pie' || type === 'doughnut') return '';
    if (type === 'scatter') return this.axis('valAx', a, b, 'b', false, 'midCat') + this.axis('valAx', b, a, 'l', true, 'midCat');
    return this.axis('catAx', a, b, type === 'bar' ? 'l' : 'b', false, '') + this.axis('valAx', b, a, type === 'bar' ? 'b' : 'l', true, type === 'area' ? 'midCat' : 'between');
  }
  group(type: ChartType, series: string, [a, b]: readonly [string, string], grouping?: string): string {
    const ids = this.v('axId', a) + this.v('axId', b);
    const stacked = grouping === 'stacked' || grouping === 'percentStacked' ? grouping : undefined;
    const vary = (on: 0 | 1): string => this.v('varyColors', on);
    switch (type) {
      case 'column':
      case 'bar':
        return this.e('barChart', this.v('barDir', type === 'bar' ? 'bar' : 'col') + this.v('grouping', stacked ?? 'clustered') + vary(0) + series + this.v('gapWidth', 150) + (stacked ? this.v('overlap', 100) : '') + ids);
      case 'line':
        return this.e('lineChart', this.v('grouping', stacked ?? 'standard') + vary(0) + series + this.v('marker', 1) + ids);
      case 'area':
        return this.e('areaChart', this.v('grouping', stacked ?? 'standard') + vary(0) + series + ids);
      case 'pie':
        return this.e('pieChart', vary(1) + series + this.v('firstSliceAng', 0));
      case 'doughnut':
        return this.e('doughnutChart', vary(1) + series + this.v('firstSliceAng', 0) + this.v('holeSize', 50));
      case 'scatter':
        return this.e('scatterChart', this.v('scatterStyle', 'lineMarker') + vary(0) + series + ids);
    }
  }
  /** The text of a title; `old`: the parts of the text before that carry its look. */
  titleText(text: string, old: { body: string; list: string; paragraph: string; run: string }): string {
    const lines = text.split('\n').map((t) => `<a:p>${old.paragraph}<a:r>${old.run}<a:t>${xmlEscapeText(t)}</a:t></a:r></a:p>`);
    return this.e('tx', `<${this.C}rich xmlns:a="${A_NS}">${old.body}${old.list}${lines.join('')}</${this.C}rich>`);
  }
}

const NEW_AXES = ['500000001', '500000002'] as const;

function newChartXml(type: ChartType, data: SeriesData[], date1904: boolean): string {
  const w = new ChartXml('c:');
  const one = data.length === 1;
  const titled = one && !!data[0].name;
  const legend = !one || type === 'pie' || type === 'doughnut';
  return (
    `${XML_DECL}<c:chartSpace xmlns:c="${C_NS}" xmlns:a="${A_NS}" xmlns:r="${RELATIONSHIPS_NS}">${w.v('date1904', date1904 ? 1 : 0)}${w.v('roundedCorners', 0)}` +
    w.e('chart',
      (titled ? w.e('title', w.v('overlay', 0)) : '') + w.v('autoTitleDeleted', titled ? 0 : 1) +
      w.e('plotArea', '<c:layout/>' + w.group(type, data.map((s, i) => w.fresh(type, i, s)).join(''), NEW_AXES) + w.axes(type, NEW_AXES)) +
      (legend ? w.e('legend', w.v('legendPos', 'b') + w.v('overlay', 0)) : '') + w.v('plotVisOnly', 1) + w.v('dispBlanksAs', 'gap')) +
    '<c:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr>' +
    '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:chartSpace>'
  );
}

/** The parts of a chart an edit works on (readChart has checked that they are there). */
function chartParts(xml: string): { w: ChartXml; chart: XNode; area: XNode } {
  const root = parseTree(xml, 'the chart');
  const chart = kid(root, 'chart') as XNode;
  return { w: new ChartXml(root.prefix), chart, area: kid(chart, 'plotArea') as XNode };
}

function setTitle(xml: string, text: string): string {
  const { w, chart } = chartParts(xml);
  const title = kid(chart, 'title');
  const auto = kid(chart, 'autoTitleDeleted');
  const state = w.v('autoTitleDeleted', text ? 0 : 1);
  const edits: TextEdit[] = auto ? [[auto.start, auto.end, state]] : [];
  const rest = auto ? '' : state;
  if (!text) {
    edits.push(title ? [title.start, title.end, rest] : [chart.open, chart.open, rest]);
    return splice(xml, edits);
  }
  const rich = kid(title, 'tx', 'rich');
  const keep = (n: XNode | undefined, other: string): string => (n?.prefix === 'a:' ? cut(xml, n) : other);
  const tx = w.titleText(text, {
    body: keep(kid(rich, 'bodyPr'), '<a:bodyPr/>'),
    list: keep(kid(rich, 'lstStyle'), '<a:lstStyle/>'),
    paragraph: keep(kid(rich, 'p', 'pPr'), ''),
    run: keep(kid(rich, 'p', 'r', 'rPr'), '<a:rPr lang="en-US"/>'),
  });
  const was = kid(title, 'tx');
  if (!title) edits.push([chart.open, chart.open, w.e('title', tx + w.v('overlay', 0)) + rest]); // c:title is the first child
  else if (title.end === title.open) edits.push([title.start, title.end, w.e('title', tx) + rest]);
  else {
    edits.push(was ? [was.start, was.end, tx] : [title.open, title.open, tx]);
    if (rest) edits.push([title.end, title.end, rest]);
  }
  return splice(xml, edits);
}

function setLegend(xml: string, pos: ChartLegend): string {
  const { w, chart, area } = chartParts(xml);
  const legend = kid(chart, 'legend');
  if (pos === 'none') return legend ? splice(xml, [[legend.start, legend.end, '']]) : xml;
  if (!legend) return splice(xml, [[area.end, area.end, w.e('legend', w.v('legendPos', pos) + w.v('overlay', 0))]]);
  if (!legend.kids.length) return splice(xml, [[legend.start, legend.end, w.e('legend', w.v('legendPos', pos))]]);
  const now = kid(legend, 'legendPos');
  const layout = kid(legend, 'layout'); // a place set by hand would win over the new position
  const edits: TextEdit[] = [now ? [now.start, now.end, w.v('legendPos', pos)] : [legend.open, legend.open, w.v('legendPos', pos)]];
  if (layout) edits.push([layout.start, layout.end, '']);
  return splice(xml, edits);
}

/** Other data for a chart: the look of a series that was there stays with its place in the list. */
function setData(xml: string, type: ChartType, data: SeriesData[]): string {
  const { w, area } = chartParts(xml);
  const group = plotOf(area) as XNode;
  const old = kidsOf(group, 'ser');
  const DATA = ['idx', 'order', 'tx', 'cat', 'val', 'xVal', 'yVal', 'bubbleSize'];
  const LAST = ['smooth', 'shape', 'extLst'];
  const next = data.map((s, i) => {
    const o = old[i];
    if (!o) return w.fresh(type, i, s);
    const rest = (last: boolean): string => o.kids.filter((k) => !DATA.includes(k.local) && LAST.includes(k.local) === last).map((k) => cut(xml, k)).join('');
    return xml.slice(o.start, o.open) + w.v('idx', i) + w.v('order', i) + w.name(s) + rest(false) + w.data(type, s) + rest(true) + xml.slice(o.close, o.end);
  });
  const edits: TextEdit[] = old.map((s, i) => [s.start, s.end, i ? '' : next.join('')]);
  const ext = kid(group, 'extLst'); // the series Excel's chart filter hides, with their old ranges
  if (ext) edits.push([ext.start, ext.end, '']);
  return splice(xml, edits);
}

const familyOf = (t: ChartType | ''): 'pie' | 'scatter' | 'cat' => (t === 'pie' || t === 'doughnut' ? 'pie' : t === 'scatter' ? 'scatter' : 'cat');

/** Another type for a chart with one plot group: data, names, colours, labels and (between types with the same axes) the axes stay. */
function setType(xml: string, info: ChartInfo, type: ChartType): string {
  const { w, chart, area } = chartParts(xml);
  const group = plotOf(area) as XNode;
  const axes = area.kids.filter((k) => AXES.has(k.local));
  const oldIds = kidsOf(group, 'axId').map((a) => attr(xml, a, 'val') ?? '');
  const sameAxes = familyOf(type) === 'cat' && familyOf(info.type) === 'cat' && oldIds.length >= 2;
  const ids = sameAxes ? ([oldIds[0], oldIds[1]] as const) : NEW_AXES;
  const series = kidsOf(group, 'ser').map((s, i) => {
    const renamed = (name: string, ...from: string[]): string => {
      const n = s.kids.find((k) => from.includes(k.local));
      return n ? w.e(name, xml.slice(n.open, n.close)) : '';
    };
    const fill = kid(s, 'spPr', 'solidFill') ?? kid(s, 'spPr', 'ln', 'solidFill') ?? kid(s, 'marker', 'spPr', 'solidFill');
    const color = fill?.kids[0]?.prefix === 'a:' ? cut(xml, fill.kids[0]) : undefined;
    const labels = kid(s, 'dLbls');
    // The place of labels depends on the type, and their extensions on the place.
    const kept = labels && splice(cut(xml, labels), [...deep(labels)].filter((k) => k.local === 'dLblPos' || (k.local === 'extLst' && labels.kids.includes(k))).map((k): TextEdit => [k.start - labels.start, k.end - labels.start, '']));
    const scatter = type === 'scatter';
    return w.series(type, i, { name: renamed('tx', 'tx'), color, labels: kept, data: renamed(scatter ? 'xVal' : 'cat', 'cat', 'xVal') + renamed(scatter ? 'yVal' : 'val', 'val', 'yVal') });
  });
  const edits: TextEdit[] = [[group.start, group.end, w.group(type, series.join(''), ids, info.grouping) + (sameAxes ? '' : w.axes(type, ids))]];
  for (const k of chart.kids) if (['view3D', 'floor', 'sideWall', 'backWall'].includes(k.local)) edits.push([k.start, k.end, '']);
  for (const ax of axes) {
    if (!sameAxes || !(ids as readonly string[]).includes(val(xml, ax, 'axId') ?? '')) {
      edits.push([ax.start, ax.end, '']);
      continue;
    }
    const pos = kid(ax, 'axPos');
    const cross = kid(ax, 'crossBetween');
    if (pos && (info.type === 'bar') !== (type === 'bar')) edits.push([pos.start, pos.end, w.v('axPos', (ax.local === 'valAx') === (type === 'bar') ? 'b' : 'l')]);
    if (cross) edits.push([cross.start, cross.end, w.v('crossBetween', type === 'area' ? 'midCat' : 'between')]);
  }
  const table = kid(area, 'dTable');
  if (table && familyOf(type) !== 'cat') edits.push([table.start, table.end, '']);
  return splice(xml, edits);
}

// ===== READING DRAWINGS =====

const IMAGE_TYPES: Readonly<Record<string, string>> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' };
const mimeOf = (part: string): string => IMAGE_TYPES[(/\.(\w+)$/.exec(part)?.[1] ?? '').toLowerCase()] ?? '';
const REL_DRAWING = '/relationships/drawing';
const ANCHOR_KINDS: Readonly<Record<string, DrawAnchor['kind']>> = { twoCellAnchor: 'twoCell', oneCellAnchor: 'oneCell', absoluteAnchor: 'absolute' };

function readAnchor(xml: string, n: XNode): DrawAnchor | undefined {
  const kind = ANCHOR_KINDS[n.local];
  if (!kind) return undefined;
  const int = (text: string | undefined): number => (text !== undefined && /^\s*-?\d+\s*$/.test(text) ? Number(text) : NaN);
  const end = (k: XNode | undefined): AnchorEnd => ({ r: int(textOf(xml, kid(k, 'row'))), c: int(textOf(xml, kid(k, 'col'))), rOff: int(textOf(xml, kid(k, 'rowOff'))), cOff: int(textOf(xml, kid(k, 'colOff'))) });
  const out: DrawAnchor = { kind };
  const editAs = attr(xml, n, 'editAs');
  if (editAs === 'twoCell' || editAs === 'oneCell' || editAs === 'absolute') out.editAs = editAs;
  if (kind !== 'absolute') out.from = end(kid(n, 'from'));
  if (kind === 'twoCell') out.to = end(kid(n, 'to'));
  if (kind === 'absolute') Object.assign(out, { x: int(attr(xml, kid(n, 'pos'), 'x')), y: int(attr(xml, kid(n, 'pos'), 'y')) });
  if (kind !== 'twoCell') Object.assign(out, { cx: int(attr(xml, kid(n, 'ext'), 'cx')), cy: int(attr(xml, kid(n, 'ext'), 'cy')) });
  const ends = [out.from, out.to].filter((x) => x !== undefined);
  if ([out.x, out.y, out.cx, out.cy, ...ends.flatMap((e) => [e.r, e.c, e.rOff, e.cOff])].some((x) => Number.isNaN(x))) return undefined;
  if (ends.some((e) => e.r < 0 || e.c < 0 || e.r > 1_048_576 || e.c > 16_384)) return undefined;
  return out;
}

interface DrawingPart {
  part: string;
  xml: string;
  relsPart: string;
  rels: ReturnType<typeof parseRels>;
}

/** The drawing part of a sheet; undefined = it has none. */
async function drawingOf(zip: ZipPackage, sheetPart: string, onYield?: SaveYieldHook): Promise<DrawingPart | undefined> {
  const sheetRels = entryNameOf(zip, relsPartOf(sheetPart));
  const list = parseRels((sheetRels && (await readPartText(zip, sheetRels, onYield))) || '').filter((r) => !r.external && r.type.endsWith(REL_DRAWING));
  if (!list.length) return undefined;
  const part = entryNameOf(zip, resolvePartTarget(sheetPart, list[0].target));
  if (list.length > 1 || !part || (zip.get(part)?.usize ?? 0) > MAX_PART_BYTES) throw new PatchError('the drawing of a sheet cannot be read');
  const relsPart = entryNameOf(zip, relsPartOf(part)) ?? relsPartOf(part);
  return { part, xml: (await readPartText(zip, part, onYield)) ?? '', relsPart, rels: parseRels((await readPartText(zip, relsPart, onYield)) ?? '') };
}

const graphicOf = (n: XNode): { pic?: XNode; frame?: XNode; props?: XNode } => {
  const pic = kid(n, 'pic');
  const frame = kid(n, 'graphicFrame');
  return { pic, frame, props: find(pic ?? frame ?? n, 'cNvPr') };
};

/** An attribute with any prefix (r:embed, r:id). */
function relAttr(xml: string, n: XNode | undefined, local: string): string | undefined {
  if (n) for (const [k, v] of attrsAt(xml, n)) if (k.endsWith(`:${local}`)) return xmlUnescape(v.value);
  return undefined;
}

/** The items of one drawing, in file order. */
async function readItems(zip: ZipPackage, d: DrawingPart, tag: string, onYield?: SaveYieldHook, stray?: Set<string>): Promise<DrawItem[]> {
  const root = parseTree(d.xml, d.part);
  if (root.local !== 'wsDr') throw new PatchError(`${d.part} is not a drawing`);
  const target = (id: string | undefined): string | undefined => {
    const rel = d.rels.find((r) => r.id === id && !r.external);
    return rel && entryNameOf(zip, resolvePartTarget(d.part, rel.target));
  };
  const out: DrawItem[] = [];
  for (const [i, n] of root.kids.entries()) {
    const { pic, frame, props } = graphicOf(n);
    const anchor = readAnchor(d.xml, n);
    const item: DrawItem = { key: `${tag}-${i}`, kind: 'other', name: attr(d.xml, props, 'name') ?? '', descr: attr(d.xml, props, 'descr') ?? '', anchor: anchor ?? { kind: 'absolute' }, raw: cut(d.xml, n) };
    out.push(item);
    if (!anchor || !props) continue;
    const shape = shapeXml(d.xml, n);
    if (shape) item.shape = shape;
    if (pic) {
      const part = target(relAttr(d.xml, kid(pic, 'blipFill', 'blip'), 'embed'));
      const entry = part ? zip.get(part) : undefined;
      const xfrm = kid(pic, 'spPr', 'xfrm');
      const rot = Number(attr(d.xml, xfrm, 'rot') ?? 0);
      const on = (name: string): boolean => ['1', 'true'].includes(attr(d.xml, xfrm, name) ?? '');
      const src = kid(pic, 'blipFill', 'srcRect');
      const crop = src && ['l', 't', 'r', 'b'].map((s) => Number(attr(d.xml, src, s) ?? 0) / 100_000);
      item.kind = 'picture';
      item.picture = {
        id: entry ? `${entry.name}|${entry.crc}` : '',
        mime: entry ? mimeOf(entry.name) : '',
        ...(crop?.some((x) => x) && crop.every((x) => x >= 0) && crop[0] + crop[2] < 1 && crop[1] + crop[3] < 1 ? { crop } : {}),
        ...(rot && Number.isFinite(rot) ? { rot: (((rot % 21_600_000) + 21_600_000) % 21_600_000) / 60_000 } : {}),
        ...(on('flipH') ? { flipH: true } : {}),
        ...(on('flipV') ? { flipV: true } : {}),
      };
    } else if (frame) {
      const part = attr(d.xml, find(frame, 'graphicData'), 'uri') === C_NS ? target(relAttr(d.xml, find(frame, 'chart'), 'id')) : undefined;
      if (!part || (zip.get(part)?.usize ?? 0) > MAX_PART_BYTES) continue;
      const xml = (await readPartText(zip, part, onYield)) ?? '';
      try {
        item.chart = { xml, info: readChart(xml, part) };
        item.kind = 'chart';
        stray?.delete(part);
      } catch (err) {
        if (!(err instanceof PatchError)) throw err; // a damaged chart stays an unknown object
      }
    }
  }
  return out;
}

// ===== MOVED CELLS =====

/** Content with positions or references of its own that is not followed: filtered series, shapes in the chart, pivot charts. */
const FIXED_LOCALS: ReadonlySet<string> = new Set(['sqref', 'userShapes', 'pivotSource']);

/** Every reference of a chart part, in file order. */
export function chartFormulas(xml: string): string[] {
  return [...deep(parseTree(xml, 'the chart'))].filter((n) => n.local === 'f').map((n) => textOf(xml, n));
}

/** The chart part after cells or sheets moved (the same text when nothing changes): its references follow like formulas. */
export function shiftChart(xml: string, op: RefOp, where: string): string | ShiftBlock {
  const edits: TextEdit[] = [];
  for (const n of deep(parseTree(xml, where))) {
    if (FIXED_LOCALS.has(n.local)) return { block: 'unknownContent', detail: n.local };
    if (n.local !== 'f') continue;
    const text = textOf(xml, n);
    const res = rewriteFormula(text, op, { sheet: '', r: 0, c: 0 });
    if (isShiftBlock(res)) return res;
    if (text && !text.includes('!') && !text.includes('#REF')) return { block: 'unreadable', detail: text };
    if (res.changed) edits.push([n.open, n.close, xmlEscapeText(res.text)]);
  }
  return edits.length ? splice(xml, edits) : xml;
}

export interface LoadedDrawings {
  /** The file has charts that are not in `sheets` (chart sheets, new chart kinds, a damaged part). */
  strayCharts: boolean;
  /** The sparklines of every worksheet that has some; undefined = not read. */
  sparks?: Map<SheetId, SparkGroup[]>;
  /** The items of every worksheet that has a drawing. */
  sheets: Map<SheetId, DrawItem[]>;
  /** Sheets whose drawing cannot be read: nothing is shown or edited there. */
  unreadable: Set<SheetId>;
}

/** Reads the drawings of a package (small parts only, no sheet is opened). */
export async function loadDrawings(base: Uint8Array, onYield?: SaveYieldHook): Promise<LoadedDrawings> {
  const out: LoadedDrawings = { sheets: new Map(), unreadable: new Set(), strayCharts: false };
  const zip = parseZip(base);
  const stray = new Set(await chartPartsOf(zip, onYield));
  out.strayCharts = stray.size > 0;
  if (!zip.entries.some((e) => /drawing/i.test(e.name))) return out;
  const pkg = await openXlsxPackage(zip, onYield);
  const users = new Map<string, SheetId>();
  for (const sheet of pkg.sheets) {
    if (!sheet.part) continue;
    const id: SheetId = `s${sheet.sheetId}`;
    try {
      const d = await drawingOf(zip, sheet.part, onYield);
      const other = d && users.get(d.part);
      if (other) {
        // Two sheets with one drawing: an edit on one would also change the other.
        out.unreadable.add(other).add(id);
        out.sheets.delete(other);
        continue;
      }
      if (d) users.set(d.part, id);
      if (d) out.sheets.set(id, (await readItems(zip, d, id, onYield, stray)).map(({ raw: _raw, ...it }) => it));
    } catch (err) {
      if (!(err instanceof PatchError)) throw err;
      out.unreadable.add(id);
    }
  }
  // A chart of a drawing that cannot be edited is not in `sheets` either.
  out.strayCharts &&= stray.size > 0 || out.unreadable.size > 0;
  return out;
}

/** A picture as a data: URI (`id` and `mime` of a DrawItem); undefined = the file does not have it. */
export async function pictureUri(base: Uint8Array, p: NonNullable<DrawItem['picture']>): Promise<string | undefined> {
  if (p.data) return `data:${p.mime};base64,${p.data}`;
  const zip = parseZip(base);
  const entry = zip.get(p.id.slice(0, p.id.lastIndexOf('|')));
  return entry ? `data:${p.mime};base64,${(await readEntry(zip, entry)).toString('base64')}` : undefined;
}

// ===== EDITS =====

/** The list after one op: the same function for the grid and for the check of a save. */
export function applyDrawOp(items: readonly DrawItem[], op: DrawOp): DrawItem[] {
  const out = items.slice();
  if (op.t === 'add') {
    out.push({
      key: op.key, kind: op.picture ? 'picture' : 'chart', name: op.name, descr: op.descr, anchor: op.anchor,
      ...(op.picture ? { picture: { id: op.key, mime: op.picture.mime, data: op.picture.data, ...op.picture.look } } : {}),
      ...(op.chart !== undefined ? { chart: { xml: op.chart, info: readChart(op.chart) } } : {}),
    });
    return out;
  }
  const it = out[op.index];
  if (!it) throw new Error('the object is not in the drawing');
  const { raw: _raw, ...now } = it;
  if (op.t === 'delete') out.splice(op.index, 1);
  else if (op.t === 'place') out[op.index] = { ...now, anchor: op.anchor };
  else if (op.t === 'alt') out[op.index] = { ...now, descr: op.text };
  else out[op.index] = { ...now, chart: { xml: op.xml, info: readChart(op.xml) } };
  return out;
}

const FIXED_TEXT = {
  pivot: 'This chart belongs to a pivot table. Change it in Excel.',
  combo: 'This chart mixes several chart types. Change its type and data in Excel.',
  other: 'FileStudio cannot change this kind of chart. Change it in Excel.',
} as const;

/** Why the type and the data range of a chart cannot be changed. */
function chartFixed(info: ChartInfo): string | undefined {
  return info.pivot ? FIXED_TEXT.pivot : info.groups > 1 ? FIXED_TEXT.combo : !info.type || !info.series.length ? FIXED_TEXT.other : undefined;
}

const px = (emu: number): number => Math.round((emu / EMU) * 100) / 100;
const endPx = (e: AnchorEnd): PxEnd => ({ r: e.r, c: e.c, dx: px(e.cOff), dy: px(e.rOff) });
const endEmu = (e: PxEnd): AnchorEnd => ({ r: e.r, c: e.c, rOff: Math.round(e.dy * EMU), cOff: Math.round(e.dx * EMU) });

/** The pictures of a list as SheetObjects.images: the used range and the rules for inserting rows read them there (without their data). */
export function pictureAnchors(items: readonly DrawItem[]): { anchor: { from: PxEnd; to?: PxEnd; ext?: { w: number; h: number }; src: string }; kind: DrawAnchor['kind']; editAs: DrawAnchor['editAs'] }[] {
  return items.flatMap(({ kind, anchor: a }) =>
    kind !== 'picture' || !a.from
      ? []
      : [{ anchor: { from: endPx(a.from), ...(a.to ? { to: endPx(a.to) } : {}), ...(a.cx !== undefined ? { ext: { w: px(a.cx), h: px(a.cy ?? 0) } } : {}), src: '' }, kind: a.kind, editAs: a.editAs }],
  );
}

/** A chart without what belongs to other parts of the file ('' = it cannot stand alone). */
function looseChart(xml: string): string {
  const root = parseTree(xml, 'the chart');
  const loose = splice(xml, root.kids.filter((n) => n.local === 'userShapes' || n.local === 'externalData').map((n) => [n.start, n.end, '']));
  const linked = [...deep(parseTree(loose, 'the chart'))].some((n) => ['id', 'embed', 'link', 'pict'].some((a) => relAttr(loose, n, a) !== undefined));
  return linked || readChart(loose).pivot ? '' : loose;
}

function placed(p: DrawPlace, like: Pick<DrawAnchor, 'kind' | 'editAs'>): DrawAnchor {
  const size = { cx: Math.max(1, Math.round(p.w * EMU)), cy: Math.max(1, Math.round(p.h * EMU)) };
  if (like.kind === 'absolute') return { kind: 'absolute', x: Math.round(p.x * EMU), y: Math.round(p.y * EMU), ...size };
  if (like.kind === 'oneCell') return { kind: 'oneCell', from: endEmu(p.from), ...size };
  return { kind: 'twoCell', ...(like.editAs ? { editAs: like.editAs } : {}), from: endEmu(p.from), to: endEmu(p.to) };
}

/** The bytes must be what the type says (the type decides how the part is stored). */
function isPicture(mime: string, data: string): boolean {
  const head = Buffer.from(data.slice(0, 24), 'base64');
  const starts = (...b: number[]): boolean => b.every((x, i) => head[i] === x);
  return mime === 'image/png' ? starts(0x89, 0x50, 0x4e, 0x47) : mime === 'image/jpeg' ? starts(0xff, 0xd8, 0xff) : mime === 'image/gif' && starts(0x47, 0x49, 0x46, 0x38);
}

/** Plans one change of a drawing (planEdit has checked the sheet). Changes nothing. */
export function planDrawing(m: WorkbookModel, i: Extract<EditIntent, { kind: 'drawing' }>): PlanResult {
  const { sheetId, op } = i;
  const refuse = (code: BlockReason['code'], message: string): PlanResult => ({ blocked: [{ code, message, where: [] }] });
  if (m.sheetProtected(sheetId)) return refuse('protected', 'The sheet is protected in Excel.');
  const items = m.drawingsOf(sheetId);
  if (!items) return refuse('unsupported', 'FileStudio cannot read the pictures and charts of this sheet, so it cannot change them.');
  if (op.t === 'addSparks' || op.t === 'clearSparks') return planSparks(m, sheetId, op);
  const edit = (label: string, o: DrawOp): Edit => ({ id: 0, kind: 'drawing', sheetId, range: null, label, structural: false, after: { ops: [{ kind: 'drawing', sheet: Number(sheetId.slice(1)), op: o }] } });
  const free = (word: string): string => {
    let n = items.length + 1;
    while (items.some((it) => it.name === `${word} ${n}`)) n++;
    return `${word} ${n}`;
  };
  if (op.t === 'addPicture') {
    if (!isPicture(op.mime, op.data)) return refuse('unsupported', 'This file is not a PNG, JPEG or GIF picture.');
    return edit('Insert picture', { t: 'add', key: m.nextDrawKey(), name: free('Picture'), descr: op.name, anchor: placed(op.place, { kind: 'twoCell', editAs: 'oneCell' }), picture: { mime: op.mime, data: op.data } });
  }
  if (op.t === 'addChart') {
    const data = seriesOfRange(m, sheetId, op.range, op.chart);
    if (typeof data === 'string') return refuse('unsupported', data);
    return edit('Insert chart', { t: 'add', key: m.nextDrawKey(), name: free('Chart'), descr: '', anchor: placed(op.place, { kind: 'twoCell' }), chart: newChartXml(op.chart, data, m.usesDate1904) });
  }
  if (op.t === 'paste') {
    const from = m.drawItem(op.key);
    if (!from || from.kind === 'other') return refuse('unsupported', 'The copied object is no longer in the workbook. Copy it again.');
    const anchor = placed(op.place, { kind: 'twoCell', editAs: from.anchor.editAs });
    const copy = { t: 'add' as const, key: m.nextDrawKey(), descr: from.descr, anchor };
    if (from.chart) {
      const xml = looseChart(from.chart.xml);
      return xml ? edit('Paste chart', { ...copy, name: free('Chart'), chart: xml }) : refuse('unsupported', 'This chart has parts that FileStudio cannot copy. Copy it in Excel.');
    }
    const { mime, data, id: _id, ...look } = from.picture as NonNullable<DrawItem['picture']>;
    if (!data || !isPicture(mime, data)) return refuse('unsupported', 'Only PNG, JPEG and GIF pictures can be copied here.');
    const size: [number, number] = [Math.round(op.place.w * EMU), Math.round(op.place.h * EMU)];
    const turn = (look.rot ?? 0) % 180;
    return edit('Paste picture', { ...copy, name: free('Picture'), picture: { mime, data, ...(Object.keys(look).length ? { look, size: turn >= 45 && turn < 135 ? [size[1], size[0]] : size } : {}) } });
  }
  const index = items.findIndex((it) => it.key === op.key && it.kind !== 'other');
  const it = items[index];
  if (!it) return refuse('unsupported', 'This object is no longer in the sheet.');
  const word = it.kind === 'chart' ? 'chart' : 'picture';
  switch (op.t) {
    case 'delete':
      return edit(`Delete ${word}`, { t: 'delete', index });
    case 'alt':
      return op.text === it.descr ? { noop: true } : edit('Alternative text', { t: 'alt', index, text: op.text });
    case 'place': {
      const anchor = placed(op.place, it.anchor);
      return JSON.stringify(anchor) === JSON.stringify(it.anchor) ? { noop: true } : edit(`Move or resize ${word}`, { t: 'place', index, anchor });
    }
    case 'chart': {
      if (!it.chart) return { invalid: 'This change is not valid.' };
      const { info } = it.chart;
      const fixed = op.chart !== undefined || op.range !== undefined ? chartFixed(info) : undefined;
      if (info.pivot || fixed) return refuse('unsupported', fixed ?? FIXED_TEXT.pivot);
      const type = (op.chart ?? info.type) as ChartType;
      let data: SeriesData[] | undefined;
      if (op.range !== undefined) {
        const at = typedRange(m, sheetId, op.range);
        if (!at) return refuse('unsupported', 'Type the data range as cells, such as A1:C10 or Sheet1!A1:C10.');
        const read = seriesOfRange(m, at.sheet, at.range, type);
        if (typeof read === 'string') return refuse('unsupported', read);
        data = read;
      }
      let xml = it.chart.xml;
      if (op.chart !== undefined && op.chart !== info.type) xml = setType(xml, info, op.chart);
      if (data) xml = setData(xml, type, data);
      if (op.title !== undefined) xml = setTitle(xml, op.title);
      if (op.legend !== undefined) xml = setLegend(xml, op.legend);
      if (xml === it.chart.xml) return { noop: true };
      const now = readChart(xml);
      const wanted = data?.map((s) => s.val.f) ?? info.series.map((s) => s.val?.f);
      const done =
        (op.chart === undefined || now.type === op.chart) &&
        (op.title === undefined || (now.title ?? '') === op.title) &&
        (op.legend === undefined || now.legend === op.legend) &&
        now.series.length === wanted.length && now.series.every((s, k) => s.val?.f === wanted[k]);
      return done ? edit('Change chart', { t: 'chart', index, xml }) : refuse('unsupported', FIXED_TEXT.other);
    }
  }
}

// ===== WHAT THE GRID DRAWS =====

const shapeViews = new WeakMap<DrawItem, ShapeView | null>();

/** The shape of an item (null = none that can be shown). */
function shapeOf(m: WorkbookModel, it: DrawItem): ShapeView | null {
  let view = shapeViews.get(it);
  if (view === undefined) {
    try {
      view = (it.shape && shapeView(m, it.shape)) || null;
    } catch (err) {
      if (!(err instanceof PatchError)) throw err;
      view = null;
    }
    shapeViews.set(it, view);
  }
  return view;
}

/** The pictures, charts and shapes of a sheet for the webview. */
export function drawViews(m: WorkbookModel, sheet: SheetId): DrawView[] {
  return (m.drawingsOf(sheet) ?? []).flatMap((it): DrawView[] => {
    const shape = it.kind === 'other' ? shapeOf(m, it) : null;
    if (it.kind === 'other' && !shape) return [];
    const a = it.anchor;
    const view: DrawView = { key: it.key, kind: it.kind === 'other' ? 'shape' : it.kind, name: it.name, alt: it.descr, ...(shape ? { shape } : {}) };
    if (a.from) view.from = endPx(a.from);
    if (a.to) view.to = endPx(a.to);
    if (a.kind === 'absolute') view.at = { x: px(a.x ?? 0), y: px(a.y ?? 0) };
    if (a.cx !== undefined) view.ext = { w: px(a.cx), h: px(a.cy ?? 0) };
    if (it.picture) {
      const { id, mime, data: _data, ...look } = it.picture;
      Object.assign(view, look, mime ? { src: id } : {});
    }
    if (it.chart) {
      const { info } = it.chart;
      const chart = chartElement(m, info);
      const fixed = chartFixed(info);
      Object.assign(view, { chart, type: info.type, title: typeof chart.title === 'string' ? chart.title : '', legend: info.legend, range: chartRange(m, info) }, fixed ? { fixed } : {}, info.pivot ? { pivot: true } : {});
    }
    return [view];
  });
}

// ===== SAVING =====

const CT_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const CT_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const CT = '[Content_Types].xml';
/** Elements of a worksheet after <drawing> (schema order). */
const AFTER_DRAWING: ReadonlySet<string> = new Set(['legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'AlternateContent', 'webPublishItems', 'tableParts', 'extLst']);

export const isDrawingOp = (op: PackageOp): op is DrawingOp => op.kind === 'drawing';

/** The part a relationship of `part` leads to (its exact name when the package has it). */
const targetOf = (zip: ZipPackage, part: string, target: string): string => entryNameOf(zip, resolvePartTarget(part, target)) ?? resolvePartTarget(part, target);
const RELS_RE = /^(.*\/|)_rels\/([^/]*)\.rels$/i;

/** A package while the stage changes it: new contents over the entries of the zip (null = removed). */
class PartSet {
  private readonly over = new Map<string, Buffer | null>();
  constructor(readonly zip: ZipPackage, private readonly reserved: ReadonlySet<string> | undefined, private readonly onYield?: SaveYieldHook) {}

  async text(name: string): Promise<string | undefined> {
    const o = this.over.get(name);
    return o === null ? undefined : o ? o.toString('utf8') : readPartText(this.zip, name, this.onYield);
  }
  async buffer(name: string): Promise<Buffer> {
    const o = this.over.get(name);
    const entry = this.zip.get(name);
    if (!o && !entry) throw new PatchError(`the part ${name} is missing`);
    return o ?? readEntry(this.zip, entry as NonNullable<typeof entry>, this.onYield);
  }
  set(name: string, data: Buffer | string | null): void {
    this.over.set(name, typeof data === 'string' ? Buffer.from(data, 'utf8') : data);
  }
  relsName(part: string): string {
    return entryNameOf(this.zip, relsPartOf(part)) ?? relsPartOf(part);
  }
  async rels(part: string): Promise<ReturnType<typeof parseRels>> {
    return parseRels((await this.text(this.relsName(part))) ?? '');
  }
  private names(): string[] {
    return [...new Set([...this.zip.entries.map((e) => e.name), ...this.over.keys()])].filter((n) => this.over.get(n) !== null);
  }
  /** A part name nothing used, also no part removed in this save. */
  free(make: (k: number) => string): string {
    const used = new Set([...this.zip.entries.map((e) => e.name), ...this.over.keys()].map((n) => n.toLowerCase()));
    let k = 1;
    while (used.has(make(k).toLowerCase()) || this.reserved?.has(make(k).toLowerCase())) k++;
    return make(k);
  }
  /** Removes a part nothing leads to any more, with the parts only it used. */
  async drop(part: string): Promise<void> {
    if (!this.names().includes(part)) return;
    for (const name of this.names()) {
      const m = RELS_RE.exec(name);
      if (m && parseRels((await this.text(name)) ?? '').some((r) => !r.external && resolvePartTarget(m[1] + m[2], r.target).toLowerCase() === part.toLowerCase())) return;
    }
    const rels = await this.rels(part);
    this.set(part, null);
    if (this.names().includes(this.relsName(part))) this.set(this.relsName(part), null);
    const ct = (await this.text(CT)) ?? '';
    this.set(CT, ct.replace(/<(?:[\w.-]+:)?Override\b[^>]*?\/>/g, (tag) => (resolvePartTarget('', xmlAttrText(parseXmlAttrs(tag), 'PartName') ?? '').toLowerCase() === part.toLowerCase() ? '' : tag)));
    for (const r of rels) if (!r.external) await this.drop(targetOf(this.zip, part, r.target));
  }
  /** Adds a relationship to the rels of `part`; answers its id. */
  async addRel(part: string, type: string, to: string): Promise<string> {
    const name = this.relsName(part);
    const xml = (await this.text(name)) ?? `${XML_DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
    const ids = new Set(parseRels(xml).map((r) => r.id.toLowerCase()));
    let k = 1;
    while (ids.has(`rid${k}`)) k++;
    const from = part.split('/').slice(0, -1);
    const path = to.split('/');
    while (from.length && path.length > 1 && from[0] === path[0]) {
      from.shift();
      path.shift();
    }
    const root = parseTree(xml, name);
    this.set(name, splice(xml, [inside(xml, root, `<${root.prefix}Relationship Id="rId${k}" Type="${RELATIONSHIPS_NS}/${type}" Target="${xmlEscapeAttr('../'.repeat(from.length) + path.join('/'))}"/>`)]));
    return `rId${k}`;
  }
  async addType(part: string, type: string, byExtension: boolean): Promise<void> {
    const xml = (await this.text(CT)) ?? '';
    const root = parseTree(xml, CT);
    const ext = part.slice(part.lastIndexOf('.') + 1);
    const known = byExtension ? root.kids.find((k) => k.local === 'Default' && attr(xml, k, 'Extension')?.toLowerCase() === ext) : undefined;
    if (known && attr(xml, known, 'ContentType')?.toLowerCase() === type) return;
    this.set(CT, splice(xml, [
      byExtension && !known
        ? [root.open, root.open, `<${root.prefix}Default Extension="${ext}" ContentType="${type}"/>`]
        : inside(xml, root, `<${root.prefix}Override PartName="/${xmlEscapeAttr(part)}" ContentType="${type}"/>`),
    ]));
  }
  async write(): Promise<Uint8Array> {
    const changes = new Map<string, Buffer[] | null>();
    const added: { name: string; parts: Buffer[] }[] = [];
    for (const [name, data] of this.over) {
      const old = this.zip.get(name);
      if (!old) {
        if (data) added.push({ name, parts: [data] });
      } else if (!data || !data.equals(await readEntry(this.zip, old, this.onYield))) changes.set(name, data && [data]);
    }
    return (await writeZip(this.zip, changes, { added, onYield: this.onYield })).bytes;
  }
}

/** A function: sheet.ts and this module import each other, so its constants are not there yet while this module loads. */
const rDecl = (): string => `xmlns:r="${RELATIONSHIPS_NS}"`;

/** The position elements of an anchor (the first two children of its element). */
function placeXml(X: string, a: DrawAnchor): string {
  const end = (name: string, e: AnchorEnd | undefined): string => (e ? `<${X}${name}><${X}col>${e.c}</${X}col><${X}colOff>${e.cOff}</${X}colOff><${X}row>${e.r}</${X}row><${X}rowOff>${e.rOff}</${X}rowOff></${X}${name}>` : '');
  const ext = `<${X}ext cx="${a.cx}" cy="${a.cy}"/>`;
  if (a.kind === 'absolute') return `<${X}pos x="${a.x}" y="${a.y}"/>${ext}`;
  return end('from', a.from) + (a.kind === 'oneCell' ? ext : end('to', a.to));
}

/** The XML of a new picture or chart; `rid` = its part. */
function itemXml(X: string, id: number, op: Extract<DrawOp, { t: 'add' }>, rid: string): string {
  const { look, size } = op.picture ?? {};
  const flip = (name: string, on: boolean | undefined): string => (on ? ` ${name}="1"` : '');
  const crop = look?.crop ? `<a:srcRect${['l', 't', 'r', 'b'].map((side, k) => ` ${side}="${Math.round((look.crop as number[])[k] * 100_000)}"`).join('')}/>` : '';
  const xfrm = look && size ? `<a:xfrm${look.rot ? ` rot="${Math.round(look.rot * 60_000)}"` : ''}${flip('flipH', look.flipH)}${flip('flipV', look.flipV)}><a:off x="0" y="0"/><a:ext cx="${size[0]}" cy="${size[1]}"/></a:xfrm>` : '';
  const props = `<${X}cNvPr id="${id}" name="${xmlEscapeAttr(op.name)}"${op.descr ? ` descr="${xmlEscapeAttr(op.descr)}"` : ''}/>`;
  const body = op.picture
    ? `<${X}pic><${X}nvPicPr>${props}<${X}cNvPicPr><a:picLocks noChangeAspect="1"/></${X}cNvPicPr></${X}nvPicPr><${X}blipFill><a:blip ${rDecl()} r:embed="${rid}"/>${crop}<a:stretch><a:fillRect/></a:stretch></${X}blipFill><${X}spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></${X}spPr></${X}pic>`
    : `<${X}graphicFrame macro=""><${X}nvGraphicFramePr>${props}<${X}cNvGraphicFramePr/></${X}nvGraphicFramePr><${X}xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></${X}xfrm><a:graphic><a:graphicData uri="${C_NS}"><c:chart xmlns:c="${C_NS}" ${rDecl()} r:id="${rid}"/></a:graphicData></a:graphic></${X}graphicFrame>`;
  return `<${X}twoCellAnchor xmlns:a="${A_NS}"${op.anchor.editAs ? ` editAs="${op.anchor.editAs}"` : ''}>${placeXml(X, op.anchor)}${body}<${X}clientData/></${X}twoCellAnchor>`;
}

/** Puts <drawing r:id> into a sheet that has none. */
async function linkDrawing(p: PartSet, part: string, rid: string, onYield?: SaveYieldHook): Promise<void> {
  const buf = await p.buffer(part);
  const L = await sheetLayout(buf, part, onYield);
  const start = sheetTailStart(L);
  const tail = partSliceText(buf, start, buf.length, part);
  const masked = maskXmlMarkup(tail, true, part);
  const end = masked.lastIndexOf(`</${L.P}worksheet`);
  if (end < 0) throw new PatchError(`${part} is damaged (no </worksheet>)`);
  const kids = xmlTopElements(masked, 0, end, part);
  if (kids.some((k) => k.local === 'drawing')) throw new PatchError(`${part} has a drawing without a part`);
  const at = kids.find((k) => AFTER_DRAWING.has(k.local))?.start ?? end;
  p.set(part, Buffer.concat([buf.subarray(0, start), Buffer.from(`${tail.slice(0, at)}<${L.P}drawing ${rDecl()} r:id="${rid}"/>${tail.slice(at)}`, 'utf8')]));
}

/** Writes the drawing ops into the package. */
export async function buildDrawingStage(base: Uint8Array, ops: readonly DrawingOp[], onYield?: SaveYieldHook, reserved?: ReadonlySet<string>): Promise<Uint8Array> {
  const zip = parseZip(base);
  const pkg = await openXlsxPackage(zip, onYield);
  if (pkg.strict) throw new PatchError('it uses Strict Open XML');
  const p = new PartSet(zip, reserved, onYield);
  const dir = pkg.wbPath.slice(0, pkg.wbPath.lastIndexOf('/') + 1);
  for (const { sheet, op } of ops) {
    const sheetPart = worksheetOf(pkg, sheet).part;
    if (op.t === 'sparks') {
      p.set(sheetPart, await patchSparks(await p.buffer(sheetPart), sheetPart, op, onYield));
      continue;
    }
    const links = (await p.rels(sheetPart)).filter((r) => !r.external && r.type.endsWith(REL_DRAWING));
    if (links.length > 1) throw new PatchError(`${sheetPart} has more than one drawing`);
    let part = links.length ? targetOf(zip, sheetPart, links[0].target) : '';
    if (!part) {
      if (op.t !== 'add') throw new PatchError(`${sheetPart} has no drawing`);
      part = p.free((k) => `${dir}drawings/drawing${k}.xml`);
      p.set(part, `${XML_DECL}<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${A_NS}"></xdr:wsDr>`);
      await p.addType(part, CT_DRAWING, false);
      await linkDrawing(p, sheetPart, await p.addRel(sheetPart, 'drawing', part), onYield);
    }
    const xml = await p.text(part);
    if (xml === undefined) throw new PatchError(`the part ${part} is missing`);
    const root = parseTree(xml, part);
    if (op.t === 'add') {
      const { picture } = op;
      if (/^[acr]:$/.test(root.prefix)) throw new PatchError(`${part} uses the prefix ${root.prefix} in another way`); // itemXml declares these
      const to = picture ? p.free((k) => `${dir}media/image${k}.${picture.mime.slice(6)}`) : p.free((k) => `${dir}charts/chart${k}.xml`);
      p.set(to, picture ? Buffer.from(picture.data, 'base64') : (op.chart ?? ''));
      await p.addType(to, picture ? picture.mime : CT_CHART, !!picture);
      const rid = await p.addRel(part, picture ? 'image' : 'chart', to);
      let id = 2;
      for (const n of deep(root)) if (n.local === 'cNvPr') id = Math.max(id, (Number(attr(xml, n, 'id')) || 0) + 1);
      p.set(part, splice(xml, [inside(xml, root, itemXml(root.prefix, id, op, rid))]));
      continue;
    }
    const n = root.kids[op.index];
    if (!n) throw new PatchError(`${part} does not have the changed object`);
    if (op.t === 'delete') {
      const next = splice(xml, [[n.start, n.end, '']]);
      p.set(part, next);
      const names = (text: string, id: string): boolean => text.includes(`"${xmlEscapeAttr(id)}"`) || text.includes(`'${xmlEscapeAttr(id)}'`);
      for (const r of await p.rels(part)) {
        if (!names(cut(xml, n), r.id) || names(next, r.id)) continue;
        const text = (await p.text(p.relsName(part))) ?? '';
        p.set(p.relsName(part), text.replace(/<((?:[\w.-]+:)?)Relationship\b[^>]*?(?:\/>|>\s*<\/\1Relationship\s*>)/g, (tag) => (xmlAttrText(parseXmlAttrs(tag.slice(0, startTagEnd(tag) + 1)), 'Id') === r.id ? '' : tag)));
        if (!r.external) await p.drop(targetOf(zip, part, r.target));
      }
    } else if (op.t === 'place') {
      const places = n.kids.filter((k) => ['from', 'to', 'pos', 'ext'].includes(k.local));
      if (ANCHOR_KINDS[n.local] !== op.anchor.kind || places.length !== 2) throw new PatchError(`${part} has an anchor that is not valid`);
      if (places.some((k) => /\sxmlns/.test(xml.slice(k.start, k.open)))) throw new PatchError(`${part} has an anchor with a namespace of its own`);
      p.set(part, splice(xml, [[places[0].start, places[1].end, placeXml(places[0].prefix, op.anchor)]]));
    } else if (op.t === 'alt') {
      const props = graphicOf(n).props;
      if (!props) throw new PatchError(`${part} has an object without properties`);
      const tag = withStartTag(xml.slice(props.start, props.open), (a) => {
        if (op.text) setXmlAttr(a, 'descr', xmlEscapeAttr(op.text));
        else a.delete('descr');
      });
      p.set(part, splice(xml, [[props.start, props.open, tag]]));
    } else {
      const id = relAttr(xml, find(graphicOf(n).frame, 'chart'), 'id');
      const r = (await p.rels(part)).find((x) => x.id === id && !x.external);
      if (!r) throw new PatchError(`${part} has no chart at this place`);
      p.set(targetOf(zip, part, r.target), op.xml);
    }
  }
  return p.write();
}

// ----- check of a drawing stage -----

/** What must be the same in an item read back and in the item the ops lead to. */
function itemKey(it: DrawItem, media: string | undefined): string {
  const p = it.picture;
  return JSON.stringify([it.kind, it.name, it.descr, it.anchor, p && [p.mime, p.crop, p.rot, p.flipH, p.flipV, media], it.chart?.xml]);
}

/** Checks a drawing stage: only the parts it may touch changed, and the drawings read back are the old ones with the ops. */
export async function verifyDrawingStage(base: Uint8Array, bytes: Uint8Array, ops: readonly DrawingOp[], onYield?: SaveYieldHook): Promise<void> {
  const fail = (step: 'V1' | 'V2' | 'V3', text: string): never => {
    throw new SaveVerifyError(step, text);
  };
  const a = parseZip(base);
  const b = parseZip(bytes);
  const [pa, pb] = [await openXlsxPackage(a, onYield), await openXlsxPackage(b, onYield)];
  const sheets = new Set(ops.map((op) => op.sheet));
  // ----- V1: the parts that may change, come or go -----
  const mayChange = new Set([CT.toLowerCase()]);
  const mayComeOrGo = new Set<string>();
  for (const n of sheets) {
    const { part } = worksheetOf(pa, n);
    if (worksheetOf(pb, n).part !== part) fail('V1', `the sheet ${part} moved`);
    mayChange.add(part.toLowerCase()).add(relsPartOf(part).toLowerCase());
    mayComeOrGo.add(relsPartOf(part).toLowerCase());
    for (const z of [a, b]) {
      const d = await drawingOf(z, part, onYield);
      if (!d) continue;
      const queue = [d.part];
      for (const x of [d.part, d.relsPart]) mayChange.add(x.toLowerCase());
      const seen = new Set<string>();
      for (let x = queue.pop(); x !== undefined; x = queue.pop()) {
        if (seen.has(x)) continue;
        seen.add(x);
        mayComeOrGo.add(x.toLowerCase()).add(relsPartOf(x).toLowerCase());
        for (const r of parseRels((await readPartText(z, entryNameOf(z, relsPartOf(x)) ?? '', onYield)) ?? '')) {
          if (r.external) continue;
          if (x === d.part && r.type.endsWith('/chart')) mayChange.add(targetOf(z, x, r.target).toLowerCase());
          queue.push(targetOf(z, x, r.target));
        }
      }
    }
  }
  const gone = new Set<string>();
  const check = async (e: { name: string }): Promise<void> => {
    const n = b.get(e.name);
    if (n && /\.(xml|rels)$/i.test(e.name)) await verifyXmlWellFormed(await readEntry(b, n, onYield), e.name, onYield);
  };
  for (const e of a.entries) {
    const n = b.get(e.name);
    const key = e.name.toLowerCase();
    if (n && n.crc === e.crc && n.usize === e.usize && n.csize === e.csize && a.buf.compare(b.buf, n.dataStart, n.dataStart + n.csize, e.dataStart, e.dataStart + e.csize) === 0) continue;
    if (!(n ? mayChange : mayComeOrGo).has(key)) fail('V1', `the part ${e.name} ${n ? 'changed' : 'is missing'}`);
    if (!n) gone.add(key);
    await check(e);
  }
  const ct = (await readPartText(b, CT, onYield)) ?? '';
  const types = parseTree(ct, CT).kids;
  const defaults = new Set(types.filter((k) => k.local === 'Default').map((k) => attr(ct, k, 'Extension')?.toLowerCase()));
  const overrides = new Set(types.filter((k) => k.local === 'Override').map((k) => resolvePartTarget('', attr(ct, k, 'PartName') ?? '').toLowerCase()));
  for (const e of b.entries) {
    const key = e.name.toLowerCase();
    if (!a.get(e.name)) {
      if (!mayComeOrGo.has(key)) fail('V1', `the new part ${e.name} is not expected`);
      if (!overrides.has(key) && !defaults.has(key.slice(key.lastIndexOf('.') + 1))) fail('V1', `the part ${e.name} has no content type`);
      await check(e);
    }
    const m = gone.size ? RELS_RE.exec(e.name) : null;
    if (m) for (const r of parseRels((await readPartText(b, e.name, onYield)) ?? '')) if (!r.external && gone.has(resolvePartTarget(m[1] + m[2], r.target).toLowerCase())) fail('V1', `the removed part ${r.target} is still used`);
  }
  for (const x of gone) if (overrides.has(x)) fail('V1', `the removed part ${x} still has a content type`);
  for (const n of sheets) {
    // ----- V2: a sheet may only have got its <drawing> element and its sparklines -----
    const { part } = worksheetOf(pa, n);
    const [ea, eb] = [a.get(part), b.get(part)];
    if (!ea || !eb) return fail('V1', `the part ${part} is missing`);
    if (ea.crc !== eb.crc) {
      let [was, now] = [await readEntry(a, ea, onYield), await readEntry(b, eb, onYield)];
      const sparks = ops.flatMap(({ sheet, op }) => (sheet === n && op.t === 'sparks' ? [op] : []));
      if (sparks.length) ({ was, now } = await verifySparks(was, now, part, sparks, onYield));
      const L = await sheetLayout(now, part, onYield);
      const at = sheetTailStart(L);
      const tail = partSliceText(now, at, now.length, part);
      const without = tail.replace(new RegExp(`<${L.P}drawing xmlns:r="[^"]*" r:id="[^"]*"/>`), '');
      if (!(sparks.length && now.equals(was)) && (without === tail || !Buffer.concat([now.subarray(0, at), Buffer.from(without, 'utf8')]).equals(was))) fail('V2', `${part} changed outside its drawing`);
    }
    // ----- V3: the drawing read back -----
    const read = async (z: ZipPackage): Promise<DrawItem[]> => {
      const d = await drawingOf(z, part, onYield);
      return d ? readItems(z, d, 'x', onYield) : [];
    };
    const now = await read(b);
    let want = await read(a);
    for (const { sheet, op } of ops) if (sheet === n && op.t !== 'sparks') want = applyDrawOp(want, op);
    const media = async (z: ZipPackage, { picture: p }: DrawItem): Promise<string | undefined> => {
      if (p?.data) return Buffer.from(p.data, 'base64').toString('base64');
      const e = p?.id ? z.get(p.id.slice(0, p.id.lastIndexOf('|'))) : undefined;
      return e && (await readEntry(z, e, onYield)).toString('base64');
    };
    if (now.length !== want.length) fail('V3', `${part}: ${now.length} objects instead of ${want.length}`);
    for (const [k, it] of want.entries()) {
      if (itemKey(it, await media(a, it)) !== itemKey(now[k], await media(b, now[k]))) fail('V3', `${part}: the object "${it.name}" is not the expected one`);
      if (it.raw !== undefined && it.raw !== now[k].raw) fail('V3', `${part}: the object "${it.name}" changed`);
    }
  }
}
