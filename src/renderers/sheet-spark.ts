// (0.2.5) Sparklines (the small charts in cells): reading them from the worksheet part, planning an insert or a clear,
// writing them into the extension list of the sheet, and what the grid draws. Pure module (no `vscode` import).
import {
  PatchError,
  SaveVerifyError,
  decodeRange,
  indexToCol,
  isShiftBlock,
  lazyTuning,
  maskXmlMarkup,
  openXlsxPackage,
  parseZip,
  partSliceText,
  quoteSheetForRef,
  readEntry,
  rewriteFormula,
  sameSheetName,
  sheetLayout,
  sheetTailStart,
  shiftPos,
  xmlEscapeText,
  xmlTopElements,
  type PlanResult,
  type Range,
  type RefOp,
  type SaveYieldHook,
  type SheetId,
  type ShiftBlock,
  type WorkbookModel,
} from './sheet';
import { attr, cellPoints, clip, cut, kid, kidsOf, parseTree, refAreas, MAX_CHART_CELLS, splice, textOf, typedRange, type TextEdit, type XNode } from './sheet-draw';

export type SparkType = 'line' | 'column' | 'stacked';
export const SPARK_TYPES: readonly SparkType[] = ['line', 'column', 'stacked'];
const SPARK_URI = '{05C60535-1F16-4FD2-B633-F4F36F0B64E0}';
/** Extensions Excel writes before the sparklines (conditional formats, data validations). */
const BEFORE_SPARKS: ReadonlySet<string> = new Set(['{78C0D931-6437-407D-A8EE-F0AAD7539E65}', '{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}']);
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const MAX_NEW_SPARKS = 2_000;
/** Cells that the sparklines of one sheet read; the ones after that are not drawn. */
const MAX_SPARK_CELLS = 200_000;

type SparkColor = 'Series' | 'Negative' | 'Axis' | 'Markers' | 'First' | 'Last' | 'High' | 'Low';
const SPARK_COLORS: readonly SparkColor[] = ['Series', 'Negative', 'Axis', 'Markers', 'First', 'Last', 'High', 'Low'];

export interface SparkGroup {
  type: SparkType;
  empty: 'gap' | 'zero' | 'span';
  /** Also the numbers of hidden rows and columns. */
  hidden: boolean;
  weight: number;
  show: { markers: boolean; high: boolean; low: boolean; first: boolean; last: boolean; negative: boolean; axis: boolean };
  rtl: boolean;
  /** The ends of the scale: each sparkline its own, all of the group the same, or a number. */
  min: 'own' | 'group' | number;
  max: 'own' | 'group' | number;
  colors: Partial<Record<SparkColor, { rgb?: string; theme?: number; tint?: number; indexed?: number }>>;
  /** The dates of the horizontal axis. */
  dates?: string;
  items: SparkItem[];
}
/** A sparkline in its cell; `f` = its numbers ('' = they were deleted). */
type SparkItem = { r: number; c: number; f: string };
/** What moves cells or renames a sheet, for the sparklines of the sheet `own`. */
export type SparkShift = { op: RefOp; own: string };

/** Takes the sparklines out of the cells `clear`, then adds `group`; or `shift`: they follow cut and pasted cells. */
export type SparkOp = { t: 'sparks'; clear?: Range; group?: SparkGroup; shift?: SparkShift };
export type SparkIntent = { t: 'addSparks'; spark: SparkType; data: string; at: string } | { t: 'clearSparks'; range: Range };

/** One sparkline as the grid draws it. */
export interface SparkView {
  r: number;
  c: number;
  type: SparkType;
  /** null = no number here (a gap; `span`: the line goes on over it). */
  v: (number | null)[];
  min: number;
  max: number;
  weight: number;
  colors: Partial<Record<SparkColor, string>>;
  span?: true;
  rtl?: true;
}

// ===== READING =====

const inside = (g: Range | undefined, p: { r: number; c: number }): boolean => !!g && p.r >= g.r0 && p.r <= g.r1 && p.c >= g.c0 && p.c <= g.c1;
const isSparkExt = (xml: string, n: XNode): boolean => n.local === 'ext' && attr(xml, n, 'uri')?.toUpperCase() === SPARK_URI;

/** The first cell of a <sparkline>. */
function cellOf(xml: string, n: XNode): { r: number; c: number } | undefined {
  const g = decodeRange(textOf(xml, kid(n, 'sqref')).trim().split(/\s+/)[0]);
  return g && { r: g.r0, c: g.c0 };
}

function readGroup(xml: string, n: XNode): SparkGroup {
  const on = (name: string): boolean => ['1', 'true'].includes(attr(xml, n, name) ?? '');
  const type = attr(xml, n, 'type');
  const empty = attr(xml, n, 'displayEmptyCellsAs');
  const end = (side: 'min' | 'max', manual: string): SparkGroup['min'] => {
    const kind = attr(xml, n, `${side}AxisType`);
    const x = Number(attr(xml, n, manual) ?? NaN);
    return kind === 'group' ? 'group' : kind === 'custom' && Number.isFinite(x) ? x : 'own';
  };
  const weight = Number(attr(xml, n, 'lineWeight') ?? 0.75);
  const colors: SparkGroup['colors'] = {};
  for (const name of SPARK_COLORS) {
    const c = kid(n, `color${name}`);
    if (!c) continue;
    const num = (a: string): number | undefined => (attr(xml, c, a) === undefined ? undefined : Number(attr(xml, c, a)));
    colors[name] = JSON.parse(JSON.stringify({ rgb: attr(xml, c, 'rgb'), theme: num('theme'), tint: num('tint'), indexed: num('indexed') })) as object;
  }
  return {
    type: type === 'column' || type === 'stacked' ? type : 'line',
    empty: empty === 'gap' || empty === 'span' ? empty : 'zero',
    hidden: on('displayHidden'),
    weight: Number.isFinite(weight) && weight > 0 ? Math.min(weight, 6) : 0.75,
    show: { markers: on('markers'), high: on('high'), low: on('low'), first: on('first'), last: on('last'), negative: on('negative'), axis: on('displayXAxis') },
    rtl: on('rightToLeft'),
    min: end('min', 'manualMin'),
    max: end('max', 'manualMax'),
    colors,
    ...(kid(n, 'f') ? { dates: textOf(xml, kid(n, 'f')).trim() } : {}),
    items: kidsOf(kid(n, 'sparklines'), 'sparkline').flatMap((s) => {
      const p = cellOf(xml, s);
      return p ? [{ ...p, f: textOf(xml, kid(s, 'f')).trim() }] : [];
    }),
  };
}

/** The <extLst> of a worksheet part (undefined = none) and where it is or would go, in bytes of the part. */
async function extListOf(buf: Buffer, part: string, onYield?: SaveYieldHook): Promise<{ xml?: string; start: number; end: number; P: string }> {
  const L = await sheetLayout(buf, part, onYield);
  const start = sheetTailStart(L);
  const tail = partSliceText(buf, start, buf.length, part);
  const masked = maskXmlMarkup(tail, true, part);
  const close = masked.lastIndexOf(`</${L.P}worksheet`);
  if (close < 0) throw new PatchError(`${part} is damaged (no </worksheet>)`);
  const el = xmlTopElements(masked, 0, close, part).find((k) => k.local === 'extLst');
  const at = (i: number): number => start + Buffer.byteLength(tail.slice(0, i), 'utf8');
  return el ? { xml: tail.slice(el.start, el.end), start: at(el.start), end: at(el.end), P: L.P } : { start: at(close), end: at(close), P: L.P };
}

/** The <sparklineGroups> elements of an extension list. */
const groupLists = (xml: string, root: XNode): XNode[] => root.kids.filter((n) => isSparkExt(xml, n)).flatMap((n) => kidsOf(n, 'sparklineGroups'));

/** Only what patchExtList can change; a group without a readable sparkline does not count (applySparkOp drops it too). */
const groupsOf = (xml: string | undefined): SparkGroup[] => {
  if (!xml) return [];
  const lists = groupLists(xml, parseTree(xml, 'the extensions of the sheet'));
  return lists.flatMap((n) => kidsOf(n, 'sparklineGroup')).map((n) => readGroup(xml, n)).filter((g) => g.items.length);
};

/** The sparklines of every worksheet that has some. */
export async function loadSparks(base: Uint8Array, onYield?: SaveYieldHook): Promise<Map<SheetId, SparkGroup[]>> {
  const out = new Map<SheetId, SparkGroup[]>();
  const zip = parseZip(base);
  for (const sheet of (await openXlsxPackage(zip, onYield)).sheets) {
    const entry = sheet.part ? zip.get(sheet.part) : undefined;
    const buf = entry && (await readEntry(zip, entry, onYield));
    if (!buf?.includes('sparklineGroup')) continue;
    out.set(`s${sheet.sheetId}`, groupsOf((await extListOf(buf, entry?.name ?? '', onYield)).xml));
  }
  return out;
}

// ===== MOVED CELLS =====
// Cells and ranges follow inserted, deleted, cut and renamed ones as the references of a formula do, except keepEnds (recorded with Excel).

function shiftText(f: string, { op, own }: SparkShift): string | ShiftBlock {
  const res = f ? rewriteFormula(f, op.kind === 'move' ? { ...op, keepEnds: true } : op, { sheet: own, r: 0, c: 0 }) : { text: f };
  if (!isShiftBlock(res)) return res.text;
  // Excel keeps a sparkline whose numbers were all deleted, without a range.
  return op.kind === 'axis' && res.block === 'ref' && !f.replace(/'(?:[^']|'')*'/g, '').includes(',') ? '' : res;
}

/** One sparkline after `shift` (null = its cell is gone). */
function shiftItem(p: SparkItem, shift: SparkShift): SparkItem | null | ShiftBlock {
  const { op, own } = shift;
  let at: { r: number; c: number } | null | ShiftBlock = p;
  if (op.kind === 'axis' && sameSheetName(op.sheet, own)) at = shiftPos(p.r, p.c, op);
  if (op.kind === 'move' && sameSheetName(op.sheet, own)) {
    const { from, dr, dc } = op;
    if (inside(from, p)) at = { r: p.r + dr, c: p.c + dc };
    else if (inside({ r0: from.r0 + dr, r1: from.r1 + dr, c0: from.c0 + dc, c1: from.c1 + dc }, p)) at = null;
  }
  if (!at || isShiftBlock(at)) return at;
  const f = shiftText(p.f, shift);
  return isShiftBlock(f) ? f : at.r === p.r && at.c === p.c && f === p.f ? p : { r: at.r, c: at.c, f };
}

/** The sparklines after `shift` (the same array = no change). The `detail` of a block is the cell. */
export function shiftSparks<G extends SparkGroup>(groups: G[], shift: SparkShift): G[] | ShiftBlock {
  let changed = false;
  const out: G[] = [];
  for (const g of groups) {
    const items: SparkItem[] = [];
    const where = (b: ShiftBlock, p: SparkItem): ShiftBlock => ({ ...b, detail: `${indexToCol(p.c)}${p.r + 1}` });
    for (const p of g.items) {
      const next = shiftItem(p, shift);
      if (isShiftBlock(next)) return where(next, p);
      if (next) items.push(next);
      if (next !== p) changed = true;
    }
    if (!items.length) continue;
    const dates = g.dates && shiftText(g.dates, shift);
    if (isShiftBlock(dates)) return where(dates, g.items[0]);
    // (What Excel does then is not known.)
    if (g.dates && !dates) return where({ block: 'unknownContent', detail: '' }, g.items[0]);
    if (dates !== g.dates) changed = true;
    out.push({ ...g, ...(dates ? { dates } : {}), items });
  }
  return changed ? out : groups;
}

// ===== EDITS =====

export function applySparkOp(groups: readonly SparkGroup[], op: SparkOp): SparkGroup[] {
  if (op.shift) return done(shiftSparks([...groups], op.shift));
  const out = groups.map((g) => (g.items.some((p) => inside(op.clear, p)) ? { ...g, items: g.items.filter((p) => !inside(op.clear, p)) } : g)).filter((g) => g.items.length);
  return op.group ? [...out, op.group] : out;
}

/** Plans one change of the sparklines (planEdit has checked the sheet). Changes nothing. */
export function planSparks(m: WorkbookModel, sheetId: SheetId, op: SparkIntent): PlanResult {
  const refuse = (message: string): PlanResult => ({ blocked: [{ code: 'unsupported', message, where: [] }] });
  const groups = m.sparksOf(sheetId);
  if (!groups) return refuse('FileStudio cannot read the sparklines of this sheet, so it cannot change them.');
  const edit = (label: string, o: SparkOp): PlanResult => ({ id: 0, kind: 'drawing', sheetId, range: null, label, structural: false, after: { ops: [{ kind: 'drawing', sheet: Number(sheetId.slice(1)), op: o }] } });
  if (op.t === 'clearSparks') {
    return groups.some((g) => g.items.some((p) => inside(op.range, p))) ? edit('Clear sparklines', { t: 'sparks', clear: op.range }) : refuse('The selected cells have no sparklines.');
  }
  const data = typedRange(m, sheetId, op.data);
  const at = typedRange(m, sheetId, op.at);
  if (!data) return refuse('Type the cells with the numbers as a range, such as B2:E10.');
  if (!at || at.sheet !== sheetId) return refuse('Type the cells for the sparklines as a range of this sheet, such as F2:F10.');
  const d = clip(m, data.sheet, data.range);
  const g = at.range;
  const [rows, cols] = [d.r1 - d.r0 + 1, d.c1 - d.c0 + 1];
  const down = g.c0 === g.c1;
  const n = down ? g.r1 - g.r0 + 1 : g.c1 - g.c0 + 1;
  if (!down && g.r0 !== g.r1) return refuse('The cells for the sparklines must be in one row or one column.');
  if (n > MAX_NEW_SPARKS) return refuse('FileStudio inserts at most 2,000 sparklines at a time.');
  const byRow = n === 1 ? rows === 1 : down ? rows === n : cols !== n && rows === n;
  if (!byRow && cols !== n) return refuse(n === 1 ? 'One sparkline needs numbers in one row or one column.' : 'The cells for the sparklines must be as many as the rows or the columns of the numbers.');
  if (m.mergesOf(sheetId).some((x) => x.r0 <= g.r1 && x.r1 >= g.r0 && x.c0 <= g.c1 && x.c1 >= g.c0)) return refuse('Sparklines cannot be inserted into merged cells.');
  const sheet = quoteSheetForRef(m.sheetNames()[m.sheetIndexOf(data.sheet)]);
  const a1 = (r: number, c: number): string => `${indexToCol(c)}${r + 1}`;
  const items = Array.from({ length: n }, (_, k) => {
    const [r0, c0, r1, c1] = byRow ? [d.r0 + k, d.c0, d.r0 + k, d.c1] : [d.r0, d.c0 + k, d.r1, d.c0 + k];
    return { r: down ? g.r0 + k : g.r0, c: down ? g.c0 : g.c0 + k, f: `${sheet}!${a1(r0, c0)}${r0 === r1 && c0 === c1 ? '' : `:${a1(r1, c1)}`}` };
  });
  // The colours Excel gives a new group.
  const dark = { theme: 4, tint: -0.499984740745262 };
  const light = { theme: 4, tint: 0.39997558519241921 };
  return edit('Insert sparklines', {
    t: 'sparks',
    clear: g,
    group: {
      // In the order readGroup answers them: the save check compares both as text.
      type: op.spark, empty: 'gap', hidden: false, weight: 0.75,
      show: { markers: false, high: false, low: false, first: false, last: false, negative: op.spark === 'stacked', axis: false },
      rtl: false, min: 'own', max: 'own',
      colors: { Series: dark, Negative: { theme: 5 }, Axis: { rgb: 'FF000000' }, Markers: dark, First: light, Last: light, High: { theme: 4 }, Low: { theme: 4 } },
      items,
    },
  });
}

// ===== WHAT THE GRID DRAWS =====

/** The rows of big sheets that the sparklines read, as many as can be loaded at once: the other sparklines are not drawn. */
export function sparkRows(m: WorkbookModel, groups: readonly SparkGroup[]): Map<SheetId, Range[]> {
  const out = new Map<SheetId, Range[]>();
  const rows = new Map<SheetId, Set<number>>();
  let cells = 0;
  for (const { f } of groups.flatMap((g) => g.items)) {
    if (cells >= MAX_SPARK_CELLS) break;
    for (const { sheet, range } of (f && refAreas(m, f)) || []) {
      const g = clip(m, sheet, range);
      const size = (g.r1 - g.r0 + 1) * (g.c1 - g.c0 + 1);
      if (size > MAX_CHART_CELLS || !m.isLazy(sheet)) continue;
      cells += size;
      const seen = rows.get(sheet) ?? new Set();
      const fresh = Array.from({ length: g.r1 - g.r0 + 1 }, (_, k) => g.r0 + k).filter((r) => !seen.has(r));
      if (seen.size + fresh.length > lazyTuning.maxRequestRows) continue;
      for (const r of fresh) seen.add(r);
      rows.set(sheet, seen);
      const list = out.get(sheet);
      if (list) list.push(g);
      else out.set(sheet, [g]);
    }
  }
  return out;
}

export function sparkViews(m: WorkbookModel, sheet: SheetId): SparkView[] {
  const out: SparkView[] = [];
  let cells = 0;
  for (const g of m.sparksOf(sheet) ?? []) {
    const { show } = g;
    const want: Record<SparkColor, boolean> = { Series: true, Negative: show.negative, Axis: show.axis, Markers: show.markers && g.type === 'line', First: show.first, Last: show.last, High: show.high, Low: show.low };
    const colors: SparkView['colors'] = {};
    for (const name of SPARK_COLORS) if (want[name]) colors[name] = m.colorHex(g.colors[name]) ?? (name === 'Series' ? '#376092' : name === 'Axis' ? '#000000' : '#D00000');
    const list: SparkView[] = [];
    for (const p of g.items) {
      if (!p.f || cells >= MAX_SPARK_CELLS) continue;
      const missing = refAreas(m, p.f)?.some((a) => m.hasMissingRows(a.sheet, a.range));
      const points = missing ? undefined : cellPoints(m, p.f, g.hidden)?.points;
      cells += points?.length ?? 20; // the question takes time too
      if (!points) continue;
      const v = points.map((x) => (typeof x.v === 'number' ? x.v : x.v === null && g.empty !== 'zero' ? null : 0));
      const nums = v.filter((x) => x !== null);
      if (!nums.length) continue;
      const ends = nums.reduce(([lo, hi], x) => [Math.min(lo, x), Math.max(hi, x)], [Infinity, -Infinity]);
      list.push({ r: p.r, c: p.c, type: g.type, v, min: ends[0], max: ends[1], weight: g.weight, colors, ...(g.empty === 'span' ? { span: true } : {}), ...(g.rtl ? { rtl: true } : {}) });
    }
    const all = list.reduce(([lo, hi], s) => [Math.min(lo, s.min), Math.max(hi, s.max)], [Infinity, -Infinity]);
    for (const s of list) {
      s.min = g.min === 'own' ? s.min : g.min === 'group' ? all[0] : g.min;
      s.max = g.max === 'own' ? s.max : g.max === 'group' ? all[1] : g.max;
      out.push(s);
    }
  }
  return out;
}

// ===== SAVING =====

function groupXml(g: SparkGroup): string {
  const flag = (name: string, on: boolean): string => (on ? ` ${name}="1"` : '');
  const color = (name: SparkColor): string => {
    const c = g.colors[name];
    return c ? `<x14:color${name}${Object.entries(c).map(([k, v]) => ` ${k}="${v}"`).join('')}/>` : '';
  };
  const items = g.items.map((p) => `<x14:sparkline><xm:f>${xmlEscapeText(p.f)}</xm:f><xm:sqref>${indexToCol(p.c)}${p.r + 1}</xm:sqref></x14:sparkline>`).join('');
  return `<x14:sparklineGroup xmlns:x14="${X14}" xmlns:xm="${XM}"${g.type === 'line' ? '' : ` type="${g.type}"`} displayEmptyCellsAs="${g.empty}"${flag('negative', g.show.negative)}>${SPARK_COLORS.map(color).join('')}<x14:sparklines>${items}</x14:sparklines></x14:sparklineGroup>`;
}

/** Puts `add` into an element (at its end, or at `at`); <a/> becomes <a>...</a>. */
const fill = (xml: string, n: XNode, add: string, at = n.close): TextEdit =>
  n.open === n.end ? [n.start, n.end, `${cut(xml, n).replace(/\s*\/>$/, '>')}${add}</${n.prefix}${n.local}>`] : [at, at, add];

/** A shift in the save: the planner has refused what cannot move. */
function done<T>(x: T | ShiftBlock): T {
  if (isShiftBlock(x)) throw new PatchError(`the sparkline in ${x.detail} cannot follow the changed cells`);
  return x;
}

/** The extension list with `next` in place of every sparkline (null = it goes), and of the dates of a group; '' = nothing is left in it. */
function editExtList(xml: string, next: (p: SparkItem) => SparkItem | null, nextDates = (f: string): string => f): string {
  const root = parseTree(xml, 'extLst');
  const edits: TextEdit[] = [];
  /** Takes out the children for which `drop` holds; true = nothing is left. */
  const prune = (n: XNode, drop: (k: XNode) => boolean): boolean => {
    const dead = n.kids.filter(drop);
    if (dead.length === n.kids.length) return dead.length > 0;
    for (const k of dead) edits.push([k.start, k.end, '']);
    return false;
  };
  const text = (n: XNode | undefined, was: string, now: string): void => {
    if (n && now !== was) edits.push(now ? [n.open, n.close, xmlEscapeText(now)] : [n.start, n.end, '']);
  };
  const a1 = (p: SparkItem): string => `${indexToCol(p.c)}${p.r + 1}`;
  const empty = prune(root, (ext) => isSparkExt(xml, ext) && prune(ext, (groups) => groups.local === 'sparklineGroups' && prune(groups, (g) => {
    const list = g.local === 'sparklineGroup' ? kid(g, 'sparklines') : undefined;
    if (!list) return false;
    const gone = prune(list, (s) => {
      const at = s.local === 'sparkline' ? cellOf(xml, s) : undefined;
      if (!at) return false;
      const p = { ...at, f: textOf(xml, kid(s, 'f')).trim() };
      const q = next(p);
      if (!q) return true;
      text(kid(s, 'f'), p.f, q.f);
      text(kid(s, 'sqref'), a1(p), a1(q));
      return false;
    });
    const dates = textOf(xml, kid(g, 'f')).trim();
    if (!gone) text(kid(g, 'f'), dates, nextDates(dates));
    return gone;
  })));
  return empty ? '' : splice(xml, edits);
}

/** The extension list after `shift`. */
const shiftExtList = (xml: string, shift: SparkShift): string => editExtList(xml, (p) => done(shiftItem(p, shift)), (f) => done(shiftText(f, shift)));

/** The extension list after `op` ('' = nothing is left in it). `P` = the prefix of the worksheet part. */
function patchExtList(xml: string | undefined, op: SparkOp, P: string): string {
  if (op.shift) return xml ? shiftExtList(xml, op.shift) : '';
  const out = xml ? editExtList(xml, (p) => (inside(op.clear, p) ? null : p)) : '';
  if (!op.group) return out;
  const add = groupXml(op.group);
  const ext = `<${P}ext xmlns:x14="${X14}" uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups xmlns:xm="${XM}">${add}</x14:sparklineGroups></${P}ext>`;
  if (!out) return `<${P}extLst>${ext}</${P}extLst>`;
  const root = parseTree(out, 'extLst');
  const groups = groupLists(out, root).pop();
  if (groups) return splice(out, [fill(out, groups, add)]);
  const before = root.kids.filter((n) => BEFORE_SPARKS.has(attr(out, n, 'uri')?.toUpperCase() ?? '')).pop();
  return splice(out, [fill(out, root, ext, before ? before.end : root.open)]);
}

/** The worksheet part with the change. */
export async function patchSparks(buf: Buffer, part: string, op: SparkOp, onYield?: SaveYieldHook): Promise<Buffer> {
  const e = await extListOf(buf, part, onYield);
  return Buffer.concat([buf.subarray(0, e.start), Buffer.from(patchExtList(e.xml, op, e.P), 'utf8'), buf.subarray(e.end)]);
}

/** Checks a worksheet part after sparkline changes: only they changed, and they read back as expected. Answers the part without its extensions. */
export async function verifySparks(was: Buffer, now: Buffer, part: string, ops: readonly SparkOp[], onYield?: SaveYieldHook): Promise<{ was: Buffer; now: Buffer }> {
  const [a, b] = [await extListOf(was, part, onYield), await extListOf(now, part, onYield)];
  const others = (xml: string | undefined): string => {
    if (!xml) return '[]';
    return JSON.stringify(parseTree(xml, part).kids.filter((n) => !isSparkExt(xml, n)).map((n) => cut(xml, n)));
  };
  if (others(a.xml) !== others(b.xml)) throw new SaveVerifyError('V2', `${part}: another extension of the sheet changed`);
  if (JSON.stringify(ops.reduce(applySparkOp, groupsOf(a.xml))) !== JSON.stringify(groupsOf(b.xml))) throw new SaveVerifyError('V3', `${part}: the sparklines are not the expected ones`);
  const rest = (buf: Buffer, e: { start: number; end: number }): Buffer => Buffer.concat([buf.subarray(0, e.start), buf.subarray(e.end)]);
  return { was: rest(was, a), now: rest(now, b) };
}

// ----- changes of rows, columns and sheets -----
// Their stages do not see the sparklines: these are taken out of the worksheet part before, and put back after.

/** The extension list without the sparklines ('' = nothing else is in it); a PatchError for ones that editExtList would leave behind. */
function withoutSparks(xml: string, part: string): string {
  const root = parseTree(xml, part);
  const exts = root.kids.filter((n) => isSparkExt(xml, n));
  const known = exts.every((ext) => ext.kids.every((l) => l.local === 'sparklineGroups' && l.kids.every((g) => g.local === 'sparklineGroup' && kidsOf(g, 'f').length < 2 &&
    g.kids.every((k) => k.local === 'f' || /^color/.test(k.local) || (k.local === 'sparklines' && k.kids.every((s) => s.local === 'sparkline' && s.kids.every((x) => x.local === 'f' || x.local === 'sqref') &&
      kidsOf(s, 'f').length < 2 && kidsOf(s, 'sqref').length === 1 && /^\s*\$?[A-Z]{1,3}\$?\d+\s*$/.test(textOf(xml, kid(s, 'sqref'))) && cellOf(xml, s)))))));
  if (!known) throw new PatchError(`${part} has sparklines FileStudio cannot read`);
  return exts.length === root.kids.length ? '' : splice(xml, exts.map((n) => [n.start, n.end, '']));
}

/** A worksheet part without its sparklines, and its whole extension list (undefined = it has no sparklines). */
export async function takeSparks(buf: Buffer, part: string, onYield?: SaveYieldHook): Promise<{ buf: Buffer; xml: string } | undefined> {
  if (!buf.includes('sparklineGroup')) return undefined;
  const e = await extListOf(buf, part, onYield);
  const rest = Buffer.concat([buf.subarray(0, e.start), Buffer.from(e.xml ? withoutSparks(e.xml, part) : '', 'utf8'), buf.subarray(e.end)]);
  if (!e.xml || rest.includes('sparklineGroup')) throw new PatchError(`${part} has sparklines FileStudio cannot read`);
  return { buf: rest, xml: e.xml };
}

/** Puts the extension list `xml` that takeSparks gave back into the part, after `shift`. */
export async function putSparks(buf: Buffer, part: string, xml: string, shift: SparkShift | undefined, onYield?: SaveYieldHook): Promise<Buffer> {
  const e = await extListOf(buf, part, onYield);
  if ((e.xml ?? '') !== withoutSparks(xml, part)) throw new PatchError(`${part}: another extension of the sheet changed`);
  return Buffer.concat([buf.subarray(0, e.start), Buffer.from(shift ? shiftExtList(xml, shift) : xml, 'utf8'), buf.subarray(e.end)]);
}

/** For the save check: the extension list without sparklines, and each group with the text around its cells and ranges. */
export function splitSparks(xml: string, part: string): { rest: string; groups: (SparkGroup & { frame: string })[] } {
  if (!xml.includes('sparklineGroup')) return { rest: xml, groups: [] };
  const groups = groupLists(xml, parseTree(xml, part)).flatMap((n) => kidsOf(n, 'sparklineGroup')).map((n) => {
    const own = n.kids.filter((k) => k.local === 'f' || k.local === 'sparklines');
    return { ...readGroup(xml, n), frame: splice(cut(xml, n), own.map((k) => [k.start - n.start, k.end - n.start, ''])) };
  });
  return { rest: withoutSparks(xml, part), groups: groups.filter((g) => g.items.length) };
}
