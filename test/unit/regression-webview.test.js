// Regression tests for fixed 0.1.x bugs in pure functions of the webview script (media/viewer.js): formula bar, status
// bar, copy payload and slide geometry. test/build-tests.js bundles viewer.js to test/.out/viewer.js with these
// functions exported; the few browser globals the script touches when it loads are stubbed below. Each test names the
// bug id from the 0.1.x bug hunts. Run with `npm test`.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { inTime, workOf } = require('../in-time');

// ----- browser globals viewer.js uses at load time -----
globalThis.acquireVsCodeApi = () => ({ postMessage() {}, getState: () => undefined, setState() {} });
globalThis.window = { addEventListener() {} };
globalThis.document = { getElementById: () => null };
globalThis.navigator ??= { platform: '', userAgent: '' }; // Node 21+ has its own navigator; Node 20 has none

const V = require('../.out/viewer.js');

/** Grid state (`G` in viewer.js) of a csv or sheet view: only `kind` matters to these functions. */
const setKind = (kind) => V.__setGrid({ kind });

/**
 * A SheetView (viewer.js typedef) with rows `cells` ({ 'B2': cell }) and the selection `ranges` (active = first cell of
 * the first range). `rows` / `cols` = SheetMeta row / column info (hidden flags).
 */
function sheetView({ cells = {}, ranges, merges = [], rows = {}, cols = {} }) {
  const byRow = new Map();
  for (const [address, cell] of Object.entries(cells)) {
    const m = /^([A-Z])(\d+)$/.exec(address);
    const r = Number(m[2]) - 1;
    const c = m[1].charCodeAt(0) - 65;
    if (!byRow.has(r)) byRow.set(r, { r, cells: [] });
    byRow.get(r).cells.push({ c, ...cell });
  }
  for (const row of byRow.values()) row.cells.sort((a, b) => a.c - b.c);
  const active = { r: ranges[0].r0, c: ranges[0].c0 };
  const view = {
    index: 0,
    meta: { merges, rows, cols, rowCount: 100, colCount: 26 },
    mergeIndex: V.buildMergeIndex(merges),
    maxR: 1048576,
    maxC: 16384,
    sel: { ranges, active, anchor: active, cursor: active },
  };
  return { view, rowOf: (r) => byRow.get(r) ?? null };
}

/** planCopy + buildCopyPayload, as the copy handler runs them. */
function copy(spec) {
  const { view, rowOf } = sheetView(spec);
  const plan = V.planCopy(view);
  assert.equal(typeof plan, 'object', `copy refused: ${plan}`);
  // `values` and `exact` (what a paste inside FileStudio uses) are checked in sheet-edit-fix1.test.js.
  const { values: _values, exact: _exact, ...payload } = V.buildCopyPayload(plan.view, plan.ranges, plan.mode, rowOf) ?? {};
  return { mode: plan.mode, ...payload };
}

const range = (r0, c0, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 });

// ===== TOOLBAR =====

test('the number format button: a colour or a condition in a format is not read as a date or time letter', () => {
  const cases = [
    // Excel's built-in formats 37-40 (red negative numbers)
    ['#,##0 ;(#,##0)', 'Number'],
    ['#,##0 ;[Red](#,##0)', 'Number'],
    ['#,##0.00;(#,##0.00)', 'Number'],
    ['#,##0.00;[Red]-#,##0.00', 'Number'],
    ['[White]0.00', 'Number'],
    ['[Yellow]0', 'Number'],
    ['[>=100][Blue]0;0', 'Number'],
    ['[Red]0%', 'Percentage'],
    ['[$-409]d-mmm-yy', 'Date'],
    ['[h]:mm', 'Time'],
    ['[mm]:ss', 'Time'],
    ['[$€-407] #,##0', 'Currency'],
  ];
  for (const [code, name] of cases) assert.equal(V.numberFormatName(code), name, code);
});

test('a very long number format code of a damaged file is named at once', async () => {
  for (const [part, name] of [['[', 'Number'], ['[$-', 'Currency']]) {
    const code = `0${part.repeat(300_000)}`;
    await inTime(() => workOf(() => assert.equal(V.numberFormatName(code), name)), 200, part);
  }
});

test('the Percentage example rounds as the cell does (1.005 x 100 is 100.49999999999999)', () => {
  assert.equal(V.numberFormatExample('0%', 1.005, false), '101%');
  assert.equal(V.numberFormatExample('0%', -0.004, false), '0%');
});

// ===== FORMULA BAR =====

test('H5-F16: the formula bar writes exponents like Excel (1E+21), never JavaScript style (1e+21)', () => {
  const cases = [
    [1e21, '1E+21'],
    [-1e21, '-1E+21'],
    [1e-20, '1E-20'],
    [1.23456789012345e-12, '1.23456789012345E-12'],
    [1e20, '100000000000000000000'],
    [1e-12, '0.000000000001'],
    [123456789012345680, '123456789012346000'],
  ];
  assert.deepEqual(
    cases.map(([n]) => `${n} -> ${V.formulaBarNumber(n)}`),
    cases.map(([n, want]) => `${n} -> ${want}`),
  );
  setKind('sheet');
  assert.equal(V.rawValue({ t: 'n', v: 1e21, w: '1E+21' }), '1E+21');
});

test('R3-024: a CSV number shows its field text in the formula bar (007 stays 007), an xlsx number its value', () => {
  setKind('csv');
  assert.equal(V.rawValue({ t: 'n', v: 7, w: '007' }), '007');
  assert.equal(V.rawValue({ t: 'n', v: 100000, w: '1e5' }), '1e5');
  assert.equal(V.rawValue({ t: 'n', v: 0.5, w: '50%' }), '50%');
  setKind('sheet');
  assert.equal(V.rawValue({ t: 'n', v: 7, w: '007' }), '7', 'xlsx: the number, not its format');
  assert.equal(V.rawValue({ t: 'n', v: 3, w: '3', f: 'A1+2' }), '=A1+2');
});

// ===== STATUS BAR =====

test('H5-F8: the status bar shows very small and very large numbers in General notation (not 0)', () => {
  assert.equal(V.formatStat(1e-12), '1E-12');
  assert.equal(V.formatStat(-2.5e-10), '-2.5E-10');
  assert.equal(V.formatStat(1e21), '1E+21');
  assert.equal(V.formatStat(0), '0');
});

// ===== COPY =====

test('U2: copying one cell or one merged area gives its text as is (no TSV quotes, no tabs)', () => {
  setKind('sheet');
  assert.deepEqual(copy({ cells: { A1: { t: 's', v: 'a\tb', w: 'a\tb' } }, ranges: [range(0, 0)] }), {
    mode: 'cell',
    text: 'a\tb',
    html: '',
    cells: 1,
  });
  const merged = copy({
    cells: { B2: { t: 's', v: 'multi\nline "x"', w: 'multi\nline "x"' } },
    merges: [range(1, 1, 2, 2)],
    ranges: [range(1, 1, 2, 2)],
  });
  assert.deepEqual({ mode: merged.mode, text: merged.text }, { mode: 'cell', text: 'multi\nline "x"' });
  // Two cells are a table: TSV quoting applies there.
  const two = copy({ cells: { A1: { t: 's', v: 'a\tb', w: 'a\tb' }, B1: { t: 's', v: 'c', w: 'c' } }, ranges: [range(0, 0, 0, 1)] });
  assert.equal(two.text, '"a\tb"\tc');
});

test('R2-F1: copy skips hidden rows and columns', () => {
  setKind('sheet');
  const cells = {};
  for (const r of [30, 31, 32]) for (const col of ['B', 'C', 'D']) cells[`${col}${r}`] = { t: 's', v: `${col}${r}`, w: `${col}${r}` };
  const { text } = copy({ cells, ranges: [range(29, 1, 31, 3)], rows: { 30: { hidden: true } }, cols: { 2: { hidden: true } } });
  assert.equal(text, 'B30\tD30\r\nB32\tD32');
});

test('R2-F5: text cells are marked as text in the copied HTML (Excel keeps 007 as text)', () => {
  setKind('sheet');
  const sheetCopy = copy({ cells: { A1: { t: 's', v: '007', w: '007' }, B1: { t: 'n', v: 7, w: '7' } }, ranges: [range(0, 0, 0, 1)] });
  assert.equal(sheetCopy.html, `<meta charset="utf-8"><table><tr><td style="mso-number-format:'\\@'">007</td><td>7</td></tr></table>`);
  setKind('csv');
  const csvCopy = copy({ cells: { A1: { t: 's', v: '007', w: '007' }, B1: { t: 'n', v: 7, w: '7' } }, ranges: [range(0, 0, 0, 1)] });
  assert.ok(!csvCopy.html.includes('mso-number-format'), 'csv: no text marks');
});

// ===== STYLES =====

test('H9-F10: Markdown links follow accessibility.underlineLinks (var(--text-link-decoration)), not a fixed style', () => {
  const css = require('node:fs').readFileSync(require('node:path').join(__dirname, '..', '..', 'media', 'viewer.css'), 'utf8');
  /** Declarations of the rule whose selector list is exactly `selectors`. */
  const ruleOf = (selectors) => {
    const escaped = selectors.map((s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join(',\\s*');
    return new RegExp(`(?:^|\\})\\s*${escaped}\\s*\\{([^}]*)\\}`, 'm').exec(css)?.[1];
  };
  const body = ruleOf(['.md-app .md-page a']);
  assert.ok(body, 'the rule of all links, in Preview and Edit');
  assert.match(body, /text-decoration: var\(--text-link-decoration, none\);/);
  assert.doesNotMatch(ruleOf(['.md-view .md-article .footnote-ref a']), /text-decoration/);
});

// ===== SLIDES (PPTX) =====

/** Numbers of an SVG path, rounded to 2 decimals. */
const numbersOf = (d) => (d.match(/-?\d+(?:\.\d+)?/g) ?? []).map(Number);

test('R3-016: wedgeEllipseCallout is drawn as an ellipse bubble with a pointer (not pptxtojson\'s tiny triangle)', () => {
  const pptxtojsonPath = 'M 0 0 L 9 0 L 4.5 4.5 Z';
  const d = V.pptxShapePathData({ path: pptxtojsonPath, pathViewBox: { x: 0, y: 0, width: 90, height: 90 } }, 'wedgeEllipseCallout', 90, 90);
  // Default adjustments (-20833, 62500): pointer tip at (45 - 18.75, 45 + 56.25); the arc is the large one, radius 45.
  assert.match(d, /^M 26\.25 101\.25 L [\d.]+ [\d.]+ A 45 45 0 1 1 [\d.]+ [\d.]+ Z$/);
  const [, , x1, y1, , , , , , x2, y2] = numbersOf(d);
  for (const [x, y] of [[x1, y1], [x2, y2]]) assert.ok(Math.abs(Math.hypot(x - 45, y - 45) - 45) < 0.05, `(${x}, ${y}) is on the ellipse`);
});

test('R3-043: block arrow heads are as long as PowerPoint draws them (half the shorter side by default)', () => {
  const wrong = { path: 'M 0 12.5 L 100 12.5 L 100 0 L 200 25 L 100 50 L 100 37.5 L 0 37.5 Z', pathViewBox: { x: 0, y: 0, width: 200, height: 50 } };
  assert.equal(V.pptxShapePathData(wrong, 'rightArrow', 200, 50), 'M 0 12.5 L 175 12.5 L 175 0 L 200 25 L 175 50 L 175 37.5 L 0 37.5 Z');
  assert.equal(V.pptxShapePathData({}, 'downArrow', 50, 200), 'M 12.5 0 L 12.5 175 L 0 175 L 25 200 L 50 175 L 37.5 175 L 37.5 0 Z');
  assert.equal(
    V.pptxShapePathData({ keypoints: { adj2: 0.5 } }, 'leftArrow', 200, 50),
    'M 200 12.5 L 12.5 12.5 L 12.5 0 L 0 25 L 12.5 50 L 12.5 37.5 L 200 37.5 Z',
    'adj2 (keypoint 0.5 = 25000) = a quarter of the shorter side',
  );
});

test('R3-044: text of an ellipse / arrow sits in the preset text rectangle, not the whole box', () => {
  const round = (rect) => Object.fromEntries(Object.entries(rect).map(([k, v]) => [k, Math.round(v * 100) / 100]));
  assert.deepEqual(round(V.pptxTextRect('ellipse', 200, 100)), { l: 29.29, t: 14.64, r: 170.71, b: 85.36 });
  assert.deepEqual(round(V.pptxTextRect('wedgeEllipseCallout', 200, 100)), { l: 29.29, t: 14.64, r: 170.71, b: 85.36 });
  assert.deepEqual(round(V.pptxTextRect('rightArrow', 200, 50)), { l: 0, t: 12.5, r: 187.5, b: 37.5 });
  assert.equal(V.pptxTextRect('rect', 200, 50), null, 'rect: the whole box');
});

test('R3-047: gradients blend in linear light like PowerPoint (red -> blue midpoint #BC00BC, not #800080)', () => {
  const css = V.pptxCssGradient({ colors: [{ pos: '0%', color: '#FF0000' }, { pos: '100%', color: '#0000FF' }], rot: 0 });
  assert.match(css, /^linear-gradient\(90deg, #FF0000 0%, /);
  assert.ok(css.includes('rgba(188, 0, 188, 1) 50%'), css);
  assert.match(css, /, #0000FF 100%\)$/);
});

test('0.2.5: a chart of 45,000 cells is drawn with the points its pixels can show (bars: 2.6 s and a picture of 10 MB before)', () => {
  const echarts = require('echarts');
  document.createElement = () => ({ getContext: () => ({ measureText: (t) => ({ width: String(t).length * 6 }) }) });
  const N = 22_500;
  const y = (k, i) => (k === 9000 ? 500 : k === 15_000 ? -300 : 60 + 50 * Math.sin(k / 300 + i));
  const list = (f) => Array.from({ length: N }, (_, k) => f(k));
  const xlabels = Object.fromEntries(list((k) => [k, `L${k}`]));
  const cells = [0, 1].map((i) => ({ key: `S${i}`, values: list((k) => ({ x: String(k), y: y(k, i) })), xlabels }));
  const xs = list((k) => k);
  const look = { legend: 'b', dataLabels: [], colors: ['#4472C4', '#ED7D31'] };
  const draw = (chartType, kind, more = {}) => decodeURIComponent(V.chartSvg(echarts, { ...look, chartType, data: cells, ...more }, kind, 500, 300, false));
  const scatter = { data: [xs, xs.map((k) => y(k, 0)), xs.map((k) => y(k, 1))], xs: [xs, xs], seriesNames: ['a', 'b'] };
  V.__setGrid({ dark: false });
  for (const [name, svg, max] of [
    ['line', draw('lineChart', 'line'), 200_000],
    ['column', draw('barChart', 'bar', { barDir: 'col' }), 600_000],
    ['stacked', draw('barChart', 'bar', { barDir: 'col', grouping: 'stacked' }), 600_000],
    ['bar', draw('barChart', 'bar', { barDir: 'bar' }), 600_000],
    ['area', draw('areaChart', 'area'), 200_000],
    ['pie', draw('pieChart', 'pie', { data: [{ ...cells[0], values: cells[0].values.map((v) => ({ ...v, y: Math.abs(v.y) })) }] }), 1_500_000],
    ['scatter', draw('scatterChart', 'scatter', scatter), 3_000_000],
    ['scatter with lines', draw('scatterChart', 'scatter', { ...scatter, lines: [true, true] }), 3_000_000],
  ]) {
    assert.ok(svg.length < max, `${name}: ${svg.length} characters`);
    // The one highest and the one lowest point still set the axis.
    if (name === 'line' || name === 'column' || name === 'area' || name.startsWith('scatter')) assert.match(svg, />-400<|>-300</, name);
    assert.doesNotMatch(svg, /NaN|undefined/, name);
  }
  const few = { ...look, chartType: 'lineChart', data: [{ key: 'a', values: [1, null, 3].map((v, k) => ({ x: String(k), y: v })), xlabels: {} }] };
  assert.equal(V.thinChart(few, 'line', 500, 300), few, 'a usual chart keeps every point');
  const gap = V.thinChart({ ...scatter, lines: [true, true], data: [xs, xs.map((k) => (k >= 5000 && k < 6000 ? null : 1)), xs.map(() => 2)] }, 'scatter', 500, 300);
  assert.ok(gap.data[1].includes(null), 'a line keeps its gap');
  assert.equal(gap.data[1].length, gap.xs[0].length);
});

test('0.2.5: stacked columns with numbers on both sides of zero keep the highest and the lowest one; a line in the chart has its own', () => {
  const N = 20_000;
  // Most places: +100 and -100 (sum 0); every 7th place is lower but has a bigger sum.
  const up = Array.from({ length: N }, (_, k) => (k % 7 ? 100 : 5));
  const down = Array.from({ length: N }, (_, k) => (k % 7 ? -100 : -1));
  const line = Array.from({ length: N }, (_, k) => (k === 9001 ? 90_000 : 1000 * (k % 3)));
  const data = [up, down, line].map((list, i) => ({ key: `S${i}`, values: list.map((y, k) => ({ x: String(k), y })), xlabels: {} }));
  const ys = (el) => el.data.map((s) => s.values.map((v) => v.y));
  const [a, b] = ys(V.thinChart({ chartType: 'barChart', grouping: 'stacked', data: data.slice(0, 2) }, 'bar', 500, 300));
  for (let j = 0; j < a.length; j += 2) {
    assert.equal(Math.max(a[j], a[j + 1]), 100, `up at ${j}`);
    assert.equal(Math.min(b[j], b[j + 1]), -100, `down at ${j}`);
  }
  const combo = ys(V.thinChart({ chartType: 'barChart', grouping: 'stacked', seriesTypes: ['barChart', 'barChart', 'lineChart'], data }, 'bar', 500, 300));
  assert.equal(Math.max(...combo[2]), 90_000);
  assert.ok(combo[0].every((v, j) => j % 2 || Math.max(v, combo[0][j + 1]) === 100), 'the line does not choose the columns');
});

test('0.2.5: a sparkline of tens of thousands of numbers is a small picture with its highest and lowest point', () => {
  const v = Array.from({ length: 45_000 }, (_, k) => (k === 20_001 ? 900 : k === 30_001 ? -700 : k % 50));
  const colors = { Series: '#111111', High: '#222222', Low: '#333333', First: '#444444', Last: '#555555' };
  for (const type of ['line', 'column', 'stacked']) {
    for (const rtl of [false, true]) {
      const svg = decodeURIComponent(V.sparkSvg({ r: 0, c: 0, type, v, min: -700, max: 900, weight: 0.75, colors, ...(rtl ? { rtl } : {}) }, 64, 20, 1, false));
      assert.ok(svg.length < 60_000, `${type}: ${svg.length} characters`);
      for (const c of Object.values(colors)) if (c !== '#444444' || type === 'line') assert.ok(svg.includes(c), `${type} ${c}`);
      assert.doesNotMatch(svg, /NaN|undefined/);
    }
  }
});

test('0.2.5: a big 100% stacked chart keeps the places where the shares are highest and lowest, not the ones with big numbers', () => {
  const N = 20_000;
  const a = Array.from({ length: N }, (_, k) => (k === 9001 ? 3 : k === 12_001 ? 1 : 100 + (k % 9)));
  const b = Array.from({ length: N }, (_, k) => (k === 9001 ? 1 : k === 12_001 ? 3 : 100 + (k % 9)));
  const data = [a, b].map((list, i) => ({ key: `S${i}`, values: list.map((y, k) => ({ x: String(k), y })), xlabels: {} }));
  for (const [chartType, kind] of [['barChart', 'bar'], ['areaChart', 'area']]) {
    const [x, y] = V.thinChart({ chartType, grouping: 'percentStacked', data }, kind, 500, 300).data.map((s) => s.values.map((v) => v.y));
    const shares = x.map((v, j) => v / (v + y[j]));
    assert.deepEqual([Math.max(...shares), Math.min(...shares)], [0.75, 0.25], kind);
  }
});
