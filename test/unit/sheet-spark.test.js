// Sparklines (src/renderers/sheet-spark.ts): reading, the numbers the grid draws, insert and clear with undo / redo, saved
// and opened again, what else is in the extension list, refusals and the save check.
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const S = require('../.out/sheet.js');

const place = (r0, c0, r1, c1) => ({ from: { r: r0, c: c0, dx: 4, dy: 2 }, to: { r: r1, c: c1, dx: 10.5, dy: 6 }, x: 100, y: 50, w: 300, h: 200 });
const rg = (r0, c0, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 });

async function open(bytes) {
  const model = new S.WorkbookModel(await S.loadWorkbook(bytes));
  const loaded = await S.loadDrawings(bytes);
  loaded.sparks = await S.loadSparks(bytes);
  model.setLoadedDrawings(loaded);
  model.structureFacts = await S.scanStructureFacts(bytes, await S.detectLossyFeatures(bytes));
  return { bytes, model, ops: [] };
}
function run(f, intent) {
  const plan = S.planEdit(f.model, intent);
  assert.ok(plan.after, JSON.stringify(plan));
  S.applyEdit(f.model, plan);
  f.ops.push(...plan.after.ops);
  return plan;
}
const spark = (f, op, sheetId = 's1') => run(f, { kind: 'drawing', sheetId, op });
const add = (f, data, at, type = 'line', sheetId = 's1') => spark(f, { t: 'addSparks', spark: type, data, at }, sheetId);
const refused = (f, op, sheetId = 's1') => S.planEdit(f.model, { kind: 'drawing', sheetId, op }).blocked?.[0]?.message ?? '';
const views = (f, id = 's1') => S.sparkViews(f.model, id);
const cells = (f, id = 's1') => views(f, id).map((s) => [s.r, s.c, s.v]);
async function save(f) {
  const { bytes } = await S.buildAndVerifyXlsx(f.bytes, structuredClone(f.ops), [], { deep: true });
  return open(bytes);
}
const sheetXml = async (bytes, n = 1) => (await JSZip.loadAsync(bytes)).file(`xl/worksheets/sheet${n}.xml`).async('string');

async function book(fill) {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet("It's").addRows([['a', 10, 20, -30], ['b', 11, null, 31], ['c', 'x', 3, 0]]);
  wb.addWorksheet('Two');
  fill?.(wb);
  return new Uint8Array(await wb.xlsx.writeBuffer());
}
/** A file whose first sheet has this extension list. */
async function withExt(ext, from) {
  const zip = await JSZip.loadAsync(from ?? (await book()));
  const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
  zip.file('xl/worksheets/sheet1.xml', xml.replace('</worksheet>', `${ext}</worksheet>`));
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
}
const OTHER = '<ext uri="{A8765BA9-456A-4dab-B4F3-ACF838C121DE}" xmlns:q="urn:other"><q:keep a="1"/></ext>';
const GROUPS = (list) => `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:s="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><s:sparklineGroups xmlns:m="http://schemas.microsoft.com/office/excel/2006/main">${list}</s:sparklineGroups></ext>`;
const ITEM = (f, at) => `<s:sparkline><m:f>${f}</m:f><m:sqref>${at}</m:sqref></s:sparkline>`;
const FILE_GROUPS = GROUPS(
  '<s:sparklineGroup manualMax="50" type="column" displayEmptyCellsAs="span" high="1" negative="1" displayXAxis="1" minAxisType="group" maxAxisType="custom" lineWeight="2" rightToLeft="1">' +
  '<s:colorSeries theme="4" tint="-0.25"/><s:colorNegative rgb="FFFF0000"/><s:colorAxis rgb="FF000000"/><s:colorHigh rgb="FF00B050"/><s:colorLow rgb="FF0000FF"/>' +
  `<s:sparklines>${ITEM("'It''s'!B1:D1", 'F1')}${ITEM("'It''s'!B2:D2", 'F2')}${ITEM('', 'F3')}</s:sparklines></s:sparklineGroup>` +
  `<s:sparklineGroup><s:colorSeries rgb="FF112233"/><s:sparklines>${ITEM("'It''s'!B1:B3", 'G1')}</s:sparklines></s:sparklineGroup>`,
);

test('the sparklines of a file: type, scale, colours and numbers; they follow the cells', async () => {
  const f = await open(await withExt(`<extLst>${FILE_GROUPS}</extLst>`));
  const [a, b, line] = views(f);
  assert.deepEqual([a.r, a.c, a.type, a.v, a.min, a.max, a.weight, a.span, a.rtl], [0, 5, 'column', [10, 20, -30], -30, 50, 2, true, true]);
  assert.deepEqual([b.v, b.min, b.max], [[11, null, 31], -30, 50]);
  assert.deepEqual(Object.keys(a.colors), ['Series', 'Negative', 'Axis', 'High']);
  assert.deepEqual([a.colors.Negative, a.colors.High], ['#FF0000', '#00B050']);
  assert.match(a.colors.Series, /^#[0-9A-F]{6}$/);
  // No "empty cells" setting = zero; text counts as zero too.
  assert.deepEqual([line.type, line.v, line.weight, line.colors], ['line', [10, 11, 0], 0.75, { Series: '#112233' }]);
  assert.equal(views(f).length, 3, 'a sparkline without cells is not drawn');
  run(f, { kind: 'setCells', sheetId: 's1', cells: [[0, 1, '99']] });
  assert.deepEqual(cells(f).map(([, , v]) => v[0]), [99, 11, 99]);
});

test('insert: one for each row or column, over an old one, with another sheet as the source; undo, redo, save, reopen', async () => {
  const f = await open(await book());
  add(f, 'B1:D3', 'F1:F3');
  add(f, "'It''s'!B1:D3", 'A1:C1', 'column', 's2');
  const before = cells(f);
  assert.deepEqual(before, [[0, 5, [10, 20, -30]], [1, 5, [11, null, 31]], [2, 5, [0, 3, 0]]]);
  assert.deepEqual(cells(f, 's2'), [[0, 0, [10, 11, 0]], [0, 1, [20, null, 3]], [0, 2, [-30, 31, 0]]]);
  const over = add(f, 'B2:D2', 'F1', 'stacked');
  assert.deepEqual(views(f).map((s) => [s.r, s.type]), [[1, 'line'], [2, 'line'], [0, 'stacked']]);
  S.invertEdit(f.model, over);
  assert.deepEqual(cells(f), before);
  S.applyEdit(f.model, over);
  spark(f, { t: 'addChart', chart: 'line', range: rg(0, 0, 2, 3), place: place(5, 1, 9, 4) });
  const g = await save(f);
  assert.deepEqual([views(g), views(g, 's2')], [views(f), views(f, 's2')]);
  assert.equal(S.drawViews(g.model, 's1').length, 1, 'a chart of the same save');
  assert.match(await sheetXml(g.bytes), /<drawing [^>]*\/><extLst><ext /);
  // A second save adds to the same list; the result is the same as in the editor.
  add(g, 'B3:D3', 'G3', 'column');
  run(g, { kind: 'setCells', sheetId: 's1', cells: [[2, 1, '7']] });
  const h = await save(g);
  assert.deepEqual(views(h), views(g));
  assert.equal((await sheetXml(h.bytes)).match(/<ext /g).length, 1);
});

test('clear: only the selected cells; an empty group, extension and list go; other extensions stay', async () => {
  const f = await open(await withExt(`<extLst>${FILE_GROUPS}${OTHER}</extLst>`));
  const clear = spark(f, { t: 'clearSparks', range: rg(0, 5, 0, 6) });
  assert.deepEqual(cells(f).map(([r, c]) => [r, c]), [[1, 5]]);
  S.invertEdit(f.model, clear);
  assert.equal(views(f).length, 3);
  S.applyEdit(f.model, clear);
  const g = await save(f);
  assert.deepEqual(cells(g), cells(f));
  const xml = await sheetXml(g.bytes);
  assert.equal(xml.match(/<s:sparklineGroup /g).length, 1);
  assert.ok(xml.includes(OTHER));
  assert.ok(xml.includes('<s:sparklineGroup manualMax="50" type="column"'), 'the settings of the group are kept as they are');
  spark(g, { t: 'clearSparks', range: rg(0, 0, 9, 9) });
  const h = await save(g);
  assert.deepEqual(views(h), []);
  assert.match(await sheetXml(h.bytes), new RegExp(`<extLst>${OTHER.replace(/[{}/]/g, '\\$&')}</extLst>`));
  add(h, 'B1:D1', 'F1');
  assert.match(await sheetXml((await save(h)).bytes), /<extLst><ext [^>]*05C60535.*<\/ext><ext uri="\{A8765BA9/, 'before the extensions that follow in Excel');
  // Nothing else in the list: the list goes.
  const k = await open(await withExt(`<extLst>${FILE_GROUPS}</extLst>`));
  spark(k, { t: 'clearSparks', range: rg(0, 0, 9, 9) });
  assert.ok(!(await sheetXml((await save(k)).bytes)).includes('extLst'));
});

test('what cannot be done is refused with a reason', async () => {
  const f = await open(await book((wb) => wb.getWorksheet('Two').mergeCells('A1:B2')));
  const op = (data, at) => ({ t: 'addSparks', spark: 'line', data, at });
  assert.match(refused(f, op('nothing', 'F1')), /numbers as a range/);
  assert.match(refused(f, op('B1:D1', 'Two!F1')), /of this sheet/);
  assert.match(refused(f, op('B1:D3', 'F1:G2')), /one row or one column/);
  assert.match(refused(f, op('B1:D3', 'F1:F2')), /as many as the rows or the columns/);
  assert.match(refused(f, op('B1:D3', 'F1')), /One sparkline needs/);
  assert.match(refused(f, op('B1:B5000', 'F1:F5000')), /at most 2,000/);
  assert.match(refused(f, op("'It''s'!B1:D1", 'A1'), 's2'), /merged/);
  assert.match(refused(f, { t: 'clearSparks', range: rg(0, 0) }), /no sparklines/);
  // Sparklines are not moved yet: changes that move cells are refused, also for new ones.
  const insert = { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 };
  assert.ok(S.planEdit(f.model, insert).after);
  add(f, 'B1:D1', 'F1');
  assert.match(S.planEdit(f.model, insert).blocked[0].message, /has sparklines/);
  const g = await save(f);
  assert.match(S.planEdit(g.model, insert).blocked[0].message, /has sparklines/);
  // Not read = not changed.
  const model = new S.WorkbookModel(await S.loadWorkbook(f.bytes));
  model.setLoadedDrawings(await S.loadDrawings(f.bytes));
  assert.match(S.planEdit(model, { kind: 'drawing', sheetId: 's1', op: op('B1:D1', 'F1') }).blocked[0].message, /cannot read/);
});

test('the save check catches a change outside the sparklines and a wrong sparkline', async () => {
  const f = await open(await withExt(`<extLst>${FILE_GROUPS}${OTHER}</extLst>`));
  add(f, 'B1:D1', 'H1');
  const { bytes } = await S.buildXlsx(f.bytes, f.ops);
  const xml = await sheetXml(bytes);
  for (const [from, to] of [['q:keep a="1"', 'q:keep a="2"'], ['<xm:sqref>H1<', '<xm:sqref>H2<'], ['<v>20</v>', '<v>21</v>']]) {
    assert.ok(xml.includes(from), from);
    const bad = (await S.writeZip(S.parseZip(bytes), new Map([['xl/worksheets/sheet1.xml', [Buffer.from(xml.replace(from, to))]]]))).bytes;
    await assert.rejects(S.verifyXlsx(f.bytes, bad, f.ops, [], { deep: false }), /V[1-3]/);
  }
});

test('a file with only sparklines can be edited without a question', () => {
  assert.deepEqual(S.staleFeatures(['Charts', 'Sparklines']), ['Charts']);
  assert.deepEqual(S.staleFeatures(['Sparklines']), []);
});
