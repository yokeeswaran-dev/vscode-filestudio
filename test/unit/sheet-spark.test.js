// Sparklines (src/renderers/sheet-spark.ts): reading, the numbers the grid draws, insert and clear with undo / redo, saved
// and opened again, what else is in the extension list, refusals and the save check.
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const S = require('../.out/sheet.js');
const { inTime, timeOf, workOf } = require('../in-time');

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
  // Sparklines that were not read cannot follow moved cells.
  add(f, 'B1:D1', 'F1');
  const g = await save(f);
  const insert = { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 };
  const unread = new S.WorkbookModel(await S.loadWorkbook(g.bytes));
  unread.structureFacts = g.model.structureFacts;
  assert.match(S.planEdit(unread, insert).blocked[0].message, /has sparklines/);
  // Not read = not changed.
  const model = new S.WorkbookModel(await S.loadWorkbook(f.bytes));
  model.setLoadedDrawings(await S.loadDrawings(f.bytes));
  assert.match(S.planEdit(model, { kind: 'drawing', sheetId: 's1', op: op('B1:D1', 'F1') }).blocked[0].message, /cannot read/);
});

// ----- sparklines follow changes of rows, columns, sheets and cut cells -----
// The expected places and ranges are what Excel 365 wrote for the same workbook and the same change. One difference: Excel
// also makes new sparklines in a row or column inserted between sparklines (it copies the format of the row above).

const sites = (f) => Object.fromEntries(f.model.sheetOrder().map((id, k) => [f.model.sheetNames()[k], f.model.sparksOf(id).flatMap((g) => g.items.map((p) => `${String.fromCharCode(65 + p.c)}${p.r + 1}=${p.f}`)).join(' ')]));
/** Data!F1:F6 over the rows and Data!A8:D8 over the columns of Data!A1:D6, Two!A1 over Data!A2:D2 and Two!A3 over its own cells. */
async function sparkBook() {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('Data').addRows(Array.from({ length: 6 }, (_, r) => [1, 2, 3, 4].map((c) => (6 - r) * 10 + c)));
  wb.addWorksheet('Two').addRow([null, null, 1]);
  const f = await open(new Uint8Array(await wb.xlsx.writeBuffer()));
  add(f, 'A1:D6', 'F1:F6');
  add(f, 'A1:D6', 'A8:D8', 'column');
  add(f, 'Data!A2:D2', 'A1', 'line', 's2');
  add(f, 'C1:C5', 'A3', 'line', 's2');
  return save(f);
}
const MOVES = [
  ['a row inserted above', { kind: 'insertRows', at: 0, count: 1 }, { Data: 'F2=Data!A2:D2 F3=Data!A3:D3 F4=Data!A4:D4 F5=Data!A5:D5 F6=Data!A6:D6 F7=Data!A7:D7 A9=Data!A2:A7 B9=Data!B2:B7 C9=Data!C2:C7 D9=Data!D2:D7', Two: 'A1=Data!A3:D3 A3=Two!C1:C5' }],
  ['a deleted row with a sparkline and the numbers of another', { kind: 'deleteRows', at: 1, count: 1 }, { Data: 'F1=Data!A1:D1 F2=Data!A2:D2 F3=Data!A3:D3 F4=Data!A4:D4 F5=Data!A5:D5 A7=Data!A1:A5 B7=Data!B1:B5 C7=Data!C1:C5 D7=Data!D1:D5', Two: 'A1= A3=Two!C1:C5' }],
  ['all numbers deleted', { kind: 'deleteRows', at: 0, count: 6 }, { Data: 'A2= B2= C2= D2=', Two: 'A1= A3=Two!C1:C5' }],
  ['a deleted column', { kind: 'deleteCols', at: 0, count: 1 }, { Data: 'E1=Data!A1:C1 E2=Data!A2:C2 E3=Data!A3:C3 E4=Data!A4:C4 E5=Data!A5:C5 E6=Data!A6:C6 A8=Data!A1:A6 B8=Data!B1:B6 C8=Data!C1:C6', Two: 'A1=Data!A2:C2 A3=Two!C1:C5' }],
  ['an inserted column', { kind: 'insertCols', at: 4, count: 2 }, { Data: 'H1=Data!A1:D1 H2=Data!A2:D2 H3=Data!A3:D3 H4=Data!A4:D4 H5=Data!A5:D5 H6=Data!A6:D6 A8=Data!A1:A6 B8=Data!B1:B6 C8=Data!C1:C6 D8=Data!D1:D6', Two: 'A1=Data!A2:D2 A3=Two!C1:C5' }],
  ['a renamed sheet', { kind: 'sheetRename', name: "It's new" }, { "It's new": "F1='It''s new'!A1:D1 F2='It''s new'!A2:D2 F3='It''s new'!A3:D3 F4='It''s new'!A4:D4 F5='It''s new'!A5:D5 F6='It''s new'!A6:D6 A8='It''s new'!A1:A6 B8='It''s new'!B1:B6 C8='It''s new'!C1:C6 D8='It''s new'!D1:D6", Two: "A1='It''s new'!A2:D2 A3=Two!C1:C5" }],
  ['a duplicated sheet', { kind: 'sheetDuplicate' }, {
    Data: 'F1=Data!A1:D1 F2=Data!A2:D2 F3=Data!A3:D3 F4=Data!A4:D4 F5=Data!A5:D5 F6=Data!A6:D6 A8=Data!A1:A6 B8=Data!B1:B6 C8=Data!C1:C6 D8=Data!D1:D6',
    'Data (2)': "F1='Data (2)'!A1:D1 F2='Data (2)'!A2:D2 F3='Data (2)'!A3:D3 F4='Data (2)'!A4:D4 F5='Data (2)'!A5:D5 F6='Data (2)'!A6:D6 A8='Data (2)'!A1:A6 B8='Data (2)'!B1:B6 C8='Data (2)'!C1:C6 D8='Data (2)'!D1:D6",
    Two: 'A1=Data!A2:D2 A3=Two!C1:C5',
  }],
  ['a sort moves no sparkline', { kind: 'sort', range: rg(0, 0, 5, 5), key: 0, desc: false, header: false }, { Data: 'F1=Data!A1:D1 F2=Data!A2:D2 F3=Data!A3:D3 F4=Data!A4:D4 F5=Data!A5:D5 F6=Data!A6:D6 A8=Data!A1:A6 B8=Data!B1:B6 C8=Data!C1:C6 D8=Data!D1:D6', Two: 'A1=Data!A2:D2 A3=Two!C1:C5' }],
  ['cut numbers', { kind: 'moveCells', from: rg(0, 0, 1, 3), r: 19, c: 0 }, { Data: 'F1=Data!A20:D20 F2=Data!A21:D21 F3=Data!A3:D3 F4=Data!A4:D4 F5=Data!A5:D5 F6=Data!A6:D6 A8=Data!A1:A6 B8=Data!B1:B6 C8=Data!C1:C6 D8=Data!D1:D6', Two: 'A1=Data!A21:D21 A3=Two!C1:C5' }],
  ['cut sparklines', { kind: 'moveCells', from: rg(0, 5, 1, 5), r: 2, c: 7 }, { Data: 'H3=Data!A1:D1 H4=Data!A2:D2 F3=Data!A3:D3 F4=Data!A4:D4 F5=Data!A5:D5 F6=Data!A6:D6 A8=Data!A1:A6 B8=Data!B1:B6 C8=Data!C1:C6 D8=Data!D1:D6', Two: 'A1=Data!A2:D2 A3=Two!C1:C5' }],
  ['cells pasted over sparklines', { kind: 'moveCells', from: rg(0, 0, 1, 0), r: 4, c: 5 }, { Data: 'F1=Data!A1:D1 F2=Data!A2:D2 F3=Data!A3:D3 F4=Data!A4:D4 A8=Data!A1:A6 B8=Data!B1:B6 C8=Data!C1:C6 D8=Data!D1:D6', Two: 'A1=Data!A2:D2 A3=Two!C1:C5' }],
];
for (const [name, intent, want] of MOVES) {
  test(`sparklines follow as in Excel: ${name}; saved and opened again, undo, redo`, async () => {
    const f = await sparkBook();
    const was = sites(f);
    const plan = S.planEdit(f.model, { sheetId: 's1', ...intent });
    assert.ok(plan.after, JSON.stringify(plan));
    S.applyEdit(f.model, plan);
    assert.deepEqual(sites(f), want);
    S.invertEdit(f.model, plan);
    assert.deepEqual(sites(f), was);
    S.applyEdit(f.model, plan);
    assert.deepEqual(sites(f), want);
    f.ops.push(...plan.after.ops);
    assert.deepEqual(sites(await save(f)), want);
  });
}

test('several changes with sparklines in one save: each follows the places of its own time', async () => {
  const f = await sparkBook();
  run(f, { kind: 'insertRows', sheetId: 's1', at: 0, count: 2 });
  add(f, 'A3:D3', 'H3');
  run(f, { kind: 'sheetRename', sheetId: 's1', name: 'New' });
  run(f, { kind: 'moveCells', sheetId: 's1', from: rg(2, 0, 2, 3), r: 29, c: 0 });
  spark(f, { t: 'clearSparks', range: rg(0, 0) }, 's2');
  run(f, { kind: 'deleteCols', sheetId: 's1', at: 0, count: 1 });
  run(f, { kind: 'sheetDuplicate', sheetId: 's2' });
  const want = sites(f);
  assert.match(want.New, /E3=New!A30:C30 .*A10=New!A3:A8 .*G3=New!A30:C30$/);
  assert.equal(want['Two (2)'], "A3='Two (2)'!C1:C5");
  const g = await save(f);
  assert.deepEqual(sites(g), want);
  assert.deepEqual(views(g), views(f));
});

test('sparklines that cannot follow: refused with the reason, and the rest of the extension list stays', async () => {
  const f = await sparkBook();
  const why = (intent, x = f) => S.planEdit(x.model, { sheetId: 's1', ...intent }).blocked?.[0]?.message ?? '';
  assert.match(why({ kind: 'sheetDelete' }), /“Data” is used by sparklines/);
  assert.match(why({ kind: 'moveCells', from: rg(0, 0, 0, 3), r: 4, c: 0 }), /used by sparklines/);
  add(f, 'A1:D1', 'F1048576');
  assert.match(why({ kind: 'insertRows', at: 0, count: 1 }), /past|end of the sheet/);
  // Two! is not used by another sheet: it can go.
  assert.ok(S.planEdit(f.model, { kind: 'sheetDelete', sheetId: 's2' }).after);
  // Another extension on the sheet whose cells move still blocks; on another sheet it stays as it is.
  const g = await open(await withExt(`<extLst>${FILE_GROUPS}${OTHER}</extLst>`));
  assert.match(why({ kind: 'insertRows', at: 0, count: 1 }, g), /extension/);
  run(g, { kind: 'sheetRename', sheetId: 's1', name: 'N' });
  const xml = await sheetXml((await save(g)).bytes);
  assert.ok(xml.includes(OTHER));
  assert.match(xml, /<m:f>N!/);
  assert.doesNotMatch(xml, /It''s/);
  // A form FileStudio does not know: nothing that moves cells.
  const item = ITEM("'It''s'!B1:D1", 'F1');
  for (const odd of [item.replace('F1', 'F1 F2'), item.replace('</s:sparkline>', '<s:other/></s:sparkline>'), `<mc:AlternateContent xmlns:mc="urn:mc">${item}</mc:AlternateContent>`]) {
    const h = await open(await withExt(`<extLst>${GROUPS(`<s:sparklineGroup><s:sparklines>${odd}</s:sparklines></s:sparklineGroup>`)}</extLst>`));
    assert.match(why({ kind: 'insertRows', at: 0, count: 1 }, h), /has sparklines/, odd);
    await assert.rejects(S.buildXlsx(h.bytes, [{ kind: 'insertRows', sheet: 1, at: 0, count: 1 }]), /sparklines FileStudio cannot read/);
  }
});

test('the save check catches a sparkline that did not follow', async () => {
  const f = await sparkBook();
  const ops = [{ kind: 'insertRows', sheet: 1, at: 0, count: 1 }];
  const { bytes } = await S.buildXlsx(f.bytes, ops);
  await S.verifyXlsx(f.bytes, bytes, ops, [], { deep: false });
  for (const [n, from, to] of [[1, '<xm:sqref>F2<', '<xm:sqref>F1<'], [1, 'Data!A2:D2', 'Data!A1:D1'], [2, 'Data!A3:D3', 'Data!A2:D2'], [1, 'type="column"', 'type="stacked"']]) {
    const xml = await sheetXml(bytes, n);
    assert.ok(xml.includes(from), from);
    const bad = (await S.writeZip(S.parseZip(bytes), new Map([[`xl/worksheets/sheet${n}.xml`, [Buffer.from(xml.replace(from, to))]]]))).bytes;
    await assert.rejects(S.verifyXlsx(f.bytes, bad, ops, [], { deep: false }), /sparklines are not the expected/);
  }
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

const group = (f, at, more = '') => `<s:sparklineGroup${more}><s:sparklines>${ITEM(f, at)}</s:sparklines></s:sparklineGroup>`;
const B1D1 = "'It''s'!B1:D1";

test('odd extension lists: what is read is what a save changes, so an insert and a clear can be saved', async () => {
  const empty = '<s:sparklineGroup><s:sparklines/></s:sparklineGroup>';
  const none = GROUPS('');
  const lists = {
    'an empty list': '<extLst/>',
    'an empty group list': `<extLst>${none.replace('></s:sparklineGroups>', '/>')}</extLst>`,
    'an empty group': `<extLst>${GROUPS(empty + group(B1D1, 'F1'))}</extLst>`,
    'a group without sparklines': `<extLst>${GROUPS(`<s:sparklineGroup/>${group(B1D1, 'F1')}`)}</extLst>`,
    'a cell that cannot be read': `<extLst>${GROUPS(group(B1D1, '#REF!') + group(B1D1, 'F1'))}</extLst>`,
    'two extensions': `<extLst>${GROUPS(group(B1D1, 'F1'))}${GROUPS(group(B1D1, 'F2'))}</extLst>`,
    'a wrapped extension': `<extLst><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14">${GROUPS(group(B1D1, 'F1'))}</mc:Choice></mc:AlternateContent></extLst>`,
    'another extension with such groups': `<extLst>${GROUPS(group(B1D1, 'F1')).replace('05C60535', '05C60536')}</extLst>`,
  };
  for (const [label, list] of Object.entries(lists)) {
    const f = await open(await withExt(list));
    add(f, 'B2:D2', 'H1');
    const g = await save(f);
    assert.deepEqual(views(g), views(f), label);
    const xml = await sheetXml(g.bytes);
    assert.match(xml, /<(\w+):sparklineGroups [^>]*>(?:(?!<\/\1:sparklineGroups>).)*<xm:sqref>H1<\/xm:sqref>.*<\/\1:sparklineGroups><\/ext>.*<\/extLst><\/worksheet>/, label);
    spark(g, { t: 'clearSparks', range: rg(0, 0, 99, 99) });
    assert.deepEqual(views(await save(g)), [], label);
  }
});

test('a sheet whose drawing cannot be changed: sparklines are refused with a reason, no error', async () => {
  const RED = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==';
  const zip = await JSZip.loadAsync(await book((wb) => wb.worksheets.forEach((ws) => ws.addImage(wb.addImage({ base64: RED, extension: 'png' }), 'A1:B2'))));
  const rels = 'xl/worksheets/_rels/sheet2.xml.rels';
  zip.file(rels, (await zip.file(rels).async('string')).replace('drawing2', 'drawing1'));
  const f = await open(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
  assert.match(refused(f, { t: 'addSparks', spark: 'line', data: 'B1:D1', at: 'F1' }), /cannot read the pictures and charts/);
});

test('a big sheet with a sparkline in each of its 30,000 rows: fast, the first ones are drawn, a long range does not stop the others', async () => {
  const N = 30_000;
  const list = Array.from({ length: N }, (_, r) => ITEM(`'It''s'!A${r + 1}:C${r + 1}`, `F${r + 1}`)).join('');
  const all = group("'It''s'!A1:A30000", 'G1') + group("'It''s'!A:A", 'G2');
  const zip = await JSZip.loadAsync(await withExt(`<extLst>${GROUPS(`${all}<s:sparklineGroup><s:sparklines>${list}</s:sparklines></s:sparklineGroup>`)}</extLst>`));
  const name = 'xl/worksheets/sheet1.xml';
  const rows = Array.from({ length: N }, (_, r) => `<row r="${r + 1}">${['A', 'B', 'C'].map((c, k) => `<c r="${c}${r + 1}"><v>${r + k}</v></c>`).join('')}</row>`).join('');
  zip.file(name, (await zip.file(name).async('string')).replace(/<sheetData>.*<\/sheetData>/s, `<sheetData>${rows}</sheetData>`));
  const bytes = new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  const was = S.lazyTuning.sheetBytes;
  S.lazyTuning.sheetBytes = 1000;
  try {
    const wb = await S.loadWorkbookLazy(bytes);
    assert.equal(S.lazySheetCount(wb), 1);
    const model = new S.WorkbookModel(wb);
    model.setLoadedDrawings({ ...(await S.loadDrawings(bytes)), sparks: await S.loadSparks(bytes) });
    const groups = model.sparksOf('s1');
    const work = await workOf(() => S.sparkRows(model, groups));
    assert.ok(work < 1500, `${Math.round(work)} ms to find the rows`);
    for (const [id, ranges] of S.sparkRows(model, groups)) await model.ensureRows(id, ranges);
    const drawn = S.sparkViews(model, 's1');
    assert.ok(drawn.length >= 5000, `${drawn.length} drawn`);
    assert.deepEqual([drawn[0].r, drawn[0].c, drawn[0].v], [0, 5, [0, 1, 2]]);
  } finally {
    S.lazyTuning.sheetBytes = was;
  }
});

test('loading rows of a big sheet does not read its sparklines again: 40,000 of them cost no time', async () => {
  const N = 40_000;
  const list = Array.from({ length: N }, (_, r) => ITEM(`'It''s'!A${r + 1}:C${r + 1}`, `F${r + 1}`)).join('');
  const zip = await JSZip.loadAsync(await withExt(`<extLst>${GROUPS(`<s:sparklineGroup><s:sparklines>${list}</s:sparklines></s:sparklineGroup>`)}</extLst>`));
  const name = 'xl/worksheets/sheet1.xml';
  const rows = Array.from({ length: N }, (_, r) => `<row r="${r + 1}"><c r="A${r + 1}"><v>${r}</v></c></row>`).join('');
  zip.file(name, (await zip.file(name).async('string')).replace(/<sheetData>.*<\/sheetData>/s, `<sheetData>${rows}</sheetData>`));
  const was = S.lazyTuning.sheetBytes;
  S.lazyTuning.sheetBytes = 1000;
  try {
    const model = new S.WorkbookModel(await S.loadWorkbookLazy(new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }))));
    let at = 0;
    await inTime(() => timeOf(() => model.ensureRows('s1', [{ r0: at, r1: (at += 1000) - 1 }])), 1500, '10 pieces of rows');
    assert.equal(model.getRows(0, 999, 1000).rows[0].cells[0].v, 999);
  } finally {
    S.lazyTuning.sheetBytes = was;
  }
});
test('cells pasted over one end of the numbers: the range of a sparkline stays (Excel; the one of a formula gets shorter)', async () => {
  const f = await sparkBook();
  run(f, { kind: 'setCells', sheetId: 's2', cells: [[9, 9, '=SUM(Data!A1:A6)']] });
  add(f, 'Data!A1:A6', 'F1', 'line', 's2');
  run(f, { kind: 'moveCells', sheetId: 's1', from: rg(9, 9, 11, 9), r: 4, c: 0 });
  const two = (x) => sites(x).Two.split(' ').at(-1);
  assert.equal(two(f), 'F1=Data!A1:A6');
  assert.match(f.model.getRows(1, 9, 10, 9, 10).rows[0].cells[0].f, /^=?SUM\(Data!A1:A4\)$/);
  assert.equal(two(await save(f)), 'F1=Data!A1:A6');
});

test('a name that a sparkline uses is not renamed or deleted; its cells can change; other names can do all', async () => {
  const zip = await JSZip.loadAsync(await withExt(`<extLst>${GROUPS(group('Vals', 'F1') + group(B1D1, 'F2').replace('<s:sparklines>', '<m:f>Days</m:f><s:sparklines>'))}</extLst>`, await book((wb) => {
    for (const name of ['Vals', 'Days', 'Free']) wb.definedNames.add("'It''s'!$B$1:$D$1", name);
  })));
  const f = await open(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
  const at = (name) => f.model.nameList().find((n) => n.name === name).at;
  const plan = (name, rule) => S.planEdit(f.model, { kind: 'name', sheetId: 's1', at: at(name), rule });
  const cellsOf = "='It''s'!$B$2:$D$2";
  for (const name of ['Vals', 'Days']) {
    assert.match(plan(name, null).blocked?.[0].message ?? '', /sparkline/, name);
    assert.match(plan(name, { name: 'New', refersTo: cellsOf }).blocked?.[0].message ?? '', /sparkline/, name);
  }
  run(f, { kind: 'name', sheetId: 's1', at: at('Vals'), rule: { name: 'Vals', refersTo: cellsOf } });
  assert.deepEqual(cells(f)[0], [0, 5, [11, 0, 31]]);
  run(f, { kind: 'name', sheetId: 's1', at: at('Free'), rule: { name: 'Other', refersTo: cellsOf } });
  run(f, { kind: 'name', sheetId: 's1', at: at('Other'), rule: null });
  const g = await save(f);
  assert.deepEqual(views(g), views(f));
  assert.deepEqual(g.model.nameList().map((n) => n.name).sort(), ['Days', 'Vals']);
});
