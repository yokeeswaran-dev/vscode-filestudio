// Pictures and charts of a worksheet (src/renderers/sheet-draw.ts): reading, live chart data, every edit with undo / redo,
// the save (only the parts it may touch change) and reading the saved file again. Run with `npm test`.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');
const ExcelJS = require('exceljs');

const S = require('../.out/sheet.js');

const OBJECTS = new Uint8Array(fs.readFileSync(path.join(__dirname, '..', 'samples', 'xlsx-save', 'objects.xlsx')));
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const place = (r0, c0, r1, c1) => ({ from: { r: r0, c: c0, dx: 4, dy: 2 }, to: { r: r1, c: c1, dx: 10.5, dy: 6 }, x: 100, y: 50, w: 300, h: 200 });

async function open(bytes, facts = true) {
  const model = new S.WorkbookModel(await S.loadWorkbook(bytes));
  model.setLoadedDrawings(await S.loadDrawings(bytes));
  if (facts) model.structureFacts = await S.scanStructureFacts(bytes, await S.detectLossyFeatures(bytes));
  return { bytes, model, ops: [] };
}

/** Plans and applies an edit; answers the edit. */
function run(f, intent) {
  const plan = S.planEdit(f.model, intent);
  assert.ok(plan.after, JSON.stringify(plan));
  S.applyEdit(f.model, plan);
  f.ops.push(...plan.after.ops);
  return plan;
}
const draw = (f, op, sheetId = 's1') => run(f, { kind: 'drawing', sheetId, op });
const blocked = (f, intent) => S.planEdit(f.model, intent).blocked?.[0]?.message ?? '';

async function save(f) {
  const { bytes } = await S.buildAndVerifyXlsx(f.bytes, structuredClone(f.ops), [], { deep: true });
  await checkNamespaces(bytes);
  return open(bytes);
}
const views = (f, id = 's1') => S.drawViews(f.model, id);
/** What the user sees of the drawing: no session keys, no picture ids. */
const seen = (f, id = 's1') => views(f, id).map(({ key, src, ...v }) => v);

/** A new workbook with a table of 3 series and 4 months. */
async function table() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('My data');
  ws.addRows([['', 'North', 'South', 'West'], ['Jan', 10, 20, 30], ['Feb', 11, 21, 31], ['Mar', 12, null, 32], ['Apr', 13, 23, 33]]);
  ws.getColumn(2).numFmt = '0.0';
  wb.addWorksheet('Other').addRows([[1, 2], [3, 4]]);
  return open(new Uint8Array(await wb.xlsx.writeBuffer()));
}
const range = { r0: 0, c0: 0, r1: 4, c1: 3 };
/** The parts the edits wrote name the real namespaces (Excel refuses the file otherwise). */
async function checkNamespaces(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  for (const name of Object.keys(zip.files).filter((n) => /worksheets\/sheet|drawing|chart/.test(n) && !/(\/|\.vml)$/.test(n))) {
    for (const [, uri] of (await zip.file(name).async('string')).matchAll(/xmlns(?::\w+)?="([^"]*)"/g)) assert.match(uri, /^http:\/\/schemas\./, name);
  }
}
const names = async (bytes) => Object.keys((await JSZip.loadAsync(bytes)).files).filter((n) => /drawing|chart|media/.test(n) && !n.endsWith('/'));

test('the charts and pictures of a file are read, with their place, description and data', async () => {
  const f = await open(OBJECTS);
  const [pic, chart] = views(f);
  assert.equal(pic.kind, 'picture');
  assert.equal(pic.alt, 'Badge');
  assert.deepEqual([pic.from, pic.to], [{ r: 1, c: 5, dx: 0, dy: 0 }, { r: 5, c: 6, dx: 0, dy: 0 }]);
  assert.equal(chart.kind, 'chart');
  assert.equal(chart.name, 'Chart 2');
  assert.ok(chart.chart.data.length && chart.chart.data[0].values.length);
  assert.match(await S.pictureUri(OBJECTS, f.model.drawingsOf('s1')[0].picture), /^data:image\/png;base64,iVBOR/);
});

test('a chart follows the cells: edit, undo, a hidden row, a name; without the cells it keeps the stored values', async () => {
  const f = await table();
  draw(f, { t: 'addChart', chart: 'column', range, place: place(6, 0, 20, 6) }, 's1');
  const values = () => views(f)[0].chart.data.map((s) => [s.key, ...s.values.map((v) => v.y)]);
  assert.deepEqual(values(), [['North', 10, 11, 12, 13], ['South', 20, 21, null, 23], ['West', 30, 31, 32, 33]]);
  assert.equal(views(f)[0].chart.valueFormat, '0.0');
  const edit = run(f, { kind: 'setCells', sheetId: 's1', cells: [[1, 1, '99'], [0, 1, 'East']] });
  assert.deepEqual(values()[0], ['East', 99, 11, 12, 13]);
  S.invertEdit(f.model, edit);
  assert.deepEqual(values()[0], ['North', 10, 11, 12, 13]);
  run(f, { kind: 'hideLines', sheetId: 's1', axis: 'row', lines: [[2, 2]], hidden: true });
  assert.deepEqual(values()[0], ['North', 10, 12, 13]);
  assert.deepEqual(Object.values(views(f)[0].chart.data[0].xlabels), ['Jan', 'Mar', 'Apr']);
});

test('insert a picture: undo, redo, save, reopen; only the parts of the drawing change', async () => {
  const f = await table();
  const edit = draw(f, { t: 'addPicture', mime: 'image/png', data: PNG, name: 'Logo & more', place: place(1, 5, 6, 8) });
  assert.equal(edit.label, 'Insert picture');
  const first = seen(f);
  assert.equal(first[0].alt, 'Logo & more');
  assert.equal(f.model.sheetMeta('s1').colCount, 9);
  S.invertEdit(f.model, edit);
  assert.deepEqual(views(f), []);
  assert.equal(f.model.sheetMeta('s1').colCount, 4);
  S.applyEdit(f.model, edit);
  assert.deepEqual(seen(f), first);
  const g = await save(f);
  assert.deepEqual(seen(g), first);
  assert.deepEqual(await names(g.bytes), ['xl/drawings/drawing1.xml', 'xl/worksheets/_rels/sheet1.xml.rels', 'xl/media/image1.png', 'xl/drawings/_rels/drawing1.xml.rels'].filter((n) => /drawing|media/.test(n)));
  const uri = await S.pictureUri(g.bytes, g.model.drawingsOf('s1')[0].picture);
  assert.equal(uri, `data:image/png;base64,${PNG}`);
});

test('move, resize, describe and delete the objects of a file; what is not touched keeps its bytes', async () => {
  const f = await open(OBJECTS);
  const [pic, chart] = views(f);
  const steps = [
    { t: 'place', key: pic.key, place: place(3, 2, 9, 4) },
    { t: 'alt', key: pic.key, text: 'A "new" <badge>' },
    { t: 'place', key: chart.key, place: place(12, 1, 25, 9) },
    { t: 'delete', key: pic.key },
  ];
  const states = [seen(f)];
  const edits = steps.map((op) => {
    const e = draw(f, op);
    states.push(seen(f));
    return e;
  });
  for (let i = edits.length - 1; i >= 0; i--) {
    S.invertEdit(f.model, edits[i]);
    assert.deepEqual(seen(f), states[i]);
  }
  f.ops = [];
  for (const [i, e] of edits.entries()) {
    S.applyEdit(f.model, e);
    f.ops.push(...e.after.ops);
    const g = await save(f);
    assert.deepEqual(seen(g), states[i + 1], `after ${i}`);
  }
  const g = await save(f);
  assert.ok(!(await names(g.bytes)).includes('xl/media/image1.png'), 'the picture nothing uses is gone');
  assert.ok((await names(g.bytes)).includes('xl/charts/chart1.xml'));
  assert.deepEqual(S.planEdit(f.model, { kind: 'drawing', sheetId: 's1', op: { t: 'place', key: chart.key, place: place(12, 1, 25, 9) } }), { noop: true });
});

test('every type of chart can be inserted and turned into every other type', async () => {
  for (const type of S.CHART_TYPES) {
    const f = await table();
    draw(f, { t: 'addChart', chart: type, range, place: place(6, 0, 20, 6) });
    const g = await save(f);
    assert.deepEqual(seen(g), seen(f), type);
    const [v] = views(g);
    assert.deepEqual([v.type, v.range, v.legend, v.title], [type, "'My data'!A1:D5", 'b', ''], type);
    const data = JSON.stringify(v.chart.data);
    for (const next of S.CHART_TYPES) {
      if (next === type) continue;
      const h = await open(g.bytes);
      const edit = draw(h, { t: 'chart', key: views(h)[0].key, chart: next });
      const after = views(h)[0];
      assert.equal(after.type, next, `${type} > ${next}`);
      assert.equal(after.range, v.range);
      if (type !== 'scatter' && next !== 'scatter') assert.equal(JSON.stringify(after.chart.data), data, `${type} > ${next}`);
      assert.deepEqual(seen(await save(h)), seen(h), `${type} > ${next}`);
      S.invertEdit(h.model, edit);
      assert.equal(views(h)[0].type, type);
    }
  }
});

test('title, legend and data range of a chart', async () => {
  const f = await table();
  draw(f, { t: 'addChart', chart: 'line', range: { r0: 0, c0: 0, r1: 4, c1: 1 }, place: place(6, 0, 20, 6) });
  const key = views(f)[0].key;
  assert.deepEqual([views(f)[0].title, views(f)[0].legend], ['North', 'none']);
  const change = (op) => {
    draw(f, { t: 'chart', key, ...op });
    return views(f)[0];
  };
  assert.equal(change({ title: 'Sales & <more>\nin 2026' }).title, 'Sales & <more>\nin 2026');
  assert.equal(change({ legend: 'r' }).legend, 'r');
  assert.equal(change({ legend: 't' }).legend, 't');
  assert.deepEqual(change({ range: 'A1:C4' }).chart.data.map((s) => [s.key, ...s.values.map((v) => v.y)]), [['North', 10, 11, 12], ['South', 20, 21, null]]);
  assert.equal(views(f)[0].range, "'My data'!A1:C4");
  // More columns than rows: the rows are the series, as in Excel.
  assert.deepEqual(change({ range: 'A1:D3' }).chart.data.map((s) => s.key), ['Jan', 'Feb']);
  assert.deepEqual(seen(await save(f)), seen(f));
  assert.equal(change({ range: 'Other!$A$1:$B$2', chart: 'pie' }).range, 'Other!A1:B2');
  const last = change({ title: '', legend: 'none' });
  assert.deepEqual([last.title, last.legend, last.chart.title], ['', 'none', undefined]);
  assert.deepEqual(seen(await save(f)), seen(f));
  assert.match(blocked(f, { kind: 'drawing', sheetId: 's1', op: { t: 'chart', key, range: 'nothing here' } }), /Type the data range as cells/);
  assert.match(blocked(f, { kind: 'drawing', sheetId: 's1', op: { t: 'chart', key, range: 'Z1:Z9' } }), /no numbers/);
});

test('series in rows, numbers without headers, dates as categories, a whole column', async () => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('S');
  ws.addRows([['', 'Q1', 'Q2', 'Q3'], ['A', 1, 2, 3], ['B', 4, 5, 6]]);
  ws.getCell('F1').value = 7;
  ws.getCell('F2').value = 8;
  ws.getCell('H1').value = new Date(Date.UTC(2026, 0, 1));
  ws.getCell('H2').value = new Date(Date.UTC(2026, 1, 1));
  ws.getCell('H1').numFmt = ws.getCell('H2').numFmt = 'mmm yyyy';
  ws.getCell('I1').value = 5;
  ws.getCell('I2').value = 6;
  const f = await open(new Uint8Array(await wb.xlsx.writeBuffer()));
  const add = (rg) => {
    draw(f, { t: 'addChart', chart: 'column', range: rg, place: place(5, 0, 9, 4) });
    const d = views(f).at(-1).chart.data;
    return [d.map((s) => [s.key, ...s.values.map((v) => v.y)]), Object.values(d[0].xlabels)];
  };
  assert.deepEqual(add({ r0: 0, c0: 0, r1: 2, c1: 3 }), [[['A', 1, 2, 3], ['B', 4, 5, 6]], ['Q1', 'Q2', 'Q3']]);
  assert.deepEqual(add({ r0: 0, c0: 5, r1: 1, c1: 5 }), [[['', 7, 8]], ['1', '2']]);
  assert.deepEqual(add({ r0: 0, c0: 7, r1: 1, c1: 8 }), [[['', 5, 6]], ['Jan 2026', 'Feb 2026']]);
  assert.deepEqual(add({ r0: 0, c0: 5, r1: 1048575, c1: 5 })[0][0].slice(0, 3), ['', 7, 8]);
  assert.deepEqual(seen(await save(f)), seen(f));
});

test('a chart written by another program (no prefix, no caches) is shown and edited', async () => {
  const f = await table();
  draw(f, { t: 'addChart', chart: 'bar', range, place: place(6, 0, 20, 6) });
  const zip = await JSZip.loadAsync((await save(f)).bytes);
  let xml = await zip.file('xl/charts/chart1.xml').async('string');
  xml = xml.replace(/<c:(str|num)Cache>.*?<\/c:\1Cache>/g, '').replace(/xmlns:c=/, 'xmlns=').replace(/(<\/?)c:/g, '$1');
  zip.file('xl/charts/chart1.xml', xml);
  const g = await open(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
  assert.deepEqual(views(g)[0].chart.data.map((s) => s.values.map((v) => v.y)), [[10, 11, 12, 13], [20, 21, null, 23], [30, 31, 32, 33]]);
  const key = views(g)[0].key;
  draw(g, { t: 'chart', key, chart: 'area', title: 'New', legend: 'r', range: 'A1:C5' });
  const h = await save(g);
  assert.deepEqual(seen(h), seen(g));
  assert.deepEqual([views(h)[0].type, views(h)[0].title, views(h)[0].legend], ['area', 'New', 'r']);
});

test('what cannot be done is refused with a reason', async () => {
  const f = await table();
  assert.match(blocked(f, { kind: 'drawing', sheetId: 's1', op: { t: 'addPicture', mime: 'image/png', data: Buffer.from('<svg/>').toString('base64'), name: '', place: place(0, 0, 1, 1) } }), /not a PNG/);
  assert.match(blocked(f, { kind: 'drawing', sheetId: 's1', op: { t: 'addChart', chart: 'line', range: { r0: 9, c0: 9, r1: 12, c1: 12 }, place: place(0, 0, 1, 1) } }), /no numbers/);
  assert.match(blocked(f, { kind: 'drawing', sheetId: 's1', op: { t: 'delete', key: 'x' } }), /no longer/);
  // A drawing that was not read is never edited.
  const model = new S.WorkbookModel(await S.loadWorkbook(OBJECTS));
  assert.match(S.planEdit(model, { kind: 'drawing', sheetId: 's1', op: { t: 'delete', key: 's1-0' } }).blocked[0].message, /cannot read/);
  const wb = new ExcelJS.Workbook();
  await wb.addWorksheet('P').protect('x', { spinCount: 1 });
  assert.match(blocked(await open(new Uint8Array(await wb.xlsx.writeBuffer())), { kind: 'drawing', sheetId: 's1', op: { t: 'addPicture', mime: 'image/png', data: PNG, name: '', place: place(0, 0, 1, 1) } }), /protected/);
});

test('a picture moves with inserted rows, together with cell edits before and after; undo brings it back', async () => {
  const f = await table();
  draw(f, { t: 'addPicture', mime: 'image/png', data: PNG, name: '', place: place(6, 1, 9, 4) });
  run(f, { kind: 'setCells', sheetId: 's1', cells: [[1, 1, '5']] });
  const before = seen(f);
  const insert = run(f, { kind: 'insertRows', sheetId: 's1', at: 2, count: 3 });
  assert.deepEqual([views(f)[0].from.r, views(f)[0].to.r], [9, 12]);
  draw(f, { t: 'alt', key: views(f)[0].key, text: 'moved' });
  run(f, { kind: 'setCells', sheetId: 's1', cells: [[3, 0, 'new']] });
  const g = await save(f);
  assert.deepEqual(seen(g), seen(f));
  assert.equal(g.model.cellState('s1', 3, 0).value.v, 'new');
  const h = await table();
  draw(h, { t: 'addPicture', mime: 'image/png', data: PNG, name: '', place: place(6, 1, 9, 4) });
  const again = run(h, { kind: 'insertRows', sheetId: 's1', at: 2, count: 3 });
  S.invertEdit(h.model, again);
  assert.deepEqual(seen(h), before);
  assert.ok(insert);
});

test('a picture on a new sheet; a sheet with a picture is deleted with its parts', async () => {
  const f = await table();
  run(f, { kind: 'sheetAdd', index: 2 });
  const id = f.model.sheetIdAt(2);
  draw(f, { t: 'addPicture', mime: 'image/png', data: PNG, name: 'a', place: place(1, 1, 4, 4) }, id);
  draw(f, { t: 'addPicture', mime: 'image/png', data: PNG, name: 'b', place: place(1, 5, 4, 8) }, 's2');
  const g = await save(f);
  assert.deepEqual([seen(g, id), seen(g, 's2')], [seen(f, id), seen(f, 's2')]);
  run(g, { kind: 'sheetDelete', sheetId: 's2' });
  const h = await save(g);
  assert.deepEqual(seen(h, id), seen(f, id));
  assert.equal((await names(h.bytes)).filter((n) => /media/.test(n)).length, 1);
  assert.match(blocked(h, { kind: 'sheetDuplicate', sheetId: id }), /pictures cannot be duplicated/);
});

test('a sheet whose inserted picture was deleted again is not duplicated (its drawing stays in the file)', async () => {
  const f = await table();
  const add = draw(f, { t: 'addPicture', mime: 'image/png', data: PNG, name: '', place: place(1, 5, 6, 8) });
  const del = draw(f, { t: 'delete', key: views(f)[0].key });
  assert.match(blocked(f, { kind: 'sheetDuplicate', sheetId: 's1' }), /pictures cannot be duplicated/);
  S.invertEdit(f.model, del);
  S.invertEdit(f.model, add);
  run(f, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 });
  assert.ok(S.planEdit(f.model, { kind: 'sheetDuplicate', sheetId: 's1' }).after);
});

test('two sheets with one drawing: the objects are not edited, so the other sheet keeps them', async () => {
  const f = await table();
  for (const id of ['s1', 's2']) draw(f, { t: 'addPicture', mime: 'image/png', data: PNG, name: id, place: place(1, 5, 6, 8) }, id);
  const zip = await JSZip.loadAsync((await save(f)).bytes);
  const rels = 'xl/worksheets/_rels/sheet2.xml.rels';
  zip.file(rels, (await zip.file(rels).async('string')).replace('drawing2.xml', 'drawing1.xml'));
  const g = await open(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
  for (const sheetId of ['s1', 's2']) assert.match(blocked(g, { kind: 'drawing', sheetId, op: { t: 'delete', key: `${sheetId}-0` } }), /cannot read/);
  const shared = await JSZip.loadAsync((await save(await charts())).bytes);
  shared.file(rels, (await shared.file(rels).async('string')).replace('drawing2.xml', 'drawing1.xml'));
  shared.remove('xl/drawings/drawing2.xml').remove('xl/drawings/_rels/drawing2.xml.rels').remove('xl/charts/chart2.xml');
  const h = await open(new Uint8Array(await shared.generateAsync({ type: 'uint8array' })));
  assert.match(blocked(h, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 }), /charts that may use/, 'the ranges of the shared chart are not known');
});

test('0.2.5: two sheets with one drawing: rows and columns of them are not moved (the save failed), everything else is saved', async () => {
  const f = await table();
  run(f, { kind: 'sheetAdd', index: 2 });
  for (const id of ['s1', 's2']) draw(f, { t: 'addPicture', mime: 'image/png', data: PNG, name: id, place: place(3, 5, 6, 8) }, id);
  const zip = await JSZip.loadAsync((await save(f)).bytes);
  const rels = 'xl/worksheets/_rels/sheet2.xml.rels';
  zip.file(rels, (await zip.file(rels).async('string')).replace('drawing2.xml', 'drawing1.xml'));
  const bytes = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  for (const kind of ['insertRows', 'deleteRows', 'insertCols', 'deleteCols']) {
    for (const sheetId of ['s1', 's2']) assert.match(blocked(await open(bytes), { kind, sheetId, at: 0, count: 1 }), /^This sheet shares its pictures and charts with another sheet/, `${kind} ${sheetId}`);
  }
  for (const intent of [
    { kind: 'insertRows', sheetId: 's3', at: 0, count: 1 },
    { kind: 'sheetRename', sheetId: 's1', name: 'New' },
    { kind: 'sheetDelete', sheetId: 's1' },
    { kind: 'sort', sheetId: 's1', range: { r0: 1, c0: 0, r1: 4, c1: 3 }, key: 1, desc: true, header: false },
    { kind: 'setCells', sheetId: 's1', cells: [[1, 1, '7']] },
  ]) {
    const g = await open(bytes);
    run(g, intent);
    await save(g);
  }
});

test('an automatic title: the name of the only series, or of the first series of a pie (as Excel shows it)', async () => {
  for (const [chart, c1, title, wanted] of [['line', 1, '', 'North'], ['pie', 3, '', 'North'], ['line', 3, '', undefined], ['pie', 3, '<c:title><c:overlay val="0"/></c:title>', 'North'], ['doughnut', 3, '<c:title><c:overlay val="0"/></c:title>', 'Chart Title']]) {
    const f = await table();
    draw(f, { t: 'addChart', chart, range: { ...range, c1 }, place: place(6, 0, 20, 6) });
    const zip = await JSZip.loadAsync((await save(f)).bytes);
    const xml = await zip.file('xl/charts/chart1.xml').async('string');
    zip.file('xl/charts/chart1.xml', xml.replace(/<c:title>.*?<\/c:title>/, '').replace(/<c:autoTitleDeleted[^>]*>/, `${title}<c:autoTitleDeleted val="0"/>`));
    const g = await open(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
    assert.equal(views(g)[0].chart.title, wanted, `${chart} ${c1}`);
    if (!wanted) continue;
    draw(g, { t: 'chart', key: views(g)[0].key, title: '' });
    assert.equal(views(await save(g))[0].chart.title, undefined);
  }
});

/** The bytes of a picture of the file are read by the host before a paste. */
async function readPicture(f, key) {
  const { picture } = f.model.drawItem(key);
  picture.data ??= (await S.pictureUri(f.bytes, picture)).split(',')[1];
}

test('copy and paste: a chart and a picture, on their sheet and on another one, also after a cut; undo, save, reopen', async () => {
  const f = await open(OBJECTS);
  f.model.structureFacts = { ...f.model.structureFacts, lossy: [] };
  const [pic, chart] = views(f);
  await readPicture(f, pic.key);
  const [p1, c1] = [place(20, 1, 24, 3), place(26, 1, 40, 6)];
  const edit = draw(f, { t: 'paste', key: pic.key, place: p1 });
  assert.equal(edit.label, 'Paste picture');
  S.invertEdit(f.model, edit);
  assert.equal(views(f).length, 2);
  S.applyEdit(f.model, edit);
  draw(f, { t: 'paste', key: chart.key, place: c1 });
  const [, , pic2, chart2] = views(f);
  assert.deepEqual([pic2.alt, pic2.from, pic2.to], ['Badge', p1.from, p1.to]);
  assert.notEqual(pic2.name, pic.name);
  assert.deepEqual([chart2.type, chart2.title, chart2.legend, chart2.range, chart2.chart], [chart.type, chart.title, chart.legend, chart.range, chart.chart]);
  // Cut: the copy is made of the deleted chart.
  const other = f.model.sheetOrder()[1];
  draw(f, { t: 'delete', key: chart.key });
  draw(f, { t: 'paste', key: chart.key, place: c1 }, other);
  assert.deepEqual(views(f, other).at(-1).chart, chart.chart);
  const g = await save(f);
  assert.deepEqual([seen(g), seen(g, other)], [seen(f), seen(f, other)]);
  const data = async (it) => (await S.pictureUri(g.bytes, it.picture)).split(',')[1];
  const [a, , b] = [g.model.drawingsOf('s1')[0], 0, g.model.drawingsOf('s1')[1]];
  assert.equal(await data(a), await data(b));
});

test('copy and paste: a picture turned by any angle can be saved, also a negative one from another program', async () => {
  const zip = await JSZip.loadAsync(OBJECTS);
  const part = 'xl/drawings/drawing1.xml';
  zip.file(part, (await zip.file(part).async('string')).replace('<a:xfrm>', '<a:xfrm rot="-12240195">'));
  const f = await open(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
  const [pic] = f.model.drawingsOf('s1');
  await readPicture(f, pic.key);
  draw(f, { t: 'paste', key: pic.key, place: place(20, 1, 24, 3) });
  const [a, b] = seen(await save(f)).filter((x) => x.kind === 'picture');
  assert.equal(a.rot, 9_359_805 / 60_000);
  assert.equal(b.rot, a.rot);
});

test('copy and paste: crop, turn and flip of a picture stay; a chart of moved cells, a damaged or a linked one is refused', async () => {
  const zip = await JSZip.loadAsync(OBJECTS);
  const name = 'xl/drawings/drawing1.xml';
  let xml = await zip.file(name).async('string');
  assert.ok(xml.includes('<a:stretch>') && /<xdr:spPr>\s*<a:xfrm>/.test(xml), 'the sample');
  xml = xml.replace('<a:stretch>', '<a:srcRect l="10000" r="25500"/><a:stretch>').replace(/(<xdr:spPr>\s*)<a:xfrm>/, '$1<a:xfrm rot="5407380" flipH="1">');
  zip.file(name, xml);
  const f = await open(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
  const [pic, chart] = views(f);
  await readPicture(f, pic.key);
  draw(f, { t: 'paste', key: pic.key, place: place(20, 1, 24, 3) });
  const copy = views(f).at(-1);
  assert.deepEqual([copy.crop, copy.rot, copy.flipH], [pic.crop, pic.rot, true]);
  const g = await save(f);
  assert.deepEqual(seen(g), seen(f));
  const out = await (await JSZip.loadAsync(g.bytes)).file(name).async('string');
  // Almost a quarter turn: the size is the one of the picture before it is turned.
  assert.match(out, /rot="5407380" flipH="1"><a:off x="0" y="0"\/><a:ext cx="1905000" cy="2857500"\/>/);

  const why = (key, model = f.model) => S.planEdit(model, { kind: 'drawing', sheetId: 's1', op: { t: 'paste', key, place: place(1, 1, 5, 5) } }).blocked?.[0]?.message ?? '';
  assert.match(why('n999'), /no longer in the workbook/);
  // Its cells moved after the cut: the deleted chart does not know.
  const h = await table();
  draw(h, { t: 'addChart', chart: 'column', range, place: place(6, 0, 20, 6) });
  const { key } = views(h)[0];
  draw(h, { t: 'delete', key });
  assert.equal(why(key, h.model), '');
  run(h, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 });
  assert.match(why(key, h.model), /no longer in the workbook/);
  // Parts of its own do not come with the copy; a picture in the chart cannot be left out.
  for (const [add, re] of [['<c:userShapes r:id="rId9"/>', /^$/], ['<c:spPr><a:blipFill xmlns:a="urn:a"><a:blip r:embed="rId3"/></a:blipFill></c:spPr>', /cannot copy/]]) {
    const item = f.model.drawItem(chart.key);
    const was = item.chart.xml;
    item.chart.xml = was.replace('</c:chartSpace>', `${add.replace('<c:', '<c:').replace(/ r:/g, ' xmlns:r="urn:r" r:')}</c:chartSpace>`);
    assert.match(why(chart.key), re, add);
    if (!re.test('cannot copy')) assert.doesNotMatch(S.planEdit(f.model, { kind: 'drawing', sheetId: 's1', op: { t: 'paste', key: chart.key, place: place(1, 1, 5, 5) } }).after.ops[0].op.chart, /userShapes/);
    item.chart.xml = was;
  }
});

test('shapes, lines and text boxes are read for the grid: geometry, colours of the theme, text; what cannot be drawn is left out', async () => {
  const f = await open(new Uint8Array(fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'shapes.xlsx'))));
  const list = views(f);
  assert.deepEqual(list.map((v) => [v.kind, v.shape.shapType]), [['rect'], ['roundRect'], ['ellipse'], ['rightArrow'], ['straightConnector1'], ['straightConnector1'], ['rect'], ['diamond'], ['rect']].map(([g]) => ['shape', g]));
  assert.deepEqual(list[1].shape.fill, { type: 'color', value: '#4472C4' });
  assert.equal(list[3].shape.rotate, 90);
  assert.deepEqual([list[4].shape.borderWidth, list[4].shape.tailEnd, list[5].shape.isFlipV], [3, { type: 'triangle' }, true]);
  assert.match(list[0].shape.content, /Hello &lt;b&gt;world&lt;\/b&gt;/);
  const zip = await JSZip.loadAsync(f.bytes);
  const name = 'xl/drawings/drawing1.xml';
  const xml = await zip.file(name).async('string');
  const now = async (text) => {
    zip.file(name, text);
    return views(await open(new Uint8Array(await zip.generateAsync({ type: 'uint8array' }))));
  };
  assert.equal((await now(xml.replace(' name="Oval 3"', ' name="Oval 3" hidden="1"'))).length, 8);
  assert.equal((await now(xml.replace('prst="ellipse"', 'prst="gear6"'))).length, 8, 'an unknown form is not drawn as another one');
  const odd = (await now(xml.replace('prst="roundRect"', 'prst="gear6"')))[1].shape;
  assert.deepEqual([odd.text, odd.fill, odd.borderColor], ['Rounded', undefined, undefined], 'only its text');
  const font = (await now(xml.replace('<a:t>Rounded', '<a:t/></a:r><a:r><a:rPr sz="900"><a:latin typeface="x;} &quot;&gt;&lt;img src=x&gt;"/></a:rPr><a:t>Rounded')))[1].shape.content;
  assert.doesNotMatch(font, /<img|x;}/);
});

test('the check of a save finds a wrong drawing', async () => {
  const f = await open(OBJECTS);
  const [pic] = views(f);
  draw(f, { t: 'place', key: pic.key, place: place(3, 2, 9, 4) });
  const { bytes } = await S.buildXlsx(f.bytes, f.ops);
  await S.verifyXlsx(f.bytes, bytes, f.ops, [], { deep: false });
  const other = [{ ...f.ops[0], op: { ...f.ops[0].op, anchor: { ...f.ops[0].op.anchor, from: { r: 0, c: 0, rOff: 0, cOff: 0 } } } }];
  await assert.rejects(S.verifyXlsx(f.bytes, bytes, other, [], { deep: false }), /V1/);
});

// ----- moved cells -----
// The expected places and references are what Excel saved after the same change of the same file (0.2.5: 204 cases compared).

const refs = (f, id = 's1') => f.model.drawingsOf(id).map((it) => it.chart.info.series.map((s) => [s.name?.f, s.cat?.f, s.val?.f].join(' ')));
const ends = (f, id = 's1') => f.model.drawingsOf(id).map(({ anchor: a }) => [a.from.r, a.from.c, a.to.r, a.to.c]);
const line = (kind, at, count = 1, sheetId = 's1') => ({ kind, sheetId, at, count });

/** A chart next to its data and one on the other sheet, both of 'My data'!A1:B5. */
async function charts() {
  const f = await table();
  const data = { r0: 0, c0: 0, r1: 4, c1: 1 };
  draw(f, { t: 'addChart', chart: 'column', range: data, place: place(2, 5, 14, 11) });
  draw(f, { t: 'addChart', chart: 'line', range: { r0: 0, c0: 0, r1: 1, c1: 1 }, place: place(1, 1, 9, 6) }, 's2');
  draw(f, { t: 'chart', key: views(f, 's2')[0].key, range: "'My data'!A1:B5" }, 's2');
  return f;
}

test('rows and columns with a chart: its place and the references of every chart follow like in Excel; undo, save, reopen', async () => {
  for (const [intent, place1, ref] of [
    [line('insertRows', 0), [3, 5, 15, 11], "'My data'!$B$2 'My data'!$A$3:$A$6 'My data'!$B$3:$B$6"],
    [line('insertRows', 3, 2), [2, 5, 16, 11], "'My data'!$B$1 'My data'!$A$2:$A$7 'My data'!$B$2:$B$7"],
    [line('insertRows', 5), [2, 5, 15, 11], "'My data'!$B$1 'My data'!$A$2:$A$5 'My data'!$B$2:$B$5"],
    [line('deleteRows', 2), [2, 5, 13, 11], "'My data'!$B$1 'My data'!$A$2:$A$4 'My data'!$B$2:$B$4"],
    [line('deleteRows', 10, 6), [2, 5, 10, 11], "'My data'!$B$1 'My data'!$A$2:$A$5 'My data'!$B$2:$B$5"],
    [line('insertCols', 1), [2, 6, 14, 12], "'My data'!$C$1 'My data'!$A$2:$A$5 'My data'!$C$2:$C$5"],
    [line('deleteCols', 2), [2, 4, 14, 10], "'My data'!$B$1 'My data'!$A$2:$A$5 'My data'!$B$2:$B$5"],
    [{ kind: 'sort', sheetId: 's1', range, key: 1, desc: true, header: true }, [2, 5, 14, 11], "'My data'!$B$1 'My data'!$A$2:$A$5 'My data'!$B$2:$B$5"],
    [{ kind: 'sheetRename', sheetId: 's1', name: "It's" }, [2, 5, 14, 11], "'It''s'!$B$1 'It''s'!$A$2:$A$5 'It''s'!$B$2:$B$5"],
  ]) {
    const f = await charts();
    const before = [seen(f), seen(f, 's2')];
    const edit = run(f, intent);
    const label = JSON.stringify(intent);
    assert.deepEqual([ends(f), refs(f), refs(f, 's2')], [[place1], [[ref]], [[ref]]], label);
    assert.deepEqual(ends(f, 's2'), [[1, 1, 9, 6]], label);
    const after = [seen(f), seen(f, 's2')];
    S.invertEdit(f.model, edit);
    assert.deepEqual([seen(f), seen(f, 's2')], before, label);
    S.applyEdit(f.model, edit);
    assert.deepEqual([seen(f), seen(f, 's2')], after, label);
    const g = await save(f); // the charts are new in this save
    assert.deepEqual([seen(g), seen(g, 's2')], after, label);
    // The same change of a file that has the charts, then an edit of the moved chart.
    const h = await save(await charts());
    run(h, intent);
    draw(h, { t: 'chart', key: views(h)[0].key, title: 'Moved' });
    const k = await save(h);
    assert.deepEqual([ends(k), refs(k), refs(k, 's2'), views(k)[0].title], [[place1], [[ref]], [[ref]], 'Moved'], label);
  }
});

test('what a chart cannot follow exactly like in Excel is refused', async () => {
  const f = await save(await charts());
  assert.match(blocked(f, line('deleteRows', 0)), /^Row 1 holds a series or a name of the chart/);
  assert.match(blocked(f, line('deleteCols', 1)), /^Column B holds a series/);
  assert.match(blocked(f, line('deleteRows', 2, 14)), /^The chart “Chart 1” is placed on rows 3-16/);
  assert.match(blocked(f, { kind: 'sheetDelete', sheetId: 's1' }), /is used by the chart “Chart 1”/);
  assert.match(blocked(f, { kind: 'sheetDuplicate', sheetId: 's1' }), /cannot be duplicated/);
  // The sheet with only the chart can go, with its chart.
  run(f, { kind: 'sheetDelete', sheetId: 's2' });
  assert.deepEqual((await names((await save(f)).bytes)).filter((n) => /charts\/chart/.test(n)).length, 1);

  const change = async (part, edit) => {
    const zip = await JSZip.loadAsync((await save(await charts())).bytes);
    zip.file(part, edit(await zip.file(part).async('string')));
    return open(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
  };
  // "Move but do not size with cells": fine before the chart, not through it. "Do not move": not before its end.
  const one = await change('xl/drawings/drawing1.xml', (x) => x.replace('<xdr:twoCellAnchor', '<xdr:twoCellAnchor editAs="oneCell"'));
  assert.equal(views(one)[0].kind, 'chart');
  run(one, line('insertRows', 0));
  assert.deepEqual(ends(one), [[3, 5, 15, 11]]);
  for (const intent of [line('insertRows', 6), line('deleteRows', 6), line('insertCols', 8)]) assert.match(blocked(one, intent), /keep its size/);
  const fixed = await change('xl/drawings/drawing1.xml', (x) => x.replace('<xdr:twoCellAnchor', '<xdr:twoCellAnchor editAs="absolute"'));
  assert.match(blocked(fixed, line('insertRows', 0)), /keep its size/);
  run(fixed, line('insertRows', 20));
  // References and content FileStudio does not follow.
  for (const edit of [(x) => x.replace(/<c:f>[^<]*<\/c:f>/, '<c:f>$B$1</c:f>'), (x) => x.replace('</c:chartSpace>', '<c:userShapes r:id="rId9"/></c:chartSpace>')]) {
    assert.match(blocked(await change('xl/charts/chart1.xml', edit), line('insertRows', 0)), /cannot change/);
  }
  // A chart that is on no sheet FileStudio reads.
  const zip = await JSZip.loadAsync((await save(await charts())).bytes);
  zip.file('xl/charts/chartEx1.xml', '<x/>');
  assert.match(blocked(await open(new Uint8Array(await zip.generateAsync({ type: 'uint8array' }))), line('insertRows', 0)), /has charts that may use these cells/);
});

test('cells are not moved by cut and paste in a workbook with a chart; without the chart they are', async () => {
  const f = await charts();
  const move = { kind: 'moveCells', sheetId: 's1', from: { r0: 0, c0: 0, r1: 1, c1: 1 }, r: 30, c: 0 };
  assert.match(blocked(f, move), /has charts that may use these cells/);
  assert.match(blocked(f, { ...move, sheetId: f.model.sheetOrder()[1] ?? 's1' }), /has charts that may use these cells/);
  assert.ok(S.planEdit((await table()).model, move).after);
});

test('V3s: a chart reference or a place that did not follow is caught', async () => {
  const f = await save(await charts());
  run(f, line('insertRows', 0));
  const { bytes } = await S.buildXlsx(f.bytes, f.ops);
  for (const [part, from, to] of [['xl/charts/chart1.xml', '$B$3:$B$6', '$B$2:$B$5'], ['xl/drawings/drawing1.xml', '<xdr:row>3<', '<xdr:row>2<']]) {
    const xml = await (await JSZip.loadAsync(bytes)).file(part).async('string');
    assert.ok(xml.includes(from), part);
    const bad = (await S.writeZip(S.parseZip(bytes), new Map([[part, [Buffer.from(xml.replace(from, to))]]]))).bytes;
    await assert.rejects(S.verifyXlsx(f.bytes, bad, f.ops, [], { deep: false }), /references of its charts|drawing anchors/);
  }
});

/** A saved workbook of charts() with chart1.xml under a name programs other than Excel can choose, and other changes. */
async function renamedChart(extra = () => {}) {
  const zip = await JSZip.loadAsync((await save(await charts())).bytes);
  const xml = await zip.file('xl/charts/chart1.xml').async('string');
  zip.remove('xl/charts/chart1.xml').file('xl/charts/graph1.xml', xml);
  for (const part of ['[Content_Types].xml', 'xl/drawings/_rels/drawing1.xml.rels']) zip.file(part, (await zip.file(part).async('string')).replace('charts/chart1.xml', 'charts/graph1.xml'));
  await extra(zip, async (part, edit) => zip.file(part, edit(await zip.file(part).async('string'))));
  return open(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
}

test('a chart part with another name than Excel gives it follows moved cells and renamed sheets too', async () => {
  for (const intent of [line('insertRows', 0), { kind: 'sheetRename', sheetId: 's1', name: 'New' }]) {
    const f = await renamedChart();
    run(f, intent);
    const g = await save(f);
    assert.deepEqual([refs(g), refs(g, 's2')], [refs(f), refs(f, 's2')], intent.kind);
    assert.notDeepEqual(refs(g), refs(await charts()), intent.kind);
  }
});

test('a chart that cannot be read blocks moved cells whatever the name of its part', async () => {
  const move = { kind: 'moveCells', sheetId: 's1', from: { r0: 0, c0: 0, r1: 1, c1: 1 }, r: 30, c: 0 };
  const files = [
    // In an AlternateContent: FileStudio does not read it (the chart of the other sheet is removed: no known chart is left).
    (zip, edit) => edit('xl/drawings/drawing1.xml', (x) => x.replace('<xdr:graphicFrame', '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a"><xdr:graphicFrame').replace('</xdr:graphicFrame>', '</xdr:graphicFrame></mc:Choice></mc:AlternateContent>')),
    // A new chart kind.
    (zip, edit) => {
      zip.file('xl/charts/other1.xml', '<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"/>');
      return edit('[Content_Types].xml', (x) => x.replace('</Types>', '<Override PartName="/xl/charts/other1.xml" ContentType="application/vnd.ms-office.chartex+xml"/></Types>'));
    },
  ];
  for (const [k, extra] of files.entries()) {
    const f = await renamedChart(extra);
    draw(f, { t: 'delete', key: views(f, 's2')[0].key }, 's2');
    for (const intent of [line('insertRows', 0), { kind: 'sheetRename', sheetId: 's1', name: 'New' }, move]) assert.match(blocked(f, intent), /has charts that may use these cells/, `${k} ${intent.kind}`);
    // The save refuses it on its own too.
    if (k) await assert.rejects(S.buildXlsx(f.bytes, [{ kind: 'insertRows', sheet: 1, at: 0, count: 1 }]), /charts/);
  }
});

test('a chart relationship with an encoded name, or one without its part, does not stop the save of moved cells', async () => {
  for (const change of [(x) => x.replace('charts/chart1.xml', 'charts/%63hart1.xml'), (x) => x.replace('</Relationships>', '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart99.xml"/></Relationships>')]) {
    const zip = await JSZip.loadAsync((await save(await charts())).bytes);
    const part = 'xl/drawings/_rels/drawing1.xml.rels';
    zip.file(part, change(await zip.file(part).async('string')));
    const f = await open(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
    run(f, line('insertRows', 0));
    assert.deepEqual(refs(await save(f)), refs(f));
  }
});

test('an object only the drawing part knows (a linked picture, a diagram) blocks the rows under it in the edit, not in the save', async () => {
  const f = await table();
  draw(f, { t: 'addPicture', mime: 'image/png', data: PNG, name: '', place: place(20, 5, 24, 8) });
  draw(f, { t: 'addChart', chart: 'line', range, place: place(2, 5, 14, 11) });
  const bytes = (await save(f)).bytes;
  for (const [change, word] of [[(x) => x.replace('r:embed', 'r:link'), 'picture'], [(x) => x.replace(/<xdr:pic>.*?<\/xdr:pic>/, '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="22" name="Diagram 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:graphic></xdr:graphicFrame>'), 'object']]) {
    const zip = await JSZip.loadAsync(bytes);
    zip.file('xl/drawings/drawing1.xml', change(await zip.file('xl/drawings/drawing1.xml').async('string')));
    const g = await open(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })));
    assert.match(blocked(g, line('deleteRows', 18, 20)), new RegExp(`^An? ${word} is placed on rows 19-38\\.`));
    run(g, line('insertRows', 0));
    assert.deepEqual((await save(g)).model.drawingsOf('s1').map((it) => it.anchor.from.r), [21, 3]);
  }
});

// ----- files of other programs: no prefixes, other prefixes, other part names -----

const { openpyxlBook, withPrefix, renamed } = require('../openpyxl-fixture');
const text = async (bytes, name) => (await JSZip.loadAsync(bytes)).file(name).async('string');
const DRAWING = 'xl/drawings/drawing1.xml';
/** Cells, formats, columns, tables and notes of the first sheet: the same for every way of writing the file. */
const content = ({ model: m }) => {
  const { rows, styles } = m.getRows(0, 0, 10);
  const { images, ...sheet } = m.getMeta().sheets[0];
  return JSON.parse(JSON.stringify({ rows, styles, sheet, tables: m.objectsOf('s1').tables }));
};
/** An edit of the cells and of every object: saved, read back; an untouched drawing keeps its bytes. */
async function editAll(bytes) {
  const f = await open(bytes);
  run(f, { kind: 'setCells', sheetId: 's1', cells: [[2, 1, '99']] });
  const cells = await save(f);
  assert.equal(cells.model.cellState('s1', 2, 1).value.v, 99);
  assert.equal(await text(cells.bytes, DRAWING), await text(bytes, DRAWING), 'the drawing is not written again');
  assert.deepEqual(seen(cells), seen(f));
  for (const v of views(f)) {
    const g = await open(bytes);
    const other = seen(g).filter((x) => x.name !== v.name);
    draw(g, { t: 'place', key: v.key, place: place(20, 2, 26, 5) });
    draw(g, { t: 'alt', key: v.key, text: 'described' });
    if (v.kind === 'chart') draw(g, { t: 'chart', key: v.key, title: 'Sales', chart: 'line' });
    draw(g, { t: 'addPicture', mime: 'image/png', data: PNG, name: 'new', place: place(30, 1, 33, 4) });
    const h = await save(g);
    assert.deepEqual(seen(h), seen(g));
    assert.equal(views(h).length, views(f).length + 1);
    draw(h, { t: 'delete', key: v.key });
    assert.deepEqual(seen(await save(h)).slice(0, -1), other);
  }
}

for (const anchor of ['oneCell', 'twoCell', 'absolute']) {
  for (const kinds of [['picture'], ['chart'], ['picture', 'chart']]) {
    test(`a file as openpyxl writes it opens and is edited: ${kinds.join(' and ')}, ${anchor}`, async () => {
      const bytes = await openpyxlBook({ objects: kinds.map((k) => [k, anchor]) });
      const f = await open(bytes);
      assert.deepEqual(f.model.drawingsOf('s1').map((it) => [it.kind, it.anchor.kind]), kinds.map((k) => [k, anchor]));
      for (const v of views(f)) {
        if (v.kind === 'chart') assert.deepEqual(v.chart.data.map((s) => [s.key, ...s.values.map((x) => x.y)]), [['North', 10, 11, 12], ['South', 20, 21, 22]]);
        else assert.match(await S.pictureUri(bytes, f.model.drawingsOf('s1')[0].picture), /^data:image\/png;base64,iVBOR/);
      }
      // The first message to the grid has the picture too (its place decides how many rows there are).
      assert.equal(f.model.getMeta().sheets[0].images.length, anchor !== 'absolute' && kinds.includes('picture') ? 1 : 0);
      if (anchor !== 'absolute') {
        run(f, { kind: 'insertRows', sheetId: 's1', at: 0, count: 2 });
        const g = await save(f);
        assert.equal(views(g)[0].from.r, 3);
        assert.deepEqual(seen(g), seen(f));
      }
      await editAll(bytes);
    });
  }
}

const both = [['picture', 'oneCell'], ['chart', 'twoCell']];
for (const [name, edit] of Object.entries({
  'drawing ns0': { [DRAWING]: withPrefix('ns0') },
  'drawing xdr, a as ns1, r as ns2, c as ns3': { [DRAWING]: (x) => renamed('c', 'ns3')(renamed('r', 'ns2')(renamed('a', 'ns1')(withPrefix('xdr')(x)))) },
  'drawing with a namespace declared where it is used': { [DRAWING]: (x) => x.replace(/ xmlns:a="[^"]*"/, '').replace(/<a:(blip|stretch|prstGeom|graphic)(?=[ >])/g, '<a:$1 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"') },
  'chart ns0': { 'xl/charts/chart2.xml': (x) => renamed('a', 'ns1')(withPrefix('ns0')(x)) },
  'r of the sheet as ns0': { 'xl/worksheets/sheet1.xml': renamed('r', 'ns0') },
  'sheet x': { 'xl/worksheets/sheet1.xml': withPrefix('x') },
  'all parts x': Object.fromEntries(['xl/worksheets/sheet1.xml', 'xl/sharedStrings.xml', 'xl/styles.xml', 'xl/workbook.xml', 'xl/tables/table1.xml', 'xl/comments/comment1.xml'].map((n) => [n, withPrefix('x')])),
  'notes x': { 'xl/comments/comment1.xml': withPrefix('x') },
  'relationships p, properties ap': { 'xl/worksheets/_rels/sheet1.xml.rels': withPrefix('p'), 'xl/_rels/workbook.xml.rels': withPrefix('p'), 'docProps/app.xml': withPrefix('ap') },
})) {
  test(`other prefixes: ${name}`, async () => {
    const usual = await open(await openpyxlBook({ objects: both, table: true, note: 'Checked' }));
    const bytes = await openpyxlBook({ objects: both, table: true, note: 'Checked', edit });
    const f = await open(bytes);
    assert.deepEqual(seen(f), seen(usual));
    assert.deepEqual(content(f), content(usual));
    await editAll(bytes);
  });
}

test('the notes and the table of an openpyxl file are read (absolute targets, xl/comments/comment1.xml), and the note is edited', async () => {
  const bytes = await openpyxlBook({ note: 'Checked', table: true });
  const f = await open(bytes);
  assert.deepEqual(f.model.objectsOf('s1').tables.map((t) => [t.name, t.range]), [['Months', { r0: 0, c0: 0, r1: 3, c1: 2 }]]);
  assert.match(JSON.stringify(content(f).rows), /Checked/);
  run(f, { kind: 'note', sheetId: 's1', r: 1, c: 1, text: 'Looks good' });
  const g = await save(f);
  assert.match(JSON.stringify(content(g).rows), /Looks good/);
  assert.doesNotMatch(JSON.stringify(content(g).rows), /Checked/);
});

for (const [name, edit, unreadable] of [
  ['damaged XML', { [DRAWING]: (x) => x.replace('</wsDr>', '') }, true],
  ['another root', { [DRAWING]: (x) => x.replace(/wsDr/g, 'other') }, true],
  ['a picture without its relationship', { 'xl/drawings/_rels/drawing1.xml.rels': (x) => x.replace('Id="rId1"', 'Id="rId7"') }, false],
  ['a drawing element without its relationship', { 'xl/worksheets/sheet1.xml': (x) => x.replace('r:id="rId1"', 'r:id="rId7"') }, false],
]) {
  test(`a drawing that cannot be read does not stop the workbook: ${name}`, async () => {
    const bytes = await openpyxlBook({ objects: both, edit });
    const f = await open(bytes);
    assert.equal(content(f).rows.length, 4);
    if (unreadable) assert.match(blocked(f, { kind: 'drawing', sheetId: 's1', op: { t: 'addPicture', mime: 'image/png', data: PNG, name: '', place: place(1, 1, 3, 3) } }), /cannot read the pictures and charts of this sheet/);
    run(f, { kind: 'setCells', sheetId: 's1', cells: [[2, 1, '99']] });
    const g = await save(f);
    assert.equal(g.model.cellState('s1', 2, 1).value.v, 99);
    assert.equal(await text(g.bytes, DRAWING), await text(bytes, DRAWING), 'the drawing is kept');
  });
}
