// Pictures and charts of a worksheet through the host: the `drawings` message (once per sheet and change, pictures only
// once), edits with undo / redo / save / reopen, two panels, a reload from disk, and the check of every message.
// No VS Code window: the host runs against test/host/fake-vscode.js.
'use strict';
const { test, beforeEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const { vscode, T, host, extensionUri, token, writeTmp, lastOf, callsOf, waitFor } = require('./load-host');

const OBJECTS = fs.readFileSync(path.join(__dirname, '..', 'samples', 'xlsx-save', 'objects.xlsx'));
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const place = (r0, c0, r1, c1) => ({ from: { r: r0, c: c0, dx: 4, dy: 2 }, to: { r: r1, c: c1, dx: 10, dy: 6 }, x: 100, y: 50, w: 300, h: 200 });
const range = { r0: 0, c0: 0, r1: 3, c1: 1 };

beforeEach(() => T.reset());

async function tableBytes() {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('Data').addRows([['', 'North'], ['Jan', 10], ['Feb', 11], ['Mar', 12]]);
  wb.addWorksheet('Two');
  return Buffer.from(await wb.xlsx.writeBuffer());
}

let counter = 0;
async function openBook(bytes, panels = 1) {
  const uri = writeTmp(`draw-${++counter}.xlsx`, bytes);
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, {}, token);
  const events = [];
  doc.onDidChange((e) => typeof e.undo === 'function' && events.push(e));
  const list = [];
  for (let i = 0; i < panels; i++) {
    const panel = T.createPanel();
    provider.resolveCustomEditor(doc, panel, token);
    panel.send({ type: 'ready' });
    await waitFor(() => lastOf(panel, 'init'), 5000, 'init');
    list.push(panel);
  }
  return { uri, provider, doc, events, panels: list, panel: list[0] };
}
let id = 900;
const rows = (panel, sheetId = 's1') => panel.send({ type: 'getRows', reqId: ++id, sheet: 0, sheetId, start: 0, end: 10 });
const drawings = (panel) => panel.posted.filter((m) => m.type === 'drawings');
/** The next `drawings` after the ones the panel has now. */
async function next(panel, act) {
  const n = drawings(panel).length;
  await act();
  return waitFor(() => drawings(panel)[n], 5000, 'drawings');
}
async function edit(o, op, intent = { kind: 'drawing', sheetId: 's1', op }) {
  const editId = ++id;
  o.panel.send({ type: 'edit', editId, baseVersion: o.doc.versions.version, intent });
  return waitFor(() => o.panel.posted.find((m) => m.type === 'editResult' && m.editId === editId), 5000, 'editResult');
}
const quiet = () => new Promise((r) => setTimeout(r, 200));

test('the objects come after the first rows of their sheet, once; a picture is not sent twice', async () => {
  const o = await openBook(OBJECTS);
  assert.equal(drawings(o.panel).length, 0);
  const msg = await next(o.panel, () => rows(o.panel));
  assert.deepEqual(msg.items.map((x) => [x.key, x.kind, x.alt]), [['s1-0', 'picture', 'Badge'], ['s1-1', 'chart', '']]);
  const sheet = lastOf(o.panel, 'init').meta.sheets[0];
  assert.deepEqual(Object.values(msg.media), [0]);
  assert.match(sheet.images[0].src, /^data:image\/png/);
  rows(o.panel);
  await quiet();
  assert.equal(drawings(o.panel).length, 1);
  // A panel loaded again starts from the beginning.
  o.panel.send({ type: 'ready' });
  await waitFor(() => o.panel.posted.filter((m) => m.type === 'init').length === 2, 5000, 'init');
  assert.deepEqual((await next(o.panel, () => rows(o.panel))).media, msg.media);
});

test('insert, change, undo, redo, save and reopen; the other panel follows', async () => {
  const o = await openBook(await tableBytes(), 2);
  for (const p of o.panels) rows(p);
  await quiet();
  assert.equal(drawings(o.panel).length, 0, 'nothing to say about a sheet without objects');
  const msg = await next(o.panels[1], async () => assert.equal((await edit(o, { t: 'addPicture', mime: 'image/png', data: PNG, name: 'Logo', place: place(1, 3, 5, 5) })).accepted, true));
  assert.deepEqual([msg.items[0].alt, msg.media.n1], ['Logo', `data:image/png;base64,${PNG}`]);
  const chart = await next(o.panel, () => edit(o, { t: 'addChart', chart: 'line', range, place: place(6, 0, 15, 5) }));
  assert.deepEqual([chart.items[1].type, chart.items[1].range, chart.media], ['line', 'Data!A1:B4', undefined]);
  // A cell the chart reads.
  const typed = await next(o.panel, () => edit(o, null, { kind: 'setCells', sheetId: 's1', cells: [[1, 1, '77']] }));
  assert.equal(typed.items[1].chart.data[0].values[0].y, 77);
  // A cell it does not read: no message.
  const n = drawings(o.panel).length;
  await edit(o, null, { kind: 'setCells', sheetId: 's1', cells: [[9, 9, '1']] });
  await quiet();
  assert.equal(drawings(o.panel).length, n);
  const pie = await next(o.panel, () => edit(o, { t: 'chart', key: chart.items[1].key, chart: 'pie', title: ' One\r\nTwo ' }));
  assert.deepEqual([pie.items[1].type, pie.items[1].title], ['pie', 'One\nTwo']);
  const back = await next(o.panel, () => o.events.at(-1).undo());
  assert.equal(back.items[1].type, 'line');
  await next(o.panel, () => o.events.at(-1).redo());
  assert.deepEqual(drawings(o.panel).at(-1).items, pie.items);
  await o.provider.saveCustomDocument(o.doc, token);
  const again = await openBook(fs.readFileSync(o.uri.fsPath));
  const saved = await next(again.panel, () => rows(again.panel));
  const strip = (items) => items.map(({ key, src, ...x }) => x);
  assert.deepEqual(strip(saved.items), strip(pie.items));
});

test('a file changed on disk: the panel gets the new objects, and an empty list when they are gone', async () => {
  const o = await openBook(OBJECTS);
  await next(o.panel, () => rows(o.panel));
  const msg = await next(o.panel, async () => {
    fs.writeFileSync(o.uri.fsPath, await tableBytes());
    await o.provider.revertCustomDocument(o.doc, token);
  });
  assert.deepEqual(msg.items, []);
});

test('rows inserted before the objects were shown move the picture too', async () => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Data');
  ws.getCell('A1').value = 1;
  ws.addImage(wb.addImage({ base64: PNG, extension: 'png' }), { tl: { col: 1, row: 5 }, br: { col: 3, row: 9 } });
  const o = await openBook(Buffer.from(await wb.xlsx.writeBuffer()));
  assert.equal((await edit(o, null, { kind: 'insertRows', sheetId: 's1', at: 2, count: 2 })).accepted, true);
  const msg = await next(o.panel, () => rows(o.panel));
  assert.deepEqual([msg.items[0].from.r, msg.items[0].to.r], [7, 11]);
});

test('a picture used many times is read from the file once', async () => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Data');
  const image = wb.addImage({ base64: PNG, extension: 'png' });
  for (let i = 0; i < 20; i++) ws.addImage(image, { tl: { col: 1, row: i * 3 }, br: { col: 2, row: i * 3 + 2 } });
  const o = await openBook(Buffer.from(await wb.xlsx.writeBuffer()));
  let reads = 0;
  const read = o.doc.pictureUri.bind(o.doc);
  o.doc.pictureUri = (p) => (reads++, read(p));
  const msg = await next(o.panel, () => rows(o.panel));
  assert.deepEqual([msg.items.length, reads], [20, 1]);
});

test('every message is checked: type, size, range, text', () => {
  const ok = (op) => host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 0, intent: { kind: 'drawing', sheetId: 's1', op } }, 'sheet');
  const good = [
    { t: 'addPicture', mime: 'image/png', data: PNG, name: 'a', place: place(0, 0, 1, 1) },
    { t: 'addChart', chart: 'pie', range, place: place(0, 0, 1, 1) },
    { t: 'place', key: 's1-0', place: place(0, 0, 1, 1) },
    { t: 'delete', key: 'n12' },
    { t: 'alt', key: 'n12', text: '' },
    { t: 'chart', key: 'n1', chart: 'bar', title: 'x\ny', legend: 'none', range: 'A1:B2' },
  ];
  for (const op of good) assert.deepEqual(ok({ ...op, extra: 1 }).msg.intent.op, op);
  const bad = [
    null, 'delete', {}, { t: 'x', key: 'n1' }, { t: 'delete' }, { t: 'delete', key: '../x' }, { t: 'delete', key: 's1' },
    { ...good[0], mime: 'image/svg+xml' }, { ...good[0], data: '' }, { ...good[0], data: 'abc' }, { ...good[0], data: 'ab"=' }, { ...good[0], name: 'a\u0001' }, { ...good[0], name: 5 },
    { ...good[0], data: 'A'.repeat(14_000_000) }, { ...good[0], place: undefined }, { ...good[0], place: { ...place(0, 0, 1, 1), w: 0 } }, { ...good[0], place: { ...place(0, 0, 1, 1), x: NaN } },
    { ...good[0], place: place(0, 0, 1_048_576, 1) }, { ...good[0], place: place(0, 0, 1, 16_384) }, { ...good[0], place: place(-1, 0, 1, 1) }, { ...good[0], place: place(5, 0, 1, 1) }, { ...good[0], place: place(0, 5, 1, 1) }, { ...good[0], place: { ...place(0, 0, 1, 1), h: Infinity } },
    { ...good[1], chart: 'radar' }, { ...good[1], range: { r0: 0 } }, { ...good[4], text: 'x'.repeat(2001) }, { ...good[4], text: '\ud800' },
    { ...good[5], title: 7 }, { ...good[5], legend: 'x' }, { ...good[5], range: 'x'.repeat(1001) }, { ...good[5], chart: null },
  ];
  for (const op of bad) assert.equal(ok(op).ok, false, JSON.stringify(op)?.slice(0, 200));
  assert.equal(host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 0, intent: { kind: 'drawing', sheetId: 'csv', op: good[3] } }, 'csv').ok, false);
});

test('inserted rows move a chart and its data range; undo brings them back', async () => {
  const o = await openBook(await tableBytes());
  await next(o.panel, () => edit(o, { t: 'addChart', chart: 'column', range, place: place(1, 3, 10, 8) }).then(() => rows(o.panel)));
  const seen = (m) => [m.items[0].from.r, m.items[0].to.r, m.items[0].range];
  const moved = await next(o.panel, () => edit(o, null, { kind: 'insertRows', sheetId: 's1', at: 0, count: 2 }));
  assert.deepEqual(seen(moved), [3, 12, 'Data!A3:B6']);
  const back = await next(o.panel, () => o.events.at(-1).undo());
  assert.deepEqual(seen(back), [1, 10, 'Data!A1:B4']);
});

test('inserted rows and a chart: undo past a save, save again; revert shows the chart of the file', async () => {
  const o = await openBook(await tableBytes());
  const seen = (m) => [m.items[0].from.r, m.items[0].range];
  const onDisk = async () => {
    const zip = await JSZip.loadAsync(fs.readFileSync(o.uri.fsPath));
    const text = (part) => zip.file(part).async('string');
    return [Number(/<xdr:row>(\d+)/.exec(await text('xl/drawings/drawing1.xml'))[1]), /<c:val>.*?<c:f>([^<]*)/.exec(await text('xl/charts/chart1.xml'))[1]];
  };
  await next(o.panel, () => edit(o, { t: 'addChart', chart: 'column', range, place: place(1, 3, 10, 8) }).then(() => rows(o.panel)));
  await o.provider.saveCustomDocument(o.doc, token);
  await next(o.panel, () => edit(o, null, { kind: 'insertRows', sheetId: 's1', at: 0, count: 2 }));
  await o.provider.saveCustomDocument(o.doc, token);
  assert.deepEqual(await onDisk(), [3, 'Data!$B$4:$B$6']);
  assert.deepEqual(seen(await next(o.panel, () => o.events.at(-1).undo())), [1, 'Data!A1:B4']);
  await o.provider.saveCustomDocument(o.doc, token);
  assert.deepEqual(await onDisk(), [1, 'Data!$B$2:$B$4']);
  assert.deepEqual(seen(await next(o.panel, () => edit(o, null, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 }))), [2, 'Data!A2:B5']);
  const back = await next(o.panel, async () => {
    await o.provider.revertCustomDocument(o.doc, token);
    rows(o.panel);
  });
  assert.deepEqual(seen(back), [1, 'Data!A1:B4']);
});

for (const [name, prefix] of [['openpyxl (no prefix)', undefined], ['another prefix', 'ns0']]) {
  test(`a file of another program opens, shows its picture and chart, and is saved: ${name}`, async () => {
    const { openpyxlBook, withPrefix } = require('../openpyxl-fixture');
    const DRAWING = 'xl/drawings/drawing1.xml';
    const text = async (bytes) => (await JSZip.loadAsync(bytes)).file(DRAWING).async('string');
    const bytes = Buffer.from(await openpyxlBook({ objects: [['picture', 'oneCell'], ['chart', 'oneCell']], table: true, note: 'Checked', edit: prefix ? { [DRAWING]: withPrefix(prefix) } : {} }));
    const o = await openBook(bytes);
    const msg = await next(o.panel, () => rows(o.panel));
    assert.deepEqual(msg.items.map((x) => [x.kind, x.from.r, x.from.c]), [['picture', 1, 4], ['chart', 9, 4]]);
    assert.deepEqual(Object.values(msg.media), [0]);
    assert.match(lastOf(o.panel, 'init').meta.sheets[0].images[0].src, /^data:image\/png;base64,iVBOR/);
    host.createTestApi().answer('editAnyway', 'Edit anyway'); // asked for every file with a chart
    o.panel.send({ type: 'editAnyway' });
    await waitFor(() => lastOf(o.panel, 'editState')?.state.editable, 5000, 'editable');
    const typed = await next(o.panel, () => edit(o, null, { kind: 'setCells', sheetId: 's1', cells: [[1, 1, '77']] }));
    assert.equal(typed.items[1].chart.data[0].values[0].y, 77);
    await o.provider.saveCustomDocument(o.doc, token);
    assert.equal(await text(fs.readFileSync(o.uri.fsPath)), await text(bytes), 'only a cell changed: the drawing keeps its bytes');
    const moved = await next(o.panel, () => edit(o, { t: 'place', key: msg.items[1].key, place: place(20, 0, 30, 5) }));
    await o.provider.saveCustomDocument(o.doc, token);
    const again = await openBook(fs.readFileSync(o.uri.fsPath));
    const saved = await next(again.panel, () => rows(again.panel));
    assert.deepEqual(saved.items.map((x) => [x.from, x.ext]), moved.items.map((x) => [x.from, x.ext]));
    assert.equal(saved.items[1].from.r, 20);
  });
}

test('sparklines: insert, a changed number, undo, save, reopen without a question, clear; a wrong message is refused', async () => {
  const o = await openBook(await tableBytes());
  rows(o.panel);
  await quiet();
  const msg = await next(o.panel, async () => assert.equal((await edit(o, { t: 'addSparks', spark: 'column', data: 'B2:B4', at: 'D1' })).accepted, true));
  assert.deepEqual([msg.items, msg.sparks.map((s) => [s.r, s.c, s.type, s.v])], [[], [[0, 3, 'column', [10, 11, 12]]]]);
  const typed = await next(o.panel, () => edit(o, null, { kind: 'setCells', sheetId: 's1', cells: [[1, 1, '77']] }));
  assert.deepEqual(typed.sparks[0].v, [77, 11, 12]);
  assert.deepEqual((await next(o.panel, () => o.events.at(-1).undo())).sparks, msg.sparks);
  assert.equal((await next(o.panel, () => o.events.at(-2).undo())).sparks, undefined);
  await next(o.panel, () => o.events.at(-2).redo());
  assert.match((await edit(o, { t: 'addSparks', spark: 'line', data: 'B2:B4', at: 'D1:E9' })).reason, /one row or one column/);
  await o.provider.saveCustomDocument(o.doc, token);
  const again = await openBook(fs.readFileSync(o.uri.fsPath));
  assert.deepEqual((await next(again.panel, () => rows(again.panel))).sparks, msg.sparks);
  // Sparklines are drawn from the cells: an edit makes nothing in the file out of date, so nobody is asked.
  assert.equal(lastOf(again.panel, 'init').editState.banner ?? undefined, undefined);
  await next(again.panel, async () => assert.equal((await edit(again, null, { kind: 'setCells', sheetId: 's1', cells: [[1, 1, '5']] })).accepted, true));
  const moved = await next(again.panel, () => edit(again, null, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 }));
  assert.deepEqual(moved.sparks.map((s) => [s.r, s.c, s.v]), [[1, 3, [5, 11, 12]]]);
  assert.equal((await next(again.panel, () => edit(again, { t: 'clearSparks', range: { r0: 1, c0: 3, r1: 1, c1: 3 } }))).sparks, undefined);
  await again.provider.saveCustomDocument(again.doc, token);
  const zip = await JSZip.loadAsync(fs.readFileSync(again.uri.fsPath));
  assert.ok(!(await zip.file('xl/worksheets/sheet1.xml').async('string')).includes('sparkline'));
  const parse = (op) => host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 0, intent: { kind: 'drawing', sheetId: 's1', op } }, 'sheet').ok;
  assert.equal(parse({ t: 'addSparks', spark: 'line', data: 'A1', at: 'B1' }), true);
  for (const op of [
    { t: 'addSparks', spark: 'pie', data: 'A1', at: 'B1' },
    { t: 'addSparks', spark: 'line', data: 5, at: 'B1' },
    { t: 'addSparks', spark: 'line', data: 'A'.repeat(1001), at: 'B1' },
    { t: 'clearSparks', range: { r0: 0, c0: 0, r1: 2_000_000, c1: 0 } },
    { t: 'sparks', clear: range },
  ]) assert.equal(parse(op), false, JSON.stringify(op).slice(0, 80));
});

test('a chart is saved as a picture where the user says, never over an open file; only a PNG from a sheet view is taken', async () => {
  const o = await openBook(OBJECTS);
  const answer = path.join(path.dirname(o.uri.fsPath), `chart-${id}`);
  T.saveDialog.answer = () => vscode.Uri.file(answer);
  const before = fs.readFileSync(o.uri.fsPath);
  const dialogs = () => callsOf('saveDialog');
  o.panel.send({ type: 'saveChart', name: ' Sales: 1/2. ', data: PNG });
  await waitFor(() => fs.existsSync(`${answer}.png`), 5000, 'the file');
  assert.equal(path.basename(dialogs()[0][1]), 'Sales- 1-2.png');
  await waitFor(() => fs.readFileSync(`${answer}.png`).equals(Buffer.from(PNG, 'base64')), 5000, 'its bytes');
  // Not a PNG: no dialog.
  o.panel.send({ type: 'saveChart', name: 'x', data: Buffer.from('<svg/>').toString('base64') });
  await quiet();
  assert.equal(dialogs().length, 1);
  T.saveDialog.answer = () => undefined;
  o.panel.send({ type: 'saveChart', name: '..', data: PNG });
  await waitFor(() => dialogs().length === 2, 5000, 'the dialog');
  assert.equal(path.basename(dialogs()[1][1]), 'Chart.png');
  assert.ok(fs.readFileSync(o.uri.fsPath).equals(before), 'the workbook is not touched');
  const msg = { type: 'saveChart', name: 'a', data: PNG };
  assert.deepEqual(host.parseWebviewMessage({ ...msg, extra: 1 }, 'sheet'), msg);
  assert.equal(host.parseWebviewMessage({ ...msg, name: `${'a'.repeat(99)}\u{1F600}` }, 'sheet').name, 'a'.repeat(99), 'not half an emoji');
  for (const bad of [{ ...msg, name: 1 }, { ...msg, data: '' }, { ...msg, data: 5 }]) assert.equal(host.parseWebviewMessage(bad, 'sheet'), undefined);
  for (const kind of ['csv', 'markdown', 'pdf']) assert.equal(host.parseWebviewMessage(msg, kind), undefined);
});

test('copy and paste: the host reads the picture of the file; a wrong message is refused', async () => {
  const o = await openBook(OBJECTS);
  const { items } = await next(o.panel, () => rows(o.panel));
  host.createTestApi().answer('editAnyway', 'Edit anyway');
  o.panel.send({ type: 'editAnyway' });
  await quiet();
  const pic = items.find((v) => v.kind === 'picture');
  const place = { from: { r: 20, c: 1, dx: 0, dy: 0 }, to: { r: 24, c: 3, dx: 0, dy: 0 }, x: 64, y: 400, w: 128, h: 80 };
  const msg = await next(o.panel, async () => assert.equal((await edit(o, { t: 'paste', key: pic.key, place })).accepted, true));
  assert.equal(msg.items.length, items.length + 1);
  assert.deepEqual([msg.items.at(-1).alt, msg.items.at(-1).from], [pic.alt, place.from]);
  assert.match((await edit(o, { t: 'paste', key: 'n77', place })).reason, /no longer in the workbook/);
  const parse = (op) => host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 0, intent: { kind: 'drawing', sheetId: 's1', op } }, 'sheet').ok;
  assert.equal(parse({ t: 'paste', key: 'n1', place }), true);
  for (const op of [{ t: 'paste', key: 'n1' }, { t: 'paste', key: '../x', place }, { t: 'paste', key: 'n1', place: { ...place, w: 'a' } }]) assert.equal(parse(op), false, JSON.stringify(op));
});

test('sparklines that cannot be read: the pictures and charts of the file are still shown and can be changed', async () => {
  const zip = await JSZip.loadAsync(OBJECTS);
  const name = 'xl/worksheets/sheet1.xml';
  const deep = `${'<a>'.repeat(300)}${'</a>'.repeat(300)}`;
  zip.file(name, (await zip.file(name).async('string')).replace('</worksheet>', `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><sparklineGroups><sparklineGroup>${deep}</sparklineGroup></sparklineGroups></ext></extLst></worksheet>`));
  const o = await openBook(await zip.generateAsync({ type: 'nodebuffer' }));
  const msg = await next(o.panel, () => rows(o.panel));
  assert.deepEqual(msg.items.map((x) => x.kind), ['picture', 'chart']);
  host.createTestApi().answer('editAnyway', 'Edit anyway');
  o.panel.send({ type: 'editAnyway' });
  await quiet();
  const alt = await edit(o, { t: 'alt', key: 's1-0', text: 'New' });
  assert.equal(alt.accepted, true, alt.reason);
  assert.match((await edit(o, { t: 'addSparks', spark: 'line', data: 'B2:B4', at: 'D1' })).reason, /cannot read the sparklines/);
  assert.match((await edit(o, null, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 })).reason, /sparklines/);
});
