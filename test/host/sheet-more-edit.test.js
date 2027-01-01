// Host tests for the edit options added after the editors of 0.2.5 (xlsx; fill for csv too): message -> gate -> plan -> apply ->
// journal -> undo / redo -> save -> reopen, and the refusal of messages with a bad shape. The host code runs against
// test/host/fake-vscode.js. Run with `npm test`.
'use strict';
const { test, beforeEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const { T, host, extensionUri, token, writeTmp, lastOf, waitFor } = require('./load-host');

host.createTestApi();
beforeEach(() => T.reset());

const rg = (r0, c0, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 });
let n = 0;
let editId = 100;

/** `patch`: changes the text of xl/worksheets/sheet1.xml (what ExcelJS does not write). */
async function openBook(build, patch) {
  const wb = new ExcelJS.Workbook();
  build(wb.addWorksheet('Data'), wb);
  let bytes = Buffer.from(await wb.xlsx.writeBuffer());
  if (patch) {
    const zip = await JSZip.loadAsync(bytes);
    zip.file('xl/worksheets/sheet1.xml', patch(await zip.file('xl/worksheets/sheet1.xml').async('string')));
    bytes = await zip.generateAsync({ type: 'nodebuffer' });
  }
  const uri = writeTmp(`more-${++n}.xlsx`, bytes);
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, {}, token);
  const events = [];
  doc.onDidChange((e) => typeof e.undo === 'function' && events.push(e));
  const panel = T.createPanel();
  provider.resolveCustomEditor(doc, panel, token);
  panel.send({ type: 'ready' });
  await waitFor(() => lastOf(panel, 'init'), 5000, 'init');
  await waitFor(() => doc.model, 5000, 'model');
  return { uri, provider, doc, events, panel };
}

async function send(o, intent) {
  const id = ++editId;
  o.panel.send({ type: 'edit', editId: id, baseVersion: o.doc?.versions.version ?? 1, intent });
  return waitFor(() => o.panel.posted.find((m) => m.type === 'editResult' && m.editId === id), 5000, `editResult of ${intent.kind}`);
}

const at = (o, r, c) => {
  const st = o.doc.model.cellState('s1', r, c);
  return st.formula !== undefined ? `=${st.formula}` : st.value?.v;
};

/** Saves and opens the file again with ExcelJS. */
async function saved(o) {
  await o.provider.saveCustomDocument(o.doc, token);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(fs.readFileSync(o.uri.fsPath));
  return wb;
}

// ===== fill =====

test('fill: one undo step, the new formulas are calculated, saved and read back', async () => {
  const o = await openBook((ws) => {
    ws.addRow([2, { formula: 'A1*10', result: 20 }]);
    ws.addRow([4]);
  });
  let r = await send(o, { kind: 'fill', sheetId: 's1', from: rg(0, 0, 1, 0), to: rg(0, 0, 4, 0), mode: 'auto' });
  assert.equal(r.accepted, true, r.reason);
  r = await send(o, { kind: 'fill', sheetId: 's1', from: rg(0, 1), to: rg(0, 1, 4, 1), mode: 'copy' });
  assert.equal(r.accepted, true, r.reason);
  assert.equal(o.events.length, 2);
  assert.deepEqual([0, 1, 2, 3, 4].map((k) => at(o, k, 1)), ['=A1*10', '=A2*10', '=A3*10', '=A4*10', '=A5*10']);
  const row = r.patches[0].rows.find((x) => x.r === 4);
  assert.equal(row.cells.find((x) => x.c === 1).v, 100, 'the result is calculated');
  await o.events[1].undo();
  assert.equal(at(o, 4, 1), undefined);
  await o.events[1].redo();
  const ws = (await saved(o)).getWorksheet('Data');
  assert.deepEqual([1, 2, 3, 4, 5].map((k) => ws.getCell(`A${k}`).value), [2, 4, 6, 8, 10]);
  assert.deepEqual([ws.getCell('B5').formula, ws.getCell('B5').result], ['A5*10', 100]);
});

test('fill: bad shapes are refused as invalid', async () => {
  const good = { kind: 'fill', sheetId: 's1', from: rg(0, 0), to: rg(0, 0, 4, 0), mode: 'auto' };
  const ok = (intent, kind = 'sheet') => host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent }, kind).ok;
  assert.equal(ok(good), true);
  assert.equal(ok({ ...good, sheetId: 'csv' }, 'csv'), true);
  for (const bad of [{ ...good, mode: 'x' }, { ...good, from: undefined }, { ...good, to: rg(0, 0, -1, 0) }, { ...good, to: rg(0, 0, 1048575, 5) }]) assert.equal(ok(bad), false);
});

test('fill in a csv file: one WorkspaceEdit, the text is what the user would type', async () => {
  const uri = writeTmp(`fill-${++n}.csv`, 'id,day\n1,2026-01-30\n2,2026-01-31\n,\n,\n');
  const document = new T.FakeTextDocument(uri, 'id,day\n1,2026-01-30\n2,2026-01-31\n,\n,\n');
  T.textDocuments.set(uri.toString(), document);
  const panel = T.createPanel();
  new host.TextViewerProvider(extensionUri, 'csv').resolveCustomTextEditor(document, panel, token);
  panel.send({ type: 'ready' });
  await waitFor(() => lastOf(panel, 'init'), 3000, 'init');
  const state = () => host.createTestApi().state(uri.toString()).editState;
  await waitFor(() => state()?.editable, 3000, 'editable');
  const r = await send({ panel }, { kind: 'fill', sheetId: 'csv', from: rg(1, 0, 2, 1), to: rg(1, 0, 5, 1), mode: 'auto' });
  assert.equal(r.accepted, true, r.reason);
  assert.equal(document.getText(), 'id,day\n1,2026-01-30\n2,2026-01-31\n3,2026-02-01\n4,2026-02-02\n5,2026-02-03\n');
});

// ===== font name, size, strikethrough =====

/** Text of a part of the saved file. */
const part = async (o, name) => (await JSZip.loadAsync(fs.readFileSync(o.uri.fsPath))).file(name).async('string');

test('font: name and size are appended to styles.xml, rows without their own height grow, undo takes it back', async () => {
  const o = await openBook((ws) => {
    ws.addRow(['a', 'b']);
    ws.addRow(['c']);
    ws.getRow(2).height = 18;
    ws.getCell('B1').value = 'x';
    ws.getCell('B1').font = { name: 'Arial', size: 10, bold: true, family: 2, scheme: 'minor' };
  });
  const before = (await JSZip.loadAsync(fs.readFileSync(o.uri.fsPath)));
  const fontsOf = (xml) => xml.match(/<fonts[\s\S]*?<\/fonts>/)[0].match(/<font>[\s\S]*?<\/font>/g);
  const oldFonts = fontsOf(await before.file('xl/styles.xml').async('string'));
  let r = await send(o, { kind: 'style', sheetId: 's1', ranges: [rg(0, 0, 1, 1)], delta: { fontSize: 24 } });
  assert.equal(r.accepted, true, r.reason);
  const meta = r.sheets[0];
  assert.equal(meta.rows[0].h, 42);
  assert.equal(meta.rows[1].h, 24, 'a height of the user stays');
  r = await send(o, { kind: 'style', sheetId: 's1', ranges: [rg(0, 1)], delta: { fontName: 'Times & "New"', strike: true } });
  assert.equal(r.accepted, true, r.reason);
  assert.deepEqual(o.doc.model.lookOf('s1', 0, 1).font, { name: 'Times & "New"', size: 24, bold: true, strike: true });
  await o.events[0].undo();
  await o.events[0].redo();
  const ws = (await saved(o)).getWorksheet('Data');
  assert.deepEqual([ws.getCell('A1').font.size, ws.getCell('B1').font.size, ws.getCell('B1').font.name, ws.getCell('B1').font.strike, ws.getCell('B1').font.bold], [24, 24, 'Times & "New"', true, true]);
  const styles = await part(o, 'xl/styles.xml');
  assert.deepEqual(fontsOf(styles).slice(0, oldFonts.length), oldFonts);
  assert.doesNotMatch(fontsOf(styles).at(-1), /scheme|family/);
  const sheet = await part(o, 'xl/worksheets/sheet1.xml');
  const row1 = sheet.match(/<row r="1"[^>]*>/)[0];
  assert.match(row1, /ht="31.5"/);
  assert.doesNotMatch(row1, /customHeight/, 'Excel may fit the row again');
  assert.match(sheet.match(/<row r="2"[^>]*>/)[0], /customHeight="1"/);
});

test('font: the default font is not kept in the style, bad values are refused', async () => {
  const o = await openBook((ws) => ws.addRow(['a']));
  await send(o, { kind: 'style', sheetId: 's1', ranges: [rg(0, 0)], delta: { fontSize: 14, fontName: 'Arial' } });
  const { name, size } = o.doc.model.getMeta().defaultFont;
  await send(o, { kind: 'style', sheetId: 's1', ranges: [rg(0, 0)], delta: { fontSize: size, fontName: name } });
  assert.equal(o.doc.model.lookOf('s1', 0, 0).font, undefined);
  for (const delta of [{ fontSize: 0 }, { fontSize: 410 }, { fontSize: 11.3 }, { fontSize: '11' }, { fontName: '' }, { fontName: 'x'.repeat(32) }, { fontName: 'a\u0001' }]) {
    const r = await send(o, { kind: 'style', sheetId: 's1', ranges: [rg(0, 0)], delta });
    assert.equal(r.accepted, false, JSON.stringify(delta));
  }
});

// ===== format painter =====

test('format painter: formats repeat over the target, contents and other parts stay, one undo step', async () => {
  const o = await openBook((ws) => {
    ws.addRow([1, 2, 3, 4, 5]);
    ws.addRow([6, 7, 8, 9, 10]);
    ws.getCell('A1').font = { bold: true, size: 20 };
    ws.getCell('B1').numFmt = '0.00';
    ws.getCell('D2').font = { italic: true };
    ws.getCell('A5').value = 'm';
    ws.mergeCells('A5:B6');
    ws.getCell('A5').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
  });
  const paint = (from, to) => send(o, { kind: 'formatPaint', sheetId: 's1', from, to });
  let r = await paint(rg(0, 0, 0, 1), rg(1, 0, 1, 4));
  assert.equal(r.accepted, true, r.reason);
  assert.equal(o.events.length, 1);
  assert.equal(r.sheets[0].rows[1].h, 36, 'the row grows for the larger font');
  await o.events[0].undo();
  assert.deepEqual(o.doc.model.lookOf('s1', 1, 3).font, { italic: true });
  await o.events[0].redo();
  r = await paint(rg(4, 0, 5, 1), rg(2, 2, 3, 2));
  assert.equal(r.accepted, true, r.reason);
  r = await paint(rg(0, 0, 0, 1), rg(0, 1, 0, 2));
  assert.match(r.reason, /overlap/);
  const ws = (await saved(o)).getWorksheet('Data');
  assert.deepEqual([1, 2, 3, 4, 5].map((c) => [ws.getCell(2, c).value, !!ws.getCell(2, c).font?.bold, ws.getCell(2, c).numFmt ?? 'General']), [[6, true, 'General'], [7, false, '0.00'], [8, true, 'General'], [9, false, '0.00'], [10, true, 'General']]);
  assert.deepEqual([ws.getCell('C3').fill.fgColor.argb, ws.getCell('C4').fill.fgColor.argb], ['FFFFFF00', 'FFFFFF00']);
});

// ===== paste values =====

test('paste values: the value alone; no format, no formula, a percent or text cell takes the plain number', async () => {
  const o = await openBook((ws) => {
    ws.addRow([1, 2, 'x', 4, 5]);
    ws.getCell('A1').numFmt = '0%';
    ws.getCell('B1').numFmt = '@';
  });
  const cells = [[0, 0, '5'], [0, 1, '7'], [0, 2, '50%'], [0, 3, '=A1'], [0, 4, "'007"]];
  const r = await send(o, { kind: 'setCells', sheetId: 's1', cells, values: true });
  assert.equal(r.accepted, true, r.reason);
  assert.deepEqual([0, 1, 2, 3, 4].map((c) => at(o, 0, c)), [5, 7, 0.5, '=A1', '007']);
  assert.equal(o.doc.model.cellState('s1', 0, 3).formula, undefined, '=A1 is a text');
  assert.deepEqual([0, 1, 2, 3, 4].map((c) => o.doc.model.lookOf('s1', 0, c).numFmt), ['0%', '@', undefined, undefined, undefined]);
  await o.events[0].undo();
  assert.equal(at(o, 0, 0), 1);
  await o.events[0].redo();
  const ws = (await saved(o)).getWorksheet('Data');
  assert.deepEqual(ws.getRow(1).values.slice(1), [5, 7, 0.5, '=A1', '007']);
});

// ===== AutoSum =====

test('AutoSum: one cell, a block with empty cells for the sums, a block without; results, undo, save', async () => {
  const o = await openBook((ws) => {
    ws.addRow(['Name', 2025, 'Feb']);
    ws.addRow(['a', 1, 2]);
    ws.addRow(['b', 3, { formula: 'B3*2', result: 6 }]);
    ws.getCell('B2').numFmt = '0.00';
    ws.getCell('F2').value = 5;
    ws.getCell('G2').value = 6;
  });
  const sum = (range) => send(o, { kind: 'autoSum', sheetId: 's1', range });
  let r = await sum(rg(3, 2));
  assert.equal(r.accepted, true, r.reason);
  assert.equal(at(o, 3, 2), '=SUM(C2:C3)');
  assert.equal(r.patches[0].rows.find((x) => x.r === 3).cells.find((x) => x.c === 2).v, 8, 'the result is there at once');
  await o.events[0].undo();
  assert.equal(at(o, 3, 2), undefined);
  // a gap between the numbers and the cell belongs to the range (Excel); nothing above: the numbers on the left
  await sum(rg(5, 2));
  assert.equal(at(o, 5, 2), '=SUM(C2:C5)');
  await sum(rg(1, 7));
  assert.equal(at(o, 1, 7), '=SUM(F2:G2)');
  await o.events[2].undo();
  await o.events[1].undo();
  // sums in the empty last row and column, with the total of the totals
  await sum(rg(1, 1, 3, 3));
  assert.deepEqual([at(o, 3, 1), at(o, 3, 2), at(o, 1, 3), at(o, 2, 3), at(o, 3, 3)], ['=SUM(B2:B3)', '=SUM(C2:C3)', '=SUM(B2:C2)', '=SUM(B3:C3)', '=SUM(B4:C4)']);
  assert.equal(o.doc.model.lookOf('s1', 3, 1).numFmt, '0.00');
  await o.events[3].undo();
  await sum(rg(1, 0, 2, 2));
  assert.deepEqual([at(o, 3, 0), at(o, 3, 1), at(o, 3, 2), at(o, 1, 3)], [undefined, '=SUM(B2:B3)', '=SUM(C2:C3)', undefined]);
  const n = o.events.length;
  for (const [range, why] of [[rg(1, 1, 2, 2), /not empty/], [rg(0, 0), /empty cell/], [rg(8, 8), /no numbers/], [rg(1, 0, 2, 0), /no numbers/]]) assert.match((await sum(range)).reason, why);
  assert.equal(o.events.length, n);
  const ws = (await saved(o)).getWorksheet('Data');
  assert.deepEqual([ws.getCell('B4').formula, ws.getCell('B4').result, ws.getCell('C4').result], ['SUM(B2:B3)', 4, 8]);
});

// ===== freeze, hide =====

test('freeze panes: written, read back, taken off; the active cell and other view settings stay', async () => {
  const o = await openBook((ws) => {
    ws.addRow([1, 2]);
    ws.views = [{ showGridLines: false, zoomScale: 120 }];
  }, (xml) => xml.replace(/<sheetView ([^>]*?)\/>/, '<sheetView $1 topLeftCell="A5"><selection activeCell="B2" sqref="B2"/></sheetView>'));
  const freeze = (rows, cols) => send(o, { kind: 'freeze', sheetId: 's1', rows, cols });
  let r = await freeze(2, 1);
  assert.equal(r.accepted, true, r.reason);
  assert.deepEqual(r.sheets[0].frozen, { rows: 2, cols: 1 });
  await o.events[0].undo();
  assert.deepEqual(o.doc.model.getMeta().sheets[0].frozen, { rows: 0, cols: 0 });
  await o.events[0].redo();
  const view = async () => {
    await o.provider.saveCustomDocument(o.doc, token);
    return (await part(o, 'xl/worksheets/sheet1.xml')).match(/<sheetViews>[\s\S]*<\/sheetViews>/)[0];
  };
  let xml = await view();
  assert.match(xml, /<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"\/><selection pane="topRight"\/><selection pane="bottomLeft"\/><selection pane="bottomRight" activeCell="B2" sqref="B2"\/>/);
  assert.match(xml, /showGridLines="0"/);
  assert.match(xml, /zoomScale="120"/);
  assert.doesNotMatch(xml, /topLeftCell="A5"/);
  r = await freeze(0, 0);
  assert.equal(r.accepted, true, r.reason);
  xml = await view();
  assert.doesNotMatch(xml, /<pane/);
  assert.match(xml, /<selection activeCell="B2" sqref="B2"\/>/);
});

test('freeze panes in a sheet without <sheetViews>, and after an inserted row', async () => {
  const p = await openBook((ws) => ws.addRow([1, 2]), (xml) => xml.replace(/<sheetViews>[\s\S]*<\/sheetViews>/, ''));
  assert.equal((await send(p, { kind: 'freeze', sheetId: 's1', rows: 1, cols: 0 })).accepted, true);
  await saved(p);
  assert.match(await part(p, 'xl/worksheets/sheet1.xml'), /<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"\/>/);
  assert.equal((await send(p, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 })).accepted, true);
  assert.equal((await send(p, { kind: 'freeze', sheetId: 's1', rows: 3, cols: 0 })).accepted, true);
  assert.equal((await send(p, { kind: 'hideLines', sheetId: 's1', axis: 'row', lines: [[1, 1]], hidden: true })).accepted, true);
  const ws = (await saved(p)).getWorksheet('Data');
  assert.equal(ws.views[0].ySplit, 3);
  assert.equal(ws.getRow(2).hidden, true);
});

test('hide and unhide rows and columns: SUBTOTAL follows, undo, save, height 0, limits, a filter', async () => {
  const o = await openBook((ws) => {
    for (let k = 1; k <= 5; k++) ws.addRow([k, k * 2, { formula: `A${k}`, result: k }]);
    ws.getCell('A7').value = { formula: 'SUBTOTAL(109,A1:A5)', result: 15 };
    ws.getRow(4).hidden = true;
    ws.getColumn(5).hidden = true;
    ws.getColumn(2).width = 20;
  });
  const hide = (axis, lines, hidden) => send(o, { kind: 'hideLines', sheetId: 's1', axis, lines, hidden });
  let r = await hide('row', [[1, 2]], true);
  assert.equal(r.accepted, true, r.reason);
  assert.equal(o.doc.model.cellState('s1', 6, 0).value.v, 6, '1 + 5: rows 2 to 4 are hidden');
  assert.deepEqual([1, 2, 3].map((k) => !!r.sheets[0].rows[k]?.hidden), [true, true, true]);
  r = await hide('row', [[0, 4]], false);
  assert.equal(o.doc.model.cellState('s1', 6, 0).value.v, 15);
  await o.events[1].undo();
  assert.equal(o.doc.model.cellState('s1', 6, 0).value.v, 6);
  assert.equal(o.doc.model.rowHiddenAt('s1', 3), true);
  r = await hide('col', [[1, 1], [6, 16383]], true);
  assert.equal(r.accepted, true, r.reason);
  r = await hide('col', [[0, 5]], false);
  assert.equal(r.accepted, true, r.reason);
  assert.match((await hide('row', [[0, 200000]], true)).reason, /Too many rows/);
  assert.match((await hide('col', [[0, 16383]], true)).reason, /at least one visible column/);
  const ws = (await saved(o)).getWorksheet('Data');
  assert.deepEqual([1, 2, 3, 4, 5].map((k) => !!ws.getRow(k).hidden), [false, true, true, true, false]);
  assert.deepEqual([2, 5, 7].map((k) => !!ws.getColumn(k).hidden), [false, false, true]);
  assert.equal(ws.getColumn(2).width, 20);
  for (const bad of [{ axis: 'x' }, { lines: [] }, { lines: [[2, 1048576]] }, { hidden: 1 }]) {
    assert.equal(host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent: { kind: 'hideLines', sheetId: 's1', axis: 'row', lines: [[1, 1]], hidden: true, ...bad } }, 'sheet').ok, false);
  }
});

// ===== link =====

const SHEET1 = 'xl/worksheets/sheet1.xml';
const RELS1 = 'xl/worksheets/_rels/sheet1.xml.rels';
const link = (r, c, target, text) => ({ kind: 'link', sheetId: 's1', r, c, target, ...(text === undefined ? {} : { text }) });
const linkAt = (o, r, c) => o.doc.model.getRows(0, r, r + 1).rows.find((x) => x.r === r)?.cells.find((x) => x.c === c)?.link;
const elements = async (o) => [...((await part(o, SHEET1)).matchAll(/<hyperlink\s[^>]*>/g))].map((m) => m[0].replace(/ r:id="[^"]*"/, ' r:id'));
const targets = async (o) => [...(await part(o, RELS1)).matchAll(/ Target="([^"]*)"/g)].map((m) => m[1]);

test('link: add to a text, an empty and a number cell; undo, redo; saved as Excel does, in a sheet without relationships', async () => {
  const o = await openBook((ws, wb) => {
    ws.addRow(['Site', null, 5]);
    wb.addWorksheet('My sheet').getCell('A1').value = 1;
  });
  for (const i of [link(0, 0, 'https://example.com/a?x=1&y=2#top'), link(1, 0, 'name@example.com'), link(0, 2, 'www.example.com'), link(2, 0, "#'my sheet'!$b$2", 'Go'), link(3, 0, 'https://example.com/a b')]) {
    const res = await send(o, i);
    assert.equal(res.accepted, true, `${i.target}: ${res.reason}`);
  }
  assert.equal(o.events.length, 5);
  assert.deepEqual([at(o, 0, 0), at(o, 1, 0), at(o, 0, 2), at(o, 2, 0), at(o, 3, 0)], ['Site', 'name@example.com', 5, 'Go', 'https://example.com/a%20b']);
  assert.equal(linkAt(o, 1, 0), 'mailto:name@example.com');
  assert.equal(linkAt(o, 0, 2), 'https://www.example.com');
  await o.events[4].undo();
  assert.equal(linkAt(o, 3, 0), undefined);
  assert.equal(at(o, 3, 0), undefined);
  await o.events[4].redo();
  assert.equal(linkAt(o, 3, 0), 'https://example.com/a%20b');
  const wb = await saved(o);
  assert.deepEqual(await elements(o), [
    '<hyperlink ref="A1" r:id location="top"/>', '<hyperlink ref="A2" r:id/>', '<hyperlink ref="C1" r:id/>', '<hyperlink ref="A3" location="\'My sheet\'!$B$2"/>', '<hyperlink ref="A4" r:id/>',
  ]);
  assert.deepEqual(await targets(o), ['https://example.com/a?x=1&amp;y=2', 'mailto:name@example.com', 'https://www.example.com', 'https://example.com/a%20b']);
  const font = wb.getWorksheet('Data').getCell('A1').font;
  assert.deepEqual([font.underline, font.color.argb], [true, 'FF0563C1']);
  // Opened again: the grid shows the same links.
  const again = await openBook(() => {});
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(o.uri, {}, token);
  provider.resolveCustomEditor(doc, again.panel, token);
  await waitFor(() => doc.model, 5000, 'model');
  assert.deepEqual([linkAt({ doc }, 0, 0), linkAt({ doc }, 2, 0)], ['https://example.com/a?x=1&y=2#top', "#'My sheet'!B2"]);
});

test('link: change and remove; a link over a range keeps its other cells; unused addresses leave the file', async () => {
  const o = await openBook((ws) => {
    for (let k = 1; k <= 3; k++) ws.addRow([`a${k}`, `b${k}`, `c${k}`]);
    ws.getCell('A1').value = { text: 'one', hyperlink: 'https://one.example' };
    ws.getCell('B2').value = { text: 'mid', hyperlink: 'https://range.example' };
  }, (xml) => xml.replace(/(<hyperlink\b[^>]*ref=")B2"/, '$1A2:C3"'));
  assert.equal((await send(o, link(0, 0, 'https://two.example', 'two'))).accepted, true);
  assert.equal((await send(o, link(1, 1, null))).accepted, true);
  assert.equal(linkAt(o, 1, 1), undefined);
  assert.equal(at(o, 1, 1), 'mid', 'the text stays');
  assert.equal((await send(o, link(2, 2, 'https://three.example'))).accepted, true);
  await saved(o);
  assert.deepEqual((await elements(o)).map((x) => /ref="([^"]*)"/.exec(x)[1]).sort(), ['A1', 'A2', 'A3:B3', 'C2', 'C3']);
  assert.deepEqual((await targets(o)).sort(), ['https://range.example', 'https://three.example', 'https://two.example']);
  for (const [r, c] of [[0, 0], [1, 0], [1, 2], [2, 0], [2, 1], [2, 2]]) assert.equal((await send(o, link(r, c, null))).accepted, true, `${r},${c}`);
  await saved(o);
  assert.doesNotMatch(await part(o, SHEET1), /hyperlink/);
  assert.deepEqual(await targets(o), []);
  const before = o.events.length;
  assert.equal((await send(o, link(0, 0, null))).accepted, true);
  assert.equal(o.events.length, before, 'no link: nothing to undo');
});

test('link: a changed link keeps its ScreenTip', async () => {
  const o = await openBook((ws) => {
    ws.getCell('A1').value = { text: 'one', hyperlink: 'https://one.example', tooltip: 'Tip & "more"' };
  });
  assert.equal((await send(o, link(0, 0, 'https://one.example', 'two'))).accepted, true);
  assert.equal((await send(o, link(0, 0, 'https://two.example'))).accepted, true);
  await saved(o);
  assert.match((await elements(o))[0], /tooltip="Tip &amp; &quot;more&quot;"/);
});

test('link: follows its cell through inserted rows, a sort and an undo, before and after a save', async () => {
  const o = await openBook((ws) => {
    ws.addRow(['c']);
    ws.addRow(['a']);
    ws.addRow(['b']);
  });
  assert.equal((await send(o, link(0, 0, 'https://c.example'))).accepted, true);
  assert.equal((await send(o, { kind: 'insertRows', sheetId: 's1', at: 0, count: 2 })).accepted, true);
  assert.equal(linkAt(o, 2, 0), 'https://c.example');
  assert.equal((await send(o, link(3, 0, '#Data!A1'))).accepted, true);
  const sort = await send(o, { kind: 'sort', sheetId: 's1', range: rg(2, 0, 4, 0), key: 0, desc: false, header: false });
  assert.equal(sort.accepted, true, sort.reason);
  assert.deepEqual([2, 3, 4].map((r) => [at(o, r, 0), linkAt(o, r, 0)]), [['a', '#Data!A1'], ['b', undefined], ['c', 'https://c.example']]);
  assert.equal((await send(o, { kind: 'sheetDuplicate', sheetId: 's1' })).accepted, false, 'the copy would lose the links');
  await saved(o);
  assert.deepEqual((await elements(o)).sort(), ['<hyperlink ref="A3" location="Data!A1"/>', '<hyperlink ref="A5" r:id/>']);
  assert.equal((await send(o, { kind: 'deleteRows', sheetId: 's1', at: 0, count: 1 })).accepted, true);
  assert.equal((await send(o, link(3, 0, 'https://new.example'))).accepted, true);
  await saved(o);
  assert.deepEqual((await elements(o)).sort(), ['<hyperlink ref="A2" location="Data!A1"/>', '<hyperlink ref="A4" r:id/>']);
  assert.deepEqual(await targets(o), ['https://new.example']);
  while (o.events.length) await o.events.pop().undo();
  assert.equal(linkAt(o, 0, 0), undefined);
  assert.equal(at(o, 0, 0), 'c');
  await saved(o);
  assert.doesNotMatch(await part(o, SHEET1), /hyperlink/);
});

test('link: a link on an empty cell of the file is shown, moves with a cut and stays when the cell is emptied', async () => {
  const o = await openBook((ws) => {
    ws.addRow(['x', null, 'y']);
    ws.getColumn(4).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } };
  }, (xml) => xml.replace('</row>', '<c r="E1" s="0"/></row>').replace('</sheetData>', '</sheetData><hyperlinks><hyperlink ref="E1" location="Data!A1"/><hyperlink ref="B2:B3" location="Data!A1"/><hyperlink ref="D5" location="Data!C1"/><hyperlink ref="A1" location="Data!C1"/></hyperlinks>'));
  const places = () => o.doc.model.getRows(0, 0, 30).rows.flatMap((row) => row.cells.filter((c) => c.link).map((c) => [row.r, c.c, c.t, c.link, !!c.s]));
  const before = [[0, 0, 's', '#Data!C1', false], [0, 4, 'z', '#Data!A1', false], [1, 1, 'z', '#Data!A1', false], [2, 1, 'z', '#Data!A1', false], [4, 3, 'z', '#Data!C1', true]];
  assert.deepEqual(places(), before);
  assert.equal(o.doc.model.sheetMeta('s1').rowCount, 5);
  let r = await send(o, { kind: 'moveCells', sheetId: 's1', from: rg(0, 1, 4, 4), r: 7, c: 1 });
  assert.equal(r.accepted, true, r.reason);
  const after = [[0, 0, 's', '#Data!C1', false], [7, 4, 'z', '#Data!A1', false], [8, 1, 'z', '#Data!A1', false], [9, 1, 'z', '#Data!A1', false], [11, 3, 'z', '#Data!C1', true]];
  assert.deepEqual(places(), after);
  await o.events[0].undo();
  assert.deepEqual(places(), before);
  await o.events[0].redo();
  r = await send(o, { kind: 'clear', sheetId: 's1', ranges: [rg(0, 0)], what: 'contents' });
  assert.equal(r.accepted, true, r.reason);
  after[0][2] = 'z';
  assert.deepEqual(places(), after);
  await saved(o);
  o.doc = (await reopen(o.uri)).doc;
  assert.deepEqual(places(), after);
});

/** Every cell with a link: [row, column, link, formula]. */
const linkPlaces = (o) => o.doc.model.getRows(0, 0, 40).rows.flatMap((row) => row.cells.filter((c) => c.link).map((c) => [row.r, c.c, c.link, ...(c.f ? [c.f] : [])]));

test('link: rows and columns put into a linked range get its link at once, as in the file; undo, redo, save', async () => {
  const o = await openBook((ws) => ws.addRow(['x', 'y']), (xml) =>
    xml.replace('</sheetData>', '</sheetData><hyperlinks><hyperlink ref="A1:B2" location="Data!A1"/><hyperlink ref="A3" location="Data!A1"/><hyperlink ref="A4" location="Data!A1"/></hyperlinks>'));
  const places = () => linkPlaces(o).map(([r, c]) => `${r},${c}`).join(' ');
  const before = '0,0 0,1 1,0 1,1 2,0 3,0';
  assert.equal(places(), before);
  const steps = [
    [{ kind: 'insertRows', sheetId: 's1', at: 1, count: 2 }, '0,0 0,1 1,0 1,1 2,0 2,1 3,0 3,1 4,0 5,0'],
    [{ kind: 'insertRows', sheetId: 's1', at: 2, count: 1 }, '0,0 0,1 1,0 1,1 2,0 2,1 3,0 3,1 4,0 4,1 5,0 6,0'],
    [{ kind: 'insertRows', sheetId: 's1', at: 6, count: 1 }, '0,0 0,1 1,0 1,1 2,0 2,1 3,0 3,1 4,0 4,1 5,0 7,0'], // two links of one cell each
    [{ kind: 'insertCols', sheetId: 's1', at: 1, count: 1 }, '0,0 0,1 0,2 1,0 1,1 1,2 2,0 2,1 2,2 3,0 3,1 3,2 4,0 4,1 4,2 5,0 7,0'],
  ];
  for (const [intent, want] of steps) {
    const r = await send(o, intent);
    assert.equal(r.accepted, true, r.reason);
    assert.equal(places(), want);
  }
  for (const e of o.events.slice().reverse()) await e.undo();
  assert.equal(places(), before);
  for (const e of o.events) await e.redo();
  assert.equal(places(), steps[3][1]);
  await saved(o);
  o.doc = (await reopen(o.uri)).doc;
  assert.equal(places(), steps[3][1]);
});

test('link: a formula in a cell with a link is shown with its link at once and after opening again; the link can be changed', async () => {
  const o = await openBook((ws) => {
    ws.addRow([2, { text: 'site', hyperlink: 'https://one.example' }, { formula: 'A1*2', result: 4 }, 3]);
  });
  const typed = await send(o, { kind: 'setCells', sheetId: 's1', cells: [[0, 1, '=A1+5']] });
  assert.equal(typed.accepted, true, typed.reason);
  assert.deepEqual(linkPlaces(o), [[0, 1, 'https://one.example', 'A1+5']]);
  assert.equal((await send(o, link(0, 2, 'https://two.example'))).accepted, true);
  const want = [[0, 1, 'https://one.example', 'A1+5'], [0, 2, 'https://two.example', 'A1*2']];
  assert.deepEqual(linkPlaces(o), want);
  await saved(o);
  const again = await reopen(o.uri);
  Object.assign(o, again);
  assert.deepEqual(linkPlaces(o), want);
  assert.deepEqual(o.doc.model.getRows(0, 0, 1).rows[0].cells.map((c) => c.w ?? String(c.v)), ['2', '7', '4', '3']);
  assert.equal((await send(o, link(0, 1, null))).accepted, true);
  assert.equal((await send(o, link(0, 2, 'https://three.example'))).accepted, true);
  assert.equal((await send(o, { kind: 'setCells', sheetId: 's1', cells: [[0, 0, '10']] })).accepted, true);
  await saved(o);
  o.doc = (await reopen(o.uri)).doc;
  assert.deepEqual(linkPlaces(o), [[0, 2, 'https://three.example', 'A1*2']]);
  assert.deepEqual([at(o, 0, 1), at(o, 0, 2)], ['=A1+5', '=A1*2']);
});

test('sort by a column with links: dates, TRUE / FALSE, errors and rich text count as their value', async () => {
  const o = await openBook((ws) => {
    const day = (d) => new Date(Date.UTC(2026, 0, d));
    [day(9), true, { error: '#N/A' }, 'txt', null, day(3), false, 5, { richText: [{ text: 'a' }, { font: { bold: true }, text: 'b' }] }].forEach((v, k) => {
      ws.getCell(k + 1, 1).value = v;
      if (v instanceof Date) ws.getCell(k + 1, 1).numFmt = 'yyyy-mm-dd';
      ws.getCell(k + 1, 2).value = k;
    });
  }, (xml) => xml.replace('</sheetData>', '</sheetData><hyperlinks><hyperlink ref="A1:A9" location="Data!A1"/></hyperlinks>'));
  const ids = () => Array.from({ length: 9 }, (_, k) => at(o, k, 1));
  const sort = (desc) => send(o, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 8, 1), key: 0, desc, header: false });
  let r = await sort(false);
  assert.equal(r.accepted, true, r.reason);
  assert.deepEqual(ids(), [7, 5, 0, 8, 3, 6, 1, 2, 4]);
  r = await sort(true);
  assert.equal(r.accepted, true, r.reason);
  assert.deepEqual(ids(), [2, 1, 6, 3, 8, 0, 5, 7, 4]);
  await saved(o);
  o.doc = (await reopen(o.uri)).doc;
  assert.deepEqual(ids(), [2, 1, 6, 3, 8, 0, 5, 7, 4]);
});

test('link: a sort splits a link over a range where its cells part', async () => {
  const o = await openBook((ws) => [4, 3, 1, 2, 5].forEach((v) => ws.addRow([v, 'b', null])), (xml) =>
    xml.replace('</sheetData>', '</sheetData><hyperlinks><hyperlink ref="A1:C2" location="Data!A1" tooltip="t"/><hyperlink ref="A4:B5" location="Data!A2"/></hyperlinks>'));
  const r = await send(o, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 3, 1), key: 0, desc: false, header: false });
  assert.equal(r.accepted, false, 'column C has a link: its cells would move too');
  const p = await openBook((ws) => [4, 3, 1, 2, 5].forEach((v) => ws.addRow([v, 'b'])), (xml) =>
    xml.replace('</sheetData>', '</sheetData><hyperlinks><hyperlink ref="A1:B2" location="Data!A1" tooltip="t"/><hyperlink ref="A4:B5" location="Data!A2"/></hyperlinks>'));
  assert.equal((await send(p, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 3, 1), key: 0, desc: false, header: false })).accepted, true);
  await saved(p);
  assert.deepEqual(await elements(p), ['<hyperlink ref="A3:B4" location="Data!A1" tooltip="t"/>', '<hyperlink ref="A2:B2" location="Data!A2"/>', '<hyperlink ref="A5:B5" location="Data!A2"/>']);
});

test('sort by several columns: equal values of a column are ordered by the next one; undo, save; bad keys are refused', async () => {
  const o = await openBook((ws) => {
    ws.addRow(['Team', 'Points', 'Name', 'Double']);
    [['b', 2, 'x'], ['a', 1, 'y'], ['b', 9, 'z'], ['a', 1, 'c'], [null, 5, 'e'], ['B', 2, 'a'], ['a', null, 'f']].forEach((v, k) => ws.addRow([...v, { formula: `B${k + 2}*2`, result: (v[1] ?? 0) * 2 }]));
  });
  const names = () => Array.from({ length: 7 }, (_, k) => at(o, k + 1, 2)).join('');
  const intent = { kind: 'sort', sheetId: 's1', range: rg(0, 0, 7, 3), key: 0, desc: false, header: true, more: [{ col: 1, desc: true }, { col: 2, desc: false }] };
  const r = await send(o, intent);
  assert.equal(r.accepted, true, r.reason);
  assert.equal(names(), 'cyfzaxe', 'a 1 c, a 1 y, a (blank) f, b 9 z, B 2 a, b 2 x, (blank) e');
  assert.equal(at(o, 1, 3), '=B2*2');
  assert.equal(o.events.length, 1);
  await o.events[0].undo();
  assert.equal(names(), 'xyzceaf');
  await o.events[0].redo();
  const ws = (await saved(o)).getWorksheet('Data');
  assert.deepEqual([2, 3, 4, 5, 6, 7, 8].map((k) => ws.getCell(k, 3).value).join(''), 'cyfzaxe');
  for (const more of [[], [{ col: 1 }], [{ col: -1, desc: true }], 'x', Array(8).fill({ col: 1, desc: true })]) {
    assert.equal(host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent: { ...intent, more } }, 'sheet').ok, false, JSON.stringify(more));
  }
  assert.equal(host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent: { ...intent, sheetId: 'csv' } }, 'csv').ok, false, 'a csv file has its own sort');
  assert.equal((await send(o, { ...intent, more: [{ col: 9, desc: false }] })).accepted, false, 'a column outside the range');
});

test('link: a merged area, a new sheet, a prefix-free sheet; what is refused', async () => {
  const o = await openBook((ws) => {
    ws.addRow(['m', null, { formula: '1+1', result: 2 }, { formula: 'HYPERLINK("https://x.example","x")', result: 'x' }]);
    ws.mergeCells('A1:B1');
    ws.pageSetup.printArea = undefined;
  }, (xml) => xml.replace(/ xmlns:r="[^"]*"/, ''));
  assert.equal((await send(o, link(0, 1, 'https://m.example'))).accepted, true);
  assert.equal(linkAt(o, 0, 0), 'https://m.example', 'the first cell of the area has the link');
  for (const [i, why] of [
    [link(5, 0, 'javascript:alert(1)'), /web address/], [link(5, 0, 'file:///c:/x.txt'), /web address/], [link(5, 0, '..\\x.xlsx'), /web address/],
    [link(5, 0, 'https://'), /web address/], [link(5, 0, `https://a.example/${'x'.repeat(2100)}`), /web address/], [link(5, 0, '#Nope!A1'), /no sheet/], [link(5, 0, '#nope'), /web address/],
    [link(0, 3, 'https://a.example'), /HYPERLINK/], [link(0, 3, null), /HYPERLINK/],
  ]) {
    const res = await send(o, i);
    assert.equal(res.accepted, false, i.target);
    assert.match(res.reason, why);
  }
  assert.equal((await send(o, { kind: 'sheetAdd', index: 1, name: 'New' })).accepted, true);
  assert.equal((await send(o, { ...link(0, 0, 'https://n.example'), sheetId: 's2' })).accepted, true);
  const wb = await saved(o);
  assert.equal(wb.getWorksheet('Data').getCell('A1').hyperlink, 'https://m.example');
  assert.equal(wb.getWorksheet('New').getCell('A1').hyperlink, 'https://n.example');
  for (const bad of [{ target: 5 }, { target: undefined }, { r: -1 }, { c: 16384 }, { text: 3 }, { target: 'x'.repeat(5000) }]) {
    assert.equal(host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent: { ...link(0, 0, 'https://a.example'), ...bad } }, 'sheet').ok, false, JSON.stringify(bad).slice(0, 40));
  }
});

// ===== remove duplicates, change text =====

test('remove duplicates: rows, formulas and links follow, sums are calculated; undo, redo, save and open again', async () => {
  const o = await openBook((ws) => {
    ws.addRow(['Name', 'Qty', 'Twice']);
    [['a', 1], ['b', 2], ['A', 1], ['a', 3], ['b', 2], [null, null], ['c', 4]].forEach(([name, qty], k) => ws.addRow([name, qty, k === 5 ? null : { formula: `B${k + 2}*2`, result: qty * 2 }]));
    ws.getCell('A10').value = { formula: 'SUM(B2:B8)', result: 13 };
    ws.getCell('A2').value = { text: 'a', hyperlink: 'https://a.example' };
    ws.getCell('A6').value = { text: 'b', hyperlink: 'https://gone.example' };
  });
  const rows = () => Array.from({ length: 8 }, (_, r) => [0, 1, 2].map((c) => at(o, r, c)));
  const before = rows();
  const intent = { kind: 'dedupe', sheetId: 's1', range: rg(0, 0, 7, 2), header: true };
  const r = await send(o, intent);
  assert.equal(r.accepted, true, r.reason);
  assert.equal(r.done, 'Removed 2 duplicate rows.');
  assert.equal(o.events.length, 1);
  const none = [undefined, undefined, undefined];
  const after = [['Name', 'Qty', 'Twice'], ['a', 1, '=B2*2'], ['b', 2, '=B3*2'], ['a', 3, '=B4*2'], none, ['c', 4, '=B6*2'], none, none];
  assert.deepEqual(rows(), after);
  assert.equal(o.doc.model.cellState('s1', 9, 0).value.v, 10);
  await o.events[0].undo();
  assert.deepEqual(rows(), before);
  assert.equal(o.doc.model.cellState('s1', 9, 0).value.v, 13);
  assert.equal(linkAt(o, 5, 0), 'https://gone.example');
  await o.events[0].redo();
  assert.deepEqual(rows(), after);
  const again = await send(o, intent);
  assert.deepEqual([again.accepted, again.done, o.events.length], [true, 'There are no duplicate rows.', 1]);
  await saved(o);
  assert.deepEqual(await targets(o), ['https://a.example']);
  o.doc = (await reopen(o.uri)).doc;
  assert.deepEqual(rows(), after);
  assert.equal(o.doc.model.cellState('s1', 9, 0).value.v, 10);
  assert.deepEqual([1, 2, 3, 5].map((k) => o.doc.model.cellState('s1', k, 2).value.v), [2, 4, 6, 8]);
});

test('remove duplicates: a shared formula whose first cell goes, and duplicates at the end', async () => {
  const o = await openBook((ws) => {
    [[1, 1], [1, 1], [2, 1], [3, 1], [3, 1]].forEach((v) => ws.addRow(v));
    ws.getCell('C2').value = { formula: 'A2+B2', result: 2, ref: 'C2:C5', shareType: 'shared' };
    [[3, 3], [4, 4], [5, 4]].forEach(([k, result]) => (ws.getCell(`C${k}`).value = { sharedFormula: 'C2', result }));
    ws.getCell('C1').value = 2;
  });
  let r = await send(o, { kind: 'dedupe', sheetId: 's1', range: rg(0, 0, 4, 2), header: false });
  assert.equal(r.accepted, true, r.reason);
  const rows = () => [0, 1, 2, 3, 4].map((k) => [at(o, k, 0), at(o, k, 2)]);
  const after = [[1, 2], [2, '=A2+B2'], [3, '=A3+B3'], [undefined, undefined], [undefined, undefined]];
  assert.deepEqual(rows(), after);
  await saved(o);
  o.doc = (await reopen(o.uri)).doc;
  assert.deepEqual(rows(), after);
  const p = await openBook((ws) => [['x'], ['y'], ['X']].forEach((v) => ws.addRow(v)));
  r = await send(p, { kind: 'dedupe', sheetId: 's1', range: rg(0, 0, 2, 0), header: false });
  assert.equal(r.done, 'Removed 1 duplicate row.');
  await saved(p);
  p.doc = (await reopen(p.uri)).doc;
  assert.deepEqual([0, 1, 2].map((k) => at(p, k, 0)), ['x', 'y', undefined]);
});

test('remove duplicates: refused with a reason', async () => {
  const fill = (ws) => [['x', 1], ['y', 2], ['x', 1]].forEach((v) => ws.addRow(v));
  const no = async (build, range, why) => {
    const o = await openBook(build);
    const r = await send(o, { kind: 'dedupe', sheetId: 's1', range, header: false });
    assert.equal(r.accepted, false);
    assert.match(r.reason, why);
    assert.doesNotMatch(r.reason, /sort/i);
  };
  await no(fill, rg(0, 0, 2, 0), /outside the range\. Select all the columns/);
  await no((ws) => (fill(ws), ws.mergeCells('A1:B1')), rg(0, 0, 2, 1), /The range contains merged cells/);
  await no((ws) => (fill(ws), (ws.getRow(2).hidden = true)), rg(0, 0, 2, 1), /rows are hidden/);
  await no((ws) => (fill(ws), (ws.getCell('B3').note = 'n')), rg(0, 0, 2, 1), /has a note/);
  await no((ws) => (fill(ws), (ws.getCell('B3').value = { formula: 'NOT_KNOWN(A1)' })), rg(0, 0, 2, 1), /not sure of the results/);
  for (const bad of [{ range: undefined }, { header: 1 }, { sheetId: 'csv' }]) {
    assert.equal(host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent: { kind: 'dedupe', sheetId: 's1', range: rg(0, 0, 2, 1), header: false, ...bad } }, 'sheet').ok, false);
  }
});

test('change text: trim and case of typed texts only; formulas that use them are calculated; undo, save', async () => {
  const o = await openBook((ws) => {
    ws.addRow(["  o'neil  van DYKE ", 5, { formula: 'UPPER(A1)&"x"', result: 'old' }, ' 007 ', '   ', 'éA straße']);
    ws.getCell('A2').value = { richText: [{ text: 'a' }, { text: 'b', font: { bold: true } }] };
  });
  const change = (how, ranges = [rg(0, 0, 0, 5)]) => send(o, { kind: 'changeText', sheetId: 's1', ranges, how });
  const row = () => [0, 1, 2, 3, 4, 5].map((c) => at(o, 0, c));
  let r = await change('trim');
  assert.equal(r.accepted, true, r.reason);
  assert.equal(r.done, 'Changed 3 cells.');
  assert.deepEqual(row(), ["o'neil  van DYKE", 5, '=UPPER(A1)&"x"', '007', undefined, 'éA straße']);
  assert.equal(o.doc.model.cellState('s1', 0, 2).value.v, "O'NEIL  VAN DYKEx");
  assert.equal((await change('proper')).done, 'Changed 2 cells.');
  assert.deepEqual([at(o, 0, 0), at(o, 0, 5)], ["O'neil  Van Dyke", 'Éa Straße']);
  assert.equal((await change('proper')).done, 'No text had to change.');
  assert.equal((await change('upper', [rg(0, 5)])).done, 'Changed 1 cell.');
  assert.equal(at(o, 0, 5), 'ÉA STRASSE');
  assert.equal((await change('lower')).done, 'Changed 2 cells.');
  assert.equal(o.events.length, 4);
  r = await change('upper', [rg(1, 0)]);
  assert.match(r.reason, /mixed formatting/);
  const ws = (await saved(o)).getWorksheet('Data');
  assert.deepEqual(['A1', 'D1', 'E1', 'F1'].map((k) => ws.getCell(k).value), ["o'neil  van dyke", '007', null, 'éa strasse']);
  for (const e of o.events.slice().reverse()) await e.undo();
  assert.deepEqual(row(), ["  o'neil  van DYKE ", 5, '=UPPER(A1)&"x"', ' 007 ', '   ', 'éA straße']);
  for (const bad of [{ how: 'x' }, { ranges: [] }, { sheetId: 'csv' }]) {
    assert.equal(host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent: { kind: 'changeText', sheetId: 's1', ranges: [rg(0, 0)], how: 'trim', ...bad } }, 'sheet').ok, false);
  }
});

// ===== note =====

const note = (r, c, text) => ({ kind: 'note', sheetId: 's1', r, c, text });
const noteAt = (o, r, c) => o.doc.model.getRows(0, r, r + 1).rows.find((x) => x.r === r)?.cells.find((x) => x.c === c)?.note;
/** The notes in the comments part `no` of the saved file: {address: text}. */
const fileNotes = async (o, no = 1) => {
  const xml = await part(o, `xl/comments${no}.xml`);
  return Object.fromEntries([...xml.matchAll(/<comment ref="([^"]*)"[\s\S]*?<\/comment>/g)].map((m) => [m[1], [...m[0].matchAll(/<t(?: [^>]*)?>([\s\S]*?)<\/t>/g)].map((x) => x[1]).join('')]));
};
const reopen = async (uri) => {
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, {}, token);
  const panel = T.createPanel();
  provider.resolveCustomEditor(doc, panel, token);
  panel.send({ type: 'ready' });
  await waitFor(() => doc.model, 5000, 'model');
  return { uri, provider, doc, panel };
};

test('note: a sheet without notes gets them: add, change, delete, undo, redo, save and open again', async () => {
  const o = await openBook((ws) => {
    ws.addRow(['a', 1]);
    ws.addRow([{ formula: 'B1*2', result: 2 }]);
  });
  for (const i of [note(0, 0, 'First\r\nline 2 <b> & "x"'), note(1, 0, 'On a formula'), note(9, 5, ' spaces _x0041_ '), note(0, 1, 'gone')]) {
    const res = await send(o, i);
    assert.equal(res.accepted, true, res.reason);
  }
  assert.equal(noteAt(o, 0, 0), 'First\nline 2 <b> & "x"');
  assert.equal(noteAt(o, 9, 5), ' spaces _x0041_ ', 'an empty cell far below');
  assert.equal(at(o, 1, 0), '=B1*2');
  assert.equal((await send(o, note(0, 1, null))).accepted, true);
  assert.equal(noteAt(o, 0, 1), undefined);
  assert.equal((await send(o, note(0, 0, 'Second'))).accepted, true);
  assert.equal(o.events.length, 6);
  await o.events[5].undo();
  assert.equal(noteAt(o, 0, 0), 'First\nline 2 <b> & "x"');
  await o.events[4].undo();
  assert.equal(noteAt(o, 0, 1), 'gone');
  await o.events[4].redo();
  await o.events[5].redo();
  await saved(o);
  assert.deepEqual(await fileNotes(o), { A1: 'Second', A2: 'On a formula', F10: ' spaces _x005F_x0041_ ' });
  assert.match(await part(o, SHEET1), /<legacyDrawing r:id="rId2"\/>/);
  assert.match(await part(o, '[Content_Types].xml'), /<Default Extension="vml" [^>]*vmlDrawing"\/>.*<Override PartName="\/xl\/comments1.xml" [^>]*comments\+xml"\/>/s);
  assert.equal((await part(o, 'xl/drawings/vmlDrawing1.vml')).match(/<x:ClientData ObjectType="Note">/g).length, 3);
  const b = await reopen(o.uri);
  assert.equal(noteAt(b, 0, 0), 'Second');
  // The saved file again: the parts are changed, not made.
  const c = { ...b, events: [] };
  for (const i of [note(0, 0, null), note(1, 0, null), note(9, 5, 'last'), note(3, 3, 'new')]) assert.equal((await send(c, i)).accepted, true);
  await saved(c);
  assert.deepEqual(await fileNotes(c), { D4: 'new', F10: 'last' });
  for (const i of [note(9, 5, null), note(3, 3, null)]) assert.equal((await send(c, i)).accepted, true);
  await saved(c);
  assert.deepEqual(await fileNotes(c), {});
  assert.doesNotMatch(await part(c, 'xl/drawings/vmlDrawing1.vml'), /ObjectType="Note"/);
});

test('note: Excel notes keep their author line and box, the other notes stay as they are; undo after a save', async () => {
  const o = await openBook((ws) => {
    ws.getCell('A1').value = 1;
    ws.getCell('A1').note = { texts: [{ font: { bold: true, size: 9 }, text: 'Ann:' }, { font: { size: 9 }, text: '\nold' }], margins: { insetmode: 'custom', inset: [0.1, 0.1, 0.1, 0.1] } };
    ws.getCell('B2').note = 'keep me';
  });
  const before = await part(o, 'xl/comments1.xml');
  const box = await part(o, 'xl/drawings/vmlDrawing1.vml');
  assert.equal((await send(o, note(0, 0, 'Ann:\nnew text'))).accepted, true);
  await saved(o);
  const after = await part(o, 'xl/comments1.xml');
  assert.equal(await part(o, 'xl/drawings/vmlDrawing1.vml'), box);
  assert.match(after, /<b\/>.*Ann:<\/t><\/r><r>.*\nnew text<\/t>/s);
  const keep = (xml) => /<comment ref="B2"[\s\S]*?<\/comment>/.exec(xml)[0];
  assert.equal(keep(after), keep(before));
  await o.events[0].undo();
  assert.equal(noteAt(o, 0, 0), 'Ann:\nold');
  await saved(o);
  assert.deepEqual(await fileNotes(o), { A1: 'Ann:\nold', B2: 'keep me' });
});

test('note: follows its cell through inserted rows and a sort; two sheets; a sheet with a link and a table of its own parts', async () => {
  const o = await openBook((ws, wb) => {
    for (const v of ['c', 'a', 'b']) ws.addRow([v]);
    ws.getCell('C21').value = { text: 'x', hyperlink: 'https://x.example' };
    ws.addTable({ name: 'T', ref: 'E21', headerRow: true, columns: [{ name: 'h' }], rows: [[1]] });
    wb.addWorksheet('Two').getCell('A1').value = 1;
  });
  assert.equal((await send(o, note(0, 0, 'of c'))).accepted, true);
  assert.equal((await send(o, { ...note(0, 0, 'second sheet'), sheetId: 's2' })).accepted, true);
  assert.equal((await send(o, link(2, 0, 'https://b.example'))).accepted, true);
  let r = await send(o, { kind: 'insertRows', sheetId: 's1', at: 0, count: 2 });
  assert.equal(r.accepted, true, r.reason);
  assert.equal((await send(o, note(3, 0, 'of a'))).accepted, true);
  r = await send(o, { kind: 'sort', sheetId: 's1', range: rg(2, 0, 4, 0), key: 0, desc: false, header: false });
  assert.equal(r.accepted, true, r.reason);
  assert.deepEqual([2, 3, 4].map((k) => [at(o, k, 0), noteAt(o, k, 0)]), [['a', 'of a'], ['b', undefined], ['c', 'of c']]);
  r = await send(o, { kind: 'deleteRows', sheetId: 's1', at: 4, count: 1 });
  assert.match(r.reason, /Row 5 has notes\. Delete it first\./);
  assert.equal((await send(o, { kind: 'sheetDuplicate', sheetId: 's2' })).accepted, false, 'the copy would lose the notes');
  assert.equal((await send(o, note(4, 0, null))).accepted, true);
  r = await send(o, { kind: 'deleteRows', sheetId: 's1', at: 4, count: 1 });
  assert.equal(r.accepted, true, r.reason);
  await saved(o);
  assert.deepEqual(await fileNotes(o), { A3: 'of a' });
  assert.deepEqual(await fileNotes(o, 2), { A1: 'second sheet' });
  while (o.events.length) await o.events.pop().undo();
  assert.equal(noteAt(o, 0, 0), undefined);
  await saved(o);
  assert.equal(await JSZip.loadAsync(fs.readFileSync(o.uri.fsPath)).then((z) => z.file('xl/comments1.xml')), null, 'the file as it was');
});

test('note: a merged area, a new sheet, a sheet without the r prefix; what is refused', async () => {
  const o = await openBook((ws) => {
    ws.addRow(['m']);
    ws.mergeCells('A1:B2');
  }, (xml) => xml.replace(/ xmlns:r="[^"]*"/, ''));
  assert.equal((await send(o, note(1, 1, 'of the area'))).accepted, true);
  assert.equal(noteAt(o, 0, 0), 'of the area');
  assert.equal((await send(o, { kind: 'sheetAdd', index: 1, name: 'New' })).accepted, true);
  const last = await send(o, { ...note(0, 16383, 'the last column'), sheetId: 's2' });
  assert.equal(last.accepted, true, last.reason);
  const wb = await saved(o);
  assert.equal(wb.getWorksheet('Data').getCell('A1').note.texts[0].text, 'of the area');
  assert.deepEqual(await fileNotes(o, 2), { XFD1: 'the last column' });
  const before = o.events.length;
  assert.equal((await send(o, note(0, 0, 'of the area'))).accepted, true);
  assert.equal((await send(o, note(5, 5, null))).accepted, true);
  assert.equal(o.events.length, before, 'nothing changed: nothing to undo');
  for (const text of ['', ' \n ', 'a\u0001b', 'a\ud800b']) assert.equal((await send(o, note(5, 5, text))).accepted, false, JSON.stringify(text));
  for (const bad of [{ text: 5 }, { text: undefined }, { r: -1 }, { c: 16384 }, { text: 'x'.repeat(32768) }]) {
    assert.equal(host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent: { ...note(0, 0, 'x'), ...bad } }, 'sheet').ok, false, JSON.stringify(bad).slice(0, 40));
  }
  const p = await openBook((ws) => {
    ws.addRow(['p']);
    ws.protect('x', {});
  });
  assert.match((await send(p, note(0, 0, 'x'))).reason, /protected/);
});

test('note: a sheet with a picture in its page header: the note gets a drawing of its own', async () => {
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const HEADER_VML = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="CH" style="width:10pt"><v:imagedata o:title="logo"/></v:shape></xml>';
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('Data').addRow([1]);
  const zip = await JSZip.loadAsync(Buffer.from(await wb.xlsx.writeBuffer()));
  zip.file(SHEET1, (await zip.file(SHEET1).async('string')).replace('</worksheet>', '<legacyDrawingHF r:id="rId9"/></worksheet>'));
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="${REL}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>`);
  zip.file('xl/drawings/vmlDrawing1.vml', HEADER_VML);
  const types = await zip.file('[Content_Types].xml').async('string');
  zip.file('[Content_Types].xml', types.replace(/(<Types[^>]*>)/, '$1<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'));
  const o = { ...(await reopen(writeTmp(`more-${++n}.xlsx`, await zip.generateAsync({ type: 'nodebuffer' })))), events: [] };
  assert.equal((await send(o, note(0, 0, 'hello'))).accepted, true);
  await saved(o);
  assert.match(await part(o, SHEET1), /<legacyDrawing r:id="[^"]+"\/><legacyDrawingHF r:id="rId9"\/>/);
  assert.equal(await part(o, 'xl/drawings/vmlDrawing1.vml'), HEADER_VML);
  assert.match(await part(o, 'xl/drawings/vmlDrawing2.vml'), /ObjectType="Note"/);
  // Now the sheet has both drawings: the next note goes to the one of the notes.
  assert.equal((await send(o, note(3, 0, 'second'))).accepted, true);
  await saved(o);
  assert.equal(await part(o, 'xl/drawings/vmlDrawing1.vml'), HEADER_VML);
  assert.deepEqual(await fileNotes(o), { A1: 'hello', A4: 'second' });
});

test('note: shapes without content in the drawing of the notes stay, and 20,000 of them do not slow the save down', async () => {
  const o = await openBook((ws) => {
    ws.addRow([1, 2]);
    ws.getCell('A1').note = 'hi';
  });
  const zip = await JSZip.loadAsync(fs.readFileSync(o.uri.fsPath));
  const VML = 'xl/drawings/vmlDrawing1.vml';
  zip.file(VML, (await zip.file(VML).async('string')).replace(/(<v:shape )/, `${'<v:shape id="x"/>'.repeat(20000)}$1`));
  const p = { ...(await reopen(writeTmp(`more-${++n}.xlsx`, await zip.generateAsync({ type: 'nodebuffer' })))), events: [] };
  assert.equal((await send(p, note(0, 0, null))).accepted, true);
  assert.equal((await send(p, note(0, 1, 'x'))).accepted, true);
  const start = Date.now();
  await saved(p);
  assert.ok(Date.now() - start < 3000, `${Date.now() - start} ms`);
  assert.equal((await part(p, VML)).split('<v:shape id="x"/>').length, 20001);
  assert.deepEqual(await fileNotes(p), { B1: 'x' });
});

test('note: a thousand notes are cut and saved in seconds; a note made again after Delete is a new one', async () => {
  const o = await openBook((ws) => {
    for (let r = 1; r <= 1000; r++) {
      ws.getCell(r, 1).value = r;
      ws.getCell(r, 1).note = { texts: [{ font: { bold: true }, text: `n${r}` }] };
    }
  });
  assert.equal((await send(o, note(999, 0, null))).accepted, true);
  assert.equal((await send(o, note(999, 0, 'again'))).accepted, true);
  assert.equal((await send(o, { kind: 'moveCells', sheetId: 's1', from: rg(0, 0, 998, 0), r: 0, c: 3 })).accepted, true);
  const start = Date.now();
  await saved(o);
  assert.ok(Date.now() - start < 12000, `${Date.now() - start} ms`);
  const notes = await fileNotes(o);
  assert.deepEqual([Object.keys(notes).length, notes.D1, notes.D999, notes.A1000, notes.A1], [1000, 'n1', 'n999', 'again', undefined]);
  assert.doesNotMatch(/<comment ref="A1000"[\s\S]*?<\/comment>/.exec(await part(o, 'xl/comments1.xml'))[0], /<b\/>/);
});
