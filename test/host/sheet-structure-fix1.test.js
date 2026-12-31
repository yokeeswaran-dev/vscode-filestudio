// p18-s4a fix round 1: an edit the host accepts can be saved, and its hot-exit backup can be restored; what the save
// refuses is blocked when the edit is made. Each case goes edit(s) -> backup + restore -> save -> reopen.
'use strict';
const { test, beforeEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const { T, host, extensionUri, token, writeTmp, lastOf, waitFor } = require('./load-host');

const api = host.createTestApi();
beforeEach(() => T.reset());

let counter = 0;
let editId = 9000;

/** Data!A1:B5 = r, 't' + r; Two!A1 = 'two'; Three!A1 = 3. */
async function bookBytes(fill, patchXml) {
  const wb = new ExcelJS.Workbook();
  const d = wb.addWorksheet('Data');
  for (let r = 1; r <= 5; r++) {
    d.getCell(r, 1).value = r;
    d.getCell(r, 2).value = `t${r}`;
  }
  wb.addWorksheet('Two').getCell('A1').value = 'two';
  wb.addWorksheet('Three').getCell('A1').value = 3;
  if (fill) fill(wb);
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  if (patchXml) await patchXml(zip);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function openUri(uri, context = {}) {
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, context, token);
  const events = [];
  doc.onDidChange((e) => {
    if (typeof e.undo === 'function') events.push(e);
  });
  const panel = T.createPanel();
  provider.resolveCustomEditor(doc, panel, token);
  panel.send({ type: 'ready' });
  await waitFor(() => lastOf(panel, 'init'), 30000, 'init');
  return { uri, doc, panel, events };
}
const openBytes = async (bytes) => openUri(writeTmp(`fix1-${++counter}.xlsx`, bytes));

async function send(o, intent) {
  const id = ++editId;
  if (intent.kind === 'sheetDelete') api.answer('sheetDelete', 'Delete');
  o.panel.send({ type: 'edit', editId: id, baseVersion: o.doc.versions.version, intent });
  return waitFor(() => o.panel.posted.find((m) => m.type === 'editResult' && m.editId === id), 30000, `editResult of ${intent.kind}`);
}

async function reopen(uri) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(fs.readFileSync(uri.fsPath));
  return wb;
}

/** Runs the steps ('save', 'undo' or an intent, all accepted); then backup + restore, and save. Returns the saved workbook. */
async function runSaved(bytes, steps) {
  const o = await openBytes(bytes);
  for (const s of steps) {
    if (s === 'save') await o.doc.save(token);
    else if (s === 'undo') await o.events.at(-1).undo();
    else {
      const r = await send(o, s);
      assert.equal(r.accepted, true, `${s.kind}: ${r.reason}`);
    }
  }
  assert.equal(o.doc.hasUnsavedChanges, true);
  const dest = o.uri.with({ path: `${o.uri.path}.bak1` });
  await o.doc.backup(dest, token);
  T.logLines.length = 0;
  const restored = await openUri(o.uri, { backupId: dest.toString() });
  assert.deepEqual(T.logLines.filter((l) => /could not be restored/.test(l)), []);
  assert.equal(restored.doc.hasUnsavedChanges, true, 'the restored document has the unsaved work');
  await o.doc.save(token);
  assert.equal(o.doc.hasUnsavedChanges, false);
  // What was saved is what the grid shows, and what the restored backup shows.
  const shown = (doc) => doc.model.getMeta().sheets.map((s, i) => [s.name, s.tabColor ?? null, doc.model.getRows(i, 0, 20).rows.map((row) => [row.r, row.cells.filter((c) => c.t !== 'z').map((c) => [c.c, c.v, c.f ?? null])]).filter(([, c]) => c.length)]);
  const again = await openUri(o.uri);
  assert.deepEqual(shown(again.doc), shown(o.doc), 'display == saved file');
  assert.deepEqual(shown(restored.doc), shown(o.doc), 'display == restored backup');
  return reopen(o.uri);
}

/** The intent is refused and changes nothing. */
async function refused(bytes, intent, code, reason) {
  const o = await openBytes(bytes);
  const r = await send(o, intent);
  assert.equal(r.accepted, false, `${intent.kind} ${intent.sheetId} must be refused (the save cannot write it)`);
  assert.equal(r.code, 'blocked');
  assert.match(r.reason, reason);
  assert.equal(o.doc.hasUnsavedChanges, false);
  return r;
}

const set = (sheetId, r, c, text) => ({ kind: 'setCells', sheetId, cells: [[r, c, text]] });
const bold = (sheetId, r0, c0, r1 = r0, c1 = c0) => ({ kind: 'style', sheetId, ranges: [{ r0, c0, r1, c1 }], delta: { bold: true } });
const axis = (kind, sheetId = 's1', at = 0, count = 1) => ({ kind, sheetId, at, count });
const sortDesc = (sheetId = 's1') => ({ kind: 'sort', sheetId, range: { r0: 0, c0: 0, r1: 4, c1: 1 }, key: 0, desc: true, header: false });
const rename = (sheetId, name = 'Zed') => ({ kind: 'sheetRename', sheetId, name });
const del = (sheetId) => ({ kind: 'sheetDelete', sheetId });
const dup = (sheetId) => ({ kind: 'sheetDuplicate', sheetId });
const add = (index) => ({ kind: 'sheetAdd', index });

// ===== a cell or format edit, then a structural edit =====

const MOVES = {
  'insert rows above': [axis('insertRows'), (ws) => [ws.getCell('A4'), ws.getCell('C4')]],
  'insert a column before': [axis('insertCols'), (ws) => [ws.getCell('B3'), ws.getCell('D3')]],
  'delete a row above': [axis('deleteRows'), (ws) => [ws.getCell('A2'), ws.getCell('C2')]],
  'delete the row itself': [axis('deleteRows', 's1', 2), null],
  sort: [{ ...sortDesc(), range: { r0: 0, c0: 0, r1: 4, c1: 2 } }, (ws) => [ws.getCell('A1'), ws.getCell('C1')]],
  'rename the sheet': [rename('s1'), (ws) => [ws.getCell('A3'), ws.getCell('C3')]],
};
for (const [name, [move, at]] of Object.entries(MOVES)) {
  for (const between of [[], ['save']]) {
    test(`type + format, ${between.length ? 'save, ' : ''}${name}: saves and restores`, async () => {
      const wb = await runSaved(await bookBytes(), [set('s1', 2, 0, '99'), bold('s1', 2, 0), set('s1', 2, 2, '=A3*2'), ...between, move]);
      if (!at) return;
      const [value, formula] = at(wb.worksheets[0]);
      assert.equal(value.value, 99);
      assert.equal(value.font?.bold, true);
      assert.equal(formula.value.formula, `${value.address}*2`);
    });
  }
}

test('type on a sheet, delete that sheet; a typed formula follows the rename of the sheet it names', async () => {
  let wb = await runSaved(await bookBytes(), [set('s3', 0, 0, '9'), bold('s3', 1, 1), del('s3')]);
  assert.deepEqual(wb.worksheets.map((s) => s.name), ['Data', 'Two']);
  wb = await runSaved(await bookBytes(), [set('s2', 2, 2, '=Data!A1'), rename('s1', 'My Facts')]);
  assert.equal(wb.getWorksheet('Two').getCell('C3').value.formula, "'My Facts'!A1");
});

test('several moves, an edit of the same place after them, an undo: only the last state of a cell is checked', async () => {
  const wb = await runSaved(await bookBytes(), [
    set('s1', 0, 0, '50'), axis('insertRows', 's1', 0, 2), set('s1', 0, 0, '60'), axis('insertCols'), set('s1', 2, 1, '70'), sortDesc('s2'), axis('deleteRows', 's1', 0), 'undo',
  ].filter((s) => s.kind !== 'sort'));
  const ws = wb.getWorksheet('Data');
  assert.deepEqual([ws.getCell('B1').value, ws.getCell('B3').value], [60, 70]);
});

test('type, then Replace All over the workbook changes the typed cell: saves', async () => {
  const wb = await runSaved(await bookBytes(), [
    set('s1', 0, 2, 'cat'), set('s2', 0, 2, 'cat'),
    { kind: 'replaceAll', query: { scope: 'workbook', text: 'cat', matchCase: false, regex: false, wholeCell: false, lookIn: 'values' }, replace: 'dog' },
  ]);
  assert.deepEqual([wb.getWorksheet('Data').getCell('C1').value, wb.getWorksheet('Two').getCell('C1').value], ['dog', 'dog']);
});

test('the check still finds a wrong cell after a move (V3): nothing is written', async () => {
  const o = await openBytes(await bookBytes());
  host.sheetEditHooks.afterApply = (plan) => {
    plan.after.ops.at(-1).cells[0][2].value = { t: 'n', v: 98 };
  };
  try {
    await send(o, set('s1', 2, 0, '99'));
  } finally {
    delete host.sheetEditHooks.afterApply;
  }
  await send(o, axis('insertRows'));
  const before = fs.readFileSync(o.uri.fsPath);
  await assert.rejects(o.doc.save(token), /check V3 failed/);
  assert.ok(T.logLines.some((l) => /Data!A4 holds n:98, expected n:99/.test(l)), 'the moved cell is the one checked');
  assert.ok(before.equals(fs.readFileSync(o.uri.fsPath)));
});

// ===== a new sheet after a deleted one =====

for (const [name, steps, names] of [
  ['delete a middle sheet, add', [del('s2'), add(2)], ['Data', 'Three', 'Sheet3']],
  ['delete the last sheet, add', [del('s3'), add(2)], ['Data', 'Two', 'Sheet3']],
  ['delete the last sheet, duplicate', [del('s3'), dup('s1')], ['Data', 'Data (2)', 'Two']],
  ['delete, save, add', [del('s2'), 'save', add(1)], ['Data', 'Sheet3', 'Three']],
  ['delete, add, delete it, add', [del('s2'), add(2), del('s4'), add(0)], ['Sheet3', 'Data', 'Three']],
]) {
  test(`${name}: saves and restores`, async () => {
    const wb = await runSaved(await bookBytes(), steps);
    assert.deepEqual(wb.worksheets.map((s) => s.name), names);
  });
}

// ===== what the save refuses is blocked at the edit =====

const STRUCTURAL = (id) => [axis('insertRows', id, 2), axis('deleteRows', id, 3), axis('insertCols', id), axis('deleteCols', id, 3), { ...sortDesc(id) }, rename(id), del(id), dup(id)];

test('a workbook with a very large sheet: structural edits of every sheet are refused; other edits save', async () => {
  const wb = new ExcelJS.Workbook();
  const big = wb.addWorksheet('Big');
  for (let r = 1; r <= 30000; r++) big.addRow([r, `t${r}`, r * 1.5, r % 7]);
  wb.addWorksheet('Small').addRow([1]);
  wb.addWorksheet('Third').addRow([1]);
  const bytes = Buffer.from(await wb.xlsx.writeBuffer());
  const o = await openBytes(bytes);
  for (const intent of [...STRUCTURAL('s2'), ...STRUCTURAL('s1')]) {
    const r = await send(o, intent);
    assert.equal(r.accepted, false, `${intent.kind} ${intent.sheetId}`);
    assert.match(r.reason, /very large sheet/);
  }
  assert.equal(o.doc.hasUnsavedChanges, false);
  for (const intent of [set('s1', 5, 0, '7'), bold('s2', 0, 0), add(1), { kind: 'sheetMove', sheetId: 's3', index: 0 }]) assert.equal((await send(o, intent)).accepted, true, intent.kind);
  await o.doc.save(token);
});

test('a sheet that grows past the size of a very large sheet in this session still saves its structural edits', async () => {
  const old = host.lazyTuning.sheetBytes;
  const o = await openBytes(await bookBytes());
  host.lazyTuning.sheetBytes = 20_000;
  try {
    const cells = Array.from({ length: 1000 }, (_, k) => [10 + k, 0, String(1000000 + k)]);
    assert.equal((await send(o, { kind: 'setCells', sheetId: 's1', cells })).accepted, true);
    assert.equal((await send(o, axis('insertRows'))).accepted, true);
    await o.doc.save(token);
  } finally {
    host.lazyTuning.sheetBytes = old;
  }
  assert.equal((await reopen(o.uri)).getWorksheet('Data').getCell('A12').value, 1000000);
});

test('a sheet with a link, a note or printer settings cannot be duplicated (blocked at the edit); a plain sheet can', async () => {
  const text = /cannot be duplicated in FileStudio yet/;
  await refused(await bookBytes((wb) => (wb.getWorksheet('Data').getCell('D1').value = { text: 'l', hyperlink: 'https://example.com/' })), dup('s1'), 'blocked', text);
  const note = await bookBytes((wb) => (wb.getWorksheet('Data').getCell('D1').note = 'n'));
  await refused(note, dup('s1'), 'blocked', text);
  await refused(await bookBytes(null, async (zip) => {
    zip.file('xl/printerSettings/printerSettings1.bin', 'abc');
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings" Target="../printerSettings/printerSettings1.bin"/></Relationships>');
    zip.file('[Content_Types].xml', (await zip.file('[Content_Types].xml').async('string')).replace('<Override', '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/><Override'));
  }), dup('s1'), 'blocked', text);
  await runSaved(note, [dup('s2')]);
});

test('threaded comments anywhere in the workbook: every structural edit is refused; tab colour saves', async () => {
  const bytes = fs.readFileSync(path.join(__dirname, '../samples/xlsx-save/comments.xlsx'));
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bytes);
  const o = await openBytes(bytes);
  for (const ws of wb.worksheets) {
    for (const intent of STRUCTURAL(`s${ws.id}`)) {
      const r = await send(o, intent);
      assert.equal(r.accepted, false, `${intent.kind} ${ws.name}`);
      assert.match(r.reason, /comments|notes/);
    }
  }
  assert.equal((await send(o, { kind: 'tabColor', sheetId: 's1', argb: 'FF00FF00' })).accepted, true);
  await o.doc.save(token);
});

const X14_LIST = (formula) => '<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>' + formula + '</xm:f></x14:formula1><xm:sqref>B1</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>';
const withTail = (xml) => async (zip) => {
  const p = 'xl/worksheets/sheet2.xml';
  zip.file(p, (await zip.file(p).async('string')).replace('</worksheet>', `${xml}</worksheet>`));
};

test('a drop-down list on another sheet (x14) that uses the sheet blocks insert, delete, rename; the rest saves', async () => {
  const bytes = await bookBytes(null, withTail(X14_LIST('Data!$A$1:$A$3')));
  for (const intent of [axis('insertRows'), axis('deleteRows'), axis('insertCols'), rename('s1'), del('s1')]) {
    const r = await refused(bytes, intent, 'blocked', /refers to this sheet/);
    assert.deepEqual(r.where, ['Two']);
  }
  // Edits that do not change what the list refers to.
  for (const intent of [axis('insertRows', 's1', 4), axis('insertRows', 's3'), sortDesc(), rename('s3'), del('s3'), dup('s1'), rename('s2')]) await runSaved(bytes, [intent]);
  // The name in the check is the current one: after a rename of an unrelated sheet the list still blocks.
  const o = await openBytes(bytes);
  assert.equal((await send(o, rename('s2', 'Second'))).accepted, true);
  assert.deepEqual((await send(o, axis('insertRows'))).where, ['Second']);
});

test('an unknown extension or a data consolidation of another sheet that names the sheet blocks its structural edits', async () => {
  const ext = '<extLst><ext uri="{11111111-2222-3333-4444-555555555555}"><z:x xmlns:z="urn:z">Data</z:x></ext></extLst>';
  await refused(await bookBytes(null, withTail(ext)), axis('insertRows', 's1', 4), 'blocked', /refers to this sheet/);
  const cons = '<dataConsolidate><dataRefs count="1"><dataRef ref="A1:A3" sheet="Data"/></dataRefs></dataConsolidate>';
  await refused(await bookBytes(null, withTail(cons)), rename('s1'), 'blocked', /refers to this sheet/);
});

test('a table used by a formula of another sheet: deleting its sheet is refused', async () => {
  const bytes = await bookBytes((wb) => {
    wb.getWorksheet('Two').addTable({ name: 'Sales', ref: 'C3', headerRow: true, columns: [{ name: 'Qty' }], rows: [[1], [2]] });
    wb.getWorksheet('Three').getCell('B2').value = { formula: 'SUM(Sales[Qty])', result: 3 };
  });
  const r = await refused(bytes, del('s2'), 'blocked', /used by formulas/);
  assert.deepEqual(r.where, ['Three!B2']);
  await runSaved(bytes, [del('s1')]);
});

test('very hidden sheets are not deleted or duplicated', async () => {
  const bytes = await bookBytes((wb) => (wb.getWorksheet('Three').state = 'veryHidden'));
  await refused(bytes, del('s3'), 'blocked', /very hidden/);
  await refused(bytes, dup('s3'), 'blocked', /very hidden/);
});

// ===== array formulas, copy colour =====

test('formatting a multi-cell array formula (all, one member, the first cell) saves', async () => {
  const bytes = await bookBytes((wb) => wb.getWorksheet('Data').fillFormula('E1:E3', 'A1:A3*2', [2, 4, 6], 'array'));
  for (const intent of [bold('s1', 0, 0, 3, 4), bold('s1', 1, 4), bold('s1', 0, 4)]) {
    const wb = await runSaved(bytes, [intent]);
    const g = intent.ranges[0];
    assert.equal(wb.getWorksheet('Data').getCell(g.r1 + 1, 5).font?.bold, true);
  }
  await runSaved(bytes, [bold('s1', 0, 4, 2, 4), axis('insertRows')]);
});

test('the copy of a sheet coloured in this session shows the colour the file has', async () => {
  await runSaved(await bookBytes(), [{ kind: 'tabColor', sheetId: 's1', argb: 'FF00FF00' }, dup('s1')]);
  await runSaved(await bookBytes((wb) => (wb.getWorksheet('Data').properties.tabColor = { argb: 'FFFF0000' })), [{ kind: 'tabColor', sheetId: 's1', argb: null }, dup('s1')]);
});

// ===== messages between host and view =====

test('the invalidate of a structural edit names the edit for its sender only', async () => {
  const uri = writeTmp(`fix1-${++counter}.xlsx`, await bookBytes());
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, {}, token);
  const [a, b] = [T.createPanel(), T.createPanel()];
  for (const p of [a, b]) {
    provider.resolveCustomEditor(doc, p, token);
    p.send({ type: 'ready' });
    await waitFor(() => lastOf(p, 'init'), 5000, 'init');
  }
  await send({ panel: a, doc }, axis('insertRows'));
  assert.equal((await waitFor(() => lastOf(a, 'invalidate'), 3000, 'invalidate')).editId, editId);
  assert.equal((await waitFor(() => lastOf(b, 'invalidate'), 3000, 'invalidate')).editId, undefined);
});

test('find, filter and measure in a view without a handler for them are answered (nothing waits for ever)', async () => {
  const panel = T.createPanel();
  const session = new host.ViewerSession(panel, writeTmp(`fix1-${++counter}.xlsx`, ''), 'sheet', () => undefined);
  session.editHandlers = {};
  panel.send({ type: 'ready' });
  panel.send({ type: 'find', reqId: 1, direction: 'all', query: { scope: 's1', text: 'x', matchCase: false, regex: false, wholeCell: false, lookIn: 'values' } });
  panel.send({ type: 'filter', reqId: 2, sheetId: 's1', col: 0 });
  panel.send({ type: 'measure', reqId: 3, sheetId: 's1', axis: 'col', index: 0 });
  for (const [type, reqId] of [['findResult', 1], ['filterResult', 2], ['columnTexts', 3]]) {
    const m = await waitFor(() => panel.posted.find((x) => x.type === type && x.reqId === reqId), 3000, type);
    assert.equal(m.error, 'This action is not available.');
  }
});

// ===== merge / clear formats (0.2.2) =====

test('merge, clear formats and clear all with other edits: save, backup, restore and reopen show the same', async () => {
  const merge = (r0, c0, r1, c1) => {
    api.answer('mergeClears', 'Merge');
    return { kind: 'merge', sheetId: 's1', range: { r0, c0, r1, c1 } };
  };
  const clear = (what, r0, c0, r1 = r0, c1 = c0) => ({ kind: 'clear', sheetId: 's1', ranges: [{ r0, c0, r1, c1 }], what });
  const line = { style: 'thin', color: { argb: 'FFFF0000' } };
  const bytes = await bookBytes((wb) => {
    const ws = wb.getWorksheet('Data');
    ws.getCell('A1').font = { bold: true };
    ws.getCell('C1').border = { left: line };
    ws.getCell('C2').border = { left: line };
    ws.getRow(4).font = { italic: true };
  });
  const wb = await runSaved(bytes, [bold('s1', 1, 0), merge(0, 0, 1, 1), 'save', set('s1', 0, 0, 'kept'), clear('formats', 3, 0, 3, 3), clear('all', 4, 0), axis('insertRows', 's1', 0)]);
  const ws = wb.worksheets[0];
  assert.deepEqual([ws.getCell('A2').value, ws.getCell('B3').isMerged, ws.getCell('B3').font?.bold, ws.getCell('B3').border?.right?.style], ['kept', true, true, 'thin']);
  assert.deepEqual([ws.getCell('A5').value, ws.getCell('A5').font?.italic, ws.getCell('A6').value], [4, undefined, null]);

  // The merge itself is in the backup, and a row format comes after it.
  const wb2 = await runSaved(bytes, [merge(0, 0, 1, 1), merge(2, 3, 3, 4), { kind: 'style', sheetId: 's1', ranges: [{ r0: 2, c0: 0, r1: 2, c1: 16383 }], delta: { fill: 'FF00FF00' } }]);
  const ws2 = wb2.worksheets[0];
  assert.deepEqual([ws2.getCell('B2').isMerged, ws2.getCell('B2').border?.right?.style, ws2.getCell('A2').border?.right], [true, 'thin', undefined]);
  assert.deepEqual([ws2.getCell('D3').fill?.fgColor?.argb, ws2.getCell('E4').isMerged, ws2.getCell('E4').fill?.pattern ?? 'none'], ['FF00FF00', true, 'none']);
});

test('the edit options added later (fill, font, painter, sum, freeze, hide, link) with a structural edit: save, backup, restore and reopen show the same', async () => {
  const rg = (r0, c0, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 });
  const s = { sheetId: 's1' };
  const wb = await runSaved(await bookBytes(), [
    { kind: 'fill', ...s, from: rg(0, 0), to: rg(0, 0, 6, 0), mode: 'series' }, { kind: 'style', ...s, ranges: [rg(0, 0)], delta: { fontName: 'Georgia', fontSize: 20 } }, 'save',
    { kind: 'formatPaint', ...s, from: rg(0, 0), to: rg(1, 0) }, { kind: 'autoSum', ...s, range: rg(7, 0) }, { kind: 'link', ...s, r: 9, c: 1, target: 'https://example.com' },
    { kind: 'link', ...s, r: 10, c: 1, target: '#Data!A1' }, { kind: 'note', ...s, r: 10, c: 2, text: 'n' }, axis('insertRows', 's1', 0), { kind: 'freeze', ...s, rows: 1, cols: 0 }, { kind: 'hideLines', ...s, axis: 'row', lines: [[4, 5]], hidden: true },
  ]);
  const ws = wb.worksheets[0];
  assert.deepEqual([ws.getCell('A3').font.name, ws.getCell('A9').value.formula, ws.getCell('B11').hyperlink, ws.views[0].ySplit, ws.getRow(6).hidden], ['Georgia', 'SUM(A2:A8)', 'https://example.com', 1, true]);
});
