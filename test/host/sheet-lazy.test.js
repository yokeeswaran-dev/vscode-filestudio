// 0.2.1 host wiring of big sheets: a sheet above the size threshold loads row by row (rows are asked for with getRows),
// the 100,000-cell read-only limit does not apply to it, edits / undo / save work, and the unpacked-bytes rule (B1) counts
// what applied edits add. The threshold is lowered with host.lazyTuning so a small file takes the same path.
'use strict';
const { test, beforeEach, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const ExcelJS = require('exceljs');

const { T, host, extensionUri, token, writeTmp, lastOf, waitFor } = require('./load-host');

const DEFAULTS = { ...host.lazyTuning };
beforeEach(() => {
  T.reset();
  Object.assign(host.lazyTuning, DEFAULTS, { sheetBytes: 500, chunkRows: 40, keepRows: 150 });
});
afterEach(() => Object.assign(host.lazyTuning, DEFAULTS));

let counter = 0;

async function bookBytes(rows, cols, far) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Data');
  for (let r = 1; r <= rows; r++) sheet.getCell(r, 1).value = r === 1 ? 'head' : `v${r}`;
  if (far) sheet.getCell(far.r, far.c).value = 1;
  return Buffer.from(await workbook.xlsx.writeBuffer());
}

async function openBook(bytes) {
  const uri = writeTmp(`lz${++counter}-book.xlsx`, bytes);
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, {}, token);
  const events = [];
  doc.onDidChange((e) => {
    if (typeof e.undo === 'function') events.push(e);
  });
  const panel = T.createPanel();
  provider.resolveCustomEditor(doc, panel, token);
  panel.send({ type: 'ready' });
  const init = await waitFor(() => lastOf(panel, 'init'), 5000, 'init');
  return { uri, doc, events, panel, init };
}

let editId = 500;
async function sendEdit(o, intent) {
  const id = ++editId;
  o.panel.posted.length = 0;
  o.panel.send({ type: 'edit', editId: id, baseVersion: o.doc.versions.version, intent });
  return waitFor(() => o.panel.posted.find((m) => m.type === 'editResult' && m.editId === id), 8000, 'editResult');
}

let reqId = 900;
async function getRows(o, start, end) {
  const id = ++reqId;
  o.panel.posted.length = 0;
  o.panel.send({ type: 'getRows', reqId: id, sheet: 0, sheetId: 's1', start, end });
  return waitFor(() => o.panel.posted.find((m) => m.type === 'rows' && m.reqId === id), 8000, 'rows');
}
const textAt = (reply, r, c) => reply.rows.find((row) => row.r === r)?.cells.find((cell) => cell.c === c)?.v;

test('lazy host: a workbook with 100,000+ cells is editable when its sheet loads row by row; rows come with getRows', async () => {
  const o = await openBook(await bookBytes(300, 1, { r: 1001, c: 100 })); // used range 1001 x 100 = 100,100 cells
  assert.equal(o.init.readOnly, false);
  assert.equal(o.init.meta.sheets[0].rowCount, 1001);
  assert.equal(o.doc.gateState.block, undefined);
  assert.equal(textAt(await getRows(o, 0, 5), 2, 0), 'v3');
  assert.equal(textAt(await getRows(o, 290, 300), 295, 0), 'v296');
  const res = await sendEdit(o, { kind: 'setCells', sheetId: 's1', cells: [[1000, 99, 'far'], [3, 0, 'near']] });
  assert.equal(res.accepted, true, JSON.stringify(res) + (T.logLines ? T.logLines.join("|") : ""));
  assert.equal(textAt(await getRows(o, 1000, 1001), 1000, 99), 'far');
  assert.equal(textAt(await getRows(o, 3, 4), 3, 0), 'near');
});

test('lazy host: edit, save, reopen: the file holds the edit and the other rows are unchanged', async () => {
  const bytes = await bookBytes(400, 1);
  const o = await openBook(bytes);
  assert.equal((await sendEdit(o, { kind: 'setCells', sheetId: 's1', cells: [[250, 0, 'changed']] })).accepted, true);
  await o.doc.save(token);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(o.uri.fsPath);
  const sheet = wb.getWorksheet('Data');
  assert.equal(sheet.getCell('A251').value, 'changed');
  assert.equal(sheet.getCell('A250').value, 'v250');
  assert.equal(sheet.getCell('A400').value, 'v400');
});

test('lazy host: edit then undo = not dirty (nothing to write); redo brings it back', async () => {
  const o = await openBook(await bookBytes(400, 1));
  await sendEdit(o, { kind: 'setCells', sheetId: 's1', cells: [[10, 0, 'x']] });
  assert.equal(o.doc.hasUnsavedChanges, true);
  // scroll far away: other rows are loaded and the old ones may be evicted, the edited row stays
  for (let a = 100; a < 400; a += 20) await getRows(o, a, a + 20);
  await o.events[0].undo();
  assert.equal(o.doc.hasUnsavedChanges, false);
  assert.equal(textAt(await getRows(o, 10, 11), 10, 0), 'v11');
  await o.events[0].redo();
  assert.equal(textAt(await getRows(o, 10, 11), 10, 0), 'x');
});

test('lazy host: a request for far too many rows is refused with a text and the document stays editable', async () => {
  host.lazyTuning.maxRequestRows = 50;
  const o = await openBook(await bookBytes(400, 1));
  const res = await sendEdit(o, { kind: 'clear', sheetId: 's1', ranges: [{ r0: 0, c0: 0, r1: 300, c1: 0 }], what: 'contents' });
  assert.equal(res.accepted, false);
  assert.match(res.reason, /more than 10,000 rows|Change fewer rows/);
  assert.equal((await sendEdit(o, { kind: 'setCells', sheetId: 's1', cells: [[1, 0, 'ok']] })).accepted, true);
});

test('B1: the unpacked-bytes rule counts what applied edits add, and undo gives it back', async () => {
  Object.assign(host.lazyTuning, DEFAULTS); // a small workbook: the 25 MB rule
  const o = await openBook(await bookBytes(5, 1));
  const big = 'x'.repeat(32_000);
  const cells = (from) => Array.from({ length: 250 }, (_, i) => [from + i, 1, big]); // 8 million characters
  assert.equal((await sendEdit(o, { kind: 'setCells', sheetId: 's1', cells: cells(10) })).accepted, true);
  const refused = await sendEdit(o, { kind: 'setCells', sheetId: 's1', cells: cells(300) });
  assert.equal(refused.accepted, false);
  assert.match(refused.reason, /too large to edit safely/);
  await o.events[0].undo();
  assert.equal((await sendEdit(o, { kind: 'setCells', sheetId: 's1', cells: cells(300) })).accepted, true, 'after undo there is room again');
});

test('fix r1: an edit inside a tall merged area works when the first row of the merge is not loaded', async () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Data');
  for (let r = 1; r <= 400; r++) sheet.getCell(r, 1).value = `v${r}`;
  sheet.getCell(100, 5).value = 'master';
  sheet.mergeCells('E100:F300');
  const o = await openBook(Buffer.from(await workbook.xlsx.writeBuffer()));
  const res = await sendEdit(o, { kind: 'setCells', sheetId: 's1', cells: [[200, 4, 'in merge']] });
  assert.equal(res.accepted, true, JSON.stringify(res));
  assert.equal(textAt(await getRows(o, 99, 100), 99, 4), 'in merge');
});

// ----- fix round 2 -----

test('fix r2: a getStats probe over too many rows of a big sheet is marked unknown (not "0 cells")', async () => {
  host.lazyTuning.maxRequestRows = 50;
  const o = await openBook(await bookBytes(400, 1));
  o.panel.posted.length = 0;
  o.panel.send({ type: 'getStats', reqId: 4001, sheet: 0, sheetId: 's1', ranges: [{ r0: 1, c0: 0, r1: 399, c1: 0 }] });
  const res = await waitFor(() => o.panel.posted.find((m) => m.type === 'stats' && m.reqId === 4001), 8000, 'stats');
  assert.equal(res.stats.unknown, true);
  o.panel.posted.length = 0;
  o.panel.send({ type: 'getStats', reqId: 4002, sheet: 0, sheetId: 's1', ranges: [{ r0: 1, c0: 0, r1: 20, c1: 0 }] });
  const ok = await waitFor(() => o.panel.posted.find((m) => m.type === 'stats' && m.reqId === 4002), 8000, 'stats');
  assert.equal(ok.stats.unknown, undefined);
  assert.equal(ok.stats.count, 20);
});

test('fix r2: a row window parses at most 100 rows per chunk and the host can answer other work between chunks', async () => {
  assert.ok(DEFAULTS.chunkRows <= 100, `chunkRows is ${DEFAULTS.chunkRows} (a 60-row request must not parse 500 rows in one block)`);
  const o = await openBook(await bookBytes(400, 1));
  let ticks = 0;
  let stop = false;
  const spin = () => {
    if (stop) return;
    ticks++;
    setImmediate(spin);
  };
  spin();
  await getRows(o, 0, 300); // 300 rows = 8 chunks of 40 (the test tuning)
  stop = true;
  assert.ok(ticks >= 7, `only ${ticks} event loop turns during a window of 8 chunks`);
});

// ----- p11 (open and edit side) -----

test('p11: an edit over many rows answers with a stale range (no formatted rows), the rows come back with getRows; undo does the same', async () => {
  const o = await openBook(await bookBytes(900, 1));
  const cells = Array.from({ length: 700 }, (_, i) => [100 + i, 0, `n${i}`]);
  const res = await sendEdit(o, { kind: 'setCells', sheetId: 's1', cells });
  assert.equal(res.accepted, true, JSON.stringify(res));
  assert.equal(res.patches, undefined, 'no rows are formatted for the reply');
  assert.deepEqual(res.stale, [{ sheetId: 's1', start: 100, end: 800 }]);
  assert.equal(textAt(await getRows(o, 100, 102), 101, 0), 'n1');
  assert.equal(textAt(await getRows(o, 790, 800), 799, 0), 'n699');
  o.panel.posted.length = 0;
  await o.events[0].undo();
  const patch = await waitFor(() => o.panel.posted.find((m) => m.type === 'patch'), 5000, 'patch after undo');
  assert.deepEqual(patch.stale, [{ sheetId: 's1', start: 100, end: 800 }]);
  assert.equal(textAt(await getRows(o, 100, 102), 101, 0), 'v102');
});

test('p11: a small edit still answers with the changed rows', async () => {
  const o = await openBook(await bookBytes(900, 1));
  const res = await sendEdit(o, { kind: 'setCells', sheetId: 's1', cells: [[5, 0, 'small']] });
  assert.equal(res.stale, undefined);
  assert.equal(res.patches.length, 1);
  assert.equal(textAt({ rows: res.patches[0].rows }, 5, 0), 'small');
});

test('p11 r3: an edit over many rows of a sheet that is NOT lazy answers with the changed rows (no stale range, no "Loading rows" flash)', async () => {
  host.lazyTuning.sheetBytes = 1e9;
  const o = await openBook(await bookBytes(900, 1));
  const cells = Array.from({ length: 700 }, (_, i) => [100 + i, 0, `n${i}`]);
  const res = await sendEdit(o, { kind: 'setCells', sheetId: 's1', cells });
  assert.equal(res.accepted, true, JSON.stringify(res));
  assert.equal(res.stale, undefined);
  assert.equal(res.patches.length, 1);
  assert.equal(textAt({ rows: res.patches[0].rows }, 799, 0), 'n699');
});

test('lazy host: merge and Clear formats in rows not loaded before: the rows and the borders next to them are read; save, reopen', async () => {
  const line = { style: 'thin', color: { argb: 'FFFF0000' } };
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Data');
  for (let r = 1; r <= 400; r++) sheet.getCell(r, 1).value = `v${r}`;
  sheet.getCell('A301').font = { bold: true };
  for (const a of ['A300', 'B300']) sheet.getCell(a).border = { bottom: line }; // the row above the merge
  for (const a of ['A303', 'B303']) sheet.getCell(a).border = { top: line }; // the row below it
  sheet.getRow(350).font = { italic: true };
  const o = await openBook(Buffer.from(await workbook.xlsx.writeBuffer()));
  host.createTestApi().answer('mergeClears', 'Merge');
  const merge = await sendEdit(o, { kind: 'merge', sheetId: 's1', range: { r0: 300, c0: 0, r1: 301, c1: 1 } });
  assert.equal(merge.accepted, true, merge.reason);
  assert.deepEqual(merge.sheets?.[0].merges, [{ r0: 300, c0: 0, r1: 301, c1: 1 }]);
  assert.equal((await sendEdit(o, { kind: 'clear', sheetId: 's1', ranges: [{ r0: 349, c0: 0, r1: 349, c1: 2 }], what: 'formats' })).accepted, true);
  for (let a = 0; a < 280; a += 20) await getRows(o, a, a + 20); // far away: rows without edits are dropped
  await o.events[0].undo();
  await o.events[0].redo();
  await o.doc.save(token);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(o.uri.fsPath);
  const ws = wb.getWorksheet('Data');
  assert.deepEqual(['A301', 'B301', 'A302', 'B302'].map((a) => [ws.getCell(a).font?.bold, Object.keys(ws.getCell(a).border ?? {}).join()]), [[true, 'top'], [true, 'top'], [true, 'bottom'], [true, 'bottom']]);
  const shown = await getRows(o, 349, 350);
  const again = await openBook(fs.readFileSync(o.uri.fsPath));
  assert.deepEqual((await getRows(again, 349, 350)).rows, shown.rows);
  for (const c of [0, 1, 2]) assert.deepEqual(again.doc.model.lookOf('s1', 349, c), {});
});

test('lazy host: a merge or Clear formats of too many rows of a big sheet is refused; nothing changes', async () => {
  host.lazyTuning.maxRequestRows = 50;
  const o = await openBook(await bookBytes(400, 1));
  for (const intent of [
    { kind: 'merge', sheetId: 's1', range: { r0: 0, c0: 0, r1: 300, c1: 1 } },
    { kind: 'clear', sheetId: 's1', ranges: [{ r0: 0, c0: 0, r1: 300, c1: 1 }], what: 'formats' },
    { kind: 'clear', sheetId: 's1', ranges: [{ r0: 0, c0: 0, r1: 300, c1: 1 }], what: 'all' },
  ]) {
    const res = await sendEdit(o, intent);
    assert.deepEqual([res.accepted, res.code], [false, 'blocked']);
    assert.match(res.reason, /more than 10,000 rows|Change fewer rows/);
  }
  assert.equal(o.doc.hasUnsavedChanges, false);
});

// ----- 0.2.2 merge / clear: the answer of an edit whose changed rows have a gap that is not loaded -----

for (const [name, intent, value] of [
  ['clear contents', { kind: 'clear', what: 'contents' }, null],
  ['clear formats', { kind: 'clear', what: 'formats' }, 'v350'],
  ['clear all', { kind: 'clear', what: 'all' }, null],
  ['style', { kind: 'style', delta: { italic: true } }, 'v350'],
]) {
  test(`lazy host: ${name} on two far ranges is accepted (the rows between them are not loaded); undo, redo, save`, async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Data');
    for (let r = 1; r <= 400; r++) sheet.getCell(r, 1).value = `v${r}`;
    for (const r of [5, 350]) sheet.getCell(r, 1).font = { bold: true };
    const o = await openBook(Buffer.from(await workbook.xlsx.writeBuffer()));
    const res = await sendEdit(o, { ...intent, sheetId: 's1', ranges: [{ r0: 4, c0: 0, r1: 4, c1: 0 }, { r0: 349, c0: 0, r1: 349, c1: 0 }] });
    assert.equal(res.accepted, true, JSON.stringify(res));
    assert.deepEqual(res.stale, [{ sheetId: 's1', start: 4, end: 350 }], 'the view reads the changed rows again');
    assert.equal(o.doc.hasUnsavedChanges, true);
    for (const step of ['undo', 'redo']) {
      o.panel.posted.length = 0;
      await o.events[0][step]();
      const patch = await waitFor(() => o.panel.posted.find((m) => m.type === 'patch'), 5000, `patch after ${step}`);
      assert.ok(patch.stale?.length || patch.patches.length, `${step}: the panel hears which rows changed`);
    }
    await o.doc.save(token);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(o.uri.fsPath);
    const cell = wb.getWorksheet('Data').getCell('A350');
    assert.equal(cell.value, value);
    assert.equal(wb.getWorksheet('Data').getCell('A200').value, 'v200');
  });
}

test('lazy host: Unmerge and a format on a part of a tall merge read all rows of the merge', async () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Data');
  for (let r = 1; r <= 400; r++) sheet.getCell(r, 1).value = `v${r}`;
  sheet.getCell('E100').value = 'master';
  sheet.mergeCells('E100:F300');
  const bytes = Buffer.from(await workbook.xlsx.writeBuffer());
  const part = { r0: 199, c0: 4, r1: 199, c1: 4 };
  const styled = await openBook(bytes);
  const st = await sendEdit(styled, { kind: 'style', sheetId: 's1', ranges: [part], delta: { bold: true } });
  assert.equal(st.accepted, true, JSON.stringify(st));
  assert.deepEqual(styled.doc.model.lookOf('s1', 299, 5).font, { bold: true }, 'the whole merged area');
  const o = await openBook(bytes);
  const res = await sendEdit(o, { kind: 'unmerge', sheetId: 's1', range: part });
  assert.equal(res.accepted, true, JSON.stringify(res));
  assert.deepEqual(res.sheets?.[0].merges, []);
  // The range of an unmerge can be a whole column: only the rows of its merges count.
  await o.events[0].undo();
  const col = await sendEdit(o, { kind: 'unmerge', sheetId: 's1', range: { r0: 0, c0: 4, r1: 1048575, c1: 4 } });
  assert.equal(col.accepted, true, JSON.stringify(col));
});
