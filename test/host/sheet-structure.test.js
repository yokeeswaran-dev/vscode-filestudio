// SPEC-0.2.2 S4 part A (host): the xlsx editor offers the P4 kinds. Each kind through the host (edit -> gate -> plan ->
// apply -> journal) -> save -> reopen; undo / redo across a save; split panels get `invalidate` after a structural edit;
// sheet rename / move by id from panel B after panel A reordered the tabs; Cancel on each prompt (mergeClears,
// sheetDelete) changes nothing; a kind the host does not offer is refused even though planEdit plans it; the structure
// facts come from the real file (page breaks block in the planner, filtered columns are known); the idle warm-up builds
// the formula index. No VS Code window: the host runs against test/host/fake-vscode.js.
'use strict';
const { test, beforeEach, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const { T, host, extensionUri, token, writeTmp, lastOf, waitFor } = require('./load-host');
const S = require('../.out/sheet.js');

const api = host.createTestApi();

const P4_KINDS = [
  'setCells', 'clear', 'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'style', 'merge', 'unmerge',
  'resize', 'sheetAdd', 'sheetRename', 'sheetDelete', 'sheetDuplicate', 'sheetMove', 'sheetHide', 'tabColor', 'fill', 'formatPaint', 'autoSum', 'freeze', 'hideLines', 'link', 'note', 'moveCells', 'validation', 'condFormat', 'name', 'drawing', 'dedupe', 'changeText',
];

beforeEach(() => T.reset());
afterEach(() => {
  delete host.sheetEditHooks.kinds;
  delete host.sheetEditHooks.prepareDelayMs;
});

let counter = 0;
const unique = (name) => `ss4-${++counter}-${name}`;
const rg = (r0, c0, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 });

/** Data!A1:A5 = 1..5 (C1 = 'c'); Two!A1 = Data!A3*10. `patchXml` changes the zip before it is written. */
async function bookBytes(fill, patchXml) {
  const workbook = new ExcelJS.Workbook();
  const data = workbook.addWorksheet('Data');
  for (let r = 1; r <= 5; r++) data.getCell(`A${r}`).value = r;
  data.getCell('C1').value = 'c';
  workbook.addWorksheet('Two').getCell('A1').value = { formula: 'Data!A3*10', result: 30 };
  if (fill) fill(workbook);
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  if (patchXml) await patchXml(zip);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function openBook(bytes, panels = 1) {
  const uri = writeTmp(unique('book.xlsx'), bytes ?? (await bookBytes()));
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, {}, token);
  const events = [];
  doc.onDidChange((e) => {
    if (typeof e.undo === 'function') events.push(e);
  });
  const list = [];
  for (let i = 0; i < panels; i++) {
    const panel = T.createPanel();
    provider.resolveCustomEditor(doc, panel, token);
    panel.send({ type: 'ready' });
    list.push({ panel, init: await waitFor(() => lastOf(panel, 'init'), 5000, 'init') });
  }
  return { uri, provider, doc, events, panel: list[0].panel, init: list[0].init, panels: list.map((x) => x.panel) };
}

let editId = 500;
async function sendEdit(o, intent, panel = o.panel, baseVersion = o.doc.versions.version) {
  const id = ++editId;
  panel.send({ type: 'edit', editId: id, baseVersion, intent });
  return waitFor(() => panel.posted.find((m) => m.type === 'editResult' && m.editId === id), 5000, `editResult of ${intent.kind}`);
}

async function rowsOf(o, sheetId = 's1', panel = o.panel) {
  const reqId = ++editId;
  panel.send({ type: 'getRows', reqId, sheet: 0, sheetId, start: 0, end: 10 });
  return (await waitFor(() => panel.posted.find((m) => m.type === 'rows' && m.reqId === reqId), 3000, 'rows')).rows;
}
const textAt = (rows, r, c) => rows.find((row) => row.r === r)?.cells.find((cell) => cell.c === c)?.v;

async function reopen(file) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(fs.readFileSync(file));
  return workbook;
}
const xmlOf = async (file, part) => (await JSZip.loadAsync(fs.readFileSync(file))).file(part)?.async('string');
const sheetNames = (doc) => doc.model.getMeta().sheets.map((s) => s.name);

// ===== kinds =====

test('init offers every P4 kind; planEdit plans them (dark launch over)', async () => {
  const o = await openBook();
  assert.deepEqual(o.init.editState, { editable: true, kinds: P4_KINDS });
  await o.doc.ensureStructureFacts();
  const plan = S.planEdit(o.doc.model, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 });
  assert.equal(plan.kind, 'insertRows', JSON.stringify(plan).slice(0, 200));
});

test('a P4 kind the host does not offer is refused by the host, although planEdit would plan it', async () => {
  const o = await openBook();
  host.sheetEditHooks.kinds = ['setCells', 'clear'];
  await o.doc.ensureStructureFacts();
  const intent = { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 };
  assert.equal(S.planEdit(o.doc.model, intent).kind, 'insertRows', 'the planner alone would accept it');
  const r = await sendEdit(o, intent);
  assert.deepEqual([r.accepted, r.code, r.reason], [false, 'blocked', 'This action is not available.']);
  assert.equal(o.doc.hasUnsavedChanges, false);
  assert.equal(o.events.length, 0);
  assert.equal(textAt(await rowsOf(o), 0, 0), 1, 'nothing moved');
});

// ===== each kind -> save -> reopen =====

/** [label, intents, answers, check(saved workbook, file)] */
const KIND_CASES = [
  ['insertRows', [{ kind: 'insertRows', sheetId: 's1', at: 1, count: 2 }], [], (wb) => {
    assert.equal(wb.getWorksheet('Data').getCell('A4').value, 2);
    assert.equal(wb.getWorksheet('Two').getCell('A1').value.formula, 'Data!A5*10');
  }],
  ['deleteRows', [{ kind: 'deleteRows', sheetId: 's1', at: 0, count: 1 }], [], (wb) => {
    assert.equal(wb.getWorksheet('Data').getCell('A1').value, 2);
    assert.equal(wb.getWorksheet('Two').getCell('A1').value.formula, 'Data!A2*10');
  }],
  ['insertCols', [{ kind: 'insertCols', sheetId: 's1', at: 0, count: 1 }], [], (wb) => {
    assert.equal(wb.getWorksheet('Data').getCell('B3').value, 3);
    assert.equal(wb.getWorksheet('Two').getCell('A1').value.formula, 'Data!B3*10');
  }],
  ['deleteCols', [{ kind: 'deleteCols', sheetId: 's1', at: 1, count: 1 }], [], (wb) => {
    assert.equal(wb.getWorksheet('Data').getCell('B1').value, 'c');
  }],
  ['sort', [{ kind: 'sort', sheetId: 's1', range: rg(0, 0, 4, 2), key: 0, desc: true, header: false }], [], (wb) => {
    assert.deepEqual([1, 2, 3, 4, 5].map((r) => wb.getWorksheet('Data').getCell(`A${r}`).value), [5, 4, 3, 2, 1]);
    assert.equal(wb.getWorksheet('Data').getCell('C5').value, 'c', 'the row moved whole');
  }],
  ['replaceAll', [{ kind: 'replaceAll', query: { scope: 's1', text: 'c', matchCase: false, regex: false, wholeCell: true, lookIn: 'values' }, replace: 'see' }], [], (wb) => {
    assert.equal(wb.getWorksheet('Data').getCell('C1').value, 'see');
  }],
  ['style', [{ kind: 'style', sheetId: 's1', ranges: [rg(0, 0)], delta: { bold: true } }], [], (wb) => {
    assert.equal(wb.getWorksheet('Data').getCell('A1').font?.bold, true);
  }],
  ['merge', [{ kind: 'merge', sheetId: 's1', range: rg(0, 2, 1, 3) }], [], async (wb, file) => {
    assert.match(await xmlOf(file, 'xl/worksheets/sheet1.xml'), /<mergeCells count="1"><mergeCell ref="C1:D2"\/><\/mergeCells>/);
    for (const a of ['C1', 'D1', 'C2', 'D2']) assert.equal(wb.getWorksheet('Data').getCell(a).font?.bold, true, a);
  }, (wb) => { wb.getWorksheet('Data').getCell('C1').font = { bold: true }; }],
  ['clear formats', [{ kind: 'clear', sheetId: 's1', ranges: [rg(0, 0, 1, 0)], what: 'formats' }], [], async (wb, file) => {
    assert.match(await xmlOf(file, 'xl/worksheets/sheet1.xml'), /<c r="A1"><v>1<\/v><\/c>.*<c r="A2"><v>2<\/v><\/c>/);
    assert.equal(wb.getWorksheet('Data').getCell('A3').font?.bold, true);
  }, (wb) => { for (const a of ['A1', 'A2', 'A3']) wb.getWorksheet('Data').getCell(a).font = { bold: true }; }],
  ['clear all', [{ kind: 'clear', sheetId: 's1', ranges: [rg(0, 0, 0, 2), rg(3, 0)], what: 'all' }], [], async (wb, file) => {
    const xml = await xmlOf(file, 'xl/worksheets/sheet1.xml');
    assert.doesNotMatch(xml, /r="A1"|r="C1"|r="A4"|<mergeCell /);
    assert.equal(wb.getWorksheet('Data').getCell('A2').value, 2);
  }, (wb) => { wb.getWorksheet('Data').getCell('A1').font = { bold: true }; wb.getWorksheet('Data').mergeCells('B1:C1'); }],
  ['unmerge', [{ kind: 'unmerge', sheetId: 's1', range: rg(0, 1) }], [], async (wb, file) => {
    assert.doesNotMatch(await xmlOf(file, 'xl/worksheets/sheet1.xml'), /<mergeCell /);
  }, (wb) => wb.getWorksheet('Data').mergeCells('B1:B2')],
  ['resize', [{ kind: 'resize', sheetId: 's1', axis: 'col', index: [0], size: 140 }], [], async (wb, file) => {
    assert.match(await xmlOf(file, 'xl/worksheets/sheet1.xml'), /<col min="1" max="1" width="[\d.]+" customWidth="1"/);
  }],
  ['sheetAdd', [{ kind: 'sheetAdd', index: 2 }], [], (wb) => assert.equal(wb.worksheets.length, 3)],
  ['sheetRename', [{ kind: 'sheetRename', sheetId: 's1', name: 'Facts' }], [], (wb) => {
    assert.ok(wb.getWorksheet('Facts'));
    assert.equal(wb.getWorksheet('Two').getCell('A1').value.formula, 'Facts!A3*10');
  }],
  ['sheetDelete', [{ kind: 'sheetDelete', sheetId: 's2' }], [['sheetDelete', 'Delete']], (wb) => {
    assert.deepEqual(wb.worksheets.map((w) => w.name), ['Data']);
  }],
  ['sheetDuplicate', [{ kind: 'sheetDuplicate', sheetId: 's1' }], [], (wb) => {
    assert.equal(wb.worksheets.length, 3);
    assert.equal(wb.worksheets.find((w) => w.name !== 'Data' && w.name !== 'Two').getCell('A5').value, 5);
  }],
  ['sheetMove', [{ kind: 'sheetMove', sheetId: 's2', index: 0 }], [], (wb) => {
    assert.deepEqual(wb.worksheets.map((w) => w.name), ['Two', 'Data']);
  }],
  ['sheetHide', [{ kind: 'sheetHide', sheetId: 's2', hidden: true }], [], (wb) => assert.equal(wb.getWorksheet('Two').state, 'hidden')],
  ['tabColor', [{ kind: 'tabColor', sheetId: 's1', argb: 'FF00B050' }], [], async (wb, file) => {
    assert.match(await xmlOf(file, 'xl/worksheets/sheet1.xml'), /<tabColor rgb="FF00B050"\/>/);
  }],
];

for (const [label, intents, answers, check, fill] of KIND_CASES) {
  test(`${label}: through the host -> save -> the reopened file has it`, async () => {
    const o = await openBook(fill ? await bookBytes(fill) : undefined);
    for (const [id, button] of answers) api.answer(id, button);
    for (const intent of intents) {
      const r = await sendEdit(o, intent);
      assert.equal(r.accepted, true, `${intent.kind}: ${r.reason ?? ''}`);
    }
    assert.equal(o.events.length, intents.length, 'one undo step per edit');
    await o.doc.save(token);
    assert.equal(o.doc.hasUnsavedChanges, false);
    await check(await reopen(o.uri.fsPath), o.uri.fsPath);
  });
}

test('merge, then Clear formats that unmerges it: every panel gets the rows and the merges; undo and redo too', async () => {
  const o = await openBook(await bookBytes((wb) => { wb.getWorksheet('Data').getCell('A1').font = { bold: true }; }), 2);
  const [a, b] = o.panels;
  const steps = [
    [{ kind: 'merge', sheetId: 's1', range: rg(0, 0, 0, 1) }, [rg(0, 0, 0, 1)]],
    [{ kind: 'clear', sheetId: 's1', ranges: [rg(0, 0, 0, 1)], what: 'formats' }, []],
  ];
  for (const [intent, merges] of steps) {
    b.posted.length = 0;
    const r = await sendEdit(o, intent, a);
    assert.equal(r.accepted, true, r.reason);
    assert.equal(o.doc.versions.structureVersion, r.version, 'later edits of an old view are stale');
    const patch = await waitFor(() => lastOf(b, 'patch'), 3000, `patch of ${intent.kind}`);
    for (const [name, m] of [['sender', r], ['other', patch]]) {
      assert.deepEqual(m.sheets?.[0].merges, merges, `${name}: ${intent.kind}`);
      assert.equal(m.patches?.[0].start, 0, name);
    }
  }
  b.posted.length = 0;
  await o.events[1].undo();
  assert.deepEqual((await waitFor(() => lastOf(b, 'patch'), 3000, 'patch after undo')).sheets[0].merges, [rg(0, 0, 0, 1)]);
  assert.deepEqual(o.doc.model.lookOf('s1', 0, 1).font, { bold: true });
  await o.events[1].redo();
  assert.deepEqual(o.doc.model.getMeta().sheets[0].merges, []);
  assert.deepEqual(o.doc.model.lookOf('s1', 0, 1), {});
});

test('the document expects the cell formats of a merge: a save whose format copy is wrong is refused and the file stays', async () => {
  const o = await openBook(await bookBytes((wb) => { wb.getWorksheet('Data').getCell('A1').font = { bold: true }; }));
  const before = fs.readFileSync(o.uri.fsPath);
  host.sheetEditHooks.afterApply = (plan) => { plan.after.ops.find((op) => op.kind === 'cells').cells.at(-1)[2].styleFrom = 'default'; };
  try {
    assert.equal((await sendEdit(o, { kind: 'merge', sheetId: 's1', range: rg(0, 0, 0, 1) })).accepted, true);
  } finally {
    delete host.sheetEditHooks.afterApply;
  }
  await assert.rejects(o.doc.save(token), /check V4 failed/);
  assert.ok(before.equals(fs.readFileSync(o.uri.fsPath)));
  assert.equal(o.doc.hasUnsavedChanges, true);
});

test('merge over a table is blocked before the question and before any change; Clear all of a part of a merge too', async () => {
  const o = await openBook(await bookBytes((wb) => {
    const ws = wb.getWorksheet('Data');
    ws.addTable({ name: 'Sales', ref: 'E1', headerRow: true, columns: [{ name: 'x' }, { name: 'y' }], rows: [[1, 2], [3, 4]] });
    ws.mergeCells('H1:I2');
  }));
  for (const [intent, text] of [
    [{ kind: 'merge', sheetId: 's1', range: rg(1, 3, 1, 5) }, /overlaps table “Sales” \(E1:F3\)/],
    [{ kind: 'merge', sheetId: 's1', range: rg(1, 8, 3, 9) }, /overlaps merged cells \(H1:I2\)/],
    [{ kind: 'clear', sheetId: 's1', ranges: [rg(0, 7)], what: 'all' }, /H1:I2 is a merged cell/],
  ]) {
    const r = await sendEdit(o, intent);
    assert.deepEqual([r.accepted, r.code], [false, 'blocked']);
    assert.match(r.reason, text);
  }
  assert.ok(!T.logLines.some((l) => l.includes("ask('mergeClears')")));
  assert.equal(o.doc.hasUnsavedChanges, false);
});

// ===== undo / redo across a save =====

test('insert rows -> save -> undo -> save -> redo -> save: the file follows every step', async () => {
  const o = await openBook();
  assert.equal((await sendEdit(o, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 })).accepted, true);
  await o.doc.save(token);
  assert.equal((await reopen(o.uri.fsPath)).getWorksheet('Data').getCell('A2').value, 1);
  await o.events[0].undo();
  assert.equal(o.doc.hasUnsavedChanges, true, 'undo after save makes it dirty');
  assert.equal(textAt(await rowsOf(o), 0, 0), 1, 'the display is back');
  await o.doc.save(token);
  let wb = await reopen(o.uri.fsPath);
  assert.equal(wb.getWorksheet('Data').getCell('A1').value, 1);
  assert.equal(wb.getWorksheet('Two').getCell('A1').value.formula, 'Data!A3*10');
  await o.events[0].redo();
  assert.equal(textAt(await rowsOf(o), 1, 0), 1);
  await o.doc.save(token);
  wb = await reopen(o.uri.fsPath);
  assert.equal(wb.getWorksheet('Data').getCell('A2').value, 1);
  assert.equal(wb.getWorksheet('Two').getCell('A1').value.formula, 'Data!A4*10');
});

// ===== split panels =====

test('split panels: after an insert both panels get invalidate {meta, version}; undo and redo too', async () => {
  const o = await openBook(undefined, 2);
  const [a, b] = o.panels;
  a.posted.length = 0;
  b.posted.length = 0;
  const r = await sendEdit(o, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 }, a);
  assert.equal(r.accepted, true);
  assert.equal(r.patches, undefined, 'the sender reads the moved rows again');
  for (const [name, p] of [['A', a], ['B', b]]) {
    const inv = await waitFor(() => lastOf(p, 'invalidate'), 3000, `invalidate of panel ${name}`);
    assert.equal(inv.version, r.version, name);
    assert.ok(inv.meta?.sheets?.length === 2, name);
    assert.equal(lastOf(p, 'patch'), undefined, `${name}: no row patch for moved rows`);
  }
  a.posted.length = 0;
  b.posted.length = 0;
  await o.events[0].undo();
  for (const p of [a, b]) assert.equal((await waitFor(() => lastOf(p, 'invalidate'), 3000, 'invalidate after undo')).version, o.doc.versions.version);
  b.posted.length = 0;
  await o.events[0].redo();
  assert.equal((await waitFor(() => lastOf(b, 'invalidate'), 3000, 'invalidate after redo')).version, o.doc.versions.version);
});

test('split panels: resize, tab colour and hide send patch {sheets}', async () => {
  const o = await openBook(undefined, 2);
  const [a, b] = o.panels;
  for (const intent of [
    { kind: 'resize', sheetId: 's1', axis: 'row', index: [0], size: 40 },
    { kind: 'tabColor', sheetId: 's1', argb: 'FFFF0000' },
    { kind: 'sheetHide', sheetId: 's2', hidden: true },
  ]) {
    b.posted.length = 0;
    const r = await sendEdit(o, intent, a);
    assert.equal(r.accepted, true, intent.kind);
    assert.ok(r.sheets?.some((sm) => sm.id === intent.sheetId), `${intent.kind}: the sender gets the sheet meta`);
    const patch = await waitFor(() => lastOf(b, 'patch'), 3000, `patch of ${intent.kind}`);
    assert.ok(patch.sheets?.some((sm) => sm.id === intent.sheetId), intent.kind);
    assert.equal(lastOf(b, 'invalidate'), undefined, intent.kind);
  }
  assert.equal(o.doc.model.getMeta().sheets[1].state, 'hidden');
});

test('sheet rename and move by id from panel B after panel A reordered the tabs', async () => {
  const o = await openBook(undefined, 2);
  const [a, b] = o.panels;
  assert.equal((await sendEdit(o, { kind: 'sheetMove', sheetId: 's2', index: 0 }, a)).accepted, true);
  await waitFor(() => lastOf(b, 'invalidate'), 3000, 'panel B learns the new order');
  assert.deepEqual(sheetNames(o.doc), ['Two', 'Data']);
  // Panel B renames "Data" by its id; position 0 is now "Two" and must not change.
  const rename = await sendEdit(o, { kind: 'sheetRename', sheetId: 's1', name: 'Renamed' }, b);
  assert.equal(rename.accepted, true, rename.reason);
  assert.deepEqual(sheetNames(o.doc), ['Two', 'Renamed']);
  const move = await sendEdit(o, { kind: 'sheetMove', sheetId: 's1', index: 0 }, b);
  assert.equal(move.accepted, true, move.reason);
  assert.deepEqual(sheetNames(o.doc), ['Renamed', 'Two']);
  // An edit planned before the reorder (old base version) is stale: never applied at the old position.
  const stale = await sendEdit(o, { kind: 'sheetRename', sheetId: 's2', name: 'Late' }, a, 0);
  assert.deepEqual([stale.accepted, stale.code], [false, 'stale']);
  await o.doc.save(token);
  const wb = await reopen(o.uri.fsPath);
  assert.deepEqual(wb.worksheets.map((w) => w.name), ['Renamed', 'Two']);
  assert.equal(wb.getWorksheet('Two').getCell('A1').value.formula, 'Renamed!A3*10');
});

// ===== prompts =====

/** Data!B1 has a value, so merging A1:B1 removes it. */
const mergeBook = () => bookBytes((wb) => {
  wb.getWorksheet('Data').getCell('B1').value = 'gone';
});

test('Cancel on mergeClears changes nothing; Merge merges (the question is asked with the contract text)', async () => {
  const o = await openBook(await mergeBook());
  const before = await rowsOf(o);
  const merge = { kind: 'merge', sheetId: 's1', range: rg(0, 0, 0, 1) };
  const cancel = await sendEdit(o, merge);
  assert.deepEqual([cancel.accepted, cancel.code], [false, 'blocked']);
  assert.match(cancel.reason, /Cancelled/);
  assert.ok(T.logLines.some((l) => l.includes(`ask('mergeClears') "Merging keeps only the upper-left value. The other values are removed."`)), 'asked');
  assert.equal(o.doc.hasUnsavedChanges, false);
  assert.equal(o.events.length, 0);
  assert.deepEqual(await rowsOf(o), before, 'the display is unchanged');
  assert.deepEqual(o.doc.model.getMeta().sheets[0].merges, []);
  api.answer('mergeClears', 'Merge');
  const ok = await sendEdit(o, merge);
  assert.equal(ok.accepted, true, ok.reason);
  assert.deepEqual(o.doc.model.getMeta().sheets[0].merges, [rg(0, 0, 0, 1)]);
  assert.equal(textAt(await rowsOf(o), 0, 1), undefined, 'the other value is removed');
  await o.doc.save(token);
  const ws = (await reopen(o.uri.fsPath)).getWorksheet('Data');
  assert.deepEqual([ws.getCell('B1').isMerged, ws.getCell('A1').value, ws.getCell('B1').value], [true, 1, 1]);
});

test('Cancel on sheetDelete changes nothing; Delete deletes, undo brings the sheet back with its id', async () => {
  const o = await openBook();
  const cancel = await sendEdit(o, { kind: 'sheetDelete', sheetId: 's2' });
  assert.deepEqual([cancel.accepted, cancel.code], [false, 'blocked']);
  assert.ok(T.logLines.some((l) => l.includes(`ask('sheetDelete') "Delete sheet “Two”? You can undo this."`)), 'asked with the name');
  assert.deepEqual(sheetNames(o.doc), ['Data', 'Two']);
  assert.equal(o.doc.hasUnsavedChanges, false);
  api.answer('sheetDelete', 'Delete');
  assert.equal((await sendEdit(o, { kind: 'sheetDelete', sheetId: 's2' })).accepted, true);
  assert.deepEqual(sheetNames(o.doc), ['Data']);
  await o.events[0].undo();
  assert.deepEqual(o.doc.model.getMeta().sheets.map((s) => s.id), ['s1', 's2']);
});

// ===== structure facts from the real file =====

test('page breaks in the file block an insert in the planner (not only at save); nothing changes', async () => {
  const bytes = await bookBytes((wb) => wb.getWorksheet('Data').getRow(3).addPageBreak());
  assert.match(await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml').async('string'), /<rowBreaks/);
  const o = await openBook(bytes);
  const r = await sendEdit(o, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 });
  assert.deepEqual([r.accepted, r.code], [false, 'blocked']);
  assert.match(r.reason, /page breaks/);
  assert.equal(o.doc.hasUnsavedChanges, false);
  // The other sheet has none: its rows can move.
  assert.equal((await sendEdit(o, { kind: 'insertRows', sheetId: 's2', at: 5, count: 1 })).accepted, true);
});

/** Data!A1:C5 has an autoFilter with a filter on its third column (colId 2). */
const filterBook = () =>
  bookBytes(
    (wb) => {
      wb.getWorksheet('Data').autoFilter = 'A1:C5';
    },
    async (zip) => {
      const name = 'xl/worksheets/sheet1.xml';
      const xml = await zip.file(name).async('string');
      zip.file(name, xml.replace(/<autoFilter ref="A1:C5"\/>/, '<autoFilter ref="A1:C5"><filterColumn colId="2"><filters><filter val="c"/></filters></filterColumn></autoFilter>'));
    },
  );

test('scanStructureFacts reads page breaks, unknown content and the filtered columns of each sheet', async () => {
  const facts = await S.scanStructureFacts(await filterBook(), ['Charts']);
  assert.deepEqual(facts.lossy, ['Charts']);
  assert.deepEqual([...facts.filterColumns], [['s1', [2]], ['s2', []]]);
  assert.deepEqual([...facts.positionContent], []);
  const breaks = await S.scanStructureFacts(await bookBytes((wb) => wb.getWorksheet('Two').getRow(2).addPageBreak()), []);
  assert.deepEqual([...breaks.positionContent], [['s2', ['page breaks']]]);
  const unknown = await S.scanStructureFacts(
    await bookBytes(undefined, async (zip) => {
      const name = 'xl/worksheets/sheet2.xml';
      zip.file(name, (await zip.file(name).async('string')).replace('</worksheet>', '<cellWatches><cellWatch r="A1"/></cellWatches></worksheet>'));
    }),
    [],
  );
  assert.deepEqual([...unknown.positionContent], [['s2', ['cell watches']]]);
});

test('a big sheet that is loaded as a whole (it has notes, links, ...) is read too; only the parts read row by row are skipped', async () => {
  const bytes = await bookBytes((wb) => wb.getWorksheet('Data').getRow(3).addPageBreak());
  const before = S.lazyTuning.sheetBytes;
  S.lazyTuning.sheetBytes = 100; // every sheet part is "big"
  try {
    assert.deepEqual([...(await S.scanStructureFacts(bytes, [])).positionContent], [['s1', ['page breaks']]]);
    const skipped = await S.scanStructureFacts(bytes, [], { skipSheetParts: new Set(['xl/worksheets/sheet1.xml']) });
    assert.deepEqual([...skipped.positionContent], []);
    assert.deepEqual([...skipped.filterColumns], [['s2', []]]);
  } finally {
    S.lazyTuning.sheetBytes = before;
  }
});

test('the filtered columns come from the file: deleting an unfiltered column of the filter is allowed, the filtered one is blocked', async () => {
  const o = await openBook(await filterBook());
  const filtered = await sendEdit(o, { kind: 'deleteCols', sheetId: 's1', at: 2, count: 1 });
  assert.deepEqual([filtered.accepted, filtered.code], [false, 'blocked'], filtered.reason);
  const plain = await sendEdit(o, { kind: 'deleteCols', sheetId: 's1', at: 1, count: 1 });
  assert.equal(plain.accepted, true, plain.reason);
  await o.doc.save(token);
  assert.match(await xmlOf(o.uri.fsPath, 'xl/worksheets/sheet1.xml'), /<autoFilter ref="A1:B5"><filterColumn colId="1">/);
});

// ===== whole columns and rows =====

// A <col> without a width is hidden in Excel (seen in Excel 2026-12-26).
test('format a whole column, a whole row and the whole sheet of a small workbook: saved, reopened, undone', async () => {
  const lines = [
    { range: rg(0, 1, 1048575, 1), delta: { numFmt: '0%' }, xml: /<col min="2" max="2" style="[1-9]\d*" width="9\.140625"\/>/ },
    { range: rg(1, 0, 1, 16383), delta: { bold: true }, xml: /<row r="2"[^>]* customFormat="1"/ },
    { range: rg(0, 0, 1048575, 16383), delta: { fill: 'FFFFFF00' }, xml: /<col min="1" max="16384" style="[1-9]\d*" width="9\.140625"\/>/ },
  ];
  for (const { range, delta, xml } of lines) {
    const o = await openBook(await bookBytes((wb) => { for (let r = 6; r <= 20; r++) wb.getWorksheet('Data').getCell(`B${r}`).value = r; }));
    const before = await rowsOf(o);
    const r = await sendEdit(o, { kind: 'style', sheetId: 's1', ranges: [range], delta });
    assert.equal(r.accepted, true, r.reason);
    const { rowCount, colCount } = o.doc.model.getMeta().sheets[0];
    assert.deepEqual([rowCount, colCount], [20, 3], 'the used range does not grow');
    await o.doc.save(token);
    assert.match(await xmlOf(o.uri.fsPath, 'xl/worksheets/sheet1.xml'), xml);
    const again = await openBook(fs.readFileSync(o.uri.fsPath));
    assert.deepEqual(again.init.editState, { editable: true, kinds: P4_KINDS });
    assert.deepEqual((await rowsOf(again)).map((row) => row.cells.map((c) => c.v)), before.map((row) => row.cells.map((c) => c.v)));
    await o.events[0].undo();
    assert.deepEqual(await rowsOf(o), before);
  }
});

test('formats of so many empty rows that the file would open read-only are still refused', async () => {
  const o = await openBook();
  const r = await sendEdit(o, { kind: 'style', sheetId: 's1', ranges: [rg(0, 0, 49999, 16383)], delta: { bold: true } });
  assert.deepEqual([r.accepted, r.code], [false, 'blocked']);
  assert.match(r.reason, /more than 100,000 cells in use/);
});

test('a whole row that crosses formatted columns: refused with the real reason when that is too much; cells work', async () => {
  const o = await openBook(await bookBytes((wb) => { for (let r = 6; r <= 8; r++) wb.getWorksheet('Data').getCell(`B${r}`).value = r; }));
  assert.equal((await sendEdit(o, { kind: 'style', sheetId: 's1', ranges: [rg(0, 0, 1048575, 16383)], delta: { fill: 'FFFFFF00' } })).accepted, true);
  const r = await sendEdit(o, { kind: 'style', sheetId: 's1', ranges: [rg(0, 0, 0, 16383)], delta: { bold: true } });
  assert.deepEqual([r.accepted, r.code], [false, 'blocked']);
  assert.match(r.reason, /columns of this sheet have a format.*Select only the cells/);
  assert.equal((await sendEdit(o, { kind: 'style', sheetId: 's1', ranges: [rg(0, 0, 0, 2)], delta: { bold: true } })).accepted, true);
});

test('a column inserted between two columns with the same format has that format, in the grid and in the saved file', async () => {
  const cols = (doc) => {
    const { cols, defaultColWidth } = doc.model.getMeta().sheets[0];
    const { styles } = doc.model.getMeta();
    return [0, 1, 2, 3, 4, 5, 6].map((c) => [styles[cols[c]?.s ?? 0].fill ?? null, cols[c]?.w ?? defaultColWidth]);
  };
  const wide = (wb) => { for (const c of [2, 3, 4]) wb.getWorksheet('Data').getColumn(c).width = 20; };
  for (const [fill, c0, c1, at, count, formatted] of [[null, 1, 3, 2, 1, true], [null, 0, 16383, 4, 2, true], [null, 1, 3, 1, 1, false], [null, 1, 3, 4, 1, false], [wide, 1, 3, 3, 2, true]]) {
    const o = await openBook(await bookBytes(fill));
    assert.equal((await sendEdit(o, { kind: 'style', sheetId: 's1', ranges: [rg(0, c0, 1048575, c1)], delta: { fill: 'FFFFFF00' } })).accepted, true);
    const before = cols(o.doc);
    const r = await sendEdit(o, { kind: 'insertCols', sheetId: 's1', at, count });
    assert.equal(r.accepted, true, r.reason);
    const after = cols(o.doc);
    assert.deepEqual(after[at], formatted ? before[at - 1] : [null, 64], `insert at ${at}`);
    await o.doc.save(token);
    assert.deepEqual(cols((await openBook(fs.readFileSync(o.uri.fsPath))).doc), after, 'the saved file shows the same');
    await o.events[1].undo();
    assert.deepEqual(cols(o.doc), before);
    await o.events[1].redo();
    assert.deepEqual(cols(o.doc), after);
  }
});

test('baseColWidth: the default column width is the one of Excel, also for a formatted column after save and reopen', async () => {
  const widths = (doc) => {
    const { cols, defaultColWidth } = doc.model.getMeta().sheets[0];
    return [defaultColWidth, cols[1]?.w ?? defaultColWidth];
  };
  for (const [attr, px] of [['baseColWidth="10"', 80], ['baseColWidth="8"', 64], ['baseColWidth="10" defaultColWidth="20"', 140], ['', 64]]) {
    const o = await openBook(await bookBytes(null, async (zip) => {
      const part = 'xl/worksheets/sheet1.xml';
      zip.file(part, (await zip.file(part).async('string')).replace(/<sheetFormatPr[^>]*>/, `<sheetFormatPr ${attr} defaultRowHeight="16"/>`));
    }));
    assert.deepEqual(widths(o.doc), [px, px], attr);
    assert.equal((await sendEdit(o, { kind: 'style', sheetId: 's1', ranges: [rg(0, 1, 1048575, 1)], delta: { bold: true } })).accepted, true);
    await o.doc.save(token);
    assert.deepEqual(widths((await openBook(fs.readFileSync(o.uri.fsPath))).doc), [px, px], `${attr} after save`);
  }
});

// ===== idle warm-up =====

test('after a load, idle time builds the formula index (prepareStructureEdits)', async () => {
  host.sheetEditHooks.prepareDelayMs = 20;
  const o = await openBook();
  await waitFor(() => o.doc.model.viewOf('s2').formulas, 3000, 'the formula index');
  assert.equal(o.doc.model.viewOf('s2').formulas.size, 1);
  assert.equal(o.doc.hasUnsavedChanges, false, 'nothing the user sees changed');
});
