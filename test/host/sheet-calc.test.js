// (v0.2.5) Host wiring of the xlsx recalculation: the results come with the edit's own answer and undo step, other panels
// follow, a save and a hot-exit backup hold them, recalcState says "Calculating..." and names a circular reference, and a
// calculation that fails keeps the edit and marks the formulas.
'use strict';
const { test, beforeEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const JSZip = require('jszip');

const { vscode, T, host, extensionUri, token, writeTmp, lastOf, waitFor, tick } = require('./load-host');
const { rawXlsx, at } = require('../unit/helpers/raw-xlsx.js');

beforeEach(() => T.reset());

let counter = 0;
async function openBook(bytes, panels = 1, context = {}) {
  const uri = bytes instanceof vscode.Uri ? bytes : writeTmp(`calc${++counter}-book.xlsx`, bytes);
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, context, token);
  const events = [];
  doc.onDidChange((e) => {
    if (typeof e.undo === 'function') events.push(e);
  });
  const list = [];
  for (let i = 0; i < panels; i++) {
    const panel = T.createPanel();
    provider.resolveCustomEditor(doc, panel, token);
    panel.send({ type: 'ready' });
    await waitFor(() => lastOf(panel, 'init'), 5000, 'init');
    list.push(panel);
  }
  return { uri, provider, doc, events, panel: list[0], panels: list };
}
let editId = 7000;
async function edit(o, intent) {
  const id = ++editId;
  for (const p of o.panels) p.posted.length = 0;
  o.panel.send({ type: 'edit', editId: id, baseVersion: o.doc.versions.version, intent });
  return waitFor(() => o.panel.posted.find((m) => m.type === 'editResult' && m.editId === id), 20000, 'editResult');
}
const set = (o, cells, sheetId = 's1') => edit(o, { kind: 'setCells', sheetId, cells: Object.entries(cells).map(([a, v]) => [at(a).r, at(a).c, v]) });
/** A cell of the patches of a message. */
function cellOf(msg, sheetId, a) {
  const { r, c } = at(a);
  for (const p of msg.patches ?? []) if (p.sheetId === sheetId && r >= p.start && r < p.end) return p.rows.find((row) => row.r === r)?.cells.find((x) => x.c === c);
  return undefined;
}
const shown = (o, a, sheet = 0) => {
  const { r, c } = at(a);
  const x = o.doc.model.getRows(sheet, r, r + 1, c, c).rows[0]?.cells[0];
  return x?.calc ? `${x.calc}:${x.v}` : x?.v;
};
async function part(file, name) {
  return (await JSZip.loadAsync(fs.readFileSync(file))).file(name).async('string');
}
const states = (panel) => panel.posted.filter((m) => m.type === 'recalcState');
const BOOK = { S: { A1: 1, B1: ['A1*2', 2], B9: ['B1+1', 3], C1: ['CUBEVALUE("x",A1)', 7] }, Two: { A3: ['S!B1*10', 20] } };

test('one edit: its answer holds the new results on every sheet, the other panel gets them, one undo step', async () => {
  const o = await openBook(await rawXlsx(BOOK), 2);
  const res = await set(o, { A1: '5' });
  assert.equal(res.accepted, true);
  assert.deepEqual([cellOf(res, 's1', 'B1').v, cellOf(res, 's1', 'B9').v, cellOf(res, 's2', 'A3').v], [10, 11, 100]);
  assert.deepEqual([cellOf(res, 's1', 'C1').v, cellOf(res, 's1', 'C1').calc], [7, 'stale']);
  const patch = await waitFor(() => lastOf(o.panels[1], 'patch'), 3000, 'patch');
  assert.deepEqual([patch.version, cellOf(patch, 's2', 'A3').v], [res.version, 100]);
  assert.equal(o.events.length, 1);
  assert.deepEqual(states(o.panel), [], 'a short calculation says nothing');
  o.panel.posted.length = 0;
  await o.events[0].undo();
  const back = lastOf(o.panel, 'patch');
  assert.deepEqual([cellOf(back, 's1', 'B9').v, cellOf(back, 's2', 'A3').v, cellOf(back, 's1', 'C1').v], [3, 20, 7]);
  await o.events[0].redo();
  assert.deepEqual([shown(o, 'B9'), shown(o, 'A3', 1)], [11, 100]);
});

test('save and reopen: the file holds the results, the formula text is the same, manual mode is kept', async () => {
  const o = await openBook(await rawXlsx(BOOK, { calcPr: 'calcMode="manual"' }));
  await set(o, { A1: '5', D1: '=B1&"!"' });
  await o.doc.save(token);
  const xml = await part(o.uri.fsPath, 'xl/worksheets/sheet1.xml');
  assert.match(xml, /<c r="B1"><f>A1\*2<\/f><v>10<\/v><\/c>/);
  assert.match(xml, /<c r="B9"><f>B1\+1<\/f><v>11<\/v><\/c>/);
  assert.match(xml, /<c r="C1"><f>CUBEVALUE\(&quot;x&quot;,A1\)<\/f><v>7<\/v><\/c>/);
  assert.match(xml, /<c r="D1" t="str"><f>B1&amp;"!"<\/f><v>10!<\/v><\/c>/);
  assert.match(await part(o.uri.fsPath, 'xl/worksheets/sheet2.xml'), /<v>100<\/v>/);
  const wb = await part(o.uri.fsPath, 'xl/workbook.xml');
  assert.match(wb, /calcMode="manual"/);
  assert.match(wb, /fullCalcOnLoad="1"/);
  await o.events[0].undo();
  await o.doc.save(token);
  assert.match(await part(o.uri.fsPath, 'xl/worksheets/sheet1.xml'), /<c r="B9"><f>B1\+1<\/f><v>3<\/v><\/c>/);
  const again = await openBook(o.uri);
  assert.deepEqual([shown(again, 'B9'), shown(again, 'A3', 1)], [3, 20]);
});

test('hot exit: the backup restores the results', async () => {
  const o = await openBook(await rawXlsx(BOOK));
  await set(o, { A1: '5' });
  const dest = vscode.Uri.file(`${o.uri.fsPath}.backup`);
  await o.doc.backup(dest, token);
  const again = await openBook(o.uri, 1, { backupId: dest.toString() });
  assert.deepEqual([shown(again, 'A1'), shown(again, 'B9'), shown(again, 'A3', 1)], [5, 11, 100]);
});

test('hot exit: the backup restores the marks, and a backup of the restored file too', async () => {
  const marked = (o) => [...['C1', 'D1', 'D2', 'B9'].map((a) => shown(o, a)), shown(o, 'C1', 1)];
  let o = await openBook(await rawXlsx(BOOK));
  await set(o, { A1: '5', D1: '=CUBEVALUE("y",A1)', D2: '=D2+1' });
  assert.equal((await edit(o, { kind: 'sheetDuplicate', sheetId: 's1' })).accepted, true);
  const want = marked(o);
  assert.deepEqual(want.slice(0, 2), ['stale:7', 'unsupported:#NAME?']);
  assert.match(want[2], /^circular/);
  assert.match(want[4], /^stale/);
  for (let i = 0; i < 2; i++) {
    const { id } = await o.doc.backup(vscode.Uri.file(`${o.uri.fsPath}.backup${i}`), token);
    o = await openBook(o.uri, 1, { backupId: id });
    assert.deepEqual(marked(o), want, `restore ${i + 1}`);
    assert.match(String(lastOf(o.panel, 'recalcState')?.circular), /!D2$/);
  }
  await set(o, { D2: '1' });
  assert.deepEqual(marked(o), ['stale:7', 'unsupported:#NAME?', 1, 11, want[4]]);
  await o.events.at(-1).undo();
  assert.deepEqual(marked(o), want);
});

test('hot exit after a calculation that was not possible: every formula is still marked', async () => {
  const o = await openBook(await rawXlsx(BOOK));
  o.doc.model.calc.off = 'test';
  await set(o, { A1: '5' });
  assert.deepEqual([shown(o, 'B1'), shown(o, 'B9')], ['stale:2', 'stale:3']);
  const { id } = await o.doc.backup(vscode.Uri.file(`${o.uri.fsPath}.backup`), token);
  const again = await openBook(o.uri, 1, { backupId: id });
  assert.deepEqual([shown(again, 'B1'), shown(again, 'B9'), shown(again, 'C1')], ['stale:2', 'stale:3', 'stale:7']);
  await set(again, { E1: '1' });
  assert.deepEqual([shown(again, 'B1'), shown(again, 'B9')], [10, 11]);
});

test('a circular reference is named; undo, redo and a new panel follow; the save keeps the old value', async () => {
  const o = await openBook(await rawXlsx(BOOK));
  await set(o, { A1: '=B9' });
  await waitFor(() => states(o.panel).length, 3000, 'recalcState');
  assert.deepEqual(states(o.panel).at(-1), { type: 'recalcState', busy: false, circular: 'S!A1' });
  assert.equal(shown(o, 'B1'), 'circular:2');
  const p2 = T.createPanel();
  o.provider.resolveCustomEditor(o.doc, p2, token);
  p2.send({ type: 'ready' });
  await waitFor(() => states(p2).length, 3000, 'recalcState after init');
  assert.equal(states(p2)[0].circular, 'S!A1');
  await o.doc.save(token);
  assert.match(await part(o.uri.fsPath, 'xl/worksheets/sheet1.xml'), /<f>A1\*2<\/f><v>2<\/v>/);
  o.panel.posted.length = 0;
  await o.events[0].undo();
  assert.deepEqual(states(o.panel).at(-1), { type: 'recalcState', busy: false });
  await o.events[0].redo();
  assert.equal(states(o.panel).at(-1).circular, 'S!A1');
  await o.provider.revertCustomDocument(o.doc, token);
  await waitFor(() => lastOf(o.panel, 'invalidate'), 3000, 'invalidate');
  assert.equal(states(o.panel).at(-1).circular, undefined);
});

test('a long calculation: the tab is dirty at once, the panels hear about it, later work waits for the results', async () => {
  const cells = { A1: 1 };
  for (let r = 1; r <= 30000; r++) cells[`B${r}`] = [r === 1 ? 'A1+1' : `B${r - 1}+$A$1`, r + 1];
  const o = await openBook(await rawXlsx({ S: cells }), 2);
  const slow = o.doc.model.calc.engine.recalc.bind(o.doc.model.calc.engine);
  o.doc.model.calc.engine.recalc = async (keys, opts) => {
    opts.onProgress(1, 100);
    await new Promise((r) => setTimeout(r, 200));
    opts.onProgress(50, 100);
    return slow(keys, opts);
  };
  const id = ++editId;
  o.panel.posted.length = 0;
  o.panel.send({ type: 'edit', editId: id, baseVersion: 0, intent: { kind: 'setCells', sheetId: 's1', cells: [[0, 0, '2']] } });
  await waitFor(() => states(o.panel).some((s) => s.busy), 10000, 'busy');
  assert.equal(o.doc.hasUnsavedChanges, true);
  assert.equal(o.panel.posted.some((m) => m.type === 'editResult'), false);
  const saved = o.doc.save(token);
  const res = await waitFor(() => o.panel.posted.find((m) => m.type === 'editResult' && m.editId === id), 20000, 'editResult');
  assert.deepEqual(res.stale, [{ sheetId: 's1', start: 0, end: 30000 }], 'many rows: the panel reads the ones it shows');
  await waitFor(() => states(o.panels[1]).at(-1)?.busy === false, 3000, 'done');
  assert.ok(states(o.panel).every((s) => !s.busy || (s.done <= s.total && s.total > 0)));
  await saved;
  assert.match(await part(o.uri.fsPath, 'xl/worksheets/sheet1.xml'), /<c r="B30000"><f>B29999\+\$A\$1<\/f><v>60001<\/v><\/c>/);
});

test('a file closed during a calculation: the calculation stops', async () => {
  const cells = { A1: 1 };
  for (let r = 1; r <= 30000; r++) cells[`B${r}`] = [r === 1 ? 'A1+1' : `B${r - 1}+$A$1`, r + 1];
  const o = await openBook(await rawXlsx({ S: cells }));
  const { calc } = o.doc.model;
  const real = calc.recalculate.bind(calc);
  let end;
  calc.recalculate = (plan, opts) => {
    const run = real(plan, { ...opts, sliceMs: 1, onProgress: (...a) => (o.doc.dispose(), opts.onProgress(...a)) });
    end = run.then(() => 'finished', (err) => err);
    return run;
  };
  o.panel.send({ type: 'edit', editId: ++editId, baseVersion: 0, intent: { kind: 'setCells', sheetId: 's1', cells: [[0, 0, '2']] } });
  await waitFor(() => end, 10000, 'the calculation');
  assert.ok((await end) instanceof vscode.CancellationError);
});

test('a calculation that fails: the edit stays, the formulas are marked, the next edit calculates everything', async () => {
  const o = await openBook(await rawXlsx(BOOK));
  const { engine } = o.doc.model.calc;
  const real = engine.recalc;
  engine.recalc = async () => {
    throw new Error('test: boom');
  };
  const res = await set(o, { A1: '5' });
  assert.equal(res.accepted, true);
  assert.equal(shown(o, 'A1'), 5);
  assert.equal(shown(o, 'B9'), 'stale:3');
  assert.equal(states(o.panel).at(-1).failed, true);
  engine.recalc = real;
  await set(o, { F1: '1' });
  assert.deepEqual([shown(o, 'B1'), shown(o, 'B9'), shown(o, 'A3', 1)], [10, 11, 100]);
  await o.events[1].undo();
  await o.events[0].undo();
  assert.equal(shown(o, 'B9'), 3);
  assert.equal(o.doc.testState.poisoned, false);
  await o.doc.save(token);
});

const sortBy = (o, key, desc = false) => edit(o, { kind: 'sort', sheetId: 's1', range: { r0: 0, c0: 0, r1: 3, c1: 2 }, key, desc, header: false });
const picture = (o) => [0, 1, 2, 3].map((r) => ['A', 'B', 'C'].map((c) => shown(o, `${c}${r + 1}`)).join());

test('sort by a column with formulas after an edit: the new results give the order; undo, redo, save and a second sort', async () => {
  const o = await openBook(await rawXlsx({ S: { A1: 3, A2: 1, A3: 2, A4: 4, B1: ['A1*2', 6], B2: ['A2*2', 2], B3: ['A3*2', 4], B4: ['A4*2', 8], C1: 'c', C2: 'a', C3: 'b', C4: 'd', E9: ['B1+100', 106] }, Two: { A1: ['SUM(S!B1:B2)', 8] } }));
  await set(o, { A2: '9' });
  const before = picture(o);
  const res = await sortBy(o, 1);
  assert.equal(res.accepted, true, JSON.stringify(res));
  const after = ['2,4,b', '3,6,c', '4,8,d', '9,18,a'];
  assert.deepEqual(picture(o), after);
  assert.deepEqual([shown(o, 'E9'), shown(o, 'A1', 1)], [104, 10]);
  await o.events[1].undo();
  assert.deepEqual([picture(o), shown(o, 'E9'), shown(o, 'A1', 1)], [before, 106, 24]);
  assert.equal((await sortBy(o, 1, true)).accepted, true, 'also right after an undo');
  assert.deepEqual(picture(o), [...after].reverse());
  await o.events[2].undo();
  await o.events[0].undo();
  assert.deepEqual(picture(o), ['3,6,c', '1,2,a', '2,4,b', '4,8,d']);
  await o.events[0].redo();
  await o.events[2].redo();
  assert.deepEqual(picture(o), [...after].reverse());
  const again = await saved(o);
  assert.deepEqual(picture(again), [...after].reverse());
  assert.match(await part(o.uri.fsPath, 'xl/worksheets/sheet1.xml'), /<c r="B1"><f>A1\*2<\/f><v>18<\/v><\/c>/);
});

test('sort by a column with a formula that has a mark stays refused, with the reason; an unmarked key works', async () => {
  const o = await openBook(await rawXlsx({ S: { A1: 3, A2: 1, B1: ['CUBEVALUE("x",A1)', 6], B2: ['A2*2', 2], C1: 5, C2: 4 } }));
  await set(o, { A1: '5' });
  const before = picture(o);
  const res = await sortBy(o, 1);
  assert.deepEqual([res.accepted, res.code], [false, 'blocked']);
  assert.match(JSON.stringify(res), /could not calculate these formulas, so it cannot sort by them/);
  assert.deepEqual(picture(o), before);
  assert.equal((await sortBy(o, 0)).accepted, true);
  await tick();
});

// ----- the results layer and the other edits of a sheet -----

const RED = { fill: 'FFFF0000' };
const ALL_ROWS = 1048575;
/** Saves, and gives what a new editor of the saved file shows. */
async function saved(o) {
  await o.doc.save(token);
  return openBook(o.uri);
}

test('formats after a calculation (whole column, outside borders, Clear Formats): the results stay, in the grid and in the file', async () => {
  const o = await openBook(await rawXlsx(BOOK));
  await set(o, { A1: '5' });
  const intents = [
    { kind: 'style', sheetId: 's1', ranges: [{ r0: 0, c0: 1, r1: ALL_ROWS, c1: 1 }], delta: RED },
    { kind: 'style', sheetId: 's1', ranges: [{ r0: 0, c0: 0, r1: 8, c1: 1 }], delta: { border: { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } } }, outline: true },
    { kind: 'clear', sheetId: 's1', ranges: [{ r0: 0, c0: 1, r1: 0, c1: 1 }], what: 'formats' },
  ];
  for (const intent of intents) {
    const res = await edit(o, intent);
    assert.equal(res.accepted, true, JSON.stringify(res));
    assert.deepEqual([shown(o, 'B1'), shown(o, 'B9'), shown(o, 'C1')], [10, 11, 'stale:7'], intent.kind);
  }
  await o.doc.save(token);
  assert.match(await part(o.uri.fsPath, 'xl/worksheets/sheet1.xml'), /<c r="B9" s="\d+"><f>B1\+1<\/f><v>11<\/v><\/c>/);
  for (let i = 3; i >= 1; i--) await o.events[i].undo();
  assert.deepEqual([shown(o, 'B1'), shown(o, 'B9')], [10, 11]);
  await o.events[0].undo();
  assert.deepEqual([shown(o, 'B1'), shown(o, 'B9'), shown(o, 'C1')], [2, 3, 7]);
  for (const e of o.events) await e.redo();
  assert.deepEqual([shown(o, 'B1'), shown(o, 'B9'), shown(o, 'C1')], [10, 11, 'stale:7']);
});

test('save, undo, save, redo, save: the file has the results of each state', async () => {
  const o = await openBook(await rawXlsx(BOOK));
  await set(o, { A1: '5' });
  await set(o, { A1: '6' });
  const inFile = async () => /<c r="B9"><f>B1\+1<\/f><v>(\d+)<\/v>/.exec(await part(o.uri.fsPath, 'xl/worksheets/sheet1.xml'))[1];
  await o.doc.save(token);
  assert.equal(await inFile(), '13');
  await o.events[1].undo();
  assert.equal(o.doc.hasUnsavedChanges, true);
  await o.doc.save(token);
  assert.equal(await inFile(), '11');
  await o.events[1].redo();
  await o.doc.save(token);
  assert.equal(await inFile(), '13');
  assert.equal(o.events.length, 2, 'no extra undo step');
});

test('an undo asked for while the edit is calculated waits, and takes edit and results back', async () => {
  const o = await openBook(await rawXlsx(BOOK));
  const { engine } = o.doc.model.calc;
  const real = engine.recalc.bind(engine);
  let go;
  const gate = new Promise((r) => (go = r));
  engine.recalc = async (...args) => (await gate, real(...args));
  const id = ++editId;
  o.panel.send({ type: 'edit', editId: id, baseVersion: o.doc.versions.version, intent: { kind: 'setCells', sheetId: 's1', cells: [[0, 0, '5']] } });
  await waitFor(() => o.events.length === 1, 5000, 'the undo step');
  const undone = o.events[0].undo();
  const backup = vscode.Uri.file(`${o.uri.fsPath}.backup`);
  const backed = o.doc.backup(backup, token);
  go();
  await Promise.all([undone, backed]);
  assert.deepEqual([shown(o, 'A1'), shown(o, 'B1'), shown(o, 'B9'), shown(o, 'A3', 1)], [1, 2, 3, 20]);
  assert.equal(o.doc.testState.poisoned, false);
  assert.deepEqual(JSON.parse(fs.readFileSync(backup.fsPath, 'utf8')).ops, [], 'the backup is of the state after the undo');
});

test('sheet tabs after a calculation: duplicate, move, rename, colour and hide keep the results on their sheet; save, backup', async () => {
  const o = await openBook(await rawXlsx(BOOK));
  await o.doc.ensureStructureFacts();
  await set(o, { A1: '5' });
  for (const intent of [
    { kind: 'sheetDuplicate', sheetId: 's1' },
    { kind: 'sheetMove', sheetId: 's2', index: 0 },
    { kind: 'sheetRename', sheetId: 's1', name: 'New name' },
    { kind: 'tabColor', sheetId: 's1', argb: 'FFFF0000' },
    { kind: 'sheetHide', sheetId: 's1', hidden: true },
  ]) {
    const res = await edit(o, intent);
    assert.equal(res.accepted, true, `${intent.kind}: ${JSON.stringify(res)}`);
  }
  const names = ['Two', 'New name', 'S (2)'];
  const view = (x) => [x.doc.model.sheetNames(), shown(x, 'A3', 0), shown(x, 'B9', 1), shown(x, 'B9', 2)];
  assert.deepEqual(view(o), [names, 100, 11, 11]);
  const dest = vscode.Uri.file(`${o.uri.fsPath}.backup`);
  await o.doc.backup(dest, token);
  assert.deepEqual(view(await openBook(o.uri, 1, { backupId: dest.toString() })), [names, 100, 11, 11]);
  assert.deepEqual(view(await saved(o)), [names, 100, 11, 11]);
  for (const e of [...o.events].reverse()) await e.undo();
  assert.deepEqual([shown(o, 'B9'), shown(o, 'A3', 1)], [3, 20]);
});

test('rows and columns inserted and deleted after a calculation: the file has the results where the cells are now', async () => {
  const o = await openBook(await rawXlsx({ S: { A1: 2, A2: 1, B1: ['$A$1*2', 4], B2: ['$A$2*2', 2], D1: ['SUM(A1:A2)', 3] } }));
  await o.doc.ensureStructureFacts();
  await set(o, { A1: '7' });
  for (const intent of [
    { kind: 'style', sheetId: 's1', ranges: [{ r0: 0, c0: 0, r1: ALL_ROWS, c1: 1 }], delta: RED },
    { kind: 'insertCols', sheetId: 's1', at: 1, count: 1 },
    { kind: 'insertRows', sheetId: 's1', at: 1, count: 2 },
    { kind: 'deleteCols', sheetId: 's1', at: 3, count: 1 },
  ]) {
    const res = await edit(o, intent);
    assert.equal(res.accepted, true, `${intent.kind}: ${JSON.stringify(res)}`);
  }
  const want = [14, 2, 8];
  assert.deepEqual([shown(o, 'C1'), shown(o, 'C4'), shown(o, 'D1')], want);
  const again = await saved(o);
  assert.deepEqual([shown(again, 'C1'), shown(again, 'C4'), shown(again, 'D1')], want);
  await set(o, { A4: '10' });
  assert.deepEqual([shown(o, 'C1'), shown(o, 'C4'), shown(o, 'D1')], [14, 20, 17]);
  for (const e of [...o.events].reverse()) await e.undo();
  assert.deepEqual([shown(o, 'B1'), shown(o, 'B2'), shown(o, 'D1')], [4, 2, 3]);
});

test('Clear All over a calculated formula, then undo: the result comes back', async () => {
  const o = await openBook(await rawXlsx(BOOK));
  await o.doc.ensureStructureFacts();
  await set(o, { A1: '5' });
  const res = await edit(o, { kind: 'clear', sheetId: 's1', ranges: [{ r0: 0, c0: 1, r1: 0, c1: 1 }], what: 'all' });
  assert.equal(res.accepted, true);
  assert.deepEqual([shown(o, 'B9'), shown(o, 'A3', 1)], [1, 0]);
  await o.events[1].undo();
  assert.deepEqual([shown(o, 'B1'), shown(o, 'B9'), shown(o, 'A3', 1)], [10, 11, 100]);
});

test('colours and lists follow the new results: own cells, operands, another sheet, undo, redo; a marked formula is not painted', async () => {
  const icons = (ref, prio, two) => `<conditionalFormatting sqref="${ref}"><cfRule type="iconSet" priority="${prio}"><iconSet iconSet="3Arrows"><cfvo type="num" val="0"/><cfvo type="num" val="${two}"/><cfvo type="num" val="100"/></iconSet></cfRule></conditionalFormatting>`;
  const o = await openBook(await rawXlsx({
    S: { A1: 1 },
    Two: {
      cells: { A1: ['S!A1*1', 1], A2: ['CUBEVALUE("x",S!A1)', 50], C1: 7, C20: 7, D1: ['S!A1+9', 10], E1: ['S!A1&"-x"', '1-x'], E2: 'b' },
      tail: `${icons('A1', 1, 5)}${icons('A2', 3, 5)}${icons('C1:C20', 2, '$D$1')}<dataValidations count="1"><dataValidation type="list" sqref="G1"><formula1>$E$1:$E$2</formula1></dataValidation></dataValidations>`,
    },
  }), 2);
  const icon = (a) => {
    const { r, c } = at(a);
    return o.doc.model.getRows(1, r, r + 1).rows[0]?.cells.find((x) => x.c === c)?.cf?.icon?.index;
  };
  const look = () => ['A1', 'A2', 'C1', 'C20'].map(icon);
  const list = (msg) => msg.sheets?.find((x) => x.id === 's2')?.validations?.[0].values;
  assert.deepEqual(look(), [0, 1, 0, 0]);
  const res = await set(o, { A1: '-3' });
  assert.deepEqual(look(), [0, undefined, 1, 1]);
  assert.equal(cellOf(res, 's2', 'C1').cf.icon.index, 1, 'the patch is painted with the new results');
  assert.ok(res.stale.some((x) => x.keep && x.sheetId === 's2' && x.start <= 19 && x.end > 19), JSON.stringify(res.stale));
  assert.deepEqual(list(res), ['-3-x', 'b']);
  assert.deepEqual(list(await waitFor(() => lastOf(o.panels[1], 'patch'), 3000, 'patch')), ['-3-x', 'b']);
  await set(o, { A1: '6' });
  assert.deepEqual(look(), [1, undefined, 0, 0]);
  o.panel.posted.length = 0;
  await o.events[1].undo();
  assert.deepEqual(look(), [0, undefined, 1, 1]);
  assert.deepEqual(list(lastOf(o.panel, 'patch')), ['-3-x', 'b']);
  await o.events[0].undo();
  assert.deepEqual(look(), [0, 1, 0, 0]);
  await o.events[0].redo();
  assert.deepEqual(look(), [0, undefined, 1, 1]);
  o.doc.model.calc.off = 'test';
  await set(o, { A1: '7' });
  assert.deepEqual(look(), [undefined, undefined, undefined, undefined], 'nothing calculated: no colour is certain');
});

test('a calculation over the time limit: the panels hear it once, a new panel too; undo keeps the message, a revert takes it away', async () => {
  const o = await openBook(await rawXlsx(BOOK), 2);
  const { calc } = o.doc.model;
  const real = calc.recalculate.bind(calc);
  calc.recalculate = (plan, opts) => real(plan, { ...opts, sliceMs: 0, limitMs: -1 });
  await set(o, { A1: '5' });
  for (const p of o.panels) assert.deepEqual(await waitFor(() => states(p).at(-1), 3000, 'state'), { type: 'recalcState', busy: false, stopped: true, failed: true });
  assert.equal(shown(o, 'B1'), 'stale:2');
  const res = await set(o, { D1: '3', D2: '=D1+1' });
  assert.equal(cellOf(res, 's1', 'D2').calc, 'stale');
  assert.deepEqual(states(o.panel), [], 'no second message');
  const late = T.createPanel();
  o.provider.resolveCustomEditor(o.doc, late, token);
  late.send({ type: 'ready' });
  const first = await waitFor(() => states(late).at(-1), 5000, 'state');
  assert.deepEqual([first.busy, first.stopped, first.failed], [false, true, undefined]);
  await o.events[1].undo();
  o.panel.posted.length = 0;
  await o.events[0].undo();
  assert.equal(cellOf(lastOf(o.panel, 'patch'), 's1', 'B1').calc, undefined, 'the state before the stop had right values');
  await o.events[0].redo();
  assert.equal(shown(o, 'B1'), 'stale:2');
  assert.deepEqual(states(o.panel), []);
  await o.provider.revertCustomDocument(o.doc, token);
  assert.deepEqual(await waitFor(() => states(o.panel).at(-1), 5000, 'state'), { type: 'recalcState', busy: false });
  await set(o, { A1: '5' });
  assert.equal(shown(o, 'B1'), 10);
});
