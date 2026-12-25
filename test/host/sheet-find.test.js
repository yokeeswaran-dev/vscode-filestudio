// 0.2.2 S4 part B (SPEC-0.2.2 §S4, §1.3): the xlsx host answers `find` (values or formulas, sheet or workbook, case,
// whole cell, regex with the CSV limits; time-sliced, a new query cancels the old one; big sheets by row windows, stopped
// after the time budget), `filter` (view-only, D-042: rows hidden in that panel only, the document stays clean; blocked on
// big sheets) and `measure` (the longest texts of a row / column for auto-fit), and plans Replace All in slices inside the
// document queue. The handlers work only when the host offers the matching edit kind (SPEC §1.2).
'use strict';
const { test, beforeEach, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');

const { T, host, extensionUri, token, writeTmp, lastOf, waitFor } = require('./load-host');

host.createTestApi();
const LAZY_DEFAULTS = { ...host.lazyTuning };
const FIND_DEFAULTS = { ...host.xlsxFindTuning };

beforeEach(() => {
  T.reset();
});
afterEach(() => {
  delete host.sheetEditHooks.kinds;
  Object.assign(host.lazyTuning, LAZY_DEFAULTS);
  Object.assign(host.xlsxFindTuning, FIND_DEFAULTS);
});

let counter = 0;

/**
 * Data: a header row, texts, a formula, a percentage, a formatted number, a big bold text, a merged area, a two-line text.
 * Two: a text and a date. Hid (hidden): a text.
 */
async function bookBytes() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Data');
  ws.getRow(1).values = ['name', 'qty', 'note'];
  ws.getRow(2).values = ['hello', 5, 'red'];
  ws.getRow(3).values = ['Hello world', null, 'red'];
  ws.getCell('B3').value = { formula: 'B2*2', result: 10 };
  ws.getRow(4).values = ['apple', 0.5, 'blue'];
  ws.getCell('B4').numFmt = '0%';
  ws.getRow(5).values = ['cherry', 1234.5];
  ws.getCell('B5').numFmt = '#,##0.00';
  ws.getCell('A6').value = 'x\ny';
  ws.getCell('D2').value = 'a much longer text in column D';
  ws.getCell('D2').font = { bold: true, size: 20 };
  ws.getCell('D3').value = 'short';
  ws.getCell('E2').value = 'merged text that is much wider than its column';
  ws.mergeCells('E2:F2');
  const two = wb.addWorksheet('Two');
  two.getCell('A1').value = 'two hello';
  two.getCell('B1').value = new Date(Date.UTC(2024, 0, 2));
  two.getCell('B1').numFmt = 'yyyy-mm-dd';
  wb.addWorksheet('Hid', { state: 'hidden' }).getCell('A1').value = 'hello';
  return Buffer.from(await wb.xlsx.writeBuffer());
}

/** One column of `rows` texts (`v<r>`), optionally `cols` columns. */
async function gridBytes(rows, cols = 1) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Data');
  for (let r = 1; r <= rows; r++) for (let c = 1; c <= cols; c++) ws.getCell(r, c).value = c === 1 ? `v${r}` : r * 10 + c;
  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function openBook(bytes, panels = 1) {
  const uri = writeTmp(`find${++counter}-book.xlsx`, bytes ?? (await bookBytes()));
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
    await waitFor(() => lastOf(panel, 'init'), 8000, 'init');
    list.push(panel);
  }
  return { uri, doc, events, panel: list[0], panels: list };
}

let reqId = 1;
/** Sends a request and waits for the answer of `type` with its reqId. */
async function ask(panel, msg, type) {
  const id = ++reqId;
  panel.send({ ...msg, reqId: id });
  return waitFor(() => panel.posted.find((m) => m.type === type && m.reqId === id), 15000, type);
}
const q = (text, more = {}) => ({ scope: 's1', text, matchCase: false, regex: false, wholeCell: false, lookIn: 'values', ...more });
const find = (o, query, direction = 'all', from, panel = o.panel) => ask(panel, { type: 'find', query, direction, ...(from ? { from } : {}) }, 'findResult');
const filter = (o, col, keep, panel = o.panel, sheetId = 's1') => ask(panel, { type: 'filter', sheetId, col, ...(keep !== undefined ? { keep } : {}) }, 'filterResult');
const measure = (o, axis, index, sheetId = 's1') => ask(o.panel, { type: 'measure', sheetId, axis, index }, 'columnTexts');
const where = (res) => res.matches.map((m) => `${m.sheetId}:${String.fromCharCode(65 + m.c)}${m.r + 1}`);

let editId = 7000;
async function sendEdit(o, intent) {
  const id = ++editId;
  o.panel.send({ type: 'edit', editId: id, baseVersion: o.doc.versions.version, intent });
  return waitFor(() => o.panel.posted.find((m) => m.type === 'editResult' && m.editId === id), 20000, 'editResult');
}
async function rowsOf(o, start, end, sheetId = 's1') {
  const res = await ask(o.panel, { type: 'getRows', sheet: 0, sheetId, start, end }, 'rows');
  return res;
}
const textAt = (reply, r, c) => reply.rows.find((row) => row.r === r)?.cells.find((cell) => cell.c === c)?.v;

// ===== kinds the host does not offer =====

test('without the P4 kinds, find / filter / measure are answered with an error and Replace All is refused', async () => {
  host.sheetEditHooks.kinds = ['setCells', 'clear'];
  const o = await openBook();
  for (const res of [await find(o, q('hello')), await filter(o, 2), await measure(o, 'col', 1)]) {
    assert.equal(res.error, 'This action is not available.', res.type);
  }
  const res = await sendEdit(o, { kind: 'replaceAll', query: q('red'), replace: 'green' });
  assert.equal(res.accepted, false);
  assert.equal(o.doc.versions.version, 0);
});

// ===== find =====

test('find values: case, whole cell, regex, formula results and number formats as shown', async () => {
  const o = await openBook();
  let res = await find(o, q('hello'));
  assert.deepEqual(where(res), ['s1:A2', 's1:A3']);
  assert.equal(res.total, 2);
  assert.equal(res.truncated, false);
  assert.equal(res.error, undefined);
  assert.equal(res.version, 0);
  assert.deepEqual(where(await find(o, q('Hello', { matchCase: true }))), ['s1:A3']);
  assert.deepEqual(where(await find(o, q('hello', { wholeCell: true }))), ['s1:A2']);
  assert.deepEqual(where(await find(o, q('^h.l+o$', { regex: true }))), ['s1:A2']);
  assert.deepEqual(where(await find(o, q('10'))), ['s1:B3'], 'a formula is found by its result');
  assert.deepEqual(where(await find(o, q('B2'))), [], 'values do not look into formulas');
  assert.deepEqual(where(await find(o, q('50%'))), ['s1:B4'], 'the shown text of a percentage');
  assert.deepEqual(where(await find(o, q('1,234.5'))), ['s1:B5'], 'the shown text of a formatted number');
  assert.deepEqual(where(await find(o, q('x\ny'))), ['s1:A6']);
});

test('find formulas: formula text with "=", constants as the formula bar shows them', async () => {
  const o = await openBook();
  const f = (text, more) => find(o, q(text, { lookIn: 'formulas', ...more }));
  assert.deepEqual(where(await f('B2')), ['s1:B3']);
  assert.deepEqual(where(await f('=b2*2', { wholeCell: true })), ['s1:B3']);
  assert.deepEqual(where(await f('10')), [], 'the result is not in the formula text');
  assert.deepEqual(where(await f('1234.5')), ['s1:B5'], 'a number constant: its formula-bar text');
  assert.deepEqual(where(await f('hello')), ['s1:A2', 's1:A3']);
});

test('find workbook scope: every visible sheet in order; next / prev wrap; a hidden sheet only when it is the scope', async () => {
  const o = await openBook();
  const wb = q('hello', { scope: 'workbook' });
  const all = await find(o, wb);
  assert.deepEqual(where(all), ['s1:A2', 's1:A3', 's2:A1'], 'the hidden sheet Hid is skipped');
  assert.equal(all.total, 3);
  assert.deepEqual(where(await find(o, wb, 'next', { sheetId: 's1', r: 0, c: 0 })), ['s1:A2']);
  assert.deepEqual(where(await find(o, wb, 'next', { sheetId: 's1', r: 1, c: 0 })), ['s1:A3']);
  assert.deepEqual(where(await find(o, wb, 'next', { sheetId: 's1', r: 2, c: 0 })), ['s2:A1'], 'on to the next sheet');
  assert.deepEqual(where(await find(o, wb, 'next', { sheetId: 's2', r: 0, c: 0 })), ['s1:A2'], 'wraps to the first sheet');
  assert.deepEqual(where(await find(o, wb, 'prev', { sheetId: 's1', r: 1, c: 0 })), ['s2:A1'], 'prev wraps to the last match');
  const next = await find(o, wb, 'next', { sheetId: 's1', r: 0, c: 0 });
  assert.equal(next.totalUnknown, true, 'next stops at its match: the count comes from the \'all\' request');
  assert.deepEqual(where(await find(o, q('hello', { scope: 's3' }))), ['s3:A1'], 'the hidden sheet itself');
});

test('find: a bad or slow pattern answers an error; an unknown sheet answers an error; edits are seen at once', async () => {
  const o = await openBook();
  assert.match((await find(o, q('(a+)+', { regex: true }))).error, /could take too long/);
  assert.match((await find(o, q('(a', { regex: true }))).error, /not a valid regular expression/);
  assert.equal((await find(o, q('hello', { scope: 's9' }))).error, host.EDIT_TEXT.badRequest);
  const res = await sendEdit(o, { kind: 'setCells', sheetId: 's1', cells: [[6, 0, 'hello again']] });
  assert.equal(res.accepted, true);
  const after = await find(o, q('hello'));
  assert.deepEqual(where(after), ['s1:A2', 's1:A3', 's1:A7']);
  assert.equal(after.version, 1);
});

test('find: a new query from the same panel cancels the one still running', async () => {
  Object.assign(host.lazyTuning, { sheetBytes: 1e9 });
  Object.assign(host.xlsxFindTuning, { sliceMs: 0, rowsPerStep: 50 });
  const o = await openBook(await gridBytes(3000, 3));
  const first = ++reqId;
  const second = ++reqId;
  o.panel.send({ type: 'find', reqId: first, query: q('v'), direction: 'all' });
  o.panel.send({ type: 'find', reqId: second, query: q('v2999', { wholeCell: true }), direction: 'all' });
  const a = await waitFor(() => o.panel.posted.find((m) => m.type === 'findResult' && m.reqId === first), 15000, 'first');
  const b = await waitFor(() => o.panel.posted.find((m) => m.type === 'findResult' && m.reqId === second), 15000, 'second');
  assert.equal(a.error, 'Find stopped: a newer search started.');
  assert.equal(a.truncated, true);
  assert.deepEqual(where(b), ['s1:A2999']);
});

test('find on a big (lazy) sheet: rows by window, all rows found; stopped after the time budget with the message', async () => {
  Object.assign(host.lazyTuning, { sheetBytes: 500, chunkRows: 40, keepRows: 150 });
  const o = await openBook(await gridBytes(3000));
  const res = await find(o, q('v2999', { wholeCell: true }));
  assert.deepEqual(where(res), ['s1:A2999']);
  assert.equal(res.truncated, false);
  const many = await find(o, q('v1'));
  assert.equal(many.total, 1111, 'v1, v10-v19, v100-v199, v1000-v1999');
  Object.assign(host.xlsxFindTuning, { budgetMs: 0 });
  const stopped = await find(o, q('v2999'));
  assert.equal(stopped.error, 'Find stopped: this sheet is very large.');
  assert.equal(stopped.truncated, true);
});

// ===== filter (view-only) =====

test('filter: lists values with counts, hides rows per panel (several columns = AND), clears; the document stays clean', async () => {
  const o = await openBook(undefined, 2);
  const [p1, p2] = o.panels;
  const list = await filter(o, 2);
  assert.deepEqual(list.values, [{ text: 'blue', count: 1 }, { text: 'red', count: 2 }, { text: '', count: 2 }], 'header row 1 is not a value; blanks last');
  assert.equal(list.hidden, undefined);
  assert.deepEqual((await filter(o, 2, ['red'])).hidden, [[3, 6]]);
  assert.deepEqual((await filter(o, 0, ['hello'])).hidden, [[2, 6]], 'column A and column C together');
  assert.deepEqual((await filter(o, 2, null)).hidden, [[2, 6]], 'column C cleared: column A still hides');
  // panel 2 has its own filter
  assert.deepEqual((await filter(o, 2, ['blue'], p2)).hidden, [[1, 3], [4, 6]]);
  assert.deepEqual((await filter(o, 0, null, p1)).hidden, [], 'panel 1: all filters cleared');
  assert.equal(o.doc.versions.version, 0);
  assert.equal(o.doc.hasUnsavedChanges, false);
  assert.equal(o.events.length, 0, 'no undo step');
  assert.equal(p1.posted.some((m) => m.type === 'patch' || m.type === 'invalidate'), false);
});

test('filter: blocked on a big (lazy) sheet; an unknown sheet answers an error', async () => {
  Object.assign(host.lazyTuning, { sheetBytes: 500, chunkRows: 40, keepRows: 150 });
  const o = await openBook(await gridBytes(500));
  assert.equal((await filter(o, 0)).error, 'Filter is not available for very large sheets yet.');
  assert.equal((await filter(o, 0, undefined, o.panel, 's9')).error, host.EDIT_TEXT.badRequest);
});

// ===== measure (auto-fit) =====

test('measure: the longest texts of a column (shown text, with the style), merged areas skipped; a row gives its texts', async () => {
  const o = await openBook();
  const d = await measure(o, 'col', 3);
  assert.equal(d.texts[0].text, 'a much longer text in column D');
  assert.ok(d.texts[0].s > 0, 'the big bold style comes with it');
  assert.deepEqual(d.texts.map((t) => t.text).sort(), ['a much longer text in column D', 'short']);
  const b = await measure(o, 'col', 1);
  assert.equal(b.texts[0].text, '1,234.50', 'the shown text');
  assert.ok(b.texts.some((t) => t.text === '50%'));
  assert.deepEqual((await measure(o, 'col', 4)).texts, [], 'E2:F2 is merged: Excel does not fit it');
  const row = await measure(o, 'row', 5);
  assert.equal(row.texts[0].text, 'x\ny');
  assert.equal(row.axis, 'row');
  assert.equal(row.index, 5);
});

// ===== Replace All (async) =====

test('Replace All: one undo step, the rows change, undo restores; date and percent blocks are kept', async () => {
  const o = await openBook();
  const res = await sendEdit(o, { kind: 'replaceAll', query: q('red'), replace: 'green' });
  assert.equal(res.accepted, true, res.reason);
  assert.equal(o.events.length, 1);
  assert.equal(o.events[0].label, 'Replace 2 cells');
  const rows = await rowsOf(o, 0, 6);
  assert.equal(textAt(rows, 1, 2), 'green');
  assert.equal(textAt(rows, 2, 2), 'green');
  await o.events[0].undo();
  assert.equal(textAt(await rowsOf(o, 0, 6), 1, 2), 'red');
  const date = await sendEdit(o, { kind: 'replaceAll', query: q('x', { scope: 's2' }), replace: 'y' });
  assert.equal(date.accepted, false);
  assert.match(date.reason, /dates and times/);
  const pct = await sendEdit(o, { kind: 'replaceAll', query: q('5'), replace: '6' });
  assert.equal(pct.accepted, false);
  assert.match(pct.reason, /percentages/);
});

test('Replace All: blocked on a big (lazy) sheet; a regex never runs on a value longer than its limit', async () => {
  Object.assign(host.lazyTuning, { sheetBytes: 500, chunkRows: 40, keepRows: 150 });
  const lazy = await openBook(await gridBytes(500));
  const res = await sendEdit(lazy, { kind: 'replaceAll', query: q('v1'), replace: 'w' });
  assert.equal(res.accepted, false);
  assert.match(res.reason, /very large sheets/);
  Object.assign(host.lazyTuning, LAZY_DEFAULTS);
  const o = await openBook();
  await sendEdit(o, { kind: 'setCells', sheetId: 's1', cells: [[9, 0, 'z'.repeat(400)]] });
  const long = await sendEdit(o, { kind: 'replaceAll', query: q('z+y+', { regex: true }), replace: 'q' });
  assert.equal(long.accepted, false);
  assert.match(long.reason, /too long for this regular expression/);
});

test('Replace All over 95,000 cells runs in slices: the extension host is never blocked for long', async () => {
  Object.assign(host.lazyTuning, { sheetBytes: 1e9 });
  const o = await openBook(await gridBytes(19000, 5));
  let last = performance.now();
  let worst = 0;
  const timer = setInterval(() => {
    const now = performance.now();
    worst = Math.max(worst, now - last);
    last = now;
  }, 1);
  const started = performance.now();
  let res;
  try {
    res = await sendEdit(o, { kind: 'replaceAll', query: q('v1888', { wholeCell: true }), replace: 'found' });
  } finally {
    clearInterval(timer);
  }
  const took = performance.now() - started;
  assert.equal(res.accepted, true, res.reason);
  assert.equal(o.events[0].label, 'Replace 1 cell');
  assert.equal(textAt(await rowsOf(o, 1887, 1888), 1887, 0), 'found');
  console.log(`replace all 95,000 cells: ${took.toFixed(0)} ms, longest block ${worst.toFixed(1)} ms`);
  assert.ok(worst < 100, `longest block ${worst.toFixed(1)} ms`);
  // The plan gives the event loop back: a read sent after the Replace All is answered before it.
  Object.assign(host.xlsxFindTuning, { sliceMs: 0 });
  o.panel.posted.length = 0;
  const id = ++editId;
  o.panel.send({ type: 'edit', editId: id, baseVersion: o.doc.versions.version, intent: { kind: 'replaceAll', query: q('v1999', { wholeCell: true }), replace: 'x' } });
  let slices = 0;
  host.sheetReplaceHooks.onSlice = () => {
    // a read that arrives while Replace All plans is answered before the plan ends
    if (++slices === 1) o.panel.send({ type: 'getRows', reqId: ++reqId, sheet: 0, sheetId: 's1', start: 0, end: 5 });
  };
  try {
    await waitFor(() => o.panel.posted.find((m) => m.type === 'editResult' && m.editId === id), 20000, 'editResult');
  } finally {
    delete host.sheetReplaceHooks.onSlice;
  }
  const order = o.panel.posted.map((m) => m.type);
  assert.ok(slices > 10, `${slices} slices`);
  assert.ok(order.indexOf('rows') >= 0 && order.indexOf('rows') < order.indexOf('editResult'), order.join(','));
});

// ===== review fixes =====

test('find: the workbook is reloaded while it is searched: the search starts again on the new workbook', async () => {
  Object.assign(host.xlsxFindTuning, { budgetMs: 3000 });
  const o = await openBook();
  const old = o.doc.model;
  old.isLazy = () => true; // the search waits for the rows here: the reload happens exactly in that wait
  old.ensureRows = () => o.doc.revert();
  const res = await find(o, q('hello'));
  assert.notEqual(o.doc.model, old);
  assert.deepEqual(where(res), ['s1:A2', 's1:A3']);
  assert.equal(res.error, undefined);
  assert.equal(res.version, o.doc.versions.version);
});

test('find: an edit that lands after the last rows were read makes the search start again (no old matches with the new version)', async () => {
  Object.assign(host.xlsxFindTuning, { sliceMs: 0 });
  const o = await openBook();
  const model = o.doc.model;
  const getRows = model.getRows;
  let reads = 0;
  model.getRows = function (...args) {
    if (++reads === 1) setImmediate(() => o.doc.commit({ label: 'x', structural: false, after: { ops: [], expect: [] }, apply: () => {}, invert: () => {} }));
    return getRows.apply(this, args);
  };
  const res = await find(o, q('hello'));
  assert.equal(res.version, 1);
  assert.equal(reads, 2, 'the sheet was read again');
});

test('Replace All is blocked while this panel filters a sheet of the scope (hidden rows would change); a reload drops the filter', async () => {
  const o = await openBook(undefined, 2);
  const red = (scope) => ({ kind: 'replaceAll', query: q('red', { scope }), replace: 'green' });
  await filter(o, 0, ['hello']);
  for (const scope of ['s1', 'workbook']) {
    const res = await sendEdit(o, red(scope));
    assert.equal(res.accepted, false, scope);
    assert.match(res.reason, /Clear the filter/);
  }
  assert.equal(o.doc.versions.version, 0);
  await filter(o, 0, null);
  assert.equal((await sendEdit(o, red('s1'))).accepted, true);
  await filter(o, 0, ['hello']);
  await o.doc.revert();
  o.panel.send({ type: 'ready' });
  await waitFor(() => o.panel.posted.filter((m) => m.type === 'init' || m.type === 'invalidate').length > 1, 8000, 'reload');
  const after = await sendEdit(o, red('s1'));
  assert.equal(after.accepted, true, after.reason);
});

// ===== fix round (review of S4 part B) =====

/** A sheet from row arrays; `autoFilter`, hidden rows and hidden columns (1-based). */
async function rowsBytes(rows, { autoFilter, hideRows = [], hideCols = [] } = {}) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Data');
  for (const row of rows) ws.addRow(row);
  if (autoFilter) ws.autoFilter = autoFilter;
  for (const r of hideRows) ws.getRow(r).hidden = true;
  for (const c of hideCols) ws.getColumn(c).hidden = true;
  return Buffer.from(await wb.xlsx.writeBuffer());
}
/** Runs `run` and returns [its result, its time, the longest time the event loop was blocked] (ms). */
async function blockOf(run) {
  let last = performance.now();
  let worst = 0;
  const tick = () => {
    const now = performance.now();
    worst = Math.max(worst, now - last);
    last = now;
  };
  const timer = setInterval(tick, 1);
  const started = last;
  try {
    const res = await run();
    tick();
    return [res, performance.now() - started, worst];
  } finally {
    clearInterval(timer);
  }
}
const at = (r, c = 0, sheetId = 's1') => ({ sheetId, r, c });

test("find: 'all' (the count) and 'next' (the move) of one search do not stop each other; a new query stops both", async () => {
  Object.assign(host.lazyTuning, { sheetBytes: 1e9 });
  Object.assign(host.xlsxFindTuning, { sliceMs: 0, rowsPerStep: 50 });
  const o = await openBook(await gridBytes(2000, 2));
  const send = (query, direction) => {
    const id = ++reqId;
    o.panel.send({ type: 'find', reqId: id, query, direction, ...(direction === 'all' ? {} : { from: at(0) }) });
    return waitFor(() => o.panel.posted.find((m) => m.type === 'findResult' && m.reqId === id), 15000, direction);
  };
  const far = q('v1990', { wholeCell: true });
  for (const order of [['next', 'all'], ['all', 'next'], ['prev', 'all']]) {
    for (const res of await Promise.all(order.map((d) => send(far, d)))) {
      assert.equal(res.error, undefined, order.join(','));
      assert.deepEqual(where(res), ['s1:A1990'], order.join(','));
    }
  }
  const [a, b, c] = await Promise.all([send(far, 'all'), send(far, 'next'), send(q('v3', { wholeCell: true }), 'all')]);
  assert.equal(a.error, 'Find stopped: a newer search started.');
  assert.equal(b.error, 'Find stopped: a newer search started.');
  assert.deepEqual(where(c), ['s1:A3']);
});

test('a slow regex: Find and Replace All give the event loop back between cells and stop at their time limits; nothing is changed', async () => {
  const slow = q('a*a*b', { regex: true }); // allowed by the pattern check; several ms per 290-character cell
  const o = await openBook(await rowsBytes(Array.from({ length: 1500 }, () => ['a'.repeat(290)])));
  Object.assign(host.xlsxFindTuning, { budgetMs: 600, replaceBudgetMs: 600 });
  const [found, findMs, findBlock] = await blockOf(() => find(o, slow));
  assert.match(found.error, /took too long and was stopped/);
  assert.equal(found.truncated, true);
  const [res, replaceMs, replaceBlock] = await blockOf(() => sendEdit(o, { kind: 'replaceAll', query: slow, replace: 'x' }));
  assert.equal(res.accepted, false);
  assert.match(res.reason, /took too long and was stopped; nothing was changed/);
  assert.equal(o.doc.versions.version, 0);
  // 35-60 ms alone; the test files run in parallel here, so the limit is wide (before the fix: seconds)
  assert.ok(findBlock < 1000 && replaceBlock < 1000, `longest blocks ${findBlock.toFixed(0)} / ${replaceBlock.toFixed(0)} ms`);
  assert.ok(findMs < 2500 && replaceMs < 2500, `${findMs.toFixed(0)} / ${replaceMs.toFixed(0)} ms`);
});

test('measure: the widest text is in the answer: W, CJK and a number against many longer or narrower texts', async () => {
  const rows = [];
  for (let i = 0; i < 400; i++) rows.push(['illillilli', 'abcdefghij', 'illillilli', `il${String(i).split('').map((d) => 'ijlt.,:;|!'[d]).join('')}illil`]);
  rows.push(['WWWWWWWWW', '\u65e5'.repeat(9), 88888888, 'WWWWWWWWW']);
  const o = await openBook(await rowsBytes(rows));
  for (const [c, widest] of [[0, 'WWWWWWWWW'], [1, '\u65e5'.repeat(9)], [2, '88888888'], [3, 'WWWWWWWWW']]) {
    const { texts } = await measure(o, 'col', c);
    assert.ok(texts.some((t) => t.text === widest), `column ${c}`);
    assert.equal(new Set(texts.map((t) => `${t.s ?? 0} ${t.text}`)).size, texts.length, 'no text twice');
    assert.ok(texts.length <= 200);
  }
});

test("filter: only the rows of the file's filter range (Excel): a Total after a blank row stays; rows typed directly below join it", async () => {
  const list = [['K', 'n'], ['a', 1], ['A', 2], ['b', 3], [null, null], ['Total', 6], ['note', 7]];
  let o = await openBook(await rowsBytes(list, { autoFilter: 'A1:B4' }));
  assert.deepEqual((await filter(o, 0)).values, [{ text: 'a', count: 2 }, { text: 'b', count: 1 }]);
  assert.deepEqual((await filter(o, 0, ['b'])).hidden, [[1, 3]], 'Excel COM: rows 2 and 3 only');
  // Excel COM (ApplyFilter): the range grows over every row with content next to it, up to the first empty row
  const below = [['K', 'n'], ['a', 1], ['b', 2], [null, null, 9], ['y'], [null], ['z']];
  o = await openBook(await rowsBytes(below, { autoFilter: 'A1:B3' }));
  assert.deepEqual((await filter(o, 0, ['b'])).hidden, [[1, 2], [3, 5]]);
});

test('filter: a filter that fails is not kept: the next filter and Replace All do not see it', async () => {
  const o = await openBook();
  Object.assign(host.xlsxFindTuning, { budgetMs: -1 });
  const failed = await filter(o, 2, ['blue']);
  assert.match(failed.error, /^The filter took too long/);
  Object.assign(host.xlsxFindTuning, FIND_DEFAULTS);
  assert.deepEqual((await filter(o, 0, ['hello', 'Hello world', 'apple', 'cherry', 'x\ny'])).hidden, []);
  await filter(o, 0, null);
  assert.equal((await sendEdit(o, { kind: 'replaceAll', query: q('red'), replace: 'green' })).accepted, true);
});

test('filter: an edit during the scan starts it again (no error)', async () => {
  Object.assign(host.xlsxFindTuning, { sliceMs: 0 });
  const o = await openBook();
  const model = o.doc.model;
  const getRows = model.getRows;
  let reads = 0;
  model.getRows = function (...args) {
    if (++reads === 1) setImmediate(() => o.doc.commit({ label: 'x', structural: false, after: { ops: [], expect: [] }, apply: () => {}, invert: () => {} }));
    return getRows.apply(this, args);
  };
  const res = await filter(o, 2, ['red']);
  assert.equal(res.error, undefined);
  assert.equal(res.version, 1);
  assert.deepEqual(res.hidden, [[3, 6]]);
});

test('find skips what Excel skips: rows a filter hides; with values also hidden rows and columns; Replace All reports its own count', async () => {
  let o = await openBook(await rowsBytes([['K', null, 'foo'], ['foo'], ['foo'], ['z']], { autoFilter: 'A1:A4', hideRows: [2] }));
  for (const lookIn of ['values', 'formulas']) assert.deepEqual(where(await find(o, q('foo', { lookIn }))), ['s1:C1', 's1:A3'], lookIn);
  const res = await sendEdit(o, { kind: 'replaceAll', query: q('foo'), replace: 'bar' });
  assert.equal(res.accepted, true, res.reason);
  assert.equal(res.replaced, 2);
  // Excel COM: values A1; formulas A1, B1, A2, B2; Replace changes all four
  o = await openBook(await rowsBytes([['foo', 'foo'], ['foo', 'foo']], { hideRows: [2], hideCols: [2] }));
  assert.deepEqual(where(await find(o, q('foo'))), ['s1:A1']);
  assert.deepEqual(where(await find(o, q('foo', { lookIn: 'formulas' }))), ['s1:A1', 's1:B1', 's1:A2', 's1:B2']);
  assert.equal((await sendEdit(o, { kind: 'replaceAll', query: q('foo'), replace: 'bar' })).replaced, 4);
  // rows hidden by the filter of this panel (view-only) are skipped too, in this panel only
  o = await openBook(undefined, 2);
  await filter(o, 2, ['blue']);
  assert.deepEqual(where(await find(o, q('hello'))), []);
  assert.deepEqual(where(await find(o, q('hello'), 'all', undefined, o.panels[1])), ['s1:A2', 's1:A3']);
});

test('Replace All: every panel drops its filters on the invalidate, so the host forgets them too; the sender gets the count', async () => {
  const o = await openBook(undefined, 2);
  const other = o.panels[1];
  await filter(o, 2, ['blue'], other);
  assert.deepEqual(where(await find(o, q('hello'), 'all', undefined, other)), []);
  const res = await sendEdit(o, { kind: 'replaceAll', query: q('red'), replace: 'green' });
  assert.equal(res.accepted, true, res.reason);
  assert.equal(res.replaced, 2);
  for (const panel of o.panels) assert.ok(panel.posted.some((m) => m.type === 'invalidate' && m.meta && m.version === 1));
  assert.deepEqual(where(await find(o, q('hello'), 'all', undefined, other)), ['s1:A2', 's1:A3']);
});

test("filter: 'a', 'A' and ' a ' are one value, as in Excel (first spelling shown)", async () => {
  const o = await openBook(await rowsBytes([['K'], ['a'], ['A'], ['b'], [' a '], ['\u00c9'], ['\u00e9'], ['e'], [' ']]));
  const { values } = await filter(o, 0);
  assert.deepEqual(values.map((v) => `${v.text}:${v.count}`).sort(), [':1', 'a:3', 'b:1', 'e:1', '\u00c9:2'].sort());
  assert.deepEqual((await filter(o, 0, ['A'])).hidden, [[3, 4], [5, 9]]);
});

test('filter: `drop` hides only the listed values (the rows of values that did not fit in a cut list stay)', async () => {
  Object.assign(host.xlsxFindTuning, { maxValues: 3 });
  const o = await openBook(await rowsBytes([['h'], ['a'], ['b'], ['c'], ['d'], ['e']]));
  const list = await filter(o, 0);
  assert.equal(list.truncated, true);
  assert.equal(list.values.length, 3);
  const res = await ask(o.panel, { type: 'filter', sheetId: 's1', col: 0, drop: ['A'] }, 'filterResult');
  assert.deepEqual(res.hidden, [[1, 2]]);
  assert.match((await sendEdit(o, { kind: 'replaceAll', query: q('b'), replace: 'x' })).reason, /Clear the filter/);
});

test('find next / prev start at the active cell and stop at the first match (big sheet: only the rows near it are loaded)', async () => {
  Object.assign(host.lazyTuning, { sheetBytes: 500, keepRows: 150 });
  Object.assign(host.xlsxFindTuning, { lazyStepRows: 50 });
  const o = await openBook(await gridBytes(3000));
  const model = o.doc.model;
  const ensureRows = model.ensureRows;
  let loads = [];
  model.ensureRows = function (id, ranges, ...rest) {
    loads.push(...ranges);
    return ensureRows.call(this, id, ranges, ...rest);
  };
  const near = async (dir, r) => {
    loads = [];
    return where(await find(o, q('v'), dir, at(r)));
  };
  assert.deepEqual(await near('next', 2000), ['s1:A2002']);
  assert.deepEqual(loads, [{ r0: 2000, r1: 2049 }]);
  assert.deepEqual(await near('prev', 2000), ['s1:A2000']);
  assert.deepEqual(loads, [{ r0: 1951, r1: 2000 }]);
  assert.deepEqual(await near('next', 2999), ['s1:A1'], 'wraps to the top');
  assert.deepEqual(await near('prev', 0), ['s1:A3000'], 'wraps to the end');
});

test('find next / prev: the same cell order as before, checked against the full match list', async () => {
  Object.assign(host.xlsxFindTuning, { rowsPerStep: 2 });
  const o = await openBook(await rowsBytes([['x', 'x', 'y'], ['y', 'x'], ['y'], ['x', 'y', 'x'], ['y', 'y', 'x']]));
  const all = (await find(o, q('x'))).matches;
  assert.equal(all.length, 6);
  const key = (m) => m.r * 10 + m.c;
  for (let r = 0; r < 7; r++) {
    for (let c = 0; c < 4; c++) {
      const next = all.find((m) => key(m) > r * 10 + c) ?? all[0];
      const prev = [...all].reverse().find((m) => key(m) < r * 10 + c) ?? all[5];
      assert.deepEqual((await find(o, q('x'), 'next', at(r, c))).matches, [next], `next from ${r},${c}`);
      assert.deepEqual((await find(o, q('x'), 'prev', at(r, c))).matches, [prev], `prev from ${r},${c}`);
    }
  }
  const only = await find(o, q('nothing'), 'next', at(1, 1));
  assert.deepEqual([only.matches, only.total, only.totalUnknown], [[], 0, undefined], 'no match at all is known');
});

test('find reads a big narrow sheet in large windows, not 100 rows at a time', async () => {
  Object.assign(host.lazyTuning, { sheetBytes: 500, sstBytes: 0 });
  const o = await openBook(await gridBytes(4000));
  const before = host.lazyCounters.sstTrimmed + host.lazyCounters.sstWhole;
  assert.equal((await find(o, q('v'))).total, 4000);
  const loads = host.lazyCounters.sstTrimmed + host.lazyCounters.sstWhole - before;
  assert.ok(loads > 0 && loads <= 3, `${loads} window loads`);
});

test("Excel's wildcards * ? ~ in Find and Replace All", async () => {
  const o = await openBook(await rowsBytes([['abc'], ['a*c'], ['abcabc'], ['a\ud83d\ude00c'], ['what?']]));
  assert.deepEqual(where(await find(o, q('a*c'))), ['s1:A1', 's1:A2', 's1:A3', 's1:A4']);
  assert.deepEqual(where(await find(o, q('a~*c'))), ['s1:A2']);
  assert.deepEqual(where(await find(o, q('?~?'))), ['s1:A5']);
  assert.match((await find(o, q('~'))).error, /~~/);
  const split = await sendEdit(o, { kind: 'replaceAll', query: q('a?'), replace: 'x' });
  assert.equal(split.accepted, false, 'Excel would cut the emoji in two');
  assert.match(split.reason, /emoji/);
  assert.equal((await sendEdit(o, { kind: 'replaceAll', query: q('a*c'), replace: '_' })).accepted, true);
  assert.deepEqual((await rowsOf(o, 0, 5)).rows.map((r) => r.cells[0].v), ['_', '_', '__', '_', 'what?']);
  // a percentage the wildcard could match still blocks
  const pct = await openBook();
  assert.match((await sendEdit(pct, { kind: 'replaceAll', query: q('5*'), replace: '6' })).reason, /percentages/);
});

test('Replace All never waits for a filter: edit, Replace All, reload and filter in this order all finish', async () => {
  const o = await openBook(await gridBytes(2000, 2));
  await o.doc.lazyScan();
  const edits = [++editId, ++editId];
  o.panel.send({ type: 'edit', editId: edits[0], baseVersion: 0, intent: { kind: 'setCells', sheetId: 's1', cells: [[5, 1, 'x']] } });
  o.panel.send({ type: 'edit', editId: edits[1], baseVersion: 0, intent: { kind: 'replaceAll', query: q('v'), replace: 'w' } });
  for (let i = 0; i < 3; i++) await Promise.resolve();
  let reverted = false;
  void o.doc.revert().then(() => (reverted = true), () => (reverted = true));
  o.panel.send({ type: 'filter', reqId: ++reqId, sheetId: 's1', col: 0, keep: ['v1'] });
  const filterId = reqId;
  await waitFor(() => edits.every((id) => o.panel.posted.some((m) => m.type === 'editResult' && m.editId === id)), 6000, 'both edits');
  await waitFor(() => reverted, 6000, 'revert');
  await waitFor(() => o.panel.posted.some((m) => m.type === 'filterResult' && m.reqId === filterId), 6000, 'filter');
  let ran = false;
  void o.doc.queue.run(async () => (ran = true));
  await waitFor(() => ran, 6000, 'the queue');
});

test('Replace All right after a filter request that is not answered yet is refused (the filter counts)', async () => {
  const o = await openBook();
  Object.assign(host.xlsxFindTuning, { sliceMs: 0 });
  o.panel.send({ type: 'filter', reqId: ++reqId, sheetId: 's1', col: 0, keep: ['hello'] });
  const res = await sendEdit(o, { kind: 'replaceAll', query: q('red'), replace: 'green' });
  assert.equal(res.accepted, false);
  assert.match(res.reason, /filter/i);
  assert.equal(o.doc.versions.version, 0);
});
