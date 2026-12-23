// 0.2.2 S4 part B in a REAL VS Code: xlsx find / filter / measure and the sliced Replace All, through the test API
// (`post` delivers the webview's messages to the first panel and returns what the host posted back). Part A turns the
// P4 kinds on; until then these tests turn them on with FILESTUDIO_TEST_P4_KINDS=1 (the extension host runs the tests in
// its own process, so the variable reaches it; honoured only with the test API). Every test works on a copy of styled.xlsx.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const ExcelJS = require('exceljs');
const h = require('./helpers');

let api;
let counter = 0;
let reqId = 50_000;

const safeState = (uri) => {
  try {
    return api.state(uri.toString());
  } catch {
    return undefined;
  }
};

async function openCopy() {
  const name = `it-find-${++counter}.xlsx`;
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Data');
  ws.getRow(1).values = ['name', 'note'];
  ws.getRow(2).values = ['hello', 'red'];
  ws.getRow(3).values = ['Hello world', 'red'];
  ws.getRow(4).values = ['apple', 'blue'];
  wb.addWorksheet('Two').getCell('A1').value = 'two hello';
  const uri = h.writeBytes(name, Buffer.from(await wb.xlsx.writeBuffer()));
  await h.openWith(name);
  await h.waitFor(() => safeState(uri)?.editState, { message: `the edit state of ${name}` });
  await h.waitFor(() => safeState(uri)?.viewReady, { timeout: 30_000, message: `the webview of ${name} to say ready` });
  return { uri, key: uri.toString(), name };
}

async function request(ctx, msg, type) {
  const id = ++reqId;
  const messages = await api.post(ctx.key, { ...msg, reqId: id });
  const answer = messages.find((m) => m.type === type && m.reqId === id);
  assert.ok(answer, `a ${type} came back`);
  return answer;
}
const q = (text, more = {}) => ({ scope: 's1', text, matchCase: false, regex: false, wholeCell: false, lookIn: 'values', ...more });

suite('xlsx find, filter, measure, Replace All (0.2.2 S4 part B)', () => {
  suiteSetup(async () => {
    process.env.FILESTUDIO_TEST_P4_KINDS = '1';
    const ext = h.extension();
    api = ext.isActive ? ext.exports : await ext.activate();
    assert.ok(api && api.version === 1, 'the test API');
    await h.closeAll();
  });
  suiteTeardown(() => {
    delete process.env.FILESTUDIO_TEST_P4_KINDS;
  });
  teardown(() => h.closeAll());

  test('find: sheet and workbook scope, next wraps to the next sheet', async () => {
    const ctx = await openCopy();
    const all = await request(ctx, { type: 'find', query: q('hello'), direction: 'all' }, 'findResult');
    assert.deepEqual(all.matches.map((m) => [m.sheetId, m.r, m.c]), [['s1', 1, 0], ['s1', 2, 0]]);
    const next = await request(ctx, { type: 'find', query: q('hello', { scope: 'workbook' }), direction: 'next', from: { sheetId: 's1', r: 2, c: 0 } }, 'findResult');
    assert.deepEqual(next.matches, [{ sheetId: 's2', r: 0, c: 0 }]);
    assert.equal(next.totalUnknown, true, 'a move does not count');
  });

  test('filter is view-only: rows hidden in the panel, the document stays clean', async () => {
    const ctx = await openCopy();
    const list = await request(ctx, { type: 'filter', sheetId: 's1', col: 1 }, 'filterResult');
    assert.deepEqual(list.values, [{ text: 'blue', count: 1 }, { text: 'red', count: 2 }]);
    const applied = await request(ctx, { type: 'filter', sheetId: 's1', col: 1, keep: ['red'] }, 'filterResult');
    assert.deepEqual(applied.hidden, [[3, 4]]);
    assert.equal(api.state(ctx.key).dirty, false);
    assert.equal(api.state(ctx.key).version, 0);
    assert.equal(h.isDirty(ctx.uri), false);
  });

  test('measure: the longest texts of a column', async () => {
    const ctx = await openCopy();
    const res = await request(ctx, { type: 'measure', sheetId: 's1', axis: 'col', index: 0 }, 'columnTexts');
    assert.equal(res.texts[0].text, 'Hello world');
  });

  test('Replace All: one edit, saved, the file has the new texts; undo after the save gives the old ones back', async () => {
    const ctx = await openCopy();
    const id = ++reqId;
    const messages = await api.post(ctx.key, { type: 'edit', editId: id, baseVersion: api.state(ctx.key).version, intent: { kind: 'replaceAll', query: q('red'), replace: 'green' } });
    const result = messages.find((m) => m.type === 'editResult' && m.editId === id);
    assert.equal(result.accepted, true, result.reason);
    await h.waitFor(() => h.isDirty(ctx.uri), { message: 'the tab to be dirty' });
    await h.save(ctx.uri);
    await h.waitFor(() => !h.isDirty(ctx.uri), { message: 'the tab to be clean' });
    const saved = new ExcelJS.Workbook();
    await saved.xlsx.load(fs.readFileSync(ctx.uri.fsPath));
    assert.equal(saved.getWorksheet('Data').getCell('B2').value, 'green');
    assert.equal(saved.getWorksheet('Data').getCell('B3').value, 'green');
    assert.equal(saved.getWorksheet('Data').getCell('B4').value, 'blue');
    await h.undo(ctx.uri);
    await h.waitFor(() => h.isDirty(ctx.uri), { message: 'undo makes the tab dirty' });
    const rows = (await api.post(ctx.key, { type: 'getRows', reqId: ++reqId, sheet: 0, sheetId: 's1', start: 0, end: 5 })).find((m) => m.type === 'rows');
    assert.equal(rows.rows.find((r) => r.r === 1).cells.find((c) => c.c === 1).v, 'red');
  });
});
