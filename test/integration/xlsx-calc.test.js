// (0.2.5) Formula results in a REAL VS Code: a value typed in the grid -> the host calculates -> the grid shows the new
// results on every sheet -> undo / redo -> Save -> the file holds the results and a reopened editor shows them.
// Set FS_CALC_OUT to a folder to keep a copy of the saved workbooks there (the Excel check opens them).
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');
const vscode = require('vscode');
const h = require('./helpers');
const { gridDriver } = require('./webview-driver');
const { rawXlsx } = require('../unit/helpers/raw-xlsx');

let api;
let counter = 0;
let mark;

const state = (ctx) => {
  try {
    return api.state(ctx.key);
  } catch {
    return undefined;
  }
};

async function show(ctx) {
  await h.openWith(ctx.name);
  await h.waitFor(() => state(ctx)?.viewReady && state(ctx).editState, { timeout: 30_000, message: 'the editor' });
  await vscode.commands.executeCommand('notifications.clearAll');
  ctx.t = await gridDriver();
  await ctx.t.need('cell', 'A', 1);
}

async function open(label, sheets, o) {
  const name = `it-calc-${++counter}-${label}.xlsx`;
  const uri = h.writeBytes(name, await rawXlsx(sheets, o));
  const ctx = { name, uri, key: uri.toString() };
  await show(ctx);
  return ctx;
}

const shows = (ctx, want, cols, rows) => {
  let got;
  return h
    .waitFor(async () => JSON.stringify((got = await ctx.t.grid(cols, rows))) === JSON.stringify(want), { message: 'the grid' })
    .catch((err) => assert.deepEqual(got, want, err.message));
};
const act = async (ctx, fn) => {
  const from = state(ctx).version;
  await fn();
  await h.waitFor(() => state(ctx).version === from + 1, { message: 'the edit' });
};
const type = (ctx, col, row, text) =>
  act(ctx, async () => {
    await ctx.t.cell(col, row);
    await ctx.t.type(text);
    await ctx.t.press('Enter');
  });
const calcText = (ctx) => ctx.t.eval(() => document.querySelector('.fv-status-calc').textContent);
const part = async (ctx, name) => (await JSZip.loadAsync(fs.readFileSync(ctx.uri.fsPath))).file(name).async('string');

async function save(ctx) {
  await ctx.t.press('Control+s');
  await h.waitFor(() => state(ctx).dirty === false && !h.isDirty(ctx.uri), { message: 'the save to finish' });
  if (!process.env.FS_CALC_OUT) return;
  fs.mkdirSync(process.env.FS_CALC_OUT, { recursive: true });
  fs.copyFileSync(ctx.uri.fsPath, path.join(process.env.FS_CALC_OUT, ctx.name));
}

suite('xlsx recalculation (0.2.5)', () => {
  suiteSetup(async () => {
    const ext = h.extension();
    api = ext.isActive ? ext.exports : await ext.activate();
    await h.closeAll();
  });
  setup(() => (mark = h.logMark()));
  teardown(async () => {
    await h.closeAll();
    h.assertNoLogProblems(h.logSince(mark), 'the test');
  });

  test('type a value: new results on both sheets; undo, redo; Save; the reopened file shows them', async () => {
    const ctx = await open('chain', {
      Data: { A1: 2, B1: ['A1*2', 4], A2: 3, B2: ['A2*2', 6], B3: ['SUM(B1:B2)', 10], C3: ['IF(B3>50,"high","low")', 'low'] },
      Total: { A1: ['Data!B3+1', 11] },
    });
    const before = [['2', '4', ''], ['3', '6', ''], ['', '10', 'low']];
    const after = [['50', '100', ''], ['3', '6', ''], ['', '106', 'high']];
    await shows(ctx, before, ['A', 'B', 'C'], [1, 2, 3]);
    await type(ctx, 'A', 1, '50');
    await shows(ctx, after, ['A', 'B', 'C'], [1, 2, 3]);
    await ctx.t.click('.fv-tab', 'Total');
    await shows(ctx, [['107']], ['A'], [1]);
    await ctx.t.click('.fv-tab', 'Data');
    await ctx.t.cell('A', 1);
    await act(ctx, () => ctx.t.press('Control+z'));
    await shows(ctx, before, ['A', 'B', 'C'], [1, 2, 3]);
    await act(ctx, () => ctx.t.press('Control+y'));
    await shows(ctx, after, ['A', 'B', 'C'], [1, 2, 3]);
    await save(ctx);
    assert.match(await part(ctx, 'xl/worksheets/sheet1.xml'), /<c r="B3"><f>SUM\(B1:B2\)<\/f><v>106<\/v><\/c>/);
    assert.match(await part(ctx, 'xl/worksheets/sheet2.xml'), /<c r="A1"><f>Data!B3\+1<\/f><v>107<\/v><\/c>/);
    await h.closeAll();
    await show(ctx);
    await shows(ctx, after, ['A', 'B', 'C'], [1, 2, 3]);
  });

  test('sort by a column with formulas after an edit: the new results give the order; undo, redo; Save', async () => {
    const ctx = await open('sort', {
      Data: { A1: 'item', B1: 'qty', C1: 'total', A2: 'pear', B2: 1, C2: ['B2*3', 3], A3: 'fig', B3: 2, C3: ['B3*3', 6], A4: 'plum', B4: 3, C4: ['B4*3', 9] },
    });
    const at = (...rows) => [['item', 'qty', 'total'], ...rows];
    await type(ctx, 'B', 2, '5');
    const before = at(['pear', '5', '15'], ['fig', '2', '6'], ['plum', '3', '9']);
    const after = at(['fig', '2', '6'], ['plum', '3', '9'], ['pear', '5', '15']);
    await shows(ctx, before, ['A', 'B', 'C'], [1, 2, 3, 4]);
    await ctx.t.cell('C', 2);
    await ctx.t.press('Shift+F10');
    await act(ctx, () => ctx.t.menu('Sort A to Z'));
    await shows(ctx, after, ['A', 'B', 'C'], [1, 2, 3, 4]);
    await act(ctx, () => ctx.t.press('Control+z'));
    await shows(ctx, before, ['A', 'B', 'C'], [1, 2, 3, 4]);
    await act(ctx, () => ctx.t.press('Control+y'));
    await shows(ctx, after, ['A', 'B', 'C'], [1, 2, 3, 4]);
    await save(ctx);
    assert.match(await part(ctx, 'xl/worksheets/sheet1.xml'), /<c r="C2"><f>B2\*3<\/f><v>6<\/v><\/c>/);
  });

  test('a circular reference is named in the status bar; a formula FileStudio cannot calculate is marked', async () => {
    const ctx = await open('marks', { S: { A1: 1, B1: ['A1+1', 2], C1: ['CUBEVALUE("x",A1)', 7] } });
    await type(ctx, 'A', 1, '=B1');
    await h.waitFor(async () => /Circular reference: .*(A1|B1)/.test(await calcText(ctx)), { message: 'the circular message' });
    await act(ctx, () => ctx.t.press('Control+z'));
    await h.waitFor(async () => (await calcText(ctx)) === '', { message: 'the message to go away' });
    await type(ctx, 'A', 1, '5');
    await shows(ctx, [['5', '6', '7']], ['A', 'B', 'C'], [1]);
    await ctx.t.cell('B', 1);
    await ctx.t.press('ArrowRight');
    await h.waitFor(async () => /Not calculated by FileStudio/.test((await ctx.t.eval(() => document.querySelector('.fv-tooltip:not([hidden])')?.textContent)) ?? ''), { message: 'the tooltip' });
    await save(ctx);
    assert.match(await part(ctx, 'xl/worksheets/sheet1.xml'), /<c r="C1"><f>CUBEVALUE\([^<]*\)<\/f><v>7<\/v><\/c>/, 'its last value stays in the file');
  });
});
