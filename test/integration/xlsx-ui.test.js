// The xlsx toolbar, sheet tab menu, row / column resize, filter and Find options (0.2.2 S5) against the REAL host in a REAL
// VS Code (SPEC-0.2.2 S5b): real mouse and key presses (webview-driver.js) -> the host applies or blocks -> the grid shows
// it -> undo / redo -> Save -> the file has it and a reopened editor shows it.
// Set FS_P4_OUT to a folder to keep a copy of every saved workbook there (the Excel check opens them read-only).
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const fsp = require('node:fs/promises');
const path = require('node:path');
const ExcelJS = require('exceljs');
const vscode = require('vscode');
const h = require('./helpers');
const { gridDriver } = require('./webview-driver');

let api;
let counter = 0;
let mark;
const COLS = ['A', 'B', 'C', 'D'];
const ROWS = [1, 2, 3, 4, 5, 6];
const BASE = [
  ['name', 'qty', 'colour', 'twice'],
  ['pear', '3', 'green', '6'],
  ['apple', '12', 'red', '24'],
  ['fig', '7', 'purple', '14'],
  ['cherry', '5', 'red', '10'],
  ['', '', '', ''],
];

/** Data!A1:D5 (D = B*2), a merge F2:G3; Sums!A1 = SUM(Data!B2:B5); Notes; a hidden sheet. `fill` adds to it. */
async function bookBytes(fill) {
  const wb = new ExcelJS.Workbook();
  const data = wb.addWorksheet('Data');
  BASE.slice(0, 5).forEach((row, r) =>
    row.forEach((v, c) => {
      const cell = data.getCell(r + 1, c + 1);
      if (r > 0 && c === 3) cell.value = { formula: `B${r + 1}*2`, result: Number(v) };
      else cell.value = r > 0 && c === 1 ? Number(v) : v;
    }),
  );
  data.getCell('F2').value = 'merged';
  data.mergeCells('F2:G3');
  wb.addWorksheet('Sums').getCell('A1').value = { formula: 'SUM(Data!B2:B5)', result: 27 };
  wb.addWorksheet('Notes').getCell('A1').value = 'red note';
  wb.addWorksheet('Secret', { state: 'hidden' }).getCell('A1').value = 'red secret';
  if (fill) fill(wb);
  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function open(label, fill) {
  const name = `it-ui-${++counter}-${label}.xlsx`;
  h.writeBytes(name, await bookBytes(fill));
  const uri = h.fileUri(name);
  const ctx = { name, uri, key: uri.toString(), label };
  await show(ctx);
  return ctx;
}

async function show(ctx) {
  await h.openWith(ctx.name);
  await h.waitFor(() => state(ctx)?.viewReady && state(ctx).editState, { timeout: 30_000, message: 'the editor' });
  await vscode.commands.executeCommand('notifications.clearAll'); // they lie over the sheet tabs
  ctx.t = await gridDriver();
  await ctx.t.need('cell', 'A', 1);
}

const state = (ctx) => {
  try {
    return api.state(ctx.key);
  } catch {
    return undefined;
  }
};
const names = (ctx) => api.sheets(ctx.key).map((s) => s.name + (s.state === 'visible' ? '' : `[${s.state}]`));

/** Runs `fn` and waits until the host made exactly `edits` more changes (each one a new version). */
async function act(ctx, fn, edits = 1) {
  const from = state(ctx).version;
  await fn();
  await h.waitFor(() => state(ctx).version >= from + edits, { message: `${edits} edit(s); status: ${await ctx.t.status()}` }).catch(async (err) => {
    throw new Error(`${err.message}; status now: ${await ctx.t.status()}`);
  });
  await h.sleep(250);
  assert.equal(state(ctx).version, from + edits, 'one action is one edit');
}

/** Runs `fn`: the host (or the view) must refuse it: a message that matches, the same version, a clean or unchanged file. */
async function refused(ctx, fn, message) {
  const from = state(ctx).version;
  await fn();
  await h.waitFor(async () => message.test(await ctx.t.status()), { message: `the refusal ${message}` }).catch(async (err) => {
    throw new Error(`${err.message}; status now: ${await ctx.t.status()}`);
  });
  await h.sleep(200);
  assert.equal(state(ctx).version, from, 'nothing changed');
}

const shows = (ctx, want, cols = COLS, rows = ROWS) => {
  let got;
  return h
    .waitFor(async () => JSON.stringify((got = await ctx.t.grid(cols, rows))) === JSON.stringify(want), { message: 'the grid' })
    .catch((err) => assert.deepEqual(got, want, err.message));
};
// One at a time: VS Code itself refuses an undo pressed while the one before is still running.
const steps = async (ctx, key, n) => {
  for (let i = 0; i < n; i++) await act(ctx, () => ctx.t.press(key));
};
const undo = (ctx, n = 1) => steps(ctx, 'Control+z', n);
const redo = (ctx, n = 1) => steps(ctx, 'Control+y', n);

/** Ctrl+S in the grid; the saved workbook. */
async function save(ctx) {
  await ctx.t.press('Control+s');
  await h.waitFor(() => state(ctx).dirty === false && !h.isDirty(ctx.uri), { message: 'the save to finish' });
  if (process.env.FS_P4_OUT) {
    fs.mkdirSync(process.env.FS_P4_OUT, { recursive: true });
    fs.copyFileSync(ctx.uri.fsPath, path.join(process.env.FS_P4_OUT, `${path.basename(ctx.name)}`));
  }
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(fs.readFileSync(ctx.uri.fsPath));
  return wb;
}

let finishSave = () => {};
/** Stops the next save of this workbook just before its new file replaces the old one, until finishSave(). Returns: is it there? */
function holdSave(ctx) {
  const { rename } = fsp;
  const wait = new Promise((resolve) => (finishSave = () => ((fsp.rename = rename), resolve())));
  let held = false;
  fsp.rename = async (from, to) => {
    if (path.basename(to) === ctx.name) {
      held = true;
      await wait;
    }
    return rename(from, to);
  };
  return () => held;
}

async function reopen(ctx) {
  await h.closeAll();
  await show(ctx);
}

const rowsWith = (at, ...rows) => [...BASE.slice(0, at), ...rows, ...BASE.slice(at)].slice(0, 6);
const EMPTY = ['', '', '', ''];
const rightClick = (ctx, col, row) => ctx.t.cell(col, row, { button: 'right' });
const tabMenu = async (ctx, tab, item, sub) => {
  await ctx.t.click('.fv-tab', tab, { button: 'right' });
  await ctx.t.menu(item);
  if (sub) await ctx.t.menu(sub);
};

/** A test that saves a screenshot of the window next to the profile (FS_IT_USER_DATA_DIR) when it fails. */
let shots = 0;
function uiTest(title, options, fn = options) {
  test(title, typeof options === 'function' ? {} : options, async () => {
    try {
      await fn();
    } catch (err) {
      const file = path.join(process.env.FS_IT_USER_DATA_DIR, '..', `failure-${++shots}.png`);
      await gridDriver().then((t) => t.screenshot(file)).then(() => console.log(`  screenshot: ${file}`), () => {});
      throw err;
    }
  });
}

suite('xlsx UI against the real host (0.2.2 S5b)', () => {
  suiteSetup(async () => {
    const ext = h.extension();
    api = ext.isActive ? ext.exports : await ext.activate();
    await h.closeAll();
  });
  setup(() => (mark = h.logMark()));
  teardown(async () => {
    finishSave();
    await h.closeAll();
    h.assertNoLogProblems(h.logSince(mark), 'the test');
  });

  // ----- toolbar -----

  /** [cell, action on the selected cell, check of the saved cell] */
  const thin = (side) => (c) => assert.equal(c.border?.[side]?.style, 'thin', side);
  const pick = (button, item) => async (t) => {
    await t.tool(button);
    await t.menu(item);
  };
  const STYLES = [
    ['A2', (t) => t.tool('Bold'), (c) => assert.equal(c.font?.bold, true)],
    ['B2', (t) => t.press('Control+b'), (c) => assert.equal(c.font?.bold, true)],
    ['C2', (t) => t.tool('Italic'), (c) => assert.equal(c.font?.italic, true)],
    ['D2', (t) => t.press('Control+i'), (c) => assert.deepEqual([c.font?.italic, c.formula], [true, 'B2*2'])],
    ['A3', (t) => t.tool('Underline'), (c) => assert.ok(c.font?.underline)],
    ['B3', (t) => t.press('Control+u'), (c) => assert.ok(c.font?.underline)],
    ['C3', pick('Font colour', 'Red'), (c) => assert.equal(c.font?.color?.argb, 'FFFF0000')],
    ['D3', pick('Fill colour', 'Yellow'), (c) => assert.equal(c.fill?.fgColor?.argb, 'FFFFFF00')],
    ['A4', pick('Borders', 'All borders'), (c) => ['top', 'bottom', 'left', 'right'].forEach((s) => thin(s)(c))],
    ['B4', pick('Borders', 'Bottom border'), thin('bottom')],
    ['C4', (t) => t.tool('Align left'), (c) => assert.equal(c.alignment?.horizontal, 'left')],
    ['D4', (t) => t.tool('Centre'), (c) => assert.equal(c.alignment?.horizontal, 'center')],
    ['A5', (t) => t.tool('Align right'), (c) => assert.equal(c.alignment?.horizontal, 'right')],
    ['B5', (t) => t.tool('Align top'), (c) => assert.equal(c.alignment?.vertical, 'top')],
    ['C5', (t) => t.tool('Align middle'), (c) => assert.equal(c.alignment?.vertical, 'middle')],
    ['A1', (t) => t.tool('Wrap text'), (c) => assert.equal(c.alignment?.wrapText, true)],
    ['D5', pick('Number format', 'Currency'), (c) => assert.equal(c.numFmt, '"$"#,##0.00')],
    ['B6', pick('Number format', 'Date'), (c) => assert.match(c.numFmt, /^m[m/]/i)], // an empty cell
  ];
  uiTest('toolbar: every format control is one edit, shown pressed / drawn; undo all, redo all, save, reopen', { timeout: 180_000 }, async () => {
    const ctx = await open('styles');
    const { t } = ctx;
    for (const [ref, run] of STYLES) {
      await t.cell(ref[0], Number(ref.slice(1)));
      await act(ctx, () => run(t)).catch((err) => {
        throw new Error(`${ref}: ${err.message}`);
      });
    }
    const edited = BASE.map((r) => r.slice());
    edited[4][3] = '$10.00';
    await shows(ctx, edited);
    await t.cell('A', 2);
    assert.equal(await t.eval(() => document.querySelector('.fv-toolbar button[aria-label="Bold"]').getAttribute('aria-pressed')), 'true');
    assert.ok((await t.eval(() => getComputedStyle([...document.querySelectorAll('.fv-c')].find((e) => e.textContent === 'pear').querySelector('*') ?? [...document.querySelectorAll('.fv-c')].find((e) => e.textContent === 'pear')).fontWeight)) >= 600, 'drawn bold');
    await undo(ctx, STYLES.length);
    await shows(ctx, BASE);
    assert.equal(state(ctx).dirty, false, 'clean after undoing everything');
    await redo(ctx, STYLES.length);
    const wb = await save(ctx);
    for (const [ref, , check] of STYLES) {
      try {
        check(wb.getWorksheet('Data').getCell(ref));
      } catch (err) {
        throw new Error(`${ref} in the file: ${err.message}`);
      }
    }
    await reopen(ctx);
    await shows(ctx, edited);
  });

  uiTest('toolbar: a whole column and a whole row, by their headers; undo, redo, save, reopen', async () => {
    const ctx = await open('whole');
    const { t } = ctx;
    await t.click('.fv-ch', 'B');
    await act(ctx, () => pick('Number format', 'Currency')(t));
    await t.click('.fv-rh', '3');
    await act(ctx, () => t.tool('Bold'));
    const edited = BASE.map((r) => r.slice());
    for (const row of edited.slice(1)) if (row[1] !== '') row[1] = `$${Number(row[1]).toFixed(2)}`;
    await shows(ctx, edited);
    await undo(ctx, 2);
    await shows(ctx, BASE);
    await redo(ctx, 2);
    const data = (await save(ctx)).getWorksheet('Data');
    assert.equal(data.getColumn(2).numFmt, '"$"#,##0.00');
    assert.ok(data.getColumn(2).width > 8, 'without a width, Excel hides the column');
    assert.equal(data.getRow(3).font?.bold, true);
    await reopen(ctx);
    await shows(ctx, edited);
  });

  uiTest('toolbar: insert / delete rows and columns (one and three), references follow; undo, redo, save, reopen', { timeout: 120_000 }, async () => {
    const ctx = await open('lines');
    const { t } = ctx;
    await t.cell('B', 3);
    await act(ctx, () => t.tool('Insert row'));
    await shows(ctx, rowsWith(2, EMPTY));
    await undo(ctx);
    await shows(ctx, BASE);
    await redo(ctx);
    await act(ctx, () => t.tool('Delete row'));
    await shows(ctx, BASE);
    await t.cell('A', 2);
    await t.cell('A', 4, { shift: true });
    await act(ctx, () => t.tool('Insert row')); // three rows
    await shows(ctx, [BASE[0], EMPTY, EMPTY, EMPTY, BASE[1], BASE[2]]);
    await t.cell('B', 1);
    await act(ctx, () => t.tool('Insert column'));
    await shows(ctx, [['name', '', 'qty', 'colour', 'twice']], [...COLS, 'E'], [1]);
    await t.cell('D', 1);
    await act(ctx, () => t.tool('Delete column')); // the colour column
    await shows(ctx, [['name', '', 'qty', 'twice']], COLS, [1]);
    const wb = await save(ctx);
    assert.equal(wb.getWorksheet('Data').getCell('D5').formula, 'C5*2');
    assert.equal(wb.getWorksheet('Sums').getCell('A1').formula, 'SUM(Data!C5:C8)');
    assert.equal(wb.getWorksheet('Data').getCell('F5').value, 'merged');
    await reopen(ctx);
    await shows(ctx, [['name', '', 'qty', 'twice'], EMPTY], COLS, [1, 2]);
  });

  uiTest('toolbar: a delete that would make #REF! is blocked with the place; Unmerge works only on a merge', async () => {
    const ctx = await open('blocked', (wb) => (wb.getWorksheet('Notes').getCell('B1').value = { formula: 'Data!B3', result: 12 }));
    const { t } = ctx;
    await t.cell('A', 3);
    await refused(ctx, () => t.tool('Delete row'), /Notes!B1/);
    await shows(ctx, BASE);
    assert.equal(state(ctx).dirty, false);
    await t.tool('Unmerge cells'); // off: not on a merge
    await t.cell('F', 2);
    await act(ctx, () => t.tool('Unmerge cells'));
    await undo(ctx);
    await redo(ctx);
    const wb = await save(ctx);
    assert.deepEqual([wb.getWorksheet('Data').getCell('G3').isMerged, wb.getWorksheet('Data').getCell('F2').value], [false, 'merged']);
  });

  uiTest('Merge cells (toolbar and menu), Clear formats and Clear all (menu): undo, redo, save, reopen; a merge over a table is refused', { timeout: 120_000 }, async () => {
    const ctx = await open('merge', (wb) => {
      const ws = wb.getWorksheet('Data');
      ws.addTable({ name: 'Tab', ref: 'I1', headerRow: true, columns: [{ name: 'x' }], rows: [[1]] });
      for (const a of ['A2', 'B2', 'C2', 'A5']) ws.getCell(a).font = { bold: true };
      for (const a of ['B5', 'C5']) ws.getCell(a).border = { bottom: { style: 'thin', color: { argb: 'FFFF0000' } } };
    });
    const { t } = ctx;
    const select = async (from, to) => {
      await t.cell(from[0], Number(from[1]));
      await t.cell(to[0], Number(to[1]), { shift: true });
    };
    await select('H2', 'I2');
    await refused(ctx, () => t.tool('Merge cells'), /overlaps table “Tab” \(I1:I2\)/);
    // A5 = cherry stays, 5 and red are removed (asked).
    api.answer('mergeClears', 'Merge');
    await select('A5', 'C5');
    await act(ctx, () => t.tool('Merge cells'));
    assert.equal(await t.status(), 'Merged the cells.');
    await undo(ctx);
    await shows(ctx, BASE);
    await redo(ctx);
    await select('A6', 'B6');
    await rightClick(ctx, 'A', 6);
    await act(ctx, () => t.menu('Merge cells')); // empty cells: no question
    await select('A2', 'B2');
    await rightClick(ctx, 'A', 2);
    await act(ctx, () => t.menu('Clear formats'));
    await rightClick(ctx, 'F', 2);
    await act(ctx, () => t.menu('Clear all'));
    await rightClick(ctx, 'C', 2);
    await act(ctx, () => t.menu('Clear all'));
    await undo(ctx, 2);
    await redo(ctx, 2);
    const wb = await save(ctx);
    const ws = wb.getWorksheet('Data');
    assert.deepEqual([ws.getCell('C5').isMerged, ws.getCell('B6').isMerged, ws.getCell('G3').isMerged], [true, true, false]);
    assert.deepEqual([ws.getCell('A5').value, ws.getCell('C5').font?.bold, ws.getCell('F2').value, ws.getCell('C2').value], ['cherry', true, null, null]);
    assert.deepEqual([ws.getCell('A2').value, ws.getCell('A2').font?.bold, ws.getCell('B2').font?.bold], ['pear', undefined, undefined]);
    await reopen(ctx);
    await ctx.t.need('cell', 'A', 5);
    await ctx.t.cell('A', 5);
    await act(ctx, () => ctx.t.tool('Unmerge cells')); // it is still a merge after the reopen
  });

  // ----- cell / row / column menu -----

  uiTest('menus: insert below, insert right, delete, sort by mouse and Shift+F10; undo, redo, save, reopen', { timeout: 120_000 }, async () => {
    const ctx = await open('menus');
    const { t } = ctx;
    await t.cell('F', 2);
    await act(ctx, () => t.tool('Unmerge cells')); // a merge blocks a sort
    await rightClick(ctx, 'A', 2);
    await act(ctx, () => t.menu('Insert 1 row below'));
    await shows(ctx, rowsWith(2, EMPTY));
    await t.click('.fv-rh', '3', { button: 'right' });
    await act(ctx, () => t.menu('Delete 1 row'));
    await shows(ctx, BASE);
    await t.click('.fv-ch', 'A', { button: 'right' });
    await act(ctx, () => t.menu('Insert 1 column right'));
    await shows(ctx, [['name', '', 'qty', 'colour']], COLS, [1]);
    await act(ctx, async () => {
      await t.cell('B', 1);
      await t.press('Shift+F10');
      await t.menu('Delete 1 column');
    });
    await shows(ctx, BASE);
    const sorted = [BASE[0], ...BASE.slice(1, 5).sort((a, b) => Number(a[1]) - Number(b[1])), EMPTY];
    await t.cell('B', 2);
    await t.press('Shift+F10');
    await act(ctx, () => t.menu('Sort A to Z'));
    await shows(ctx, sorted);
    await undo(ctx);
    await shows(ctx, BASE);
    await redo(ctx);
    const wb = await save(ctx);
    assert.deepEqual([2, 3, 4, 5].map((r) => [wb.getWorksheet('Data').getCell(`A${r}`).value, wb.getWorksheet('Data').getCell(`D${r}`).formula]), [['pear', 'B2*2'], ['cherry', 'B3*2'], ['fig', 'B4*2'], ['apple', 'B5*2']]);
    await reopen(ctx);
    await shows(ctx, sorted);
  });

  // ----- sheet tabs -----

  uiTest('tabs: add, rename (F2), a refused name, duplicate, move, colour, hide, unhide, delete, drag; undo, redo, save, reopen', { timeout: 180_000 }, async () => {
    const ctx = await open('tabs');
    const { t } = ctx;
    await act(ctx, () => t.click('.fv-tab-add'));
    assert.deepEqual(names(ctx).length, 5);
    await undo(ctx);
    assert.deepEqual(names(ctx), ['Data', 'Sums', 'Notes', 'Secret[hidden]']);
    await act(ctx, () => tabMenu(ctx, 'Data', 'Insert sheet'));
    const added = names(ctx)[1];
    await act(ctx, async () => {
      await t.eval(() => document.querySelector('.fv-tab-active').focus()); // the new sheet; F6 reaches its tab
      await t.press('F2');
      await t.type('Extra');
      await t.press('Enter');
    });
    assert.deepEqual(names(ctx), ['Data', 'Extra', 'Sums', 'Notes', 'Secret[hidden]']);
    await act(ctx, async () => {
      await tabMenu(ctx, 'Data', 'Rename');
      await t.type('Fruit list');
      await t.press('Enter');
    });
    assert.deepEqual(await t.labels('.fv-tab'), ['Fruit list', 'Extra', 'Sums', 'Notes']);
    // a name that is taken: refused, the box opens again with it, Escape gives the old name back
    await refused(
      ctx,
      async () => {
        await tabMenu(ctx, 'Notes', 'Rename');
        await t.type('sums');
        await t.press('Enter');
      },
      /name/i,
    );
    assert.equal(await t.eval(() => document.querySelector('.fv-tab-rename')?.value), 'sums');
    await t.press('Escape');
    assert.deepEqual(await t.labels('.fv-tab'), ['Fruit list', 'Extra', 'Sums', 'Notes']);
    await act(ctx, () => tabMenu(ctx, 'Fruit list', 'Duplicate'));
    assert.equal(names(ctx).length, 6);
    await act(ctx, () => tabMenu(ctx, 'Notes', 'Move left'));
    await act(ctx, () => tabMenu(ctx, 'Notes', 'Tab colour', 'Green'));
    await act(ctx, () => tabMenu(ctx, 'Notes', 'Hide'));
    assert.equal((await t.labels('.fv-tab')).includes('Notes'), false);
    await act(ctx, () => tabMenu(ctx, 'Sums', 'Unhide', 'Notes'));
    api.answer('sheetDelete', undefined);
    await refused(ctx, () => tabMenu(ctx, 'Extra', 'Delete'), /cancel/i);
    api.answer('sheetDelete', 'Delete');
    await act(ctx, () => tabMenu(ctx, 'Extra', 'Delete'));
    const before = names(ctx);
    await act(ctx, async () => {
      const from = await t.need('box', '.fv-tab', 'Sums');
      const to = await t.need('box', '.fv-tab', 'Fruit list');
      await t.drag(from, { cx: to.x + 3, cy: to.cy });
    });
    const after = names(ctx);
    assert.equal(after[0], 'Sums');
    await undo(ctx);
    assert.deepEqual(names(ctx), before);
    await redo(ctx);
    assert.deepEqual(names(ctx), after);
    const wb = await save(ctx);
    assert.deepEqual(wb.worksheets.map((w) => w.name + (w.state === 'visible' ? '' : `[${w.state}]`)), after);
    assert.equal(wb.getWorksheet('Sums').getCell('A1').formula, "SUM('Fruit list'!B2:B5)");
    assert.equal(wb.getWorksheet('Notes').properties.tabColor?.argb, 'FF00B050');
    await reopen(ctx);
    assert.deepEqual(await t.labels('.fv-tab').catch(() => ctx.t.labels('.fv-tab')), after.filter((n) => !n.includes('[')));
  });

  // ----- resize -----

  uiTest('resize: drag, double-click auto-fit, Column width… and Row height… boxes; undo, redo, save, reopen', { timeout: 120_000 }, async () => {
    const ctx = await open('resize', (wb) => (wb.getWorksheet('Data').getCell('C4').value = 'a much longer colour name that does not fit'));
    const { t } = ctx;
    const width = async (col) => Math.round((await t.box('.fv-ch', col)).w);
    const height = async (row) => Math.round((await t.box('.fv-rh', String(row))).h);
    const w0 = await width('B');
    const edge = await t.need('box', '.fv-ch', 'B');
    await act(ctx, () => t.drag({ cx: edge.r - 1, cy: edge.cy }, { cx: edge.r + 39, cy: edge.cy }));
    assert.equal(await width('B'), w0 + 40);
    await undo(ctx);
    assert.equal(await width('B'), w0);
    await redo(ctx);
    assert.equal(await width('B'), w0 + 40);
    const bottom = await t.need('box', '.fv-rh', '2');
    await act(ctx, () => t.drag({ cx: bottom.cx, cy: bottom.b - 1 }, { cx: bottom.cx, cy: bottom.b + 19 }));
    assert.equal(await height(2), Math.round(bottom.h) + 20);
    const c = await t.need('box', '.fv-ch', 'C');
    await act(ctx, () => t.clickAt({ cx: c.r - 1, cy: c.cy }, { count: 2 }));
    const fitted = await width('C');
    assert.ok(fitted > 200, `auto-fit made C ${fitted} px wide`);
    await t.click('.fv-ch', 'A', { button: 'right' });
    await t.menu('Column width…');
    await act(ctx, async () => {
      await t.type('150');
      await t.press('Enter');
    });
    assert.equal(await width('A'), 150);
    await t.click('.fv-rh', '4', { button: 'right' });
    await t.menu('Row height…');
    await act(ctx, async () => {
      await t.type('44');
      await t.press('Enter');
    });
    assert.equal(await height(4), 44);
    const wb = await save(ctx);
    const ws = wb.getWorksheet('Data');
    assert.ok(Math.abs(ws.getRow(4).height - 33) < 0.8, `row 4: ${ws.getRow(4).height} pt`);
    assert.ok(ws.getColumn(3).width > ws.getColumn(2).width);
    const sizes = [await width('A'), await width('B'), await width('C'), await height(2), await height(4)];
    await reopen(ctx);
    const back = [];
    for (const [sel, label, k] of [['.fv-ch', 'A', 'w'], ['.fv-ch', 'B', 'w'], ['.fv-ch', 'C', 'w'], ['.fv-rh', '2', 'h'], ['.fv-rh', '4', 'h']]) back.push(Math.round((await ctx.t.need('box', sel, label))[k]));
    back.forEach((v, i) => assert.ok(Math.abs(v - sizes[i]) <= 1, `sizes after reopening: ${back} for ${sizes}`));
  });

  // ----- filter -----

  uiTest('filter: Alt+Down hides rows in the view only; an edit over hidden rows is blocked; the file stays clean', { timeout: 120_000 }, async () => {
    const ctx = await open('filter');
    const { t } = ctx;
    const before = fs.readFileSync(ctx.uri.fsPath);
    await t.cell('C', 2);
    await t.press('Alt+ArrowDown');
    await t.click('.fv-filter-item', 'green (1)');
    await t.click('.fv-filter-item', 'purple (1)');
    await t.click('.fv-filter button', 'OK');
    await h.waitFor(async () => /2 rows hidden/.test(await t.status()), { message: 'the filter' });
    await shows(ctx, [BASE[0], [null, null, null, null], BASE[2], [null, null, null, null], BASE[4]], COLS, [1, 2, 3, 4, 5]);
    assert.equal(state(ctx).dirty, false);
    await t.cell('A', 3);
    await t.cell('A', 5, { shift: true });
    await refused(ctx, () => t.press('Delete'), /hidden by the filter/);
    // typing in one shown cell changes that cell only
    await t.cell('A', 5);
    await act(ctx, async () => {
      await t.type('plum');
      await t.press('Enter');
    });
    await undo(ctx);
    await t.cell('C', 3);
    await t.press('Alt+ArrowDown');
    await t.need('box', '.fv-filter-item', 'green (1)'); // the buttons move down when the values arrive
    await t.click('.fv-filter button', 'Clear filter');
    await h.waitFor(async () => /Filter cleared/.test(await t.status()), { message: 'the filter to go' });
    await shows(ctx, BASE);
    assert.equal(state(ctx).dirty, false);
    assert.deepEqual(fs.readFileSync(ctx.uri.fsPath), before);
  });

  uiTest('filter: a column with many different values lists them one under the other', async () => {
    const ctx = await open('filter-many', (wb) => {
      for (let r = 2; r <= 60; r++) wb.getWorksheet('Notes').getCell(`A${r}`).value = `value ${r}`;
    });
    const { t } = ctx;
    await t.click('.fv-tab', 'Notes');
    await t.cell('A', 2);
    await t.press('Alt+ArrowDown');
    await t.need('box', '.fv-filter-item', 'value 3 (1)');
    const [a, b] = await t.eval(() => [...document.querySelectorAll('.fv-filter-item')].slice(1, 3).map((e) => [e.getBoundingClientRect().height, e.scrollHeight]));
    assert.ok(a[0] >= a[1] && b[0] >= b[1], `the rows are cut: ${a} ${b}`);
  });

  // ----- find -----

  uiTest('find: values, formulas, all sheets; Replace and Replace all; undo, redo, save, reopen', { timeout: 120_000 }, async () => {
    const ctx = await open('find');
    const { t } = ctx;
    const count = (re) => h.waitFor(async () => re.test((await t.text('.fv-find-count')) ?? ''), { message: `the count ${re}` }).catch(async (err) => {
      throw new Error(`${err.message}, shown: ${await t.text('.fv-find-count')}`);
    });
    await t.cell('A', 1);
    await t.press('Control+f');
    await t.type('red');
    await count(/^(\d of )?2\b/);
    await t.press('Enter');
    await h.waitFor(() => t.eval(() => document.querySelector('.fv-namebox').value === 'C3'), { message: 'C3 to be selected' });
    await t.press('Alt+b'); // all sheets: Notes!A1 too (and the hidden sheet's text, never opened)
    await count(/^(\d of )?[34]\b/);
    await t.press('Alt+b');
    await count(/^(\d of )?2\b/);
    await t.press('Control+a');
    await t.type('B3*');
    await t.press('Alt+l');
    await count(/^(\d of )?1\b/);
    await t.press('Alt+l');
    await t.press('Control+a');
    await t.type('red');
    await t.click('.fv-find-toggle');
    await t.type('blue');
    await count(/^(\d of )?2\b/);
    await act(ctx, () => t.press('Enter')); // Replace: the match that is selected
    await act(ctx, () => t.click('.fv-find button', 'Replace all'));
    await t.press('Escape');
    const blue = BASE.map((r) => r.map((v) => (v === 'red' ? 'blue' : v)));
    await shows(ctx, blue);
    await undo(ctx, 2);
    await shows(ctx, BASE);
    await redo(ctx, 2);
    const wb = await save(ctx);
    assert.deepEqual([wb.getWorksheet('Data').getCell('C3').value, wb.getWorksheet('Data').getCell('C5').value, wb.getWorksheet('Notes').getCell('A1').value], ['blue', 'blue', 'red note']);
    await reopen(ctx);
    await shows(ctx, blue);
  });

  uiTest('text boxes: Ctrl+A and typing replaces the text; VS Code does not select the new text again', async () => {
    const ctx = await open('select-all');
    const { t } = ctx;
    const check = async (what, start) => {
      await start();
      await t.type('old');
      await t.press('Control+a');
      await t.type('n');
      await h.sleep(400); // VS Code's own Select All used to arrive here
      assert.deepEqual(await t.eval(() => [document.activeElement.value, document.activeElement.selectionStart]), ['n', 1], what);
      await t.type('ew');
      assert.equal(await t.eval(() => document.activeElement.value), 'new', what);
      await t.press('Escape');
    };
    await t.cell('A', 6);
    await check('cell editor', async () => {});
    await check('name box', () => t.press('Control+g'));
    await check('Find', () => t.press('Control+f'));
    await check('Column width', async () => {
      await t.click('.fv-ch', 'A', { button: 'right' });
      await t.menu('Column width…');
    });
    assert.equal(state(ctx).dirty, false);
  });

  uiTest('Ctrl+Z in a box undoes the typing there, not the document', async () => {
    const ctx = await open('undo-in-box');
    const { t } = ctx;
    await t.cell('A', 6);
    await act(ctx, async () => {
      await t.type('plum');
      await t.press('Enter');
    });
    const { version } = state(ctx);
    const boxes = {
      'Column width': async () => {
        await t.click('.fv-ch', 'A', { button: 'right' });
        await t.menu('Column width…');
        await t.type('99');
      },
      'name box': async () => {
        await t.press('Control+g');
        await t.type('B2');
      },
      'filter dialog': async () => {
        await t.cell('C', 2);
        await t.press('Alt+ArrowDown');
        await t.need('box', '.fv-filter-item', 'green (1)');
      },
    };
    for (const [name, start] of Object.entries(boxes)) {
      await start();
      await t.press('Control+z');
      await h.sleep(400);
      assert.equal(state(ctx).version, version, `${name}: the document is not changed`);
      await t.press('Escape');
    }
    assert.deepEqual(await t.grid(['A'], [6]), [['plum']]);
  });

  uiTest('Ctrl+F, Ctrl+H, Ctrl+G, F3 and F6 in a dialog keep the dialog and its text', async () => {
    const ctx = await open('dialog-keys');
    const { t } = ctx;
    await t.cell('A', 6);
    await t.press('Shift+F2');
    await t.type('my note');
    for (const key of ['Control+f', 'Control+h', 'Control+g', 'F3', 'F6', 'Shift+F6']) {
      await t.press(key);
      await h.sleep(200);
      assert.deepEqual(await t.eval(() => [document.activeElement.value, !!document.activeElement.closest('[aria-modal="true"]')]), ['my note', true], key);
    }
    await act(ctx, () => t.press('Control+Enter'));
  });

  uiTest('Ctrl+S while a sheet is renamed keeps the name and saves; a refused name is not saved', async () => {
    const ctx = await open('rename-save');
    const { t } = ctx;
    const inFile = async () => {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(fs.readFileSync(ctx.uri.fsPath));
      return wb.worksheets.map((w) => w.name);
    };
    await tabMenu(ctx, 'Notes', 'Rename');
    await t.type('Final');
    await t.press('Control+s');
    await h.waitFor(async () => (await inFile())[2] === 'Final', { message: 'the name in the file' });
    assert.equal(state(ctx).dirty, false);
    await tabMenu(ctx, 'Final', 'Rename');
    await refused(
      ctx,
      async () => {
        await t.type('data');
        await t.press('Control+s');
      },
      /name/i,
    );
    assert.equal((await inFile())[2], 'Final');
    await t.press('Escape');
  });

  uiTest('"+" and Insert sheet open the new sheet, so typing goes there; Duplicate opens the copy', async () => {
    const ctx = await open('new-sheet');
    const { t } = ctx;
    await t.cell('A', 2);
    await act(ctx, () => t.click('.fv-tab-add'));
    assert.equal(await t.text('.fv-tab-active'), 'Sheet5');
    await act(ctx, async () => {
      await t.type('typed after +');
      await t.press('Enter');
    });
    await act(ctx, () => tabMenu(ctx, 'Sums', 'Duplicate'));
    assert.equal(await t.text('.fv-tab-active'), 'Sums (2)');
    const wb = await save(ctx);
    assert.deepEqual([wb.getWorksheet('Data').getCell('A2').value, wb.getWorksheet('Sheet5').getCell('A1').value], ['pear', 'typed after +']);
  });

  uiTest('a new sheet asked for while a save runs: typing waits for it; a click on another tab keeps that tab', async () => {
    const ctx = await open('late-sheet', (wb) => {
      const big = wb.addWorksheet('Big');
      for (let r = 1; r <= 9000; r++) big.addRow([r, `text ${r}`, r * 2, r / 3]);
    });
    const { t } = ctx;
    /** Types into Big!A3 and saves; the save is held, so the edit that follows has to wait for it until finishSave(). */
    const saving = async (text) => {
      await t.click('.fv-tab', 'Big');
      await t.cell('A', 3);
      await act(ctx, async () => {
        await t.type(text);
        await t.press('Enter');
      });
      const running = holdSave(ctx);
      await t.press('Control+s');
      await h.waitFor(running, { message: 'the save to write the file' });
    };
    await saving('5000');
    await act(ctx, async () => {
      await t.click('.fv-tab-add');
      await t.type('Title');
      await t.press('Enter');
      finishSave();
    }, 2);
    assert.equal(await t.text('.fv-tab-active'), 'Sheet6');
    await saving('6000');
    await act(ctx, async () => {
      await tabMenu(ctx, 'Sums', 'Duplicate');
      await t.click('.fv-tab', 'Notes');
      await t.cell('B', 2);
      assert.ok(!names(ctx).includes('Sums (2)'), 'the copy waits for the save');
      finishSave();
    });
    assert.equal(await t.text('.fv-tab-active'), 'Notes');
    await act(ctx, async () => {
      await t.type('77');
      await t.press('Enter');
    });
    const wb = await save(ctx);
    const at = (sheet, ref) => wb.getWorksheet(sheet).getCell(ref).value;
    assert.deepEqual([at('Big', 'A3'), at('Sheet6', 'A1'), at('Notes', 'B2'), at('Sums (2)', 'A1').formula], [6000, 'Title', 77, 'SUM(Data!B2:B5)']);
  });

  uiTest('a refusal does not cover the sheet tabs', async () => {
    const ctx = await open('wide-refusal');
    const { t } = ctx;
    await t.cell('B', 1);
    await refused(ctx, () => t.tool('Delete column'), /used by formulas/);
    const free = await t.eval(() => [...document.querySelectorAll('.fv-tab')].map((x) => {
      const r = x.getBoundingClientRect();
      return document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2)?.closest('.fv-tab') === x;
    }));
    assert.deepEqual(free, [true, true, true]);
    await t.click('.fv-tab', 'Sums');
    assert.equal(await t.text('.fv-tab-active'), 'Sums');
  });

  uiTest('a read-only workbook (editing off) shows none of the controls', async () => {
    const ctx = await open('off');
    const config = vscode.workspace.getConfiguration('fileStudio');
    try {
      assert.ok(await ctx.t.box('.fv-toolbar'));
      await config.update('editing.enabled', false, vscode.ConfigurationTarget.Global);
      await h.waitFor(async () => !(await ctx.t.box('.fv-toolbar')), { message: 'the toolbar to go' });
      assert.equal(await ctx.t.box('.fv-tab-add'), null);
      await ctx.t.cell('A', 1);
      await ctx.t.press('Control+b');
      await h.sleep(300);
      assert.equal(state(ctx).dirty, false);
    } finally {
      await config.update('editing.enabled', undefined, vscode.ConfigurationTarget.Global);
    }
  });

  test('Ctrl+C and Ctrl+V with the real clipboard: the copied cell is pasted', async () => {
    const ctx = await open('paste');
    await ctx.t.cell('A', 2);
    await ctx.t.press('Control+c');
    await h.waitFor(async () => /^Copied 1 cell/.test(await ctx.t.status()), { message: 'the copy' });
    await ctx.t.cell('A', 6);
    await ctx.t.press('Control+v');
    await h.waitFor(async () => (await ctx.t.grid(['A'], [6]))[0][0] === 'pear', { message: 'the pasted cell' });
  });

  test('the real clipboard after a menu was closed, and Paste transposed from the cell menu', async () => {
    const ctx = await open('paste-turn');
    const { t } = ctx;
    await t.cell('A', 2);
    await t.cell('C', 2, { shift: true });
    await t.press('Control+c');
    await h.waitFor(async () => /^Copied 3 cells/.test(await t.status()), { message: 'the copy' });
    await rightClick(ctx, 'A', 6);
    await t.press('Escape');
    await act(ctx, () => t.press('Shift+Insert'));
    assert.deepEqual(await t.grid(['A', 'B', 'C'], [6]), [['pear', '3', 'green']]);
    await rightClick(ctx, 'E', 1);
    await act(ctx, () => t.menu('Paste transposed'));
    assert.deepEqual(await t.grid(['E'], [1, 2, 3]), [['pear'], ['3'], ['green']]);
  });
});
