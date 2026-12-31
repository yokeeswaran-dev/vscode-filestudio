// xlsx formatting and sheet operations in the edit model (src/renderers/sheet.ts, EDITING P4 sub-sections, 0.2.2 S2a):
//   - style (cells, whole rows / columns / sheet), clear formats / clear all, merge / unmerge, resize, sheetAdd,
//     sheetMove, sheetHide, tabColor: plan (file operations), apply (display), invert (undo), redo
//   - every block of these kinds (contract §5.5) with its message and `where`, and a blocked plan changes nothing
//   - dark launch (SPEC-0.2.2 §1.2) ended in S4: planEdit plans these kinds (planEditForTest is the same function)
//   - big (lazy) sheets: the row-window limit, the lazy "has a formula" flag (fail closed) for sheetMove
//   - an edit-model fuzz over these kinds: undo-all = the loaded model, redo-all = the same display and ids
// Excel facts behind the rules (Excel 16 build 20625, COM probe in the p17-s2 track): merging copies the upper-left
// cell's format to every cell of the area; Clear Formats of a whole merged area unmerges it, of a part is refused;
// Clear All removes notes, links and data validation; formatting a whole column creates the cells where a formatted
// row crosses it (and the other way round); formatting the whole sheet sets every column and every formatted row.
// Run with `npm test` (it bundles the renderers into test/.out/ first).
const { test } = require('node:test');
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const S = require('../.out/sheet.js');

const MAX_ROWS = 1048576;
const MAX_COLS = 16384;
const P = (model, intent) => S.planEditForTest(model, intent);

async function builtModel(build, patch) {
  const wb = new ExcelJS.Workbook();
  build(wb);
  let bytes = new Uint8Array(await wb.xlsx.writeBuffer());
  if (patch) {
    const zip = await JSZip.loadAsync(bytes);
    await patch(zip);
    bytes = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  }
  return { model: S.workbookToModel(await S.loadWorkbook(bytes)), bytes };
}

/** Rows of one sheet with resolved styles (indices differ between models). */
function grid(model, sheet) {
  // A big (lazy) sheet: only the rows the lazy tests load (10-20) can be read.
  const lazy = model.isLazy(model.getMeta().sheets[sheet].id);
  const rows = lazy ? lazyWindow(model, sheet) : model.getRows(sheet, 0, model.getMeta().sheets[sheet].rowCount + 20).rows;
  // getRows may add styles to the style table: read the styles after it.
  const styles = model.getMeta().styles;
  if (!Array.isArray(rows)) return rows;
  return rows.map((row) => ({ r: row.r, cells: row.cells.map(({ s, ...rest }) => (s ? { ...rest, style: styles[s] } : rest)) }));
}

function lazyWindow(model, sheet) {
  try {
    return model.getRows(sheet, 10, 21).rows;
  } catch (e) {
    if (/not loaded/.test(String(e))) return 'not loaded';
    throw e;
  }
}

/** Everything the webview sees: meta of every sheet (styles resolved) and every grid. */
function snap(model) {
  const grids = model.getMeta().sheets.map((_, i) => grid(model, i));
  const meta = model.getMeta();
  const res = (info) => Object.fromEntries(Object.entries(info).map(([k, v]) => [k, v.s ? { ...v, s: meta.styles[v.s] } : v]));
  return JSON.stringify({
    active: meta.activeSheet,
    sheets: meta.sheets.map((s, i) => ({ ...s, rows: res(s.rows), cols: res(s.cols), grid: grids[i] })),
  });
}

const cell = (model, sheet, r, c) => grid(model, sheet).find((row) => row.r === r)?.cells.find((x) => x.c === c);

function doP4(model, intent) {
  const plan = P(model, intent);
  assert.ok(plan && plan.kind, `expected an Edit, got ${JSON.stringify(plan)}`);
  S.applyEdit(model, plan);
  return plan;
}

/** The plan is blocked with `code`, and planning changed nothing the webview sees. */
function blocked(model, intent, code, message) {
  const before = snap(model);
  const plan = P(model, intent);
  assert.ok(plan.blocked, `expected a block, got ${JSON.stringify(plan).slice(0, 300)}`);
  const b = plan.blocked.find((x) => x.code === code);
  assert.ok(b, `expected code ${code}, got ${JSON.stringify(plan.blocked)}`);
  if (message) assert.match(b.message, message);
  assert.equal(snap(model), before, 'a blocked plan changes nothing');
  return b;
}

/** apply -> invert -> redo: undo gives the exact display back, redo the exact display of the first apply. */
function roundTrip(model, intent) {
  const base = snap(model);
  const plan = doP4(model, intent);
  const applied = snap(model);
  S.invertEdit(model, plan);
  assert.equal(snap(model), base, 'undo restores everything');
  S.applyEdit(model, plan);
  assert.equal(snap(model), applied, 'redo gives the same display');
  return plan;
}

const style = (sheetId, ranges, delta) => ({ kind: 'style', sheetId, ranges, delta });
const rg = (r0, c0, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 });

function basicBook(wb) {
  const ws = wb.addWorksheet('Data');
  ws.getCell('A1').value = 'x';
  ws.getCell('B2').value = 5;
  ws.getCell('B2').numFmt = '0.00';
  ws.getCell('C3').value = { formula: 'B2*2', result: 10 };
  wb.addWorksheet('Other').getCell('A1').value = 1;
}

// ----- dark launch -----

test('dark launch over (S4): planEdit plans every S2a kind, the same as planEditForTest', async () => {
  const { model } = await builtModel(basicBook);
  const intents = [
    style('s1', [rg(0, 0)], { bold: true }),
    { kind: 'clear', sheetId: 's1', ranges: [rg(0, 0)], what: 'formats' },
    { kind: 'clear', sheetId: 's1', ranges: [rg(0, 0)], what: 'all' },
    { kind: 'merge', sheetId: 's1', range: rg(0, 0, 1, 1) },
    { kind: 'unmerge', sheetId: 's1', range: rg(0, 0, 1, 1) },
    { kind: 'resize', sheetId: 's1', axis: 'row', index: [0], size: 30 },
    { kind: 'sheetAdd', index: 0 },
    { kind: 'sheetMove', sheetId: 's1', index: 1 },
    { kind: 'sheetHide', sheetId: 's2', hidden: true },
    { kind: 'tabColor', sheetId: 's1', argb: 'FF00FF00' },
  ];
  for (const i of intents) {
    const plan = S.planEdit(model, i);
    assert.ok(plan.kind || plan.noop, `planEdit plans ${i.kind}: ${JSON.stringify(plan).slice(0, 200)}`);
    assert.equal(S.planEditForTest, S.planEdit);
  }
});

// ----- style -----

test('style: every cell of the range gets the delta (existing and new cells), values stay; undo / redo exact', async () => {
  const { model } = await builtModel(basicBook);
  const plan = roundTrip(model, style('s1', [rg(0, 0, 2, 1)], { bold: true, fill: 'FFFF0000' }));
  assert.equal(plan.kind, 'style');
  assert.equal(plan.structural, false);
  assert.equal(plan.after.ops.length, 1);
  const op = plan.after.ops[0];
  assert.equal(op.kind, 'cells');
  assert.equal(op.sheet, 1);
  assert.equal(op.cells.length, 6, 'A1:B3 = 6 cells');
  for (const [, , patch] of op.cells) assert.deepEqual(patch, { style: [{ bold: true, fill: 'FFFF0000' }] });
  assert.deepEqual(cell(model, 0, 0, 0), { c: 0, t: 's', v: 'x', w: 'x', style: { font: { bold: true }, fill: '#FF0000' } });
  assert.deepEqual(cell(model, 0, 1, 1), { c: 1, t: 'n', v: 5, w: '5.00', style: { font: { bold: true }, fill: '#FF0000', numFmt: '0.00' } });
  assert.deepEqual(cell(model, 0, 1, 0), { c: 0, t: 'z', style: { font: { bold: true }, fill: '#FF0000' } }, 'a new, empty, formatted cell');
  assert.equal(model.cellState('s1', 0, 0).value.v, 'x', 'content comes from the loaded cell');
});

test('style: each delta property shows like the file will have it; null removes; later deltas win', async () => {
  const { model } = await builtModel(basicBook);
  doP4(model, style('s1', [rg(0, 0)], {
    italic: true, underline: 'double', strike: true, fontColor: 'FF00FF00', hAlign: 'center', vAlign: 'center', wrap: true, numFmt: '0%',
    border: { top: { style: 'thin', color: 'FF0000FF' }, left: { style: 'dashed' } },
  }));
  assert.deepEqual(cell(model, 0, 0, 0).style, {
    font: { italic: true, underline: 'double', strike: true, color: '#00FF00' },
    border: { top: { style: 'thin', color: '#0000FF' }, left: { style: 'dashed' } },
    align: { h: 'center', v: 'middle', wrap: true },
    numFmt: '0%',
  });
  doP4(model, style('s1', [rg(0, 0)], { italic: false, underline: null, strike: false, fontColor: null, hAlign: null, vAlign: null, wrap: false, numFmt: 'General', border: { top: null, left: null } }));
  assert.equal(cell(model, 0, 0, 0).style, undefined, 'back to the default look');
  // quotePrefix has no look but is a file change: still one cell patch
  const q = P(model, style('s1', [rg(0, 0)], { quotePrefix: true }));
  assert.deepEqual(q.after.ops[0].cells, [[0, 0, { style: [{ quotePrefix: true }] }]]);
});

test('style with outline: borders on the outer edge of each range only; undo / redo exact; not for whole rows and columns', async () => {
  const { model } = await builtModel(basicBook);
  const thin = { style: 'thin' };
  const all = { border: { top: thin, bottom: thin, left: thin, right: thin } };
  const plan = roundTrip(model, { ...style('s1', [rg(1, 1, 3, 3), rg(6, 6)], all), outline: true });
  assert.equal(plan.after.ops[0].cells.length, 9, '8 edge cells and one single cell');
  const sides = (r, c) => Object.keys(cell(model, 0, r, c)?.style?.border ?? {}).sort().join();
  assert.deepEqual([sides(1, 1), sides(1, 2), sides(1, 3), sides(2, 1), sides(2, 2), sides(2, 3), sides(3, 1), sides(3, 2), sides(3, 3)], ['left,top', 'top', 'right,top', 'left', '', 'right', 'bottom,left', 'bottom', 'bottom,right']);
  assert.equal(sides(6, 6), 'bottom,left,right,top');
  for (const range of [rg(0, 0, 1048575, 0), rg(0, 0, 0, 16383)]) {
    blocked(model, { ...style('s1', [range], all), outline: true }, 'unsupported', /^Select cells, not whole rows or columns/);
  }
});

/** The sides with a border of every visible cell of `range`, as 'A1:left,top'. */
const borderSides = (model, g) =>
  grid(model, 0).flatMap((row) =>
    row.cells.filter((c) => row.r >= g.r0 && row.r <= g.r1 && c.c >= g.c0 && c.c <= g.c1 && c.style?.border).map((c) => `${'ABCDEFGH'[c.c]}${row.r + 1}:${Object.keys(c.style.border).sort().join()}`),
  );

test('style with outline: rows hidden by a filter do not open the border, each visible block has its own (as Excel BorderAround)', async () => {
  const thin = { style: 'thin' };
  const all = { border: { top: thin, bottom: thin, left: thin, right: thin } };
  const outline = async (g) => {
    const { model } = await builtModel((wb) => {
      const ws = wb.addWorksheet('Data');
      for (let r = 1; r <= 10; r++) ws.getCell(`A${r}`).value = r;
      ws.autoFilter = 'A1:H10';
      for (const r of [3, 7]) ws.getRow(r).hidden = true;
    });
    roundTrip(model, { ...style('s1', [g], all), outline: true });
    return borderSides(model, g).join(' ');
  };
  assert.equal(await outline(rg(0, 1, 2, 1)), 'B1:left,right,top B2:bottom,left,right', 'the last row is hidden');
  assert.equal(await outline(rg(2, 0, 3, 1)), 'A4:bottom,left,top B4:bottom,right,top', 'the first row is hidden');
  assert.equal(await outline(rg(1, 0, 4, 0)), 'A2:bottom,left,right,top A4:left,right,top A5:bottom,left,right', 'a row between is hidden');
});

test('style with outline: ranges that overlap keep the lines of both', async () => {
  const { model } = await builtModel(basicBook);
  const thin = { style: 'thin' };
  const all = { border: { top: thin, bottom: thin, left: thin, right: thin } };
  roundTrip(model, { ...style('s1', [rg(3, 3, 6, 6), rg(1, 1, 4, 4)], all), outline: true });
  const at = (r, c) => borderSides(model, rg(r, c)).join();
  assert.deepEqual([at(3, 3), at(3, 4), at(4, 3), at(4, 4)], ['D4:left,top', 'E4:right,top', 'D5:bottom,left', 'E5:bottom,right']);
});

test('style: bad deltas and bad ranges are invalid; an empty delta is no edit', async () => {
  const { model } = await builtModel(basicBook);
  const bad = [
    { bold: 'yes' }, { fontColor: 'red' }, { fill: '#FF0000' }, { underline: 'wavy' }, { hAlign: 'middle' }, { vAlign: 'middle' },
    { border: { top: { style: 'slantDashDot' } } }, { border: { diagonal: null } }, { numFmt: 'a\u0001b' }, { numFmt: '' }, { numFmt: 'x'.repeat(256) },
    { size: 12 }, null,
  ];
  for (const delta of bad) assert.ok(P(model, style('s1', [rg(0, 0)], delta)).invalid, JSON.stringify(delta));
  assert.ok(P(model, style('s1', [rg(0, 0, 0, MAX_COLS)], { bold: true })).invalid, 'past the last column');
  assert.ok(P(model, style('s1', [{ r0: 2, c0: 0, r1: 1, c1: 0 }], { bold: true })).invalid, 'r0 > r1');
  assert.ok(P(model, style('s1', 'A1', { bold: true })).invalid);
  assert.ok(P(model, style('s9', [rg(0, 0)], { bold: true })).invalid, 'unknown sheet');
  assert.deepEqual(P(model, style('s1', [rg(0, 0)], {})), { noop: true });
  assert.ok(P(model, style('s1', [rg(0, 0, 9999, 199)], { bold: true })).invalid, '2,000,000 cells is too large');
});

test('style: a range touching a merged area formats the whole area (Excel selects all of it)', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.mergeCells('A1:B2');
    ws.getCell('A1').value = 'm';
  });
  const plan = roundTrip(model, style('s1', [rg(0, 1)], { bold: true }));
  assert.deepEqual(plan.after.ops[0].cells.map(([r, c]) => [r, c]), [[0, 0], [0, 1], [1, 0], [1, 1]]);
});

test('style: rows hidden by a filter keep their format (Excel formats the visible cells only)', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    for (let r = 1; r <= 5; r++) ws.getCell(`A${r}`).value = r;
    ws.autoFilter = 'A1:A5';
    ws.getRow(3).hidden = true;
  });
  const plan = P(model, style('s1', [rg(1, 0, 4, 0)], { bold: true }));
  assert.deepEqual(plan.after.ops[0].cells.map(([r]) => r), [1, 3, 4], 'row 3 (index 2) is skipped');
});

test('style: a protected sheet is blocked', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Locked');
    ws.getCell('A1').value = 1;
    ws.protect('', {});
  });
  const b = blocked(model, style('s1', [rg(0, 0)], { bold: true }), 'protected', /The sheet is protected in Excel\./);
  assert.deepEqual(b.where, ['Locked!A1']);
});

test('style: a whole column sets the column format, formats its cells and creates the cells where a formatted row crosses it', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('C3').value = 1;
    ws.getCell('A5').value = 'row 5';
    ws.getRow(5).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } };
    ws.getColumn(6).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
  });
  const before = snap(model);
  const plan = roundTrip(model, style('s1', [rg(0, 2, MAX_ROWS - 1, 2)], { bold: true }));
  const cells = plan.after.ops.find((o) => o.kind === 'cells');
  assert.deepEqual(cells.cells.map(([r, c]) => [r, c]), [[2, 2], [4, 2]], 'C3 (exists) and C5 (row 5 is formatted)');
  const colOp = plan.after.ops.find((o) => o.kind === 'colProps');
  assert.deepEqual(colOp, { kind: 'colProps', sheet: 1, cols: [2], style: [{ bold: true }] });
  const meta = model.getMeta();
  assert.deepEqual(meta.styles[meta.sheets[0].cols[2].s], { font: { bold: true } });
  assert.deepEqual(cell(model, 0, 4, 2).style, { font: { bold: true }, fill: '#FF0000' }, 'C5 = row 5 format + bold');
  // a whole row: the row format, its cells, and the cells where formatted columns cross it (C now, and F)
  const rowPlan = roundTrip(model, style('s1', [rg(7, 0, 7, MAX_COLS - 1)], { italic: true }));
  assert.deepEqual(rowPlan.after.ops.find((o) => o.kind === 'cells').cells.map(([r, c]) => [r, c]), [[7, 2], [7, 5]]);
  assert.deepEqual(rowPlan.after.ops.find((o) => o.kind === 'rowProps'), { kind: 'rowProps', sheet: 1, rows: [7], style: [{ italic: true }] });
  assert.deepEqual(cell(model, 0, 7, 2).style, { font: { bold: true, italic: true } });
  assert.deepEqual(cell(model, 0, 7, 5).style, { font: { italic: true }, fill: '#FFFF00' });
  S.invertEdit(model, rowPlan);
  S.invertEdit(model, plan);
  assert.equal(snap(model), before);
});

test('style: the whole sheet sets every column and every formatted row, no new cells', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('D2').value = 1;
    ws.getCell('A4').value = 'r';
    ws.getRow(4).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } };
  });
  const plan = roundTrip(model, style('s1', [rg(0, 0, MAX_ROWS - 1, MAX_COLS - 1)], { bold: true }));
  const colOp = plan.after.ops.find((o) => o.kind === 'colProps');
  assert.equal(colOp.cols.length, MAX_COLS);
  assert.deepEqual(plan.after.ops.find((o) => o.kind === 'rowProps').rows, [3]);
  assert.deepEqual(plan.after.ops.find((o) => o.kind === 'cells').cells.map(([r, c]) => [r, c]), [[1, 3], [3, 0]]);
});

// ----- clear formats / clear all -----

test('clear formats: styles go back to the default cell format, values stay; a whole merged area is unmerged', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 'x';
    ws.getCell('A1').font = { bold: true };
    ws.getCell('B1').numFmt = '0.00';
    ws.getCell('B1').value = 2;
    ws.mergeCells('C1:D2');
    ws.getCell('C1').value = 'm';
    ws.getCell('C1').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } };
  });
  const plan = roundTrip(model, { kind: 'clear', sheetId: 's1', ranges: [rg(0, 0, 1, 3)], what: 'formats' });
  assert.equal(plan.label, 'Clear formats');
  assert.equal(plan.structural, true, 'it unmerges');
  assert.deepEqual(plan.after.ops[0], { kind: 'unmerge', sheet: 1, range: rg(0, 2, 1, 3) });
  const cells = plan.after.ops[1];
  assert.ok(cells.cells.every(([, , p]) => JSON.stringify(p) === '{"styleFrom":"default"}'));
  assert.deepEqual(cell(model, 0, 0, 0), { c: 0, t: 's', v: 'x', w: 'x' });
  assert.deepEqual(cell(model, 0, 0, 1), { c: 1, t: 'n', v: 2, w: '2' });
  assert.deepEqual(model.getMeta().sheets[0].merges, []);
});

test('clear formats: empty cells that show a row / column format get the default format (Excel writes those cells)', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 1;
    ws.getCell('D2').value = 'keep';
    ws.getRow(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } };
    ws.getColumn(6).font = { italic: true };
  });
  const plan = roundTrip(model, { kind: 'clear', sheetId: 's1', ranges: [rg(1, 0, 2, 5)], what: 'formats' });
  const keys = plan.after.ops[plan.after.ops.length - 1].cells.map(([r, c]) => `${r},${c}`);
  // Row 2 (A2:F2) and column F (F2:F3) inside the range; D2 exists anyway; A3:E3 show no format and stay untouched.
  assert.deepEqual(keys, ['1,0', '1,1', '1,2', '1,3', '1,4', '1,5', '2,5']);
  assert.deepEqual(cell(model, 0, 1, 0), { c: 0, t: 'z' }, 'sent without a style: the grid must not show the row fill');
  assert.deepEqual(cell(model, 0, 2, 5), { c: 5, t: 'z' });
  assert.equal(cell(model, 0, 1, 3).v, 'keep');
});

test('clear formats / all: blocks (part of a merged area, conditional formats, notes, links, validation, styled whole columns)', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.mergeCells('A1:B2');
    ws.getCell('D1').value = 1;
    ws.addConditionalFormatting({ ref: 'D1:D5', rules: [{ type: 'expression', formulae: ['D1>0'], style: { font: { bold: true } } }] });
    ws.getCell('F1').value = 'n';
    ws.getCell('F1').note = 'a note';
    ws.getCell('G1').value = { text: 'link', hyperlink: 'https://example.com' };
    ws.getCell('H1').dataValidation = { type: 'list', formulae: ['"a,b"'] };
    ws.getColumn(10).font = { bold: true };
  });
  blocked(model, { kind: 'clear', sheetId: 's1', ranges: [rg(0, 1)], what: 'formats' }, 'merge', /A1:B2 is a merged cell/);
  blocked(model, { kind: 'clear', sheetId: 's1', ranges: [rg(2, 3)], what: 'formats' }, 'rule', /conditional format/);
  assert.ok(P(model, { kind: 'clear', sheetId: 's1', ranges: [rg(0, 5, 0, 7)], what: 'formats' }).kind, 'formats only: notes, links and lists stay (Excel)');
  blocked(model, { kind: 'clear', sheetId: 's1', ranges: [rg(0, 5)], what: 'all' }, 'unsupported', /note/);
  blocked(model, { kind: 'clear', sheetId: 's1', ranges: [rg(0, 6)], what: 'all' }, 'unsupported', /link/);
  blocked(model, { kind: 'clear', sheetId: 's1', ranges: [rg(0, 7)], what: 'all' }, 'unsupported', /validation/);
  blocked(model, { kind: 'clear', sheetId: 's1', ranges: [rg(0, 9, MAX_ROWS - 1, 9)], what: 'formats' }, 'unsupported', /whole rows or columns/);
});

test('clear all: contents and formats in one edit; undo restores both', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 'x';
    ws.getCell('A1').font = { bold: true };
    ws.getCell('A2').value = { formula: '1+1', result: 2 };
  });
  const plan = roundTrip(model, { kind: 'clear', sheetId: 's1', ranges: [rg(0, 0, 1, 0)], what: 'all' });
  assert.equal(plan.label, 'Clear');
  assert.deepEqual(plan.after.ops.at(-1).cells, [[0, 0, { value: null, styleFrom: 'default' }], [1, 0, { value: null, styleFrom: 'default' }]]);
  assert.equal(cell(model, 0, 0, 0), undefined);
  assert.equal(cell(model, 0, 1, 0), undefined);
});

// ----- merge / unmerge -----

test('merge: the area takes the upper-left format, other values are removed (mergeClears), undo / redo exact', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 'a';
    ws.getCell('A1').font = { bold: true };
    ws.getCell('B1').value = 'b';
    ws.getCell('B2').value = { formula: '1+1', result: 2 };
    ws.getCell('A2').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } };
  });
  const plan = roundTrip(model, { kind: 'merge', sheetId: 's1', range: rg(0, 0, 1, 1) });
  assert.equal(plan.structural, true);
  assert.equal(plan.confirm, 'mergeClears');
  assert.equal(plan.label, 'Merge A1:B2');
  const [cellsOp, mergeOp] = plan.after.ops;
  assert.deepEqual(mergeOp, { kind: 'merge', sheet: 1, range: rg(0, 0, 1, 1) });
  assert.deepEqual(cellsOp.cells, [
    [0, 1, { value: null, styleFrom: [0, 0] }],
    [1, 0, { styleFrom: [0, 0] }],
    [1, 1, { value: null, styleFrom: [0, 0] }],
  ]);
  assert.deepEqual(model.getMeta().sheets[0].merges, [rg(0, 0, 1, 1)]);
  assert.deepEqual(cell(model, 0, 1, 0), { c: 0, t: 'z', style: { font: { bold: true } } });
  assert.deepEqual(cell(model, 0, 0, 1), { c: 1, t: 'z', style: { font: { bold: true } } });
  // after the merge a single cell edit of B1 goes to the anchor A1 (the current merges)
  assert.deepEqual(P(model, { kind: 'setCells', sheetId: 's1', cells: [[0, 1, 'z']] }).after.ops[0].cells.map(([r, c]) => [r, c]), [[0, 0]]);
  // no values outside the anchor: no question
  const { model: m2 } = await builtModel((wb) => { wb.addWorksheet('Data').getCell('A1').value = 1; });
  const plain = P(m2, { kind: 'merge', sheetId: 's1', range: rg(0, 0, 0, 2) });
  assert.equal(plain.confirm, undefined);
  assert.deepEqual(P(m2, { kind: 'merge', sheetId: 's1', range: rg(3, 3) }), { noop: true }, 'one cell');
});

test('merge: blocks (empty upper-left with values, partial overlap, table, array, protected); a contained merge is replaced', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('B1').value = 'b';
    ws.mergeCells('D1:E2');
    ws.getCell('H2').value = { formula: 'A1*2', shareType: 'array', ref: 'H2:H4', result: 2 };
    ws.addTable({ name: 'Sales', ref: 'K1', headerRow: true, columns: [{ name: 'Item' }, { name: 'Qty' }], rows: [['a', 1], ['b', 2]] });
    const locked = wb.addWorksheet('Locked');
    locked.protect('', {});
  });
  blocked(model, { kind: 'merge', sheetId: 's1', range: rg(0, 0, 0, 1) }, 'merge', /upper-left cell is empty/);
  const b = blocked(model, { kind: 'merge', sheetId: 's1', range: rg(1, 4, 2, 5) }, 'merge', /Cannot merge: the range overlaps merged cells \(D1:E2\)\./);
  assert.deepEqual(b.where, ['Data!D1:E2']);
  blocked(model, { kind: 'merge', sheetId: 's1', range: rg(0, 7, 1, 7) }, 'array', /Cannot merge: the range overlaps an array formula \(H2:H4\)\./);
  blocked(model, { kind: 'merge', sheetId: 's1', range: rg(1, 10, 2, 11) }, 'table', /Cannot merge: the range overlaps table “Sales”/);
  blocked(model, { kind: 'merge', sheetId: 's2', range: rg(0, 0, 1, 1) }, 'protected');
  const plan = roundTrip(model, { kind: 'merge', sheetId: 's1', range: rg(0, 2, 3, 5) });
  assert.deepEqual(plan.after.ops.map((o) => o.kind), ['unmerge', 'cells', 'merge']);
  assert.deepEqual(model.getMeta().sheets[0].merges, [rg(0, 2, 3, 5)]);
});

test('unmerge: every merged area the range touches; none = no edit', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.mergeCells('A1:B2');
    ws.mergeCells('D1:E1');
    ws.mergeCells('A9:B9');
    ws.getCell('A1').value = 'm';
  });
  const plan = roundTrip(model, { kind: 'unmerge', sheetId: 's1', range: rg(0, 1, 1, 3) });
  assert.deepEqual(plan.after.ops, [{ kind: 'unmerge', sheet: 1, range: rg(0, 0, 1, 1) }, { kind: 'unmerge', sheet: 1, range: rg(0, 3, 0, 4) }]);
  assert.deepEqual(model.getMeta().sheets[0].merges, [rg(8, 0, 8, 1)]);
  assert.equal(cell(model, 0, 0, 0).v, 'm', 'the value stays in the upper-left cell');
  assert.deepEqual(P(model, { kind: 'unmerge', sheetId: 's1', range: rg(20, 0) }), { noop: true });
});

test('merge: blocked when a conditional format or a data validation covers another cell than the upper-left one (Excel cuts the rule there)', async () => {
  const cf = (ref) => ({ ref, rules: [{ type: 'expression', formulae: ['TRUE'], style: { font: { bold: true } } }] });
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.addConditionalFormatting(cf('B2:D6'));
    ws.addConditionalFormatting(cf('F2'));
    for (const a of ['H3', 'I3', 'H4', 'I4', 'K2']) ws.getCell(a).dataValidation = { type: 'list', formulae: ['"a,b"'] };
  });
  const merge = (g) => ({ kind: 'merge', sheetId: 's1', range: g });
  const b = blocked(model, merge(rg(1, 1, 2, 2)), 'rule', /conditional formatting/);
  assert.deepEqual(b.where, ['Data!B2:D6']);
  blocked(model, merge(rg(0, 0, 1, 1)), 'rule', /conditional formatting/); // A1:B2: B2 is not the upper-left cell
  blocked(model, merge(rg(1, 7, 2, 7)), 'rule', /data validation/);
  assert.equal(P(model, merge(rg(1, 5, 2, 6))).kind, 'merge', 'a rule only on the upper-left cell stays (Excel)');
  assert.equal(P(model, merge(rg(1, 10, 1, 11))).kind, 'merge', 'a validation only on the upper-left cell stays (Excel)');
});

test('merge / clear: rules Excel keeps in the extension list of the sheet count too', async () => {
  const { model } = await builtModel((wb) => { wb.addWorksheet('Data').getCell('A1').value = 1; });
  const xml = '<extLst><ext uri="{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>Two!A1:A3</xm:f></x14:formula1><xm:sqref>C3 C5:C6</xm:sqref></x14:dataValidation></x14:dataValidations></ext>'
    + '<ext uri="{78C0D931-6437-407D-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" id="{1}"><xm:f>Two!A1</xm:f></x14:cfRule><xm:sqref>E1:E9</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>';
  model.structureFacts = { lossy: [], positionContent: new Map(), filterColumns: new Map(), foreignRefs: new Map([['s1', [{ local: 'extLst', xml }]]]) };
  blocked(model, { kind: 'merge', sheetId: 's1', range: rg(3, 2, 4, 2) }, 'rule', /data validation/);
  blocked(model, { kind: 'merge', sheetId: 's1', range: rg(0, 3, 0, 4) }, 'rule', /conditional formatting/);
  assert.equal(P(model, { kind: 'merge', sheetId: 's1', range: rg(2, 2, 3, 2) }).kind, 'merge', 'only the upper-left cell C3');
  blocked(model, { kind: 'clear', sheetId: 's1', ranges: [rg(4, 2)], what: 'all' }, 'unsupported', /data validation/);
  blocked(model, { kind: 'clear', sheetId: 's1', ranges: [rg(4, 4)], what: 'formats' }, 'rule', /conditional formatting/);
});

test('merge: whole rows and whole columns are refused with their own text; the same merge again changes nothing', async () => {
  const { model } = await builtModel((wb) => { wb.addWorksheet('Data').mergeCells('B2:C3'); });
  const text = /^FileStudio cannot merge whole rows or columns\. Select only the cells to merge, or merge in Excel\.$/;
  blocked(model, { kind: 'merge', sheetId: 's1', range: rg(19, 0, 19, MAX_COLS - 1) }, 'unsupported', text);
  blocked(model, { kind: 'merge', sheetId: 's1', range: rg(0, 2, MAX_ROWS - 1, 3) }, 'unsupported', text);
  assert.deepEqual(P(model, { kind: 'merge', sheetId: 's1', range: rg(1, 1, 2, 2) }), { noop: true });
});

test('clear formats / all: blocked over the whole header row of the filter (Excel removes the filter); a part of it or the body is fine', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    for (let r = 1; r <= 8; r++) ws.getRow(r).values = [`k${r % 2}`, r];
    for (const a of ['A1', 'A3']) ws.getCell(a).font = { bold: true };
    ws.autoFilter = 'A1:B8';
    ws.getRow(4).hidden = true;
  });
  const clear = (ranges, what = 'formats') => ({ kind: 'clear', sheetId: 's1', ranges, what });
  for (const what of ['formats', 'all']) {
    const b = blocked(model, clear([rg(0, 0, 0, 1)], what), 'unsupported', /header row of the filter/);
    assert.deepEqual(b.where, ['Data!A1:B1']);
    blocked(model, clear([rg(0, 0, 7, 5)], what), 'unsupported', /header row of the filter/);
    blocked(model, clear([rg(0, 0), rg(0, 1, 2, 1)], what), 'unsupported', /header row of the filter/);
  }
  assert.equal(P(model, clear([rg(1, 0, 7, 1)])).kind, 'clear');
  assert.equal(P(model, clear([rg(0, 0)])).kind, 'clear');
});

// ----- resize -----

test('resize: rows in points, columns in character units; null = default; undo / redo exact', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 1;
    ws.getRow(2).height = 30;
    ws.getColumn(2).width = 20;
  });
  let plan = roundTrip(model, { kind: 'resize', sheetId: 's1', axis: 'row', index: [2, 4], size: 30 });
  assert.deepEqual(plan.after.ops, [{ kind: 'rowProps', sheet: 1, rows: [2, 4], height: 22.5 }]);
  assert.equal(plan.label, 'Row height');
  assert.deepEqual([model.getMeta().sheets[0].rows[2].h, model.getMeta().sheets[0].rows[4].h], [30, 30]);
  plan = roundTrip(model, { kind: 'resize', sheetId: 's1', axis: 'row', index: [1], size: null });
  assert.deepEqual(plan.after.ops, [{ kind: 'rowProps', sheet: 1, rows: [1], height: null }]);
  assert.equal(model.getMeta().sheets[0].rows[1], undefined, 'back to the default height');
  plan = roundTrip(model, { kind: 'resize', sheetId: 's1', axis: 'col', index: [0], size: 100 });
  assert.equal(plan.after.ops[0].kind, 'colProps');
  assert.equal(plan.label, 'Column width');
  const width = plan.after.ops[0].width;
  assert.equal(Math.round(width * 7), 100, 'Excel width units (7 px per unit at Calibri 11)');
  assert.equal(width * 256, Math.round(width * 256), 'a multiple of 1/256');
  assert.equal(model.getMeta().sheets[0].cols[0].w, 100);
  roundTrip(model, { kind: 'resize', sheetId: 's1', axis: 'col', index: [1], size: null });
  assert.equal(model.getMeta().sheets[0].cols[1], undefined);
  assert.deepEqual(P(model, { kind: 'resize', sheetId: 's1', axis: 'row', index: [2], size: 30 }), { noop: true }, 'same height');
});

test('resize: hidden rows, size 0, too big, bad indexes', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 1;
    ws.getCell('A3').value = 3; // ExcelJS writes no row without cells
    ws.getRow(3).hidden = true;
    ws.getColumn(3).hidden = true;
  });
  blocked(model, { kind: 'resize', sheetId: 's1', axis: 'row', index: [1, 2], size: 30 }, 'unsupported', /hidden/i);
  blocked(model, { kind: 'resize', sheetId: 's1', axis: 'col', index: [2], size: 30 }, 'unsupported', /hidden/i);
  blocked(model, { kind: 'resize', sheetId: 's1', axis: 'row', index: [0], size: 0 }, 'unsupported', /Use Hide row in the cell menu/);
  for (const bad of [
    { axis: 'row', index: [0], size: 547 }, { axis: 'col', index: [0], size: 1786 }, { axis: 'row', index: [0], size: 2.5 },
    { axis: 'row', index: [MAX_ROWS], size: 20 }, { axis: 'col', index: [-1], size: 20 }, { axis: 'row', index: [], size: 20 },
    { axis: 'diag', index: [0], size: 20 }, { axis: 'row', index: 'all', size: 20 },
  ]) assert.ok(P(model, { kind: 'resize', sheetId: 's1', ...bad }).invalid, JSON.stringify(bad));
});

// ----- sheet operations -----

test('sheetAdd: a new empty sheet at the index with a fresh id and a free name; undo removes it, redo brings the same id', async () => {
  const { model } = await builtModel(basicBook);
  const plan = roundTrip(model, { kind: 'sheetAdd', index: 1 });
  assert.deepEqual(plan.after.ops, [{ kind: 'sheetAdd', sheet: 3, name: 'Sheet3', index: 1 }]);
  assert.deepEqual(plan.after.newIds, { sheet: 3 });
  assert.equal(plan.structural, true);
  let sheets = model.getMeta().sheets;
  assert.deepEqual(sheets.map((s) => [s.index, s.id, s.name]), [[0, 's1', 'Data'], [1, 's3', 'Sheet3'], [2, 's2', 'Other']]);
  assert.equal(model.sheetIndexOf('s2'), 2);
  assert.deepEqual(model.getRows(1, 0, 10).rows, []);
  // the new sheet can be edited like any other
  doP4(model, style('s3', [rg(0, 0)], { bold: true }));
  // ids of removed sheets are never given again in the session
  const { model: m2 } = await builtModel(basicBook);
  const add = doP4(m2, { kind: 'sheetAdd', index: 2, name: 'New' });
  S.invertEdit(m2, add);
  const again = P(m2, { kind: 'sheetAdd', index: 2, name: 'New' });
  assert.deepEqual(again.after.newIds, { sheet: 4 });
  sheets = m2.getMeta().sheets;
  assert.deepEqual(sheets.map((s) => s.id), ['s1', 's2']);
});

test('sheetAdd: Excel sheet name rules and the index are checked', async () => {
  const { model } = await builtModel(basicBook);
  const why = { empty: /^A sheet name cannot be empty\.$/, long: /^A sheet name can have at most 31 characters\.$/, char: /^A sheet name cannot contain these characters/, quote: /^A sheet name cannot start or end with an apostrophe\.$/, history: /“History” for its own use/ };
  for (const [name, re] of [['', why.empty], ['x'.repeat(32), why.long], ['a/b', why.char], ['a:b', why.char], ['a[b', why.char], ['a]b', why.char], ['a*b', why.char], ['a?b', why.char], ['a\\b', why.char], ['History', why.history], ['history', why.history], ['data', /^A sheet named “Data” already exists\.$/], ["'x", why.quote], ["x'", why.quote]]) {
    blocked(model, { kind: 'sheetAdd', index: 0, name }, 'name', re);
  }
  assert.ok(P(model, { kind: 'sheetAdd', index: 0, name: 'x'.repeat(31) }).kind);
  assert.ok(P(model, { kind: 'sheetAdd', index: 2, name: "It's" }).kind);
  for (const index of [-1, 3, 1.5, '1']) assert.ok(P(model, { kind: 'sheetAdd', index }).invalid, String(index));
});

test('sheet operations are blocked when the workbook structure is protected', async () => {
  const { model } = await builtModel(basicBook, async (zip) => {
    const xml = await zip.file('xl/workbook.xml').async('string');
    zip.file('xl/workbook.xml', xml.replace(/<sheets>/, '<workbookProtection lockStructure="1"/><sheets>'));
  });
  for (const i of [{ kind: 'sheetAdd', index: 0 }, { kind: 'sheetMove', sheetId: 's1', index: 1 }, { kind: 'sheetHide', sheetId: 's2', hidden: true }, { kind: 'tabColor', sheetId: 's1', argb: 'FFFF0000' }]) {
    blocked(model, i, 'protected', /The workbook structure is protected in Excel\./);
  }
});

test('sheetMove: tab order changes, ids stay; same place = no edit; undo / redo exact', async () => {
  const { model } = await builtModel((wb) => {
    basicBook(wb);
    wb.addWorksheet('Third').getCell('A1').value = 3;
  });
  const plan = roundTrip(model, { kind: 'sheetMove', sheetId: 's1', index: 2 });
  assert.deepEqual(plan.after.ops, [{ kind: 'sheetMove', sheet: 1, index: 2 }]);
  assert.deepEqual(model.getMeta().sheets.map((s) => [s.index, s.id]), [[0, 's2'], [1, 's3'], [2, 's1']]);
  assert.equal(model.getRows(2, 0, 1).rows[0].cells[0].v, 'x', 'rows follow the sheet');
  assert.deepEqual(P(model, { kind: 'sheetMove', sheetId: 's1', index: 2 }), { noop: true });
  for (const index of [-1, 3, 0.5]) assert.ok(P(model, { kind: 'sheetMove', sheetId: 's1', index }).invalid);
});

test('sheetMove: blocked when the move changes a 3D span (cells, names, conditional formats); S2b span check', async () => {
  const three = (build) => builtModel((wb) => {
    basicBook(wb);
    wb.addWorksheet('Third');
    build(wb);
  });
  let { model } = await three((wb) => { wb.getWorksheet('Third').getCell('B1').value = { formula: 'SUM(Data:Other!A1)', result: 0 }; });
  // S2b: Third moves before Data, the span Data:Other keeps its members -> allowed; into the span -> blocked
  assert.ok(P(model, { kind: 'sheetMove', sheetId: 's3', index: 0 }).kind);
  let b = blocked(model, { kind: 'sheetMove', sheetId: 's3', index: 1 }, 'sheet3d', /would change Data:Other!A1/);
  assert.deepEqual(b.where, ['Third!B1']);
  ({ model } = await builtModel(basicBook, async (zip) => {
    const xml = await zip.file('xl/workbook.xml').async('string');
    zip.file('xl/workbook.xml', xml.replace(/<\/sheets>/, '</sheets><definedNames><definedName name="Both">SUM(Data:Other!$A$1)</definedName></definedNames>'));
  }));
  S.applyEdit(model, P(model, { kind: 'sheetAdd', index: 2 }));
  b = blocked(model, { kind: 'sheetMove', sheetId: 's1', index: 2 }, 'sheet3d');
  assert.deepEqual(b.where, ['Both']);
  ({ model } = await three((wb) => {
    wb.getWorksheet('Third').addConditionalFormatting({ ref: 'A1', rules: [{ type: 'expression', formulae: ['SUM(Data:Other!A1)>0'], style: { font: { bold: true } } }] });
  }));
  blocked(model, { kind: 'sheetMove', sheetId: 's1', index: 2 }, 'sheet3d');
  // `where`: the first 12 places, then "+N more"
  ({ model } = await three((wb) => {
    for (let r = 1; r <= 15; r++) wb.getWorksheet('Third').getCell(`C${r}`).value = { formula: 'SUM(Data:Other!A1)', result: 0 };
  }));
  b = blocked(model, { kind: 'sheetMove', sheetId: 's1', index: 2 }, 'sheet3d');
  assert.deepEqual(b.where, [...Array.from({ length: 12 }, (_, k) => `Third!C${k + 1}`), '+3 more']);
  // a plain reference to another sheet is fine
  ({ model } = await three((wb) => { wb.getWorksheet('Third').getCell('B1').value = { formula: "SUM(Data!A1,'Other'!A1:B2)", result: 0 }; }));
  assert.ok(P(model, { kind: 'sheetMove', sheetId: 's1', index: 2 }).kind);
});

test('sheetHide: hide and unhide; the last visible sheet and very hidden sheets are blocked', async () => {
  const { model } = await builtModel((wb) => {
    basicBook(wb);
    wb.addWorksheet('Secret', { state: 'veryHidden' });
  });
  const plan = roundTrip(model, { kind: 'sheetHide', sheetId: 's2', hidden: true });
  assert.deepEqual(plan.after.ops, [{ kind: 'sheetState', sheet: 2, state: 'hidden' }]);
  assert.equal(plan.label, 'Hide sheet');
  assert.equal(model.getMeta().sheets[1].state, 'hidden');
  blocked(model, { kind: 'sheetHide', sheetId: 's1', hidden: true }, 'unsupported', /A workbook needs at least one visible sheet\./);
  blocked(model, { kind: 'sheetHide', sheetId: 's3', hidden: false }, 'unsupported', /very hidden/);
  blocked(model, { kind: 'sheetHide', sheetId: 's3', hidden: true }, 'unsupported', /very hidden/);
  assert.deepEqual(P(model, { kind: 'sheetHide', sheetId: 's2', hidden: true }), { noop: true });
  const show = roundTrip(model, { kind: 'sheetHide', sheetId: 's2', hidden: false });
  assert.equal(show.label, 'Unhide sheet');
  assert.equal(model.getMeta().sheets[1].state, 'visible');
});

test('tabColor: set, change, remove; bad colours are invalid', async () => {
  const { model } = await builtModel(basicBook);
  let plan = roundTrip(model, { kind: 'tabColor', sheetId: 's1', argb: 'ff00ff00' });
  assert.deepEqual(plan.after.ops, [{ kind: 'tabColor', sheet: 1, argb: 'FF00FF00' }]);
  assert.equal(model.getMeta().sheets[0].tabColor, '#00FF00');
  assert.deepEqual(P(model, { kind: 'tabColor', sheetId: 's1', argb: 'FF00FF00' }), { noop: true });
  plan = roundTrip(model, { kind: 'tabColor', sheetId: 's1', argb: null });
  assert.equal(model.getMeta().sheets[0].tabColor, undefined);
  assert.deepEqual(P(model, { kind: 'tabColor', sheetId: 's2', argb: null }), { noop: true });
  for (const argb of ['#00FF00', 'green', 'FF00FF0', 5]) assert.ok(P(model, { kind: 'tabColor', sheetId: 's1', argb }).invalid, String(argb));
});

// ----- big (lazy) sheets -----

const LAZY_ROWS = 1200;
async function lazyModel(withFormulas) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Big');
  for (let r = 1; r <= LAZY_ROWS; r++) {
    ws.getCell(`A${r}`).value = r;
    ws.getCell(`B${r}`).value = withFormulas && r === LAZY_ROWS ? { formula: `A${r}*2`, result: r * 2 } : `row ${r}`;
  }
  wb.addWorksheet('Small').getCell('A1').value = 'hello';
  wb.addWorksheet('Third').getCell('A1').value = 3;
  const bytes = new Uint8Array(await wb.xlsx.writeBuffer());
  Object.assign(S.lazyTuning, { sheetBytes: 1000, chunkRows: 40, keepRows: 150, maxRequestRows: 500 });
  const model = S.workbookToModel(await S.loadWorkbookLazy(bytes, {}));
  assert.equal(model.isLazy('s1'), true);
  return model;
}

test.afterEach(() => Object.assign(S.lazyTuning, { sheetBytes: 3 * 1024 * 1024, chunkRows: 100, keepRows: 6000, maxRequestRows: 10_000 }));

test('lazy sheet: formatting is limited to the row window; loaded rows can be formatted; whole columns are blocked', async () => {
  const model = await lazyModel(false);
  blocked(model, style('s1', [rg(0, 0, 600, 0)], { bold: true }), 'limit', /more than/);
  blocked(model, style('s1', [rg(0, 0, MAX_ROWS - 1, 0)], { bold: true }), 'limit');
  blocked(model, { kind: 'merge', sheetId: 's1', range: rg(0, 0, 600, 1) }, 'limit');
  await model.ensureRows('s1', [{ r0: 10, r1: 20 }], true, true);
  roundTrip(model, style('s1', [rg(10, 0, 20, 1)], { bold: true }));
  roundTrip(model, { kind: 'resize', sheetId: 's1', axis: 'row', index: [10, 11], size: 40 });
});

test('lazy sheet: the "has a formula" flag (fail closed) blocks sheetMove; without formulas the move is fine', async () => {
  let model = await lazyModel(true);
  assert.equal(S.lazySheetHasFormula(model.workbook.worksheets[0]), true);
  blocked(model, { kind: 'sheetMove', sheetId: 's2', index: 0 }, 'limit', /very large sheet/);
  model = await lazyModel(false);
  assert.equal(S.lazySheetHasFormula(model.workbook.worksheets[0]), false);
  assert.equal(S.lazySheetHasFormula(model.workbook.worksheets[1]), undefined, 'not a lazy sheet');
  roundTrip(model, { kind: 'sheetMove', sheetId: 's2', index: 0 });
  roundTrip(model, { kind: 'sheetAdd', index: 3 });
  roundTrip(model, { kind: 'sheetHide', sheetId: 's1', hidden: true });
});

// ----- fuzz -----

function rng(seed) {
  let x = seed * 2654435761 + 12345;
  return (n) => ((x = (x * 1103515245 + 12345) & 0x7fffffff) % n);
}

/**
 * Random S2a edits (style, clear formats / all, merge, unmerge, resize, sheet add / move / hide, tab colour, plus cell
 * values) with undo / redo. Checks: every applied edit is undone exactly (snapshot), undo-all gives the loaded model,
 * redo-all gives the same display and the same sheet ids. `invert` can be replaced (mutation check).
 */
async function runFuzz(seed, steps, { invert = S.invertEdit } = {}) {
  const { model, bytes } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    for (let r = 1; r <= 12; r++) for (let c = 1; c <= 6; c++) if ((r + c) % 3) ws.getCell(r, c).value = r * 10 + c;
    ws.getCell('B2').font = { bold: true };
    ws.mergeCells('E8:F9');
    ws.getRow(11).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } };
    ws.getColumn(8).font = { italic: true };
    wb.addWorksheet('Two').getCell('A1').value = 'two';
    wb.addWorksheet('Three').getCell('B2').value = 3;
  });
  const pristine = S.workbookToModel(await S.loadWorkbook(bytes));
  const rnd = rng(seed);
  const done = [];
  const redo = [];
  const snaps = [];
  let failures = 0;
  const fail = (why) => {
    failures++;
    if (process.env.FS_FUZZ_VERBOSE) console.log(`format fuzz seed ${seed}: ${why}`);
  };
  const colours = ['FFFF0000', 'FF00FF00', 'FF0000FF', null];
  const deltas = [
    () => ({ bold: !!rnd(2) }), () => ({ italic: !!rnd(2) }), () => ({ fill: colours[rnd(4)] }), () => ({ fontColor: colours[rnd(4)] }),
    () => ({ numFmt: ['0.00', 'General', '0%'][rnd(3)] }), () => ({ hAlign: ['left', 'center', null][rnd(3)], wrap: !!rnd(2) }),
    () => ({ border: { top: rnd(2) ? { style: 'thin' } : null, left: rnd(2) ? { style: 'double', color: 'FF00FF00' } : null } }),
    () => ({ underline: ['single', 'double', null][rnd(3)], strike: !!rnd(2) }),
  ];
  const sheetIds = () => model.getMeta().sheets.map((s) => s.id);
  const box = () => {
    const r0 = rnd(14);
    const c0 = rnd(9);
    return rg(r0, c0, r0 + rnd(3), c0 + rnd(3));
  };
  for (let step = 0; step < steps; step++) {
    const roll = rnd(100);
    const ids = sheetIds();
    const id = ids[rnd(ids.length)];
    let intent;
    if (roll < 28) {
      const whole = rnd(12);
      const g = whole === 0 ? rg(0, rnd(9), MAX_ROWS - 1) : whole === 1 ? rg(rnd(14), 0, undefined, MAX_COLS - 1) : box();
      if (whole === 0) g.c1 = g.c0;
      if (whole === 1) g.r1 = g.r0;
      intent = style(id, [g], deltas[rnd(deltas.length)]());
    } else if (roll < 36) intent = { kind: 'clear', sheetId: id, ranges: [box()], what: rnd(2) ? 'formats' : 'all' };
    else if (roll < 46) intent = { kind: 'merge', sheetId: id, range: box() };
    else if (roll < 52) intent = { kind: 'unmerge', sheetId: id, range: box() };
    else if (roll < 60) intent = { kind: 'resize', sheetId: id, axis: rnd(2) ? 'row' : 'col', index: [rnd(14), rnd(14)], size: rnd(4) ? 10 + rnd(80) : null };
    else if (roll < 63) intent = { kind: 'sheetAdd', index: rnd(ids.length + 1) };
    else if (roll < 67) intent = { kind: 'sheetMove', sheetId: id, index: rnd(ids.length) };
    else if (roll < 70) intent = { kind: 'sheetHide', sheetId: id, hidden: !!rnd(2) };
    else if (roll < 73) intent = { kind: 'tabColor', sheetId: id, argb: colours[rnd(4)] };
    else if (roll < 80) intent = { kind: 'setCells', sheetId: id, cells: [[rnd(14), rnd(9), rnd(3) ? String(rnd(100)) : '']] };
    else if (roll < 90) {
      const top = done.pop();
      if (!top) continue;
      invert(model, top.edit);
      if (snap(model) !== top.before) fail(`step ${step}: undo of ${top.edit.kind} is not exact`);
      redo.push(top);
      continue;
    } else {
      const top = redo.pop();
      if (!top) continue;
      S.applyEdit(model, top.edit);
      if (snap(model) !== top.after) fail(`step ${step}: redo of ${top.edit.kind} differs`);
      done.push(top);
      continue;
    }
    const before = snap(model);
    const plan = P(model, intent);
    if (!plan.kind) {
      if (snap(model) !== before) fail(`step ${step}: a refused ${intent.kind} changed the display`);
      if (plan.invalid) fail(`step ${step}: ${intent.kind} invalid: ${plan.invalid}`);
      continue;
    }
    S.applyEdit(model, plan);
    done.push({ edit: plan, before, after: snap(model) });
    redo.length = 0;
  }
  snaps.push(snap(model));
  const finalIds = sheetIds();
  const all = done.slice();
  while (done.length) invert(model, done.pop().edit);
  if (snap(model) !== snap(pristine)) fail('undo-all is not the loaded model');
  for (const e of all) S.applyEdit(model, e.edit);
  if (snap(model) !== snaps[0]) fail('redo-all does not give the same display');
  if (JSON.stringify(sheetIds()) !== JSON.stringify(finalIds)) fail('redo-all gives other sheet ids');
  return { failures, applied: all.length };
}

test('format fuzz: random S2a edits with undo / redo (3 seeds): exact undo, undo-all = loaded, redo-all = same', async () => {
  for (const seed of [1, 2, 3]) {
    const { failures, applied } = await runFuzz(seed, 2000);
    assert.equal(failures, 0, `seed ${seed}`);
    assert.ok(applied > 50, `seed ${seed} applied ${applied} edits`);
  }
});

test('format fuzz bites: a broken inverse is caught (mutation check)', async () => {
  // The inverse forgets the row / column properties and merges it should restore.
  const broken = (m, e) => {
    const saved = e.before;
    e.before = { ...saved, props: undefined, objects: undefined };
    try {
      return S.invertEdit(m, e);
    } finally {
      e.before = saved;
    }
  };
  let caught = 0;
  for (const seed of [1, 2, 3]) caught += (await runFuzz(seed, 400, { invert: broken })).failures > 0 ? 1 : 0;
  assert.equal(caught, 3);
});

test('a number with a format of 100,000 characters opens fast, stays a number, and the file keeps the format', async () => {
  const code = `0${'['.repeat(100_000)}`;
  const { bytes } = await builtModel((wb) => {
    const cell = wb.addWorksheet('Data').getCell('B2');
    cell.value = 5;
    cell.numFmt = '0.000';
  }, async (zip) => {
    const styles = await zip.file('xl/styles.xml').async('string');
    zip.file('xl/styles.xml', styles.replace('formatCode="0.000"', `formatCode="${code}"`));
  });
  const start = performance.now();
  const model = S.workbookToModel(await S.loadWorkbook(bytes));
  const ms = performance.now() - start;
  assert.ok(ms < 1500, `opened in ${Math.round(ms)} ms`);
  const cell = model.getRows(0, 1, 2).rows[0].cells.find((c) => c.c === 1);
  assert.equal(cell.t, 'n');
  assert.equal(model.getMeta().styles[cell.s].numFmt, code);
});
