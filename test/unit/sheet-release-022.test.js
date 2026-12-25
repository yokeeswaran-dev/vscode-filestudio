// Release review of 0.2.2 (edit model, loader, find patterns of xlsx): what cannot be done as Excel does it is refused, and a file
// or a pattern cannot block the extension host.
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const S = require('../.out/sheet.js');

async function bytesOf(fill, part, change) {
  const wb = new ExcelJS.Workbook();
  fill(wb);
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  if (part) {
    const xml = await zip.file(part).async('string');
    const next = change(xml);
    assert.notEqual(next, xml, `${part} is changed`);
    zip.file(part, next);
  }
  return new Uint8Array(await zip.generateAsync({ type: 'nodebuffer' }));
}
async function open(bytes) {
  const model = S.workbookToModel(await S.loadWorkbook(bytes));
  model.structureFacts = { lossy: [], positionContent: new Map(), filterColumns: new Map() };
  return model;
}
const plan = (model, intent) => S.planEdit(model, intent);
function run(model, intent) {
  const p = plan(model, intent);
  assert.ok(p.after, `${intent.kind}: ${JSON.stringify(p).slice(0, 300)}`);
  S.applyEdit(model, p);
  return p;
}
function blocked(model, intent, re) {
  const p = plan(model, intent);
  assert.ok(p.blocked, `${intent.kind} must be refused: ${JSON.stringify(p).slice(0, 200)}`);
  assert.match(p.blocked[0].message, re);
  return p.blocked;
}

const SHEET1 = 'xl/worksheets/sheet1.xml';
const set = (r, c, text) => ({ kind: 'setCells', sheetId: 's1', cells: [[r, c, text]] });
const sort = (key, desc = false, r1 = 5, c1 = 1) => ({ kind: 'sort', sheetId: 's1', range: { r0: 0, c0: 0, r1, c1 }, key, desc, header: true });
const cell = (r, c) => [{ r0: r, c0: c, r1: r, c1: c }];

const doubles = (wb) => {
  const ws = wb.addWorksheet('Data');
  ws.addRow(['a', 'b']);
  for (let i = 1; i <= 5; i++) ws.addRow([i, { formula: `A${i + 1}*2`, result: i * 2 }]);
};

test('sort by a formula column: refused after an edit of a value, available again after undo; a format edit does not matter', async () => {
  const model = await open(await bytesOf(doubles));
  run(model, { kind: 'style', sheetId: 's1', ranges: cell(1, 0), delta: { bold: true } });
  assert.ok(plan(model, sort(1, true)).after);
  const edit = run(model, set(1, 0, '999'));
  const where = blocked(model, sort(1, true), /does not calculate formulas/)[0].where;
  assert.ok(where.length > 0);
  assert.ok(plan(model, sort(0, true)).after, 'a key column without formulas can be sorted');
  S.invertEdit(model, edit);
  assert.ok(plan(model, sort(1, true)).after);
});

test('sort by a formula column: refused after a structural edit (no value or formula text changes, the results do)', async () => {
  const counts = await bytesOf((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.addRow(['k', 'n']);
    const keys = [5, 5, 5, 7, 7, 9];
    keys.forEach((k, i) => ws.addRow([k, { formula: `COUNTIF(A:A,A${i + 2})`, result: keys.filter((x) => x === k).length }]));
    wb.addWorksheet('Other').getCell('A1').value = 1;
  });
  for (const edit of [
    { kind: 'deleteRows', sheetId: 's1', at: 1, count: 2 },
    { kind: 'insertRows', sheetId: 's1', at: 7, count: 1 },
    { kind: 'insertCols', sheetId: 's1', at: 3, count: 1 },
    { kind: 'insertRows', sheetId: 's2', at: 0, count: 1 },
    sort(0, true, 6),
  ]) {
    const model = await open(counts);
    assert.ok(plan(model, sort(1, false, 4)).after, 'the loaded results');
    const done = run(model, edit);
    blocked(model, sort(1, false, 4), /does not calculate formulas/);
    assert.equal(plan(model, sort(0, false, 4)).blocked, undefined, 'a key column without formulas can be sorted');
    S.invertEdit(model, done);
    assert.ok(plan(model, sort(1, false, 4)).after, `${edit.kind}: available again after undo`);
  }
});

test('sort by a formula column: refused when the file itself says that its results must be calculated again', async () => {
  const model = await open(await bytesOf(doubles, 'xl/workbook.xml', (x) => x.replace(/<calcPr[^>]*>/, '<calcPr fullCalcOnLoad="1"/>')));
  blocked(model, sort(1, true), /does not calculate formulas/);
  assert.ok(plan(model, sort(0, true)).after);
});

test('font formats and Clear formats on a text with mixed formatting are refused; fill, borders and Clear all are not', async () => {
  const model = await open(await bytesOf((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = { richText: [{ font: { bold: true }, text: 'Done' }, { text: ' in March' }] };
    ws.getCell('B1').value = 'plain';
  }));
  const both = [{ r0: 0, c0: 0, r1: 0, c1: 1 }];
  for (const delta of [{ bold: true }, { italic: true }, { strike: true }, { underline: 'single' }, { fontColor: 'FFFF0000' }]) {
    const [b] = blocked(model, { kind: 'style', sheetId: 's1', ranges: both, delta }, /mixed formatting/);
    assert.deepEqual(b.where, ['Data!A1']);
  }
  blocked(model, { kind: 'style', sheetId: 's1', ranges: [{ r0: 0, c0: 0, r1: 1048575, c1: 0 }], delta: { bold: true } }, /mixed formatting/);
  blocked(model, { kind: 'clear', what: 'formats', sheetId: 's1', ranges: both }, /mixed formatting/);
  for (const delta of [{ fill: 'FFFFFF00' }, { border: { top: { style: 'thin' } } }, { hAlign: 'center' }, { wrap: true }]) assert.ok(plan(model, { kind: 'style', sheetId: 's1', ranges: both, delta }).after, JSON.stringify(delta));
  assert.ok(plan(model, { kind: 'clear', what: 'all', sheetId: 's1', ranges: both }).after);
  assert.ok(plan(model, { kind: 'style', sheetId: 's1', ranges: cell(0, 1), delta: { bold: true } }).after);
});

const thin = { style: 'thin' };
const rows = (border) => (wb) => {
  const ws = wb.addWorksheet('Data');
  for (const r of [['k', 'b'], [3, 1], [1, 2], [2, 3]]) ws.addRow(r);
  border(ws);
};
test('sort: rows with different borders do not change places (Excel leaves the borders); equal borders do not matter', async () => {
  const by = (model) => plan(model, sort(0, false, 3));
  const line = await open(await bytesOf(rows((ws) => ['A2', 'B2'].forEach((a) => (ws.getCell(a).border = { bottom: { style: 'double' } })))));
  const b = blocked(line, sort(0, false, 3), /borders/);
  assert.match(b[0].where.join(), /Data!A2/);
  const grid = await open(await bytesOf(rows((ws) => {
    for (let r = 2; r <= 4; r++) for (const c of ['A', 'B']) ws.getCell(`${c}${r}`).border = { top: thin, left: thin, bottom: thin, right: thin };
  })));
  assert.ok(by(grid).after, 'the same border in every row');
  run(grid, { kind: 'style', sheetId: 's1', ranges: cell(2, 1), delta: { border: { top: null } } });
  assert.ok(by(grid).blocked, 'an edited border');
  const still = await open(await bytesOf(rows((ws) => {
    ws.getCell('A4').value = 9; // the last row stays last
    ws.getCell('A4').border = { top: thin };
  })));
  assert.ok(by(still).after, 'a row that keeps its place');
  const empty = await open(await bytesOf(rows((ws) => (ws.getCell('B3').value = null))));
  run(empty, { kind: 'style', sheetId: 's1', ranges: cell(1, 1), delta: { border: { top: { style: 'thin' } } } });
  assert.ok(by(empty).blocked, 'an empty cell without a border against one with a border');
});

test('a hidden sheet is not duplicated (Excel keeps the copy hidden)', async () => {
  const model = await open(await bytesOf((wb) => {
    wb.addWorksheet('One');
    wb.addWorksheet('Two', { state: 'hidden' });
  }));
  blocked(model, { kind: 'sheetDuplicate', sheetId: 's2' }, /hidden/);
  assert.ok(plan(model, { kind: 'sheetDuplicate', sheetId: 's1' }).after);
});

const small = (wb) => {
  const ws = wb.addWorksheet('Data');
  for (let r = 1; r < 8; r++) ws.getCell(r, 1).value = r;
};
test('defined names over whole sheets are not taken apart cell by cell; a link to a name still finds its place', { timeout: 20000 }, async () => {
  const names = '<definedNames><definedName name="all">Data!$A$1:$XFD$1048576</definedName><definedName name="place">Data!$A$3:$B$4</definedName><definedName name="__proto__">Data!$A$1</definedName></definedNames>';
  const bytes = await bytesOf((wb) => {
    small(wb);
    wb.getWorksheet('Data').getCell('B1').value = { text: 'go', hyperlink: '#place' };
  }, 'xl/workbook.xml', (x) => x.replace('</sheets>', `</sheets>${names}`));
  const model = await open(bytes);
  assert.equal(model.getRows(0, 0, 1).rows[0].cells.find((c) => c.c === 1).link, '#Data!A3:B4');
  assert.deepEqual(model.definedNames().map((n) => n.name), ['all', 'place', '__proto__']);
});

for (const [name, change] of [
  ['a merged area over a whole sheet', (x) => x.replace('</sheetData>', '</sheetData><mergeCells count="1"><mergeCell ref="A10:XFD1048576"/></mergeCells>')],
  ['a row number over 1,048,576', (x) => x.replace('<row r="5"', '<row r="4000000000"')],
  ['a column number over 16,384', (x) => x.replace('<sheetData>', '<cols><col min="1" max="400000000" width="9"/></cols><sheetData>')],
]) {
  test(`${name} is refused with a message, and does not block or use all memory`, { timeout: 20000 }, async () => {
    const bytes = await bytesOf(small, SHEET1, change);
    await assert.rejects(async () => S.workbookToModel(await S.loadWorkbook(bytes)).getMeta(), /more (rows|columns|merged cells)/);
    await assert.rejects(S.loadWorkbookLazy(bytes), /more (rows|columns|merged cells)/);
  });
}

test('the limit of merged cells is for the whole workbook, not for each sheet', { timeout: 60000 }, async () => {
  const merge = (x) => x.replace('</sheetData>', '</sheetData><mergeCells count="1"><mergeCell ref="A10:S100009"/></mergeCells>');
  const zip = await JSZip.loadAsync(await bytesOf((wb) => {
    small(wb);
    wb.addWorksheet('Two').getCell('A1').value = 1;
  }, SHEET1, merge));
  const second = 'xl/worksheets/sheet2.xml';
  zip.file(second, merge(await zip.file(second).async('string')));
  const bytes = new Uint8Array(await zip.generateAsync({ type: 'nodebuffer' }));
  await assert.rejects(S.loadWorkbook(bytes), /the workbook has more merged cells/);
  await assert.rejects(S.loadWorkbookLazy(bytes), /the workbook has more merged cells/);
});

test('a merged area over a whole column still opens', async () => {
  const model = await open(await bytesOf(small, SHEET1, (x) => x.replace('</sheetData>', '</sheetData><mergeCells count="1"><mergeCell ref="C1:C1048576"/></mergeCells>')));
  assert.equal(model.mergesOf('s1').length, 1);
});

test('a regular expression with many optional parts is refused; a few are fine', () => {
  const find = (text) => S.csvFindPattern({ scope: 'workbook', text, matchCase: false, regex: true, wholeCell: false, lookIn: 'values' });
  assert.match(find(`${'a?'.repeat(28)}${'a'.repeat(28)}b`).invalid ?? '', /could take too long/);
  assert.match(find(`${'(\\w?\\w?\\w?\\w?-?)'.repeat(6)}x`).invalid ?? '', /could take too long/);
  for (const ok of ['colou?r', 'https?://(?:www\\.)?a', '(?<y>\\d{4})-?(?=x)', 'a+?b', '[?????????????]', '\\?\\?\\?\\?\\?\\?\\?\\?\\?\\?\\?\\?\\?']) assert.ok(find(ok).re, ok);
});

test('insert of several rows over rows a filter hides is refused (Excel inserts only as many as it shows); one row is not', async () => {
  const model = await open(await bytesOf((wb) => {
    const ws = wb.addWorksheet('Data');
    for (let r = 1; r <= 8; r++) ws.getCell(r, 1).value = r;
    ws.autoFilter = 'A1:A8';
    ws.getRow(6).hidden = true;
  }));
  const insert = (at, count) => ({ kind: 'insertRows', sheetId: 's1', at, count });
  assert.deepEqual(blocked(model, insert(4, 4), /filter hides some of these rows/)[0].where, ['Data!6:6']);
  assert.ok(plan(model, insert(4, 1)).after);
  assert.ok(plan(model, insert(1, 3)).after);
});

test('save check V3: a content that changed under a format edit is found', async () => {
  const base = await bytesOf(small);
  const bold = { style: [{ bold: true }] };
  const ops = (patch) => [{ kind: 'cells', sheet: 1, cells: [[0, 0, patch]] }];
  const good = (await S.buildXlsx(base, ops(bold))).bytes;
  await S.verifyXlsx(base, good, ops(bold), [{ sheet: 1, r: 0, c: 0 }], { deep: true });
  const bad = (await S.buildXlsx(base, ops({ ...bold, value: { t: 'n', v: 77 } }))).bytes;
  await assert.rejects(S.verifyXlsx(base, bad, ops(bold), [{ sheet: 1, r: 0, c: 0 }], { deep: true }), /only its format was edited/);
});
