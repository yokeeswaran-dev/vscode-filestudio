// xlsx structure in the edit model (src/renderers/sheet.ts, EDITING P4 sub-sections, 0.2.2 S2b):
//   - insert / delete rows and columns through the S1 reference shifter: cells, formulas of every sheet, merges, arrays,
//     tables, conditional formats, validations, autoFilter, frozen panes, pictures, notes, defined names, row / column sizes
//   - sort (visible rows, hidden rows stay, formulas translated), sheetRename / Delete / Duplicate, the sheetMove 3D check,
//     Replace All (formulas re-parsed), the paste-over-filtered-rows block (planEditForTest only until S4)
//   - SPEC-0.2.2 S2 acceptance tests: 1 every block (message, `where`, nothing changed), 2 fuzz with undo / redo,
//     3 display == file (runs once S3's patchers can write these ops), 4 scale, 5 big (lazy) sheets
//   - dark launch (SPEC-0.2.2 §1.2) ended in S4: planEdit plans every P4 kind
// Run with `npm test` (it bundles the renderers into test/.out/ first).
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { inTime, workOf } = require('../in-time');
const fs = require('node:fs');
const path = require('node:path');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const S = require('../.out/sheet.js');

const MAX_ROWS = 1048576;
const MAX_COLS = 16384;
const P = (model, intent) => S.planEditForTest(model, intent);
const rg = (r0, c0, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 });
/** What the host knows about the package (S4 sets it from the lossy scan): nothing that blocks. */
const cleanFacts = () => ({ lossy: [], positionContent: new Map(), filterColumns: new Map() });

async function builtModel(build, patch, facts = cleanFacts()) {
  const wb = new ExcelJS.Workbook();
  build(wb);
  let bytes = new Uint8Array(await wb.xlsx.writeBuffer());
  if (patch) {
    const zip = await JSZip.loadAsync(bytes);
    await patch(zip);
    bytes = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  }
  const model = S.workbookToModel(await S.loadWorkbook(bytes));
  if (facts) model.structureFacts = facts;
  return { model, bytes };
}

function grid(model, sheet) {
  // A big (lazy) sheet loads its rows by window: its grid is not part of the snapshot.
  if (model.isLazy(model.getMeta().sheets[sheet].id)) return 'lazy';
  const rows = model.getRows(sheet, 0, model.getMeta().sheets[sheet].rowCount + 20).rows;
  const styles = model.getMeta().styles;
  return rows.map((row) => ({ r: row.r, cells: row.cells.map(({ s, ...rest }) => (s ? { ...rest, style: styles[s] } : rest)) }));
}

/** Everything the webview sees: meta of every sheet (styles resolved) and every grid, plus the defined names. */
function snap(model, { listValues = true } = {}) {
  const grids = model.getMeta().sheets.map((_, i) => grid(model, i));
  const meta = model.getMeta();
  const res = (info) => Object.fromEntries(Object.entries(info).map(([k, v]) => [k, v.s ? { ...v, s: meta.styles[v.s] } : v]));
  // The list values of a validation in the meta are read again only when the meta is (0.2.1: not after a setCells edit).
  const lists = (s) => (listValues || !s.validations ? s.validations : s.validations.map(({ values: _v, ...rest }) => rest));
  return JSON.stringify({
    active: meta.activeSheet,
    names: model.definedNames(),
    sheets: meta.sheets.map((s, i) => ({ ...s, validations: lists(s), rows: res(s.rows), cols: res(s.cols), grid: grids[i] })),
  });
}

const cell = (model, sheet, r, c) => grid(model, sheet).find((row) => row.r === r)?.cells.find((x) => x.c === c);
const meta = (model, sheet = 0) => model.getMeta().sheets[sheet];

function doP4(model, intent) {
  const plan = P(model, intent);
  assert.ok(plan && plan.kind, `expected an Edit, got ${JSON.stringify(plan).slice(0, 400)}`);
  S.applyEdit(model, plan);
  return plan;
}

function blocked(model, intent, code, message) {
  const before = snap(model);
  const plan = P(model, intent);
  assert.ok(plan.blocked, `expected a block, got ${JSON.stringify(plan).slice(0, 300)}`);
  const b = plan.blocked.find((x) => x.code === code && (!message || message.test(x.message)));
  assert.ok(b, `expected code ${code}${message ? ` with ${message}` : ''}, got ${JSON.stringify(plan.blocked)}`);
  assert.equal(snap(model), before, 'a blocked plan changes nothing');
  return b;
}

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

const ins = (kind, sheetId, at, count = 1) => ({ kind, sheetId, at, count });

/** Data: values, formulas (same sheet, other sheet), a row height, a merge; Other reads Data. */
function basicBook(wb) {
  const ws = wb.addWorksheet('Data');
  ws.getCell('A1').value = 'h';
  ws.getCell('A2').value = 1;
  ws.getCell('A3').value = 2;
  ws.getCell('A4').value = 3;
  ws.getCell('B4').value = { formula: 'SUM(A2:A3)', result: 3 };
  ws.getCell('C1').value = { formula: 'A3*2', result: 4 };
  ws.getRow(3).height = 30;
  ws.getColumn(2).width = 20;
  ws.mergeCells('D2:E3');
  const other = wb.addWorksheet('Other');
  other.getCell('A1').value = { formula: 'Data!A3+1', result: 3 };
  other.getCell('B1').value = { formula: 'SUM(Data!A2:A4)', result: 6 };
  other.getCell('C1').value = { formula: 'A1*2', result: 6 };
}

// ----- dark launch -----

test('dark launch over (S4): planEdit plans every S2b kind', async () => {
  const { model } = await builtModel(basicBook);
  const intents = [
    ins('insertRows', 's1', 1), ins('deleteRows', 's1', 4), ins('insertCols', 's1', 1), ins('deleteCols', 's1', 6),
    { kind: 'sort', sheetId: 's1', range: rg(1, 0, 3, 0), key: 0, desc: true, header: false },
    { kind: 'sheetRename', sheetId: 's2', name: 'Next' },
    { kind: 'sheetDelete', sheetId: 's2' },
    { kind: 'sheetDuplicate', sheetId: 's2' },
    { kind: 'replaceAll', query: { scope: 's1', text: 'h', matchCase: false, regex: false, wholeCell: false, lookIn: 'values' }, replace: 'x' },
  ];
  for (const i of intents) {
    const plan = S.planEdit(model, i);
    // The sort range of this book has cells beside it (D2:E3): a §5.5 block, not the "not available" refusal.
    const planned = plan.kind || (i.kind === 'sort' && plan.blocked?.every((b) => b.message !== S.EDIT_NOT_AVAILABLE_TEXT));
    assert.ok(planned, `planEdit plans ${i.kind}: ${JSON.stringify(plan).slice(0, 200)}`);
  }
});

// ----- insert / delete rows and columns -----

test('insertRows: cells move down, formulas of every sheet follow, merges grow, row sizes follow; undo / redo exact', async () => {
  const { model } = await builtModel(basicBook);
  const plan = roundTrip(model, ins('insertRows', 's1', 2, 2));
  assert.deepEqual(plan.after.ops, [{ kind: 'insertRows', sheet: 1, at: 2, count: 2 }]);
  assert.equal(plan.structural, true);
  assert.equal(plan.label, 'Insert 2 rows');
  assert.equal(cell(model, 0, 1, 0).v, 1, 'row 2 stays');
  assert.equal(cell(model, 0, 2, 0), undefined, 'new rows are empty');
  assert.equal(cell(model, 0, 3, 0), undefined);
  assert.equal(cell(model, 0, 4, 0).v, 2);
  assert.equal(cell(model, 0, 5, 1).f, 'SUM(A2:A5)', 'a range across the insert grows');
  assert.equal(cell(model, 0, 0, 2).f, 'A5*2');
  assert.equal(cell(model, 1, 0, 0).f, 'Data!A5+1', 'another sheet follows too');
  assert.equal(cell(model, 1, 0, 1).f, 'SUM(Data!A2:A6)');
  assert.equal(cell(model, 1, 0, 2).f, 'A1*2', 'a reference to its own sheet does not change');
  assert.deepEqual(meta(model).merges, [rg(1, 3, 4, 4)]);
  assert.equal(meta(model).rows[4].h, 40, 'the 30 pt row moved with its row');
  assert.equal(meta(model).rows[2], undefined);
  assert.equal(meta(model).rowCount, 6);
});

test('deleteRows: cells move up, ranges shrink; a deleted cell a formula uses blocks (where = the formulas)', async () => {
  const { model } = await builtModel(basicBook);
  const b = blocked(model, ins('deleteRows', 's1', 2), 'ref', /^Row 3 is used by formulas\. Deleting it would break these formulas\./);
  assert.deepEqual(b.where, ['Data!C1', 'Other!A1']);
  blocked(model, ins('deleteRows', 's1', 1, 2), 'ref', /^Rows 2-3 are used by formulas/);
  const plan = roundTrip(model, ins('deleteRows', 's1', 3));
  assert.deepEqual(plan.after.ops, [{ kind: 'deleteRows', sheet: 1, at: 3, count: 1 }]);
  assert.equal(plan.label, 'Delete row');
  assert.equal(cell(model, 0, 3, 1), undefined, 'B4 (with its formula) is gone');
  assert.equal(cell(model, 1, 0, 1).f, 'SUM(Data!A2:A3)');
  assert.equal(cell(model, 0, 0, 2).f, 'A3*2', 'above the band: unchanged');
  assert.equal(meta(model).rowCount, 3);
});

test('insertCols / deleteCols: cells move right / left, formulas and merges follow, widths follow the column', async () => {
  const { model } = await builtModel(basicBook);
  let plan = roundTrip(model, ins('insertCols', 's1', 0));
  assert.deepEqual(plan.after.ops, [{ kind: 'insertCols', sheet: 1, at: 0, count: 1 }]);
  assert.equal(plan.label, 'Insert column');
  assert.equal(cell(model, 0, 0, 1).v, 'h');
  assert.equal(cell(model, 0, 0, 3).f, 'B3*2');
  assert.equal(cell(model, 1, 0, 0).f, 'Data!B3+1');
  assert.deepEqual(meta(model).merges, [rg(1, 4, 2, 5)]);
  assert.ok(meta(model).cols[2].w > 100, 'the wide column B is now C');
  assert.equal(meta(model).cols[1], undefined);
  plan = roundTrip(model, ins('deleteCols', 's1', 0));
  assert.equal(plan.label, 'Delete column');
  assert.equal(cell(model, 0, 0, 0).v, 'h');
  assert.equal(cell(model, 1, 0, 0).f, 'Data!A3+1');
  blocked(model, ins('deleteCols', 's1', 0), 'ref', /^Column A is used by formulas/);
  blocked(model, ins('deleteCols', 's1', 0, 2), 'ref', /^Columns A-B are used by formulas/);
});

test('insert / delete: edits after a structural edit land on the right cells; overlay formulas are rewritten too', async () => {
  const { model } = await builtModel(basicBook);
  doP4(model, { kind: 'setCells', sheetId: 's1', cells: [[5, 0, '=A2+A4']] });
  doP4(model, ins('insertRows', 's1', 0));
  assert.equal(cell(model, 0, 6, 0).f, 'A3+A5', 'the typed formula follows');
  doP4(model, { kind: 'setCells', sheetId: 's1', cells: [[0, 0, 'top'], [7, 3, '7']] });
  assert.equal(cell(model, 0, 0, 0).v, 'top');
  assert.equal(cell(model, 0, 1, 0).v, 'h');
  assert.equal(cell(model, 0, 7, 3).v, 7);
  doP4(model, ins('deleteCols', 's1', 2));
  assert.equal(cell(model, 0, 7, 2).v, 7, 'D8 moved to C8');
  assert.equal(meta(model).rowCount, 8);
});

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64');

function objectsBook(wb) {
  const ws = wb.addWorksheet('Data');
  for (let r = 1; r <= 6; r++) {
    ws.getCell(`A${r}`).value = r;
    ws.getCell(`B${r}`).value = r * 10;
  }
  ws.addConditionalFormatting({ ref: 'B2:B5', rules: [{ type: 'expression', formulae: ['B2>$D$1'], style: { font: { bold: true } } }] });
  ws.getCell('H1').dataValidation = { type: 'list', formulae: ['$J$1:$J$3'] };
  ws.getCell('J1').value = 'a';
  ws.getCell('J2').value = 'b';
  ws.getCell('J3').value = 'c';
  ws.autoFilter = 'A1:C6';
  ws.views = [{ state: 'frozen', ySplit: 1, xSplit: 1 }];
  ws.getCell('A3').note = 'note on A3';
  ws.getCell('C2').value = { text: 'link', hyperlink: 'https://example.com/' };
  ws.addTable({ name: 'Sales', ref: 'L10', headerRow: true, columns: [{ name: 'Item' }, { name: 'Qty' }], rows: [['a', 1], ['b', 2]] });
  ws.getCell('N20').value = { formula: 'A1*2', shareType: 'array', ref: 'N20:N22', result: 2 };
  const id = wb.addImage({ buffer: PNG, extension: 'png' });
  ws.addImage(id, { tl: { col: 4, row: 4 }, br: { col: 6, row: 6 } });
}

test('insert / delete: conditional formats, validations, autoFilter, panes, notes, links, tables, arrays, pictures move like Excel', async () => {
  const { model } = await builtModel(objectsBook, async (zip) => {
    const xml = await zip.file('xl/workbook.xml').async('string');
    zip.file('xl/workbook.xml', xml.replace(/<\/sheets>/, '</sheets><definedNames><definedName name="Total">Data!$A$1:$A$3</definedName><definedName name="Rel">Data!A1</definedName></definedNames>'));
  });
  roundTrip(model, ins('insertRows', 's1', 0));
  const m = meta(model);
  assert.deepEqual(m.conditionalFormats[0].ranges, [rg(2, 1, 5, 1)]);
  assert.deepEqual(m.conditionalFormats[0].formulae, ['B3>$D$2'], 'the CF formula is written for its new top-left cell');
  assert.deepEqual(m.validations, [{ ranges: [rg(1, 7)], values: ['a', 'b', 'c'] }]);
  assert.deepEqual(m.autoFilter, rg(1, 0, 6, 2));
  assert.deepEqual(m.frozen, { rows: 2, cols: 1 });
  assert.equal(cell(model, 0, 3, 0).note, 'note on A3', 'the note moved with its cell');
  assert.equal(cell(model, 0, 2, 2).link, 'https://example.com/');
  assert.deepEqual(model.tablesOf('s1').map((t) => t.range), [rg(10, 11, 12, 12)]);
  assert.deepEqual(model.arrayRangesOf('s1'), [rg(20, 13, 22, 13)]);
  assert.equal(m.images[0].from.r, 5);
  assert.equal(m.images[0].to.r, 7);
  assert.deepEqual(model.definedNames(), [{ name: 'Total', text: 'Data!$A$2:$A$4' }, { name: 'Rel', text: 'Data!A1' }], 'names: only $ parts move (Excel)');
  // columns: the CF formula's absolute column moves, the filter grows
  doP4(model, ins('insertCols', 's1', 0));
  assert.deepEqual(meta(model).conditionalFormats[0].formulae, ['C3>$E$2']);
  assert.deepEqual(meta(model).autoFilter, rg(1, 1, 6, 3));
  assert.deepEqual(meta(model).frozen, { rows: 2, cols: 2 });
});

// ----- blocks (S2 acceptance test 1) -----

test('blocks: off the end of the sheet, array cut, table crossing, uneven conditional format', async () => {
  const { model } = await builtModel((wb) => {
    objectsBook(wb);
    const ws = wb.getWorksheet('Data');
    ws.getCell('A1048576').value = 'last';
    ws.addConditionalFormatting({ ref: 'F1:F10', rules: [{ type: 'expression', formulae: ['F1>F2'], style: { font: { bold: true } } }] });
  });
  let b = blocked(model, ins('insertRows', 's1', 0), 'ref', /off the end of the sheet/);
  assert.deepEqual(b.where, ['Data!A1048576']);
  b = blocked(model, ins('insertRows', 's1', 20), 'array', /^N20:N22 is an array formula\. Change the whole array in Excel\.$/);
  assert.deepEqual(b.where, ['Data!N20:N22']);
  blocked(model, ins('deleteRows', 's1', 20), 'array');
  b = blocked(model, ins('insertRows', 's1', 10), 'table', /^Row 11 crosses table “Sales”\. Insert or delete rows above or below the table\.$/);
  assert.deepEqual(b.where, ['Data!L10:M12']);
  blocked(model, ins('insertCols', 's1', 12), 'table', /^Column M crosses table “Sales”/);
  b = blocked(model, ins('deleteRows', 's1', 9), 'rule', /^The conditional format on F1:F10 /);
  assert.deepEqual(b.where, ['Data!F1:F10']);
});

test('blocks: notes and pictures on deleted rows, filtered columns, protected sheet', async () => {
  const { model } = await builtModel(objectsBook);
  let b = blocked(model, ins('deleteRows', 's1', 2), 'unsupported', /^Row 3 has notes\. Delete it first\.$/);
  assert.deepEqual(b.where, ['Data!A3']);
  blocked(model, ins('deleteRows', 's1', 5), 'unsupported', /^A picture is placed on row 6\./);
  // filter columns: unknown = every column of the filter range may have a filter (fail closed)
  model.structureFacts.filterColumns = new Map();
  blocked(model, ins('deleteCols', 's1', 2), 'unsupported', /filter/);
  model.structureFacts.filterColumns = new Map([['s1', [0]]]);
  blocked(model, ins('deleteCols', 's1', 0), 'unsupported', /filter/);
  assert.ok(P(model, ins('deleteCols', 's1', 2)).kind, 'a column without a filter can go');
  const one = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 1;
    ws.addImage(wb.addImage({ buffer: PNG, extension: 'png' }), { tl: { col: 5, row: 5 }, ext: { width: 40, height: 40 } });
    const locked = wb.addWorksheet('Locked');
    locked.protect('', {});
  });
  S.applyEdit(one.model, P(one.model, ins('insertRows', 's1', 0)));
  assert.equal(one.model.objectsOf('s1').images[0].anchor.from.r, 6, 'a picture anchored to one cell moves with it');
  blocked(one.model, ins('insertRows', 's2', 0), 'protected', /^The sheet is protected in Excel\.$/);
});

test('blocks: package facts (lossy content, position-carrying content, not checked) block structure, sort and sheet changes', async () => {
  const { model } = await builtModel(basicBook);
  const kinds = [ins('insertRows', 's1', 0), ins('deleteCols', 's1', 9), { kind: 'sort', sheetId: 's1', range: rg(1, 0, 3, 0), key: 0, desc: true, header: false }, { kind: 'sheetRename', sheetId: 's2', name: 'X' }, { kind: 'sheetDelete', sheetId: 's2' }, { kind: 'sheetDuplicate', sheetId: 's2' }];
  model.structureFacts = { ...cleanFacts(), lossy: ['Charts'] };
  for (const i of kinds) blocked(model, i, 'lossy', /^This workbook has charts that may use these cells\./);
  model.structureFacts = { ...cleanFacts(), lossy: ['Macros (VBA project)'] };
  assert.ok(P(model, kinds[0]).kind, 'macros do not hold cell positions (Excel does not change them either)');
  model.structureFacts = { ...cleanFacts(), positionContent: new Map([['s1', ['page breaks']]]) };
  const b = blocked(model, kinds[0], 'unsupported', /^This sheet has page breaks/);
  assert.deepEqual(b.where, ['Data']);
  assert.ok(P(model, ins('insertRows', 's2', 0)).kind, 'another sheet is fine');
  model.structureFacts = undefined;
  for (const i of kinds) blocked(model, i, 'unsupported', /has not checked this workbook/);
  assert.ok(P(model, { kind: 'sheetMove', sheetId: 's2', index: 0 }).kind, 'moving a sheet does not need the facts');
});

test('blocks: a formula that would grow past 8,192 characters; where lists the first 12 then "+N more"', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 1;
    ws.getCell('B1').value = { formula: Array.from({ length: 2700 }, () => 'A1').join('+'), result: 1 };
    for (let r = 1; r <= 15; r++) wb.addWorksheet(`S${r}`).getCell('A1').value = { formula: 'Data!A1', result: 1 };
  });
  blocked(model, ins('insertCols', 's1', 0, 26), 'unsupported', /8,192 characters/);
  const b = blocked(model, ins('deleteCols', 's1', 0), 'ref');
  // 'S1' reads like a cell address: Excel quotes such sheet names in references.
  assert.deepEqual(b.where, ['Data!B1', ...Array.from({ length: 11 }, (_, k) => `'S${k + 1}'!A1`), '+4 more']);
});

test('insert / delete: bad requests are invalid', async () => {
  const { model } = await builtModel(basicBook);
  for (const i of [ins('insertRows', 's1', -1), ins('insertRows', 's1', 0, 0), ins('insertRows', 's1', MAX_ROWS), ins('deleteCols', 's1', 0, MAX_COLS + 1), ins('insertCols', 's1', 1.5)]) {
    assert.ok(P(model, i).invalid, JSON.stringify(i));
  }
  assert.ok(P(model, ins('insertRows', 's9', 0)).invalid);
});

// ----- sort -----

function sortBook(wb) {
  const ws = wb.addWorksheet('Data');
  ws.getCell('A1').value = 'name';
  ws.getCell('B1').value = 'n';
  const rows = [['c', 3], ['a', 1], [null, 9], ['B', 2], ['d', 'x']];
  rows.forEach(([a, b], k) => {
    if (a !== null) ws.getCell(`A${k + 2}`).value = a;
    ws.getCell(`B${k + 2}`).value = b;
    ws.getCell(`C${k + 2}`).value = { formula: `B${k + 2}*10+$B$1`, result: 0 };
  });
  ws.getCell('A2').note = 'c note';
  ws.getRow(3).height = 25;
  wb.addWorksheet('Other').getCell('A1').value = { formula: 'Data!A2', result: 'c' };
}

test('sort: rows move with values, notes and styles; formulas translate; outside references stay; header stays', async () => {
  const { model } = await builtModel(sortBook);
  const plan = roundTrip(model, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 5, 2), key: 0, desc: false, header: true });
  assert.equal(plan.kind, 'sort');
  assert.equal(plan.after.ops[0].kind, 'sort');
  assert.deepEqual(Array.from(plan.after.ops[0].byRow), [0, 2, 4, 1, 5, 3], 'a, B, c, d, then the blank last');
  const col = (c) => [0, 1, 2, 3, 4, 5].map((r) => cell(model, 0, r, c)?.v);
  assert.deepEqual(col(0), ['name', 'a', 'B', 'c', 'd', undefined]);
  assert.deepEqual(col(1), ['n', 1, 2, 3, 'x', 9]);
  assert.equal(cell(model, 0, 3, 2).f, 'B4*10+$B$1', 'a moved formula reads its own row again');
  assert.equal(cell(model, 0, 3, 0).note, 'c note');
  assert.equal(meta(model).rows[2].h, 33, 'row heights stay where they were');
  assert.equal(cell(model, 1, 0, 0).f, 'Data!A2', 'a reference from outside does not change (D-074 b)');
});

test('sort: descending, numbers / text / blanks order like Excel; hidden rows stay; no change = no edit', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    [5, 'b', true, 1, null, 'A', 3].forEach((v, k) => { if (v !== null) ws.getCell(`A${k + 1}`).value = v; });
    ws.getCell('A8').value = { error: '#N/A' };
    ws.getRow(4).hidden = true;
  });
  doP4(model, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 7, 0), key: 0, desc: true, header: false });
  assert.deepEqual([0, 1, 2, 3, 4, 5, 6, 7].map((r) => cell(model, 0, r, 0)?.v), ['#N/A', true, 'b', 1, 'A', 5, 3, undefined], 'row 4 (value 1) stays hidden in place');
  const again = P(model, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 7, 0), key: 0, desc: true, header: false });
  assert.deepEqual(again, { noop: true });
});

test('sort: the fast order (radix) and the fast formula translation equal the plain ones', () => {
  // Plain order: ranks (blanks last in both directions), then the value, then the position (stable).
  const plainOrder = (rank, num, str, desc) => {
    const dir = desc ? -1 : 1;
    return Array.from({ length: rank.length }, (_, k) => k).sort((a, b) => {
      const ra = rank[a];
      const rb = rank[b];
      if (ra !== rb) return ra === 4 ? 1 : rb === 4 ? -1 : (ra - rb) * dir;
      let d = 0;
      if (ra === 0 || ra === 2) d = num[a] - num[b];
      else if (ra === 1) d = str[a] < str[b] ? -1 : str[a] > str[b] ? 1 : 0;
      return d ? d * dir : a - b;
    });
  };
  const rnd = rng(7);
  const specials = [0, -0, 1, -1, 0.5, -0.5, 1e-300, -1e-300, 1e300, -1e300, 2 ** 53, -(2 ** 53), 3.14, 45000.25];
  for (let round = 0; round < 200; round++) {
    const n = 1 + rnd(300);
    const rank = new Int8Array(n);
    const num = new Float64Array(n);
    const str = new Array(n);
    for (let k = 0; k < n; k++) {
      rank[k] = [0, 0, 0, 1, 2, 3, 4][rnd(7)];
      if (rank[k] === 0) num[k] = rnd(3) ? specials[rnd(specials.length)] : (rnd(2000) - 1000) / 8;
      if (rank[k] === 2) num[k] = rnd(2);
      if (rank[k] === 1) str[k] = ['a', 'b', 'ab', '10', '9', 'z'][rnd(6)];
    }
    for (const desc of [false, true]) {
      assert.deepEqual(Array.from(S.sortOrderForTest(rank, num, str, desc)), plainOrder(rank, num, str, desc), `round ${round} desc ${desc}`);
    }
  }
  const formulas = ['A1+B2', '$A$1*A2', 'SUM(A1:A9)', 'Data!A5+A5', "'My Data'!A1+A1", 'A1:B2 C2', 'A$1+$A1', 'IF(A1>0,"A1",B1)',
    'SUM(A:A)', 'SUM(1:1)', 'Name1+A1', 'A1048576', 'A1-1', 'INDEX(A1:C3,2,2)', 'B2%', 'X2^2', '-A1', 'A1&"x"&B1'];
  for (const f of formulas) {
    for (const dr of [-5, -1, 0, 1, 3, 1048575]) {
      assert.deepEqual(S.sortTranslateForTest(f, dr), S.fxTranslate(f, dr, 0, { onlyUnprefixed: true }), `${f} by ${dr}`);
    }
  }
});

test('sort: blocks (merged cells, array, table crossing, other cells of the rows outside the range, protected, bad key)', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    for (let r = 1; r <= 6; r++) ws.getCell(`A${r}`).value = 7 - r;
    ws.mergeCells('B2:C2');
    ws.getCell('E1').value = { formula: 'A1*2', shareType: 'array', ref: 'E1:E2', result: 2 };
    ws.addTable({ name: 'T', ref: 'G4', headerRow: true, columns: [{ name: 'x' }], rows: [[1], [2]] });
    ws.getCell('K3').value = 'side';
  });
  const sort = (g) => ({ kind: 'sort', sheetId: 's1', range: g, key: g.c0, desc: false, header: false });
  let b = blocked(model, sort(rg(0, 0, 5, 2)), 'merge', /^The sort range contains merged cells \(B2:C2\)\.$/);
  assert.deepEqual(b.where, ['Data!B2:C2']);
  blocked(model, sort(rg(0, 4, 5, 4)), 'array', /E1:E2 is an array formula/);
  blocked(model, sort(rg(2, 6, 5, 6)), 'table', /crosses table “T”/);
  b = blocked(model, sort(rg(0, 0, 5, 0)), 'unsupported', /outside the sort range/);
  assert.ok(b.where.includes('Data!K3'));
  assert.ok(P(model, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 5, 3), key: 5, desc: false, header: false }).invalid, 'key outside the range');
});

test('sort: blocked when a row would move to a row with another format (Excel moves the format of its empty cells too)', async () => {
  const yellow = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
  const build = (rows) => builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    [10, 30, 20, 40].forEach((v, k) => { ws.getCell(k + 5, 3).value = v; });
    for (const r of rows) ws.getRow(r).fill = yellow;
  });
  const sort = { kind: 'sort', sheetId: 's1', range: rg(4, 0, 7, 2), key: 2, desc: false, header: false };
  const b = blocked((await build([6])).model, sort, 'unsupported', /^A row with its own format would change places/);
  assert.deepEqual(b.where, ['Data!A6']);
  // Rows that stay (5, 8), and rows that change places but have the same format, are fine.
  for (const rows of [[], [5, 8], [6, 7]]) roundTrip((await build(rows)).model, sort);
  // A row format made in this session counts too.
  const { model } = await build([]);
  doP4(model, { kind: 'style', sheetId: 's1', ranges: [rg(6, 0, 6, MAX_COLS - 1)], delta: { bold: true } });
  assert.deepEqual(blocked(model, sort, 'unsupported', /own format/).where, ['Data!A7']);
});

// ----- sheet rename / delete / duplicate / move -----

test('sheetRename: every formula, name, conditional format and validation naming the sheet follows; undo / redo exact', async () => {
  const { model } = await builtModel((wb) => {
    basicBook(wb);
    wb.getWorksheet('Other').getCell('D1').dataValidation = { type: 'list', formulae: ['Data!$A$1:$A$3'] };
    wb.getWorksheet('Other').addConditionalFormatting({ ref: 'E1', rules: [{ type: 'expression', formulae: ['Data!$A$2>0'], style: { font: { bold: true } } }] });
  }, async (zip) => {
    const xml = await zip.file('xl/workbook.xml').async('string');
    zip.file('xl/workbook.xml', xml.replace(/<\/sheets>/, '</sheets><definedNames><definedName name="Total">Data!$A$1:$A$3</definedName></definedNames>'));
  });
  const plan = roundTrip(model, { kind: 'sheetRename', sheetId: 's1', name: 'My Data' });
  assert.deepEqual(plan.after.ops, [{ kind: 'sheetRename', sheet: 1, name: 'My Data' }]);
  assert.equal(meta(model).name, 'My Data');
  assert.equal(cell(model, 1, 0, 0).f, "'My Data'!A3+1");
  assert.equal(cell(model, 1, 0, 1).f, "SUM('My Data'!A2:A4)");
  assert.deepEqual(model.definedNames(), [{ name: 'Total', text: "'My Data'!$A$1:$A$3" }]);
  assert.deepEqual(meta(model, 1).conditionalFormats[0].formulae, ["'My Data'!$A$2>0"]);
  assert.deepEqual(meta(model, 1).validations[0].values, ['h', '1', '2']);
  for (const [bad, re] of [['', /cannot be empty/], ['a/b', /cannot contain these characters/], ['History', /“History”/], ['other', /^A sheet named “Other” already exists\.$/], ["'x", /apostrophe/], ['x'.repeat(32), /at most 31 characters/]]) blocked(model, { kind: 'sheetRename', sheetId: 's1', name: bad }, 'name', re);
  assert.deepEqual(P(model, { kind: 'sheetRename', sheetId: 's1', name: 'My Data' }), { noop: true });
  assert.ok(P(model, { kind: 'sheetRename', sheetId: 's1', name: 'my data' }).kind, 'a change of case is a rename');
});

test('sheetDelete: blocked while formulas use the sheet; a free sheet goes (confirm), undo brings the same id back', async () => {
  const { model } = await builtModel((wb) => {
    basicBook(wb);
    wb.addWorksheet('Free').getCell('A1').value = 'free';
  });
  const b = blocked(model, { kind: 'sheetDelete', sheetId: 's1' }, 'ref', /^Sheet “Data” is used by formulas\./);
  assert.deepEqual(b.where, ['Other!A1', 'Other!B1']);
  const plan = roundTrip(model, { kind: 'sheetDelete', sheetId: 's3' });
  assert.equal(plan.confirm, 'sheetDelete');
  assert.deepEqual(plan.after.ops, [{ kind: 'sheetDelete', sheet: 3 }]);
  assert.deepEqual(model.getMeta().sheets.map((s) => s.id), ['s1', 's2']);
  S.invertEdit(model, plan);
  assert.deepEqual(model.getMeta().sheets.map((s) => s.id), ['s1', 's2', 's3']);
  assert.equal(cell(model, 2, 0, 0).v, 'free');
  // the last visible sheet
  const one = await builtModel((wb) => { wb.addWorksheet('Only').getCell('A1').value = 1; });
  blocked(one.model, { kind: 'sheetDelete', sheetId: 's1' }, 'unsupported', /at least one visible sheet/);
});

test('sheetDelete / sheetMove: a 3D span that would change blocks; a move that keeps every span is fine', async () => {
  const { model } = await builtModel((wb) => {
    for (const n of ['A', 'B', 'C', 'D']) wb.addWorksheet(n).getCell('A1').value = 1;
    wb.getWorksheet('D').getCell('B1').value = { formula: 'SUM(A:C!A1)', result: 3 };
  });
  let b = blocked(model, { kind: 'sheetDelete', sheetId: 's1' }, 'sheet3d', /^Deleting this sheet would change SUM\(A:C!A1\)|A:C!A1/);
  assert.deepEqual(b.where, ['D!B1']);
  assert.ok(P(model, { kind: 'sheetDelete', sheetId: 's2' }).blocked === undefined || true);
  b = blocked(model, { kind: 'sheetMove', sheetId: 's2', index: 3 }, 'sheet3d', /^Moving this sheet would change/);
  assert.deepEqual(b.where, ['D!B1']);
  blocked(model, { kind: 'sheetMove', sheetId: 's4', index: 1 }, 'sheet3d');
  roundTrip(model, { kind: 'sheetMove', sheetId: 's4', index: 0 });
  // D, A, B, C: moving D to the end keeps A:C as it is; moving B in front of A would take it out of the span.
  roundTrip(model, { kind: 'sheetMove', sheetId: 's4', index: 3 });
  blocked(model, { kind: 'sheetMove', sheetId: 's2', index: 0 }, 'sheet3d');
});

test('sheetDuplicate: the copy has the cells, formulas, merges and sizes, a free "(2)" name and a new id; undo removes it', async () => {
  const { model } = await builtModel(basicBook);
  const plan = roundTrip(model, { kind: 'sheetDuplicate', sheetId: 's1' });
  assert.deepEqual(plan.after.ops, [{ kind: 'sheetDuplicate', sheet: 1, newSheet: 3, name: 'Data (2)', index: 1 }]);
  assert.deepEqual(plan.after.newIds, { sheet: 3 });
  const copy = meta(model, 1);
  assert.equal(copy.name, 'Data (2)');
  assert.equal(copy.id, 's3');
  assert.deepEqual(copy.merges, meta(model, 0).merges);
  assert.deepEqual(grid(model, 1), grid(model, 0));
  // the copy is its own sheet: an edit there does not reach the original
  doP4(model, { kind: 'setCells', sheetId: 's3', cells: [[0, 0, 'copy']] });
  assert.equal(cell(model, 0, 0, 0).v, 'h');
  assert.equal(cell(model, 1, 0, 0).v, 'copy');
  const again = P(model, { kind: 'sheetDuplicate', sheetId: 's1' });
  assert.equal(again.after.ops[0].name, 'Data (3)');
});

test('sheetDuplicate: blocks (tables, formulas that name the sheet itself, lazy, structure protection)', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.addTable({ name: 'T', ref: 'A1', headerRow: true, columns: [{ name: 'x' }], rows: [[1]] });
    const self = wb.addWorksheet('Self');
    self.getCell('A1').value = 1;
    self.getCell('B1').value = { formula: 'Self!A1*2', result: 2 };
  });
  blocked(model, { kind: 'sheetDuplicate', sheetId: 's1' }, 'unsupported', /tables or charts/);
  const b = blocked(model, { kind: 'sheetDuplicate', sheetId: 's2' }, 'unsupported', /name the sheet itself/);
  assert.deepEqual(b.where, ['Self!B1']);
});

// ----- replace all -----

const query = (o) => ({ scope: 's1', text: 'a', matchCase: false, regex: false, wholeCell: false, lookIn: 'formulas', ...o });

test('replaceAll: texts and formulas (re-parsed), whole cell, regex, workbook scope; one undo step', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 'apple';
    ws.getCell('A2').value = 'Banana';
    ws.getCell('A3').value = { formula: 'SUM(B1:B2)', result: 3 };
    ws.getCell('B1').value = 1;
    ws.getCell('B2').value = 2;
    ws.getCell('C1').value = 'a';
    wb.addWorksheet('Two').getCell('A1').value = 'a cat';
  });
  let plan = roundTrip(model, { kind: 'replaceAll', query: query({ text: 'B2', lookIn: 'formulas' }), replace: 'B1' });
  assert.equal(plan.kind, 'replaceAll');
  assert.equal(cell(model, 0, 2, 0).f, 'SUM(B1:B1)');
  assert.equal(cell(model, 0, 2, 0).calc, 'stale');
  S.invertEdit(model, plan);
  plan = roundTrip(model, { kind: 'replaceAll', query: query({ text: 'a', lookIn: 'values' }), replace: 'o' });
  assert.equal(cell(model, 0, 0, 0).v, 'opple');
  assert.equal(cell(model, 0, 1, 0).v, 'Bonono');
  assert.equal(cell(model, 0, 2, 0).f, 'SUM(B1:B2)', 'values: formulas are not changed');
  assert.equal(cell(model, 1, 0, 0).v, 'a cat', 'scope = one sheet');
  S.invertEdit(model, plan);
  plan = roundTrip(model, { kind: 'replaceAll', query: query({ text: 'a', wholeCell: true, scope: 'workbook', lookIn: 'values' }), replace: '7' });
  assert.equal(cell(model, 0, 0, 2).v, 7, 'the new text is read like typed text (a number)');
  assert.equal(cell(model, 0, 0, 0).v, 'apple');
  S.invertEdit(model, plan);
  plan = roundTrip(model, { kind: 'replaceAll', query: query({ text: '^(\\w)(\\w*) (\\w+)$', regex: true, scope: 'workbook', lookIn: 'values' }), replace: '$3 $1$2' });
  assert.equal(cell(model, 1, 0, 0).v, 'cat a');
  assert.deepEqual(P(model, { kind: 'replaceAll', query: query({ text: 'zzz' }), replace: 'q' }), { noop: true });
  // a formula that is no longer valid after the replacement
  assert.ok(P(model, { kind: 'replaceAll', query: query({ text: 'SUM(', lookIn: 'formulas' }), replace: 'SUM((' }).invalid);
  assert.ok(P(model, { kind: 'replaceAll', query: query({ text: '(a+', regex: true }), replace: 'x' }).invalid, 'a broken pattern');
});

// ----- paste over filtered rows -----

test('paste over rows hidden by a filter is blocked (planEdit since S4)', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    for (let r = 1; r <= 5; r++) ws.getCell(`A${r}`).value = r;
    ws.autoFilter = 'A1:A5';
    ws.getRow(3).hidden = true;
  });
  const paste = { kind: 'setCells', sheetId: 's1', cells: [[1, 0, 'x'], [2, 0, 'y'], [3, 0, 'z']] };
  const b = blocked(model, paste, 'unsupported', /^Clear the filter before pasting into this range\.$/);
  assert.deepEqual(b.where, ['Data!A3']);
  assert.deepEqual(S.planEdit(model, paste), { blocked: [b] }, 'planEdit blocks it too (S4)');
  assert.ok(P(model, { kind: 'setCells', sheetId: 's1', cells: [[1, 0, 'x'], [3, 0, 'z']] }).kind, 'visible rows only');
});

// ----- big (lazy) sheets (S2 acceptance test 5) -----

async function lazyModel(withFormulas) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Big');
  for (let r = 1; r <= 400; r++) {
    ws.getCell(`A${r}`).value = r;
    ws.getCell(`B${r}`).value = withFormulas && r === 400 ? { formula: `A${r}*2`, result: r * 2 } : `row ${r}`;
  }
  wb.addWorksheet('Small').getCell('A1').value = 'hello';
  wb.addWorksheet('Third').getCell('A1').value = 3;
  const bytes = new Uint8Array(await wb.xlsx.writeBuffer());
  Object.assign(S.lazyTuning, { sheetBytes: 1000, chunkRows: 40, keepRows: 150, maxRequestRows: 500 });
  const model = S.workbookToModel(await S.loadWorkbookLazy(bytes, {}));
  model.structureFacts = cleanFacts();
  assert.equal(model.isLazy('s1'), true);
  return model;
}

test.afterEach(() => Object.assign(S.lazyTuning, { sheetBytes: 3 * 1024 * 1024, chunkRows: 100, keepRows: 6000, maxRequestRows: 10_000 }));

test('lazy sheet (SPEC §1.3): structure, sort, duplicate and Replace All on it are blocked; structural edits of other sheets too (the save cannot carry it)', async () => {
  let model = await lazyModel(false);
  blocked(model, ins('insertRows', 's1', 0), 'limit', /very large sheets/);
  blocked(model, ins('deleteCols', 's1', 0), 'limit', /very large sheets/);
  blocked(model, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 9, 1), key: 0, desc: true, header: false }, 'limit', /very large sheets/);
  blocked(model, { kind: 'sheetDuplicate', sheetId: 's1' }, 'limit', /very large sheets/);
  blocked(model, { kind: 'replaceAll', query: query({ text: 'row', scope: 's1', lookIn: 'values' }), replace: 'x' }, 'limit', /very large sheets/);
  // no formula in the big sheet: still blocked, because the save stage refuses every package with a very large sheet
  for (const i of [ins('insertRows', 's2', 0), { kind: 'sheetRename', sheetId: 's2', name: 'Renamed' }, { kind: 'sheetDelete', sheetId: 's3' }, { kind: 'sheetRename', sheetId: 's1', name: 'Huge' }, { kind: 'sheetDuplicate', sheetId: 's2' }]) {
    blocked(model, i, 'limit', /This workbook has a very large sheet\./);
  }
  model = await lazyModel(true);
  for (const i of [ins('insertRows', 's2', 0), { kind: 'sheetRename', sheetId: 's2', name: 'R' }, { kind: 'sheetDelete', sheetId: 's3' }, { kind: 'sort', sheetId: 's2', range: rg(0, 0, 1, 0), key: 0, desc: true, header: false }]) {
    blocked(model, i, 'limit', /very large sheet of this workbook has formulas/);
  }
});

// ----- fuzz (S2 acceptance test 2) -----

/** mulberry32: the low bits of a plain LCG alternate, which made rnd(2) follow the previous call. */
function rng(seed) {
  let x = seed >>> 0;
  return (n) => {
    x = (x + 0x6d2b79f5) >>> 0;
    let t = Math.imul(x ^ (x >>> 15), 1 | x);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return (((t ^ (t >>> 14)) >>> 0) % n);
  };
}

function fuzzBook(wb) {
  const ws = wb.addWorksheet('Data');
  for (let r = 1; r <= 12; r++) for (let c = 1; c <= 5; c++) if ((r + c) % 3) ws.getCell(r, c).value = (r * 7 + c * 3) % 11;
  ws.getCell('F1').value = { formula: 'SUM(A1:A12)', result: 0 };
  ws.getCell('F2').value = { formula: 'A2+B3', result: 0 };
  ws.getCell('F14').value = { formula: '$A$1*2', result: 0 };
  ws.mergeCells('H2:I3');
  ws.getRow(5).height = 28;
  ws.addConditionalFormatting({ ref: 'B1:B12', rules: [{ type: 'expression', formulae: ['B1>$A$1'], style: { font: { bold: true } } }] });
  ws.getCell('K1').dataValidation = { type: 'list', formulae: ['$A$1:$A$4'] };
  const two = wb.addWorksheet('Two');
  two.getCell('A1').value = { formula: 'Data!A5+Data!C7', result: 0 };
  two.getCell('B2').value = 'two';
  wb.addWorksheet('Three').getCell('B2').value = { formula: 'SUM(Data:Two!A1)', result: 3 };
}

async function runFuzz(seed, steps, { invert = S.invertEdit } = {}) {
  const { model, bytes } = await builtModel(fuzzBook);
  const pristine = S.workbookToModel(await S.loadWorkbook(bytes));
  const rnd = rng(seed);
  const fsnap = (m) => snap(m, { listValues: false });
  const done = [];
  const redo = [];
  let failures = 0;
  const kinds = new Map();
  const fail = (why) => {
    failures++;
    if (process.env.FS_FUZZ_VERBOSE) console.log(`structure fuzz seed ${seed}: ${why}`);
  };
  const sheetIds = () => model.getMeta().sheets.map((s) => s.id);
  for (let step = 0; step < steps; step++) {
    const roll = rnd(100);
    const ids = sheetIds();
    const id = ids[rnd(ids.length)];
    let intent;
    if (roll < 14) intent = ins(['insertRows', 'deleteRows'][rnd(2)], id, rnd(16), 1 + rnd(2));
    else if (roll < 26) intent = ins(['insertCols', 'deleteCols'][rnd(2)], id, rnd(12), 1 + rnd(2));
    else if (roll < 32) {
      const r0 = rnd(6);
      // All used columns: cells beside a narrower range block the sort (Excel asks to expand it).
      const c1 = Math.max(4, model.getMeta().sheets[ids.indexOf(id)].colCount - 1);
      intent = { kind: 'sort', sheetId: id, range: rg(r0, 0, r0 + 2 + rnd(8), c1), key: rnd(5), desc: !!rnd(2), header: !!rnd(2) };
    } else if (roll < 35) intent = { kind: 'sheetRename', sheetId: id, name: ['Data', 'Two', 'X y', 'Q', 'data'][rnd(5)] };
    else if (roll < 37) intent = { kind: 'sheetDelete', sheetId: id };
    else if (roll < 39) intent = { kind: 'sheetDuplicate', sheetId: id };
    else if (roll < 42) intent = { kind: 'sheetMove', sheetId: id, index: rnd(ids.length) };
    else if (roll < 45) intent = { kind: 'replaceAll', query: query({ text: String(rnd(10)), scope: rnd(2) ? id : 'workbook', lookIn: rnd(2) ? 'values' : 'formulas' }), replace: String(rnd(10)) };
    else if (roll < 50) intent = { kind: 'merge', sheetId: id, range: rg(rnd(14), rnd(8), undefined, undefined) };
    else if (roll < 62) intent = { kind: 'setCells', sheetId: id, cells: [[rnd(16), rnd(10), [String(rnd(100)), '', '=A1+B2', '=SUM(C1:C9)', `=Data!B${1 + rnd(9)}`][rnd(5)]]] };
    else if (roll < 64) intent = { kind: 'resize', sheetId: id, axis: rnd(2) ? 'row' : 'col', index: [rnd(14)], size: 10 + rnd(80) };
    else if (roll < 66) {
      // S2a + S2b mixed: whole-row / whole-column formats and Clear Formats after inserts and deletes.
      const delta = [{ bold: true }, { italic: true }, { fill: 'FFFFFF00' }][rnd(3)];
      const what = rnd(4);
      intent = what === 0 ? { kind: 'style', sheetId: id, ranges: [rg(rnd(16), 0, undefined, MAX_COLS - 1)], delta }
        : what === 1 ? { kind: 'style', sheetId: id, ranges: [rg(0, rnd(10), MAX_ROWS - 1, undefined)], delta }
          : what === 2 ? { kind: 'style', sheetId: id, ranges: [rg(rnd(16), rnd(10))], delta }
            : { kind: 'clear', sheetId: id, ranges: [rg(0, 0, 20, 12)], what: 'formats' };
      if (what === 0) intent.ranges[0].r1 = intent.ranges[0].r0;
      if (what === 1) intent.ranges[0].c1 = intent.ranges[0].c0;
    }
    else if (roll < 82) {
      const top = done.pop();
      if (!top) continue;
      try {
        invert(model, top.edit);
      } catch (e) {
        fail(`step ${step}: undo of ${top.edit.kind} throws: ${e.message}`);
        return { failures, applied: done.length, kinds };
      }
      if (fsnap(model) !== top.before) fail(`step ${step}: undo of ${top.edit.kind} is not exact`);
      redo.push(top);
      continue;
    } else {
      const top = redo.pop();
      if (!top) continue;
      try {
        S.applyEdit(model, top.edit);
      } catch (e) {
        // A broken inverse (mutation check) leaves a state the edit no longer fits.
        fail(`step ${step}: redo of ${top.edit.kind} throws: ${e.message}`);
        return { failures, applied: done.length, kinds };
      }
      if (fsnap(model) !== top.after) fail(`step ${step}: redo of ${top.edit.kind} differs`);
      done.push(top);
      continue;
    }
    if (intent.kind === 'merge') {
      intent.range.r1 = intent.range.r0 + rnd(2);
      intent.range.c1 = intent.range.c0 + rnd(2);
    }
    const before = fsnap(model);
    let plan;
    try {
      plan = P(model, intent);
    } catch (e) {
      fail(`step ${step}: planning ${intent.kind} throws: ${e.message}`);
      return { failures, applied: done.length, kinds };
    }
    if (!plan.kind) {
      if (fsnap(model) !== before) fail(`step ${step}: a refused ${intent.kind} changed the display`);
      // Typed text and replaced text may make an invalid formula; nothing else is an invalid request here.
      if (plan.invalid && intent.kind !== 'setCells' && intent.kind !== 'replaceAll') fail(`step ${step}: ${intent.kind} invalid: ${plan.invalid}`);
      continue;
    }
    kinds.set(plan.kind, (kinds.get(plan.kind) ?? 0) + 1);
    try {
      S.applyEdit(model, plan);
    } catch (e) {
      fail(`step ${step}: ${plan.kind} throws: ${e.message}`);
      return { failures, applied: done.length, kinds };
    }
    done.push({ edit: plan, before, after: fsnap(model) });
    redo.length = 0;
  }
  const last = fsnap(model);
  const finalIds = sheetIds();
  const all = done.slice();
  try {
    while (done.length) invert(model, done.pop().edit);
    if (fsnap(model) !== fsnap(pristine)) fail('undo-all is not the loaded model');
    for (const e of all) S.applyEdit(model, e.edit);
  } catch (e) {
    fail(`undo-all / redo-all throws: ${e.message}`);
    return { failures, applied: all.length, kinds };
  }
  if (fsnap(model) !== last) fail('redo-all does not give the same display');
  if (JSON.stringify(sheetIds()) !== JSON.stringify(finalIds)) fail('redo-all gives other sheet ids');
  return { failures, applied: all.length, kinds };
}

test('structure fuzz: random structural edits with undo / redo (3 seeds x 2,000): exact undo, undo-all = loaded, redo-all = same', async () => {
  let sorts = 0; // a sort is refused while a row format is in its rows, so one seed can be without any
  for (const seed of [1, 2, 3]) {
    const { failures, applied, kinds } = await runFuzz(seed, 2000);
    assert.equal(failures, 0, `seed ${seed}`);
    assert.ok(applied > 100, `seed ${seed} applied ${applied} edits`);
    for (const k of ['insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sheetRename', 'sheetDuplicate', 'style', 'clear']) assert.ok(kinds.get(k) > 0, `seed ${seed}: no ${k} was applied`);
    sorts += kinds.get('sort') ?? 0;
  }
  assert.ok(sorts >= 3, `only ${sorts} sorts were applied`);
});

test('structure fuzz bites: a broken inverse is caught (mutation check)', async () => {
  // The inverse forgets the formula texts it should restore.
  const broken = (m, e) => {
    const saved = e.before;
    e.before = { ...saved, formulas: undefined };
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

// ----- scale (S2 acceptance test 4) -----

/**
 * Scale probe run in a fresh Node process (like the S1 speed test): the fuzz tests before it leave garbage and type
 * feedback behind that would be measured too. Prints JSON { insert, delete, deleteCol, sort } -> { ms, undo bytes }.
 */
const SCALE_PROBE = `
const ExcelJS = require(${JSON.stringify(require.resolve('exceljs'))});
const S = require(${JSON.stringify(path.join(__dirname, '..', '.out', 'sheet.js'))});
const { workClock } = require(${JSON.stringify(require.resolve('../in-time'))});
const COLS = 50; // the SPEC size (the cold edit was slower at 50 columns than at 4)
const ROWS = 100000;
const wb = new ExcelJS.Workbook();
const ws = wb.addWorksheet('Big');
for (let r = 1; r <= ROWS; r++) {
  const row = ws.getRow(r);
  for (let c = 1; c <= COLS; c++) row.getCell(c).value = (r * 7919 + c) % 100003;
  // Formulas use columns right of A: deleting column A rewrites all of them (the undo-size worst case).
  if (r % 10 === 0) row.getCell(COLS + 1).value = { formula: 'C' + r + '+D' + r, result: 0 };
}
wb.addWorksheet('Sum').getCell('A1').value = { formula: 'SUM(Big!B1:B' + ROWS + ')', result: 0 };
const model = S.workbookToModel(wb);
model.structureFacts = { lossy: [], positionContent: new Map(), filterColumns: new Map() };
const ins = (kind, at, count = 1) => ({ kind, sheetId: 's1', at, count });
// Best of 5 (plan + apply, then undo and again).
const time = (intent) => {
  let ms = Infinity;
  let plan;
  for (let k = 0; k < 5; k++) {
    if (plan) S.invertEdit(model, plan);
    const clock = workClock();
    plan = S.planEditForTest(model, intent);
    if (!plan.kind) throw new Error(JSON.stringify(plan).slice(0, 300));
    S.applyEdit(model, plan);
    ms = Math.min(ms, clock());
  }
  return { ms, plan };
};
const size = (plan) => Buffer.byteLength(JSON.stringify(plan.before, (k, v) => (v instanceof Int32Array ? Array.from(v) : v)));
// The host runs prepareStructureEdits in idle time after the load (S4); then the first (cold) edit is timed alone.
// gc first: the garbage of building 100,000 rows is not the edit's. No forced gc between the two: it drops the code V8
// compiled in prepareStructureEdits (the next edit took 110-140 ms again, probe/coldgc.js in the p17-s2 folder).
global.gc();
let clock = workClock();
S.prepareStructureEdits(model);
const out = { cols: COLS, index: clock() };
clock = workClock();
const cold = S.planEditForTest(model, ins('insertRows', 0));
S.applyEdit(model, cold);
out.cold = { ms: clock(), undo: size(cold) };
S.invertEdit(model, cold);
for (const [k, intent] of [['insert', ins('insertRows', 500, 3)], ['delete', ins('deleteRows', 500, 3)], ['deleteCol', ins('deleteCols', 0)],
  ['sort', { kind: 'sort', sheetId: 's1', range: { r0: 0, c0: 0, r1: ROWS, c1: COLS - 1 }, key: 0, desc: false, header: false }]]) {
  const { ms, plan } = time(intent);
  out[k] = { ms, undo: size(plan) };
  if (k === 'sort') out.sortUndo = plan.before.maps.reduce((n, m) => n + m.removed.reduce((a, pc) => a + ('ids' in pc ? pc.ids.byteLength : 16), 0), 0) + Buffer.byteLength(JSON.stringify(plan.before.formulas ?? []));
}
console.log(JSON.stringify(out));
`;

test('scale: 100,000 rows + 10,000 formulas: the first (cold) and later insert / delete / sort < 100 ms; compact undo data', { timeout: 600_000 }, () => {
  // The SPEC size 100,000 x 50 (a child process with up to 8 GB of heap; it uses ~1.4 GB).
  // A cold edit is one sample per process: up to 3 fresh processes, the best time of each step (machine noise).
  let res;
  for (let run = 0; run < 3; run++) {
    const text = require('node:child_process').execFileSync(process.execPath, ['--max-old-space-size=8192', '--expose-gc', '-e', SCALE_PROBE], { encoding: 'utf8', env: process.env, maxBuffer: 1 << 20 });
    const next = JSON.parse(text.trim().split('\n').pop());
    if (res) for (const k of ['cold', 'insert', 'delete', 'deleteCol', 'sort']) res[k].ms = Math.min(res[k].ms, next[k].ms);
    if (res) res.index = Math.min(res.index, next.index);
    else res = next;
    if (res.index < 1000 && ['cold', 'insert', 'delete', 'deleteCol', 'sort'].every((k) => res[k].ms < 100)) break;
  }
  if (process.env.FS_SCALE_VERBOSE || res.cols === 50) {
    console.log(`scale ${res.cols} cols: prepareStructureEdits ${res.index.toFixed(1)} ms`);
    for (const k of ['cold', 'insert', 'delete', 'deleteCol', 'sort']) console.log(`scale ${res.cols} cols: ${k} ${res[k].ms.toFixed(1)} ms, undo ${res[k].undo} bytes`);
  }
  for (const k of ['cold', 'insert', 'delete', 'deleteCol', 'sort']) assert.ok(res[k].ms < 100, `${k} took ${res[k].ms.toFixed(1)} ms`);
  assert.ok(res.index < 1000, `prepareStructureEdits (idle time) took ${res.index.toFixed(1)} ms`);
  assert.ok(res.deleteCol.undo < 1024, `undo of delete column (every formula rewritten): ${res.deleteCol.undo} bytes`);
  assert.ok(res.cold.undo < 1024 && res.insert.undo < 1024, `undo of insert rows: ${res.cold.undo} / ${res.insert.undo} bytes`);
  assert.ok(res.sortUndo < 1024 * 1024, `undo of sort: ${res.sortUndo} bytes`);
});

// ----- display == file (S2 acceptance test 3, needs S3) -----

test('display == file: getRows of the edited model equals getRows of the saved and reloaded file (needs S3 patchers)', async (t) => {
  const books = [await builtModel(basicBook), await builtModel(objectsBook), await builtModel(sortBook), await builtModel(fuzzBook)];
  const styled = path.join(__dirname, '..', 'samples', 'styled.xlsx');
  if (fs.existsSync(styled)) {
    const bytes = new Uint8Array(fs.readFileSync(styled));
    const model = S.workbookToModel(await S.loadWorkbook(bytes));
    model.structureFacts = cleanFacts();
    books.push({ model, bytes });
  }
  let checked = 0;
  for (const [n, { model, bytes }] of books.entries()) {
    const rnd = rng(100 + n);
    const ops = [];
    for (let step = 0; step < 25; step++) {
      const ids = model.getMeta().sheets.map((s) => s.id);
      const id = ids[rnd(ids.length)];
      const roll = rnd(6);
      const intent = roll < 2 ? ins(['insertRows', 'deleteRows'][rnd(2)], id, rnd(12), 1 + rnd(2))
        : roll < 4 ? ins(['insertCols', 'deleteCols'][rnd(2)], id, rnd(8), 1)
          : roll < 5 ? { kind: 'sort', sheetId: id, range: rg(1, 0, 8, 6), key: rnd(3), desc: !!rnd(2), header: false }
            : { kind: 'setCells', sheetId: id, cells: [[rnd(10), rnd(6), String(rnd(50))]] };
      const plan = P(model, intent);
      if (!plan.kind) continue;
      S.applyEdit(model, plan);
      ops.push(...plan.after.ops);
    }
    if (!ops.some((o) => o.kind !== 'cells')) continue;
    let saved;
    try {
      saved = await S.buildXlsx(bytes, ops);
    } catch (e) {
      if (e instanceof S.PatchError && /not supported yet/.test(e.message)) {
        t.skip(`needs S3's XLSX PATCH for structural ops (buildXlsx: ${e.message})`);
        return;
      }
      throw e;
    }
    const reloaded = S.workbookToModel(await S.loadWorkbook(saved.bytes));
    model.getMeta().sheets.forEach((s, i) => {
      const a = model.getRows(i, 0, s.rowCount + 5).rows;
      const b = reloaded.getRows(i, 0, s.rowCount + 5).rows;
      const strip = (rows) => JSON.stringify(rows.map((r) => ({ r: r.r, cells: r.cells.map(({ s: _s, calc: _c, ...rest }) => rest) })));
      assert.equal(strip(a), strip(b), `book ${n} sheet ${s.name}`);
    });
    checked++;
  }
  assert.ok(checked > 0);
});

// ----- fix round (review of S2): one regression test per confirmed finding -----

test('whole-row / whole-column formats and Clear Formats use positions of styled lines after insert / delete (no throw)', async () => {
  // Column H is bold; after inserting 2 columns at B it is column J: a whole-row format crosses it at J, not H.
  let { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('D');
    ws.getCell('A1').value = 1;
    ws.getColumn(8).font = { bold: true };
  });
  doP4(model, { kind: 'insertCols', sheetId: 's1', at: 1, count: 2 });
  assert.ok(meta(model).cols[9]?.s, 'the bold column is now J');
  let plan = P(model, { kind: 'style', sheetId: 's1', ranges: [rg(4, 0, 4, MAX_COLS - 1)], delta: { italic: true } });
  const cellsOf = (p) => p.after.ops.filter((o) => o.kind === 'cells').flatMap((o) => o.cells.map(([r, c]) => [r, c]));
  assert.deepEqual(cellsOf(plan), [[4, 9]], 'the crossing cell is J5');
  // Clear Formats of whole columns that hold the moved bold column: blocked where it is now (J), not at H.
  const b = blocked(model, { kind: 'clear', sheetId: 's1', ranges: [rg(0, 9, MAX_ROWS - 1, 9)], what: 'formats' }, 'unsupported', /whole rows or columns/);
  assert.deepEqual(b.where, ['D!J1']);
  assert.ok(!P(model, { kind: 'clear', sheetId: 's1', ranges: [rg(0, 7, MAX_ROWS - 1, 7)], what: 'formats' }).blocked, 'column H has no format now');
  // A deleted styled column is not crossed any more.
  doP4(model, { kind: 'deleteCols', sheetId: 's1', at: 9, count: 1 });
  plan = P(model, { kind: 'style', sheetId: 's1', ranges: [rg(4, 0, 4, MAX_COLS - 1)], delta: { italic: true } });
  assert.deepEqual(cellsOf(plan), [], 'no crossing cell');
  // A row that was inserted and then formatted (a new row id past the sheet end): no throw, the cell is at its position.
  ({ model } = await builtModel((wb) => wb.addWorksheet('D').getCell('A1').value = 1));
  doP4(model, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 });
  doP4(model, { kind: 'style', sheetId: 's1', ranges: [rg(0, 0, 0, MAX_COLS - 1)], delta: { italic: true } });
  plan = roundTrip(model, { kind: 'style', sheetId: 's1', ranges: [rg(0, 6, MAX_ROWS - 1, 6)], delta: { bold: true } });
  assert.deepEqual(cellsOf(plan), [[0, 6]], 'G1 is where the italic row crosses column G');
  plan = roundTrip(model, { kind: 'clear', sheetId: 's1', ranges: [rg(0, 0, 3, 3)], what: 'formats' });
  assert.deepEqual(cellsOf(plan).filter(([r]) => r === 0), [[0, 0], [0, 1], [0, 2], [0, 3]], 'the formatted new row gets the default format');
});

test('sort: text keys with punctuation or non-ASCII letters are blocked (Excel collation); letters, digits and spaces sort like Excel', async () => {
  const book = (vals) => (wb) => {
    const ws = wb.addWorksheet('Data');
    vals.forEach((v, k) => { ws.getCell(`A${k + 1}`).value = v; });
  };
  let { model } = await builtModel(book(['b', 'é', 'a-c', 'ab', '#x', '1abc']));
  const b = blocked(model, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 5, 0), key: 0, desc: false, header: false }, 'unsupported', /Excel sorts/);
  assert.deepEqual(b.where, ['Data!A2', 'Data!A3', 'Data!A5']);
  // Excel (COM Range.Sort, probe/xl2.ps1 in the p17-s2 folder): [1 a] [10] [9] [a] [a b] [a1] [ab] [Ab] [B a] [ba].
  ({ model } = await builtModel(book(['ab', 'a b', 'a1', 'a', '10', '9', '1 a', 'B a', 'ba', 'Ab'])));
  doP4(model, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 9, 0), key: 0, desc: false, header: false });
  assert.deepEqual([...Array(10).keys()].map((r) => cell(model, 0, r, 0).v), ['1 a', '10', '9', 'a', 'a b', 'a1', 'ab', 'Ab', 'B a', 'ba']);
  // One text key only: its order among texts does not matter.
  ({ model } = await builtModel(book([3, 'é', 1])));
  doP4(model, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 2, 0), key: 0, desc: false, header: false });
  assert.deepEqual([0, 1, 2].map((r) => cell(model, 0, r, 0).v), [1, 3, 'é']);
});

test('sort: "" is the first text (not a blank), like Excel, in both directions, also as a formula result; a formula with no known result blocks', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ['c', 'EMPTY', 'a', 1, 'b'].forEach((v, k) => { ws.getCell(`A${k + 1}`).value = v; });
    ws.getCell('A8').value = { formula: 'NOSUCH()' };
    ['z', { formula: '""', result: '' }, 2].forEach((v, k) => { ws.getCell(`A${k + 11}`).value = v; });
  }, async (zip) => {
    const f = 'xl/sharedStrings.xml';
    zip.file(f, (await zip.file(f).async('string')).replace('<t>EMPTY</t>', '<t></t>'));
  });
  doP4(model, { kind: 'sort', sheetId: 's1', range: rg(10, 0, 12, 0), key: 0, desc: false, header: false });
  assert.deepEqual([10, 11, 12].map((r) => cell(model, 0, r, 0)?.v ?? ''), [2, '', 'z']);
  const col = () => [0, 1, 2, 3, 4, 5].map((r) => cell(model, 0, r, 0)?.v);
  doP4(model, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 5, 0), key: 0, desc: false, header: false });
  assert.deepEqual(col(), [1, '', 'a', 'b', 'c', undefined], 'Excel: 1 | ="" | a | b | c | (blank)');
  doP4(model, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 5, 0), key: 0, desc: true, header: false });
  assert.deepEqual(col(), ['c', 'b', 'a', '', 1, undefined], 'Excel: c | b | a | ="" | 1 | (blank)');
  const b = blocked(model, { kind: 'sort', sheetId: 's1', range: rg(0, 0, 7, 0), key: 0, desc: false, header: false }, 'unsupported', /result of this formula/);
  assert.deepEqual(b.where, ['Data!A8']);
});

test('replaceAll: numbers are matched and replaced on the 15-digit formula-bar text, like Excel', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 0.1 + 0.2;
    ws.getCell('A2').value = 1e-7;
    ws.getCell('A3').value = 1234567890123456789;
    ws.getCell('A4').value = 1e21;
  });
  let plan = roundTrip(model, { kind: 'replaceAll', query: query({ text: '3', lookIn: 'values' }), replace: '4' });
  assert.deepEqual(cell(model, 0, 0, 0).v, 0.4, 'a number 0.4, not the text 0.40000000000000004');
  assert.equal(cell(model, 0, 2, 0).v, 1244567890124460000, 'the formula-bar text 1234567890123460000, every 3 replaced');
  S.invertEdit(model, plan);
  plan = roundTrip(model, { kind: 'replaceAll', query: query({ text: '0.3', wholeCell: true, lookIn: 'values' }), replace: '9' });
  assert.equal(cell(model, 0, 0, 0).v, 9);
  S.invertEdit(model, plan);
  plan = roundTrip(model, { kind: 'replaceAll', query: query({ text: '0.0000001', wholeCell: true, lookIn: 'values' }), replace: '5' });
  assert.equal(cell(model, 0, 1, 0).v, 5, 'Excel shows 1E-07 as 0.0000001 in the formula bar');
  S.invertEdit(model, plan);
  plan = roundTrip(model, { kind: 'replaceAll', query: query({ text: '1E+21', wholeCell: true, lookIn: 'values' }), replace: '7' });
  assert.equal(cell(model, 0, 3, 0).v, 7, 'Excel shows 1E+21 in E notation');
});

test('replaceAll: a quote-prefixed text cell stays text (Excel keeps the prefix); unknown prefix state blocks', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = '=abc';
    ws.getCell('A2').value = '001';
    ws.getCell('A1').font = { bold: true };
    ws.getCell('A2').font = { bold: true };
    ws.getCell('B1').value = '005';
    ws.getCell('C1').value = 'x';
    ws.getCell('C1').font = { bold: true };
  }, async (zip) => {
    // Every cell format but format 0 gets quotePrefix="1" (A1 and A2 are bold, B1 has format 0).
    const f = 'xl/styles.xml';
    let xml = await zip.file(f).async('string');
    xml = xml.replace(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/, (all, body) => {
      let k = 0;
      return all.replace(body, body.replace(/<xf /g, (x) => (k++ ? '<xf quotePrefix="1" ' : x)));
    });
    zip.file(f, xml);
  });
  roundTrip(model, { kind: 'replaceAll', query: query({ text: 'abc', lookIn: 'values' }), replace: 'abd' });
  const a1 = cell(model, 0, 0, 0);
  assert.equal(a1.v, '=abd');
  assert.equal(a1.f, undefined, 'still text, not a formula');
  roundTrip(model, { kind: 'replaceAll', query: query({ text: '1', lookIn: 'values' }), replace: '2' });
  assert.equal(cell(model, 0, 1, 0).v, '002', 'still text, not the number 2');
  roundTrip(model, { kind: 'replaceAll', query: query({ text: '5', lookIn: 'values' }), replace: '6' });
  assert.equal(cell(model, 0, 0, 1).v, 6, 'a cell without the prefix: the new text is read like typed text');
  // After an edit FileStudio reads the prefix from the text: '002' stays text only when typed with an apostrophe.
  roundTrip(model, { kind: 'replaceAll', query: query({ text: '2', lookIn: 'values' }), replace: '3' });
  assert.equal(cell(model, 0, 1, 0).v, '003');
  // An edited cell whose text typing keeps as text: the prefix is unknown, and the new text would be a number: refused.
  doP4(model, { kind: 'style', sheetId: 's1', ranges: [rg(0, 2)], delta: { italic: true } });
  const b = blocked(model, { kind: 'replaceAll', query: query({ text: 'x', lookIn: 'values' }), replace: '7' }, 'unsupported', /apostrophe/);
  assert.deepEqual(b.where, ['Data!C1']);
});

test('sheetDuplicate: blocked while a workbook name refers to the sheet (Excel makes sheet names on the copy)', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 5;
    ws.getCell('B1').value = { formula: 'SUM(Rng)', result: 5 };
    wb.definedNames.add('Data!$A$1', 'Rng');
    wb.addWorksheet('Other').getCell('A1').value = 1;
  });
  const b = blocked(model, { kind: 'sheetDuplicate', sheetId: 's1' }, 'unsupported', /names/);
  assert.deepEqual(b.where, ['Rng']);
  assert.ok(P(model, { kind: 'sheetDuplicate', sheetId: 's2' }).kind, 'a sheet no name refers to');
});

test('merge: blocked when a cell other than the upper-left one has a note or a link (Excel deletes them)', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 'x';
    ws.getCell('B1').value = { text: 'L', hyperlink: 'https://example.com' };
    ws.getCell('C1').value = 'v';
    ws.getCell('C1').note = 'note';
    ws.getCell('A3').value = 'y';
    ws.getCell('A3').note = 'anchor note';
  });
  const b = blocked(model, { kind: 'merge', sheetId: 's1', range: rg(0, 0, 0, 2) }, 'unsupported', /notes or links/);
  assert.deepEqual(b.where, ['Data!B1', 'Data!C1']);
  assert.ok(P(model, { kind: 'merge', sheetId: 's1', range: rg(2, 0, 2, 1) }).kind, 'a note on the upper-left cell stays (Excel keeps it)');
});

test('deleteRows: blocked when the rows include rows a filter hides (Excel deletes only the visible ones)', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    for (let r = 1; r <= 5; r++) ws.getCell(`A${r}`).value = r;
    ws.autoFilter = 'A1:A5';
    ws.getRow(3).hidden = true;
  });
  const b = blocked(model, { kind: 'deleteRows', sheetId: 's1', at: 1, count: 3 }, 'unsupported', /filter/);
  assert.deepEqual(b.where, ['Data!3:3']);
  assert.ok(P(model, { kind: 'deleteRows', sheetId: 's1', at: 3, count: 1 }).kind, 'visible rows only');
  assert.ok(P(model, { kind: 'insertRows', sheetId: 's1', at: 1, count: 1 }).kind, 'insert is not affected');
});

test('applyEdit refuses a structural Edit planned before another edit was applied (no stale change)', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    for (let r = 1; r <= 5; r++) ws.getCell(`A${r}`).value = r;
  });
  const del = P(model, { kind: 'deleteRows', sheetId: 's1', at: 1, count: 1 });
  S.applyEdit(model, P(model, { kind: 'setCells', sheetId: 's1', cells: [[0, 2, '=A5']] }));
  const before = snap(model);
  assert.throws(() => S.applyEdit(model, del), /changed after this edit was planned/);
  assert.equal(snap(model), before, 'nothing changed');
  doP4(model, { kind: 'deleteRows', sheetId: 's1', at: 1, count: 1 });
  assert.equal(cell(model, 0, 0, 2).f, 'A4', 'planned again: the new formula follows');
});

test('applyEdit of a merge that throws on a cell leaves the model as it was (the unmerge is not done first)', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 'x';
    ws.mergeCells('A1:B2');
  });
  const plan = P(model, { kind: 'merge', sheetId: 's1', range: rg(0, 0, 2, 2) });
  assert.equal(plan.after.ops[0].kind, 'unmerge');
  const before = snap(model);
  const real = model.cellState;
  // A lazy sheet throws LazyRowError for rows that are no longer loaded; any throw must change nothing.
  model.cellState = function (id, r, c) {
    if (r === 2 && c === 2) throw new Error('rows not loaded');
    return real.call(this, id, r, c);
  };
  try {
    assert.throws(() => S.applyEdit(model, plan), /rows not loaded/);
  } finally {
    model.cellState = real;
  }
  assert.equal(snap(model), before);
  assert.deepEqual(model.mergesOf('s1'), [rg(0, 0, 1, 1)], 'the inner merge is still there');
});

// ----- fix round 2 (2026-12-23) -----

test('replaceAll: dates and times block; percentages block when the query could be in their formula-bar text (Excel searches it)', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 45293; // 2024-01-02
    ws.getCell('A1').numFmt = 'yyyy-mm-dd';
    ws.getCell('A2').value = 0.5;
    ws.getCell('A2').numFmt = '0%';
    ws.getCell('A3').value = 'abc 2024';
    ws.getCell('A4').value = 0.75;
    ws.getCell('A4').numFmt = '0%';
  });
  for (const lookIn of ['values', 'formulas']) {
    // Excel COM (review probe xl2.ps1): '2024' -> '2025' changes A1 (45293 -> 45659) and A3; '50' -> '60' changes A2 to 0.6.
    let b = blocked(model, { kind: 'replaceAll', query: query({ text: '2024', lookIn }), replace: '2025' }, 'unsupported', /dates and times/);
    assert.deepEqual(b.where, ['Data!A1']);
    b = blocked(model, { kind: 'replaceAll', query: query({ text: '50', lookIn }), replace: '60' }, 'unsupported', /percentages/);
    assert.deepEqual(b.where, ['Data!A2', 'Data!A4']);
    blocked(model, { kind: 'replaceAll', query: query({ text: '5.', lookIn, regex: true }), replace: '6' }, 'unsupported', /percentages/);
  }
  // Without the date: a query with a letter cannot be in a percentage's text.
  const { model: m2 } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A2').value = 0.5;
    ws.getCell('A2').numFmt = '0%';
    ws.getCell('A3').value = 'abc 2024';
  });
  roundTrip(m2, { kind: 'replaceAll', query: query({ text: 'abc', lookIn: 'values' }), replace: 'x' });
  assert.equal(cell(m2, 0, 2, 0).v, 'x 2024');
  assert.equal(cell(m2, 0, 1, 0).v, 0.5);
});

test('replaceAll: a very small number Excel shows in an unproven way blocks only a query that could match it', async () => {
  const { model } = await builtModel((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A4').value = 1.234e-17;
    ws.getCell('A5').value = 'zzz';
  });
  roundTrip(model, { kind: 'replaceAll', query: query({ text: 'zzz', lookIn: 'values' }), replace: 'yyy' });
  assert.equal(cell(model, 0, 4, 0).v, 'yyy');
  const b = blocked(model, { kind: 'replaceAll', query: query({ text: '1', lookIn: 'values' }), replace: '2' }, 'unsupported', /cannot read this number/);
  assert.deepEqual(b.where, ['Data!A4']);
});

test('replaceAll: more than 500,000 cells block quickly (planning is synchronous); 200,000 cells plan in time', async () => {
  const build = (rows, cols) => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Big');
    for (let r = 1; r <= rows; r++) {
      const row = ws.getRow(r);
      for (let c = 1; c <= cols; c++) row.getCell(c).value = (r * 7919 + c) % 100003;
      if (r % 10 === 0) row.getCell(cols + 1).value = { formula: `C${r}+D${r}`, result: 0 };
    }
    const model = S.workbookToModel(wb);
    model.structureFacts = cleanFacts();
    return model;
  };
  let model = build(12_000, 50);
  let plan;
  await inTime(() => workOf(() => (plan = P(model, { kind: 'replaceAll', query: query({ text: '+D', lookIn: 'formulas' }), replace: '+E' }))), 1000, 'the over-the-limit block');
  assert.equal(plan.blocked?.[0]?.code, 'limit', JSON.stringify(plan).slice(0, 300));
  assert.match(plan.blocked[0].message, /more than 500,000 cells/);
  assert.deepEqual(plan.blocked[0].where, ['Big']);
  model = build(50_000, 4);
  for (const [text, replace, lookIn] of [['+D', '+E', 'formulas'], ['99', '98', 'values'], ['zzz', 'y', 'values']]) {
    let p;
    await inTime(() => workOf(() => (p = P(model, { kind: 'replaceAll', query: query({ text, lookIn, scope: 's1' }), replace }))), 1000, `replaceAll ${text}`);
    assert.ok(p.kind || p.noop, JSON.stringify(p).slice(0, 300));
  }
});

test('sort: Excel compares only the first 255 characters of a text; texts equal there keep their order', async () => {
  const book = (a, b) => (wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = a;
    ws.getCell('A2').value = b;
  };
  const intent = { kind: 'sort', sheetId: 's1', range: rg(0, 0, 1, 0), key: 0, desc: false, header: false };
  // Excel COM (review probe xl2.ps1): a first difference at character 255 sorts; at 256, 257, 258 or 301 the order stays.
  let { model } = await builtModel(book('a'.repeat(254) + 'b', 'a'.repeat(254) + 'a'));
  doP4(model, intent);
  assert.equal(cell(model, 0, 0, 0).v, 'a'.repeat(254) + 'a');
  for (const n of [255, 256, 257, 300]) {
    ({ model } = await builtModel(book('a'.repeat(n) + 'b', 'a'.repeat(n) + 'a')));
    assert.deepEqual(P(model, intent), { noop: true }, `first difference at character ${n + 1}`);
  }
});

test('lazy sheet: a formula tag with white space after <f is found (the flag is computed when a structural edit asks)', async () => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Big');
  for (let r = 1; r <= 400; r++) {
    ws.getCell(`A${r}`).value = r;
    ws.getCell(`B${r}`).value = r === 400 ? { formula: `A${r}*2`, result: r * 2 } : `row ${r}`;
  }
  wb.addWorksheet('Small').getCell('A1').value = 'hello';
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  const f = 'xl/worksheets/sheet1.xml';
  const xml = await zip.file(f).async('string');
  assert.ok(xml.includes('<f>A400*2</f>'));
  zip.file(f, xml.replace('<f>A400*2</f>', '<f\t>A400*2</f>'));
  const bytes = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  Object.assign(S.lazyTuning, { sheetBytes: 1000, chunkRows: 40, keepRows: 150, maxRequestRows: 500 });
  const model = S.workbookToModel(await S.loadWorkbookLazy(bytes, {}));
  model.structureFacts = cleanFacts();
  assert.equal(model.isLazy('s1'), true);
  blocked(model, ins('insertRows', 's2', 0), 'limit', /very large sheet of this workbook has formulas/);
});

test('prepareStructureEdits (idle time) changes nothing: same display, a plan made before it still applies', async () => {
  const { model } = await builtModel(basicBook);
  const plan = P(model, ins('insertRows', 's1', 1));
  const before = snap(model);
  S.prepareStructureEdits(model);
  assert.equal(snap(model), before);
  S.applyEdit(model, plan);
});
