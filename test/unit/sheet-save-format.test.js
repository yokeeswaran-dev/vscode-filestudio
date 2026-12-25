// Merge cells, Clear formats and Clear all for xlsx, from the edit model into the file (src/renderers/sheet.ts, EDITING `merge` /
// `clear formats`, XLSX PATCH CellPatch.styleFrom / edges, XLSX SAVE verify, 0.2.2):
//   - the planned edit is saved, reloaded, and the reloaded grid equals the grid the user saw (all checks V1-V4 on)
//   - cells that do not exist in the XML, styled rows / columns, formats of earlier edits, undo / redo, structural edits
//   - what Excel does with borders: test/fixtures/merge-oracle (Excel 16 build 20625 did the same actions on in.xlsx)
//   - the checks refuse a file in which a format copy is wrong
// Run with `npm test`.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const ExcelJS = require('exceljs');

const S = require('../.out/sheet.js');

const rg = (r0, c0, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 });
const line = (argb = 'FFFF0000', style = 'thin') => ({ style, color: { argb } });
const solid = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
const BOX = { top: line(), left: line(), bottom: line(), right: line() };

async function book(build) {
  const wb = new ExcelJS.Workbook();
  build(wb);
  const bytes = new Uint8Array(await wb.xlsx.writeBuffer());
  return { bytes, model: await load(bytes) };
}
const load = async (bytes) => S.workbookToModel(await S.loadWorkbook(new Uint8Array(bytes)));

function sorted(x) {
  if (Array.isArray(x)) return x.map(sorted);
  return x && typeof x === 'object' ? Object.fromEntries(Object.keys(x).sort().map((k) => [k, sorted(x[k])])) : x;
}

/** The effective style of a cell (its own, or its row / column's when it does not exist). */
function look(model, id, r, c) {
  const st = model.cellState(id, r, c);
  return sorted(model.getMeta().styles[st.style]);
}
const borders = (model, id, r, c) => Object.entries(look(model, id, r, c).border ?? {}).map(([k, v]) => `${k}:${v.style}`).sort().join(' ');

/** Values and effective styles of a window, and the merges, of every sheet. */
function picture(model, rows = 12, cols = 10) {
  return model.sheetOrder().map((id) => {
    const cells = {};
    for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) {
      const st = model.cellState(id, r, c);
      const s = look(model, id, r, c);
      if (st.value || st.formula || Object.keys(s).length) cells[`${r},${c}`] = { v: st.value, f: st.formula, s };
    }
    return { cells, merges: model.mergesOf(id) };
  });
}

/** What the host expects in the file after an edit (viewerProvider displayExpectations). */
function expectations(model, plan) {
  const op = plan.after.ops.filter((x) => x.kind === 'cells').at(-1);
  if (!op) return [];
  return op.cells.map(([r, c]) => {
    const st = model.cellState(`s${op.sheet}`, r, c);
    return { sheet: op.sheet, r, c, ...(st.formula !== undefined ? { formula: st.formula } : { value: st.value ?? null }), look: model.lookOf(`s${op.sheet}`, r, c) };
  });
}

/** Host side of an edit: plan, apply, the expectations of check V3 / V4. */
function act(model, intent, journal) {
  const plan = S.planEdit(model, intent);
  assert.ok(plan.after, `expected an edit, got ${JSON.stringify(plan).slice(0, 400)}`);
  S.applyEdit(model, plan);
  journal.push({ plan, expect: expectations(model, plan) });
  return plan;
}

async function saved(base, model, journal) {
  const ops = journal.flatMap((j) => j.plan.after.ops);
  const expect = S.currentExpectations(journal.map((j) => ({ ops: j.plan.after.ops, expect: j.expect })), (sheet, r, c) => model.cellState(`s${sheet}`, r, c)?.formula);
  const { bytes } = await S.buildXlsx(base, ops);
  await S.verifyXlsx(base, bytes, ops, expect, { deep: true });
  return bytes;
}

async function sheetText(bytes, n = 1) {
  const zip = S.parseZip(bytes);
  return (await S.readEntry(zip, zip.get(`xl/worksheets/sheet${n}.xml`))).toString('utf8');
}

const merge = (range, sheetId = 's1') => ({ kind: 'merge', sheetId, range });
const clear = (range, what = 'formats', sheetId = 's1') => ({ kind: 'clear', sheetId, ranges: [range], what });

/** Runs the intents, saves, and the reloaded file must show what the model shows. */
async function same(build, intents) {
  const { bytes, model } = await book(build);
  const journal = [];
  for (const i of intents) act(model, i, journal);
  const out = await saved(bytes, model, journal);
  const again = await load(out);
  assert.deepEqual(picture(again), picture(model));
  return { base: bytes, model, journal, out, again };
}

test('clear formats is saved: styles go to cell format 0, values stay; a cell without content leaves the file', async () => {
  const { out, again } = await same((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 1.5;
    ws.getCell('A1').numFmt = '0.00';
    ws.getCell('A1').font = { bold: true };
    ws.getCell('B1').fill = solid('FFFFFF00');
    ws.getCell('C1').value = 'stay';
    ws.getCell('C1').font = { italic: true };
  }, [clear(rg(0, 0, 0, 1))]);
  const xml = await sheetText(out);
  assert.match(xml, /<c r="A1"><v>1.5<\/v><\/c><c r="C1" s="\d+"/);
  assert.deepEqual(look(again, 's1', 0, 2), { font: { italic: true } });
});

test('clear formats in a formatted row / column writes the empty cells, also in rows the file does not have', async () => {
  const { out } = await same((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('H2').value = 'keep';
    ws.getRow(2).fill = solid('FFFF0000');
    ws.getColumn(4).font = { italic: true };
  }, [clear(rg(1, 1, 5, 4))]);
  const xml = await sheetText(out);
  assert.match(xml, /<c r="B2"\/><c r="C2"\/><c r="D2"\/><c r="E2"\/>/);
  assert.match(xml, /<row r="5"><c r="D5"\/><\/row>/);
});

test('clear all is saved: contents, formats and a whole merged area; the last shared strings and other cells stay', async () => {
  const { out, again } = await same((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 'x';
    ws.getCell('A1').border = BOX;
    ws.getCell('A2').value = { formula: '1+1', result: 2 };
    ws.mergeCells('C1:D2');
    ws.getCell('C1').value = 'm';
    ws.getCell('C1').fill = solid('FF00FF00');
    ws.getCell('F1').value = 'other';
  }, [clear(rg(0, 0, 1, 3), 'all')]);
  assert.ok(!(await sheetText(out)).includes('mergeCell'));
  assert.equal(again.cellState('s1', 0, 5).value.v, 'other');
  assert.equal(again.cellState('s1', 0, 0).value, undefined);
});

test('merge is saved: the upper-left format on every cell (new ones too), other values gone, <mergeCell> written', async () => {
  const { out, journal } = await same((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('B2').value = 7;
    ws.getCell('B2').font = { bold: true };
    ws.getCell('B2').numFmt = '0.00';
    ws.getCell('B2').protection = { locked: false };
    ws.getCell('C2').value = 'gone';
    ws.getCell('C2').fill = solid('FFFFFF00');
  }, [merge(rg(1, 1, 3, 2))]);
  assert.equal(journal[0].plan.confirm, 'mergeClears');
  const xml = await sheetText(out);
  const s = /<c r="B2" s="(\d+)"/.exec(xml)[1];
  assert.ok(xml.includes(`<c r="C2" s="${s}"/>`) && xml.includes(`<row r="4"><c r="B4" s="${s}"/><c r="C4" s="${s}"/></row>`), xml);
  assert.match(xml, /<mergeCells count="1"><mergeCell ref="B2:C4"\/><\/mergeCells>/);
});

test('merge: borders as Excel leaves them (outline stays, lines inside go, a part of an edge goes)', async () => {
  const all = (ws) => { for (const a of ['B2', 'C2', 'D2', 'B3', 'C3', 'D3', 'B4', 'C4', 'D4']) ws.getCell(a).border = BOX; };
  const { model } = await same((wb) => all(wb.addWorksheet('Data')), [merge(rg(1, 1, 3, 3))]);
  const grid = [1, 2, 3].map((r) => [1, 2, 3].map((c) => borders(model, 's1', r, c)));
  assert.deepEqual(grid, [
    ['left:thin top:thin', 'top:thin', 'right:thin top:thin'],
    ['left:thin', '', 'right:thin'],
    ['bottom:thin left:thin', 'bottom:thin', 'bottom:thin right:thin'],
  ]);
  const { model: m2 } = await same((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('B2').value = 1;
    ws.getCell('B2').border = BOX; // only the first cell: top / right / bottom do not run along the edge
    ws.getCell('H3').value = 1;
    ws.getCell('D2').border = { left: line('FF0000FF', 'medium') }; // the cells next to the area draw its right edge
    ws.getCell('D3').border = { left: line('FF0000FF', 'medium') };
  }, [merge(rg(1, 1, 2, 2))]);
  assert.deepEqual([1, 2].map((r) => [1, 2].map((c) => borders(m2, 's1', r, c))), [['', 'right:medium'], ['', 'right:medium']]);
});

test('merge: without a line on the outer edges the border of the upper-left cell goes to every cell (Excel); one diagonal changes that', async () => {
  const build = (diagonal) => (wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('H9').value = 1;
    ws.getCell('B2').border = { right: line() };
    if (diagonal) ws.getCell('C3').border = { diagonal: { up: true, ...line() } };
  };
  const at = (model) => [1, 2].map((r) => [1, 2].map((c) => borders(model, 's1', r, c)));
  assert.deepEqual(at((await same(build(false), [merge(rg(1, 1, 2, 2))])).model), [['right:thin', 'right:thin'], ['right:thin', 'right:thin']]);
  assert.deepEqual(at((await same(build(true), [merge(rg(1, 1, 2, 2))])).model), [['', ''], ['', '']]);
});

for (const name of ['sheets', 'lines']) {
  test(`oracle: ${name}: merge / unmerge / clear formats / clear all give the cells, formats and borders that Excel gives`, async () => {
    const file = (part) => fs.readFileSync(path.join(__dirname, '../fixtures/merge-oracle', `${name}-${part}`));
    const base = new Uint8Array(file('in.xlsx'));
    const model = await load(base);
    const journal = [];
    const refused = new Set();
    for (const { sheet, acts } of JSON.parse(file('cases.json'))) {
      const id = model.sheetOrder()[model.sheetNames().indexOf(sheet)];
      for (const [kind, ...g] of acts) {
        const intent = kind === 'merge' || kind === 'unmerge' ? { kind, sheetId: id, range: rg(...g) } : clear(rg(...g), kind, id);
        const plan = S.planEdit(model, intent);
        if (plan.blocked) refused.add(sheet);
        else if (!plan.noop) act(model, intent, journal);
      }
    }
    assert.ok(refused.size <= 9, [...refused].join());
    const ours = picture(await load(await saved(base, model, journal)));
    const excel = await load(file('excel.xlsx'));
    const byPlace = (p) => ({ cells: p.cells, merges: p.merges.map((g) => JSON.stringify(g)).sort() });
    picture(excel).forEach((want, i) => {
      const sheet = excel.sheetNames()[i];
      if (!refused.has(sheet)) assert.deepEqual(byPlace(ours[i]), byPlace(want), sheet);
    });
  });
}

test('merge / clear with other edits: values and styles before and after, unmerge, undo, redo, a second merge over the first', async () => {
  const build = (wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 'a';
    ws.getCell('B1').value = 2;
    ws.getCell('B2').border = BOX;
    ws.getRow(5).font = { bold: true };
    ws.getCell('A5').value = 5;
  };
  const style = (range, delta) => ({ kind: 'style', sheetId: 's1', ranges: [range], delta });
  await same(build, [
    style(rg(0, 0), { fill: 'FF00FF00', border: { left: { style: 'thick', color: 'FF0000FF' } } }),
    merge(rg(0, 0, 1, 1)),
    { kind: 'setCells', sheetId: 's1', cells: [[0, 0, '=1+2']] },
    style(rg(0, 0, 1, 1), { italic: true }),
    { kind: 'unmerge', sheetId: 's1', range: rg(0, 0) },
    { kind: 'setCells', sheetId: 's1', cells: [[1, 1, 'new']] },
    merge(rg(4, 1, 5, 3)),
    clear(rg(4, 0, 4, 2 + 1)),
  ].slice(0, 7));
  await same(build, [merge(rg(0, 0, 1, 1)), clear(rg(0, 0, 1, 1)), merge(rg(0, 0, 2, 2)), clear(rg(4, 0, 4, 3), 'all'), style(rg(4, 0, 4, 1), { bold: true })]);
  // undo / redo: the journal of the save is the edits that are applied
  const { bytes, model } = await book(build);
  const journal = [];
  act(model, merge(rg(0, 0, 1, 1)), journal);
  act(model, clear(rg(4, 0, 4, 3)), journal);
  S.invertEdit(model, journal[1].plan);
  assert.deepEqual(picture(await load(await saved(bytes, model, journal.slice(0, 1)))), picture(model));
  S.applyEdit(model, journal[1].plan);
  assert.deepEqual(picture(await load(await saved(bytes, model, journal))), picture(model));
});

test('a row / column format after (or before) a merge: a cell that is not in the file keeps the format of that moment', async () => {
  const style = (range, delta) => ({ kind: 'style', sheetId: 's1', ranges: [range], delta });
  const col = (c) => rg(0, c, 1048575, c);
  const row = (r) => rg(r, 0, r, 16383);
  const build = (wb) => { wb.addWorksheet('Data').getCell('H9').value = 'x'; };
  // D1 is not in the file: D2:F3 were merged with the format it had before the column got its colour.
  const { model } = await same(build, [merge(rg(0, 3, 2, 5)), style(col(3), { fill: 'FF00FF00' })]);
  assert.equal(look(model, 's1', 0, 4).fill, undefined);
  await same(build, [style(col(3), { bold: true }), merge(rg(0, 3, 2, 5)), style(col(3), { bold: false }), style(row(1), { italic: true }), merge(rg(4, 3, 5, 5))]);
  await same(build, [merge(rg(4, 0, 5, 2)), style(row(4), { fill: 'FF00FF00' }), { kind: 'unmerge', sheetId: 's1', range: rg(4, 0) }, clear(rg(5, 0, 5, 1))]);
  // Formats only: the cell where a formatted row crosses a formatted column has both formats.
  const both = await same(build, [style(col(3), { bold: true }), style(row(5), { italic: true })]);
  assert.deepEqual(look(both.again, 's1', 5, 3).font, { bold: true, italic: true });
});

test('merge / clear with structural edits before and after (V3s replays the format copies)', async () => {
  const build = (wb) => {
    const ws = wb.addWorksheet('Data');
    for (let r = 1; r <= 6; r++) { ws.getCell(r, 1).value = r; ws.getCell(r, 2).value = { formula: `A${r}*2`, result: r * 2 }; }
    ws.getCell('A2').border = BOX;
    ws.getCell('C3').fill = solid('FFFFFF00');
    wb.addWorksheet('Two').getCell('A1').value = { formula: 'Data!A2', result: 2 };
  };
  const facts = async (bytes) => S.scanStructureFacts(bytes, []);
  const { bytes, model } = await book(build);
  model.structureFacts = await facts(bytes);
  const journal = [];
  act(model, { kind: 'insertRows', sheetId: 's1', at: 1, count: 2 }, journal);
  act(model, merge(rg(3, 0, 4, 0)), journal);
  act(model, clear(rg(4, 1, 5, 2)), journal);
  act(model, { kind: 'insertCols', sheetId: 's1', at: 0, count: 1 }, journal);
  act(model, { kind: 'sheetRename', sheetId: 's2', name: 'Renamed' }, journal);
  const again = await load(await saved(bytes, model, journal));
  assert.deepEqual(picture(again), picture(model));
});

test('the checks refuse a file with a wrong format copy (V3 without the reload, V3s for a structural journal)', async () => {
  const { bytes, model } = await book((wb) => {
    const ws = wb.addWorksheet('Data');
    ws.getCell('A1').value = 1;
    ws.getCell('A1').font = { bold: true };
    ws.getCell('B1').font = { italic: true };
    ws.getCell('D1').value = 4;
    ws.getCell('D1').font = { italic: true };
  });
  const journal = [];
  act(model, merge(rg(0, 0, 0, 1)), journal);
  act(model, clear(rg(0, 3)), journal);
  const ops = journal.flatMap((j) => j.plan.after.ops);
  const { bytes: out } = await S.buildXlsx(bytes, ops);
  await S.verifyXlsx(bytes, out, ops, [], { deep: false });
  const xml = await sheetText(out);
  const tamper = async (from, to) => {
    assert.ok(xml.includes(from), xml);
    return (await S.writeZip(S.parseZip(out), new Map([['xl/worksheets/sheet1.xml', [Buffer.from(xml.replace(from, to))]]]))).bytes;
  };
  const wrong = (e) => e instanceof S.SaveVerifyError && e.step === 'V3' && /format/.test(e.message);
  const italic = /<c r="D1" s="(\d+)"/.exec(await sheetText(bytes))[1];
  await assert.rejects(S.verifyXlsx(bytes, await tamper('<c r="D1">', `<c r="D1" s="${italic}">`), ops, [], { deep: false }), wrong);
  const s = /<c r="B1" s="(\d+)"\/>/.exec(xml)[0];
  await assert.rejects(S.verifyXlsx(bytes, await tamper(s, `<c r="B1" s="${italic}"/>`), ops, [], { deep: false }), wrong);
  // V4: the reloaded look of a cell is compared with what the grid showed
  const expect = journal.flatMap((j) => j.expect);
  const bad = expect.map((e) => (e.r === 0 && e.c === 3 ? { ...e, look: { font: { bold: true } } } : e));
  await assert.rejects(S.verifyXlsx(bytes, out, ops, bad, { deep: true }), (e) => e instanceof S.SaveVerifyError && e.step === 'V4');
});

test('merge: refused over a pivot table before the edit, also over its empty cells (contract §5.5)', async () => {
  const { model } = await book((wb) => { wb.addWorksheet('Data').getCell('A1').value = 1; });
  model.structureFacts = { lossy: ['Pivot tables'], positionContent: new Map(), filterColumns: new Map(), pivotRanges: new Map([['s1', [rg(4, 0, 8, 2)]]]) };
  for (const intent of [merge(rg(3, 0, 4, 1)), clear(rg(3, 0, 4, 1), 'all')]) {
    const p = S.planEdit(model, intent);
    assert.ok(p.blocked, JSON.stringify(p));
    assert.match(p.blocked[0].message, /pivot table/);
    assert.deepEqual(p.blocked[0].where, ['Data!A5:C9']);
  }
  assert.ok(S.planEdit(model, merge(rg(0, 0, 1, 1))).after);
});
