// Fill handle, Ctrl+D and Ctrl+R (src/renderers/sheet.ts, EDITING `fill`, 0.2.5):
//   - fillSeries gives what Excel's AutoFill gives (test/fixtures/fill-oracle.json, recorded from Excel 16)
//   - planFill: formulas, formats, blocks (merge, array, protected, filter, reference off the sheet), shared formulas, undo / redo
//   - the filled file is saved, checked (V1-V4) and reloaded; csvFillCells
// Run with `npm test`.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const ExcelJS = require('exceljs');

const S = require('../.out/sheet.js');

const rg = (r0, c0, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 });
const fill = (from, to, mode = 'auto') => ({ kind: 'fill', sheetId: 's1', from, to, mode });
const load = async (bytes) => S.workbookToModel(await S.loadWorkbook(new Uint8Array(bytes)));

async function book(build) {
  const wb = new ExcelJS.Workbook();
  build(wb.addWorksheet('Data'), wb);
  const bytes = new Uint8Array(await wb.xlsx.writeBuffer());
  return { bytes, model: await load(bytes) };
}

const at = (model, r, c) => {
  const st = model.cellState('s1', r, c);
  return st.formula !== undefined ? `=${st.formula}` : st.value?.v;
};
const column = (model, c, r0, r1) => Array.from({ length: r1 - r0 + 1 }, (_, k) => at(model, r0 + k, c));

function act(model, intent) {
  const plan = S.planEdit(model, intent);
  assert.ok(plan.after, `expected an edit, got ${JSON.stringify(plan).slice(0, 400)}`);
  S.applyEdit(model, plan);
  return plan;
}

function blocked(model, intent, message) {
  const plan = S.planEdit(model, intent);
  assert.ok(plan.blocked, `expected a block, got ${JSON.stringify(plan).slice(0, 300)}`);
  assert.match(plan.blocked.map((b) => b.message).join(' '), message);
}

async function saved(base, model, plans) {
  const ops = plans.flatMap((p) => p.after.ops);
  const expect = plans.at(-1).after.ops.at(-1).cells.map(([r, c]) => {
    const st = model.cellState('s1', r, c);
    return { sheet: 1, r, c, ...(st.formula !== undefined ? { formula: st.formula } : { value: st.value ?? null }), look: model.lookOf('s1', r, c) };
  });
  const { bytes } = await S.buildXlsx(base, ops);
  await S.verifyXlsx(base, bytes, ops, expect, { deep: true });
  return load(bytes);
}

/** What a typed text is for a series. */
function item(text) {
  if (text === '') return { t: 'empty' };
  const input = S.parseCellInput(text);
  if (input.kind !== 'number') return { t: 's', v: input.text };
  return !input.numFmt || /[%$]/.test(input.numFmt) ? { t: 'n', v: input.value } : { t: 'n', v: input.value, as: /[yd]/.test(input.numFmt) ? 'date' : 'time' };
}

test('fillSeries gives what Excel gives', () => {
  const cases = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'fill-oracle.json'), 'utf8'));
  assert.ok(cases.length > 200);
  const wrong = [];
  for (const [name, mode, dir, source, want] of cases) {
    const items = source.map(item);
    const series = S.fillSeries(items, mode);
    const got = want.map((_, k) => {
      const n = dir === 'down' ? items.length + k : -1 - k;
      const src = items[((n % items.length) + items.length) % items.length];
      return series(n) ?? src.v ?? null;
    });
    // The recorded date with a time was read back with fewer digits.
    const same = got.every((v, k) => v === want[k] || (typeof v === 'number' && typeof want[k] === 'number' && Math.abs(v - want[k]) < (name === 'dt1' ? 1e-6 : 1e-13)));
    if (!same) wrong.push(`${name} ${mode} ${dir}: ${JSON.stringify(source)} => ${JSON.stringify(got)}, Excel ${JSON.stringify(want)}`);
  }
  assert.deepEqual(wrong, []);
});

test('fill down: numbers, dates, texts and formulas side by side; formats go along; undo / redo; saved and reloaded', async () => {
  const { bytes, model } = await book((ws) => {
    ws.addRow([1, new Date(Date.UTC(2026, 0, 31)), 'Item 9', { formula: 'A1*$A$1', result: 1 }, 5, true]);
    ws.addRow([3, new Date(Date.UTC(2026, 1, 28)), 'Item 10', { formula: 'A2*$A$1', result: 3 }, null, 'x']);
    ws.getCell('A1').font = { bold: true };
    ws.getCell('E2').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
    ws.getCell('E4').value = 'old';
    ws.getColumn(2).numFmt = 'yyyy-mm-dd';
  });
  const plan = act(model, fill(rg(0, 0, 1, 5), rg(0, 0, 5, 5)));
  assert.deepEqual(column(model, 0, 2, 5), [5, 7, 9, 11]);
  assert.deepEqual(column(model, 1, 2, 5), [46112, 46142, 46173, 46203]);
  assert.deepEqual(column(model, 2, 2, 5), ['Item 11', 'Item 12', 'Item 13', 'Item 14']);
  assert.deepEqual(column(model, 3, 2, 5), ['=A3*$A$1', '=A4*$A$1', '=A5*$A$1', '=A6*$A$1']);
  assert.deepEqual(column(model, 4, 2, 5), [6, undefined, 7, undefined], 'an empty source cell empties its targets');
  assert.deepEqual(column(model, 5, 2, 5), [true, 'x', true, 'x']);
  const look = (r, c) => model.lookOf('s1', r, c);
  assert.equal(look(2, 0).font.bold, true);
  assert.equal(look(3, 0).font?.bold, undefined);
  assert.equal(look(3, 4).fill, '#FFFF00');
  assert.equal(look(5, 1).numFmt, 'yyyy-mm-dd');
  S.invertEdit(model, plan);
  assert.equal(at(model, 3, 4), 'old');
  assert.equal(at(model, 2, 0), undefined);
  S.applyEdit(model, plan);
  const again = await saved(bytes, model, [plan]);
  for (let c = 0; c < 6; c++) assert.deepEqual(column(again, c, 0, 5), column(model, c, 0, 5));
  assert.deepEqual(again.lookOf('s1', 3, 4), model.lookOf('s1', 3, 4));
});

test('fill right, left and up; copy; one number is copied, as a series it counts', async () => {
  const { model } = await book((ws) => {
    ws.getCell('C3').value = 5;
    ws.getCell('C4').value = { formula: 'C3+1', result: 6 };
  });
  act(model, fill(rg(2, 2, 3, 2), rg(2, 2, 3, 4)));
  assert.deepEqual([at(model, 2, 4), at(model, 3, 4)], [5, '=E3+1']);
  act(model, fill(rg(2, 2), rg(2, 0, 2, 2), 'series'));
  assert.deepEqual([at(model, 2, 0), at(model, 2, 1)], [3, 4]);
  act(model, fill(rg(3, 2), rg(2, 2, 3, 2), 'copy'));
  assert.equal(at(model, 2, 2), '=C2+1');
  assert.match(JSON.stringify(S.planEdit(model, fill(rg(3, 2), rg(0, 2, 3, 2)))), /outside the sheet/);
});

test('a fill that cannot be done is refused with its reason', async () => {
  const { model } = await book((ws) => {
    ws.getCell('A1').value = 1;
    ws.mergeCells('A4:B4');
    ws.getCell('C1').value = { formula: 'SUM(A1:A2*1)', shareType: 'array', ref: 'C1:C1', result: 1 };
  });
  blocked(model, fill(rg(0, 0), rg(0, 0, 4, 0)), /A4:B4 is a merged cell/);
  blocked(model, fill(rg(0, 2), rg(0, 2, 1, 2)), /array formula/);
  for (const bad of [fill(rg(0, 0), rg(0, 0)), fill(rg(0, 0), rg(0, 0, 1, 1)), fill(rg(1, 0), rg(2, 0, 3, 0)), fill(rg(0, 0), rg(0, 0, 1, 0), 'x')]) assert.ok(S.planEdit(model, bad).invalid);
  const prot = await book((ws) => {
    ws.getCell('A1').value = 1;
    ws.sheetProtection = { sheet: true };
  });
  blocked(prot.model, fill(rg(0, 0), rg(0, 0, 3, 0)), /protected/);
  const hidden = await book((ws) => {
    ws.addRows([['h'], [1], [2], [3]]);
    ws.autoFilter = 'A1:A4';
    ws.getRow(3).hidden = true;
  });
  blocked(hidden.model, fill(rg(1, 0), rg(1, 0, 3, 0)), /Clear the filter/);
});

test('a filled cell that held the first formula of a shared group: the others keep their formulas', async () => {
  const { bytes, model } = await book((ws) => {
    for (let r = 1; r <= 4; r++) ws.getCell(`A${r}`).value = r;
    ws.fillFormula('B2:B4', 'A2*2', [4, 6, 8]);
  });
  const plan = act(model, fill(rg(0, 0, 0, 1), rg(0, 0, 1, 1), 'copy'));
  assert.deepEqual(column(model, 1, 0, 3), [undefined, undefined, '=A3*2', '=A4*2']);
  const again = await saved(bytes, model, [plan]);
  assert.deepEqual(column(again, 1, 0, 3), [undefined, undefined, '=A3*2', '=A4*2']);
});

test('csvFillCells: numbers, dates, texts; what would count up wrongly is copied', () => {
  const run = (cells, count, mode = 'auto') => S.csvFillCells(cells.map((x) => [x]), { ...fill(rg(0, 0, cells.length - 1, 0), rg(0, 0, cells.length - 1 + count, 0), mode) }).map(([, , t]) => t);
  assert.deepEqual(run(['1', '2'], 2), ['3', '4']);
  assert.deepEqual(run(['0.1', '0.2'], 2), ['0.3', '0.4']);
  assert.deepEqual(run(['7'], 2), ['7', '7']);
  assert.deepEqual(run(['7'], 2, 'series'), ['8', '9']);
  assert.deepEqual(run(['2026-01-31'], 2), ['2026-02-01', '2026-02-02']);
  assert.deepEqual(run(['2026-01-31', '2026-02-28'], 2), ['2026-03-31', '2026-04-30']);
  assert.deepEqual(run(['007'], 2), ['008', '009']);
  assert.deepEqual(run(['INV-2026-009'], 1), ['INV-2026-010']);
  for (const s of ['1,5', '31/01/2026', '9:30']) assert.deepEqual(run([s], 1), [s]);
  assert.deepEqual(run(['Mon', ''], 3), ['Tue', '', 'Wed']);
});

test('fill: a very long source is read in line, without a stack overflow or quadratic time', () => {
  const days = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
  assert.equal(S.fillSeries(Array.from({ length: 300_000 }, (_, k) => ({ t: 'n', v: k })), 'auto')(300_000), 300_000);
  const start = Date.now();
  assert.equal(S.fillSeries(Array.from({ length: 100_000 }, (_, k) => ({ t: 's', v: days[k % 7] })), 'auto')(100_000), days[100_000 % 7]);
  assert.ok(Date.now() - start < 5000, `${Date.now() - start} ms`); // was about 80 s
});

test('csvFillCells: a date with the name of its month and 1e5 are copied, other texts count up', () => {
  const next = (text) => S.csvFillCells([[text], ['']], { from: rg(0, 0), to: rg(0, 0, 1, 0), mode: 'auto' })[0][2];
  for (const text of ['30-Jan-2026', '30 January 2026', 'Jan 30, 2026', 'mar-26', '1e5', '1.5E+3']) assert.equal(next(text), text);
  assert.deepEqual(['Marker 5', 'Jan', 'Q4', '007', 'line1e5'].map(next), ['Marker 6', 'Feb', 'Q1', '008', 'line1e6']);
});
