// Remove duplicate rows and change text: what real Excel keeps (checked with Excel 16 through COM) is not removed or changed.
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');

const S = require('../.out/sheet.js');
const { rawXlsx, at } = require('./helpers/raw-xlsx.js');

const rg = (r0, c0, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 });
async function open(cells) {
  const bytes = await rawXlsx({ S1: cells });
  const m = S.workbookToModel(await S.loadWorkbook(bytes));
  m.structureFacts = { lossy: [], positionContent: new Map(), filterColumns: new Map() };
  m.calc = new S.ModelCalc(m, bytes);
  return m;
}
const textAt = (m, a) => {
  const { r, c } = at(a);
  const cell = m.getRows(0, r, r + 1, c, c).rows[0]?.cells[0];
  return cell && cell.t !== 'z' ? cell.w ?? cell.v : undefined;
};

test('remove duplicates: the same number shown in another way stays, as in Excel (a date, 0.00); the same look goes', async () => {
  const s = (n) => [undefined, 45292, '', ` s="${n}"`];
  const m = await open({ A1: 45292, A2: s(1), A3: s(3), A4: '45292', A5: s(1), A6: 45292, A7: s(2), A8: 1.001, A9: 1.002 });
  
  S.applyEdit(m, S.planEdit(m, { kind: 'style', sheetId: 's1', ranges: [rg(5, 0)], delta: { numFmt: '0' } })); // looks as General does
  const plan = S.planEdit(m, { kind: 'dedupe', sheetId: 's1', range: rg(0, 0, 8, 0), header: false });
  assert.equal(plan.label, 'Remove 2 duplicate rows');
  S.applyEdit(m, plan);
  assert.deepEqual(['A1', 'A2', 'A3', 'A4', 'A5', 'A6', 'A7', 'A8'].map((a) => String(textAt(m, a))), ['45292', '1/1/2024', '45292.00', '45292', '1/1/2024 0:00', '1.001', '1.002', 'undefined']);
  S.invertEdit(m, plan);
  assert.equal(String(textAt(m, 'A9')), '1.002');
});

test('remove duplicates: no refusal speaks of sorting', async () => {
  const m = await open({ A1: 1, A2: 1, A3: 2, B3: ['A1+1', 2], B1: 5, B2: 5 });
  const plan = S.planEdit(m, { kind: 'dedupe', sheetId: 's1', range: rg(0, 0, 2, 1), header: false });
  assert.match(plan.blocked[0].message, /off the sheet/);
  assert.doesNotMatch(plan.blocked[0].message, /sort/i);
});

test('change text: First Letter Of Each Word keeps a Turkish İ one letter, and the Greek end letter; Tamil stays', async () => {
  const texts = { A1: 'İSTANBUL', A2: 'ΑΣ ΟΔΟΣ', A3: 'தமிழ் மொழி', A4: 'größe STRASSE', A5: 'ıRMAK', A6: '007 abc' };
  const m = await open(texts);
  const plan = S.planEdit(m, { kind: 'changeText', sheetId: 's1', ranges: [rg(0, 0, 9, 0)], how: 'proper' });
  S.applyEdit(m, plan);
  assert.deepEqual(Object.keys(texts).map((a) => textAt(m, a)), ['İstanbul', 'Ας Οδος', 'தமிழ் மொழி', 'Größe Strasse', 'Irmak', '007 Abc']);
  const again = S.planEdit(m, { kind: 'changeText', sheetId: 's1', ranges: [rg(0, 0, 9, 0)], how: 'proper' });
  assert.deepEqual(again, { noop: true });
});
