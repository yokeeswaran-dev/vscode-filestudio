// (v0.2.5) The recalculation connected to the workbook model: CalcSource over the sheet views, results as a layer beside
// the edits, undo / redo, the values a save writes, big sheets, and what is marked instead of guessed.
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');

const S = require('../.out/sheet.js');
const { rawXlsx, at, XML, NS } = require('./helpers/raw-xlsx.js');

const LAZY = { ...S.lazyTuning };
test.afterEach(() => Object.assign(S.lazyTuning, LAZY));

async function open(sheets, o) {
  const bytes = Buffer.isBuffer(sheets) ? sheets : await rawXlsx(sheets, o);
  const m = S.workbookToModel(o?.lazy ? await S.loadWorkbookLazy(bytes) : await S.loadWorkbook(bytes));
  m.calc = new S.ModelCalc(m, bytes);
  return { m, bytes, edits: [] };
}
const idOf = (b, name) => b.m.sheetIdAt(name === undefined ? 0 : b.m.sheetNames().indexOf(name));

/** Plans, applies and recalculates one intent, as the host does. */
async function run(b, intent) {
  if (intent.cells && b.m.isLazy(intent.sheetId)) await b.m.ensureRows(intent.sheetId, intent.cells.map(([r]) => ({ r0: r, r1: r })), true, true);
  const plan = S.planEdit(b.m, intent);
  if ('noop' in plan) return plan;
  assert.ok('after' in plan, JSON.stringify(plan));
  S.applyEdit(b.m, plan);
  b.edits.push(plan);
  b.change = await b.m.calc.recalculate(plan);
  return plan;
}
/** Edits by address: {'A1': '5', 'S2!B2': '=A1'}; one edit per sheet. */
async function set(b, cells) {
  const bySheet = new Map();
  for (const [a, text] of Object.entries(cells)) {
    const i = a.lastIndexOf('!');
    const id = idOf(b, i < 0 ? undefined : a.slice(0, i));
    const { r, c } = at(a.slice(i + 1));
    bySheet.set(id, [...(bySheet.get(id) ?? []), [r, c, String(text)]]);
  }
  for (const [sheetId, list] of bySheet) await run(b, { kind: 'setCells', sheetId, cells: list });
}
function cell(b, a) {
  const i = a.lastIndexOf('!');
  const index = i < 0 ? 0 : b.m.sheetNames().indexOf(a.slice(0, i));
  const { r, c } = at(a.slice(i + 1));
  return b.m.getRows(index, r, r + 1, c, c).rows[0]?.cells[0];
}
/** Value, or 'state:value' for a marked cell. */
function get(b, a) {
  const x = cell(b, a);
  const v = !x || x.t === 'z' ? null : x.v;
  return x?.calc ? `${x.calc}:${v ?? ''}` : v;
}
const values = (b, ...list) => list.map((a) => get(b, a));
const picture = (b) => JSON.stringify(b.m.sheetNames().map((_, i) => b.m.getRows(i, 0, 300, 0, 60).rows));
function undo(b) {
  const e = b.edits.pop();
  S.invertEdit(b.m, e);
  return e;
}
/** The file a save makes from the edits (checked by V1-V4), as the document's snapshot does. */
async function save(b) {
  const steps = b.edits.map((e) => ({ ops: e.after.ops, expect: [] }));
  const calc = b.m.calc.fileResults();
  const expect = S.withResultExpectations(S.currentExpectations(steps, () => undefined), calc);
  const { bytes } = await S.buildAndVerifyXlsx(b.bytes, [...steps.flatMap((s) => s.ops), ...calc.map((x) => x.op)], expect, { deep: true });
  return bytes;
}
async function sheetXml(bytes, n = 1) {
  return (await JSZip.loadAsync(bytes)).file(`xl/worksheets/sheet${n}.xml`).async('string');
}

test('an edit recalculates its dependents: other sheets, ranges, names, shared formulas; the stats follow', async () => {
  const b = await open(
    {
      S1: { A1: 1, A2: 2, B1: ['A1*2', 2], B2: ['B1+Two!A1', 12], C1: ['A1+1', 2, ' t="shared" ref="C1:C2" si="0"'], C2: ['', 3, ' t="shared" si="0"'], D1: ['SUM(all)', 3], E1: ['local*2', 200] },
      Two: { A1: 10, A2: ["SUM('S1'!A:A)", 3], A3: ['local', 7] },
    },
    { names: `<definedName name="all">'S1'!$A$1:$A$9</definedName><definedName name="local">100</definedName><definedName name="local" localSheetId="1">7</definedName>` },
  );
  await set(b, { A1: 5 });
  assert.deepEqual(values(b, 'A1', 'B1', 'B2', 'C1', 'C2', 'D1', 'E1', 'Two!A2', 'Two!A3'), [5, 10, 20, 6, 3, 7, 200, 7, 7]);
  assert.equal(cell(b, 'C1').f, 'A1+1');
  assert.equal(b.m.getStats(0, [{ r0: 0, c0: 1, r1: 1, c1: 1 }]).sum, 30);
  assert.deepEqual(b.change.more.map((x) => [x.sheetId, ...x.rows]), [['s1', 0, 2], ['s2', 1, 2]]);
  await set(b, { A9: 1, B9: '=A9+B2' });
  assert.deepEqual(values(b, 'B9', 'D1', 'Two!A2'), [21, 8, 8]);
  assert.deepEqual(b.m.cellState('s1', 8, 1).value, { t: 'n', v: 21 });
  assert.deepEqual(b.m.valueById('s1', 0, 1), { t: 'n', v: 10 });
  await run(b, { kind: 'clear', sheetId: 's1', ranges: [{ r0: 0, c0: 0, r1: 1, c1: 0 }], what: 'contents' });
  assert.deepEqual(values(b, 'B1', 'B2', 'C2', 'D1'), [0, 10, 1, 1]);
});

test('the results are part of the undo step: undo and redo give the exact cells back', async () => {
  const b = await open({ S1: { A1: 1, B1: ['A1*2', 2], C1: ['B1&"x"', '2x'], D1: ['NOW()+A1', 1] } });
  const pictures = [picture(b)];
  await set(b, { A1: 5 });
  pictures.push(picture(b));
  await set(b, { B1: '=A1*3', E1: '=B1' });
  pictures.push(picture(b));
  await set(b, { B1: 7 });
  pictures.push(picture(b));
  await run(b, { kind: 'clear', sheetId: 's1', ranges: [{ r0: 0, c0: 1, r1: 0, c1: 1 }], what: 'all' });
  pictures.push(picture(b));
  assert.deepEqual(values(b, 'C1', 'E1'), ['x', 0]);
  const redo = [];
  for (let i = pictures.length - 2; i >= 0; i--) {
    redo.push(undo(b));
    assert.equal(picture(b), pictures[i], `undo to ${i}`);
  }
  for (let i = 1; i < pictures.length; i++) {
    const e = redo.pop();
    S.applyEdit(b.m, e);
    b.edits.push(e);
    assert.equal(picture(b), pictures[i], `redo to ${i}`);
  }
  undo(b);
  undo(b);
  await set(b, { A1: 10 });
  assert.deepEqual(values(b, 'B1', 'C1', 'E1'), [30, '30x', 30], 'the graph follows undo');
});

test('a date keeps the digits of the file in a calculation', async () => {
  const b = await open({ S1: { A1: [undefined, 45000.123456789012, '', ' s="2"'], B1: ['A1*1', 1], C1: 2 } });
  await set(b, { B1: '=A1*C1/2' });
  assert.equal(get(b, 'B1'), 45000.123456789012);
});

test('array formulas over several cells and data tables keep their value and are marked, also their readers; tables and links are calculated', async () => {
  const b = await open({
    S1: {
      cells: {
        A1: 1, A2: 2,
        B1: ['A1:A2*2', 2, ' t="array" ref="B1:B2"'], B2: 4,
        C1: ['SUM(B1:B2)', 6], C2: ['B2+1', 5],
        D1: ['SUM(A1:A2*A1:A2)', 5, ' t="array" ref="D1"'],
        F1: ['', 11, ' t="dataTable" ref="F1:F2" dt2D="0" dtr="0" r1="A1"'], F2: 12, G2: ['F2*2', 24],
        H1: ['A1+1', 2],
        J1: 'n', J2: 3, J3: 4, K1: ['SUM(Items[n])', 7], K2: ['SUM(Items[n])*A1', 7], K3: ['SUM(Items[gone])', 1],
      },
      tail: '<hyperlinks><hyperlink ref="H1" location="S1!A1" display="x"/></hyperlinks><tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
      rels: [['table', '../tables/table1.xml']],
    },
  }, {
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    files: { 'xl/tables/table1.xml': `${XML}<table ${NS} id="1" name="Items" displayName="Items" ref="J1:J3" totalsRowShown="0"><autoFilter ref="J1:J3"/><tableColumns count="1"><tableColumn id="1" name="n"/></tableColumns></table>` },
  });
  await set(b, { M9: 5 });
  assert.deepEqual(values(b, 'B1', 'B2', 'C1', 'K1', 'K2'), [2, 4, 6, 7, 7], 'nothing they read changed');
  await set(b, { A1: 10 });
  assert.deepEqual(values(b, 'B1', 'B2', 'C1', 'C2', 'D1'), ['stale:2', 'stale:4', 'stale:6', 'stale:5', 104]);
  assert.deepEqual(values(b, 'F1', 'F2', 'G2'), ['stale:11', 'stale:12', 'stale:24']);
  assert.equal(get(b, 'H1'), 11, 'a formula in a cell with a link');
  assert.deepEqual(values(b, 'K1', 'K2', 'K3'), [7, 70, 'stale:1']);
  await set(b, { J2: 30 });
  assert.deepEqual(values(b, 'K1', 'K2', 'K3'), [34, 340, 'stale:1'], 'a column the table does not have is not guessed');
  while (b.edits.length) undo(b);
  assert.deepEqual(values(b, 'B1', 'B2', 'C1', 'F2', 'K1'), [2, 4, 6, 12, 7]);
});

test('a value FileStudio cannot read never replaces a result by #NAME?; only a formula without a result shows it', async () => {
  const b = await open({ S1: { A1: 'x', A2: 5, B1: ['COUNTIF(A1:A2,5)', 1], B2: ['B1*10', 10], B3: ['IFERROR(B1,0)', 1], Z1: 1 } });
  await set(b, { C1: '=B1+1', C2: '=CUBEVALUE("x",A1)', C3: '=C2&"!"' });
  assert.deepEqual(values(b, 'C1', 'C2'), [2, 'unsupported:#NAME?']);
  assert.match(get(b, 'C3'), /^unsupported:/);
  await set(b, { A2: 6 });
  assert.deepEqual(values(b, 'B1', 'C1'), [0, 1]);
  await set(b, { A1: '=VALUE("10-20")' }); // depends on the region of Windows
  assert.deepEqual(values(b, 'B1', 'B2', 'B3', 'C1'), ['stale:0', 'stale:0', 'stale:0', 'stale:1'], 'the last known values');
  const xml = await sheetXml(await save(b));
  assert.match(xml, /<f>COUNTIF\(A1:A2,5\)<\/f><v>0<\/v>/);
  assert.match(xml, /<c r="C2"><f>CUBEVALUE\([^<]*\)<\/f><\/c>/, 'never had a result');
  await set(b, { A1: 6, A2: 5 });
  assert.deepEqual(values(b, 'B1', 'B2', 'B3', 'C1'), [1, 10, 1, 2]);
});

/** Items = B2:D6 on S1 (header, 3 rows, totals): Name, Unit price, [x]#. */
const tableBook = (formulas, other = {}) => open({
  S1: {
    cells: {
      B2: 'Name', C2: 'Unit price', D2: '[x]#', B3: 'a', C3: 1, D3: 10, B4: 'b', C4: 2, D4: 20, B5: 'c', C5: 3, D5: 30, B6: 'Total', C6: ['SUBTOTAL(109,Items[Unit price])', 6], D6: 99,
      ...formulas,
    },
    tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
    rels: [['table', '../tables/table1.xml']],
  },
  ...other,
}, {
  types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
  files: { 'xl/tables/table1.xml': `${XML}<table ${NS} id="1" name="Items" displayName="Items" ref="B2:D6" totalsRowCount="1"><autoFilter ref="B2:D5"/><tableColumns count="3"><tableColumn id="1" name="Name"/><tableColumn id="2" name="Unit price"/><tableColumn id="3" name="[x]#"/></tableColumns></table>` },
});

test('table references: columns, parts, this row, names with brackets; the cells they read are known', async () => {
  const b = await tableBook({
    F1: ['SUM(Items[Unit price])', 0], F2: ['SUM(items[[#All],[UNIT PRICE]])', 0], F3: ['Items[[#This Row],[Unit price]]*2', 0], F4: ['Items[[#Totals],[Unit price]]', 0],
    F5: ['COUNTA(Items[#Headers])', 0], F6: ['SUM(Items[[Unit price]:[\'[x\']\'#]])', 0], F7: ['SUM(Items)', 0], F8: ['Items[[#This Row],[Unit price]]', 0],
    G1: ['SUM(Items[[#Data],[#Totals],[Unit price]])', 0], G2: ['ROWS(Items[])', 0], G3: ['SUMIF(Items[Name],"b",Items[\'[x\']\'#])', 0], G4: ['SUM(Gone[Unit price])', 5], G5: ['COLUMNS(Items[#All])', 0],
    G7: ['INDEX(Items[Unit price],MATCH("c",Items[Name],0))', 0],
  }, { Other: { A1: ['SUM(Items[Unit price])', 0], A4: ['Items[[#This Row],[Unit price]]', 0] } });
  await set(b, { C4: 20 });
  assert.deepEqual(values(b, 'F1', 'F2', 'F4', 'F6', 'C6', 'Other!A1'), [24, 48, 24, 84, 24, 24]);
  b.m.structureFacts = { lossy: [], positionContent: new Map(), filterColumns: new Map() };
  await run(b, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 }); // everything is calculated, and the table is one row lower
  assert.deepEqual(values(b, 'F2', 'F3', 'F4', 'F5', 'F6', 'F7'), [24, 48, 2, 24, 3, 84]);
  assert.deepEqual(values(b, 'G2', 'G3', 'G4', 'G5', 'G6', 'G8'), [48, 3, 20, 'stale:5', 3, 3]);
  assert.deepEqual(values(b, 'F9', 'Other!A4'), ['#VALUE!', '#VALUE!'], 'outside the rows of the table, and on another sheet');
  assert.equal(get(b, 'F8'), 84, 'a table name alone is its data');
  await set(b, { C4: 5 });
  assert.deepEqual(values(b, 'F2', 'F4', 'C7', 'F3'), [28, 10, 28, 56]);
  const xml = await sheetXml(await save(b));
  assert.match(xml, /<f>SUM\(Items\[Unit price\]\)<\/f><v>28<\/v>/);
  undo(b);
  undo(b);
  undo(b);
  assert.equal(get(b, 'F1'), 0);
});

test('a workbook whose only formulas are on link cells is calculated too', async () => {
  const b = await open({ S1: { cells: { A1: 1, B1: ['A1*2', 2], B2: ['A1*3', 3] }, tail: '<hyperlinks><hyperlink ref="B1:B2" location="S1!A1"/></hyperlinks>' } });
  await set(b, { A1: 5 });
  assert.deepEqual(values(b, 'B1', 'B2'), [10, 15]);
});

test('a big sheet: a formula in a cell with a link keeps its formula and its link when its rows are loaded', async () => {
  const cells = {};
  for (let r = 1; r <= 300; r++) Object.assign(cells, { [`A${r}`]: r, [`B${r}`]: [`A${r}*2`, r * 2] });
  const bytes = await rawXlsx({ S1: { cells, tail: '<hyperlinks><hyperlink ref="B5" location="S1!A1"/><hyperlink ref="A250:B251" location="S1!A2"/></hyperlinks>' } });
  const seen = async (b) => {
    if (b.m.isLazy('s1')) await b.m.ensureRows('s1', [{ r0: 0, r1: 299 }]);
    return ['A5', 'B5', 'B6', 'A250', 'B251'].map((a) => [cell(b, a).f, cell(b, a).v, cell(b, a).link]);
  };
  const want = await seen(await open(bytes));
  assert.deepEqual(want[1], ['A5*2', 10, "#'S1'!A1"]);
  Object.assign(S.lazyTuning, { sheetBytes: 1000, chunkRows: 40, keepRows: 400 });
  const lazy = await open(bytes, { lazy: true });
  assert.equal(lazy.m.isLazy('s1'), true);
  assert.deepEqual(await seen(lazy), want);
});

test('an approximate MATCH in an unsorted list that has the value is not guessed', async () => {
  const b = await open({ S1: { A1: 7.25, A2: 0, A3: 100, A4: -45.5, B1: 1, B2: 2, B3: 2, B4: 3, Z1: 1 } });
  await set(b, { C1: '=MATCH(100,A1:A4,1)', C2: '=MATCH(1000,A1:A4,1)', C3: '=MATCH(2,B1:B4,1)', C4: '=LOOKUP(100,A1:A4)', C5: '=MATCH(-50,A1:A4,1)' });
  assert.match(String(get(b, 'C1')), /^unsupported/, 'Excel gives 3: it stops at the equal value');
  assert.match(String(get(b, 'C4')), /^unsupported/);
  assert.deepEqual(values(b, 'C2', 'C3', 'C5'), [4, 3, '#N/A']);
});

test('unsupported functions and circles are marked; the old value of a circle stays', async () => {
  const b = await open({ S1: { A1: 1, B1: ['CUBEVALUE("x",A1)', 5], C1: ['B1+1', 6], D1: ['A1+1', 2], E1: ['D1+1', 3] } });
  await set(b, { A1: 2 });
  assert.deepEqual(values(b, 'B1', 'C1'), ['stale:5', 'stale:6'], 'a stored value is kept');
  assert.equal(get(b, 'E1'), 4);
  assert.equal(b.m.calc.circular(), undefined);
  await set(b, { D1: '=E1' });
  assert.deepEqual(values(b, 'D1', 'E1'), ['circular:', 'circular:4']);
  assert.equal(b.m.calc.circular(), "'S1'!D1");
  undo(b);
  assert.deepEqual(values(b, 'D1', 'E1'), [3, 4]);
  assert.equal(b.m.calc.circular(), undefined);
});

test('a file whose stored results can be old is calculated as a whole at the first edit, and undo shows them again', async () => {
  const sheets = { S1: { A1: 1, A2: 5, B1: ['A1*2', 999], C1: ['B1+A2', 999], D1: ['0.1+0.2', 0.30000000000000004], E1: ['CUBEVALUE("x")', 5], F1: ['E1+1', 6] } };
  const plain = await open(sheets);
  await set(plain, { A2: 6 });
  assert.deepEqual(values(plain, 'B1', 'C1'), [999, 1005], 'a normal file: its results are used');
  for (const calcPr of ['fullCalcOnLoad="1"', 'calcCompleted="0"', 'calcMode="manual" calcOnSave="0"']) {
    const b = await open(sheets, { calcPr });
    await set(b, { A2: 6 });
    assert.deepEqual(values(b, 'B1', 'C1', 'D1', 'E1', 'F1'), [2, 8, 0.30000000000000004, 'stale:5', 'stale:6'], calcPr);
    undo(b);
    assert.deepEqual(values(b, 'B1', 'C1', 'E1'), [999, 999, 5]);
    await set(b, { A2: 7 });
    assert.deepEqual(values(b, 'B1', 'C1'), [2, 9]);
  }
});

test('structural edits and sheet operations calculate everything, also the edit after them', async () => {
  const b = await open({ S1: { A1: 3, A2: 1, A3: 2, C1: ['ROW()', 1], D1: ['SUM(A1:A3)', 6], E1: ['A2*10', 10] }, Two: { A1: ["'S1'!D1", 6] } });
  b.m.structureFacts = { lossy: [], positionContent: new Map(), filterColumns: new Map() };
  await run(b, { kind: 'insertRows', sheetId: 's1', at: 0, count: 2 });
  assert.deepEqual(values(b, 'C3', 'D3'), [3, 6]);
  await set(b, { A3: 4 });
  assert.deepEqual(values(b, 'C3', 'D3', 'E3', 'Two!A1'), [3, 7, 10, 7]);
  assert.equal(cell(b, 'E3').f, 'A4*10');
  await run(b, { kind: 'sheetRename', sheetId: 's1', name: 'New' });
  await set(b, { 'New!A4': 2 });
  assert.deepEqual(values(b, 'New!E3', 'Two!A1'), [20, 8]);
  await run(b, { kind: 'sheetDuplicate', sheetId: 's1', });
  await set(b, { 'New (2)!A4': 5 });
  assert.deepEqual(values(b, 'New!E3', 'New (2)!E3', 'New (2)!D3', 'Two!A1'), [20, 50, 11, 8]);
  const before = picture(b);
  await run(b, { kind: 'deleteRows', sheetId: 's1', at: 0, count: 2 });
  undo(b);
  assert.equal(picture(b), before);
  await set(b, { 'New!A5': 0 });
  assert.equal(get(b, 'Two!A1'), 6);
});

test('the saved file holds the new results; the formulas keep their bytes; nothing calculated = no extra change', async () => {
  const b = await open({
    S1: { A1: 1, B1: ['A1*2', 2], B2: ['A1&" <é> & "', 'x'], B3: ['A1>3', false], B4: ['1/(A1-5)', -0.25], B5: ['CUBEVALUE("x",A1)', 7], B6: ['B6+A1', 4], C1: ['$A$1+1', 2, ' t="shared" ref="C1:C3" si="0"'], C2: ['', 2, ' t="shared" si="0"'], C3: ['', 2, ' t="shared" si="0"'], D1: ['SUM(A1:A2*1)', 1, ' t="array" ref="D1"'], E1: ['A1+44000', 44001, '', ' s="1"'] },
    Two: { A1: ["'S1'!B1", 2] },
  });
  assert.deepEqual(b.m.calc.fileResults(), []);
  const before = await sheetXml(b.bytes);
  await set(b, { A1: 5 });
  const bytes = await save(b);
  const xml = await sheetXml(bytes);
  const fs = (x) => [...x.matchAll(/<f\b[^>]*?(?:\/>|>[^<]*<\/f>)/g)].map((m) => m[0]);
  assert.deepEqual(fs(xml), fs(before));
  const v = (a) => new RegExp(`<c r="${a}"([^>]*)>.*?(?:<v>([^<]*)</v>)?</c>`).exec(xml).slice(1).map((s) => s?.trim());
  assert.deepEqual(v('B1'), ['', '10']);
  assert.deepEqual(v('B2'), ['t="str"', '5 &lt;é&gt; &amp;']);
  assert.deepEqual(v('B3'), ['t="b"', '1']);
  assert.deepEqual(v('B4'), ['t="e"', '#DIV/0!']);
  assert.deepEqual(v('B5'), ['', '7'], 'the stored result of a function FileStudio cannot calculate stays');
  assert.deepEqual(v('B6'), ['', '4'], 'a circle keeps its old value');
  assert.deepEqual([v('C1')[1], v('C3')[1], v('D1')[1], v('E1')[1]], ['6', '6', '5', '44005']);
  assert.match(await sheetXml(bytes, 2), /<v>10<\/v>/);
  assert.match(await (await JSZip.loadAsync(bytes)).file('xl/workbook.xml').async('string'), /fullCalcOnLoad="1"/);
  const again = await open(Buffer.from(bytes));
  assert.deepEqual(values(again, 'B1', 'B3', 'C3', 'D1', 'Two!A1'), [10, true, 6, 5, 10]);
  undo(b);
  assert.deepEqual(b.m.calc.fileResults(), []);
});

test('the results move with their cells into the saved file (rows inserted after the edit)', async () => {
  const b = await open({ S1: { A1: 1, A2: 2, B2: ['A1+A2', 3], B3: ['CUBEVALUE(A1)', 3] } });
  b.m.structureFacts = { lossy: [], positionContent: new Map(), filterColumns: new Map() };
  await set(b, { A1: 5 });
  await run(b, { kind: 'insertRows', sheetId: 's1', at: 1, count: 3 });
  const xml = await sheetXml(await save(b));
  assert.match(xml, /<c r="B5"><f>A1\+A5<\/f><v>7<\/v><\/c>/);
  assert.match(xml, /<c r="B6"><f>CUBEVALUE\(A1\)<\/f><v>3<\/v><\/c>/);
});

test('text results the file cannot hold, or that would make it too large, are not stored', async () => {
  const b = await open({ S1: { A1: 1, B1: ['LEFT("\u{1F600}",A1*2-2)', 'q'], B2: ['REPT("x",A1*30000)', 'x'], B3: ['REPT("y",A1*30000)', 'y'] } });
  const plan = S.planEdit(b.m, { kind: 'setCells', sheetId: 's1', cells: [[0, 0, '1.0000001']] });
  S.applyEdit(b.m, plan);
  await b.m.calc.recalculate(plan, { textBudget: 40_000 });
  const marks = values(b, 'B2', 'B3').map((x) => x.slice(0, 7));
  assert.deepEqual(marks.sort(), ['stale:y', 'xxxxxxx'].sort());
});

test('a result smaller than the numbers of a file is not stored, and does not stop the save', async () => {
  const b = await open({ S: { A1: 1, B1: ['EXP(A1)', 2.718281828459045], C1: ['EXP(-A1)', 0.5] } });
  await set(b, { A1: 745 });
  assert.equal(get(b, 'C1'), 'stale:0.5');
  assert.match(await sheetXml(await save(b)), /<c r="C1"><f>EXP\(-A1\)<\/f>/);
});

test('a workbook that cannot be read safely for calculation is not calculated, and says so', async () => {
  for (const [o, why] of [[{ calcPr: 'fullPrecision="0"' }, 'precision as displayed'], [{ names: '<!-- c --><definedName name="n">1</definedName>' }, 'names not readable']]) {
    const b = await open({ S1: { A1: 1, B1: ['A1*2', 2] }, Two: { A1: ["'S1'!B1", 2] } }, o);
    await set(b, { A1: 5 });
    assert.deepEqual(values(b, 'B1', 'Two!A1'), ['stale:2', 'stale:2'], why);
    assert.deepEqual(b.m.calc.fileResults(), []);
  }
});

test('SUBTOTAL sees hidden and filtered rows', async () => {
  const b = await open({ S1: { cells: { A1: 'h', A2: 1, A3: 2, A4: 4, C1: ['SUBTOTAL(9,A2:A6)', 5], C2: ['SUBTOTAL(109,A2:A6)', 5], D1: ['SUBTOTAL(9,Two!A1:A3)', 0], D2: ['SUBTOTAL(109,Two!A1:A3)', 0] }, rowAttrs: { 3: ' hidden="1"' }, tail: '<autoFilter ref="A1:A4"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter>' }, Two: { cells: { A1: 1, A2: 2, A3: 4 }, rowAttrs: { 2: ' hidden="1"' } } });
  await set(b, { A2: 10, 'Two!A1': 10 });
  assert.deepEqual(values(b, 'C1', 'C2', 'D1', 'D2'), [14, 14, 16, 14]);
});

test('big sheets (loaded row by row) are calculated like the others', async () => {
  const cells = {};
  for (let r = 1; r <= 600; r++) {
    cells[`A${r}`] = r;
    cells[`B${r}`] = r === 1 ? ['A1*2', 2, ' t="shared" ref="B1:B600" si="0"'] : ['', r * 2, ' t="shared" si="0"'];
    cells[`C${r}`] = r % 2 ? `t${r}` : ['SUM(A$1:A' + r + ')', (r * (r + 1)) / 2];
  }
  const sheets = { Big: cells, S: { A1: ['SUM(Big!B1:B600)', 360600], A2: ['Big!C600', 180300], A3: ['Big!C599&"!"', 't599!'] } };
  const bytes = await rawXlsx(sheets);
  const full = await open(bytes);
  Object.assign(S.lazyTuning, { sheetBytes: 1000, chunkRows: 40, keepRows: 150 });
  const lazy = await open(bytes, { lazy: true });
  assert.equal(lazy.m.isLazyIndex(0), true);
  for (const cellsOf of [{ A1: 1000 }, { A600: '=A1+1' }, { 'S!B1': '=SUM(Big!A:A)' }]) {
    await set(full, cellsOf);
    await set(lazy, cellsOf);
  }
  assert.deepEqual(values(full, 'S!A1', 'S!A2', 'S!A3', 'S!B1'), [363400, 181700, 't599!', 181700]);
  assert.deepEqual(values(lazy, 'S!A1', 'S!A2', 'S!A3', 'S!B1'), [363400, 181700, 't599!', 181700]);
  await lazy.m.ensureRows(0, [{ r0: 590, r1: 599 }]);
  assert.deepEqual(values(lazy, 'Big!B600', 'Big!C600', 'Big!C598'), values(full, 'Big!B600', 'Big!C600', 'Big!C598'));
  const xml = await sheetXml(await save(lazy));
  assert.match(xml, /<c r="C598"><f>SUM\(A\$1:A598\)<\/f><v>180100<\/v><\/c>/);
  undo(lazy);
  undo(lazy);
  undo(lazy);
  assert.deepEqual(values(lazy, 'S!A1', 'S!A2'), [360600, 180300]);
});

test('random edits, undo and structure: the results equal those of the reopened file calculated from nothing', async () => {
  let seed = 7;
  const rnd = (n) => (seed = (seed * 1103515245 + 12345) % 2147483648) % n;
  const cells = {};
  for (let r = 1; r <= 12; r++) for (const c of 'ABCD') cells[`${c}${r}`] = c === 'A' ? rnd(50) : ['A1', 0];
  const b = await open({ S1: cells, Two: { A1: 3, B1: ["SUM('S1'!A1:D12)", 0] } }, { calcPr: 'fullCalcOnLoad="1"' });
  b.m.structureFacts = { lossy: [], positionContent: new Map(), filterColumns: new Map() };
  const formula = (r) => ['=A' + (1 + rnd(12)) + '+1', '=SUM(A1:B' + (1 + rnd(12)) + ')', '=IF(C' + (1 + rnd(12)) + '>20,"big",B' + (1 + rnd(12)) + ')', '=Two!A1*' + r, '=COUNTIF(A:A,">10")', '=ROW()'][rnd(6)];
  for (let i = 0; i < 60; i++) {
    const k = rnd(10);
    if (k < 6) await set(b, { [`${'ABCD'[rnd(4)]}${1 + rnd(12)}`]: rnd(3) ? formula(i) : rnd(50) });
    else if (k < 8 && b.edits.length) undo(b);
    else if (k === 8) await run(b, { kind: 'insertRows', sheetId: 's1', at: rnd(10), count: 1 });
    else await set(b, { 'Two!A1': rnd(9) });
  }
  await set(b, { 'Two!A1': 77 });
  const again = await open(Buffer.from(await save(b)));
  await set(again, { 'Two!Z9': 1 }); // the saved file asks for a full calculation: everything is new
  const rows = b.m.getRows(0, 0, 40, 0, 4).rows;
  let compared = 0;
  for (const { r, cells: list } of rows) {
    for (const x of list) {
      if (x.f && !x.calc) compared++;
      const y = again.m.getRows(0, r, r + 1, x.c, x.c).rows[0].cells[0];
      assert.deepEqual([x.f, x.calc, x.calc ? 0 : x.v], [y.f, y.calc, y.calc ? 0 : y.v], `row ${r + 1} column ${x.c + 1}`);
    }
  }
  assert.ok(compared > 30, String(compared));
});

// ----- findings of the review (0.2.5) -----

const FACTS = { lossy: [], positionContent: new Map(), filterColumns: new Map() };

test('Replace All, merge, delete rows / columns and sort leave no old total behind; undo and redo give the exact cells back', async () => {
  const book = { S1: { A1: 1, A2: 2, A3: 3, B1: ['SUM(A1:A3)', 6], B2: ['A2*10', 20], C1: ['SUM(A1:A2)', 3], D1: 5, E1: ['SUM(C5:D5)+D1', 5] }, Two: { A1: ["SUM('S1'!A1:A3)", 6], B1: ["'S1'!A1*2", 2] } };
  const cases = [
    [{ kind: 'replaceAll', query: { scope: 's1', text: '2', matchCase: false, regex: false, wholeCell: true, lookIn: 'values' }, replace: '7' }, { B1: 11, B2: 70, C1: 8, 'Two!A1': 11 }],
    [{ kind: 'merge', sheetId: 's1', range: { r0: 0, c0: 0, r1: 1, c1: 0 } }, { B1: 4, B2: 0, C1: 1, 'Two!A1': 4 }],
    [{ kind: 'deleteRows', sheetId: 's1', at: 2, count: 1 }, { B1: 3, B2: 20, C1: 3, 'Two!A1': 3 }],
    [{ kind: 'sort', sheetId: 's1', range: { r0: 0, c0: 0, r1: 2, c1: 0 }, key: 0, desc: true, header: false }, { 'Two!A1': 6, 'Two!B1': 6 }, { S1: { A1: 1, A2: 2, A3: 3 }, Two: { A1: ["SUM('S1'!A1:A3)", 6], B1: ["'S1'!A1*2", 2] } }],
  ];
  for (const [intent, want, own] of cases) {
    const b = await open(own ?? book);
    b.m.structureFacts = FACTS;
    const before = picture(b);
    await run(b, intent);
    const got = Object.fromEntries(Object.keys(want).map((a) => [a, get(b, a)]));
    assert.deepEqual(got, want, intent.kind);
    const after = picture(b);
    const again = await open(Buffer.from(await save(b)));
    for (const a of Object.keys(want)) assert.equal(get(again, a), want[a], `${intent.kind}: ${a} in the saved file`);
    const e = undo(b);
    assert.equal(picture(b), before, `${intent.kind}: undo`);
    S.applyEdit(b.m, e);
    assert.equal(picture(b), after, `${intent.kind}: redo`);
    b.edits.push(e);
    await set(b, { A1: 100 });
    assert.ok(get(b, 'Two!A1') >= 100, `${intent.kind}: the edit after redo`);
  }
});

test('ROW, COLUMN, ROWS, COLUMNS of the own cell are no circular reference; a real circle still is', async () => {
  const b = await open({ S1: { Z1: 1 } });
  await set(b, { A1: '=ROW(A1)', B2: '=COLUMN(B2)', A3: '=ROWS(A$1:A3)', C4: '=COLUMNS($A4:C4)+ROW(C4)', D1: '=A1+1', E1: '=ROW(E1)+E1' });
  assert.deepEqual(values(b, 'A1', 'B2', 'A3', 'C4', 'D1'), [1, 2, 3, 7, 2]);
  assert.match(String(get(b, 'E1')), /^circular/);
});

test('a formula that names its own cell but does not read it is no circle (as in Excel)', async () => {
  const b = await open({ S1: { A1: 5, C2: 1, C3: 2, C4: 3 } });
  const f = { E1: '=IF(TRUE,1,E1)', E2: '=OFFSET(E2,-1,0)+C2', E3: '=OFFSET(E3,-1,0)+C3', E4: '=OFFSET(E4,-1,0)+C4', F1: '=INDEX(F1:G9,1,2)', G1: '=A1', H1: '=IFERROR(1,H1)', H2: '=ISREF(H2)', H3: '=AREAS(H3)', H4: '=IF(A1>3,A1,H5)', H5: '=IF(A1>3,H4,7)', I1: '=H5+1' };
  await set(b, f);
  assert.deepEqual(values(b, 'E1', 'E2', 'E3', 'E4', 'F1', 'H1', 'H2', 'H3', 'H4', 'H5', 'I1'), [1, 2, 4, 7, 5, 1, true, 1, 5, 5, 6]);
  assert.equal(b.m.calc.circular(), undefined);
  await set(b, { A1: 1 });
  assert.deepEqual(values(b, 'H4', 'H5', 'I1'), [7, 7, 8]);
  await set(b, { C3: 20 });
  assert.equal(get(b, 'E4'), 25);
  await set(b, { H5: '=H4+1' });
  assert.deepEqual(values(b, 'H4', 'H5').map((x) => String(x).split(':')[0]), ['circular', 'circular']);
  assert.match(b.m.calc.circular(), /!H4$/);
  await set(b, { A1: 9 });
  assert.deepEqual(values(b, 'H4', 'H5', 'I1'), [9, 10, 11]);
  assert.equal(b.m.calc.circular(), undefined);
});

test('big totals: a small real change is never taken for rounding', async () => {
  const b = await open({ S1: { A1: 12345678901, A2: 5, B1: ['SUM(A1:A2)', 12345678906], C1: ['B1-12345678900', 6] } });
  b.m.structureFacts = FACTS;
  await run(b, { kind: 'deleteRows', sheetId: 's1', at: 1, count: 1 });
  assert.deepEqual(values(b, 'B1', 'C1'), [12345678901, 1]);
  const c = await open({ S1: { A1: 98765432100.07, B1: ['A1*1', 98765432100.05], B2: ['A1/3', 32921810700.0233] } }, { calcPr: 'fullCalcOnLoad="1"' });
  await set(c, { Z1: 1 });
  assert.equal(get(c, 'B1'), 98765432100.07);
});

test('codes that look like times or dates count as text, as in Excel', async () => {
  const b = await open({ S1: { A1: 'A1', A2: 'E5', A3: '10-20', A4: 5, A5: '044-1234', A6: '12-A', A7: '5A', A8: '10-20', A9: '0', Z1: 1 } });
  const f = { B1: 'COUNTIF(A1:A9,"E5")', B2: 'COUNTIF(A1:A9,5)', B3: 'COUNTIF(A1:A9,"10-20")', B4: 'COUNTIF(A1:A9,A5)', B5: 'SUMIFS(A4,A2,"E5")', B6: 'IFERROR(VALUE(A1),0)', B7: 'COUNTIF(A1:A9,"<>12-A")', B8: 'COUNTIF(A1:A9,Z9)', B9: 'COUNTIF(A1:A9,"<>5")', C1: 'IFERROR(VALUE("044-1234"),"no")' };
  await set(b, Object.fromEntries(Object.entries(f).map(([a, x]) => [a, `=${x}`])));
  assert.deepEqual(values(b, ...Object.keys(f)), [1, 1, 2, 1, 5, 0, 8, 1, 8, 'no']);
  await set(b, { C2: '=VALUE("10-20")', C3: `=COUNTIF(D1:D1,"10-20")`, D1: '=DATE(YEAR(TODAY()),10,20)' });
  assert.match(String(get(b, 'C2')), /^unsupported/, 'which date it is depends on the Windows region');
  assert.match(String(get(b, 'C3')), /^unsupported/);
  await set(b, { D2: '=TEXT(45351.999,"s.00")', D3: '=TEXT(45351.999,"ss.00")' });
  assert.match(String(get(b, 'D2')), /^unsupported/);
  assert.equal(get(b, 'D3'), '33.60');
});

test('equal text works in every language; Excel-only equality is not guessed', async () => {
  const b = await open({ S1: { A1: 'José', A2: 'Jose', A3: 'JOSÉ', A4: 'தமிழ்', A5: 'Straße', A6: 'München', Z1: 1 } });
  const f = { B1: 'A1=A2', B2: 'A1=A3', B3: 'SUMPRODUCT(--(A1:A4="José"))', B4: 'IF(A6="München","ja","nein")', B5: 'COUNTIF(A1:A4,"josé")', B6: 'A4<>"தமிழ்"', B7: 'A1<>A6' };
  await set(b, { ...Object.fromEntries(Object.entries(f).map(([a, x]) => [a, `=${x}`])), C1: '=A5="STRASSE"', C2: '=COUNTIF(A1:A6,"Strasse")', C3: '=COUNTIF(A1:A6,"~~x")' });
  assert.deepEqual(values(b, ...Object.keys(f)), [false, true, 2, 'ja', 2, false, true]);
  for (const a of ['C1', 'C2', 'C3']) assert.match(String(get(b, a)), /^unsupported/, a);
});

test('COUNTIF, SUMIF and RANK once per row use an index and give the same results as row by row', async () => {
  const n = 400;
  const text = (r) => ['t' + (r % 7), r % 11, String(r % 5), 'É' + (r % 3), 'Straße', r % 2 === 0, '10-20', 'T3'][r % 8];
  const cells = { Z1: 1 };
  for (let r = 1; r <= n; r++) Object.assign(cells, { [`A${r}`]: text(r), [`C${r}`]: (r * 37) % 101 });
  const b = await open({ S1: cells });
  const keys = ['t1', 'T3', 3, 0, '4', 'é2', '10-20', 'none'];
  const ask = {};
  for (let i = 0; i < 40; i++) {
    const k = keys[i % keys.length];
    const q = typeof k === 'number' ? k : `"${k}"`;
    // The array form looks at every row and never uses the index.
    Object.assign(ask, { [`E${i + 1}`]: `=COUNTIF($A$1:$A$${n},${q})`, [`F${i + 1}`]: `=SUMIFS($C$1:$C$${n},$A$1:$A$${n},${q},$C$1:$C$${n},">5")`, [`G${i + 1}`]: `=RANK(C${i + 1},$C$1:$C$${n})`, [`H${i + 1}`]: `=RANK(C${i + 1},$C$1:$C$${n},1)` });
  }
  await set(b, ask);
  const all = Array.from({ length: n }, (_, i) => [text(i + 1), ((i + 1) * 37) % 101]);
  const eq = (v, k) => (typeof v === 'number' ? v === Number(k) : typeof v === 'string' && (v.toLowerCase() === String(k).toLowerCase() || (/^\d$/.test(v) && v === String(k))));
  for (let i = 0; i < 40; i++) {
    const k = keys[i % keys.length];
    if (k === '10-20') {
      assert.equal(get(b, `E${i + 1}`), 50);
      continue;
    }
    const hits = all.filter(([v]) => eq(v, k));
    const x = all[i][1];
    const want = [hits.length, hits.reduce((s, [, c]) => s + (c > 5 ? c : 0), 0), all.filter(([, c]) => c > x).length + 1, all.filter(([, c]) => c < x).length + 1];
    assert.deepEqual(values(b, `E${i + 1}`, `F${i + 1}`, `G${i + 1}`, `H${i + 1}`), want, String(k));
  }
});

test('SEARCH with wildcards in a long text takes one pass', async () => {
  const b = await open({ S1: { A1: `${'a'.repeat(30_000)}xb`, Z1: 1 } });
  const t0 = performance.now();
  await set(b, { B1: '=SEARCH("*a*c",A1)', B2: '=SEARCH("a*c",A1)', B3: '=SEARCH("x?",A1)', B4: '=SEARCH("*x",A1)', B5: '=SEARCH("a*b",A1,5)', B6: '=SEARCH("~*",A1)' });
  assert.deepEqual(values(b, 'B1', 'B2', 'B3', 'B4', 'B5', 'B6'), ['#VALUE!', '#VALUE!', 30001, 1, 5, '#VALUE!']);
  assert.ok(performance.now() - t0 < 5000);
});

test('a calculation over its time limit stops: every formula is marked, the edit stays, later edits do not wait again', async () => {
  const cells = { A1: 1 };
  for (let r = 1; r <= 3000; r++) cells[`B${r}`] = [r === 1 ? 'A1+1' : `B${r - 1}+$A$1`, r + 1];
  const b = await open({ S1: cells });
  const plan = S.planEdit(b.m, { kind: 'setCells', sheetId: 's1', cells: [[0, 0, '2']] });
  S.applyEdit(b.m, plan);
  await b.m.calc.recalculate(plan, { sliceMs: 0, limitMs: 0 });
  assert.equal(b.m.calc.tooSlow, true);
  assert.deepEqual(values(b, 'A1', 'B1', 'B3000'), [2, 'stale:2', 'stale:3001']);
  b.edits.push(plan);
  b.m.calc.engine.recalc = () => assert.fail('not started again');
  await set(b, { A1: 3 });
  assert.equal(get(b, 'B1'), 'stale:2');
  assert.match(await sheetXml(await save(b)), /<c r="B1"><f>A1\+1<\/f><v>2<\/v>/);
});

test('undo and redo around a failed, a stopped and a restored calculation: never an old number without its mark', async () => {
  const cells = { A1: 1, B1: ['A1*2', 2], E1: 5, F1: ['E1*2', 10] };
  const look = (b) => values(b, 'A1', 'B1', 'F1');
  const redo = (b, e) => {
    S.applyEdit(b.m, e);
    b.edits.push(e);
  };
  const apply = (b, a, text) => {
    const { r, c } = at(a);
    const plan = S.planEdit(b.m, { kind: 'setCells', sheetId: 's1', cells: [[r, c, text]] });
    S.applyEdit(b.m, plan);
    b.edits.push(plan);
    return plan;
  };
  const failed = [[7, 'stale:2', 'stale:10'], [7, 14, 12], [1, 2, 10]];
  const check = async (b) => {
    assert.deepEqual(look(b), failed[0]);
    await set(b, { E1: '6' }); // calculates everything: the marks go
    assert.deepEqual(look(b), failed[1]);
    const later = undo(b);
    assert.deepEqual(look(b), failed[0], 'undo: the old numbers are marked again');
    redo(b, later);
    assert.deepEqual(look(b), failed[1]);
    undo(b);
    if (!b.edits.length) return;
    const first = undo(b);
    assert.deepEqual(look(b), failed[2]);
    redo(b, first);
    assert.deepEqual(look(b), failed[0]);
    await set(b, { E1: '6' });
    assert.deepEqual(look(b), failed[1]);
  };
  // a failure
  const b = await open({ S1: cells });
  const real = b.m.calc.engine.recalc;
  b.m.calc.engine.recalc = () => Promise.reject(new Error('test'));
  const plan = apply(b, 'A1', '7');
  await assert.rejects(b.m.calc.recalculate(plan), /test/);
  const { more } = b.m.calc.markAll(plan);
  assert.equal(more.length, 1);
  b.m.calc.engine.recalc = real;
  await check(b);
  // the time limit, then a hot exit
  const c = await open({ S1: cells });
  await c.m.calc.recalculate(apply(c, 'A1', '7'), { sliceMs: 0, limitMs: -1 });
  assert.equal(c.m.calc.tooSlow, true);
  assert.deepEqual(look(c), failed[0]);
  const again = await open(Buffer.from(await save(c)));
  again.m.calc.restoreMarks(c.m.calc.marks());
  await check(again);
  // while nothing is calculated any more
  await set(c, { E1: '6' });
  undo(c);
  assert.deepEqual(look(c), failed[0]);
  undo(c);
  assert.deepEqual(look(c), failed[2]);
});

test('one COUNTIF, LARGE and SMALL per row over the whole column stay fast and right', async () => {
  const n = 20_000;
  const cells = {};
  for (let r = 1; r <= n; r++) {
    cells[`A${r}`] = `t${r % 50}`;
    cells[`B${r}`] = [`COUNTIF($A$1:$A$${n},A${r})`, 0];
    if (r > 3000) continue;
    cells[`D${r}`] = (r * 7) % 3001;
    cells[`E${r}`] = [`LARGE($D$1:$D$3000,${r})`, 0];
    cells[`F${r}`] = [`SMALL($D$1:$D$3000,${r})`, 0];
  }
  const b = await open({ S1: cells });
  await set(b, { A1: 't2', D1: 0 });
  assert.equal(b.m.calc.tooSlow, false);
  assert.deepEqual(values(b, 'B1', 'B2', 'B20000', 'E1', 'E3000', 'F1', 'F3000'), [401, 401, 400, 3000, 0, 0, 3000]);
  assert.equal(get(b, 'B51'), 399);
  await set(b, { H1: '=LARGE(A1:A9,1)', H2: '=LARGE((D1:D3,D5),1)', H3: '=SMALL({3,1,2},2)', H4: '=LARGE(D1:D3,{1,2})', H5: '=LARGE(D1:D3,1/0)', H6: '=AGGREGATE(14,6,D1:D3,1)', H7: '=LARGE(D1:D3,4)' });
  assert.deepEqual(values(b, 'H1', 'H2', 'H3', 'H5', 'H6', 'H7'), ['#NUM!', 35, 2, '#DIV/0!', 21, '#NUM!']);
});

test('a range whose error is caught does not hide that another part of the formula is not certain', async () => {
  const b = await open({ S1: { A1: { e: '#N/A' }, A2: 5, Z1: 1 } });
  await set(b, { B1: '=CUBEVALUE("x")', B2: '=IFERROR(B1,1)+IFERROR(LARGE(A1:A2,1),0)', B3: '=IFERROR(B1,1)+IFERROR(RANK(5,A1:A2),0)' });
  for (const a of ['B2', 'B3']) assert.match(String(get(b, a)), /^unsupported/, a);
});
