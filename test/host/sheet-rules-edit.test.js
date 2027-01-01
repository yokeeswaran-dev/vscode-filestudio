// Host tests for cut and paste that moves cells, data validation rules and conditional format rules (xlsx, 0.2.5):
// message -> gate -> plan -> apply -> journal -> undo / redo -> save -> reopen, and what is refused.
'use strict';
const { test, beforeEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const { T, host, extensionUri, token, writeTmp, lastOf, waitFor } = require('./load-host');

host.createTestApi();
beforeEach(() => T.reset());

const rg = (r0, c0, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 });
const S1 = 'xl/worksheets/sheet1.xml';
let n = 0;
let editId = 100;

/** `patch`: changes the text of a part (what ExcelJS does not write). */
async function openBook(build, patch) {
  const wb = new ExcelJS.Workbook();
  build(wb.addWorksheet('Data'), wb);
  let bytes = Buffer.from(await wb.xlsx.writeBuffer());
  if (patch) {
    const zip = await JSZip.loadAsync(bytes);
    for (const [part, change] of Object.entries(patch)) zip.file(part, change(await zip.file(part).async('string')));
    bytes = await zip.generateAsync({ type: 'nodebuffer' });
  }
  const uri = writeTmp(`rules-${++n}.xlsx`, bytes);
  return open(uri);
}

async function open(uri) {
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, {}, token);
  const events = [];
  doc.onDidChange((e) => typeof e.undo === 'function' && events.push(e));
  const panel = T.createPanel();
  provider.resolveCustomEditor(doc, panel, token);
  panel.send({ type: 'ready' });
  await waitFor(() => lastOf(panel, 'init'), 5000, 'init');
  await waitFor(() => doc.model, 5000, 'model');
  return { uri, provider, doc, events, panel };
}

async function send(o, intent) {
  const id = ++editId;
  o.panel.send({ type: 'edit', editId: id, baseVersion: o.doc.versions.version, intent });
  return waitFor(() => o.panel.posted.find((m) => m.type === 'editResult' && m.editId === id), 5000, `editResult of ${intent.kind}`);
}
async function ok(o, intent) {
  const r = await send(o, intent);
  assert.equal(r.accepted, true, r.reason);
  return r;
}
async function no(o, intent, reason) {
  const before = o.events.length;
  const r = await send(o, intent);
  assert.equal(r.accepted, false, JSON.stringify(intent));
  assert.match(r.reason, reason);
  assert.equal(o.events.length, before);
}

const at = (o, r, c, sheet = 's1') => {
  const st = o.doc.model.cellState(sheet, r, c);
  return st.formula !== undefined ? `=${st.formula}` : st.value?.v;
};
const save = (o) => o.provider.saveCustomDocument(o.doc, token);
async function part(o, name = S1) {
  const zip = await JSZip.loadAsync(fs.readFileSync(o.uri.fsPath));
  return zip.file(name)?.async('string');
}
async function saved(o) {
  await save(o);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(fs.readFileSync(o.uri.fsPath));
  return wb;
}
/** What the grid and the model hold, to compare before and after undo. */
const snapshot = (o) => {
  const m = o.doc.model;
  const cells = [];
  for (const id of m.sheetOrder()) for (let r = 0; r < 14; r++) for (let c = 0; c < 10; c++) {
    const cell = [at(o, r, c, id), m.cellState(id, r, c).style, m.linkAt(id, r, c), m.noteAt(id, r, c)?.text];
    if (cell.some(Boolean)) cells.push([id, r, c, ...cell]);
  }
  const meta = m.getMeta().sheets.map((s) => [s.name, s.merges]);
  return JSON.stringify([cells, meta, m.definedNamesNow(), m.sheetOrder().map((id) => [m.objectsOf(id).conditionalFormats, m.objectsOf(id).validations])]);
};

// ===== cut and paste (moveCells) =====

const cut = (from, r, c, sheetId = 's1') => ({ kind: 'moveCells', sheetId, from, r, c });

const moveBook = () => openBook((ws, wb) => {
  ws.addRow([1, 2, { formula: 'A1+B1', result: 3 }]);
  ws.addRow([3, 4, { formula: 'SUM(A1:A3)', result: 9 }]);
  ws.addRow([5, 6, { formula: '$A$1*2', result: 2 }]);
  ws.getCell('A1').font = { bold: true };
  ws.getCell('A1').note = 'a note';
  ws.getCell('B2').value = { text: 'site', hyperlink: 'https://x.example/' };
  ws.getCell('H9').value = 'old';
  ws.getCell('A5').value = 'title';
  ws.mergeCells('A5:B5');
  ws.addConditionalFormatting({ ref: 'A1:A3', rules: [{ type: 'cellIs', operator: 'greaterThan', formulae: [2], priority: 1, style: { font: { color: { argb: 'FFFF0000' } } } }] });
  ws.getCell('B1').dataValidation = { type: 'whole', operator: 'between', formulae: [1, 9], allowBlank: true, showErrorMessage: true };
  const two = wb.addWorksheet('Two');
  two.getCell('A1').value = { formula: 'Data!A1*10', result: 10 };
  two.getCell('A2').value = { formula: 'SUM(Data!A1:B3)', result: 21 };
  wb.definedNames.add('Data!$A$1', 'Start');
});

test('cut: cells, formulas of every sheet, names, format, note, link, merge and rules move; one undo step; saved and opened again', async () => {
  const o = await moveBook();
  const before = snapshot(o);
  await ok(o, cut(rg(0, 0, 4, 1), 5, 6)); // A1:B5 -> G6:H10
  assert.equal(o.events.length, 1);
  assert.deepEqual([at(o, 0, 0), at(o, 5, 6), at(o, 6, 7), at(o, 8, 7), at(o, 9, 6)], [undefined, 1, 'site', undefined, 'title']);
  assert.deepEqual([0, 1, 2].map((r) => at(o, r, 2)), ['=G6+H6', '=SUM(G6:G8)', '=$G$6*2']);
  assert.deepEqual([at(o, 0, 0, 's2'), at(o, 1, 0, 's2')], ['=Data!G6*10', '=SUM(Data!G6:H8)']);
  assert.equal(o.doc.model.noteAt('s1', 5, 6)?.text, 'a note');
  assert.equal(o.doc.model.noteAt('s1', 0, 0), undefined);
  assert.equal(o.doc.model.linkAt('s1', 6, 7), 'https://x.example/');
  const after = snapshot(o);
  await o.events[0].undo();
  assert.equal(snapshot(o), before);
  await o.events[0].redo();
  assert.equal(snapshot(o), after);
  const ws = (await saved(o)).getWorksheet('Data');
  assert.deepEqual([ws.getCell('G6').value, ws.getCell('C1').formula, ws.getCell('C1').result, ws.getCell('H7').value.hyperlink], [1, 'G6+H6', 3, 'https://x.example/']);
  assert.equal(ws.getCell('G6').font.bold, true);
  assert.equal(ws.getCell('A1').font?.bold, undefined);
  assert.equal(ws.getCell('G10').isMerged && ws.getCell('H10').isMerged, true);
  assert.equal(ws.getCell('A5').isMerged, false);
  assert.equal(ws.getCell('G6').note.texts.at(-1).text, 'a note');
  const xml = await part(o);
  assert.match(xml, /<conditionalFormatting sqref="G6:G8">/);
  assert.match(xml, /<dataValidation [^>]*sqref="H6"/);
  assert.match(await part(o, 'xl/workbook.xml'), /Data!\$G\$6/);
  const again = await open(o.uri);
  assert.equal(snapshot(again).length > 0, true);
  assert.equal(at(again, 0, 2), '=G6+H6');
  await o.events[0].undo();
  assert.equal(snapshot(o), before);
  await save(o);
  const back = await open(o.uri);
  assert.equal(at(back, 0, 2), '=A1+B1');
  assert.equal(back.doc.model.noteAt('s1', 0, 0)?.text, 'a note');
});

test('cut: the new place overlaps the old one, in every direction', async () => {
  for (const [r, c] of [[1, 0], [0, 1], [2, 1], [1, 2]]) {
    const o = await openBook((ws) => {
      for (let y = 0; y < 5; y++) for (let x = 0; x < 5; x++) ws.getCell(y + 1, x + 1).value = y * 10 + x;
    });
    const from = rg(1, 1, 3, 3);
    await ok(o, cut(from, r, c));
    const want = (y, x) => {
      const [sy, sx] = [y - r + 1, x - c + 1];
      if (y >= r && y <= r + 2 && x >= c && x <= c + 2) return sy * 10 + sx;
      return y >= 1 && y <= 3 && x >= 1 && x <= 3 ? undefined : y * 10 + x;
    };
    const wb = await saved(o);
    for (let y = 0; y < 5; y++) for (let x = 0; x < 5; x++) {
      assert.equal(at(o, y, x), want(y, x), `${r},${c}: ${y},${x}`);
      assert.equal(wb.getWorksheet('Data').getCell(y + 1, x + 1).value ?? undefined, want(y, x));
    }
  }
});

test('cut: only a part of a rule moves; the results are calculated', async () => {
  const o = await moveBook();
  await ok(o, cut(rg(1, 0), 11, 0)); // A2 -> A12
  assert.equal(at(o, 1, 2), '=SUM(A1:A3)');
  const c2 = o.doc.model.cellState('s1', 1, 2);
  assert.equal(c2.value.v, 6, 'A2 is empty now');
  await save(o);
  assert.match(await part(o), /<conditionalFormatting sqref="[^"]*A12[^"]*">/);
  // Moved on to it again, then a normal edit and rows above: the saved file is right after several steps.
  await ok(o, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 });
  await ok(o, cut(rg(1, 0, 1, 1), 1, 5));
  await ok(o, { kind: 'setCells', sheetId: 's1', cells: [[1, 5, '100']] });
  const ws = (await saved(o)).getWorksheet('Data');
  assert.deepEqual([ws.getCell('C2').formula, ws.getCell('C2').result, ws.getCell('F2').value], ['F2+G2', 102, 100]);
  while (o.events.length) await o.events.pop().undo();
  await save(o);
  assert.equal(at(await open(o.uri), 0, 2), '=A1+B1');
});

test('cut: what is refused, with the reason; nothing changes', async () => {
  const o = await moveBook();
  await no(o, cut(rg(1, 1), 0, 0), /used by formulas/); // over A1
  await no(o, cut(rg(4, 0), 8, 0), /merged cell/);
  await no(o, cut(rg(0, 0, 1, 0), 1048575, 0), /past the end/);
  await ok(o, cut(rg(0, 0), 0, 0)); // the same place: nothing to undo
  assert.equal(o.events.length, 0);
  const t = await openBook((ws) => {
    ws.addTable({ name: 'T', ref: 'A1', headerRow: true, columns: [{ name: 'h' }, { name: 'k' }], rows: [[1, 2], [3, 4]] });
    ws.getCell('F1').value = { richText: [{ text: 'a' }, { text: 'b', font: { bold: true } }] };
  });
  await no(t, cut(rg(0, 0, 2, 1), 5, 5), /whole table/);
  await no(t, cut(rg(0, 0), 5, 5), /table/i);
  await no(t, cut(rg(0, 5), 5, 5), /mixed formatting/);
  await ok(t, cut(rg(1, 0), 8, 8)); // a cell of the body can go
  const p = await openBook((ws) => {
    ws.addRow([1]);
    ws.protect('x', {});
  });
  await no(p, cut(rg(0, 0), 5, 5), /protected/);
  for (const bad of [{ from: undefined }, { from: rg(0, 0, -1, 0) }, { r: -1 }, { c: 16384 }, { sheetId: 7 }]) {
    assert.equal(host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent: { ...cut(rg(0, 0), 1, 1), ...bad } }, 'sheet').ok, false, JSON.stringify(bad));
  }
  assert.equal(host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent: cut(rg(0, 0), 1, 1, 'csv') }, 'csv').ok, true);
  assert.equal(host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent: cut(rg(0, 0), -1, 1, 'csv') }, 'csv').ok, false);
});

// ===== data validation =====

const rule = (type, values, more = {}) => ({ type, values, blank: true, error: { style: 'stop', title: '', text: '' }, ...more });
const validate = (ranges, r, sheetId = 's1') => ({ kind: 'validation', sheetId, ranges, rule: r });
const type = (r, c, text) => ({ kind: 'setCells', sheetId: 's1', cells: [[r, c, text]] });
const rulesOf = (o, id = 's1') => (o.doc.model.sheetMeta(id).rules ?? []).map((v) => ({ ...v, ranges: v.ranges.map((g) => `${g.r0},${g.c0}:${g.r1},${g.c1}`).join(' ') }));
const dvXml = async (o) => ((await part(o)).match(/<dataValidation\s[\s\S]*?(?:<\/dataValidation>|\/>)/g) ?? []).map((x) => x.replace(/ xr:uid="[^"]*"/, ''));

test('validation: every type is made, saved, opened again, undone; the panel gets the rules', async () => {
  const o = await openBook((ws, wb) => {
    ws.addRow([1, 2, 3]);
    wb.addWorksheet('Two').getCell('A1').value = 'red';
  });
  const r = await ok(o, validate([rg(0, 0, 9, 0)], rule('list', ['red, green ,"blue"'], { prompt: { title: 'Colour', text: 'Pick\none' } })));
  assert.equal(r.sheets[0].rules.length, 1);
  assert.deepEqual(r.sheets[0].validations[0].values, ['red', 'green', '"blue"']);
  await ok(o, validate([rg(0, 1, 9, 1)], rule('whole', ['1', '10'], { operator: 'between', error: { style: 'stop', title: 'Wrong', text: 'From 1 to 10 & <more>' } })));
  await ok(o, validate([rg(0, 2, 9, 2)], rule('decimal', ['=$B$1'], { operator: 'greaterThan', blank: false })));
  await ok(o, validate([rg(0, 3, 9, 3)], rule('date', ['2026-01-01', '2026-12-31'], { operator: 'notBetween' })));
  await ok(o, validate([rg(0, 4, 9, 4)], rule('time', ['08:30'], { operator: 'lessThanOrEqual' })));
  await ok(o, validate([rg(0, 5, 9, 5)], rule('textLength', ['5'], { operator: 'lessThan', error: undefined })));
  await ok(o, validate([rg(0, 6, 9, 6)], rule('custom', ['=ISNUMBER(G1)'], { error: { style: 'warning', title: '', text: '' } })));
  await ok(o, validate([rg(0, 7, 9, 7)], rule('list', ['=Two!$A$1:$A$3'], { noButton: true })));
  const shown = rulesOf(o);
  assert.deepEqual(shown.map((v) => [v.type, v.operator, v.values, v.relative]), [
    ['list', undefined, ['red,green,"blue"'], undefined], ['whole', 'between', ['1', '10'], undefined], ['decimal', 'greaterThan', ['=$B$1'], undefined],
    ['date', 'notBetween', ['2026-01-01', '2026-12-31'], undefined], ['time', 'lessThanOrEqual', ['08:30'], undefined], ['textLength', 'lessThan', ['5'], undefined],
    ['custom', undefined, ['=ISNUMBER(G1)'], true], ['list', undefined, ['=Two!$A$1:$A$3'], undefined],
  ]);
  await save(o);
  assert.deepEqual(rulesOf(await open(o.uri)), shown, 'the file says the same');
  const xml = await dvXml(o);
  assert.equal(xml.length, 8);
  assert.match(xml[0], /promptTitle="Colour" prompt="Pick&#10;one" sqref="A1:A10"><formula1>"red,green,""blue"""<\/formula1>/);
  assert.match(await part(o), /<dataValidations count="8">/);
  const wb = await saved(o);
  assert.equal(wb.getWorksheet('Data').getCell('B3').dataValidation.error, 'From 1 to 10 & <more>');
  await no(o, type(1, 1, '11'), /^Wrong: From 1 to 10/);
  for (let k = 0; k < 8; k++) await o.events[7 - k].undo();
  assert.deepEqual(rulesOf(o), []);
  await save(o);
  assert.deepEqual(await dvXml(o), []);
  await o.events[0].redo();
  assert.equal(rulesOf(o).length, 1);
});

test('validation: a wrong value is refused, also in a pasted block; a right one is not; Delete and formulas are free', async () => {
  const o = await openBook((ws) => {
    ws.getCell('J1').value = 'North';
    ws.getCell('J2').value = 'South';
    ws.getCell('J3').value = 7;
    ws.getCell('K1').value = 100;
  });
  const col = (c, r) => ok(o, validate([rg(0, c, 9, c)], r));
  await col(0, rule('list', ['red,Green,5']));
  await col(1, rule('list', ['=$J$1:$J$3']));
  await col(2, rule('whole', ['1', '=$K$1'], { operator: 'between', blank: false }));
  await col(3, rule('date', ['2026-01-01'], { operator: 'greaterThanOrEqual' }));
  await col(4, rule('textLength', ['3'], { operator: 'lessThanOrEqual' }));
  await col(5, rule('custom', ['=AND(F1>10,F1<K$1)']));
  await col(6, rule('time', ['12:00'], { operator: 'lessThan' }));
  for (const [c, good, bad] of [
    [0, ['red', 'Green', '5'], ['green', 'blue', '6', 'TRUE']],
    [1, ['north', 'South', '7'], ['West', '8']],
    [2, ['1', '100', '=1000'], ['0', '101', '1.5', 'text']],
    [3, ['2026-01-01', '1/2/2027'], ['2025-12-31', 'soon']],
    [4, ['abc', '123', "'12"], ['abcd', '1234']],
    [5, ['11', '99'], ['10', '100']],
    [6, ['11:59'], ['12:00', '13:00']],
  ]) {
    for (const x of bad) await no(o, type(4, c, x), /./);
    for (const x of good) await ok(o, type(4, c, x));
  }
  await no(o, type(4, 0, 'pink'), /^Only these values can be here: red,Green,5\.$/);
  await no(o, type(4, 2, 'x'), /^Only a whole number between 1 and =\$K\$1 can be here\.$/);
  await no(o, type(4, 2, ''), /whole number/); // an empty cell is not allowed
  await ok(o, { kind: 'clear', sheetId: 's1', ranges: [rg(4, 2)], what: 'contents' });
  await ok(o, type(4, 0, ''));
  const r = await send(o, { kind: 'setCells', sheetId: 's1', cells: [[0, 0, 'red'], [1, 0, 'pink'], [2, 0, 'cyan'], [3, 0, '']] });
  assert.equal(r.accepted, false);
  assert.deepEqual(r.where, ['Data!A2', 'Data!A3']);
  await ok(o, { kind: 'setCells', sheetId: 's1', cells: [[0, 0, 'red'], [1, 0, 'Green'], [2, 0, ''], [2, 2, '']] });
});

test('validation: a warning asks, and the answer decides', async () => {
  const o = await openBook((ws) => ws.addRow([1]));
  await ok(o, validate([rg(0, 0)], rule('whole', ['5'], { operator: 'lessThan', error: { style: 'warning', title: 'Big', text: 'Are you sure?' } })));
  await no(o, type(0, 0, '9'), /Cancelled/);
  host.createTestApi().answer('validation', 'Keep');
  await ok(o, type(0, 0, '9'));
  assert.equal(at(o, 0, 0), 9);
  // Any value, with a message only: nothing is refused, an empty cell neither.
  await ok(o, validate([rg(0, 0)], { type: 'none', values: [], blank: false, prompt: { title: '', text: 'Hello' } }));
  await ok(o, type(0, 0, 'x'));
  await ok(o, type(0, 0, ''));
  await no(o, validate([rg(0, 0)], { type: 'none', values: [], blank: true }), /./);
  await save(o);
  assert.deepEqual(rulesOf(await open(o.uri)), [{ ranges: '0,0:0,0', type: 'none', values: [], blank: false, prompt: { title: '', text: 'Hello' } }]);
});

test('validation: a new rule takes its cells from the others; relative formulas stay right; Clear; an unchanged rule is no edit', async () => {
  const o = await openBook((ws) => {
    ws.addRow([1]);
    for (let r = 1; r <= 6; r++) ws.getCell(r, 1).dataValidation = { type: 'whole', operator: 'greaterThan', formulae: [0], allowBlank: true, showErrorMessage: true };
  }, { [S1]: (xml) => xml.replace(/<dataValidations[\s\S]*<\/dataValidations>/, '<dataValidations count="2"><dataValidation type="custom" allowBlank="1" showErrorMessage="1" sqref="A1:A6" xr:uid="{1}" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"><formula1>A1&gt;C1</formula1></dataValidation><dataValidation type="none" showInputMessage="1" prompt="hello" sqref="C1"/></dataValidations>') });
  assert.deepEqual(rulesOf(o).map((v) => [v.type, v.ranges, v.values]), [['custom', '0,0:5,0', ['=A1>C1']], ['none', '2,2:2,2'.replace(/2,2/g, '0,2'), []]]);
  await ok(o, validate([rg(0, 0, 2, 0)], rule('whole', ['1'], { operator: 'equal' })));
  assert.deepEqual(rulesOf(o).map((v) => [v.type, v.ranges, v.values]), [['custom', '3,0:5,0', ['=A4>C4']], ['none', '0,2:0,2', []], ['whole', '0,0:2,0', ['1']]]);
  const n = o.events.length;
  await ok(o, validate([rg(0, 0, 2, 0)], rule('whole', ['1'], { operator: 'equal' })));
  await ok(o, validate([rg(8, 8)], null));
  assert.equal(o.events.length, n, 'nothing changed');
  await save(o);
  assert.deepEqual((await dvXml(o)).length, 3);
  await ok(o, validate([rg(0, 0, 20, 5)], null));
  assert.deepEqual(rulesOf(o), []);
  await save(o);
  assert.doesNotMatch(await part(o), /dataValidation/);
  await o.events.pop().undo();
  await ok(o, { kind: 'insertRows', sheetId: 's1', at: 0, count: 2 });
  await save(o);
  assert.deepEqual(rulesOf(await open(o.uri)).map((v) => [v.type, v.ranges, v.values]), [['custom', '5,0:7,0', ['=A6>C6']], ['none', '2,2:2,2', []], ['whole', '2,0:4,0', ['1']]]);
});

test('validation: what is refused, with the reason', async () => {
  const o = await openBook((ws) => ws.addRow([1]));
  const bad = (r, reason) => no(o, validate([rg(0, 0)], r), reason);
  await bad(rule('list', [' , ']), /Type the values/);
  await bad(rule('list', ['x'.repeat(256)]), /255 characters/);
  await bad(rule('list', ['=A1:B2']), /one column or one row/);
  await bad(rule('whole', ['1.5', '2']), /not a whole number/);
  await bad(rule('whole', ['5']), /both values/);
  await bad(rule('whole', ['5', '2']), /must not be greater/);
  await bad(rule('date', ['soon'], { operator: 'equal' }), /not a date/);
  await bad(rule('time', ['25:00'], { operator: 'equal' }), /not a time/);
  await bad(rule('textLength', ['-1'], { operator: 'equal' }), /whole number/);
  await bad(rule('custom', ['=SUM(']), /formula/i);
  await bad(rule('whole', ['1', '2'], { error: { style: 'stop', title: 'x'.repeat(33), text: '' } }), /32 characters/);
  await bad(rule('whole', ['1', '2'], { prompt: { title: '', text: 'x'.repeat(256) } }), /255 characters/);
  const shape = (r) => host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent: { ...validate([rg(0, 0)], rule('list', ['a'])), ...r } }, 'sheet').ok;
  assert.equal(shape({}), true);
  assert.equal(shape({ rule: null }), true);
  for (const x of [{ ranges: [] }, { rule: undefined }, { rule: rule('any', ['a']) }, { rule: rule('list', [5]) }, { rule: rule('list', ['a'], { operator: 'x' }) }, { rule: rule('list', ['a'], { error: null }) }, { rule: rule('list', ['a'], { blank: 1 }) }, { rule: rule('list', ['a', 'b', 'c']) }]) assert.equal(shape(x), false, JSON.stringify(x));
  const p = await openBook((ws) => {
    ws.addRow([1]);
    ws.protect('x', {});
  });
  await no(p, validate([rg(0, 0)], rule('list', ['a'])), /protected/);
  const x14 = await openBook((ws) => ws.addRow([1]), { [S1]: (xml) => xml.replace('</worksheet>', '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list"><x14:formula1><xm:f>Two!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>B1:B5</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>') });
  await no(x14, validate([rg(0, 0, 0, 1)], rule('list', ['a'])), /only Excel can change/);
  await ok(x14, validate([rg(0, 0)], rule('list', ['a'])));
  await save(x14);
  assert.match(await part(x14), /x14:dataValidation /, 'the other rule stays');
});

// ===== conditional formats =====

const RED = { fill: 'FFFFC7CE', color: 'FF9C0006' };
const format = (ranges, r, at_ = -1) => ({ kind: 'condFormat', sheetId: 's1', at: at_, ranges, rule: r });
const formatsOf = (o) => (o.doc.model.sheetMeta('s1').formats ?? []).map((v) => [v.at, v.ranges.map((g) => `${g.r0},${g.c0}:${g.r1},${g.c1}`).join(' '), v.type, v.input]);
const cfXml = async (o) => (await part(o)).match(/<conditionalFormatting[\s\S]*?<\/conditionalFormatting>/g) ?? [];
/** What the rules draw on a cell: fill, text colour, bar, icon. */
const paint = (o, r, c) => {
  const m = o.doc.model;
  const { rows } = m.getRows(0, r, r + 1);
  const cf = rows[0]?.cells.find((x) => x.c === c)?.cf;
  if (!cf) return undefined;
  const st = cf.s === undefined ? {} : m.getMeta().styles[cf.s];
  return { ...(st.fill ? { fill: st.fill } : {}), ...(st.font?.color ? { color: st.font.color } : {}), ...(cf.bar ? { bar: true } : {}), ...(cf.icon ? { icon: cf.icon.index } : {}) };
};

test('conditional format: every kind is made, drawn, saved and opened again with the same drawing', async () => {
  const o = await openBook((ws) => {
    for (let k = 1; k <= 10; k++) ws.addRow([k, k, `item ${k}`, k % 3, k, k, k, k, k, k]);
  });
  const col = (c) => [rg(0, c, 9, c)];
  const kinds = [
    { type: 'cellIs', operator: 'greaterThan', values: ['8'], look: RED },
    { type: 'cellIs', operator: 'between', values: ['=$A$2', '3'], look: { bold: true, italic: true, color: 'FF0070C0' } },
    { type: 'beginsWith', text: 'item 1', look: RED },
    { type: 'duplicateValues', look: RED },
    { type: 'top10', rank: 20, percent: true, bottom: true, look: RED },
    { type: 'aboveAverage', look: RED },
    { type: 'colorScale', colors: ['FFF8696B', 'FFFFEB84', 'FF63BE7B'] },
    { type: 'dataBar', colors: ['FF638EC6'] },
    { type: 'iconSet', icons: '3Arrows', reverse: true },
    { type: 'cellIs', operator: 'equal', values: ['=B1'], look: RED },
  ];
  for (const [c, r] of kinds.entries()) await ok(o, format(col(c), r));
  const drawn = () => kinds.map((_, c) => Array.from({ length: 10 }, (_x, r) => paint(o, r, c)));
  const all = drawn();
  const hits = all.map((list) => list.map((x, k) => (x ? k + 1 : 0)).filter(Boolean).join());
  assert.deepEqual(hits, ['9,10', '2,3', '1,10', '1,2,3,4,5,6,7,8,9,10', '1,2', '6,7,8,9,10', '1,2,3,4,5,6,7,8,9,10', '1,2,3,4,5,6,7,8,9,10', '1,2,3,4,5,6,7,8,9,10', '1,2,3,4,5,6,7,8,9,10']);
  assert.deepEqual(all[0][9], { fill: '#FFC7CE', color: '#9C0006' });
  assert.deepEqual([all[6][0].fill, all[6][9].fill, all[8][0].icon, all[8][9].icon], ['#F8696B', '#63BE7B', 2, 0]);
  await save(o);
  const list = formatsOf(o);
  assert.deepEqual(list.map((x) => x[3]).reverse(), kinds.map(({ look, ...x }) => x), 'the last one made is the first rule; the list has what was typed');
  const again = await open(o.uri);
  assert.deepEqual(kinds.map((_, c) => Array.from({ length: 10 }, (_x, r) => paint(again, r, c))), all);
  assert.deepEqual(formatsOf(again).map((x) => x.slice(1)), list.map((x) => x.slice(1)));
  while (o.events.length) await o.events.pop().undo();
  assert.deepEqual(formatsOf(o), []);
  assert.equal(paint(o, 9, 0), undefined);
  await save(o);
  assert.deepEqual(await cfXml(o), []);
});

test('conditional format: date rules are drawn by the date of today', async () => {
  const day = 86400000;
  const now = new Date();
  const today = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate());
  const o = await openBook((ws) => {
    for (let k = -45; k <= 45; k++) ws.addRow([new Date(today + k * day + 3600000), 'text']);
  });
  const sunday = -now.getDay();
  const monthOf = (k) => new Date(today + k * day).getUTCFullYear() * 12 + new Date(today + k * day).getUTCMonth() - now.getFullYear() * 12 - now.getMonth();
  const want = {
    yesterday: (k) => k === -1, today: (k) => k === 0, tomorrow: (k) => k === 1, last7Days: (k) => k <= 0 && k > -7,
    lastWeek: (k) => k >= sunday - 7 && k < sunday, thisWeek: (k) => k >= sunday && k < sunday + 7, nextWeek: (k) => k >= sunday + 7 && k < sunday + 14,
    lastMonth: (k) => monthOf(k) === -1, thisMonth: (k) => monthOf(k) === 0, nextMonth: (k) => monthOf(k) === 1,
  };
  for (const [period, match] of Object.entries(want)) {
    await ok(o, format([rg(0, 0, 90, 1)], { type: 'timePeriod', period, look: RED }));
    for (let k = -45; k <= 45; k++) assert.equal(!!paint(o, k + 45, 0), match(k), `${period}: ${k} days`);
    assert.equal(paint(o, 45, 1), undefined);
    await o.events.pop().undo();
  }
  await ok(o, format([rg(0, 0, 90, 0)], { type: 'timePeriod', period: 'lastWeek', look: RED }));
  await save(o);
  assert.match((await cfXml(o))[0], /timePeriod="lastWeek"><formula>AND\(TODAY\(\)-ROUNDDOWN\(A1,0\)&gt;=/);
});

test('conditional format: a rule is changed and deleted, others keep their place and format; undo and redo', async () => {
  const o = await openBook((ws) => {
    for (let k = 1; k <= 6; k++) ws.addRow([k, k]);
    ws.addConditionalFormatting({ ref: 'A1:A6', rules: [
      { type: 'cellIs', operator: 'greaterThan', formulae: [4], priority: 1, style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FF00FF00' } }, border: { top: { style: 'thin' } } } },
      { type: 'expression', formulae: ['$B1>2'], priority: 2, style: { font: { bold: true } } },
    ] });
    ws.addConditionalFormatting({ ref: 'B1:B6', rules: [{ type: 'colorScale', priority: 3, cfvo: [{ type: 'num', value: 2 }, { type: 'max' }], color: [{ argb: 'FFFFFFFF' }, { argb: 'FFFF0000' }] }] });
  });
  assert.deepEqual(formatsOf(o).map((x) => [x[0], x[2], x[3]]), [[0, 'cellIs', { type: 'cellIs', operator: 'greaterThan', values: ['4'] }], [1, 'expression', undefined], [2, 'colorScale', undefined]]);
  const before = JSON.stringify(formatsOf(o));
  // Without a look the rule keeps its own one, also the border that FileStudio does not make.
  await ok(o, format([rg(0, 0, 5, 0)], { type: 'cellIs', operator: 'lessThan', values: ['2'] }, 0));
  assert.equal(paint(o, 0, 0)?.fill, '#00FF00');
  assert.equal(paint(o, 5, 0)?.fill, undefined);
  await save(o);
  assert.match(await part(o), /<cfRule type="cellIs" dxfId="0" priority="1" operator="lessThan"><formula>2<\/formula>/);
  await no(o, format([rg(0, 0, 5, 0)], { type: 'cellIs', operator: 'lessThan', values: ['2'], look: RED }, 1), /made in Excel/);
  await ok(o, format([], null, 1));
  assert.deepEqual(formatsOf(o).map((x) => x[0]), [0, 2]);
  await ok(o, format([], null, 2));
  await ok(o, format([rg(0, 1, 5, 1), rg(2, 1, 3, 2)], { type: 'top10', rank: 1, look: RED }));
  assert.deepEqual(formatsOf(o).map((x) => x[1]), ['0,1:5,1 2,2:3,2', '0,0:5,0']);
  await save(o);
  const xml = (await cfXml(o)).join('');
  assert.doesNotMatch(xml, /expression|colorScale/);
  assert.match(xml, /<conditionalFormatting sqref="B1:B6 C3:C4"><cfRule type="top10" dxfId="\d+" priority="1" rank="1"\/>/);
  const n = o.events.length;
  await ok(o, format([rg(0, 0, 5, 0)], { type: 'cellIs', operator: 'lessThan', values: ['2'] }, 0));
  assert.equal(o.events.length, n, 'nothing changed');
  await no(o, format([], null, 7), /not there/);
  while (o.events.length) await o.events.pop().undo();
  assert.equal(JSON.stringify(formatsOf(o)), before);
  await save(o);
  assert.match(await part(o), /<cfvo type="num" val="2"\/>/);
});

test('conditional format: an old list of rules is refused; rows above and a cut keep the rules right', async () => {
  const o = await openBook((ws) => {
    for (let k = 1; k <= 6; k++) ws.addRow([k]);
  });
  const old = o.doc.versions.version;
  await ok(o, format([rg(0, 0, 5, 0)], { type: 'cellIs', operator: 'equal', values: ['=A1'], look: RED }));
  const id = ++editId;
  o.panel.send({ type: 'edit', editId: id, baseVersion: old, intent: format([], null, 0) });
  const r = await waitFor(() => o.panel.posted.find((m) => m.type === 'editResult' && m.editId === id), 5000, 'editResult');
  assert.deepEqual([r.accepted, r.code], [false, 'stale']);
  await ok(o, { kind: 'insertRows', sheetId: 's1', at: 0, count: 3 });
  assert.deepEqual(formatsOf(o)[0].slice(1), ['3,0:8,0', 'cellIs', { type: 'cellIs', operator: 'equal', values: ['=A4'] }]);
  await ok(o, cut(rg(3, 0, 8, 0), 3, 4));
  await ok(o, format([rg(3, 4, 8, 4)], { type: 'iconSet', icons: '5Arrows' }));
  await save(o);
  const again = await open(o.uri);
  assert.deepEqual(formatsOf(again).map((x) => x.slice(1)), formatsOf(o).map((x) => x.slice(1)));
});

test('conditional format: what is refused, with the reason', async () => {
  const o = await openBook((ws) => ws.addRow([1]));
  const bad = (r, reason) => no(o, format([rg(0, 0)], r), reason);
  await bad({ type: 'cellIs', operator: 'equal', values: ['1'] }, /colour or a text style/);
  await bad({ type: 'cellIs', operator: 'equal', values: ['1'], look: {} }, /colour or a text style/);
  await bad({ type: 'cellIs', operator: 'between', values: ['1'], look: RED }, /both values/);
  await bad({ type: 'cellIs', operator: 'equal', values: ['=SUM('], look: RED }, /formula/i);
  await bad({ type: 'containsText', text: '', look: RED }, /Type a text/);
  await bad({ type: 'top10', rank: 0, look: RED }, /1 to 1000/);
  await bad({ type: 'top10', rank: 101, percent: true, look: RED }, /1 to 100\./);
  await bad({ type: 'iconSet', icons: '3Stars' }, /./);
  await bad({ type: 'timePeriod', period: 'never', look: RED }, /./);
  await bad({ type: 'colorScale', colors: ['FF000000'] }, /./);
  const shape = (x) => host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent: { ...format([rg(0, 0)], { type: 'top10', rank: 1, look: RED }), ...x } }, 'sheet').ok;
  assert.equal(shape({}), true);
  assert.equal(shape({ at: 3, rule: null }), true);
  for (const x of [{ at: -2 }, { at: 1.5 }, { ranges: [] }, { rule: { type: 'expression' } }, { rule: { type: 'top10', look: { fill: 'red' } } }, { rule: { type: 'dataBar', colors: ['x"y'] } }, { rule: { type: 'top10', rank: -1 } }, { rule: undefined }]) assert.equal(shape(x), false, JSON.stringify(x));
  const p = await openBook((ws) => {
    ws.addRow([1]);
    ws.protect('x', {});
  });
  await no(p, format([rg(0, 0)], { type: 'dataBar', colors: ['FF638EC6'] }), /protected/);
});

// ===== review of the cut and the rules =====

const linksIn = (html) => ({ [S1]: (xml) => xml.replace(/<hyperlinks>[\s\S]*<\/hyperlinks>/, '').replace('<pageMargins', `<hyperlinks>${html}</hyperlinks><pageMargins`) });

test('cut: a cell with a link keeps its value of every type, its format and its ScreenTip', async () => {
  const o = await openBook((ws) => {
    ws.getCell('A1').value = 5;
    ws.getCell('A2').value = new Date(Date.UTC(2026, 4, 5));
    ws.getCell('A3').value = true;
    ws.getCell('A4').value = { error: '#N/A' };
    ws.getCell('A5').value = 'text';
    ws.getCell('D5').value = 'old';
  }, linksIn([1, 2, 3, 4, 5].map((r) => `<hyperlink ref="A${r}" location="Data!B${r}" tooltip="tip ${r}"/>`).join('') + '<hyperlink ref="D5" location="Data!C1" tooltip="old tip"/>'));
  await ok(o, cut(rg(0, 0, 4, 0), 0, 3));
  assert.deepEqual([0, 1, 2, 3, 4].map((r) => [at(o, r, 0), at(o, r, 3)]), [[undefined, 5], [undefined, 46147], [undefined, true], [undefined, '#N/A'], [undefined, 'text']]);
  await save(o);
  const xml = await part(o);
  assert.match(xml, /<c r="D2" s="\d+"><v>46147<\/v><\/c>/);
  assert.match(xml, /<c r="D3" t="b"><v>1<\/v><\/c>/);
  assert.match(xml, /<c r="D4" t="e"><v>#N\/A<\/v><\/c>/);
  assert.doesNotMatch(xml, /<c r="A\d"[^>]*><v>/);
  const tips = [...xml.matchAll(/<hyperlink ref="([^"]*)" location="([^"]*)" tooltip="([^"]*)"\/>/g)].map((m) => m.slice(1)).sort();
  assert.deepEqual(tips, [1, 2, 3, 4, 5].map((r) => [`D${r}`, `Data!B${r}`, `tip ${r}`]));
});

test('cut: rich text with a link is refused; a formula in a cell with a link moves with its link', async () => {
  const rich = await openBook((ws) => {
    ws.getCell('A1').value = { richText: [{ text: 'a' }, { text: 'b', font: { bold: true } }] };
  }, linksIn('<hyperlink ref="A1" location="Data!B1"/>'));
  await no(rich, cut(rg(0, 0), 5, 5), /mixed formatting/);
  const o = await openBook((ws) => {
    ws.addRow([1, { formula: 'A1+1', result: 2 }, 3]);
  }, linksIn('<hyperlink ref="B1" location="Data!C1"/>'));
  await ok(o, cut(rg(0, 1), 5, 5));
  await ok(o, cut(rg(0, 0), 7, 0)); // the formula uses A1
  await save(o);
  const xml = await part(o);
  assert.match(xml, /<c r="F6"[^>]*><f>A8\+1<\/f><v>2<\/v><\/c>/);
  assert.match(xml, /<hyperlink ref="F6" location="Data!C1"\/>/);
});

test('cut: to a far place it follows the size rule of the other edits', async () => {
  const o = await openBook((ws) => ws.addRow([1, 2]));
  await no(o, cut(rg(0, 0), 1048575, 16383), /too large/);
  await ok(o, cut(rg(0, 0), 5000, 3));
});

test('conditional format: a rule on whole columns is made, changed and deleted', async () => {
  const o = await openBook((ws) => ws.addRow([1, 2]));
  const all = [rg(0, 0, 1048575, 0)];
  await ok(o, format(all, { type: 'duplicateValues', look: RED }));
  await ok(o, format(all, { type: 'uniqueValues', look: RED }, 0));
  await save(o);
  assert.match(await part(o), /<conditionalFormatting sqref="A1:A1048576"><cfRule type="uniqueValues"/);
  await ok(o, format([], null, 0));
  assert.deepEqual(formatsOf(o), []);
});

test('conditional format: one of two Excel 2010 bars on the same cells is deleted, the other one stays whole', async () => {
  const X = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
  const guid = (k) => `{00000000-0000-0000-0000-00000000000${k}}`;
  const bar = (k) => `<cfRule type="dataBar" priority="${k}"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext xmlns:x14="${X}" uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>${guid(k)}</x14:id></ext></extLst></cfRule>`;
  const more = (k) => `<x14:cfRule type="dataBar" id="${guid(k)}"><x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="min"/><x14:cfvo type="max"/></x14:dataBar></x14:cfRule>`;
  const o = await openBook((ws) => { for (let k = 1; k <= 5; k++) ws.addRow([k]); }, {
    [S1]: (xml) => xml.replace('</sheetData>', `</sheetData><conditionalFormatting sqref="A1:A5">${bar(1)}${bar(2)}</conditionalFormatting>`)
      .replace('</worksheet>', `<extLst><ext xmlns:x14="${X}" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${more(1)}${more(2)}<xm:sqref>A1:A5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>`),
  });
  await ok(o, format([], null, 0));
  await save(o);
  let xml = await part(o);
  assert.ok(!xml.includes(guid(1)));
  assert.ok(xml.includes(bar(2)) && xml.includes(`${more(2)}<xm:sqref>A1:A5</xm:sqref>`));
  await ok(o, format([], null, 1));
  await save(o);
  xml = await part(o);
  assert.doesNotMatch(xml, /cfRule|extLst/);
});

test('conditional format: a styles part without dxfs gets them in their place, not in the extension of a cell style', async () => {
  const o = await openBook((ws) => ws.addRow([1]), {
    'xl/styles.xml': (xml) => xml.replace(/<dxfs[\s\S]*?(?:\/>|<\/dxfs>)/, '').replace(/<cellStyles[\s\S]*?<\/cellStyles>/, '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"><extLst><ext uri="{x}"/></extLst></cellStyle></cellStyles>'),
  });
  await ok(o, format([rg(0, 0)], { type: 'duplicateValues', look: RED }));
  await save(o);
  assert.match(await part(o, 'xl/styles.xml'), /<\/cellStyles><dxfs count="1"><dxf>/);
});

test('conditional format: a rule whose format is not in the file: the file opens, a new format does not land on that rule', async () => {
  for (const noDxfs of [true, false]) {
    const o = await openBook((ws) => ws.addRow([1, 2]), {
      'xl/styles.xml': (xml) => (noDxfs ? xml.replace(/<dxfs[\s\S]*?(?:\/>|<\/dxfs>)/, '') : xml),
      [S1]: (xml) => xml.replace('</sheetData>', '</sheetData><conditionalFormatting sqref="A1:B1"><cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>1</formula></cfRule></conditionalFormatting>'),
    });
    await no(o, format([rg(0, 0)], { type: 'duplicateValues', look: RED }), /a format that the file does not have/);
    await ok(o, format([rg(0, 0)], { type: 'colorScale', colors: ['FFFF0000', 'FF00FF00'] }));
    await ok(o, format([], null, 0));
    await ok(o, format([rg(0, 0)], { type: 'duplicateValues', look: RED }));
    await save(o);
    assert.equal(((await part(o)).match(/dxfId=/g) ?? []).length, 1);
  }
});

test('rules: a formula that Excel does not take in a rule is refused (it calls such a file damaged)', async () => {
  const o = await openBook((ws) => ws.addRow([1]));
  for (const f of ['=SUM({1,2,3})', '=SUM((A1,B2))', '=SUM(A1:B2 B1:B3)', '=SUM(A1:INDEX(A:A,3))']) {
    await no(o, format([rg(0, 0)], { type: 'cellIs', operator: 'equal', values: [f], look: RED }), /Excel does not take/);
    await no(o, validate([rg(0, 0)], rule('custom', [`${f}>0`])), /Excel does not take/);
  }
  await no(o, validate([rg(0, 0)], rule('list', ['=A1,B2'])), /Excel does not take/);
  await ok(o, validate([rg(0, 0)], rule('custom', ['=AND( A1 > 1 , SUM(B1:B3, -C1) < 5%)'])));
});
