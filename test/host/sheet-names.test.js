// Host tests for defined names and for sort / calculation by them (0.2.5, xlsx): message -> plan -> apply -> undo / redo -> save -> reopen.
// The host code runs against test/host/fake-vscode.js. Run with `npm test`.
'use strict';
const { test, beforeEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const { T, host, extensionUri, token, writeTmp, lastOf, waitFor } = require('./load-host');

host.createTestApi();
beforeEach(() => T.reset());

const WB = 'xl/workbook.xml';
const S1 = 'xl/worksheets/sheet1.xml';
let n = 0;
let editId = 100;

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

/** `patch`: part name -> change of its text. */
async function openBook(build, patch = {}) {
  const wb = new ExcelJS.Workbook();
  build(wb.addWorksheet('Data'), wb);
  const zip = await JSZip.loadAsync(Buffer.from(await wb.xlsx.writeBuffer()));
  for (const [name, change] of Object.entries(patch)) zip.file(name, change(await zip.file(name).async('string')));
  return open(writeTmp(`names-${++n}.xlsx`, await zip.generateAsync({ type: 'nodebuffer' })));
}

async function send(o, intent) {
  const id = ++editId;
  o.panel.send({ type: 'edit', editId: id, baseVersion: o.doc.versions.version, intent });
  return waitFor(() => o.panel.posted.find((m) => m.type === 'editResult' && m.editId === id), 5000, `editResult of ${intent.kind}`);
}
const ok = async (o, intent) => {
  const r = await send(o, intent);
  assert.equal(r.accepted, true, r.reason);
};
const no = async (o, intent, why) => {
  const r = await send(o, intent);
  assert.equal(r.accepted, false);
  assert.match(r.reason, why);
};
const name = (at, rule, sheetId = 's1') => ({ kind: 'name', sheetId, at, rule });
const list = (o) => (o.doc.model.getMeta().names ?? []).map((x) => [x.name, x.refersTo, ...(x.sheetId ? [x.sheetId] : [])]);
const atOf = (o, text) => o.doc.model.getMeta().names.find((x) => x.name === text).at;
const cell = (o, r, c, id = 's1') => o.doc.model.cellState(id, r, c);
const save = (o) => o.provider.saveCustomDocument(o.doc, token);
const part = async (o, file) => (await JSZip.loadAsync(fs.readFileSync(o.uri.fsPath))).file(file).async('string');
const namesXml = async (o) => /<definedNames>[\s\S]*<\/definedNames>/.exec(await part(o, WB))?.[0];
const addNames = (xml) => ({ [WB]: (text) => text.replace(/<definedNames>[\s\S]*?<\/definedNames>|<definedNames\/>/, '').replace('</sheets>', `</sheets><definedNames>${xml}</definedNames>`) });

test('name: add to a file without names; formulas use it, undo, redo, save and open again', async () => {
  const o = await openBook((ws, wb) => {
    ws.addRow([1, 2]);
    ws.addRow([3, 4]);
    wb.addWorksheet("It's 2").addRow([7]);
  });
  assert.deepEqual(list(o), []);
  await ok(o, name(-1, { name: 'Total_Area', refersTo: 'A1:B2' }));
  await ok(o, name(-1, { name: 'rate', refersTo: '0.5' }));
  await ok(o, name(-1, { name: 'rate', refersTo: "='It''s 2'!A1*2", local: true }, 's2'));
  await ok(o, name(-1, { name: 'Every', refersTo: '=SUM(Total_Area)*rate' }));
  assert.deepEqual(list(o), [['Every', '=SUM(Total_Area)*rate'], ['rate', '=0.5'], ['rate', "='It''s 2'!$A$1*2", 's2'], ['Total_Area', '=Data!$A$1:$B$2']]);
  assert.deepEqual(o.doc.model.getMeta().names.at(-1).cells, { sheetId: 's1', range: { r0: 0, c0: 0, r1: 1, c1: 1 } });
  await ok(o, { kind: 'setCells', sheetId: 's1', cells: [[3, 0, '=Every'], [3, 1, '=rate']] });
  await ok(o, { kind: 'setCells', sheetId: 's2', cells: [[1, 0, '=rate']] });
  assert.deepEqual([cell(o, 3, 0).value.v, cell(o, 3, 1).value.v, cell(o, 1, 0, 's2').value.v], [5, 0.5, 14]);
  // Changing what a name refers to calculates again.
  await ok(o, name(atOf(o, 'Total_Area'), { name: 'Total_Area', refersTo: 'A1' }));
  assert.equal(cell(o, 3, 0).value.v, 0.5);
  await o.events.at(-1).undo();
  assert.equal(cell(o, 3, 0).value.v, 5);
  await o.events.at(-1).redo();
  await save(o);
  assert.equal(await namesXml(o), "<definedNames><definedName name=\"Total_Area\">Data!$A$1</definedName><definedName name=\"rate\">0.5</definedName><definedName name=\"rate\" localSheetId=\"1\">'It''s 2'!$A$1*2</definedName><definedName name=\"Every\">SUM(Total_Area)*rate</definedName></definedNames>");
  const again = await open(o.uri);
  assert.deepEqual(list(again), list(o));
  while (o.events.length) await o.events.pop().undo();
  assert.deepEqual(list(o), []);
  await save(o);
  assert.doesNotMatch(await part(o, WB), /definedName/);
});

test('name: a rename is followed by formulas and names; what cannot follow refuses it; delete', async () => {
  const o = await openBook(
    (ws) => {
      for (let r = 1; r <= 4; r++) ws.addRow([r]);
      ws.getCell('B1').value = { formula: 'SUM(Old)+Old.x+LEN("Old")', result: 0 };
      ws.getCell('C1').value = { formula: 'A1*MAX(Old)', result: 4, shareType: 'shared', ref: 'C1:C3' };
      ws.getCell('C2').value = { sharedFormula: 'C1', result: 8 };
      ws.getCell('C3').value = { sharedFormula: 'C1', result: 12 };
    },
    addNames('<definedName name="Old" comment="mine">Data!$A$1:$A$4</definedName><definedName name="Old.x">MIN(Old)</definedName><definedName name="Lone">Data!$A$1</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$C$4</definedName><definedName name="secret" hidden="1">1</definedName>'),
  );
  assert.deepEqual(list(o).map(([x]) => x), ['Lone', 'Old', 'Old.x']);
  await no(o, name(atOf(o, 'Old'), null), /Formulas use this name/);
  await ok(o, name(atOf(o, 'Old'), { name: 'Neu', refersTo: '=Data!$A$1:$A$4' }));
  assert.deepEqual([cell(o, 0, 1).formula, cell(o, 1, 2).formula], ['SUM(Neu)+Old.x+LEN("Old")', 'A2*MAX(Neu)']);
  assert.deepEqual([cell(o, 0, 1).value.v, cell(o, 2, 2).value.v], [14, 12]);
  await ok(o, name(atOf(o, 'Lone'), null));
  await save(o);
  const xml = await namesXml(o);
  assert.match(xml, /<definedName name="Neu" comment="mine">Data!\$A\$1:\$A\$4<\/definedName><definedName name="Old.x">MIN\(Neu\)<\/definedName><definedName name="_xlnm.Print_Area"/);
  assert.doesNotMatch(xml, /Lone/);
  const again = await open(o.uri);
  assert.deepEqual([cell(again, 0, 1).formula, cell(again, 2, 2).formula], ['SUM(Neu)+Old.x+LEN("Old")', 'A3*MAX(Neu)']);
  await o.events.at(-1).undo();
  await o.events.at(-2).undo();
  assert.equal(cell(o, 0, 1).formula, 'SUM(Old)+Old.x+LEN("Old")');
});

test('name: a rule, a link and an array formula that use the name refuse the rename', async () => {
  const o = await openBook(
    (ws) => ws.addRow([1, 2]),
    {
      ...addNames('<definedName name="InRule">Data!$A$1</definedName><definedName name="InLink">Data!$A$1</definedName><definedName name="InArray">Data!$A$1</definedName>'),
      [S1]: (xml) => xml.replace('</row>', '<c r="D1"><f t="array" ref="D1:E1">InArray*A1:B1</f><v>1</v></c><c r="E1"><v>2</v></c></row>')
        .replace('</sheetData>', '</sheetData><dataValidations count="1"><dataValidation type="whole" operator="lessThan" sqref="A1"><formula1>InRule</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="B1" location="InLink"/></hyperlinks>'),
    },
  );
  await no(o, name(0, { name: 'x_1', refersTo: '=Data!$A$1' }), /rule, a drop-down list/);
  await no(o, name(1, { name: 'x_1', refersTo: '=Data!$A$1' }), /A link/);
  await no(o, name(2, { name: 'x_1', refersTo: '=Data!$A$1' }), /array formula/);
  await ok(o, name(2, { name: 'InArray', refersTo: 'B1' }));
  await save(o);
});

test('name: bad names, bad references and bad messages are refused; a name of a moved or new sheet', async () => {
  const o = await openBook((ws, wb) => {
    ws.addRow([1]);
    wb.addWorksheet('Two').addRow([2]);
    ws.addTable({ name: 'Tab', ref: 'D1', headerRow: true, columns: [{ name: 'a' }], rows: [[1]] });
  });
  for (const bad of ['A1', 'xfd1', 'R1C1', 'r', 'C', '1a', 'a b', 'a-b', 'TRUE', '_xlnm.Print_Area', 'a!b', '']) await no(o, name(-1, { name: bad, refersTo: 'A1' }), /./);
  for (const bad of ['', 'text', '=', '=A1+', 'None!A1', '=Two!A1:', 'A1+1', '=mine*2']) await no(o, name(-1, { name: 'mine', refersTo: bad }), /./);
  await no(o, name(-1, { name: 'TAB', refersTo: 'A1' }), /already used/);
  await no(o, name(5, { name: 'x', refersTo: 'A1' }), /not there/);
  await ok(o, name(-1, { name: 'mine', refersTo: 'a1' }));
  await no(o, name(-1, { name: 'MINE', refersTo: 'A1' }), /already used/);
  for (const bad of [{ at: -2 }, { at: 1.5 }, { rule: undefined }, { rule: { name: 'x' } }, { rule: { name: 'x', refersTo: 'A1', local: false } }, { rule: { name: 'x'.repeat(256), refersTo: 'A1' } }, { sheetId: 5 }]) {
    assert.equal(host.parseEditMessage({ type: 'edit', editId: 1, baseVersion: 1, intent: { ...name(-1, { name: 'x_1', refersTo: 'A1' }), ...bad } }, 'sheet').ok, false, JSON.stringify(bad).slice(0, 60));
  }
  // A name for one sheet keeps its sheet when the sheets change places, before and after it is made.
  await ok(o, { kind: 'sheetMove', sheetId: 's2', index: 0 });
  await ok(o, name(-1, { name: 'own', refersTo: 'A1', local: true }, 's2'));
  await ok(o, name(-1, { name: 'own', refersTo: 'A1', local: true }, 's1'));
  await save(o);
  assert.match(await namesXml(o), /name="own" localSheetId="0">Two!\$A\$1<.*name="own" localSheetId="1">Data!\$A\$1</);
  await ok(o, { kind: 'sheetMove', sheetId: 's1', index: 0 });
  await ok(o, { kind: 'insertRows', sheetId: 's2', at: 0, count: 2 });
  await save(o);
  assert.match(await namesXml(o), /name="own" localSheetId="1">Two!\$A\$3<.*name="own" localSheetId="0">Data!\$A\$1</);
  assert.deepEqual(list(await open(o.uri)).filter(([x]) => x === 'own').map((x) => x[1]).sort(), ['=Data!$A$1', '=Two!$A$3']);
});

test('name: a name that is also a sheet name, a rule word or a chart label can be made, renamed and deleted', async () => {
  const build = (ws, wb) => {
    ws.addRow([1, 2]);
    ws.getCell('A2').value = { formula: 'Sales!A1+LEN("Sales")', result: 8 };
    ws.addConditionalFormatting({ ref: 'A1:B1', rules: [{ type: 'expression', priority: 1, formulae: ['Sales!A1>1'], style: { font: { bold: true } } }] });
    wb.addWorksheet('Sales').addRow([3]);
  };
  const o = await openBook(build);
  await ok(o, name(-1, { name: 'Sales', refersTo: 'Sales!A1' }));
  await no(o, name(-1, { name: 'loop', refersTo: '=Sales+loop' }), /itself/);
  await ok(o, name(0, null));
  await ok(o, name(-1, { name: 'style', refersTo: '-5' }));
  await ok(o, name(0, { name: 'type', refersTo: '=-5' }));
  await ok(o, name(0, null));
  await save(o);
});

test('name: every place that uses the name is found: a cell with a link, a link with a sheet, a rule text with a line break, a LAMBDA call', async () => {
  const next = { name: 'Neu', refersTo: '=Data!$A$1' };
  const links = (xml) => (text) => text.replace('</sheetData>', `</sheetData>${xml}`);
  const old = addNames('<definedName name="Old">Data!$A$1</definedName>');
  const row = (ws) => ws.addRow([1, { formula: 'Old+1', result: 2 }]);
  const linked = await openBook(row, { ...old, [S1]: links('<hyperlinks><hyperlink ref="B1" location="Data!A1"/></hyperlinks>') });
  await no(linked, name(0, null), /Formulas use this name/);
  await ok(linked, name(0, next));
  assert.equal(cell(linked, 0, 1).formula, 'Neu+1');
  const link = await openBook((ws) => ws.addRow([1]), { ...old, [S1]: links('<hyperlinks><hyperlink ref="A1" location="Data!Old"/></hyperlinks>') });
  await no(link, name(0, next), /A link/);
  const rule = await openBook((ws) => ws.addRow([1]), { ...old, [S1]: links('<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>1=&#10;Old</formula></cfRule></conditionalFormatting>') });
  await no(rule, name(0, next), /used in a rule/);
  const call = await openBook((ws) => ws.addRow([{ formula: 'Old(2)+1', result: 3 }]), addNames('<definedName name="Old">_xlfn.LAMBDA(_xlpm.x,_xlpm.x)</definedName>'));
  await no(call, name(0, null), /Formulas use this name/);
  await ok(call, name(0, { ...next, refersTo: call.doc.model.getMeta().names[0].refersTo }));
  assert.equal(cell(call, 0, 0).formula, 'Neu(2)+1');
});

test('name: the same name of another workbook stays as it is', async () => {
  const o = await openBook((ws) => ws.addRow([1, { formula: '[1]!Old+[0]!Old+Old', result: 4 }]), addNames('<definedName name="Old">Data!$A$1</definedName><definedName name="ext">[1]!Old</definedName>'));
  await ok(o, name(0, { name: 'Neu', refersTo: '=Data!$A$1' }));
  assert.equal(cell(o, 0, 1).formula, '[1]!Old+[0]!Neu+Neu');
  assert.deepEqual(o.doc.model.definedNames().map((x) => x.text), ['Data!$A$1', '[1]!Old']);
});

test('name: thousands of names of one sheet are saved fast; a name without a text can be deleted and changed', async () => {
  const many = Array.from({ length: 5000 }, (_, k) => `<definedName name="n_${k}" localSheetId="0">Data!$A$${k + 1}</definedName>`).join('');
  const o = await openBook((ws) => ws.addRow([1]), addNames(`<definedName name="none"/><definedName name="none_2"/>${many}`));
  await ok(o, name(0, null));
  await ok(o, name(0, { name: 'none_2', refersTo: 'A1' }));
  const start = Date.now();
  await save(o);
  assert.ok(Date.now() - start < 4000, `${Date.now() - start} ms`);
  assert.match(await namesXml(o), /^<definedNames><definedName name="none_2">Data!\$A\$1<\/definedName><definedName name="n_0"/);
});

test('name: a row put into a workbook with 20,000 names is saved fast and every name follows', async () => {
  const list = (shift) => Array.from({ length: 20000 }, (_, k) => `<definedName name="n_${k}">Data!$A$${k + 1 + (shift && k > 1 ? 1 : 0)}</definedName>`).join('');
  const o = await openBook((ws) => ws.addRow([1]), addNames(list(false)));
  await ok(o, { kind: 'insertRows', sheetId: 's1', at: 2, count: 1 });
  const start = process.cpuUsage(); // (the time of the clock depends on what else the PC does)
  await save(o);
  const ms = process.cpuUsage(start).user / 1000;
  assert.ok(ms < 9000, `${ms} ms`);
  assert.ok((await namesXml(o)) === `<definedNames>${list(true)}</definedNames>`);
});

test('name: a name for a sheet made in this session says what to do', async () => {
  const o = await openBook((ws) => ws.addRow([1]));
  await ok(o, { kind: 'sheetAdd', index: 1, name: 'New' });
  await save(o);
  await no(o, name(-1, { name: 'mine', refersTo: 'A1', local: true }, 's2'), /close it and open it again/);
});

test('link: at most 100,000 empty cells are made for the links of a sheet', async () => {
  const links = Array.from({ length: 12 }, (_, k) => `<hyperlink ref="A${k * 10000 + 2}:A${k * 10000 + 10001}" location="Data!A1"/>`).join('');
  const o = await openBook((ws) => ws.addRow([1]), { [S1]: (xml) => xml.replace('</sheetData>', `</sheetData><hyperlinks>${links}</hyperlinks>`) });
  assert.equal(o.doc.model.sheetMeta('s1').rowCount, 100_001);
});
