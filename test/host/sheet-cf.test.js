// (0.2.5) Conditional formats and lists of values through the host: rows of an edit's answer are painted, the other rows
// whose look can change are announced as stale with `keep`, both panels get changed lists, big sheets paint what they can.
'use strict';
const { test, beforeEach, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const { T, host, extensionUri, token, writeTmp, lastOf, waitFor } = require('./load-host');

const DEFAULTS = { ...host.lazyTuning };
beforeEach(() => T.reset());
afterEach(() => Object.assign(host.lazyTuning, DEFAULTS));

const PART = 'xl/worksheets/sheet1.xml';
const rule = (ref, attrs, inner) => `<conditionalFormatting sqref="${ref}"><cfRule ${attrs}>${inner}</cfRule></conditionalFormatting>`;
const RULES =
  rule('A1:A300', 'type="cellIs" dxfId="0" priority="1" operator="greaterThan"', '<formula>$D$1</formula>') +
  rule('B1:B300', 'type="colorScale" priority="2"', '<colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF0000FF"/></colorScale>');
const LISTS = '<dataValidations count="1"><dataValidation type="list" sqref="F1"><formula1>$G$1:$G$2</formula1></dataValidation></dataValidations>';

/** A and B: 1..300; D1 = 298, the operand of A's rule; F1: a list of G1:G2. */
async function cfBytes(more = '') {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Data');
  for (let r = 1; r <= 300; r++) ws.getRow(r).values = [r, r];
  ws.getCell('D1').value = 298;
  ws.getCell('G1').value = 'red';
  ws.getCell('G2').value = 'blue';
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  zip.file(PART, (await zip.file(PART).async('string')).replace('<pageMargins', `${RULES}${more}${LISTS}<pageMargins`));
  const styles = await zip.file('xl/styles.xml').async('string');
  zip.file('xl/styles.xml', styles.replace(/<dxfs[^>]*\/>|<dxfs.*?<\/dxfs>/, '<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>'));
  return zip.generateAsync({ type: 'nodebuffer' });
}

let counter = 0;
async function openBook(panels = 1, more = '', bytes = undefined) {
  const uri = writeTmp(`cf${++counter}-book.xlsx`, bytes ?? (await cfBytes(more)));
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, {}, token);
  const events = [];
  doc.onDidChange((e) => typeof e.undo === 'function' && events.push(e));
  const list = [];
  let init;
  for (let i = 0; i < panels; i++) {
    const panel = T.createPanel();
    provider.resolveCustomEditor(doc, panel, token);
    panel.send({ type: 'ready' });
    init = await waitFor(() => lastOf(panel, 'init'), 5000, 'init');
    list.push(panel);
  }
  return { uri, doc, events, panels: list, init };
}

let id = 100;
const sendEdit = (o, cells) => sendIntent(o, { kind: 'setCells', sheetId: 's1', cells });
async function sendIntent(o, intent) {
  const editId = ++id;
  for (const p of o.panels) p.posted.length = 0;
  o.panels[0].send({ type: 'edit', editId, baseVersion: o.doc.versions.version, intent });
  return waitFor(() => o.panels[0].posted.find((m) => m.type === 'editResult' && m.editId === editId), 8000, 'editResult');
}
async function readRows(o, start, end) {
  const reqId = ++id;
  o.panels[0].send({ type: 'getRows', reqId, sheet: 0, sheetId: 's1', start, end });
  return waitFor(() => o.panels[0].posted.find((m) => m.type === 'rows' && m.reqId === reqId), 8000, 'rows');
}
/** The style a cell is drawn with: its own one and the one its rules give. */
async function drawn(o, r, c) {
  const cell = (await readRows(o, r, r + 1)).rows[0]?.cells.find((x) => x.c === c);
  const styles = o.doc.model.getMeta().styles;
  return { own: styles[cell?.s ?? 0], cf: cell?.cf && styles[cell.cf.s ?? cell.s ?? 0] };
}
async function painted(o, start, end, col) {
  const reply = await readRows(o, start, end);
  return reply.rows.filter((row) => row.cells.some((cell) => cell.c === col && cell.cf)).map((row) => row.r);
}
/** True when one of the stale entries with `keep` holds the row. */
const kept = (msg, r) => (msg.stale ?? []).some((s) => s.keep === true && s.sheetId === 's1' && s.start <= r && s.end > r);

test('an edit of an operand: its own rows come painted, the others are stale with keep, in both panels and after undo', async () => {
  const o = await openBook(2);
  assert.deepEqual(await painted(o, 0, 300, 0), [298, 299]);
  const res = await sendEdit(o, [[0, 3, '297']]);
  assert.equal(res.accepted, true, JSON.stringify(res));
  assert.ok(kept(res, 297), JSON.stringify(res.stale));
  const patch = await waitFor(() => o.panels[1].posted.find((m) => m.type === 'patch'), 5000, 'patch');
  assert.ok(kept(patch, 297));
  assert.deepEqual(await painted(o, 256, 300, 0), [297, 298, 299]);

  o.panels[1].posted.length = 0;
  await o.events[0].undo();
  assert.ok(kept(await waitFor(() => lastOf(o.panels[1], 'patch'), 5000, 'patch of undo'), 297));
  assert.deepEqual(await painted(o, 256, 300, 0), [298, 299]);
});

test('a cell no rule looks at makes no row stale', async () => {
  const o = await openBook();
  const res = await sendEdit(o, [[400, 9, 'x']]);
  assert.deepEqual((res.stale ?? []).filter((s) => s.keep), []);
});

test('an edit of the source of a list sends the new list to both panels; undo sends the old one', async () => {
  const o = await openBook(2);
  const items = (msg) => msg.sheets?.find((s) => s.id === 's1')?.validations?.[0].values;
  assert.deepEqual(o.init.meta.sheets[0].validations[0].values, ['red', 'blue']);
  assert.deepEqual(items(await sendEdit(o, [[1, 6, 'green']])), ['red', 'green']);
  assert.deepEqual(items(await waitFor(() => lastOf(o.panels[1], 'patch'), 5000, 'patch')), ['red', 'green']);
  o.panels[1].posted.length = 0;
  await o.events[0].undo();
  assert.deepEqual(items(await waitFor(() => lastOf(o.panels[1], 'patch'), 5000, 'patch of undo')), ['red', 'blue']);
});

test('Replace All in the source of a list: every panel gets the new list, also after undo and redo', async () => {
  const o = await openBook(2);
  const query = { text: 'red', scope: 'workbook', lookIn: 'values', matchCase: false, wholeCell: false, regex: false };
  const next = async (go) => {
    for (const p of o.panels) p.posted.length = 0;
    await go();
    const got = [];
    for (const p of o.panels) got.push((await waitFor(() => lastOf(p, 'invalidate'), 8000, 'invalidate')).meta.sheets[0].validations[0].values);
    assert.deepEqual(got[0], got[1]);
    return got[0];
  };
  const go = () => o.panels[0].send({ type: 'edit', editId: ++id, baseVersion: o.doc.versions.version, intent: { kind: 'replaceAll', query, replace: 'rose' } });
  assert.deepEqual(await next(go), ['rose', 'blue']);
  assert.deepEqual(await next(() => o.events[0].undo()), ['red', 'blue']);
  assert.deepEqual(await next(() => o.events[0].redo()), ['rose', 'blue']);
});

test('big sheet: the operand is read from a far row; rules that need every value are not drawn', async () => {
  Object.assign(host.lazyTuning, { sheetBytes: 500, chunkRows: 40, keepRows: 80 });
  const o = await openBook();
  assert.deepEqual(await painted(o, 280, 300, 0), [298, 299]);
  assert.deepEqual(await painted(o, 280, 300, 1), []);
  assert.equal((await sendEdit(o, [[0, 3, '296']])).accepted, true);
  assert.deepEqual(await painted(o, 280, 300, 0), [296, 297, 298, 299]);
});

test('empty rows below the data are painted, on a big sheet too', async () => {
  const blanks = rule('J1:J600', 'type="containsBlanks" dxfId="0" priority="3"', '<formula>LEN(TRIM(J1))=0</formula>');
  for (const big of [false, true]) {
    if (big) Object.assign(host.lazyTuning, { sheetBytes: 500, chunkRows: 40, keepRows: 80 });
    const o = await openBook(1, blanks);
    assert.deepEqual([o.init.meta.sheets[0].rowCount, o.init.meta.sheets[0].cfRows], [300, 600]);
    assert.equal((await painted(o, 256, 512, 9)).length, 256);
    assert.equal((await painted(o, 512, 768, 9)).length, 88);
    assert.equal((await sendEdit(o, [[550, 9, 'x']])).accepted, true);
    assert.equal((await painted(o, 512, 768, 9)).includes(550), false);
  }
});

test('painting and saving leave the rules and lists in the file as they were', async () => {
  const o = await openBook();
  await painted(o, 0, 300, 0);
  await sendEdit(o, [[0, 5, 'blue']]);
  await o.doc.save(token);
  const xml = await (await JSZip.loadAsync(fs.readFileSync(o.uri.fsPath))).file(PART).async('string');
  assert.match(xml, /<formula>\$D\$1<\/formula>/);
  assert.match(xml, /<cfvo type="min"\s*\/><cfvo type="max"\s*\/>/);
  assert.match(xml, /<formula1>\$G\$1:\$G\$2<\/formula1>/);
});

// ----- rules with a formula -----

const formula = (ref, f, priority = 9) => rule(ref, `type="expression" dxfId="0" priority="${priority}"`, `<formula>${f}</formula>`);

test('a rule with a formula: other rows are stale with keep after an edit, a calculated result paints, undo and redo follow', async () => {
  const o = await openBook(2, formula('H1:H300', '$A1=$E$1') + formula('I1:I300', '$E$2=ROW()', 10));
  assert.deepEqual([await painted(o, 0, 300, 7), await painted(o, 0, 300, 8)], [[], []]);
  let res = await sendEdit(o, [[0, 4, '290']]);
  assert.ok(kept(res, 289), JSON.stringify(res.stale));
  assert.deepEqual(await painted(o, 256, 300, 7), [289]);
  // E2 is a formula: its result comes from the calculation of the edit
  res = await sendEdit(o, [[1, 4, '=E1+5']]);
  assert.ok(kept(res, 294), JSON.stringify(res.stale));
  assert.deepEqual(await painted(o, 256, 300, 8), [294]);
  res = await sendEdit(o, [[0, 4, '270']]);
  assert.ok(kept(res, 269) && kept(res, 274), JSON.stringify(res.stale));
  assert.deepEqual([await painted(o, 256, 300, 7), await painted(o, 256, 300, 8)], [[269], [274]]);
  await o.events[2].undo();
  assert.deepEqual([await painted(o, 256, 300, 7), await painted(o, 256, 300, 8)], [[289], [294]]);
  await o.events[2].redo();
  assert.deepEqual([await painted(o, 256, 300, 7), await painted(o, 256, 300, 8)], [[269], [274]]);
});

test('a rule that reads another sheet: an edit there makes the rows of this sheet stale, in both panels', async () => {
  const wb = await JSZip.loadAsync(await cfBytes(formula('H1:H300', '$A1=Two!$A$1')));
  const put = async (name, from, to) => wb.file(name, (await wb.file(name).async('string')).replace(from, to));
  wb.file('xl/worksheets/sheet2.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>280</v></c></row></sheetData></worksheet>');
  await put('xl/workbook.xml', '</sheets>', '<sheet name="Two" sheetId="2" r:id="rId77"/></sheets>');
  await put('xl/_rels/workbook.xml.rels', '</Relationships>', '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>');
  await put('[Content_Types].xml', '</Types>', '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  const o = await openBook(2, '', await wb.generateAsync({ type: 'nodebuffer' }));
  assert.deepEqual(await painted(o, 256, 300, 7), [279]);
  const res = await sendIntent(o, { kind: 'setCells', sheetId: o.doc.model.sheetIdAt(1), cells: [[0, 0, '260']] });
  assert.equal(res.accepted, true, JSON.stringify(res));
  assert.ok(kept(res, 259), JSON.stringify(res.stale));
  assert.ok(kept(await waitFor(() => o.panels[1].posted.find((m) => m.type === 'patch'), 5000, 'patch'), 259));
  assert.deepEqual(await painted(o, 256, 300, 7), [259]);
});

test('big sheet: a formula that reads the row above or a fixed cell far away is drawn; one that reads more than 2,000 rows is not', async () => {
  Object.assign(host.lazyTuning, { sheetBytes: 500, chunkRows: 40, keepRows: 80 });
  const rules = formula('H2:H300', 'AND($A1&gt;=290,$A2&lt;=$D$1)') + formula('I1:I300', 'COUNTIF($A$1:$A$1048576,$A1)=1', 10);
  const last20 = Array.from({ length: 20 }, (_, i) => 280 + i);
  for (const rows of [300, 2500]) {
    const zip = await JSZip.loadAsync(await cfBytes(rules));
    const more = Array.from({ length: rows - 300 }, (_, i) => `<row r="${i + 301}"><c r="A${i + 301}"><v>${i + 301}</v></c></row>`).join('');
    zip.file(PART, (await zip.file(PART).async('string')).replace('</sheetData>', `${more}</sheetData>`));
    const o = await openBook(1, '', await zip.generateAsync({ type: 'nodebuffer' }));
    assert.deepEqual(await painted(o, 280, 300, 7), [290, 291, 292, 293, 294, 295, 296, 297]);
    assert.deepEqual(await painted(o, 280, 300, 8), rows === 300 ? last20 : []);
  }
});

test('structure edits: a formula rule follows an inserted row, and undo brings the picture back', async () => {
  const o = await openBook(1, formula('H1:H300', '$A1=$D$1'));
  assert.deepEqual(await painted(o, 256, 300, 7), [297]);
  const res = await sendIntent(o, { kind: 'insertRows', sheetId: 's1', at: 100, count: 2 });
  assert.equal(res.accepted, true, JSON.stringify(res));
  assert.deepEqual(await painted(o, 256, 302, 7), [299]);
  await o.events[0].undo();
  assert.deepEqual(await painted(o, 256, 300, 7), [297]);
});

// ----- edits that came later (0.2.3, 0.2.4) -----

const BLANKS = (last) => rule(`J1:J${last}`, 'type="containsBlanks" dxfId="0" priority="3"', '<formula>LEN(TRIM(J1))=0</formula>');

test('a format of a whole column keeps the colours, also on empty rows, and sends no row for each empty line of the sheet', async () => {
  const o = await openBook(1, BLANKS(1048576));
  const style = (c0, c1, delta) => sendIntent(o, { kind: 'style', sheetId: 's1', ranges: [{ r0: 0, c0, r1: 1048575, c1 }], delta });
  const res = await style(9, 9, { fill: 'FF00FF00' });
  assert.equal(res.accepted, true, JSON.stringify(res));
  assert.ok(res.patches[0].rows.length <= 700, `${res.patches[0].rows.length} rows`);
  const [rest] = res.stale;
  assert.deepEqual([rest.start, rest.end, rest.keep], [res.patches[0].end, 1048576, undefined], 'the other rows are asked for again');
  for (const r of [5, 5000]) {
    const look = await drawn(o, r, 9);
    assert.deepEqual([look.own.fill, look.cf.fill, look.cf.font.bold], ['#00FF00', '#00FF00', true], `row ${r}`);
  }
  assert.equal((await style(0, 1, { italic: true })).accepted, true);
  const a = await drawn(o, 299, 0);
  assert.deepEqual([a.own.font.italic, a.cf.font.italic, a.cf.font.bold], [true, true, true]);
  assert.equal((await drawn(o, 299, 1)).cf.fill, '#0000FF', 'the scale wins over the cell');

  await o.events[1].undo();
  await o.events[0].undo();
  const back = await drawn(o, 5000, 9);
  assert.deepEqual([back.own.fill, back.cf.fill, back.cf.font.bold], [undefined, undefined, true]);
  assert.deepEqual(await painted(o, 256, 300, 0), [298, 299]);
});

test('outside borders on coloured cells: the borders and the colours show together, undo removes the borders only', async () => {
  const o = await openBook();
  const line = { style: 'thin' };
  const res = await sendIntent(o, { kind: 'style', sheetId: 's1', outline: true, ranges: [{ r0: 297, c0: 0, r1: 299, c1: 1 }], delta: { border: { top: line, bottom: line, left: line, right: line } } });
  assert.equal(res.accepted, true, JSON.stringify(res));
  const sides = async (r, c) => Object.keys((await drawn(o, r, c)).cf.border ?? {}).sort();
  assert.deepEqual([await sides(299, 0), await sides(299, 1), await sides(298, 1)], [['bottom', 'left'], ['bottom', 'right'], ['right']]);
  assert.equal((await drawn(o, 299, 0)).cf.font.bold, true);
  assert.equal((await drawn(o, 299, 1)).cf.fill, '#0000FF');
  await o.events[0].undo();
  assert.deepEqual(await sides(299, 1), []);
  assert.equal((await drawn(o, 299, 1)).cf.fill, '#0000FF');
});

test('save, undo, redo: the colours and the list follow every step', async () => {
  const o = await openBook();
  const list = () => o.doc.model.getMeta().sheets[0].validations[0].values;
  await sendEdit(o, [[0, 3, '296'], [0, 6, 'green']]);
  const after = [await painted(o, 280, 300, 0), list()];
  assert.deepEqual(after, [[296, 297, 298, 299], ['green', 'blue']]);
  await o.doc.save(token);
  await o.events[0].undo();
  assert.deepEqual([await painted(o, 280, 300, 0), list()], [[298, 299], ['red', 'blue']]);
  await o.events[0].redo();
  assert.deepEqual([await painted(o, 280, 300, 0), list()], after);
});
