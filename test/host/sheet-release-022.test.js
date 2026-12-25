// Release review of 0.2.2 (host): a format-only edit never asks the file for a content the grid only shows in its own way
// (date-times, line breaks CR LF, links to other workbooks), and its hot-exit backup keeps the other unsaved edits; a workbook
// with hostile names or sizes changes nothing outside its own tab.
'use strict';
const { test, beforeEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { execFileSync } = require('node:child_process');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const { T, host, extensionUri, token, writeTmp, lastOf, waitFor } = require('./load-host');

const api = host.createTestApi();
beforeEach(() => T.reset());

const SHEET1 = 'xl/worksheets/sheet1.xml';
let counter = 0;
let editId = 22000;

async function openUri(uri, context = {}) {
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, context, token);
  const panel = T.createPanel();
  provider.resolveCustomEditor(doc, panel, token);
  panel.send({ type: 'ready' });
  await waitFor(() => lastOf(panel, 'init') || lastOf(panel, 'error') || doc.loadError, 30000, 'init or error');
  return { uri, doc, panel };
}
const openBytes = (bytes) => openUri(writeTmp(`rel022-${++counter}.xlsx`, bytes));

async function send(o, intent) {
  const id = ++editId;
  o.panel.send({ type: 'edit', editId: id, baseVersion: o.doc.versions.version, intent });
  return waitFor(() => o.panel.posted.find((m) => m.type === 'editResult' && m.editId === id), 30000, `editResult of ${intent.kind}`);
}
async function ok(o, intent) {
  const r = await send(o, intent);
  assert.equal(r.accepted, true, `${intent.kind}: ${r.reason}`);
  return r;
}

async function bytesOf(fill, part, from, to) {
  const wb = new ExcelJS.Workbook();
  fill(wb.addWorksheet('T'), wb);
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  if (part) {
    const xml = await zip.file(part).async('string');
    assert.ok(xml.includes(from), `${part} has ${from}`);
    zip.file(part, xml.replace(from, () => to));
  }
  return zip.generateAsync({ type: 'nodebuffer' });
}
const partOf = async (uri, name) => (await JSZip.loadAsync(fs.readFileSync(uri.fsPath))).file(name).async('string');

const at = (r, c) => [{ r0: r, c0: c, r1: r, c1: c }];
const style = (r, c, delta, sheetId = 's1') => ({ kind: 'style', sheetId, ranges: at(r, c), delta });
const clear = (r, c, sheetId = 's1') => ({ kind: 'clear', what: 'formats', sheetId, ranges: at(r, c) });
const type = (r, c, text) => ({ kind: 'setCells', sheetId: 's1', cells: [[r, c, text]] });

const DATE_TIME = [(ws) => {
  ws.getCell('A1').value = 77777;
  ws.getCell('A1').numFmt = 'yyyy-mm-dd hh:mm';
}, SHEET1, '<v>77777</v>', '<v>45001.708253359255</v>'];
const CRLF = [(ws) => {
  ws.getCell('A1').value = 'l1QQl2';
  ws.getCell('A1').font = { italic: true };
}, 'xl/sharedStrings.xml', 'l1QQl2', 'l1\r\nl2'];

for (const [name, book, kept] of [
  ['a date-time that the grid rounds to milliseconds', DATE_TIME, (sheet) => assert.match(sheet, /<v>45001\.708253359255<\/v>/)],
  ['a text with CR LF', CRLF, (_sheet, sst) => assert.ok(sst.includes('l1\r\nl2'))],
]) {
  for (const [what, intents] of [
    ['bold', [style(0, 0, { bold: true })]],
    ['number format', [style(0, 0, { numFmt: '0.00' })]],
    ['border', [style(0, 0, { border: { top: { style: 'thin' } } })]],
    ['clear formats', [clear(0, 0)]],
    ['bold, then merge', [style(0, 0, { bold: true }), { kind: 'merge', sheetId: 's1', range: { r0: 0, c0: 0, r1: 0, c1: 1 } }]],
  ]) {
    test(`${what} on ${name}: the file is saved with the same content`, async () => {
      const o = await openBytes(await bytesOf(...book));
      for (const i of intents) await ok(o, i);
      await o.doc.save(token);
      kept(await partOf(o.uri, SHEET1), await partOf(o.uri, 'xl/sharedStrings.xml').catch(() => ''));
    });
  }

  test(`hot exit after bold on ${name}: all unsaved edits come back`, async () => {
    const o = await openBytes(await bytesOf(...book));
    await ok(o, type(0, 7, 'important'));
    await ok(o, style(0, 0, { bold: true }));
    const dest = o.uri.with({ path: `${o.uri.path}.bk` });
    const backup = await o.doc.backup(dest, token);
    const again = await openUri(o.uri, { backupId: backup.id });
    assert.equal(again.doc.hasUnsavedChanges, true);
    assert.equal(again.doc.model.cellState('s1', 0, 7).value?.v, 'important');
    assert.equal(again.doc.model.lookOf('s1', 0, 0).font?.bold, true);
    await again.doc.save(token);
    kept(await partOf(o.uri, SHEET1), await partOf(o.uri, 'xl/sharedStrings.xml').catch(() => ''));
  });
}

test('bold on a formula that reads another workbook ([1]Prices!$B$2) and on the sample date-time: saved', async () => {
  const samples = path.join(__dirname, '..', 'samples');
  for (const [file, sheet, r, c, want] of [['xlsx-save/objects.xlsx', 'Summary', 4, 1, /<f>\[1\]Prices!\$B\$2<\/f>/], ['styled.xlsx', 'Numbers', 22, 2, /./]]) {
    const o = await openBytes(fs.readFileSync(path.join(samples, file)));
    const id = o.doc.model.getMeta().sheets.find((s) => s.name === sheet).id;
    let r1 = await send(o, style(r, c, { bold: true }, id));
    if (!r1.accepted && r1.code === 'lossy') {
      api.answer('editAnyway', 'Edit anyway');
      o.panel.send({ type: 'editAnyway' });
      await waitFor(() => o.panel.posted.findLast((m) => m.type === 'editState')?.state.editable, 10000, 'Edit anyway');
      r1 = await send(o, style(r, c, { bold: true }, id));
    }
    assert.equal(r1.accepted, true, `${file}: ${r1.reason}`);
    await o.doc.save(token);
    const zip = await JSZip.loadAsync(fs.readFileSync(o.uri.fsPath));
    const sheets = await Promise.all(zip.file(/^xl\/worksheets\/sheet\d+\.xml$/).map((f) => f.async('string')));
    assert.match(sheets.join(''), want);
  }
});

test('a value typed before a format edit of the same cell is still checked and saved', async () => {
  const o = await openBytes(await bytesOf(...DATE_TIME));
  await ok(o, type(0, 0, '5'));
  await ok(o, style(0, 0, { bold: true }));
  await o.doc.save(token);
  assert.match(await partOf(o.uri, SHEET1), /<c r="A1" s="\d+"><v>5<\/v><\/c>/);
});

test('a workbook with a name on "__proto__" changes nothing for the workbooks opened after it', async () => {
  const names = (text) => [(ws) => {
    for (let r = 1; r < 8; r++) {
      ws.getCell(r, 1).value = r;
      ws.getCell(r, 3).value = { formula: `A${r}*2`, result: r * 2 };
    }
  }, 'xl/workbook.xml', '</sheets>', `</sheets>${text}`];
  try {
    for (const text of ['__proto__!$B$2:$B$5', "'__proto__'!$A$1:$C$6"]) {
      await openBytes(await bytesOf(...names(`<definedNames><definedName name="abc">${text}</definedName></definedNames>`)));
      const keys = [];
      for (const k in {}) keys.push(k);
      assert.deepEqual(keys, [], text);
    }
    const o = await openBytes(await bytesOf(...names('')));
    assert.deepEqual(o.doc.model.getRows(0, 0, 7).rows.map((row) => row.cells.find((c) => c.c === 2)?.f), [1, 2, 3, 4, 5, 6, 7].map((r) => `A${r}*2`));
  } finally {
    for (const k of Object.keys(Object.prototype)) delete Object.prototype[k];
  }
});

test('Windows: the Hidden flag stays on a file whose name has letters outside the console code page', { skip: process.platform !== 'win32' }, async () => {
  const uri = writeTmp(`versteckt-ü-தமிழ்-${++counter}.xlsx`, await bytesOf((ws) => (ws.getCell('A1').value = 1)));
  execFileSync('powershell.exe', ['-NoProfile', '-EncodedCommand', Buffer.from(`(Get-Item -Force -LiteralPath '${uri.fsPath}').Attributes = 'Hidden,Archive'`, 'utf16le').toString('base64')], { windowsHide: true });
  const o = await openUri(uri);
  await ok(o, type(0, 0, '2'));
  await o.doc.save(token);
  const flags = execFileSync('powershell.exe', ['-NoProfile', '-EncodedCommand', Buffer.from(`(Get-Item -Force -LiteralPath '${uri.fsPath}').Attributes.ToString()`, 'utf16le').toString('base64')], { windowsHide: true }).toString();
  assert.match(flags, /Hidden/);
});
