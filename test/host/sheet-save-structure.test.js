// SPEC-0.2.2 S3 acceptance test 3 (save-time re-check): a structural op that the file itself refuses (a block that only
// the file XML shows) makes the save fail through SheetDocument: nothing is written, the edits are kept, the document
// stays dirty. The journal gets the package ops through the test API (pushPackageOps), so no display check ran first.
'use strict';
const { test, beforeEach } = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const { T, host, extensionUri, token, writeTmp } = require('./load-host');

const api = host.createTestApi();
const sha = (file) => crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');

beforeEach(() => {
  T.reset();
});

/** Data!A1:A3 = 1..3; Two!A1 = a formula into Data!A2 (written into the XML). */
async function bookWithHiddenUse() {
  const workbook = new ExcelJS.Workbook();
  const data = workbook.addWorksheet('Data');
  for (let r = 1; r <= 3; r++) data.getCell(`A${r}`).value = r;
  workbook.addWorksheet('Two').getCell('B1').value = 'two';
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const name = 'xl/worksheets/sheet2.xml';
  const xml = await zip.file(name).async('string');
  zip.file(name, xml.replace(/<c r="B1"/, '<c r="A1"><f>Data!A2</f><v>2</v></c><c r="B1"'));
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function open(bytes) {
  const uri = writeTmp(`ss-${Date.now()}-${Math.random().toString(36).slice(2)}.xlsx`, bytes);
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, {}, token);
  await doc.loading;
  return { uri, doc };
}

test('a block found only at save (a formula into deleted rows): the save fails, nothing is written, the edits are kept', async () => {
  const { uri, doc } = await open(await bookWithHiddenUse());
  const before = sha(uri.fsPath);
  const files = fs.readdirSync(path.dirname(uri.fsPath)).sort();
  await api.pushPackageOps(uri.toString(), [{ kind: 'deleteRows', sheet: 1, at: 1, count: 1 }], 'Delete row');
  await assert.rejects(doc.save(token), /Two!A1/);
  assert.equal(sha(uri.fsPath), before, 'the file on disk is unchanged');
  assert.deepEqual(fs.readdirSync(path.dirname(uri.fsPath)).sort(), files, 'no .bak or temp file');
  assert.equal(doc.hasUnsavedChanges, true, 'the edit is kept');
  assert.equal(doc.testState.journalLength, 1);
});

test('the same journal without the block saves, and the file has the rows moved', async () => {
  const { uri, doc } = await open(await bookWithHiddenUse());
  await api.pushPackageOps(uri.toString(), [{ kind: 'insertRows', sheet: 1, at: 0, count: 2 }], 'Insert rows');
  await doc.save(token);
  assert.equal(doc.hasUnsavedChanges, false);
  const zip = await JSZip.loadAsync(fs.readFileSync(uri.fsPath));
  assert.match(await zip.file('xl/worksheets/sheet2.xml').async('string'), /<f>Data!A4<\/f>/);
  assert.match(await zip.file('xl/worksheets/sheet1.xml').async('string'), /<c r="A3"[^>]*><v>1<\/v><\/c>/);
});

/** Data!A1:A3 = 1..3 with `plant` applied to the XML of Data (a block that only the file shows). */
async function bookWithPlant(plant) {
  const workbook = new ExcelJS.Workbook();
  const data = workbook.addWorksheet('Data');
  for (let r = 1; r <= 3; r++) data.getCell(`A${r}`).value = r;
  workbook.addWorksheet('Two').getCell('B1').value = 'two';
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const name = 'xl/worksheets/sheet1.xml';
  zip.file(name, plant(await zip.file(name).async('string')));
  return zip.generateAsync({ type: 'nodebuffer' });
}

for (const [label, plant, op, re] of [
  ['unknown content (page breaks)', (x) => x.replace('</worksheet>', '<rowBreaks count="1" manualBreakCount="1"><brk id="2" max="16383" man="1"/></rowBreaks></worksheet>'),
    { kind: 'insertRows', sheet: 1, at: 0, count: 1 }, /page break/i],
  ['an array formula cut', (x) => x.replace(/<c r="A2"[^>]*>.*?<\/c>/, '<c r="A2"><f t="array" ref="A2:A3">1</f><v>1</v></c>').replace(/<c r="A3"[^>]*>.*?<\/c>/, '<c r="A3"><v>1</v></c>'),
    { kind: 'deleteRows', sheet: 1, at: 2, count: 1 }, /array/i],
]) {
  test(`a block found only at save (${label}): the save fails, nothing is written (no .bak, no temp file), the edits are kept`, async () => {
    const { uri, doc } = await open(await bookWithPlant(plant));
    const before = sha(uri.fsPath);
    const files = fs.readdirSync(path.dirname(uri.fsPath)).sort();
    await api.pushPackageOps(uri.toString(), [op], 'Structure');
    await assert.rejects(doc.save(token), re);
    assert.equal(sha(uri.fsPath), before, 'the file on disk is unchanged');
    assert.deepEqual(fs.readdirSync(path.dirname(uri.fsPath)).sort(), files, 'no .bak or temp file');
    assert.equal(doc.hasUnsavedChanges, true, 'the edit is kept');
    assert.equal(doc.testState.journalLength, 1);
  });
}
