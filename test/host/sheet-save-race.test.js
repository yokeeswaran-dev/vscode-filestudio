// 0.2.1 p11-bigsave round 3: edits and typed drafts that arrive while a save runs keep the tab dirty; the "Saving" notice
// names the Save As target and shows step 3 while the .bak copy is written. Host code against test/host/fake-vscode.js.
'use strict';
const { test, beforeEach, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const fsp = require('fs/promises');
const ExcelJS = require('exceljs');

const { T, host, extensionUri, token, writeTmp, callsOf } = require('./load-host');

const api = host.createTestApi();
const A1 = (text) => ({ kind: 'cells', sheet: 1, cells: [[0, 0, { value: { t: 's', v: text } }]] });
const tick = (ms) => new Promise((r) => setTimeout(r, ms));
const isStep = (e) => typeof e.undo === 'function';

beforeEach(() => T.reset());
afterEach(() => {
  delete host.sheetSaveHooks.afterVerify;
  host.sheetSaveHooks.fs = fsp;
  host.savingNotice.afterMs = 1000;
});

let counter = 0;
async function open(name = 'book.xlsx') {
  const workbook = new ExcelJS.Workbook();
  workbook.addWorksheet('Data').getCell('A1').value = 'hello';
  const uri = writeTmp(`race${++counter}-${Date.now()}-${name}`, Buffer.from(await workbook.xlsx.writeBuffer()));
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, {}, token);
  const events = [];
  doc.onDidChange((e) => events.push(e));
  await doc.loading;
  return { uri, doc, events };
}

test('an edit that lands while a save runs keeps VS Code dirty: a content-change event comes after the save returned', async () => {
  const { uri, doc, events } = await open();
  await api.pushPackageOps(uri.toString(), [A1('saved')]);
  let late;
  host.sheetSaveHooks.afterVerify = () => {
    delete host.sheetSaveHooks.afterVerify;
    late = api.pushPackageOps(uri.toString(), [A1('typed during the save')]); // queued behind the save
  };
  await doc.save(token);
  await late;
  const early = events.length;
  await tick(400); // VS Code sets its save point when the save call returns; the mark must come after that
  assert.equal(doc.hasUnsavedChanges, true);
  assert.ok(events.length > early, 'a content-change event follows the save');
  assert.ok(!isStep(events[events.length - 1]), 'the last event is a content-change event (no extra undo step)');
});

test('a save with nothing arriving during it fires nothing afterwards', async () => {
  const { uri, doc, events } = await open();
  await api.pushPackageOps(uri.toString(), [A1('x')]);
  await doc.save(token);
  const early = events.length;
  await tick(400);
  assert.equal(events.length, early);
});

test('a cell draft typed while a save runs keeps its B5 mark: draftPending stays and the tab is marked dirty after the save', async () => {
  const { uri, doc, events } = await open();
  await api.pushPackageOps(uri.toString(), [A1('x')]);
  host.sheetSaveHooks.afterVerify = () => {
    delete host.sheetSaveHooks.afterVerify;
    doc.markDraftTyped();
  };
  await doc.save(token);
  assert.equal(doc.hasUnsavedChanges, false, 'the edits are saved');
  assert.equal(doc.draftPending, true, 'the next save still asks the cell editor for its text');
  const early = events.length;
  await tick(400);
  assert.ok(events.length > early, 'a content-change event after the save keeps the tab dirty');
  assert.ok(events.slice(early).every((e) => !isStep(e)), 'no undo step for a draft');
});

test('a cell draft typed while a save runs and the next one waits (Auto Save) keeps its mark', async () => {
  const { uri, doc, events } = await open();
  await api.pushPackageOps(uri.toString(), [A1('x')]);
  let second;
  host.sheetSaveHooks.afterVerify = () => {
    delete host.sheetSaveHooks.afterVerify;
    second = doc.save(token);
    doc.markDraftTyped();
  };
  await doc.save(token);
  await second;
  assert.equal(doc.draftPending, true);
  const early = events.length;
  await tick(400);
  assert.ok(events.length > early, 'the tab is marked after the saves');
});

test('Save As: the "Saving" notice names the target file, not the source', async () => {
  host.savingNotice.afterMs = 0;
  const { uri, doc } = await open('source.xlsx');
  await api.pushPackageOps(uri.toString(), [A1('x')]);
  const target = uri.with({ path: uri.path.replace(/source\.xlsx$/, 'Target Copy.xlsx') });
  await doc.saveAs(target, token);
  const titles = callsOf('withProgress').map((c) => String(c[1])).filter((t) => /Saving/.test(t));
  assert.ok(titles.length >= 1, 'the notice showed');
  assert.ok(titles.every((t) => t.includes('Target Copy.xlsx') && !t.includes('source.xlsx')), titles.join(' | '));
});

test('Save: the .bak copy is written while the notice says step 3 (writing), not step 2 (checking)', async () => {
  host.savingNotice.afterMs = 0;
  const { uri, doc } = await open();
  await api.pushPackageOps(uri.toString(), [A1('x')]);
  let stepAtBak;
  host.sheetSaveHooks.fs = {
    ...fsp,
    copyFile: async (...a) => {
      stepAtBak = callsOf('progressReport').map((c) => c[1]).pop();
      return fsp.copyFile(...a);
    },
  };
  await doc.save(token);
  assert.match(String(stepAtBak), /step 3 of 3/);
});
