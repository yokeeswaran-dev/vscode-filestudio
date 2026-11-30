// 0.2.1: a save that runs longer than the notice delay shows "Saving ..." with its step; a quick save shows nothing.
'use strict';
const { test, beforeEach, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');

const { T, host, extensionUri, token, writeTmp, lastOf, waitFor, callsOf } = require('./load-host');

beforeEach(() => T.reset());
afterEach(() => {
  host.savingNotice.afterMs = 1000;
  delete host.sheetSaveHooks.afterVerify;
});

async function openEdited() {
  const workbook = new ExcelJS.Workbook();
  workbook.addWorksheet('Data').getCell('A1').value = 'head';
  const uri = writeTmp(`notice-${Date.now()}.xlsx`, Buffer.from(await workbook.xlsx.writeBuffer()));
  const provider = new host.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, {}, token);
  const panel = T.createPanel();
  provider.resolveCustomEditor(doc, panel, token);
  panel.send({ type: 'ready' });
  await waitFor(() => lastOf(panel, 'init'), 5000, 'init');
  panel.posted.length = 0;
  panel.send({ type: 'edit', editId: 1, baseVersion: doc.versions.version, intent: { kind: 'setCells', sheetId: 's1', cells: [[0, 1, 'x']] } });
  const res = await waitFor(() => panel.posted.find((m) => m.type === 'editResult'), 5000, 'editResult');
  assert.equal(res.accepted, true);
  return doc;
}

test('save notice: a save longer than the delay shows "Saving" in the status bar progress', async () => {
  host.savingNotice.afterMs = 20;
  host.sheetSaveHooks.afterVerify = () => new Promise((resolve) => setTimeout(resolve, 150));
  const doc = await openEdited();
  await doc.save(token);
  const shown = callsOf('withProgress').filter((c) => /Saving/.test(String(c[1])));
  assert.equal(shown.length, 1, JSON.stringify(callsOf('withProgress')));
});

test('save notice: a quick save shows no notice', async () => {
  host.savingNotice.afterMs = 60_000;
  const doc = await openEdited();
  await doc.save(token);
  assert.equal(callsOf('withProgress').filter((c) => /Saving/.test(String(c[1]))).length, 0);
});
