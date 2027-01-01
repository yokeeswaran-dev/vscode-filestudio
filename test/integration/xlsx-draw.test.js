// A chart in a REAL VS Code: inserted from cells through the host -> Save -> closed -> the editor opened again shows it.
// Set FS_P4_OUT to a folder to keep the saved workbook there (the Excel check opens it read-only).
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const ExcelJS = require('exceljs');
const h = require('./helpers');

let api;
let id = 9000;
const NAME = 'it-draw-chart.xlsx';

suite('xlsx charts', () => {
  suiteSetup(async () => {
    const ext = h.extension();
    api = ext.isActive ? ext.exports : await ext.activate();
    await h.closeAll();
  });
  teardown(() => h.closeAll());

  const key = () => h.fileUri(NAME).toString();
  const state = () => {
    try {
      return api.state(key());
    } catch {
      return undefined;
    }
  };
  async function show() {
    await h.openWith(NAME);
    await h.waitFor(() => state()?.viewReady && state().editState, { timeout: 30_000, message: 'the editor' });
  }
  /** Runs `act` and waits for a `drawings` message that `check` accepts. */
  async function drawings(act, check) {
    const lists = [];
    const waitEnd = Date.now() + 15_000;
    let rec = api.record(key());
    await act();
    for (;;) {
      await h.sleep(150);
      lists.push(...rec.stop().flat());
      rec = api.record(key());
      const hit = lists.find((m) => m.type === 'drawings' && check(m));
      if (hit || Date.now() > waitEnd) {
        rec.stop();
        assert.ok(hit, `no drawings message: ${JSON.stringify(lists.map((m) => m.type))}`);
        return hit;
      }
    }
  }
  const rows = () => api.post(key(), { type: 'getRows', reqId: ++id, sheet: 0, sheetId: 's1', start: 0, end: 5 });
  /** The page itself may have got the objects before the recording starts: a new `ready` sends them again. */
  const again = async () => {
    await api.post(key(), { type: 'ready' });
    await rows();
  };
  async function edit(intent) {
    const editId = ++id;
    const res = (await api.post(key(), { type: 'edit', editId, baseVersion: state().version, intent })).find((m) => m.type === 'editResult' && m.editId === editId);
    assert.equal(res?.accepted, true, JSON.stringify(res));
  }

  test('insert a chart from cells -> Save -> reopen: the chart is there; it follows an inserted row across a second save', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('Data').addRows([['', 'North', 'South'], ['Jan', 10, 20], ['Feb', 11, 21], ['Mar', 12, 22]]);
    h.writeBytes(NAME, Buffer.from(await wb.xlsx.writeBuffer()));
    await show();
    await rows();
    const place = { from: { r: 1, c: 4, dx: 0, dy: 0 }, to: { r: 14, c: 10, dx: 0, dy: 0 }, x: 256, y: 20, w: 384, h: 260 };
    const one = (m) => m.items.length === 1 && m.items[0].kind === 'chart';
    await drawings(() => edit({ kind: 'drawing', sheetId: 's1', op: { t: 'addChart', chart: 'column', range: { r0: 0, c0: 0, r1: 3, c1: 2 }, place } }), one);
    await h.save();
    await h.waitFor(() => state().dirty === false, { message: 'the save to finish' });
    if (process.env.FS_P4_OUT) {
      fs.mkdirSync(process.env.FS_P4_OUT, { recursive: true });
      fs.copyFileSync(h.fileUri(NAME).fsPath, path.join(process.env.FS_P4_OUT, NAME));
    }
    await h.closeAll();
    await show();
    const [chart] = (await drawings(again, one)).items;
    assert.equal(chart.type, 'column');
    assert.equal(chart.range, 'Data!A1:C4');
    assert.deepEqual([chart.from.r, chart.from.c], [1, 4]);
    assert.deepEqual(chart.chart.data.map((s) => s.key), ['North', 'South']);

    if (!state().editState.editable) {
      api.answer('editAnyway', 'Edit anyway');
      await api.post(key(), { type: 'editAnyway' });
      await h.waitFor(() => state().editState.editable, { message: 'editing after Edit anyway' });
    }
    await drawings(() => edit({ kind: 'insertRows', sheetId: 's1', at: 0, count: 1 }), (m) => one(m) && m.items[0].from.r === 2);
    await h.save();
    await h.waitFor(() => state().dirty === false, { message: 'the second save to finish' });
    await h.closeAll();
    await show();
    const [moved] = (await drawings(again, one)).items;
    assert.deepEqual([moved.from.r, moved.range], [2, 'Data!A2:C5']);
  });

  test('sparklines: insert -> Save -> reopen: they are there, and a typed number changes them without a question', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('Data').addRows([[1, 2, 3], [4, 5, 6]]);
    h.writeBytes(NAME, Buffer.from(await wb.xlsx.writeBuffer()));
    await show();
    await rows();
    const first = (v) => (m) => m.sparks?.length === 2 && m.sparks[0].v[0] === v;
    await drawings(() => edit({ kind: 'drawing', sheetId: 's1', op: { t: 'addSparks', spark: 'line', data: 'A1:C2', at: 'D1:D2' } }), first(1));
    await h.save();
    await h.waitFor(() => state().dirty === false, { message: 'the save to finish' });
    await h.closeAll();
    await show();
    await drawings(again, first(1));
    assert.equal(state().editState.editable, true);
    await drawings(() => edit({ kind: 'setCells', sheetId: 's1', cells: [[0, 0, '9']] }), first(9));
    await h.save();
    await h.waitFor(() => state().dirty === false, { message: 'the second save to finish' });
  });
});
