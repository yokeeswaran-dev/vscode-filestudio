// xlsx structure edits of 0.2.2 (SPEC-0.2.2 S4 part A) in a REAL VS Code: each kind through the test API -> Save ->
// the saved file has it (and a reopened editor shows it); undo / redo across a save (VS Code commands); split panels
// both get `invalidate` after an insert; sheet rename / move by id from panel B after panel A reordered the tabs;
// Cancel on the sheetDelete and mergeClears prompts changes nothing.
// Set FS_P4_OUT to a folder to keep a copy of every saved workbook there (the Excel check opens them read-only).
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const ExcelJS = require('exceljs');
const vscode = require('vscode');
const h = require('./helpers');

let api;
let counter = 0;
let editId = 5000;
const rg = (r0, c0, r1 = r0, c1 = c0) => ({ r0, c0, r1, c1 });

const safeState = (uri) => {
  try {
    return api.state(uri.toString());
  } catch {
    return undefined;
  }
};

/** Data!A1:A5 = 1..5, C1 = 'c'; Two!A1 = Data!A3*10. `fill` adds to it. */
async function bookBytes(fill) {
  const workbook = new ExcelJS.Workbook();
  const data = workbook.addWorksheet('Data');
  for (let r = 1; r <= 5; r++) data.getCell(`A${r}`).value = r;
  data.getCell('C1').value = 'c';
  workbook.addWorksheet('Two').getCell('A1').value = { formula: 'Data!A3*10', result: 30 };
  if (fill) fill(workbook);
  return Buffer.from(await workbook.xlsx.writeBuffer());
}

async function waitReady(uri, panels = 1) {
  await h.waitFor(() => safeState(uri)?.editState, { message: 'the edit state' });
  await h.waitFor(() => safeState(uri)?.viewReady, { timeout: 30_000, message: 'the webview to say ready' });
  for (let p = 0; p < panels; p++) {
    await h.waitFor(async () => {
      try {
        return (await api.post(uri.toString(), { type: 'getRows', reqId: ++editId, sheet: 0, sheetId: 's1', start: 0, end: 1 }, p)).some((m) => m.type === 'rows');
      } catch {
        return false;
      }
    }, { timeout: 30_000, message: `panel ${p} to answer` });
  }
}

async function openBook(fill, label = 'book') {
  const name = `it-struct-${++counter}-${label}.xlsx`;
  h.writeBytes(name, await bookBytes(fill));
  const uri = h.fileUri(name);
  await h.openWith(name);
  await waitReady(uri);
  return { uri, key: uri.toString(), name };
}

/** Delivers one `edit` as panel `panel` would; resolves with its editResult and every message posted back. */
async function post(ctx, intent, panel = 0, baseVersion = api.state(ctx.key).version) {
  const id = ++editId;
  const messages = await api.post(ctx.key, { type: 'edit', editId: id, baseVersion, intent }, panel);
  const results = messages.filter((m) => m.type === 'editResult' && m.editId === id);
  assert.equal(results.length, 1, 'exactly one editResult');
  return { result: results[0], messages };
}

async function saveClean(ctx) {
  await h.save();
  await h.waitFor(() => api.state(ctx.key).dirty === false, { message: 'the save to finish' });
}

function keepForExcel(ctx, label) {
  const out = process.env.FS_P4_OUT;
  if (!out) return;
  fs.mkdirSync(out, { recursive: true });
  fs.copyFileSync(ctx.uri.fsPath, path.join(out, `${label}.xlsx`));
}

async function saved(ctx) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(fs.readFileSync(ctx.uri.fsPath));
  return workbook;
}

async function rowsOf(ctx, sheetId = 's1', panel = 0) {
  const messages = await api.post(ctx.key, { type: 'getRows', reqId: ++editId, sheet: 0, sheetId, start: 0, end: 10 }, panel);
  return messages.find((m) => m.type === 'rows').rows;
}
const textAt = (rows, r, c) => rows.find((row) => row.r === r)?.cells.find((cell) => cell.c === c)?.v;
const names = (ctx) => api.sheets(ctx.key).map((s) => s.name);

/** [label, intents, prompt answers, check(saved ExcelJS workbook), fill] */
const KINDS = [
  ['insertRows', [{ kind: 'insertRows', sheetId: 's1', at: 1, count: 2 }], [], (wb) => {
    assert.equal(wb.getWorksheet('Data').getCell('A4').value, 2);
    assert.equal(wb.getWorksheet('Two').getCell('A1').value.formula, 'Data!A5*10');
  }],
  ['deleteRows', [{ kind: 'deleteRows', sheetId: 's1', at: 0, count: 1 }], [], (wb) => {
    assert.equal(wb.getWorksheet('Data').getCell('A1').value, 2);
    assert.equal(wb.getWorksheet('Two').getCell('A1').value.formula, 'Data!A2*10');
  }],
  ['insertCols', [{ kind: 'insertCols', sheetId: 's1', at: 0, count: 1 }], [], (wb) => {
    assert.equal(wb.getWorksheet('Data').getCell('B3').value, 3);
    assert.equal(wb.getWorksheet('Two').getCell('A1').value.formula, 'Data!B3*10');
  }],
  ['deleteCols', [{ kind: 'deleteCols', sheetId: 's1', at: 1, count: 1 }], [], (wb) => assert.equal(wb.getWorksheet('Data').getCell('B1').value, 'c')],
  ['sort', [{ kind: 'sort', sheetId: 's1', range: rg(0, 0, 4, 2), key: 0, desc: true, header: false }], [], (wb) => {
    assert.deepEqual([1, 2, 3, 4, 5].map((r) => wb.getWorksheet('Data').getCell(`A${r}`).value), [5, 4, 3, 2, 1]);
    assert.equal(wb.getWorksheet('Data').getCell('C5').value, 'c');
  }],
  ['sort by several columns', [{ kind: 'sort', sheetId: 's1', range: rg(0, 0, 5, 2), key: 1, desc: false, header: true, more: [{ col: 0, desc: true }] }], [], (wb) => {
    assert.deepEqual([2, 3, 4, 5, 6].map((r) => wb.getWorksheet('Data').getCell(`A${r}`).value), [4, 2, 5, 3, 1]);
  }, (wb) => wb.getWorksheet('Data').spliceRows(1, 5, ['n', 'team', 'c'], [1, 'b'], [2, 'a'], [3, 'b'], [4, 'a'], [5, 'b'])],
  ['names', [
    { kind: 'name', sheetId: 's1', at: -1, rule: { name: 'all_n', refersTo: 'A1:A5' } },
    { kind: 'name', sheetId: 's1', at: -1, rule: { name: 'gone', refersTo: '-5' } },
    { kind: 'setCells', sheetId: 's2', cells: [[1, 0, '=SUM(all_n)']] },
    { kind: 'name', sheetId: 's1', at: 0, rule: { name: 'numbers', refersTo: '=Data!$A$1:$A$5' } },
    { kind: 'name', sheetId: 's1', at: 1, rule: null },
  ], [], (wb) => {
    assert.deepEqual(wb.getWorksheet('Two').getCell('A2').value, { formula: 'SUM(numbers)', result: 15 });
    assert.deepEqual(wb.definedNames.model.map((n) => [n.name, n.ranges]), [['numbers', ['Data!$A$1:$A$5']]]);
  }],
  ['replaceAll', [{ kind: 'replaceAll', query: { scope: 's1', text: 'c', matchCase: false, regex: false, wholeCell: true, lookIn: 'values' }, replace: 'see' }], [], (wb) => {
    assert.equal(wb.getWorksheet('Data').getCell('C1').value, 'see');
  }],
  ['style', [{ kind: 'style', sheetId: 's1', ranges: [rg(0, 0, 1, 0)], delta: { bold: true, fill: 'FFFFFF00' } }], [], (wb) => {
    assert.equal(wb.getWorksheet('Data').getCell('A2').font?.bold, true);
  }],
  ['merge', [{ kind: 'merge', sheetId: 's1', range: rg(0, 0, 1, 2) }], [['mergeClears', 'Merge']], (wb) => {
    const ws = wb.getWorksheet('Data');
    assert.deepEqual([ws.getCell('C2').isMerged, ws.getCell('A1').value, ws.getCell('A3').value], [true, 1, 3]);
    // The outline stays on the outer cells, the format of A1 is on every cell.
    assert.deepEqual(['A1', 'C1', 'A2', 'C2'].map((a) => [ws.getCell(a).font?.bold, Object.keys(ws.getCell(a).border ?? {}).filter((k) => ws.getCell(a).border[k]).sort().join()]), [[true, 'left'], [true, ''], [true, 'left'], [true, '']]);
  }, (wb) => {
    const ws = wb.getWorksheet('Data');
    ws.getCell('A1').font = { bold: true };
    for (const a of ['A1', 'A2']) ws.getCell(a).border = { left: { style: 'thin', color: { argb: 'FFFF0000' } }, right: { style: 'thin', color: { argb: 'FFFF0000' } } };
  }],
  ['clearFormats', [{ kind: 'clear', sheetId: 's1', ranges: [rg(0, 0, 1, 2)], what: 'formats' }], [], (wb) => {
    const ws = wb.getWorksheet('Data');
    assert.deepEqual([ws.getCell('A1').value, ws.getCell('A1').font?.bold, ws.getCell('A2').fill?.fgColor, ws.getCell('D2').fill?.fgColor?.argb], [1, undefined, undefined, 'FFFFFF00']);
  }, (wb) => {
    wb.getWorksheet('Data').getCell('A1').font = { bold: true };
    wb.getWorksheet('Data').getRow(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
    wb.getWorksheet('Data').getCell('D2').value = 'end';
  }],
  ['clearAll', [{ kind: 'clear', sheetId: 's1', ranges: [rg(0, 0, 1, 2)], what: 'all' }], [], (wb) => {
    const ws = wb.getWorksheet('Data');
    assert.deepEqual([ws.getCell('A1').value, ws.getCell('C1').value, ws.getCell('B1').isMerged, ws.getCell('A3').value], [null, null, false, 3]);
  }, (wb) => wb.getWorksheet('Data').mergeCells('A1:B1')],
  ['unmerge', [{ kind: 'unmerge', sheetId: 's1', range: rg(0, 1) }], [], (wb) => assert.equal(wb.getWorksheet('Data').getCell('B2').isMerged, false), (wb) => wb.getWorksheet('Data').mergeCells('B1:B2')],
  ['resize', [{ kind: 'resize', sheetId: 's1', axis: 'col', index: [0], size: 140 }, { kind: 'resize', sheetId: 's1', axis: 'row', index: [1], size: 40 }], [], (wb) => {
    assert.ok(wb.getWorksheet('Data').getColumn(1).width > 15);
    assert.ok(wb.getWorksheet('Data').getRow(2).height > 25);
  }],
  ['sheetAdd', [{ kind: 'sheetAdd', index: 2 }], [], (wb) => assert.equal(wb.worksheets.length, 3)],
  ['sheetRename', [{ kind: 'sheetRename', sheetId: 's1', name: 'Facts' }], [], (wb) => {
    assert.ok(wb.getWorksheet('Facts'));
    assert.equal(wb.getWorksheet('Two').getCell('A1').value.formula, 'Facts!A3*10');
  }],
  ['sheetDelete', [{ kind: 'sheetDelete', sheetId: 's2' }], [['sheetDelete', 'Delete']], (wb) => assert.deepEqual(wb.worksheets.map((w) => w.name), ['Data'])],
  ['sheetDuplicate', [{ kind: 'sheetDuplicate', sheetId: 's1' }], [], (wb) => assert.equal(wb.worksheets.length, 3)],
  ['sheetMove', [{ kind: 'sheetMove', sheetId: 's2', index: 0 }], [], (wb) => assert.deepEqual(wb.worksheets.map((w) => w.name), ['Two', 'Data'])],
  ['sheetHide', [{ kind: 'sheetHide', sheetId: 's2', hidden: true }], [], (wb) => assert.equal(wb.getWorksheet('Two').state, 'hidden')],
  ['tabColor', [{ kind: 'tabColor', sheetId: 's1', argb: 'FF00B050' }], [], (wb) => assert.equal(wb.getWorksheet('Data').properties.tabColor?.argb, 'FF00B050')],
  ['fill', [{ kind: 'fill', sheetId: 's1', from: rg(3, 0, 4, 0), to: rg(3, 0, 7, 0), mode: 'auto' }], [], (wb) => assert.equal(wb.getWorksheet('Data').getCell('A8').value, 8)],
  ['font', [{ kind: 'style', sheetId: 's1', ranges: [rg(0, 0)], delta: { fontName: 'Georgia', fontSize: 20 } }, { kind: 'style', sheetId: 's1', ranges: [rg(0, 0)], delta: { strike: true } }], [], (wb) => {
    const { name, size, strike } = wb.getWorksheet('Data').getCell('A1').font;
    assert.deepEqual([name, size, strike], ['Georgia', 20, true]);
  }],
  ['formatPaint', [{ kind: 'style', sheetId: 's1', ranges: [rg(0, 0)], delta: { bold: true } }, { kind: 'formatPaint', sheetId: 's1', from: rg(0, 0), to: rg(1, 0, 2, 0) }], [], (wb) => assert.equal(wb.getWorksheet('Data').getCell('A3').font.bold, true)],
  ['paste values', [{ kind: 'setCells', sheetId: 's1', cells: [[6, 0, '=1+1']], values: true }], [], (wb) => assert.equal(wb.getWorksheet('Data').getCell('A7').value, '=1+1')],
  ['autoSum', [{ kind: 'autoSum', sheetId: 's1', range: rg(5, 0) }], [], (wb) => assert.equal(wb.getWorksheet('Data').getCell('A6').value.result, 15)],
  ['freeze', [{ kind: 'freeze', sheetId: 's1', rows: 1, cols: 1 }], [], (wb) => assert.equal(wb.getWorksheet('Data').views[0].topLeftCell, 'B2')],
  ['hideLines', [{ kind: 'hideLines', sheetId: 's1', axis: 'row', lines: [[1, 2]], hidden: true }], [], (wb) => assert.equal(wb.getWorksheet('Data').getRow(3).hidden, true)],
  ['link', [{ kind: 'link', sheetId: 's1', r: 0, c: 2, target: 'https://example.com' }], [], (wb) => assert.equal(wb.getWorksheet('Data').getCell('C1').hyperlink, 'https://example.com')],
  ['note', [{ kind: 'note', sheetId: 's1', r: 0, c: 0, text: 'a note' }], [], (wb) => assert.equal(wb.getWorksheet('Data').getCell('A1').note.texts[0].text, 'a note')],
  ['validation', [{ kind: 'validation', sheetId: 's1', ranges: [{ r0: 0, c0: 0, r1: 3, c1: 0 }], rule: { type: 'list', values: ['a,b'], blank: true } }], [], (wb) => assert.deepEqual(wb.getWorksheet('Data').getCell('A2').dataValidation.formulae, ['"a,b"'])],
  ['condFormat', [{ kind: 'condFormat', sheetId: 's1', at: -1, ranges: [{ r0: 0, c0: 0, r1: 3, c1: 0 }], rule: { type: 'dataBar', colors: ['FF638EC6'] } }], [], (wb) => assert.equal(wb.getWorksheet('Data').conditionalFormattings.at(-1).rules[0].type, 'dataBar')],
  ['moveCells', [{ kind: 'moveCells', sheetId: 's1', from: { r0: 0, c0: 0, r1: 0, c1: 0 }, r: 20, c: 5 }], [], (wb) => assert.equal(wb.getWorksheet('Data').getCell('A1').value, null)],
  ['dedupe', [{ kind: 'setCells', sheetId: 's1', cells: [[3, 0, '3']] }, { kind: 'dedupe', sheetId: 's1', range: { r0: 0, c0: 0, r1: 4, c1: 2 }, header: false }], [], (wb) => assert.deepEqual([1, 2, 3, 4, 5].map((r) => wb.getWorksheet('Data').getCell(`A${r}`).value), [1, 2, 3, 5, null])],
  ['changeText', [{ kind: 'setCells', sheetId: 's1', cells: [[0, 5, 'abc']] }, { kind: 'changeText', sheetId: 's1', ranges: [{ r0: 0, c0: 5, r1: 0, c1: 5 }], how: 'upper' }], [], (wb) => assert.equal(wb.getWorksheet('Data').getCell('F1').value, 'ABC')],
];

suite('xlsx structure edits (P4 S4)', () => {
  suiteSetup(async () => {
    const ext = h.extension();
    api = ext.isActive ? ext.exports : await ext.activate();
    assert.ok(api && api.version === 1 && api.record && api.sheets, 'the test API with record / sheets');
    await h.closeAll();
  });
  teardown(() => h.closeAll());

  for (const [label, intents, answers, check, fill] of KINDS) {
    test(`${label} via the test API -> Save -> the file has it`, async () => {
      const ctx = await openBook(fill, label);
      assert.ok(api.state(ctx.key).editState.kinds.includes(intents[intents.length - 1].kind), 'offered');
      for (const [id, button] of answers) api.answer(id, button);
      for (const intent of intents) {
        const { result } = await post(ctx, intent);
        assert.equal(result.accepted, true, `${intent.kind}: ${result.reason ?? ''}`);
      }
      await h.waitFor(() => h.isDirty(ctx.uri), { message: 'the tab to become dirty' });
      await saveClean(ctx);
      keepForExcel(ctx, label);
      await check(await saved(ctx));
    });
  }

  test('insert rows -> Save -> reopen shows the moved rows; undo / redo across the save (VS Code commands)', async () => {
    const ctx = await openBook(undefined, 'undo');
    assert.equal((await post(ctx, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 })).result.accepted, true);
    await saveClean(ctx);
    await h.closeAll();
    await h.openWith(ctx.name);
    await waitReady(ctx.uri);
    assert.equal(textAt(await rowsOf(ctx), 1, 0), 1, 'the reopened editor shows A2 = 1');
    assert.equal(textAt(await rowsOf(ctx), 0, 0), undefined);
    // A new edit, save, then undo past the save point and redo.
    assert.equal((await post(ctx, { kind: 'deleteRows', sheetId: 's1', at: 0, count: 1 })).result.accepted, true);
    await saveClean(ctx);
    assert.equal((await saved(ctx)).getWorksheet('Data').getCell('A1').value, 1);
    await h.undo();
    await h.waitFor(() => api.state(ctx.key).dirty === true, { message: 'dirty after undo past the save' });
    assert.equal(textAt(await rowsOf(ctx), 1, 0), 1, 'the undo shows the inserted row again');
    await h.redo();
    await h.waitFor(() => api.state(ctx.key).dirty === false, { message: 'clean after redo back to the save point' });
    assert.equal(textAt(await rowsOf(ctx), 0, 0), 1, 'the redo deletes the row again');
    await h.undo();
    await h.waitFor(() => api.state(ctx.key).dirty === true, { message: 'dirty after the second undo' });
    await saveClean(ctx);
    keepForExcel(ctx, 'undo-redo');
    const wb = await saved(ctx);
    assert.equal(wb.getWorksheet('Data').getCell('A2').value, 1);
    assert.equal(wb.getWorksheet('Two').getCell('A1').value.formula, 'Data!A4*10');
  });

  test('split panels: an insert from panel A gives both panels invalidate {meta, version}; panel B renames and moves by id after A reordered', async () => {
    const ctx = await openBook(undefined, 'split');
    await h.openWith(ctx.name, undefined, vscode.ViewColumn.Two);
    await waitReady(ctx.uri, 2);
    await h.waitFor(() => (api.state(ctx.key).viewsReady ?? []).filter(Boolean).length === 2, { timeout: 30_000, message: 'both panels to say ready' });
    const both = (lists) => lists.length === 2 && lists.every((list) => list.some((m) => m.type === 'invalidate'));
    let lists = await h.messagesOf(api, ctx.key, async () => {
      assert.equal((await post(ctx, { kind: 'insertRows', sheetId: 's1', at: 0, count: 1 }, 0)).result.accepted, true);
      await h.sleep(300); // time for a second message that must not come
    }, both, 'invalidate in both panels');
    assert.equal(lists.length, 2, 'two panels');
    const version = api.state(ctx.key).version;
    for (const [p, list] of lists.entries()) {
      const inv = list.filter((m) => m.type === 'invalidate');
      assert.equal(inv.length, 1, `panel ${p}: one invalidate`);
      assert.equal(inv[0].version, version);
      assert.equal(inv[0].meta.sheets.length, 2);
    }
    // Panel A moves "Two" to the front; panel B then addresses "Data" by its id.
    lists = await h.messagesOf(api, ctx.key, async () => {
      assert.equal((await post(ctx, { kind: 'sheetMove', sheetId: 's2', index: 0 }, 0)).result.accepted, true);
    }, both, 'panel B to learn the new order');
    assert.deepEqual(names(ctx), ['Two', 'Data']);
    const rename = await post(ctx, { kind: 'sheetRename', sheetId: 's1', name: 'Renamed' }, 1);
    assert.equal(rename.result.accepted, true, rename.result.reason);
    assert.deepEqual(names(ctx), ['Two', 'Renamed']);
    assert.equal((await post(ctx, { kind: 'sheetMove', sheetId: 's1', index: 0 }, 1)).result.accepted, true);
    assert.deepEqual(names(ctx), ['Renamed', 'Two']);
    const stale = await post(ctx, { kind: 'sheetRename', sheetId: 's2', name: 'Late' }, 0, version - 1);
    assert.deepEqual([stale.result.accepted, stale.result.code], [false, 'stale']);
    await saveClean(ctx);
    keepForExcel(ctx, 'split');
    const wb = await saved(ctx);
    assert.deepEqual(wb.worksheets.map((w) => w.name), ['Renamed', 'Two']);
    assert.equal(wb.getWorksheet('Two').getCell('A1').value.formula, 'Renamed!A4*10');
  });

  // p18-s4a fix round: a cell or format edit BEFORE a structural edit was accepted, but the save failed (V3s).
  const FIRST = {
    setCells: { kind: 'setCells', sheetId: 's1', cells: [[3, 0, '44']] },
    style: { kind: 'style', sheetId: 's1', ranges: [rg(3, 0)], delta: { bold: true } },
  };
  const THEN = {
    insertRows: [{ kind: 'insertRows', sheetId: 's1', at: 1, count: 1 }, 'Data', 5],
    deleteRows: [{ kind: 'deleteRows', sheetId: 's1', at: 0, count: 1 }, 'Data', 3],
    sort: [{ kind: 'sort', sheetId: 's1', range: rg(0, 0, 4, 2), key: 0, desc: true, header: false }, 'Data', { setCells: 1, style: 2 }],
    sheetRename: [{ kind: 'sheetRename', sheetId: 's1', name: 'Facts' }, 'Facts', 4],
    sheetDelete: [{ kind: 'sheetDelete', sheetId: 's2' }, 'Data', 4],
  };
  for (const [first, a] of Object.entries(FIRST)) {
    for (const [then, [b, sheet, at]] of Object.entries(THEN)) {
      test(`${first}, then ${then}: saved together, and with a save in between`, async () => {
        for (const between of [false, true]) {
          const ctx = await openBook(undefined, `${first}-${then}${between ? '-save' : ''}`);
          const one = await post(ctx, a);
          assert.equal(one.result.accepted, true, one.result.reason);
          if (between) await saveClean(ctx);
          if (then === 'sheetDelete') api.answer('sheetDelete', 'Delete');
          const two = await post(ctx, b);
          assert.equal(two.result.accepted, true, two.result.reason);
          await saveClean(ctx);
          keepForExcel(ctx, `${first}-${then}${between ? '-save' : ''}`);
          const cell = (await saved(ctx)).getWorksheet(sheet).getCell(`A${at[first] ?? at}`);
          if (first === 'setCells') assert.equal(cell.value, 44);
          else assert.deepEqual([cell.value, cell.font?.bold], [4, true]);
        }
      });
    }
  }

  test('Cancel on the sheetDelete and mergeClears prompts changes nothing', async () => {
    const ctx = await openBook(undefined, 'cancel');
    const cancel = await post(ctx, { kind: 'sheetDelete', sheetId: 's2' }); // no queued answer = Cancel
    assert.deepEqual([cancel.result.accepted, cancel.result.code], [false, 'blocked']);
    assert.deepEqual(names(ctx), ['Data', 'Two']);
    assert.equal(api.state(ctx.key).dirty, false);
    const before = await rowsOf(ctx);
    const merge = await post(ctx, { kind: 'merge', sheetId: 's1', range: rg(0, 0, 1, 0) });
    assert.deepEqual([merge.result.accepted, merge.result.code, merge.result.reason], [false, 'blocked', 'Cancelled. Nothing was changed.']);
    assert.deepEqual(await rowsOf(ctx), before);
    assert.equal(api.state(ctx.key).dirty, false);
  });
});
