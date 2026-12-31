// Webview tests for the edit options added after the editors of 0.2.5 (xlsx, and fill for csv): the fill handle, Ctrl+D and
// Ctrl+R. The mock host plans and applies every edit with the real edit model (planEdit / applyEdit), so the tests read what
// the grid shows after it.
'use strict';
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const H = require('./harness');

const KINDS = [
  'setCells', 'clear', 'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'style', 'merge', 'unmerge', 'resize',
  'sheetAdd', 'sheetRename', 'sheetDelete', 'sheetDuplicate', 'sheetMove', 'sheetHide', 'tabColor', 'fill', 'formatPaint', 'autoSum', 'freeze', 'hideLines', 'link',
];

async function editBook(build) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Data');
  for (let c = 1; c <= 8; c++) ws.getColumn(c).width = 12;
  build(ws, wb);
  return new Uint8Array(await wb.xlsx.writeBuffer());
}

/** An xlsx view with the real edit model; `host.edits` = the intents, `host.undo()` takes the last edit back (as a patch). */
function moreHost(build, opts = {}) {
  const S = H.renderer('sheet');
  let loading;
  const load = () => (loading ||= (async () => {
    const model = S.workbookToModel(await S.loadWorkbook(await editBook(build)));
    model.structureFacts = { lossy: [], positionContent: new Map(), filterColumns: new Map() };
    return model;
  })());
  const plans = [];
  const host = {
    kind: 'sheet',
    fileName: opts.fileName ?? 'more.xlsx',
    edits: [],
    version: 1,
    editState: opts.editState ?? { editable: true, kinds: KINDS },
    model: load,
    change(model, change) {
      host.version++;
      const id = change.sheetId;
      const [start, end] = change.rows ?? [0, 0];
      const { rows, styles } = model.getRows(model.sheetIndexOf(id), start, end);
      return { version: host.version, patches: [{ sheetId: id, start, end, rows, styles }], ...(change.meta ? { sheets: [model.refreshSheet(id)] } : {}) };
    },
    async undo() {
      const model = await load();
      return { type: 'patch', ...host.change(model, S.invertEdit(model, plans.pop())) };
    },
    async receive(msg) {
      const model = await load();
      switch (msg.type) {
        case 'ready':
          return [{ type: 'init', kind: 'sheet', fileName: host.fileName, meta: model.getMeta(), readOnly: !host.editState.editable, version: host.version, editState: host.editState }];
        case 'getRows': {
          const { rows, styles } = model.getRows(msg.sheet, msg.start, msg.end, msg.c0, msg.c1);
          const cols = msg.c0 === undefined ? {} : { c0: msg.c0, c1: msg.c1 };
          return [{ type: 'rows', reqId: msg.reqId, sheet: msg.sheet, sheetId: model.sheetIdAt(msg.sheet), version: host.version, start: msg.start, end: msg.end, ...cols, rows, styles }];
        }
        case 'getStats':
          return [{ type: 'stats', reqId: msg.reqId, stats: model.getStats(msg.sheet, msg.ranges) }];
        case 'edit': {
          host.edits.push(msg.intent);
          const plan = S.planEdit(model, msg.intent);
          const answer = { type: 'editResult', editId: msg.editId, version: host.version };
          if ('noop' in plan) return [{ ...answer, accepted: true }];
          if (!plan.after) return [{ ...answer, accepted: false, code: 'blocked', reason: plan.invalid ?? plan.blocked[0].message }];
          plans.push(plan);
          return [{ ...answer, accepted: true, ...host.change(model, S.applyEdit(model, plan)) }];
        }
        default:
          return [];
      }
    },
  };
  return host;
}

const status = (view) => view.eval(() => document.querySelector('.fv-status-msg')?.textContent || '');

/** The values of a range of the model, row by row ('=...' for a formula). */
async function values(host, r0, c0, r1, c1) {
  const model = await host.model();
  return Array.from({ length: r1 - r0 + 1 }, (_, i) => Array.from({ length: c1 - c0 + 1 }, (_x, j) => {
    const st = model.cellState('s1', r0 + i, c0 + j);
    return st.formula !== undefined ? `=${st.formula}` : st.value?.v;
  }));
}

/** Middle of the fill handle. */
const handle = (view) => view.eval(() => {
  const e = [...document.querySelectorAll('.fv-fill-handle')].find((x) => x.offsetParent);
  if (!e) return null;
  const r = e.getBoundingClientRect();
  return { x: r.left + r.width / 2, y: r.top + r.height / 2, bg: getComputedStyle(e).backgroundColor };
});

async function dragHandle(view, to, mods = []) {
  const p = view.page;
  const from = await handle(view);
  assert.ok(from, 'the fill handle is shown');
  await p.mouse.move(from.x, from.y);
  assert.equal(await view.eval(() => getComputedStyle(document.querySelector('.fv-scroller')).cursor), 'crosshair');
  await p.mouse.down();
  for (const m of mods) await p.keyboard.down(m);
  await p.mouse.move((from.x + to.x) / 2, (from.y + to.y) / 2, { steps: 4 });
  await p.mouse.move(to.x, to.y, { steps: 4 });
  return async () => {
    await p.mouse.up();
    for (const m of mods) await p.keyboard.up(m);
    await view.settle();
  };
}

const fillBook = (ws) => {
  ws.getCell('A1').value = 1;
  ws.getCell('A2').value = 3;
  ws.getCell('B1').value = { formula: 'A1*2', result: 2 };
  ws.getCell('C1').value = 'Jan';
  ws.getCell('D1').value = 5;
};

H.suite('sheet: more edit options', ({ test }) => {
  test('F1 fill handle: a drag continues the series, the range is selected, undo takes all of it back', (h) => {
    const host = moreHost(fillBook);
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('A1:A2');
      const drop = await dragHandle(view, await g.cellXY(5, 0));
      assert.equal(await status(view), 'Fill A1:A6');
      assert.ok(await view.eval(() => [...document.querySelectorAll('.fv-fill-to')].some((e) => e.offsetParent)), 'the reached range is shown');
      await drop();
      assert.deepEqual(host.edits, [{ kind: 'fill', sheetId: 's1', from: { r0: 0, c0: 0, r1: 1, c1: 0 }, to: { r0: 0, c0: 0, r1: 5, c1: 0 }, mode: 'auto' }]);
      assert.deepEqual((await values(host, 0, 0, 5, 0)).flat(), [1, 3, 5, 7, 9, 11]);
      assert.equal(await g.nameBox(), 'A1:A6');
      assert.equal(await status(view), 'Filled A1:A6.');
      assert.ok(await view.eval(() => [...document.querySelectorAll('.fv-c')].some((e) => e.textContent === '11')));
      await view.push(await host.undo());
      await view.settle();
      assert.deepEqual((await values(host, 0, 0, 5, 0)).flat(), [1, 3, undefined, undefined, undefined, undefined]);
    });
  });

  test('F2 fill handle: right, Ctrl on one number, a drag inside does nothing, Escape cancels', (h) => {
    const host = moreHost(fillBook);
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('D1');
      await (await dragHandle(view, await g.cellXY(0, 6)))();
      assert.deepEqual((await values(host, 0, 3, 0, 6)).flat(), [5, 5, 5, 5]);
      await g.goto('D1');
      await (await dragHandle(view, await g.cellXY(3, 3), ['Control']))();
      assert.equal(host.edits.at(-1).mode, 'series');
      assert.deepEqual((await values(host, 0, 3, 3, 3)).flat(), [5, 6, 7, 8]);
      await g.goto('D1:D4');
      const n = host.edits.length;
      await (await dragHandle(view, await g.cellXY(1, 3)))();
      const drop = await dragHandle(view, await g.cellXY(7, 3));
      await view.page.keyboard.press('Escape');
      await drop();
      assert.equal(host.edits.length, n);
      assert.equal(await status(view), 'Fill cancelled.');
    });
  });

  test('F3 Ctrl+D and Ctrl+R copy the first row / column, one cell takes the cell above / left; the keys do not reach VS Code', (h) => {
    const host = moreHost(fillBook);
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('B1:B3');
      await g.press('d', ['Control']);
      assert.deepEqual((await values(host, 0, 1, 2, 1)).flat(), ['=A1*2', '=A2*2', '=A3*2']);
      await g.goto('C2');
      await g.press('d', ['Control']);
      assert.deepEqual((await values(host, 0, 2, 1, 2)).flat(), ['Jan', 'Jan']);
      assert.equal(await g.nameBox(), 'C2');
      await g.goto('B3:D3');
      await g.press('r', ['Control']);
      assert.deepEqual((await values(host, 2, 1, 2, 3)).flat(), ['=A3*2', '=B3*2', '=C3*2']);
      await g.goto('A1');
      await g.press('d', ['Control']);
      assert.equal(await status(view), 'There is no row above to copy from.');
      assert.deepEqual(await view.eval(() => window.__fwd.filter((k) => /Ctrl\+[dr]/i.test(k))), []);
    });
  });

  test('F4 the cell menu fills and continues a series; no handle in a read-only grid or for a whole column', (h) => {
    const host = moreHost(fillBook);
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('C1:C4');
      await g.press('F10', ['Shift']);
      const labels = await view.eval(() => [...document.querySelectorAll('.fv-menu .fv-menu-label')].map((e) => e.textContent));
      for (const l of ['Fill down', 'Fill right', 'Continue series down', 'Continue series right']) assert.ok(labels.includes(l), l);
      await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].find((e) => e.textContent.startsWith('Continue series down')).click());
      await view.settle();
      assert.deepEqual((await values(host, 0, 2, 3, 2)).flat(), ['Jan', 'Feb', 'Mar', 'Apr']);
      await g.clickHdr('col', 'C');
      assert.equal(await handle(view), null);
      await g.goto('A1');
      assert.ok(await handle(view));
      await view.push({ type: 'editState', state: { editable: false, reason: 'Read-only' } });
      await view.settle();
      assert.equal(await handle(view), null);
      await g.press('d', ['Control']);
      assert.match(await status(view), /read-only/);
    });
  });

  const tool = (view, label) => view.eval((l) => {
    const b = document.querySelector(`.fv-tb-btn[aria-label="${l}"]`);
    return { text: b.textContent, pressed: b.getAttribute('aria-pressed'), hidden: b.hidden };
  }, label);
  const click = (view, label) => view.eval((l) => document.querySelector(`.fv-tb-btn[aria-label="${l}"]`).click(), label);
  const pick = (view, label) => view.eval((l) => [...document.querySelectorAll('.fv-menu-item')].find((e) => e.querySelector('.fv-menu-label')?.textContent === l).click(), label);

  test('S1 font, font size and strikethrough: the buttons show the active cell, the row grows, "Other" takes a typed value', (h) => {
    const host = moreHost(fillBook);
    return h.use(host, { width: 1600 }, async (view) => {
      const g = H.grid(view);
      await g.goto('A1');
      assert.deepEqual([(await tool(view, 'Font')).text, (await tool(view, 'Font size')).text], ['Calibri', '11']);
      await click(view, 'Font size');
      await pick(view, '24');
      await view.settle();
      assert.equal((await tool(view, 'Font size')).text, '24');
      assert.equal(await status(view), 'Font size: 24.');
      assert.equal(await view.eval(() => getComputedStyle([...document.querySelectorAll('.fv-c')].find((e) => e.textContent === '1')).fontSize), '32px');
      assert.equal((await host.model()).getMeta().sheets[0].rows[0].h, 42);
      await click(view, 'Font');
      await pick(view, 'Georgia');
      await view.settle();
      assert.equal((await tool(view, 'Font')).text, 'Georgia');
      await g.press('5', ['Control']);
      assert.equal((await tool(view, 'Strikethrough')).pressed, 'true');
      assert.equal(await status(view), 'Strikethrough on.');
      await click(view, 'Font size');
      await pick(view, 'Other size…');
      await view.page.keyboard.type('500');
      await view.page.keyboard.press('Enter');
      assert.match(await view.eval(() => document.querySelector('.fv-size-note').textContent), /1 to 409/);
      await view.page.keyboard.type('10,5');
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.equal(host.edits.at(-1).delta.fontSize, 10.5);
      assert.equal((await tool(view, 'Font size')).text, '10.5');
    });
  });

  test('P1 format painter: the next selected cells get the format; a double click keeps it on, Escape stops it; Enter from the keyboard', (h) => {
    const host = moreHost((ws) => {
      fillBook(ws);
      ws.getCell('A1').font = { bold: true };
      ws.getCell('B1').font = { italic: true };
    });
    const font = async (r, c) => (await host.model()).lookOf('s1', r, c).font;
    return h.use(host, { width: 1600 }, async (view) => {
      const g = H.grid(view);
      await g.goto('A1:B1');
      await click(view, 'Format painter');
      assert.equal((await tool(view, 'Format painter')).pressed, 'true');
      assert.match(await status(view), /^Format of A1:B1 copied/);
      await g.clickCell(3, 2);
      await view.settle();
      assert.deepEqual([await font(3, 2), await font(3, 3)], [{ bold: true }, { italic: true }]);
      assert.equal(await g.nameBox(), 'C4:D4');
      assert.equal(await status(view), 'Copied the format to C4:D4.');
      assert.equal((await tool(view, 'Format painter')).pressed, 'false');
      await g.goto('B1');
      await view.eval(() => {
        const b = document.querySelector('.fv-tb-btn[aria-label="Format painter"]');
        for (const t of ['click', 'click', 'dblclick']) b.dispatchEvent(new MouseEvent(t, { bubbles: true }));
      });
      await g.clickCell(5, 0);
      await g.clickCell(6, 0);
      await view.settle();
      assert.deepEqual([await font(5, 0), await font(6, 0)], [{ italic: true }, { italic: true }]);
      await g.press('ArrowDown');
      await g.press('Enter');
      assert.deepEqual(await font(7, 0), { italic: true });
      await g.press('Escape');
      assert.equal(await status(view), 'Format painter off.');
      const n = host.edits.length;
      await g.clickCell(6, 3);
      await view.settle();
      assert.equal(host.edits.length, n);
      await click(view, 'Format painter');
      await g.clickHdr('col', 'D');
      assert.match(await status(view), /not whole rows/);
      await g.press('Escape');
    });
  });

  test('V1 paste values: Ctrl+Shift+V and the cell menu give results, exact numbers and date numbers; a normal paste is as before', (h) => {
    const host = moreHost((ws) => {
      ws.getCell('A1').value = { formula: '10/3', result: 10 / 3 };
      ws.getCell('A1').numFmt = '0.00';
      ws.getCell('B1').value = new Date(Date.UTC(2026, 0, 30));
      ws.getCell('B1').numFmt = 'dd mmm yyyy';
      ws.getCell('C1').value = '007';
    });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('A1:C1');
      const { text, html } = await g.copy();
      await view.eval((t, x) => {
        navigator.clipboard.read = async () => [new ClipboardItem({ 'text/plain': new Blob([t], { type: 'text/plain' }), 'text/html': new Blob([x], { type: 'text/html' }) })];
        window.__fwd = [];
      }, text, html);
      await g.goto('A3');
      await g.press('V', ['Control', 'Shift']);
      await view.after(100);
      await view.settle();
      assert.deepEqual((await values(host, 2, 0, 2, 2)).flat(), [3.33333333333333, 46052, '007']);
      assert.equal((await host.model()).lookOf('s1', 2, 1).numFmt, undefined);
      assert.deepEqual(await view.eval(() => window.__fwd.filter((k) => /Shift\+V/i.test(k))), []);
      await g.goto('A5');
      await g.press('F10', ['Shift']);
      await pick(view, 'Paste values');
      await view.after(100);
      await view.settle();
      assert.equal(host.edits.at(-1).values, true);
      assert.equal((await values(host, 4, 0, 4, 0))[0][0], 3.33333333333333);
      await g.goto('A7');
      await g.press('F10', ['Shift']);
      await pick(view, 'Paste');
      await view.after(100);
      await view.settle();
      assert.equal(host.edits.at(-1).values, undefined);
      assert.equal((await values(host, 6, 0, 6, 0))[0][0], 3.33);
    });
  });

  test('A1 AutoSum: Alt+= and the toolbar button; a whole column is summed below its last row', (h) => {
    const host = moreHost(fillBook);
    return h.use(host, { width: 1600 }, async (view) => {
      const g = H.grid(view);
      await g.goto('A3');
      await g.press('=', ['Alt']);
      assert.equal((await values(host, 2, 0, 2, 0))[0][0], '=SUM(A1:A2)');
      assert.equal(await status(view), 'Added the sum.');
      await view.push(await host.undo());
      await view.settle();
      await g.clickHdr('col', 'A');
      await click(view, 'AutoSum');
      await view.settle();
      assert.deepEqual(host.edits.at(-1).range, { r0: 0, c0: 0, r1: 1, c1: 0 });
      assert.equal((await values(host, 2, 0, 2, 0))[0][0], '=SUM(A1:A2)');
      await g.goto('F9');
      await g.press('=', ['Alt']);
      assert.equal(await status(view), 'There are no numbers here to add up.');
    });
  });

  test('Z1 freeze panes from the toolbar menu; hide and unhide from the header menu', (h) => {
    const host = moreHost((ws) => {
      for (let r = 1; r <= 60; r++) ws.addRow([r, r, r]);
    });
    return h.use(host, { width: 1600 }, async (view) => {
      const g = H.grid(view);
      const frozen = async () => (await host.model()).getMeta().sheets[0].frozen;
      await g.goto('B3');
      await click(view, 'Freeze panes');
      await pick(view, 'Freeze at B3');
      await view.settle();
      assert.deepEqual(await frozen(), { rows: 2, cols: 1 });
      assert.equal(await status(view), 'Froze 2 rows and 1 column.');
      assert.ok(await view.eval(() => [...document.querySelectorAll('.fv-scroller *')].length > 0));
      await click(view, 'Freeze panes');
      await pick(view, 'Unfreeze panes');
      await view.settle();
      assert.deepEqual(await frozen(), { rows: 0, cols: 0 });
      await g.goto('A55');
      await click(view, 'Freeze panes');
      await pick(view, 'Freeze at A55');
      assert.match(await status(view), /fill the window/);
      await g.goto('A1');
      await g.clickHdr('row', '2');
      await g.clickHdr('row', '4', ['Shift']);
      await g.press('F10', ['Shift']);
      await pick(view, 'Hide 3 rows');
      await view.settle();
      assert.equal(await status(view), 'Hid 3 rows.');
      assert.equal((await host.model()).rowHiddenAt('s1', 2), true);
      await g.goto('A5');
      await g.press('F10', ['Shift']);
      await pick(view, 'Unhide 3 rows');
      await view.settle();
      assert.equal((await host.model()).rowHiddenAt('s1', 2), false);
      await g.clickHdr('col', 'B');
      await g.press('F10', ['Shift']);
      await pick(view, 'Hide 1 column');
      await view.settle();
      assert.equal((await host.model()).getMeta().sheets[0].cols[1].hidden, true);
    });
  });

  test('L1 link: Ctrl+K, the toolbar and the cell menu add, change and remove a link; the key does not reach VS Code', (h) => {
    const host = moreHost((ws) => ws.addRow(['Site', 5, { formula: '1+1', result: 2 }]));
    return h.use(host, { width: 1600 }, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      const labels = () => view.eval(() => [...document.querySelectorAll('.fv-size input')].map((e) => e.getAttribute('aria-label')));
      const ctrlK = async () => {
        await p.keyboard.down('Control');
        await p.keyboard.press('k');
        await p.keyboard.up('Control');
        await view.settle();
      };
      await view.eval(() => {
        window.__k = [];
        window.addEventListener('keydown', (e) => e.key === 'k' && !e.defaultPrevented && window.__k.push(e.key));
      });
      await g.goto('A1');
      await ctrlK();
      assert.deepEqual(await labels(), ['Address', 'Text']);
      assert.deepEqual(await view.eval(() => window.__k), []);
      await p.keyboard.press('Enter');
      assert.match(await view.eval(() => document.querySelector('.fv-size-note').textContent), /Type an address/);
      await p.keyboard.type('example.com');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.equal(await status(view), 'Changed the link.');
      assert.deepEqual(host.edits.at(-1), { kind: 'link', sheetId: 's1', r: 0, c: 0, target: 'example.com' });
      assert.equal(await view.eval(() => document.querySelectorAll('.fv-link').length), 1);
      assert.match(await view.eval(() => document.activeElement.className), /fv-scroller/, 'the focus is back in the grid');
      await click(view, 'Link');
      assert.equal(await view.eval(() => document.querySelector('.fv-size input').value), 'https://example.com');
      assert.equal(await view.eval(() => document.querySelector('.fv-size').getAttribute('aria-label')), 'Change link');
      await p.keyboard.press('Escape');
      const n = host.edits.length;
      await g.press('F10', ['Shift']);
      await pick(view, 'Remove link');
      await view.settle();
      assert.equal(host.edits.length, n + 1);
      assert.equal(await status(view), 'Removed the link.');
      assert.equal(await view.eval(() => document.querySelectorAll('.fv-link').length), 0);
      await g.goto('B1');
      await ctrlK();
      assert.deepEqual(await labels(), ['Address'], 'a number keeps its value');
      await p.keyboard.type('javascript:x');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.match(await status(view), /Type a web address/);
      await g.goto('C1');
      await ctrlK();
      assert.match(await status(view), /HYPERLINK/);
      assert.deepEqual(await labels(), []);
    });
  });

  test('L2 link: a text with line breaks is not offered and stays as it is', (h) => {
    const host = moreHost((ws) => ws.addRow(['one\ntwo']));
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('A1');
      await g.press('k', ['Control']);
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.fv-size input')].map((e) => e.getAttribute('aria-label'))), ['Address']);
      await view.page.keyboard.type('https://a.example');
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual(host.edits, [{ kind: 'link', sheetId: 's1', r: 0, c: 0, target: 'https://a.example' }]);
      assert.deepEqual(await values(host, 0, 0, 0, 0), [['one\ntwo']]);
    });
  });

  test('F9 "Continue series down" reads the rows that are not loaded: none of them is overwritten', (h) => {
    const host = moreHost((ws) => {
      for (let r = 1; r <= 3000; r++) ws.addRow([r % 2 ? r : `x${r}`, r === 1 ? 5 : null]);
    });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('A1:A3004');
      await g.press('F10', ['Shift']);
      await pick(view, 'Continue series down');
      await view.page.waitForFunction(() => /Filled/.test(document.querySelector('.fv-status-msg')?.textContent || ''));
      assert.deepEqual(host.edits[0].from, { r0: 0, c0: 0, r1: 2999, c1: 0 });
      // the first cell is far above the window: one number still counts up
      await g.goto('B1:B2000');
      await g.press('F10', ['Shift']);
      await pick(view, 'Continue series down');
      await view.page.waitForFunction(() => /B1:B2000/.test(document.querySelector('.fv-status-msg')?.textContent || ''));
      assert.deepEqual([host.edits[1].from, host.edits[1].mode], [{ r0: 0, c0: 1, r1: 0, c1: 1 }, 'series']);
    });
  });

  test('F11 fill handle: a drag straight down or to the right goes that way, a click that shakes fills nothing', (h) => {
    const host = moreHost((ws) => {
      for (let r = 1; r <= 60; r++) ws.addRow([r, r * 2, r * 3]);
      ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 1 }];
    });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const drag = async (range, dx, dy) => {
        await g.goto(range);
        const from = await handle(view);
        await (await dragHandle(view, { x: from.x + dx, y: from.y + dy }))();
        await view.settle();
        return host.edits.at(-1)?.to;
      };
      assert.equal(await drag('B6:B7', 3, 3), undefined);
      assert.deepEqual(await drag('B6:B7', 0, 45), { r0: 5, c0: 1, r1: 9, c1: 1 });
      assert.deepEqual(await drag('B6:B7', 30, 2), { r0: 5, c0: 1, r1: 6, c1: 2 });
      assert.deepEqual(await drag('A1', 0, 30), { r0: 0, c0: 0, r1: 2, c1: 0 }, 'from the frozen rows into the others');
      await g.goto('C50');
      assert.deepEqual(await drag('C40', -10, -60), { r0: 37, c0: 2, r1: 39, c1: 2 }, 'scrolled, up');
    });
  });

  test('F10 fill handle: another sheet opened during the drag ends it', (h) => {
    const host = moreHost((ws, wb) => {
      ws.addRow([1]);
      ws.addRow([2]);
      wb.addWorksheet('Two').addRow(['x']);
    });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('A1:A2');
      const drop = await dragHandle(view, await g.cellXY(5, 0));
      await g.press('PageDown', ['Control']);
      await drop();
      await view.settle();
      assert.deepEqual(host.edits, []);
    });
  });

  test('H9 the size 0 for more than 1,000 rows is one entry (the host takes at most 1,000)', (h) => {
    const host = moreHost((ws) => {
      for (let r = 1; r <= 1600; r++) ws.addRow([r]);
    });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('A2:A1501');
      await g.press('F10', ['Shift']);
      await pick(view, 'Row height…');
      await view.page.keyboard.type('0');
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual(host.edits, [{ kind: 'hideLines', sheetId: 's1', axis: 'row', lines: [[1, 1500]], hidden: true }]);
    });
  });
});
