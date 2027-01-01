// Webview tests for the edit options added after the editors of 0.2.5 (xlsx, and fill for csv): the fill handle, Ctrl+D and
// Ctrl+R. The mock host plans and applies every edit with the real edit model (planEdit / applyEdit), so the tests read what
// the grid shows after it.
'use strict';
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const H = require('./harness');

const KINDS = [
  'setCells', 'clear', 'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'style', 'merge', 'unmerge', 'resize',
  'sheetAdd', 'sheetRename', 'sheetDelete', 'sheetDuplicate', 'sheetMove', 'sheetHide', 'tabColor', 'fill', 'formatPaint', 'autoSum', 'freeze', 'hideLines', 'link', 'note', 'moveCells', 'validation', 'condFormat', 'name', 'dedupe', 'changeText',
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
          if (!plan.after) return [{ ...answer, accepted: false, code: plan.invalid ? 'invalid' : 'blocked', reason: plan.invalid ?? plan.blocked[0].message }];
          plans.push(plan);
          const change = S.applyEdit(model, plan);
          if (plan.kind === 'moveCells' || plan.kind === 'name' || plan.kind === 'dedupe') return [{ ...answer, accepted: true, version: ++host.version }, { type: 'invalidate', meta: model.getMeta(), version: host.version, editId: msg.editId }];
          return [{ ...answer, accepted: true, ...host.change(model, change) }];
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

  test('V2 paste transposed: rows become columns, shorter rows are filled, cut cells are refused', (h) => {
    const host = moreHost((ws) => {
      ws.addRow(['a', 1, '007']);
      ws.addRow(['b', 2]);
    });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const turn = async (to) => {
        await g.goto(to);
        await g.press('F10', ['Shift']);
        await pick(view, 'Paste transposed');
        await view.after(100);
        await view.settle();
      };
      await g.goto('A1:C2');
      const { text, html } = await g.copy();
      const clip = (t, x) => view.eval((plain, rich) => {
        navigator.clipboard.read = async () => [new ClipboardItem({ 'text/plain': new Blob([plain], { type: 'text/plain' }), ...(rich ? { 'text/html': new Blob([rich], { type: 'text/html' }) } : {}) })];
      }, t, x);
      await clip(text, html);
      await turn('E1');
      assert.deepEqual(await values(host, 0, 4, 2, 5), [['a', 'b'], [1, 2], ['007', undefined]]);
      assert.equal(await view.eval(() => document.querySelector('.fv-namebox').value), 'E1:F3');
      await clip('x\r\ny\tz');
      await turn('A10');
      assert.deepEqual(await values(host, 9, 0, 10, 1), [['x', 'y'], [undefined, 'z']]);
      const n = host.edits.length;
      await g.goto('A1');
      await g.press('x', ['Control']);
      await clip('a');
      await turn('A15');
      assert.match(await status(view), /not with cut cells/);
      assert.equal(host.edits.length, n);
    });
  });

  test('V3 paste transposed: a long list with one wide row is refused at once, it does not fill the memory', (h) => {
    const host = moreHost((ws) => ws.addRow(['a']));
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('C1');
      await view.eval(() => {
        const text = `${'x\n'.repeat(60000)}${'y\t'.repeat(1000)}`;
        navigator.clipboard.read = async () => [new ClipboardItem({ 'text/plain': new Blob([text], { type: 'text/plain' }) })];
        const from = Array.from;
        window.__made = 0;
        Array.from = function (...args) {
          const out = from.apply(this, args);
          if (Array.isArray(out[0])) window.__made += out.length * out[0].length;
          return out;
        };
      });
      await g.press('F10', ['Shift']);
      await pick(view, 'Paste transposed');
      await view.after(300);
      await view.settle();
      assert.match(await status(view), /too large \(max 1,000,000 cells\)/);
      assert.equal(host.edits.length, 0);
      assert.ok((await view.eval(() => window.__made)) < 1e6, 'the turned table is not made');
    });
  });

  test('T1 change text: the menu changes the selected texts; whole columns are sent as their used rows', (h) => {
    const host = moreHost((ws) => {
      ws.addRow([' ann lee ', 5]);
      ws.addRow(['bob', 6]);
    });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('A1:B2');
      for (const label of ['Trim spaces', 'First Letter Of Each Word']) {
        await g.press('F10', ['Shift']);
        await pick(view, 'Change text');
        await pick(view, label);
        await view.settle();
      }
      assert.deepEqual(await values(host, 0, 0, 1, 1), [['Ann Lee', 5], ['Bob', 6]]);
      await g.clickHdr('col', 'A');
      await g.press('F10', ['Shift']);
      await pick(view, 'Change text');
      await pick(view, 'UPPER CASE');
      await view.settle();
      assert.deepEqual(host.edits.at(-1), { kind: 'changeText', sheetId: 's1', ranges: [{ r0: 0, c0: 0, r1: 1, c1: 0 }], how: 'upper' });
      assert.deepEqual(await values(host, 0, 0, 1, 1), [['ANN LEE', 5], ['BOB', 6]]);
    });
  });

  test('T2 remove duplicate rows: the dialog says which rows; typing goes on after "nothing found"', (h) => {
    const host = moreHost((ws) => [['Name', 1], ['x', 2], ['X', 2], ['y', 3]].forEach((v) => ws.addRow(v)));
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const open = async () => {
        await g.press('F10', ['Shift']);
        await pick(view, 'Remove duplicate rows…');
        return view.eval(() => document.querySelector('.fv-dialog').textContent);
      };
      await g.goto('B3');
      const text = await open();
      assert.match(text, /A1:B4/);
      assert.match(text, /Row 1 is the header/);
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual(host.edits, [{ kind: 'dedupe', sheetId: 's1', range: { r0: 0, c0: 0, r1: 3, c1: 1 }, header: true }]);
      assert.deepEqual(await values(host, 0, 0, 3, 1), [['Name', 1], ['x', 2], ['y', 3], [undefined, undefined]]);
      await g.goto('A1:B3');
      await open();
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.equal(host.edits.length, 2);
      await g.goto('A5');
      await view.page.keyboard.type('new');
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual(host.edits.at(-1), { kind: 'setCells', sheetId: 's1', cells: [[4, 0, 'new']] });
    });
  });

  test('N3 names: more than 200 names are found by a part of the name and can be changed', (h) => {
    const host = moreHost((ws, wb) => {
      fillBook(ws);
      for (let k = 100; k < 350; k++) wb.definedNames.add(`Data!$A$${k}`, `Item_${k}`);
    });
    return h.use(host, {}, async (view) => {
      const labels = () => view.eval(() => [...document.querySelectorAll('.fv-menu-label')].map((e) => e.textContent));
      await view.eval(() => document.querySelector('.fv-names-open').click());
      assert.equal((await labels()).at(-1), '50 more: find a name…');
      await pick(view, '50 more: find a name…');
      await view.page.keyboard.type('nothing');
      await view.page.keyboard.press('Enter');
      assert.match(await view.eval(() => document.querySelector('.fv-dialog').textContent), /No name has this text/);
      await view.page.keyboard.press('Escape');
      await view.eval(() => document.querySelector('.fv-names-open').click());
      await pick(view, '50 more: find a name…');
      await view.page.keyboard.type('m_34');
      await view.page.keyboard.press('Enter');
      assert.deepEqual(await labels(), Array.from({ length: 10 }, (_, k) => `Item_34${k}`));
      await pick(view, 'Item_349');
      await pick(view, 'Change…');
      assert.equal(await view.eval(() => document.querySelector('.fv-dialog input').value), 'Item_349');
      await view.eval(() => (document.querySelectorAll('.fv-dialog input')[1].value = 'B1'));
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual(host.edits.at(-1).rule, { name: 'Item_349', refersTo: 'B1' });
      assert.equal((await host.model()).definedNames().find((n) => n.name === 'Item_349').text, 'Data!$B$1');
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
    const host = moreHost((ws) => {
      ws.addRow(['Site', 5, { formula: '1+1', result: 2 }]);
      ws.getCell('D90').value = { formula: 'HYPERLINK("https://x.example","x")', result: 'x' }; // (not on the screen)
    });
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
      await g.goto('D90');
      await ctrlK();
      assert.match(await status(view), /HYPERLINK/);
      assert.deepEqual(await labels(), []);
      await g.goto('C1');
      await ctrlK();
      assert.deepEqual(await labels(), ['Address'], 'a formula stays');
      await p.keyboard.type('example.com');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.equal(await status(view), 'Changed the link.');
      assert.deepEqual(await values(host, 0, 2, 0, 2), [['=1+1']]);
    });
  });

  test('N1 note: Shift+F2 and the cell menu add, change and delete a note; Enter makes a new line, Ctrl+Enter saves', (h) => {
    const host = moreHost((ws) => ws.addRow(['Site', 5]));
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      const box = () => view.eval(() => {
        const e = document.querySelector('.fv-size textarea');
        return e && { value: e.value, label: e.getAttribute('aria-label'), title: document.querySelector('.fv-size').getAttribute('aria-label'), focus: document.activeElement === e };
      });
      const save = async () => {
        await p.keyboard.down('Control');
        await p.keyboard.press('Enter');
        await p.keyboard.up('Control');
        await view.settle();
      };
      await g.goto('B1');
      await g.press('F2', ['Shift']);
      assert.deepEqual(await box(), { value: '', label: 'Note of B1', title: 'Add note', focus: true });
      await save();
      assert.match(await view.eval(() => document.querySelector('.fv-size-note').textContent), /Type a text/);
      await p.keyboard.type('one');
      await p.keyboard.press('Enter');
      await p.keyboard.type('two');
      await save();
      assert.deepEqual(host.edits, [{ kind: 'note', sheetId: 's1', r: 0, c: 1, text: 'one\ntwo' }]);
      assert.equal(await status(view), 'Saved the note.');
      assert.equal(await view.eval(() => document.querySelectorAll('.fv-note').length), 1, 'the cell has the mark of a note');
      assert.match(await view.eval(() => document.activeElement.className), /fv-scroller/, 'the focus is back in the grid');
      await g.press('F10', ['Shift']);
      await pick(view, 'Edit note…');
      assert.equal((await box()).value, 'one\ntwo');
      await p.keyboard.press('Escape');
      assert.equal(await box(), null);
      await g.press('F10', ['Shift']);
      await pick(view, 'Delete note');
      await view.settle();
      assert.equal(host.edits.at(-1).text, null);
      assert.equal(await status(view), 'Deleted the note.');
      assert.equal(await view.eval(() => document.querySelectorAll('.fv-note').length), 0);
      await view.push(await host.undo());
      await view.settle();
      assert.equal(await view.eval(() => document.querySelectorAll('.fv-note').length), 1);
    });
  });

  test('N2 note: a read-only view has no note tools, and a narrow panel shows the whole box', (h) => {
    const host = moreHost((ws) => ws.addRow(['x']), { editState: { editable: false, reason: 'locked' } });
    return h.use(host, { width: 320, height: 300 }, async (view) => {
      const g = H.grid(view);
      await g.goto('A1');
      await g.press('F2', ['Shift']);
      assert.equal(await view.eval(() => document.querySelectorAll('.fv-size').length), 0);
      await view.push({ type: 'editState', state: { editable: true, kinds: KINDS } });
      await view.settle();
      await g.press('F2', ['Shift']);
      const r = await view.eval(() => {
        const b = document.querySelector('.fv-size').getBoundingClientRect();
        return [b.left >= 0, b.top >= 0, b.right <= window.innerWidth, b.bottom <= window.innerHeight];
      });
      assert.deepEqual(r, [true, true, true, true]);
    });
  });

  /** The shown fields of the open dialog, by name. */
  const dialog = (view) => view.eval(() => {
    const el = document.querySelector('.fv-size');
    if (!el) return null;
    const out = {};
    for (const e of el.querySelectorAll('input, select, textarea')) if (e.offsetParent) out[e.getAttribute('aria-label') ?? e.closest('label').textContent] = e.type === 'checkbox' ? e.checked : e.value;
    return out;
  });
  const setField = (view, label, value) => view.eval((l, v) => {
    const e = [...document.querySelectorAll('.fv-size :is(input, select, textarea)')].find((x) => x.offsetParent && (x.getAttribute('aria-label') ?? x.closest('label').textContent) === l);
    if (!e) throw new Error(`no field ${l}`);
    if (typeof v === 'boolean') e.checked = v;
    else e.value = v;
    e.dispatchEvent(new Event('change', { bubbles: true }));
  }, label, value);
  const okButton = (view) => view.eval(() => [...document.querySelectorAll('.fv-size .fv-btn')].find((b) => b.textContent === 'OK').click());

  test('D1 data validation: the dialog makes, shows, changes and removes a rule; the input message is beside the cell', (h) => {
    const host = moreHost((ws) => ws.addRow(['a', 'b']));
    return h.use(host, { width: 1400 }, async (view) => {
      const g = H.grid(view);
      const message = () => view.eval(() => { const e = document.querySelector('.fv-cell-message'); return e.hidden ? null : e.innerText; });
      await g.goto('A1:A3');
      await click(view, 'Cell rules');
      await pick(view, 'Data validation…');
      assert.deepEqual(await dialog(view), { 'Allowed values': 'none', 'Title of the input message': '', 'Input message': '' });
      await setField(view, 'Allowed values', 'whole');
      assert.deepEqual(Object.keys(await dialog(view)), ['Allowed values', 'Comparison', 'From', 'To', 'An empty cell is allowed', 'A wrong value', 'Title of the error message', 'Error message', 'Title of the input message', 'Input message']);
      await okButton(view);
      assert.match(await view.eval(() => document.querySelector('.fv-size-note').textContent), /Type the value/);
      await setField(view, 'From', '9');
      await setField(view, 'To', '1');
      await setField(view, 'Input message', 'One to nine');
      await okButton(view);
      await view.settle();
      assert.match(await view.eval(() => document.querySelector('.fv-size-note').textContent), /must not be greater/, 'refused: the dialog is back with what was typed');
      assert.equal((await dialog(view)).From, '9');
      await setField(view, 'From', '1');
      await setField(view, 'To', '9');
      await okButton(view);
      await view.settle();
      assert.equal(await dialog(view), null);
      assert.deepEqual(host.edits.at(-1), { kind: 'validation', sheetId: 's1', ranges: [{ r0: 0, c0: 0, r1: 2, c1: 0 }], rule: { type: 'whole', blank: true, values: ['1', '9'], operator: 'between', error: { style: 'stop', title: '', text: '' }, prompt: { title: '', text: 'One to nine' } } });
      assert.equal(await message(), 'One to nine');
      const box = await view.eval(() => [document.querySelector('.fv-cell-message').getBoundingClientRect().top, [...document.querySelectorAll('.fv-sel-active')].find((e) => e.offsetParent).getBoundingClientRect().bottom]);
      assert.ok(box[0] >= box[1], 'the message is under the cell');
      await g.press('Escape');
      assert.equal(await message(), null);
      await g.goto('B1');
      await g.goto('A2');
      assert.equal(await message(), 'One to nine');
      await view.page.keyboard.type('12');
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.match(await status(view), /Only a whole number between 1 and 9 can be here\./);
      await view.page.keyboard.press('Escape');
      await g.goto('A2');
      await g.press('F10', ['Shift']);
      await pick(view, 'Data validation…');
      assert.deepEqual((await dialog(view))['Change all cells with this rule (A1:A3)'], false);
      await setField(view, 'Change all cells with this rule (A1:A3)', true);
      await setField(view, 'Allowed values', 'none');
      await setField(view, 'Input message', '');
      await okButton(view);
      await view.settle();
      assert.equal(host.edits.at(-1).rule, null);
      assert.equal(await status(view), 'Removed the data validation.');
      assert.equal(await message(), null);
      await view.push(await host.undo());
      await view.settle();
      assert.equal(await message(), 'One to nine');
    });
  });

  test('R1 conditional format: the dialog makes a rule, the grid shows it, the list changes and deletes it', (h) => {
    const host = moreHost((ws) => {
      for (let k = 1; k <= 5; k++) ws.addRow([k]);
    });
    return h.use(host, { width: 1400 }, async (view) => {
      const g = H.grid(view);
      const fill = (text) => view.eval((t) => getComputedStyle([...document.querySelectorAll('.fv-c')].find((e) => e.offsetParent && e.textContent === t)).backgroundColor, text);
      await g.goto('A1:A5');
      const plain = await fill('5');
      await click(view, 'Cell rules');
      await pick(view, 'Add conditional format…');
      assert.deepEqual(await dialog(view), { Rule: 'cellIs', Comparison: 'greaterThan', 'Value, or a formula such as =B1': '', Cells: 'A1:A5', Format: 'FFFFC7CE FF9C0006' });
      await okButton(view);
      assert.match(await view.eval(() => document.querySelector('.fv-size-note').textContent), /Type the value/);
      await setField(view, 'Value, or a formula such as =B1', '3');
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual(host.edits.at(-1), { kind: 'condFormat', sheetId: 's1', at: -1, ranges: [{ r0: 0, c0: 0, r1: 4, c1: 0 }], rule: { type: 'cellIs', operator: 'greaterThan', values: ['3'], look: { fill: 'FFFFC7CE', color: 'FF9C0006' } } });
      assert.equal(await status(view), 'Saved the conditional format.');
      assert.equal(await fill('5'), 'rgb(255, 199, 206)');
      assert.equal(await fill('3'), plain);
      const list = async (item) => {
        await click(view, 'Cell rules');
        await pick(view, 'Conditional formats (1)');
        const label = await view.eval(() => document.querySelector('.fv-menu-item .fv-menu-label').textContent);
        await pick(view, label);
        await pick(view, item);
        return label;
      };
      assert.equal(await list('Change…'), 'Value greater than 3: A1:A5');
      assert.equal((await dialog(view)).Format, 'keep');
      await setField(view, 'Comparison', 'lessThan');
      await setField(view, 'Format', 'own');
      await okButton(view);
      assert.match(await view.eval(() => document.querySelector('.fv-size-note').textContent), /Choose a colour/);
      await setField(view, 'Fill colour', 'FF00B050');
      await setField(view, 'Bold', true);
      await setField(view, 'Cells', 'A1:A2, A4');
      await okButton(view);
      await view.settle();
      assert.deepEqual([host.edits.at(-1).at, host.edits.at(-1).ranges.length, host.edits.at(-1).rule.look], [0, 2, { fill: 'FF00B050', bold: true }]);
      assert.deepEqual([await fill('1'), await fill('5')], ['rgb(0, 176, 80)', plain]);
      assert.equal(await list('Delete'), 'Value less than 3: A1:A2, A4');
      await view.settle();
      assert.equal(await fill('1'), plain);
      assert.equal(await status(view), 'Deleted the conditional format.');
      await click(view, 'Cell rules');
      assert.equal(await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].length), 2, 'no list without a rule');
      await view.page.keyboard.press('Escape');
      await view.push(await host.undo());
      await view.settle();
      assert.equal(await fill('1'), 'rgb(0, 176, 80)');
    });
  });

  test('R2 conditional format: each kind shows its own fields; a refused rule comes back; a rule of Excel can only be deleted', (h) => {
    const host = moreHost((ws) => {
      ws.addRow([1]);
      ws.addConditionalFormatting({ ref: 'A1:A3', rules: [{ type: 'expression', formulae: ['$A1>0'], priority: 1, style: { font: { bold: true } } }] });
    });
    return h.use(host, { width: 380, height: 500 }, async (view) => {
      const g = H.grid(view);
      await g.goto('A1:A3');
      await g.press('F10', ['Shift']);
      await pick(view, 'Add conditional format…');
      const fields = { containsText: 'Text', timePeriod: 'Date', top10: 'How many', aboveAverage: 'Which side', colorScale: 'Colours, lowest value first', dataBar: 'Bar colour', iconSet: 'Icons', duplicateValues: 'Format' };
      for (const [type, name] of Object.entries(fields)) {
        await setField(view, 'Rule', type);
        const shown = Object.keys(await dialog(view));
        assert.ok(shown.includes(name), `${type}: ${shown}`);
        assert.equal(shown.includes('Format'), !['colorScale', 'dataBar', 'iconSet'].includes(type), type);
      }
      await setField(view, 'Rule', 'top10');
      await setField(view, 'How many', '5000');
      await okButton(view);
      await view.settle();
      assert.match(await view.eval(() => document.querySelector('.fv-size-note').textContent), /from 1 to 1000/);
      assert.equal((await dialog(view))['How many'], '5000');
      await setField(view, 'Rule', 'iconSet');
      await okButton(view);
      await view.settle();
      assert.deepEqual(host.edits.at(-1).rule, { type: 'iconSet', icons: '3Arrows' });
      await g.press('F10', ['Shift']);
      await pick(view, 'Conditional formats (2)');
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.fv-menu-item .fv-menu-label')].map((e) => e.textContent)), ['Icon set: A1:A3', 'Formula: A1:A3']);
      await pick(view, 'Formula: A1:A3');
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].map((e) => [e.querySelector('.fv-menu-label').textContent, e.getAttribute('aria-disabled') === 'true' || e.disabled === true])), [['Change…', true], ['Select the cells', false], ['Delete', false]]);
      await pick(view, 'Delete');
      await view.settle();
      assert.deepEqual([host.edits.at(-1).at, host.edits.at(-1).rule], [0, null]);
    });
  });

  test('D2 data validation: a list gives the button; a narrow and low panel shows the whole dialog; not in a read-only view', (h) => {
    const host = moreHost((ws) => ws.addRow(['a']));
    return h.use(host, { width: 320, height: 420 }, async (view) => {
      const g = H.grid(view);
      await g.goto('A1');
      await g.press('F10', ['Shift']);
      await pick(view, 'Data validation…');
      await setField(view, 'Allowed values', 'list');
      const r = await view.eval(() => {
        const e = document.querySelector('.fv-size');
        const b = e.getBoundingClientRect();
        e.scrollTop = e.scrollHeight;
        const last = [...e.querySelectorAll('.fv-btn')].at(-1).getBoundingClientRect();
        return [b.left >= 0, b.top >= 0, b.right <= window.innerWidth, b.bottom <= window.innerHeight, last.bottom <= b.bottom, e.scrollWidth <= e.clientWidth];
      });
      assert.deepEqual(r, [true, true, true, true, true, true]);
      await setField(view, 'Values with commas, or a range such as =A1:A9', 'red,green');
      await okButton(view);
      await view.settle();
      assert.ok(await view.eval(() => [...document.querySelectorAll('.fv-list-btn')].some((e) => e.offsetParent)));
      await view.push({ type: 'editState', state: { editable: false, reason: 'locked' } });
      await g.press('F10', ['Shift']);
      assert.equal(await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].some((e) => /Data validation/.test(e.textContent))), false);
    });
  });

  /** Ctrl+V with this text on the clipboard. */
  const paste = (view, text) => view.eval((t) => {
    const dt = new DataTransfer();
    dt.setData('text/plain', t);
    document.querySelector('.fv-scroller').dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
  }, text);

  test('C1 cut: Ctrl+X marks the cells, the next paste moves them and the formulas follow; Escape and an edit end the cut', (h) => {
    const host = moreHost((ws, wb) => {
      ws.addRow([1, { formula: 'A1*2', result: 2 }]);
      ws.addRow([5]);
      wb.addWorksheet('Two');
    });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const marks = () => view.eval(() => [...document.querySelectorAll('.fv-sel-copy')].filter((e) => e.offsetParent).length);
      await g.goto('A1:A2');
      await g.press('x', ['Control']);
      assert.equal(await status(view), 'Cut A1:A2. Select the new place and paste. Escape cancels.');
      assert.ok(await marks());
      assert.deepEqual(host.edits, [], 'nothing changes before the paste');
      assert.deepEqual(await view.eval(() => window.__fwd.filter((k) => /Ctrl\+x/i.test(k))), []);
      const text = await view.page.evaluate(() => navigator.clipboard.readText()).catch(() => '1\n5');
      assert.equal(text.replace(/\r\n/g, '\n').trimEnd(), '1\n5');
      await g.goto('D4');
      await paste(view, '1\n5');
      await view.settle();
      assert.deepEqual(host.edits, [{ kind: 'moveCells', sheetId: 's1', from: { r0: 0, c0: 0, r1: 1, c1: 0 }, r: 3, c: 3 }]);
      assert.deepEqual(await values(host, 0, 0, 1, 1), [[undefined, '=D4*2'], [undefined, undefined]]);
      assert.equal(await g.nameBox(), 'D4:D5');
      assert.equal(await status(view), 'Moved the cells to D4:D5.');
      assert.equal(await marks(), 0);
      // Escape ends the cut: the paste is a normal one.
      await g.press('x', ['Control']);
      await g.press('Escape');
      await g.goto('F1');
      await paste(view, '1\n5');
      await view.settle();
      assert.equal(host.edits.at(-1).kind, 'setCells');
      // Another text on the clipboard, or an edit in between: also a normal paste.
      await g.goto('D4');
      await g.press('x', ['Control']);
      await g.goto('G1');
      await paste(view, 'other');
      await view.settle();
      assert.equal(host.edits.at(-1).kind, 'setCells');
      assert.equal(await marks(), 0);
      const n = host.edits.length;
      await g.goto('D4');
      await g.press('x', ['Control']);
      await g.goto('XFD1048576');
      await g.goto('B1');
      await view.eval(() => document.querySelectorAll('.fv-tab')[1].click());
      await view.settle();
      await paste(view, '1');
      assert.match(await status(view), /only on their own sheet/);
      assert.equal(host.edits.length, n);
    });
  });

  test('C2 cut from the cell menu; a refused move leaves the cells; no Cut in a read-only view', (h) => {
    const host = moreHost((ws) => ws.addRow([1, 2, { formula: 'A1+B1', result: 3 }]));
    return h.use(host, { width: 320 }, async (view) => {
      const g = H.grid(view);
      await g.goto('A1');
      await g.press('F10', ['Shift']);
      await pick(view, 'Cut');
      assert.match(await status(view), /^Cut A1\./);
      await g.goto('B1');
      await paste(view, '1');
      await view.settle();
      assert.match(await status(view), /used by formulas/);
      assert.deepEqual(await values(host, 0, 0, 0, 2), [[1, 2, '=A1+B1']]);
      await view.push({ type: 'editState', state: { editable: false, reason: 'locked' } });
      await g.press('F10', ['Shift']);
      assert.equal(await view.eval(() => [...document.querySelectorAll('[role="menuitem"]')].some((e) => /^Cut/.test(e.textContent))), false);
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

  test('SO1 sort by several columns: the whole sheet, whole columns, or only the selected rows', (h) => {
    const host = moreHost((ws) => {
      ws.addRow(['Title']);
      ws.addRow([]);
      ws.addRow(['Team', 'Points']);
      [['b', 2], ['a', 1], ['b', 9]].forEach((v) => ws.addRow(v));
    });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const open = async (ref) => {
        await g.goto(ref);
        await g.press('F10', ['Shift']);
        await pick(view, 'Sort by several columns…');
        return view.eval(() => ({
          levels: [...document.querySelectorAll('.fv-sort-col')].map((s) => s.selectedOptions[0].textContent),
          options: document.querySelector('.fv-sort-col').options.length,
          text: [...document.querySelectorAll('.fv-sort .fv-filter-value, .fv-sort .fv-size-caption')].map((e) => e.textContent),
        }));
      };
      assert.deepEqual(await open('B5'), { levels: ['Column B'], options: 2, text: ['Row 1 is the header'] });
      await view.page.keyboard.press('Escape');
      assert.deepEqual(await open('A3:B6'), { levels: ['A: Team'], options: 2, text: ['Row 3 is the header', 'Sorts only A3:B6.'] });
      const click = (text) => view.eval((t) => [...document.querySelectorAll('.fv-sort button')].find((e) => e.textContent === t).click(), text);
      await click('Add a column');
      await view.eval(() => (document.querySelectorAll('.fv-sort-order')[1].value = 'd'));
      await click('Sort');
      await view.settle();
      assert.deepEqual(host.edits, [{ kind: 'sort', sheetId: 's1', range: { r0: 2, c0: 0, r1: 5, c1: 1 }, key: 0, desc: false, header: true, more: [{ col: 1, desc: true }] }]);
      assert.deepEqual(await values(host, 2, 0, 5, 1), [['Team', 'Points'], ['a', 1], ['b', 9], ['b', 2]]);
    });
  });

  test('N1 names: add one for the selection, jump from the Name Box, change after a refusal, delete; read-only: the list goes there', (h) => {
    const host = moreHost((ws, wb) => {
      fillBook(ws);
      wb.addWorksheet('Two').addRow([7]);
    });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const names = async () => {
        await view.eval(() => document.querySelector('.fv-names-open').click());
        return view.eval(() => [...document.querySelectorAll('.fv-menu-item')].map((e) => e.querySelector('.fv-menu-label').textContent));
      };
      const values = () => view.eval(() => [...document.querySelectorAll('.fv-dialog input')].map((e) => (e.type === 'checkbox' ? e.checked : e.value)));
      const fill = async (texts) => {
        await view.eval((list) => [...document.querySelectorAll('.fv-dialog input[type=text]')].forEach((e, k) => (e.value = list[k] ?? e.value)), texts);
        await view.page.keyboard.press('Enter');
        await view.settle();
      };
      const box = async (text) => {
        await g.press('g', ['Control']);
        await view.page.keyboard.type(text);
        await view.page.keyboard.press('Enter');
        await view.settle();
        return view.eval(() => document.querySelector('.fv-namebox').value);
      };
      await g.goto('A1:B2');
      const button = () => view.eval(() => [document.querySelector('.fv-names-open').getAttribute('aria-expanded'), !!document.querySelector('.fv-menu')]);
      assert.deepEqual(await button(), ['false', false]);
      await view.page.click('.fv-names-open');
      assert.deepEqual(await button(), ['true', true]);
      await view.page.click('.fv-names-open');
      assert.deepEqual(await button(), ['false', false], 'a second click closes the list');
      assert.deepEqual(await names(), ['Add name…']);
      await pick(view, 'Add name…');
      assert.deepEqual(await values(), ['', 'A1:B2', false]);
      await fill(['A1']);
      assert.match(await view.eval(() => document.querySelector('.fv-dialog .fv-size-note').textContent), /cannot look like a cell/);
      assert.deepEqual(await values(), ['A1', 'A1:B2', false], 'what was typed is kept');
      await fill(['Area']);
      assert.deepEqual(host.edits.at(-1), { kind: 'name', sheetId: 's1', at: -1, rule: { name: 'Area', refersTo: 'A1:B2' } });
      await g.press('PageDown', ['Control']);
      await g.goto('C5');
      assert.equal(await box('area'), 'A1:B2', 'on the other sheet');
      assert.equal(await view.eval(() => document.querySelector('.fv-tab[aria-selected=true]')?.textContent), 'Data');
      assert.deepEqual(await names(), ['Add name…', 'Area']);
      await pick(view, 'Area');
      await pick(view, 'Change…');
      assert.deepEqual(await values(), ['Area', '=Data!$A$1:$B$2']);
      await fill(['Area', '=5*2']);
      assert.deepEqual(host.edits.at(-1), { kind: 'name', sheetId: 's1', at: 0, rule: { name: 'Area', refersTo: '=5*2' } });
      await box('Area');
      assert.match(await status(view), /does not stand for one range of cells: =5\*2/);
      await view.page.keyboard.press('Escape');
      await names();
      await pick(view, 'Area');
      await pick(view, 'Delete');
      await view.settle();
      assert.deepEqual(await names(), ['Add name…']);
    });
  });

  test('N2 names in a read-only view and a narrow panel: the button shows only when there are names', (h) => {
    const host = moreHost((ws, wb) => {
      fillBook(ws);
      wb.definedNames.add('Data!$B$1:$B$3', 'Second');
    }, { editState: { editable: false, kinds: [] } });
    return h.use(host, { width: 420 }, async (view) => {
      const fit = await view.eval(() => {
        const bar = document.querySelector('.fv-formula-bar');
        return { button: !!document.querySelector('.fv-names-open').offsetParent, fits: bar.scrollWidth <= bar.clientWidth };
      });
      assert.deepEqual(fit, { button: true, fits: true });
      await view.eval(() => document.querySelector('.fv-names-open').click());
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.fv-menu-label')].map((e) => e.textContent)), ['Second']);
      await pick(view, 'Second');
      await view.settle();
      assert.equal(await view.eval(() => document.querySelector('.fv-namebox').value), 'B1:B3');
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
