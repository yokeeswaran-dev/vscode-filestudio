// Webview acceptance tests for 0.2.2 S5a (xlsx structure and formatting UI, SPEC-0.2.2 §S5): the formatting toolbar, the
// sheet tab menu (inline rename, add, delete, duplicate, colour, move, hide / unhide) and drag reorder, row / column resize
// (drag, auto-fit, frozen bands, right-to-left), the view-only column filter, the xlsx options of the Find bar and the
// xlsx-only items of the structure menu. The host is a mock with the P4 kinds turned on: it records every message and
// accepts (or, with `host.reject`, refuses) every edit without changing the workbook, so the tests check the intents the
// webview sends and the rollback of what it showed at once. Dark launch (SPEC §1.2): with today's xlsx kinds nothing of
// this is shown (test T0). The CSP is checked by the harness: a view that hits a securitypolicyviolation fails on close.
'use strict';
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const H = require('./harness');

const sleep = H.sleep;
const TODAY_KINDS = ['setCells', 'clear'];
const P4_KINDS = [
  'setCells', 'clear', 'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'style', 'merge', 'unmerge', 'resize',
  'sheetAdd', 'sheetRename', 'sheetDelete', 'sheetDuplicate', 'sheetMove', 'sheetHide', 'tabColor',
];

/** Data (values, a bold cell, a merge), Second, Third, Frozen (2 cols / 2 rows), a hidden sheet and a right-to-left sheet. */
async function book() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Data');
  for (let c = 1; c <= 6; c++) ws.getColumn(c).width = 12;
  ws.getCell('A1').value = 'name';
  ws.getCell('B1').value = 'qty';
  ws.getCell('C1').value = 'note';
  const rows = [['apple', 3, 'red'], ['banana', 12, 'yellow'], ['cherry', 7, 'red'], ['date', 5, 'brown']];
  rows.forEach((row, i) => row.forEach((v, c) => (ws.getCell(i + 2, c + 1).value = v)));
  ws.getCell('A2').font = { bold: true };
  ws.getCell('B3').value = { formula: 'B2*4', result: 12 };
  ws.getCell('E2').value = 'merged';
  ws.mergeCells('E2:F3');
  wb.addWorksheet('Second').getCell('A1').value = 'second';
  wb.addWorksheet('Third').getCell('A1').value = 'third';
  const fz = wb.addWorksheet('Frozen', { views: [{ state: 'frozen', xSplit: 2, ySplit: 2, topLeftCell: 'C3', activeCell: 'C3' }] });
  for (let r = 1; r <= 60; r++) for (let c = 1; c <= 12; c++) fz.getCell(r, c).value = r * 100 + c;
  wb.addWorksheet('Hid', { state: 'hidden' }).getCell('A1').value = 'hidden';
  const rtl = wb.addWorksheet('RTL', { views: [{ rightToLeft: true }] });
  for (let c = 1; c <= 4; c++) rtl.getColumn(c).width = 12;
  rtl.getCell('A1').value = 'rtl';
  rtl.getCell('B2').value = 'مرحبا';
  return Buffer.from(await wb.xlsx.writeBuffer());
}

let bookBytes;
/**
 * An xlsx view whose host offers `kinds`, records every message and answers: edits accepted (version + 1, no rows: the
 * workbook does not change) or refused once with `host.reject`; find over the cell texts of every sheet; filter with the
 * values of a column, or the rows it hides; measure with the texts of a column.
 */
function toolHost(opts = {}) {
  const S = H.renderer('sheet');
  const fileName = opts.fileName || 'tools.xlsx';
  let loading;
  const load = () => (loading ||= (async () => S.workbookToModel(await S.loadWorkbook(new Uint8Array((bookBytes ||= await book())))))());
  const host = {
    kind: 'sheet',
    fileName,
    log: [],
    edits: [],
    finds: [],
    filters: [],
    measures: [],
    version: 1,
    reject: null,
    editState: { editable: true, kinds: opts.kinds || P4_KINDS },
    async receive(msg) {
      if (msg.type === 'log') {
        host.log.push(msg);
        return [];
      }
      const model = await load();
      if (msg.type === 'ready') return [{ type: 'init', kind: 'sheet', fileName, meta: model.getMeta(), readOnly: !host.editState.editable, version: host.version, editState: host.editState }];
      if (msg.type === 'getRows') {
        const { rows, styles } = model.getRows(msg.sheet, msg.start, msg.end, msg.c0, msg.c1);
        const cols = msg.c0 === undefined ? {} : { c0: msg.c0, c1: msg.c1 };
        return [{ type: 'rows', reqId: msg.reqId, sheet: msg.sheet, sheetId: model.sheetIdAt(msg.sheet), version: host.version, start: msg.start, end: msg.end, ...cols, rows, styles }];
      }
      if (msg.type === 'getStats') return [{ type: 'stats', reqId: msg.reqId, stats: model.getStats(msg.sheet, msg.ranges) }];
      if (msg.type === 'edit') {
        host.edits.push(msg);
        if (host.reject) {
          const reason = host.reject;
          host.reject = null;
          return [{ type: 'editResult', editId: msg.editId, accepted: false, code: 'blocked', reason, version: host.version }];
        }
        host.version++;
        return [{ type: 'editResult', editId: msg.editId, accepted: true, version: host.version }];
      }
      const texts = (sheetId) => {
        const index = model.getMeta().sheets.findIndex((s) => s.id === sheetId);
        const sm = model.getMeta().sheets[index];
        const { rows } = model.getRows(index, 0, sm.rowCount);
        return { index, rows };
      };
      if (msg.type === 'find') {
        host.finds.push(msg);
        const meta = model.getMeta();
        const ids = msg.query.scope === 'workbook' ? meta.sheets.map((s) => s.id) : [msg.query.scope];
        const all = [];
        const needle = msg.query.matchCase ? msg.query.text : msg.query.text.toLowerCase();
        for (const id of ids) {
          for (const row of texts(id).rows) {
            for (const cell of row.cells) {
              const raw = msg.query.lookIn === 'formulas' && cell.f ? `=${cell.f}` : String(cell.w ?? cell.v ?? '');
              const hay = msg.query.matchCase ? raw : raw.toLowerCase();
              if (needle && hay.includes(needle)) all.push({ sheetId: id, r: row.r, c: cell.c });
            }
          }
        }
        const pick = msg.direction === 'all' ? all : all.length ? [all.find((m) => !msg.from || m.sheetId !== msg.from.sheetId || m.r > msg.from.r || (m.r === msg.from.r && m.c > msg.from.c)) || all[0]] : [];
        return [{ type: 'findResult', reqId: msg.reqId, version: host.version, matches: pick, total: all.length, truncated: false }];
      }
      if (msg.type === 'filter') {
        host.filters.push(msg);
        const { rows } = texts(msg.sheetId);
        const valueOf = (r) => {
          const row = rows.find((x) => x.r === r);
          const cell = row && row.cells.find((x) => x.c === msg.col);
          return cell ? String(cell.w ?? cell.v ?? '') : '';
        };
        if (msg.keep === undefined) {
          const counts = new Map();
          for (let r = 1; r < 5; r++) counts.set(valueOf(r), (counts.get(valueOf(r)) || 0) + 1);
          return [{ type: 'filterResult', reqId: msg.reqId, version: host.version, sheetId: msg.sheetId, values: [...counts].map(([text, count]) => ({ text, count })) }];
        }
        const hidden = [];
        if (msg.keep) for (let r = 1; r < 5; r++) if (!msg.keep.includes(valueOf(r))) hidden.push([r, r + 1]);
        return [{ type: 'filterResult', reqId: msg.reqId, version: host.version, sheetId: msg.sheetId, hidden }];
      }
      if (msg.type === 'measure') {
        host.measures.push(msg);
        return [{ type: 'columnTexts', reqId: msg.reqId, version: host.version, sheetId: msg.sheetId, axis: msg.axis, index: msg.index, texts: [{ text: 'a much longer piece of text in this column' }, { text: 'short' }] }];
      }
      return [];
    },
    meta: async () => (await load()).getMeta(),
  };
  return host;
}

const status = (view) => view.eval(() => document.querySelector('.fv-status-msg')?.textContent || '');
const intents = (host) => host.edits.map((e) => e.intent);
const lastIntent = (host) => host.edits[host.edits.length - 1]?.intent;
const toolbar = (view) =>
  view.eval(() => {
    const tb = document.querySelector('.fv-toolbar');
    if (!tb || tb.hidden || tb.offsetParent === null) return null;
    return {
      role: tb.getAttribute('role'),
      label: tb.getAttribute('aria-label'),
      dir: tb.dir,
      buttons: [...tb.querySelectorAll('button')].filter((b) => !b.hidden && b.offsetParent !== null).map((b) => b.getAttribute('aria-label')),
    };
  });
const tbClick = async (view, label) => {
  await view.eval((label) => document.querySelector(`.fv-toolbar button[aria-label="${label}"]`).click(), label);
  await view.settle();
};
const pressed = (view, label) => view.eval((label) => document.querySelector(`.fv-toolbar button[aria-label="${label}"]`).getAttribute('aria-pressed'), label);
const menuLabels = (view, sel = '.fv-menu') => view.eval((sel) => [...document.querySelectorAll(`${sel} .fv-menu-item`)].map((e) => e.getAttribute('aria-label') || e.querySelector('.fv-menu-label')?.textContent || e.textContent), sel);
const menuPick = async (view, label, sel = '.fv-menu') => {
  await view.eval(
    (label, sel) => [...document.querySelectorAll(`${sel} .fv-menu-item`)].find((e) => (e.getAttribute('aria-label') || e.querySelector('.fv-menu-label')?.textContent || e.textContent) === label).click(),
    label,
    sel,
  );
  await view.settle();
};
const hasMenu = (view, sel = '.fv-menu') => view.eval((sel) => !!document.querySelector(sel), sel);
const tabRect = (view, name) =>
  view.eval((name) => {
    const t = [...document.querySelectorAll('.fv-tab')].find((e) => e.textContent === name);
    const r = t.getBoundingClientRect();
    return { x: r.left + r.width / 2, y: r.top + r.height / 2, left: r.left, right: r.right };
  }, name);
const ctrlKey = async (p, key, shift = false) => {
  await p.keyboard.down('Control');
  if (shift) await p.keyboard.down('Shift');
  await p.keyboard.press(key);
  if (shift) await p.keyboard.up('Shift');
  await p.keyboard.up('Control');
};
const hdrRect = (view, kind, label) => view.eval((k, l) => {
  const e = window.__g.hdr(k, l);
  const r = e.getBoundingClientRect();
  return { left: r.left, right: r.right, top: r.top, bottom: r.bottom, w: r.width, h: r.height, cx: r.left + r.width / 2, cy: r.top + r.height / 2 };
}, kind, label);

H.suite('xlsx: toolbar, tab menu, resize, filter, find options (0.2.2 S5a)', ({ test }) => {
  test('T0 dark launch: with today\'s xlsx kinds nothing new is shown and no key or click sends a P4 intent', (h) => {
    const host = toolHost({ kinds: TODAY_KINDS });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.ready();
      assert.equal(await toolbar(view), null, 'no toolbar');
      assert.equal(await view.eval(() => !!document.querySelector('.fv-tab-add:not([hidden])')), false, 'no add-sheet button');
      // right click on a cell, a column header and a tab: VS Code's own menu (not prevented), none of ours
      const prevented = await view.eval(() => {
        const out = [];
        for (const el of [window.__g.hdr('col', 'B'), document.querySelector('.fv-tab')]) {
          const r = el.getBoundingClientRect();
          const ev = new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: r.left + 5, clientY: r.top + 5, button: 2 });
          el.dispatchEvent(ev);
          out.push(ev.defaultPrevented);
        }
        return out;
      });
      assert.deepEqual(prevented, [false, false]);
      assert.equal(await hasMenu(view), false);
      await g.clickCell(1, 1);
      await ctrlKey(p, 'b');
      await ctrlKey(p, 'f');
      await view.settle();
      assert.equal(await view.eval(() => !!document.querySelector('.fv-find:not([hidden])')), false, 'no xlsx Find bar yet');
      await p.keyboard.down('Alt');
      await p.keyboard.press('ArrowDown');
      await p.keyboard.up('Alt');
      await view.settle();
      assert.equal(await view.eval(() => !!document.querySelector('.fv-filter')), false, 'no filter');
      // the column edge: no resize cursor, a drag selects instead of resizing
      const b = await hdrRect(view, 'col', 'B');
      await p.mouse.move(b.right - 1, b.cy);
      assert.equal(await view.eval(() => document.querySelector('.fv-scroller').className.includes('fv-resize')), false);
      await p.mouse.down();
      await p.mouse.move(b.right + 40, b.cy, { steps: 4 });
      await p.mouse.up();
      await view.settle();
      assert.equal(await view.eval(() => !!document.querySelector('.fv-resize-line')), false);
      assert.deepEqual(host.edits.filter((e) => !['setCells', 'clear'].includes(e.intent.kind)), [], 'no P4 intent');
      assert.equal(host.finds.length + host.filters.length + host.measures.length, 0);
    });
  });

  test('T1 toolbar: role, names, state from the active cell; each button sends one style / merge / structure intent', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const tb = await toolbar(view);
      assert.ok(tb, 'the toolbar is shown');
      assert.equal(tb.role, 'toolbar');
      assert.equal(tb.label, 'Formatting');
      for (const name of ['Bold', 'Italic', 'Underline', 'Font colour', 'Fill colour', 'Borders', 'Align left', 'Center', 'Align right', 'Align top', 'Align middle', 'Align bottom', 'Wrap text', 'Number format', 'Merge cells', 'Insert row', 'Delete row', 'Insert column', 'Delete column']) {
        assert.ok(tb.buttons.includes(name), `toolbar has ${name}`);
      }
      await g.goto('A2');
      assert.equal(await pressed(view, 'Bold'), 'true', 'A2 is bold');
      await g.goto('B2:C3');
      assert.equal(await pressed(view, 'Bold'), 'false');
      await tbClick(view, 'Bold');
      assert.deepEqual(lastIntent(host), { kind: 'style', sheetId: 's1', ranges: [{ r0: 1, c0: 1, r1: 2, c1: 2 }], delta: { bold: true } });
      await tbClick(view, 'Italic');
      assert.deepEqual(lastIntent(host).delta, { italic: true });
      await tbClick(view, 'Underline');
      assert.deepEqual(lastIntent(host).delta, { underline: 'single' });
      await tbClick(view, 'Center');
      assert.deepEqual(lastIntent(host).delta, { hAlign: 'center' });
      await tbClick(view, 'Align bottom');
      assert.deepEqual(lastIntent(host).delta, { vAlign: 'bottom' });
      await tbClick(view, 'Wrap text');
      assert.deepEqual(lastIntent(host).delta, { wrap: true });
      // menus: fill, font colour, borders, number format
      await tbClick(view, 'Fill colour');
      assert.equal(await view.eval(() => document.querySelector('.fv-toolbar button[aria-label="Fill colour"]').getAttribute('aria-expanded')), 'true');
      assert.ok((await menuLabels(view)).includes('No fill'));
      await menuPick(view, 'Yellow');
      assert.deepEqual(lastIntent(host).delta, { fill: 'FFFFFF00' });
      assert.equal(await hasMenu(view), false, 'the menu closes after a pick');
      await tbClick(view, 'Font colour');
      await menuPick(view, 'Automatic');
      assert.deepEqual(lastIntent(host).delta, { fontColor: null });
      await tbClick(view, 'Borders');
      assert.deepEqual(await menuLabels(view), ['All borders', 'Outside borders', 'Thick outside borders', 'Top border', 'Bottom border', 'Left border', 'Right border', 'No border']);
      await menuPick(view, 'Bottom border');
      assert.deepEqual(lastIntent(host), { kind: 'style', sheetId: 's1', ranges: [{ r0: 2, c0: 1, r1: 2, c1: 2 }], delta: { border: { bottom: { style: 'thin' } } } }, 'only the bottom row of the range');
      await tbClick(view, 'Borders');
      await menuPick(view, 'All borders');
      assert.deepEqual(lastIntent(host).delta, { border: { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } } });
      await tbClick(view, 'Number format');
      assert.ok((await menuLabels(view)).includes('Percentage'));
      await menuPick(view, 'Percentage');
      assert.deepEqual(lastIntent(host).delta, { numFmt: '0%' });
      // an undo (a patch, or an invalidate for rows and sheets that moved): the message of the action goes
      for (const kind of ['patch', 'invalidate']) {
        await tbClick(view, 'Insert row');
        assert.match(await status(view), /^Inserted/);
        await view.push({ type: kind, version: ++host.version, ...(kind === 'invalidate' ? { meta: await host.meta() } : {}) });
        assert.equal(await status(view), '', kind);
      }
      // merge / unmerge
      await tbClick(view, 'Merge cells');
      assert.deepEqual(lastIntent(host), { kind: 'merge', sheetId: 's1', range: { r0: 1, c0: 1, r1: 2, c1: 2 } });
      await g.goto('E2');
      assert.deepEqual((await toolbar(view)).buttons.includes('Unmerge cells'), true, 'a merged cell offers Unmerge');
      await tbClick(view, 'Unmerge cells');
      assert.deepEqual(lastIntent(host), { kind: 'unmerge', sheetId: 's1', range: { r0: 1, c0: 4, r1: 2, c1: 5 } });
      // structure buttons
      await g.goto('B3');
      await tbClick(view, 'Insert row');
      assert.deepEqual(lastIntent(host), { kind: 'insertRows', sheetId: 's1', at: 2, count: 1 });
      await tbClick(view, 'Delete column');
      assert.deepEqual(lastIntent(host), { kind: 'deleteCols', sheetId: 's1', at: 1, count: 1 });
      assert.equal(await g.focus(), 'fv-scroller[tools.xlsx spreadsheet]', 'a mouse click on the toolbar keeps the focus on the grid');
    });
  });

  test('T2 toolbar keys: Ctrl+B / I / U, F6 into the toolbar, arrows / Home / End, Esc back to the grid; a refusal shows the reason', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.goto('A2');
      await view.eval(() => (window.__fwd = []));
      await ctrlKey(p, 'b');
      await view.settle();
      assert.deepEqual(lastIntent(host), { kind: 'style', sheetId: 's1', ranges: [{ r0: 1, c0: 0, r1: 1, c1: 0 }], delta: { bold: false } }, 'A2 is bold: Ctrl+B takes it off');
      await ctrlKey(p, 'i');
      await ctrlKey(p, 'u');
      await view.settle();
      assert.deepEqual(intents(host).slice(-2).map((i) => i.delta), [{ italic: true }, { underline: 'single' }]);
      assert.deepEqual(await view.eval(() => window.__fwd.filter((k) => /^Ctrl\+[biu]$/.test(k))), [], 'the keys do not reach VS Code');
      // F6 order: toolbar before the formula bar
      await p.keyboard.down('Shift');
      await p.keyboard.press('F6');
      await p.keyboard.press('F6');
      await p.keyboard.up('Shift');
      assert.equal(await view.eval(() => document.activeElement?.getAttribute('aria-label')), 'Bold', 'Shift+F6 twice from the grid reaches the toolbar');
      await p.keyboard.press('ArrowRight');
      assert.equal(await view.eval(() => document.activeElement?.getAttribute('aria-label')), 'Italic');
      await p.keyboard.press('End');
      assert.equal(await view.eval(() => document.activeElement?.getAttribute('aria-label')), 'Sort and filter');
      await p.keyboard.press('Home');
      assert.equal(await view.eval(() => [...document.querySelectorAll('.fv-toolbar button')].filter((b) => b.tabIndex === 0).length), 1, 'roving tabindex: one tab stop');
      await p.keyboard.press('ArrowLeft');
      assert.equal(await view.eval(() => document.activeElement?.getAttribute('aria-label')), 'Sort and filter', 'ArrowLeft wraps');
      await p.keyboard.press('Escape');
      assert.equal(await g.focus(), 'fv-scroller[tools.xlsx spreadsheet]');
      // a menu button opens from the keyboard (ArrowDown), Esc closes the menu and the focus goes back to the button
      await p.keyboard.down('Shift');
      await p.keyboard.press('F6');
      await p.keyboard.press('F6');
      await p.keyboard.up('Shift');
      await p.keyboard.press('Home');
      for (let i = 0; i < 4; i++) await p.keyboard.press('ArrowRight');
      assert.equal(await view.eval(() => document.activeElement?.getAttribute('aria-label')), 'Fill colour');
      await p.keyboard.press('ArrowDown');
      assert.equal(await hasMenu(view), true);
      assert.equal(await view.eval(() => document.activeElement?.classList.contains('fv-menu-item')), true);
      await p.keyboard.press('Escape');
      assert.equal(await hasMenu(view), false);
      assert.equal(await view.eval(() => document.activeElement?.getAttribute('aria-label')), 'Fill colour');
      // refusal: the reason in the status line, the pressed state is the cell's own again
      await p.keyboard.press('Escape');
      await g.goto('B2');
      host.reject = 'The sheet is protected in Excel.';
      await tbClick(view, 'Bold');
      assert.equal(await status(view), 'The sheet is protected in Excel.');
      assert.equal(await pressed(view, 'Bold'), 'false');
    });
  });

  test('T3 tab menu: items follow the kinds; inline rename (Enter, Esc, refusal rolls back, no rebuild while renaming); add, delete, duplicate, colour, move, hide, unhide', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.ready();
      const second = await tabRect(view, 'Second');
      await p.mouse.click(second.x, second.y, { button: 'right' });
      await view.settle();
      assert.deepEqual(await menuLabels(view, '.fv-tab-menu'), ['Insert sheet', 'Rename', 'Duplicate', 'Delete', 'Move left', 'Move right', 'Tab colour', 'Hide', 'Unhide']);
      assert.equal(await view.eval(() => document.querySelector('.fv-tab-menu').getAttribute('role')), 'menu');
      await menuPick(view, 'Rename', '.fv-tab-menu');
      assert.equal(await view.eval(() => document.activeElement?.className), 'fv-tab-rename', 'the name box takes the focus');
      assert.equal(await view.eval(() => document.activeElement.value), 'Second');
      // a patch from the host while renaming does not rebuild the tabs (the box stays)
      await view.push({ type: 'patch', version: host.version, patches: [], sheets: [(await host.meta()).sheets[0]] });
      await view.settle();
      assert.equal(await view.eval(() => document.activeElement?.className), 'fv-tab-rename');
      await p.keyboard.type('Two');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual(lastIntent(host), { kind: 'sheetRename', sheetId: 's2', name: 'Two' }, 'the name was selected: typing replaced it');
      assert.ok((await g.tabs()).includes('Two'), 'the new name shows at once');
      // a refused rename opens the box again with the refused name; Esc goes back to the old name
      host.reject = 'Excel does not allow this sheet name.';
      await p.mouse.click(second.x, second.y, { button: 'right' });
      await view.settle();
      await menuPick(view, 'Rename', '.fv-tab-menu');
      await ctrlKey(p, 'a');
      await p.keyboard.type('Bad?');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.equal(await status(view), 'Excel does not allow this sheet name.');
      assert.equal(await view.eval(() => document.activeElement?.value), 'Bad?', 'the box is open again with the refused name');
      await p.keyboard.press('Escape');
      await view.settle();
      assert.ok((await g.tabs()).includes('Two'), 'rolled back to the name before');
      // Esc cancels: nothing sent; F2 on a focused tab renames too
      const n = host.edits.length;
      await view.eval(() => [...document.querySelectorAll('.fv-tab')][1].focus());
      await p.keyboard.press('F2');
      assert.equal(await view.eval(() => document.activeElement?.className), 'fv-tab-rename');
      await p.keyboard.type('zzz');
      await p.keyboard.press('Escape');
      await view.settle();
      assert.equal(host.edits.length, n);
      assert.equal(await view.eval(() => document.activeElement?.classList.contains('fv-tab')), true, 'the focus is back on the tab');
      // the other items (Shift+F10 opens the menu from the keyboard)
      const pick = async (label, sub) => {
        await view.eval(() => [...document.querySelectorAll('.fv-tab')][1].focus());
        await p.keyboard.down('Shift');
        await p.keyboard.press('F10');
        await p.keyboard.up('Shift');
        await view.settle();
        await menuPick(view, label, '.fv-tab-menu');
        if (sub) await menuPick(view, sub, '.fv-tab-menu');
        return lastIntent(host);
      };
      assert.deepEqual(await pick('Insert sheet'), { kind: 'sheetAdd', index: 2 });
      assert.deepEqual(await pick('Duplicate'), { kind: 'sheetDuplicate', sheetId: 's2' });
      assert.deepEqual(await pick('Delete'), { kind: 'sheetDelete', sheetId: 's2' });
      assert.deepEqual(await pick('Move left'), { kind: 'sheetMove', sheetId: 's2', index: 0 });
      assert.deepEqual(await pick('Move right'), { kind: 'sheetMove', sheetId: 's2', index: 2 });
      assert.deepEqual(await pick('Tab colour', 'Red'), { kind: 'tabColor', sheetId: 's2', argb: 'FFFF0000' });
      assert.equal(await view.eval(() => [...document.querySelectorAll('.fv-tab')][1].style.getPropertyValue('--fv-tab-color')), '#FF0000', 'the colour shows at once');
      host.reject = 'Refused.';
      assert.deepEqual(await pick('Tab colour', 'No colour'), { kind: 'tabColor', sheetId: 's2', argb: null });
      assert.equal(await view.eval(() => [...document.querySelectorAll('.fv-tab')][1].style.getPropertyValue('--fv-tab-color')), '#FF0000', 'a refused colour rolls back');
      assert.deepEqual(await pick('Hide'), { kind: 'sheetHide', sheetId: 's2', hidden: true });
      assert.deepEqual(await pick('Unhide', 'Hid'), { kind: 'sheetHide', sheetId: 's5', hidden: false });
      // the + button adds a sheet at the end
      await view.eval(() => document.querySelector('.fv-tab-add').click());
      await view.settle();
      assert.deepEqual(lastIntent(host), { kind: 'sheetAdd', index: 6 });
      assert.equal(await view.eval(() => document.querySelector('.fv-tab-add').getAttribute('aria-label')), 'New sheet');
    });
  });

  test('T4 tab drag reorder: a drop marker while dragging, one sheetMove on drop, no click, no rebuild while dragging; a refusal says why', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.ready();
      const data = await tabRect(view, 'Data');
      const third = await tabRect(view, 'Third');
      await p.mouse.move(data.x, data.y);
      await p.mouse.down();
      await p.mouse.move(data.x + 10, data.y, { steps: 2 });
      await p.mouse.move(third.right - 3, third.y, { steps: 6 });
      assert.equal(await view.eval(() => !!document.querySelector('.fv-tab-drop')), true, 'the drop marker shows');
      const dragged = await view.eval(() => (window.__dragTab = document.querySelector('.fv-tab-dragging')) !== null);
      assert.equal(dragged, true);
      await view.push({ type: 'patch', version: host.version, patches: [], sheets: [(await host.meta()).sheets[1]] });
      await view.settle();
      assert.equal(await view.eval(() => window.__dragTab.isConnected), true, 'the tabs are not rebuilt while dragging');
      await p.mouse.up();
      await view.settle();
      assert.deepEqual(lastIntent(host), { kind: 'sheetMove', sheetId: 's1', index: 2 });
      assert.equal(await g.activeTab(), 'Data', 'the drop did not click another tab');
      assert.equal(await view.eval(() => !!document.querySelector('.fv-tab-drop')), false);
      // a short press is a click (no move)
      const second = await tabRect(view, 'Second');
      await p.mouse.click(second.x, second.y);
      await view.settle();
      assert.equal(host.edits.length, 1);
      assert.equal(await g.activeTab(), 'Second');
      // refused move
      host.reject = 'Moving this sheet would change SUM(S0:S3!A5).';
      const s2 = await tabRect(view, 'Second');
      const d2 = await tabRect(view, 'Data');
      await p.mouse.move(s2.x, s2.y);
      await p.mouse.down();
      await p.mouse.move(d2.left + 2, d2.y, { steps: 6 });
      await p.mouse.up();
      await view.settle();
      assert.deepEqual(lastIntent(host), { kind: 'sheetMove', sheetId: 's2', index: 0 });
      assert.equal(await status(view), 'Moving this sheet would change SUM(S0:S3!A5).');
      assert.deepEqual((await g.tabs()).slice(0, 3), ['Data', 'Second*', 'Third']);
    });
  });

  test('T5 resize: column and row edges (cursor, overlay line, one resize intent, shown at once, refusal rolls back); double-click auto-fits through measure', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.ready();
      const b = await hdrRect(view, 'col', 'B');
      await p.mouse.move(b.right - 1, b.cy);
      assert.equal(await view.eval(() => document.querySelector('.fv-scroller').classList.contains('fv-resize-col')), true, 'resize cursor on the edge');
      await p.mouse.move(b.cx, b.cy);
      assert.equal(await view.eval(() => document.querySelector('.fv-scroller').classList.contains('fv-resize-col')), false, 'not in the middle of the header');
      await p.mouse.move(b.right - 1, b.cy);
      await p.mouse.down();
      await p.mouse.move(b.right + 39, b.cy, { steps: 5 });
      const line = await view.eval(() => {
        const l = document.querySelector('.fv-resize-line');
        return l ? { x: l.getBoundingClientRect().left, label: document.querySelector('.fv-resize-tip')?.textContent } : null;
      });
      assert.ok(line, 'the overlay line shows while dragging');
      assert.ok(Math.abs(line.x - (b.right + 39)) <= 2, `the line follows the pointer (${line.x})`);
      assert.match(line.label, /^Width: \d+ px$/);
      await p.mouse.up();
      await view.settle();
      const it = lastIntent(host);
      assert.deepEqual({ ...it, size: undefined }, { kind: 'resize', sheetId: 's1', axis: 'col', index: [1], size: undefined });
      assert.ok(Math.abs(it.size - (b.w + 40)) <= 2, `new width ${it.size} ~ ${b.w + 40}`);
      assert.equal(await view.eval(() => !!document.querySelector('.fv-resize-line')), false);
      assert.ok(Math.abs((await hdrRect(view, 'col', 'B')).w - it.size) <= 1, 'the new width shows at once');
      assert.equal(await g.nameBox(), 'A1', 'a resize drag does not select');
      // refused: back to the old width
      host.reject = 'The sheet is protected in Excel.';
      const b2 = await hdrRect(view, 'col', 'B');
      await p.mouse.move(b2.right - 1, b2.cy);
      await p.mouse.down();
      await p.mouse.move(b2.right + 30, b2.cy, { steps: 3 });
      await p.mouse.up();
      await view.settle();
      assert.ok(Math.abs((await hdrRect(view, 'col', 'B')).w - b2.w) <= 1, 'rolled back');
      assert.equal(await status(view), 'The sheet is protected in Excel.');
      // row edge
      const r3 = await hdrRect(view, 'row', '3');
      await p.mouse.move(r3.cx, r3.bottom - 1);
      assert.equal(await view.eval(() => document.querySelector('.fv-scroller').classList.contains('fv-resize-row')), true);
      await p.mouse.down();
      await p.mouse.move(r3.cx, r3.bottom + 19, { steps: 4 });
      assert.match(await view.eval(() => document.querySelector('.fv-resize-tip')?.textContent || ''), /^Height: \d+ px$/);
      await p.mouse.up();
      await view.settle();
      assert.equal(lastIntent(host).axis, 'row');
      assert.deepEqual(lastIntent(host).index, [2]);
      assert.ok(Math.abs(lastIntent(host).size - (r3.h + 20)) <= 2);
      // whole columns selected: the resize applies to all of them
      await g.clickHdr('col', 'C');
      await g.clickHdr('col', 'D', ['Shift']);
      const d = await hdrRect(view, 'col', 'D');
      await p.mouse.move(d.right - 1, d.cy);
      await p.mouse.down();
      await p.mouse.move(d.right + 10, d.cy, { steps: 2 });
      await p.mouse.up();
      await view.settle();
      assert.deepEqual(lastIntent(host).index, [2, 3]);
      // double-click: auto-fit from the host's texts (one column selected: only it)
      await g.clickCell(5, 0);
      const c = await hdrRect(view, 'col', 'C');
      // puppeteer 25: `count` sends the two presses (detail 1, then 2); `clickCount` alone is ignored
      await p.mouse.click(c.right - 1, c.cy, { count: 2 });
      await view.settle();
      assert.equal(host.measures.length, 1, JSON.stringify(await view.posted()).slice(-600));
      assert.deepEqual({ ...host.measures[0], reqId: 0 }, { type: 'measure', reqId: 0, sheetId: 's1', axis: 'col', index: 2 });
      const fit = lastIntent(host);
      assert.equal(fit.kind, 'resize');
      assert.deepEqual(fit.index, [2]);
      assert.ok(fit.size > 150 && fit.size < 400, `auto-fit width from the longest text (${fit.size})`);
    });
  });

  test('T6 resize in frozen bands and on a right-to-left sheet (mirrored edges)', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.clickTab('Frozen');
      // scroll the sheet: the frozen column B keeps its edge where it is drawn
      await view.eval(() => (document.querySelector('.fv-scroller').scrollLeft = 300));
      await view.settle();
      const b = await hdrRect(view, 'col', 'B');
      await p.mouse.move(b.right - 1, b.cy);
      assert.equal(await view.eval(() => document.querySelector('.fv-scroller').classList.contains('fv-resize-col')), true, 'frozen column edge');
      await p.mouse.down();
      await p.mouse.move(b.right + 20, b.cy, { steps: 3 });
      await p.mouse.up();
      await view.settle();
      assert.deepEqual(lastIntent(host).index, [1]);
      assert.equal(lastIntent(host).sheetId, 's4');
      await g.clickTab('RTL');
      const tb = await toolbar(view);
      assert.equal(tb.dir, 'rtl', 'the toolbar is mirrored on a right-to-left sheet');
      const rb = await hdrRect(view, 'col', 'B');
      // column B's end edge is on its LEFT on a right-to-left sheet
      await p.mouse.move(rb.left + 1, rb.cy);
      assert.equal(await view.eval(() => document.querySelector('.fv-scroller').classList.contains('fv-resize-col')), true, 'mirrored edge');
      await p.mouse.down();
      await p.mouse.move(rb.left - 29, rb.cy, { steps: 4 });
      const lineX = await view.eval(() => document.querySelector('.fv-resize-line').getBoundingClientRect().left);
      assert.ok(Math.abs(lineX - (rb.left - 29)) <= 2, `the line follows the pointer (${lineX})`);
      await p.mouse.up();
      await view.settle();
      assert.equal(lastIntent(host).sheetId, 's6');
      assert.deepEqual(lastIntent(host).index, [1]);
      assert.ok(Math.abs(lastIntent(host).size - (rb.w + 30)) <= 2, 'dragging to the left widens a right-to-left column');
    });
  });

  test('T7 filter (view-only): Alt+Down and the menu open it; values from the host; OK hides rows, Clear filter shows them; no edit is sent', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.goto('C2');
      await p.keyboard.down('Alt');
      await p.keyboard.press('ArrowDown');
      await p.keyboard.up('Alt');
      await view.settle();
      assert.deepEqual(host.filters.map((f) => ({ ...f, reqId: 0 })), [{ type: 'filter', reqId: 0, sheetId: 's1', col: 2 }]);
      const ui = await view.eval(() => {
        const d = document.querySelector('.fv-filter');
        return { role: d.getAttribute('role'), label: d.getAttribute('aria-label'), items: [...d.querySelectorAll('label')].map((l) => l.textContent), focus: document.activeElement?.closest('.fv-filter') !== null };
      });
      assert.deepEqual(ui, { role: 'dialog', label: 'Filter column C', items: ['Select all 3 of 3', 'red (2)', 'yellow (1)', 'brown (1)'], focus: true });
      await view.eval(() => [...document.querySelectorAll('.fv-filter label')].find((l) => l.textContent === 'red (2)').querySelector('input').click());
      await view.eval(() => [...document.querySelectorAll('.fv-filter button')].find((b) => b.textContent === 'OK').click());
      await view.settle();
      assert.deepEqual(host.filters[1].keep, ['yellow', 'brown']);
      assert.equal(await view.eval(() => !!document.querySelector('.fv-filter')), false);
      await g.ready();
      assert.equal(await view.eval(() => !!window.__g.hdr('row', '2') || !!window.__g.hdr('row', '4')), false, 'rows 2 and 4 (red) are hidden');
      assert.ok(await view.eval(() => !!window.__g.hdr('row', '3')));
      assert.match(await status(view), /^Filter on column C: 2 rows hidden\./);
      assert.equal(host.edits.length, 0, 'the filter is view-only: no edit');
      // the column menu offers Clear filter
      await p.mouse.click(...Object.values(await view.eval(() => window.__g.hdrXY('col', 'C'))), { button: 'right' });
      await view.settle();
      assert.ok((await menuLabels(view, '.fv-ctx')).includes('Clear filter'));
      await menuPick(view, 'Clear filter', '.fv-ctx');
      assert.equal(host.filters[2].keep, null);
      await g.ready();
      assert.ok(await view.eval(() => !!window.__g.hdr('row', '2')), 'rows back');
      // Esc closes the dialog without a request; the focus goes back to the grid
      await g.goto('A2');
      await p.keyboard.down('Alt');
      await p.keyboard.press('ArrowDown');
      await p.keyboard.up('Alt');
      await view.settle();
      await p.keyboard.press('Escape');
      await view.settle();
      assert.equal(await view.eval(() => !!document.querySelector('.fv-filter')), false);
      assert.equal(host.filters.length, 4);
      assert.equal(await g.focus(), 'fv-scroller[tools.xlsx spreadsheet]');
    });
  });

  test('T8 find: xlsx options (formulas, all sheets) in the Find bar; queries carry them; a match on another sheet opens that sheet', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.goto('A1');
      await ctrlKey(p, 'f');
      await view.settle();
      const opts = await view.eval(() => [...document.querySelectorAll('.fv-find button.fv-find-opt')].filter((b) => !b.hidden).map((b) => `${b.getAttribute('aria-label')}=${b.getAttribute('aria-pressed')}`));
      assert.deepEqual(opts, ['Match case=false', 'Match the whole cell=false', 'Use regular expression=false', 'Search formulas=false', 'Search all sheets=false']);
      await p.keyboard.type('b2');
      await sleep(300);
      await view.settle();
      const q = host.finds[host.finds.length - 1].query;
      assert.deepEqual(q, { scope: 's1', text: 'b2', matchCase: false, regex: false, wholeCell: false, lookIn: 'values' });
      assert.equal(await view.eval(() => document.querySelector('.fv-find-count').textContent), 'No results');
      await view.eval(() => document.querySelector('.fv-find button[aria-label="Search formulas"]').click());
      await sleep(100);
      await view.settle();
      assert.equal(host.finds[host.finds.length - 1].query.lookIn, 'formulas');
      assert.equal(await view.eval(() => document.querySelector('.fv-find-count').textContent), '1 found');
      await view.eval(() => document.querySelector('.fv-find button[aria-label="Search formulas"]').click());
      // all sheets: "third" is on sheet Third
      await view.eval(() => {
        const box = document.querySelector('.fv-find input[aria-label="Find"]');
        box.focus();
        box.select();
      });
      await p.keyboard.type('third');
      await p.keyboard.down('Alt');
      await p.keyboard.press('KeyB');
      await p.keyboard.up('Alt');
      await sleep(100);
      await view.settle();
      assert.equal(await view.eval(() => document.querySelector('.fv-find button[aria-label="Search all sheets"]').getAttribute('aria-pressed')), 'true', 'Alt+B toggles it');
      assert.equal(host.finds[host.finds.length - 1].query.scope, 'workbook');
      await p.keyboard.press('Enter');
      await view.settle();
      const nav = host.finds[host.finds.length - 1];
      assert.equal(nav.direction, 'next');
      assert.deepEqual(nav.from, { sheetId: 's1', r: 0, c: 0 });
      assert.equal(await g.activeTab(), 'Third', 'the match on another sheet opens it');
      assert.equal(await g.nameBox(), 'A1');
    });
  });

  test('T9 structure menu: xlsx-only items (merge, clear formats, filter, auto-fit) besides the shared ones; each sends its intent', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.goto('B2:C3');
      const xy = await g.cellXY(1, 1);
      await p.mouse.click(xy.x, xy.y, { button: 'right' });
      await view.settle();
      const labels = await menuLabels(view, '.fv-ctx');
      for (const l of ['Insert 2 rows above', 'Delete 2 columns', 'Clear contents', 'Clear formats', 'Clear all', 'Merge cells', 'Filter…', 'Auto-fit row height', 'Auto-fit column width', 'Sort A to Z']) assert.ok(labels.includes(l), `menu has ${l}: ${labels.join(', ')}`);
      await menuPick(view, 'Clear formats', '.fv-ctx');
      assert.deepEqual(lastIntent(host), { kind: 'clear', sheetId: 's1', ranges: [{ r0: 1, c0: 1, r1: 2, c1: 2 }], what: 'formats' });
      await p.mouse.click(xy.x, xy.y, { button: 'right' });
      await view.settle();
      await menuPick(view, 'Clear all', '.fv-ctx');
      assert.deepEqual(lastIntent(host), { kind: 'clear', sheetId: 's1', ranges: [{ r0: 1, c0: 1, r1: 2, c1: 2 }], what: 'all' });
      await p.mouse.click(xy.x, xy.y, { button: 'right' });
      await view.settle();
      await menuPick(view, 'Merge cells', '.fv-ctx');
      assert.deepEqual(lastIntent(host), { kind: 'merge', sheetId: 's1', range: { r0: 1, c0: 1, r1: 2, c1: 2 } });
      await p.mouse.click(xy.x, xy.y, { button: 'right' });
      await view.settle();
      await menuPick(view, 'Auto-fit column width', '.fv-ctx');
      assert.deepEqual(host.measures, [], 'two columns: not split into two edits (TF6)');
      assert.match(await status(view), /one column at a time/);
      // the menu keys: Shift+F10 on the grid opens the cell menu for xlsx too
      await p.keyboard.down('Shift');
      await p.keyboard.press('F10');
      await p.keyboard.up('Shift');
      await view.settle();
      assert.equal(await view.eval(() => document.querySelector('.fv-ctx')?.getAttribute('aria-label')), 'Cell menu');
      await p.keyboard.press('Escape');
    });
  });

  test('T10 themes: light, dark, high contrast dark and light (own HC borders), no CSP violation; a read-only xlsx state hides it all again', async (h) => {
    for (const theme of ['light', 'dark', 'hc', 'hcl']) {
      await h.use(toolHost({ fileName: `theme-${theme}.xlsx` }), { theme }, async (view) => {
        const g = H.grid(view);
        await g.ready();
        const look = await view.eval(() => {
          const tb = document.querySelector('.fv-toolbar');
          const b = tb.querySelector('button[aria-label="Bold"]');
          const cs = getComputedStyle(b);
          const tcs = getComputedStyle(tb);
          return { h: tb.getBoundingClientRect().height, color: cs.color, bg: tcs.backgroundColor, border: cs.borderTopStyle + ' ' + cs.borderTopColor, before: tb.nextElementSibling?.className };
        });
        assert.ok(look.h >= 24 && look.h <= 52, `${theme}: toolbar height ${look.h}`);
        assert.match(look.before, /^fv-formula-bar\b/, 'the toolbar sits above the formula bar');
        if (theme === 'hc' || theme === 'hcl') assert.match(look.border, /^solid rgba?\((?!0, 0, 0, 0\))/, `HC buttons have a visible border (${look.border})`);
        if (theme === 'hc' || theme === 'hcl') {
          await view.eval(() => document.querySelector('.fv-toolbar button[aria-label="Fill colour"]').click());
          await view.settle();
          const sw = await view.eval(() => getComputedStyle(document.querySelector('.fv-menu .fv-swatch')).borderTopStyle);
          assert.equal(sw, 'solid', 'colour swatches have a border in HC');
          await view.page.keyboard.press('Escape');
        }
      });
    }
    const host = toolHost({ fileName: 'ro.xlsx' });
    await h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.ready();
      assert.ok(await toolbar(view));
      await view.push({ type: 'editState', state: { editable: false, code: 'readOnly', reason: 'The file is read-only.', kinds: [] } });
      await view.settle();
      assert.equal(await toolbar(view), null, 'not editable: the toolbar goes');
      assert.equal(await view.eval(() => !!document.querySelector('.fv-tab-add:not([hidden])')), false);
    });
  });

  // ----- fix round 1 (review findings): regression tests -----

  test('TF1 panel filter: edits over rows it hides are blocked (Delete, Bold, Delete row, Merge, row resize); the active cell leaves a hidden row', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.ready();
      await g.goto('A3');
      await filterKeep(view, ['apple']); // rows 3, 4 and 5 hidden
      assert.equal(await g.nameBox(), 'A2', 'the active cell moved off the hidden row 3 to the nearest shown row');
      assert.equal(await g.formula(), 'apple');
      await g.goto('A2:C5');
      await p.keyboard.press('Delete');
      await view.settle();
      assert.match(await status(view), /hidden by the filter/);
      await ctrlKey(p, 'b');
      await view.settle();
      await tbClick(view, 'Delete row');
      await tbClick(view, 'Insert row');
      await tbClick(view, 'Merge cells');
      await p.mouse.click(...Object.values(await g.cellXY(1, 1)), { button: 'right' });
      await view.settle();
      await p.keyboard.press('Escape');
      assert.deepEqual(intents(host), [], 'nothing over the hidden rows is sent');
      assert.match(await status(view), /hidden by the filter/);
      // shown rows only: allowed; whole columns: allowed (Excel deletes the whole column)
      await g.goto('A2:C2');
      await ctrlKey(p, 'b');
      await view.settle();
      assert.deepEqual(lastIntent(host), { kind: 'style', sheetId: 's1', ranges: [{ r0: 1, c0: 0, r1: 1, c1: 2 }], delta: { bold: false } }, 'A2 is bold: Ctrl+B turns it off');
      await g.goto('B2:B5');
      await tbClick(view, 'Delete column');
      assert.deepEqual(lastIntent(host), { kind: 'deleteCols', sheetId: 's1', at: 1, count: 1 });
    });
  });

  test('TF2 a reload (invalidate) during an inline rename keeps the tabs and sends no rename', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.ready();
      await view.eval(() => document.querySelector('.fv-tab-active').focus());
      await p.keyboard.press('F2');
      await p.keyboard.type('Zed');
      host.version++;
      await view.push({ type: 'invalidate', version: host.version, meta: await host.meta() });
      await view.settle();
      await sleep(200);
      assert.deepEqual(intents(host), [], 'no rename was sent');
      assert.equal(await view.eval(() => !!document.querySelector('.fv-tab-rename')), false);
      assert.deepEqual((await g.tabs()).slice(0, 3), ['Data*', 'Second', 'Third']);
    });
  });

  test('TF3 two optimistic edits on the same target, both refused, roll back to the value in the file (width, name, tab colour); accepted then refused keeps the first', (h) => {
    const host = toolHost();
    const recv = host.receive;
    host.plan = []; // answers for the next edits: true = accept, false = refuse (slow, so the second edit waits behind the first)
    host.receive = async (msg) => {
      if (msg.type !== 'edit' || !host.plan.length) return recv(msg);
      const ok = host.plan.shift();
      await sleep(500);
      host.edits.push(msg);
      if (ok) host.version++;
      return [ok ? { type: 'editResult', editId: msg.editId, accepted: true, version: host.version } : { type: 'editResult', editId: msg.editId, accepted: false, code: 'blocked', reason: 'Refused.', version: host.version }];
    };
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.ready();
      const width = async () => Math.round((await hdrRect(view, 'col', 'B')).w);
      const drag = async (dx) => {
        const b = await hdrRect(view, 'col', 'B');
        await p.mouse.move(b.right - 1, b.cy);
        await p.mouse.down();
        await p.mouse.move(b.right + dx, b.cy, { steps: 3 });
        await p.mouse.up();
        await sleep(50);
      };
      const w0 = await width();
      host.plan = [false, false];
      await drag(40);
      await drag(40);
      await sleep(1400);
      await view.settle();
      assert.ok(Math.abs((await width()) - w0) <= 1, `back to the width in the file (${await width()} vs ${w0})`);
      host.plan = [true, false];
      await drag(40);
      await drag(40);
      await sleep(1400);
      await view.settle();
      assert.ok(Math.abs((await width()) - (w0 + 40)) <= 2, `the accepted width stays (${await width()} vs ${w0 + 40})`);
      // rename twice, both refused
      host.plan = [false, false];
      for (const name of ['One', 'Two']) {
        await view.eval(() => document.querySelector('.fv-tab-active').focus());
        await p.keyboard.press('F2');
        await p.keyboard.type(name);
        await p.keyboard.press('Enter');
        await sleep(50);
      }
      await sleep(1400);
      await view.settle();
      await p.keyboard.press('Escape'); // the box opened again with the refused name
      await view.settle();
      assert.equal(await g.activeTab(), 'Data', 'the name in the file');
      // tab colour twice, both refused
      host.plan = [false, false];
      for (const colour of ['Red', 'Blue']) {
        const second = await tabRect(view, 'Second');
        await p.mouse.click(second.x, second.y, { button: 'right' });
        await view.settle();
        await menuPick(view, 'Tab colour', '.fv-tab-menu');
        await menuPick(view, colour, '.fv-tab-menu');
      }
      await sleep(1400);
      await view.settle();
      assert.equal(await view.eval(() => [...document.querySelectorAll('.fv-tab')][1].style.getPropertyValue('--fv-tab-color')), '', 'no colour, as in the file');
    });
  });

  test('TF4 Escape cancels a resize drag and a tab drag: the line / marker goes and the release sends nothing', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.ready();
      const b = await hdrRect(view, 'col', 'B');
      await p.mouse.move(b.right - 1, b.cy);
      await p.mouse.down();
      await p.mouse.move(b.right + 50, b.cy, { steps: 4 });
      await p.keyboard.press('Escape');
      assert.equal(await view.eval(() => !!document.querySelector('.fv-resize-line')), false, 'Escape removes the line');
      await p.mouse.up();
      await view.settle();
      assert.ok(Math.abs((await hdrRect(view, 'col', 'B')).w - b.w) <= 1);
      const data = await tabRect(view, 'Data');
      const third = await tabRect(view, 'Third');
      await p.mouse.move(data.x, data.y);
      await p.mouse.down();
      await p.mouse.move(third.right - 3, third.y, { steps: 6 });
      assert.equal(await view.eval(() => !!document.querySelector('.fv-tab-drop')), true);
      await p.keyboard.press('Escape');
      assert.equal(await view.eval(() => !!document.querySelector('.fv-tab-drop')), false, 'Escape removes the marker');
      await p.mouse.up();
      await view.settle();
      assert.deepEqual(intents(host), []);
      assert.equal(await g.activeTab(), 'Data');
    });
  });

  test('TF5 keyboard: Column width… and Row height… in the menus open a size box that sends one resize', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.clickHdr('col', 'B');
      const shiftF10 = async () => {
        await p.keyboard.down('Shift');
        await p.keyboard.press('F10');
        await p.keyboard.up('Shift');
        await view.settle();
      };
      await shiftF10();
      assert.ok((await menuLabels(view, '.fv-ctx')).includes('Column width…'));
      await menuPick(view, 'Column width…', '.fv-ctx');
      const box = await view.eval(() => ({ label: document.activeElement?.getAttribute('aria-label'), value: document.activeElement?.value, dialog: document.activeElement?.closest('[role="dialog"]')?.getAttribute('aria-label') }));
      assert.deepEqual(box.dialog, 'Column width');
      assert.equal(box.label, 'Width in pixels');
      assert.ok(Number(box.value) > 0, `the current width is filled in (${box.value})`);
      await ctrlKey(p, 'a');
      await p.keyboard.type('5000');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual(intents(host), [], 'a size out of range is not sent');
      assert.match(await view.eval(() => document.querySelector('.fv-size-note')?.textContent || ''), /0 to 1785/);
      await ctrlKey(p, 'a');
      await p.keyboard.type('140');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual(lastIntent(host), { kind: 'resize', sheetId: 's1', axis: 'col', index: [1], size: 140 });
      assert.equal(await g.focus(), 'fv-scroller[tools.xlsx spreadsheet]');
      await g.goto('A3');
      await shiftF10();
      await menuPick(view, 'Row height…', '.fv-ctx');
      await ctrlKey(p, 'a');
      await p.keyboard.type('30');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual(lastIntent(host), { kind: 'resize', sheetId: 's1', axis: 'row', index: [2], size: 30 });
      // Escape: nothing sent
      const n = host.edits.length;
      await shiftF10();
      await menuPick(view, 'Row height…', '.fv-ctx');
      await p.keyboard.press('Escape');
      await view.settle();
      assert.equal(host.edits.length, n);
      assert.equal(await view.eval(() => !!document.querySelector('.fv-size')), false);
    });
  });

  test('TF6 auto-fit and drag sizes: several columns are not split into many edits; sizes stop at the Excel maximum', (h) => {
    const host = toolHost();
    const recv = host.receive;
    host.receive = async (msg) => {
      if (msg.type !== 'measure') return recv(msg);
      host.measures.push(msg);
      return [{ type: 'columnTexts', reqId: msg.reqId, version: host.version, sheetId: msg.sheetId, axis: msg.axis, index: msg.index, texts: [{ text: 'x'.repeat(400) }] }];
    };
    return h.use(host, { height: 1000 }, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.clickHdr('col', 'A');
      await g.clickHdr('col', 'C', ['Shift']);
      const c = await hdrRect(view, 'col', 'C');
      await p.mouse.click(c.right - 1, c.cy, { count: 2 });
      await view.settle();
      assert.equal(host.measures.length, 0, 'no measure for a multi-column auto-fit');
      assert.deepEqual(intents(host), []);
      assert.match(await status(view), /one column at a time/);
      await g.clickCell(5, 0);
      await p.mouse.click(c.right - 1, c.cy, { count: 2 });
      await view.settle();
      assert.deepEqual(lastIntent(host), { kind: 'resize', sheetId: 's1', axis: 'col', index: [2], size: 1785 }, 'auto-fit stops at the maximum width');
      const r2 = await hdrRect(view, 'row', '2');
      await p.mouse.move(r2.cx, r2.bottom - 1);
      await p.mouse.down();
      await p.mouse.move(r2.cx, r2.bottom + 700, { steps: 4 });
      assert.equal(await view.eval(() => document.querySelector('.fv-resize-tip')?.textContent), 'Height: 546 px');
      await p.mouse.up();
      await view.settle();
      assert.deepEqual(lastIntent(host), { kind: 'resize', sheetId: 's1', axis: 'row', index: [1], size: 546 }, 'a drag stops at the maximum height');
    });
  });

  test('TF7 filter dialog: modal, Tab stays inside; in a short panel it is placed again after the values arrive', async (h) => {
    await h.use(toolHost(), {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.goto('C2');
      await altDown(p);
      await view.settle();
      assert.equal(await view.eval(() => document.querySelector('.fv-filter').getAttribute('aria-modal')), 'true');
      for (let i = 0; i < 9; i++) {
        await p.keyboard.press('Tab');
        assert.equal(await view.eval(() => !!document.activeElement?.closest('.fv-filter')), true, `Tab ${i + 1} stays in the dialog`);
      }
      await p.keyboard.down('Shift');
      for (let i = 0; i < 9; i++) await p.keyboard.press('Tab');
      await p.keyboard.up('Shift');
      assert.equal(await view.eval(() => !!document.activeElement?.closest('.fv-filter')), true, 'Shift+Tab stays in the dialog');
    });
    await h.use(toolHost({ fileName: 'short.xlsx' }), { width: 360, height: 260 }, async (view) => {
      const g = H.grid(view);
      await g.goto('C2');
      await altDown(view.page);
      await view.settle();
      const box = await view.eval(() => ({ top: document.querySelector('.fv-filter').getBoundingClientRect().top, bottom: document.querySelector('.fv-filter').getBoundingClientRect().bottom, h: innerHeight }));
      assert.ok(box.top >= 0 && box.bottom <= box.h, `the dialog fits in the panel (${JSON.stringify(box)})`);
    });
  });

  test('MC1 merge and unmerge follow the selection: one range only, every merge of it; the same merge again and two ranges send nothing', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const menuItem = async (label) => {
        await g.press('F10', ['Shift']);
        const it = await view.eval((l) => {
          const el = [...document.querySelectorAll('.fv-ctx .fv-menu-item')].find((e) => (e.querySelector('.fv-menu-label') ?? e).textContent === l);
          return el ? { off: el.getAttribute('aria-disabled') === 'true' || el.disabled, title: el.title } : null;
        }, label);
        await g.press('Escape');
        return it;
      };
      // Unmerge sends the selected range: the host unmerges every merge in it (Excel).
      await g.goto('D1:F6');
      await tbClick(view, 'Unmerge cells');
      assert.deepEqual(lastIntent(host), { kind: 'unmerge', sheetId: 's1', range: { r0: 0, c0: 3, r1: 5, c1: 5 } });
      // The selection is exactly one merged cell: there is nothing to merge.
      await g.goto('E2');
      const sent = host.edits.length;
      await tbClick(view, 'Merge cells');
      assert.equal(await status(view), 'Select two or more cells to merge.');
      assert.deepEqual(await menuItem('Merge cells'), { off: true, title: 'Select two or more cells to merge.' });
      // Two ranges (Ctrl+click): Excel merges each one, FileStudio asks for one range.
      await g.goto('E2:F3');
      await g.clickCell(4, 0, ['Control']);
      await g.clickCell(4, 1, ['Shift']);
      await tbClick(view, 'Merge cells');
      assert.equal(await status(view), 'Select one range to merge.');
      await tbClick(view, 'Unmerge cells');
      assert.equal(await status(view), 'Select one range to unmerge.');
      assert.deepEqual(await menuItem('Merge cells'), { off: true, title: 'Select one range to merge.' });
      assert.deepEqual(await menuItem('Unmerge cells'), { off: true, title: 'Select one range to unmerge.' });
      assert.equal(host.edits.length, sent, 'nothing was sent');
    });
  });

  test('MC2 after a merge of a range selected from right to left the active cell is the upper-left one; the status says what was cleared', (h) => {
    const host = toolHost();
    const receive = host.receive;
    host.receive = async (msg) => {
      const out = await receive(msg);
      if (msg.type === 'edit' && msg.intent.kind === 'merge') {
        const meta = (await receive({ type: 'ready' }))[0].meta;
        out[0].sheets = [{ ...meta.sheets[0], merges: [...meta.sheets[0].merges, msg.intent.range] }];
      }
      return out;
    };
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.clickCell(4, 2);
      await g.clickCell(4, 0, ['Shift']);
      await tbClick(view, 'Merge cells');
      await sleep(400);
      const s = await view.eval(() => ({ name: document.querySelector('.fv-namebox').value, fx: document.querySelector('.fv-formula').textContent, aria: document.querySelector('[role=gridcell]').getAttribute('aria-label') }));
      assert.deepEqual(s, { name: 'A5', fx: 'date', aria: 'A5, date' });
      const texts = [];
      for (const label of ['Clear formats', 'Clear all', 'Clear contents']) {
        await g.press('F10', ['Shift']);
        await menuPick(view, label, '.fv-ctx');
        await sleep(150);
        texts.push(await status(view));
      }
      assert.deepEqual(texts, ['Cleared the formats.', 'Cleared the contents and the formats.', 'Cleared.']);
    });
  });

  test('MC3 the grid takes the focus back after an edit that can ask a question (VS Code leaves it outside when its dialog closes)', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('A5:B5');
      const run = async (label) => {
        // The state after VS Code's own dialog: this frame has no focus, its active element is still the grid.
        await view.eval(() => {
          window.__focus = 0;
          document.hasFocus = () => false;
          const sc = document.querySelector('.fv-scroller');
          sc.focus = () => { if (window.__counting) window.__focus++; };
        });
        await tbClick(view, label);
        await sleep(300);
        return view.eval(() => window.__focus);
      };
      // Count only what follows the answer of the host.
      const receive = host.receive;
      host.receive = async (msg) => {
        if (msg.type === 'edit') {
          await sleep(100);
          await view.eval(() => (window.__counting = true));
          await sleep(50);
        }
        return receive(msg);
      };
      assert.ok((await run('Merge cells')) > 0, 'accepted');
      host.reject = 'Cancelled. Nothing was changed.';
      assert.ok((await run('Merge cells')) > 0, 'cancelled');
    });
  });

  test('TF8 the Unmerge button keeps its place (disabled without a merge): the grid does not move', (h) => {
    const host = toolHost();
    return h.use(host, { width: 900, height: 500 }, async (view) => {
      const g = H.grid(view);
      await g.goto('A1');
      assert.ok((await toolbar(view)).buttons.includes('Unmerge cells'));
      assert.equal(await view.eval(() => document.querySelector('.fv-toolbar button[aria-label="Unmerge cells"]').getAttribute('aria-disabled')), 'true');
      await tbClick(view, 'Unmerge cells');
      assert.deepEqual(intents(host), [], 'a disabled Unmerge sends nothing');
      const top = () => view.eval(() => Math.round(document.querySelector('.fv-scroller').getBoundingClientRect().top));
      const shifts = [];
      for (let w = 560; w <= 596; w += 4) {
        await view.page.setViewport({ width: w, height: 500, deviceScaleFactor: 1 });
        await sleep(40);
        await g.goto('A1');
        const a = await top();
        await g.goto('E2');
        if ((await top()) !== a) shifts.push(w);
      }
      assert.deepEqual(shifts, []);
      assert.equal(await view.eval(() => document.querySelector('.fv-toolbar button[aria-label="Unmerge cells"]').getAttribute('aria-disabled')), 'false');
    });
  });

  test('TF9 small fixes: Move left skips hidden sheets; Find does not open a hidden sheet; quiet resize tip, named toolbar groups, tab key hints', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.ready();
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.fv-toolbar .fv-tb-group')].map((e) => e.getAttribute('aria-label'))), ['Font', 'Alignment', 'Number', 'Merge', 'Rows and columns', 'Sort and filter']);
      assert.equal(await view.eval(() => document.querySelector('.fv-tab').getAttribute('aria-keyshortcuts')), 'F2 Shift+F10');
      const b = await hdrRect(view, 'col', 'B');
      await p.mouse.move(b.right - 1, b.cy);
      await p.mouse.down();
      await p.mouse.move(b.right + 20, b.cy, { steps: 2 });
      assert.equal(await view.eval(() => document.querySelector('.fv-resize-tip').getAttribute('aria-hidden')), 'true');
      await p.mouse.up();
      await view.settle();
      assert.match(await view.eval(() => document.querySelector('.fv-status-msg')?.textContent || ''), /^Column B: \d+ px\./);
      // RTL is the last tab; the hidden sheet Hid sits just before it
      const rtl = await tabRect(view, 'RTL');
      await p.mouse.click(rtl.x, rtl.y, { button: 'right' });
      await view.settle();
      await menuPick(view, 'Move left', '.fv-tab-menu');
      assert.deepEqual(lastIntent(host), { kind: 'sheetMove', sheetId: 's6', index: 3 }, 'past the hidden sheet, before Frozen');
      await g.clickTab('Data');
      await ctrlKey(p, 'f');
      await view.settle();
      await p.keyboard.type('hidden');
      await p.keyboard.down('Alt');
      await p.keyboard.press('KeyB');
      await p.keyboard.up('Alt');
      await sleep(300);
      await view.settle();
      await p.keyboard.press('Enter');
      await sleep(200);
      await view.settle();
      assert.equal(await g.activeTab(), 'Data', 'the hidden sheet is not opened');
      assert.ok(!(await g.tabs()).some((t) => t.startsWith('Hid')), 'no tab for the hidden sheet');
      assert.match(await status(view), /hidden sheet/);
    });
  });

  // p18-s5b (found in real VS Code): VS Code's own select-all came late and selected the text typed after Ctrl+A.
  test('S5b-1 Ctrl+A in a text box selects its text and does not reach VS Code', (h) => {
    return h.use(toolHost(), {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.ready();
      const boxes = {
        'cell editor': async () => {},
        'name box': () => ctrlKey(p, 'g'),
        Find: () => ctrlKey(p, 'f'),
      };
      for (const [name, start] of Object.entries(boxes)) {
        await g.clickCell(9, 0);
        await start();
        await p.keyboard.type('old');
        await view.eval(() => (window.__fwd = []));
        await ctrlKey(p, 'a');
        assert.deepEqual(await view.eval(() => [document.activeElement.selectionStart, document.activeElement.selectionEnd]), [0, 3], name);
        assert.ok(!(await view.eval(() => window.__fwd)).includes('Ctrl+a'), `${name}: the key stays in the webview`);
        await p.keyboard.press('Escape');
      }
    });
  });

  test('S5b-2 the filter lists many values one under the other, not squeezed', (h) => {
    const host = toolHost();
    const receive = host.receive;
    host.receive = async (msg) =>
      msg.type === 'filter' ? [{ type: 'filterResult', reqId: msg.reqId, version: host.version, sheetId: msg.sheetId, values: Array.from({ length: 80 }, (_, i) => ({ text: `value ${i}`, count: 1 })) }] : receive(msg);
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.ready();
      await g.clickCell(1, 0);
      await altDown(view.page);
      await view.settle();
      const heights = await view.eval(() => [...document.querySelectorAll('.fv-filter-item')].slice(0, 5).map((e) => e.getBoundingClientRect().height));
      assert.ok(heights.every((x) => x >= 13), `heights ${heights}`);
    });
  });

  test('S5b-3 a right click on a header acts on that column / row when the selection is cells, not whole lines', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      const right = async (kind, label) => {
        await g.ready();
        const xy = await view.eval((k, l) => window.__g.hdrXY(k, l), kind, label);
        await p.mouse.click(xy.x, xy.y, { button: 'right' });
        await view.settle();
      };
      for (const [ref, kind, label, item, intent] of [
        ['A1:D1', 'col', 'B', 'Delete 1 column', { kind: 'deleteCols', sheetId: 's1', at: 1, count: 1 }],
        ['A2:A5', 'row', '3', 'Delete 1 row', { kind: 'deleteRows', sheetId: 's1', at: 2, count: 1 }],
        ['B1:C3', 'col', 'C', 'Delete 1 column', { kind: 'deleteCols', sheetId: 's1', at: 2, count: 1 }],
      ]) {
        await g.goto(ref);
        await right(kind, label);
        assert.ok((await menuLabels(view, '.fv-ctx')).includes(item), `${ref}, ${label}`);
        await menuPick(view, item, '.fv-ctx');
        assert.deepEqual(lastIntent(host), intent);
      }
      await g.goto('A1');
      await right('col', 'A');
      await menuPick(view, 'Clear contents', '.fv-ctx');
      const { ranges } = lastIntent(host);
      assert.deepEqual([ranges[0].r0, ranges[0].c0, ranges[0].c1], [0, 0, 0]);
      assert.ok(ranges[0].r1 >= 4, 'the whole column');
      // whole columns stay selected; of two separate ones the clicked one counts
      await g.clickHdr('col', 'B');
      await g.clickHdr('col', 'C', ['Shift']);
      await right('col', 'B');
      assert.ok((await menuLabels(view, '.fv-ctx')).includes('Delete 2 columns'));
      await p.keyboard.press('Escape');
      await g.clickHdr('col', 'B');
      await g.clickHdr('col', 'D', ['Control']);
      await right('col', 'B');
      await menuPick(view, 'Delete 1 column', '.fv-ctx');
      assert.deepEqual(lastIntent(host), { kind: 'deleteCols', sheetId: 's1', at: 1, count: 1 });
    });
  });

  test('S5b-4 a long warning leaves the sheet tabs free; a click on it closes it', (h) => {
    const host = toolHost();
    return h.use(host, { viewport: { width: 626, height: 500 } }, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await p.setViewport({ width: 626, height: 500 });
      await view.settle();
      await g.goto('B1');
      host.reject = 'Column B is used by formulas. Deleting it would break these formulas. Clear the cells instead, or change the formulas first. '.repeat(2);
      await tbClick(view, 'Delete column');
      assert.equal(await view.eval(() => !!document.querySelector('.fv-status-wide')), true);
      const free = await view.eval(() => [...document.querySelectorAll('.fv-tab')].map((t) => {
        const r = t.getBoundingClientRect();
        return document.elementFromPoint(Math.min(r.left + r.width / 2, r.right - 2), r.top + r.height / 2)?.closest('.fv-tab') === t;
      }));
      assert.ok(free.length > 2 && free.every(Boolean), `tabs ${free}`);
      const at = await view.eval(() => {
        const r = document.querySelector('.fv-status-wide').getBoundingClientRect();
        return { x: r.left + 40, y: r.top + 10 };
      });
      await p.mouse.click(at.x, at.y);
      assert.equal(await status(view), '');
    });
  });

  test('S5b-5 Auto-fit and Clear filter close the cell menu; the next typing goes into the cell', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      for (const item of ['Auto-fit column width', 'Clear filter']) {
        await g.goto('C3');
        if (item === 'Clear filter') await filterKeep(view, ['yellow']);
        await p.keyboard.down('Shift');
        await p.keyboard.press('F10');
        await p.keyboard.up('Shift');
        await view.settle();
        await view.eval((l) => [...document.querySelectorAll('.fv-ctx .fv-menu-item')].find((e) => e.textContent.startsWith(l)).focus(), item);
        await p.keyboard.press('Enter');
        await view.settle();
        assert.equal(await hasMenu(view), false, item);
        assert.match(await g.focus(), /^fv-scroller/);
        await p.keyboard.type('5');
        await p.keyboard.press('Enter');
        await view.settle();
        assert.deepEqual(lastIntent(host), { kind: 'setCells', sheetId: 's1', cells: [[2, 2, '5']] }, item);
      }
    });
  });

  test('S5b-6 the grid says it is editable from the start', (h) =>
    h.use(toolHost(), {}, async (view) => {
      assert.equal(await view.eval(() => document.querySelector('.fv-scroller').getAttribute('aria-readonly')), 'false');
    }));

  test('S5b-7 Search all sheets: the status names the sheet and the value of the match', (h) =>
    h.use(toolHost(), {}, async (view) => {
      const p = view.page;
      await ctrlKey(p, 'f');
      await p.keyboard.type('third');
      await p.keyboard.down('Alt');
      await p.keyboard.press('KeyB');
      await p.keyboard.up('Alt');
      await sleep(300);
      await view.settle();
      await p.keyboard.press('Enter');
      await view.settle();
      assert.equal(await status(view), 'Third, A1: third');
    }));

  test('S5b-8 a filtered column keeps a mark on its header, a status text and a description, until the filter goes', (h) =>
    h.use(toolHost(), {}, async (view) => {
      const g = H.grid(view);
      await g.goto('C3');
      const marks = () => view.eval(() => ({
        cols: [...document.querySelectorAll('.fv-ch.fv-filtered')].filter((e) => e.offsetParent).map((e) => e.textContent),
        mark: [...document.querySelectorAll('.fv-ch.fv-filtered')].filter((e) => e.offsetParent).every((e) => getComputedStyle(e, '::after').content !== 'none'),
        text: document.querySelector('.fv-status-filter')?.textContent,
        desc: document.querySelector('#fv-grid-desc').textContent,
      }));
      await filterKeep(view, ['yellow']);
      await sleep(4300);
      assert.deepEqual(await marks(), { cols: ['C'], mark: true, text: 'Filtered: column C, 3 rows hidden', desc: 'Column C is filtered' });
      await g.goto('B3');
      await sleep(250);
      assert.equal((await marks()).desc, '');
      await g.clickTab('Second');
      assert.deepEqual((await marks()).cols.concat((await marks()).text), ['']);
      await g.clickTab('Data');
      assert.equal((await marks()).text, 'Filtered: column C, 3 rows hidden');
      await g.goto('C3');
      await filterKeep(view, ['red', 'yellow', 'brown']);
      await sleep(250);
      assert.deepEqual(await marks(), { cols: [], mark: true, text: '', desc: '' });
    }));

  test('S5b-9 filter list: the focus ring uses the theme colour; a value and its count do not mix on a right-to-left sheet', async (h) => {
    const host = toolHost();
    const receive = host.receive;
    host.receive = async (msg) =>
      msg.type === 'filter' ? [{ type: 'filterResult', reqId: msg.reqId, version: host.version, sheetId: msg.sheetId, values: ['-5', '3 kg (net)', 'Total:'].map((text) => ({ text, count: 1 })) }] : receive(msg);
    for (const theme of ['dark', 'hc', 'hcl']) {
      await h.use(host, { theme }, async (view) => {
        const g = H.grid(view);
        await g.clickTab('RTL');
        await g.goto('B2');
        await altDown(view.page);
        await view.settle();
        await view.page.keyboard.press('Tab');
        const got = await view.eval(() => {
          const probe = document.createElement('i');
          probe.style.color = `var(--vscode-${/high-contrast/.test(document.body.className) ? 'contrastActiveBorder' : 'focusBorder'})`;
          document.body.append(probe);
          const want = getComputedStyle(probe).color;
          probe.remove();
          const cs = getComputedStyle(document.activeElement);
          const lines = [...document.querySelectorAll('.fv-filter-item')].slice(1).map((label) => {
            const chars = [];
            const tw = document.createTreeWalker(label, NodeFilter.SHOW_TEXT);
            for (let n = tw.nextNode(); n; n = tw.nextNode()) {
              for (let i = 0; i < n.length; i++) {
                const r = document.createRange();
                r.setStart(n, i);
                r.setEnd(n, i + 1);
                const b = r.getBoundingClientRect();
                if (b.width) chars.push([b.left, n.data[i]]);
              }
            }
            return chars.sort((a, b) => a[0] - b[0]).map((x) => x[1]).join('').replace(/ /g, '');
          });
          return { ring: [cs.outlineStyle, cs.outlineWidth, cs.outlineColor === want], lines };
        });
        assert.deepEqual(got, { ring: ['solid', '2px', true], lines: ['(1)-5', '(1)3kg(net)', '(1)Total:'] }, theme);
      });
    }
  });

  test('S5b-10 small ones: Ctrl+PageDown stays out of dialogs; resize and tab colour say what was done; Ctrl+B on the toolbar; the size box on a right-to-left sheet', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      const pick = async (ref, item) => {
        await g.goto(ref);
        await p.keyboard.down('Shift');
        await p.keyboard.press('F10');
        await p.keyboard.up('Shift');
        await view.settle();
        await menuPick(view, item, '.fv-ctx');
      };
      await g.goto('B2');
      await altDown(p);
      await view.settle();
      await view.eval(() => (window.__fwd = []));
      await ctrlKey(p, 'PageDown');
      await view.settle();
      assert.deepEqual([await g.activeTab(), await view.eval(() => !!document.querySelector('.fv-filter')), await view.eval(() => window.__fwd.includes('Ctrl+PageDown'))], ['Data', true, false]);
      await p.keyboard.press('Escape');
      await pick('B2', 'Column width…');
      await p.keyboard.type('200');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.equal(await status(view), 'Column B: 200 px.');
      await pick('A2:A3', 'Row height…');
      await p.keyboard.type('30');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.equal(await status(view), '2 rows: 30 px.');
      await g.goto('A2');
      await view.eval(() => document.querySelector('.fv-toolbar button[aria-label="Bold"]').focus());
      await view.eval(() => (window.__fwd = []));
      await ctrlKey(p, 'b');
      await view.settle();
      assert.deepEqual(lastIntent(host), { kind: 'style', sheetId: 's1', ranges: [{ r0: 1, c0: 0, r1: 1, c1: 0 }], delta: { bold: false } });
      assert.ok(!(await view.eval(() => window.__fwd)).includes('Ctrl+b'));
      await sleep(800); // a contextmenu event right after Shift+F10 is the browser's echo of the key
      const t = await tabRect(view, 'Data');
      for (const [colour, text] of [['Red', 'Tab colour: Red.'], ['No colour', 'Tab colour removed.']]) {
        await p.mouse.click(t.x, t.y, { button: 'right' });
        await view.settle();
        await menuPick(view, 'Tab colour');
        await menuPick(view, colour);
        assert.equal(await status(view), text);
      }
      await g.clickTab('RTL');
      await pick('B2', 'Column width…');
      const at = await view.eval(() => {
        const r = document.querySelector('.fv-size').getBoundingClientRect();
        return { gap: Math.round(document.querySelector('.fv-scroller').getBoundingClientRect().right - r.right), dir: document.querySelector('.fv-size').dir };
      });
      assert.ok(at.gap > 0 && at.gap < 120 && at.dir === 'rtl', JSON.stringify(at));
      await p.keyboard.press('Escape');
    });
  });

  test('UI1 narrow panel: one row, what does not fit is in the More menu with its state, and it comes back in a wide panel', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.goto('B2');
      const all = (await toolbar(view)).buttons;
      assert.ok(!all.includes('More tools') && all.length === 21, all.join());
      for (const width of [900, 600, 420, 220, 1280]) {
        await p.setViewport({ width, height: 700 });
        await view.settle();
        const shown = (await toolbar(view)).buttons;
        const box = await view.eval(() => {
          const tb = document.querySelector('.fv-toolbar');
          return { h: tb.offsetHeight, over: tb.scrollWidth - tb.clientWidth, right: Math.max(...[...tb.querySelectorAll('button')].filter((b) => b.offsetParent).map((b) => b.getBoundingClientRect().right)) };
        });
        assert.ok(box.h <= 48 && box.over <= 0 && box.right <= width, `${width}: ${JSON.stringify(box)}`);
        if (width >= 900) {
          assert.deepEqual(shown, all, String(width));
          continue;
        }
        assert.ok(['Bold', 'Italic', 'Underline', 'More tools'].every((l) => shown.includes(l)), `${width}: ${shown}`);
        await tbClick(view, 'More tools');
        const more = await menuLabels(view);
        assert.deepEqual([...shown.filter((l) => l !== 'More tools'), ...more].sort(), [...all].sort(), `${width}: each tool is in one place`);
        await p.keyboard.press('Escape');
      }
      await p.setViewport({ width: 420, height: 700 });
      await view.settle();
      await tbClick(view, 'More tools');
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.fv-menu [role="menuitemcheckbox"][aria-checked="true"]')].map((e) => e.textContent)), ['Align bottom']);
      assert.equal(await view.eval(() => document.querySelector('.fv-menu .fv-menu-disabled').textContent), 'Unmerge cells');
      await menuPick(view, 'Align right');
      assert.deepEqual(lastIntent(host).delta, { hAlign: 'right' });
      // a tool with its own menu, from the keyboard: the menu opens at the More button, Escape goes back to it
      await p.setViewport({ width: 220, height: 700 });
      await view.settle();
      await view.eval(() => document.querySelector('.fv-tb-more').focus());
      await p.keyboard.press('ArrowDown');
      await menuPick(view, 'Fill colour');
      assert.ok((await menuLabels(view)).includes('No fill'));
      assert.equal(await view.eval(() => document.querySelector('.fv-tb-more').getAttribute('aria-expanded')), 'true');
      await p.keyboard.press('Escape');
      assert.equal(await view.eval(() => document.activeElement.getAttribute('aria-label')), 'More tools');
      // the More button goes away in a wide panel: the focus stays in the toolbar
      await p.setViewport({ width: 1280, height: 700 });
      await view.settle();
      assert.equal(await view.eval(() => document.activeElement.getAttribute('aria-label')), 'Bold');
      // a right-to-left sheet
      await g.clickTab('RTL');
      await p.setViewport({ width: 420, height: 700 });
      await view.settle();
      assert.ok(await view.eval(() => Math.min(...[...document.querySelectorAll('.fv-toolbar button')].filter((b) => b.offsetParent).map((b) => b.getBoundingClientRect().left))) >= 0);
    });
  });

  test('UI2 the toolbar shows the number format and the colours of the active cell; the colours are a grid for the arrow keys', (h) => {
    const host = toolHost({ kinds: P4_KINDS });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.goto('B2');
      const label = () => view.eval(() => document.querySelector('.fv-toolbar button[aria-label="Number format"]').textContent);
      const ink = (l) => view.eval((l) => document.querySelector(`.fv-toolbar button[aria-label="${l}"]`).style.getPropertyValue('--fv-tb-ink'), l);
      assert.equal(await label(), 'General');
      assert.equal(await ink('Fill colour'), '');
      const styles = [{}, { numFmt: '#,##0.00 [$€-407]', fill: '#FF0000', font: { color: '#0070C0' } }, { numFmt: 'yyyy-mm-dd' }, { numFmt: '[h]:mm' }, { numFmt: '0.0%' }, { numFmt: '#,##0' }];
      for (const [s, name] of [[1, 'Currency'], [2, 'ISO date'], [3, 'Time'], [4, 'Percentage'], [5, 'Whole number']]) {
        await view.push({ type: 'patch', version: ++host.version, styles: styles.map((st, i) => [100 + i, st]), patches: [{ sheetId: 's1', start: 1, end: 2, rows: [{ r: 1, cells: [{ c: 1, t: 'n', v: 5, w: '5', s: 100 + s }] }] }] });
        await view.settle();
        assert.equal(await label(), name, styles[s].numFmt);
        if (s === 1) assert.deepEqual([await ink('Fill colour'), await ink('Font colour')], ['#FF0000', '#0070C0']);
      }
      await tbClick(view, 'Fill colour');
      const at = () => view.eval(() => document.activeElement.getAttribute('aria-label'));
      const walk = [];
      for (const k of ['ArrowDown', 'ArrowRight', 'ArrowDown', 'ArrowLeft', 'ArrowUp', 'ArrowUp', 'ArrowUp']) {
        await p.keyboard.press(k);
        walk.push(await at());
      }
      assert.deepEqual(walk, ['White', 'Light red', 'Soft red', 'Light gray', 'White', 'No fill', 'Deep purple']);
    });
  });

  test('UI3 copy: a dashed border around the copied cells until Escape, an edit or another sheet; the Find button opens and closes Find', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      const marks = () => view.eval(() => [...document.querySelectorAll('.fv-sel-copy')].filter((e) => e.offsetParent).length);
      const copy = async () => {
        await g.goto('B2:C3');
        await ctrlKey(p, 'c');
        await view.settle();
      };
      await copy();
      assert.equal(await marks(), 1);
      await p.keyboard.press('ArrowDown');
      await view.settle();
      assert.equal(await marks(), 1, 'the border stays when the selection moves');
      await p.keyboard.press('Escape');
      await view.settle();
      assert.equal(await marks(), 0, 'Escape');
      await copy();
      await g.clickTab('Second');
      assert.equal(await marks(), 0, 'another sheet');
      await g.clickTab('Data');
      assert.equal(await marks(), 1);
      await tbClick(view, 'Bold');
      assert.equal(await marks(), 0, 'an edit');
      const open = () => view.eval(() => !!document.querySelector('.fv-find:not([hidden])'));
      const expanded = () => view.eval(() => document.querySelector('.fv-find-open').getAttribute('aria-expanded'));
      assert.equal(await expanded(), 'false');
      await p.click('.fv-find-open');
      assert.equal(await open(), true);
      assert.equal(await expanded(), 'true');
      assert.equal(await view.eval(() => document.activeElement.getAttribute('aria-label')), 'Find');
      await p.click('.fv-find-open');
      assert.equal(await open(), false);
      assert.equal(await expanded(), 'false');
      assert.match(await g.focus(), /^fv-scroller/);
    });
  });

  test('UI4 the sheet tabs keep their place when another sheet opens; the tab menu opens above the tabs', (h) =>
    h.use(toolHost(), {}, async (view) => {
      const g = H.grid(view);
      await g.ready();
      const lefts = () => view.eval(() => [...document.querySelectorAll('.fv-tab')].map((t) => Math.round(t.getBoundingClientRect().left * 10)));
      const before = await lefts();
      await g.clickTab('Second');
      assert.deepEqual(await lefts(), before);
      const t = await tabRect(view, 'Second');
      await view.page.mouse.click(t.x, t.y, { button: 'right' });
      const y = await view.eval(() => [document.querySelector('.fv-tab-menu').getBoundingClientRect().bottom, document.querySelector('.fv-tabbar').getBoundingClientRect().top]);
      assert.ok(y[0] <= y[1], y.join());
    }));

  test('UI5 a panel of 500 to 640 px uses its toolbar: the horizontal alignment stays, the vertical alignment and Wrap text go first', (h) =>
    h.use(toolHost(), {}, async (view) => {
      await H.grid(view).ready();
      for (const width of [640, 560, 500]) {
        await view.page.setViewport({ width, height: 700 });
        await view.settle();
        const shown = (await toolbar(view)).buttons;
        assert.ok(['Align left', 'Center', 'Align right', 'Number format', 'Borders'].every((l) => shown.includes(l)), `${width}: ${shown}`);
      }
      assert.ok(!(await toolbar(view)).buttons.includes('Wrap text'));
    }));

  test('UI6 colour and number format menus start at the choice of the cell; a format that is not a preset has its own checked line; the arrow key opens a menu in the More menu', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const p = view.page;
      await H.grid(view).goto('B2');
      const push = async (st) => {
        await view.push({ type: 'patch', version: ++host.version, styles: [[200 + host.version, st]], patches: [{ sheetId: 's1', start: 1, end: 2, rows: [{ r: 1, cells: [{ c: 1, t: 'n', v: 5, w: '5', s: 200 + host.version }] }] }] });
        await view.settle();
      };
      const at = () => view.eval(() => [document.activeElement.getAttribute('aria-label') ?? document.activeElement.textContent, document.activeElement.getAttribute('aria-checked')]);
      await push({ font: { color: '#FFFFFF' }, numFmt: '0%' });
      await tbClick(view, 'Font colour');
      assert.deepEqual(await at(), ['White', 'true']);
      await p.keyboard.press('Escape');
      await tbClick(view, 'Number format');
      assert.deepEqual(await at(), ['Percentage500%', 'true']);
      assert.ok(!(await menuLabels(view)).includes('Custom'));
      await p.keyboard.press('Escape');
      const code = '#,##0.00;[Red]-#,##0.00';
      await push({ numFmt: code });
      await tbClick(view, 'Number format');
      assert.deepEqual(await at(), [`Custom${code}`, 'true']);
      assert.equal(await view.eval(() => document.querySelectorAll('.fv-menu [aria-checked="true"]').length), 1);
      const sent = host.edits.length;
      await p.keyboard.press('Enter');
      await view.settle();
      assert.equal(host.edits.length, sent, 'the custom line changes nothing');

      for (const [tab, key, other] of [['Data', 'ArrowRight', 'ArrowLeft'], ['RTL', 'ArrowLeft', 'ArrowRight']]) {
        await H.grid(view).clickTab(tab);
        await p.setViewport({ width: 220, height: 700 });
        await view.settle();
        await tbClick(view, 'More tools');
        await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].find((e) => e.textContent === 'Fill colour').focus());
        await p.keyboard.press(other);
        assert.ok((await menuLabels(view)).includes('Fill colour'), `${tab}: ${other} does nothing`);
        await p.keyboard.press(key);
        assert.ok((await menuLabels(view)).includes('No fill'), `${tab}: ${key}`);
        await p.keyboard.press('Escape');
      }
    });
  });

  test('UI7 220 px: the cell menu is inside the panel; the status bar shows whole words', (h) =>
    h.use(toolHost(), { width: 220 }, async (view) => {
      const p = view.page;
      const g = H.grid(view);
      await g.goto('B2:C3');
      await ctrlKey(p, 'c');
      await view.settle();
      const cut = () => view.eval(() => [...document.querySelectorAll('.fv-statusbar > .fv-status-item')].filter((e) => e.offsetWidth && e.scrollWidth > e.clientWidth + 1).map((e) => `${e.textContent}: ${e.clientWidth} of ${e.scrollWidth}`));
      assert.deepEqual(await cut(), []);
      const at = await g.cellXY(1, 1);
      await p.mouse.click(at.x, at.y, { button: 'right' });
      const box = await view.eval(() => { const r = document.querySelector('.fv-ctx').getBoundingClientRect(); return [r.left, r.right, document.querySelector('.fv-ctx').scrollWidth - document.querySelector('.fv-ctx').clientWidth]; });
      assert.ok(box[0] >= 0 && box[1] <= 220 && box[2] <= 0, box.join());
    }));

  test('UI8 a csv has no sheet tab bar (it has one sheet); F6 goes from the grid to the status bar', (h) =>
    h.use(H.csvHost('a.csv', 'a,b\n1,2\n'), { width: 220 }, async (view) => {
      const p = view.page;
      await H.grid(view).ready();
      const r = await view.eval(() => ({ tabs: document.querySelector('.fv-tabbar').offsetHeight, delim: document.querySelector('.fv-status-delim').offsetWidth }));
      assert.deepEqual(r, { tabs: 0, delim: 0 });
      await p.focus('.fv-scroller');
      await p.keyboard.press('F6');
      assert.ok(await view.eval(() => !!document.activeElement.closest('.fv-statusbar')));
      await p.keyboard.down('Shift');
      await p.keyboard.press('F6');
      await p.keyboard.up('Shift');
      assert.match(await H.grid(view).focus(), /^fv-scroller/);
    }));

  test('UI9 borders around a range are one outline edit; whole columns cannot have one', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('B2:C3');
      await tbClick(view, 'Borders');
      await menuPick(view, 'Thick outside borders');
      const line = { style: 'medium' };
      assert.deepEqual(lastIntent(host), { kind: 'style', sheetId: 's1', ranges: [{ r0: 1, c0: 1, r1: 2, c1: 2 }], delta: { border: { top: line, bottom: line, left: line, right: line } }, outline: true });
      const col = await hdrRect(view, 'col', 'B');
      await view.page.mouse.click(col.cx, col.cy);
      await tbClick(view, 'Borders');
      const off = await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].filter((e) => e.disabled || e.getAttribute('aria-disabled') === 'true').map((e) => e.querySelector('.fv-menu-label').textContent));
      assert.deepEqual(off, ['Outside borders', 'Thick outside borders']);
    });
  });

  test('UI10 the colour menu names the colour under the focus and has the colours of the file; number formats show the value of the cell', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      await H.grid(view).goto('B2');
      await view.push({ type: 'patch', version: ++host.version, styles: [[300, { fill: '#123456' }]], patches: [{ sheetId: 's1', start: 1, end: 2, rows: [{ r: 1, cells: [{ c: 1, t: 'n', v: -1234.5, w: '-1234.5', s: 300 }] }] }] });
      await view.settle();
      await tbClick(view, 'Fill colour');
      const r = await view.eval(() => ({
        at: document.activeElement.getAttribute('aria-label'),
        name: document.querySelector('.fv-swatch-name').textContent,
        rows: [...document.querySelectorAll('.fv-swatch-grid')].map((e) => e.childElementCount),
      }));
      assert.deepEqual([r.at, r.name, r.rows.at(-1)], ['#123456', '#123456', 1]);
      assert.ok(r.rows.includes(40), r.rows.join());
      await view.page.keyboard.press('Escape');
      await tbClick(view, 'Number format');
      const hints = await view.eval(() => Object.fromEntries([...document.querySelectorAll('.fv-menu-item')].map((e) => [...e.querySelectorAll('.fv-menu-label, .fv-menu-hint')].map((x) => x.textContent))));
      assert.deepEqual([hints.General, hints.Thousands, hints['Whole number'], hints.Percentage, hints.Currency], ['-1234.5', '-1,234.50', '-1,235', '-123450%', '-$1,234.50']);
    });
  });

  test('UI11 Sort and filter: sorts by the column of the active cell; the filter chip in the status bar shows all rows again', (h) => {
    const host = toolHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('C3');
      await tbClick(view, 'Sort and filter');
      assert.deepEqual(await menuLabels(view), ['Sort A to Z', 'Sort Z to A', 'Filter…']);
      await menuPick(view, 'Sort Z to A');
      const { range, ...sort } = lastIntent(host);
      assert.deepEqual(sort, { kind: 'sort', sheetId: 's1', key: 2, desc: true, header: true });
      assert.deepEqual([range.r0, range.c0], [0, 0]);
      await filterKeep(view, ['red']);
      const chip = () => view.eval(() => { const e = document.querySelector('.fv-status-filter'); return e.hidden ? null : e.textContent; });
      assert.match(await chip(), /^Filtered: column C, 2 rows hidden$/);
      await view.page.setViewport({ width: 420, height: 700 });
      await view.settle();
      const cut = await view.eval(() => [...document.querySelectorAll('.fv-status-item:not(.fv-sr-only), .fv-status-filter-text')].filter((e) => e.offsetWidth && e.scrollWidth > e.clientWidth + 1).map((e) => e.textContent));
      assert.deepEqual(cut, [], 'a narrow panel shows whole words');
      await view.page.setViewport({ width: 1280, height: 800 });
      await view.settle();
      await tbClick(view, 'Sort and filter (column C is filtered)');
      assert.ok((await menuLabels(view)).includes('Clear filter'));
      await view.page.keyboard.press('Escape');
      await view.page.click('.fv-status-filter');
      await view.settle();
      assert.equal(await chip(), null);
      assert.equal(host.filters.at(-1).keep, null);
      assert.match(await g.focus(), /^fv-scroller/);
    });
  });

  test('UI12 the filter dialog searches a long list: count, arrow keys, Enter shows only what was found', (h) => {
    const host = toolHost();
    const receive = host.receive;
    host.receive = async (msg) => {
      if (msg.type === 'filter' && msg.keep === undefined && msg.drop === undefined) return [{ type: 'filterResult', reqId: msg.reqId, version: host.version, sheetId: msg.sheetId, values: Array.from({ length: 30 }, (_, i) => ({ text: `City ${i + 1}`, count: 1 })) }];
      return receive(msg);
    };
    return h.use(host, {}, async (view) => {
      const p = view.page;
      await H.grid(view).goto('B2');
      await altDown(p);
      await view.settle();
      const got = () => view.eval(() => ({
        focus: document.activeElement.getAttribute('aria-label') ?? document.activeElement.dataset.value,
        count: document.querySelector('.fv-filter-count').textContent.trim(),
        rows: [...document.querySelectorAll('.fv-filter-item input')].filter((e) => e.offsetParent && e.dataset.value).map((e) => e.dataset.value),
      }));
      assert.deepEqual([(await got()).focus, (await got()).count], ['Search the values', '30 of 30']);
      await p.keyboard.type('nothing');
      assert.deepEqual((await got()).rows, []);
      await p.keyboard.down('Control');
      await p.keyboard.press('a');
      await p.keyboard.up('Control');
      await p.keyboard.type('CITY 3');
      assert.deepEqual([(await got()).rows, (await got()).count], [['City 3', 'City 30'], '2 of 2']);
      for (const k of ['ArrowDown', 'ArrowDown', 'ArrowDown']) await p.keyboard.press(k);
      assert.equal((await got()).focus, 'City 30');
      await p.keyboard.press('Space');
      assert.equal((await got()).count, '1 of 2');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual(host.filters.at(-1).keep, ['City 3']);
      // the user's own ticks come back when the search is cleared, not those at open time
      const applied = host.filters.length;
      await altDown(p);
      await view.settle();
      await view.eval(() => {
        const boxes = [...document.querySelectorAll('.fv-filter-item input')];
        boxes[0].click();
        if (boxes[0].checked) boxes[0].click();
        for (const v of ['City 7', 'City 9']) boxes.find((b) => b.dataset.value === v).click();
      });
      assert.equal((await got()).count, '2 of 30');
      await p.focus('.fv-filter-search');
      await p.keyboard.type('city 1');
      assert.equal((await got()).count, '11 of 11');
      for (let i = 0; i < 6; i++) await p.keyboard.press('Backspace');
      assert.equal((await got()).count, '2 of 30');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual(host.filters.slice(applied).at(-1).keep, ['City 7', 'City 9']);
    });
  });

  test('UI13 White page: only for a workbook in a dark theme; the page is white, the choice goes to the host', async (h) => {
    const shown = (view) => view.eval(() => !document.querySelector('.fv-page-btn').hidden);
    for (const theme of ['light', 'hc', 'hcl']) {
      await h.use(toolHost(), { theme }, async (view) => {
        await H.grid(view).ready();
        assert.equal(await shown(view), false, theme);
      });
    }
    await h.use(H.csvHost('a.csv', 'a,b\n1,2\n'), { theme: 'dark' }, async (view) => {
      await H.grid(view).ready();
      assert.equal(await shown(view), false, 'csv');
    });
    const host = toolHost();
    const receive = host.receive;
    const sent = [];
    host.receive = async (msg) => {
      if (msg.type === 'setWhitePage') return sent.push(msg.on), [];
      const out = await receive(msg);
      return msg.type === 'ready' && sent.at(-1) ? out.map((m) => ({ ...m, whitePage: true })) : out;
    };
    const page = (view) => view.eval(() => [getComputedStyle(document.querySelector('.fv-grid-host, .fv-scroller')).backgroundColor, document.querySelector('.fv-page-btn').getAttribute('aria-pressed'), !!document.querySelector('.fv-white-page')]);
    await h.use(host, { theme: 'dark' }, async (view) => {
      await H.grid(view).ready();
      assert.equal(await shown(view), true);
      assert.deepEqual((await page(view)).slice(1), ['false', false]);
      await view.page.click('.fv-page-btn');
      await view.settle();
      assert.deepEqual((await page(view)).slice(1), ['true', true]);
      assert.deepEqual(sent, [true]);
    });
    await h.use(host, { theme: 'dark' }, async (view) => {
      await H.grid(view).ready();
      assert.deepEqual((await page(view)).slice(1), ['true', true], 'the next workbook');
    });
  });

  test('UI14 an empty file says what to do until something is typed; a click on a sum copies it', async (h) => {
    const inner = H.csvHost('empty.csv', '');
    const typed = {
      ...inner,
      receive: async (msg) => {
        if (msg.type === 'edit') return [{ type: 'editResult', editId: msg.editId, accepted: true, version: 2 }];
        return (await inner.receive(msg)).map((m) => {
          if (m.type === 'init') return { ...m, readOnly: false, version: 1, editState: { editable: true, kinds: ['setCells', 'clear'] }, meta: { ...m.meta, sheets: m.meta.sheets.map((sh) => ({ ...sh, id: 'csv' })) } };
          return m.type === 'rows' ? { ...m, version: 1, sheetId: 'csv' } : m;
        });
      },
    };
    await h.use(typed, {}, async (view) => {
      const g = H.grid(view);
      const hint = () => view.eval(() => { const e = document.querySelector('.fv-empty-hint'); return e.hidden ? null : e.textContent; });
      await g.ready();
      assert.match(await hint(), /^This file is empty.*paste a table/);
      await g.goto('A1');
      await view.page.keyboard.type('x');
      await view.settle();
      assert.equal(await hint(), null);
    });
    await h.use(H.csvHost('n.csv', 'a,b\n1,2\n30,4\n'), {}, async (view) => {
      await H.grid(view).goto('A2:A3');
      await view.eval(() => { navigator.clipboard.writeText = async (t) => void (window.__copied = t); });
      for (let i = 0; i < 50 && !(await view.eval(() => document.querySelector('.fv-stat'))); i++) await sleep(20);
      await view.eval(() => [...document.querySelectorAll('.fv-stat')].find((e) => e.textContent.startsWith('Sum')).click());
      await view.settle();
      assert.equal(await view.eval(() => window.__copied), '31');
      assert.equal(await status(view), 'Copied 31 (sum)');
    });
  });

  test('UI15 the cell menu starts with Copy and Paste; Paste reads the clipboard and keeps the text cells of Excel, or names the key', (h) => {
    const host = toolHost();
    return h.use(host, { ignoreErrors: /Clipboard read failed/ }, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      const paste = async () => {
        const at = await g.cellXY(5, 0);
        await p.mouse.click(at.x, at.y, { button: 'right' });
        assert.deepEqual((await menuLabels(view)).slice(0, 2), ['Copy', 'Paste']);
        await menuPick(view, 'Paste');
        await sleep(50);
        await view.settle();
      };
      await g.ready();
      await view.eval(() => {
        const html = '<html><head><style>.t{mso-number-format:"\\@";}</style></head><body><table><tr><td class=t>007</td><td>5</td></tr></table></body></html>';
        navigator.clipboard.read = async (o) => {
          window.__raw = o?.unsanitized;
          return [new ClipboardItem({ 'text/plain': new Blob(['007\t5'], { type: 'text/plain' }), 'text/html': new Blob([html], { type: 'text/html' }) })];
        };
      });
      await paste();
      assert.deepEqual(await view.eval(() => window.__raw), ['text/html']);
      assert.equal(lastIntent(host).kind, 'setCells');
      assert.deepEqual(lastIntent(host).cells.map(([r, c]) => [r, c]), [[5, 0], [5, 1]]);
      assert.match(JSON.stringify(lastIntent(host).cells[0][2]), /007/);
      const sent = host.edits.length;
      // The clipboard answers after another cell was selected: nothing is overwritten there.
      await view.eval(() => {
        const { read } = navigator.clipboard;
        navigator.clipboard.read = (o) => new Promise((resolve) => (window.__answer = () => resolve(read(o))));
      });
      await paste();
      await g.clickCell(8, 1);
      await view.eval(() => window.__answer());
      await sleep(50);
      await view.settle();
      assert.equal(host.edits.length, sent);
      assert.match(await status(view), /^Press (Ctrl|Cmd)\+V to paste\.$/);
      await view.eval(() => { navigator.clipboard.read = async () => { throw new Error('NotAllowed'); }; });
      await paste();
      assert.equal(host.edits.length, sent);
      assert.match(await status(view), /^Press (Ctrl|Cmd)\+V to paste\.$/);
    });
  });

  test('UI16 All sheets lists the sheets when the tabs do not fit; Find marks every match in the grid', (h) =>
    h.use(toolHost(), {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.ready();
      const list = () => view.eval(() => !!document.querySelector('.fv-tab-list').offsetParent);
      assert.equal(await list(), false);
      await ctrlKey(p, 'f');
      await p.keyboard.type('red');
      const marks = () => view.eval(() => [...document.querySelectorAll('.fv-found')].filter((e) => e.offsetParent).length);
      for (let i = 0; i < 100 && (await marks()) !== 2; i++) await sleep(20);
      assert.equal(await marks(), 2);
      await p.keyboard.press('Escape');
      await view.settle();
      assert.equal(await marks(), 0);
      await p.setViewport({ width: 260, height: 700 });
      await view.settle();
      assert.equal(await list(), true);
      await p.click('.fv-tab-list');
      assert.deepEqual(await menuLabels(view), ['Data', 'Second', 'Third', 'Frozen', 'RTL']);
      await menuPick(view, 'Frozen');
      assert.equal(await view.eval(() => document.querySelector('.fv-tab[aria-selected="true"]').textContent), 'Frozen');
    }));

  test('UI17 a long title in a frozen first column goes on over the frozen line', async (h) => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S', { views: [{ state: 'frozen', xSplit: 1, ySplit: 1 }] });
    ws.getCell('A1').value = 'A long title that needs the room of several columns';
    ws.getCell('B2').value = 1;
    await h.use(await H.sheetHost('t.xlsx', async () => Buffer.from(await wb.xlsx.writeBuffer())), {}, async (view) => {
      await H.grid(view).ready();
      const drawn = await view.eval(() => [...document.querySelectorAll('.fv-c')].filter((e) => e.textContent.startsWith('A long title') && e.offsetParent).length);
      assert.equal(drawn, 2, 'in the frozen part and in the part beside it');
    });
  });

  test('UI18 a sheet with only a chart or only a note does not say that it is empty', async (h) => {
    const file = async (note) => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('S');
      if (note) ws.getCell('A1').note = 'Remember this';
      const bytes = Buffer.from(await wb.xlsx.writeBuffer());
      return H.sheetHost(note ? 'note.xlsx' : 'empty.xlsx', async () => bytes);
    };
    const look = (view) => view.eval(() => [!document.querySelector('.fv-empty-hint').hidden, document.querySelector('.fv-status-dims').textContent === 'Empty']);
    const banner = async (host, text) => ({ ...host, receive: async (msg) => (await host.receive(msg)).map((m) => (m.type === 'init' ? { ...m, banner: text } : m)) });
    const charts = 'This workbook contains content that FileStudio does not display: Charts.';
    for (const [name, host, want] of [['empty', await file(false), true], ['note', await file(true), false], ['chart', await banner(await file(false), charts), false]]) {
      await h.use(host, {}, async (view) => {
        await H.grid(view).goto('A1');
        await sleep(200);
        assert.deepEqual(await look(view), [want, want], name);
      });
    }
  });

  test('UI19 the results keep their room in a narrow panel, whole or not at all; the filter button keeps the number of rows', async (h) => {
    for (const theme of ['light', 'dark']) {
      await h.use(toolHost(), { theme, width: 420, height: 640 }, async (view) => {
        const g = H.grid(view);
        await g.goto('B2:B5');
        for (let i = 0; i < 50 && !(await view.eval(() => document.querySelector('.fv-stat'))); i++) await sleep(20);
        const seen = () =>
          view.eval(() => {
            const bar = document.querySelector('.fv-statusbar').getBoundingClientRect();
            const box = document.querySelector('.fv-status-stats').getBoundingClientRect();
            const all = [...document.querySelectorAll('.fv-stat')].map((e) => [e.textContent, e.getBoundingClientRect()]).filter(([, r]) => r.width && r.top < bar.bottom && r.left < box.right);
            return { stats: all.map(([t]) => t.split(/[: ]/)[0]), cut: all.filter(([, r]) => r.right > box.right + 1).map(([t]) => t) };
          });
        const at420 = await seen();
        assert.deepEqual([at420.stats.slice(0, 2), at420.cut], [['Count', 'Sum'], []], theme);
        for (const width of [360, 300, 260, 220]) {
          await view.page.setViewport({ width, height: 640 });
          await view.settle();
          const at = await seen();
          assert.deepEqual([at.stats[0], at.cut], ['Count', []], `${theme} ${width}`);
        }
        await g.goto('C3');
        await filterKeep(view, ['red']);
        const chip = await view.eval(() => {
          const e = document.querySelector('.fv-status-filter');
          const t = e.querySelector('.fv-status-filter-text');
          return [t.innerText.trim(), t.scrollWidth <= t.clientWidth, e.getAttribute('aria-label'), document.querySelector('.fv-statusbar').scrollWidth <= document.querySelector('.fv-statusbar').clientWidth];
        });
        assert.deepEqual(chip, ['2', true, 'Filtered: column C, 2 rows hidden', true], theme);
        await g.goto('B2:B5');
        await sleep(400);
        assert.deepEqual((await seen()).cut, [], `${theme}: with a filter`);
      });
    }
  });

  test('UI20 the number format menu shows the date of the cell in the date rows, in both date systems', async (h) => {
    for (const date1904 of [false, true]) {
      const host = toolHost();
      const receive = host.receive;
      host.receive = async (msg) => (await receive(msg)).map((m) => (m.type === 'init' ? { ...m, meta: { ...m.meta, date1904 } } : m));
      await h.use(host, {}, async (view) => {
        await H.grid(view).goto('B2');
        const v = 46026.5625 - (date1904 ? 1462 : 0);
        await view.push({ type: 'patch', version: ++host.version, styles: [[300, { numFmt: 'yyyy-mm-dd' }]], patches: [{ sheetId: 's1', start: 1, end: 2, rows: [{ r: 1, cells: [{ c: 1, t: 'd', v, w: '2026-01-04', s: 300 }] }] }] });
        await view.settle();
        await tbClick(view, 'Number format');
        const r = await view.eval(() => ({
          hints: Object.fromEntries([...document.querySelectorAll('.fv-menu-item')].map((e) => [...e.querySelectorAll('.fv-menu-label, .fv-menu-hint')].map((x) => x.textContent))),
          on: document.querySelector('.fv-menu-item[aria-checked="true"] .fv-menu-label').textContent,
        }));
        assert.deepEqual([r.on, r.hints['ISO date'], r.hints.Date, r.hints.Time], ['ISO date', '2026-01-04', '1/4/2026', '1:30:00 PM'], String(date1904));
      });
    }
  });

  test('UI21 a search in a cut filter list does not say that a value is not there; Paste without text says so', (h) => {
    const host = toolHost();
    const receive = host.receive;
    host.receive = async (msg) => {
      if (msg.type === 'filter' && msg.keep === undefined && msg.drop === undefined) return [{ type: 'filterResult', reqId: msg.reqId, version: host.version, sheetId: msg.sheetId, truncated: true, values: Array.from({ length: 1200 }, (_, i) => ({ text: `A-${i}`, count: 1 })) }];
      return receive(msg);
    };
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      const note = () => view.eval(() => document.querySelector('.fv-filter-note').textContent);
      await g.goto('B2');
      await altDown(p);
      await view.settle();
      await p.keyboard.type('A-1300');
      assert.equal(await note(), 'Not in the first 1,200 values. Only these are listed.');
      await p.keyboard.press('Backspace');
      assert.equal(await note(), 'Only the first values are listed.');
      await p.keyboard.press('Escape');
      await view.eval(() => { navigator.clipboard.read = async () => [new ClipboardItem({ 'image/png': new Blob([new Uint8Array(4)], { type: 'image/png' }) })]; });
      const at = await g.cellXY(5, 0);
      await p.mouse.click(at.x, at.y, { button: 'right' });
      await menuPick(view, 'Paste');
      await sleep(50);
      await view.settle();
      assert.equal(await status(view), 'There is no text or table to paste.');
      assert.equal(host.edits.length, 0);
    });
  });

  test('UI22 F6 goes to the first control of the status bar: filter, results, White page, zoom; the Sort and filter button shows the filter', (h) => {
    const host = toolHost();
    return h.use(host, { theme: 'dark' }, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      const toBar = async () => {
        await view.eval(() => document.querySelector('.fv-scroller').focus());
        await p.keyboard.press('F6');
        await p.keyboard.press('F6');
        return view.eval(() => document.activeElement.getAttribute('aria-label') ?? document.activeElement.textContent);
      };
      const tool = () => view.eval(() => { const b = [...document.querySelectorAll('.fv-tb-btn')].at(-1); return [b.getAttribute('aria-label'), b.title, getComputedStyle(b.querySelector('path')).fill !== 'none']; });
      await g.goto('C3');
      assert.equal(await toBar(), 'White page');
      assert.deepEqual(await tool(), ['Sort and filter', 'Sort and filter', false]);
      await g.goto('B2:B5');
      for (let i = 0; i < 50 && !(await view.eval(() => document.querySelector('.fv-stat'))); i++) await sleep(20);
      assert.match(await toBar(), /^Count/);
      await g.goto('C3');
      await filterKeep(view, ['red']);
      assert.match(await toBar(), /^Filtered: column C/);
      assert.deepEqual(await tool(), ['Sort and filter (column C is filtered)', 'Sort and filter (column C is filtered)', true]);
      await p.setViewport({ width: 300, height: 700 });
      await view.settle();
      await p.click('.fv-tb-more');
      assert.ok((await menuLabels(view)).includes('Sort and filter (column C is filtered)'));
      await p.keyboard.press('Escape');
      await p.setViewport({ width: 1280, height: 800 });
      await view.settle();
      await p.click('.fv-status-filter');
      await view.settle();
      assert.deepEqual(await tool(), ['Sort and filter', 'Sort and filter', false]);
    });
  });

  test('UI23 All sheets: typing finds a sheet, and the list has the tab colours', async (h) => {
    const wb = new ExcelJS.Workbook();
    for (const n of ['Overview', 'January', 'March', 'May', 'Archive 2024', 'Archive 2025']) wb.addWorksheet(n, n === 'March' ? { properties: { tabColor: { argb: 'FF00B050' } } } : {});
    const bytes = Buffer.from(await wb.xlsx.writeBuffer());
    await h.use(H.sheetHost('list.xlsx', async () => bytes), { width: 260, height: 640 }, async (view) => {
      const p = view.page;
      await H.grid(view).goto('A1');
      await p.click('.fv-tab-list');
      const at = () => view.eval(() => document.activeElement.querySelector('.fv-menu-label')?.textContent);
      await p.keyboard.type('Mar');
      assert.equal(await at(), 'March');
      await sleep(800);
      await p.keyboard.type('m');
      assert.equal(await at(), 'May');
      await p.keyboard.type('m');
      assert.equal(await at(), 'March', 'the same letter again goes to the next one');
      await sleep(800);
      await p.keyboard.type('archive 2025');
      assert.equal(await at(), 'Archive 2025');
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.fv-menu-dot')].map((e) => e.style.backgroundColor)), ['', '', 'rgb(0, 176, 80)', '', '', '']);
      await sleep(800);
      await p.keyboard.press('Space');
      await view.settle();
      assert.equal(await view.eval(() => document.querySelector('.fv-tab[aria-selected="true"]').textContent), 'Archive 2025');
    });
  });
});

async function altDown(p) {
  await p.keyboard.down('Alt');
  await p.keyboard.press('ArrowDown');
  await p.keyboard.up('Alt');
}

/** Filters the active cell's column (Alt+Down) to keep only the values `keep`. */
async function filterKeep(view, keep) {
  await altDown(view.page);
  await view.settle();
  await view.eval((keep) => {
    for (const input of document.querySelectorAll('.fv-filter input[data-value]')) if (input.checked !== keep.includes(input.dataset.value)) input.click();
  }, keep);
  await view.eval(() => [...document.querySelectorAll('.fv-filter button')].find((b) => b.textContent === 'OK').click());
  await view.settle();
  await H.grid(view).ready();
}
