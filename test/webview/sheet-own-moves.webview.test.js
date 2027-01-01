// p18-s4a fix round 1 (webview): the user goes on working while a structural edit of this panel is on its way. The host
// here changes a real workbook model (planEdit / applyEdit) and answers like SheetEditorProvider: editResult, then
// `invalidate {meta, version, editId}` to the sender. `host.hold()` keeps the answers back until `host.release()`.
// Also: focus after a tab rename, hiding the active sheet, refusal texts (where, how long, narrow panel).
'use strict';
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const H = require('./harness');

const KINDS = [
  'setCells', 'clear', 'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'style', 'merge', 'unmerge',
  'resize', 'sheetAdd', 'sheetRename', 'sheetDelete', 'sheetDuplicate', 'sheetMove', 'sheetHide', 'tabColor', 'fill', 'formatPaint', 'autoSum', 'freeze', 'hideLines', 'link', 'name',
];
const MOVES = new Set(['insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'sheetAdd', 'sheetRename', 'sheetDelete', 'sheetDuplicate', 'sheetMove', 'name']);

let bytes;
async function book(names = []) {
  const wb = new ExcelJS.Workbook();
  const d = wb.addWorksheet('Data');
  for (let r = 1; r <= 8; r++) for (let c = 1; c <= 3; c++) d.getCell(r, c).value = `r${r}c${c}`;
  wb.addWorksheet('Two').getCell('A1').value = 'two';
  wb.addWorksheet('Three').getCell('A1').value = 'three';
  for (const [k, name] of names.entries()) wb.definedNames.add(`Data!$A$${k + 1}`, name);
  return Buffer.from(await wb.xlsx.writeBuffer());
}

function modelHost(names) {
  const S = H.renderer('sheet');
  let model;
  let gate = null;
  const host = {
    kind: 'sheet',
    fileName: 'moves.xlsx',
    log: [],
    edits: [],
    version: 1,
    hold() {
      let open;
      gate = { wait: new Promise((r) => (open = r)), open };
    },
    release() {
      gate?.open();
      gate = null;
    },
    text: (id, r, c) => {
      const st = model.cellState(id, r, c);
      return st?.formula !== undefined ? `=${st.formula}` : st?.value?.v ?? '';
    },
    names: () => model.getMeta().sheets.map((s) => s.name),
    rowCount: () => model.getMeta().sheets[0].rowCount,
    async receive(msg) {
      if (msg.type === 'log') return host.log.push(msg), [];
      if (msg.type === 'ready') {
        model = S.workbookToModel(await S.loadWorkbook(new Uint8Array(names ? await book(names) : (bytes ||= await book()))));
        model.structureFacts = { lossy: [], positionContent: new Map(), filterColumns: new Map([['s1', []], ['s2', []], ['s3', []]]) };
        return [{ type: 'init', kind: 'sheet', fileName: host.fileName, meta: model.getMeta(), readOnly: false, version: host.version, editState: { editable: true, kinds: KINDS } }];
      }
      if (msg.type === 'getRows') {
        const index = msg.sheetId ? model.sheetIndexOf(msg.sheetId) : msg.sheet;
        const { rows, styles } = model.getRows(index, msg.start, msg.end, msg.c0, msg.c1);
        return [{ type: 'rows', reqId: msg.reqId, sheet: msg.sheet, sheetId: msg.sheetId, version: host.version, start: msg.start, end: msg.end, rows, styles }];
      }
      if (msg.type === 'getStats') return [{ type: 'stats', reqId: msg.reqId, stats: { count: 0, numCount: 0, sum: 0 } }];
      if (msg.type !== 'edit') return [];
      host.edits.push(msg.intent);
      if (gate) await gate.wait;
      if (host.refuse) {
        const reason = host.refuse;
        host.refuse = null;
        return [{ type: 'editResult', editId: msg.editId, accepted: false, code: 'blocked', reason, version: host.version }];
      }
      const plan = S.planEdit(model, msg.intent);
      const no = (code, reason, where) => [{ type: 'editResult', editId: msg.editId, accepted: false, code, reason, ...(where ? { where } : {}), version: host.version }];
      if ('invalid' in plan) return no('invalid', plan.invalid);
      if ('blocked' in plan) return no('blocked', plan.blocked.map((b) => b.message).join(' '), plan.blocked.flatMap((b) => b.where));
      if ('noop' in plan) return [{ type: 'editResult', editId: msg.editId, accepted: true, version: host.version }];
      const change = S.applyEdit(model, plan);
      host.version++;
      const ok = { type: 'editResult', editId: msg.editId, accepted: true, version: host.version };
      if (MOVES.has(plan.kind)) return [ok, { type: 'invalidate', meta: model.getMeta(), version: host.version, editId: msg.editId }];
      const index = model.sheetIndexOf(change.sheetId);
      const patches = change.rows ? [{ sheetId: change.sheetId, start: change.rows[0], end: change.rows[1], ...model.getRows(index, change.rows[0], change.rows[1]) }] : [];
      return [{ ...ok, patches, sheets: [model.refreshSheet(change.sheetId) ?? model.getMeta().sheets[index]] }];
    },
    meta: () => model.getMeta(),
  };
  return host;
}

const status = (view) => view.eval(() => document.querySelector('.fv-status-msg')?.textContent || '');
const click = (view, label) => view.eval((l) => document.querySelector(`.fv-toolbar button[aria-label="${l}"]`).click(), label);
const box = (view) => view.eval(() => document.querySelector('.fv-cellbox')?.value ?? null);

H.suite('xlsx: working on while an own structural edit is on its way (p18-s4a fix 1)', ({ test }) => {
  const withView = (fn, opts = {}) => async (h) => {
    const host = modelHost(opts.names);
    const view = await h.open(host, opts);
    const g = H.grid(view);
    await g.ready();
    try {
      await fn({ h, host, view, g, p: view.page });
    } finally {
      host.release();
      await view.close();
    }
  };

  test('two names deleted quickly: the second one is not another name', withView(async ({ host, view }) => {
    const remove = async (name) => {
      for (const label of [name, 'Delete']) {
        if (label === name) await view.eval(() => document.querySelector('.fv-names-open').click());
        await view.eval((l) => [...document.querySelectorAll('.fv-menu-item')].find((e) => e.querySelector('.fv-menu-label').textContent === l).click(), label);
      }
    };
    const names = () => host.meta().names.map((n) => n.name);
    host.hold();
    await remove('name_a');
    await remove('name_b');
    assert.match(await status(view), /names/);
    host.release();
    await view.settle();
    assert.deepEqual(names(), ['name_b', 'name_c']);
    await remove('name_b');
    await view.settle();
    assert.deepEqual(names(), ['name_c']);
  }, { names: ['name_a', 'name_b', 'name_c'] }));

  for (const label of ['Insert row', 'Delete row', 'Insert column']) {
    test(`${label}, then type at once: the whole text arrives in the selected cell`, withView(async ({ host, view, g, p }) => {
      await g.clickCell(2, 1);
      host.hold();
      await click(view, label);
      await p.keyboard.type('12');
      assert.equal(await box(view), '12');
      host.release();
      await view.settle();
      assert.equal(await box(view), '12', 'the editor stays open with its text');
      await p.keyboard.type('34');
      assert.equal(await box(view), '1234');
      assert.equal(await view.eval(() => document.activeElement?.className), 'fv-cellbox');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.equal(host.text('s1', 2, 1), 1234);
      assert.equal(await g.nameBox(), 'B4');
    }));
  }

  test('text committed before the answer arrives too; typing the text the row had before the insert is not "unchanged"', withView(async ({ host, view, g, p }) => {
    await g.clickCell(2, 1);
    host.hold();
    await click(view, 'Insert row');
    await p.keyboard.type('one');
    await p.keyboard.press('Enter');
    await p.keyboard.type('r4c2'); // B4: this is the text B4 has in the old drawing
    host.release();
    await view.settle();
    await p.keyboard.press('Enter');
    await view.settle();
    assert.deepEqual([host.text('s1', 2, 1), host.text('s1', 3, 1), host.text('s1', 4, 1)], ['one', 'r4c2', 'r4c2']);
  }));

  test('five quick clicks on Insert row insert five rows', withView(async ({ host, view, g }) => {
    await g.clickCell(2, 0);
    host.hold();
    for (let i = 0; i < 5; i++) await click(view, 'Insert row');
    host.release();
    await view.after(100);
    await view.settle();
    assert.equal(host.rowCount(), 13);
    assert.equal(await status(view), 'Inserted 1 row.');
  }));

  test('an edit of a cell picked in the old drawing (F2, a click) follows that cell; when it cannot, a message stays', withView(async ({ host, view, g, p }) => {
    // F2 on the cell while the insert is on its way: the text of the old cell is edited, so that cell gets it.
    await g.clickCell(2, 1);
    host.hold();
    await click(view, 'Insert row');
    await p.keyboard.press('F2');
    assert.equal(await box(view), 'r3c2');
    await p.keyboard.type('X');
    host.release();
    await view.settle();
    assert.equal(await box(view), 'r3c2X');
    assert.equal(await g.nameBox(), 'B4');
    await p.keyboard.press('Enter');
    await view.settle();
    assert.deepEqual([host.text('s1', 2, 1), host.text('s1', 3, 1)], ['', 'r3c2X']);
    // A click, typed and committed before the answer.
    await g.clickCell(0, 0);
    const xy = await g.cellXY(4, 0); // shows r4c1
    host.hold();
    await click(view, 'Insert row');
    await p.mouse.click(xy.x, xy.y);
    await p.keyboard.type('new');
    await p.keyboard.press('Enter');
    host.release();
    await view.after(100);
    await view.settle();
    assert.deepEqual([host.text('s1', 4, 0), host.text('s1', 5, 0)], ['r3c1', 'new']);
    // The clicked row is deleted by the edit on its way: nothing is written, and the message is not replaced.
    const at = await g.cellXY(2, 0);
    await g.clickCell(2, 0);
    const before = [2, 3].map((r) => host.text('s1', r, 0));
    host.hold();
    await click(view, 'Delete row');
    await p.mouse.click(at.x, at.y);
    await p.keyboard.type('lost');
    await p.keyboard.press('Enter');
    host.release();
    await view.after(100);
    await view.settle();
    assert.equal(host.text('s1', 2, 0), before[1]);
    assert.match(await status(view), /was not applied/);
  }));

  test('a change from elsewhere still closes the editor, and says that the text was not kept', withView(async ({ host, view, g, p }) => {
    await g.clickCell(2, 1);
    await p.keyboard.type('12');
    await view.push({ type: 'invalidate', meta: host.meta(), version: ++host.version });
    await view.settle();
    assert.equal(await box(view), null);
    assert.match(await status(view), /text you typed was not kept/);
  }));

  test('a sheet name typed while a row is inserted is kept', withView(async ({ host, view, g, p }) => {
    await g.clickCell(2, 1);
    host.hold();
    await click(view, 'Insert row');
    await view.eval(() => [...document.querySelectorAll('.fv-tab')].find((t) => t.textContent === 'Two').focus());
    await p.keyboard.press('F2');
    await p.keyboard.type('Sec');
    host.release();
    await view.settle();
    await p.keyboard.type('ond');
    await p.keyboard.press('Enter');
    await view.after(100);
    await view.settle();
    assert.deepEqual(host.names(), ['Data', 'Second', 'Three']);
  }));

  test('rename: the tab keeps the focus after the answer; a refused name opens the box again with the typed text', withView(async ({ host, view, g, p }) => {
    await g.clickTab('Three');
    await view.eval(() => document.querySelector('.fv-tab-active').focus());
    const focus = () => view.eval(() => [document.activeElement?.className ?? '', document.activeElement?.value || document.activeElement?.textContent]);
    await p.keyboard.press('F2');
    await p.keyboard.type('Bad/Name');
    await p.keyboard.press('Enter');
    await view.settle();
    assert.match(await status(view), /cannot contain/);
    assert.deepEqual(await focus(), ['fv-tab-rename', 'Bad/Name']);
    await p.keyboard.type('Fixed name');
    await p.keyboard.press('Enter');
    await view.settle();
    assert.deepEqual(host.names(), ['Data', 'Two', 'Fixed name']);
    assert.equal(host.text('s3', 0, 0), 'three', 'A1 is not touched');
    const [cls, name] = await focus();
    assert.match(cls, /fv-tab-active/);
    assert.equal(name, 'Fixed name');
    await p.keyboard.press('F2');
    assert.equal((await focus())[0], 'fv-tab-rename');
    await p.keyboard.press('Escape');
    // The user went back to the grid before the refusal: the box does not take the focus.
    host.hold();
    await p.keyboard.press('F2');
    await p.keyboard.type('Also/Bad');
    const cell = await g.cellXY(1, 1);
    await p.mouse.click(cell.x, cell.y);
    host.release();
    await view.settle();
    assert.equal(await view.eval(() => !!document.querySelector('.fv-tab-rename')), false);
    assert.match(await g.focus(), /^fv-scroller/);
  }));

  test('hiding the active sheet opens the next visible one (else the one before); F6 reaches the tabs', withView(async ({ view, g, p }) => {
    const hide = async (name) => {
      await view.eval((n) => [...document.querySelectorAll('.fv-tab')].find((t) => t.textContent === n).dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, clientX: 100, clientY: 300 })), name);
      await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].find((e) => /^Hide/.test(e.textContent)).click());
      await view.settle();
    };
    await g.clickTab('Two');
    await hide('Two');
    assert.deepEqual(await g.tabs(), ['Data', 'Three*']);
    assert.equal(await view.eval(() => !!window.__g.cellEl('three')), true, 'the grid shows Three');
    await hide('Three');
    assert.deepEqual(await g.tabs(), ['Data*']);
    await view.eval(() => document.querySelector('.fv-scroller').focus());
    await p.keyboard.press('F6');
    assert.match(await view.eval(() => document.activeElement.className), /fv-tab\b/);
  }));

  test('a refusal names the places, stays until the next action, and is shown in full in a narrow panel', withView(async ({ host, view, g, p }) => {
    await p.keyboard.press('F2');
    await p.keyboard.press('Escape');
    for (const r of [0, 1, 2, 3, 4]) {
      await g.clickCell(r, 4);
      await p.keyboard.type('=Two!A3');
      await p.keyboard.press('Enter');
      await view.settle();
    }
    await g.clickTab('Two');
    await g.clickCell(2, 0);
    await click(view, 'Delete row');
    await view.settle();
    const text = await status(view);
    assert.match(text, /^Row 3 is used by formulas\..* Where: Data!E1, Data!E2, Data!E3, \+2 more\.$/);
    assert.match(await view.eval(() => document.querySelector('.fv-status-msg').title), /Data!E5\.$/);
    await view.after(4400);
    assert.equal(await status(view), text, 'still there after 4 s');
    await p.keyboard.press('ArrowDown');
    await view.after(100);
    assert.equal(await status(view), '', 'gone with the next action');
    // Narrow panel, just shown: an action does not take it away before 4 s; Escape does.
    await p.setViewport({ width: 307, height: 600 });
    await view.settle();
    await g.goto('A3');
    await click(view, 'Delete row');
    await view.settle();
    const fit = await view.eval(() => {
      const e = document.querySelector('.fv-status-msg');
      const r = e.getBoundingClientRect();
      return { cut: e.scrollWidth > e.clientWidth + 1 || e.scrollHeight > e.clientHeight + 1, in: r.left >= 0 && r.right <= innerWidth && r.top >= 0 && r.bottom <= innerHeight, text: e.textContent };
    });
    assert.deepEqual(fit, { cut: false, in: true, text });
    await p.keyboard.press('ArrowDown');
    await view.after(100);
    assert.equal(await status(view), text);
    await p.keyboard.press('Escape');
    assert.equal(await status(view), '');
    assert.equal(host.edits.at(-1).kind, 'deleteRows');
  }));

  test('Ctrl+B says "Bold on." / "Bold off."; Clear formats and Clear all send one edit for every selected range', withView(async ({ host, view, g, p }) => {
    await g.clickCell(1, 1);
    await g.press('KeyB', ['Control']);
    assert.equal(await status(view), 'Bold on.');
    await g.press('KeyB', ['Control']);
    assert.equal(await status(view), 'Bold off.');
    const xy = await g.cellXY(1, 1);
    for (const [label, what] of [['Clear formats', 'formats'], ['Clear all', 'all']]) {
      await p.mouse.click(xy.x, xy.y, { button: 'right' });
      await view.eval((l) => [...document.querySelectorAll('.fv-menu-item')].find((x) => x.textContent.startsWith(l)).click(), label);
      await view.after(100);
      assert.deepEqual(host.edits.at(-1), { kind: 'clear', sheetId: 's1', ranges: [{ r0: 1, c0: 1, r1: 1, c1: 1 }], what });
    }
  }));

  // p18-s5b (found in real VS Code)
  const addSheet = (view) => view.eval(() => document.querySelector('.fv-tab-add').click());
  const duplicate = async (view, name) => {
    await view.eval((n) => [...document.querySelectorAll('.fv-tab')].find((t) => t.textContent === n).dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, clientX: 100, clientY: 300 })), name);
    await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].find((e) => /^Duplicate/.test(e.textContent)).click());
  };
  const added = (host) => host.meta().sheets.find((s) => !['s1', 's2', 's3'].includes(s.id))?.id;

  test('a new or duplicated sheet opens; what is typed before the answer goes into it, not into the old sheet', withView(async ({ host, view, g, p }) => {
    await addSheet(view);
    await view.settle();
    assert.equal(await g.activeTab(), host.names()[3]);
    await p.keyboard.type('here');
    await p.keyboard.press('Enter');
    await view.settle();
    const first = added(host);
    assert.equal(host.text(first, 0, 0), 'here');
    await g.clickTab('Data');
    await g.clickCell(3, 0);
    host.hold();
    await addSheet(view);
    await p.keyboard.type('North salez');
    await p.keyboard.press('Backspace');
    await p.keyboard.type('s');
    await p.keyboard.press('Enter');
    await p.keyboard.type('12');
    await p.keyboard.press('Tab');
    await p.keyboard.type('open');
    assert.equal(await box(view), null, 'no editor in the old sheet');
    host.release();
    await view.settle();
    const id = host.meta().sheets[4].id;
    assert.equal(await g.activeTab(), host.names()[4]);
    assert.equal(await box(view), 'open');
    await p.keyboard.type('ed');
    await p.keyboard.press('Enter');
    await view.settle();
    assert.deepEqual([host.text(id, 0, 0), host.text(id, 1, 0), host.text(id, 1, 1)], ['North sales', 12, 'opened']);
    assert.equal(host.text('s1', 3, 0), 'r4c1', 'the old sheet is not touched');
    // Duplicate: typing replaces A1 of the copy only.
    await g.clickTab('Two');
    host.hold();
    await duplicate(view, 'Two');
    await p.keyboard.type('copy');
    await p.keyboard.press('Enter');
    host.release();
    await view.settle();
    const copy = host.meta().sheets.find((s) => s.name === 'Two (2)').id;
    assert.deepEqual([host.text('s2', 0, 0), host.text(copy, 0, 0)], ['two', 'copy']);
  }));

  test('a new or duplicated sheet does not open when the user went to another tab or cell meanwhile', withView(async ({ host, view, g, p }) => {
    for (const [start, tab, cell] of [[(v) => duplicate(v, 'Data'), 'Two', [1, 1]], [addSheet, 'Three', null], [addSheet, null, [4, 1]]]) {
      await g.clickTab('Data');
      const xy = cell && (await g.cellXY(...cell));
      host.hold();
      await start(view);
      if (tab) await view.eval((n) => [...document.querySelectorAll('.fv-tab')].find((t) => t.textContent === n).click(), tab);
      if (xy) await p.mouse.click(xy.x, xy.y);
      host.release();
      await view.after(100);
      await view.settle();
      assert.equal(await g.activeTab(), tab ?? 'Data');
      await p.keyboard.type('77');
      await p.keyboard.press('Enter');
      await view.settle();
      const id = { Two: 's2', Three: 's3', Data: 's1' }[tab ?? 'Data'];
      assert.equal(host.text(id, ...(cell ?? [0, 0])), 77);
    }
    assert.equal(host.text(host.meta().sheets.find((s) => s.name === 'Data (2)').id, 0, 0), 'r1c1', 'the copy is not touched');
  }));

  test('a tab pressed while the answer arrives opens on release: the click is not lost when the tabs are drawn again', withView(async ({ host, view, g, p }) => {
    const below = async () => {
      await g.clickCell(14, 0); // the used range grows: the answer has new sheet data
      await p.keyboard.type('x');
      await p.keyboard.press('Enter');
    };
    // Duplicate puts the copy at the place of the pressed tab; the others leave the tab where it is.
    for (const [start, tab, id] of [[below, 'Two', 's2'], [(v) => duplicate(v, 'Data'), 'Two', 's2'], [addSheet, 'Three', 's3'], [(v) => click(v, 'Insert row'), 'Two', 's2']]) {
      await g.clickTab('Data');
      await g.clickCell(0, 0);
      host.hold();
      await start(view);
      const at = await view.eval((n) => {
        const r = [...document.querySelectorAll('.fv-tab')].find((t) => t.textContent === n).getBoundingClientRect();
        return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
      }, tab);
      await p.mouse.move(at.x, at.y);
      await p.mouse.down();
      const { version } = host;
      host.release();
      await view.after(100);
      await view.settle();
      assert.equal(host.version, version + 1, 'the answer came while the button was down');
      await p.mouse.up();
      await view.settle();
      assert.equal(await g.activeTab(), tab);
      await p.keyboard.type('88');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.equal(host.text(id, 0, 0), 88);
      await p.keyboard.press('ArrowUp');
    }
    assert.equal(host.text(host.meta().sheets.find((s) => s.name === 'Data (2)').id, 0, 0), 'r1c1', 'the copy is not touched');
  }));

  test('keys pressed for a new sheet: gone with a message when the sheet is refused or the user goes elsewhere; paste, F2, an IME and Bold wait', withView(async ({ host, view, g, p }) => {
    await g.clickCell(3, 0);
    host.hold();
    await addSheet(view);
    for (const [key, mods] of [['F2', []], ['KeyB', ['Control']], ['KeyV', ['Control']]]) {
      for (const m of mods) await p.keyboard.down(m);
      await p.keyboard.press(key);
      for (const m of mods) await p.keyboard.up(m);
      assert.match(await status(view), /new sheet is not open yet/, key);
    }
    await view.eval(() => document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { key: 'Process', keyCode: 229, bubbles: true, cancelable: true })));
    assert.equal(await box(view), null);
    await p.keyboard.type('Title');
    await g.clickTab('Two');
    host.release();
    await view.after(100);
    await view.settle();
    assert.equal(await g.activeTab(), 'Two');
    assert.match(await status(view), /typed for the new sheet was not kept/);
    assert.deepEqual(host.edits.map((e) => e.kind), ['sheetAdd']);
    assert.deepEqual([host.text('s1', 3, 0), host.text('s2', 0, 0)], ['r4c1', 'two']);
    // refused
    await p.keyboard.press('ArrowDown');
    host.refuse = 'No more sheets.';
    host.hold();
    await addSheet(view);
    await p.keyboard.type('Title');
    host.release();
    await view.after(100);
    await view.settle();
    assert.match(await status(view), /No more sheets\./);
    await p.keyboard.type('x');
    assert.equal(await box(view), 'x', 'typing works again in the old sheet');
    await p.keyboard.press('Escape');
  }));

  test('"+" by keyboard gives the focus to the grid: a space in the text adds no sheet', withView(async ({ host, view, p }) => {
    await view.eval(() => document.querySelector('.fv-tab-add').focus());
    await p.keyboard.press('Enter');
    await view.settle();
    await p.keyboard.type('North sales');
    await p.keyboard.press('Enter');
    await view.settle();
    assert.equal(host.names().length, 4);
    assert.equal(host.text(added(host), 0, 0), 'North sales');
  }));

  test('Ctrl+S after typing for a new sheet saves the typed text too; an insert on its way before "+" does not stop the new sheet', withView(async ({ host, view, g, p }) => {
    await g.clickCell(2, 0);
    host.hold();
    await click(view, 'Insert row');
    await addSheet(view);
    await p.keyboard.type('Title');
    await p.keyboard.down('Control');
    await p.keyboard.press('KeyS');
    await p.keyboard.up('Control');
    host.release();
    await view.after(100);
    await view.settle();
    assert.equal(host.text(added(host), 0, 0), 'Title');
    assert.equal((await view.posted('edit')).at(-1).then, 'save');
    assert.equal(host.text('s1', 2, 0), '');
  }));

  test('the sheet name being typed marks the tab unsaved (once), so closing it asks first', withView(async ({ view, p }) => {
    await view.eval(() => document.querySelector('.fv-tab-active').focus());
    await p.keyboard.press('F2');
    await view.clearPosted();
    await p.keyboard.type('Half');
    assert.equal((await view.posted('draftTyped')).length, 1);
    await p.keyboard.press('Escape');
  }));

  test('Ctrl+Z / Ctrl+Y in the name box and the size box stay in the webview (D-026)', withView(async ({ view, g, p }) => {
    const forwarded = async () => {
      await view.eval(() => (window.__fwd = []));
      await p.keyboard.down('Control');
      await p.keyboard.press('KeyZ');
      await p.keyboard.press('KeyY');
      await p.keyboard.up('Control');
      return (await view.eval(() => window.__fwd)).filter((k) => /z|y/i.test(k));
    };
    await g.clickCell(1, 1);
    assert.deepEqual(await forwarded(), ['Ctrl+z', 'Ctrl+y'], 'the grid leaves them to VS Code');
    await g.press('KeyG', ['Control']);
    assert.deepEqual(await forwarded(), []);
    await p.keyboard.press('Escape');
    const xy = await view.eval(() => window.__g.hdrXY('col', 'B'));
    await p.mouse.click(xy.x, xy.y, { button: 'right' });
    await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].find((x) => /^Column width/.test(x.textContent)).click());
    assert.deepEqual(await forwarded(), []);
    await p.keyboard.press('Escape');
  }));

  test('Ctrl+S in the rename box commits the name and saves', withView(async ({ view, p }) => {
    await view.eval(() => document.querySelector('.fv-tab-active').focus());
    await p.keyboard.press('F2');
    await p.keyboard.type('Facts');
    await view.clearPosted();
    await p.keyboard.down('Control');
    await p.keyboard.press('KeyS');
    await p.keyboard.up('Control');
    await view.settle();
    const [edit] = await view.posted('edit');
    assert.deepEqual([edit.intent, edit.then], [{ kind: 'sheetRename', sheetId: 's1', name: 'Facts' }, 'save']);
  }));
});
