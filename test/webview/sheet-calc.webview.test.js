// (v0.2.5) The grid and the recalculation: new results on every sheet after an edit, the status text while it runs and for a
// circular reference, and the tooltip / screen-reader text of cells that were not calculated. The host here is the real
// workbook model with its recalculation.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { rawXlsx } = require('../unit/helpers/raw-xlsx.js');

function calcHost(sheets) {
  const S = H.renderer('sheet');
  let model;
  const host = {
    kind: 'sheet',
    fileName: 'calc.xlsx',
    version: 1,
    async receive(msg) {
      if (msg.type === 'ready') {
        const bytes = await rawXlsx(sheets);
        model = S.workbookToModel(await S.loadWorkbook(bytes));
        model.calc = new S.ModelCalc(model, bytes);
        return [{ type: 'init', kind: 'sheet', fileName: host.fileName, meta: model.getMeta(), readOnly: false, version: host.version, editState: { editable: true, kinds: ['setCells', 'clear'] } }];
      }
      if (msg.type === 'getRows') {
        const { rows, styles } = model.getRows(model.sheetIndexOf(msg.sheetId), msg.start, msg.end, msg.c0, msg.c1);
        return [{ type: 'rows', reqId: msg.reqId, sheet: msg.sheet, sheetId: msg.sheetId, version: host.version, start: msg.start, end: msg.end, rows, styles }];
      }
      if (msg.type === 'getStats') return [{ type: 'stats', reqId: msg.reqId, stats: model.getStats(model.sheetIndexOf(msg.sheetId), msg.ranges) }];
      if (msg.type !== 'edit') return [];
      const plan = S.planEdit(model, msg.intent);
      const change = S.applyEdit(model, plan);
      const { more } = await model.calc.recalculate(plan);
      host.version++;
      const spans = [{ sheetId: change.sheetId, rows: change.rows }, ...more];
      const patches = spans.map(({ sheetId, rows: [start, end] }) => ({ sheetId, start, end, ...model.getRows(model.sheetIndexOf(sheetId), start, end) }));
      return [{ type: 'editResult', editId: msg.editId, accepted: true, version: host.version, patches }];
    },
  };
  return host;
}

const say = async (view, msg) => {
  await view.push(msg);
  await view.frames(2);
};
const calcText = (view) => view.eval(() => document.querySelector('.fv-status-calc')?.textContent ?? '');

H.suite('xlsx: recalculated cells', ({ test }) => {
  const withView = (sheets, fn, opts) => async (h) => {
    const view = await h.open(calcHost(sheets), opts);
    const g = H.grid(view);
    await g.ready();
    try {
      await fn({ view, g, p: view.page });
    } finally {
      await view.close();
    }
  };
  const BOOK = { S: { A1: 1, B1: ['A1*2', 2], B4: ['B1+1', 3], C1: ['CUBEVALUE("x",A1)'], D1: ['A1:A2*1', 5, ' t="array" ref="D1:D2"'], D2: 6 }, Two: { A1: ['S!B1*10', 20] } };

  test('typing a value shows the new results in the sheet, the formula bar and on the other sheet', withView(BOOK, async ({ view, g, p }) => {
    await g.clickTab('Two');
    await g.clickTab('S');
    await g.clickCell(0, 0);
    await p.keyboard.type('5');
    await p.keyboard.press('Enter');
    await view.settle();
    const text = async (r, c) => {
      await g.clickCell(r, c);
      await view.after(200); // the cell for screen readers follows after 150 ms
      return view.eval(() => document.querySelector('[role="gridcell"]').textContent);
    };
    assert.equal(await text(0, 1), '10');
    assert.equal(await g.formula(), '=A1*2');
    assert.equal(await text(3, 1), '11');
    await g.clickTab('Two');
    assert.equal(await text(0, 0), '100');
  }));

  test('a cell that was not calculated says so: tooltip for the mouse and the keyboard, and to a screen reader', withView(BOOK, async ({ view, g, p }) => {
    await g.clickCell(0, 0);
    await p.keyboard.type('5');
    await p.keyboard.press('Enter');
    await view.settle();
    const tipIs = (re) => p.waitForFunction((src) => { const t = document.querySelector('.fv-tooltip'); return !t.hidden && new RegExp(src, 'i').test(t.textContent); }, { timeout: 10000, polling: 50 }, re.source);
    const tip = () => view.eval(() => (document.querySelector('.fv-tooltip').hidden ? '' : document.querySelector('.fv-tooltip').textContent));
    const at = await g.cellXY(1, 3);
    await p.mouse.move(at.x, at.y);
    await tipIs(/not calculated.*out of date.*Excel/);
    await p.mouse.move(at.x, at.y + 120);
    await g.goto('C1');
    await view.after(200);
    assert.match(await view.eval(() => document.getElementById(document.querySelector('[role="gridcell"]').getAttribute('aria-describedby')).textContent), /cannot calculate.*Excel/i);
    await g.press('ArrowLeft');
    await view.after(200);
    assert.equal(await tip(), '', 'a calculated cell has no tooltip');
    await g.press('ArrowRight');
    await tipIs(/cannot calculate/);
  }));

  test('the status bar shows a running calculation, then a circular reference until it is gone', withView(BOOK, async ({ view }) => {
    assert.equal(await calcText(view), '');
    await say(view, { type: 'recalcState', busy: true, done: 40, total: 100 });
    assert.equal(await calcText(view), 'Calculating… 40 %');
    const live = await view.eval(() => {
      const el = document.querySelector('.fv-status-calc');
      return [el.getAttribute('role'), el.querySelector('[aria-hidden="true"]').textContent.trim()];
    });
    assert.deepEqual(live, ['status', '40 %'], 'the changing number is not read out');
    await say(view, { type: 'recalcState', busy: false, circular: 'S!A1' });
    assert.equal(await calcText(view), 'Circular reference: S!A1');
    assert.match(await view.eval(() => document.querySelector('.fv-status-calc').title), /keep/i);
    await say(view, { type: 'recalcState', busy: false });
    assert.equal(await calcText(view), '');
    await say(view, { type: 'recalcState', busy: false, failed: true });
    assert.match(await view.eval(() => document.querySelector('.fv-status-msg').textContent), /could not calculate/i);
    await say(view, { type: 'recalcState', busy: false, failed: true, stopped: true });
    assert.match(await view.eval(() => document.querySelector('.fv-status-msg').textContent), /longer than 10 seconds.*until you open the file again.*change is kept/i);
    assert.equal(await calcText(view), 'Formulas not calculated');
    assert.match(await view.eval(() => document.querySelector('.fv-status-calc').title), /10 seconds.*open the file again/i);
  }));

  for (const theme of ['light', 'dark', 'hc', 'hcl']) {
    test(`a cell that was not calculated has a corner mark, unlike a note, and nothing moves (${theme})`, withView(BOOK, async ({ view, g, p }) => {
      const cells = () => view.eval(() => [...document.querySelectorAll('.fv-c')].filter((el) => el.textContent).map((el) => {
        const mark = getComputedStyle(el, '::before');
        const box = el.getBoundingClientRect();
        return { text: el.textContent, on: el.classList.contains('fv-calc-mark'), mark: mark.content !== 'none', color: mark.borderTopColor, left: mark.left, top: mark.top, bg: getComputedStyle(document.body).getPropertyValue('--fv-cell-bg'), at: [box.left, box.top, box.width, box.height] };
      }));
      const before = await cells();
      assert.ok(before.length > 4 && before.every((x) => !x.mark && !x.on));
      await g.clickCell(0, 0);
      await p.keyboard.type('1');
      await p.keyboard.press('Enter');
      await view.settle();
      await g.clickCell(0, 0);
      await p.keyboard.type('5');
      await p.keyboard.press('Enter');
      await view.settle();
      const after = await cells();
      const marked = after.filter((x) => x.mark);
      assert.deepEqual(marked.map((x) => x.text).sort(), ['#NAME?', '5', '6'], JSON.stringify(after));
      for (const x of marked) {
        assert.deepEqual([x.left, x.top], ['0px', '0px'], 'the top left corner; a note has the right one');
        assert.notEqual(x.color, 'rgba(0, 0, 0, 0)');
      }
      for (const x of before) assert.ok(after.some((y) => y.at.join() === x.at.join()), `${x.text} did not move`);
      if (process.env.FS_SHOTS) {
        await g.clickCell(8, 5);
        await p.screenshot({ path: `${process.env.FS_SHOTS}/calc-mark-${theme}.png`, clip: { x: 0, y: 0, width: 700, height: 330 } });
      }
    }, { theme }));
  }

  test('narrow panels: the circular reference is readable, and the zoom stays inside the bar', withView(BOOK, async ({ view, g, p }) => {
    await say(view, { type: 'recalcState', busy: false, circular: 'S!A1' });
    for (const width of [900, 480, 300]) {
      await p.setViewport({ width, height: 500 });
      await view.settle();
      await g.clickCell(0, 0);
      await view.after(250); // the selection stats
      const at = await view.eval(() => {
        const box = (sel) => document.querySelector(sel).getBoundingClientRect();
        const [calc, zoom, bar] = [box('.fv-status-calc'), box('.fv-zoom'), box('.fv-statusbar')];
        return { calc: calc.width, apart: calc.right <= zoom.left + 1, inside: zoom.right <= bar.right + 1, oneRow: calc.top >= bar.top - 1 && calc.bottom <= bar.bottom + 1 };
      });
      assert.ok(at.calc >= 60 && at.apart && at.inside && at.oneRow, `${width}px: ${JSON.stringify(at)}`);
    }
  }));
});
