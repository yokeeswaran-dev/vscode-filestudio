// Webview tests for the pictures and charts of a worksheet: they are drawn on their cells (scroll, zoom, frozen panes,
// themes), charts follow the cells, and on an editable sheet they are inserted, moved, resized, described, changed and
// deleted with the mouse and the keyboard. The mock host plans and applies every edit with the real edit model.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const H = require('./harness');
const { openpyxlBook } = require('../openpyxl-fixture');

const KINDS = [
  'setCells', 'clear', 'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'style', 'merge', 'unmerge', 'resize',
  'sheetAdd', 'sheetRename', 'sheetDelete', 'sheetDuplicate', 'sheetMove', 'sheetHide', 'tabColor', 'fill', 'formatPaint', 'autoSum', 'freeze', 'hideLines', 'link', 'drawing',
];
const RED = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==';
/** Nine shapes made with Excel 365. */
const SHAPES = path.join(__dirname, '..', 'fixtures', 'shapes.xlsx');
const OBJECTS = path.join(__dirname, '..', 'samples', 'xlsx-save', 'objects.xlsx');

const table = (ws) => {
  ws.addRows([['', 'North', 'South'], ['Jan', 10, 20], ['Feb', 11, 21], ['Mar', 12, 22]]);
  ws.getCell('H60').value = 'end';
};

/** An xlsx view with the real edit model that sends `drawings` like the host. `opts.ops`: objects that are there from the start. */
function drawHost(build, opts = {}) {
  const S = H.renderer('sheet');
  let loading;
  const load = () => (loading ||= (async () => {
    let bytes;
    if (typeof build === 'string') bytes = new Uint8Array(fs.readFileSync(build));
    else if (build instanceof Promise) bytes = await build;
    else {
      const wb = new ExcelJS.Workbook();
      build(wb.addWorksheet('Data'), wb);
      wb.addWorksheet('Two');
      bytes = new Uint8Array(await wb.xlsx.writeBuffer());
    }
    const model = S.workbookToModel(await S.loadWorkbook(bytes));
    model.structureFacts = { lossy: [], positionContent: new Map(), filterColumns: new Map() };
    model.setLoadedDrawings({ ...(await S.loadDrawings(bytes)), sparks: await S.loadSparks(bytes) });
    host.bytes = bytes;
    for (const op of opts.ops ?? []) S.applyEdit(model, S.planEdit(model, { kind: 'drawing', sheetId: 's1', op }));
    return model;
  })());
  const plans = [];
  const sentMedia = new Set();
  const host = {
    kind: 'sheet',
    fileName: 'draw.xlsx',
    edits: [],
    version: 1,
    refuse: false,
    editState: opts.editState ?? { editable: true, kinds: KINDS },
    model: load,
    async views(id = 's1') {
      return S.drawViews(await load(), id);
    },
    async drawings(id) {
      const model = await load();
      const items = S.drawViews(model, id);
      const media = {};
      for (const it of model.drawingsOf(id) ?? []) {
        if (!it.picture?.mime || sentMedia.has(it.picture.id)) continue;
        media[it.picture.id] = await S.pictureUri(host.bytes, it.picture);
        sentMedia.add(it.picture.id);
      }
      return { type: 'drawings', sheetId: id, version: host.version, items: JSON.parse(JSON.stringify(items)), sparks: JSON.parse(JSON.stringify(S.sparkViews(model, id))), media };
    },
    change(model, change) {
      host.version++;
      const id = change.sheetId;
      const [start, end] = change.rows ?? [0, 0];
      const { rows, styles } = model.getRows(model.sheetIndexOf(id), start, end);
      return { version: host.version, patches: [{ sheetId: id, start, end, rows, styles }], ...(change.meta ? { sheets: [model.refreshSheet(id)] } : {}) };
    },
    async undo() {
      const model = await load();
      return [{ type: 'patch', ...host.change(model, S.invertEdit(model, plans.pop())) }, await host.drawings('s1')];
    },
    async receive(msg) {
      const model = await load();
      switch (msg.type) {
        case 'ready':
          sentMedia.clear();
          return [{ type: 'init', kind: 'sheet', fileName: host.fileName, meta: model.getMeta(), readOnly: !host.editState.editable, version: host.version, editState: host.editState }];
        case 'getRows': {
          const { rows, styles } = model.getRows(msg.sheet, msg.start, msg.end, msg.c0, msg.c1);
          const id = model.sheetIdAt(msg.sheet);
          const cols = msg.c0 === undefined ? {} : { c0: msg.c0, c1: msg.c1 };
          return [{ type: 'rows', reqId: msg.reqId, sheet: msg.sheet, sheetId: id, version: host.version, start: msg.start, end: msg.end, ...cols, rows, styles }, ...(msg.start === 0 ? [await host.drawings(id)] : [])];
        }
        case 'getStats':
          return [{ type: 'stats', reqId: msg.reqId, stats: model.getStats(msg.sheet, msg.ranges) }];
        case 'edit': {
          host.edits.push(msg.intent);
          const answer = { type: 'editResult', editId: msg.editId, version: host.version };
          if (host.refuse) return [{ ...answer, accepted: false, code: 'blocked', reason: 'Not now.' }];
          const picture = msg.intent.op?.t === 'paste' && model.drawItem(msg.intent.op.key)?.picture;
          if (picture) picture.data ??= (await S.pictureUri(host.bytes, picture)).split(',')[1];
          const plan = S.planEdit(model, msg.intent);
          if ('noop' in plan) return [{ ...answer, accepted: true }];
          if (!plan.after) return [{ ...answer, accepted: false, code: 'blocked', reason: plan.invalid ?? plan.blocked[0].message }];
          plans.push(plan);
          return [{ ...answer, accepted: true, ...host.change(model, S.applyEdit(model, plan)) }, await host.drawings(msg.intent.sheetId)];
        }
        default:
          return [];
      }
    },
  };
  return host;
}

const status = (view) => view.eval(() => document.querySelector('.fv-status-msg')?.textContent || '');
/** The drawn objects (each once), with their box and the decoded text of a chart. */
const shown = (view) => view.eval(() => {
  const main = document.querySelector('.fv-scroller').getBoundingClientRect();
  return [...document.querySelectorAll('.fv-img')].map((e) => {
    const r = e.getBoundingClientRect();
    const svg = e.src.startsWith('data:image/svg') ? decodeURIComponent(e.src.slice(e.src.indexOf(',') + 1)) : '';
    return { alt: e.alt, x: r.left - main.left, y: r.top - main.top, w: r.width, h: r.height, left: r.left, top: r.top, chart: e.classList.contains('fv-chart'), ok: e.complete && e.naturalWidth > 0, svg, layer: e.closest('.fv-layer').className };
  });
});
const chartDrawn = (view, re) => view.page.waitForFunction((s) => [...document.querySelectorAll('.fv-chart')].some((e) => new RegExp(s).test(decodeURIComponent(e.src)) && e.complete && e.naturalWidth), { timeout: 20000 }, re.source).catch(() => assert.fail(`no chart with ${re}`));
const frame = (view) => view.eval(() => {
  const e = [...document.querySelectorAll('.fv-obj')].find((x) => x.offsetParent !== null || x.getClientRects().length);
  if (!e) return null;
  const r = e.getBoundingClientRect();
  return { x: r.left, y: r.top, w: r.width, h: r.height, handles: e.childElementCount };
});
const click = (view, label) => view.eval((l) => document.querySelector(`.fv-tb-btn[aria-label="${l}"]`).click(), label);
const labels = (view) => view.eval(() => [...document.querySelectorAll('.fv-menu .fv-menu-label')].map((e) => e.textContent));
const pick = (view, label) => view.eval((l) => [...document.querySelectorAll('.fv-menu-item')].find((e) => e.querySelector('.fv-menu-label')?.textContent === l).click(), label);
const near = (a, b, d = 2) => assert.ok(Math.abs(a - b) <= d, `${a} is not near ${b}`);
const fill = async (view, text) => {
  await view.eval((t) => { document.querySelector('.fv-dialog input').value = t; }, text);
  await view.page.keyboard.press('Enter');
  await view.settle();
};
async function drag(view, from, to, mods = []) {
  const m = view.page.mouse;
  await m.move(from.x, from.y);
  await m.down();
  for (const k of mods) await view.page.keyboard.down(k);
  await m.move((from.x + to.x) / 2, (from.y + to.y) / 2, { steps: 3 });
  await m.move(to.x, to.y, { steps: 3 });
  return async () => {
    await m.up();
    for (const k of mods) await view.page.keyboard.up(k);
    await view.settle();
  };
}
const PIC = { t: 'addPicture', mime: 'image/png', data: RED, name: 'Red square', place: { from: { r: 6, c: 1, dx: 0, dy: 0 }, to: { r: 11, c: 3, dx: 0, dy: 0 }, x: 64, y: 120, w: 128, h: 100 } };
const CHART = { t: 'addChart', chart: 'column', range: { r0: 0, c0: 0, r1: 3, c1: 2 }, place: { from: { r: 1, c: 4, dx: 0, dy: 0 }, to: { r: 15, c: 10, dx: 0, dy: 0 }, x: 256, y: 20, w: 384, h: 280 } };

H.suite('sheet: pictures and charts', ({ test }) => {
  test('D1 the picture and the chart of a file are shown on their cells, also read-only; a click there goes to the cell', (h) => {
    const host = drawHost(OBJECTS, { editState: { editable: false, reason: 'Read-only' } });
    return h.use(host, {}, async (view) => {
      await chartDrawn(view, /<path/);
      const g = H.grid(view);
      const [pic, chart] = await shown(view);
      assert.deepEqual([pic.alt, pic.ok, chart.chart, chart.ok], ['Badge', true, true, true]);
      const cell = await g.cellXY(1, 5);
      assert.ok(cell.x > pic.left && cell.y > pic.top, 'the picture starts at F2');
      await view.page.mouse.click(cell.x, cell.y);
      assert.equal(await g.nameBox(), 'F2');
      assert.equal(await frame(view), null);
    });
  });

  test('D2 all seven types are drawn; a chart follows its cells; dark theme', (h) => {
    const host = drawHost(table, { ops: ['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter'].map((chart, i) => ({ ...CHART, chart, place: { ...CHART.place, from: { r: 5 + (i % 4) * 6, c: i < 4 ? 0 : 6, dx: 0, dy: 0 }, to: { r: 10 + (i % 4) * 6, c: i < 4 ? 5 : 11, dx: 0, dy: 0 } } })) });
    return h.use(host, { theme: 'dark' }, async (view) => {
      await view.page.waitForFunction(() => [...document.querySelectorAll('.fv-chart')].filter((e) => e.src && e.complete).length === 7, { timeout: 30000 });
      for (const c of await shown(view)) {
        assert.ok(c.ok && c.svg.includes('<path'), c.alt);
        assert.ok(!/could not|cannot/.test(c.svg), c.alt);
        assert.match(c.svg, /#D9D9D9/i, `${c.alt}: light text on the dark page`);
      }
      assert.deepEqual((await shown(view)).map((c) => c.alt).sort(), ['Area chart', 'Bar chart', 'Column chart', 'Doughnut chart', 'Line chart', 'Pie chart', 'Scatter chart']);
      const g = H.grid(view);
      await g.goto('A2');
      await view.page.keyboard.type('Winter');
      await view.page.keyboard.press('Enter');
      await chartDrawn(view, /Winter/);
    });
  });

  test('D3 scroll, zoom and frozen panes: the objects stay on their cells; scrolling draws no chart again', (h) => {
    const host = drawHost((ws) => {
      table(ws);
      ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 2 }];
    }, { ops: [PIC, { ...CHART, place: { ...CHART.place, from: { r: 0, c: 4, dx: 0, dy: 0 } } }] });
    return h.use(host, {}, async (view) => {
      await chartDrawn(view, /North/);
      const g = H.grid(view);
      const at = async () => (await shown(view)).find((x) => x.alt === 'Red square');
      const c0 = await g.cellXY(6, 1);
      const p0 = await at();
      const [dx, dy] = [c0.x - p0.left, c0.y - p0.top];
      const parts = (await shown(view)).filter((x) => x.chart).map((x) => x.layer);
      assert.ok(parts.some((l) => l.includes('top')) && parts.some((l) => l.includes('main')), 'a chart over the frozen edge is in both panes');
      const src = await view.eval(() => document.querySelector('.fv-chart').src);
      await view.eval(() => { document.querySelector('.fv-scroller').scrollTop = 40; });
      await view.settle();
      const p1 = await at();
      near(p1.top, p0.top - 40);
      assert.equal(await view.eval(() => document.querySelector('.fv-chart').src), src);
      await view.eval(() => { document.querySelector('.fv-scroller').scrollTop = 0; });
      await view.eval(() => document.querySelector('.fv-scroller').dispatchEvent(new WheelEvent('wheel', { ctrlKey: true, deltaY: -100, bubbles: true, cancelable: true })));
      await view.settle();
      const p2 = await at();
      const c2 = await g.cellXY(6, 1);
      const z = p2.w / p0.w;
      assert.ok(z > 1.05, `zoomed: ${z}`);
      near(c2.x - p2.left, dx * z, 3);
      near(c2.y - p2.top, dy * z, 3);
    });
  });

  test('D4 the mouse: select, move, resize (a picture keeps its shape), Escape cancels, a refusal puts it back, undo', (h) => {
    const host = drawHost(table, { ops: [PIC] });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await view.page.waitForSelector('.fv-img');
      await g.goto('A1');
      const p0 = (await shown(view))[0];
      const mid = { x: p0.left + p0.w / 2, y: p0.top + p0.h / 2 };
      await view.page.mouse.click(mid.x, mid.y);
      await view.settle();
      assert.equal(await g.nameBox(), 'A1', 'the cells keep their selection');
      assert.equal((await frame(view)).handles, 8);
      assert.match(await status(view), /^Red square is selected\. Arrow keys/);
      assert.equal(host.edits.length, 0);
      await (await drag(view, mid, { x: mid.x + 100, y: mid.y + 45 }))();
      const p1 = (await shown(view))[0];
      near(p1.left, p0.left + 100);
      near(p1.top, p0.top + 45);
      near(p1.w, p0.w);
      assert.equal(host.edits.at(-1).op.t, 'place');
      const [saved] = await host.views();
      assert.deepEqual([saved.from.r, saved.from.c], [host.edits.at(-1).op.place.from.r, host.edits.at(-1).op.place.from.c]);
      // The corner: twice as wide is twice as high; Shift lets the shape go.
      const se = { x: p1.left + p1.w, y: p1.top + p1.h };
      await view.page.mouse.move(se.x, se.y);
      assert.equal(await view.eval(() => getComputedStyle(document.querySelector('.fv-scroller')).cursor), 'nwse-resize');
      await (await drag(view, se, { x: se.x + p1.w, y: se.y }))();
      const p2 = (await shown(view))[0];
      near(p2.w, p1.w * 2, 3);
      near(p2.h, p1.h * 2, 3);
      // Escape during a drag.
      const n = host.edits.length;
      const drop = await drag(view, { x: p2.left + 20, y: p2.top + 20 }, { x: p2.left + 90, y: p2.top + 20 });
      near((await shown(view))[0].left, p2.left + 70, 3);
      await view.page.keyboard.press('Escape');
      await drop();
      near((await shown(view))[0].left, p2.left);
      assert.equal(host.edits.length, n);
      // A refusal.
      host.refuse = true;
      await (await drag(view, { x: p2.left + 20, y: p2.top + 20 }, { x: p2.left + 90, y: p2.top + 20 }))();
      host.refuse = false;
      assert.equal(await status(view), 'Not now.');
      near((await shown(view))[0].left, p2.left);
      await view.push(...(await host.undo()));
      await view.push(...(await host.undo()));
      await view.settle();
      near((await shown(view))[0].left, p0.left);
      near((await shown(view))[0].w, p0.w);
    });
  });

  test('D5 the keyboard: Ctrl+Alt+5 selects, Tab goes on, arrows move, Shift+arrows resize, typing is not a cell edit, Delete, Escape', (h) => {
    const host = drawHost(table, { ops: [PIC, CHART] });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await chartDrawn(view, /North/);
      await g.goto('A1');
      await g.press('5', ['Control', 'Alt']);
      assert.match(await status(view), /^Red square is selected/);
      const p0 = (await shown(view))[0];
      for (let i = 0; i < 3; i++) await view.page.keyboard.press('ArrowRight');
      await g.press('ArrowDown', ['Shift']);
      await view.after(700);
      await view.settle();
      assert.equal(host.edits.length, 1, 'one edit, so one undo step');
      const p1 = (await shown(view))[0];
      near(p1.left, p0.left + 30);
      near(p1.h, p0.h + 10);
      await view.page.keyboard.press('Tab');
      assert.match(await status(view), /^Column chart is selected/);
      await view.page.keyboard.press('x');
      assert.equal(await view.eval(() => !!document.querySelector('.fv-cellbox')), false);
      await view.page.keyboard.press('Delete');
      await view.settle();
      assert.deepEqual(host.edits.at(-1), { kind: 'drawing', sheetId: 's1', op: { t: 'delete', key: 'n2' } });
      assert.equal((await shown(view)).filter((x) => x.chart).length, 0);
      assert.equal(await status(view), 'Deleted.');
      await g.press('5', ['Control', 'Alt']);
      await view.page.keyboard.press('Escape');
      await view.settle();
      assert.equal(await frame(view), null);
      await view.page.keyboard.press('ArrowDown');
      assert.equal(await g.nameBox(), 'A2');
      // The last one: the layer is empty.
      await g.press('5', ['Control', 'Alt']);
      await view.page.keyboard.press('Delete');
      await view.settle();
      assert.equal((await shown(view)).length, 0);
    });
  });

  test('D6 insert a chart from the block around the cell, then change type, title, legend and data range in its menu', (h) => {
    const host = drawHost(table);
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('B2');
      await click(view, 'Insert picture or chart');
      assert.deepEqual(await labels(view), ['Picture…', 'Column chart', 'Bar chart', 'Line chart', 'Area chart', 'Pie chart', 'Doughnut chart', 'Scatter chart', 'Sparklines']);
      await pick(view, 'Line chart');
      await chartDrawn(view, /North/);
      await view.settle();
      assert.deepEqual(host.edits[0].op.range, { r0: 0, c0: 0, r1: 3, c1: 2 });
      assert.match(await status(view), /^Inserted the chart\. Line chart is selected/);
      const f = await frame(view);
      near(f.w, 480);
      near(f.h, 288);
      const menu = async () => {
        await view.page.mouse.click(f.x + 30, f.y + 30, { button: 'right' });
        await view.settle();
      };
      await menu();
      assert.deepEqual(await labels(view), ['Cut chart', 'Copy chart', 'Chart type', 'Data range…', 'Chart title…', 'Legend', 'Alternative text…', 'Save as picture…', 'Delete chart']);
      await pick(view, 'Chart type');
      await pick(view, 'Pie');
      await view.settle();
      assert.equal((await host.views())[0].type, 'pie');
      await menu();
      await pick(view, 'Chart title…');
      await fill(view, 'Sales <2026>');
      await chartDrawn(view, /Sales &lt;2026&gt;/);
      await menu();
      await pick(view, 'Legend');
      await pick(view, 'No legend');
      await view.settle();
      await menu();
      await pick(view, 'Data range…');
      assert.equal(await view.eval(() => document.querySelector('.fv-dialog input').value), 'Data!A1:C4');
      await fill(view, 'nonsense');
      assert.match(await status(view), /Type the data range as cells/);
      await menu();
      await pick(view, 'Data range…');
      await fill(view, 'A1:B4');
      await menu();
      await pick(view, 'Alternative text…');
      await fill(view, 'Sales per month');
      const [v] = await host.views();
      assert.deepEqual([v.type, v.title, v.legend, v.range, v.alt], ['pie', 'Sales <2026>', 'none', 'Data!A1:B4', 'Sales per month']);
      assert.equal((await shown(view))[0].alt, 'Sales per month');
      // Refused: a chart of empty cells.
      await g.goto('F20:G22');
      await click(view, 'Insert picture or chart');
      await pick(view, 'Bar chart');
      await view.settle();
      assert.match(await status(view), /no numbers/);
    });
  });

  test('D7 insert a picture from a file; original size; a file that is no picture; the menu by the keyboard', (h) => {
    const host = drawHost(table);
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'fs-draw-'));
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const file = path.join(dir, 'My logo.png');
      const png = await view.eval(() => {
        const c = document.createElement('canvas');
        c.width = 120;
        c.height = 60;
        c.getContext('2d').fillRect(0, 0, 120, 60);
        return c.toDataURL('image/png').split(',')[1];
      });
      fs.writeFileSync(file, Buffer.from(png, 'base64'));
      fs.writeFileSync(path.join(dir, 'bad.png'), 'no picture');
      const choose = async (name) => {
        await g.goto('C3');
        const wait = view.page.waitForFileChooser();
        await click(view, 'Insert picture or chart');
        await pick(view, 'Picture…');
        await (await wait).accept([path.join(dir, name)]);
      };
      await choose('My logo.png');
      await view.page.waitForSelector('.fv-obj');
      await view.settle();
      const [v] = await host.views();
      assert.deepEqual([v.kind, v.alt], ['picture', 'My logo']);
      const p = (await shown(view))[0];
      near(p.w, 120);
      near(p.h, 60);
      assert.ok(p.ok);
      await g.press('ArrowRight', ['Shift']);
      await view.page.keyboard.press('Enter');
      assert.deepEqual(await labels(view), ['Cut picture', 'Copy picture', 'Alternative text…', 'Original size', 'Delete picture']);
      await pick(view, 'Original size');
      await view.settle();
      near((await shown(view))[0].w, 120);
      await choose('bad.png');
      await view.page.waitForFunction(() => /cannot be read/.test(document.querySelector('.fv-status-msg').textContent));
      assert.equal((await host.views()).length, 1);
    }).finally(() => fs.rmSync(dir, { recursive: true, force: true }));
  });

  test('D8 a right-to-left sheet: the picture is not mirrored on the screen side, a drag to the left moves it to the left', (h) => {
    const host = drawHost((ws) => {
      table(ws);
      ws.views = [{ rightToLeft: true }];
    }, { ops: [PIC] });
    return h.use(host, {}, async (view) => {
      await view.page.waitForSelector('.fv-img');
      const p0 = (await shown(view))[0];
      const mid = { x: p0.left + p0.w / 2, y: p0.top + p0.h / 2 };
      await view.page.mouse.click(mid.x, mid.y);
      await (await drag(view, mid, { x: mid.x - 60, y: mid.y }))();
      near((await shown(view))[0].left, p0.left - 60);
      await view.page.keyboard.press('ArrowRight');
      await view.after(700);
      await view.settle();
      near((await shown(view))[0].left, p0.left - 50);
    });
  });

  test('D9 rotated, flipped and cropped pictures; high contrast shows the frame', (h) => {
    const host = drawHost(table, { ops: [PIC] });
    return h.use(host, { theme: 'hc' }, async (view) => {
      await view.page.waitForSelector('.fv-img');
      const p0 = (await shown(view))[0];
      const msg = await host.drawings('s1');
      Object.assign(msg.items[0], { rot: 90, flipH: true, crop: [0.1, 0.2, 0.3, 0] });
      await view.push(msg);
      await view.settle();
      const p1 = (await shown(view))[0];
      near(p1.left, p0.left);
      near(p1.w, p0.w);
      near(p1.h, p0.h);
      const css = await view.eval(() => getComputedStyle(document.querySelector('.fv-img')).objectViewBox);
      assert.match(css, /inset\(20% 30% 0(%|px) 10%\)/);
      await view.page.mouse.click(p1.left + 20, p1.top + 20);
      await view.settle();
      assert.equal((await frame(view)).handles, 8);
    });
  });

  test('D10 Ctrl+Z right after an arrow key takes back that move, not the edit before it', (h) => {
    const host = drawHost(table, { ops: [PIC] });
    const sent = [];
    const receive = host.receive;
    host.receive = (msg) => {
      if (msg.type === 'edit' || msg.type === 'command') sent.push(msg.type === 'edit' ? msg.intent.op.t : msg.id);
      return receive(msg);
    };
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await view.page.waitForSelector('.fv-img');
      await g.goto('A1');
      await g.press('5', ['Control', 'Alt']);
      await view.eval(() => {
        const sc = document.querySelector('.fv-scroller');
        for (const init of [{ key: 'ArrowRight' }, { key: 'z', ctrlKey: true }]) sc.dispatchEvent(new KeyboardEvent('keydown', { ...init, bubbles: true, cancelable: true }));
      });
      await view.after(700);
      await view.settle();
      assert.deepEqual(sent, ['place', 'undo']);
    });
  });

  test('D11 objects that come while one is dragged do not end the drag', (h) => {
    const host = drawHost(table, { ops: [PIC] });
    return h.use(host, {}, async (view) => {
      await view.page.waitForSelector('.fv-img');
      const p0 = (await shown(view))[0];
      const from = { x: p0.left + 20, y: p0.top + 20 };
      const drop = await drag(view, from, { x: from.x + 80, y: from.y });
      await view.push(await host.drawings('s1'));
      await view.settle();
      near((await shown(view))[0].left, p0.left + 80);
      await drop();
      assert.equal(host.edits.length, 1);
      near((await shown(view))[0].left, p0.left + 80);
    });
  });

  test('D12 the picture and the chart of a file as openpyxl writes it (no prefixes) are shown on their cells and can be moved', (h) => {
    const host = drawHost(openpyxlBook({ objects: [['picture', 'oneCell'], ['chart', 'oneCell']] }));
    return h.use(host, {}, async (view) => {
      await chartDrawn(view, /North/);
      const g = H.grid(view);
      const [pic, chart] = await shown(view);
      assert.deepEqual([pic.alt, pic.ok, chart.chart, chart.ok], ['Picture', true, true, true]);
      near(pic.w, 200);
      near(chart.h, 100);
      for (const [o, r] of [[pic, 1], [chart, 9]]) {
        const cell = await g.cellXY(r, 4);
        assert.ok(cell.x > o.left && cell.y > o.top && cell.y - o.top < 20, `the object starts in E${r + 1}`);
      }
      const from = { x: pic.left + 20, y: pic.top + 30 };
      await (await drag(view, from, { x: from.x + 70, y: from.y }))();
      near((await shown(view))[0].left, pic.left + 70);
      assert.equal(host.edits.length, 1);
    });
  });

  const SPARKS = [
    { t: 'addSparks', spark: 'line', data: 'B2:C4', at: 'D2:D4' },
    { t: 'addSparks', spark: 'column', data: 'B2:C2', at: 'E2' },
    { t: 'addSparks', spark: 'stacked', data: 'B2:C2', at: 'F2' },
  ];
  test('D13 sparklines are drawn in their cells, follow the numbers, scroll and zoom; a click there goes to the cell', (h) => {
    const host = drawHost(table, { ops: SPARKS });
    return h.use(host, { theme: 'dark' }, async (view) => {
      await view.settle();
      const g = H.grid(view);
      const list = await shown(view);
      assert.deepEqual(list.map((s) => s.alt), ['Line sparkline: 2 numbers, from 10 to 20', 'Line sparkline: 2 numbers, from 11 to 21', 'Line sparkline: 2 numbers, from 12 to 22', 'Column sparkline: 2 numbers, from 10 to 20', 'Win/loss sparkline: 2 numbers, from 10 to 20']);
      for (const s of list) {
        assert.ok(s.ok && !s.chart, s.alt);
        assert.match(s.svg, /<(path d="M|rect )/);
        assert.doesNotMatch(s.svg, /NaN|undefined|Infinity/);
      }
      assert.ok(list[1].y > list[0].y && Math.abs(list[1].x - list[0].x) < 1, 'one below the other');
      assert.ok(list[3].x > list[0].x + list[0].w - 2, 'in the next column');
      // The dark blue of Excel is not readable on the dark page.
      const stroke = /stroke="(#\w{6})"/.exec(list[0].svg)[1];
      assert.ok([1, 3, 5].reduce((n, i) => n + parseInt(stroke.slice(i, i + 2), 16), 0) > 300, stroke);
      await view.page.mouse.click(list[0].left + list[0].w / 2, list[0].top + list[0].h / 2);
      await view.settle();
      assert.equal(await g.nameBox(), 'D2');
      assert.equal(await frame(view), null, 'a sparkline is not an object to move');
      await g.goto('B2');
      await view.page.keyboard.type('50');
      await view.page.keyboard.press('Enter');
      await view.page.waitForFunction(() => [...document.querySelectorAll('.fv-img')].some((e) => e.alt === 'Line sparkline: 2 numbers, from 20 to 50'), { timeout: 10000 });
      const before = (await shown(view))[0];
      await view.page.evaluate(() => document.querySelector('.fv-scroller').dispatchEvent(new WheelEvent('wheel', { deltaY: -100, ctrlKey: true, bubbles: true, cancelable: true })));
      await view.settle();
      const after = (await shown(view))[0];
      assert.ok(after.w > before.w && after.ok, 'the picture grows with the cell');
    });
  });

  test('D18 shapes, lines and text boxes are shown with their text; a click goes to the cell under them', async (h) => {
    for (const theme of ['light', 'dark']) {
      const host = drawHost(SHAPES);
      await h.use(host, { theme }, async (view) => {
        await view.settle();
        await view.page.waitForFunction(() => document.querySelectorAll('.fv-img').length === 9 && [...document.querySelectorAll('.fv-img')].every((e) => e.complete), { timeout: 20000 });
        if (process.env.FS_SHOTS) await view.page.screenshot({ path: `${process.env.FS_SHOTS}/shapes-${theme}.png` });
        const g = H.grid(view);
        const list = await shown(view);
        for (const s of list) {
          assert.ok(s.ok, s.alt);
          assert.doesNotMatch(s.svg, /NaN|undefined|<script/, s.alt);
        }
        const [note, round, oval, arrow, line] = list;
        assert.equal(note.alt, 'Note: Hello <b>world</b> Second line');
        assert.match(note.svg, /Hello &lt;b&gt;world/, 'text is text');
        assert.match(round.svg, /Rounded/);
        assert.match(oval.svg, /fill="#FF0000"/i);
        assert.match(arrow.svg, /rotate\(90deg\)/);
        assert.ok(line.w > 120 && line.h > 0, 'a flat line');
        const open = list.at(-1);
        assert.match(open.svg, /No fill/);
        const color = /font-size: 11pt; color: rgb\((\d+), (\d+), (\d+)\)/.exec(open.svg);
        assert.equal(Number(color[1]) > 120, theme === 'dark', `readable on the page: ${color}`);
        const cell = await g.cellXY(2, 2);
        await view.page.mouse.click(cell.x, cell.y);
        await view.settle();
        assert.equal(await g.nameBox(), 'C3');
        assert.equal(await frame(view), null);
        await view.page.evaluate(() => document.querySelector('.fv-scroller').dispatchEvent(new WheelEvent('wheel', { deltaY: -100, ctrlKey: true, bubbles: true, cancelable: true })));
        await view.settle();
        assert.ok((await shown(view))[1].w > round.w, 'a shape grows with the zoom');
      });
    }
  });

  test('D20 odd shapes: text that looks like a colour stays, characters that XML does not have break nothing, hidden columns hide a shape', async (h) => {
    const box = (n, text, from, to, more = '<a:noFill/>') => `<xdr:twoCellAnchor>${[['from', from], ['to', to]].map(([k, [r, c]]) => `<xdr:${k}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${k}>`).join('')}` +
      `<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="${n + 100}" name="S${n}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"/>${more}</xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`;
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Data');
    table(ws);
    ws.getColumn(5).hidden = true;
    ws.addImage(wb.addImage({ base64: RED, extension: 'png' }), 'A10:B12');
    const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
    const part = 'xl/drawings/drawing1.xml';
    const shapes = box(1, 'Order #112233; done', [1, 1], [3, 3]) + box(2, 'a&#1;b', [4, 1], [6, 3]) + box(3, 'c&#xD800;d', [7, 1], [9, 3]) + box(4, 'hidden', [1, 4], [3, 5], '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>') + box(5, 'last', [10, 2], [12, 4]);
    zip.file(part, (await zip.file(part).async('string')).replace(/<\/xdr:wsDr>/, `${shapes}</xdr:wsDr>`));
    const bytes = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
    await h.use(drawHost(Promise.resolve(bytes)), { theme: 'dark' }, async (view) => {
      await view.settle();
      await view.page.waitForFunction(() => document.querySelector('.fv-img[alt^="S5"]')?.complete, { timeout: 10000 });
      const list = await shown(view);
      const of = (n) => list.find((x) => x.alt.startsWith(`S${n}`));
      assert.match(of(1).svg, /Order #112233; done/);
      for (const n of [1, 2, 3, 5]) assert.ok(of(n).ok, `shape ${n} is drawn`);
      assert.equal(of(4), undefined, 'a shape on hidden columns only is not shown');
      assert.equal(await H.grid(view).nameBox(), 'A1');
    });
  });

  test('D19 copy, cut and paste a chart and a picture; cells are copied and pasted as before; a refused clipboard deletes nothing', (h) => {
    const host = drawHost(table, { ops: [PIC, CHART] });
    return h.use(host, {}, async (view) => {
      await chartDrawn(view, /North/);
      const g = H.grid(view);
      // The clipboard of the page: what a copy event puts on it comes back with the next paste.
      await view.eval(() => {
        window.__clip = new DataTransfer();
        const real = document.execCommand.bind(document);
        document.execCommand = (name) => {
          if (name !== 'copy') return real(name);
          if (window.__refuse) return false;
          const e = new ClipboardEvent('copy', { clipboardData: new DataTransfer(), bubbles: true, cancelable: true });
          document.body.dispatchEvent(e);
          window.__clip = e.clipboardData;
          return true;
        };
      });
      const paste = async () => {
        await view.eval(() => document.querySelector('.fv-scroller').dispatchEvent(new ClipboardEvent('paste', { clipboardData: window.__clip, bubbles: true, cancelable: true })));
        await view.settle();
      };
      const kinds = () => view.eval(() => [...window.__clip.types].sort());
      const [pic] = await shown(view);
      await view.page.mouse.click(pic.left + 10, pic.top + 10);
      await view.page.keyboard.down('Control');
      await view.page.keyboard.press('c');
      await view.page.keyboard.up('Control');
      assert.match(await status(view), /Copied the picture/);
      assert.deepEqual(await kinds(), ['application/x-filestudio-sheet-object', 'text/plain']);
      await paste();
      assert.equal((await shown(view)).filter((x) => x.alt === 'Red square').length, 2);
      assert.match(await status(view), /Inserted the picture\. Red square is selected/);
      const pair = (await shown(view)).filter((x) => x.alt === 'Red square');
      near(pair[1].left - pair[0].left, 12);
      near(pair[1].w, pair[0].w);
      // Cut the chart, paste it at a cell.
      await chartDrawn(view, /North/);
      const chart = (await shown(view)).find((x) => x.chart);
      const press = async (key) => {
        await view.page.keyboard.down('Control');
        await view.page.keyboard.press(key);
        await view.page.keyboard.up('Control');
        await view.settle();
      };
      await view.page.mouse.click(chart.left + 10, chart.top + 10);
      await view.eval(() => { window.__refuse = true; });
      await press('x');
      assert.match(await status(view), /clipboard is not available/);
      assert.ok((await shown(view)).some((x) => x.chart), 'not deleted');
      await view.eval(() => { window.__refuse = false; });
      await press('x');
      assert.ok(!(await shown(view)).some((x) => x.chart));
      await g.goto('B3');
      const to = await g.cellXY(2, 1);
      await paste();
      await chartDrawn(view, /North/);
      const back = (await shown(view)).find((x) => x.chart);
      near(back.w, chart.w);
      assert.ok(back.left < to.x && to.x - back.left < 64 && back.top < to.y && to.y - back.top < 20, 'its corner is in B3');
      assert.equal(host.edits.filter((e) => e.kind !== 'drawing').length, 0, 'no cell changed');
      // The cells again.
      await view.page.keyboard.press('Escape');
      await g.goto('B2');
      await press('c');
      assert.ok(!(await kinds()).includes('application/x-filestudio-sheet-object'));
      await g.goto('A20');
      await paste();
      assert.equal(host.edits.at(-1).kind, 'setCells');
      // An object of another view.
      await view.eval(() => { window.__clip = new DataTransfer(); window.__clip.setData('application/x-filestudio-sheet-object', 'other'); window.__clip.setData('text/plain', 'Logo'); });
      const n = host.edits.length;
      await paste();
      assert.match(await status(view), /only in the view/);
      assert.equal(host.edits.length, n);
    });
  });

  test('D20 Paste transposed with a copied chart pastes the chart as it is; no cell changes', (h) => {
    const host = drawHost(table, { ops: [CHART] });
    return h.use(host, {}, async (view) => {
      await chartDrawn(view, /North/);
      const g = H.grid(view);
      await view.eval(() => {
        let text = '';
        document.execCommand = (name) => {
          if (name !== 'copy') return false;
          const e = new ClipboardEvent('copy', { clipboardData: new DataTransfer(), bubbles: true, cancelable: true });
          document.body.dispatchEvent(e);
          text = e.clipboardData.getData('text/plain');
          return true;
        };
        navigator.clipboard.read = async () => [new ClipboardItem({ 'text/plain': new Blob([text], { type: 'text/plain' }) })];
      });
      const [chart] = await shown(view);
      await view.page.mouse.click(chart.left + 10, chart.top + 10);
      await g.press('c', ['Control']);
      assert.match(await status(view), /Copied the chart/);
      await view.page.keyboard.press('Escape');
      await g.goto('B2');
      await g.press('F10', ['Shift']);
      await pick(view, 'Paste transposed');
      await view.after(200);
      await view.settle();
      assert.equal((await shown(view)).filter((x) => x.chart).length, 2);
      assert.deepEqual(host.edits.filter((e) => e.kind !== 'drawing'), []);
    });
  });

  test('D16 Save as picture: the chart as a PNG in twice its size on white, also from the dark theme', (h) => {
    const host = drawHost(table, { ops: [CHART, PIC] });
    host.saved = [];
    const { receive } = host;
    host.receive = (msg) => (msg.type === 'saveChart' ? (host.saved.push(msg), []) : receive(msg));
    return h.use(host, { theme: 'dark' }, async (view) => {
      await chartDrawn(view, /North/);
      const c = (await shown(view)).find((x) => x.chart);
      await view.page.mouse.click(c.left + 30, c.top + 30, { button: 'right' });
      await view.settle();
      await pick(view, 'Save as picture…');
      const until = Date.now() + 10000;
      while (!host.saved.length && Date.now() < until) await view.settle();
      assert.equal(host.saved[0].name, 'Chart 1');
      assert.match(await status(view), /Choose where to save/);
      const got = await view.eval(async (data) => {
        const img = new Image();
        img.src = `data:image/png;base64,${data}`;
        await img.decode();
        const canvas = document.createElement('canvas');
        [canvas.width, canvas.height] = [img.width, img.height];
        const g = canvas.getContext('2d');
        g.drawImage(img, 0, 0);
        const px = g.getImageData(0, 0, img.width, img.height).data;
        const colours = new Set();
        for (let i = 0; i < px.length; i += 4) colours.add((px[i] << 16) | (px[i + 1] << 8) | px[i + 2]);
        return { w: img.width, h: img.height, corner: [...px.slice(0, 4)], colours: colours.size };
      }, host.saved[0].data);
      near(got.w, c.w * 2, 4);
      near(got.h, c.h * 2, 4);
      assert.deepEqual(got.corner, [255, 255, 255, 255]);
      assert.ok(got.colours > 10, 'the chart is in it');
      // A picture of the sheet has no such entry.
      await view.page.keyboard.press('Escape');
      const p = (await shown(view)).find((x) => !x.chart);
      await view.page.mouse.click(p.left + 30, p.top + 30, { button: 'right' });
      await view.settle();
      assert.ok(!(await labels(view)).includes('Save as picture…'));
    });
  });

  test('D15 sparklines look like in Excel: equal numbers, the highest point before the first one', (h) => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('Data').addRows([[4, 4, 4], [9, 6, 5]]);
    const group = '<x14:sparklineGroup type="column" high="1" first="1"><x14:colorSeries rgb="FF0000FF"/><x14:colorFirst rgb="FF00FF00"/><x14:colorHigh rgb="FFFF0000"/><x14:sparklines><x14:sparkline><xm:f>Data!A1:C1</xm:f><xm:sqref>D1</xm:sqref></x14:sparkline><x14:sparkline><xm:f>Data!A2:C2</xm:f><xm:sqref>D2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>';
    const ext = `<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${group}</x14:sparklineGroups></ext></extLst>`;
    const bytes = wb.xlsx.writeBuffer().then(async (b) => {
      const zip = await require('jszip').loadAsync(b);
      const name = 'xl/worksheets/sheet1.xml';
      zip.file(name, (await zip.file(name).async('string')).replace('</worksheet>', `${ext}</worksheet>`));
      return new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
    });
    return h.use(drawHost(bytes), {}, async (view) => {
      await view.settle();
      const [same, other] = (await shown(view)).map((s) => [...s.svg.matchAll(/<rect [^>]*height="([\d.]+)" fill="([^"]+)"/g)].map((m) => [Number(m[1]), m[2]]));
      assert.ok(same.length === 3 && same.every(([h1]) => h1 > 8), JSON.stringify(same));
      assert.deepEqual(other.map(([, c]) => c), ['#FF0000', '#0000FF', '#0000FF']);
    });
  });

  test('D17 the cell of a sparkline says it to a screen reader; a sparkline without numbers can be cleared too', (h) => {
    const host = drawHost(table, { ops: [...SPARKS, { t: 'addSparks', spark: 'line', data: 'K2:L2', at: 'G2' }] });
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const said = () => view.eval(() => document.getElementById('fv-grid-desc').textContent);
      await g.goto('D2');
      await new Promise((r) => setTimeout(r, 400));
      assert.equal(await said(), 'Line sparkline: 2 numbers, from 10 to 20');
      await g.goto('G2');
      await new Promise((r) => setTimeout(r, 400));
      assert.equal(await said(), '');
      const count = async () => (await host.model()).sparksOf('s1').flatMap((x) => x.items).length;
      assert.equal(await count(), 6);
      const clear = async () => {
        await click(view, 'Insert picture or chart');
        await pick(view, 'Sparklines');
        await view.settle();
        await pick(view, 'Clear sparklines');
        await view.settle();
      };
      await clear();
      assert.equal(await count(), 5);
      await clear();
      assert.match(await status(view), /no sparklines/);
    });
  });

  test('D14 insert sparklines with the menu and its dialog, refusals, clear, undo', (h) => {
    const host = drawHost(table);
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const open = async (kind) => {
        await click(view, 'Insert picture or chart');
        await pick(view, 'Sparklines');
        await view.settle();
        assert.deepEqual(await labels(view), ['Line…', 'Column…', 'Win/loss…', 'Clear sparklines']);
        await pick(view, kind);
        await view.settle();
      };
      const fields = () => view.eval(() => [...document.querySelectorAll('.fv-dialog input')].map((e) => [e.getAttribute('aria-label'), e.value]));
      const set = async (...texts) => {
        await view.eval((t) => document.querySelectorAll('.fv-dialog input').forEach((e, i) => { e.value = t[i]; }), texts);
        await view.page.keyboard.press('Enter');
        await view.settle();
      };
      await g.goto('B2:C4');
      await open('Column…');
      assert.deepEqual(await fields(), [['Cells with the numbers', 'B2:C4'], ['Cells for the sparklines', 'D2:D4']]);
      await set('B2:C4', 'D2:D5');
      assert.match(await status(view), /as many as the rows or the columns/);
      assert.equal((await shown(view)).length, 0);
      await open('Line…');
      await set('B2:C4', '');
      assert.match(await view.eval(() => document.querySelector('.fv-dialog .fv-size-note').textContent), /both ranges/);
      await set('B2:C4', 'D2:D4');
      assert.deepEqual(host.edits.at(-1).op, { t: 'addSparks', spark: 'line', data: 'B2:C4', at: 'D2:D4' });
      assert.equal((await shown(view)).length, 3);
      assert.match(await status(view), /Inserted the sparklines/);
      await g.goto('D3');
      await open('Clear sparklines');
      assert.deepEqual((await shown(view)).map((s) => s.alt), ['Line sparkline: 2 numbers, from 10 to 20', 'Line sparkline: 2 numbers, from 12 to 22']);
      await view.push(...(await host.undo()));
      await view.settle();
      assert.equal((await shown(view)).length, 3);
    });
  });
});
