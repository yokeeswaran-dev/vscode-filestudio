// Conditional formats and lists of values (0.2.5) in the grid: what the host's CellData.cf looks like, rows that are painted
// again after an edit, and the dropdown list of a list validation (button, keys, screen reader).
'use strict';
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const H = require('./harness');

const cfRule = (attrs, inner) => `<cfRule ${attrs}>${inner}</cfRule>`;
const cf = (ref, rule) => `<conditionalFormatting sqref="${ref}">${rule}</conditionalFormatting>`;
const minMax = '<cfvo type="min"/><cfvo type="max"/>';

/** A: scale, B: bar, C: icons, D: icons without values, E: red over 5, F: white bold, G: list; Z1:Z3 = the source of the list. */
async function cfBook(more) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Data');
  for (let c = 1; c <= 8; c++) ws.getColumn(c).width = 12;
  for (let r = 1; r <= 3; r++) for (let c = 1; c <= 5; c++) ws.getCell(r, c).value = r * 5;
  ws.getCell('D3').alignment = { horizontal: 'right' };
  ws.getCell('F1').value = 'dark';
  ws.getCell('G1').value = 'pear';
  ws.getCell('G5').value = 'below';
  ['apple', 'pear', '007'].forEach((v, i) => (ws.getCell(i + 1, 26).value = v));
  more?.(ws);
  const zip = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  const part = 'xl/worksheets/sheet1.xml';
  const rules = [
    cf('A1:A3', cfRule('type="colorScale" priority="1"', `<colorScale>${minMax}<color rgb="FFFF0000"/><color rgb="FF0000FF"/></colorScale>`)),
    cf('B1:B3', cfRule('type="dataBar" priority="2"', `<dataBar>${minMax}<color rgb="FF638EC6"/></dataBar>`)),
    cf('C1:C3', cfRule('type="iconSet" priority="3"', '<iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>')),
    cf('D1:D3', cfRule('type="iconSet" priority="4"', '<iconSet iconSet="3Flags" showValue="0"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>')),
    cf('E1:E4', cfRule('type="cellIs" dxfId="0" priority="5" operator="greaterThan"', '<formula>$A$1</formula>')),
    cf('F1:F2', cfRule('type="notContainsErrors" dxfId="1" priority="6"', '<formula>NOT(ISERROR(F1))</formula>')),
    more ? cf('H1:H300', cfRule('type="containsBlanks" dxfId="0" priority="7"', '<formula>LEN(TRIM(H1))=0</formula>')) : '',
  ].join('');
  const lists = '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="G1:G4 L1:U1"><formula1>$Z$1:$Z$3</formula1></dataValidation></dataValidations>';
  zip.file(part, (await zip.file(part).async('string')).replace(/<pageMargins/, `${rules}${lists}<pageMargins`));
  const styles = (await zip.file('xl/styles.xml').async('string')).replace(
    /<dxfs[^>]*\/>|<dxfs.*?<\/dxfs>/,
    '<dxfs count="2"><dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf><dxf><font><b/><color rgb="FFFFFFFF"/></font><numFmt numFmtId="200" formatCode="0.00"/><fill><patternFill><bgColor rgb="FF203040"/></patternFill></fill></dxf></dxfs>',
  );
  zip.file('xl/styles.xml', styles);
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** The host: the real model, with the stale rows the extension host sends (rowsPatchOf). */
function host(opts = {}) {
  const S = H.renderer('sheet');
  let loading;
  const h = {
    kind: 'sheet', fileName: 'cf.xlsx', log: [], edits: [], requests: [], version: 1, hold: [],
    model: () => (loading ||= (async () => S.workbookToModel(await S.loadWorkbook(new Uint8Array(await cfBook(opts.more)))))()),
    async receive(msg) {
      const m = await h.model();
      if (msg.type === 'log') h.log.push(msg);
      if (msg.type === 'ready') return [{ type: 'init', kind: 'sheet', fileName: h.fileName, meta: m.getMeta(), readOnly: !!opts.readOnly, version: 1, editState: opts.readOnly ? { editable: false, reason: 'test' } : { editable: true, kinds: ['setCells', 'clear', 'sort'] } }];
      if (msg.type === 'getRows') {
        h.requests.push(msg);
        const reply = { type: 'rows', reqId: msg.reqId, sheet: msg.sheet, sheetId: msg.sheetId, version: h.version, start: msg.start, end: msg.end, ...m.getRows(msg.sheet, msg.start, msg.end, msg.c0, msg.c1) };
        if (!h.wait) return [reply];
        h.hold.push(reply);
      }
      if (msg.type === 'getStats') return [{ type: 'stats', reqId: msg.reqId, stats: m.getStats(msg.sheet, msg.ranges) }];
      if (msg.type === 'edit') {
        h.edits.push(msg.intent);
        const plan = S.planEdit(m, msg.intent);
        const change = S.applyEdit(m, plan);
        h.version++;
        const id = plan.sheetId;
        const [start, end] = change.rows;
        const stale = m.conditionalRowsAfter(id, change.rows).filter(({ sheetId, rows: [a, b] }) => sheetId !== id || a < start || b > end).map(({ sheetId, rows: [a, b] }) => ({ sheetId, start: a, end: b, keep: true }));
        const sheets = m.listsAfterEdit(id, change.rows);
        return [{ type: 'editResult', editId: msg.editId, accepted: true, version: h.version, patches: [{ sheetId: id, start, end, ...m.getRows(0, start, end) }], stale, ...(sheets.length ? { sheets } : {}) }];
      }
      return [];
    },
  };
  return h;
}

/** Element and computed looks of the cell at (r, c), found by its place. */
const look = (view, r, c) =>
  view.eval((r, c) => {
    const box = window.__g.cellRect(r, c);
    const el = [...document.querySelectorAll('.fv-c')].find((e) => {
      const b = e.getBoundingClientRect();
      return e.style.display !== 'none' && b.width && Math.abs(b.right - box.r) <= 2 && Math.abs(b.bottom - box.b) <= 2;
    });
    if (!el) return null;
    const css = getComputedStyle(el);
    const rel = (q) => {
      const b = el.querySelector(q)?.getBoundingClientRect();
      return b ? { l: Math.round(((b.left - box.x) / box.w) * 100), r: Math.round(((b.right - box.x) / box.w) * 100), w: b.width, h: b.height } : null;
    };
    return { text: el.textContent, bg: css.backgroundColor, color: css.color, bold: css.fontWeight === '700', bar: rel('.fv-databar'), icon: rel('.fv-cf-icon'), svg: el.querySelector('.fv-cf-icon')?.innerHTML, outline: el.querySelector('.fv-databar') && getComputedStyle(el.querySelector('.fv-databar')).outlineStyle };
  }, r, c);

const list = (view) =>
  view.eval(() => {
    const el = document.querySelector('.fv-list');
    if (!el) return null;
    const at = document.getElementById(el.getAttribute('aria-activedescendant'));
    return { role: el.getAttribute('role'), label: el.getAttribute('aria-label'), focused: document.activeElement === el, items: [...el.querySelectorAll('[role=option]')].map((x) => x.textContent), at: at?.textContent, selected: el.querySelector('[aria-selected=true]')?.textContent };
  });

const altDown = async (page) => {
  await page.keyboard.down('Alt');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.up('Alt');
};

H.suite('sheet: conditional formats and lists (0.2.5)', ({ test }) => {
  for (const theme of ['light', 'dark', 'hc']) {
    test(`fills, fonts, bars and icons are drawn (${theme})`, (h) =>
      h.use(host(), { theme }, async (view) => {
        await H.grid(view).ready();
        assert.deepEqual([(await look(view, 0, 0)).bg, (await look(view, 1, 0)).bg, (await look(view, 2, 0)).bg], ['rgb(255, 0, 0)', 'rgb(128, 0, 127)', 'rgb(0, 0, 255)']);
        const bars = [await look(view, 0, 1), await look(view, 1, 1), await look(view, 2, 1)];
        for (const [i, end] of [10, 50, 90].entries()) assert.ok(bars[i].bar.l <= 2 && Math.abs(bars[i].bar.r - end) <= 3, JSON.stringify(bars[i]));
        assert.equal(bars[0].text, '5');
        assert.equal(bars[0].outline, theme === 'hc' ? 'solid' : 'none');
        const icons = [await look(view, 0, 2), await look(view, 1, 2), await look(view, 2, 2)];
        assert.ok(icons.every((x) => x.icon.l <= 3 && x.icon.w > 10));
        assert.equal(new Set(icons.map((x) => x.svg)).size, 3);
        assert.deepEqual(icons.map((x) => x.text), ['5', '10', '15']);
        const only = await look(view, 2, 3);
        assert.equal(only.text, '');
        assert.ok(only.icon.r >= 93, 'without its value the icon follows the alignment');
        assert.deepEqual([(await look(view, 0, 4))?.bg, (await look(view, 1, 4)).bg], ['rgba(0, 0, 0, 0)', 'rgb(255, 0, 0)']);
        const f = await look(view, 0, 5);
        assert.deepEqual([f.bg, f.color, f.bold, f.text], ['rgb(32, 48, 64)', 'rgb(255, 255, 255)', true, 'dark']);
        assert.equal((await look(view, 1, 5)).bg, 'rgb(32, 48, 64)', 'an empty cell');
      }));
  }

  test('after an edit the other rows keep their look until the new one arrives, then they are painted again', (h) => {
    const ho = host();
    return h.use(ho, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('A1');
      ho.wait = true;
      const before = ho.requests.length;
      await view.page.keyboard.type('20');
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.equal(ho.requests.length, before + 1, 'the block is asked for again, once');
      assert.equal(await view.eval(() => document.querySelectorAll('.fv-loading-rows').length && [...document.querySelectorAll('.fv-loading-rows')].filter((e) => e.offsetParent).length), 0);
      assert.equal((await look(view, 1, 4)).bg, 'rgb(255, 0, 0)');
      ho.wait = false;
      for (const reply of ho.hold.splice(0)) await view.push(reply);
      await view.settle();
      assert.equal((await look(view, 1, 4))?.bg ?? 'rgba(0, 0, 0, 0)', 'rgba(0, 0, 0, 0)', 'E2 is no longer greater than A1');
      assert.deepEqual([(await look(view, 1, 0)).bg, (await look(view, 2, 0)).bg], ['rgb(255, 0, 0)', 'rgb(128, 0, 127)']);
      assert.equal(ho.requests.length, before + 1);
    });
  });

  test('a list of values: button, Alt+Down, keys, the text to type, Escape', (h) => {
    const ho = host();
    return h.use(ho, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      const btn = () => view.eval(() => [...document.querySelectorAll('.fv-list-btn')].filter((e) => e.offsetParent).map((e) => ((b) => ({ x: b.x + b.width / 2, y: b.y + b.height / 2 }))(e.getBoundingClientRect()))[0]);
      await g.goto('A2');
      assert.equal(await btn(), undefined);
      await g.goto('G1');
      const at = await btn();
      await p.mouse.click(at.x, at.y);
      let l = await list(view);
      assert.deepEqual(l, { role: 'listbox', label: 'Values for G1', focused: true, items: ['apple', 'pear', '007'], at: 'pear', selected: 'pear' });
      await p.mouse.click(at.x, at.y);
      assert.equal(await list(view), null, 'a second press closes it');
      await p.mouse.click(at.x, at.y);
      await p.keyboard.press('Escape');
      assert.equal(await list(view), null);
      assert.equal(ho.edits.length, 0);

      await altDown(p);
      await p.keyboard.press('ArrowDown');
      assert.equal((await list(view)).at, '007');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual(ho.edits[0].cells, [[0, 6, "'007"]], 'the text 007 stays a text');
      assert.equal((await look(view, 0, 6)).text, '007');
      assert.equal(await g.nameBox(), 'G1');

      await altDown(p);
      assert.equal((await list(view)).selected, '007');
      await p.keyboard.type('ap');
      assert.equal((await list(view)).at, 'apple');
      await view.eval(() => document.querySelectorAll('.fv-list [role=option]')[1].click());
      await view.settle();
      assert.deepEqual(ho.edits[1].cells, [[0, 6, 'pear']]);

      // an empty cell of the list; a cell without a list keeps the column filter on Alt+Down
      await g.goto('G3');
      await altDown(p);
      l = await list(view);
      assert.deepEqual([l.at, l.selected], ['apple', undefined]);
      await p.keyboard.press('Tab');
      await g.goto('B1');
      await altDown(p);
      assert.equal(await list(view), null);
      assert.ok(await view.eval(() => !!document.querySelector('.fv-filter')));
      await p.keyboard.press('Escape');

      // the list follows its source
      await g.goto('Z1');
      await p.keyboard.type('cherry');
      await p.keyboard.press('Enter');
      await view.settle();
      await g.goto('G1');
      await altDown(p);
      assert.deepEqual((await list(view)).items, ['cherry', 'pear', '007']);
    });
  });

  test('the pointer moves the active item (never two), and the toolbar keeps its place beside a data bar', (h) =>
    h.use(host(), {}, async (view) => {
      await H.grid(view).goto('G1');
      await altDown(view.page);
      const at = await view.eval(() => ((b) => ({ x: b.x + 20, y: b.y + b.height / 2 }))(document.querySelectorAll('.fv-list [role=option]')[2].getBoundingClientRect()));
      await view.page.mouse.move(at.x, at.y);
      await view.settle();
      assert.equal((await list(view)).at, '007');
      const lit = () => view.eval(() => [...document.querySelectorAll('.fv-list [role=option]')].filter((e) => getComputedStyle(e).backgroundColor !== 'rgba(0, 0, 0, 0)').map((e) => e.textContent));
      assert.deepEqual(await lit(), ['007']);
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.equal(await list(view), null);
      const tops = await view.eval(() => ['.fv-toolbar', '.fv-formula-bar', '.fv-grid-host'].map((q) => Math.round(document.querySelector(q).getBoundingClientRect().top)));
      assert.ok(tops[0] < tops[1] && tops[1] < tops[2], `toolbar, formula bar, grid: ${tops}`);
    }));

  test('the list button is always inside the view, and a double press on it opens no editor', (h) => {
    const ho = host({ more: (ws) => (ws.getCell('H1').value = 'neighbour') });
    return h.use(ho, { width: 700, height: 300 }, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      const btn = () =>
        view.eval(() => {
          const right = document.querySelector('.fv-scroller').getBoundingClientRect().left + document.querySelector('.fv-scroller').clientWidth;
          const b = [...document.querySelectorAll('.fv-list-btn')].filter((e) => e.offsetParent).map((e) => e.getBoundingClientRect());
          return { n: b.length, x: b[0]?.x + b[0]?.width / 2, y: b[0]?.y + b[0]?.height / 2, inside: b[0]?.right <= right && b[0]?.left >= 0 };
        });
      await g.goto('L1');
      for (let i = 0; i < 10; i++) {
        const b = await btn();
        assert.deepEqual([b.n, b.inside], [1, true], await g.nameBox());
        await p.keyboard.press('ArrowRight');
        await view.settle();
      }
      // the button moves into the cell while the view is scrolled
      await g.goto('L1');
      const max = await view.eval(() => {
        const sc = document.querySelector('.fv-scroller');
        const c = window.__g.cellRect(0, 11);
        const x = sc.scrollLeft - (sc.getBoundingClientRect().left + sc.clientWidth - c.r);
        sc.scrollLeft = x; // the right edge of L is the edge of the view
        return x;
      });
      await view.settle();
      assert.ok(max > 0);
      assert.equal((await btn()).inside, true);

      await g.goto('G1');
      const b = await btn();
      await p.mouse.click(b.x, b.y, { count: 2 });
      await view.settle();
      assert.equal(await view.eval(() => [...document.querySelectorAll('textarea')].filter((e) => e.offsetParent).length), 0, 'no cell editor');
      assert.equal(await g.nameBox(), 'G1');
      await p.keyboard.press('Escape');
      assert.equal(ho.edits.length, 0);
    });
  });

  test('type-ahead, then a pause: Space chooses the item', (h) => {
    const ho = host();
    return h.use(ho, {}, async (view) => {
      await H.grid(view).goto('G3');
      await altDown(view.page);
      await view.page.keyboard.type('pe');
      const typedAt = await view.eval(() => performance.now());
      await view.page.waitForFunction((t) => performance.now() - t > 1000, {}, typedAt); // the pause the grid measures itself
      await view.page.keyboard.press('Space');
      await view.settle();
      assert.equal(await list(view), null);
      assert.deepEqual(ho.edits[0].cells, [[2, 6, 'pear']]);
    });
  });

  test('a rule on empty cells is painted below the used range too', (h) => {
    const ho = host({ more: () => {} });
    return h.use(ho, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('H9');
      assert.equal((await look(view, 9, 7)).bg, 'rgb(255, 0, 0)');
      await g.goto('H300');
      assert.equal((await look(view, 298, 7)).bg, 'rgb(255, 0, 0)', 'a later block of rows');
      assert.equal(await look(view, 300, 7), null);
      await view.page.keyboard.type('x');
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.notEqual((await look(view, 299, 7)).bg, 'rgb(255, 0, 0)');
      assert.equal((await look(view, 298, 7)).bg, 'rgb(255, 0, 0)');
    });
  });

  test('read-only: no button, no list; the icon is in the description for screen readers', (h) =>
    h.use(host({ readOnly: true }), {}, async (view) => {
      const g = H.grid(view);
      await g.goto('G1');
      assert.equal(await view.eval(() => [...document.querySelectorAll('.fv-list-btn')].filter((e) => e.offsetParent).length), 0);
      await altDown(view.page);
      assert.equal(await list(view), null);
      await g.goto('C3');
      await view.page.waitForFunction(() => {
        const cell = document.getElementById(document.querySelector('.fv-scroller').getAttribute('aria-activedescendant') ?? '');
        return /Icon 3 of 3/.test(document.getElementById(cell?.getAttribute('aria-describedby') ?? '')?.textContent ?? '');
      });
    }));
});
