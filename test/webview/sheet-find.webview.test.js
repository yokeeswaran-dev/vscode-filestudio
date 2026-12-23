// 0.2.2 S4 part B: the S5a xlsx Find bar options against the REAL host answers. The page talks to the real
// SheetEditorProvider (src/viewerProvider.ts, through test/host/fake-vscode.js): find, getRows, edits, all answered by the
// host code that ships. Only the init's edit state is changed, to the P4 kinds (part A turns them on; the reads answer
// here because FILESTUDIO_TEST_P4_KINDS=1 with the test API, the same switch as test/host/sheet-find.test.js).
'use strict';
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const H = require('./harness');
const { T, host: real, extensionUri, token, writeTmp, waitFor } = require('../host/load-host');

real.createTestApi();
process.env.FILESTUDIO_TEST_P4_KINDS = '1';

const P4_KINDS = [
  'setCells', 'clear', 'insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'sort', 'replaceAll', 'style', 'merge', 'unmerge', 'resize',
  'sheetAdd', 'sheetRename', 'sheetDelete', 'sheetDuplicate', 'sheetMove', 'sheetHide', 'tabColor',
];

async function book() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Data');
  ws.getRow(1).values = ['name', 'qty', 'note'];
  ws.getRow(2).values = ['hello', 5, 'red'];
  ws.getRow(3).values = ['Hello world', null, 'red'];
  ws.getCell('B3').value = { formula: 'B2*2', result: 10 };
  wb.addWorksheet('Two').getCell('A1').value = 'two hello';
  return Buffer.from(await wb.xlsx.writeBuffer());
}

let counter = 0;
/** 20,000 x 3 cells, 400 times "needle": a search takes more than one time slice. */
async function bigBook() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Data');
  for (let r = 1; r <= 20000; r++) ws.getRow(r).values = [`v${r}`, r, r % 50 ? 'x' : 'needle'];
  return Buffer.from(await wb.xlsx.writeBuffer());
}

/**
 * A harness host that forwards every message to a real SheetEditorProvider and returns the host's answers to it. `free`: a
 * find is answered when the host answers, as in VS Code; the harness does not hold back the next message until then.
 */
async function realHost(bytes, { free = false } = {}) {
  const uri = writeTmp(`wv-find${++counter}.xlsx`, bytes ?? (await book()));
  const provider = new real.SheetEditorProvider(extensionUri);
  const doc = provider.openCustomDocument(uri, {}, token);
  const panel = T.createPanel();
  provider.resolveCustomEditor(doc, panel, token);
  const answerOf = (msg) => (m) =>
    msg.type === 'ready' ? m.type === 'init'
    : msg.type === 'edit' ? m.type === 'editResult' && m.editId === msg.editId
    : msg.type === 'find' ? m.type === 'findResult' && m.reqId === msg.reqId
    : msg.type === 'filter' ? m.type === 'filterResult' && m.reqId === msg.reqId
    : msg.type === 'getRows' ? m.type === 'rows' && m.reqId === msg.reqId
    : msg.type === 'getStats' ? m.type === 'stats' && m.reqId === msg.reqId
    : false;
  const host = {
    kind: 'sheet',
    fileName: 'find.xlsx',
    log: [],
    finds: [],
    filters: [],
    page: undefined,
    doc,
    async receive(msg) {
      if (msg.type === 'log') {
        host.log.push(msg);
        return [];
      }
      if (msg.type === 'find') host.finds.push(msg);
      if (msg.type === 'filter') host.filters.push(msg);
      const from = panel.posted.length;
      panel.send(msg);
      const done = answerOf(msg);
      if (free && msg.type === 'find') {
        void waitFor(() => panel.posted.find(done), 15000, 'findResult').then((m) => host.page.evaluate((x) => window.__fsDeliver([x]), m));
        return [];
      }
      if (!['ready', 'edit', 'find', 'filter', 'getRows', 'getStats'].includes(msg.type)) return [];
      await waitFor(() => panel.posted.slice(from).some(done), 15000, `the answer to ${msg.type}`);
      return panel.posted.slice(from).map((m) => (m.type === 'init' ? { ...m, editState: { editable: true, kinds: P4_KINDS } } : m));
    },
  };
  return host;
}

const ctrlKey = async (p, key) => {
  await p.keyboard.down('Control');
  await p.keyboard.press(key);
  await p.keyboard.up('Control');
};
const count = (view) => view.eval(() => document.querySelector('.fv-find-count').textContent);

H.suite('xlsx Find bar against the real host (0.2.2 S4 part B)', ({ test }) => {
  test('values, formulas and all sheets: counts and the next match come from the host; Replace all changes the cells', (h) =>
    realHost().then((host) =>
      h.use(host, {}, async (view) => {
        const g = H.grid(view);
        const p = view.page;
        await g.goto('A1');
        await ctrlKey(p, 'f');
        await view.settle();
        await p.keyboard.type('hello');
        await H.sleep(300);
        await view.settle();
        assert.equal(await count(view), '2 found');
        await p.keyboard.press('Enter');
        await view.settle();
        assert.equal(await g.nameBox(), 'A2');
        // formulas: B2 is in the formula of B3, not in any value
        await view.eval(() => {
          const box = document.querySelector('.fv-find input[aria-label="Find"]');
          box.focus();
          box.select();
        });
        await p.keyboard.type('B2');
        await H.sleep(300);
        await view.settle();
        assert.equal(await count(view), 'No results');
        await view.eval(() => document.querySelector('.fv-find button[aria-label="Search formulas"]').click());
        await H.sleep(300);
        await view.settle();
        assert.equal(await count(view), '1 found');
        assert.equal(host.finds[host.finds.length - 1].query.lookIn, 'formulas');
        await view.eval(() => document.querySelector('.fv-find button[aria-label="Search formulas"]').click());
        // all sheets: the third match is on sheet Two
        await view.eval(() => {
          const box = document.querySelector('.fv-find input[aria-label="Find"]');
          box.focus();
          box.select();
        });
        await p.keyboard.type('hello');
        await view.eval(() => document.querySelector('.fv-find button[aria-label="Search all sheets"]').click());
        await H.sleep(300);
        await view.settle();
        assert.equal(await count(view), '1 of 3', 'A2 (active) is the first of 3');
        await g.goto('A3');
        await view.eval(() => document.querySelector('.fv-find input[aria-label="Find"]').focus());
        await p.keyboard.press('Enter');
        await view.settle();
        assert.equal(await g.activeTab(), 'Two', 'the next match is on the next sheet');
        assert.equal(await g.nameBox(), 'A1');
        // Replace all (one edit) through the real host
        await view.eval(() => document.querySelector('.fv-find button[aria-label="Search all sheets"]').click());
        await g.clickTab('Data');
        await ctrlKey(p, 'h');
        await view.settle();
        await view.eval(() => {
          const box = document.querySelector('.fv-find input[aria-label="Find"]');
          box.focus();
          box.select();
        });
        await p.keyboard.type('red');
        await H.sleep(300);
        await view.settle();
        assert.equal(await count(view), '2 found');
        await view.eval(() => document.querySelector('.fv-find input[aria-label="Replace with"]').focus());
        await p.keyboard.type('green');
        await view.eval(() => document.querySelector('.fv-find button[aria-label="Replace all"]').click());
        await H.sleep(300);
        await view.settle();
        const edits = (await view.posted('edit')).map((m) => m.intent);
        assert.deepEqual(edits[edits.length - 1], { kind: 'replaceAll', query: { scope: 's1', text: 'red', matchCase: false, regex: false, wholeCell: false, lookIn: 'values' }, replace: 'green' });
        assert.equal(host.doc.versions.version, 1, 'the host applied it');
        assert.equal(await count(view), 'No results', 'the host finds no "red" any more');
      }),
    ));

  test('a search that takes several slices: Enter while it counts, and F3 with the bar closed, both move and count', (h) =>
    bigBook()
      .then((bytes) => realHost(bytes, { free: true }))
      .then((host) =>
        h.use(host, {}, async (view) => {
          real.xlsxFindTuning.sliceMs = 1;
          try {
            const g = H.grid(view);
            const p = view.page;
            host.page = p;
            const until = async (text) => {
              for (let i = 0; i < 100 && (await count(view)) !== text; i++) await H.sleep(100);
              assert.equal(await count(view), text);
            };
            await g.goto('A1');
            await ctrlKey(p, 'f');
            await view.settle();
            await p.keyboard.type('needle');
            await H.sleep(165);
            await p.keyboard.press('Enter');
            await until('1 of 400');
            assert.equal(await g.nameBox(), 'C50');
            await p.keyboard.press('Escape');
            await view.settle();
            await p.keyboard.press('F3');
            await until('2 of 400');
            assert.equal(await g.nameBox(), 'C100');
            // Enter before the count was even asked for
            await view.eval(() => document.querySelector('.fv-find input[aria-label="Find"]').select());
            await p.keyboard.type('v2000');
            await p.keyboard.press('Enter');
            await until('1 of 2');
            assert.equal(await g.nameBox(), 'A2000');
          } finally {
            real.xlsxFindTuning.sliceMs = 12;
          }
        }),
      ));

  test("wildcards as in Excel: the count and Replace of one cell follow the host; Replace all reports the host's own count", (h) => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Data');
    for (const v of ['top', 'abcabcd', 'a*c', 'abc', 'abc']) ws.addRow([v]);
    ws.autoFilter = 'A1:A4';
    ws.getRow(4).hidden = true;
    return wb.xlsx
      .writeBuffer()
      .then((bytes) => realHost(Buffer.from(bytes)))
      .then((host) =>
        h.use(host, {}, async (view) => {
          const g = H.grid(view);
          const p = view.page;
          await g.goto('A2');
          await ctrlKey(p, 'h');
          await view.settle();
          await view.eval(() => document.querySelector('.fv-find input[aria-label="Find"]').focus());
          await p.keyboard.type('a*c');
          await H.sleep(300);
          await view.settle();
          assert.equal(await count(view), '1 of 3', 'the row hidden by the filter is not counted');
          await view.eval(() => document.querySelector('.fv-find input[aria-label="Replace with"]').focus());
          await p.keyboard.type('x');
          await p.keyboard.press('Enter');
          await H.sleep(300);
          await view.settle();
          assert.deepEqual((await view.posted('edit')).map((m) => m.intent.cells), [[[1, 0, 'xxd']]], 'each a...c, as in Excel');
          assert.equal(await g.nameBox(), 'A3');
          await view.eval(() => document.querySelector('.fv-find button[aria-label="Replace all"]').click());
          await H.sleep(300);
          await view.settle();
          assert.equal(await view.eval(() => document.querySelector('.fv-status-msg').textContent), 'Replaced in 2 cells.');
        }),
      );
  });

  test('filter with a cut value list: unticking a value keeps the rows of the values that are not listed', (h) => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Data');
    for (const v of ['h', 'a', 'b', 'c', 'd', 'e']) ws.addRow([v]);
    return wb.xlsx
      .writeBuffer()
      .then((bytes) => realHost(Buffer.from(bytes)))
      .then((host) =>
        h.use(host, {}, async (view) => {
          real.xlsxFindTuning.maxValues = 3;
          try {
            const g = H.grid(view);
            const p = view.page;
            const open = async () => {
              await p.keyboard.down('Alt');
              await p.keyboard.press('ArrowDown');
              await p.keyboard.up('Alt');
              await view.settle();
              return view.eval(() => [...document.querySelectorAll('.fv-filter label')].map((l) => `${l.textContent}${l.querySelector('input').checked ? '+' : '-'}`));
            };
            const pick = (text) => view.eval((t) => [...document.querySelectorAll('.fv-filter label')].find((l) => l.textContent === t).querySelector('input').click(), text);
            const ok = async () => {
              await view.eval(() => [...document.querySelectorAll('.fv-filter button')].find((b) => b.textContent === 'OK').click());
              await view.settle();
              await g.ready();
            };
            const rows = () => view.eval(() => ['2', '3', '4', '5', '6'].filter((r) => !!window.__g.hdr('row', r)).join(''));
            await g.goto('A1');
            assert.deepEqual(await open(), ['Select all+', 'a (1)+', 'b (1)+', 'c (1)+', '(Values not listed)+']);
            await pick('a (1)');
            await ok();
            assert.deepEqual(host.filters[1].drop, ['a']);
            assert.equal(await rows(), '3456');
            assert.deepEqual(await open(), ['Select all-', 'a (1)-', 'b (1)+', 'c (1)+', '(Values not listed)+'], 'the dialog shows the filter again');
            await pick('(Values not listed)');
            await ok();
            assert.deepEqual(host.filters[3].keep, ['b', 'c']);
            assert.equal(await rows(), '34');
          } finally {
            real.xlsxFindTuning.maxValues = 10_000;
          }
        }),
      );
  });
});
