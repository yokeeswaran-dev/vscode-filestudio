// Webview tests for the CSV view tools (0.2.5): the column filter, sort by several columns, column facts and "Save a copy as".
// The page talks to the REAL extension host code (test/.out/host.js on test/host/fake-vscode.js), so a message that one
// side sends and the other does not understand fails here.
'use strict';
const assert = require('node:assert/strict');
const { vscode, T, host: code, extensionUri, token, tick, writeTmp } = require('../host/load-host');
const H = require('./harness');

let n = 0;
const TEXT = 'name,qty,note\npear,3,red\napple,12,yellow\ncherry,7,red\napple,5,brown\n';

function realHost(text = TEXT, opts = {}) {
  const uri = writeTmp(`tools-${++n}.csv`, text);
  const document = new T.FakeTextDocument(uri, text);
  T.textDocuments.set(uri.toString(), document);
  const panel = T.createPanel();
  new code.TextViewerProvider(extensionUri, 'csv').resolveCustomTextEditor(document, panel, token);
  let at = 0;
  const host = {
    kind: 'csv', fileName: `tools-${n}.csv`, log: [], sent: [], document, panel,
    async receive(msg) {
      if (msg.type === 'log') return void host.log.push(msg) ?? [];
      host.sent.push(msg);
      if (opts.slow && msg.type === 'edit') await tick(opts.slow);
      panel.send(msg);
      // the answers come in their own time: wait until the host is quiet
      for (let quiet = 0, seen = panel.posted.length; quiet < 4; quiet++) {
        await tick(10);
        if (panel.posted.length !== seen) (seen = panel.posted.length), (quiet = 0);
      }
      const out = panel.posted.slice(at);
      at = panel.posted.length;
      for (const m of out) if (opts.readOnly && m.editState) Object.assign(m, { readOnly: true, editState: { editable: false, reason: 'Read-only', kinds: [] } });
      return out;
    },
  };
  return host;
}

const labels = (view) => view.eval(() => [...document.querySelectorAll('.fv-menu-item')].map((e) => e.querySelector('.fv-menu-label').textContent));
async function pick(view, ...names) {
  for (const name of names) {
    await view.eval((t) => [...document.querySelectorAll('.fv-menu-item')].find((e) => e.querySelector('.fv-menu-label').textContent === t).click(), name);
    await view.settle();
  }
}
async function rightClick(view, r, c) {
  const g = H.grid(view);
  await g.ready();
  const xy = await g.cellXY(r, c);
  await g.page.mouse.click(xy.x, xy.y, { button: 'right' });
  await view.settle();
}
const status = (view) => view.eval(() => document.querySelector('.fv-status-msg')?.textContent || '');
const rowHeads = (view) => view.eval(() => [...document.querySelectorAll('.fv-rh')].filter((e) => e.offsetHeight > 0 && e.offsetParent).map((e) => e.textContent.trim()).filter(Boolean).slice(0, 5));
/** The open box: its name, texts, and whether it is inside the panel. */
const box = (view) => view.eval(() => {
  const d = document.querySelector('[role="dialog"].fv-dialog');
  if (!d) return null;
  const r = d.getBoundingClientRect();
  return { label: d.getAttribute('aria-label'), text: d.textContent, fits: r.left >= 0 && r.right <= innerWidth && r.bottom <= innerHeight && d.scrollWidth <= d.clientWidth, focus: d.contains(document.activeElement) };
});

H.suite('csv: filter, sort by several columns, facts, save a copy (0.2.5)', ({ test }) => {
  test('V1 Alt+Down filters like in a workbook: rows go, the status bar says it, the file stays; Clear brings them back', (h) => {
    const host = realHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.goto('C2');
      await p.keyboard.down('Alt');
      await p.keyboard.press('ArrowDown');
      await p.keyboard.up('Alt');
      await view.settle();
      assert.equal((await box(view)).label, 'Filter column C');
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.fv-filter-item')].map((e) => e.querySelector('.fv-filter-value').textContent)), ['Select all', 'brown', 'red', 'yellow']);
      await view.eval(() => document.querySelector('.fv-filter-item input[data-value="red"]').click());
      await p.keyboard.press('Enter');
      await view.settle();
      assert.deepEqual((await rowHeads(view)).slice(0, 3), ['1', '3', '5'], 'rows 2 and 4 are hidden');
      assert.match(await view.eval(() => document.querySelector('.fv-status-filter').textContent), /Filtered: column C, 2 rows hidden/);
      assert.equal(host.document.getText(), TEXT);

      // an edit over hidden rows is not sent
      await g.goto('A3');
      await p.keyboard.down('Shift');
      await p.keyboard.press('ArrowDown');
      await p.keyboard.up('Shift');
      await p.keyboard.press('Delete');
      await view.settle();
      assert.match(await status(view), /rows hidden by the filter/);
      assert.equal(host.sent.filter((m) => m.type === 'edit').length, 0);

      // a cell edit keeps the filter; a sort of the file by its rows is refused first
      await rightClick(view, 2, 0);
      assert.ok((await labels(view)).includes('Clear filter') === false, 'column A has no filter');
      await p.keyboard.press('Escape');
      await g.goto('A3');
      await p.keyboard.type('fig');
      await p.keyboard.press('Enter');
      await view.settle();
      assert.match(host.document.getText(), /fig,12/);
      assert.match(await view.eval(() => document.querySelector('.fv-status-filter').textContent), /2 rows hidden/);

      await view.eval(() => document.querySelector('.fv-status-filter').click());
      await view.settle();
      assert.deepEqual((await rowHeads(view)).slice(0, 5), ['1', '2', '3', '4', '5']);
    });
  });

  test('V2 the filter ends when the rows change, on both sides', (h) => {
    const host = realHost();
    return h.use(host, {}, async (view) => {
      await rightClick(view, 1, 0);
      await pick(view, 'Filter…');
      await view.eval(() => document.querySelector('.fv-filter-item input[data-value="apple"]').click());
      await view.page.keyboard.press('Enter');
      await view.settle();
      await rightClick(view, 1, 0);
      await pick(view, 'Rows', 'Duplicate 1 row');
      assert.deepEqual((await rowHeads(view)).slice(0, 5), ['1', '2', '3', '4', '5']);
      assert.equal(await view.eval(() => document.querySelector('.fv-status-filter').hidden), true);
      await rightClick(view, 1, 0);
      await pick(view, 'Column facts…');
      assert.match((await box(view)).text, /Rows \(without row 1\)5/);
    });
  });

  test('V3 sort by several columns: the columns of the selection are filled in; add, remove, order, header', (h) => {
    const host = realHost();
    return h.use(host, { width: 320, height: 420 }, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.goto('A2');
      await p.keyboard.down('Shift');
      await p.keyboard.press('ArrowRight');
      await p.keyboard.up('Shift');
      await view.settle();
      await rightClick(view, 1, 0);
      await pick(view, 'Sort by several columns…');
      const levels = () => view.eval(() => [...document.querySelectorAll('.fv-sort-level')].map((row) => [...row.querySelectorAll('select')].map((s) => s.selectedOptions[0].textContent)));
      assert.deepEqual(await levels(), [['A: name', 'A to Z'], ['B: qty', 'A to Z']]);
      const b = await box(view);
      assert.equal(b.fits, true);
      assert.equal(b.focus, true);
      const click = (text) => view.eval((t) => [...document.querySelectorAll('.fv-sort button')].find((e) => e.textContent === t).click(), text);
      await click('Add a column');
      assert.deepEqual((await levels())[2], ['C: note', 'A to Z']);
      await view.eval(() => document.querySelectorAll('.fv-sort-level')[2].querySelector('button').click());
      assert.equal((await levels()).length, 2);
      assert.equal((await box(view)).focus, true, 'the focus stays in the box');
      await view.eval(() => (document.querySelectorAll('.fv-sort-order')[1].value = 'd'));
      // Tab goes round in the box
      await view.eval(() => document.querySelector('.fv-sort-col').focus());
      await p.keyboard.down('Shift');
      await p.keyboard.press('Tab');
      await p.keyboard.up('Shift');
      assert.equal(await view.eval(() => document.activeElement.textContent), 'Cancel');
      await click('Sort');
      await view.settle();
      assert.equal(host.document.getText(), 'name,qty,note\napple,12,yellow\napple,5,brown\ncherry,7,red\npear,3,red\n');
      assert.equal(await status(view), 'Sorted by 2 columns. Row 1 stays on top.');
    });
  });

  test('V4 facts: numbers of the column, Escape closes the box and the grid has the focus; a narrow panel, high contrast', (h) => {
    const host = realHost();
    return h.use(host, { width: 300, height: 380, theme: 'hc' }, async (view) => {
      await rightClick(view, 1, 1);
      await pick(view, 'Column facts…');
      const b = await box(view);
      assert.equal(b.label, 'Column B: qty');
      assert.equal(b.fits, true);
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.fv-facts-list dd')].map((e) => e.textContent)), ['4', '4', '0', '4', '4', '27', '6.75', '3', '12']);
      await view.page.keyboard.press('Escape');
      await view.settle();
      assert.equal(await box(view), null);
      assert.equal(await view.eval(() => document.activeElement.getAttribute('role') === 'grid' || document.activeElement.classList.contains('fv-scroller')), true);
    });
  });

  test('V5 a read-only file: filter, facts and Save a copy as work, nothing that changes the file is offered', (h) => {
    const host = realHost(TEXT, { readOnly: true });
    return h.use(host, {}, async (view) => {
      await rightClick(view, 1, 1);
      assert.deepEqual(await labels(view), ['Copy', 'Filter…', 'Column facts…', 'Save a copy as']);
      const target = writeTmp(`out-${n}.json`, '');
      T.saveDialog.answer = () => target;
      await pick(view, 'Save a copy as', 'JSON (.json)…');
      await view.after(200);
      assert.equal(JSON.parse(require('node:fs').readFileSync(target.fsPath, 'utf8'))[1].qty, 12);
      assert.equal(host.document.getText(), TEXT);
    });
  });

  test('V9 number the rows and fill empty cells, from the menus to the text', (h) => {
    const host = realHost('name,qty\npear,3\n,4\nfig,\n');
    const isText = async (view, want) => {
      for (let i = 0; i < 100 && host.document.getText() !== want; i++) await view.after(30);
      assert.equal(host.document.getText(), want);
      await view.settle();
    };
    return h.use(host, {}, async (view) => {
      await rightClick(view, 2, 0);
      await pick(view, 'Fill empty cells', 'With the value above');
      await isText(view, 'name,qty\npear,3\npear,4\nfig,\n');
      assert.equal(await status(view), 'Filled the empty cells.');
      await rightClick(view, 3, 1);
      await pick(view, 'Fill empty cells', 'With a text…');
      const seen = await box(view);
      assert.deepEqual([seen.label, seen.fits, seen.focus], ['Fill empty cells with', true, true]);
      await view.page.keyboard.type('none, yet');
      await view.page.keyboard.press('Enter');
      await isText(view, 'name,qty\npear,3\npear,4\nfig,"none, yet"\n');
      await rightClick(view, 1, 0);
      await pick(view, 'Rows', 'Number the rows…');
      assert.deepEqual((await box(view)).label, 'Number the rows');
      await view.page.keyboard.press('Enter');
      await isText(view, 'No.,name,qty\n1,pear,3\n2,pear,4\n3,fig,"none, yet"\n');
      assert.equal(await status(view), 'Numbered the rows in a new first column.');
    });
  });

  test('V10 find by regular expression: matches; a pattern that could run for ever is refused at once', (h) => {
    const host = realHost(`code\nAB-12\nab-7\n${'a'.repeat(40)}b\n`);
    const said = (view, want) => view.page.waitForFunction((want) => { const count = document.querySelector('.fv-find-count'); return new RegExp(want).test(`${count.textContent}: ${count.title}`); }, { timeout: 5000, polling: 30 }, want);
    return h.use(host, {}, async (view) => {
      await H.grid(view).ready();
      await view.eval(() => document.querySelector('.fv-scroller').focus());
      await view.page.keyboard.down('Control');
      await view.page.keyboard.press('f');
      await view.page.keyboard.up('Control');
      await view.eval(() => document.querySelector('.fv-find [aria-label="Use regular expression"]').click());
      await view.eval(() => document.querySelector('.fv-find input').focus());
      await view.page.keyboard.type('^ab-\\d+$');
      await said(view, '^(1 of )?2\\b');
      await view.eval(() => document.querySelector('.fv-find input').select());
      await view.page.keyboard.type('(a+)+$');
      await said(view, '^Invalid: .*could take too long');
    });
  });

  test('V6 a filtered range: copy and the status bar leave the hidden rows out; Remove duplicate rows is not sent', (h) => {
    const host = realHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await rightClick(view, 1, 2);
      await pick(view, 'Filter…');
      await view.eval(() => document.querySelector('.fv-filter-item input[data-value="red"]').click());
      await p.keyboard.press('Enter');
      await view.settle();
      await g.goto('A3');
      await p.keyboard.down('Shift');
      for (const key of ['ArrowRight', 'ArrowDown']) await p.keyboard.press(key);
      await p.keyboard.up('Shift');
      await view.after(400);
      assert.equal((await g.copy()).text, 'apple\t12\r\napple\t5');
      assert.match(await view.eval(() => document.querySelector('.fv-status-stats').textContent), /Sum: 17Average/);
      await rightClick(view, 2, 0);
      await pick(view, 'Rows', 'Remove duplicate rows…');
      assert.match(await status(view), /rows hidden by the filter/);
      assert.equal(host.sent.filter((m) => m.type === 'edit').length, 0);
    });
  });

  test('V7 the file is shown again while a filter is on its way: no side has a filter then', (h) => {
    const host = realHost();
    const { receive } = host;
    let again = false;
    host.receive = async (msg) => {
      if (msg.type === 'filter' && msg.keep && !again) {
        again = true;
        host.panel.send({ type: 'ready' }); // the host posts an init before it reads the filter
        await tick(50);
      }
      return receive(msg);
    };
    return h.use(host, {}, async (view) => {
      await rightClick(view, 1, 2);
      await pick(view, 'Filter…');
      await view.eval(() => document.querySelector('.fv-filter-item input[data-value="red"]').click());
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.equal(again, true);
      assert.deepEqual((await rowHeads(view)).slice(0, 5), ['1', '2', '3', '4', '5']);
      await rightClick(view, 1, 0);
      await pick(view, 'Column facts…');
      assert.match((await box(view)).text, /Rows \(without row 1\)4/);
    });
  });

  /** @param {string[]} keys the last one with Ctrl */
  const ctrl = async (view, key) => {
    await view.page.keyboard.down('Control');
    await view.page.keyboard.press(key);
    await view.page.keyboard.up('Control');
    await view.settle();
  };
  /** Ctrl+V needs the real clipboard: the paste event gets what the grid copied last. */
  const pasteText = (view, text) => view.eval((t) => {
    const dt = new DataTransfer();
    dt.setData('text/plain', t);
    document.activeElement.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
  }, text).then(() => view.settle());

  test('V9 cut and paste moves the cells as one edit; the dashed border goes; Escape and another edit end the cut', (h) => {
    const host = realHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.ready();
      await g.goto('A2');
      await p.keyboard.down('Shift');
      await p.keyboard.press('ArrowDown');
      await p.keyboard.up('Shift');
      await ctrl(view, 'KeyX');
      assert.match(await status(view), /^Cut A2:A3\. Select the new place/);
      await g.goto('E5');
      await pasteText(view, 'pear\napple');
      assert.equal(host.document.getText(), 'name,qty,note\n,3,red\n,12,yellow\ncherry,7,red\napple,5,brown\n'.replace('cherry,7,red\napple,5,brown\n', 'cherry,7,red\napple,5,brown,,pear\n,,,,apple\n'));
      assert.match(await status(view), /Moved the cells to E5:E6/);
      assert.deepEqual(host.sent.filter((m) => m.type === 'edit').map((m) => m.intent.kind), ['moveCells']);
      assert.equal(await view.eval(() => document.querySelector('.fv-namebox').value), 'E5:E6');
      // after the move the same text pastes as a copy
      await g.goto('F1');
      await pasteText(view, 'pear\napple');
      assert.equal(host.sent.filter((m) => m.type === 'edit').at(-1).intent.kind, 'setCells');
      // Escape: a copy only
      await g.goto('B2');
      await ctrl(view, 'KeyX');
      await p.keyboard.press('Escape');
      await g.goto('G1');
      await pasteText(view, '3');
      assert.match(host.document.getText(), /\n,3,red/);
    });
  });

  test('V10 cut from the menu; rows that a filter hides are not moved', (h) => {
    const host = realHost();
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await rightClick(view, 1, 2);
      await pick(view, 'Filter…');
      await view.eval(() => document.querySelector('.fv-filter-item input[data-value="red"]').click());
      await view.page.keyboard.press('Enter');
      await view.settle();
      await rightClick(view, 2, 0);
      assert.ok((await labels(view)).includes('Cut'));
      await pick(view, 'Cut');
      assert.match(await status(view), /^Cut A3\./);
      await g.goto('D1');
      await pasteText(view, 'apple');
      assert.match(host.document.getText(), /^name,qty,note,apple\npear,3,red\n,12,yellow\n/);
      await g.goto('A3');
      await view.page.keyboard.down('Shift');
      for (const key of ['ArrowRight', 'ArrowDown']) await view.page.keyboard.press(key);
      await view.page.keyboard.up('Shift');
      const text = host.document.getText();
      await ctrl(view, 'KeyX');
      await g.goto('F5');
      await pasteText(view, '\t12\napple\t5');
      assert.match(await status(view), /rows hidden by the filter/);
      assert.equal(host.document.getText(), text);
    });
  });

  test('V11 values typed fast below and beside the data: the table grows and none is lost', (h) => {
    const host = realHost('a\nb\n');
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await g.goto('A3');
      for (const key of ['KeyC', 'KeyD', 'KeyE', 'KeyF', 'KeyG']) {
        await p.keyboard.press(key);
        await p.keyboard.press('Enter');
      }
      await p.keyboard.press('KeyH');
      await p.keyboard.press('Tab');
      await p.keyboard.press('KeyI');
      await p.keyboard.press('Enter');
      for (let i = 0; i < 100 && !/i/.test(host.document.getText()); i++) await view.after(50);
      assert.equal(host.document.getText(), 'a\nb\nc\nd\ne\nf\ng\nh,i\n');
    });
  });

  for (const at of ['A7000', 'A1']) {
    test(`V12 a large change, and values typed before it is done (${at}): none is lost`, (h) => {
      const host = realHost('a,b\n'.repeat(3000), { slow: 400 });
      return h.use(host, {}, async (view) => {
        const g = H.grid(view);
        const p = view.page;
        await g.goto(at);
        await view.eval((t) => {
          const dt = new DataTransfer();
          dt.setData('text/plain', t);
          document.activeElement.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
        }, Array.from({ length: 2500 }, (_, i) => `r${i}`).join('\n'));
        await p.keyboard.press('ArrowRight');
        for (const key of ['KeyC', 'KeyD', 'KeyE', 'KeyF']) {
          await p.keyboard.press(key);
          await p.keyboard.press('Enter');
        }
        await p.keyboard.press('KeyG'); // the box stays open while the grid is drawn again
        for (let i = 0; i < 100 && !/r3,f/.test(host.document.getText()); i++) await view.after(50);
        await p.keyboard.press('KeyH');
        await p.keyboard.press('Enter');
        for (let i = 0; i < 60 && !/gh/.test(host.document.getText()); i++) await view.after(50);
        assert.match(host.document.getText(), /r0,c\nr1,d\nr2,e\nr3,f\nr4,gh\nr5/);
      });
    });
  }

  test('V13 a picture pasted after an empty cell was cut changes nothing', (h) => {
    const host = realHost('a,b\n1,\n3,4\n');
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('B2');
      await ctrl(view, 'KeyX');
      await g.goto('A3');
      const paste = (picture) => view.eval((picture) => {
        const dt = new DataTransfer();
        if (picture) dt.items.add(new File([new Uint8Array([1])], 'x.png', { type: 'image/png' }));
        document.activeElement.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
      }, picture).then(() => view.settle());
      await paste(true);
      assert.equal(host.document.getText(), 'a,b\n1,\n3,4\n');
      assert.match(await status(view), /no text or table/);
      await paste(false);
      assert.equal(host.document.getText(), 'a,b\n1,\n,4\n', 'the empty cell itself still moves');
    });
  });

  test('V14 Paste of the cell menu: a picture after an empty cell was cut changes nothing', (h) => {
    const host = realHost('a,b\n1,\n3,4\n');
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      await g.goto('B2');
      await ctrl(view, 'KeyX');
      await view.eval(() => {
        navigator.clipboard.read = async () => [new ClipboardItem({ 'image/png': new Blob([new Uint8Array([1])], { type: 'image/png' }) })];
      });
      await rightClick(view, 2, 0);
      await pick(view, 'Paste');
      await view.after(200);
      assert.equal(host.document.getText(), 'a,b\n1,\n3,4\n');
      assert.match(await status(view), /no text or table/);
    });
  });

  test('V8 a long file: Ctrl+Down goes over an empty cell in a hidden row', (h) => {
    const lines = Array.from({ length: 40000 }, (_, i) => `${i === 30000 ? '' : i},${i > 29000 && i < 31000 ? 'b' : 'a'}`);
    const host = realHost('n,kind\n' + lines.join('\n') + '\n');
    return h.use(host, {}, async (view) => {
      const g = H.grid(view);
      const p = view.page;
      await rightClick(view, 1, 1);
      await pick(view, 'Filter…');
      await view.eval(() => document.querySelector('.fv-filter-item input[data-value="b"]').click()); // row 30002 is "b"
      await p.keyboard.press('Enter');
      await view.settle();
      await g.goto('A3');
      await p.keyboard.down('Control');
      await p.keyboard.press('ArrowDown');
      await p.keyboard.up('Control');
      const name = () => view.eval(() => document.querySelector('.fv-namebox').value);
      for (let i = 0; i < 100 && (await name()) === 'A3'; i++) await view.after(100);
      assert.equal(await name(), 'A40001');
    });
  });
});
