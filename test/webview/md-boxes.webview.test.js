// Markdown (0.2.5) with the REAL extension host code: the list of broken links, the front matter form, rows of a table sorted,
// cells of a spreadsheet pasted as a table.
'use strict';
const assert = require('node:assert/strict');
const { T, writeTmp, callsOf } = require('../host/load-host');
const H = require('./harness');
const { realHost } = require('./md-real-host');

const hooks = { before: async (pg) => pg.evaluateOnNewDocument(() => { window.__fsTestHooks = {}; }), ignoreErrors: /HTTP 404|ERR_FILE_NOT_FOUND/ };
const SHOWN = { wysiwyg: '.md-wysiwyg:not([hidden]) .ProseMirror', text: '.md-text:not([hidden]) .cm-content' };
const modes = async (v, mode) => {
  await v.page.click(`.md-mode-btn[data-mode="${mode}"]`);
  await v.page.waitForSelector(SHOWN[mode], { timeout: 20000 });
  await v.page.waitForFunction(() => !document.querySelector('.md-tools-btn').disabled, { timeout: 20000, polling: 30 });
  await v.settle();
};
let n = 0;
async function open(h, text, mode, fn, view = {}) {
  T.reset();
  const host = realHost(`boxes-${++n}.md`, text);
  await h.use(host, { ...hooks, ...view }, async (v) => {
    if (mode) await modes(v, mode);
    await fn(v, host);
  });
}
const isText = async (v, host, text) => {
  for (let i = 0; i < 100 && host.document.getText() !== text; i++) await v.after(40);
  assert.equal(host.document.getText(), text);
  await v.settle();
};
const caret = (v, needle) =>
  v.eval((needle) => {
    const t = window.__fsTestHooks;
    if (!document.querySelector('.md-text').hidden) {
      const { view } = t.mdt;
      view.dispatch({ selection: { anchor: view.state.doc.toString().indexOf(needle) + needle.length } });
      return view.focus();
    }
    const view = t.mdw.editor.action((ctx) => ctx.get(t.mdw.mw.core.editorViewCtx));
    let at = -1;
    view.state.doc.descendants((n, pos) => { if (at < 0 && n.isText && n.text.includes(needle)) at = pos + n.text.indexOf(needle) + needle.length; });
    view.dispatch(view.state.tr.setSelection(t.mdw.mw.proseState.TextSelection.create(view.state.doc, at)));
    view.focus();
  }, needle);
const menu = (v, label) =>
  v.eval((label) => {
    const items = [...document.querySelectorAll('.fv-menu-item')];
    const item = items.find((e) => e.querySelector('.fv-menu-label').textContent === label);
    if (!item) throw new Error(`no "${label}" in: ${items.map((e) => (e.getAttribute('aria-disabled') === 'true' ? '-' : '') + e.textContent).join(', ')}; ${document.querySelector('.md-status').textContent}`);
    item.click();
  }, label);
const check = async (v) => {
  await v.page.click('.md-toolbar .fv-more');
  await menu(v, 'Check links and pictures');
  await v.page.waitForSelector('.md-box', { timeout: 5000 });
  await v.settle();
};
const tools = async (v, ...path) => {
  await v.eval(() => document.querySelector('.md-tools-btn').click());
  for (const label of path) await menu(v, label);
};
const status = (v) => v.eval(() => document.querySelector('.md-status').textContent);
const box = (v) => v.eval(() => ({ said: document.querySelector('.md-box-text').textContent, rows: [...document.querySelectorAll('.md-broken')].map((e) => e.innerText.replace(/\n+/g, ' / ')) }));
const paste = (v, html, text) =>
  v.eval(({ html, text }) => {
    const dt = new DataTransfer();
    dt.setData('text/plain', text);
    if (html) dt.setData('text/html', html);
    const e = new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true });
    document.activeElement.dispatchEvent(e);
  }, { html, text });

H.suite('markdown: broken links (0.2.5)', ({ test }) => {
  const LINKS = `# One\n\n[good](#two) [bad](#nowhere) ![no](none.png)\n\n[web](https://example.invalid) [there](there.md#here) [gone](there.md#gone)\n\n${'word\n\n'.repeat(80)}[late](late%20file.md)\n\n## Two\n`;
  const ROWS = ['#nowhere / Line 3, link: This file has no such heading.', 'none.png / Line 3, picture: There is no such file.', 'there.md#gone / Line 5, link: That file has no such heading.', 'late file.md / Line 167, link: There is no such file.'];
  for (const mode of [null, 'wysiwyg', 'text']) {
    test(`B1 ${mode ?? 'preview'}: the list, a click goes to the line, Escape closes`, (h) => {
      writeTmp('there.md', '# Here\n');
      return open(h, LINKS, mode, async (v) => {
        await check(v);
        assert.deepEqual(await box(v), { said: '4 broken links of 6. 1 web link not checked: FileStudio does not go online.', rows: ROWS });
        assert.equal(await v.eval(() => document.activeElement.className), 'md-broken');
        await v.eval(() => [...document.querySelectorAll('.md-broken')].at(-1).click());
        await v.after(400);
        const seen = await v.eval((mode) => {
          const root = document.querySelector(mode === 'text' ? '.md-text' : mode ? '.md-wysiwyg' : '.md-view:not([hidden])');
          const walk = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
          while (walk.nextNode()) if (walk.currentNode.data.includes('late')) {
            const r = walk.currentNode.parentElement.getBoundingClientRect();
            return r.top > 0 && r.bottom < innerHeight;
          }
          return false;
        }, mode);
        assert.equal(seen, true, 'the line is on the screen');
        assert.equal(await v.eval(() => !!document.querySelector('.md-box')), true, 'the list stays for the next one');
        await v.eval(() => document.querySelector('.md-broken').focus());
        await v.page.keyboard.press('Escape');
        assert.equal(await v.eval(() => !!document.querySelector('.md-box')), false);
        assert.equal(await v.eval(() => document.activeElement !== document.body), true, 'the focus is in the page again');
      });
    });
  }
  test('B2 nothing broken; a narrow panel; the box goes with the mode', (h) =>
    open(h, '# One\n\n[a](#one)\n', null, async (v) => {
      await check(v);
      assert.deepEqual(await box(v), { said: 'The link is right.', rows: [] });
      const fits = await v.eval(() => { const r = document.querySelector('.md-box').getBoundingClientRect(); return r.left >= 0 && r.right <= innerWidth; });
      assert.equal(fits, true);
      await modes(v, 'text');
      assert.equal(await v.eval(() => !!document.querySelector('.md-box')), false);
    }, { width: 260 }));
});

H.suite('markdown: front matter form (0.2.5)', ({ test }) => {
  const FRONT = '---\ntitle: "Old: one" # kept\ndraft: true\ntags:\n  - a\n  - b\ntext: |\n  two\n  lines\n---\n\n# T\n\nword\n';
  const field = (v, name, value) => v.eval(({ name, value }) => { const e = document.querySelector(`.md-box [aria-label="${name}"]`); e.focus(); if (e.type === 'checkbox') e.click(); else e.value = value; }, { name, value });
  const button = (v, text) => v.eval((text) => [...document.querySelectorAll('.md-box .fv-btn')].find((b) => b.textContent === text).click(), text);
  for (const mode of ['wysiwyg', 'text']) {
    test(`F1 ${mode}: change, add and remove fields; only their lines change`, (h) =>
      open(h, FRONT, mode, async (v, host) => {
        await tools(v, 'Front matter…');
        await v.page.waitForSelector('.md-front-row', { timeout: 5000 });
        assert.deepEqual(await v.eval(() => [...document.querySelectorAll('.md-front-row input')].map((e) => [e.getAttribute('aria-label'), e.type === 'checkbox' ? e.checked : e.value, e.disabled])), [['title', 'Old: one', false], ['draft', true, false], ['tags', 'a, b', false], ['text', 'two', true]]);
        assert.equal(await v.eval(() => document.activeElement.getAttribute('aria-label')), 'title');
        await field(v, 'title', 'New: two');
        await field(v, 'tags', 'b, c');
        await button(v, 'Add a field');
        await v.page.keyboard.type('title');
        await v.page.keyboard.press('Enter');
        assert.match(await v.eval(() => document.querySelector('.md-box-problem').textContent), /"title" is there already/);
        await field(v, 'Name of the new field', 'not a: name');
        await field(v, 'Value of the new field', '2026');
        await v.page.keyboard.press('Enter');
        await v.page.waitForFunction(() => /cannot be a name/.test(document.querySelector('.md-box-problem').textContent), { timeout: 5000 });
        assert.equal(host.document.getText(), FRONT, 'nothing is written yet');
        await field(v, 'Name of the new field', 'year');
        await v.eval(() => document.querySelector('.md-box [aria-label="Remove draft"]').click());
        await button(v, 'Save');
        await isText(v, host, FRONT.replace('"Old: one"', '"New: two"').replace('draft: true\n', '').replace('  - a\n  - b\n', '  - b\n  - c\n').replace('  lines\n', '  lines\nyear: 2026\n'));
        assert.equal(await v.eval(() => !!document.querySelector('.md-box')), false);
        assert.equal(await status(v), 'Front matter changed.');
      }));
  }
  test('F2 a file without front matter gets one; Cancel writes nothing', (h) =>
    open(h, '# T\n', 'wysiwyg', async (v, host) => {
      await tools(v, 'Front matter…');
      await v.page.waitForSelector('.md-front-row', { timeout: 5000 });
      await v.page.keyboard.type('x');
      await button(v, 'Cancel');
      await v.settle();
      assert.equal(host.document.getText(), '# T\n');
      await tools(v, 'Front matter…');
      await v.page.waitForSelector('.md-front-row', { timeout: 5000 });
      await v.page.keyboard.type('My page');
      await v.page.keyboard.press('Enter');
      await isText(v, host, '---\ntitle: My page\n---\n\n# T\n');
    }));
  for (const mode of ['wysiwyg', 'text']) {
    test(`F3 ${mode}: words typed just before Save stay`, (h) =>
      open(h, '---\ntitle: a\n---\n\n# T\n\nword\n', mode, async (v, host) => {
        await tools(v, 'Front matter…');
        await v.page.waitForSelector('.md-front-row', { timeout: 5000 });
        await field(v, 'title', 'b');
        await caret(v, 'word');
        await v.page.keyboard.type(' typed');
        await button(v, 'Save');
        await v.after(1500);
        assert.match(host.document.getText(), /word typed\n$/);
        if (await v.eval(() => !!document.querySelector('.md-box'))) await button(v, 'Save');
        await isText(v, host, '---\ntitle: b\n---\n\n# T\n\nword typed\n');
        assert.equal(await v.eval(() => !!document.querySelector('.md-box')), false);
      }));
  }
  test('F4 a value that is too long: the form says it, and the tools still work', (h) =>
    open(h, '---\ntitle: a\n---\n\n# T\n', 'text', async (v, host) => {
      await tools(v, 'Front matter…');
      await v.page.waitForSelector('.md-front-row', { timeout: 5000 });
      await field(v, 'title', 'x'.repeat(10_001));
      await button(v, 'Save');
      await v.after(300);
      assert.match(await v.eval(() => document.querySelector('.md-box-problem').textContent), /10,000/);
      await field(v, 'title', 'b');
      await button(v, 'Save');
      await isText(v, host, '---\ntitle: b\n---\n\n# T\n');
    }));
});

H.suite('markdown: sort and paste a table (0.2.5)', ({ test }) => {
  test('T1 the rows sorted by a column: numbers as numbers, blank cells last, the caret goes with its row', (h) =>
    open(h, '| name | n |\n| --- | --- |\n| **b** | 10 |\n| a | 9 |\n| é | |\n| c | 1,000 |\n\nend\n', 'wysiwyg', async (v, host) => {
      const rows = () => host.document.getText().split('\n').slice(2, 6).map((l) => l.split('|').slice(1, -1).map((c) => c.trim()).join(':'));
      const isRows = async (want) => {
        for (let i = 0; i < 100 && rows().join() !== want.join(); i++) await v.after(40);
        assert.deepEqual(rows(), want);
      };
      await caret(v, '10');
      await tools(v, 'Table', 'Sort rows A to Z');
      await isRows(['a:9', '**b**:10', 'c:1,000', 'é:']);
      await v.page.keyboard.type('0');
      await isRows(['a:9', '**b**:100', 'c:1,000', 'é:']);
      await tools(v, 'Table', 'Sort rows Z to A');
      await isRows(['c:1,000', '**b**:100', 'a:9', 'é:']);
      await caret(v, 'name');
      await tools(v, 'Table', 'Sort rows A to Z');
      await isRows(['a:9', '**b**:100', 'c:1,000', 'é:']);
      await v.page.waitForFunction(() => document.querySelector('.md-status').textContent === 'Rows sorted by column 1.', { timeout: 5000, polling: 30 });
    }));

  // As Excel writes it: styles in the head, soft line breaks in the text, a merged cell, a hidden last row.
  const EXCEL = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style>td{color:red}</style></head><body><!--StartFragment--><table border=0><tr height=20><td>Name</td><td>a|b
  *x*</td><td>N</td></tr><tr><td rowspan=2>one<br>two</td><td><b>&lt;i&gt;</b></td><td align=right>1</td></tr><tr><td></td><td>2</td></tr><tr style='display:none'><td></td><td></td><td></td></tr></table><!--EndFragment--></body></html>`;
  const TSV = 'Name\ta|b *x*\tN\r\n"one\ntwo"\t<i>\t1\r\n\t\t2\r\n';
  const cells = (v) => v.eval(() => [...document.querySelectorAll('.ProseMirror table')].at(-1).innerText.replace(/\s+/g, ' ').trim());
  test('T2 Edit: Excel cells become a table; in a table and in code they do not', (h) =>
    open(h, 'first\n\nlast\n\n```\ncode\n```\n', 'wysiwyg', async (v, host) => {
      await caret(v, 'first');
      await paste(v, EXCEL, TSV);
      await isText(v, host, 'first\n\n| Name       | a\\|b \\*x\\* | N |\n| ---------- | ---------- | - |\n| one<br>two | \\<i>       | 1 |\n|            |            | 2 |\n\nlast\n\n```\ncode\n```\n');
      assert.match(await cells(v), /^Name a\|b \*x\* N/);
      assert.equal(await status(v), 'Table pasted: 3 × 3 cells.');
      await caret(v, 'code');
      await paste(v, EXCEL, 'a\tb');
      for (let i = 0; i < 50 && !/codea/.test(host.document.getText()); i++) await v.after(40);
      assert.match(host.document.getText(), /```\ncodea\tb\n```\n$/);
    }));
  test('T3 Text edit: a Markdown table with blank lines around it; one cell, text and code stay text', (h) =>
    open(h, 'first\nlast\n', 'text', async (v, host) => {
      await caret(v, 'first');
      await paste(v, EXCEL, TSV);
      const TABLE = '| Name | a\\|b \\*x\\* | N |\n| --- | --- | --- |\n| one<br>two | \\<i> | 1 |\n| | | 2 |';
      await isText(v, host, `first\n\n${TABLE}\n\nlast\n`);
      await caret(v, 'last');
      await paste(v, '<table><tr><td>only</td></tr></table>', 'only');
      await isText(v, host, `first\n\n${TABLE}\n\nlastonly\n`);
      await paste(v, '', '\ta\tb');
      await isText(v, host, `first\n\n${TABLE}\n\nlastonly\ta\tb\n`);
      await modes(v, 'wysiwyg');
      assert.equal(await v.eval(() => document.querySelector('.ProseMirror .milkdown-table-block, .ProseMirror table') !== null), true, 'Edit shows it as a table, not as source');
    }));
  test('T4 too many cells: nothing is pasted, a message says why', (h) =>
    open(h, 'first\n', 'wysiwyg', async (v, host) => {
      await caret(v, 'first');
      await paste(v, `<table>${`<tr>${'<td>1</td>'.repeat(10)}</tr>`.repeat(501)}</table>`, '1\t1');
      await v.after(200);
      assert.equal(await status(v), 'These are more than 5,000 cells. Nothing was pasted.');
      assert.equal(host.document.getText(), 'first\n');
    }));
  const EXCEL_HEAD = '<html xmlns:x="urn:schemas-microsoft-com:office:excel"><body>';
  test('T5 a hidden row inside a merged cell does not move the cells below it', (h) =>
    open(h, 'first\n', 'text', async (v, host) => {
      await caret(v, 'first');
      await paste(v, `${EXCEL_HEAD}<table><tr><td>h</td><td>k</td></tr><tr><td rowspan=3>m</td><td>1</td></tr><tr style="display:none"><td>2</td></tr><tr><td>3</td></tr><tr><td>n</td><td>4</td></tr></table>`, 'h');
      await isText(v, host, 'first\n\n| h | k |\n| --- | --- |\n| m | 1 |\n| | 3 |\n| n | 4 |\n');
    }));
  test('T5b hidden columns of a copied range are left out; a merged cell keeps its text', (h) =>
    open(h, 'first\n', 'text', async (v, host) => {
      await caret(v, 'first');
      const hide = "width=0 style='display:none;mso-width-source:userset'";
      await paste(v, `${EXCEL_HEAD}<table><col width=64><col ${hide}><col width=64><col ${hide} span=2><tr><td>a</td><td>secret</td><td>c</td><td>s2</td><td>s3</td></tr><tr><td>1</td><td colspan=2>m</td><td>x</td><td>y</td></tr><tr><td>2</td><td></td><td>3</td><td></td><td></td></tr></table>`, 'a');
      await isText(v, host, 'first\n\n| a | c |\n| --- | --- |\n| 1 | m |\n| 2 | 3 |\n');
    }));
  test('T5c hidden cells without a <col>, and a hidden row at the top of a merged cell', (h) =>
    open(h, 'first\n', 'text', async (v, host) => {
      await caret(v, 'first');
      await paste(v, `${EXCEL_HEAD}<table><tr><td>a</td><td style="display:none">s</td><td>c</td></tr><tr style="display:none"><td rowspan=2>m</td><td style="display:none">s</td><td>1</td></tr><tr><td style="display:none">s</td><td>2</td></tr></table>`, 'a');
      await isText(v, host, 'first\n\n| a | c |\n| --- | --- |\n| m | 2 |\n');
    }));
  test('T5d a short row with only a hidden cell gives no hidden text', (h) =>
    open(h, 'first\n', 'text', async (v, host) => {
      await caret(v, 'first');
      await paste(v, `${EXCEL_HEAD}<table><col style="display:none"><col><col><tr><td>s1</td><td>a</td><td>b</td></tr><tr><td>secret</td></tr><tr><td>s2</td><td>1</td><td>2</td></tr></table>`, 'a');
      await isText(v, host, 'first\n\n| a | b |\n| --- | --- |\n| | |\n| 1 | 2 |\n');
    }));
  test('T5e many <col> with a large span do not stop the page', (h) =>
    open(h, 'first\n', 'text', async (v, host) => {
      await caret(v, 'first');
      await paste(v, `${EXCEL_HEAD}<table>${'<col span=1000>'.repeat(300_000)}<tr><td>a</td><td>b</td></tr></table>`, 'a');
      await isText(v, host, 'first\n\n| a | b |\n| --- | --- |\n');
    }));
  test('T6 a table that says it covers millions of cells does not stop the page', (h) =>
    open(h, 'first\n', 'text', async (v, host) => {
      await caret(v, 'first');
      const t0 = Date.now();
      await paste(v, `${EXCEL_HEAD}<table>${'<tr><td rowspan=65000 colspan=1000>1</td></tr>'.repeat(400)}</table>`, '1');
      assert.ok(Date.now() - t0 < 2000, `${Date.now() - t0} ms`);
      assert.equal(await status(v), 'These are more than 5,000 cells. Nothing was pasted.');
      assert.equal(host.document.getText(), 'first\n');
    }));
  test('T7 a table with a caption is pasted by the editor: its caption is not lost', (h) =>
    open(h, 'first\n', 'text', async (v, host) => {
      await caret(v, 'first');
      await paste(v, '<table><caption>Prices</caption><tr><td>a</td><td>b</td></tr></table>', ' Prices a b');
      await isText(v, host, 'first Prices a b\n');
    }));
  test('T8 Text edit: cells pasted in the front matter stay text', (h) =>
    open(h, '---\ntitle: a\n---\n\nx\n', 'text', async (v, host) => {
      await caret(v, 'title: a');
      await paste(v, EXCEL, 'b');
      await isText(v, host, '---\ntitle: ab\n---\n\nx\n');
    }));
  test('T9 sort: inline code, escaped pipes, links, alignment; one step to undo', (h) =>
    open(h, '| k | v |\n| :-- | --: |\n| `b\\|x` | [z](u.md) |\n| a\\|1 | **q** |\n\nend\n', 'wysiwyg', async (v, host) => {
      await caret(v, 'q');
      await tools(v, 'Table', 'Sort rows A to Z');
      await v.after(800);
      const text = host.document.getText();
      const at = ['a\\|1', '**q**', '`b\\|x`', '[z](u.md)'].map((s) => text.indexOf(s));
      assert.ok(at.every((p, i) => p > (at[i - 1] ?? 0)), text);
      assert.match(text, /\| :-+ \| -+: \|/);
      assert.equal(callsOf('applyEdit').length, 1);
    }));
});
