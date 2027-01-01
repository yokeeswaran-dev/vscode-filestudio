// Markdown (0.2.5): the "Tools" menu of Edit and Text edit: table tools, table of contents, tidy a table, pictures.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const M = H.renderer('markdown');
const hooks = { before: async (pg) => pg.evaluateOnNewDocument(() => { window.__fsTestHooks = {}; }), ignoreErrors: /HTTP 404: .*\.png/ };
const SHOWN = { wysiwyg: '.md-wysiwyg:not([hidden]) .ProseMirror', text: '.md-text:not([hidden]) .cm-content' };
const TABLE = '# T\n\n| a | b |\n| --- | --- |\n| 1 | 2 |\n| 3 | 4 |\n\nend\n';
const PICTURE = { text: 'Picture saved as “x y.png” beside this file.', link: { src: 'x%20y.png', alt: 'x y', markdown: '![x y](x%20y.png)' } };
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

async function open(h, text, mode, fn, opts = {}, view = {}) {
  const host = mdHost('tools.md', text, opts);
  await h.use(host, { ...hooks, ...view }, async (v) => {
    await v.page.click(`.md-mode-btn[data-mode="${mode}"]`);
    await v.page.waitForSelector(SHOWN[mode], { timeout: 20000 });
    await v.page.waitForFunction(() => !document.querySelector('.md-tools-btn').disabled, { timeout: 20000, polling: 30 });
    await v.settle();
    await fn(v, host);
  });
}
/** Puts the caret after `needle`. */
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
const labels = (v) => v.eval(() => [...document.querySelectorAll('.md-tools-menu .fv-menu-item')].map((e) => (e.getAttribute('aria-disabled') === 'true' ? '-' : '') + e.querySelector('.fv-menu-label').textContent));
const choose = (v, label) => v.eval((label) => [...document.querySelectorAll('.md-tools-menu .fv-menu-item')].find((e) => e.querySelector('.fv-menu-label').textContent === label).click(), label);
const tools = (v) => v.page.click('.md-tools-btn');
const table = async (v, label) => {
  await tools(v);
  await choose(v, 'Table');
  await choose(v, label);
};
const until = async (v, fn, what) => {
  for (let i = 0; i < 100; i++) {
    if (fn()) return v.settle();
    await v.after(40);
  }
  assert.fail(what());
};
const isText = (v, host, text) => until(v, () => host.text === text, () => `the file is\n${host.text}\nnot\n${text}`);
const status = (v) => v.eval(() => document.querySelector('.md-status').textContent);
/** Rows of the first table of the file: cell texts, and the alignments. */
const grid = (text) => {
  const { html } = M.renderMarkdown(text);
  return [...html.matchAll(/<tr[^>]*>(.*?)<\/tr>/gs)].map((r) => [...r[1].matchAll(/<t[hd]([^>]*)>(.*?)<\/t[hd]>/gs)].map((c) => c[2].replace(/<[^>]*>/g, '') + (/text-align:\s*(\w+)/.exec(c[1])?.[1][0] ? `:${/text-align:\s*(\w+)/.exec(c[1])[1]}` : '')));
};
const isGrid = (v, host, rows) => until(v, () => JSON.stringify(grid(host.text)) === JSON.stringify(rows), () => `${JSON.stringify(grid(host.text))}\n${host.text}`);

H.suite('markdown: Tools (0.2.5)', ({ test }) => {
  test('Tools is there in Edit and Text edit only; the menu works with the keyboard', async (h) => {
    await open(h, TABLE, 'wysiwyg', async (v) => {
      await caret(v, 'end');
      await v.page.focus('.md-tools-btn');
      await v.page.keyboard.press('Enter');
      assert.deepEqual(await labels(v), ['Picture from file…', '-Table', 'Front matter…', 'Insert table of contents']);
      assert.equal(await v.eval(() => document.querySelector('.md-tools-btn').getAttribute('aria-expanded')), 'true');
      await v.page.keyboard.press('ArrowDown');
      await v.settle();
      assert.equal(await status(v), 'Put the cursor in a table first.', 'why it is off is said');
      await v.page.keyboard.press('Escape');
      assert.equal(await v.eval(() => document.activeElement.className.includes('md-tools-btn')), true);
      await caret(v, '3');
      await v.page.focus('.md-tools-btn');
      await v.page.keyboard.press('Enter');
      await v.page.keyboard.press('ArrowDown');
      await v.page.keyboard.press('ArrowRight');
      assert.deepEqual(await labels(v), [
        'Insert row above', 'Insert row below', 'Insert column left', 'Insert column right', 'Move row up', '-Move row down', '-Move column left', 'Move column right',
        'Sort rows A to Z', 'Sort rows Z to A', 'Align column', 'Tidy this table', 'Delete row', 'Delete column', 'Delete table',
      ]);
      await v.page.keyboard.press('Escape');
      await v.page.click('.md-mode-btn[data-mode="text"]');
      await v.page.waitForFunction(() => !document.querySelector('.md-text').hidden && !document.querySelector('.md-tools-btn').disabled, { timeout: 20000, polling: 30 });
      await tools(v);
      assert.deepEqual(await labels(v), ['Picture from file…', 'Tidy this table', 'Front matter…', 'Insert table of contents']);
      await v.page.keyboard.press('Escape');
      await v.page.click('.md-mode-btn[data-mode="preview"]');
      await v.settle();
      assert.equal(await v.eval(() => document.querySelector('.md-tools-btn').hidden), true);
    });
  });

  test('table: rows and columns are added, moved and deleted; the caret goes along; each is one undo step', async (h) => {
    await open(h, TABLE, 'wysiwyg', async (v, host) => {
      await caret(v, '3');
      await table(v, 'Move row up');
      await isGrid(v, host, [['a', 'b'], ['3', '4'], ['1', '2']]);
      await v.page.keyboard.type('x');
      await isGrid(v, host, [['a', 'b'], ['3x', '4'], ['1', '2']]);
      await table(v, 'Move column right');
      await isGrid(v, host, [['b', 'a'], ['4', '3x'], ['2', '1']]);
      await table(v, 'Insert row below');
      await v.page.keyboard.type('new');
      await isGrid(v, host, [['b', 'a'], ['4', '3x'], ['', 'new'], ['2', '1']]);
      await table(v, 'Delete row');
      await isGrid(v, host, [['b', 'a'], ['4', '3x'], ['2', '1']]);
      await table(v, 'Insert column left');
      await v.page.keyboard.type('c');
      await isGrid(v, host, [['b', '', 'a'], ['4', '', '3x'], ['2', 'c', '1']]);
      await table(v, 'Delete column');
      await isGrid(v, host, [['b', 'a'], ['4', '3x'], ['2', '1']]);
      assert.ok(host.text.startsWith('# T\n\n|') && host.text.endsWith('|\n\nend\n'), host.text);
      assert.deepEqual(host.refused, []);
      const before = host.undoStack.at(-1);
      await v.page.keyboard.down('Control');
      await v.page.keyboard.press('z');
      await v.page.keyboard.up('Control');
      await isText(v, host, before);
    });
  });

  test('table: alignment of a column, its state in the menu; the header row stays; delete the table', async (h) => {
    await open(h, TABLE, 'wysiwyg', async (v, host) => {
      await caret(v, 'b');
      await table(v, 'Align column');
      await choose(v, 'Right');
      await isGrid(v, host, [['a', 'b:right'], ['1', '2:right'], ['3', '4:right']]);
      await tools(v);
      await choose(v, 'Table');
      const off = (await labels(v)).filter((l) => l[0] === '-');
      assert.deepEqual(off, ['-Insert row above', '-Move row up', '-Move row down', '-Move column right', '-Delete row']);
      await choose(v, 'Align column');
      assert.equal(await v.eval(() => document.querySelector('.md-tools-menu [aria-checked="true"]').textContent), 'Right');
      await choose(v, 'None');
      await isGrid(v, host, [['a', 'b'], ['1', '2'], ['3', '4']]);
      await table(v, 'Delete table');
      await isText(v, host, '# T\n\nend\n');
    });
  });

  test('table of contents in Edit: written by the host, the caret stays in its text, an update, typing goes to the right place', async (h) => {
    await open(h, '# T\n\nIntro text\n\n## One\n\nbody one\n', 'wysiwyg', async (v, host) => {
      await caret(v, 'Intro');
      await v.page.keyboard.type('!');
      await tools(v);
      await choose(v, 'Insert table of contents');
      const toc = '<!-- toc -->\n\n- [One](#one)\n\n<!-- tocstop -->\n\n';
      await isText(v, host, `# T\n\n${toc}Intro! text\n\n## One\n\nbody one\n`);
      assert.match(await status(v), /Added the table of contents/);
      await v.page.keyboard.type('?');
      await isText(v, host, `# T\n\n${toc}Intro!? text\n\n## One\n\nbody one\n`);
      await caret(v, 'body');
      await tools(v);
      assert.equal((await labels(v)).at(-1), 'Update table of contents');
      await choose(v, 'Update table of contents');
      await until(v, () => host.tools.length === 2, () => 'no second call');
      await v.after(100);
      assert.match(await status(v), /up to date/);
      assert.deepEqual(host.refused, []);
    });
  });

  test('Text edit: tidy the table at the cursor and the table of contents; typing before it is kept; undo', async (h) => {
    await open(h, '# T\n\n|a|b|\n|-|-|\n|1|long|\n\n## One\n', 'text', async (v, host) => {
      await caret(v, '|1');
      await v.page.keyboard.type('0');
      await tools(v);
      await choose(v, 'Tidy this table');
      const tidy = '# T\n\n| a  | b    |\n| -- | ---- |\n| 10 | long |\n\n## One\n';
      await isText(v, host, tidy);
      assert.equal(await v.eval(() => window.__fsTestHooks.mdt.view.state.doc.toString()), tidy);
      assert.equal(await status(v), 'Tidied the table.');
      await caret(v, '# T');
      await tools(v);
      await choose(v, 'Tidy this table');
      await v.after(100);
      assert.equal(await status(v), 'Put the cursor in a table first.');
      await tools(v);
      await choose(v, 'Insert table of contents');
      await until(v, () => host.text.includes('<!-- toc -->\n\n- [One](#one)'), () => host.text);
      assert.equal(await v.eval(() => window.__fsTestHooks.mdt.view.state.doc.toString()), host.text);
    });
  });

  test('Edit: a table shown as source (a row with too many cells) can be tidied', async (h) => {
    await open(h, '# T\n\n|a|b|\n|-|:-:|\n|1|long|more|\n', 'wysiwyg', async (v, host) => {
      await caret(v, '|1');
      await tools(v);
      assert.deepEqual(await labels(v), ['Picture from file…', 'Tidy this table', 'Front matter…', 'Insert table of contents']);
      await choose(v, 'Tidy this table');
      await isText(v, host, '# T\n\n| a |   b  |\n| - | :--: |\n| 1 | long | more |\n');
    });
  });

  test('Edit: a table without straight columns can be tidied from the Table menu; then its cells can be changed', async (h) => {
    await open(h, '# T\n\n|a|b|\n|-|:-:|\n|1|long|\n', 'wysiwyg', async (v, host) => {
      await caret(v, '1');
      await table(v, 'Tidy this table');
      await isText(v, host, '# T\n\n| a |   b  |\n| - | :--: |\n| 1 | long |\n');
      await caret(v, '1');
      await table(v, 'Insert row below');
      await isGrid(v, host, [['a', 'b:center'], ['1', 'long:center'], ['', ':center']]);
    });
  });

  for (const mode of ['wysiwyg', 'text']) {
    test(`${mode}: a picture from a file goes to the caret; cancelled and refused change nothing`, async (h) => {
      const opts = { picture: PICTURE };
      await open(h, '# T\n\nab cd\n\n```\ncode\n```\n', mode, async (v, host) => {
        await caret(v, 'ab');
        await tools(v);
        await choose(v, 'Picture from file…');
        await isText(v, host, '# T\n\nab![x y](x%20y.png) cd\n\n```\ncode\n```\n');
        assert.deepEqual(host.pictures, [{ type: 'addPicture' }]);
        assert.equal(await status(v), PICTURE.text);
        await v.page.keyboard.type('z');
        await isText(v, host, '# T\n\nab![x y](x%20y.png)z cd\n\n```\ncode\n```\n');
        opts.picture = { text: 'This is not a picture.' };
        const before = host.text;
        await tools(v);
        await choose(v, 'Picture from file…');
        await v.after(150);
        assert.equal(await status(v), 'This is not a picture.');
        opts.picture = { text: '' };
        await tools(v);
        await choose(v, 'Picture from file…');
        await v.after(150);
        assert.equal(host.text, before);
        assert.equal(await status(v), '');
      }, opts);
    });

    test(`${mode}: a pasted picture goes to the host as base64; with text beside it the text is pasted as before`, async (h) => {
      await open(h, 'ab cd\n', mode, async (v, host) => {
        await caret(v, 'ab');
        const paste = (png, text) =>
          v.eval((sel, png, text) => {
            const data = new DataTransfer();
            data.items.add(new File([Uint8Array.from(atob(png), (c) => c.charCodeAt(0))], 'image.png', { type: 'image/png' }));
            if (text) data.setData('text/plain', text);
            document.querySelector(sel).dispatchEvent(new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }));
          }, SHOWN[mode], png, text);
        await paste(PNG, '');
        await isText(v, host, 'ab![x y](x%20y.png) cd\n');
        assert.deepEqual(host.pictures, [{ type: 'addPicture', name: 'image.png', data: PNG }]);
        await paste(PNG, 'words');
        await v.after(200);
        assert.equal(host.pictures.length, 1);
      }, { picture: PICTURE });
    });
  }

  test('Edit: a picture with the caret in code goes below the code block', async (h) => {
    await open(h, 'a\n\n```\ncode\n```\n\nb\n', 'wysiwyg', async (v, host) => {
      await v.eval(() => {
        const t = window.__fsTestHooks.mdw;
        const view = t.editor.action((ctx) => ctx.get(t.mw.core.editorViewCtx));
        view.dispatch(view.state.tr.setSelection(t.mw.proseState.TextSelection.create(view.state.doc, 6)));
      });
      await tools(v);
      await choose(v, 'Picture from file…');
      await isText(v, host, 'a\n\n```\ncode\n```\n\n![x y](x%20y.png)\n\nb\n');
    }, { picture: PICTURE });
  });

  test('a narrow panel: Tools is in More and its menu fits, in every theme', async (h) => {
    for (const theme of ['light', 'dark', 'hc', 'hcl']) {
      await open(h, TABLE, 'wysiwyg', async (v) => {
        await caret(v, '3');
        await v.page.click('.fv-more');
        await v.eval(() => [...document.querySelectorAll('.fv-menu-item')].find((e) => e.textContent === 'Tools').click());
        await choose(v, 'Table');
        const box = await v.eval(() => {
          const r = document.querySelector('.md-tools-menu').getBoundingClientRect();
          return { inside: r.left >= 0 && r.top >= 0 && r.right <= innerWidth && r.bottom <= innerHeight, focus: !!document.activeElement.closest('.md-tools-menu') };
        });
        assert.deepEqual(box, { inside: true, focus: true });
        if (process.env.FS_SHOTS) await v.page.screenshot({ path: `${process.env.FS_SHOTS}/md-tools-${theme}.png` });
      }, {}, { width: 300, height: 560, theme });
    }
  });
});
