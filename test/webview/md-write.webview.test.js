// Edit of Markdown (0.2.5): find and replace, the bigger insert menu, a diagram that is drawn while its text is typed.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const hooks = { before: async (pg) => pg.evaluateOnNewDocument(() => { window.__fsTestHooks = {}; }), ignoreErrors: /HTTP 404: .*\.png/ };

async function open(h, text, fn, opts = {}, view = {}) {
  const host = mdHost('write.md', text, opts);
  await h.use(host, { ...hooks, ...view }, async (v) => {
    await v.page.click('.md-mode-btn[data-mode="wysiwyg"]');
    await v.page.waitForSelector('.md-wysiwyg:not([hidden]) .ProseMirror', { timeout: 20000 });
    await v.page.waitForFunction(() => !document.querySelector('.md-tools-btn').disabled, { timeout: 20000, polling: 30 });
    await v.settle();
    await fn(v, host);
  });
}
async function key(v, combo) {
  const keys = combo.split('+');
  for (const k of keys.slice(0, -1)) await v.page.keyboard.down(k);
  await v.page.keyboard.press(keys.at(-1));
  for (const k of keys.slice(0, -1).reverse()) await v.page.keyboard.up(k);
}
const isText = async (v, host, text) => {
  for (let i = 0; i < 150 && host.text !== text; i++) await v.after(40);
  assert.equal(host.text, text);
  await v.settle();
};
const count = (v, want) => v.page.waitForFunction((want) => document.querySelector('.md-find .pdf-find-status').textContent === want, { timeout: 5000, polling: 30 }, want).catch(async () => assert.equal(await v.eval(() => document.querySelector('.md-find .pdf-find-status').textContent), want));
const status = (v) => v.eval(() => document.querySelector('.md-status').textContent);

H.suite('markdown: find and replace in Edit (0.2.5)', ({ test }) => {
  const TEXT = '---\ntitle: cat\n---\n\n# Cat one\n\nA **cat** and a c*at* [cat](cat.md) `cat`.\n\n| cat | b |\n| --- | --- |\n| 1 | catalog |\n\n```js\nlet cat = 1;\n```\n\n<p>cat</p>\n\nLast.\n';

  test('R1 Ctrl+H: one by one with Enter, then all in one edit; marks, links, code, tables and HTML stay what they are', (h) =>
    open(h, TEXT, async (v, host) => {
      await v.page.click('.ProseMirror h1');
      await key(v, 'Control+h');
      await v.page.keyboard.type('cat');
      await count(v, '1 of 10');
      await key(v, 'Alt+c');
      await count(v, '1 of 9');
      await key(v, 'Alt+c');
      await count(v, '1 of 10');
      await key(v, 'Enter');
      await count(v, '2 of 10');
      await key(v, 'Control+h');
      assert.equal(await v.eval(() => document.activeElement.getAttribute('aria-label')), 'Replace with');
      await v.page.keyboard.type('cats *x*');
      await key(v, 'Enter');
      const one = TEXT.replace('# Cat one', '# cats \\*x\\* one');
      await isText(v, host, one);
      await count(v, '3 of 10'); // the new text has the word too: it goes on behind it
      await v.eval(() => (document.activeElement.value = ''));
      await v.page.keyboard.type('dog');
      await key(v, 'Control+Alt+Enter');
      await isText(v, host, '---\ntitle: dog\n---\n\n# dogs \\*x\\* one\n\nA **dog** and a dog [dog](cat.md) `dog`.\n\n| dog | b |\n| --- | --- |\n| 1 | dogalog |\n\n```js\nlet dog = 1;\n```\n\n<p>dog</p>\n\nLast.\n');
      assert.equal(host.edits.length, 2, 'Replace all is one edit');
      assert.match(await status(v), /^Replaced 10 matches\.$/);
      await count(v, 'No results');
      assert.equal(await v.eval(() => document.activeElement.getAttribute('aria-label')), 'Replace with');
      await key(v, 'Escape');
      assert.deepEqual(await v.eval(() => [document.querySelector('.md-find').hidden, !!document.activeElement.closest('.ProseMirror')]), [true, true]);
      await key(v, 'Control+z');
      await isText(v, host, one);
    }));

  test('R2 an empty Replace deletes; the Preview and a read-only file have no Replace; the bar fits a narrow panel', (h) =>
    open(h, 'a cat b\n', async (v, host) => {
      await v.page.focus('.ProseMirror');
      await key(v, 'Control+f');
      await v.page.keyboard.type('cat ');
      await count(v, '1 of 1');
      assert.deepEqual(await v.eval(() => [document.querySelector('.md-find .fv-find-replace').hidden, document.querySelector('.md-find .fv-find-toggle').getAttribute('aria-expanded')]), [true, 'false']);
      await v.page.click('.md-find .fv-find-toggle');
      for (const width of [900, 320, 260]) {
        await v.page.setViewport({ width, height: 600 });
        await v.settle();
        if (process.env.FS_SHOT) await v.page.screenshot({ path: `${process.env.FS_SHOT}${width}.png` });
        const out = await v.eval(() => {
          const bar = document.querySelector('.md-find').getBoundingClientRect();
          return [bar.left < 0 || bar.right > innerWidth, ...[...document.querySelectorAll('.md-find button, .md-find input')].map((e) => [e.getAttribute('aria-label') || e.textContent, e.getBoundingClientRect()]).filter(([, r]) => r.left < bar.left || r.right > bar.right + 0.5 || r.bottom > bar.bottom || !r.width).map(([name]) => name)];
        });
        assert.deepEqual(out, [false], `${width} px`);
      }
      await v.page.setViewport({ width: 900, height: 600 });
      await v.eval(() => [...document.querySelectorAll('.md-find button')].find((b) => b.textContent === 'Replace').click());
      await isText(v, host, 'a b\n');
      await key(v, 'Escape');
      await v.page.click('.md-mode-btn[data-mode="preview"]');
      await v.page.waitForSelector('.md-article p');
      await key(v, 'Control+f');
      assert.equal(await v.eval(() => document.querySelectorAll('.md-find .fv-find-replace, .md-find .fv-find-toggle').length), 0);
    }));

  test('R3 many matches: all of them in one edit, fast enough', (h) =>
    open(h, 'x cat cat y\n\n'.repeat(400), async (v, host) => {
      await v.page.focus('.ProseMirror');
      await key(v, 'Control+f');
      await v.page.keyboard.type('cat');
      await count(v, '1 of 800');
      await key(v, 'Control+h');
      await v.page.keyboard.type('horse');
      const start = Date.now();
      await key(v, 'Control+Alt+Enter');
      await isText(v, host, 'x horse horse y\n\n'.repeat(400));
      assert.equal(host.edits.length, 1);
      assert.ok(Date.now() - start < 5000, `${Date.now() - start} ms`);
    }));
});

H.suite('markdown: the bigger insert menu and live diagrams (0.2.5)', ({ test }) => {
  const caretAfter = (v, needle) =>
    v.eval((needle) => {
      const t = window.__fsTestHooks.mdw;
      const view = t.editor.action((ctx) => ctx.get(t.mw.core.editorViewCtx));
      let at = -1;
      view.state.doc.descendants((n, pos) => { if (at < 0 && n.isText && n.text.includes(needle)) at = pos + n.text.indexOf(needle) + needle.length; });
      view.dispatch(view.state.tr.setSelection(t.mw.proseState.TextSelection.create(view.state.doc, at)));
      view.focus();
    }, needle);
  const menuOpen = (v, on = true) => v.page.waitForSelector(`.milkdown-slash-menu[data-show="${on}"]`);
  /** With the Insert button: filter by typing, then Enter. */
  const insert = async (v, name) => {
    await v.page.click('.md-insert-btn');
    await menuOpen(v);
    await v.page.keyboard.type(name);
    await v.page.waitForFunction((n) => document.querySelectorAll('.milkdown-slash-menu .menu-group li').length === 1 && document.querySelector('.milkdown-slash-menu .menu-group li').textContent.toLowerCase().includes(n), { timeout: 5000, polling: 30 }, name.toLowerCase());
    await v.page.keyboard.press('Enter');
  };
  const selected = (v) => v.eval(() => getSelection().toString());
  const live = (v) => v.eval(() => [...document.querySelectorAll('.md-live-diagram')].map((e) => [e.querySelectorAll('svg').length, e.querySelector('svg')?.textContent.replace(/#.*\}/gs, '').trim() ?? '', e.querySelector('.md-live-error')?.textContent ?? '', e.previousElementSibling?.tagName ?? '']));
  const drawn = (v, fn, arg) => v.page.waitForFunction(fn, { timeout: 30000, polling: 50 }, arg);

  test('I1 callout, formula and footnote: the source is right and the text to change is selected', (h) =>
    open(h, 'First text.\n\nLast.\n', async (v, host) => {
      await caretAfter(v, 'First');
      await insert(v, 'warning callout');
      await v.settle();
      assert.equal(await selected(v), 'What can go wrong.');
      await v.page.keyboard.type('Hot!');
      await isText(v, host, 'First text.\n\n> [!WARNING]\n> Hot!\n\nLast.\n');
      await caretAfter(v, 'Last.');
      await v.page.keyboard.press('Enter');
      await v.page.keyboard.type('/formula');
      await menuOpen(v);
      await v.after(200);
      await v.page.keyboard.press('Enter');
      await isText(v, host, 'First text.\n\n> [!WARNING]\n> Hot!\n\nLast.\n\n$$\nE = mc^2\n$$\n');
      assert.equal(await selected(v), 'E = mc^2');
      await caretAfter(v, 'First');
      await insert(v, 'footnote');
      await isText(v, host, 'First[^1] text.\n\n> [!WARNING]\n> Hot!\n\nLast.\n\n$$\nE = mc^2\n$$\n\n[^1]: Text\n');
      assert.equal(await selected(v), 'Text');
      assert.match(await status(v), /^Footnote 1 added/);
      await v.page.keyboard.type('See there.');
      await isText(v, host, 'First[^1] text.\n\n> [!WARNING]\n> Hot!\n\nLast.\n\n$$\nE = mc^2\n$$\n\n[^1]: See there.\n');
      // From the "/" of an empty line: for the text above it.
      await caretAfter(v, 'Last.');
      await v.page.keyboard.press('Enter');
      await v.page.keyboard.type('/footnote');
      await menuOpen(v);
      await v.after(200);
      await v.page.keyboard.press('Enter');
      await isText(v, host, 'First[^1] text.\n\n> [!WARNING]\n> Hot!\n\nLast.[^2]\n\n$$\nE = mc^2\n$$\n\n[^1]: See there.\n\n[^2]: Text\n');
    }));

  test('I2 a diagram is drawn while it is typed; a mistake keeps the last drawing and says why; nothing of it is in the file', (h) =>
    open(h, 'Text.\n\nEnd.\n', async (v, host) => {
      await caretAfter(v, 'Text.');
      assert.equal(await v.eval(() => performance.getEntriesByType('resource').some((r) => /mermaid/i.test(r.name))), false, 'Mermaid is loaded only when a diagram is written');
      await insert(v, 'flowchart');
      await drawn(v, () => document.querySelector('.md-live-diagram svg'));
      assert.equal(await selected(v), 'Start');
      assert.equal((await live(v))[0][3], 'PRE');
      await v.page.keyboard.type('Begin');
      await drawn(v, () => document.querySelector('.md-live-diagram svg')?.textContent.includes('Begin'));
      const file = 'Text.\n\n```mermaid\nflowchart TD\n    A[Begin] --> B{Is it ready?}\n    B -->|Yes| C[Done]\n    B -->|No| A\n```\n\nEnd.\n';
      await isText(v, host, file);
      if (process.env.FS_SHOT) await v.page.screenshot({ path: `${process.env.FS_SHOT}live.png` });
      await v.page.keyboard.type('[');
      await drawn(v, () => document.querySelector('.md-live-error'));
      const [[svgs, text, error]] = await live(v);
      assert.equal(svgs, 1);
      assert.ok(text.includes('Begin'));
      assert.match(error, /^Not a diagram yet: ./);
      await v.page.keyboard.press('Backspace');
      await drawn(v, () => !document.querySelector('.md-live-error'));
      await isText(v, host, file);
      // The drawing stays when the caret goes; find does not see it; it goes with its block.
      await caretAfter(v, 'End');
      assert.equal((await live(v)).length, 1);
      await key(v, 'Control+f');
      await v.page.keyboard.type('Begin');
      await count(v, '1 of 1');
      await key(v, 'Escape');
      await v.eval(() => {
        const t = window.__fsTestHooks.mdw;
        const view = t.editor.action((ctx) => ctx.get(t.mw.core.editorViewCtx));
        const at = view.state.doc.child(0).nodeSize;
        view.dispatch(view.state.tr.delete(at, at + view.state.doc.child(1).nodeSize));
      });
      assert.deepEqual(await live(v), []);
      await isText(v, host, 'Text.\n\nEnd.\n');
    }));

  test('I3 every diagram of the menu is a right diagram', (h) =>
    open(h, 'Text.\n', async (v, host) => {
      for (const name of ['Flowchart', 'Sequence', 'Class', 'State', 'Entity', 'Gantt', 'Pie', 'Mind map']) {
        await caretAfter(v, 'Text.');
        const before = await v.eval(() => document.querySelectorAll('.md-live-diagram').length);
        await insert(v, `${name} diagram`);
        await drawn(v, (n) => { const all = [...document.querySelectorAll('.md-live-diagram')]; return all.length === n && all.every((e) => e.querySelector('svg, .md-live-error')); }, before + 1);
        assert.deepEqual((await live(v)).map((l) => l[2]).filter(Boolean), [], name);
      }
      await v.after(700);
      assert.equal(host.text.match(/```mermaid/g).length, 8);
      assert.equal(host.refused.length, 0);
    }));

  test('I4 opening a document with a diagram in Edit draws nothing before the caret is in it', (h) =>
    open(h, 'Text.\n\n```mermaid\ngraph LR; A-->B\n```\n', async (v, host) => {
      await v.after(300);
      assert.deepEqual(await live(v), []);
      await v.page.click('.ProseMirror pre code');
      await drawn(v, () => document.querySelector('.md-live-diagram svg'));
      await v.after(600);
      assert.equal(host.edits.length, 0);
    }));

  test('R4 Ctrl+Alt+Enter while only the search is open changes nothing', (h) =>
    open(h, 'a cat b cat\n', async (v, host) => {
      await v.page.focus('.ProseMirror');
      await key(v, 'Control+f');
      await v.page.keyboard.type('cat');
      await count(v, '1 of 2');
      await key(v, 'Control+Alt+Enter');
      await v.after(700);
      assert.equal(host.edits.length, 0);
      await count(v, '1 of 2');
    }));
});
