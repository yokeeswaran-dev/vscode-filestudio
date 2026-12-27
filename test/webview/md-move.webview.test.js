// Edit mode (0.2.4): moving a part by its handle and by keyboard, where it can land, the handle's place, undo, and what the
// file gets. Real mouse and keys; every wait is for a state, never for a time.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const hooks = { before: async (pg) => pg.evaluateOnNewDocument(() => { window.__fsTestHooks = {}; }), ignoreErrors: /HTTP 404: .*\.png/ };

const DOC = [
  '---', 'title: Guide', '---', '',
  '# Guide', '',
  'The first words.', '',
  '## Install', '',
  'Get the file.', '',
  '* one', '* two', '  * inner', '* three', '',
  '### Windows', '',
  'Run it.', '',
  '## Use', '',
  '```js', 'const a = 1;', 'const b = 2;', 'const c = 3;', 'const d = 4;', '```', '',
  '| a | b |', '| --- | --- |', '| 1 | 2 |', '| 3 | 4 |', '| 5 | 6 |', '',
  'Last words.', '',
].join('\n');
const part = (from, to) => DOC.slice(DOC.indexOf(from), to ? DOC.indexOf(to) : undefined);
const FRONT = part('---', '# Guide');
const HEAD = part('# Guide', '## Install');
const INSTALL = part('## Install', '## Use');
const USE = part('## Use');

async function toEdit(view) {
  await view.page.waitForSelector('.md-mode-btn[data-mode="wysiwyg"]');
  if (!(await view.eval(() => window.__fsTestHooks.mdw?.state.ready))) await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
  await view.page.waitForFunction(() => window.__fsTestHooks.mdw?.state.ready, { timeout: 60000, polling: 50 });
  await view.settle();
}
/** The box of the first block (or list item, table row) of the editor with this text. */
const box = (view, text, sel = '.ProseMirror > *') =>
  view.eval((text, sel) => {
    const all = [...document.querySelectorAll('.md-wysiwyg :is(' + sel + ')')].filter((el) => el.textContent.includes(text));
    const el = sel.includes('list-item') ? all.at(-1) : all[0];
    const r = el.getBoundingClientRect();
    return { x: r.left, y: r.top, right: r.right, bottom: r.bottom, w: r.width, h: r.height };
  }, text, sel);
const ITEM = '.milkdown-list-item-block';
/** Points at a block, waits for its handle and returns the place of the grip. */
async function grip(view, text, sel) {
  const b = await box(view, text, sel);
  await view.page.mouse.move(b.x + Math.min(120, b.w / 2), b.y + Math.min(12, b.h / 2), { steps: 2 });
  await view.page.waitForFunction((y, h) => {
    const g = document.querySelector('.milkdown-block-handle[data-show="true"] .operation-item:last-child')?.getBoundingClientRect();
    return g && g.top + g.height / 2 > y - 4 && g.top + g.height / 2 < y + Math.max(h, 40);
  }, { timeout: 15000, polling: 30 }, b.y, b.h);
  return view.eval(() => { const g = document.querySelector('.milkdown-block-handle .operation-item:last-child').getBoundingClientRect(); return { x: g.left + g.width / 2, y: g.top + g.height / 2 }; });
}
const shown = (view) => view.eval(() => {
  const el = (s) => { const e = document.querySelector(s); if (!e || e.hidden) return null; const r = e.getBoundingClientRect(); return { x: r.left, y: r.top, right: r.right, bottom: r.bottom, cls: e.className }; };
  return { box: el('.md-move-box'), line: el('.md-move-line'), moving: document.body.classList.contains('md-moving'), no: document.body.classList.contains('md-move-no'), cursor: getComputedStyle(document.querySelector('.md-wysiwyg .ProseMirror')).cursor, label: document.querySelector('.md-move-label')?.textContent };
});
/** Holds the part (mouse down on the grip) and moves to a point; waits for the picture that belongs to it. */
async function hold(view, from, to, possible) {
  await view.page.mouse.move(from.x, from.y);
  await view.page.mouse.down();
  await dragTo(view, to, possible);
}
async function dragTo(view, to, possible) {
  await view.page.mouse.move(to.x, to.y - 6, { steps: 3 });
  await view.page.mouse.move(to.x, to.y, { steps: 2 });
  await view.page.waitForFunction((ok) => document.body.classList.contains('md-moving') && document.body.classList.contains('md-move-no') === !ok, { timeout: 15000, polling: 30 }, possible);
  await view.settle();
}
const edits = (view, host, n) => view.page.waitForFunction((n) => window.__posted.filter((m) => m.type === 'edit').length >= n, { timeout: 15000, polling: 30 }, n).then(() => view.settle());
const key = async (view, k) => { await view.page.keyboard.down('Alt'); await view.page.keyboard.press(k); await view.page.keyboard.up('Alt'); };
/** Ctrl+= until the text of Edit has at least this zoom. */
async function zoomTo(view, zoom) {
  const now = () => view.eval(() => document.querySelector('.md-wysiwyg .ProseMirror').currentCSSZoom);
  while ((await now()) < zoom) {
    const was = await now();
    await view.page.keyboard.down('Control'); await view.page.keyboard.press('Equal'); await view.page.keyboard.up('Control');
    await view.page.waitForFunction((was) => document.querySelector('.md-wysiwyg .ProseMirror').currentCSSZoom > was, { timeout: 15000, polling: 30 }, was);
  }
  await view.settle();
}
const caretIn = (view, text) => view.eval((text) => {
  const t = window.__fsTestHooks.mdw; const v = t.editor.action((ctx) => ctx.get(t.mw.core.editorViewCtx)); let at = -1;
  v.state.doc.descendants((n, p) => { if (at < 0 && n.isTextblock && n.textContent.includes(text)) at = p + 1; });
  v.focus();
  v.dispatch(v.state.tr.setSelection(t.mw.proseState.TextSelection.create(v.state.doc, at + 1)));
}, text);
const caretText = (view) => view.eval(() => { const t = window.__fsTestHooks.mdw; const v = t.editor.action((ctx) => ctx.get(t.mw.core.editorViewCtx)); const { $head } = v.state.selection; return [$head.parent.textContent, $head.parentOffset]; });

H.suite('markdown Edit: moving a part (0.2.4)', ({ test }) => {
  const open = (h, text, run, opts = {}) => {
    const host = mdHost('move.md', text, { mode: 'wysiwyg', ...opts });
    return h.use(host, { ...hooks, width: 1200, height: 1300, ...opts.page }, async (view) => { await toEdit(view); await run(view, host); });
  };

  test('21: at the handle and in the drag the whole section is outlined, at a list item its sub-items too', (h) => open(h, DOC, async (view) => {
    const g = await grip(view, 'Install');
    await view.page.mouse.move(g.x, g.y);
    await view.page.waitForSelector('.md-move-box:not([hidden])');
    const [first, last, next] = [await box(view, 'Install'), await box(view, 'Run it.'), await box(view, 'Use')];
    const has = (b, a, z, limit) => assert.ok(b.y <= a.y && b.y > a.y - 14 && b.bottom >= z.bottom && b.bottom < limit, JSON.stringify([b, a, z, limit]));
    has((await shown(view)).box, first, last, next.y);
    await hold(view, g, { x: 500, y: last.y + 5 }, false);
    const s = await shown(view);
    has(s.box, first, last, next.y);
    assert.match(s.box.cls, /md-move-drag/);
    assert.equal(s.label, 'Section "Install"');
    await view.page.keyboard.press('Escape');
    await view.page.mouse.up();
    // the item "two" has the sub-item "inner"
    const g2 = await grip(view, 'two', ITEM);
    await view.page.mouse.move(g2.x, g2.y);
    await view.page.waitForSelector('.md-move-box:not([hidden])');
    has((await shown(view)).box, await box(view, 'two', ITEM), await box(view, 'inner', ITEM), (await box(view, 'three', ITEM)).y + 3);
  }), { timeout: 120000 });

  test('22: a section lands at the line: one edit, only its own lines move, one undo brings it back', (h) => open(h, DOC, async (view, host) => {
    const g = await grip(view, 'Use');
    const install = await box(view, 'Install');
    await hold(view, g, { x: 500, y: install.y + 4 }, true);
    const s = await shown(view);
    assert.ok(s.line && s.line.y < install.y && s.line.y > (await box(view, 'The first words.')).bottom - 2, JSON.stringify(s));
    assert.equal(s.cursor, 'grabbing');
    assert.equal(s.no, false);
    await view.page.mouse.up();
    await edits(view, host, 1);
    assert.equal(host.text, `${FRONT}${HEAD}${USE}\n${INSTALL.trimEnd()}\n`);
    assert.equal(host.edits.length, 1, 'one edit');
    assert.deepEqual(host.refused, []);
    assert.match((await shown(view)).box?.cls ?? 'md-move-done', /md-move-done/);
    await view.page.waitForSelector('.md-move-box', { hidden: true });
    await view.page.keyboard.down('Control'); await view.page.keyboard.press('z'); await view.page.keyboard.up('Control');
    await view.page.waitForFunction(() => document.querySelector('.ProseMirror > pre + h1 + p + h2')?.textContent === 'Install', { polling: 30 });
    assert.equal(host.text, DOC, 'one undo');
    assert.deepEqual(host.commands, ['undo']);
  }), { timeout: 120000 });

  test('22: no line, "not allowed" and no change inside itself, in a code block, a table, a list and above the front matter; Escape cancels', (h) => open(h, DOC, async (view, host) => {
    const mid = (b) => ({ x: 500, y: b.y + b.h / 2 });
    const places = {
      'its own section': mid(await box(view, 'Run it.')),
      'a code block': mid(await box(view, 'const a')),
      'a table': mid(await box(view, '3', '.milkdown-table-block')),
      'above the front matter': { x: 500, y: (await box(view, 'title: Guide')).y + 2 },
      'a list': mid(await box(view, 'one')),
    };
    for (const [name, at] of Object.entries(places)) {
      const g = await grip(view, name === 'a list' ? 'Last words.' : 'Install');
      await hold(view, g, at, false);
      const s = await shown(view);
      assert.equal(s.line, null, `no line: ${name}`);
      assert.equal(s.cursor, 'not-allowed', name);
      await view.page.mouse.up();
      await view.settle();
      assert.equal((await shown(view)).moving, false);
    }
    const g = await grip(view, 'Install');
    const last = await box(view, 'Last words.');
    await hold(view, g, { x: 500, y: last.bottom - 4 }, true);
    await view.page.keyboard.press('Escape');
    await view.settle();
    assert.deepEqual((({ line, moving }) => ({ line, moving }))(await shown(view)), { line: null, moving: false });
    await view.page.mouse.up();
    await view.settle();
    assert.equal((await view.posted('edit')).length, 0);
    assert.equal(host.text, DOC);
  }), { timeout: 180000 });

  test('21: a list item with its sub-items goes to another place in a list, a last single item takes its list along', (h) => open(h, `${DOC}\n1. first\n2. second\n`, async (view, host) => {
    const g = await grip(view, 'two', ITEM);
    const three = await box(view, 'three', ITEM);
    await hold(view, g, { x: 500, y: three.bottom - 3 }, true);
    await view.page.mouse.up();
    await edits(view, host, 1);
    assert.ok(host.text.includes('* one\n* three\n* two\n  * inner\n\n###'), host.text);
    assert.equal(host.text.replace('* three\n* two\n  * inner\n', '* two\n  * inner\n* three\n'), `${DOC}\n1. first\n2. second\n`, 'nothing else changed');
    // "inner" is alone in its list: into the ordered list
    const g2 = await grip(view, 'inner', ITEM);
    await hold(view, g2, { x: 500, y: (await box(view, 'second', ITEM)).y + 3 }, true);
    await view.page.mouse.up();
    await edits(view, host, 2);
    assert.ok(host.text.includes('* two\n\n###') && host.text.endsWith('1. first\n2. inner\n3. second\n'), host.text);
    assert.deepEqual(host.refused, []);
  }), { timeout: 120000 });

  test('22: over a table the lines for a new row or column do not show: they look like a place to drop', (h) => open(h, DOC, async (view) => {
    const cell = await box(view, '1', '.milkdown-table-block tr:nth-of-type(2) td');
    await view.page.mouse.move(cell.x + 10, cell.bottom - 1, { steps: 3 });
    const handles = () => view.eval(() => [...document.querySelectorAll('.milkdown-table-block .handle')].filter((el) => getComputedStyle(el).visibility !== 'hidden').length);
    assert.ok((await handles()) > 0);
    const g = await grip(view, 'The first words.');
    await hold(view, g, { x: cell.x + 10, y: cell.bottom - 1 }, false);
    assert.equal(await handles(), 0);
    await view.page.keyboard.press('Escape');
    await view.page.mouse.up();
  }), { timeout: 120000 });

  test('23: the view scrolls while a part is held near its edge', (h) => {
    const long = `# Top\n\n${Array.from({ length: 90 }, (_, i) => `Text ${i}.`).join('\n\n')}\n`;
    return open(h, long, async (view, host) => {
      const g = await grip(view, 'Text 1.');
      await hold(view, g, { x: 500, y: 1285 }, true);
      await view.page.waitForFunction(() => { const s = document.querySelector('.md-wysiwyg'); return s.scrollTop > 0 && s.scrollTop >= s.scrollHeight - s.clientHeight - 1; }, { timeout: 60000, polling: 50 });
      const last = await box(view, 'Text 89.');
      await dragTo(view, { x: 500, y: last.bottom - 2 }, true);
      await view.page.mouse.up();
      await edits(view, host, 1);
      assert.equal(host.text, long.replace('Text 1.\n\n', '').replace(/\n$/, '\n\nText 1.\n'));
      const g2 = await grip(view, 'Text 1.');
      await hold(view, g2, { x: 500, y: (await view.eval(() => document.querySelector('.md-wysiwyg').getBoundingClientRect().top)) + 6 }, true);
      await view.page.waitForFunction(() => document.querySelector('.md-wysiwyg').scrollTop === 0, { timeout: 60000, polling: 50 });
      await view.page.keyboard.press('Escape');
      await view.page.mouse.up();
    });
  }, { timeout: 180000 });

  test('24: Alt+Up / Alt+Down move the section, the block or the item of the caret, each one undo step, and say it', (h) => open(h, DOC, async (view, host) => {
    await caretIn(view, 'Use');
    await key(view, 'ArrowUp');
    await edits(view, host, 1);
    assert.equal(host.text, `${FRONT}${HEAD}${USE}\n${INSTALL.trimEnd()}\n`);
    assert.deepEqual(await caretText(view), ['Use', 1], 'the caret stays in the moved part');
    assert.equal(await view.eval(() => document.querySelector('.md-status').textContent), 'Section "Use" moved up, now before Section "Install".');
    assert.equal(await view.eval(() => document.querySelector('.md-status').getAttribute('aria-live') ?? document.querySelector('.md-status').getAttribute('role')), 'polite');
    await key(view, 'ArrowUp'); // the first section stays below its title
    await view.page.waitForFunction(() => document.querySelector('.md-status').textContent === 'This is the first section.', { polling: 30 });
    await key(view, 'ArrowDown');
    await edits(view, host, 2);
    assert.equal(host.text, DOC);
    await caretIn(view, 'two');
    await key(view, 'ArrowUp');
    await key(view, 'ArrowUp');
    await edits(view, host, 3);
    await view.page.waitForFunction(() => /first item/.test(document.querySelector('.md-status').textContent), { polling: 30 });
    assert.ok(host.text.includes('* two\n  * inner\n* one\n* three\n'), host.text);
    await caretIn(view, 'The first words.');
    await key(view, 'ArrowDown');
    await key(view, 'ArrowDown');
    await edits(view, host, 5);
    assert.ok(host.text.includes('## Install\n\nGet the file.\n\nThe first words.\n\n* two'), host.text);
    assert.equal(host.edits.length, 5, 'one edit for each key');
    assert.deepEqual(host.refused, []);
  }), { timeout: 120000 });

  test('a move keeps the text of odd blocks byte for byte (CRLF, no blank lines, other marks, protected parts)', (h) => {
    const odd = '# A\ntext  a \nmore\n## B\n+ x\n+ y\n\n\nTitle C\n---\n<div>raw</div>\n\n[ref]: http://x.test\n\n***\nend'.replace(/\n/g, '\r\n');
    return open(h, odd, async (view, host) => {
      await caretIn(view, 'Title C');
      await key(view, 'ArrowUp');
      await edits(view, host, 1);
      assert.deepEqual(host.refused, []);
      const c = 'Title C\r\n---\r\n<div>raw</div>\r\n\r\n[ref]: http://x.test\r\n\r\n***\r\nend';
      assert.ok(host.text.includes(c), JSON.stringify(host.text));
      assert.ok(host.text.includes('## B\r\n+ x\r\n+ y'), JSON.stringify(host.text));
      assert.ok(host.text.startsWith('# A\r\ntext  a \r\nmore\r\n'), JSON.stringify(host.text));
      assert.equal(host.text.replace(/\s/g, '').length, odd.replace(/\s/g, '').length);
      assert.ok(!/[^\r]\n/.test(host.text));
    });
  }, { timeout: 120000 });

  test('two lists that meet after a move are one list in the file and in the editor', (h) => open(h, '# T\n\n- a\n\n## H\n\n## Z\n\n- b\n', async (view, host) => {
    await caretIn(view, 'H');
    await key(view, 'ArrowDown'); // H goes below "- b"
    await edits(view, host, 1);
    assert.deepEqual(host.refused, []);
    assert.equal(host.text, '# T\n\n- a\n\n## Z\n\n- b\n\n## H\n');
    await caretIn(view, 'Z');
    await view.eval(() => { const t = window.__fsTestHooks.mdw; const v = t.editor.action((ctx) => ctx.get(t.mw.core.editorViewCtx)); let r; v.state.doc.forEach((n, p) => { if (n.textContent === 'Z') r = [p, p + n.nodeSize]; }); v.dispatch(v.state.tr.delete(r[0], r[1])); });
    await edits(view, host, 2);
    assert.deepEqual(host.refused, []);
    assert.equal(host.text, '# T\n\n- a\n\n- b\n\n## H\n');
    await view.page.waitForFunction(() => document.querySelectorAll('.md-wysiwyg .ProseMirror > ul').length === 1, { polling: 30 });
  }), { timeout: 120000 });

  test('a move is not refused: a block out of the lines between HTML and a heading, and an item into the list below', async (h) => {
    await open(h, '<div>html</div>\n\nmoved\n# H\n\nend\n', async (view, host) => {
      await caretIn(view, 'moved');
      await key(view, 'ArrowDown');
      await edits(view, host, 1);
      assert.deepEqual(host.refused, []);
      assert.equal(host.text, '<div>html</div>\n\n# H\n\nmoved\n\nend\n');
    });
    await open(h, '# T\n\n1. x\n2. yes\n\n* star\n\nend\n', async (view, host) => {
      const g = await grip(view, 'yes', ITEM);
      const star = await box(view, 'star', ITEM);
      await hold(view, g, { x: star.x + 60, y: star.y + 3 }, true);
      await view.page.mouse.up();
      await edits(view, host, 1);
      assert.deepEqual(host.refused, []);
      assert.equal(host.text, '# T\n\n1. x\n\n* yes\n* star\n\nend\n');
      // again: the editor wrote the two lists together the last time
      const g2 = await grip(view, 'star', ITEM);
      const x = await box(view, 'x', ITEM);
      await hold(view, g2, { x: x.x + 60, y: x.y + 3 }, true);
      await view.page.mouse.up();
      await edits(view, host, 2);
      assert.deepEqual(host.refused, []);
      assert.equal(host.text, '# T\n\n1. star\n2. x\n\n* yes\n\nend\n');
      const g3 = await grip(view, 'x', ITEM);
      const yes = await box(view, 'yes', ITEM);
      await hold(view, g3, { x: yes.x + 60, y: yes.y + 3 }, true);
      await view.page.mouse.up();
      await edits(view, host, 3);
      assert.deepEqual(host.refused, []);
      assert.equal(host.text, '# T\n\n1. star\n\n* x\n* yes\n\nend\n');
    });
  }, { timeout: 120000 });

  const undo = async (view) => { await view.page.keyboard.down('Control'); await view.page.keyboard.press('z'); await view.page.keyboard.up('Control'); };
  /** Two frames: a new list item sets the selection again in the first one. */
  const frames = (view) => view.eval(() => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(() => done(undefined)))));
  const drop = async (view, host, from, to, n = 1) => {
    await hold(view, await grip(view, from, ITEM), to, true);
    await view.page.mouse.up();
    await edits(view, host, n);
    assert.deepEqual(host.refused, []);
  };

  test('27: undo of a moved list item puts the caret back into the item, and the next typing goes there', async (h) => {
    for (const [text, end] of [['one\n\n- a\n- b\n\ntwo\n', '- a\n- bQ\n'], ['one\n\n1. a\n2. b\n3. c\n\ntwo\n', '1. a\n2. bQ\n3. c\n']]) {
      await open(h, text, async (view, host) => {
        await caretIn(view, 'b');
        await frames(view);
        await key(view, 'ArrowUp');
        await edits(view, host, 1);
        await undo(view);
        await view.page.waitForFunction(() => document.querySelector('.md-wysiwyg .ProseMirror').textContent.replace(/[^a-z]/g, '').startsWith('oneab'), { polling: 30 });
        await frames(view);
        assert.deepEqual(await caretText(view), ['b', 1]);
        await view.page.keyboard.type('Q');
        await edits(view, host, 2);
        assert.equal(host.text, `one\n\n${end}\ntwo\n`);
      });
    }
  }, { timeout: 120000 });

  test('a move that puts a block inside another one in the file is refused, with the reason, and the caret stays', async (h) => {
    for (const [text, at] of [['a\n\nb\n\n```js\ncode\n', 'b'], ['   foo bar\n\n1. list\n', 'foo bar'], ['  foo\n\n- list\n', 'foo']]) {
      await open(h, text, async (view, host) => {
        await caretIn(view, at);
        const caret = await caretText(view);
        await key(view, 'ArrowDown');
        await view.page.waitForFunction(() => /^It cannot go there/.test(document.querySelector('.md-status').textContent), { timeout: 15000, polling: 30 });
        await frames(view);
        assert.equal(host.text, text);
        assert.equal(host.edits.length, 0);
        assert.deepEqual(await caretText(view), caret);
        assert.equal(await view.eval(() => window.__fsTestHooks.mdw.computeEdits().edits.length), 0, 'the editor shows the file');
      });
    }
  }, { timeout: 120000 });

  test('22: the line follows a turn of the mouse wheel during the drag', (h) => open(h, `${Array.from({ length: 60 }, (_, i) => `number ${i}.`).join('\n\n')}\n`, async (view, host) => {
    const to = await box(view, 'number 8.');
    await hold(view, await grip(view, 'number 2.'), { x: 500, y: to.bottom - 3 }, true);
    await view.page.mouse.wheel({ deltaY: 300 });
    await view.page.waitForFunction(() => document.querySelector('.md-wysiwyg').scrollTop >= 299, { timeout: 15000, polling: 30 });
    await view.page.waitForFunction((y) => Math.abs(document.querySelector('.md-move-line').getBoundingClientRect().top - y) < 40, { timeout: 15000, polling: 30 }, to.bottom);
    const line = (await shown(view)).line;
    const next = await view.eval((y) => [...document.querySelectorAll('.md-wysiwyg .ProseMirror > p')].find((p) => p.getBoundingClientRect().top >= y).textContent, line.y);
    assert.notEqual(next, 'number 9.');
    await view.page.mouse.up();
    await edits(view, host, 1);
    assert.ok(host.text.includes(`number 2.\n\n${next}`), 'it landed at the line');
  }, { page: { height: 800 } }), { timeout: 120000 });

  test('22: at its own place there is no line and no "not allowed"; a drop there changes nothing', (h) => open(h, DOC, async (view, host) => {
    for (const [name, sel, other] of [['Install', undefined, 'Get the file.'], ['The first words.', undefined, 'Install'], ['one', ITEM, 'two']]) {
      const g = await grip(view, name, sel);
      const [own, next] = [await box(view, name, sel), await box(view, other, sel)];
      for (const y of name === 'Install' ? [own.y + own.h / 2] : [own.y + own.h / 2, next.y + 2]) {
        await view.page.mouse.move(g.x, g.y);
        await view.page.mouse.down();
        await view.page.mouse.move(500, y - 5);
        await view.page.mouse.move(500, y);
        await view.page.waitForFunction(() => document.body.classList.contains('md-moving') && !document.body.classList.contains('md-move-no') && document.querySelector('.md-move-line').hidden, { timeout: 15000, polling: 30 });
        await view.page.mouse.up();
        await view.page.waitForFunction(() => document.querySelector('.md-status').textContent === 'Nothing was moved.', { timeout: 15000, polling: 30 });
        await grip(view, name, sel);
      }
    }
    assert.equal(host.edits.length, 0);
    assert.equal(await view.eval(() => document.querySelector('.milkdown-block-handle').getAttribute('aria-hidden')), 'true', 'for the mouse only');
  }), { timeout: 120000 });

  test('26: Enter, Backspace and typing keep the breaks and spaces of the other lines', async (h) => {
    const text = '# Head  \n\none  \ntwo  \nthree \nfour\n\nlast \nline  \n';
    await open(h, text, async (view, host) => {
      const at = (t, n) => view.eval((t, n) => { const w = window.__fsTestHooks.mdw; const v = w.editor.action((ctx) => ctx.get(w.mw.core.editorViewCtx)); let at = -1; v.state.doc.descendants((node, p) => { if (node.isText && node.text.includes(t)) at = p + node.text.indexOf(t) + n; }); v.focus(); v.dispatch(v.state.tr.setSelection(w.mw.proseState.TextSelection.create(v.state.doc, at))); }, t, n);
      await at('three', 2);
      await view.page.keyboard.press('Enter');
      await edits(view, host, 1);
      const split = text.replace('three', 'th\n\nree');
      assert.equal(host.text, split);
      await at('last', 0);
      await view.page.keyboard.press('Backspace');
      await edits(view, host, 2);
      assert.equal(host.text, split.replace('four\n\nlast', 'fourlast'));
      await at('Head', 4);
      await view.page.keyboard.type('X');
      await edits(view, host, 3);
      assert.ok(host.text.startsWith('# HeadX  \n'), host.text);
      assert.deepEqual(host.refused, []);
    });
  }, { timeout: 120000 });

  test('26: a moved list item and the items around it keep their breaks and spaces, in the list, out of it and in another list', async (h) => {
    await open(h, '- a one \n  two\n- b  \n  bb\n- c \n  cc\n', async (view, host) => {
      await caretIn(view, 'bb');
      await key(view, 'ArrowUp');
      await edits(view, host, 1);
      assert.equal(host.text, '- b  \n  bb\n- a one \n  two\n- c \n  cc\n');
      await key(view, 'ArrowDown'); // the text it has written itself is the start of the next move
      await edits(view, host, 2);
      assert.equal(host.text, '- a one \n  two\n- b  \n  bb\n- c \n  cc\n');
    });
    await open(h, '- a\n- a2  \n  brk\n\n1) x  \n   y\n2) z\n\npara\n\nend\n', async (view, host) => {
      const z = await box(view, 'z', ITEM);
      await drop(view, host, 'a2', { x: z.x + 60, y: z.bottom - 3 });
      assert.equal(host.text, '- a\n\n1) x  \n   y\n2) z\n3) a2  \n   brk\n\npara\n\nend\n');
      const p = await box(view, 'para');
      await drop(view, host, 'a2', { x: 500, y: p.bottom - 3 }, 2);
      assert.equal(host.text, '- a\n\n1) x  \n   y\n2) z\n\npara\n\n1) a2  \n   brk\n\nend\n');
    });
  }, { timeout: 120000 });

  test('two lists that a move brings together stay two lists; when that cannot be, the page says so', async (h) => {
    const tops = (view) => view.eval(() => [...document.querySelectorAll('.md-wysiwyg .ProseMirror > *')].map((e) => e.tagName).join(' '));
    for (const [text, end, what = 'para', dir = 'ArrowDown'] of [
      ['1. a\n2. b\n\npara\n\n1. c \n2. d\n', '1. a\n2. b\n\n1) c \n2) d\n\npara\n'],
      ['- a\n\npara\n\n- c\n  - d\n\n* e\n', '- a\n\n* c\n  * d\n\npara\n\n* e\n'],
      ['* z\n\npara\n\n- a\n\nmore\n\n- c\n\n* e\n', '* z\n\npara\n\nmore\n\n- a\n\n+ c\n\n* e\n', 'more', 'ArrowUp'],
    ]) {
      await open(h, text, async (view, host) => {
        await caretIn(view, what);
        await key(view, dir);
        await edits(view, host, 1);
        assert.deepEqual(host.refused, []);
        assert.equal(host.text, end);
        // typed after the move: the list is written with its new mark
        await caretIn(view, 'c');
        await view.page.keyboard.type('X');
        await edits(view, host, 2);
        assert.equal(host.text.replace('X', ''), end);
        const before = await tops(view);
        await view.push(host.update());
        await view.settle();
        assert.equal(await tops(view), before);
        assert.equal(await view.eval(() => document.querySelectorAll('.md-wysiwyg .fs-raw').length), 0);
      });
    }
    await open(h, '1) z\n\n1. a\n\npara\n\n1. c\n\n1) d\n', async (view, host) => {
      const g = await grip(view, 'para');
      const d = await box(view, 'd', '.ProseMirror > ol:last-child');
      await hold(view, g, { x: 500, y: d.bottom - 2 }, true);
      await view.page.mouse.up();
      await edits(view, host, 1);
      assert.equal(host.text, '1) z\n\n1. a\n\n1. c\n\n1) d\n\npara\n');
      await view.page.waitForFunction(() => /The two lists are now one list\. Ctrl\+Z brings them back\./.test(document.querySelector('.md-status').textContent), { polling: 30 });
    });
  }, { timeout: 180000 });

  test('a click on the handle of a heading selects its section: Copy, Cut and Delete take all of it, one undo step', async (h) => {
    const text = '# T\n\n## S\n\nbody one\n\n- item\n\n---\n\n## U\n\nx\n';
    const without = '# T\n\n## U\n\nx\n';
    for (const [k, ctrl] of [['Delete', false], ['Backspace', false], ['x', true]]) {
      await open(h, text, async (view, host) => {
        const g = await grip(view, 'S');
        await view.page.mouse.click(g.x, g.y);
        await view.settle();
        assert.ok((await shown(view)).box, 'the frame');
        const copied = await view.eval(() => { const data = new DataTransfer(); document.querySelector('.md-wysiwyg .ProseMirror').dispatchEvent(new ClipboardEvent('copy', { clipboardData: data, bubbles: true, cancelable: true })); return data.getData('text/html'); });
        for (const part of ['S', 'body one', 'item', '<hr']) assert.ok(copied.includes(part), copied);
        assert.ok(!copied.includes('>U<'), copied);
        if (ctrl) await view.page.keyboard.down('Control');
        await view.page.keyboard.press(k);
        if (ctrl) await view.page.keyboard.up('Control');
        await edits(view, host, 1);
        assert.equal(host.text, without, k);
        assert.equal(host.edits.length, 1);
        await undo(view);
        await view.page.waitForFunction(() => document.querySelector('.ProseMirror').textContent.includes('body one'), { polling: 30 });
        assert.equal(host.text, text);
      });
    }
  }, { timeout: 120000 });

  test('Enter right after a click works at the place of the click, not at the old caret', async (h) => {
    for (let i = 0; i < 5; i++) {
      await open(h, 'one\n\ntwo\n\nthree\n', async (view, host) => {
        await view.page.click('.md-wysiwyg .ProseMirror p:nth-of-type(2)');
        await view.page.keyboard.press('End');
        await view.page.keyboard.press('Enter');
        await view.page.keyboard.type('new');
        await view.page.waitForFunction(() => document.querySelector('.md-wysiwyg .ProseMirror').textContent.includes('new'), { polling: 30 });
        await view.eval(() => document.activeElement.blur()); // sends it
        await view.page.waitForFunction(() => { const t = window.__fsTestHooks.mdw; return !t.state.inflight && !t.computeEdits().edits.length; }, { polling: 30 });
        assert.equal(host.text, 'one\n\ntwo\n\nnew\n\nthree\n');
      });
    }
  }, { timeout: 120000 });

  test('28: the handle is beside its block and over no text, in wide and narrow panels, after a scroll and at another zoom', async (h) => {
    const text = `${DOC}\n${'long text '.repeat(400)}\n\n\`\`\`\n${'line\n'.repeat(80)}\`\`\`\n\nEnd.\n`;
    for (const width of [1200, 700, 420]) {
      await open(h, text, async (view) => {
        const check = async (label) => {
          const r = await view.eval(() => {
            const g = document.querySelector('.milkdown-block-handle[data-show="true"]').getBoundingClientRect();
            const s = document.querySelector('.md-wysiwyg').getBoundingClientRect();
            const hits = [];
            const walk = document.createTreeWalker(document.querySelector('.md-wysiwyg .ProseMirror'), NodeFilter.SHOW_TEXT);
            for (let n = walk.nextNode(); n; n = walk.nextNode()) {
              const range = document.createRange(); range.selectNodeContents(n);
              for (const c of range.getClientRects()) if (c.width && c.left < g.right - 1 && c.right > g.left + 1 && c.top < g.bottom - 1 && c.bottom > g.top + 1) hits.push(n.data.slice(0, 20));
            }
            return { hits, in: g.left >= s.left && g.top >= s.top - 1 && g.bottom <= s.bottom + 1, g: { x: g.left, r: g.right, y: g.top } };
          });
          assert.deepEqual(r.hits, [], `${label}: over text`);
          assert.ok(r.in, `${label}: ${JSON.stringify(r)}`);
        };
        for (const [t, sel] of [['Guide', '.ProseMirror > h1'], ['The first words.'], ['two', ITEM], ['inner', ITEM], ['const a'], ['Last words.']]) {
          await view.eval((t, sel) => [...document.querySelectorAll(`.md-wysiwyg :is(${sel ?? '.ProseMirror > *'})`)].findLast((el) => el.textContent.includes(t)).scrollIntoView({ block: 'center' }), t, sel);
          await view.settle();
          await grip(view, t, sel);
          await check(`${width} ${t}`);
        }
        // a zoomed page: the handle goes on with its block
        await zoomTo(view, 1.5);
        await view.settle();
        await view.eval(() => document.querySelector('.md-wysiwyg .ProseMirror > h1').scrollIntoView({ block: 'center' }));
        await view.settle();
        await grip(view, 'Guide', '.ProseMirror > h1');
        await check(`${width} zoom`);
        // the middle of a block that is taller than the view
        await view.eval(() => { const s = document.querySelector('.md-wysiwyg'); const p = [...s.querySelectorAll('.ProseMirror > pre')].at(-1); s.scrollTop += p.getBoundingClientRect().top - s.getBoundingClientRect().top + 600; });
        await view.settle();
        await view.page.mouse.move(width / 2 + 3, 400);
        await view.page.waitForFunction(() => { const g = document.querySelector('.milkdown-block-handle[data-show="true"]')?.getBoundingClientRect(); const s = document.querySelector('.md-wysiwyg').getBoundingClientRect(); return g && g.top >= s.top && g.top < s.top + 20; }, { timeout: 15000, polling: 30 });
        await check(`${width} tall`);
        await zoomTo(view, 3);
        await view.eval(() => document.querySelector('.md-wysiwyg .ProseMirror > h1').scrollIntoView({ block: 'center' }));
        await view.settle();
        await grip(view, 'Guide', '.ProseMirror > h1');
        await check(`${width} largest zoom`);
      }, { page: { width, height: 700 } });
    }
  }, { timeout: 240000 });

  test('28: the handle goes away while you type and comes back when the mouse moves', (h) => open(h, DOC, async (view) => {
    await caretIn(view, 'Run it.');
    const g = await grip(view, 'Run it.');
    await view.page.mouse.move(g.x + 60, g.y);
    await view.page.keyboard.press('End');
    await view.page.waitForFunction(() => { const t = window.__fsTestHooks.mdw; const { $head } = t.editor.action((ctx) => ctx.get(t.mw.core.editorViewCtx)).state.selection; return $head.parentOffset === 7; }, { polling: 30 });
    await view.page.keyboard.press('Enter'); // the text under the pointer moves
    await view.page.keyboard.type('/');
    await view.page.waitForSelector('.milkdown-slash-menu[data-show="true"]');
    await view.settle();
    assert.equal(await view.eval(() => document.querySelector('.milkdown-block-handle').dataset.show), 'false');
    await view.page.keyboard.press('Escape');
    await view.page.waitForSelector('.milkdown-slash-menu[data-show="false"]');
    await view.page.mouse.move(g.x + 64, g.y);
    await view.page.waitForSelector('.milkdown-block-handle[data-show="true"]');
  }), { timeout: 120000 });

  test('26: a space at a line end does not make a paragraph Markdown source, and stays in the file', (h) => {
    const text = 'One line \nand two\nand three  \n\n## Head \n\n- item \n- two\n\nHard  \nbreak\n';
    return open(h, text, async (view, host) => {
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.md-wysiwyg .fs-raw')].map((e) => e.textContent)), []);
      const typeAt = (t, s) => view.eval((t, s) => { const w = window.__fsTestHooks.mdw; const v = w.editor.action((ctx) => ctx.get(w.mw.core.editorViewCtx)); let at = -1; v.state.doc.descendants((n, p) => { if (n.isText && n.text.includes(t)) at = p + n.text.indexOf(t) + t.length; }); v.dispatch(v.state.tr.insertText(s, at)); }, t, s);
      await typeAt('and two', 'X');
      await edits(view, host, 1);
      assert.equal(host.text, text.replace('and two', 'and twoX'));
      await typeAt('One line', 'Y');
      await edits(view, host, 2);
      await typeAt('item', 'Z');
      await edits(view, host, 3);
      assert.equal(host.text, text.replace('and two', 'and twoX').replace('One line', 'One lineY').replace('item', 'itemZ'));
      assert.deepEqual(host.refused, []);
    });
  }, { timeout: 120000 });

  test('25: Ctrl+F finds in Edit with the bar and keys of the Preview, follows the typing, and the match is selected at the end', (h) => open(h, `${DOC}\n1. first\n2. apple Pie\n\n${'Fill.\n\n'.repeat(60)}An **app**le at the end.\n`, async (view, host) => {
    const count = (text) => view.page.waitForFunction((text) => document.querySelector('.md-find .pdf-find-status').textContent === text, { timeout: 15000, polling: 30 }, text);
    const ctrl = async (k) => { await view.page.keyboard.down('Control'); await view.page.keyboard.press(k); await view.page.keyboard.up('Control'); };
    await caretIn(view, 'The first words.');
    await ctrl('f');
    await view.page.waitForSelector('.md-find:not([hidden])');
    assert.equal(await view.eval(() => document.activeElement === document.querySelector('.md-find input')), true);
    await view.page.keyboard.type('apple');
    await count('1 of 2');
    await view.page.keyboard.press('ArrowDown'); // also over formatting; the page scrolls there
    await count('2 of 2');
    await view.page.waitForFunction(() => { const r = CSS.highlights.get('md-find-current'); const box = [...r][0]?.getBoundingClientRect(); const s = document.querySelector('.md-wysiwyg').getBoundingClientRect(); return document.querySelector('.md-wysiwyg').scrollTop > 0 && box.top > s.top && box.bottom < s.bottom; }, { timeout: 15000, polling: 30 });
    assert.equal(await view.eval(() => document.querySelectorAll('.md-find-marks > .md-find-mark').length), 2);
    await view.page.keyboard.press('Escape');
    await view.page.waitForSelector('.md-find', { hidden: true });
    assert.equal(await view.eval(() => getSelection().toString()), 'apple');
    await view.page.keyboard.type('pear');
    await edits(view, host, 1);
    assert.ok(host.text.includes('pear') && host.text.endsWith(' at the end.\n') && !host.text.includes('**app**le'), host.text.slice(-60));
    assert.equal(host.edits.length, 1, 'the search itself changed nothing');
    // the numbers of a list are not text of the file
    await ctrl('f');
    await view.page.keyboard.type('2. ap');
    await count('No results');
    await ctrl('a');
    await view.page.keyboard.type('fill.');
    await count('1 of 60');
    await view.page.keyboard.press('Escape');
    // the bar follows the typing
    await ctrl('f');
    await count('1 of 60');
    await caretIn(view, 'Last words.');
    await view.page.keyboard.type(' Fill. ');
    await count('2 of 61'); // the new one is above, the current match stays the current one
    assert.deepEqual(host.refused, []);
  }), { timeout: 120000 });

  test('27: Ctrl+click on a link to a heading takes the caret there; undo and redo of typing put the caret back', (h) => open(h, `# T\n\nGo to [the end](#end).\n\nWrite here.\n\n${'Fill.\n\n'.repeat(60)}## End\n\nDone.\n`, async (view, host) => {
    await caretIn(view, 'Write here.');
    await view.page.keyboard.press('End');
    await view.page.waitForFunction(() => { const t = window.__fsTestHooks.mdw; return t.editor.action((ctx) => ctx.get(t.mw.core.editorViewCtx)).state.selection.$head.parentOffset === 11; }, { polling: 30 });
    await view.page.keyboard.type(' More');
    await edits(view, host, 1);
    await caretIn(view, 'Done.');
    const press = async (k) => { await view.page.keyboard.down('Control'); await view.page.keyboard.press(k); await view.page.keyboard.up('Control'); };
    await press('z');
    await view.page.waitForFunction(() => !document.querySelector('.ProseMirror').textContent.includes('More'), { polling: 30 });
    await view.settle();
    assert.deepEqual(await caretText(view), ['Write here.', 11]);
    await caretIn(view, 'Done.');
    await press('y');
    await view.page.waitForFunction(() => document.querySelector('.ProseMirror').textContent.includes('More'), { polling: 30 });
    await view.settle();
    assert.deepEqual(await caretText(view), ['Write here. More', 16]);
    await view.page.keyboard.down('Control');
    await view.page.click('.md-wysiwyg .ProseMirror a[href="#end"]');
    await view.page.keyboard.up('Control');
    await view.settle();
    assert.deepEqual(await caretText(view), ['End', 0]);
    await view.page.keyboard.type('The ');
    await edits(view, host, 2);
    assert.ok(host.text.includes('## The End\n'), host.text);
  }), { timeout: 120000 });
});
