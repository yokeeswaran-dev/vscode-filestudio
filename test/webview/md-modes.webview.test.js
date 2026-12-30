// Markdown modes (v0.2.0, P6): toolbar (radiogroup Preview | Edit | Text edit, keys, disabled Edit), TOC tree, the Edit mode
// editor (0 edits after load, typing -> one edit, keys -> commands, flush, protected blocks, read-only, fallbacks).
// A mock host answers like MarkdownView in src/viewerProvider.ts, with the real renderers (markdownBlocks,
// applyMdTextEdits, verifyMdEdit, renderMarkdown).
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const H = require('./harness');
const { mdHost } = require('./md-host');

const ROOT = path.join(__dirname, '..', '..');

const DOC = [
  '# Title',
  '',
  'First paragraph with **bold** and a [link](https://example.com/).',
  '',
  '## Section A',
  '',
  '- item one',
  '- item two',
  '',
  '### Sub A1',
  '',
  'Text under A1.',
  '',
  '## Section B',
  '',
  '```js',
  'const a = 1;',
  '```',
  '',
  '<div class="raw">raw html block</div>',
  '',
  'Last paragraph.',
  '',
].join('\n');

const radios = (view) => view.eval(() => [...document.querySelectorAll('.md-modes [role=radio]')].map((b) => ({ mode: b.dataset.mode, checked: b.getAttribute('aria-checked'), disabled: b.getAttribute('aria-disabled'), tab: b.tabIndex, title: b.title })));
const status = (view) => view.eval(() => document.querySelector('.md-status')?.textContent ?? '');
const waitEditor = (view) => view.page.waitForFunction(() => document.querySelector('.md-wysiwyg:not([hidden]) .milkdown .ProseMirror'), { timeout: 20000, polling: 50 });
const toWysiwyg = async (view) => {
  await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
  await waitEditor(view);
  await view.settle();
};
const sendKey = async (view, ...keys) => {
  for (const k of keys) await view.page.keyboard.press(k);
};
/** Caret at the end of the first block containing `text` inside the editor. */
async function caretIn(view, text, selector = 'p') {
  await view.page.evaluate(
    (text, selector) => {
      const el = [...document.querySelectorAll(`.md-wysiwyg .ProseMirror ${selector}`)].find((e) => e.textContent.includes(text));
      if (!el) throw new Error(`no ${selector} with ${text}`);
      const range = document.createRange();
      range.selectNodeContents(el);
      range.collapse(false);
      const sel = getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
      document.querySelector('.md-wysiwyg .ProseMirror').focus();
    },
    text,
    selector,
  );
}

H.suite('markdown modes (P6)', ({ test }) => {
  // ----- toolbar -----
  test('toolbar: a radiogroup Preview | Edit | Text edit, Preview checked, one tab stop; no Split or WYSIWYG text; the TOC button is a toggle', async (h) =>
    h.use(mdHost('modes.md', DOC), {}, async (view) => {
      const group = await view.eval(() => {
        const g = document.querySelector('.md-modes');
        return { role: g.getAttribute('role'), label: g.getAttribute('aria-label'), n: g.querySelectorAll('[role=radio]').length };
      });
      assert.deepEqual(group, { role: 'radiogroup', label: 'Markdown view', n: 3 });
      const labels = await view.eval(() => [...document.querySelectorAll('.md-toolbar button')].map((b) => b.textContent));
      assert.deepEqual(labels.slice(0, 4), ['', 'Preview', 'Edit', 'Text edit']);
      assert.ok(!labels.some((l) => /split|wysiwyg/i.test(l)), `labels: ${labels}`);
      assert.deepEqual((await radios(view)).map((r) => [r.mode, r.checked, r.tab]), [['preview', 'true', 0], ['wysiwyg', 'false', -1], ['text', 'false', -1]]);
      const toc = await view.eval(() => ({ pressed: document.querySelector('.md-toc-btn').getAttribute('aria-pressed'), hidden: document.querySelector('.md-toc').hidden, controls: document.querySelector('.md-toc-btn').getAttribute('aria-controls') }));
      assert.deepEqual(toc, { pressed: 'false', hidden: true, controls: 'md-toc' });
      assert.equal(await view.eval(() => getComputedStyle(document.querySelector('.md-view')).position), 'relative');
      assert.equal(await view.eval(() => getComputedStyle(document.querySelector('.md-app')).position), 'fixed');
    }));

  test('toolbar keys: arrows move the focus and choose the mode (roving tabindex), Home / End jump; the host is told', async (h) => {
    const host = mdHost('keys.md', DOC);
    return h.use(host, {}, async (view) => {
      await view.page.focus('.md-mode-btn[data-mode="preview"]');
      await sendKey(view, 'ArrowRight');
      await waitEditor(view);
      assert.deepEqual((await radios(view)).map((r) => [r.mode, r.checked, r.tab]), [['preview', 'false', -1], ['wysiwyg', 'true', 0], ['text', 'false', -1]]);
      assert.equal(await view.eval(() => document.activeElement.dataset.mode), 'wysiwyg');
      assert.deepEqual(host.modes.slice(-1), ['wysiwyg']);
      await sendKey(view, 'Home');
      await view.settle();
      assert.equal((await radios(view))[0].checked, 'true');
      assert.deepEqual(host.modes.slice(-1), ['preview']);
      await sendKey(view, 'ArrowLeft'); // wraps to Text edit
      await view.page.waitForSelector('.md-text:not([hidden]) .cm-content', { timeout: 20000 });
      assert.equal((await radios(view))[2].checked, 'true');
      assert.equal(await view.eval(() => document.querySelector('.md-app').dataset.mode), 'text');
    });
  });

  test('a disabled Edit (read-only file) stays focusable with aria-disabled and says why; nothing is sent', async (h) => {
    const reason = 'This file is read-only (files.readonlyInclude).';
    const host = mdHost('ro.md', DOC, { editState: { editable: false, code: 'readOnly', reason, kinds: [] } });
    return h.use(host, {}, async (view) => {
      const wys = (await radios(view))[1];
      assert.equal(wys.disabled, 'true');
      assert.match(wys.title, /read-only/);
      await view.page.focus('.md-mode-btn[data-mode="wysiwyg"]');
      assert.equal(await view.eval(() => document.activeElement.dataset.mode), 'wysiwyg');
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      assert.equal(await status(view), reason);
      assert.equal((await radios(view))[0].checked, 'true', 'still Preview');
      assert.deepEqual(host.modes, []);
      assert.equal(await view.eval(() => document.querySelector('.md-status').getAttribute('aria-live')), 'polite');
    });
  });

  for (const [width, fonts] of [[226, ''], [180, ''], [226, 'wide'], [180, 'wide']]) {
    test(`narrow panel (${width}px${fonts && ', wide letters'}): no tool is cut off and nothing scrolls sideways; VS Code's text editor is in the More menu`, async (h) =>
      h.use(mdHost('narrow.md', DOC), { width, fonts }, async (view) => {
        const r = await view.eval(() => {
          const bar = document.querySelector('.md-toolbar');
          const box = bar.getBoundingClientRect();
          return {
            barScroll: bar.scrollWidth - bar.clientWidth,
            pageScroll: document.documentElement.scrollWidth - document.documentElement.clientWidth,
            buttons: [...bar.querySelectorAll('button:not([hidden], .md-width-btn)')].map((b) => {
              const x = b.getBoundingClientRect();
              const hit = document.elementFromPoint(x.left + x.width / 2, x.top + x.height / 2);
              return { text: b.textContent || b.title, off: b.offsetParent === null, inside: x.left >= box.left - 0.5 && x.right <= box.right + 0.5 && x.bottom <= box.bottom + 0.5, hit: !!hit && b.contains(hit) };
            }),
          };
        });
        assert.ok(r.barScroll <= 0 && r.pageScroll <= 0, JSON.stringify(r));
        assert.deepEqual(r.buttons.filter((b) => !b.off && (!b.inside || !b.hit)), [], 'buttons cut off or covered');
        await view.page.click('.fv-more');
        assert.ok(await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].some((b) => b.textContent === 'Open in VS Code text editor')));
      }));
  }

  for (const width of [520, 640, 800]) {
    test(`${width}px panel: a long status message or the Edit anyway button does not make the toolbar taller (no layout shift)`, async (h) =>
      h.use(mdHost('shift.md', DOC), { width }, async (view) => {
        const measure = () =>
          view.eval(() => [document.querySelector('.md-toolbar').getBoundingClientRect().height, document.querySelector('.md-body').getBoundingClientRect().top].map(Math.round));
        // Verdana: as wide as the system font of many Linux desktops.
        await view.eval(() => document.querySelectorAll('.md-toolbar, .md-toolbar *').forEach((e) => (e.style.fontFamily = 'Verdana')));
        const before = await measure();
        await view.eval(() => {
          document.querySelector('.md-status').textContent = 'FileStudio could not save your last change. The editor was reloaded from the file.';
        });
        assert.deepEqual(await measure(), before, 'long status');
        await view.eval(() => {
          document.querySelector('.md-anyway').hidden = false;
        });
        assert.deepEqual(await measure(), before, 'long status + Edit anyway');
      }));
  }

  for (const theme of ['light', 'hc', 'hcl']) {
    test(`${theme}: the three modes have one height; in high contrast Text edit shows a hover outline`, async (h) =>
      h.use(mdHost('btn.md', DOC), { theme }, async (view) => {
        const heights = await view.eval(() => [...document.querySelectorAll('.md-mode-btn')].map((b) => b.getBoundingClientRect().height));
        assert.equal(new Set(heights).size, 1, String(heights));
        if (theme === 'light') return;
        await view.page.hover('.md-mode-btn[data-mode="text"]');
        assert.equal(await view.eval(() => getComputedStyle(document.querySelector('.md-mode-btn[data-mode="text"]')).outlineStyle), 'dashed');
      }));
  }

  test('too large for Edit: the button is off with the host\'s reason; Text edit still works', async (h) => {
    const reason = 'This file is too large for Edit mode. Use Text edit to change the Markdown source.';
    const host = mdHost('big.md', DOC, { limits: { wysiwyg: false, reason } });
    return h.use(host, {}, async (view) => {
      assert.equal((await radios(view))[1].disabled, 'true');
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      assert.equal(await status(view), reason);
      await view.page.click('.md-mode-btn[data-mode="text"]');
      await view.page.waitForSelector('.md-text:not([hidden]) .cm-content', { timeout: 20000 });
      assert.deepEqual(host.modes, ['text']);
    });
  });

  test('the mode chosen on the toolbar is kept in the webview state and used after a reload', async (h) => {
    const host = mdHost('state.md', DOC);
    return h.use(host, {}, async (view) => {
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      host.mode = 'preview'; // a new panel of the host starts in its default mode again
      host.modes.length = 0;
      await view.reload();
      assert.equal((await radios(view))[1].checked, 'true');
      assert.ok(host.modes.includes('wysiwyg'), 'the host is told about the mode the panel is really in');
    });
  });

  // ----- TOC -----
  test('TOC: a tree of the headings (skipped levels nest), keys, collapse state kept in the state; click scrolls', async (h) => {
    const text = '# One\n\ntext\n\n### Deep (skips h2)\n\ntext\n\n## Two\n\n' + 'filler\n\n'.repeat(60) + '## Three\n\n' + 'tail\n\n'.repeat(60);
    const host = mdHost('toc.md', text);
    return h.use(host, {}, async (view) => {
      await view.page.click('.md-toc-btn');
      assert.equal(await view.eval(() => document.querySelector('.md-toc').hidden), false);
      assert.equal(await view.eval(() => document.querySelector('.md-toc-btn').getAttribute('aria-pressed')), 'true');
      const tree = await view.eval(() =>
        [...document.querySelectorAll('.md-toc-row')].map((r) => [r.textContent, r.getAttribute('aria-level'), r.getAttribute('aria-expanded')]),
      );
      assert.deepEqual(tree, [['One', '1', 'true'], ['Deep (skips h2)', '2', null], ['Two', '2', null], ['Three', '2', null]]);
      assert.equal(await view.eval(() => document.querySelector('.md-toc-list').getAttribute('role')), 'tree');
      // keys
      await view.page.focus('.md-toc-row[data-key^="one@"]');
      await sendKey(view, 'ArrowDown');
      assert.match(await view.eval(() => document.activeElement.textContent), /Deep/);
      await sendKey(view, 'ArrowLeft'); // to the parent
      assert.equal(await view.eval(() => document.activeElement.textContent), 'One');
      await sendKey(view, 'ArrowLeft'); // collapses it
      assert.equal(await view.eval(() => document.activeElement.getAttribute('aria-expanded')), 'false');
      assert.equal(await view.eval(() => [...document.querySelectorAll('.md-toc-row')].filter((r) => r.getClientRects().length).length), 1, 'the children are hidden');
      await sendKey(view, 'ArrowRight'); // expands it again
      assert.equal(await view.eval(() => document.activeElement.getAttribute('aria-expanded')), 'true');
      await sendKey(view, 'End');
      assert.equal(await view.eval(() => document.activeElement.textContent), 'Three');
      // Enter scrolls the preview to the heading and moves the highlight
      await sendKey(view, 'Enter');
      await view.after(200);
      assert.ok((await view.eval(() => document.querySelector('.md-view').scrollTop)) > 300);
      await view.page.waitForFunction(() => document.querySelector('.md-toc-row[aria-current="location"]')?.textContent === 'Three', { timeout: 4000 });
      // collapse One again: the saved state survives a rebuild (an update) and a reload
      await sendKey(view, 'Home');
      await sendKey(view, 'ArrowLeft');
      assert.equal(await view.eval(() => document.activeElement.getAttribute('aria-expanded')), 'false');
      host.text = host.text + '\nmore\n';
      host.version++;
      await view.push(host.update());
      await view.settle();
      assert.equal(await view.eval(() => document.querySelector('.md-toc-row[data-key^="one@"]').getAttribute('aria-expanded')), 'false');
      await view.reload();
      assert.equal(await view.eval(() => document.querySelector('.md-toc').hidden), false, 'open state kept');
      assert.equal(await view.eval(() => document.querySelector('.md-toc-row[data-key^="one@"]').getAttribute('aria-expanded')), 'false');
    });
  });

  test('TOC: Escape on an entry closes the panel (state saved) and puts the focus back on the TOC button', async (h) => {
    const host = mdHost('toc-esc.md', DOC);
    return h.use(host, {}, async (view) => {
      await view.page.click('.md-toc-btn');
      assert.equal(await view.eval(() => document.querySelector('.md-toc').hidden), false);
      await view.page.focus('.md-toc-row[data-key^="section-a@"]');
      await sendKey(view, 'ArrowDown'); // any entry
      assert.equal(await view.eval(() => document.activeElement.classList.contains('md-toc-row')), true, 'the focus is on an entry');
      await sendKey(view, 'Escape');
      assert.equal(await view.eval(() => document.querySelector('.md-toc').hidden), true, 'closed');
      assert.equal(await view.eval(() => document.querySelector('.md-toc-btn').getAttribute('aria-pressed')), 'false');
      assert.equal(await view.eval(() => document.activeElement === document.querySelector('.md-toc-btn')), true, 'focus on the toggle');
      await view.reload();
      assert.equal(await view.eval(() => document.querySelector('.md-toc').hidden), true, 'closed state kept');
      // Escape elsewhere (the toolbar) does nothing to the TOC
      await view.page.click('.md-toc-btn');
      await view.page.focus('.md-mode-btn[data-mode="preview"]');
      await sendKey(view, 'Escape');
      assert.equal(await view.eval(() => document.querySelector('.md-toc').hidden), false);
    });
  });

  // ----- Edit mode -----
  test('Edit mode: the editor opens, protected blocks are raw text, nothing is sent (0 edits after load), back to Preview', async (h) => {
    const host = mdHost('wys.md', DOC);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      assert.deepEqual(host.modes, ['wysiwyg']);
      const info = await view.eval(() => ({
        h1: document.querySelector('.md-wysiwyg .ProseMirror h1')?.textContent,
        raw: [...document.querySelectorAll('.md-wysiwyg pre.fs-raw')].map((p) => [p.dataset.kind, p.textContent]),
        previewHidden: document.querySelector('.md-view').hidden,
        editable: document.querySelector('.md-wysiwyg .ProseMirror').getAttribute('contenteditable'),
      }));
      assert.equal(info.h1, 'Title');
      assert.deepEqual(info.raw, [['html_block', '<div class="raw">raw html block</div>']]);
      assert.equal(info.previewHidden, true);
      assert.equal(info.editable, 'true');
      await view.after(900);
      assert.deepEqual(await view.posted('edit'), [], '0 edits after load');
      assert.equal(host.text, DOC);
      await view.page.click('.md-mode-btn[data-mode="preview"]');
      await view.page.waitForFunction(() => !document.querySelector('.md-view').hidden && document.querySelector('.md-article h1'), { timeout: 5000 });
      assert.equal(await view.eval(() => document.querySelector('.md-wysiwyg').hidden), true);
      assert.equal(host.text, DOC);
    });
  });

  test('Edit mode: typing a word is ONE edit that changes only that word; the answer and the update keep the editor in step', async (h) => {
    const host = mdHost('type.md', DOC);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      await caretIn(view, 'Last paragraph');
      await view.page.keyboard.type(' typed');
      await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'edit'), { timeout: 4000, polling: 30 });
      await view.settle();
      assert.equal(host.text, DOC.replace('Last paragraph.', 'Last paragraph. typed'));
      assert.equal(host.edits.length, 1);
      assert.deepEqual(host.edits[0].map((e) => e.text), [' typed']);
      assert.deepEqual(host.refused, []);
      // more typing continues from the accepted state
      await view.page.keyboard.type(' more');
      await view.page.waitForFunction(() => window.__posted.filter((m) => m.type === 'edit').length >= 2, { timeout: 4000, polling: 30 });
      await view.settle();
      assert.equal(host.text, DOC.replace('Last paragraph.', 'Last paragraph. typed more'));
    });
  });

  test('Edit mode: Enter sends at once; the text of a protected block is edited as plain text', async (h) => {
    const host = mdHost('enter.md', DOC);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      await caretIn(view, 'raw html block', 'pre.fs-raw');
      await view.page.keyboard.type('X');
      await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'edit'), { timeout: 4000, polling: 30 });
      await view.settle();
      assert.equal(host.text, DOC.replace('raw html block</div>', 'raw html block</div>X'));
    });
  });

  test('Edit mode: Escape in the text puts the focus on the mode button (a way out of the editor); nothing is sent', async (h) => {
    const host = mdHost('esc.md', DOC);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      await caretIn(view, 'Last paragraph');
      await view.clearPosted();
      const where = () => view.eval(() => ({ mode: document.activeElement?.dataset?.mode ?? null, inEditor: Boolean(document.activeElement?.closest('.ProseMirror')) }));
      assert.deepEqual(await where(), { mode: null, inEditor: true });
      await sendKey(view, 'Escape');
      assert.deepEqual(await where(), { mode: 'wysiwyg', inEditor: false });
      await view.after(600);
      assert.deepEqual(await view.posted('edit'), [], 'no edit');
      assert.equal(host.text, DOC);
      // Tab from the mode button is the way back (roving tabindex: the chosen mode is the tab stop)
      assert.equal(await view.eval(() => document.activeElement.tabIndex), 0);
    });
  });

  test('Edit mode: Escape that something else in the editor already used (a menu, a link box) is left alone', async (h) => {
    const host = mdHost('esc2.md', DOC);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      await caretIn(view, 'Last paragraph');
      // like the block menu of the editor: a window listener in the capture phase takes the Escape
      await view.eval(() => window.addEventListener('keydown', (e) => { if (e.key === 'Escape') e.preventDefault(); }, true));
      await sendKey(view, 'Escape');
      assert.equal(await view.eval(() => Boolean(document.activeElement?.closest('.ProseMirror'))), true, 'the caret stays in the text');
    });
  });

  test('Edit mode: Escape closes the block menu ("/") and keeps the caret in the text; the next Escape leaves the text', async (h) => {
    const host = mdHost('esc3.md', DOC);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      await caretIn(view, 'Last paragraph');
      await sendKey(view, 'Enter'); // a new empty paragraph
      await view.page.keyboard.type('/');
      const menuShown = () => view.eval(() => [...document.querySelectorAll('.milkdown [data-show="true"]')].some((el) => el.getClientRects().length > 0));
      await view.page.waitForFunction(() => [...document.querySelectorAll('.milkdown [data-show="true"]')].some((el) => el.getClientRects().length > 0), { timeout: 4000, polling: 50 });
      assert.equal(await menuShown(), true, 'the block menu is open');
      await sendKey(view, 'Escape');
      await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'edit'), { polling: 30 }); // the "/" goes to the host
      await view.push(host.update());
      await view.settle();
      await view.after(200); // the answer and the update of the host opened it again
      assert.equal(await menuShown(), false, 'the menu is closed and stays closed');
      assert.equal(await view.eval(() => Boolean(document.activeElement?.closest('.ProseMirror'))), true, 'the caret stays in the text');
      await sendKey(view, 'Escape');
      assert.equal(await view.eval(() => document.activeElement?.dataset?.mode ?? null), 'wysiwyg', 'the next Escape leaves the text');
    });
  });

  test('Edit mode keys: Ctrl+Z, Ctrl+Y, Ctrl+Shift+Z and Ctrl+S flush, then ask the host (command); the editor has no undo of its own', async (h) => {
    const host = mdHost('keys2.md', DOC);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      await caretIn(view, 'Last paragraph');
      await view.page.keyboard.type(' typed');
      // Ctrl+S right after typing: the edit is sent first, then the command.
      await view.page.keyboard.down('Control');
      await view.page.keyboard.press('s');
      await view.page.keyboard.up('Control');
      await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'command'), { timeout: 4000, polling: 30 });
      const order = (await view.posted()).filter((m) => m.type === 'edit' || m.type === 'command').map((m) => m.type + (m.id ? `:${m.id}` : ''));
      assert.deepEqual(order, ['edit', 'command:save']);
      assert.equal(host.text, DOC.replace('Last paragraph.', 'Last paragraph. typed'));
      // Ctrl+Z: the host undoes (the editor does not)
      await view.page.keyboard.down('Control');
      await view.page.keyboard.press('z');
      await view.page.keyboard.up('Control');
      await view.page.waitForFunction(() => window.__posted.filter((m) => m.type === 'command').length >= 2, { timeout: 4000, polling: 30 });
      await view.settle();
      assert.deepEqual(host.commands, ['save', 'undo']);
      assert.equal(host.text, DOC, 'undone by the host');
      await view.page.waitForFunction(() => !document.querySelector('.md-wysiwyg .ProseMirror').textContent.includes('typed'), { timeout: 4000 });
      // Ctrl+Shift+Z and Ctrl+Y redo
      await view.page.keyboard.down('Control');
      await view.page.keyboard.down('Shift');
      await view.page.keyboard.press('z');
      await view.page.keyboard.up('Shift');
      await view.page.keyboard.up('Control');
      await view.page.waitForFunction(() => window.__posted.filter((m) => m.type === 'command').length >= 3, { timeout: 4000, polling: 30 });
      await view.page.keyboard.down('Control');
      await view.page.keyboard.press('y');
      await view.page.keyboard.up('Control');
      await view.page.waitForFunction(() => window.__posted.filter((m) => m.type === 'command').length >= 4, { timeout: 4000, polling: 30 });
      assert.deepEqual(host.commands, ['save', 'undo', 'redo', 'redo']);
    });
  });

  test('Edit mode: flushRequest (Save All) sends the pending typing, then "flushed"; with nothing pending only "flushed"', async (h) => {
    const host = mdHost('flush.md', DOC);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      await view.clearPosted();
      await view.push({ type: 'flushRequest', id: 7 });
      await view.settle();
      assert.deepEqual((await view.posted()).map((m) => m.type), ['flushed']);
      await caretIn(view, 'Last paragraph');
      await view.page.keyboard.type('!');
      await view.clearPosted();
      await view.push({ type: 'flushRequest', id: 8 });
      await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'flushed'), { timeout: 4000, polling: 30 });
      assert.deepEqual((await view.posted()).map((m) => m.type), ['edit', 'flushed']);
      assert.equal(host.text, DOC.replace('Last paragraph.', 'Last paragraph.!'));
    });
  });

  test('Edit mode: an edit the host refuses shows its reason and the editor shows the file again', async (h) => {
    const host = mdHost('refuse.md', DOC);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      host.version += 5; // the host's document moved on: the edit is stale
      await caretIn(view, 'Last paragraph');
      await view.page.keyboard.type('Q');
      await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'edit'), { timeout: 4000, polling: 30 });
      await view.settle();
      assert.equal(host.refused.length, 1);
      assert.match(await status(view), /The file changed while you were editing/);
      assert.equal(host.text, DOC);
      assert.ok(!(await view.eval(() => document.querySelector('.md-wysiwyg .ProseMirror').textContent)).includes('Q'), 'the typed text is gone: the editor shows the file');
    });
  });

  test('Edit mode: a character the encoding of the file cannot hold stays out with a message; the rest of the typing is in the file', async (h) => {
    const host = mdHost('latin.md', 'start\n\nold → text\n');
    const receive = host.receive;
    host.receive = async (msg) => {
      const lost = msg.type === 'edit' ? [...new Set(msg.intent.edits.flatMap((e) => [...e.text]).filter((c) => c > '\u00ff'))] : [];
      if (!lost.length) return receive(msg);
      host.refused.push(lost.join(''));
      return [{ type: 'editResult', editId: msg.editId, accepted: false, code: 'blocked', reason: `Not in the file: ${lost.join(' ')}`, version: host.version, lost }];
    };
    const waitText = async (want) => {
      for (const end = Date.now() + 20000; host.text !== want && Date.now() < end; ) await new Promise((r) => setTimeout(r, 20));
      assert.equal(host.text, want);
    };
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      await caretIn(view, 'start');
      await view.page.keyboard.type(' a😀Жé');
      await waitText('start aé\n\nold → text\n');
      await view.page.keyboard.type('b');
      await waitText('start aéb\n\nold → text\n');
      assert.equal(await view.eval(() => document.querySelector('.md-wysiwyg .ProseMirror p').textContent), 'start aéb');
      assert.match(await status(view), /Not in the file: 😀 Ж/);
      // The same character is in the file already: nothing of the old text is taken out, the file is shown again.
      await view.page.keyboard.type('→');
      await view.page.waitForFunction(() => document.querySelector('.md-status').textContent.endsWith('→'), { timeout: 20000, polling: 50 });
      assert.equal(await view.eval(() => document.querySelector('.md-wysiwyg .ProseMirror p').textContent), 'start aéb');
      assert.equal(host.text, 'start aéb\n\nold → text\n');
    });
  });

  test('a mode chosen with the mouse gives its page the keys; one chosen with the keyboard leaves them on the buttons', async (h) => {
    const host = mdHost('focus.md', `${DOC}\n${'More text.\n\n'.repeat(80)}`);
    return h.use(host, {}, async (view) => {
      const click = (mode) => view.page.click(`.md-mode-btn[data-mode="${mode}"]`);
      const focusIn = (selector) => view.page.waitForFunction((s) => document.activeElement?.closest(s), { timeout: 20000, polling: 50 }, selector);
      const mode = () => view.eval(() => document.querySelector('.md-app').dataset.mode);
      const scrolls = async (key) => {
        const before = await view.eval(() => document.querySelector('.md-view').scrollTop);
        await view.page.keyboard.press(key);
        await view.page.waitForFunction((y) => document.querySelector('.md-view').scrollTop > y, { timeout: 20000, polling: 50 }, before);
        assert.equal(await mode(), 'preview');
      };
      await click('preview'); // chosen already
      await focusIn('.md-view');
      await scrolls('ArrowDown');
      await click('wysiwyg');
      await focusIn('.md-wysiwyg .ProseMirror');
      await view.page.keyboard.type('QQ');
      for (const end = Date.now() + 20000; !host.text.includes('QQ') && Date.now() < end; ) await new Promise((r) => setTimeout(r, 20));
      assert.match(host.text, /QQ/);
      await click('preview');
      await focusIn('.md-view');
      await scrolls('PageDown');
      await click('text');
      await focusIn('.md-text .cm-content');
      await click('preview');
      await focusIn('.md-view');
      await scrolls('ArrowDown');
      // The keyboard: the buttons keep the focus.
      await view.page.focus('.md-mode-btn[data-mode="preview"]');
      await view.page.keyboard.press('ArrowRight');
      await waitEditor(view);
      await view.settle();
      assert.equal(await view.eval(() => document.activeElement.dataset.mode), 'wysiwyg');
      await view.page.keyboard.press('ArrowLeft');
      await view.page.waitForFunction(() => document.querySelector('.md-view:not([hidden])'), { timeout: 20000, polling: 50 });
      await view.settle();
      assert.equal(await view.eval(() => document.activeElement.dataset.mode), 'preview');
    });
  });

  test('Edit mode: a change of the file by someone else (another panel, undo) reloads the editor', async (h) => {
    const host = mdHost('external.md', DOC);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      host.text = DOC.replace('Last paragraph.', 'Changed elsewhere.');
      host.version++;
      await view.push(host.update());
      await view.page.waitForFunction(() => document.querySelector('.md-wysiwyg .ProseMirror').textContent.includes('Changed elsewhere.'), { timeout: 4000 });
      assert.deepEqual(await view.posted('edit'), []);
    });
  });

  test('Edit mode read-only while the save check is open ("Edit anyway"): not typable, the button asks the host', async (h) => {
    const canEditAnyway = { title: 'Saving in VS Code changes parts of this file you did not edit.', details: ['VS Code will change 1 line break (LF → CRLF).'] };
    const host = mdHost('fidelity.md', DOC, { editState: { editable: true, kinds: [], code: 'fidelity', reason: 'Saving in VS Code would also change parts of this file you did not edit. Choose "Edit anyway" to edit it.', canEditAnyway } });
    return h.use(host, {}, async (view) => {
      assert.notEqual((await radios(view))[1].disabled, 'true', 'Edit mode is shown, read-only');
      await toWysiwyg(view);
      assert.equal(await view.eval(() => document.querySelector('.md-wysiwyg .ProseMirror').getAttribute('contenteditable')), 'false');
      assert.equal(await view.eval(() => document.querySelector('.md-anyway').hidden), false);
      // (a slow machine builds the editor in several steps and says "Edit mode is ready." for a few seconds first)
      await view.page.waitForFunction(() => /Read-only/.test(document.querySelector('.md-status')?.textContent ?? ''), { timeout: 12000, polling: 100 });
      assert.match(await status(view), /Read-only/);
      await view.page.click('.md-anyway');
      await view.settle();
      assert.equal(host.anyway, 1);
      // the host accepts: editable now
      host.editState = { editable: true, kinds: ['mdText'] };
      await view.push({ type: 'editState', state: host.editState });
      await view.page.waitForFunction(() => document.querySelector('.md-wysiwyg .ProseMirror').getAttribute('contenteditable') === 'true', { timeout: 4000 });
      assert.equal(await view.eval(() => document.querySelector('.md-anyway').hidden), true);
    });
  });

  test('Edit mode: turning editing off while the editor is open sends it back to Preview with the reason', async (h) => {
    const host = mdHost('killswitch.md', DOC);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      const reason = 'Editing is turned off (setting fileStudio.markdown.editing).';
      host.editState = { editable: false, code: 'disabled', reason, kinds: [] };
      await view.push({ type: 'editState', state: host.editState });
      await view.page.waitForFunction(() => !document.querySelector('.md-view').hidden, { timeout: 4000 });
      assert.equal(await status(view), reason);
      assert.equal((await radios(view))[0].checked, 'true');
      assert.equal((await radios(view))[1].disabled, 'true');
    });
  });

  test('Edit mode: the editor has an accessible name and is marked multi-line', async (h) => {
    const host = mdHost('named.md', DOC);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      const attrs = await view.eval(() => {
        const pm = document.querySelector('.md-wysiwyg .ProseMirror');
        return [pm.getAttribute('aria-label'), pm.getAttribute('aria-multiline'), pm.getAttribute('aria-readonly')];
      });
      assert.deepEqual(attrs, ['named.md editor', 'true', 'false']);
    });
  });

  test('Preview: an editState message alone (no rendering) switches the task checkboxes off and on', async (h) => {
    const host = mdHost('tasks-state.md', '- [ ] one\n- [x] two\n');
    return h.use(host, {}, async (view) => {
      const disabled = () => view.eval(() => [...document.querySelectorAll('.md-view input[type=checkbox]')].map((i) => i.disabled));
      assert.deepEqual(await disabled(), [false, false]);
      const reason = 'Editing is turned off (setting fileStudio.markdown.editing).';
      await view.push({ type: 'editState', state: { editable: false, code: 'disabled', reason, kinds: [] } });
      await view.page.waitForFunction(() => [...document.querySelectorAll('.md-view input[type=checkbox]')].every((i) => i.disabled), { timeout: 4000 });
      assert.equal(await view.eval(() => document.querySelector('.md-view input[type=checkbox]').title), reason);
      await view.push({ type: 'editState', state: { editable: true, kinds: ['mdText'] } });
      await view.page.waitForFunction(() => [...document.querySelectorAll('.md-view input[type=checkbox]')].every((i) => !i.disabled), { timeout: 4000 });
    });
  });

  test('Edit mode: Ctrl+click on a link asks the host to open it; a plain click only places the caret', async (h) => {
    const host = mdHost('links.md', DOC);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      await view.clearPosted();
      const link = await view.eval(() => {
        const r = document.querySelector('.md-wysiwyg .ProseMirror a').getBoundingClientRect();
        return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
      });
      await view.page.mouse.click(link.x, link.y);
      await view.after(200);
      assert.deepEqual(await view.posted('openLink'), []);
      await view.page.keyboard.down('Control');
      await view.page.mouse.click(link.x, link.y);
      await view.page.keyboard.up('Control');
      await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'openLink'), { timeout: 4000, polling: 30 });
      assert.deepEqual((await view.posted('openLink')).map((m) => m.href), ['https://example.com/']);
    });
  });

  test('Edit mode: pasted HTML is sanitized; pasted files are refused with a message', async (h) => {
    const host = mdHost('paste.md', DOC);
    // The pasted HTML deliberately contains an inline onclick: newer Chrome reports it to the CSP even though it never runs (__pwned stays unset).
    return h.use(host, { ignoreErrors: /Executing inline event handler|script-src-attr inline/ }, async (view) => {
      await toWysiwyg(view);
      await caretIn(view, 'Last paragraph');
      await view.eval(() => {
        const dt = new DataTransfer();
        dt.setData('text/html', '<p>safe <b onclick="window.__pwned=1">bold</b><script>window.__pwned=2</script>text</p>');
        dt.setData('text/plain', 'safe text');
        const event = new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true });
        document.querySelector('.md-wysiwyg .ProseMirror').dispatchEvent(event);
      });
      await view.after(300);
      assert.equal(await view.eval(() => window.__pwned), undefined);
      await view.eval(() => {
        const dt = new DataTransfer();
        dt.items.add(new File(['x'], 'a.png', { type: 'image/png' }));
        document.querySelector('.md-wysiwyg .ProseMirror').dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
      });
      await view.after(100);
      assert.match(await status(view), /Pasting files is not supported here; add the image as a Markdown link\./);
    });
  });

  test('Edit mode: a relative image is shown through the resource base; the Markdown keeps the path as written', async (h) => {
    const text = '# T\n\n![alt text](images/sample.png "A sample")\n\nafter\n';
    const host = mdHost('img.md', text);
    return h.use(host, {}, async (view) => {
      await toWysiwyg(view);
      await view.page.waitForFunction(() => document.querySelector('.md-wysiwyg .ProseMirror img:not(.ProseMirror-separator)')?.complete, { timeout: 5000 });
      const img = await view.eval(() => {
        const i = document.querySelector('.md-wysiwyg .ProseMirror img:not(.ProseMirror-separator)');
        return { src: i.getAttribute('src'), alt: i.getAttribute('alt'), title: i.getAttribute('title'), loaded: i.naturalWidth > 0 };
      });
      assert.match(img.src, /^http:\/\/127\.0\.0\.1:\d+\/res\/images\/sample\.png$/);
      assert.deepEqual([img.alt, img.title, img.loaded], ['alt text', 'A sample', true]);
      await view.after(600);
      assert.deepEqual(await view.posted('edit'), []);
      assert.equal(host.text, text);
    });
  });

  test('Edit mode: no CSP violation and no eval while the editor opens and is used', async (h) =>
    h.use(mdHost('csp.md', DOC), {}, async (view) => {
      await toWysiwyg(view);
      await caretIn(view, 'Last paragraph');
      await view.page.keyboard.type(' x');
      await view.after(700);
      assert.deepEqual(await view.eval(() => window.__csp), []);
    }));

  test('the host answering an Edit request with the Preview (not available): back to Preview with the reason', async (h) => {
    const host = mdHost('fallback.md', DOC);
    const reason = 'This file is too large for Edit mode. Use Text edit to change the Markdown source.';
    return h.use(host, {}, async (view) => {
      host.limits = { wysiwyg: false, reason }; // changed on the host side after the init: the next update says so
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForFunction(() => document.querySelector('.md-mode-btn[data-mode="preview"]').getAttribute('aria-checked') === 'true', { timeout: 6000 });
      assert.equal(await status(view), reason);
      assert.equal(await view.eval(() => document.querySelector('.md-view').hidden), false);
    });
  });

  // ----- the REPO documents: 0 edits after load, protected share -----
  test('the REPO documents open in Edit mode with 0 edits (LF and CRLF); the protected share stays small', async (h) => {
    const files = [
      path.join(ROOT, 'test', 'samples', 'kitchen-sink.md'),
      path.join(ROOT, 'test', 'samples', 'other.md'),
      path.join(ROOT, 'README.md'),
      path.join(ROOT, 'CHANGELOG.md'),
      path.join(ROOT, 'CONTRIBUTING.md'),
    ].filter((f) => fs.existsSync(f));
    assert.ok(files.length >= 3, 'documents found');
    let blocks = 0;
    let raw = 0;
    for (const file of files) {
      const lf = fs.readFileSync(file, 'utf8').replace(/\r\n/g, '\n');
      for (const text of [lf, lf.replace(/\n/g, '\r\n')]) {
        const host = mdHost(path.basename(file), text);
        // (a raw <img> of kitchen-sink.md is a relative path the mock page cannot serve: the Preview of 0.1.2 shows it the same way)
        await h.use(host, { ignoreErrors: /HTTP 404: .*\.png/ }, async (view) => {
          await toWysiwyg(view);
          await view.after(300);
          assert.equal(await view.eval(() => document.querySelector('.md-mode-btn[data-mode="wysiwyg"]').getAttribute('aria-checked')), 'true', `${path.basename(file)} stays in Edit mode (self-check passed)`);
          assert.deepEqual(await view.posted('edit'), [], `${path.basename(file)}: 0 edits`);
          assert.equal(host.text, text);
          const logged = host.log.map((m) => /Edit mode: (\d+) editable and (\d+) protected blocks of (\d+)/.exec(m.message)).find(Boolean);
          assert.ok(logged, 'the load statistics are logged');
          if (text === lf) {
            blocks += Number(logged[3]);
            raw += Number(logged[2]);
          }
        });
      }
    }
    const share = raw / blocks;
    console.log(`protected share over ${files.length} documents: ${(share * 100).toFixed(1)} % (${raw} of ${blocks} blocks)`);
    assert.ok(share <= 0.3, `protected share ${(share * 100).toFixed(1)} %`);
  }, { timeout: 240000 });
});

H.suite('markdown modes: the first Preview of a large document (0.2.5)', ({ test }) => {
  for (const mode of ['text', 'wysiwyg']) test(`a start in ${mode}: the Preview shows the same line before the rest is built; then every block is there once, sanitized`, async (h) => {
    const words = 'some filler text to make the block longer than a line or two in the preview. '.repeat(6);
    const text = `# Big\n\n${Array.from({ length: 700 }, (_, i) => `## Section ${i}\n\nParagraph ${i} ${words}`).join('\n\n')}\n\n<img src="data:image/png;base64,AAAA" onerror="window.__pwn = 1">\n`;
    const host = mdHost('big.md', text, { mode });
    // The idle steps wait until the test lets them go.
    const before = (pg) => pg.evaluateOnNewDocument(() => {
      window.__fsTestHooks = {};
      window.__idle = [];
      const real = window.requestIdleCallback.bind(window);
      window.requestIdleCallback = (fn, o) => (window.__idle ? window.__idle.push(() => real(fn, o)) : real(fn, o));
    });
    await h.use(host, { before, ignoreErrors: /Executing inline event handler|script-src-attr inline/ }, async (view) => {
      const pane = mode === 'text' ? '.md-text' : '.md-wysiwyg';
      await view.page.waitForFunction((pane) => !document.querySelector(pane).hidden && document.querySelectorAll('.md-toc-row').length > 700, { timeout: 60000, polling: 50 }, pane);
      await view.page.click('.md-toc-btn');
      await view.eval(() => [...document.querySelectorAll('.md-toc-row')].find((r) => r.textContent.trim() === 'Section 300').click());
      await view.settle();
      await view.page.click('.md-mode-btn[data-mode="preview"]');
      await view.page.waitForFunction(() => !document.querySelector('.md-view').hidden && document.querySelector('.md-article h2'), { timeout: 60000, polling: 50 });
      await view.settle();
      const seen = () => view.eval(() => {
        const heads = [...document.querySelectorAll('.md-article h2')];
        const top = document.querySelector('.md-view').getBoundingClientRect().top;
        const at = heads.find((e) => e.textContent.trim() === 'Section 300');
        return { heads: heads.length, once: new Set(heads.map((e) => e.textContent)).size, off: at && Math.abs(at.getBoundingClientRect().top - top) };
      });
      const first = await seen();
      assert.ok(first.heads > 300 && first.heads < 700, `the rest waits: ${JSON.stringify(first)}`);
      assert.ok(first.off < 150, JSON.stringify(first));
      await view.eval(() => {
        const waiting = window.__idle;
        window.__idle = null;
        for (const go of waiting) go();
      });
      await view.page.waitForFunction(() => document.querySelectorAll('.md-article h2').length >= 700 && document.querySelector('.md-article img'), { timeout: 60000, polling: 50 });
      await view.settle();
      const all = await seen();
      assert.deepEqual([all.heads, all.once], [700, 700]);
      assert.ok(Math.abs(all.off - first.off) < 2, JSON.stringify({ first, all }));
      assert.deepEqual(await view.eval(() => [document.querySelectorAll('.md-article [onerror], .md-empty').length, window.__pwn ?? 0]), [0, 0]);
      assert.deepEqual(host.edits, []);
    });
  }, { timeout: 180000 });
});
