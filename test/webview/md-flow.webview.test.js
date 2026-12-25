// Markdown round trip FileStudio <-> Text edit in the webview (0.2.2, SPEC-0.2.2-md-flow R2, R3, R7): Text edit sends the
// source line at the top, the init of the way back (startLine) scrolls to that line in Preview and in Edit, the
// Text edit tooltip says how to come back, and a remembered Edit mode that is off now says why.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

/** 300 source lines: a paragraph on every even line (0, 2, ... 298), a heading every 20 lines. */
const DOC = Array.from({ length: 150 }, (_, i) => (i % 10 === 0 ? `## Heading ${i * 2}` : `Paragraph at line ${i * 2}.`)).join('\n\n') + '\n';

const waitEditor = (view) => view.page.waitForFunction(() => document.querySelector('.md-wysiwyg:not([hidden]) .milkdown .ProseMirror'), { timeout: 20000, polling: 50 });
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

/** Clicks Text edit and returns the `line` of the setMode text message. */
async function textEditLine(view) {
  await view.clearPosted();
  await view.page.click('.md-text-btn');
  await view.settle();
  const sent = (await view.posted('setMode')).filter((m) => m.mode === 'text');
  assert.equal(sent.length, 1);
  return sent[0].line;
}

H.suite('markdown round trip with Text edit (0.2.2)', ({ test }) => {
  test('R7: the Text edit tooltip says how to come back (Ctrl+Shift+V, Back to Preview / Edit)', async (h) =>
    h.use(mdHost('flow-title.md', DOC), {}, async (view) => {
      const title = await view.eval(() => document.querySelector('.md-text-btn').title);
      assert.match(title, /^Text edit: show this file in VS Code's text editor in this tab\. /);
      assert.match(title, /Ctrl\+Shift\+V/);
      assert.match(title, /Back to Preview \/ Edit in the status bar/);
    }));

  test('R3: Text edit at the top of the file sends line 0', async (h) =>
    h.use(mdHost('flow-top.md', DOC), {}, async (view) => {
      assert.equal(await textEditLine(view), 0);
    }));

  test('R3 Preview: startLine 120 scrolls the block of line 120 to the top; Text edit then sends a line within 2 of 120', async (h) =>
    h.use(mdHost('flow-preview.md', DOC, { startLine: 120 }), { height: 500 }, async (view) => {
      await sleep(300);
      const top = await view.eval(() => document.querySelector('.md-view').scrollTop);
      assert.ok(top > 0, 'scrolled');
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 120) <= 2, `line ${line}`);
    }));

  test('R3 Edit: startLine 120 scrolls the editor block of line 120 to the top; Text edit then sends a line within 2 of 120', async (h) =>
    h.use(mdHost('flow-edit.md', DOC, { mode: 'wysiwyg', startLine: 120, returnMode: 'wysiwyg' }), { height: 500 }, async (view) => {
      await waitEditor(view);
      await sleep(500);
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 120) <= 2, `line ${line}`);
    }));

  test('R3: the user scrolls after the start; Text edit sends the new top line', async (h) =>
    h.use(mdHost('flow-scroll.md', DOC, { startLine: 120 }), { height: 500 }, async (view) => {
      await sleep(300);
      await view.eval(() => {
        const el = [...document.querySelectorAll('.md-view [data-source-line]')].find((e) => e.getAttribute('data-source-line') === '200');
        el.scrollIntoView({ block: 'start' });
      });
      await sleep(100);
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 200) <= 2, `line ${line}`);
    }));

  // Fix round: a mode switch keeps the line at the top (0.2.1 started Edit at the top), and the caret follows the line.
  test('Preview at line 120 -> Edit: the editor starts at line 120; Text edit then sends a line within 2 of 120', async (h) =>
    h.use(mdHost('flow-p2e.md', DOC, { startLine: 120 }), { height: 500 }, async (view) => {
      await sleep(300);
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      await sleep(500);
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 120) <= 2, `line ${line}`);
    }));

  test('Edit at line 120 -> Preview: the preview starts at line 120; Text edit then sends a line within 2 of 120', async (h) =>
    h.use(mdHost('flow-e2p.md', DOC, { mode: 'wysiwyg', startLine: 120, returnMode: 'wysiwyg' }), { height: 500 }, async (view) => {
      await waitEditor(view);
      await sleep(500);
      await view.page.click('.md-mode-btn[data-mode="preview"]');
      await view.settle();
      await sleep(300);
      assert.ok((await view.eval(() => document.querySelector('.md-view').scrollTop)) > 0, 'preview scrolled');
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 120) <= 2, `line ${line}`);
    }));

  test('Back to Edit at line 120: the caret is in the block of line 120, so focus and ArrowDown do not jump to the top', async (h) =>
    h.use(mdHost('flow-caret.md', DOC, { mode: 'wysiwyg', startLine: 120, returnMode: 'wysiwyg' }), { height: 500 }, async (view) => {
      await waitEditor(view);
      await sleep(500);
      await view.eval(() => document.querySelector('.ProseMirror').focus());
      await view.page.keyboard.press('ArrowDown');
      await sleep(300);
      const state = await view.eval(() => {
        const sel = window.getSelection();
        const node = sel && sel.anchorNode ? (sel.anchorNode.nodeType === 3 ? sel.anchorNode.parentElement : sel.anchorNode) : null;
        return { top: document.querySelector('.md-wysiwyg').scrollTop, text: node ? (node.closest('p,h2') || node).textContent : '' };
      });
      assert.ok(state.top > 1000, `scrollTop ${state.top}`);
      assert.match(state.text, /^(## )?(Heading 120|Paragraph at line 12[2-4]\.)$/, state.text);
    }));

  // The key above came sometimes before the editor had its caret back after the focus (up to 20 ms). Here the page is busy
  // after the focus, so the keys always come first: they went to the top of the document.
  for (const [name, doc, line] of [
    ['paragraphs', DOC, 120],
    ['front matter first', `---\ntitle: x\n---\n\n${DOC}`, 124],
  ]) {
    test(`Back to Edit, busy page, ${name}: keys right after the focus work at the caret, not at the top`, async (h) =>
      h.use(mdHost('flow-busy.md', doc, { mode: 'wysiwyg', startLine: line, returnMode: 'wysiwyg' }), { height: 500 }, async (view) => {
        await waitEditor(view);
        await sleep(500);
        await view.eval(() => {
          setTimeout(() => {
            document.querySelector('.ProseMirror').focus();
            for (const end = performance.now() + 300; performance.now() < end; );
          }, 20);
        });
        await sleep(100);
        await view.page.keyboard.press('ArrowDown');
        await view.page.keyboard.press('X');
        await sleep(300);
        const state = await view.eval(() => ({
          top: document.querySelector('.md-wysiwyg').scrollTop,
          text: [...document.querySelectorAll('.ProseMirror p, .ProseMirror h2')].map((e) => e.textContent).filter((t) => t.includes('X')).join('|'),
        }));
        assert.equal(state.text, 'XParagraph at line 122.');
        assert.ok(state.top > 1000, `scrollTop ${state.top}`);
      }));
  }

  test('Edit: focus again after the caret was in another field: the caret is at once back in its block, and in view', async (h) =>
    h.use(mdHost('flow-again.md', DOC, { mode: 'wysiwyg', startLine: 120, returnMode: 'wysiwyg' }), { height: 500 }, async (view) => {
      await waitEditor(view);
      await sleep(500);
      const at = await view.eval(async () => {
        const pm = document.querySelector('.ProseMirror');
        const wait = (ms) => new Promise((r) => setTimeout(r, ms));
        pm.focus();
        await wait(100);
        const input = document.body.appendChild(document.createElement('input'));
        input.focus();
        input.select();
        window.getSelection().removeAllRanges();
        await wait(100);
        pm.focus();
        const node = window.getSelection().anchorNode;
        const block = (node.nodeType === 3 ? node.parentElement : node).closest('p,h2');
        const text = block?.textContent;
        await wait(200);
        const box = document.querySelector('.md-wysiwyg').getBoundingClientRect();
        const rect = [...pm.querySelectorAll('h2')].find((e) => e.textContent === 'Heading 120').getBoundingClientRect();
        input.remove();
        return { text, seen: rect.top >= box.top - 1 && rect.bottom <= box.bottom + 1 };
      });
      assert.deepEqual(at, { text: 'Heading 120', seen: true });
    }));

  // Re-check: the first keyboard focus scrolled the caret block to the bottom of the view (about 24 lines higher).
  test('Back to Edit at line 120 -> focus(): the view stays at line 120; Text edit then sends a line within 2 of 120', async (h) =>
    h.use(mdHost('flow-focus.md', DOC, { mode: 'wysiwyg', startLine: 120, returnMode: 'wysiwyg' }), { height: 500 }, async (view) => {
      await waitEditor(view);
      await sleep(500);
      await view.eval(() => document.querySelector('.ProseMirror').focus());
      await sleep(300);
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 120) <= 2, `line ${line}`);
    }));

  test('Back to Edit at line 120 -> Tab into the editor: the view stays at line 120; Text edit then sends a line within 2 of 120', async (h) =>
    h.use(mdHost('flow-tab.md', DOC, { mode: 'wysiwyg', startLine: 120, returnMode: 'wysiwyg' }), { height: 500 }, async (view) => {
      await waitEditor(view);
      await sleep(500);
      for (let i = 0; i < 30 && !(await view.eval(() => !!document.activeElement?.closest('.ProseMirror'))); i++) await view.page.keyboard.press('Tab');
      assert.ok(await view.eval(() => !!document.activeElement?.closest('.ProseMirror')), 'Tab reached the editor');
      await sleep(300);
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 120) <= 2, `line ${line}`);
    }));

  test('R2: the way back wanted Edit but Edit is off now: Preview, and the status line says why', async (h) => {
    const reason = 'Editing is turned off (fileStudio.markdown.editing).';
    const host = mdHost('flow-off.md', DOC, { returnMode: 'wysiwyg', editState: { editable: false, code: 'disabled', reason, kinds: [] } });
    return h.use(host, {}, async (view) => {
      const checked = await view.eval(() => document.querySelector('.md-modes [aria-checked="true"]')?.dataset.mode);
      assert.equal(checked, 'preview');
      const status = await view.eval(() => document.querySelector('.md-status')?.textContent ?? '');
      assert.match(status, /Edit is not available/);
      assert.ok(status.includes(reason), status);
    });
  });
});
