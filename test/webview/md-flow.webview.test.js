// Markdown round trip FileStudio <-> VS Code's text editor in the webview (0.2.2, SPEC-0.2.2-md-flow R2, R3, R7): "Open in VS Code text
// editor" sends the source line at the top, the init of the way back (startLine) scrolls to that line in Preview and in Edit, its
// tooltip says how to come back, and a remembered Edit mode that is off now says why.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const H = require('./harness');
const { mdHost } = require('./md-host');

/** 300 source lines: a paragraph on every even line (0, 2, ... 298), a heading every 20 lines. */
const DOC = Array.from({ length: 150 }, (_, i) => (i % 10 === 0 ? `## Heading ${i * 2}` : `Paragraph at line ${i * 2}.`)).join('\n\n') + '\n';

const waitEditor = (view) => view.page.waitForFunction(() => document.querySelector('.md-wysiwyg:not([hidden]) .milkdown .ProseMirror'), { timeout: 20000, polling: 50 });

/** Uses "Open in VS Code text editor" and returns the `line` of its setMode message. */
async function textEditLine(view) {
  await view.clearPosted();
  await view.eval(() => document.querySelector('.md-vscode-btn').click());
  await view.settle();
  const sent = (await view.posted('setMode')).filter((m) => m.mode === 'vscode');
  assert.equal(sent.length, 1);
  return sent[0].line;
}

H.suite('markdown round trip with Text edit (0.2.2)', ({ test }) => {
  test('R7: the tooltip of "Open in VS Code text editor" says how to come back (Ctrl+Shift+V, the status bar)', async (h) =>
    h.use(mdHost('flow-title.md', DOC), {}, async (view) => {
      const title = await view.eval(() => document.querySelector('.md-vscode-btn').title);
      assert.match(title, /^Show this file in VS Code's own text editor in this tab\. /);
      assert.match(title, /Ctrl\+Shift\+V/);
      assert.match(title, /the Back button in the status bar/);
    }));

  test('R3: Text edit at the top of the file sends line 0', async (h) =>
    h.use(mdHost('flow-top.md', DOC), {}, async (view) => {
      assert.equal(await textEditLine(view), 0);
    }));

  test('R3 Preview: startLine 120 scrolls the block of line 120 to the top; Text edit then sends a line within 2 of 120', async (h) =>
    h.use(mdHost('flow-preview.md', DOC, { startLine: 120 }), { height: 500 }, async (view) => {
      await view.after(300);
      const top = await view.eval(() => document.querySelector('.md-view').scrollTop);
      assert.ok(top > 0, 'scrolled');
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 120) <= 2, `line ${line}`);
    }));

  test('R3 Edit: startLine 120 scrolls the editor block of line 120 to the top; Text edit then sends a line within 2 of 120', async (h) =>
    h.use(mdHost('flow-edit.md', DOC, { mode: 'wysiwyg', startLine: 120, returnMode: 'wysiwyg' }), { height: 500 }, async (view) => {
      await waitEditor(view);
      await view.after(500);
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 120) <= 2, `line ${line}`);
    }));

  test('R3: the user scrolls after the start; Text edit sends the new top line', async (h) =>
    h.use(mdHost('flow-scroll.md', DOC, { startLine: 120 }), { height: 500 }, async (view) => {
      await view.after(300);
      await view.eval(() => {
        const el = [...document.querySelectorAll('.md-view [data-source-line]')].find((e) => e.getAttribute('data-source-line') === '200');
        el.scrollIntoView({ block: 'start' });
      });
      await view.after(100);
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 200) <= 2, `line ${line}`);
    }));

  // Fix round: a mode switch keeps the line at the top (0.2.1 started Edit at the top), and the caret follows the line.
  test('Preview at line 120 -> Edit: the editor starts at line 120; Text edit then sends a line within 2 of 120', async (h) =>
    h.use(mdHost('flow-p2e.md', DOC, { startLine: 120 }), { height: 500 }, async (view) => {
      await view.after(300);
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      await view.after(500);
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 120) <= 2, `line ${line}`);
    }));

  test('Edit at line 120 -> Preview: the preview starts at line 120; Text edit then sends a line within 2 of 120', async (h) =>
    h.use(mdHost('flow-e2p.md', DOC, { mode: 'wysiwyg', startLine: 120, returnMode: 'wysiwyg' }), { height: 500 }, async (view) => {
      await waitEditor(view);
      await view.after(500);
      await view.page.click('.md-mode-btn[data-mode="preview"]');
      await view.settle();
      await view.after(300);
      assert.ok((await view.eval(() => document.querySelector('.md-view').scrollTop)) > 0, 'preview scrolled');
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 120) <= 2, `line ${line}`);
    }));

  test('Back to Edit at line 120: the caret is in the block of line 120, so focus and ArrowDown do not jump to the top', async (h) =>
    h.use(mdHost('flow-caret.md', DOC, { mode: 'wysiwyg', startLine: 120, returnMode: 'wysiwyg' }), { height: 500 }, async (view) => {
      await waitEditor(view);
      await view.after(500);
      await view.eval(() => document.querySelector('.ProseMirror').focus());
      await view.page.keyboard.press('ArrowDown');
      await view.after(300);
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
        await view.after(500);
        const focused = new Promise((resolve) => view.page.once('console', resolve));
        await view.eval(() => {
          setTimeout(() => {
            document.querySelector('.ProseMirror').focus();
            console.log('focused'); // comes out while the page is still busy
            for (const end = performance.now() + 300; performance.now() < end; );
          }, 20);
        });
        await focused;
        await view.page.keyboard.press('ArrowDown');
        await view.page.keyboard.press('X');
        await view.settle();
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
      await view.after(500);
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
      await view.after(500);
      await view.eval(() => document.querySelector('.ProseMirror').focus());
      await view.after(300);
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 120) <= 2, `line ${line}`);
    }));

  test('Back to Edit at line 120 -> Tab into the editor: the view stays at line 120; Text edit then sends a line within 2 of 120', async (h) =>
    h.use(mdHost('flow-tab.md', DOC, { mode: 'wysiwyg', startLine: 120, returnMode: 'wysiwyg' }), { height: 500 }, async (view) => {
      await waitEditor(view);
      await view.after(500);
      for (let i = 0; i < 30 && !(await view.eval(() => !!document.activeElement?.closest('.ProseMirror'))); i++) await view.page.keyboard.press('Tab');
      assert.ok(await view.eval(() => !!document.activeElement?.closest('.ProseMirror')), 'Tab reached the editor');
      await view.after(300);
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 120) <= 2, `line ${line}`);
    }));

  // Enter is sent at once, the next keys as a second edit. The update of the first edit then waits for the answer to the second one:
  // it was taken for a change from outside, its older text came back under the caret, and the typing went to another block.
  const PARAGRAPHS = Array.from({ length: 6 }, (_, i) => `Paragraph ${i}.`).join('\n\n') + '\n';
  const editorText = (view) => view.eval(() => [...document.querySelectorAll('.ProseMirror p')].map((p) => p.textContent).join('|'));
  test('Edit: the update of an edit that arrives with a later edit on its way does not bring the older text back', async (h) => {
    const host = mdHost('flow-race.md', PARAGRAPHS, { mode: 'wysiwyg' });
    const answer = host.receive;
    let held;
    let last;
    host.receive = async (msg) => {
      const out = await answer(msg);
      if (msg.type !== 'edit') return out;
      if (host.edits.length === 1) {
        held = out.pop();
        return out;
      }
      last = out.pop();
      return [held, ...out]; // update 1, the answer to edit 2; update 2 comes later
    };
    return h.use(host, { height: 500 }, async (view) => {
      await waitEditor(view);
      await view.after(400);
      await view.page.click('.ProseMirror p:nth-of-type(3)');
      await view.page.keyboard.press('End');
      await view.page.keyboard.press('Enter');
      await view.after(700);
      assert.equal(host.edits.length, 1);
      await view.page.keyboard.type('ab');
      await H.becomes(() => !!last, true, 'the second edit');
      await view.after(200);
      assert.match(await editorText(view), /Paragraph 2\.\|ab\|Paragraph 3\./);
      await view.page.keyboard.type('cd');
      host.receive = answer;
      await view.push(last);
      await view.after(900);
      assert.ok(host.text.includes('Paragraph 2.\n\nabcd\n\nParagraph 3.'), JSON.stringify(host.text));

      // What does not come from this editor still gets there: a change from outside, undo, redo, revert, a refused edit.
      const outside = async (text) => {
        host.text = text;
        host.version++;
        await view.push(host.update());
        await view.after(300);
      };
      const typed = host.text;
      await outside(typed.replace('Paragraph 5.', 'Outside.'));
      assert.match(await editorText(view), /abcd.*Outside\.$/);
      await outside(typed); // undo
      assert.match(await editorText(view), /abcd.*Paragraph 5\.$/);
      await outside(typed.replace('Paragraph 5.', 'Outside.')); // redo
      assert.match(await editorText(view), /abcd.*Outside\.$/);
      await outside(PARAGRAPHS); // revert
      assert.doesNotMatch(await editorText(view), /abcd|Outside/);
      host.version++; // the host is one step ahead: it refuses the next edit as stale and sends its text
      host.text = PARAGRAPHS.replace('Paragraph 0.', 'Newer.');
      await view.page.click('.ProseMirror p:nth-of-type(3)');
      await view.page.keyboard.type('zz');
      await view.after(900);
      assert.equal(host.refused.length, 1);
      assert.match(await editorText(view), /^Newer\.\|/);
      assert.doesNotMatch(host.text, /zz/);
    });
  });

  const LONG_TABLE = `| Name | Value |\n| --- | --- |\n${Array.from({ length: 120 }, (_, r) => `| row ${r} | ${r} |`).join('\n')}`;
  const LONG_CODE = `\`\`\`js\n${Array.from({ length: 100 }, (_, i) => `const line${i} = ${i};`).join('\n')}\n\`\`\``;
  const LONG = `# Top\n\nText.\n\n${LONG_TABLE}\n\n## Code\n\n${LONG_CODE}\n\n${Array.from({ length: 40 }, (_, i) => `Tail ${i}.`).join('\n\n')}\n`;
  const lineOf = (text) => LONG.split('\n').findIndex((l) => l.includes(text));
  /** The table row, and the line of the code block, at the top of the view that is shown. */
  const reading = (view) =>
    view.eval(() => {
      const box = [...document.querySelectorAll('.md-view, .md-wysiwyg')].find((e) => e.getClientRects().length > 0 && !e.hidden && e.querySelector('table tr td'));
      const y = box.getBoundingClientRect().top + 1;
      const row = [...box.querySelectorAll('tr')].find((r) => r.querySelector('td') && r.getBoundingClientRect().top <= y && r.getBoundingClientRect().bottom > y);
      const pre = [...box.querySelectorAll('pre')].find((p) => p.textContent.includes('line50'));
      const code = pre.querySelector('code').getBoundingClientRect();
      return { row: row ? Number(row.cells[1].textContent) : null, code: Math.floor(((y - code.top) / code.height) * 100) };
    });
  const mode = async (view, name) => {
    await view.page.click(`.md-mode-btn[data-mode="${name}"]`);
    if (name === 'wysiwyg') await waitEditor(view);
    await view.after(700);
  };
  const near = (a, b, what) => assert.ok(a !== null && Math.abs(a - b) <= 1, `${what}: ${a} instead of ${b}`);
  test('Preview <-> Edit inside a long table and a long code block: the row and the line at the top stay, also after three switches', async (h) =>
    h.use(mdHost('flow-inside.md', LONG), { height: 500 }, async (view) => {
      const scrollTo = (sel, i, n) => view.eval((sel, i, n) => {
        const v = document.querySelector('.md-view');
        const r = document.querySelectorAll(sel)[i].getBoundingClientRect();
        v.scrollTop += r.top - v.getBoundingClientRect().top + (n ? r.height * n : 0);
      }, sel, i, n);
      await scrollTo('.md-article tbody tr', 50);
      await view.after(300);
      for (const m of ['wysiwyg', 'preview', 'wysiwyg', 'preview']) {
        await mode(view, m);
        near((await reading(view)).row, 50, `row in ${m}`);
      }
      await scrollTo('.md-article pre code', 0, 0.4);
      await view.after(300);
      for (const m of ['wysiwyg', 'preview', 'wysiwyg', 'preview']) {
        await mode(view, m);
        near((await reading(view)).code, 40, `code line in ${m}`);
      }
    }));

  for (const [from, to] of [['preview', 'wysiwyg'], ['preview', 'text'], ['text', 'wysiwyg'], ['wysiwyg', 'text']]) {
    test(`keys typed right after a click on a mode button are not lost (${from} -> ${to})`, async (h) => {
      const host = mdHost('flow-keys.md', 'Top\n\nText.\n', { mode: from });
      return h.use(host, { height: 500 }, async (view) => {
        if (from === 'wysiwyg') await waitEditor(view);
        await view.after(500);
        await view.page.click(`.md-mode-btn[data-mode="${to}"]`);
        await view.page.keyboard.type('ab cxd', { delay: 10 });
        await view.page.keyboard.press('Backspace');
        await view.page.keyboard.type('e f');
        await view.after(2500);
        assert.match(host.text, /^ab cxe fTop\n\nText\.\n$/);
      });
    });
  }

  for (const to of ['wysiwyg', 'text']) {
    test(`an arrow key among the keys typed right after a click does not choose another mode (${to})`, async (h) => {
      const host = mdHost('flow-arrow.md', 'Top\n', { mode: 'preview' });
      return h.use(host, { height: 500 }, async (view) => {
        await view.after(500);
        await view.page.click(`.md-mode-btn[data-mode="${to}"]`);
        await view.eval(() => ['a', 'Enter', 'b', 'ArrowLeft', 'ArrowDown', '😀', 'Backspace', 'c'].forEach((key) => document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }))));
        await view.after(2500);
        assert.match(host.text, /^a\n\n?bcTop\n$/);
        assert.equal(await view.eval(() => document.querySelector('.md-mode-btn[aria-checked="true"]').dataset.mode), to);
      });
    });
  }

  for (const to of ['wysiwyg', 'text']) {
    test(`Ctrl+Z on keys typed while the editor loads takes them back, not an older change; redo brings them again (${to})`, async (h) => {
      const host = mdHost('flow-undo.md', 'Top\n', { mode: 'preview' });
      host.undoStack.push('Old\n');
      return h.use(host, { height: 500 }, async (view) => {
        await view.after(500);
        await view.page.click(`.md-mode-btn[data-mode="${to}"]`);
        // What no handler of the page stops goes to VS Code, which undoes the last change of the file.
        const reached = await view.eval(() => {
          const out = [];
          window.addEventListener('keydown', (e) => e.ctrlKey && out.push(e.key));
          const press = (key, ctrlKey = false) => document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { key, ctrlKey, bubbles: true, cancelable: true }));
          press('a'), press('b'), press('z', true), press('y', true), press('z', true), press('c');
          return out;
        });
        assert.deepEqual(reached, []);
        await view.after(2500);
        assert.equal(host.text, 'cTop\n');
      });
    });

    test(`text of an input method that is still written when the editor comes is not lost (${to})`, async (h) => {
      const host = mdHost('flow-ime.md', 'Top\n', { mode: 'preview' });
      return h.use(host, { height: 500 }, async (view) => {
        await view.after(500);
        const cdp = await view.page.createCDPSession();
        await view.page.click(`.md-mode-btn[data-mode="${to}"]`);
        await view.page.keyboard.type('a');
        await cdp.send('Input.imeSetComposition', { text: 'に', selectionStart: 1, selectionEnd: 1 });
        await view.after(1500); // the editor is there long before the composition ends
        await cdp.send('Input.imeSetComposition', { text: 'にほ', selectionStart: 2, selectionEnd: 2 });
        await cdp.send('Input.insertText', { text: '日本' });
        await view.page.keyboard.type('b');
        await view.after(2500);
        assert.equal(host.text, 'a日本bTop\n');
        assert.deepEqual(await view.eval(() => [document.querySelectorAll('.md-hold').length, !!document.activeElement.closest('.ProseMirror, .cm-content')]), [0, true]);
      });
    });
  }

  test('text of an input method typed while the editor loads is not lost', async (h) => {
    const host = mdHost('flow-ime2.md', 'Top\n', { mode: 'preview' });
    const { receive } = host;
    host.receive = async (msg) => {
      if (msg.type === 'setMode') await new Promise((r) => setTimeout(r, 1500)); // a slow start
      return receive(msg);
    };
    return h.use(host, { height: 500 }, async (view) => {
      await view.after(500);
      const cdp = await view.page.createCDPSession();
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.keyboard.type('a');
      await cdp.send('Input.imeSetComposition', { text: 'に', selectionStart: 1, selectionEnd: 1 });
      await cdp.send('Input.insertText', { text: '日本' });
      await cdp.send('Input.insertText', { text: '😀' }); // the emoji panel of Windows
      await view.page.keyboard.type('b');
      assert.equal(await view.eval(() => !!document.querySelector('.md-wysiwyg:not([hidden])')), false, 'it still loads');
      assert.equal(await view.eval(() => document.activeElement.getAttribute('aria-label')), 'Edit, loading');
      await view.after(4000);
      assert.equal(host.text, 'a日本😀bTop\n');
    });
  });

  test('keys typed while the editor loads are not lost when another mode is chosen before it is there', async (h) => {
    const host = mdHost('flow-two.md', 'Top\n', { mode: 'preview' });
    const { receive } = host;
    host.receive = async (msg) => {
      if (msg.type === 'setMode') await new Promise((r) => setTimeout(r, 1500)); // a slow start
      return receive(msg);
    };
    return h.use(host, { height: 500 }, async (view) => {
      await view.after(500);
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.keyboard.type('ab');
      await view.page.click('.md-mode-btn[data-mode="text"]');
      await view.page.keyboard.type('cd');
      await view.after(4000);
      assert.equal(host.text, 'abcdTop\n');
    });
  });

  const MANY = Array.from({ length: 90 }, (_, i) => i);
  /** Words that are there only once: the line breaks can come before any of them. */
  const filler = (i) => Array.from({ length: 16 }, (_, n) => `w${n}q${i}x`).join(' ');
  const INSIDE = {
    'a list': MANY.map((i) => `- item ${i} mark${i}x with **bold** and [a link](https://example.invalid/item/${i}) ${i % 3 ? '' : filler(i)}${i % 5 ? '' : `\n  - child ${i}`}`).join('\n'),
    'a loose numbered list': MANY.map((i) => `${i + 1}. mark${i}x ${i % 4 ? 'short' : filler(i)}\n`).join('\n'),
    'a task list': MANY.map((i) => `- [${i % 2 ? 'x' : ' '}] mark${i}x \`code\``).join('\n'),
    'a quote': MANY.map((i) => `> mark${i}x ${filler(i)}\n>`).join('\n') + '\n> end',
    'a paragraph with many lines': MANY.map((i) => `mark${i}x ${filler(i)}`).join('\n'),
    'a paragraph of one long line': MANY.map((i) => `mark${i}x ${filler(i)}`).join(' '),
    'code in a quote': `> Words.\n>\n> \`\`\`js\n${MANY.map((i) => `> const mark${i}x = (a) => a > ${i};`).join('\n')}\n> \`\`\``,
    'an HTML block': `<div>\n${MANY.map((i) => `<p class="mark">mark${i}x and <b>bold</b></p>`).join('\n')}\n</div>`,
    'an HTML table': `<table>\n${MANY.map((i) => `<tr><td>${i}</td><td>mark${i}x</td></tr>`).join('\n')}\n</table>`,
  };
  /** How far the word is below the top of the view on screen; null = it is not there. */
  const wordAt = (view, word) => view.eval((word) => {
    const box = [...document.querySelectorAll('.md-view, .md-wysiwyg, .md-text .cm-scroller')].find((e) => e.getClientRects().length > 0 && !e.closest('[hidden]') && getComputedStyle(e).visibility !== 'hidden');
    const walk = document.createTreeWalker(box, NodeFilter.SHOW_TEXT);
    for (let n = walk.nextNode(); n; n = walk.nextNode()) {
      const at = n.data.indexOf(word);
      if (at < 0) continue;
      const range = document.createRange();
      range.setStart(n, at);
      range.setEnd(n, at + word.length);
      return Math.round(range.getBoundingClientRect().top - box.getBoundingClientRect().top);
    }
    return null;
  }, word);
  for (const [name, block] of Object.entries(INSIDE)) {
    test(`the reading place inside ${name} stays, whatever the mode changes to`, async (h) =>
      h.use(mdHost('flow-place.md', `# Top\n\nText.\n\n${block}\n\n${Array.from({ length: 30 }, (_, i) => `Tail ${i}.`).join('\n\n')}\n`), { height: 500 }, async (view) => {
        const go = (y) => view.eval((y) => (document.querySelector('.md-view').scrollTop += y), y);
        await view.after(300);
        await go((await wordAt(view, 'mark57x')) - 3);
        await view.after(300);
        // The first word of the line at the top; with other letters another one than mark57x.
        const word = await view.eval(() => {
          const box = document.querySelector('.md-view');
          const walk = document.createTreeWalker(box, NodeFilter.SHOW_TEXT);
          for (let n = walk.nextNode(); n; n = walk.nextNode()) {
            for (const m of n.data.matchAll(/[a-z]+\d+(q\d+)?x/g)) {
              const range = document.createRange();
              range.setStart(n, m.index);
              range.setEnd(n, m.index + m[0].length);
              const { top, bottom } = range.getBoundingClientRect();
              if ((top + bottom) / 2 > box.getBoundingClientRect().top) return m[0];
            }
          }
          return '';
        });
        assert.match(word, /5[67]x$/);
        const seen = [];
        for (const m of ['wysiwyg', 'preview', 'text', 'preview', 'wysiwyg', 'text', 'wysiwyg', 'preview']) {
          await mode(view, m);
          seen.push([m, await wordAt(view, word)]);
        }
        assert.ok(seen.every(([, y]) => y !== null && y > -24 && y < 40), JSON.stringify(seen));
      }));
  }

  for (const m of ['preview', 'wysiwyg']) {
    test(`Text edit from inside a long table or code block and back (${m}): the same line both ways; the caret is there too`, async (h) => {
      for (const [text, key, want] of [['| row 50 |', 'row', 50], ['line40 ', 'code', 40]]) {
        const startLine = lineOf(text);
        await h.use(mdHost('flow-back.md', LONG, { mode: m, startLine, returnMode: m }), { height: 500 }, async (view) => {
          if (m === 'wysiwyg') await waitEditor(view);
          await view.after(700);
          near((await reading(view))[key], want, `${m} ${key}`);
          near(await textEditLine(view), startLine, `${m} ${key}: Text edit`);
          if (m === 'preview') return;
          await view.eval(() => document.querySelector('.ProseMirror').focus());
          await view.after(100); // the line goes back to the top in the next frame
          await view.page.keyboard.type('X');
          await view.after(300);
          near((await reading(view))[key], want, `${m} ${key} after typing`);
          const typed = await view.eval(() => [...document.querySelectorAll('.ProseMirror tr')].map((r) => r.textContent).concat(document.querySelector('.ProseMirror pre').textContent.split('\n')).filter((t) => t.includes('X')));
          assert.deepEqual(typed, [key === 'row' ? 'Xrow 5050' : 'Xconst line40 = 40;']);
        });
      }
    });
  }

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

  // On GitHub VS Code delivered one program file of the editor empty, one time; the page keeps such a module as broken.
  // Some chunks export nothing (only a source map line): the page does not miss those, so they are not broken here.
  const CHUNKS = path.join(__dirname, '../../dist/chunks');
  const hasExports = (url) => /\bexport\s*\{/.test(fs.readFileSync(path.join(CHUNKS, path.basename(new URL(url).pathname)), 'utf8'));
  /** The first shared chunk that is asked for from now on arrives as an empty file, `times` times (raise `times` of the result for more). */
  async function breakChunks(page, times) {
    const broken = [];
    broken.times = times;
    await page.setCacheEnabled(false);
    await page.setRequestInterception(true);
    page.on('request', (req) => {
      if (broken.length < broken.times && (!broken[0] || broken[0] === req.url()) && /\/dist\/chunks\/chunk-[^/]+\.js$/.test(req.url()) && hasExports(req.url())) {
        broken.push(req.url());
        void req.respond({ status: 200, contentType: 'text/javascript', body: '' });
      } else void req.continue();
    });
    return broken;
  }
  const reloadAsked = (view) => view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'reloadPage'), { timeout: 20000, polling: 50 });

  test('Edit does not load one time: the page asks for a reload, then Edit opens at the same line, without a message', async (h) => {
    const host = mdHost('flow-chunk.md', DOC, { startLine: 120 });
    return h.use(host, { height: 500 }, async (view) => {
      await view.after(300);
      const broken = await breakChunks(view.page, 1);
      await view.page.click('.md-modes [data-mode="wysiwyg"]');
      await reloadAsked(view);
      assert.equal(broken.length, 1);
      assert.deepEqual(host.modes, ['wysiwyg'], 'the host was not sent back to Preview');
      const [asked] = await view.posted('reloadPage');
      assert.ok(Math.abs(asked.line - 120) <= 2, `line ${asked.line}`);
      await view.reload();
      await waitEditor(view);
      await view.after(500);
      assert.deepEqual(await view.posted('reloadPage'), []);
      const line = await textEditLine(view);
      assert.ok(Math.abs(line - 120) <= 2, `line ${line}`);
    });
  });

  test('Edit does not load after the reload either: Preview with the message, no endless reload; choosing Edit again asks again', async (h) => {
    const host = mdHost('flow-chunk2.md', DOC);
    return h.use(host, { ignoreErrors: /Could not load the Edit mode editor/ }, async (view) => {
      const broken = await breakChunks(view.page, 1);
      await view.page.click('.md-modes [data-mode="wysiwyg"]');
      await reloadAsked(view);
      broken.times = 2;
      await view.reload();
      await view.page.waitForFunction(() => document.querySelector('.md-status')?.textContent.includes('Edit mode could not be loaded.'), { timeout: 20000, polling: 50 });
      await view.settle(); // the message to the host can come after the text on the page
      assert.equal(host.mode, 'preview');
      assert.deepEqual(await view.posted('reloadPage'), []);
      await view.page.click('.md-modes [data-mode="wysiwyg"]');
      await reloadAsked(view);
    });
  });
});
