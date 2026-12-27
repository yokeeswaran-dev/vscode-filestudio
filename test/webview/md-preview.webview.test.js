// Markdown Preview (0.2.2, SPEC-0.2.2-md-preview-parity): find in the page (M1), zoom of the page (M2), double-click to
// Text edit (M3), the line height setting (M7) and the jump to a linked heading or line (M8).
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const FIND_DOC = `# Needle title

A paragraph with **nee**dle over two nodes, and a soft
break here. NEEDLE in capitals.

| needle | other |
| --- | --- |
| a | needle |

${Array.from({ length: 60 }, (_, i) => `Filler paragraph ${i}.`).join('\n\n')}

\`\`\`js
const needle = 1;
\`\`\`

$$x^2$$

<details><summary>More</summary>

hidden needle text

</details>

Last (a.b) paragraph.
`;
/** needle: title, bold + text, capitals, two cells, code, details */
const NEEDLES = 7;

const DIAGRAM_DOC = `# Diagram

${Array.from({ length: 12 }, (_, i) => `Paragraph ${i}.`).join('\n\n')}

\`\`\`mermaid
flowchart LR
  A[needle box] --> B[End]
\`\`\`

${Array.from({ length: 40 }, (_, i) => `After ${i}.`).join('\n\n')}
`;

const FILL = (n) => Array.from({ length: n }, (_, i) => `Fill ${i}.`).join('\n\n');
/** Longer than the debounce of the find field. */
const TYPED_MS = 200;
/** host.render with options of markdown.preview.* */
const renderWith = (host, options) => () => require('./harness').renderer('markdown').renderMarkdown(host.text, options);

async function press(view, combo) {
  const keys = combo.split('+');
  const main = keys.pop();
  for (const k of keys) await view.page.keyboard.down(k);
  await view.page.keyboard.press(main);
  for (const k of keys.reverse()) await view.page.keyboard.up(k);
  await view.settle();
}

const findState = (view) =>
  view.eval(() => {
    const bar = document.querySelector('.md-find');
    const sel = CSS.highlights.get('md-find-current');
    const range = sel ? [...sel][0] : undefined;
    let shown = null;
    let text = null;
    if (range) {
      const live = document.createRange();
      live.setStart(range.startContainer, range.startOffset);
      live.setEnd(range.endContainer, range.endOffset);
      const r = live.getBoundingClientRect();
      const v = document.querySelector('.md-view').getBoundingClientRect();
      shown = r.height > 0 && r.top >= v.top - 1 && r.bottom <= v.bottom + 1;
      text = live.toString();
    }
    return {
      open: !!bar && !bar.hidden,
      focus: document.activeElement?.className ?? '',
      count: bar?.querySelector('.pdf-find-status')?.textContent ?? '',
      all: CSS.highlights.get('md-find')?.size ?? 0,
      shown,
      text,
    };
  });

const openFind = async (view, query) => {
  await press(view, 'Control+KeyF');
  if (query) await view.page.keyboard.type(query);
  await view.after(TYPED_MS);
  await view.settle();
};

const zoomLabel = (view) => view.eval(() => document.querySelector('.md-zoom .fv-zoom-label').textContent);
const articleZoom = (view) => view.eval(() => document.querySelector('.md-article').currentCSSZoom);
const topLine = (view) =>
  view.eval(() => {
    const v = document.querySelector('.md-view').getBoundingClientRect();
    const el = [...document.querySelectorAll('.md-article > *')].find((e) => e.getBoundingClientRect().bottom > v.top + 1);
    return el.textContent.trim().slice(0, 40);
  });
const scrollToText = async (view, text) => {
  await view.eval((text) => {
    const el = [...document.querySelectorAll('.md-article > *')].find((e) => e.textContent.trim() === text);
    const v = document.querySelector('.md-view');
    v.scrollTop += el.getBoundingClientRect().top - v.getBoundingClientRect().top;
  }, text);
  await view.settle();
};

// ===== M1 =====

H.suite('markdown preview: find (M1)', ({ test }) => {
  test('Ctrl+F opens the find bar; every match is counted, also over formatting; Enter, Shift+Enter, F3 and Ctrl+G move and wrap', async (h) => {
    await h.use(mdHost('find.md', FIND_DOC), { height: 500 }, async (view) => {
      // (not the header of a table at the top of the view: it follows the scroll position)
      const page = () => view.eval(() => document.querySelector('.md-article').innerHTML.replace(' open=""', '').replace(/ md-head-moves|(?<=<thead[^>]*|class="md-code-tools") style="[^"]*"/g, ''));
      const html = await page();
      await openFind(view, 'needle');
      let s = await findState(view);
      assert.ok(s.open && /pdf-find-input/.test(s.focus), 'the field has the focus');
      assert.equal(s.count, `1 of ${NEEDLES}`);
      assert.equal(s.all, NEEDLES);
      assert.equal(s.text, 'Needle');
      await press(view, 'Enter');
      s = await findState(view);
      assert.deepEqual([s.count, s.text, s.shown], [`2 of ${NEEDLES}`, 'needle', true], 'over the bold part');
      await press(view, 'Shift+Enter');
      await press(view, 'Shift+Enter');
      s = await findState(view);
      assert.equal(s.count, `${NEEDLES} of ${NEEDLES}`, 'wraps to the last one');
      assert.equal(s.shown, true, 'a match in a closed <details> opens it and is in view');
      await press(view, 'F3');
      assert.equal((await findState(view)).count, `1 of ${NEEDLES}`);
      await press(view, 'Control+KeyG');
      assert.equal((await findState(view)).count, `2 of ${NEEDLES}`);
      await press(view, 'Control+Shift+KeyG');
      assert.equal((await findState(view)).count, `1 of ${NEEDLES}`);
      for (let i = 1; i < NEEDLES; i++) {
        await press(view, 'Enter');
        assert.equal((await findState(view)).shown, true, `match ${i + 1} is in view`);
      }
      const after = await page();
      assert.equal(after, html, 'find does not change the page');
      await press(view, 'Escape');
      s = await findState(view);
      assert.deepEqual([s.open, s.all, s.text], [false, 0, null]);
      assert.equal(await view.eval(() => document.querySelector('.md-view').contains(document.activeElement)), true, 'the preview has the focus again');
      assert.equal((await view.posted()).filter((m) => !['ready', 'log'].includes(m.type)).length, 0, 'nothing is sent to the host');
    });
  });

  test('a query is plain text; a soft line break counts as a space; no result and an empty field are shown as such', async (h) => {
    await h.use(mdHost('find.md', FIND_DOC), {}, async (view) => {
      await openFind(view, '(a.b)');
      assert.equal((await findState(view)).count, '1 of 1');
      const set = async (text) => {
        await view.page.click('.md-find .pdf-find-input', { count: 3 });
        await view.page.keyboard.type(text);
        await view.after(TYPED_MS);
        await view.settle();
      };
      await set('soft break');
      assert.equal((await findState(view)).count, '1 of 1');
      await set('title a paragraph');
      assert.deepEqual([(await findState(view)).count, (await findState(view)).all], ['No results', 0], 'not over two blocks');
      await press(view, 'Control+KeyA');
      await press(view, 'Backspace');
      await view.after(TYPED_MS);
      assert.deepEqual([(await findState(view)).count, (await findState(view)).all], ['', 0]);
    });
  });

  test('the first match is the one from the reading place on; an update of the file searches again and keeps the match', async (h) => {
    const host = mdHost('find.md', FIND_DOC);
    await h.use(host, { height: 500 }, async (view) => {
      await scrollToText(view, 'Filler paragraph 20.');
      await openFind(view, 'needle');
      assert.equal((await findState(view)).count, `6 of ${NEEDLES}`, 'the code block');
      host.text = host.text.replace('Filler paragraph 3.', 'Filler needle 3.');
      host.version++;
      await view.push(host.update());
      await view.page.waitForFunction((n) => document.querySelector('.md-find .pdf-find-status').textContent === n, { timeout: 5000 }, `7 of ${NEEDLES + 1}`);
      const s = await findState(view);
      assert.equal(s.all, NEEDLES + 1);
    });
  });

  test('Ctrl+A in the find bar selects its text and does not reach VS Code (its own Select All came later and ate the next letters)', async (h) => {
    await h.use(mdHost('find.md', FIND_DOC), {}, async (view) => {
      await openFind(view, 'needle');
      await view.eval(() => {
        window.__keys = [];
        window.addEventListener('keydown', (e) => window.__keys.push(e.key));
      });
      await press(view, 'Control+KeyA');
      await view.page.keyboard.type('row');
      assert.equal(await view.eval(() => document.querySelector('.md-find input').value), 'row');
      assert.ok(!(await view.eval(() => window.__keys)).includes('a'));
    });
  });

  test('Ctrl+Z and Ctrl+Y in the find bar undo the typing: the keys do not reach VS Code (D-026)', async (h) => {
    await h.use(mdHost('find.md', FIND_DOC), {}, async (view) => {
      await view.eval(() => {
        window.__keys = [];
        window.addEventListener('keydown', (e) => window.__keys.push(e.key)); // where VS Code listens
      });
      const value = () => view.eval(() => document.querySelector('.md-find input').value);
      await openFind(view, 'needle');
      await view.eval(() => (window.__keys = []));
      await press(view, 'Control+KeyZ');
      const undone = await value();
      assert.notEqual(undone, 'needle', 'the typing is undone');
      await press(view, 'Control+KeyY');
      assert.equal(await value(), 'needle');
      await press(view, 'Control+KeyZ');
      await press(view, 'Control+Shift+KeyZ');
      assert.equal(await value(), 'needle');
      await view.page.focus('.md-find button[aria-label="Next match"]');
      await press(view, 'Control+KeyZ');
      const keys = await view.eval(() => window.__keys);
      assert.deepEqual(keys.filter((k) => /^[zy]$/i.test(k)), []);
      assert.ok(keys.includes('Control'), 'the listener works');
      await press(view, 'Escape');
      await press(view, 'Control+KeyZ');
      assert.deepEqual((await view.eval(() => window.__keys)).filter((k) => /^[zy]$/i.test(k)), ['z'], 'outside the bar the key is VS Code\'s');
    });
  });

  test('after Escape, Tab goes on from the match: to the link beside it, and the page does not scroll', async (h) => {
    const doc = `[first](a.md)\n\n${FILL(40)}\n\nthe target here with a [site](b.md) and [more](c.md)\n\n[a **bolded** link](d.md) [after](e.md)\n\n${FILL(40)}\n`;
    await h.use(mdHost('find.md', doc), { height: 500 }, async (view) => {
      const state = () => view.eval(() => ({ top: document.querySelector('.md-view').scrollTop, focus: document.activeElement.textContent.trim().slice(0, 20), outline: getComputedStyle(document.activeElement).outlineColor }));
      await openFind(view, 'target');
      const before = await state();
      assert.ok(before.top > 200);
      await press(view, 'Escape');
      let s = await state();
      assert.deepEqual([s.top, s.focus, s.outline], [before.top, 'the target here with', 'rgba(0, 0, 0, 0)'], 'no focus ring round the paragraph');
      await press(view, 'Tab');
      s = await state();
      assert.deepEqual([s.top, s.focus], [before.top, 'site']);
      assert.equal(await view.eval(() => document.querySelectorAll('.md-article [tabindex], .md-focus-target').length), 0, 'nothing is left on the page');
      await openFind(view, 'bolded');
      await view.page.click('.md-find button[aria-label="Close"]');
      await view.settle();
      assert.equal((await state()).focus, 'a bolded link', 'a match in a link: the link has the focus');
      await openFind(view, 'no such text');
      await press(view, 'Escape');
      assert.match((await findState(view)).focus, /md-view/, 'without a match the view has it');
    });
  });

  test('Escape closes the bar from the toolbar too; in the table of contents it closes that panel first', async (h) => {
    await h.use(mdHost('find.md', FIND_DOC), { width: 1200 }, async (view) => {
      await openFind(view, 'needle');
      await view.page.click('.md-zoom button[aria-label="Zoom in"]');
      await press(view, 'Escape');
      assert.equal((await findState(view)).open, false);
      assert.match((await findState(view)).focus, /fv-zoom-btn/, 'the focus stays on the button');
      await openFind(view, 'needle');
      await view.page.click('.md-toc-btn');
      await view.settle();
      await view.page.focus('.md-toc-row[tabindex="0"]');
      await press(view, 'Escape');
      assert.equal(await view.eval(() => !!document.querySelector('.md-toc-row')?.getClientRects().length), false, 'the panel is closed');
      assert.equal((await findState(view)).open, true);
    });
  });

  test('Escape in the image menu closes the menu first, the find bar stays open', async (h) => {
    await h.use(mdHost('find-image.md', 'needle\n\n![Pic](images/sample.png)\n'), {}, async (view) => {
      await openFind(view, 'needle');
      await view.page.click('img[alt="Pic"]', { button: 'right' });
      await press(view, 'Escape');
      assert.equal(await view.eval(() => !!document.querySelector('.fv-menu')), false, 'the menu is closed');
      assert.equal((await findState(view)).open, true);
      await press(view, 'Escape');
      assert.equal((await findState(view)).open, false);
    });
  });

  test('the current match stays the current one when its text is drawn again, also with changes above it', async (h) => {
    const opts = {};
    const host = mdHost('find.md', `# Top\n\n${Array.from({ length: 60 }, (_, i) => `Text -- of needle ${i} -- and\na needle more.`).join('\n\n')}\n`, opts);
    await h.use(host, { height: 500 }, async (view) => {
      const change = async (next, count) => {
        host.text = next;
        host.version++;
        await view.push(host.update());
        await view.after(300);
        await view.settle();
        assert.equal((await findState(view)).count, count);
      };
      await openFind(view, 'needle');
      for (let i = 0; i < 40; i++) await view.page.keyboard.press('Enter');
      await view.settle();
      assert.equal((await findState(view)).count, '41 of 120', 'needle 20');
      await change(host.text.replace('Text -- of needle 20', 'Txt of needle 20'), '41 of 120');
      await change(host.text.replace('# Top', `# Top ${'long '.repeat(60)}`).replace('Txt of needle 20 --', 'Text again of needle 20'), '41 of 120');
      await change(host.text.replace('Text -- of needle 5 ', 'A needle\n\nText of needle 5 '), '42 of 121');
      await change(host.text.replace('needle 20', 'needle 20 x'), '42 of 121');
      host.render = renderWith(host, { breaks: true, typographer: true });
      await change(host.text, '42 of 121');
      await change(host.text.replace('needle 20 x', 'word'), '42 of 120');
    });
  });

  test('a non-breaking space or a tab in the query matches like a space', async (h) => {
    await h.use(mdHost('find.md', 'nb\u00a0sp and `a\tb` and x y\n\n```\nc\td\n```\n'), {}, async (view) => {
      await openFind(view);
      for (const query of ['nb\u00a0sp', 'nb sp', 'a\tb', 'x\u00a0y', 'c\td', 'c d']) {
        await view.eval((q) => {
          const input = document.querySelector('.md-find input');
          input.value = q;
          input.dispatchEvent(new InputEvent('input', { bubbles: true }));
        }, query);
        await view.after(250);
        assert.equal((await findState(view)).count, '1 of 1', JSON.stringify(query));
      }
    });
  });

  test('typing is searched once, when it stops; Enter does not wait', async (h) => {
    await h.use(mdHost('find.md', FIND_DOC), {}, async (view) => {
      await openFind(view);
      const counts = await view.eval(async () => {
        const input = document.querySelector('.md-find input');
        const status = document.querySelector('.pdf-find-status');
        const seen = [];
        const watch = new MutationObserver(() => seen.push(status.textContent));
        watch.observe(status, { childList: true });
        const type = (v) => {
          input.value = v;
          input.dispatchEvent(new InputEvent('input', { bubbles: true }));
        };
        for (const v of ['n', 'ne', 'nee']) {
          type(v);
          await new Promise((r) => setTimeout(r, 20));
        }
        await new Promise((r) => setTimeout(r, 300));
        const typed = seen.splice(0).length;
        type('needl');
        input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
        return [typed, status.textContent];
      });
      assert.deepEqual(counts, [1, `2 of ${NEEDLES}`]);
    });
  });

  test('a switch to Edit closes the bar; Ctrl+F and the button open it there (0.2.4)', async (h) => {
    await h.use(mdHost('find.md', '# A\n\nneedle\n'), {}, async (view) => {
      await view.page.click('.md-find-btn');
      await view.settle();
      assert.equal((await findState(view)).open, true);
      await view.page.keyboard.type('needle');
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForSelector('.md-wysiwyg .ProseMirror', { timeout: 30000 });
      await view.settle();
      let s = await findState(view);
      assert.deepEqual([s.open, s.all], [false, 0]);
      const prevented = await view.eval(() => {
        const e = new KeyboardEvent('keydown', { key: 'f', code: 'KeyF', ctrlKey: true, bubbles: true, cancelable: true });
        document.querySelector('.md-wysiwyg .ProseMirror').dispatchEvent(e);
        return e.defaultPrevented;
      });
      assert.equal(prevented, true);
      assert.equal((await findState(view)).open, true);
      assert.equal(await view.eval(() => document.querySelector('.md-find-btn').getClientRects().length), 1);
    });
  });

  test('text in a diagram is found; math is found once', async (h) => {
    await h.use(mdHost('find.md', DIAGRAM_DOC.replace('Paragraph 0.', 'Paragraph 0. $q$')), { height: 900 }, async (view) => {
      await view.page.waitForSelector('.mermaid svg', { timeout: 60000 });
      await view.settle();
      await openFind(view, 'needle box');
      const s = await findState(view);
      assert.deepEqual([s.count, s.shown], ['1 of 1', true]);
      await view.page.click('.md-find .pdf-find-input', { count: 3 });
      await view.page.keyboard.type('q');
      await view.after(TYPED_MS);
      await view.settle();
      assert.equal((await findState(view)).count, '1 of 1');
    });
  });

  test('a large file (progressive build) is searched to its end', async (h) => {
    const big = `${Array.from({ length: 6000 }, (_, i) => `Paragraph ${i} with some words to make the file large enough for the progressive build.`).join('\n\n')}\n\nthe very lastword\n`;
    await h.use(mdHost('big.md', big), {}, async (view) => {
      await openFind(view, 'lastword');
      const s = await findState(view);
      assert.deepEqual([s.count, s.shown], ['1 of 1', true]);
    });
  });

  test('themes: the matches and the current match are visible and different (dark, light, high contrast)', async (h) => {
    for (const theme of ['dark', 'light', 'hc-black', 'hc-light']) {
      await h.use(mdHost('find.md', FIND_DOC), { theme }, async (view) => {
        await openFind(view, 'needle');
        const styles = await view.eval(() => {
          const p = document.querySelector('.md-article p');
          return ['md-find', 'md-find-current'].map((name) => {
            const c = getComputedStyle(p, `::highlight(${name})`);
            return `${c.backgroundColor}|${c.color}|${c.textDecorationLine}`;
          });
        });
        assert.notEqual(styles[0], styles[1], `${theme}: ${styles}`);
        for (const style of styles) assert.ok(!/^rgba\(0, 0, 0, 0\)\|.*\|none$/.test(style), `${theme}: ${style}`);
      });
    }
  });
});

// ===== M2 =====

H.suite('markdown preview: zoom (M2)', ({ test }) => {
  test('Ctrl+=, Ctrl+-, Ctrl+0, the buttons and Ctrl+wheel zoom the page; the reading place and the zoom are kept', async (h) => {
    await h.use(mdHost('zoom.md', FIND_DOC), { height: 500 }, async (view) => {
      await scrollToText(view, 'Filler paragraph 20.');
      assert.equal(await zoomLabel(view), '100%');
      await press(view, 'Control+Equal');
      assert.equal(await zoomLabel(view), '110%');
      assert.ok(Math.abs((await articleZoom(view)) - 1.1) < 0.001);
      assert.equal(await topLine(view), 'Filler paragraph 20.');
      for (let i = 0; i < 4; i++) await press(view, 'Control+Equal');
      assert.equal(await zoomLabel(view), '200%');
      assert.equal(await topLine(view), 'Filler paragraph 20.');
      assert.equal(await view.eval(() => { const v = document.querySelector('.md-view'); return v.scrollWidth <= v.clientWidth; }), true, 'the text wraps to the panel');
      assert.equal(await view.eval(() => document.querySelector('.md-toolbar').currentCSSZoom), 1, 'only the page is zoomed');
      await view.reload();
      assert.equal(await zoomLabel(view), '200%', 'kept over a reload of the view');
      assert.equal(await topLine(view), 'Filler paragraph 20.');
      await press(view, 'Control+Minus');
      assert.equal(await zoomLabel(view), '175%');
      await press(view, 'Control+Digit0');
      assert.equal(await zoomLabel(view), '100%');
      assert.equal(await topLine(view), 'Filler paragraph 20.');
      await view.page.click('.md-zoom button[aria-label="Zoom in"]');
      await view.settle();
      assert.equal(await zoomLabel(view), '110%');
      await view.page.click('.md-zoom button[aria-label="Zoom out"]');
      await view.page.click('.md-zoom button[aria-label="Zoom out"]');
      await view.settle();
      assert.equal(await zoomLabel(view), '90%');
      await view.page.click('.md-zoom .fv-zoom-label');
      await view.settle();
      assert.equal(await zoomLabel(view), '100%');
      await view.page.mouse.move(600, 300);
      await view.page.keyboard.down('Control');
      await view.page.mouse.wheel({ deltaY: -100 });
      await view.page.keyboard.up('Control');
      await view.settle();
      assert.ok((await articleZoom(view)) > 1.05, 'Ctrl+wheel up zooms in');
      assert.equal(await topLine(view), 'Filler paragraph 20.');
      const before = await articleZoom(view);
      await view.page.mouse.wheel({ deltaY: 200 });
      await view.settle();
      assert.equal(await articleZoom(view), before, 'a plain wheel scrolls');
      assert.notEqual(await topLine(view), 'Filler paragraph 20.');
    });
  });

  test('the zoom stops at 50% and 300%', async (h) => {
    await h.use(mdHost('zoom.md', '# A\n\ntext\n'), {}, async (view) => {
      for (let i = 0; i < 12; i++) await press(view, 'Control+Equal');
      assert.equal(await zoomLabel(view), '300%');
      for (let i = 0; i < 16; i++) await press(view, 'Control+Minus');
      assert.equal(await zoomLabel(view), '50%');
    });
  });

  test('Ctrl+wheel over a diagram zooms the diagram, not the page; its zoom and drag follow the pointer on a zoomed page', async (h) => {
    await h.use(mdHost('zoom.md', DIAGRAM_DOC), { height: 900 }, async (view) => {
      await view.page.waitForSelector('.mermaid svg', { timeout: 60000 });
      for (let i = 0; i < 4; i++) await press(view, 'Control+Equal');
      assert.equal(await zoomLabel(view), '175%');
      await view.eval(() => document.querySelector('.mermaid').scrollIntoView({ block: 'center' }));
      await view.settle();
      const node = () =>
        view.eval(() => {
          const r = document.querySelector('.mermaid .node').getBoundingClientRect();
          return { x: r.left + r.width / 2, y: r.top + r.height / 2, w: r.width };
        });
      const a = await node();
      await view.page.mouse.move(a.x, a.y);
      await view.page.keyboard.down('Control');
      await view.page.mouse.wheel({ deltaY: -100 });
      await view.page.keyboard.up('Control');
      await view.settle();
      const b = await node();
      assert.equal(await zoomLabel(view), '175%', 'the page keeps its zoom');
      assert.ok(b.w > a.w * 1.2, 'the diagram is zoomed');
      assert.ok(Math.abs(b.x - a.x) < 3, `the point under the pointer stays (${a.x} -> ${b.x})`);
      await view.page.mouse.move(b.x, b.y);
      await view.page.mouse.down();
      await view.page.mouse.move(b.x - 40, b.y, { steps: 4 });
      await view.page.mouse.up();
      await view.settle();
      const c = await node();
      assert.ok(Math.abs(c.x - (b.x - 40)) < 3, `a drag of 40 px moves it 40 px (${b.x} -> ${c.x})`);
    });
  });

  test('in a full-screen diagram Ctrl+=, Ctrl+- and Ctrl+0 zoom the diagram: the keys do not reach VS Code', async (h) => {
    await h.use(mdHost('zoom.md', DIAGRAM_DOC), { height: 900 }, async (view) => {
      await view.page.waitForSelector('.mermaid svg', { timeout: 60000 });
      await view.eval(() => document.querySelector('.mermaid [data-act="full"]').click());
      await view.settle();
      await view.eval(() => {
        window.__keys = [];
        window.addEventListener('keydown', (e) => window.__keys.push(e.key));
      });
      const width = () => view.eval(() => Math.round(document.querySelector('.md-diagram-stage > svg').getBoundingClientRect().width));
      const fit = await width();
      await press(view, 'Control+Equal');
      assert.ok((await width()) > fit * 1.1);
      await press(view, 'Control+Digit0');
      assert.equal(await width(), fit);
      await press(view, 'Control+Minus');
      assert.ok((await width()) < fit);
      assert.equal(await zoomLabel(view), '100%', 'the page keeps its zoom');
      assert.deepEqual((await view.eval(() => window.__keys)).filter((k) => k !== 'Control'), []);
    });
  });

  test('Edit mode has the zoom of the Preview: the keys and the buttons (0.2.4)', async (h) => {
    await h.use(mdHost('zoom.md', '# A\n\ntext\n'), {}, async (view) => {
      await press(view, 'Control+Equal');
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForSelector('.md-wysiwyg .ProseMirror', { timeout: 30000 });
      await view.settle();
      assert.equal(await view.eval(() => document.querySelector('.md-zoom').getClientRects().length), 1);
      assert.equal(await zoomLabel(view), '110%');
      const prevented = await view.eval(() => {
        const e = new KeyboardEvent('keydown', { key: '=', code: 'Equal', ctrlKey: true, bubbles: true, cancelable: true });
        document.querySelector('.md-wysiwyg .ProseMirror').dispatchEvent(e);
        return e.defaultPrevented;
      });
      assert.equal(prevented, true);
      assert.equal(await zoomLabel(view), '125%');
      assert.equal(await view.eval(() => document.querySelector('.md-wysiwyg').currentCSSZoom), 1, 'only the page is zoomed');
    });
  });

  test('the toolbar has no horizontal overflow on a narrow panel, and the find bar stays inside it', async (h) => {
    await h.use(mdHost('zoom.md', FIND_DOC), { width: 320, height: 600 }, async (view) => {
      await openFind(view, 'needle');
      const o = await view.eval(() => {
        const t = document.querySelector('.md-toolbar');
        const f = document.querySelector('.md-find').getBoundingClientRect();
        return { toolbar: t.scrollWidth - t.clientWidth, left: f.left, right: f.right, width: innerWidth };
      });
      assert.ok(o.toolbar <= 0 && o.left >= 0 && o.right <= o.width, JSON.stringify(o));
    });
  });
});

// ===== M3 =====

const CLICK_DOC = `# Title

para one
para two

- [ ] task item

[link](other.md) and more text

\`\`\`
code 1
code 2
code 3
code 4
\`\`\`

\`\`\`mermaid
flowchart LR
  A --> B
\`\`\`
`;

const dblclick = async (view, selector, at = {}) => {
  const box = await view.eval((s) => {
    const el = document.querySelector(s);
    el.scrollIntoView({ block: 'center' });
    const r = el.getBoundingClientRect();
    return { x: r.left, y: r.top, w: r.width, h: r.height };
  }, selector);
  await view.page.mouse.click(box.x + Math.min(20, box.w / 2), box.y + box.h * (at.y ?? 0.5), { count: 2 });
  await view.settle();
};
/** The lines at which Text edit was opened: the caret is there. Goes back to the Preview. */
const textLine = async (view) => {
  await view.page.waitForFunction(() => document.querySelector('.md-text:not([hidden]) .cm-activeLineGutter') && document.activeElement.matches('.cm-content'), { timeout: 20000, polling: 50 });
  const line = await view.eval(() => Number(document.querySelector('.cm-activeLineGutter').textContent) - 1);
  await view.page.click('.md-mode-btn[data-mode="preview"]');
  await view.page.waitForSelector('.md-view:not([hidden])');
  await view.settle();
  return line;
};
const textRequests = async (view) => (await view.posted('setMode')).filter((m) => m.mode === 'text');

H.suite('markdown preview: double-click (M3)', ({ test }) => {
  test('off (the default): a double-click only selects a word', async (h) => {
    await h.use(mdHost('dbl.md', CLICK_DOC), {}, async (view) => {
      await dblclick(view, '.md-article h1');
      assert.deepEqual(await textRequests(view), []);
      assert.equal((await view.eval(() => getSelection().toString())).trim(), 'Title');
    });
  });

  test('on: opens Text edit at the line; links, checkboxes, buttons and diagrams do not', async (h) => {
    await h.use(mdHost('dbl.md', CLICK_DOC, { preview: { doubleClickToTextEdit: true } }), { height: 1000 }, async (view) => {
      await view.page.waitForSelector('.mermaid svg', { timeout: 60000 });
      await dblclick(view, '.md-article a');
      await dblclick(view, '.md-article input[type="checkbox"]');
      await dblclick(view, '.md-article .mermaid svg');
      await view.page.hover('.md-article pre');
      await dblclick(view, '.md-article .md-copy-button');
      await dblclick(view, '.md-toolbar .md-status');
      assert.deepEqual(await textRequests(view), []);
      const lines = [];
      for (const [selector, at] of [['h1', { y: 0.9 }], ['> p'], ['pre', { y: 0.95 }]]) {
        await dblclick(view, `.md-article ${selector}`, at);
        lines.push(await textLine(view));
      }
      assert.equal(lines[0], 0);
      assert.ok(lines[1] === 2 || lines[1] === 3, String(lines[1]));
      const last = CLICK_DOC.split('\n').indexOf('code 4');
      assert.ok(Math.abs(lines[2] - last) <= 1, `${lines[2]} (code 4 is line ${last})`);
    });
  });
});

// ===== M7, M8 =====

H.suite('markdown preview: settings and linked headings (M7, M8)', ({ test }) => {
  test('M7: lineHeight sets the line height of the text; an update without it brings the normal look back', async (h) => {
    const opts = { preview: { lineHeight: 3 } };
    const host = mdHost('lh.md', '# A\n\ntext\n\n- item\n', opts);
    await h.use(host, {}, async (view) => {
      const ratio = () =>
        view.eval(() => ['.md-article > p', '.md-article li'].map((s) => {
          const c = getComputedStyle(document.querySelector(s));
          return Math.round((parseFloat(c.lineHeight) / parseFloat(c.fontSize)) * 100) / 100;
        }));
      assert.deepEqual(await ratio(), [3, 3]);
      opts.preview = {};
      await view.push(host.update());
      await view.settle();
      assert.deepEqual(await ratio(), [1.7, 1.7]);
    });
  });

  test('M7: a changed setting keeps the reading place (breaks, line height, typographer; also in a large file)', async (h) => {
    const soft = (n, words = '') => Array.from({ length: n }, (_, i) => `Para ${i}${words}\nline "two"\nline -- three\nline four`).join('\n\n') + '\n';
    for (const [name, doc, para] of [['no headings', soft(120), 40], ['far down', soft(120), 92], ['large', soft(1500, ` ${'some words '.repeat(20)}`), 900]]) {
      const opts = {};
      const host = mdHost('place.md', doc, opts);
      await h.use(host, { height: 600 }, async (view) => {
        if (name === 'large') assert.equal(await view.eval(() => document.querySelector('.md-article').classList.contains('md-large')), true);
        await view.page.waitForFunction((n) => document.querySelectorAll('.md-article > p').length === n, {}, name === 'large' ? 1500 : 120); // built in idle steps
        await view.settle();
        for (let n = 0; n < 4; n++) {
          // more than once: the blocks of a large file get their real height as they come near the view
          await view.eval((i) => {
            const v = document.querySelector('.md-view');
            const el = [...document.querySelectorAll('.md-article > p')].find((e) => new RegExp(`^Para ${i}\\b`).test(e.textContent));
            v.scrollTop += el.getBoundingClientRect().top - v.getBoundingClientRect().top + 10; // a little inside the block
          }, para);
          await view.settle();
        }
        const top = async () => /^Para \d+/.exec(await topLine(view))?.[0];
        assert.equal(await top(), `Para ${para}`, name);
        const update = async (options, preview, label) => {
          host.render = renderWith(host, options);
          opts.preview = preview;
          await view.push(host.update());
          await view.after(name === 'large' ? 1200 : 100);
          await view.settle();
          assert.equal(await top(), `Para ${para}`, `${name}: ${label}`);
        };
        await update({ breaks: true }, {}, 'breaks on');
        assert.ok((await view.eval(() => document.querySelectorAll('.md-article br').length)) > 100);
        await update({ breaks: true }, { lineHeight: 3 }, 'line height 3');
        await update({ typographer: true }, { lineHeight: 1.2 }, 'breaks off, typographer on, line height 1.2');
        await update({}, {}, 'all off');
      });
    }
  });

  test('M8: scrollToFragment with a line goes to the heading, else to the line; also in a large file and in Edit mode', async (h) => {
    const doc = Array.from({ length: 200 }, (_, i) => (i % 10 === 0 ? `## Part ${i}` : `line ${i}`)).join('\n\n') + '\n';
    await h.use(mdHost('go.md', doc), { height: 500 }, async (view) => {
      await view.push({ type: 'scrollToFragment', fragment: 'part-100' });
      await view.settle();
      assert.equal(await topLine(view), 'Part 100');
      await view.push({ type: 'scrollToFragment', fragment: 'L261', line: 260 });
      await view.settle();
      assert.equal(await topLine(view), 'Part 130');
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForSelector('.md-wysiwyg .ProseMirror h2', { timeout: 30000 });
      await view.settle();
      await view.push({ type: 'scrollToFragment', fragment: 'part-50' });
      await view.settle();
      const top = await view.eval(() => {
        const w = document.querySelector('.md-wysiwyg').getBoundingClientRect();
        return [...document.querySelectorAll('.md-wysiwyg .ProseMirror > :not(.prosemirror-virtual-cursor)')].find((e) => e.getBoundingClientRect().bottom > w.top + 2).textContent;
      });
      assert.equal(top, 'Part 50');
    });
  });
});
