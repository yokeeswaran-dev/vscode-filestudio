// Edit mode caret (0.2.1, D3): the text caret must be clearly visible (colour from the theme, 2px or more, enough contrast)
// in light, dark and the two high contrast themes: in paragraphs, headings, list items, table cells and empty paragraphs.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const DOC = '# Title\n\nText here\n\n| a | b |\n| - | - |\n| 1 | 2 |\n\n- item\n\n```js\nx\n```\n';
const waitEditor = (view) => view.page.waitForFunction(() => document.querySelector('.md-wysiwyg:not([hidden]) .milkdown .ProseMirror'), { timeout: 20000, polling: 50 });

/** Page code: the caret that is shown now: width, height, colour and contrast of the virtual cursor against the page. */
async function caretNow(view) {
  return view.eval(() => {
    const v = document.querySelector('.md-wysiwyg .prosemirror-virtual-cursor');
    const rgb = (c) =>
      (/rgba?\(([^)]+)\)/.exec(c)?.[1] || '')
        .split(/[ ,/]+/)
        .filter(Boolean)
        .map(Number);
    const lum = ([r, g, b]) => [r, g, b].map((x) => ((x /= 255) <= 0.03928 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4)).reduce((a, x, i) => a + x * [0.2126, 0.7152, 0.0722][i], 0);
    const back = rgb(getComputedStyle(document.querySelector('.md-wysiwyg')).backgroundColor);
    if (!v) return { none: true };
    const s = getComputedStyle(v);
    const fg = rgb(s.borderLeftColor);
    const [hi, lo] = [lum(fg), lum(back)].sort((a, b) => b - a);
    return { width: parseFloat(s.borderLeftWidth), height: v.getBoundingClientRect().height, color: s.borderLeftColor, ratio: (hi + 0.05) / (lo + 0.05) };
  });
}

H.suite('markdown edit caret (D3)', ({ test }) => {
  for (const theme of ['light', 'dark', 'hc', 'hcl']) {
    test(`${theme}: the caret is clearly visible in paragraphs, empty paragraphs, lists and tables`, async (h) => {
      await h.use(mdHost('caret.md', DOC), { theme }, async (view) => {
        await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
        await waitEditor(view);
        await view.settle();
        const seen = {};
        // the table comes after the list: the first click in a cell must give a caret at once (Crepe selects the cell instead)
        for (const [name, sel] of [
          ['paragraph', '.ProseMirror p'],
          ['list', '.ProseMirror li p'],
          ['table', '.ProseMirror td p'],
          ['heading', '.ProseMirror h1'],
        ]) {
          await view.page.click('.md-wysiwyg ' + sel);
          await view.settle();
          seen[name] = await caretNow(view);
        }
        // an empty paragraph: End, Enter at the end of the first paragraph
        await view.page.click('.md-wysiwyg .ProseMirror p');
        await view.page.keyboard.press('End');
        await view.page.keyboard.press('Enter');
        await view.settle();
        seen.empty = await caretNow(view);
        if (process.env.FS_PROBE) console.log(theme, JSON.stringify(seen));
        const min = theme === 'hc' || theme === 'hcl' ? 7 : 4.5;
        for (const [name, c] of Object.entries(seen)) {
          assert.ok(!c.none, `${theme} ${name}: no caret is drawn`);
          assert.ok(c.width >= 2, `${theme} ${name}: caret is ${c.width}px wide`);
          assert.ok(c.height >= 12, `${theme} ${name}: caret is ${c.height}px high`);
          assert.ok(c.ratio >= min, `${theme} ${name}: caret contrast ${c.ratio} (${c.color}) < ${min}`);
        }
      });
    });
  }

  test('a click in a table cell puts a caret there; typing keeps the cell text', async (h) => {
    await h.use(mdHost('caret-cell.md', DOC), { theme: 'light' }, async (view) => {
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      await view.settle();
      await view.page.click('.md-wysiwyg .ProseMirror li p'); // the caret starts elsewhere
      await view.page.click('.md-wysiwyg .ProseMirror td p');
      await view.settle();
      const state = await view.eval(() => ({
        caret: !!document.querySelector('.md-wysiwyg .prosemirror-virtual-cursor'),
        selected: document.querySelectorAll('.md-wysiwyg .ProseMirror-selectednode').length,
      }));
      assert.equal(state.caret, true, 'a caret is drawn after the first click in a cell');
      assert.equal(state.selected, 0, 'the cell content is not selected as a block');
      await view.page.keyboard.type('Z');
      await view.settle();
      const text = await view.eval(() => document.querySelector('.md-wysiwyg .ProseMirror td p').textContent);
      assert.ok(text.includes('1') && text.includes('Z'), `typing in a cell keeps its text, got "${text}"`);
    });
  });

  test('with Reduce Motion (VS Code setting) the caret does not blink', async (h) => {
    await h.use(mdHost('caret.md', DOC), {}, async (view) => {
      await view.eval(() => document.body.classList.add('vscode-reduce-motion'));
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      await view.page.click('.md-wysiwyg .ProseMirror p');
      await view.settle();
      const anim = await view.eval(() => {
        const v = document.querySelector('.md-wysiwyg .prosemirror-virtual-cursor');
        return v ? getComputedStyle(v).animationName : 'no caret';
      });
      assert.equal(anim, 'none');
    });
  });
});
