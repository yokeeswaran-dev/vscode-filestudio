// Markdown look (0.2.1, D3 + D4): the Preview looks like the Edit mode, the caret is visible, the preview resizes fluidly.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const DOC = `# Heading one

## Heading two

### Heading three

A paragraph with **bold**, *italic*, \`inline code\` and a [link](https://example.com).

- item one
- item two
  - nested

1. first
2. second

> a quote

\`\`\`js
const a = 1;
\`\`\`

| a | b |
| - | - |
| 1 | 2 |

| c | d |
| - | - |
| 3 | 4 |

\`\`\`js
const b = 2;
\`\`\`

\`\`\`js
const c = 3;
\`\`\`

Last paragraph.
`;
const waitEditor = (view) => view.page.waitForFunction(() => document.querySelector('.md-wysiwyg:not([hidden]) .milkdown .ProseMirror'), { timeout: 20000, polling: 50 });

/** Page code: the computed look of the first element matching each selector pair (preview, edit). */
const PAIRS = {
  p: ['.md-article p', '.ProseMirror p'],
  h1: ['.md-article h1', '.ProseMirror h1'],
  h2: ['.md-article h2', '.ProseMirror h2'],
  h3: ['.md-article h3', '.ProseMirror h3'],
  code: ['.md-article p code', '.ProseMirror p code'],
  pre: ['.md-article pre', '.ProseMirror .milkdown-code-block pre, .ProseMirror pre'],
  td: ['.md-article td', '.ProseMirror td'],
  th: ['.md-article th', '.ProseMirror th'],
  quote: ['.md-article blockquote', '.ProseMirror blockquote'],
  a: ['.md-article a', '.ProseMirror a'],
  li: ['.md-article li', '.ProseMirror li'],
};
const PROPS = ['fontFamily', 'fontSize', 'fontWeight', 'lineHeight', 'color', 'marginTop', 'marginBottom'];

async function look(view, which) {
  return view.eval(
    (PAIRS, PROPS, which) => {
      const out = {};
      for (const [k, sel] of Object.entries(PAIRS)) {
        const el = [...document.querySelectorAll(sel[which])].find((e) => e.getClientRects().length);
        if (!el) {
          out[k] = null;
          continue;
        }
        const s = getComputedStyle(el);
        out[k] = Object.fromEntries(PROPS.map((p) => [p, s[p]]));
        out[k].bg = s.backgroundColor;
        if (k === 'pre') {
          out[k].border = `${s.borderTopWidth} ${s.borderTopColor}`;
          // Preview: the space around the code is on the box that also holds the Copy button
          const outer = getComputedStyle(el.closest('.md-code-block') || el);
          Object.assign(out[k], { marginTop: outer.marginTop, marginBottom: outer.marginBottom });
        }
      }
      return out;
    },
    PAIRS,
    PROPS,
    which,
  );
}

H.suite('markdown look (D3, D4)', ({ test }) => {
  for (const theme of ['light', 'dark', 'hc', 'hcl']) {
    test(`${theme}: Preview and Edit have the same fonts, sizes and colours`, async (h) => {
      await h.use(mdHost('look.md', DOC), { theme }, async (view) => {
        const preview = await look(view, 0);
        await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
        await waitEditor(view);
        await view.settle();
        const edit = await look(view, 1);
        const diffs = [];
        for (const k of Object.keys(PAIRS)) {
          if (!preview[k] || !edit[k]) {
            diffs.push(`${k}: missing (${!!preview[k]}/${!!edit[k]})`);
            continue;
          }
          for (const p of [...PROPS, 'bg', 'border']) if (preview[k][p] !== edit[k][p]) diffs.push(`${k}.${p}: preview ${preview[k][p]} | edit ${edit[k][p]}`);
        }
        if (process.env.FS_PROBE) console.log(theme, diffs.join('\n'));
        assert.deepEqual(diffs, []);
      });
    });
  }
});

/** Page code: the top of every block of the page, relative to the first block (the rhythm of the text). */
async function rhythm(view, root) {
  return view.eval((root) => {
    const kids = [...document.querySelector(root).children].filter((e) => e.getClientRects().length && !/^(STYLE|SCRIPT)$/.test(e.tagName) && !e.matches('.ProseMirror-widget, .prosemirror-virtual-cursor'));
    const top = kids[0].getBoundingClientRect().top;
    return kids.map((e) => Math.round(e.getBoundingClientRect().top - top));
  }, root);
}

H.suite('markdown look: layout, caret, resizing (D3, D4)', ({ test }) => {
  for (const fontSize of [undefined, 10, 24, 36]) test(`Preview and Edit put every block at the same height, font size ${fontSize ?? 'not set'}`, async (h) => {
    await h.use(mdHost('look.md', DOC.replace('1. first', '* [ ] task\n* [x] done\n\n1. first'), { preview: fontSize ? { fontSize } : {} }), {}, async (view) => {
      const preview = await rhythm(view, '.md-article');
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      await view.settle();
      const edit = await rhythm(view, '.ProseMirror');
      if (process.env.FS_PROBE) console.log('rhythm', preview.join(','), '|', edit.join(','));
      assert.equal(preview.length, edit.length);
      preview.forEach((t, i) => assert.ok(Math.abs(t - edit[i]) <= (fontSize === 10 ? 4 : 3) /* the task box does not get smaller */, `block ${i}: preview ${t} vs edit ${edit[i]}`));
    });
  });
});

H.suite('markdown look: the reading column and Full width (0.2.3)', ({ test }) => {
  const width = (view, root) => view.eval((root) => document.querySelector(root).getBoundingClientRect().width, root);
  const LONG = Array.from({ length: 120 }, (_, i) => `Para ${i}${' one two'.repeat(40)}`).join('\n\n') + '\n';
  const topPara = (view, root) =>
    view.eval((root) => {
      const v = document.querySelector(root);
      const y = v.getBoundingClientRect().top + 2;
      return /^Para \d+/.exec([...v.querySelectorAll('.md-page > p')].find((e) => e.getBoundingClientRect().bottom > y).textContent)[0];
    }, root);

  test('a column in the middle; the button gives the text the whole panel in Preview and Edit, keeps the reading place and tells the host', async (h) => {
    const opts = { preview: {} };
    const host = mdHost('wide.md', LONG, opts);
    await h.use(host, { width: 1400, height: 700 }, async (view) => {
      const pressed = () => view.eval(() => document.querySelector('.md-width-btn').getAttribute('aria-pressed'));
      const panel = await view.eval(() => document.querySelector('.md-view').clientWidth);
      const box = await view.eval(() => ((r) => [r.left, r.right])(document.querySelector('.md-article').getBoundingClientRect()));
      assert.equal(box[1] - box[0], 820);
      assert.ok(Math.abs(box[0] - (panel - box[1])) <= 1, `in the middle: ${box}`);
      assert.equal(await pressed(), 'false');
      for (let n = 0; n < 2; n++) {
        await view.eval(() => (document.querySelector('.md-view').scrollTop += document.querySelectorAll('.md-article > p')[60].getBoundingClientRect().top - document.querySelector('.md-view').getBoundingClientRect().top + 10));
        await view.settle();
      }
      await view.page.click('.md-width-btn');
      await view.settle();
      assert.deepEqual([await width(view, '.md-article'), await pressed(), await topPara(view, '.md-view')], [panel, 'true', 'Para 60']);
      assert.deepEqual((await view.posted('setFullWidth')).map((m) => m.on), [true]);
      opts.preview = { fullWidth: true }; // the host keeps it
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      await view.settle();
      assert.deepEqual([await width(view, '.ProseMirror'), await pressed()], [panel, 'true']);
      await view.page.focus('.md-width-btn');
      await view.page.keyboard.press('Space');
      await view.settle();
      assert.deepEqual([await width(view, '.ProseMirror'), await pressed()], [820, 'false']);
      assert.deepEqual((await view.posted('setFullWidth')).map((m) => m.on), [true, false]);
      // another panel turned it on again
      await view.push({ type: 'previewSettings', preview: { fullWidth: true } });
      await view.settle();
      assert.deepEqual([await width(view, '.ProseMirror'), await pressed()], [panel, 'true']);
      assert.equal((await view.posted('setFullWidth')).length, 2, 'following is not a choice');
      assert.deepEqual(host.edits, []);
    });
  });

  test('a panel that is not wider than the column has no Full width button; bigger text has a wider column', async (h) => {
    await h.use(mdHost('wide.md', LONG, { preview: { fontSize: 24 } }), { width: 1400 }, async (view) => {
      assert.equal(await width(view, '.md-article'), 1230);
      const shown = () => view.eval(() => document.querySelector('.md-width-btn').getClientRects().length > 0);
      assert.equal(await shown(), true);
      await view.page.setViewport({ width: 1000, height: 700 });
      await view.settle();
      assert.equal(await shown(), true);
      await view.page.click('.md-toc-btn');
      assert.equal(await shown(), false, 'the open contents panel leaves less room than the column');
      await view.page.click('.md-toc-btn');
      await view.page.setViewport({ width: 800, height: 700 });
      await view.settle();
      assert.equal(await shown(), false);
    });
  });

  test('the Full width button is at the same place in Preview and Edit', async (h) => {
    await h.use(mdHost('wide.md', DOC), { width: 1000 }, async (view) => {
      const left = () => view.eval(() => document.querySelector('.md-width-btn').getBoundingClientRect().left);
      const preview = await left();
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      assert.equal(await left(), preview);
    });
  });

  test('a click into Edit does not move the text; its first line is where the Preview has it', async (h) => {
    await h.use(mdHost('look.md', DOC), {}, async (view) => {
      const tops = (root) => view.eval((root) => ['h1', 'h2', 'p', 'li', 'blockquote', 'pre', 'td'].map((s) => Math.round(document.querySelector(`${root} ${s}`).getBoundingClientRect().top)), root);
      const preview = await tops('.md-article');
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      await view.settle();
      const edit = await tops('.ProseMirror');
      preview.forEach((t, i) => assert.ok(Math.abs(t - edit[i]) <= 1, `${preview} against ${edit}`));
      for (const s of ['h1', 'p', 'td']) {
        await view.page.click(`.ProseMirror ${s}`);
        await view.settle();
        assert.deepEqual(await tops('.ProseMirror'), edit, `after a click in ${s}`);
      }
    });
  });
});

H.suite('markdown look: a mode switch at any place, wide tables, the narrow bar (0.2.3)', ({ test }) => {
  const SECTIONS = Array.from({ length: 12 }, (_, i) => `## Part ${i}

Text ${i} a.${' some more words'.repeat(6 + 5 * (i % 5))}

Text ${i} b.

- item ${i}
- second${' words'.repeat(30)}
- third

\`\`\`js
const a = ${i};
const b = 1;
\`\`\`

| a | b |
| - | - |
| 1 | 2 |
| 3 | 4 |

Text ${i} c.${' and some more'.repeat(20)}
`).join('\n');

  test('the lines break at the same words in Preview and Edit, at any width', async (h) => {
    await h.use(mdHost('wrap.md', SECTIONS), { width: 420, height: 600 }, async (view) => {
      const heights = async (root) => {
        const all = {};
        for (let width = 390; width < 410; width++) {
          await view.page.setViewport({ width, height: 600 });
          await view.settle();
          all[width] = await view.eval((root) => [...document.querySelectorAll(`${root} .md-page > p`)].map((p) => Math.round(p.getBoundingClientRect().height)).join(' '), root);
        }
        return all;
      };
      const preview = await heights('.md-view');
      assert.ok(preview[400].includes(' '), 'paragraphs found');
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      assert.deepEqual(await heights('.md-wysiwyg'), preview);
    });
  });

  for (const width of [420, 900]) {
    test(`${width} px: at 30 scroll places the text stays where it is, to Edit and back`, async (h) => {
      await h.use(mdHost('places.md', SECTIONS), { width, height: 600 }, async (view) => {
        const places = (root) =>
          view.eval((root) => {
            const v = document.querySelector(root).getBoundingClientRect();
            const found = [...document.querySelectorAll(`${root} .md-page > :is(h2, p)`)].map((e) => [e.textContent.slice(0, 12), e.getBoundingClientRect().top - v.top]);
            return Object.fromEntries(found.filter(([, y]) => y > 0 && y < v.height));
          }, root);
        const click = (mode) => view.page.click(`.md-mode-btn[data-mode="${mode}"]`);
        const moved = [];
        for (let i = 0; i < 30; i++) {
          await view.eval((y) => (document.querySelector('.md-view').scrollTop = y), 37 + i * 83);
          await view.settle();
          const was = await places('.md-view');
          if (!Object.keys(was).length) continue; // only a list, code and a table in view (depends on the font)
          for (const [mode, root] of [['wysiwyg', '.md-wysiwyg'], ['preview', '.md-view']]) {
            await click(mode);
            if (mode === 'wysiwyg') await waitEditor(view);
            else await view.page.waitForFunction(() => document.querySelector('.md-view').getClientRects().length > 0);
            await view.settle();
            const now = await places(root);
            const key = Object.keys(was).find((k) => k in now);
            if (!key || Math.abs(now[key] - was[key]) > 4) moved.push(`${37 + i * 83} ${mode}: ${key} ${was[key]} -> ${now[key]}`);
          }
        }
        assert.deepEqual(moved, []);
      });
    }, { timeout: 180000 });

    test(`${width} px: a wide table in Edit scrolls in its own box, the page does not; a selected column keeps the place and all its buttons`, async (h) => {
      const row = (cell) => `| ${Array.from({ length: 7 }, (_, i) => cell(i)).join(' | ')} |\n`;
      const wide = `# Wide\n\ntext\n\n${row((i) => `Col ${i}`)}${row(() => '-')}${row((i) => (i === 6 ? 'x' : `identifier_one_${i}`)).repeat(4)}\ntext\n`;
      await h.use(mdHost('wide.md', wide, { mode: 'wysiwyg' }), { width, height: 700 }, async (view) => {
        await waitEditor(view);
        await view.settle();
        const state = () => view.eval(() => {
          const [page, box] = ['.md-wysiwyg', '.table-wrapper'].map((s) => document.querySelector(s));
          return { page: page.scrollWidth - page.clientWidth, more: box.scrollWidth - box.clientWidth, left: box.scrollLeft };
        });
        const first = await state();
        assert.equal(first.page, 0);
        assert.ok(first.more > 50, 'the table is wider than its box');
        await view.eval(() => (document.querySelector('.table-wrapper').scrollLeft = 9999));
        await view.page.hover('.ProseMirror tr:nth-child(3) td:last-child');
        const handle = '.cell-handle[data-role="col-drag-handle"]';
        await view.page.waitForSelector(`${handle}[data-show="true"]`);
        await view.after(300);
        await view.page.click(handle);
        await view.settle();
        assert.deepEqual(await state(), { ...first, left: first.more });
        const buttons = await view.eval((handle) => [...document.querySelectorAll(`${handle} .button-group button`)].map((b) => {
          const r = b.getBoundingClientRect();
          return [r.width, r.height, b.contains(document.elementFromPoint(r.left + 1, r.top + 9)) && b.contains(document.elementFromPoint(r.right - 1, r.top + 9))];
        }), handle);
        assert.deepEqual(buttons, Array(4).fill([28, 28, true]));
        // a scroll of the table: its handles go
        await view.eval(() => (document.querySelector('.table-wrapper').scrollLeft = 0));
        await view.settle();
        assert.equal(await view.eval(() => document.querySelectorAll('.milkdown-table-block .handle[data-show="true"]').length), 0);
      });
    });
  }

  for (const fonts of ['', 'wide']) test(`a narrow panel${fonts && ', wide letters'}: one row of tools in both modes; "More" has the others`, async (h) => {
    const host = mdHost('narrow.md', DOC);
    await h.use(host, { width: 420, fonts }, async (view) => {
      const bar = () => view.eval(() => document.querySelector('.md-toolbar').getBoundingClientRect().height);
      const menu = () => view.eval(() => [...document.querySelectorAll('.fv-menu .fv-menu-label')].map((e) => e.textContent));
      const rows = async (mode) => {
        for (const width of [420, 360, 300, 220]) {
          await view.page.setViewport({ width, height: 700 });
          await view.settle();
          assert.equal(await bar(), 48, `${mode} at ${width} px`);
        }
      };
      await rows('preview');
      await view.page.click('.fv-more');
      assert.deepEqual(await menu(), ['Find', 'Zoom out', 'Reset zoom (100%)', 'Zoom in', 'Check links and pictures', 'Save as HTML…', 'Open in VS Code text editor']);
      await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].find((e) => /^Find/.test(e.textContent)).click());
      assert.equal(await view.eval(() => document.activeElement.closest('.md-find') !== null), true, 'find is open and has the focus');
      await view.page.keyboard.press('Escape');
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      await rows('wysiwyg');
      await view.page.click('.fv-more');
      assert.deepEqual(await menu(), ['Insert', 'Tools', 'Find', 'Zoom out', 'Reset zoom (100%)', 'Zoom in', 'Check links and pictures', 'Save as HTML…', 'Open in VS Code text editor']);
      await view.page.keyboard.press('End');
      await view.page.keyboard.press('Enter');
      await view.settle();
      assert.equal((await view.posted('setMode')).at(-1).mode, 'vscode');
    });
  });
});

H.suite('markdown look: names of code blocks and tags (0.2.3)', ({ test }) => {
  test('Edit has one name for all kinds of alerts that it shows as source (here: a line without ">")', async (h) => {
    await h.use(mdHost('alerts.md', '> [!TIP]\na\n\n> [!WARNING]\nb\n', { mode: 'wysiwyg' }), {}, async (view) => {
      await waitEditor(view);
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.fs-raw')].map((e) => e.dataset.lang)), ['Alert', 'Alert']);
    });
  });

  const CODE_DOC = '```js\nlet a;\n```\n\n```\nno name\n```\n\n```Zig\nconst b;\n```\n';
  test('a code block shows the name of its language in Preview and Edit; the name is not text of the page', async (h) => {
    const host = mdHost('names.md', CODE_DOC);
    await h.use(host, {}, async (view) => {
      const names = (root) => view.eval((root) => [...document.querySelectorAll(`${root} pre`)].map((p) => getComputedStyle(p, '::before').content), root);
      const want = ['"JavaScript"', 'none', '"zig"'];
      assert.deepEqual(await names('.md-article'), want);
      assert.equal(await view.eval(() => document.querySelector('.md-article').innerText.includes('JavaScript')), false);
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      await view.settle();
      assert.deepEqual(await names('.ProseMirror'), want);
      assert.deepEqual(host.edits, []);
    });
  });

  test('a list in the front matter shows as tags in one row', async (h) => {
    await h.use(mdHost('tags.md', '---\ntitle: T\ntags: [one, two, three]\n---\n\ntext\n'), {}, async (view) => {
      const tags = await view.eval(() => [...document.querySelectorAll('.front-matter li')].map((li) => [li.textContent, li.getBoundingClientRect().top, getComputedStyle(li).backgroundColor !== 'rgba(0, 0, 0, 0)']));
      assert.deepEqual(tags.map((t) => t[0]), ['one', 'two', 'three']);
      assert.ok(tags.every((t) => t[1] === tags[0][1] && t[2]), JSON.stringify(tags));
    });
  });
});
