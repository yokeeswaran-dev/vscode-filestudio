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
          for (const p of [...PROPS, 'bg']) if (preview[k][p] !== edit[k][p]) diffs.push(`${k}.${p}: preview ${preview[k][p]} | edit ${edit[k][p]}`);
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
    const kids = [...document.querySelector(root).children].filter((e) => e.getClientRects().length && !/^(STYLE|SCRIPT)$/.test(e.tagName) && !e.classList.contains('ProseMirror-widget'));
    const top = kids[0].getBoundingClientRect().top;
    return kids.map((e) => Math.round(e.getBoundingClientRect().top - top));
  }, root);
}

H.suite('markdown look: layout, caret, resizing (D3, D4)', ({ test }) => {
  test('Preview and Edit put every block at the same height', async (h) => {
    await h.use(mdHost('look.md', DOC), {}, async (view) => {
      const preview = await rhythm(view, '.md-article');
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      await view.settle();
      const edit = await rhythm(view, '.ProseMirror');
      if (process.env.FS_PROBE) console.log('rhythm', preview.join(','), '|', edit.join(','));
      assert.equal(preview.length, edit.length);
      preview.forEach((t, i) => assert.ok(Math.abs(t - edit[i]) <= 3, `block ${i}: preview ${t} vs edit ${edit[i]}`));
    });
  });
});
