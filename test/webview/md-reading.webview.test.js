// Markdown Preview, easier to read (0.2.2, SPEC-0.2.2-md-preview-plus): L1 diagram labels, L2 the font settings of VS Code's
// preview, L3 space and an edge around code and tables, L4 right-to-left text, L5 the box of a done task in high contrast.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const THEMES = ['light', 'dark', 'hc', 'hcl'];
const toEdit = async (view) => {
  await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
  await view.page.waitForFunction(() => document.querySelector('.md-wysiwyg:not([hidden]) .milkdown .ProseMirror'), { timeout: 20000, polling: 50 });
  await view.settle();
};

// ===== L1 =====

const LABELS = 'flowchart LR\n  A[Page gypq] -->|gyp edge| B{gypq<br/>two lines}\n';
/** Page code: every label of the diagram: padding and how far the text goes past its box (0 = complete). */
const labels = (view, root) =>
  view.eval((root) => {
    const zoom = (f) => f.getBoundingClientRect().height / f.height.baseVal.value; // the full-screen view scales the diagram
    return [...document.querySelectorAll(`${root} foreignObject p`)].map((p) => {
      const f = p.closest('foreignObject');
      const [a, b] = [p.getBoundingClientRect(), f.getBoundingClientRect()];
      return { text: p.textContent, padding: getComputedStyle(p).padding, over: Math.round(Math.max(b.top - a.top, a.bottom - b.bottom) / zoom(f)) };
    });
  }, root);
const complete = (list, where) => {
  assert.ok(list.length >= 3, `${where}: ${list.length} labels`);
  for (const l of list) assert.ok(l.padding === '0px' && l.over <= 1, `${where}: ${JSON.stringify(l)}`);
};
const drawn = (view, root) => view.page.waitForFunction((r) => document.querySelector(`${r} foreignObject p`), { timeout: 30000, polling: 50 }, root);

H.suite('markdown: diagram labels are complete (L1)', ({ test }) => {
  for (const preview of [{}, { lineHeight: 2 }]) {
    test(`Preview and full screen, ${JSON.stringify(preview)}`, async (h) => {
      await h.use(mdHost('labels.md', `A paragraph.\n\n\`\`\`mermaid\n${LABELS}\`\`\`\n`, { preview }), {}, async (view) => {
        await drawn(view, '.md-article');
        complete(await labels(view, '.md-article'), 'Preview');
        assert.equal(await view.eval(() => getComputedStyle(document.querySelector('.md-article > p')).paddingTop), '0px', 'the text does not change');
        await view.eval(() => document.querySelector('.md-diagram-btn[data-act="full"]').click());
        await drawn(view, '.md-diagram-full');
        complete(await labels(view, '.md-diagram-full'), 'full screen');
      });
    });
  }

  test('the tab of a diagram', async (h) => {
    const host = mdHost('labels.md', '');
    const base = host.receive.bind(host);
    host.receive = async (msg) => (msg.type === 'ready' ? [{ type: 'diagram', fileName: 'labels.md', index: 1, source: LABELS }] : base(msg));
    await h.use(host, {}, async (view) => {
      await drawn(view, '.md-diagram-stage');
      complete(await labels(view, '.md-diagram-stage'), 'tab');
    });
  });
});

// ===== L2 =====

const font = (view, selector) =>
  view.eval((s) => {
    const c = getComputedStyle([...document.querySelectorAll(s)].find((e) => e.getClientRects().length));
    return `${c.fontSize} ${c.fontFamily}`;
  }, selector);

H.suite('markdown: font settings of the preview (L2)', ({ test }) => {
  test('size and family in Preview and Edit; code, toolbar and contents keep theirs; an update without them brings the normal look back', async (h) => {
    const opts = { preview: { fontSize: 20, fontFamily: 'Georgia, serif' } };
    const host = mdHost('font.md', '# A\n\ntext with `code`\n\n- item\n\n```js\nlet a;\n```\n', opts);
    await h.use(host, {}, async (view) => {
      await view.eval(() => document.querySelector('.md-toc-btn').click());
      const chrome = async () => [await font(view, '.md-toolbar'), await font(view, '.md-mode-btn'), await font(view, '.md-toc')];
      const own = await chrome();
      assert.equal(await font(view, '.md-article > p'), '20px Georgia, serif');
      assert.match(await font(view, '.md-article li'), /^20px Georgia/);
      const code = await font(view, '.md-article pre');
      assert.doesNotMatch(code, /Georgia/);
      assert.doesNotMatch(await font(view, '.md-article p code'), /Georgia/);
      await toEdit(view);
      assert.equal(await font(view, '.ProseMirror > p'), '20px Georgia, serif');
      assert.equal(await font(view, '.ProseMirror pre'), code);
      opts.preview = {};
      await view.page.click('.md-mode-btn[data-mode="preview"]');
      await view.settle();
      assert.match(await font(view, '.md-article > p'), /^16px (?!Georgia)/);
      assert.deepEqual(await chrome(), own);
      assert.deepEqual(host.edits, []);
    });
  });

  test('a font change keeps the reading place, also in a large file', async (h) => {
    const text = (n, words) => Array.from({ length: n }, (_, i) => `Para ${i} ${words}`).join('\n\n') + '\n';
    for (const [doc, para] of [[text(150, 'one two '.repeat(30)), 90], [text(1500, 'some words '.repeat(25)), 900]]) {
      const opts = { preview: {} };
      const host = mdHost('place.md', doc, opts);
      await h.use(host, { height: 600 }, async (view) => {
        await view.page.waitForFunction((n) => document.querySelectorAll('.md-article > p').length === n, {}, para === 900 ? 1500 : 150); // the rest of a large file is built in idle steps
        await view.settle();
        const top = () =>
          view.eval(() => {
            const v = document.querySelector('.md-view').getBoundingClientRect().top;
            return /^Para \d+/.exec([...document.querySelectorAll('.md-article > p')].find((e) => e.getBoundingClientRect().bottom > v + 2).textContent)[0];
          });
        for (let n = 0; n < 4; n++) {
          await view.eval((i) => {
            const v = document.querySelector('.md-view');
            v.scrollTop += document.querySelectorAll('.md-article > p')[i].getBoundingClientRect().top - v.getBoundingClientRect().top + 10;
          }, para);
          await view.settle();
        }
        for (const preview of [{ fontSize: 24 }, { fontSize: 24, fontFamily: 'Courier New' }, {}]) {
          opts.preview = preview;
          await view.push(host.update());
          await view.after(para === 900 ? 1200 : 100);
          await view.settle();
          assert.equal(await top(), `Para ${para}`, JSON.stringify(preview));
        }
      });
    }
  });

  test('every text of the article follows the size; the normal look keeps its sizes', async (h) => {
    const doc = '---\na: 1\n---\n\ntext <kbd>K</kbd>\n\n# head <kbd>H</kbd>\n\n- [ ] task\n\n> [!NOTE]\n> alert\n\nnote[^1]\n\n[^1]: The note.\n';
    for (const fontSize of [undefined, 10, 20, 28]) {
      await h.use(mdHost('all.md', doc, { preview: fontSize ? { fontSize } : {} }), {}, async (view) => {
        const got = await view.eval(() => {
          const px = (s, p = 'fontSize', pseudo) => Math.round(parseFloat(getComputedStyle(document.querySelector(`.md-article ${s}`), pseudo)[p]) * 100) / 100;
          return {
            note: px('.footnotes p'), front: px('.front-matter td'), kbd: px('p kbd'), kbdLine: px('p kbd', 'lineHeight'), headKbd: px('h1 kbd'),
            box: px('.task-list-item-checkbox', 'width'), icon: px('.markdown-alert-title', 'width', '::before'),
          };
        });
        const size = fontSize ?? 16;
        const scale = size / 16;
        const r = (n) => Math.round(n * 100) / 100;
        const want = { note: 14 * scale, front: 13 * scale, kbd: 12 * scale, kbdLine: 12 * scale, headKbd: 12 * scale, box: Math.max(14, size), icon: Math.max(16, size) }; // boxes and icons do not get too small
        for (const [k, v] of Object.entries(want)) assert.ok(Math.abs(got[k] - r(v)) <= (scale === 1 ? 0.01 : 0.05), `${fontSize}: ${k} ${got[k]}, not ${r(v)}`);
        const task = await marks(view, false, true);
        assert.ok(task.checkbox >= 0 && !task.overlap, JSON.stringify(task));
      });
    }
  });

  test('Edit: numbers, bullets, task boxes and table handles fit the text at every size', async (h) => {
    for (const fontSize of [undefined, 10, 18, 24, 32]) {
      await h.use(mdHost('markers.md', '- bullet\n- two\n\n1. one\n2. two\n\n- [ ] task\n- [x] done\n\n| a | b |\n| - | - |\n| 1 | 2 |\n', { preview: fontSize ? { fontSize } : {} }), {}, async (view) => {
        await toEdit(view);
        const rows = await view.eval(() => {
          const middle = (r) => (r.top + r.bottom) / 2;
          const textOf = (el) => {
            const range = document.createRange();
            range.selectNodeContents(el);
            return range.getBoundingClientRect();
          };
          return [...document.querySelectorAll('.milkdown-list-item-block')].map((b) => {
            const label = b.querySelector('.label');
            const p = b.querySelector('.children p');
            return { off: middle((label.querySelector('svg') || { getBoundingClientRect: () => textOf(label) }).getBoundingClientRect()) - middle(textOf(p)), height: b.getBoundingClientRect().height, icon: label.querySelector('svg')?.getBoundingClientRect().width };
          });
        });
        assert.equal(rows.length, 6);
        for (const row of rows) {
          if (process.env.FS_PROBE) console.log(fontSize, row.off);
          assert.ok(Math.abs(row.off) <= 3, `${fontSize}: marker ${row.off} px from its text`);
          if (!fontSize) assert.ok(Math.abs(row.height - 31.2) < 0.05, `row ${row.height}`);
        }
        const icons = rows.flatMap((row) => row.icon ?? []);
        assert.equal(icons.length, 4);
        const size = fontSize ?? 16;
        icons.forEach((icon, i) => assert.ok(Math.abs(icon - (i < 2 ? size * 0.375 : Math.max(14, size))) <= 0.1, `${fontSize}: bullet or task box ${icon} px`));
        await view.page.click('.ProseMirror td');
        await view.settle();
        const handles = await view.eval(() =>
          [...document.querySelectorAll('.cell-handle')].map((c) => {
            const [a, b] = [c.getBoundingClientRect(), [...c.querySelectorAll('svg')].find((s) => !s.closest('.button-group')).getBoundingClientRect()];
            return (b.top + b.bottom) / 2 - (a.top + a.bottom) / 2;
          }));
        assert.equal(handles.length, 2);
        for (const off of handles) assert.ok(Math.abs(off) <= 3, `${fontSize}: handle icon ${off} px from the middle`);
      });
    }
  });

  test('three-digit list numbers have room, in Preview (a large file cuts what is outside the list) and Edit', async (h) => {
    const list = Array.from({ length: 120 }, (_, i) => `${i + 1}. item`).join('\n') + '\n';
    for (const fontSize of [undefined, 20, 28]) {
      await h.use(mdHost('numbers.md', list, { preview: fontSize ? { fontSize } : {} }), {}, async (view) => {
        const preview = await view.eval(() => {
          const li = document.querySelectorAll('.md-article li')[99];
          const probe = document.createElement('span');
          probe.textContent = '100. '; // a mark ends with a space
          probe.style.cssText = 'position:absolute;white-space:pre';
          li.append(probe);
          const width = probe.getBoundingClientRect().width;
          probe.remove();
          return { width, indent: li.getBoundingClientRect().left - li.parentElement.getBoundingClientRect().left };
        });
        if (!fontSize && process.env.FS_TEST_FONTS !== 'wide') assert.equal(preview.indent, 36);
        assert.ok(preview.indent >= preview.width, `${fontSize}: ${JSON.stringify(preview)}`);
        await toEdit(view);
        const edit = await view.eval(() => {
          const b = document.querySelectorAll('.milkdown-list-item-block')[99];
          const range = document.createRange();
          range.selectNodeContents(b.querySelector('.label'));
          const text = b.querySelector('.children p').getBoundingClientRect().left;
          return { indent: text - b.closest('ol').getBoundingClientRect().left, room: text - range.getBoundingClientRect().right };
        });
        assert.ok(Math.abs(edit.indent - preview.indent) < 0.1, `${fontSize}: Edit ${edit.indent}, Preview ${preview.indent}`);
        assert.ok(edit.room >= 0, `${fontSize}: the number is on its text (${edit.room})`);
      });
    }
  });

  for (const [name, count, push] of [
    ['its own message', 150, (host, preview) => ({ type: 'previewSettings', preview })],
    ['an update', 150, (host) => host.update()],
    ['a heavy file', 1700, (host, preview) => ({ type: 'previewSettings', preview })],
  ]) {
    test(`a font change in Edit keeps the reading place and the caret in view (${name})`, async (h) => {
      const doc = Array.from({ length: count }, (_, i) => `Para ${i}${' one two'.repeat(30)}`).join('\n\n') + '\n';
      const opts = { preview: {}, limits: { wysiwyg: true, weight: count } };
      const host = mdHost('editplace.md', doc, opts);
      await h.use(host, { height: 600 }, async (view) => {
        await toEdit(view);
        const at = (i) => view.eval((i) => {
          const v = document.querySelector('.md-wysiwyg');
          v.scrollTop += document.querySelectorAll('.ProseMirror > p')[i].getBoundingClientRect().top - v.getBoundingClientRect().top + 10;
        }, i);
        const state = () => view.eval(() => {
          const v = document.querySelector('.md-wysiwyg').getBoundingClientRect();
          const top = [...document.querySelectorAll('.ProseMirror > p')].find((e) => e.getBoundingClientRect().bottom > v.top + 2);
          const c = getSelection().getRangeAt(0).getBoundingClientRect();
          return { top: /^\w*Para \d+/.exec(top.textContent)[0].replace(/^\w*Para/, 'Para'), caret: c.top >= v.top - 1 && c.bottom <= v.bottom + 1, size: getComputedStyle(top).fontSize };
        });
        const click = () => view.eval(() => {
          const v = document.querySelector('.md-wysiwyg').getBoundingClientRect();
          const p = [...document.querySelectorAll('.ProseMirror > p')].find((e) => e.getBoundingClientRect().top > v.top + 20);
          const r = p.getBoundingClientRect();
          return [r.left + 60, r.top + 12];
        }).then(([x, y]) => view.page.mouse.click(x, y));
        // Chrome's own scroll anchoring often hides a lost place, but not always: without it the test is the same at each run.
        await view.eval(() => (document.querySelector('.md-wysiwyg').style.overflowAnchor = 'none'));
        // The first click into the editor can scroll: click first, then go to the place and click there.
        await click();
        for (let n = 0; n < 4; n++) {
          await at(90);
          await view.settle();
        }
        await click();
        await view.settle();
        assert.deepEqual(await state(), { top: 'Para 90', caret: true, size: '16px' });
        for (const preview of [{ fontSize: 24 }, { fontSize: 24, fontFamily: 'Courier New' }, {}]) {
          opts.preview = preview;
          await view.push(push(host, preview));
          await view.after(300);
          await view.settle();
          assert.deepEqual(await state(), { top: 'Para 90', caret: true, size: `${preview.fontSize ?? 16}px` }, JSON.stringify(preview));
        }
        // Typing whose update brings a new font (the message did not come before it).
        opts.preview = { fontSize: 24 };
        await view.page.keyboard.type('XY');
        await view.after(1500);
        await view.settle();
        assert.deepEqual(await state(), { top: 'Para 90', caret: true, size: '24px' }, 'after typing');
        assert.equal(host.text.replace('XY', ''), doc);
        assert.equal(host.text.length, doc.length + 2);
      });
    });
  }

  // Short rows, then rows that wrap: the rows of one list, table or quote do not all grow alike.
  const row = (i) => `Row ${i}.${i < 30 ? '' : ' one two'.repeat(40)}`;
  const rows = (line, first = '') => first + Array.from({ length: 60 }, (_, i) => line(row(i))).join('\n') + '\n\n' + 'tail\n\n'.repeat(40);
  const nested = '- outer\n\n' + Array.from({ length: 60 }, (_, i) => `  - [ ] ${row(i)}\n`).join('') + '\n' + 'tail\n\n'.repeat(40);
  const large = 'some words '.repeat(25) + '\n\n';
  for (const [name, doc] of [
    ['a list', rows((r) => `- ${r}`)],
    ['a nested task list', nested],
    ['a table', rows((r) => `| ${r} | x |`, '| a | b |\n| - | - |\n')],
    ['a quote', rows((r) => `> ${r}\n>`).replace('\n>\n\n', '\n\n')],
    ['a list in a large file', rows((r) => `- ${r}`) + large.repeat(1200)],
  ]) {
    for (const mode of ['Preview', 'Edit']) {
      test(`a font change keeps the row at the top of ${name} (${mode})`, async (h) => {
        const opts = { preview: {}, limits: { wysiwyg: true, weight: name.includes('large') ? 1700 : 200 } };
        const host = mdHost('rows.md', doc, opts);
        await h.use(host, { height: 600 }, async (view) => {
          if (mode === 'Edit') await toEdit(view);
          const root = mode === 'Edit' ? '.md-wysiwyg' : '.md-view';
          // The rest of a large file is built (Preview) or drawn (Edit) in idle steps.
          if (name.includes('large')) await view.page.waitForFunction((edit) => (edit ? !document.querySelector('.md-wysiwyg-lite') : document.querySelectorAll('.md-article > p').length >= 1200), { timeout: 60000 }, mode === 'Edit');
          await view.settle();
          await view.eval((root) => (document.querySelector(root).style.overflowAnchor = 'none'), root);
          const top = () => view.eval((root) => {
            const v = document.querySelector(root);
            const y = v.getBoundingClientRect().top;
            const e = [...v.querySelectorAll('li, tr, blockquote > p')].find((e) => /^\W*Row/.test(e.textContent) && e.getBoundingClientRect().bottom > y + 2);
            return `${/Row \d+/.exec(e.textContent)[0]} ${getComputedStyle(e.closest('.md-page')).fontSize}`;
          }, root);
          for (const at of [28, 40]) {
            for (let n = 0; n < 3; n++) {
              await view.eval((root, at) => {
                const v = document.querySelector(root);
                const e = [...v.querySelectorAll('li, tr, blockquote > p')].find((e) => new RegExp(`^\\W*Row ${at}\\.`).test(e.textContent));
                v.scrollTop += e.getBoundingClientRect().top - v.getBoundingClientRect().top + 8;
              }, root, at);
              await view.settle();
            }
            assert.equal(await top(), `Row ${at} 16px`);
            for (const fontSize of [18, 24, undefined]) {
              opts.preview = fontSize ? { fontSize } : {};
              await view.push(mode === 'Edit' ? { type: 'previewSettings', preview: opts.preview } : host.update());
              await view.after(300);
              await view.settle();
              assert.equal(await top(), `Row ${at} ${fontSize ?? 16}px`);
            }
          }
          assert.equal(host.text, doc);
        });
      }, { timeout: 180000 });
    }
  }

  test('the caret at the bottom of the view stays in view when the text gets bigger', async (h) => {
    const doc = Array.from({ length: 150 }, (_, i) => `Para ${i}${' one two'.repeat(30)}`).join('\n\n') + '\n';
    const opts = { preview: {} };
    await h.use(mdHost('caret.md', doc, opts), { height: 600 }, async (view) => {
      await toEdit(view);
      await view.page.mouse.click(300, 560);
      await view.settle();
      const caret = () => view.eval(() => {
        const v = document.querySelector('.md-wysiwyg').getBoundingClientRect();
        const c = getSelection().getRangeAt(0).getBoundingClientRect();
        return c.height > 0 && c.top >= v.top && c.bottom <= v.bottom;
      });
      assert.equal(await caret(), true);
      await view.push({ type: 'previewSettings', preview: { fontSize: 32 } });
      await view.settle();
      assert.equal(await view.eval(() => getComputedStyle(document.querySelector('.ProseMirror > p')).fontSize), '32px');
      assert.equal(await caret(), true);
    });
  });

  test('a family is only a family: it cannot add other CSS', async (h) => {
    const normal = {};
    for (const fontFamily of [undefined, 'x; color: red', 'x} * { color: red', 'url(https://example.com/f)', '</style><b>']) {
      await h.use(mdHost('family.md', 'text\n', { preview: fontFamily ? { fontFamily } : {} }), {}, async (view) => {
        const look = await view.eval(() => ({ color: getComputedStyle(document.querySelector('.md-article > p')).color, bold: document.querySelectorAll('b').length }));
        if (!fontFamily) Object.assign(normal, look);
        assert.deepEqual(look, normal, fontFamily);
      });
    }
  });
});

// ===== L3 =====

const CODE = (s) => '```js\n' + s + '\n```';
const TABLE = '| a | b |\n| - | - |\n| 1 | 2 |';
const BLOCKS = ['Text', CODE('1'), CODE('2'), TABLE, TABLE.replace('1', '3'), CODE('3'), 'Text'].join('\n\n') + '\n';

H.suite('markdown: space around code and tables (L3)', ({ test }) => {
  test('the same space between code blocks and tables in Preview and Edit; opening Edit sends no edit', async (h) => {
    const host = mdHost('blocks.md', BLOCKS);
    await h.use(host, {}, async (view) => {
      const gaps = (root) =>
        view.eval((root) => {
          const kids = [...document.querySelector(root).children].filter((e) => e.getClientRects().length && !e.matches('.ProseMirror-widget, .prosemirror-virtual-cursor')).map((e) => e.getBoundingClientRect());
          return kids.slice(1).map((r, i) => Math.round((r.top - kids[i].bottom) * 10) / 10);
        }, root);
      assert.deepEqual(await gaps('.md-article'), Array(6).fill(20), 'Preview');
      await toEdit(view);
      assert.deepEqual(await gaps('.ProseMirror'), Array(6).fill(20), 'Edit');
      await view.page.click('.md-mode-btn[data-mode="preview"]');
      await view.settle();
      assert.deepEqual(await view.posted('edit'), []);
      assert.equal(host.text, BLOCKS);
    });
  });

  test('two code blocks in a list item or a quote do not touch, in Preview and Edit', async (h) => {
    const nested = `- item\n\n  ${CODE('1').replace(/\n/g, '\n  ')}\n\n  ${CODE('2').replace(/\n/g, '\n  ')}\n\n> ${CODE('3').replace(/\n/g, '\n> ')}\n>\n> ${CODE('4').replace(/\n/g, '\n> ')}\n`;
    const host = mdHost('nested.md', nested);
    await h.use(host, {}, async (view) => {
      const gaps = (root) =>
        view.eval((root) => {
          const r = [...document.querySelectorAll(`${root} pre`)].map((e) => e.getBoundingClientRect());
          return [r[1].top - r[0].bottom, r[3].top - r[2].bottom];
        }, root);
      assert.deepEqual(await gaps('.md-article'), [8, 20], 'Preview');
      await toEdit(view);
      assert.deepEqual(await gaps('.ProseMirror'), [8, 20], 'Edit');
      assert.deepEqual(host.edits, []);
    });
  });

  for (const theme of THEMES) {
    test(`${theme}: a code block and the source of a broken diagram have a visible edge`, async (h) => {
      await h.use(mdHost('edge.md', `---\na: 1\n---\n\n${CODE('1')}\n\n\`\`\`mermaid\nflowchart LR\n  A[[\n\`\`\`\n`), { theme, allowErrors: true }, async (view) => {
        await view.page.waitForSelector('.md-mermaid-error', { timeout: 30000 });
        const look = await view.eval(() => {
          const border = (s) => {
            const c = getComputedStyle(document.querySelector(s));
            return `${c.borderTopWidth} ${c.borderTopColor}`;
          };
          const probe = document.createElement('span');
          probe.style.color = 'var(--vscode-contrastBorder, rgba(0, 0, 0, 0))';
          document.body.append(probe);
          return { code: border('.md-article > .md-code-block > pre'), broken: border('.md-mermaid-error-source'), contrast: getComputedStyle(probe).color };
        });
        assert.equal(look.broken, look.code);
        if (theme.startsWith('hc')) assert.equal(look.code, `1px ${look.contrast}`);
        else assert.match(look.code, /^1px color\(srgb [\d. ]+\)$/); // opaque
      });
    });
  }
});

// ===== L4 =====

const MARKS = `- [ ] task one
- [x] task two

> quote text

> [!NOTE]
> alert text

- item
  - nested

A note[^1].

[^1]: The note.
`;
/** Page code: the marks, measured from the start side of the article (left for LTR, right for RTL). */
const marks = (view, rtl, taskOnly) =>
  view.eval((rtl, taskOnly) => {
    const q = (s) => document.querySelector(`.md-article ${s}`);
    const textOf = (el) => {
      const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
      while (walker.nextNode() && !walker.currentNode.data.trim());
      const range = document.createRange();
      range.selectNodeContents(walker.currentNode);
      return range.getBoundingClientRect();
    };
    const page = q(taskOnly ? 'ul' : 'blockquote').getBoundingClientRect();
    const from = (r) => Math.round((rtl ? page.right - r.right : r.left - page.left) * 10) / 10;
    const box = q('.task-list-item-checkbox').getBoundingClientRect();
    const task = textOf(q('.task-list-item'));
    if (taskOnly) return { checkbox: from(box), overlap: box.left < task.right && task.left < box.right };
    const bar = getComputedStyle(q('blockquote'), '::before');
    const alert = q('.markdown-alert p:not(.markdown-alert-title)');
    return {
      checkbox: from(box),
      overlap: box.left < task.right && task.left < box.right,
      quoteMark: parseFloat(rtl ? bar.right : bar.left),
      quoteText: from(textOf(q('blockquote'))),
      alertText: from(textOf(alert)),
      item: from(textOf(q('ul:not(.contains-task-list) > li'))),
      nested: from(textOf(q('li li'))),
      noteItem: from(q('.footnotes li').getBoundingClientRect()),
    };
  }, rtl, !!taskOnly);
const START = { checkbox: 10, overlap: false, quoteMark: 20, quoteText: 49, alertText: 21, item: 36, nested: 72, noteItem: 24 };

H.suite('markdown: right-to-left text (L4)', ({ test }) => {
  test('left-to-right: every mark is at its place', async (h) => {
    await h.use(mdHost('ltr.md', MARKS), {}, async (view) => {
      assert.deepEqual(await marks(view, false), START);
    });
  });

  test('right-to-left: the same distances from the right side; code stays left-to-right', async (h) => {
    await h.use(mdHost('rtl.md', `<div dir="rtl">\n\n${MARKS}\n${CODE('let a;')}\n\n</div>\n`), {}, async (view) => {
      // The footnotes are at the end of the file, outside the tag: put them into it.
      await view.eval(() => document.querySelector('.md-article [dir]').append(document.querySelector('.footnotes')));
      assert.deepEqual(await marks(view, true), START);
      const code = await view.eval(() => {
        const pre = document.querySelector('.md-article pre');
        const range = document.createRange();
        range.selectNodeContents(pre.querySelector('code'));
        return { direction: getComputedStyle(pre).direction, left: Math.round(range.getBoundingClientRect().left - pre.getBoundingClientRect().left) };
      });
      assert.deepEqual(code, { direction: 'ltr', left: 21 });
    });
  });
});

// ===== L5 =====

H.suite('markdown: task boxes in high contrast (L5)', ({ test }) => {
  const DOC = '- [x] done\n- [ ] open\n';
  test('high contrast dark: a done and an open task have a clear edge; the focus looks different; Space toggles', async (h) => {
    await h.use(mdHost('tasks.md', DOC), { theme: 'hc' }, async (view) => {
      const edge = (n) =>
        view.eval((n) => {
          const c = getComputedStyle(document.querySelectorAll('.task-list-item-checkbox')[n]);
          return { border: `${c.borderTopStyle} ${c.borderTopColor}`, outline: c.outlineStyle === 'none' ? 'none' : `${c.outlineWidth} ${c.outlineColor} ${c.outlineOffset}` };
        }, n);
      const [done, open] = [await edge(0), await edge(1)];
      for (const { border } of [done, open]) {
        const light = /^solid (?:rgb|color)\((?:srgb )?([\d.]+),? ([\d.]+),? ([\d.]+)\)$/.exec(border)?.slice(1).map((v) => (border.includes('srgb') ? v : v / 255) ** 2.2);
        assert.ok(light && (0.2126 * light[0] + 0.7152 * light[1] + 0.0722 * light[2] + 0.05) / 0.05 >= 7, `7:1 on black: ${border}`);
      }
      await view.eval(() => document.querySelector('.md-view').focus());
      await view.page.keyboard.press('Tab');
      const focused = await edge(0);
      assert.equal(focused.border, done.border, 'the box keeps its edge');
      assert.notEqual(focused.outline, done.outline);
      assert.match(focused.outline, /^2px rgb\(243, 133, 24\) 2px$/);
      await view.page.keyboard.press('Space');
      await view.settle();
      assert.equal((await view.posted('toggleTask')).length, 1);
    });
  });

  test('the size and place of the box are the same in the four themes', async (h) => {
    for (const theme of THEMES) {
      await h.use(mdHost('tasks.md', DOC), { theme }, async (view) => {
        const at = await view.eval(() => {
          const list = document.querySelector('.md-article ul').getBoundingClientRect();
          return [...document.querySelectorAll('.task-list-item-checkbox')].map((b) => {
            const r = b.getBoundingClientRect();
            return [r.left - list.left, r.width, r.height];
          });
        });
        assert.deepEqual(at, Array(2).fill([10, 16, 16]), theme);
      });
    }
  });
});
