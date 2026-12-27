// Markdown Preview (0.2.2, SPEC-0.2.2-md-preview-plus, track tools): a link always goes there or says why (T1), the contents
// panel follows the reading place (T2), Back after a jump (T3), where a link goes (T4), a missing image says which file (T5).
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');
const F = require('./fixtures');

const THEMES = ['light', 'dark', 'hc', 'hcl'];
const fill = (n, name = 'Fill') => Array.from({ length: n }, (_, i) => `${name} ${i}.`).join('\n\n');
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const missing = (name) => `This file has no heading or anchor "${name}".`;

async function press(view, combo) {
  const keys = combo.split('+');
  const main = keys.pop();
  for (const k of keys) await view.page.keyboard.down(k);
  await view.page.keyboard.press(main);
  for (const k of keys.reverse()) await view.page.keyboard.up(k);
  await view.settle();
}
const status = (view) => view.eval(() => document.querySelector('.md-status').textContent);
const top = (view) => view.eval(() => document.querySelector('.md-view').scrollTop);
const setTop = async (view, y) => {
  await view.eval((y) => (document.querySelector('.md-view').scrollTop = y), y);
  await view.settle();
};
/** Clicks the link with this text without the mouse (no scrolling of the test's own). */
const follow = async (view, text) => {
  await view.eval((text) => {
    const a = [...document.querySelectorAll('.md-article a')].find((e) => e.textContent.trim() === text);
    a.focus({ preventScroll: true });
    a.click();
  }, text);
  await view.settle();
};
/** Distance of the element to the top of the view (px), and whether it is on the screen. */
const place = (view, selector) =>
  view.eval((selector) => {
    const v = document.querySelector('.md-view').getBoundingClientRect();
    const r = document.querySelector(selector).getBoundingClientRect();
    return { y: Math.round(r.top - v.top), shown: r.height > 0 && r.top >= v.top - 1 && r.bottom <= v.bottom + 1 };
  }, selector);
/** Page code: WCAG contrast of `fg` on `bg`, both over the colour of the page. */
function contrastOf(fg, bg) {
  const ctx = document.createElement('canvas').getContext('2d', { willReadFrequently: true });
  const px = (...layers) => {
    for (const c of layers) {
      ctx.fillStyle = c;
      ctx.fillRect(0, 0, 1, 1);
    }
    return [...ctx.getImageData(0, 0, 1, 1).data].slice(0, 3);
  };
  const page = getComputedStyle(document.documentElement).getPropertyValue('--vscode-editor-background').trim();
  const lum = (rgb) => rgb.map((v) => ((v /= 255) <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)).reduce((s, v, i) => s + v * [0.2126, 0.7152, 0.0722][i], 0);
  const [hi, lo] = [lum(px(page, bg)), lum(px(page, bg, fg))].sort((a, b) => b - a);
  return (hi + 0.05) / (lo + 0.05);
}

// ===== T1 =====

const LINK_DOC = `# Top title

[broken](#no-such-heading) [html](#%3Cb%3Ex%3C%2Fb%3E) [long](#${'y'.repeat(120)}) [inner](#inner-heading) [summary](#in-summary) [up](#top) [hash](#)

${fill(30)}

<details class="outer"><summary><a name="in-summary"></a>Outer</summary>

<details class="nested"><summary>Nested</summary>

## Inner heading

Inner text.

</details>

</details>

${fill(30, 'After')}
`;

H.suite('markdown preview: a link goes there or says why (T1)', ({ test }) => {
  test('a missing name: the page and the focus stay, the status line names it as text', async (h) => {
    await h.use(mdHost('links.md', LINK_DOC), {}, async (view) => {
      await setTop(view, 40);
      await follow(view, 'broken');
      assert.equal(await status(view), missing('no-such-heading'));
      assert.equal(await top(view), 40);
      assert.equal(await view.eval(() => document.activeElement.textContent), 'broken');
      await follow(view, 'html');
      assert.equal(await status(view), missing('<b>x</b>'));
      assert.equal(await view.eval(() => document.querySelector('.md-status').childElementCount), 0);
      await follow(view, 'long');
      assert.equal(await status(view), missing('y'.repeat(80) + '...'));
      assert.deepEqual(view.host.edits, []);
    });
  });

  test('Edit mode: a link to a missing name in a file with many comments that never end answers at once', async (h) => {
    // Many paragraphs: Edit mode itself opens one huge paragraph of comments too slowly for a test.
    const host = mdHost('comments.md', `# Top\n\n${`a ${'<!--'.repeat(100)}\n\n`.repeat(300)}`, { mode: 'wysiwyg' });
    await h.use(host, {}, async (view) => {
      await view.page.waitForFunction(() => document.querySelector('.md-wysiwyg:not([hidden]) .ProseMirror'), { timeout: 20000, polling: 50 });
      await view.eval(() => { window.__t0 = performance.now(); }); // before the message: the handler of the view runs first
      await view.push({ type: 'scrollToFragment', fragment: 'nowhere' });
      const found = await view.page.waitForFunction((text) => document.querySelector('.md-status').textContent === text && performance.now() - window.__t0, {}, missing('nowhere'));
      const ms = await found.jsonValue();
      assert.ok(ms < 1000, `${Math.round(ms)} ms`);
    });
  });

  test('# and #top go to the top without a message; Enter on a link does the same as a click', async (h) => {
    await h.use(mdHost('links.md', LINK_DOC), {}, async (view) => {
      for (const name of ['up', 'hash']) {
        await setTop(view, 300);
        await follow(view, name);
        assert.equal(await top(view), 0);
        assert.equal(await status(view), '');
      }
      await view.eval(() => [...document.querySelectorAll('.md-article a')].find((a) => a.textContent === 'broken').focus());
      await press(view, 'Enter');
      assert.equal(await status(view), missing('no-such-heading'));
    });
  });

  test('a heading in nested closed <details>: a link and a contents entry open them', async (h) => {
    for (const how of ['link', 'toc']) {
      await h.use(mdHost('links.md', LINK_DOC), {}, async (view) => {
        if (how === 'link') await follow(view, 'inner');
        else {
          await view.page.click('.md-toc-btn');
          await view.page.click('.md-toc-row[data-key^="inner-heading@"]');
          await view.settle();
        }
        assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.md-article details')].map((d) => d.open)), [true, true], how);
        assert.ok((await place(view, '.md-article h2')).shown, how);
        assert.equal(await status(view), '');
      });
    }
  });

  test('a target in the summary does not open its own <details>', async (h) => {
    await h.use(mdHost('links.md', LINK_DOC), {}, async (view) => {
      await follow(view, 'summary');
      assert.equal(await view.eval(() => document.querySelector('.outer').open), false);
      assert.ok((await place(view, '.outer > summary')).shown);
      assert.equal(await status(view), '');
    });
  });

  test('a large file: a target in a part that is not built yet is found', async (h) => {
    const big = `[end](#the-end)\n\n${Array.from({ length: 3000 }, (_, i) => `Paragraph ${i} ${'lorem ipsum '.repeat(12)}`).join('\n\n')}\n\n## The end\n\nlast\n`;
    await h.use(mdHost('big.md', big), {}, async (view) => {
      await follow(view, 'end');
      await wait(1200);
      assert.ok((await place(view, '#user-content-the-end')).shown);
      assert.equal(await status(view), '');
    });
  });

  test('a link from another file: a missing name says so in Preview and in Edit; a line link does not', async (h) => {
    await h.use(mdHost('links.md', LINK_DOC + '\n<a id="html-anchor"></a>\n'), {}, async (view) => {
      await view.push({ type: 'scrollToFragment', fragment: 'gone' });
      await view.settle();
      assert.equal(await status(view), missing('gone'));
      await view.reload();
      await view.push({ type: 'scrollToFragment', fragment: 'L60', line: 59 });
      await view.settle();
      assert.equal(await status(view), '');
      assert.ok((await top(view)) > 0);
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForFunction(() => !document.querySelector('.md-wysiwyg').hidden && document.querySelector('.md-status').textContent === '', { timeout: 30000, polling: 100 });
      await view.push({ type: 'scrollToFragment', fragment: 'L3', line: 2 });
      await view.push({ type: 'scrollToFragment', fragment: 'html-anchor' });
      await view.settle();
      assert.equal(await status(view), '');
      await view.push({ type: 'scrollToFragment', fragment: 'gone' });
      await view.settle();
      assert.equal(await status(view), missing('gone'));
    });
  });

  test('a narrow panel shows the message too, without moving the page', async (h) => {
    for (const width of [320, 420, 600]) {
      await h.use(mdHost('links.md', LINK_DOC), { width }, async (view) => {
        const before = await place(view, '.md-article h1');
        await follow(view, 'broken');
        const s = await view.eval(() => {
          const el = document.querySelector('.md-status');
          const r = el.getBoundingClientRect();
          return { cut: el.scrollWidth > el.clientWidth + 1, clip: getComputedStyle(el).clipPath, w: r.width, right: r.right, over: document.documentElement.scrollWidth - innerWidth };
        });
        assert.ok(!s.cut && s.clip === 'none' && s.w > 200 && s.right <= width && s.over <= 0, `${width}: ${JSON.stringify(s)}`);
        assert.deepEqual(await place(view, '.md-article h1'), before);
      });
    }
  });

  test('a Word file shows no message', async (h) => {
    const host = H.docxHost('word.docx', () => F.docx(F.para('Hello')));
    await h.use(host, {}, async (view) => {
      await view.push({ type: 'scrollToFragment', fragment: 'gone' });
      await view.settle();
      assert.equal(await view.eval(() => document.body.textContent.includes('no heading or anchor')), false);
    });
  });
});

// ===== T2 =====

const TOC_DOC = `# Book\n\n${Array.from({ length: 80 }, (_, i) => `## Section ${i}\n\n${fill(3, 'Text')}\n\n### Child ${i}\n\n${fill(3, 'More')}`).join('\n\n')}\n`;
const tocState = (view) =>
  view.eval(() => {
    const toc = document.querySelector('.md-toc');
    const marked = [...toc.querySelectorAll('[aria-current="location"]')];
    const box = toc.getBoundingClientRect();
    const r = marked[0]?.getBoundingClientRect();
    return {
      marked: marked.map((m) => m.textContent),
      selected: [...toc.querySelectorAll('[aria-selected="true"]')].map((m) => m.textContent),
      inside: !!r && r.top >= box.top - 0.5 && r.bottom <= box.top + toc.clientHeight + 0.5,
      top: toc.scrollTop,
      tab: [...toc.querySelectorAll('[tabindex="0"]')].map((m) => m.textContent),
    };
  });
const toHeading = async (view, text) => {
  await view.eval((text) => {
    const el = [...document.querySelectorAll('.md-article h1, .md-article h2, .md-article h3')].find((e) => e.textContent.trim() === text);
    const v = document.querySelector('.md-view');
    v.scrollTop += el.getBoundingClientRect().top - v.getBoundingClientRect().top;
  }, text);
  await view.settle();
};
const openToc = async (view) => {
  await view.page.click('.md-toc-btn');
  await view.page.mouse.move(800, 400);
  await view.settle();
};

H.suite('markdown contents panel follows the reading place (T2)', ({ test }) => {
  test('the marked entry stays in view; the document does not move; a visible entry moves nothing', async (h) => {
    await h.use(mdHost('book.md', TOC_DOC), {}, async (view) => {
      await openToc(view);
      const tab = (await tocState(view)).tab;
      await toHeading(view, 'Section 70');
      const doc = await top(view);
      let s = await tocState(view);
      assert.deepEqual([s.marked, s.selected, s.inside], [['Section 70'], ['Section 70'], true]);
      assert.deepEqual(s.tab, tab, 'the row for Tab is the same');
      await wait(200);
      assert.equal(await top(view), doc);
      await toHeading(view, 'Child 70');
      const after = await tocState(view);
      assert.deepEqual([after.marked, after.top], [['Child 70'], s.top], 'the next entry was visible: the panel stays');
      // Closed and opened again: the entry is in view, and so is the focused row.
      await view.page.click('.md-toc-btn');
      await view.page.click('.md-toc-btn');
      await view.settle();
      s = await tocState(view);
      assert.deepEqual([s.marked, s.inside], [['Child 70'], true]);
      assert.equal(await view.eval(() => document.activeElement.textContent), 'Child 70');
    });
  });

  test('the panel does not move while the pointer is over it or the keyboard focus is in it; then it follows again', async (h) => {
    await h.use(mdHost('book.md', TOC_DOC), {}, async (view) => {
      // The focus counts only in the window that has the keyboard (another program may take it during the test).
      const cdp = await view.page.createCDPSession();
      await cdp.send('Emulation.setFocusEmulationEnabled', { enabled: true });
      await openToc(view);
      await view.page.mouse.move(100, 300);
      await toHeading(view, 'Section 50');
      let s = await tocState(view);
      assert.deepEqual([s.marked, s.top], [['Section 50'], 0], 'pointer');
      await view.page.mouse.move(800, 400);
      await toHeading(view, 'Section 51');
      s = await tocState(view);
      assert.ok(s.inside && s.top > 0);
      await view.page.keyboard.press('Tab');
      await view.eval(() => document.querySelector('.md-toc-row[tabindex="0"]').focus({ preventScroll: true }));
      const before = (await tocState(view)).top;
      await toHeading(view, 'Section 5');
      s = await tocState(view);
      assert.deepEqual([s.marked, s.top], [['Section 5'], before], 'focus');
    });
  });

  test('after a mouse click on an entry the panel goes on following', async (h) => {
    await h.use(mdHost('book.md', TOC_DOC), {}, async (view) => {
      await openToc(view);
      await view.page.click('.md-toc-row[data-key^="section-3@"]');
      await view.page.mouse.move(800, 400);
      await toHeading(view, 'Section 60');
      assert.ok((await tocState(view)).inside);
    });
  });

  test('a collapsed parent has the mark; expanded, the child has it; an update keeps the entry in view', async (h) => {
    const host = mdHost('book.md', TOC_DOC);
    await h.use(host, {}, async (view) => {
      await openToc(view);
      await toHeading(view, 'Child 40');
      await view.page.click('.md-toc-row[data-key^="section-40@"] .md-toc-toggle');
      let s = await tocState(view);
      assert.deepEqual([s.marked, s.selected], [['Section 40'], ['Section 40']]);
      await view.page.click('.md-toc-row[data-key^="section-40@"] .md-toc-toggle');
      s = await tocState(view);
      assert.deepEqual([s.marked, s.selected], [['Child 40'], ['Child 40']]);
      await view.page.mouse.move(800, 400);
      host.text = host.text.replace('Text 0.', 'Text zero.');
      host.version++;
      await view.push(host.update());
      await view.settle();
      s = await tocState(view);
      assert.deepEqual([s.marked, s.inside], [['Child 40'], true]);
    });
  });

  test('Edit mode follows too', async (h) => {
    await h.use(mdHost('book.md', TOC_DOC), {}, async (view) => {
      await openToc(view);
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForFunction(() => !document.querySelector('.md-wysiwyg').hidden, { timeout: 60000, polling: 100 });
      await view.page.mouse.move(800, 400);
      await view.eval(() => {
        const w = document.querySelector('.md-wysiwyg');
        w.scrollTop = w.scrollHeight * 0.7;
      });
      await wait(400);
      const s = await tocState(view);
      assert.ok(s.inside && s.top > 0, JSON.stringify(s));
      assert.equal(s.marked.length, 1);
    });
  });

  for (const theme of THEMES) {
    test(`${theme}: the marked entry is easy to see and to read`, async (h) => {
      // The value of VS Code's own themes (themes.json has not this one).
      const bg = { light: '#e4e6f1', dark: '#37373d', hcl: 'rgba(15, 74, 133, 0.1)' }[theme];
      await h.use(mdHost('book.md', TOC_DOC), { theme }, async (view) => {
        if (bg) await view.eval((bg) => document.documentElement.style.setProperty('--vscode-list-inactiveSelectionBackground', bg), bg);
        await openToc(view);
        const s = await view.eval((source) => {
          const f = new Function(`return (${source})`)();
          const c = getComputedStyle(document.querySelector('.md-toc-row[aria-current]'));
          return { ratio: f(c.color, c.backgroundColor), bg: c.backgroundColor, line: c.textDecorationLine };
        }, contrastOf.toString());
        assert.ok(s.ratio >= 4.5, JSON.stringify(s));
        if (bg) assert.notEqual(s.bg, 'rgba(0, 0, 0, 0)');
        if (theme.startsWith('hc')) assert.equal(s.line, 'underline');
      });
    });
  }
});

// ===== T3 =====

const JUMP_DOC = `# Start

${fill(20, 'Intro')}

Links [one](#part-one), [two](#part-two), [here](#here), a note[^n].

<a name="here"></a>

${fill(30, 'A')}

## Part one

[on](#part-two)

${fill(30, 'B')}

## Part two

${fill(60, 'C')}

[^n]: The note.
`;
const backBtn = (view) => view.eval(() => !!document.querySelector('.md-back-btn') && document.querySelector('.md-back-btn').getClientRects().length > 0);
const near = (a, b, what) => assert.ok(Math.abs(a - b) <= 2, `${what}: ${a} / ${b}`);
/** Page code: a listener of the page's own, like VS Code's: which Alt+arrow keys arrive there. */
const watchKeys = (view) => view.eval(() => {
  window.__keys = [];
  window.addEventListener('keydown', (e) => e.altKey && e.key !== 'Alt' && window.__keys.push(e.key + (e.defaultPrevented ? '!' : '')));
});

H.suite('markdown preview: Back after a jump (T3)', ({ test }) => {
  test('Back goes to the same block; two jumps, two Backs; Forward with the key; a new jump clears Forward', async (h) => {
    await h.use(mdHost('jump.md', JUMP_DOC), { height: 500 }, async (view) => {
      assert.equal(await backBtn(view), false, 'no button before a jump');
      await setTop(view, 420);
      await follow(view, 'one');
      const one = await top(view);
      assert.ok(one > 600);
      const btn = await view.eval(() => {
        const b = document.querySelector('.md-back-btn');
        return { name: b.getAttribute('aria-label'), title: b.title, next: b.nextElementSibling.className.includes('md-find-btn') };
      });
      assert.deepEqual(btn, { name: 'Back', title: 'Back to where you were (Alt+Left)', next: true });
      await follow(view, 'on');
      const two = await top(view);
      assert.ok(two > one);
      await view.page.click('.md-back-btn');
      await view.settle();
      near(await top(view), one, 'first Back');
      assert.equal(await status(view), 'Went back.');
      assert.equal(await view.eval(() => document.activeElement.textContent), 'on', 'the focus is on the link that was used');
      await press(view, 'Alt+ArrowLeft');
      near(await top(view), 420, 'second Back');
      assert.equal(await backBtn(view), false);
      await press(view, 'Alt+ArrowRight');
      near(await top(view), one, 'Forward');
      await press(view, 'Alt+ArrowRight');
      near(await top(view), two, 'Forward 2');
      await press(view, 'Alt+ArrowLeft');
      await press(view, 'Alt+ArrowLeft');
      await follow(view, 'one');
      const now = await top(view);
      await press(view, 'Alt+ArrowRight');
      assert.equal(await top(view), now, 'the new jump cleared Forward');
      assert.deepEqual(view.host.edits, []);
    });
  });

  test('Back after text was added above and the block of the place was drawn again: the same place', async (h) => {
    const rows = Array.from({ length: 80 }, (_, r) => `| row ${r}${r === 45 ? ' [go](#end)' : ''} | x |`).join('\n');
    const doc = `# Start\n\n${fill(10)}\n\n| a | b |\n| --- | --- |\n${rows}\n\n${Array.from({ length: 20 }, (_, i) => `## Part ${i}\n\n${fill(4)}`).join('\n\n')}\n\n## End\n\n${fill(30)}\n`;
    const host = mdHost('jump.md', doc);
    await h.use(host, { height: 500 }, async (view) => {
      const rowTop = () => view.eval(() => [...document.querySelectorAll('.md-article tr')].find((r) => r.textContent.includes('row 40')).getBoundingClientRect().top - document.querySelector('.md-view').getBoundingClientRect().top);
      await view.eval(() => [...document.querySelectorAll('.md-article tr')].find((r) => r.textContent.includes('row 40')).scrollIntoView());
      await wait(200);
      const was = await rowTop();
      await follow(view, 'go');
      const change = async (next) => {
        host.text = next;
        host.version++;
        await view.push(host.update());
        await wait(400);
      };
      await change(`${fill(40, 'New')}\n\n${host.text}`);
      await change(host.text.replace('| row 3 |', '| row 3! |'));
      await press(view, 'Alt+ArrowLeft');
      await wait(300);
      near(await rowTop(), was, 'row 40');
    });
  });

  test('a footnote, its back link, a contents entry and a link of another file are jumps; a jump that moves nothing, find and scrolling are not', async (h) => {
    await h.use(mdHost('jump.md', JUMP_DOC), { height: 500 }, async (view) => {
      await follow(view, 'here');
      const at = await top(view);
      await follow(view, 'here');
      await press(view, 'Alt+ArrowLeft');
      assert.equal(await top(view), 0, 'the second click stored nothing');
      assert.equal(await backBtn(view), false);
      await setTop(view, at - 100);
      await view.eval(() => document.querySelector('.footnote-ref a').click());
      await view.settle();
      const note = await top(view);
      await view.eval(() => document.querySelector('.footnote-backref').click());
      await view.settle();
      await press(view, 'Alt+ArrowLeft');
      near(await top(view), note, 'back to the note');
      await press(view, 'Alt+ArrowLeft');
      near(await top(view), at - 100, 'back to the text');
      await view.push({ type: 'scrollToFragment', fragment: 'part-two' });
      await view.settle();
      await press(view, 'Alt+ArrowLeft');
      near(await top(view), at - 100, 'link of another file');
      await view.push({ type: 'scrollToFragment', fragment: 'L90', line: 89 });
      await view.settle();
      assert.equal(await backBtn(view), true, 'line link');
      await press(view, 'Alt+ArrowLeft');
      await view.page.click('.md-toc-btn');
      await view.page.click('.md-toc-row[data-key^="part-two@"]');
      await view.settle();
      await view.page.click('.md-back-btn');
      await view.settle();
      near(await top(view), at - 100, 'contents entry');
      await press(view, 'Control+KeyF');
      await view.page.keyboard.type('C 50');
      await wait(300);
      assert.equal(await backBtn(view), false, 'find');
    });
  });

  test('the link that opened the file stores no place (Back is for places the reader saw)', async (h) => {
    await h.use(mdHost('jump.md', JUMP_DOC), { height: 500 }, async (view) => {
      await view.push({ type: 'scrollToFragment', fragment: 'part-two', opened: true });
      await view.settle();
      assert.ok((await top(view)) > 0);
      assert.equal(await backBtn(view), false);
    });
  });

  test('without a place, in the find field, in Edit and in a full-screen diagram the key is not taken', async (h) => {
    await h.use(mdHost('jump.md', JUMP_DOC + '\n```mermaid\nflowchart LR\n  A --> B\n```\n'), { height: 500 }, async (view) => {
      await watchKeys(view);
      const keys = () => view.eval(() => window.__keys.splice(0));
      await press(view, 'Alt+ArrowLeft');
      await press(view, 'Alt+ArrowRight');
      assert.deepEqual(await keys(), ['ArrowLeft', 'ArrowRight']);
      await follow(view, 'one');
      const one = await top(view);
      await press(view, 'Control+KeyF');
      await press(view, 'Alt+ArrowLeft');
      assert.deepEqual([await keys(), await top(view)], [['ArrowLeft'], one], 'find field');
      await press(view, 'Escape');
      await press(view, 'Alt+ArrowLeft');
      assert.deepEqual(await keys(), [], 'our key does not arrive');
      await follow(view, 'one');
      await view.eval(() => document.querySelector('.md-article .mermaid').scrollIntoView());
      await view.page.waitForFunction(() => document.querySelector('.md-article .mermaid .md-diagram-tools'), { timeout: 30000, polling: 100 });
      await view.eval(() => document.querySelector('.md-diagram-btn[data-act="full"]').click());
      await press(view, 'Alt+ArrowLeft');
      assert.deepEqual(await keys(), ['ArrowLeft'], 'full screen');
      await press(view, 'Escape');
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForFunction(() => !document.querySelector('.md-wysiwyg').hidden, { timeout: 60000, polling: 100 });
      await press(view, 'Alt+ArrowLeft');
      assert.deepEqual([await keys(), await backBtn(view)], [['ArrowLeft'], false], 'Edit');
      await view.page.click('.md-mode-btn[data-mode="preview"]');
      await view.settle();
      assert.equal(await backBtn(view), true, 'the list is kept');
    });
  });

  test('at most 20 places; the oldest goes', async (h) => {
    await h.use(mdHost('jump.md', JUMP_DOC), { height: 500 }, async (view) => {
      for (let i = 0; i < 21; i++) {
        await setTop(view, 10 + i * 10);
        await follow(view, 'two');
      }
      let backs = 0;
      while ((await backBtn(view)) && backs < 30) {
        await view.page.click('.md-back-btn');
        backs++;
      }
      await view.settle();
      assert.equal(backs, 20);
      near(await top(view), 20, 'the first place (10) was dropped');
    });
  });

  test('after an update Back goes to the block of the line; to the end when the file is shorter', async (h) => {
    const host = mdHost('jump.md', JUMP_DOC);
    await h.use(host, { height: 500 }, async (view) => {
      const textAtTop = () => view.eval(() => {
        const v = document.querySelector('.md-view').getBoundingClientRect();
        return [...document.querySelectorAll('.md-article > *')].find((e) => e.getBoundingClientRect().bottom > v.top + 1).textContent;
      });
      const update = async (text) => {
        host.text = text;
        host.version++;
        await view.push(host.update());
        await view.settle();
      };
      await view.eval(() => {
        const v = document.querySelector('.md-view');
        v.scrollTop += [...document.querySelectorAll('.md-article p')].find((e) => e.textContent === 'B 9.').getBoundingClientRect().top - v.getBoundingClientRect().top;
      });
      assert.equal(await textAtTop(), 'B 9.');
      await view.push({ type: 'scrollToFragment', fragment: 'start' });
      await view.settle();
      await update(JUMP_DOC.replace('B 9.', 'B nine.').replace('Intro 3.', 'Intro three.'));
      await press(view, 'Alt+ArrowLeft');
      assert.equal(await textAtTop(), 'B nine.');
      await view.push({ type: 'scrollToFragment', fragment: 'start' });
      await view.settle();
      await update(`# Start\n\n${fill(30, 'Short')}\n`);
      await press(view, 'Alt+ArrowLeft');
      const s = await view.eval(() => {
        const v = document.querySelector('.md-view');
        return v.scrollHeight - v.clientHeight - v.scrollTop;
      });
      assert.ok(s <= 1, `at the end (${s} px left)`);
    });
  });

  test('a large file: to its end and back; 320 px: the button adds no overflow', async (h) => {
    const big = `# Big\n\n${Array.from({ length: 3000 }, (_, i) => `Paragraph ${i} ${'lorem ipsum '.repeat(12)}`).join('\n\n')}\n\n## The end\n\n${fill(20)}\n`;
    await h.use(mdHost('big.md', big), {}, async (view) => {
      await setTop(view, 1500);
      const at = await view.eval(() => {
        const v = document.querySelector('.md-view').getBoundingClientRect();
        const el = [...document.querySelectorAll('.md-article > p')].find((e) => e.getBoundingClientRect().top >= v.top);
        return { text: el.textContent, y: el.getBoundingClientRect().top - v.top };
      });
      await view.push({ type: 'scrollToFragment', fragment: 'the-end' });
      await wait(1200);
      await press(view, 'Alt+ArrowLeft');
      await wait(300);
      const y = await view.eval((text) => [...document.querySelectorAll('.md-article > p')].find((e) => e.textContent === text).getBoundingClientRect().top - document.querySelector('.md-view').getBoundingClientRect().top, at.text);
      near(y, at.y, 'the same paragraph');
    });
    await h.use(mdHost('jump.md', JUMP_DOC), { width: 320 }, async (view) => {
      await follow(view, 'one');
      assert.equal(await backBtn(view), true);
      const over = await view.eval(() => [document.documentElement.scrollWidth - innerWidth, document.querySelector('.md-toolbar').scrollWidth - document.querySelector('.md-toolbar').clientWidth]);
      assert.deepEqual(over.map((o) => o <= 0), [true, true]);
    });
  });
});

// ===== T4 =====

const TITLE_DOC = `# Links

[web](https://example.com/a?b=1) [other](docs/other%20file.md#part) [img](images/sample.png) [frag](#links) [titled](https://evil.example/x "https://good.example") [long](https://example.com/${'p'.repeat(400)})

<a href="https://evil.example/raw" data-href="https://good.example">raw</a> <a href="https://evil.example/in"><span title="https://good.example">inner</span></a> <a>none</a>

A note[^1].

[^1]: Text $a^2$ ${'word '.repeat(100)}
`;
const hover = async (view, text) => {
  const at = await view.eval((text) => {
    const a = [...document.querySelectorAll('.md-article a')].find((e) => e.textContent.trim() === text);
    a.scrollIntoView({ block: 'center' });
    const r = (a.querySelector('span') ?? a).getBoundingClientRect();
    return { x: r.left + Math.min(4, r.width / 2), y: r.top + r.height / 2 };
  }, text);
  await view.page.mouse.move(at.x, at.y);
  return view.eval((text) => {
    const a = [...document.querySelectorAll('.md-article a')].find((e) => e.textContent.trim() === text);
    return (a.querySelector('[title]') ?? a).getAttribute('title');
  }, text);
};

H.suite('markdown preview: where a link goes (T4)', ({ test }) => {
  test('the pointer shows the address that a click opens; nothing stays after it left', async (h) => {
    // Like the real host: only media files get a resource address, an absolute one.
    const host = mdHost('titles.md', TITLE_DOC);
    host.render = () => H.renderer('markdown').renderMarkdown(host.text, { resolveResource: (href) => (/\.png$/.test(href) ? `${host.origin}/res/${href}` : undefined) });
    await h.use(host, {}, async (view) => {
      const before = await view.eval(() => document.querySelector('.md-article').innerHTML);
      assert.equal(await hover(view, 'web'), 'https://example.com/a?b=1');
      assert.equal(await hover(view, 'other'), 'docs/other%20file.md#part');
      assert.equal(await hover(view, 'img'), 'images/sample.png', 'not the resource address');
      assert.equal(await hover(view, 'frag'), '#links');
      assert.equal(await hover(view, 'titled'), 'https://good.example\nhttps://evil.example/x', 'the title cannot hide the address');
      assert.equal(await hover(view, 'raw'), 'https://evil.example/raw');
      assert.equal(await hover(view, 'inner'), 'https://good.example\nhttps://evil.example/in', 'nor can a title inside the link');
      assert.equal(await hover(view, 'none'), null);
      const long = await hover(view, 'long');
      assert.equal(long, `https://example.com/${'p'.repeat(280)}...`);
      const note = await hover(view, '1');
      assert.match(note, /^Text a2 word word/);
      assert.ok(note.length <= 203 && note.endsWith('...') && !note.includes('↩'), note);
      await view.page.mouse.move(5, 5);
      assert.equal(await view.eval(() => document.querySelector('.md-article').innerHTML), before, 'as before');
    });
  });

  test('Tab adds no title', async (h) => {
    await h.use(mdHost('titles.md', TITLE_DOC), {}, async (view) => {
      await view.eval(() => document.querySelector('.md-view').focus());
      for (let i = 0; i < 4; i++) {
        await view.page.keyboard.press('Tab');
        assert.deepEqual(await view.eval(() => [document.activeElement.localName, document.activeElement.getAttribute('title')]), ['a', null]);
      }
    });
  });
});

// ===== T5 =====

const SVG = "data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg'%3E%3Crect width='9' height='9'/%3E%3C/svg%3E";
const IMG_DOC = `# Pictures

Before ![Plan](images/missing-plan.png) after.

![](images/no-alt.png)

![Http](http://plain.invalid/x.png)

<img alt="Data" src="data:image/png;base64,AAAA">

[![Badge](images/badge.png)](https://example.com/ci)

![\\<img onerror=1\\>](images/%3Cimg%20onerror%3E.png)

![Long](images/${'d'.repeat(300)}.png)

![Good](images/sample.png)

<img alt="Svg" src="${SVG}">

${fill(40)}

<img alt="Last" src="images/last.png">

End.
`;
const IGNORE = /HTTP 404|CSP violation: img-src|Content Security Policy|ERR_/;
const boxes = (view) =>
  view.eval(() =>
    [...document.querySelectorAll('.md-article .md-img-missing')].map((b) => {
      const img = b.parentElement.querySelector('img');
      return [img.getAttribute('alt'), b.textContent, img.getClientRects().length];
    }),
  );
const imgDoc = async (h, opts, fn, host = mdHost('pics.md', IMG_DOC)) =>
  h.use(host, { ignoreErrors: IGNORE, ...opts }, async (view) => {
    await view.page.waitForFunction(() => document.querySelectorAll('.md-article .md-img-missing').length >= 8, { timeout: 10000, polling: 50 });
    await fn(view, host);
  });
const NOT_FOUND = 'Image not found or cannot be shown: ';

H.suite('markdown preview: a missing image says which file (T5)', ({ test }) => {
  test('the box shows the alt text and the path as written; good images have none', async (h) => {
    await imgDoc(h, {}, async (view) => {
      const list = new Map((await boxes(view)).map(([alt, text, rects]) => [alt, [text, rects]]));
      const text = (alt) => list.get(alt)[0];
      assert.equal(list.size, 8);
      assert.ok([...list.values()].every(([, rects]) => rects === 0), 'the broken images are hidden');
      assert.ok(text('Plan').startsWith('Plan') && text('Plan').endsWith(NOT_FOUND + 'images/missing-plan.png'), text('Plan'));
      assert.equal(text(''), NOT_FOUND + 'images/no-alt.png');
      assert.ok(text('Http').endsWith('Only https images are shown: http://plain.invalid/x.png'));
      assert.ok(text('Data').endsWith('Image cannot be shown.') && !text('Data').includes('base64'));
      assert.ok(text('<img onerror=1>').startsWith('<img onerror=1>'));
      const path = text('Long').split(NOT_FOUND)[1];
      assert.ok(path.length <= 200 && path.startsWith('images/ddd') && path.endsWith('ddd.png') && path.includes('...'), path);
      assert.equal(await view.eval(() => document.querySelectorAll('.md-img-missing img, .md-img-missing [onerror]').length), 0);
      assert.ok(await view.eval(() => document.querySelector('img[alt="Good"]').getClientRects().length > 0 && document.querySelector('img[alt="Svg"]').getClientRects().length > 0));
      assert.equal(await status(view), '');
    });
  });

  test('in a link: a click opens the link; find skips the text; the hidden image is no tab stop', async (h) => {
    await imgDoc(h, {}, async (view) => {
      await view.eval(() => document.querySelector('a .md-img-missing').scrollIntoView({ block: 'center' }));
      await view.page.click('a .md-img-missing');
      assert.deepEqual((await view.posted('openLink')).map((m) => m.href), ['https://example.com/ci']);
      await view.eval(() => document.querySelector('.md-view').focus());
      await view.page.keyboard.press('Tab');
      assert.equal(await view.eval(() => document.activeElement.localName), 'a');
      await view.page.keyboard.down('Shift');
      await view.page.keyboard.press('F10');
      await view.page.keyboard.up('Shift');
      assert.equal(await view.eval(() => document.querySelector('.fv-menu')), null, 'no image menu');
      await press(view, 'Control+KeyF');
      await view.page.keyboard.type('Image not found');
      await wait(300);
      assert.equal(await view.eval(() => document.querySelector('.md-find .pdf-find-status').textContent), 'No results');
    });
  });

  test('updates: another block keeps the box and the place; a corrected path shows the picture; blocks stay in order', async (h) => {
    await imgDoc(h, { height: 500 }, async (view, host) => {
      const update = async (from, to) => {
        host.text = host.text.replace(from, to);
        host.version++;
        await view.push(host.update());
        await view.settle();
        await wait(300);
      };
      const order = () => view.eval(() => [...document.querySelectorAll('.md-article > *')].map((e) => e.textContent.trim().slice(0, 12)));
      await view.eval(() => [...document.querySelectorAll('.md-article p')].find((e) => e.textContent === 'Fill 20.').scrollIntoView());
      const at = () => view.eval(() => Math.round([...document.querySelectorAll('.md-article p')].find((e) => e.textContent === 'Fill 20.').getBoundingClientRect().top));
      const y = await at();
      const before = await order();
      await update('End.', 'The end.');
      await update('Fill 3.', 'Fill three.');
      assert.equal((await boxes(view)).length, 8);
      near(await at(), y, 'the reading place');
      const after = await order();
      assert.deepEqual(after, before.map((t) => (t === 'End.' ? 'The end.' : t === 'Fill 3.' ? 'Fill three.' : t)));
      await update('images/missing-plan.png', 'images/sample.png');
      assert.equal((await boxes(view)).length, 7);
      assert.equal(await view.eval(() => document.querySelector('img[alt="Plan"]').naturalWidth), 64);
      // The line at the top is right also beside a top-level image that is hidden.
      await view.eval(() => (document.querySelector('.md-view').scrollTop = 1e6));
      await view.settle();
      await view.eval(() => document.querySelector('.md-vscode-btn').click());
      const line = (await view.posted('setMode')).pop().line;
      assert.ok(line > 30, `line ${line}`);
    });
  });

  test('a large file: a missing image in a later part; an image that loads later loses its box', async (h) => {
    const big = `# Big\n\n${Array.from({ length: 3000 }, (_, i) => `Paragraph ${i} ${'lorem ipsum '.repeat(12)}`).join('\n\n')}\n\n![Late](images/late.png)\n`;
    await h.use(mdHost('big.md', big), { ignoreErrors: IGNORE }, async (view) => {
      await view.page.waitForFunction(() => document.querySelector('.md-img-missing'), { timeout: 20000, polling: 100 });
      await view.eval(() => (document.querySelector('img[alt="Late"]').src = '/res/images/sample.png'));
      await view.page.waitForFunction(() => !document.querySelector('.md-img-missing') && document.querySelector('img[alt="Late"]').getClientRects().length > 0, { timeout: 5000, polling: 50 });
    });
  });

  for (const theme of THEMES) {
    test(`${theme}, 320 px: the box is not wider than the text, readable and has a visible border`, async (h) => {
      await imgDoc(h, { theme, width: 320 }, async (view) => {
        const list = await view.eval((source) => {
          const f = new Function(`return (${source})`)();
          const a = document.querySelector('.md-article');
          const s = getComputedStyle(a);
          const right = a.getBoundingClientRect().right - parseFloat(s.paddingRight);
          return [...document.querySelectorAll('.md-img-missing')].map((b) => {
            const c = getComputedStyle(b);
            return { over: b.getBoundingClientRect().right - right, text: f(c.color, 'transparent'), edge: f(c.borderTopColor, 'transparent'), dashed: c.borderTopStyle };
          });
        }, contrastOf.toString());
        for (const b of list) assert.ok(b.over <= 1 && b.text >= 4.5 && b.edge >= 3 && b.dashed === 'dashed', JSON.stringify(b));
        assert.ok(await view.eval(() => document.querySelector('.md-view').scrollWidth <= document.querySelector('.md-view').clientWidth));
      });
    });
  }
});

// ===== review fixes =====

const PLACE_DOC = `# Doc

[setup](#setup) [broken](#nowhere) [near](#section-1)

${Array.from({ length: 50 }, (_, i) => `## Section ${i}\n\nText ${i}. [to setup ${i}](#setup) [bad ${i}](#nowhere)\n\n${fill(3, 'More')}`).join('\n\n')}

${Array.from({ length: 80 }, (_, i) => `- [item ${i}](https://example.com/${i})`).join('\n')}

## Setup

${fill(40, 'End')}
`;
/** Scrolls so that the link with this text is `y` px below the top of the view. */
const linkToTop = async (view, text, y = 4) => {
  await view.eval(([text, y]) => {
    const v = document.querySelector('.md-view');
    const a = [...document.querySelectorAll('.md-article a')].find((e) => e.textContent === text);
    v.scrollTop += a.getBoundingClientRect().top - v.getBoundingClientRect().top - y;
  }, [text, y]);
  await view.settle();
};
/** Centre of the link, and whether the mouse and the eye reach it there. */
const linkAt = (view, text) =>
  view.eval((text) => {
    const a = [...document.querySelectorAll('.md-article a')].find((e) => e.textContent === text);
    const r = a.getBoundingClientRect();
    const s = document.querySelector('.md-status');
    const b = s.getBoundingClientRect();
    const seen = getComputedStyle(s).clipPath === 'none' && s.textContent !== '';
    return { x: r.left + r.width / 2, y: r.top + r.height / 2, hit: document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2) === a, covered: seen && b.top < r.bottom && b.bottom > r.top && b.left < r.right && b.right > r.left };
  }, text);
const strip = (view) => view.eval(() => document.querySelector('.md-status').classList.contains('md-status-over'));

H.suite('markdown preview: review fixes', ({ test }) => {
  for (const width of [900, 360]) {
    test(`${width} px: Tab after Back goes on from the restored place`, async (h) => {
      await h.use(mdHost('place.md', PLACE_DOC), { width, height: 600 }, async (view) => {
        const active = () => view.eval(() => document.activeElement.textContent);
        // A link: the focus is on it again.
        await linkToTop(view, 'to setup 30', 100);
        const at = await top(view);
        await follow(view, 'to setup 30');
        assert.ok((await top(view)) > at + 500);
        await press(view, 'Alt+ArrowLeft');
        near(await top(view), at, 'Back');
        assert.equal(await active(), 'to setup 30');
        await view.page.keyboard.press('Tab');
        await view.settle();
        assert.equal(await active(), 'bad 30');
        near(await top(view), at, 'Tab');
        // Forward: the target of the jump, not the top of the file.
        await press(view, 'Alt+ArrowRight');
        const end = await top(view);
        await view.page.keyboard.press('Tab');
        await view.settle();
        assert.ok((await top(view)) >= end - 2, 'Tab after Forward');
        // A jump without a link of the page: the block at the top; in the middle of a long list, the entry there.
        for (const [text, next] of [['to setup 20', /^to setup 20$/], ['item 40', /^item (39|40)$/]]) {
          await linkToTop(view, text, 40);
          const y = await top(view);
          await view.eval(() => document.querySelector('.md-view').focus({ preventScroll: true }));
          await view.push({ type: 'scrollToFragment', fragment: 'doc' });
          await view.settle();
          await press(view, 'Alt+ArrowLeft');
          near(await top(view), y, text);
          await view.page.keyboard.press('Tab');
          await view.settle();
          assert.match(await active(), next);
          assert.ok(Math.abs((await top(view)) - y) <= 16, `Tab, ${text}`); // the link gets the scroll padding of the view
        }
      });
    });
  }

  test('360 px: "Edit mode is ready." is only read out: the first line can be seen and clicked', async (h) => {
    await h.use(mdHost('place.md', PLACE_DOC), { width: 360, height: 600 }, async (view) => {
      await linkToTop(view, 'to setup 30', 30);
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForFunction(() => document.querySelector('.md-status').textContent === 'Edit mode is ready.', { timeout: 30000, polling: 50 });
      assert.equal(await strip(view), false);
      await view.page.mouse.click(100, (await view.eval(() => document.querySelector('.md-toolbar').getBoundingClientRect().bottom)) + 12);
      assert.equal(await view.eval(() => !!document.activeElement.closest('.ProseMirror')), true);
    });
  });

  test('360 px: after Back the line at the top is not covered', async (h) => {
    await h.use(mdHost('place.md', PLACE_DOC), { width: 360, height: 600 }, async (view) => {
      await linkToTop(view, 'to setup 30');
      await follow(view, 'to setup 30');
      await press(view, 'Alt+ArrowLeft');
      assert.equal(await status(view), 'Went back.');
      const a = await linkAt(view, 'to setup 30');
      assert.deepEqual([a.hit, a.covered], [true, false]);
      await press(view, 'Alt+ArrowRight');
      assert.deepEqual([await status(view), await strip(view)], ['Went forward.', false]);
    });
  });

  for (const width of [320, 400, 500]) {
    test(`${width} px: a message covers neither the find bar nor the first line, and takes no click`, async (h) => {
      await h.use(mdHost('place.md', PLACE_DOC), { width, height: 600 }, async (view) => {
        await linkToTop(view, 'bad 30', 45);
        await press(view, 'Control+KeyF');
        await follow(view, 'bad 30');
        assert.deepEqual([await status(view), await strip(view)], [missing('nowhere'), true]);
        const s = await view.eval(() => {
          const el = document.querySelector('.md-status');
          const r = el.getBoundingClientRect();
          const f = document.querySelector('.md-find').getBoundingClientRect();
          return { below: r.top >= f.bottom, bottom: r.bottom - innerHeight, high: r.height, events: getComputedStyle(el).pointerEvents };
        });
        assert.ok(s.below && s.bottom <= 0 && s.bottom >= -16 && s.high > 15 && s.events === 'none', JSON.stringify(s));
        assert.equal((await linkAt(view, 'bad 30')).covered, false);
        const close = await view.eval(() => {
          const r = [...document.querySelectorAll('.md-find button')].pop().getBoundingClientRect();
          return [r.left + r.width / 2, r.top + r.height / 2];
        });
        await view.page.mouse.click(...close);
        assert.equal(await view.eval(() => document.querySelector('.md-find').hidden), true);
      });
    });
  }

  test('a message goes when a later jump works; it finds its place again when the panel changes its width', async (h) => {
    await h.use(mdHost('place.md', PLACE_DOC), { width: 420, height: 600 }, async (view) => {
      await follow(view, 'broken');
      assert.equal(await strip(view), true);
      await view.page.setViewport({ width: 1300, height: 600 });
      await view.settle();
      assert.equal(await strip(view), false);
      await view.page.setViewport({ width: 420, height: 600 });
      await view.settle();
      assert.equal(await strip(view), true);
      await follow(view, 'setup');
      assert.equal(await status(view), '');
    });
  });

  test('one press of Alt+Left is one step: its repeats do not reach VS Code', async (h) => {
    await h.use(mdHost('place.md', PLACE_DOC), { height: 600 }, async (view) => {
      await watchKeys(view);
      const keys = () => view.eval(() => window.__keys.splice(0));
      const hold = async () => {
        await view.page.keyboard.down('Alt');
        for (let i = 0; i < 4; i++) await view.page.keyboard.down('ArrowLeft');
        await view.page.keyboard.up('ArrowLeft');
        await view.page.keyboard.up('Alt');
        await view.settle();
      };
      await follow(view, 'near');
      const one = await top(view);
      await follow(view, 'setup');
      await hold();
      near(await top(view), one, 'one step');
      assert.deepEqual(await keys(), []);
      await hold();
      assert.deepEqual([await top(view), await keys()], [0, []]);
      await hold();
      assert.deepEqual(await keys(), Array(4).fill('ArrowLeft'), 'a new press without a place is for VS Code');
    });
  });

  test('places the reader is at already are left out: Alt+Left is for VS Code then', async (h) => {
    await h.use(mdHost('place.md', PLACE_DOC), { height: 600 }, async (view) => {
      await watchKeys(view);
      await linkToTop(view, 'to setup 20', 100);
      const at = await top(view);
      await follow(view, 'to setup 20');
      await setTop(view, at);
      await press(view, 'Alt+ArrowLeft');
      assert.deepEqual(await view.eval(() => window.__keys.splice(0)), ['ArrowLeft']);
      assert.deepEqual([await top(view), await backBtn(view), await status(view)], [at, false, '']);
    });
  });

  test('a missing file of <picture> or srcset: the box names that file, not the fallback; a hidden image has no box', async (h) => {
    const host = mdHost('pics.md', `# Pictures

<picture><source media="(min-width:1px)" srcset="images/missing-dark.png"><img alt="pic" src="images/sample.png"></picture>

<img alt="set" src="images/sample.png" srcset="images/miss%202.png 1x">

<picture><source srcset="http://plain.invalid/a.png"><img alt="web" src="images/sample.png"></picture>

<img alt="good" src="images/sample.png">

<img hidden alt="secret" src="images/nope.png">
`);
    await h.use(host, { ignoreErrors: IGNORE }, async (view) => {
      await wait(1500);
      const list = Object.fromEntries((await boxes(view)).map(([alt, text]) => [alt, text.split(' \u2013 ')[1]]));
      assert.deepEqual(list, {
        pic: NOT_FOUND + 'images/missing-dark.png',
        set: NOT_FOUND + 'images/miss%202.png',
        web: 'Only https images are shown: http://plain.invalid/a.png',
      });
    });
  });

  test('an SVG <title> in a link cannot hide the address', async (h) => {
    const svg = (inner) => `<svg width="60" height="20">${inner}<rect width="60" height="20"/></svg>`;
    const doc = `# Svg\n\n<a class="one" href="https://evil.example/one">${svg('<title>https://good.example</title>')}</a>\n\n<svg width="60" height="20"><title>https://good.example</title><a class="two" href="https://evil.example/two"><rect width="60" height="20"/></a></svg>\n`;
    await h.use(mdHost('svg.md', doc), {}, async (view) => {
      const before = await view.eval(() => document.querySelector('.md-article').innerHTML);
      for (const [name, want] of [['one', 'https://good.example\nhttps://evil.example/one'], ['two', 'https://evil.example/two']]) {
        const at = await view.eval((name) => {
          const r = document.querySelector(`.${name} rect`).getBoundingClientRect();
          return [r.left + 5, r.top + 5];
        }, name);
        await view.page.mouse.move(...at);
        assert.equal(await view.eval((name) => document.querySelector(`.${name} title`)?.textContent, name), want);
      }
      await view.page.mouse.move(5, 5);
      assert.equal(await view.eval(() => document.querySelector('.md-article').innerHTML), before);
    });
  });

  test('Edit: an anchor name in code or a comment is not a target', async (h) => {
    const doc = `# Anchors\n\n\`\`\`html\n<a id="x"></a> <a id="only"></a>\n\`\`\`\n\nInline \`<a id="x">\` and \` alone.\n\n<!-- <a id="x"> -->\n\n${fill(80)}\n\n<a id="x"></a>\n\n${fill(40, 'After')}\n`;
    await h.use(mdHost('anchors.md', doc), { height: 600 }, async (view) => {
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForFunction(() => !document.querySelector('.md-wysiwyg').hidden && document.querySelector('.md-wysiwyg .ProseMirror'), { timeout: 30000, polling: 100 });
      await wait(500);
      const y = () => view.eval(() => document.querySelector('.md-wysiwyg').scrollTop);
      const start = await y();
      await view.push({ type: 'scrollToFragment', fragment: 'only' });
      await view.settle();
      assert.deepEqual([await y(), await status(view)], [start, missing('only')]);
      await view.push({ type: 'scrollToFragment', fragment: 'x' });
      await wait(300);
      assert.ok((await y()) > 1000, `${await y()}`);
    });
  });
});
