// Reading a Markdown file (0.2.4): the link beside a heading, the contents panel and its width, zoom in both modes, the find bar and
// its marks, back to top, words, and the answer of a copy button.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const LONG_HEADING = 'A heading that is so long that it takes two lines or even three of them when the panel is not very wide';
const WORDS = 'State your assumptions first, then the plan. Keep each step small so that a check can follow it, and stop when it passes. '.repeat(3).trim();
/** 24 parts; "needle" is in every fourth one. */
const BOOK = `# Book\n\nIntro text.\n\n## ${LONG_HEADING}\n\n${Array.from({ length: 24 }, (_, i) => `## Part ${i}\n\nP${i} ${WORDS}\n\n${i % 4 ? '' : 'A needle here.\n\n'}### Detail ${i}\n\nD${i} ${WORDS}`).join('\n\n')}\n`;
/** Some themes have a loud list colour. */
const ORANGE = { '--vscode-list-activeSelectionBackground': '#ff8c00', '--vscode-list-inactiveSelectionBackground': '#ff8c00', '--vscode-list-hoverBackground': '#ff8c00', '--vscode-focusBorder': '#ff8c00' };

const press = async (view, combo) => {
  const keys = combo.split('+');
  const main = keys.pop();
  for (const k of keys) await view.page.keyboard.down(k);
  await view.page.keyboard.press(main);
  for (const k of keys.reverse()) await view.page.keyboard.up(k);
  await view.settle();
};
/** Waits for a state of the page, never for a time. */
const until = (view, fn, ...args) => view.page.waitForFunction(fn, { timeout: 30000, polling: 50 }, ...args);
const toEdit = async (view) => {
  await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
  await until(view, () => !document.querySelector('.md-wysiwyg').hidden && document.querySelector('.md-wysiwyg .ProseMirror'));
  await view.settle();
};
const toText = async (view) => {
  await view.page.click('.md-mode-btn[data-mode="text"]');
  await until(view, () => !document.querySelector('.md-text').hidden && document.querySelector('.md-text .cm-content'));
  await view.settle();
};
const box = (view, selector) =>
  view.eval((s) => {
    const el = document.querySelector(s);
    if (!el || !el.getClientRects().length) return null;
    const { left, top, right, bottom, width, height } = el.getBoundingClientRect();
    return { left, top, right, bottom, width, height };
  }, selector);
const zoomText = (view) => view.eval(() => document.querySelector('.md-zoom .fv-zoom-label').textContent);
const current = (view) => view.eval(() => [...document.querySelectorAll('.md-toc-row[aria-current="location"]')].map((r) => r.querySelector('.md-toc-text').textContent));
const scrollTo = (view, text) =>
  view.eval((text) => {
    const v = document.querySelector('.md-view');
    const el = [...document.querySelectorAll('.md-article > *')].find((e) => e.textContent.startsWith(text));
    v.scrollTop += el.getBoundingClientRect().top - v.getBoundingClientRect().top;
  }, text);
/** Shows the find bar and searches (Enter in the field does not wait for the typing to end). */
const find = async (view, query) => {
  await press(view, 'Control+KeyF');
  await view.page.keyboard.type(query);
  await until(view, () => document.querySelector('.md-find .pdf-find-status').textContent !== '');
};
const count = (view) => view.eval(() => document.querySelector('.md-find .pdf-find-status').textContent);

/** The middle of the first `word` on screen in an element that matches `selector`. */
const wordAt = (view, selector, word) =>
  view.eval(
    (selector, word) => {
      for (const el of document.querySelectorAll(selector)) {
        const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
        while (walker.nextNode()) {
          const at = walker.currentNode.data.indexOf(word);
          if (at < 0) continue;
          const range = document.createRange();
          range.setStart(walker.currentNode, at);
          range.setEnd(walker.currentNode, at + word.length);
          const { left, top, width, height } = range.getBoundingClientRect();
          if (top > 60 && top + height < innerHeight) return { x: left + width / 2, y: top + height / 2 };
        }
      }
      return null;
    },
    selector,
    word,
  );
/** Types and waits until the host has it in the file. */
const typed = async (view, host, text) => {
  await view.page.keyboard.type(text);
  for (let i = 0; i < 600 && !host.text.includes(text); i++) await new Promise((resolve) => setTimeout(resolve, 50));
  assert.ok(host.text.includes(text), `"${text}" is in the file`);
};

// ===== 1: the link beside a heading =====

/** Where the button is against the last line of its heading. */
const linkPlace = (view, n) =>
  view.eval((n) => {
    const button = document.querySelector('.md-head-link');
    const range = document.createRange();
    range.selectNodeContents(document.querySelectorAll('.md-article :is(h1, h2, h3)')[n]);
    const lines = [...range.getClientRects()];
    const line = lines.at(-1);
    const b = button.getBoundingClientRect();
    return {
      shown: !button.hidden,
      lines: new Set(lines.map((r) => Math.round(r.top))).size,
      beside: Math.round(b.left - line.right),
      middle: Math.round(Math.abs((b.top + b.bottom - line.top - line.bottom) / 2)),
    };
  }, n);
/** The page is told that the pointer is over a heading. The real one is away: a heading that moves would leave it. */
const overHeading = (view, selector) => view.eval((s) => document.querySelector(`.md-article ${s}`).dispatchEvent(new PointerEvent('pointerover', { bubbles: true })), selector);
const isBeside = (p, what) => assert.ok(p.shown && p.beside >= 0 && p.beside <= 7 && p.middle <= 1, `${what}: ${JSON.stringify(p)}`);

H.suite('markdown reader: the link beside a heading (0.2.4, 1)', ({ test }) => {
  test('it stays beside its heading while the zoom, the width, the font or the text above changes', async (h) => {
    const host = mdHost('book.md', BOOK);
    await h.use(host, { width: 1100 }, async (view) => {
      await overHeading(view, 'h2');
      isBeside(await linkPlace(view, 1), 'at first');
      for (const zoom of [1.25, 2, 0.75]) {
        await view.eval((z) => document.querySelector('.md-article').style.setProperty('--md-zoom', z), zoom);
        await view.settle();
        const p = await linkPlace(view, 1);
        if (p.shown) isBeside(p, `zoom ${zoom}`);
        else assert.fail(`zoom ${zoom}: hidden`);
      }
      await view.eval(() => document.querySelector('.md-article').style.setProperty('--md-zoom', ''));
      await view.push({ type: 'previewSettings', preview: { fontSize: 21 } });
      await view.settle();
      isBeside(await linkPlace(view, 1), 'font');
      // The panel gets narrower: three lines, and still beside the last one, or hidden when that line is full.
      const seen = new Set();
      for (const width of [900, 760, 640, 560]) {
        await view.page.setViewport({ width, height: 800 });
        await view.settle();
        const p = await linkPlace(view, 1);
        if (!p.shown) continue;
        isBeside(p, `${width} px`);
        seen.add(p.lines);
      }
      assert.ok(seen.size >= 2, `headings of ${[...seen]} lines`);
    });
  });

  test('with the pointer on the button, a zoom never leaves it over other text', async (h) => {
    await h.use(mdHost('book.md', BOOK), { width: 1100 }, async (view) => {
      await view.page.hover('.md-article h2');
      const b = await box(view, '.md-head-link');
      await view.page.mouse.move(b.left + 13, b.top + 13);
      for (let i = 0; i < 4; i++) {
        await press(view, 'Control+Equal');
        const p = await linkPlace(view, 1);
        if (p.shown) isBeside(p, `step ${i}`);
      }
    });
  });

  test('an update that takes the heading away takes the button away', async (h) => {
    const host = mdHost('book.md', '# One\n\nText.\n\n## Two\n\nText.\n');
    await h.use(host, {}, async (view) => {
      await overHeading(view, 'h2');
      assert.equal((await linkPlace(view, 1)).shown, true);
      host.text = '# One\n\nText.\n\n## Other\n\nText.\n';
      host.version++;
      await view.push(host.update());
      await until(view, () => document.querySelector('.md-article h2').textContent === 'Other' && document.querySelector('.md-head-link').hidden);
    });
  });
});

// ===== 2, 3: contents =====

H.suite('markdown reader: contents (0.2.4, 2 and 3)', ({ test }) => {
  test('a theme with loud list colours: reading place, pointer and keyboard focus are quiet and differ from each other', async (h) => {
    for (const theme of ['dark', 'light', 'hc', 'hcl']) {
      await h.use(mdHost('book.md', BOOK), { theme }, async (view) => {
        await view.eval((vars) => Object.entries(vars).forEach(([k, v]) => document.documentElement.style.setProperty(k, v)), ORANGE);
        await view.page.click('.md-toc-btn');
        await view.page.focus('.md-toc-row[tabindex="0"]');
        await view.page.keyboard.press('ArrowDown');
        await view.page.keyboard.press('ArrowDown'); // the third row has the keyboard, the first is the reading place
        await view.page.hover('.md-toc-row[data-key^="part-1@"]');
        const s = await view.eval(async () => {
          await Promise.all(document.getAnimations().map((a) => a.finished.catch(() => {})));
          const ctx = Object.assign(document.createElement('canvas'), { width: 1, height: 1 }).getContext('2d', { willReadFrequently: true });
          const colour = (c) => {
            ctx.clearRect(0, 0, 1, 1);
            ctx.fillStyle = c;
            ctx.fillRect(0, 0, 1, 1);
            return [...ctx.getImageData(0, 0, 1, 1).data];
          };
          const look = (el) => {
            const st = getComputedStyle(el);
            const bar = getComputedStyle(el, '::before');
            return { fill: colour(st.backgroundColor), bar: bar.content === 'none' ? 0 : parseFloat(bar.width), ring: `${st.outlineStyle} ${st.outlineWidth}`, weight: st.fontWeight };
          };
          const rows = [...document.querySelectorAll('.md-toc-row')];
          return { page: colour(getComputedStyle(document.querySelector('.md-toc')).backgroundColor), place: look(rows[0]), focus: look(document.activeElement), over: look(document.querySelector('.md-toc-row:hover')), plain: look(rows[5]) };
        });
        const quiet = ([r, g, b, a]) => a === 0 || Math.max(r, g, b) - Math.min(r, g, b) <= 12;
        for (const k of ['place', 'focus', 'over']) assert.ok(quiet(s[k].fill), `${theme} ${k}: no colour of the theme's lists (${s[k].fill})`);
        assert.ok(s.place.bar >= 2 && s.place.weight === '600', `${theme}: ${JSON.stringify(s.place)}`);
        assert.equal(s.focus.ring, 'solid 2px', theme);
        for (const k of ['focus', 'over', 'plain']) assert.ok(!s[k].bar, `${theme} ${k}: only the reading place has the bar`);
        assert.equal(new Set(['place', 'focus', 'over', 'plain'].map((k) => JSON.stringify(s[k]))).size, 4, `${theme}: ${JSON.stringify(s)}`);
      });
    }
  });

  test('the entry that was chosen is marked, also near the end where its heading cannot come to the top; a scroll ends that', async (h) => {
    await h.use(mdHost('book.md', `${BOOK}\n## Last but one\n\nText.\n\n## The end\n\nText.\n`), {}, async (view) => {
      await view.page.click('.md-toc-btn');
      for (const slug of ['last-but-one', 'the-end', 'last-but-one']) {
        await view.eval((s) => document.querySelector(`.md-toc-row[data-key^="${s}@"]`).click(), slug);
        await until(view, (s) => document.querySelector('.md-toc-row[aria-current="location"]')?.dataset.key.startsWith(s), slug);
      }
      await view.page.mouse.move(800, 400);
      await view.page.mouse.wheel({ deltaY: -3000 });
      await until(view, () => /^(part|detail)-/.test(document.querySelector('.md-toc-row[aria-current="location"]')?.dataset.key));
      // Edit: the same
      await toEdit(view);
      await view.eval(() => document.querySelector('.md-toc-row[data-key^="last-but-one@"]').click());
      await until(view, () => document.querySelector('.md-toc-row[aria-current="location"]')?.dataset.key.startsWith('last-but-one'));
    });
  });

  test('the mark follows the text when the width of the panel or of the contents changes, without a scroll', async (h) => {
    await h.use(mdHost('book.md', BOOK), { width: 1200, height: 760 }, async (view) => {
      await view.page.click('.md-toc-btn');
      await scrollTo(view, 'D7 ');
      // The entry that is marked is the last heading above the top (44 px below it: its own space).
      const right = () => {
        const top = document.querySelector('.md-view').getBoundingClientRect().top + 45;
        const above = [...document.querySelectorAll('.md-article :is(h1, h2, h3)')].filter((el) => el.getBoundingClientRect().top <= top).at(-1);
        return document.querySelector('.md-toc-row[aria-current="location"] .md-toc-text')?.textContent === above?.textContent;
      };
      await until(view, right);
      for (const width of [1000, 800, 740, 700, 1300]) {
        await view.page.setViewport({ width, height: 760 });
        await until(view, (w) => innerWidth === w, width);
        await until(view, right);
      }
      for (const tocWidth of [480, 180]) {
        await view.push({ type: 'previewSettings', preview: { tocWidth } });
        await until(view, right);
      }
    });
  });

  test('at the end of the file the last heading in view is marked, in Preview and in Edit', async (h) => {
    await h.use(mdHost('book.md', BOOK), { height: 900 }, async (view) => {
      await view.page.click('.md-toc-btn');
      const last = () => document.querySelector('.md-toc-row[aria-current="location"] .md-toc-text')?.textContent === 'Detail 23';
      const toEnd = (selector) => {
        const el = document.querySelector(selector);
        el.scrollTop = el.scrollHeight;
      };
      await view.eval(toEnd, '.md-view');
      await until(view, last);
      await view.eval(() => (document.querySelector('.md-view').scrollTop = 0));
      await until(view, () => document.querySelector('.md-toc-row[aria-current="location"] .md-toc-text')?.textContent === 'Book');
      await toEdit(view);
      await view.eval(toEnd, '.md-wysiwyg');
      await until(view, last);
    });
  });

  test('the panel shows the reading place again when the pointer leaves it', async (h) => {
    await h.use(mdHost('book.md', BOOK), { height: 500 }, async (view) => {
      const inView = () => {
        const toc = document.querySelector('.md-toc').getBoundingClientRect();
        const row = document.querySelector('.md-toc-row[aria-current="location"]')?.getBoundingClientRect();
        return !!row && row.top >= toc.top && row.bottom <= toc.bottom;
      };
      await view.page.click('.md-toc-btn');
      await view.page.mouse.move(100, 300);
      await scrollTo(view, 'P20 ');
      await until(view, () => document.querySelector('.md-toc-row[aria-current="location"]').textContent === 'Part 20');
      assert.equal(await view.eval(inView), false, 'not under the pointer');
      await view.page.mouse.move(800, 300);
      await until(view, inView);
    });
  });
});

// ===== 4: the width of the contents =====

H.suite('markdown reader: width of the contents (0.2.4, 4)', ({ test }) => {
  test('drag, keys and double-click change it; the reading place stays; the host keeps it', async (h) => {
    await h.use(mdHost('book.md', BOOK), { width: 1300, height: 600 }, async (view) => {
      await view.page.click('.md-toc-btn');
      await scrollTo(view, 'P9 ');
      await view.settle();
      const width = async () => Math.round((await box(view, '.md-toc')).width);
      const top = () => view.eval(() => [...document.querySelectorAll('.md-article > *')].find((e) => e.getBoundingClientRect().bottom > document.querySelector('.md-view').getBoundingClientRect().top + 1).textContent.slice(0, 3));
      assert.deepEqual([await width(), await top()], [264, 'P9 ']);
      const g = await box(view, '.md-toc-grip');
      await view.page.mouse.move(g.left + 4, 300);
      await view.page.mouse.down();
      await view.page.mouse.move(g.left + 60, 300, { steps: 4 });
      await view.page.mouse.move(g.left + 104, 300, { steps: 4 });
      await view.settle();
      assert.deepEqual([await width(), await top(), (await view.posted('setTocWidth')).length], [364, 'P9 ', 0]);
      await view.page.mouse.up();
      assert.deepEqual((await view.posted('setTocWidth')).map((m) => m.width), [364]);
      await view.page.focus('.md-toc-grip');
      await view.page.keyboard.press('ArrowLeft');
      assert.equal(await width(), 348);
      const aria = await view.eval(() => ['role', 'aria-orientation', 'aria-valuenow', 'aria-valuemin', 'aria-valuemax', 'aria-label'].map((a) => document.querySelector('.md-toc-grip').getAttribute(a)));
      assert.deepEqual(aria, ['separator', 'vertical', '348', '180', '480', 'Width of the contents']);
      await view.page.keyboard.press('End');
      assert.equal(await width(), 480);
      await view.page.keyboard.press('Home');
      assert.equal(await width(), 180);
      const now = await box(view, '.md-toc-grip');
      await view.page.mouse.click(now.left + 4, 300, { count: 2 });
      assert.equal(await width(), 264);
      assert.equal(await top(), 'P9 ');
      assert.equal((await view.posted('setTocWidth')).at(-1).width, null);
      // Another panel changed it: this one follows and tells nobody.
      const told = (await view.posted('setTocWidth')).length;
      await view.push({ type: 'previewSettings', preview: { tocWidth: 300 } });
      await view.settle();
      assert.deepEqual([await width(), (await view.posted('setTocWidth')).length], [300, told]);
    });
  });

  test('Escape during a mouse drag puts the old width back: the contents and the find bar stay open and nothing is kept', async (h) => {
    await h.use(mdHost('book.md', BOOK), { width: 1300, height: 600 }, async (view) => {
      await press(view, 'Control+KeyF');
      await view.page.click('.md-toc-btn');
      const g = await box(view, '.md-toc-grip');
      await view.page.mouse.move(g.left + 4, 300);
      await view.page.mouse.down();
      await view.page.mouse.move(g.left + 64, 300, { steps: 4 });
      await until(view, () => document.querySelector('.md-toc').offsetWidth > 300);
      await view.page.keyboard.press('Escape');
      const width = async () => Math.round((await box(view, '.md-toc'))?.width);
      assert.equal(await width(), 264);
      await view.page.mouse.move(g.left + 94, 300, { steps: 2 });
      await view.page.mouse.up();
      await view.settle();
      assert.deepEqual([await width(), (await view.posted('setTocWidth')).length], [264, 0]);
      assert.ok(await box(view, '.md-find'), 'the find bar');
    });
  });

  test('the first picture has the kept width; a narrow panel leaves half for the page, and has no separator when the contents float', async (h) => {
    await h.use(mdHost('book.md', BOOK, { preview: { tocWidth: 420 } }), { width: 1300 }, async (view) => {
      await view.page.click('.md-toc-btn');
      assert.equal(Math.round((await box(view, '.md-toc')).width), 420);
      await view.page.setViewport({ width: 640, height: 700 });
      await view.settle();
      assert.equal(Math.round((await box(view, '.md-toc')).width), 320);
      await view.page.setViewport({ width: 420, height: 700 });
      await view.settle();
      assert.equal(await box(view, '.md-toc-grip'), null);
      assert.ok((await box(view, '.md-toc')).width <= 281);
    });
  });
});

// ===== 5, 6, 7: zoom =====

/** The character at a point and its height on the screen; `find`: where that same character is now. */
const markPoint = (view, x, y) =>
  view.eval(
    (x, y) => {
      const at = document.caretPositionFromPoint(x, y);
      const range = document.createRange();
      range.setStart(at.offsetNode, at.offset);
      range.setEnd(at.offsetNode, at.offset + 1);
      window.__point = range;
      const r = range.getBoundingClientRect();
      return (r.top + r.bottom) / 2;
    },
    x,
    y,
  );
const pointNow = (view) =>
  view.eval(() => {
    const r = window.__point.getBoundingClientRect();
    return (r.top + r.bottom) / 2;
  });

H.suite('markdown reader: zoom (0.2.4, 5 to 7)', ({ test }) => {
  test('a Reset button shows while the zoom is not 100%; the tools beside it do not move; the keyboard focus is not lost', async (h) => {
    await h.use(mdHost('book.md', BOOK), {}, async (view) => {
      assert.equal(await box(view, '.md-zoom-reset'), null);
      const plus = await box(view, '.md-zoom [aria-label="Zoom in"]');
      await view.page.click('.md-zoom [aria-label="Zoom in"]');
      const reset = await box(view, '.md-zoom-reset');
      assert.ok(reset.width > 50 && reset.right <= plus.left, JSON.stringify(reset));
      assert.deepEqual(await box(view, '.md-zoom [aria-label="Zoom in"]'), plus);
      assert.match(await view.eval(() => document.querySelector('.md-zoom-reset').title), /100% \(Ctrl\+0\)/);
      await view.page.focus('.md-zoom-reset');
      await view.page.keyboard.press('Enter');
      assert.equal(await zoomText(view), '100%');
      assert.equal(await box(view, '.md-zoom-reset'), null);
      assert.equal(await view.eval(() => document.activeElement.getAttribute('aria-label')), 'Zoom in');
      await press(view, 'Control+Minus');
      assert.ok(await box(view, '.md-zoom-reset'));
      await press(view, 'Control+Digit0');
      assert.equal(await box(view, '.md-zoom-reset'), null);
    });
  });

  for (const fonts of ['', 'wide']) test(`every width from 220 to 1000 px${fonts && ', wide letters'}: one row, nothing cut, and "More" has the zoom when the bar has no room for it`, async (h) => {
    await h.use(mdHost('book.md', BOOK), { fonts }, async (view) => {
      await press(view, 'Control+Equal');
      await view.page.click('.md-toc-btn');
      await view.eval(() => document.querySelectorAll('.md-toc-row')[9].click()); // the Back button is in the bar too
      await view.page.click('.md-toc-btn');
      for (const mode of ['preview', 'wysiwyg', 'text']) {
        if (mode !== 'preview') await view.page.setViewport({ width: 1000, height: 700 });
        if (mode === 'wysiwyg') await toEdit(view);
        if (mode === 'text') await toText(view);
        await view.eval((s) => document.querySelector(s).scrollTo(0, 5000), { preview: '.md-view', wysiwyg: '.md-wysiwyg', text: '.md-text .cm-scroller' }[mode]);
        await until(view, () => !document.querySelector('.md-top-btn').hidden); // it is in the bar too
        for (const width of [220, 281, 300, 311, 345, 346, 420, 481, 520, 600, 601, 640, 721, 800, 861, 1000]) {
          await view.page.setViewport({ width, height: 700 });
          await view.settle();
          const s = await view.eval(() => {
            const bar = document.querySelector('.md-toolbar');
            const last = [...bar.querySelectorAll('button')].filter((b) => b.getClientRects().length).map((b) => b.getBoundingClientRect().right);
            return { height: bar.getBoundingClientRect().height, right: Math.max(...last), over: bar.scrollWidth - bar.clientWidth };
          });
          assert.ok(s.height === 48 && s.right <= width && s.over <= 0, `${mode} ${width}: ${JSON.stringify(s)}`);
          if (await box(view, '.md-zoom')) continue;
          await view.page.click('.md-toolbar .fv-more');
          const menu = await view.eval(() => [...document.querySelectorAll('.fv-menu-label')].map((e) => e.textContent));
          assert.ok(menu.includes('Reset zoom (110%)'), String(menu));
          assert.ok(menu.includes('Back to top') || (await box(view, '.md-top-btn')), `${mode} ${width}: Back to top`);
          if (mode === 'preview') assert.ok(menu.includes('Back') || (await box(view, '.md-back-btn')), `${width}: Back`);
          await view.page.keyboard.press('Escape');
        }
      }
    });
  });

  for (const mode of ['preview', 'wysiwyg']) {
    test(`${mode}: the wheel keeps the point under the pointer, the keys keep the line at the top`, async (h) => {
      await h.use(mdHost('book.md', BOOK), { width: 1000, height: 600 }, async (view) => {
        if (mode === 'wysiwyg') await toEdit(view);
        const scroller = mode === 'preview' ? '.md-view' : '.md-wysiwyg';
        await view.eval((s) => (document.querySelector(s).scrollTop = 3000), scroller);
        await view.settle();
        const [x, y] = await view.eval((s) => {
          const v = document.querySelector(s).getBoundingClientRect();
          const p = [...document.querySelectorAll(`${s} .md-page > p`)].map((e) => e.getBoundingClientRect()).find((r) => r.top > v.top + 150 && r.height > 60);
          return [p.left + 200, p.top + p.height / 2];
        }, scroller);
        const before = await markPoint(view, x, y);
        await view.page.mouse.move(x, y);
        await view.page.keyboard.down('Control');
        for (const deltaY of [-100, -100, -100, 100, -100]) {
          const was = await zoomText(view);
          await view.page.mouse.wheel({ deltaY });
          await until(view, (was) => document.querySelector('.fv-zoom-label').textContent !== was, was);
        }
        await view.page.keyboard.up('Control');
        await view.settle();
        const after = await pointNow(view);
        const zoom = parseInt(await zoomText(view), 10) / 100;
        const wanted = y + (before - y) * zoom; // the pointer is between two lines: that distance grows
        assert.ok(zoom > 1.2 && Math.abs(after - wanted) <= 4, `pointer: ${before} -> ${after}, wanted ${wanted}`);
        await press(view, 'Control+Digit0');
        // A line in the middle of a paragraph at the top
        const top = await view.eval((s) => {
          const v = document.querySelector(s);
          const p = [...v.querySelectorAll('.md-page > p')].find((e) => e.getBoundingClientRect().height > 80 && e.getBoundingClientRect().top > v.getBoundingClientRect().top + 30);
          v.scrollTop += p.getBoundingClientRect().top - v.getBoundingClientRect().top + p.getBoundingClientRect().height / 2;
          return { left: p.getBoundingClientRect().left, y: v.getBoundingClientRect().top };
        }, scroller);
        await view.settle();
        await markPoint(view, top.left + 3, top.y + 3);
        for (const key of ['Equal', 'Equal', 'Equal', 'Minus', 'Digit0', 'Minus']) {
          await press(view, `Control+${key}`);
          const now = (await pointNow(view)) - top.y;
          assert.ok(now > -30 && now < 40, `${key}: the line at the top is ${now} px from it`);
        }
      });
    });
  }

  test('Edit has the zoom of the Preview: value, tools and keys; the text does not move at a mode switch; the caret and the file are not touched', async (h) => {
    const host = mdHost('book.md', BOOK);
    await h.use(host, { width: 1100 }, async (view) => {
      for (let i = 0; i < 3; i++) await press(view, 'Control+Equal');
      assert.equal(await zoomText(view), '150%');
      // Speed: the contents (a row for every heading) and the tools do not get the value, so a step gives them no new styles.
      assert.deepEqual(await view.eval(() => ['.md-toc', '.md-toolbar', '.md-article'].map((s) => getComputedStyle(document.querySelector(s)).getPropertyValue('--md-zoom'))), ['', '', '1.5']);
      await scrollTo(view, 'P5 ');
      await view.settle();
      const place = (s) => view.eval((s) => { const p = [...document.querySelectorAll(`${s} p`)].find((e) => e.textContent.startsWith('P5 ')); const r = p.getBoundingClientRect(); return [Math.round(r.left), Math.round(r.top), Math.round(r.width), Math.round(r.height)]; }, s);
      const before = await place('.md-article');
      await toEdit(view);
      const after = await place('.ProseMirror');
      assert.ok(before.every((v, i) => Math.abs(v - after[i]) <= 2), `${before} -> ${after}`);
      assert.equal(await zoomText(view), '150%');
      await press(view, 'Control+Equal');
      assert.deepEqual([await zoomText(view), await view.eval(() => document.querySelector('.ProseMirror').currentCSSZoom)], ['175%', 1.75]);
      await view.page.click('.md-zoom [aria-label="Zoom out"]');
      await view.page.click('.md-zoom-reset');
      assert.equal(await view.eval(() => document.querySelector('.ProseMirror').currentCSSZoom), 1);
      await press(view, 'Control+Equal');
      await view.page.click('.md-mode-btn[data-mode="preview"]');
      await until(view, () => !document.querySelector('.md-view').hidden);
      assert.equal(await view.eval(() => Math.round(document.querySelector('.md-article').currentCSSZoom * 100)), 110);
      assert.deepEqual(host.edits, []);
    });
  });

  test('Reset and the zoom buttons with the mouse: in Edit typing goes on in the text, in Preview Space does not zoom again', async (h) => {
    const host = mdHost('book.md', BOOK);
    await h.use(host, { width: 1200 }, async (view) => {
      await toEdit(view);
      const p = await wordAt(view, '.md-wysiwyg p', 'Intro');
      await view.page.mouse.click(p.x, p.y);
      await view.page.click('.md-zoom [aria-label="Zoom in"]');
      await view.page.click('.md-zoom [aria-label="Zoom in"]');
      assert.equal(await zoomText(view), '125%');
      await typed(view, host, 'q r');
      await view.page.click('.md-zoom-reset');
      await typed(view, host, 'a b');
      assert.equal(await zoomText(view), '100%');
      await view.page.click('.md-mode-btn[data-mode="preview"]');
      await until(view, () => !document.querySelector('.md-view').hidden);
      await view.page.click('.md-zoom [aria-label="Zoom in"]');
      await view.page.click('.md-zoom-reset');
      await view.page.keyboard.press('Space');
      await until(view, () => document.querySelector('.md-view').scrollTop > 0);
      assert.equal(await zoomText(view), '100%');
    });
  });

  for (const from of ['text', 'preview']) test(`Edit, a short file: a zoom does not scroll to a caret that came along from before (back from ${from}), but follows the caret of a click`, async (h) => {
    const host = mdHost('short.md', `| A | B |\n| --- | --- |\n${'| 1 | 2 |\n'.repeat(9)}`);
    await h.use(host, { width: 900, height: 500 }, async (view) => {
      if (from === 'text') await toText(view);
      else await toEdit(view);
      await press(view, 'Control+End');
      await view.eval(() => (document.querySelector('.md-wysiwyg').scrollTop = 0));
      if (from === 'preview') {
        await view.page.click('.md-mode-btn[data-mode="preview"]');
        await until(view, () => !document.querySelector('.md-view').hidden);
      }
      await toEdit(view);
      const top = () => view.eval(() => document.querySelector('.md-wysiwyg').scrollTop);
      assert.equal(await top(), 0);
      for (const key of ['Equal', 'Equal', 'Equal', 'Equal', 'Equal', 'Minus', 'Digit0']) {
        await press(view, `Control+${key}`);
        assert.equal(await top(), 0, `after ${key}, zoom ${await zoomText(view)}`);
      }
      const cell = await view.eval(() => { const r = [...document.querySelectorAll('.ProseMirror td')].at(-1).getBoundingClientRect(); return { x: r.left + 20, y: r.top + r.height / 2 }; });
      await view.page.mouse.click(cell.x, cell.y);
      await view.settle();
      for (let i = 0; i < 5; i++) await press(view, 'Control+Equal');
      assert.ok((await top()) > 0, 'the caret of the click stays in view');
    });
  });

  test('Edit at 150%: a click puts the caret under the pointer, and the caret that is drawn is there', async (h) => {
    const host = mdHost('click.md', 'First line of the text.\n\nSecond line with a word to hit.\n');
    await h.use(host, { width: 900 }, async (view) => {
      for (let i = 0; i < 3; i++) await press(view, 'Control+Equal');
      await toEdit(view);
      const at = await view.eval(() => {
        const text = document.querySelectorAll('.ProseMirror p')[1].firstChild;
        const range = document.createRange();
        range.setStart(text, 12);
        range.setEnd(text, 13);
        const r = range.getBoundingClientRect();
        return { x: r.left, y: (r.top + r.bottom) / 2 };
      });
      await view.page.mouse.click(at.x + 1, at.y);
      await view.page.keyboard.type('X');
      await until(view, () => /Second line X?with|Second line Xwith/.test(document.querySelector('.ProseMirror').textContent) && document.querySelector('.ProseMirror').textContent.includes('X'));
      assert.equal(await view.eval(() => document.querySelectorAll('.ProseMirror p')[1].textContent), 'Second line Xwith a word to hit.');
      const caret = await view.eval(() => {
        const c = document.querySelector('.prosemirror-virtual-cursor')?.getBoundingClientRect();
        const s = getSelection().getRangeAt(0).getBoundingClientRect();
        return c && { x: Math.abs(c.left - s.left), y: Math.abs(c.top - s.top) };
      });
      if (caret) assert.ok(caret.x < 4 && caret.y < 12, JSON.stringify(caret));
      for (const end = Date.now() + 20000; !host.edits.length && Date.now() < end; ) await H.sleep(50);
      assert.equal(host.text, 'First line of the text.\n\nSecond line Xwith a word to hit.\n');
    });
  });
});

// ===== 8, 9, 10: find =====

H.suite('markdown reader: find (0.2.4, 8 to 10)', ({ test }) => {
  test('Down and Up go to the next and the previous match; a sign says when the search starts again', async (h) => {
    await h.use(mdHost('book.md', BOOK), {}, async (view) => {
      await find(view, 'needle');
      const seen = [await count(view)];
      const turned = [];
      for (const key of ['ArrowDown', 'ArrowDown', 'ArrowUp', 'ArrowUp', 'ArrowUp', 'ArrowDown', 'ArrowDown']) {
        await view.page.keyboard.press(key);
        seen.push(await count(view));
        turned.push(await view.eval(() => document.querySelector('.md-find-turn').dataset.turn ?? ''));
      }
      assert.deepEqual(seen, ['1 of 6', '2 of 6', '3 of 6', '2 of 6', '1 of 6', '6 of 6', '1 of 6', '2 of 6']);
      assert.deepEqual(turned, ['', '', '', '', 'bottom', 'top', '']);
      await view.page.keyboard.press('ArrowUp');
      await view.page.keyboard.press('ArrowUp');
      assert.match(await view.eval(() => document.querySelector('.md-find-turn[role="status"]').textContent), /started again at the bottom/);
      assert.equal(await view.eval(() => document.querySelector('.md-find input').value), 'needle');
    });
  });

  test('match case and whole word: buttons and Alt+C / Alt+W; letters with accents and signs count right', async (h) => {
    await h.use(mdHost('words.md', 'Cat cat concat cat_1 Cat. über über-cat\n\nC++ and c++ and C++x\n'), {}, async (view) => {
      await find(view, 'cat');
      assert.equal(await count(view), '1 of 6');
      const pressed = () => view.eval(() => [...document.querySelectorAll('.md-find-option')].map((b) => [b.getAttribute('aria-label'), b.getAttribute('aria-pressed')].join()));
      await press(view, 'Alt+KeyC');
      assert.deepEqual([await count(view), await pressed()], ['1 of 4', ['Match case,true', 'Whole word,false']]);
      await press(view, 'Alt+KeyW');
      assert.equal(await count(view), '1 of 2');
      await view.page.click('.md-find-option[aria-label="Match case"]');
      assert.deepEqual([await count(view), await pressed()], ['2 of 4', ['Match case,false', 'Whole word,true']]);
      assert.equal(await view.eval(() => document.querySelector('.md-find input').value), 'cat');
      await press(view, 'Control+KeyF');
      await view.page.keyboard.type('ber');
      await until(view, () => document.querySelector('.pdf-find-status').textContent === 'No results'); // ü is a letter
      await press(view, 'Control+KeyF');
      await view.page.keyboard.type('c++');
      await until(view, () => document.querySelector('.pdf-find-status').textContent === '1 of 3'); // no letter at its end: "x" may follow
    });
  });

  test('marks of all matches beside the scroll bar; a click goes to the match; they follow the zoom and go with the bar', async (h) => {
    await h.use(mdHost('book.md', BOOK), { height: 600 }, async (view) => {
      await find(view, 'needle');
      const marks = () =>
        view.eval(() => {
          const v = document.querySelector('.md-view');
          const strip = document.querySelector('.md-find-marks');
          const zero = strip.getBoundingClientRect().top;
          const text = [...document.querySelectorAll('.md-article > p')].filter((p) => p.textContent.includes('needle')).map((p) => ((p.getBoundingClientRect().top - v.getBoundingClientRect().top + v.scrollTop) / v.scrollHeight) * v.clientHeight);
          return { at: [...strip.querySelectorAll('.md-find-mark')].map((m) => m.getBoundingClientRect().top - zero), text, current: strip.querySelectorAll('.md-find-mark-current').length, inside: strip.getBoundingClientRect().right <= v.getBoundingClientRect().left + v.clientWidth + 0.5 };
        });
      const right = (m) => m.at.length === 6 && m.at.every((y, i) => Math.abs(y - m.text[i]) <= 4);
      let m = await marks();
      assert.ok(right(m) && m.current === 1 && m.inside, JSON.stringify(m));
      const strip = await box(view, '.md-find-marks');
      await view.page.mouse.click(strip.left + 5, strip.top + m.at[4] + 1);
      assert.equal(await count(view), '5 of 6');
      assert.equal(await view.eval(() => document.activeElement.closest('.md-find') !== null), true, 'the focus stays in the bar');
      await press(view, 'Control+Equal');
      await press(view, 'Control+Equal');
      m = await marks();
      assert.ok(right(m), JSON.stringify(m));
      await view.page.keyboard.press('Escape');
      assert.equal(await box(view, '.md-find-marks'), null);
    });
  });

  test('a large file with thousands of matches: few marks, and a step is fast', async (h) => {
    const text = Array.from({ length: 6000 }, (_, i) => `Row ${i} with some words to fill the line and one needle.`).join('\n\n');
    await h.use(mdHost('big.md', text), {}, async (view) => {
      await find(view, 'needle');
      const n = await view.eval(() => document.querySelectorAll('.md-find-marks > *').length);
      assert.ok(n > 50 && n < 400, `${n} marks`);
      await view.page.keyboard.press('ArrowUp');
      assert.equal(await count(view), '6000 of 6000');
    });
  });

  test('a double-click on a word, which selects the space after it too, searches the word without the space', async (h) => {
    await h.use(mdHost('goal.md', '# T\n\nOne goal, first. The goal here. Reach the goal. A goal\n'), {}, async (view) => {
      const value = () => view.eval(() => document.querySelector('.md-find input').value);
      const p = await wordAt(view, '.md-article p', 'goal here');
      await view.page.mouse.click(p.x - 12, p.y, { count: 2 });
      await press(view, 'Control+KeyF');
      assert.deepEqual([await value(), await count(view)], ['goal', '2 of 4']);
      await view.page.keyboard.press('Escape');
      // Not only on Windows: the space before the word and after it.
      await view.eval(() => {
        const text = document.querySelector('.md-article p').firstChild;
        const at = text.data.indexOf(' goal here');
        getSelection().setBaseAndExtent(text, at, text, at + 6);
      });
      await press(view, 'Control+KeyF');
      assert.deepEqual([await value(), await count(view)], ['goal', '2 of 4']);
    });
  });

  test('a page of bare text, without any element, is searched too', async (h) => {
    await h.use(mdHost('bare.md', '<!-- c --> hello goal\n'), {}, async (view) => {
      assert.equal(await view.eval(() => document.querySelector('.md-article').childElementCount), 0);
      await find(view, 'goal');
      assert.equal(await count(view), '1 of 1');
      assert.equal(await view.eval(() => document.querySelectorAll('.md-find-mark').length), 1);
    });
  });

  test('the selected text is put into the field and is the current match; a selection of several lines is not', async (h) => {
    await h.use(mdHost('book.md', BOOK), {}, async (view) => {
      await view.eval(() => {
        const text = [...document.querySelectorAll('.md-article > p')].filter((p) => p.textContent.includes('needle'))[2].firstChild;
        document.querySelectorAll('.md-article h2')[9].scrollIntoView();
        getSelection().setBaseAndExtent(text, 2, text, 8);
      });
      await press(view, 'Control+KeyF');
      assert.deepEqual([await view.eval(() => document.querySelector('.md-find input').value), await count(view)], ['needle', '3 of 6']);
      await view.page.keyboard.press('Escape');
      await view.eval(() => {
        const [a, b] = document.querySelectorAll('.md-article > p');
        getSelection().setBaseAndExtent(a.firstChild, 0, b.firstChild, 5);
      });
      await press(view, 'Control+KeyF');
      assert.equal(await view.eval(() => document.querySelector('.md-find input').value), 'needle', 'the last search stays');
    });
  });
});

// ===== 11, 12, 13 =====

H.suite('markdown reader: back to top, words, copied (0.2.4, 11 to 13)', ({ test }) => {
  test('Back to top comes after two screens, beside the text or in the toolbar, never over text; Back returns', async (h) => {
    await h.use(mdHost('book.md', BOOK), { width: 1200, height: 600 }, async (view) => {
      assert.equal(await box(view, '.md-top-btn'), null);
      await view.eval(() => (document.querySelector('.md-view').scrollTop = 900));
      await view.settle();
      assert.equal(await box(view, '.md-top-btn'), null, 'not after one screen');
      await view.eval(() => (document.querySelector('.md-view').scrollTop = 3000));
      const shown = () => until(view, () => document.querySelector('.md-top-btn').getClientRects().length > 0);
      await shown();
      let floats = 0;
      for (const [width, toc] of [[1200, false], [1200, true], [1000, false], [900, false], [700, false], [420, false]]) {
        await view.page.setViewport({ width, height: 600 });
        await view.eval((toc) => document.querySelector('.md-toc').hidden === toc && document.querySelector('.md-toc-btn').click(), toc);
        await view.settle();
        const s = await view.eval(() => {
          const b = document.querySelector('.md-top-btn');
          const r = b.getBoundingClientRect();
          const range = document.createRange();
          range.selectNodeContents(document.querySelector('.md-article'));
          const text = [...range.getClientRects()].filter((t) => t.width > 0 && t.height < 100 && t.right > r.left && t.left < r.right).length;
          return { bar: !!b.closest('.md-toolbar'), text, inside: r.right <= innerWidth };
        });
        assert.ok(s.inside && (s.bar || s.text === 0), `${width}: ${JSON.stringify(s)}`);
        if (!s.bar) floats++;
      }
      assert.ok(floats >= 2, 'it floats in a wide panel');
      await view.page.click('.md-top-btn');
      assert.equal(await view.eval(() => document.querySelector('.md-view').scrollTop), 0);
      await until(view, () => document.querySelector('.md-top-btn').hidden);
      await view.page.click('.md-back-btn');
      assert.ok((await view.eval(() => document.querySelector('.md-view').scrollTop)) > 1000);
      await toEdit(view);
      await shown();
      await view.page.click('.md-top-btn');
      await until(view, () => document.querySelector('.md-wysiwyg').scrollTop === 0 && document.querySelector('.md-top-btn').hidden);
    });
  });

  test('Back to top in Edit puts the caret at the start, as Ctrl+Home does: typing and the arrow keys work on in the text', async (h) => {
    const host = mdHost('book.md', BOOK);
    await h.use(host, { width: 1200, height: 600 }, async (view) => {
      await toEdit(view);
      const p = await wordAt(view, '.md-wysiwyg p', 'Intro');
      await view.page.mouse.click(p.x, p.y);
      await view.eval(() => (document.querySelector('.md-wysiwyg').scrollTop = 3000));
      await until(view, () => document.querySelector('.md-top-btn').getClientRects().length > 0);
      await view.page.click('.md-top-btn');
      await until(view, () => document.querySelector('.md-wysiwyg').scrollTop === 0 && document.querySelector('.md-top-btn').hidden);
      await typed(view, host, 'xyz');
      assert.ok(host.text.startsWith('# xyzBook\n'), host.text.slice(0, 20));
      for (const key of ['ArrowDown', 'ArrowLeft']) await view.page.keyboard.press(key);
      await view.settle();
      assert.equal(await view.eval(() => document.querySelector('.md-mode-btn[aria-checked="true"]').dataset.mode), 'wysiwyg');
      assert.ok(await view.eval(() => document.querySelector('.md-wysiwyg .ProseMirror').contains(document.activeElement)));
    });
  });

  test('words and reading time: without front matter, addresses and tags; the count of the selected text; in a narrow panel at the end of the contents', async (h) => {
    const text = `---\ntitle: not counted\n---\n\n# Four words are here\n\n[a link](https://example.com/some/long/address) and <b>bold</b> don't\n<!-- a comment -->\n\n漢字 தமிழ்\n`;
    const host = mdHost('words.md', text);
    await h.use(host, {}, async (view) => {
      await until(view, () => document.querySelector('.md-words').textContent === '12 words · 1 min read');
      assert.equal(await view.eval(() => document.querySelector('.md-words').closest('[role="status"], [aria-live]')), null, 'it does not talk');
      await view.eval(() => getSelection().selectAllChildren(document.querySelector('.md-article h1')));
      await until(view, () => document.querySelector('.md-words').textContent === '4 of 12 words selected');
      await view.eval(() => getSelection().removeAllRanges());
      await until(view, () => document.querySelector('.md-words').textContent === '12 words · 1 min read');
      host.text += '\nThree more words\n';
      host.version++;
      await view.push(host.update());
      await until(view, () => document.querySelector('.md-words').textContent === '15 words · 1 min read');
      await view.page.setViewport({ width: 420, height: 700 });
      await view.page.click('.md-toc-btn');
      assert.equal(await box(view, '.md-words'), null);
      const [foot, toc] = [await box(view, '.md-toc-foot'), await box(view, '.md-toc')];
      assert.ok(Math.abs(foot.bottom - toc.bottom) <= 2, `at the bottom of the panel: ${foot.bottom} ${toc.bottom}`);
    });
  });

  test('a copied link says so beside the heading and in the row of the contents, and once for a screen reader', async (h) => {
    await h.use(mdHost('book.md', BOOK), {}, async (view) => {
      const label = (s) => view.eval((s) => { const e = document.querySelector(s); return e && getComputedStyle(e, '::after').content; }, s);
      await view.eval(() => document.querySelectorAll('.md-article h2')[1].scrollIntoView({ block: 'center' }));
      await (await view.page.$$('.md-article h2'))[1].hover();
      const before = (await box(view, '.md-head-link')).width;
      await view.page.click('.md-head-link');
      await view.page.waitForSelector('.md-head-link.is-copied');
      assert.equal(await label('.md-head-link'), '"Copied"');
      assert.ok((await box(view, '.md-head-link')).width > before + 30);
      assert.match(await view.eval(() => document.querySelector('.md-status[role="status"]').textContent), /^Link copied: book\.md#part-0$/);
      // The pointer goes away at once: the answer stays for its time, then the button goes.
      await view.page.mouse.move(5, 500);
      assert.equal(await label('.md-head-link'), '"Copied"');
      await until(view, () => document.querySelector('.md-head-link').hidden);
      await view.page.click('.md-toc-btn');
      await view.page.focus('.md-toc-row[tabindex="0"]');
      await press(view, 'Control+KeyC');
      await view.page.waitForSelector('.md-toc-row[data-said]');
      assert.equal(await label('.md-toc-row[data-said]'), '"Copied"');
      await until(view, () => !document.querySelector('.md-toc-row[data-said]'));
    });
  });
});

// ===== The same tools in Text edit =====

H.suite('markdown reader: Text edit has the same tools (0.2.4)', ({ test }) => {
  const scrollText = (view, top) => view.eval((top) => (document.querySelector('.md-text .cm-scroller').scrollTop = top), top);

  test('zoom: the wheel keeps the point under the pointer; one key is one step; Reset and typing go on in the text', async (h) => {
    const host = mdHost('book.md', BOOK);
    await h.use(host, { width: 1200, height: 700 }, async (view) => {
      await toText(view);
      await scrollText(view, 3000);
      await view.settle();
      const p = await wordAt(view, '.md-text .cm-line', 'Keep each');
      await view.page.mouse.click(p.x, p.y);
      await view.page.keyboard.down('Control');
      for (let i = 1; i <= 3; i++) {
        const before = await zoomText(view);
        await view.page.mouse.wheel({ deltaY: -100 });
        await until(view, (z) => document.querySelector('.md-zoom .fv-zoom-label').textContent !== z, before);
        await view.settle();
      }
      await view.page.keyboard.up('Control');
      assert.ok(parseInt(await zoomText(view), 10) > 125);
      // The caret is where the click was: its line is still under the pointer.
      const caret = () =>
        view.eval(() => {
          const { top, bottom } = document.querySelector('.md-text .cm-cursor-primary').getBoundingClientRect();
          return { top, bottom };
        });
      await until(view, () => document.querySelector('.md-text .cm-cursor-primary'));
      const c = await caret();
      assert.ok(c.top - 2 <= p.y && c.bottom + 2 >= p.y, `${JSON.stringify(c)} and ${p.y}`);
      await view.page.click('.md-zoom-reset');
      assert.equal(await zoomText(view), '100%');
      await typed(view, host, 'a b');
      assert.equal(await zoomText(view), '100%');
      await press(view, 'Control+Equal');
      assert.equal(await zoomText(view), '110%');
      await toEdit(view);
      assert.equal(await zoomText(view), '110%');
      await press(view, 'Control+Digit0');
      assert.equal(await zoomText(view), '100%');
    });
  });

  test('back to top, the words of the selection and the contents: chosen entry, end of the file, width', async (h) => {
    const host = mdHost('book.md', `${BOOK}\n## Last but one\n\nText.\n\n## The end\n\nText.\n`);
    await h.use(host, { width: 1300, height: 700 }, async (view) => {
      await toText(view);
      await view.page.click('.md-toc-btn');
      const marked = (key) => until(view, (key) => document.querySelector('.md-toc-row[aria-current="location"]')?.dataset.key.startsWith(`${key}@`), key);
      for (const key of ['last-but-one', 'the-end', 'last-but-one']) {
        await view.eval((k) => document.querySelector(`.md-toc-row[data-key^="${k}@"]`).click(), key);
        await marked(key);
      }
      await scrollText(view, 2000);
      await until(view, () => /^(part|detail)-/.test(document.querySelector('.md-toc-row[aria-current="location"]')?.dataset.key));
      await until(view, () => {
        const el = document.querySelector('.md-text .cm-scroller');
        el.scrollTop = el.scrollHeight;
        return document.querySelector('.md-toc-row[aria-current="location"]')?.dataset.key.startsWith('the-end@');
      });
      // The border: the line at the top stays.
      await scrollText(view, 3000);
      await view.settle();
      const first = () =>
        view.eval(() => {
          const top = document.querySelector('.md-text').getBoundingClientRect().top;
          return [...document.querySelectorAll('.md-text .cm-line')].find((l) => l.getBoundingClientRect().bottom > top + 2).textContent.slice(0, 40);
        });
      const line = await first();
      const g = await box(view, '.md-toc-grip');
      await view.page.mouse.move(g.left + 4, 300);
      await view.page.mouse.down();
      await view.page.mouse.move(g.left + 164, 300, { steps: 4 });
      await view.page.mouse.up();
      await view.settle();
      assert.equal(await first(), line);
      const words = () => view.eval(() => document.querySelector('.md-words').textContent);
      await until(view, () => /min read/.test(document.querySelector('.md-words').textContent));
      const at = await wordAt(view, '.md-text .cm-line', 'Keep each');
      await view.page.mouse.click(at.x + 10, at.y, { count: 2 });
      await until(view, () => /^1 of .* selected$/.test(document.querySelector('.md-words').textContent));
      await press(view, 'Control+KeyA');
      await until(view, () => {
        const m = /^([\d,]+) of ([\d,]+) words selected$/.exec(document.querySelector('.md-words').textContent);
        return m && m[1] === m[2];
      });
      assert.match(await words(), /selected$/);
      await until(view, () => document.querySelector('.md-top-btn').getClientRects().length > 0);
      await view.page.click('.md-top-btn');
      await until(view, () => document.querySelector('.md-text .cm-scroller').scrollTop === 0 && document.querySelector('.md-top-btn').hidden);
      await typed(view, host, 'xyz');
      assert.ok(host.text.startsWith('xyz# Book\n'), host.text.slice(0, 20));
    });
  });

  test('find: each mode has its own bar; a mode switch closes it, and Find is not in Edit', async (h) => {
    await h.use(mdHost('book.md', BOOK), { width: 1200 }, async (view) => {
      await find(view, 'needle');
      assert.equal(await count(view), '1 of 6');
      await toText(view);
      assert.equal(await box(view, '.md-find'), null);
      assert.equal(await box(view, '.md-find-marks'), null);
      await press(view, 'Control+KeyF');
      assert.ok(await box(view, '.mdt-find'));
      assert.equal(await box(view, '.md-find'), null);
      // The same names and pictures of the two buttons.
      const names = (s) => view.eval((s) => [...document.querySelectorAll(`${s} [aria-pressed]`)].map((b) => [b.getAttribute('aria-label'), b.title, b.querySelector('svg').innerHTML]), s);
      assert.deepEqual(await names('.mdt-find'), await names('.md-find'));
      await toEdit(view);
      assert.ok(await box(view, '.md-find-btn'));
      assert.ok(await box(view, '.md-zoom'));
      await view.page.click('.md-mode-btn[data-mode="preview"]');
      await until(view, () => !document.querySelector('.md-view').hidden);
      await find(view, 'needle');
      assert.ok(await box(view, '.md-find'));
    });
  });
});
