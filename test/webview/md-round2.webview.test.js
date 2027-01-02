// Markdown (0.2.3, second round): search and "Collapse all" in the contents panel, links to headings, the empty document, the
// Insert tool and menu, code colours and names of tools in Edit, tables without a header text.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const waitEditor = (view) => view.page.waitForSelector('.md-wysiwyg:not([hidden]) .milkdown .ProseMirror', { timeout: 20000 });
const PARTS = ['Orders', 'Customers', 'Payments', 'Webhooks'];
const LONG = `# Reference\n\n${PARTS.map((p) => `## ${p}\n\nText.\n\n### List ${p}\n\nText.\n\n### Export ${p}\n\nText.\n\n${'More text.\n\n'.repeat(12)}`).join('')}`;
const CODE = '# Code\n\nText.\n\n```ts\nconst answer = 42; // why\nfunction run(name: string) { return `hi ${name}`; }\n```\n\n```nolang\nplain\n```\n\nLast.\n';

/** The entries of the contents panel that can be seen. */
const rows = (view) => view.eval(() => [...document.querySelectorAll('.md-toc-row')].filter((e) => e.getClientRects().length).map((e) => e.textContent));
const focusText = (view) => view.eval(() => document.activeElement.textContent || document.activeElement.className);
/** Colour name -> the texts that have it. */
const painted = (view) =>
  view.eval(() => Object.fromEntries([...CSS.highlights].filter(([name, set]) => name.startsWith('md-code-') && set.size).map(([name, set]) => [name.slice(8), [...set].map(String)])));

H.suite('markdown round 2: contents panel (0.2.3)', ({ test }) => {
  test('a long document: the search shows the entries that fit with their parents; Enter goes there; Escape clears, then closes', async (h) => {
    await h.use(mdHost('long.md', LONG), {}, async (view) => {
      await view.page.click('.md-toc-btn');
      assert.equal((await rows(view)).length, 13);
      await view.page.keyboard.type('export p'); // a letter in the tree starts the search
      assert.equal(await view.eval(() => document.querySelector('.md-toc-filter').value), 'export p');
      assert.deepEqual(await rows(view), ['Reference', 'Payments', 'Export Payments']);
      await view.page.keyboard.press('Enter');
      await view.settle();
      const top = await view.eval(() => {
        const heading = [...document.querySelectorAll('.md-article h3')].find((e) => e.textContent === 'Export Payments');
        return heading.getBoundingClientRect().top - document.querySelector('.md-view').getBoundingClientRect().top;
      });
      assert.ok(top >= 0 && top < 40, `the heading is at the top (${top})`);
      await view.page.focus('.md-toc-filter');
      await view.page.keyboard.type('zz');
      assert.deepEqual(await rows(view), []);
      assert.equal(await view.eval(() => document.querySelector('.md-toc [role="status"]').textContent), 'No heading found.');
      await view.page.keyboard.press('Escape');
      assert.equal((await rows(view)).length, 13, 'the first Escape clears the search');
      await view.page.keyboard.press('ArrowDown');
      assert.equal(await focusText(view), 'Reference');
      await view.page.focus('.md-toc-filter');
      await view.page.keyboard.press('Escape');
      assert.equal(await view.eval(() => document.querySelector('.md-toc').hidden), true, 'the second one closes the panel');
      assert.equal(await view.eval(() => document.activeElement.classList.contains('md-toc-btn')), true);
    });
  });

  test('"Collapse all" keeps the title open and one tab stop that can be seen; the search does not change what is collapsed', async (h) => {
    await h.use(mdHost('long.md', LONG), {}, async (view) => {
      await view.page.click('.md-toc-btn');
      await view.eval(() => [...document.querySelectorAll('.md-toc-row')].find((e) => e.textContent === 'List Payments').click());
      await view.page.click('.md-toc-fold');
      assert.deepEqual(await rows(view), ['Reference', ...PARTS]);
      assert.equal(await view.eval(() => document.querySelector('.md-toc-fold').getAttribute('aria-label')), 'Expand all');
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.md-toc-row[tabindex="0"]')].map((e) => e.textContent)), ['Payments']);
      await view.page.click('.md-toc-filter');
      await view.page.keyboard.type('list');
      assert.equal((await rows(view)).length, 9, 'found in collapsed parts too');
      await view.page.keyboard.press('Escape');
      assert.deepEqual(await rows(view), ['Reference', ...PARTS]);
      await view.page.click('.md-toc-fold');
      assert.equal((await rows(view)).length, 13);
    });
  });

  test('an update keeps the search, its text and the focus', async (h) => {
    const host = mdHost('long.md', LONG);
    await h.use(host, {}, async (view) => {
      await view.page.click('.md-toc-btn');
      await view.page.click('.md-toc-filter');
      await view.page.keyboard.type('exp');
      host.text = `${LONG}\n## Expert mode\n`;
      host.version++;
      await view.push(host.update());
      await view.settle();
      assert.equal(await view.eval(() => document.activeElement.value), 'exp');
      assert.equal((await rows(view)).at(-1), 'Expert mode');
      assert.equal((await rows(view)).includes('List Orders'), false);
    });
  });

  test('a short document has no search field', async (h) => {
    await h.use(mdHost('short.md', '# A\n\n## B\n'), {}, async (view) => {
      await view.page.click('.md-toc-btn');
      assert.equal(await view.eval(() => document.querySelector('.md-toc-head').hidden), true);
      await view.page.keyboard.type('b');
      assert.deepEqual(await rows(view), ['A', 'B']);
    });
  });

  test('narrow panel: a click on the page closes the panel over it', async (h) => {
    await h.use(mdHost('long.md', LONG), { width: 420 }, async (view) => {
      await view.page.click('.md-toc-btn');
      await view.page.mouse.click(400, 500);
      assert.equal(await view.eval(() => document.querySelector('.md-toc').hidden), true);
      await view.page.setViewport({ width: 1000, height: 700 });
      await view.page.click('.md-toc-btn');
      await view.page.mouse.click(700, 500);
      assert.equal(await view.eval(() => document.querySelector('.md-toc').hidden), false, 'beside the page it stays');
    });
  });
});

H.suite('markdown round 2: links to headings, tables, empty document (0.2.3)', ({ test }) => {
  const copies = (view) =>
    view.eval(() => {
      window.__copied = [];
      navigator.clipboard.writeText = async (text) => void window.__copied.push(text);
    });

  test('the button beside a heading and Ctrl+C in the contents copy file.md#heading; the text of the page is the same', async (h) => {
    await h.use(mdHost('my notes.md', '# One\n\nText.\n\n## Two words\n\nText.\n'), {}, async (view) => {
      await copies(view);
      const text = await view.eval(() => document.querySelector('.md-article').innerHTML);
      const hidden = () => view.eval(() => document.querySelector('.md-head-link').hidden);
      assert.equal(await hidden(), true);
      await view.page.hover('.md-article h2');
      assert.equal(await hidden(), false);
      await view.page.click('.md-head-link');
      await view.page.waitForSelector('.md-head-link.is-copied');
      assert.match(await view.eval(() => document.querySelector('.md-status').textContent), /^Link copied: my%20notes\.md#two-words$/);
      await view.page.hover('.md-article p');
      await view.page.waitForFunction(() => document.querySelector('.md-head-link').hidden, { timeout: 10000 }); // after "Copied"
      assert.equal(await view.eval(() => document.querySelector('.md-article').innerHTML), text);
      await view.page.click('.md-toc-btn');
      await view.page.keyboard.down('Control');
      await view.page.keyboard.press('c');
      await view.page.keyboard.up('Control');
      await view.settle();
      assert.deepEqual(await view.eval(() => window.__copied), ['my%20notes.md#two-words', 'my%20notes.md#one']);
    });
  });

  test('a copied link works in Markdown when the file name has a single bracket', async (h) => {
    await h.use(mdHost('plan (old.md', '# One\n\nText.\n'), {}, async (view) => {
      await copies(view);
      await view.page.hover('.md-article h1');
      await view.page.click('.md-head-link');
      await view.page.waitForSelector('.md-head-link.is-copied');
      assert.deepEqual(await view.eval(() => window.__copied), ['plan%20%28old.md#one']);
    });
  });

  test('a table with an empty header shows no empty row, and its first row has the round top edge', async (h) => {
    await h.use(mdHost('table.md', '| | |\n| - | - |\n| a | b |\n\n| x | |\n| - | - |\n| a | b |\n'), {}, async (view) => {
      const [none, some] = await view.eval(() =>
        [...document.querySelectorAll('.md-article table')].map((t) => ({
          head: t.tHead.getBoundingClientRect().height,
          line: getComputedStyle(t.tBodies[0].rows[0].cells[0]).borderTopWidth,
          radius: getComputedStyle(t.tBodies[0].rows[0].cells[0]).borderTopLeftRadius,
        })),
      );
      assert.deepEqual(none, { head: 0, line: '1px', radius: '12px' });
      assert.ok(some.head > 20);
      assert.equal(some.line, '0px');
    });
  });

  test('an empty document: "Start writing" opens Edit with the caret in the text; what is typed is one edit', async (h) => {
    const host = mdHost('new.md', '');
    await h.use(host, {}, async (view) => {
      const box = await view.eval(() => {
        const r = document.querySelector('.md-empty').getBoundingClientRect();
        const v = document.querySelector('.md-view').getBoundingClientRect();
        return Math.abs((r.top + r.bottom) / 2 - (v.top + v.bottom) / 2);
      });
      assert.ok(box < 3, `in the middle of the panel (${box} px off)`);
      await view.page.click('.md-start-btn');
      await waitEditor(view);
      await view.page.waitForFunction(() => document.activeElement.classList.contains('ProseMirror'));
      assert.match(await view.eval(() => document.querySelector('.crepe-placeholder').dataset.placeholder), /press \//);
      await view.page.keyboard.type('Hello');
      await view.page.waitForFunction(() => document.querySelector('.ProseMirror').textContent === 'Hello');
      await view.after(700);
      assert.equal(host.text.trim(), 'Hello');
    });
  });

  test('narrow panel: the link button never covers the text of a heading', async (h) => {
    const text = '# A long title that goes over the whole width of the panel and then goes on a bit\n\n## Short\n\n' + Array.from({ length: 12 }, (_, i) => `## ${'word '.repeat(4)}${'x'.repeat(i + 1)}\n\n`).join('');
    await h.use(mdHost('narrow.md', text), { width: 220 }, async (view) => {
      let shown = 0;
      for (const heading of await view.page.$$('.md-article :is(h1, h2)')) {
        await heading.hover();
        const [hidden, covers] = await heading.evaluate((el) => {
          const button = document.querySelector('.md-head-link');
          const b = button.getBoundingClientRect();
          const range = document.createRange();
          range.selectNodeContents(el);
          return [button.hidden, [...range.getClientRects()].some((r) => r.right > b.left && r.left < b.right && r.bottom > b.top && r.top < b.bottom)];
        });
        assert.equal(covers, false);
        if (!hidden) shown++;
      }
      assert.ok(shown >= 2, `shown where there is room (${shown})`);
    });
  });

  test('a file with only a comment is not called empty; with nothing in it, it is', async (h) => {
    const host = mdHost('note.md', '<!-- secret note -->\n');
    await h.use(host, {}, async (view) => {
      const title = () => view.eval(() => document.querySelector('.md-empty .fv-state-title').textContent);
      assert.equal(await title(), 'Nothing to show in the Preview');
      assert.equal(await view.eval(() => document.querySelector('.md-start-btn')), null);
      host.text = '\n';
      host.version++;
      await view.push(host.update());
      await view.settle();
      assert.equal(await title(), 'This document is empty');
      assert.equal(await view.eval(() => document.querySelectorAll('.md-empty').length), 1);
      assert.ok(await view.eval(() => document.querySelector('.md-start-btn')));
    });
  });

  test('an empty document that cannot be edited has no button', async (h) => {
    await h.use(mdHost('new.md', '', { editState: { editable: false, reason: 'Read-only.' } }), {}, async (view) => {
      assert.match(await view.eval(() => document.querySelector('.md-empty').textContent), /This document is empty/);
      assert.equal(await view.eval(() => document.querySelector('.md-start-btn')), null);
    });
  });
});

H.suite('markdown round 2: Edit tools (0.2.3)', ({ test }) => {
  test('Insert: a new line below the block of the caret with the menu; a heading from it is written to the file', async (h) => {
    const host = mdHost('insert.md', 'First.\n\n- a\n- b\n\nLast.\n', { mode: 'wysiwyg' });
    await h.use(host, {}, async (view) => {
      await waitEditor(view);
      await view.page.waitForSelector('.md-insert-btn:not(:disabled)');
      await view.page.click('.ProseMirror li p');
      await view.page.click('.md-insert-btn');
      await view.page.waitForSelector('.milkdown-slash-menu[data-show="true"]');
      const menu = await view.eval(() => [...document.querySelectorAll('.milkdown-slash-menu .menu-group')].map((g) => [...g.querySelectorAll('h6, li > span:last-child')].map((e) => e.textContent)));
      assert.deepEqual(menu, [
        ['Text', 'Text', 'Heading 1', 'Heading 2', 'Heading 3', 'Quote', 'Dividing line'],
        ['Lists', 'Bullet list', 'Ordered list', 'Task list'],
        ['Code and tables', 'Code block', 'Table'],
        ['Callouts', 'Note callout', 'Tip callout', 'Important callout', 'Warning callout', 'Caution callout'],
        ['Footnote and formula', 'Footnote', 'Formula'],
        ['Diagrams', 'Flowchart diagram', 'Sequence diagram', 'Class diagram', 'State diagram', 'Entity diagram', 'Gantt diagram', 'Pie diagram', 'Mind map diagram'],
        ['Small headings', 'Heading 4', 'Heading 5', 'Heading 6'],
      ]);
      await view.page.keyboard.press('ArrowDown');
      await view.page.keyboard.press('ArrowDown');
      await view.page.keyboard.press('Enter');
      await view.page.keyboard.type('Title');
      await view.after(700);
      assert.equal(host.text, 'First.\n\n- a\n- b\n\n## Title\n\nLast.\n');
    });
  });

  test('contents jump, then a scroll: a click in the text keeps the view, and a drag selects text', async (h) => {
    const text = `# Top\n\n${Array.from({ length: 12 }, (_, i) => `## Part ${i + 1}\n\n${'More text.\n\n'.repeat(12)}`).join('')}`;
    await h.use(mdHost('jump.md', text, { mode: 'wysiwyg' }), {}, async (view) => {
      await waitEditor(view);
      const scrollTop = () => view.eval(() => Math.round(document.querySelector('.md-wysiwyg').scrollTop));
      await view.page.click('.md-toc-btn');
      const { mouse } = view.page;
      for (const drag of [false, true]) {
        await view.eval(() => [...document.querySelectorAll('.md-toc-row')].find((e) => e.textContent === 'Part 9').click());
        await view.after(200);
        const jumped = await scrollTop();
        const box = await view.eval(() => document.querySelector('.md-wysiwyg').getBoundingClientRect().toJSON());
        await mouse.move(box.left + box.width / 2, box.top + box.height / 2);
        await mouse.wheel({ deltaY: -1500 });
        await view.after(300);
        const before = await scrollTop();
        assert.ok(before < jumped - 1000, `scrolled away: ${jumped} -> ${before}`);
        const at = await view.eval(() => {
          const top = document.querySelector('.md-wysiwyg').getBoundingClientRect().top + 200;
          const r = [...document.querySelectorAll('.ProseMirror > p')].map((e) => e.getBoundingClientRect()).find((b) => b.top > top);
          return { x: r.left + 2, y: r.top + r.height / 2 };
        });
        await mouse.move(at.x, at.y);
        await mouse.down();
        await view.after(60);
        if (drag) await mouse.move(at.x + 40, at.y, { steps: 4 });
        await mouse.up();
        await view.after(300);
        assert.equal(await scrollTop(), before, 'the view stays');
        assert.equal(await view.eval(() => getSelection().toString().length > 2), drag);
        await view.eval(() => document.activeElement.blur());
      }
    });
  });

  test('Insert, then Escape: no edit, the same text, and the caret is back', async (h) => {
    const text = 'One.\n\n- a\n- b\n';
    const host = mdHost('esc.md', text, { mode: 'wysiwyg' });
    await h.use(host, {}, async (view) => {
      await waitEditor(view);
      const menu = (on) => view.page.waitForSelector(`.milkdown-slash-menu[data-show="${on}"]`);
      const blocks = () => view.eval(() => document.querySelectorAll('.ProseMirror > :is(p, ul)').length);
      await view.page.click('.ProseMirror > p');
      const before = await blocks();
      for (let i = 0; i < 2; i++) {
        await view.page.click('.md-insert-btn');
        await menu(true);
        await view.after(700); // longer than the wait before typing is sent
        assert.equal(host.edits.length, 0, 'nothing is sent while the menu is open');
        await view.page.keyboard.press('Escape');
        await menu(false);
        await view.after(700);
        assert.equal(await blocks(), before);
      }
      // A click beside the menu closes it too.
      await view.page.click('.md-insert-btn');
      await menu(true);
      await view.page.click('.ProseMirror li p');
      await menu(false);
      await view.after(700);
      assert.deepEqual([host.text, host.edits.length, await blocks()], [text, 0, before]);
      // Escape puts the caret back: the next letter goes into the paragraph.
      await view.page.click('.ProseMirror > p');
      await view.page.keyboard.press('End');
      await view.page.click('.md-insert-btn');
      await menu(true);
      await view.page.keyboard.press('Escape');
      await view.page.keyboard.type('X');
      await view.after(700);
      assert.equal(host.text, text.replace('One.', 'One.X'));
    });
  });

  test('Insert at the moment Edit is ready (the menu is not in the page yet), then Escape: the new line goes away', async (h) => {
    const host = mdHost('first.md', 'One.\n\nEnd.\n');
    await h.use(host, {}, async (view) => {
      await view.eval(() => {
        const button = document.querySelector('.md-insert-btn');
        const ready = new MutationObserver(() => {
          if (button.hidden || button.disabled) return;
          ready.disconnect();
          window.__menuWasThere = !!document.querySelector('.milkdown-slash-menu');
          button.click();
        });
        ready.observe(button, { attributes: true });
      });
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForSelector('.milkdown-slash-menu[data-show="true"]');
      assert.equal(await view.eval(() => window.__menuWasThere), false);
      const lines = () => view.eval(() => document.querySelectorAll('.ProseMirror > p').length);
      assert.equal(await lines(), 3);
      await view.page.keyboard.press('Escape');
      await view.page.waitForSelector('.milkdown-slash-menu[data-show="false"]');
      await view.settle();
      assert.equal(await lines(), 2);
      assert.equal(host.edits.length, 0);
    });
  });

  test('Insert, then a click on "Text" keeps the new line; text typed before Insert is sent', async (h) => {
    const host = mdHost('text.md', 'One.\n\nEnd.\n', { mode: 'wysiwyg' });
    await h.use(host, {}, async (view) => {
      await waitEditor(view);
      await view.page.click('.ProseMirror > p');
      await view.page.keyboard.press('End');
      await view.page.keyboard.type('two');
      await view.page.click('.md-insert-btn');
      await view.page.waitForSelector('.milkdown-slash-menu[data-show="true"]');
      await view.after(700);
      assert.equal(host.text, 'One.two\n\nEnd.\n');
      await view.page.click('.milkdown-slash-menu li[data-index="0"]');
      await view.after(100);
      assert.equal(await view.eval(() => document.querySelectorAll('.ProseMirror > :is(p, ul)').length), 3);
      await view.page.keyboard.type('new');
      await view.after(700);
      assert.equal(host.text, 'One.two\n\nnew\n\nEnd.\n');
    });
  });

  const openInsert = async (view) => {
    await view.page.click('.ProseMirror > p');
    await view.page.keyboard.press('End');
    await view.page.click('.md-insert-btn');
    await view.page.waitForSelector('.milkdown-slash-menu[data-show="true"]');
  };
  const scrollTop = (view) => view.eval(() => document.querySelector('.md-wysiwyg').scrollTop);

  test('a click in the text and one on Insert while the page is busy: the line comes after the clicked text', async (h) => {
    await h.use(mdHost('busy.md', '# Plan\n\nText.\n', { mode: 'wysiwyg' }), { height: 500 }, async (view) => {
      const p = view.page;
      await p.waitForSelector('.md-insert-btn:not(:disabled)');
      await view.after(300);
      await p.click('.md-wysiwyg .ProseMirror h1');
      const [text, button] = await view.eval(() => ['.md-wysiwyg .ProseMirror p', '.md-insert-btn'].map((s) => {
        const r = document.querySelector(s).getBoundingClientRect();
        return [r.left + r.width / 2, r.top + r.height / 2];
      }));
      // Both clicks wait: the browser tells of the new selection only after the second one.
      await view.eval(() => void setTimeout(() => { const t = performance.now(); while (performance.now() - t < 600); }, 30));
      await view.after(60);
      await Promise.all([p.mouse.click(...text), p.mouse.click(...button)]);
      await p.waitForSelector('.milkdown-slash-menu[data-show="true"]');
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.ProseMirror > h1, .ProseMirror > p')].map((e) => e.textContent)), ['Plan', 'Text.', '']);
    });
  });

  test('the Insert menu closes when the focus goes elsewhere: Enter and the arrow keys work there and the file stays the same', async (h) => {
    const host = mdHost('leave.md', LONG, { mode: 'wysiwyg' });
    await h.use(host, {}, async (view) => {
      await waitEditor(view);
      const keys = async (...list) => { for (const key of list) await view.page.keyboard.press(key); };
      const closed = async (what) => {
        await view.after(700);
        assert.equal(await view.eval(() => document.querySelector('.milkdown-slash-menu').dataset.show), 'false', what);
        assert.deepEqual([host.text === LONG, host.edits.length], [true, 0], what);
      };
      await openInsert(view);
      await view.page.click('.md-toc-btn');
      await view.page.keyboard.type('export p');
      await keys('Enter');
      assert.ok((await scrollTop(view)) > 500, 'Enter in the search goes to the heading');
      await closed('contents');
      await view.page.click('.md-toc-btn');

      await openInsert(view);
      const wide = () => view.eval(() => document.querySelector('.md-width-btn').getAttribute('aria-pressed'));
      const before = await wide();
      await view.page.click('.md-width-btn');
      await keys('Enter');
      assert.equal(await wide(), before, 'Enter pressed the button again');
      await closed('Full width');

      await openInsert(view);
      const box = await view.eval(() => document.querySelector('.md-wysiwyg').getBoundingClientRect().toJSON());
      await view.page.mouse.click(box.left + 5, box.top + box.height / 2);
      await keys('ArrowDown', 'Enter');
      await closed('beside the page');

      await openInsert(view);
      await view.page.click('.md-mode-btn[data-mode="preview"]');
      await view.page.waitForSelector('.md-article h1');
      await closed('Preview');
      await view.page.click('.md-article p');
      const top = await view.eval(() => document.querySelector('.md-view').scrollTop);
      await keys('ArrowDown', 'ArrowDown', 'ArrowDown');
      await view.after(300);
      assert.ok((await view.eval(() => document.querySelector('.md-view').scrollTop)) > top, 'the arrow keys scroll the Preview');
    });
  });

  test('Insert after a jump with the contents adds the block at that heading', async (h) => {
    const host = mdHost('jump.md', LONG, { mode: 'wysiwyg' });
    await h.use(host, {}, async (view) => {
      await waitEditor(view);
      await view.page.click('.md-toc-btn');
      await view.page.keyboard.type('export p');
      await view.page.keyboard.press('Enter');
      await view.after(200);
      const top = await scrollTop(view);
      await view.page.click('.md-insert-btn');
      await view.page.waitForSelector('.milkdown-slash-menu[data-show="true"]');
      assert.ok(Math.abs((await scrollTop(view)) - top) < 100, 'the page stays there');
      await view.page.keyboard.press('Enter');
      await view.page.keyboard.type('NN');
      await view.after(700);
      assert.equal(host.text, LONG.replace('### Export Payments\n\n', '### Export Payments\n\nNN\n\n'));
    });
  });

  test('a change from outside while the Insert menu is open: the menu closes and the next letter goes to the old caret', async (h) => {
    const host = mdHost('outside.md', '# T\n\nFirst.\n\n- one\n- two\n\nLast.\n', { mode: 'wysiwyg' });
    await h.use(host, {}, async (view) => {
      await waitEditor(view);
      await openInsert(view);
      host.text = host.text.replace('Last.', 'Changed.');
      host.version++;
      await view.push(host.update());
      await view.settle();
      await view.after(200);
      assert.equal(await view.eval(() => document.querySelector('.milkdown-slash-menu').dataset.show), 'false');
      await view.page.keyboard.type('Z');
      await view.after(700);
      assert.equal(host.text, '# T\n\nFirst.Z\n\n- one\n- two\n\nChanged.\n');
    });
  });

  test('the Insert menu opens at its first entry, and its key hints have no box of the VS Code default style', async (h) => {
    await h.use(mdHost('menu.md', 'One.\n', { mode: 'wysiwyg' }), {}, async (view) => {
      await waitEditor(view);
      await view.eval(() => {
        const style = document.createElement('style'); // as the default style that VS Code puts first into a webview
        style.textContent = 'kbd { background-color: red; border: 1px solid red; border-radius: 3px; box-shadow: inset 0 -1px 0 red; padding: 1px 3px; }';
        style.nonce = document.querySelector('[nonce]')?.nonce ?? '';
        document.head.prepend(style);
      });
      const top = () => view.eval(() => document.querySelector('.milkdown-slash-menu .menu-groups').scrollTop);
      await openInsert(view);
      const kbd = await view.eval(() => { const s = getComputedStyle(document.querySelector('.menu-group kbd')); return [s.backgroundColor, s.borderTopWidth, s.borderTopLeftRadius, s.boxShadow, s.paddingLeft]; });
      assert.deepEqual(kbd, ['rgba(0, 0, 0, 0)', '0px', '0px', 'none', '0px']);
      for (let i = 0; i < 20; i++) await view.page.keyboard.press('ArrowDown');
      await view.after(500); // it scrolls smoothly
      assert.ok((await top()) > 0);
      await view.page.keyboard.press('Escape');
      await openInsert(view);
      await view.after(100);
      assert.equal(await top(), 0);
      await view.page.keyboard.press('Escape');
      // The same for the "/" key.
      const slash = async () => {
        await view.page.click('.ProseMirror > p');
        await view.page.keyboard.press('End');
        await view.after(100);
        await view.page.keyboard.press('Enter');
        await view.page.keyboard.type('/');
        await view.page.waitForSelector('.milkdown-slash-menu[data-show="true"]');
      };
      await slash();
      for (let i = 0; i < 20; i++) await view.page.keyboard.press('ArrowDown');
      await view.after(500);
      await view.page.keyboard.press('Escape');
      await slash();
      await view.after(100);
      assert.equal(await top(), 0);
    });
  });

  test('Insert is only in Edit, and off while the file cannot be changed', async (h) => {
    await h.use(mdHost('a.md', 'Text.\n'), {}, async (view) => {
      assert.equal(await view.eval(() => document.querySelector('.md-insert-btn').hidden), true);
    });
    const readonly = { editable: true, kinds: [], code: 'fidelity', reason: 'Would change.', canEditAnyway: { title: 'Would change', details: [] } };
    await h.use(mdHost('a.md', 'Text.\n', { mode: 'wysiwyg', editState: readonly }), {}, async (view) => {
      await waitEditor(view);
      assert.deepEqual(await view.eval(() => { const b = document.querySelector('.md-insert-btn'); return [b.hidden, b.disabled]; }), [false, true]);
    });
  });

  test('code in Edit has the colours of the Preview; they follow the typing and change neither the page nor the file', async (h) => {
    const host = mdHost('code.md', CODE);
    await h.use(host, {}, async (view) => {
      const inPreview = await view.eval(() => [...document.querySelectorAll('.md-article .hljs-keyword')].map((e) => e.textContent));
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await waitEditor(view);
      await view.page.waitForFunction(() => CSS.highlights.get('md-code-keyword')?.size);
      const now = await painted(view);
      assert.deepEqual(now.keyword, inPreview);
      assert.deepEqual(now.number, ['42']);
      assert.deepEqual(now.comment, ['// why']);
      assert.equal(await view.eval(() => document.querySelector('.ProseMirror pre code').children.length), 0, 'no element in the code');
      assert.equal(host.edits.length, 0);
      await view.eval(() => {
        const range = document.createRange();
        range.setStart(document.querySelector('.ProseMirror pre code').firstChild, 0);
        document.querySelector('.ProseMirror').focus();
        getSelection().removeAllRanges();
        getSelection().addRange(range);
      });
      await view.page.keyboard.type('let x = 7;');
      await view.page.waitForFunction(() => [...(CSS.highlights.get('md-code-number') ?? [])].map(String).join() === '7,42');
      await view.after(700);
      assert.equal(host.text, CODE.replace('const answer', 'let x = 7;const answer'));
      await view.page.click('.md-mode-btn[data-mode="preview"]');
      await view.settle();
    });
  });

  test('code colours cost no typing speed: a long block has none, of many blocks only those near the view have them', async (h) => {
    const code = (n, k = 0) => Array.from({ length: n }, (_, i) => `const value${k}_${i} = compute('a${i}', ${i}, { flag: true }); // note ${i}\n`).join('');
    const fence = (lang, text) => `\`\`\`${lang}\n${text}\`\`\`\n\n`;
    /** The median time of a key until the next frame, in a paragraph and in the code. */
    const keys = async (lang, blocks) => {
      let out = [];
      await h.use(mdHost('perf.md', `Text here.\n\n${blocks.map((n, k) => fence(lang, code(n, k))).join('')}End.\n`, { mode: 'wysiwyg' }), { width: 900, height: 700 }, async (view) => {
        await waitEditor(view);
        await view.after(600);
        for (const at of ['.ProseMirror > p', '.ProseMirror pre code']) {
          await view.page.click(at, { offset: { x: 60, y: 10 } });
          const times = [];
          for (let i = 0; i < 7; i++) {
            const start = performance.now();
            await view.page.keyboard.type('z');
            await view.eval(() => new Promise((done) => requestAnimationFrame(() => setTimeout(done))));
            times.push(performance.now() - start);
            await view.after(180); // the colours come again between two keys
          }
          out.push(times.sort((a, b) => a - b)[3]);
        }
      });
      return out;
    };
    for (const blocks of [[300], [1500], Array(20).fill(15)]) {
      // A busy machine can slow down one of the two measurements: a real slowdown shows in all 3 tries.
      for (let tries = 1; ; tries++) {
        const plain = await keys('nolang', blocks);
        const js = await keys('js', blocks);
        const result = `${blocks.length} x ${blocks[0]} lines: a key in the text / in the code ${js.map(Math.round)} ms, without a language ${plain.map(Math.round)} ms`;
        console.log(result);
        if (js.every((ms, i) => ms < plain[i] * 1.5 + 25 * H.SLOWED)) break;
        assert.ok(tries < 3, result);
      }
    }
    await h.use(mdHost('many.md', Array.from({ length: 30 }, (_, k) => fence('js', code(15, k))).join(''), { mode: 'wysiwyg' }), { width: 900, height: 700 }, async (view) => {
      await waitEditor(view);
      const numbers = () => view.eval(() => [...(CSS.highlights.get('md-code-comment') ?? [])].map((r) => [...document.querySelectorAll('.ProseMirror pre')].indexOf(r.startContainer.parentElement.closest('pre'))));
      await view.page.waitForFunction(() => CSS.highlights.get('md-code-comment')?.size);
      const first = await numbers();
      assert.ok(first.includes(0) && !first.includes(29), 'the first blocks');
      await view.eval(() => document.querySelector('.md-wysiwyg').scrollTo(0, 1e6));
      await view.page.waitForFunction(() => [...CSS.highlights.get('md-code-comment')].some((r) => !r.startContainer.parentElement.closest('pre').nextElementSibling));
      assert.equal((await numbers()).includes(0), false, 'the first block is far away now');
    });
  }, { timeout: 180000 });

  test('the tools with only an icon say what they do', async (h) => {
    await h.use(mdHost('t.md', 'Text.\n\n| a | b |\n| - | - |\n| 1 | 2 |\n', { mode: 'wysiwyg' }), {}, async (view) => {
      await waitEditor(view);
      const box = await view.eval(() => { const r = document.querySelector('.ProseMirror td').getBoundingClientRect(); return { x: r.x + 8, y: r.y + 8 }; });
      await view.page.mouse.move(box.x, box.y);
      await view.page.mouse.move(box.x + 3, box.y + 3);
      const handle = await view.page.waitForSelector('[data-role="col-drag-handle"][data-show="true"]');
      await handle.click();
      await view.page.waitForSelector('[data-role="col-drag-handle"] .button-group[data-show="true"]');
      const buttons = await view.page.$$('.milkdown-table-block button');
      const names = await Promise.all(buttons.map(async (button) => (await view.page.accessibility.snapshot({ root: button, interestingOnly: false }))?.name));
      assert.deepEqual(names.slice(0, 4), ['Align left', 'Align centre', 'Align right', 'Delete column'], 'the pointer was on none of them');
      assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.milkdown-table-block button')].map((b) => b.querySelector('svg').getAttribute('aria-label'))), [...names.slice(0, 4), 'Delete row', 'Add a row here', 'Add a column here']);
      await buttons[1].hover();
      assert.equal(await buttons[1].evaluate((b) => b.title), 'Align centre');
      assert.equal(await view.eval(() => getComputedStyle(document.querySelector('.selectedCell'), '::after').zIndex), '-1', 'the tint is under the text');
    });
  });
});
