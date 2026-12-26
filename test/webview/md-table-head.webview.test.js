// Markdown Preview (0.2.2): the header row of a table stays at the top of the view while the reader scrolls through that table,
// in small and large files (content-visibility), and nothing the reader is taken to ends under it.
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const THEMES = ['light', 'dark', 'hc', 'hcl'];
/** A table of `rows` rows; `more` is added to every cell. */
const table = (rows, name, cols = 3, more = '') =>
  [`| ${Array.from({ length: cols }, (_, c) => `${name} head ${c}${more}`).join(' | ')} |`, `|${' --- |'.repeat(cols)}`]
    .concat(Array.from({ length: rows }, (_, r) => `| ${Array.from({ length: cols }, (_, c) => `${name} r${r} c${c}${more}`).join(' | ')} |`))
    .join('\n');
const before = (text, prefix) => text.replace(/^/gm, prefix);
const tail = Array.from({ length: 60 }, (_, i) => `Tail ${i}.`).join('\n\n');
const links = '[row](#row) [first](#first) [last](#last) [head](#head) [after](#after)';
const anchors = (text) =>
  text
    .replace('Main r40 c0', '<a id="row"></a>Main r40 c0 [site](https://example.com/40)')
    .replace('Main r0 c0', '<a id="first"></a>Main r0 c0')
    .replace('Main r99 c0', '<a id="last"></a>Main r99 c0')
    .replace('Main head 1', '<a id="head"></a>Main head 1');
const DOC = `# Top

${links}

${anchors(table(100, 'Main'))}

## After

${table(60, 'Wide', 14, ' some words')}

- item

${before(table(60, 'List'), '  ')}

${before(table(60, 'Quote'), '> ')}

<details open><summary>More</summary>

${table(60, 'Details')}

</details>

<div dir="rtl">

${table(60, 'Rtl')}

</div>

${tail}
`;
/** Over the limit of a large file (300,000 characters of HTML), most of it after the tables or before them. */
const filler = Array.from({ length: 700 }, (_, i) => `Filler ${i}. ${'Words of a long paragraph. '.repeat(18)}`).join('\n\n');
const DOCS = { small: DOC, large: `${DOC}\n${filler}\n`, 'large, tables at the end': DOC.replace('# Top\n', `# Top\n\n${links}\n\n${filler}\n`) };
const NAMES = ['Main', 'Wide', 'List', 'Quote', 'Details', 'Rtl'];

const settle = async (view) => {
  await view.settle();
  await new Promise((r) => setTimeout(r, 60));
};
/** The page code of all measures: the table whose first header cell starts with `name`, px from the top of the view. */
const measure = (view, name) =>
  view.eval((name) => {
    const v = document.querySelector('.md-view').getBoundingClientRect();
    const t = [...document.querySelectorAll('.md-article table')].find((t) => t.tHead?.textContent.trim().startsWith(name));
    const box = t.getBoundingClientRect();
    const head = t.tHead.getBoundingClientRect();
    const row = [...t.tBodies[0].rows].find((r) => r.getBoundingClientRect().top >= v.top + head.height) ?? t.tBodies[0].rows[0];
    return {
      table: box.top - v.top,
      bottom: box.bottom - v.top,
      head: head.top - v.top,
      height: head.height,
      sideways: Math.max(...[...t.tHead.rows[0].cells].map((c, i) => Math.abs(c.getBoundingClientRect().left - row.cells[i].getBoundingClientRect().left))),
      ownScroll: t.scrollHeight - t.clientHeight,
      wide: t.scrollWidth > t.clientWidth,
    };
  }, name);
/** A large file is built bit by bit: until all its tables are there. */
const built = (view) => view.page.waitForFunction((n) => document.querySelectorAll('.md-article table').length >= n, { timeout: 20000 }, NAMES.length);
/** Scrolls so that the top of the table is `y` px below the top of the view (again while a large file gets its real heights). */
const tableAt = async (view, name, y) => {
  for (let i = 0; i < 4; i++) {
    const m = await measure(view, name);
    if (i && Math.abs(m.table - y) < 1) return m;
    await view.eval((d) => (document.querySelector('.md-view').scrollTop += d), m.table - y);
    await settle(view);
  }
  return measure(view, name);
};
const near = (a, b, what, by = 1) => assert.ok(Math.abs(a - b) <= by, `${what}: ${a}, expected ${b}`);
const follow = async (view, text) => {
  await view.eval((text) => {
    const a = [...document.querySelectorAll('.md-article a')].find((e) => e.textContent.trim() === text);
    a.focus({ preventScroll: true });
    a.click();
  }, text);
  await new Promise((r) => setTimeout(r, 300));
  await view.settle();
};
/** Where the first element with this text starts, and the bottom of the header over it (px from the top of the view). */
const cell = (view, selector) =>
  view.eval((selector) => {
    const v = document.querySelector('.md-view').getBoundingClientRect();
    const el = document.querySelector(selector);
    const t = el.closest('table');
    return { y: el.closest('tr').getBoundingClientRect().top - v.top, head: t.tHead.getBoundingClientRect().bottom - v.top, headTop: t.tHead.getBoundingClientRect().top - v.top, table: t.getBoundingClientRect().top - v.top, height: v.height };
  }, selector);
const press = async (view, ...keys) => {
  const main = keys.pop();
  for (const k of keys) await view.page.keyboard.down(k);
  await view.page.keyboard.press(main);
  for (const k of keys.reverse()) await view.page.keyboard.up(k);
  await new Promise((r) => setTimeout(r, 120));
  await view.settle();
};
const find = async (view, text) => {
  await press(view, 'Control', 'f');
  await view.page.keyboard.type(text);
  await new Promise((r) => setTimeout(r, 400));
  await view.settle();
};
/** The current match: its text's place in the view, and the bottom of the header of its table when it is in the body. */
const match = (view) =>
  view.eval(() => {
    const v = document.querySelector('.md-view').getBoundingClientRect();
    const range = [...CSS.highlights.get('md-find-current')][0];
    const r = range.getBoundingClientRect();
    const el = range.startContainer.parentElement;
    const head = el.closest('tbody') && el.closest('table').tHead.getBoundingClientRect();
    return { row: el.closest('tr').textContent.trim(), top: r.top - v.top, bottom: r.bottom - v.top, head: head ? head.bottom - v.top : 0, height: v.height, table: el.closest('table').getBoundingClientRect().top - v.top };
  });

H.suite('markdown: the header of a table stays in view', ({ test }) => {
  for (const [size, text] of Object.entries(DOCS)) {
    test(`${size} file: in the middle of every table, also at 150 % zoom; at its start and end the header is in its place`, async (h) => {
      await h.use(mdHost('t.md', text), { width: 900, height: 600 }, async (view) => {
        await built(view);
        assert.equal(await view.eval(() => document.querySelector('.md-article').classList.contains('md-large')), size !== 'small');
        for (const zoom of [1, 1.5]) {
          if (zoom > 1) {
            for (let i = 0; i < 3; i++) await press(view, 'Control', '=');
            await new Promise((r) => setTimeout(r, 1100)); // the zoom holds its place for a second
          }
          for (const name of NAMES) {
            const what = `${name} at ${zoom}`;
            const start = await tableAt(view, name, 60);
            near(start.head, start.table, `${what}, above the top of the view nothing moves`);
            for (const y of [-300, -701.5]) {
              const m = await tableAt(view, name, y);
              near(m.head, 0, `${what}, ${y}`);
              near(m.sideways, 0, `${what}: the columns of the header and the rows`);
              assert.equal(m.ownScroll, 0, `${what}: no scroll bar of its own`);
              assert.equal(m.wide, name === 'Wide', `${what}: wide`);
            }
            const m = await tableAt(view, name, -(start.bottom - start.table - 10));
            near(m.head + m.height, m.bottom, `${what}, the end of the table takes the header away`, 3);
          }
        }
      });
    });
  }

  test('a wide table: its header goes sideways with it', async (h) => {
    await h.use(mdHost('t.md', DOC), { width: 700, height: 500 }, async (view) => {
      await tableAt(view, 'Wide', -400);
      await view.eval(() => ([...document.querySelectorAll('.md-article table')][1].scrollLeft = 333));
      await settle(view);
      const m = await measure(view, 'Wide');
      near(m.head, 0, 'header');
      near(m.sideways, 0, 'columns');
    });
  });

  for (const size of ['small', 'large, tables at the end']) {
    test(`${size}: a jump to a row ends below the header, a jump to the header or a heading at its own place`, async (h) => {
      await h.use(mdHost('t.md', DOCS[size]), { width: 900, height: 600 }, async (view) => {
        for (const id of ['row', 'first', 'last', 'head', 'row']) {
          await follow(view, id);
          const at = await cell(view, `#user-content-${id}`);
          if (id === 'head') {
            near(at.headTop, at.table, 'the header at its own place');
            assert.ok(at.table >= -1 && at.table <= 17, `in view: ${at.table}`);
          } else {
            assert.ok(at.y >= at.head - 1, `${id}: the row at ${at.y}, the header down to ${at.head}`);
            assert.ok(at.y <= at.head + 20, `${id}: just below the header (${at.y}, ${at.head})`);
          }
          await view.eval(() => (document.querySelector('.md-view').scrollTop += 900));
          await settle(view);
        }
        await follow(view, 'after');
        near(await view.eval(() => document.querySelector('#user-content-after').getBoundingClientRect().top - document.querySelector('.md-view').getBoundingClientRect().top), 16, 'the heading after the table');
      });
    });

    test(`${size}: matches of Find are never under the header`, async (h) => {
      await h.use(mdHost('t.md', DOCS[size]), { width: 900, height: 600 }, async (view) => {
        await built(view);
        const row = await view.eval(() => document.querySelector('.md-article table').tBodies[0].rows[1].getBoundingClientRect().height);
        await tableAt(view, 'Main', -15 * row); // no row is half under the header
        const top = await view.eval(() => document.querySelector('.md-view').scrollTop);
        await find(view, 'Main');
        let m = await match(view);
        near(await view.eval(() => document.querySelector('.md-view').scrollTop), top, 'the first match is one in view: the page stays');
        assert.ok(m.top >= m.head - 1 && m.bottom <= m.height, `the first match is below the header: ${JSON.stringify(m)}`);
        for (let i = 0; i < 26; i++) {
          await press(view, 'Shift', 'F3');
          m = await match(view);
          assert.ok(m.top >= m.head - 1 && m.bottom <= m.height, `step ${i}: ${JSON.stringify(m)}`);
        }
        await find(view, 'Main r90 c1'); // far from the view, in a block that may have only an estimated height
        m = await match(view);
        assert.ok(m.top >= m.head - 1 && m.bottom <= m.height, `a far row: ${JSON.stringify(m)}`);
        // the header itself: shown at its place, not in the header that moved along
        await find(view, 'Main head');
        m = await match(view);
        assert.match(m.row, /head 0/);
        assert.ok(m.table >= -1 && m.top >= 0 && m.bottom <= m.height, `the header at its place: ${JSON.stringify(m)}`);
      });
    });
  }

  test('Tab to a link that is under the header brings it out, with its focus ring', async (h) => {
    await h.use(mdHost('t.md', DOC), { width: 900, height: 600 }, async (view) => {
      const at = await cell(view, '#user-content-row');
      await view.eval((y) => (document.querySelector('.md-view').scrollTop += y - 5), at.y);
      await settle(view);
      await view.eval(() => document.querySelector('a[href="#after"]').focus({ preventScroll: true }));
      await press(view, 'Tab');
      const { head } = await cell(view, '#user-content-row');
      const link = await view.eval(() => ({ text: document.activeElement.textContent.trim(), y: document.activeElement.getBoundingClientRect().top - document.querySelector('.md-view').getBoundingClientRect().top }));
      assert.equal(link.text, 'site');
      assert.ok(link.y >= head + 3 && link.y < 560, `the link at ${link.y}, the header down to ${head}`);
    });
  });

  test('Tab to the buttons of a long code block does not move the text while a table is near', async (h) => {
    const code = Array.from({ length: 60 }, (_, i) => `line ${i} ${i % 5 ? '' : 'long words of a line that does not fit '.repeat(12)}`).join('\n');
    for (const cell of ['', '<br>two<br>three<br>four']) {
      await h.use(mdHost('t.md', `\`\`\`js\n${code}\n\`\`\`\n\n${table(60, 'Main', 3, cell)}\n\n${tail}\n`), { width: 900, height: 600 }, async (view) => {
        await tableAt(view, 'Main', 300);
        const top = () => view.eval(() => document.querySelector('.md-view').scrollTop);
        assert.ok((await view.eval(() => parseFloat(getComputedStyle(document.querySelector('.md-view')).scrollPaddingTop))) > 30);
        await view.eval(() => document.querySelector('.md-article .md-code-block pre').focus({ preventScroll: true }));
        const start = await top();
        for (const label of ['Wrap long lines', 'Copy code']) {
          await view.page.keyboard.press('Tab');
          assert.equal(await view.eval(() => document.activeElement.getAttribute('aria-label')), label);
          assert.equal(await top(), start);
        }
      });
    }
  });

  test('Back after a jump: the same place; the focus on a row that shows, not on the header', async (h) => {
    await h.use(mdHost('t.md', DOC), { width: 900, height: 600 }, async (view) => {
      await tableAt(view, 'Main', -1000);
      const top = await view.eval(() => document.querySelector('.md-view').scrollTop);
      await follow(view, 'after');
      await press(view, 'Alt', 'ArrowLeft');
      near(await view.eval(() => document.querySelector('.md-view').scrollTop), top, 'scroll');
      const m = await measure(view, 'Main');
      near(m.head, 0, 'header');
      const focus = await view.eval(() => ({ body: !!document.activeElement.closest('tbody'), y: document.activeElement.getBoundingClientRect().top - document.querySelector('.md-view').getBoundingClientRect().top }));
      assert.ok(focus.body && focus.y >= m.height - 2, JSON.stringify({ focus, m }));
    });
  });

  test('the page zoom keeps the row at the top', async (h) => {
    await h.use(mdHost('t.md', DOC), { width: 900, height: 600 }, async (view) => {
      await tableAt(view, 'Main', -1500);
      const first = () =>
        view.eval(() => {
          const y = document.querySelector('.md-view').getBoundingClientRect().top;
          return [...document.querySelectorAll('.md-article table')][0].tBodies[0].rows.length && [...[...document.querySelectorAll('.md-article table')][0].tBodies[0].rows].findIndex((r) => r.getBoundingClientRect().bottom > y);
        });
      const row = await first();
      for (const key of ['=', '=', '-', '-', '-']) {
        await press(view, 'Control', key);
        near(await first(), row, `row after ${key}`);
        near((await measure(view, 'Main')).head, 0, 'header');
      }
      // The rows start under the header, the top of the view is still in the header row
      await tableAt(view, 'Main', -10);
      await press(view, 'Control', '=');
      const m = await measure(view, 'Main');
      assert.ok(m.table < 0 && m.table > -30, `the table stays at the top: ${m.table}`);
    });
  });

  test('an update: more rows and a higher header', async (h) => {
    const host = mdHost('t.md', DOC);
    await h.use(host, { width: 900, height: 600 }, async (view) => {
      await tableAt(view, 'Main', -300);
      host.text = DOC.replace('Main head 0', 'Main head 0<br>two<br>lines').replace('\n\n## After', `\n${table(50, 'New').split('\n').slice(2).join('\n')}\n\n## After`);
      host.version++;
      await view.push(host.update());
      await settle(view);
      const m = await tableAt(view, 'Main', -4000);
      near(m.head, 0, 'header');
      assert.ok(m.height > 60, `three lines: ${m.height}`);
      assert.ok(m.bottom > 1000);
    });
  });

  test('a header that would cover much of a low panel stays in its place, and comes along again in a higher panel', async (h) => {
    await h.use(mdHost('t.md', DOC.replace('Main head 0', 'Main head 0<br>2<br>3<br>4<br>5')), { width: 900, height: 280 }, async (view) => {
      const m = await tableAt(view, 'Main', -400);
      near(m.head, m.table, 'low panel');
      await view.page.setViewport({ width: 900, height: 700 });
      await settle(view);
      near((await tableAt(view, 'Main', -400)).head, 0, 'high panel');
    });
  });

  test('the header of HTML tables with a caption or joined cells, and of front matter, stays in its place', async (h) => {
    const rows = '<tr><td>1</td><td>2</td></tr>'.repeat(60);
    const html = (id, inner) => `<table id="${id}">${inner}</table>\n\n`;
    const doc = `---\ntitle: x\n---\n\n${html('cap', `<caption>C</caption><thead><tr><th>a</th><th>b</th></tr></thead><tbody>${rows}</tbody>`)}${html('span', `<thead><tr><th colspan="2">a</th></tr></thead><tbody>${rows}</tbody>`)}${html('nohead', `<tbody>${rows}</tbody>`)}${html('plain', `<thead><tr><th>a</th><th>b</th></tr></thead><tbody>${rows}</tbody>`)}${tail}`;
    await h.use(mdHost('t.md', doc), { width: 900, height: 600 }, async (view) => {
      await settle(view);
      const o = {};
      for (let i = 0; i < 5; i++) {
        await view.eval((i) => document.querySelectorAll('.md-article table')[i].scrollIntoView(), i);
        await settle(view);
        const [name, value] = await view.eval((i) => {
          const t = document.querySelectorAll('.md-article table')[i];
          return [t.id.replace('user-content-', '') || 'front', [getComputedStyle(t).borderCollapse, t.tHead ? t.tHead.getAnimations().length : 0].join()];
        }, i);
        o[name] = value;
      }
      assert.deepEqual(o, { front: 'separate,0', cap: 'separate,0', span: 'separate,0', nohead: 'separate,0', plain: 'separate,1' });
    });
  });

  // Every row a reader pages over is fully shown below the header at one of the stops (the first page starts above the table too).
  for (const [height, lines, above] of [[640, 5, 0], [640, 5, 11], [340, 2, 0], [340, 1, 5]]) {
    for (const keys of [['PageDown', 'PageUp'], ['Space', 'Shift+Space']]) {
      test(`${keys.join(', ')}: no row is passed over (view ${height} px, header of ${lines} lines, ${above} lines above the table)`, async (h) => {
        const doc = `${'Text.\n\n'.repeat(above)}${table(120, 'Main').replace('Main head 0', 'Main head 0' + '<br>x'.repeat(lines - 1))}\n\n${tail}`;
        await h.use(mdHost('t.md', doc), { width: 700, height }, async (view) => {
          const shown = () =>
            view.eval(() => {
              const v = document.querySelector('.md-view').getBoundingClientRect();
              const t = document.querySelector('.md-article table');
              const top = Math.max(v.top, t.tHead.getBoundingClientRect().bottom);
              return [...t.tBodies[0].rows].flatMap((r, i) => (r.getBoundingClientRect().top >= top - 1 && r.getBoundingClientRect().bottom <= v.bottom + 1 ? [i] : []));
            });
          for (const key of keys) {
            const seen = new Set(await shown());
            for (let i = 0; i < 7; i++) {
              await press(view, ...key.split('+'));
              await new Promise((r) => setTimeout(r, 500)); // a page scrolls smoothly
              for (const r of await shown()) seen.add(r);
            }
            const all = [...seen].sort((a, b) => a - b);
            assert.ok(all.length > 25, `${key}: ${all.length} rows`);
            const lost = Array.from({ length: all.at(-1) - all[0] }, (_, i) => all[0] + i).filter((r) => !seen.has(r));
            assert.deepEqual(lost, [], `${key}: rows never shown`);
          }
        });
      });
    }
  }

  test('the room for the header is there only while a table is near the top', async (h) => {
    await h.use(mdHost('t.md', DOC), { width: 900, height: 600 }, async (view) => {
      const room = () => view.eval(() => parseFloat(getComputedStyle(document.querySelector('.md-view')).scrollPaddingTop));
      const m = await tableAt(view, 'Main', -300);
      assert.ok((await room()) >= m.height, 'in a table');
      await view.eval(() => (document.querySelector('.md-view').scrollTop = 1e6));
      await settle(view);
      assert.equal(await room(), 16, 'after the tables');
    });
  });

  // The room was a CSS variable on the view: every element of the article got its style again when a table came near (20-90 ms).
  test('the room is set only on the buttons of the code block that has the focus, also on a block that comes later', async (h) => {
    const host = mdHost('t.md', `\`\`\`js\none\n\`\`\`\n\n${DOC}`);
    await h.use(host, { width: 900, height: 600 }, async (view) => {
      const rooms = (focus) => view.eval((focus) => {
        document.querySelectorAll('.md-copy-button')[focus]?.focus({ preventScroll: true });
        const v = document.querySelector('.md-view');
        const of = (el) => getComputedStyle(el).getPropertyValue('--md-room').trim();
        return { view: getComputedStyle(v).scrollPaddingTop, article: of(document.querySelector('.md-article')), text: of(document.querySelector('.md-article h1')), tools: [...document.querySelectorAll('.md-code-tools')].map(of) };
      }, focus);
      await tableAt(view, 'Main', -300);
      assert.deepEqual((await rooms(-1)).tools, [''], 'scrolling changes no code block');
      const one = await rooms(0);
      assert.ok(parseFloat(one.view) > 30);
      assert.deepEqual(one, { view: one.view, article: '', text: '', tools: [one.view] });
      host.text += '\n```js\ntwo\n```\n';
      host.version++;
      await view.push(host.update());
      await settle(view);
      await new Promise((r) => setTimeout(r, 300));
      assert.deepEqual((await rooms(1)).tools, [one.view, one.view]);
    });
  });

  test('an image above that loads late: the rows stay where they are', async (h) => {
    let load;
    const wait = new Promise((r) => (load = r));
    const before = async (page) => {
      await page.setRequestInterception(true);
      page.on('request', async (r) => {
        if (!r.url().includes('slow.svg')) return r.continue();
        await wait;
        return r.respond({ status: 200, contentType: 'image/svg+xml', body: '<svg xmlns="http://www.w3.org/2000/svg" width="300" height="400"/>' });
      });
    };
    await h.use(mdHost('t.md', `![p](slow.svg)\n\n${table(200, 'Main')}\n\n${tail}`), { width: 900, height: 600, before }, async (view) => {
      await view.page.mouse.move(400, 300);
      await view.page.mouse.wheel({ deltaY: 2000 });
      await new Promise((r) => setTimeout(r, 1300)); // the page held its place after the load
      const was = await cell(view, 'tbody tr:nth-child(60) td');
      load();
      await view.page.waitForFunction(() => document.querySelector('.md-article img').getBoundingClientRect().height > 300);
      await settle(view);
      near((await cell(view, 'tbody tr:nth-child(60) td')).y, was.y, 'row 60');
    });
  });

  test('back in the window: a link that has the focus in a row far away does not move the page', async (h) => {
    await h.use(mdHost('t.md', DOC), { width: 900, height: 600 }, async (view) => {
      await view.page.bringToFront();
      const at = await cell(view, '#user-content-row');
      await view.eval((y) => (document.querySelector('.md-view').scrollTop += y - 200), at.y);
      await settle(view);
      await view.eval(() => document.querySelector('a[href="#after"]').focus({ preventScroll: true }));
      await press(view, 'Tab');
      assert.equal(await view.eval(() => document.activeElement.textContent.trim()), 'site');
      const top = () => view.eval(() => document.querySelector('.md-view').scrollTop);
      await view.eval(() => (document.querySelector('.md-view').scrollTop += 1500));
      await settle(view);
      const was = await top();
      const other = await h.browser.newPage();
      await other.bringToFront();
      await new Promise((r) => setTimeout(r, 300));
      await view.page.bringToFront();
      await new Promise((r) => setTimeout(r, 400));
      await other.close();
      assert.equal(await top(), was);
    });
  });

  for (const size of ['small', 'large']) {
    test(`${size}: an update of the table never paints a picture without the header`, async (h) => {
      const doc = `${table(300, 'Main')}\n\n${tail}\n\n${size === 'large' ? filler : ''}`;
      const host = mdHost('t.md', doc);
      await h.use(host, { width: 600, height: 400 }, async (view) => {
        await tableAt(view, 'Main', -900);
        await view.page.mouse.move(590, 5);
        await new Promise((r) => setTimeout(r, 1300));
        const cdp = await view.page.createCDPSession();
        const frames = [];
        cdp.on('Page.screencastFrame', ({ data, sessionId }) => {
          frames.push(data);
          cdp.send('Page.screencastFrameAck', { sessionId }).catch(() => {});
        });
        await cdp.send('Page.startScreencast', { format: 'png' });
        await new Promise((r) => setTimeout(r, 400));
        for (let i = 0; i < 3; i++) {
          host.text = doc.replace('Main r297 c1', `edit ${i}`);
          host.version++;
          await view.push(host.update());
          await new Promise((r) => setTimeout(r, 500));
        }
        await cdp.send('Page.stopScreencast');
        assert.equal(await view.eval(() => document.querySelector('.md-article table').rows[298].cells[1].textContent), 'edit 2');
        assert.ok(frames.length > 1, 'the updates painted');
        assert.equal(new Set(frames).size, 1, `${frames.length} pictures, all the same (the edit is out of view)`);
        const m = await measure(view, 'Main');
        near(m.head, 0, 'header');
        near(m.table, -900, 'the same place');
      });
    });
  }

  test('a selection dragged up over the header takes only the rows in view, not all from the start of the table', async (h) => {
    await h.use(mdHost('t.md', DOC), { width: 900, height: 600 }, async (view) => {
      await tableAt(view, 'Main', -1500);
      const box = await view.eval(() => {
        const v = document.querySelector('.md-view').getBoundingClientRect();
        const c = [...document.querySelector('.md-article table').tBodies[0].rows].find((r) => r.getBoundingClientRect().top > v.top + 250).cells[1].getBoundingClientRect();
        return { x: c.left + 30, y: c.top + c.height / 2, top: v.top };
      });
      await view.page.mouse.move(box.x, box.y);
      await view.page.mouse.down();
      await view.page.mouse.move(box.x, box.top + 80, { steps: 5 });
      await view.page.mouse.move(box.x, box.top + 20, { steps: 5 });
      const rows = await view.eval(() => getSelection().toString().trim().split('\n').length);
      await view.page.mouse.up();
      assert.ok(rows > 3 && rows < 12, `${rows} rows`);
      assert.equal(await view.eval((x, y) => !!document.elementFromPoint(x, y).closest('thead'), box.x, box.top + 20), true, 'the header takes the pointer again');
    });
  });

  test('the lines of a table with border styles of its own go with the header', async (h) => {
    const rows = '<tr><td>1</td><td>2</td></tr>'.repeat(80);
    await h.use(mdHost('t.md', `<table style="border-collapse:collapse;border-spacing:20px"><thead><tr><th>Own</th><th>b</th></tr></thead><tbody>${rows}</tbody></table>\n\n${tail}`), { width: 900, height: 600 }, async (view) => {
      near((await tableAt(view, 'Own', -500)).head, 0, 'header');
      assert.deepEqual(await view.eval(() => [getComputedStyle(document.querySelector('.md-article table')).borderCollapse, getComputedStyle(document.querySelector('.md-article table')).borderSpacing]), ['separate', '0px']);
    });
  });

  for (const theme of THEMES) {
    test(`${theme}: the header that moved along looks the same: its lines are there and no row shows through`, async (h) => {
      await h.use(mdHost('t.md', DOC), { theme, width: 900, height: 600 }, async (view) => {
        for (const name of ['Main', 'Rtl']) {
          const shot = async () => {
            const clip = await view.eval((name) => {
              const r = [...document.querySelectorAll('.md-article table')].find((t) => t.tHead?.textContent.trim().startsWith(name)).tHead.getBoundingClientRect();
              return { x: Math.floor(r.left) - 1, y: Math.round(r.top), width: Math.ceil(r.width) + 2, height: Math.floor(r.height) };
            }, name);
            await view.page.mouse.move(890, 590);
            // Without this option each picture gives the page another size for a moment: now and then the header was not moved in it.
            return view.page.screenshot({ clip, encoding: 'base64', captureBeyondViewport: false });
          };
          // The table starts at a whole pixel, else the first one can be under the line of the toolbar.
          await view.eval((name) => {
            const t = [...document.querySelectorAll('.md-article table')].find((t) => t.tHead?.textContent.trim().startsWith(name));
            t.style.marginTop = `${100 - (t.getBoundingClientRect().top % 1)}px`;
          }, name);
          await tableAt(view, name, 0);
          const own = await shot();
          await tableAt(view, name, -423);
          // what is positioned in a cell stays under the header too
          await view.eval(() => document.querySelectorAll('.md-article tbody td').forEach((td) => ((td.style.position = 'relative'), (td.style.background = 'red'))));
          const moved = await shot();
          await view.eval(() => document.querySelectorAll('.md-article tbody td').forEach((td) => td.removeAttribute('style')));
          const diff = await view.eval(async (a, b) => {
            const px = async (s) => {
              const img = new Image();
              img.src = `data:image/png;base64,${s}`;
              await img.decode();
              const c = document.createElement('canvas');
              [c.width, c.height] = [img.width, img.height];
              const x = c.getContext('2d');
              x.drawImage(img, 0, 0);
              return x.getImageData(0, 0, c.width, c.height).data;
            };
            const [x, y] = [await px(a), await px(b)];
            let n = Math.abs(x.length - y.length);
            for (let i = 0; i < x.length; i++) if (Math.abs(x[i] - y[i]) > 40) n++;
            return n;
          }, own, moved);
          assert.ok(diff <= 12, `${name}: ${diff} different values`);
        }
      });
    });
  }
});
