// Edit mode size behaviour (v0.2.1, B2): typing speed at 1,000 blocks, a Loading state with progress while a big document is
// built (the page stays alive), and the lighter editor above a weight (MD_Edit mode_LITE_WEIGHT).
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');
const M = H.renderer('markdown');

const hooks = { before: async (pg) => pg.evaluateOnNewDocument(() => { window.__fsTestHooks = {}; }), ignoreErrors: /HTTP 404: .*\.png/ };

/** A document of about `n` top-level blocks: mixed kinds (a table and a list cost most). */
function makeDoc(n) {
  const out = [];
  for (let i = 0; out.length < n; i++) {
    switch (i % 6) {
      case 0: out.push(`## Section ${i}`); break;
      case 1: out.push(`Paragraph ${i} with **bold**, *italic* and a [link](https://example.com/${i}).`); break;
      case 2: out.push(`- item a ${i}\n- item b ${i}\n- item c ${i}`); break;
      case 3: out.push(`| A | B | C |\n| --- | --- | --- |\n| ${i} | x | y |\n| z | w | v |`); break;
      case 4: out.push(`> quote ${i}`); break;
      default: out.push('```js\nconst a = ' + i + ';\n```'); break;
    }
  }
  return out.join('\n\n') + '\n';
}

/** The host of the mock with the weight the real host would send (limits.weight). */
function heavyHost(text) {
  const weight = M.markdownWeight(text, M.markdownBlocks(text));
  return mdHost('big.md', text, { limits: { wysiwyg: true, weight } });
}

/** Opens a heavy document in Edit mode (the lite editor). `hold`: the idle steps that draw all blocks do not start. */
async function openLite(h, text, hold, fn) {
  const host = heavyHost(text);
  const opts = { ...hooks, before: async (pg) => pg.evaluateOnNewDocument((hold) => { window.__fsTestHooks = hold ? { mdwHoldDraw: true } : {}; }, hold) };
  await h.use(host, opts, async (view) => {
    await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
    await view.page.waitForFunction(() => window.__fsTestHooks.mdw && window.__fsTestHooks.mdw.state.ready, { timeout: 90000, polling: 50 });
    await view.settle();
    assert.equal(await view.eval(() => window.__fsTestHooks.mdw.state.lite), true, 'the lite editor');
    await fn(view, host);
  });
}

/** In the page: the editor view, its first / last block text and the selection head. */
const pmState = () => {
  const t = window.__fsTestHooks.mdw;
  const v = t.editor.action((c) => c.get(t.mw.core.editorViewCtx));
  return { head: v.state.selection.head, size: v.state.doc.content.size, first: v.state.doc.firstChild.textContent, last: v.state.doc.lastChild.textContent };
};

/** In the page: a click on the TOC row of a heading. */
const tocClick = (name) => {
  const row = Array.from(document.querySelectorAll('.md-toc-row')).find((r) => (r.textContent || '').trim() === name);
  if (!row) throw new Error('no TOC row ' + name);
  row.click();
  return document.querySelector('.md-wysiwyg').scrollTop;
};

/** In the page: the distance of a heading (by text) from the top of the editor. */
const headingOffset = (name) => {
  const wrap = document.querySelector('.md-wysiwyg');
  const el = Array.from(document.querySelectorAll('.md-wysiwyg .ProseMirror > :is(h2, h3)')).find((e) => e.textContent === name);
  return el ? Math.round(el.getBoundingClientRect().top - wrap.getBoundingClientRect().top) : null;
};

H.suite('markdown Edit mode size (B2)', ({ test }) => {
  test('lite: Ctrl+End / Ctrl+Home then a key types at the end / the start, while far blocks are not drawn yet', async (h) => {
    await openLite(h, makeDoc(1500) + '\nThe final words END\n', true, async (view) => {
      const b = await view.eval(() => { const r = document.querySelector('.md-wysiwyg .ProseMirror > h2').getBoundingClientRect(); return { x: r.left + 20, y: r.top + r.height / 2 }; });
      await view.page.mouse.click(b.x, b.y);
      await view.page.mouse.move(1, 1);
      await view.settle();
      const keys = async (key, text) => {
        await view.page.keyboard.down('Control');
        await view.page.keyboard.press(key);
        await view.page.keyboard.up('Control');
        await view.frames(15); // the editor reads the new selection
        const at = await view.eval(pmState);
        await view.page.keyboard.type(text);
        await view.frames(5);
        return { at, after: await view.eval(pmState) };
      };
      const end = await keys('End', 'Q');
      assert.equal(end.after.last, 'The final words ENDQ', `Ctrl+End: head ${end.at.head} of ${end.at.size}`);
      const home = await keys('Home', 'P');
      assert.equal(home.after.first, 'PSection 0', `Ctrl+Home: head ${home.at.head}`);
    });
  }, { timeout: 180000 });

  test('lite: the block with the caret is fully drawn without hover (table buttons not clipped); hover draws it too', async (h) => {
    await openLite(h, makeDoc(1000), true, async (view) => {
      await view.page.mouse.move(1, 1);
      const cv = await view.eval(async () => {
        const t = window.__fsTestHooks.mdw;
        const v = t.editor.action((c) => c.get(t.mw.core.editorViewCtx));
        let cell = -1;
        v.state.doc.descendants((n, pos) => { if (cell < 0 && /^table_(cell|header)$/.test(n.type.name)) cell = pos; return cell < 0; });
        v.focus();
        v.dispatch(v.state.tr.setSelection(t.mw.proseState.TextSelection.create(v.state.doc, cell + 2)));
        await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
        const top = v.nodeDOM(v.state.selection.$head.before(1));
        const other = Array.from(top.parentElement.children).filter((e) => e !== top && e.tagName === 'P')[3];
        return { caret: getComputedStyle(top).contentVisibility, other: getComputedStyle(other).contentVisibility };
      });
      assert.equal(cv.caret, 'visible', 'the table with the caret has no paint containment');
      assert.equal(cv.other, 'auto', 'another block keeps content-visibility:auto');
      const box = await view.eval(() => { const r = document.querySelector('.md-wysiwyg .ProseMirror > .milkdown-table-block').getBoundingClientRect(); return { x: r.left + 30, y: r.top + 20 }; });
      await view.page.mouse.move(box.x, box.y);
      await view.settle();
      assert.equal(await view.eval(() => getComputedStyle(document.querySelector('.md-wysiwyg .ProseMirror > .milkdown-table-block')).contentVisibility), 'visible', 'hover');
    });
  }, { timeout: 180000 });

  test('lite: after the load all blocks are drawn in idle steps (normal scroll cost, scroll bar reaches the end), no edit is sent', async (h) => {
    await H.inTime(async () => {
      let ms;
      await openLite(h, makeDoc(1500), false, async (view, host) => {
        await view.eval(() => {
          const log = (window.__drawLog = { gaps: [], last: performance.now() });
          log.timer = setInterval(() => { const now = performance.now(); log.gaps.push(now - log.last); log.last = now; }, 10);
        });
        await view.page.waitForFunction(() => !document.querySelector('.md-wysiwyg-lite'), { timeout: 120000, polling: 100 });
        const res = await view.eval(async () => {
          clearInterval(window.__drawLog.timer);
          const wrap = document.querySelector('.md-wysiwyg');
          const kids = Array.from(document.querySelector('.md-wysiwyg .ProseMirror').children);
          wrap.scrollTop = wrap.scrollHeight;
          await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
          return {
            auto: kids.filter((e) => getComputedStyle(e).contentVisibility === 'auto').length,
            gap: Math.round(wrap.scrollHeight - wrap.scrollTop - wrap.clientHeight),
            lastBelow: Math.round(kids[kids.length - 1].getBoundingClientRect().bottom - wrap.getBoundingClientRect().bottom),
            maxGap: Math.round(Math.max(...window.__drawLog.gaps)),
          };
        });
        console.log(`draw steps: ${JSON.stringify(res)}`);
        assert.equal(res.auto, 0, 'no block keeps content-visibility:auto');
        assert.ok(res.gap <= 1 && res.lastBelow <= 1, `the end is reached: ${JSON.stringify(res)}`);
        ms = res.maxGap;
        assert.equal(host.edits.length, 0, 'drawing is not an edit');
        assert.equal((await view.posted('edit')).length, 0, 'no edit message');
      });
      return ms;
    }, 800, 'longest stall while drawing');
  }, { timeout: 180000 });

  test('lite: a TOC jump puts the heading at the top; a wheel right after it is not undone; a redraw of the heading keeps it at the top', async (h) => {
    await openLite(h, makeDoc(1500), true, async (view) => {
      // The heading is aligned again for 10 frames after a jump.
      await view.eval(tocClick, 'Section 1050');
      await view.frames(15);
      const jump = await view.eval(headingOffset, 'Section 1050');
      assert.ok(jump !== null && Math.abs(jump) <= 2, `heading at the top: ${jump}`);
      // a wheel at once after a jump
      const box = await view.eval(() => { const r = document.querySelector('.md-wysiwyg').getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; });
      await view.page.mouse.move(box.x, box.y);
      const s0 = await view.eval(tocClick, 'Section 600');
      await view.page.mouse.wheel({ deltaY: 600 });
      const top = () => view.eval(() => document.querySelector('.md-wysiwyg').scrollTop);
      await H.becomes(async () => (await top()) >= s0 + 500, true, 'the wheel scrolls');
      await view.frames(15);
      const s2 = await top();
      assert.ok(s2 >= s0 + 500, `the wheel is not undone: jump ${s0} -> ${s2}`);
      // the heading's DOM is replaced during the align frames
      await view.eval(tocClick, 'Section 1200');
      await view.eval(async () => {
        const t = window.__fsTestHooks.mdw;
        const v = t.editor.action((c) => c.get(t.mw.core.editorViewCtx));
        let pos = -1;
        v.state.doc.forEach((n, o) => { if (n.type.name === 'heading' && n.textContent === 'Section 1200') pos = o; });
        v.dispatch(v.state.tr.setNodeMarkup(pos, undefined, { ...v.state.doc.nodeAt(pos).attrs, level: 3 }));
      });
      await view.frames(15);
      const redraw = await view.eval(headingOffset, 'Section 1200');
      assert.ok(redraw !== null && Math.abs(redraw) <= 4, `heading near the top after a redraw: ${redraw}`);
    });
  }, { timeout: 180000 });


  test('typing at 1,000 blocks: a key (transaction + layout) takes under 30 ms; the editor is the lighter one', async (h) => {
    const text = makeDoc(1000);
    const host = heavyHost(text);
    await h.use(host, hooks, async (view) => {
      const t0 = Date.now();
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForFunction(() => window.__fsTestHooks.mdw && window.__fsTestHooks.mdw.state.ready, { timeout: 90000, polling: 50 });
      const entry = Date.now() - t0;
      await view.settle();
      const typing = () => view.eval(() => {
        const t = window.__fsTestHooks.mdw;
        const v = t.editor.action((ctx) => ctx.get(t.mw.core.editorViewCtx));
        let pos = -1;
        v.state.doc.forEach((n, off) => { if (pos < 0 && n.type.name === 'paragraph' && n.textContent.startsWith('Paragraph 499 ')) pos = off; });
        const times = [];
        for (let i = 0; i < 30; i++) {
          const s = performance.now();
          v.dispatch(v.state.tr.insertText('x', pos + 2));
          void document.body.offsetHeight; // the layout a key causes
          times.push(performance.now() - s);
        }
        times.sort((a, b) => a - b);
        return { median: times[15], max: times[29], lite: t.state.lite };
      });
      await H.inTime(async () => {
        const stats = await typing();
        console.log(`1000 blocks: entry ${entry} ms, key median ${stats.median.toFixed(1)} ms, max ${stats.max.toFixed(1)} ms, lite ${stats.lite}`);
        assert.equal(stats.lite, true, 'a heavy document gets the lighter editor');
        return stats.median;
      }, 30, 'key median');
    });
  }, { timeout: 180000 });

  test('a big document shows a Loading state with progress, and the page stays alive while it is built', async (h) => {
    const text = makeDoc(1500);
    await H.inTime(async () => {
      let ms;
      const host = heavyHost(text);
      await h.use(host, hooks, async (view) => {
        await view.eval(() => {
          const log = (window.__loadLog = { texts: [], gaps: [], on: false, last: 0 });
          new MutationObserver(() => {
            const el = document.querySelector('.md-status');
            const text = el ? el.textContent : '';
            if (text && log.texts[log.texts.length - 1] !== text) log.texts.push(text);
            if (/%/.test(text) && !log.on) { log.on = true; log.last = performance.now(); }
          }).observe(document.body, { subtree: true, childList: true, characterData: true });
          setInterval(() => {
            const now = performance.now();
            if (log.on) { log.gaps.push(now - log.last); }
            log.last = now;
          }, 10);
        });
        await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
        await view.page.waitForFunction(() => window.__fsTestHooks.mdw && window.__fsTestHooks.mdw.state.ready, { timeout: 90000, polling: 50 });
        await view.settle();
        const log = await view.eval(() => ({ texts: window.__loadLog.texts, maxGap: Math.max(0, ...window.__loadLog.gaps), ticks: window.__loadLog.gaps.length }));
        console.log(`1500 blocks: status texts ${JSON.stringify(log.texts.slice(0, 4))}, longest stall ${log.maxGap.toFixed(0)} ms in ${log.ticks} ticks`);
        assert.ok(log.texts.some((t) => /^Loading Edit mode… \d+% \([\d,]+ of 1,\d{3} blocks\)$/.test(t)), `a progress text: ${JSON.stringify(log.texts)}`);
        assert.ok(log.ticks >= 5, `the page ran while loading (${log.ticks} ticks)`);
        ms = log.maxGap;
        assert.deepEqual(await view.eval(() => document.querySelector('.md-status').textContent), 'Edit mode is ready.', 'the live region says it is ready');
        assert.ok(!log.texts.some((t) => /^Loading Edit mode… 100%/.test(t)), 'never 100% while the nodes are inserted');
      });
      return ms;
    }, 800, 'longest stall');
  }, { timeout: 180000 });

  test('host updates while a big document loads do not restart the load', async (h) => {
    const host = heavyHost(makeDoc(800));
    await h.use(host, hooks, async (view) => {
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForFunction(() => window.__fsTestHooks.mdw && window.__fsTestHooks.mdw.state.progress, { timeout: 60000, polling: 10 });
      const session = await view.eval(() => window.__fsTestHooks.mdw.state.session);
      for (let i = 0; i < 3; i++) {
        host.version++; // the same text, a new version (formatter, autosave, other editor)
        await view.push(host.update());
        await view.after(150);
      }
      await view.page.waitForFunction(() => window.__fsTestHooks.mdw.state.ready, { timeout: 90000, polling: 50 });
      await view.settle();
      assert.equal(await view.eval(() => window.__fsTestHooks.mdw.state.session), session, 'the load was not restarted');
      assert.equal(await view.eval(() => window.__fsTestHooks.mdw.state.version), host.version, 'the version is the newest');
    });
  }, { timeout: 180000 });

  test('a small document: the full editor (virtual cursor), no progress step is needed', async (h) => {
    const host = heavyHost(makeDoc(60));
    await h.use(host, hooks, async (view) => {
      await view.page.click('.md-mode-btn[data-mode="wysiwyg"]');
      await view.page.waitForFunction(() => window.__fsTestHooks.mdw && window.__fsTestHooks.mdw.state.ready, { timeout: 60000, polling: 50 });
      await view.settle();
      assert.equal(await view.eval(() => window.__fsTestHooks.mdw.state.lite), false);
      assert.equal(await view.eval(() => Boolean(document.querySelector('.ProseMirror.virtual-cursor-enabled'))), true);
    });
  }, { timeout: 120000 });
});
