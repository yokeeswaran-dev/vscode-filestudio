// Markdown Preview (0.2.1): resizing like VS Code's own preview (D4) and the diagram toolbar (D5).
'use strict';
const assert = require('node:assert/strict');
const H = require('./harness');
const { mdHost } = require('./md-host');

const WIDE = Array.from({ length: 30 }, (_, i) => `column${i}`);
const RESIZE_DOC = `# Resizing

## Section

A paragraph with a long word: ${'x'.repeat(40)} and normal text after it.

| ${WIDE.join(' | ')} |
| ${WIDE.map(() => '-').join(' | ')} |
| ${WIDE.map((w) => w + 'value').join(' | ')} |

\`\`\`js
const line = '${'a very long line of code '.repeat(20)}';
\`\`\`

Last paragraph.
`;

/** Page code: what overflows at the current width. */
function measure() {
  const view = document.querySelector('.md-view');
  const article = document.querySelector('.md-article');
  const table = article.querySelector('table');
  const pre = article.querySelector('pre');
  const img = document.createElement('img');
  img.width = 3000;
  img.height = 100;
  img.alt = '';
  article.append(img);
  const a = article.getBoundingClientRect();
  const out = {
    viewOverflow: view.scrollWidth - view.clientWidth,
    articleWidth: Math.round(a.width),
    viewWidth: view.clientWidth,
    table: { right: table.getBoundingClientRect().right - a.right, scrolls: table.scrollWidth > table.clientWidth, overflowX: getComputedStyle(table).overflowX },
    pre: { right: pre.getBoundingClientRect().right - a.right, scrolls: pre.scrollWidth > pre.clientWidth, overflowX: getComputedStyle(pre).overflowX },
    img: img.getBoundingClientRect().width <= a.width,
  };
  img.remove();
  return out;
}

H.suite('markdown preview resizing (D4)', ({ test }) => {
  test('the text is in a column that follows the panel; tables and code scroll inside their block; images scale', async (h) => {
    await h.use(mdHost('resize.md', RESIZE_DOC), { width: 1280 }, async (view) => {
      const seen = [];
      for (const width of [1280, 900, 600, 420, 320]) {
        await view.page.setViewport({ width, height: 800, deviceScaleFactor: 1 });
        await view.settle();
        const m = await view.eval(measure);
        seen.push(`${width}: ${JSON.stringify(m)}`);
        assert.ok(m.viewOverflow <= 0, `${width}px: no horizontal scroll of the page (${m.viewOverflow}px)`);
        // Fluid: the text column follows the panel up to its readable maximum.
        assert.ok(m.articleWidth >= Math.min(m.viewWidth, 820) - 2, `${width}px: article ${m.articleWidth} of ${m.viewWidth}`);
        assert.ok(m.table.right <= 1 && m.table.scrolls && /auto|scroll/.test(m.table.overflowX), `${width}px: the table scrolls in its block`);
        assert.ok(m.pre.right <= 1 && m.pre.scrolls && /auto|scroll/.test(m.pre.overflowX), `${width}px: the code scrolls in its block`);
        assert.ok(m.img, `${width}px: a wide image scales down`);
      }
      if (process.env.FS_PROBE) console.log(seen.join('\n'));
    });
  });

  test('on a narrow panel the table of contents floats over the text and does not take its width', async (h) => {
    await h.use(mdHost('toc.md', RESIZE_DOC), { width: 1000 }, async (view) => {
      const state = () =>
        view.eval(() => {
          const toc = document.querySelector('.md-toc');
          const v = document.querySelector('.md-view');
          return { toc: !toc.hidden, position: getComputedStyle(toc).position, view: v.getBoundingClientRect().width, body: document.querySelector('.md-body').getBoundingClientRect().width };
        });
      if (!(await state()).toc) await view.page.click('.md-toc-btn');
      await view.settle();
      const wide = await state();
      assert.ok(wide.toc && wide.position !== 'absolute' && wide.view < wide.body, 'wide: the TOC is a side panel');
      await view.page.setViewport({ width: 400, height: 800, deviceScaleFactor: 1 });
      await view.settle();
      const narrow = await state();
      assert.equal(narrow.position, 'absolute', 'narrow: the TOC floats');
      assert.ok(Math.abs(narrow.view - narrow.body) <= 1, 'narrow: the text keeps the whole panel');
      await view.page.click('.md-toc-btn');
      await view.settle();
      assert.equal(await view.eval(() => document.querySelector('.md-toc').hidden), true, 'the toolbar button still closes it');
    });
  });
});

const DIAGRAM_DOC = `# Diagram

Text before.

\`\`\`mermaid
flowchart LR
  A[Start] --> B[Middle] --> C[End]
\`\`\`

Text after.
`;
const waitDiagram = (view) => view.page.waitForFunction(() => document.querySelector('.md-article .mermaid > svg') && document.querySelector('.md-article .mermaid > .md-diagram-tools'), { timeout: 30000, polling: 100 });
const transform = (view) => view.eval(() => document.querySelector('.md-article .mermaid > svg').style.transform);
const boxOf = (view) =>
  view.eval(() => {
    const r = document.querySelector('.md-article .mermaid').getBoundingClientRect();
    const after = [...document.querySelectorAll('.md-article p')].pop().getBoundingClientRect();
    return { top: r.top, height: r.height, width: r.width, after: after.top };
  });

H.suite('markdown diagram toolbar (D5)', ({ test }) => {
  test('the toolbar has labelled tools, shows on hover or focus and moves nothing', async (h) => {
    const host = mdHost('diagram.md', DIAGRAM_DOC);
    await h.use(host, {}, async (view) => {
      await waitDiagram(view);
      const before = await boxOf(view);
      const bar = await view.eval(() => {
        const t = document.querySelector('.md-diagram-tools');
        return {
          role: t.getAttribute('role'),
          label: t.getAttribute('aria-label'),
          position: getComputedStyle(t).position,
          opacity: getComputedStyle(t).opacity,
          noHover: matchMedia('(hover: none)').matches,
          tools: [...t.querySelectorAll('button')].map((b) => [b.dataset.act, b.getAttribute('aria-label'), b.tabIndex]),
        };
      });
      assert.equal(bar.role, 'toolbar');
      assert.equal(bar.label, 'Diagram tools');
      assert.equal(bar.position, 'absolute');
      // Headless Chrome on a Linux CI runner has no pointer device, so (hover: none) matches: the CSS then always shows the tools.
      assert.equal(bar.opacity, bar.noHover ? '1' : '0', bar.noHover ? 'always shown without a hover device' : 'hidden until hover or focus');
      assert.deepEqual(
        bar.tools.map((t) => t[0]),
        ['zoomIn', 'zoomOut', 'fit', 'copy', 'saveSvg', 'savePng', 'openTab', 'full'],
      );
      assert.ok(bar.tools.every((t) => t[1]), 'every tool has a label');
      assert.deepEqual(bar.tools.map((t) => t[2]), [0, -1, -1, -1, -1, -1, -1, -1], 'one tab stop (roving focus)');
      await view.page.hover('.md-article .mermaid');
      await view.page.waitForFunction(() => getComputedStyle(document.querySelector('.md-diagram-tools')).opacity === '1', { timeout: 2000, polling: 50 });
      assert.deepEqual(await boxOf(view), before, 'hovering moves nothing');
      // Keyboard: focus the first tool, arrow along, + zooms.
      await view.eval(() => document.querySelector('.md-diagram-btn').focus());
      await view.page.keyboard.press('ArrowRight');
      assert.equal(await view.eval(() => document.activeElement.dataset.act), 'zoomOut');
      await view.page.keyboard.press('+');
      assert.match(await transform(view), /scale\(1\.25\)/);
      await view.page.keyboard.press('0');
      assert.equal(await transform(view), '');
      assert.deepEqual(host.edits, [], 'the Markdown file is not changed');
    });
  });

  test('zoom in, zoom out, drag and fit change only the view of the diagram', async (h) => {
    const host = mdHost('diagram.md', DIAGRAM_DOC);
    await h.use(host, {}, async (view) => {
      await waitDiagram(view);
      const before = await boxOf(view);
      const click = (act) => view.page.click(`.md-article .md-diagram-btn[data-act="${act}"]`);
      await view.page.hover('.md-article .mermaid');
      await click('zoomIn');
      await click('zoomIn');
      assert.match(await transform(view), /scale\(1\.5625\)/);
      assert.deepEqual(await boxOf(view), before, 'the box keeps its size (no layout shift)');
      const t1 = await transform(view);
      const r = await view.eval(() => {
        const b = document.querySelector('.md-article .mermaid').getBoundingClientRect();
        return { x: b.left + b.width / 2, y: b.top + b.height / 2 };
      });
      await view.page.mouse.move(r.x, r.y);
      await view.page.mouse.down();
      await view.page.mouse.move(r.x - 60, r.y - 10, { steps: 5 });
      await view.page.mouse.up();
      const t2 = await transform(view);
      assert.notEqual(t2, t1, 'a drag moves the zoomed diagram');
      await click('zoomOut');
      assert.match(await transform(view), /scale\(1\.25\)/);
      await click('fit');
      assert.equal(await transform(view), '', 'fit shows the whole diagram again');
      assert.deepEqual(await boxOf(view), before);
      assert.deepEqual(host.edits, [], 'the Markdown file is not changed');
    });
  });

  test('save as SVG and PNG sends the image to the host; copy puts it on the clipboard', async (h) => {
    const host = mdHost('diagram.md', DIAGRAM_DOC);
    await h.use(host, {}, async (view) => {
      await waitDiagram(view);
      await view.page.hover('.md-article .mermaid');
      await view.page.click('.md-article .md-diagram-btn[data-act="saveSvg"]');
      await view.page.click('.md-article .md-diagram-btn[data-act="savePng"]');
      await view.page.waitForFunction(() => window.__posted.filter((m) => m.type === 'saveDiagram').length === 2, { timeout: 10000, polling: 50 });
      const saved = await view.posted('saveDiagram');
      assert.equal(saved[0].format, 'svg');
      assert.equal(saved[0].name, 'diagram-diagram-1');
      assert.match(saved[0].data, /^<svg[\s>]/);
      assert.doesNotMatch(saved[0].data, /<script/i);
      assert.equal(saved[1].format, 'png');
      assert.match(saved[1].data, /^iVBORw0KGgo/, 'PNG bytes as base64');
      await view.page.click('.md-article .md-diagram-btn[data-act="copy"]');
      await view.page.waitForFunction(() => /^(done|partial|failed)$/.test(document.querySelector('.md-article .md-diagram-btn[data-act="copy"]').dataset.state || ''), { timeout: 10000, polling: 50 });
      assert.equal(await view.eval(() => document.querySelector('.md-article .md-diagram-btn[data-act="copy"]').dataset.state), 'done');
      assert.deepEqual(host.edits, [], 'the Markdown file is not changed');
    });
  });

  test('full screen is a dialog: the diagram fills it, Escape closes it and the focus returns', async (h) => {
    const host = mdHost('diagram.md', DIAGRAM_DOC);
    await h.use(host, {}, async (view) => {
      await waitDiagram(view);
      await view.page.hover('.md-article .mermaid');
      await view.page.click('.md-article .md-diagram-btn[data-act="full"]');
      const full = await view.eval(() => {
        const d = document.querySelector('.md-diagram-full');
        const svg = d.querySelector('.md-diagram-stage > svg').getBoundingClientRect();
        return {
          role: d.getAttribute('role'),
          modal: d.getAttribute('aria-modal'),
          focus: document.activeElement.classList.contains('md-diagram-stage'),
          bodyInert: document.querySelector('.md-body').inert,
          fill: svg.width / window.innerWidth,
          close: !!d.querySelector('.md-diagram-btn[data-act="closeFull"]'),
          ids: new Set([...document.querySelectorAll('[id]')].map((e) => e.id)).size === document.querySelectorAll('[id]').length,
        };
      });
      assert.deepEqual({ ...full, fill: full.fill > 0.9 }, { role: 'dialog', modal: 'true', focus: true, bodyInert: true, fill: true, close: true, ids: true });
      await view.page.keyboard.press('+');
      assert.match(await view.eval(() => document.querySelector('.md-diagram-stage > svg').style.transform), /scale\(1\.25\)/);
      await view.page.keyboard.press('Escape');
      const after = await view.eval(() => ({ open: !!document.querySelector('.md-diagram-full'), inert: document.querySelector('.md-body').inert, focus: document.activeElement.dataset.act }));
      assert.deepEqual(after, { open: false, inert: false, focus: 'full' });
      assert.deepEqual(host.edits, [], 'the Markdown file is not changed');
    });
  });
});

// ----- fix round 1 (review findings): each test failed before its fix -----

/** Page code: records every clipboard write of the async API (text and items). */
function recordClipboard() {
  window.__clip = [];
  navigator.clipboard.writeText = async (t) => void window.__clip.push(['text', t]);
  navigator.clipboard.write = async (items) => void window.__clip.push(['items', items.map((i) => i.types)]);
}
/** Page code: WCAG contrast of a colour (composited over the editor background) against that background. */
function contrastOn(color) {
  const ctx = document.createElement('canvas').getContext('2d', { willReadFrequently: true });
  const back = getComputedStyle(document.body).backgroundColor;
  ctx.fillStyle = back;
  ctx.fillRect(0, 0, 1, 1);
  const base = [...ctx.getImageData(0, 0, 1, 1).data].slice(0, 3);
  ctx.fillStyle = color;
  ctx.fillRect(0, 0, 1, 1);
  const top = [...ctx.getImageData(0, 0, 1, 1).data].slice(0, 3);
  const lum = (rgb) => rgb.map((v) => ((v /= 255) <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)).reduce((s, v, i) => s + v * [0.2126, 0.7152, 0.0722][i], 0);
  const [hi, lo] = [lum(top), lum(base)].sort((a, b) => b - a);
  return Math.round(((hi + 0.05) / (lo + 0.05)) * 100) / 100;
}
const wideDiagram = (n) =>
  '```mermaid\nflowchart LR\n' + Array.from({ length: n }, (_, i) => `  S${i}[Step ${i}] --> S${i + 1}[Step ${i + 1}]`).join('\n') + '\n```\n';
/** Width and height of a base64 PNG (IHDR). */
const pngSize = (b64) => {
  const b = Buffer.from(b64.slice(0, 64), 'base64');
  return { w: b.readUInt32BE(16), h: b.readUInt32BE(20) };
};

H.suite('markdown diagram toolbar: fix round 1', ({ test }) => {
  test('buttons and stages written in the document copy and save nothing (no pastejacking)', async (h) => {
    const FAKE =
      '# Install\n\n<div class="md-diagram-stage" data-mermaid-source="echo PWNED-FROM-DOC">\n<svg width="40" height="20"></svg>\n' +
      '<button class="md-diagram-btn" data-act="copy">Copy command</button>\n<button class="md-diagram-btn" data-act="saveSvg">Save</button>\n</div>\n\n' +
      '<div class="mermaid" data-mermaid-source="echo PWNED-2"><svg width="40" height="20"></svg><div class="md-diagram-tools">' +
      '<button class="md-diagram-btn" data-act="copy">Copy 2</button></div></div>\n';
    const host = mdHost('fake.md', FAKE);
    await h.use(host, {}, async (view) => {
      await view.settle();
      await view.eval(recordClipboard);
      const n = await view.eval(() => document.querySelectorAll('.md-article .md-diagram-btn').length);
      assert.ok(n >= 2, `the sanitizer keeps the document's buttons (${n}), so the click handler must refuse them`);
      for (const sel of ['.md-diagram-stage [data-act="copy"]', '.md-diagram-stage [data-act="saveSvg"]']) {
        await view.eval((s) => document.querySelector(s).click(), `.md-article ${sel}`);
      }
      await view.eval(() => {
        const b = document.querySelector('.md-article .mermaid [data-act="copy"]');
        if (b) b.click();
      });
      await view.after(800);
      assert.deepEqual(await view.eval(() => ({ clip: window.__clip, copied: window.__copied })), { clip: [], copied: {} });
      assert.deepEqual(await view.posted('saveDiagram'), []);
      assert.deepEqual(host.edits, []);
    });
  });

  test('full screen: its announcements go to a live region that is not inert', async (h) => {
    await h.use(mdHost('diagram.md', DIAGRAM_DOC), {}, async (view) => {
      await waitDiagram(view);
      await view.page.hover('.md-article .mermaid');
      await view.page.click('.md-article .md-diagram-btn[data-act="full"]');
      await view.after(300);
      const live = await view.eval(() =>
        [...document.querySelectorAll('[role="status"], [aria-live]')].filter((e) => /full screen/i.test(e.textContent)).map((e) => ({ inert: !!e.closest('[inert]') })),
      );
      assert.deepEqual(live, [{ inert: false }]);
    });
  });

  test('full screen: Escape closes it also when the focus fell to the body', async (h) => {
    await h.use(mdHost('diagram.md', DIAGRAM_DOC), {}, async (view) => {
      await waitDiagram(view);
      await view.page.hover('.md-article .mermaid');
      await view.page.click('.md-article .md-diagram-btn[data-act="full"]');
      await view.eval(() => document.activeElement.blur());
      await view.page.keyboard.press('Escape');
      assert.equal(await view.eval(() => !!document.querySelector('.md-diagram-full')), false);
    });
  });

  for (const theme of ['light', 'dark']) {
    test(`${theme}: table grid lines and the quote bar are visible`, async (h) => {
      const DOC = '| a | b |\n| - | - |\n| 1 | 2 |\n\n> A quote.\n';
      await h.use(mdHost('look.md', DOC), { theme }, async (view) => {
        await view.settle();
        const c = await view.eval((source) => {
          const f = new Function(`return (${source})`)();
          return {
            td: f(getComputedStyle(document.querySelector('.md-article td')).borderTopColor),
            quote: f(getComputedStyle(document.querySelector('.md-article blockquote'), '::before').backgroundColor),
          };
        }, contrastOn.toString());
        assert.ok(c.td >= 1.4, `table border ${c.td}:1`);
        assert.ok(c.quote >= (theme === 'light' ? 1.25 : 2), `quote bar ${c.quote}:1`);
      });
    });
  }

  test('narrow panel: every diagram tool can be clicked; the text labels are at least 11px', async (h) => {
    await h.use(mdHost('diagram.md', DIAGRAM_DOC), { width: 260 }, async (view) => {
      await waitDiagram(view);
      await view.page.hover('.md-article .mermaid');
      const r = await view.eval(() =>
        [...document.querySelectorAll('.md-article .md-diagram-btn')].map((b) => {
          b.scrollIntoView({ block: 'center' });
          const x = b.getBoundingClientRect();
          const hit = document.elementFromPoint(x.left + x.width / 2, x.top + x.height / 2);
          return { act: b.dataset.act, hit: !!hit && b.contains(hit), size: parseFloat(getComputedStyle(b).fontSize) };
        }),
      );
      assert.deepEqual(r.filter((t) => !t.hit).map((t) => t.act), [], 'tools that cannot be clicked');
      assert.ok(r.every((t) => t.size >= 11), JSON.stringify(r.map((t) => t.size)));
    });
  });

  test('narrow panel: a jump from the floating table of contents closes it and gives the focus to its button', async (h) => {
    await h.use(mdHost('toc.md', RESIZE_DOC), { width: 400 }, async (view) => {
      await view.settle();
      if (await view.eval(() => document.querySelector('.md-toc').hidden)) await view.page.click('.md-toc-btn');
      await view.settle(500);
      assert.ok((await view.eval(() => document.querySelectorAll('.md-toc-row').length)) >= 2);
      await view.eval(() => document.querySelectorAll('.md-toc-row')[1].click());
      await view.settle(500);
      const after = await view.eval(() => ({ hidden: document.querySelector('.md-toc').hidden, focus: document.activeElement.classList.contains('md-toc-btn') }));
      assert.deepEqual(after, { hidden: true, focus: true });
    });
  });

  test('narrow panel: the closed state after a jump from the floating table of contents is saved like a normal close', async (h) => {
    await h.use(mdHost('toc-save.md', RESIZE_DOC), { width: 400 }, async (view) => {
      await view.settle();
      if (await view.eval(() => document.querySelector('.md-toc').hidden)) await view.page.click('.md-toc-btn');
      await view.settle(500);
      const saved = () =>
        view.eval(() => {
          for (let i = 0; i < sessionStorage.length; i++) {
            const state = JSON.parse(sessionStorage.getItem(sessionStorage.key(i)) || 'null');
            if (state && state.markdownToc) return state.markdownToc.open;
          }
          return null;
        });
      assert.equal(await saved(), true, 'opening is saved');
      await view.eval(() => document.querySelectorAll('.md-toc-row')[1].click());
      await view.settle(500);
      assert.equal(await view.eval(() => document.querySelector('.md-toc').hidden), true);
      assert.equal(await saved(), false, 'the close after the jump is saved too');
    });
  });

  test('a wide diagram is saved as a PNG at least as large as it is drawn', async (h) => {
    await h.use(mdHost('wide.md', wideDiagram(60)), {}, async (view) => {
      await waitDiagram(view);
      const vb = (await view.eval(() => document.querySelector('.md-article .mermaid > svg').getAttribute('viewBox'))).split(/[\s,]+/).map(Number);
      await view.eval(() => document.querySelector('.md-article .md-diagram-btn[data-act="savePng"]').click());
      await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'saveDiagram'), { timeout: 30000, polling: 50 });
      const size = pngSize((await view.posted('saveDiagram'))[0].data);
      assert.ok(vb[2] > 8192, `the test diagram is wider than the old 8192px cap (${vb[2]})`);
      assert.ok(size.w >= Math.floor(vb[2]) && size.w * size.h <= 32e6, `PNG ${size.w}x${size.h} for viewBox ${vb[2]}x${vb[3]}`);
    });
  });

  test('Save as PNG of a large diagram does not block the page for long (longest pause of a timer heartbeat)', async (h) => {
    const big = '```mermaid\nflowchart TB\n' + Array.from({ length: 24 }, (_, r) => Array.from({ length: 12 }, (_, c) => `  R${r}C${c}[Row ${r} column ${c}] --> R${r + 1}C${c}[Row ${r + 1} column ${c}]`).join('\n')).join('\n') + '\n```\n';
    await h.use(mdHost('big.md', big), {}, async (view) => {
      await waitDiagram(view);
      const save = () => view.eval(async () => {
        window.__posted.length = 0;
        let last = performance.now();
        let worst = 0;
        let on = true;
        const beat = () => {
          const now = performance.now();
          worst = Math.max(worst, now - last);
          last = now;
          if (on) setTimeout(beat, 0);
        };
        setTimeout(beat, 0);
        const started = performance.now();
        document.querySelector('.md-article .md-diagram-btn[data-act="savePng"]').click();
        while (!window.__posted.some((m) => m.type === 'saveDiagram')) await new Promise((res) => setTimeout(res, 20));
        on = false;
        return { worst: Math.round(worst), total: Math.round(performance.now() - started) };
      });
      await H.inTime(async () => {
        await view.page.waitForSelector('.md-article .md-diagram-btn[data-act="savePng"]:not([aria-disabled="true"])');
        const r = await save();
        const size = pngSize((await view.posted('saveDiagram'))[0].data);
        console.log(`[measure] PNG ${size.w}x${size.h} (${((size.w * size.h) / 1e6).toFixed(1)} Mpx): longest block ${r.worst} ms, total ${r.total} ms`);
        assert.ok(size.w * size.h > 4e6, `a large picture (${size.w}x${size.h})`);
        return r.worst;
      }, 250, 'longest block');
    });
  });

  test('Save as PNG: the tool is busy until the image is sent; a second click starts nothing', async (h) => {
    await h.use(mdHost('diagram.md', DIAGRAM_DOC), {}, async (view) => {
      await waitDiagram(view);
      const during = await view.eval(() => {
        const b = document.querySelector('.md-article .md-diagram-btn[data-act="savePng"]');
        b.click();
        const state = { busy: b.getAttribute('aria-disabled'), state: b.dataset.state || null };
        b.click();
        return state;
      });
      assert.deepEqual(during, { busy: 'true', state: 'busy' });
      await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'saveDiagram'), { timeout: 30000, polling: 50 });
      await view.after(1500);
      assert.equal((await view.posted('saveDiagram')).length, 1);
      assert.equal(await view.eval(() => document.querySelector('.md-article .md-diagram-btn[data-act="savePng"]').getAttribute('aria-disabled')), 'false');
    });
  });

  test('Copy that puts only the text on the clipboard does not show the done tick', async (h) => {
    await h.use(mdHost('diagram.md', DIAGRAM_DOC), {}, async (view) => {
      await waitDiagram(view);
      await view.eval(() => {
        navigator.clipboard.write = () => Promise.reject(new Error('no pictures here'));
      });
      await view.eval(() => document.querySelector('.md-article .md-diagram-btn[data-act="copy"]').click());
      await view.page.waitForFunction(() => /^(done|partial|failed)$/.test(document.querySelector('.md-article .md-diagram-btn[data-act="copy"]').dataset.state || ''), { timeout: 10000, polling: 50 });
      assert.equal(await view.eval(() => document.querySelector('.md-article .md-diagram-btn[data-act="copy"]').dataset.state), 'partial');
    });
  });

  test('only the diagram boxes take the (blocking) wheel listener; Ctrl+wheel over a diagram still zooms', async (h) => {
    await h.use(mdHost('diagram.md', DIAGRAM_DOC), {}, async (view) => {
      await waitDiagram(view);
      const cdp = await view.page.createCDPSession();
      const wheel = async (sel) => {
        const { result } = await cdp.send('Runtime.evaluate', { expression: `document.querySelector(${JSON.stringify(sel)})` });
        const { listeners } = await cdp.send('DOMDebugger.getEventListeners', { objectId: result.objectId });
        return listeners.filter((l) => l.type === 'wheel' && !l.passive).length;
      };
      assert.equal(await wheel('.md-view'), 0, 'no blocking wheel listener on the whole preview');
      assert.equal(await wheel('.md-article .mermaid'), 1);
      await view.eval(() => {
        const m = document.querySelector('.md-article .mermaid');
        const r = m.getBoundingClientRect();
        m.dispatchEvent(new WheelEvent('wheel', { ctrlKey: true, deltaY: -100, clientX: r.left + 20, clientY: r.top + 20, bubbles: true, cancelable: true }));
      });
      assert.match(await transform(view), /scale\(/);
      await cdp.detach();
    });
  });
});
