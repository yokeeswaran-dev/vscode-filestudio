// Markdown Preview in a REAL VS Code (0.2.2): the header row of a long table stays at the top of the view, in a small and in a
// large file, while the mouse wheel scrolls. The details are in test/webview/md-table-head.webview.test.js.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const h = require('./helpers');
const { connection } = require('./webview-driver');

const TABLE = `| Name | Value |\n| --- | --- |\n${Array.from({ length: 150 }, (_, i) => `| row ${i} | ${i} |`).join('\n')}\n`;
const FILES = { 'zz-head-small.md': `# Start\n\n${TABLE}\n${'text\n\n'.repeat(60)}`, 'zz-head-large.md': `# Start\n\n${TABLE}\n${`${'Words of a paragraph. '.repeat(30)}\n\n`.repeat(700)}` };

/** Waits until the scrolling has ended: the same place in 15 frames, one after another. */
const scrollEnd = (cdp, ctx) =>
  cdp.evaluate(ctx, async () => {
    const view = document.querySelector('.md-view');
    for (let last = NaN, same = 0; same < 15; last = view.scrollTop) {
      await new Promise((r) => requestAnimationFrame(r));
      same = view.scrollTop === last ? same + 1 : 0;
    }
  });

suite('Markdown Preview: table headers (0.2.2, real VS Code)', () => {
  for (const [name, text] of Object.entries(FILES)) {
    test(`${name}: the header stays while the wheel scrolls through the table`, async () => {
      const uri = h.writeBytes(name, Buffer.from(text));
      const cdp = await connection();
      await h.openWith(uri);
      let ctx;
      await h.waitFor(async () => {
        for (const c of cdp.contexts.values()) {
          if (await cdp.evaluate(c, (large) => document.querySelector('.md-view .md-article')?.classList.contains('md-large') === large && document.querySelectorAll('.md-head-moves').length === 1, [name.includes('large')]).catch(() => false)) ctx = c;
        }
        return !!ctx;
      }, { timeout: 30_000, message: 'the table in the Preview' });
      const at = () => cdp.evaluate(ctx, () => {
        const top = document.querySelector('.md-view').getBoundingClientRect().top;
        const table = document.querySelector('.md-article table');
        return { table: table.getBoundingClientRect().top - top, head: table.tHead.getBoundingClientRect().top - top, violations: window.__headCsp?.length ?? 0 };
      });
      await cdp.evaluate(ctx, () => {
        window.__headCsp = [];
        document.addEventListener('securitypolicyviolation', (e) => window.__headCsp.push(e.violatedDirective));
      });
      const start = await at();
      assert.ok(start.table > 0 && start.head === start.table, JSON.stringify(start));
      const frame = await cdp.evaluate({ sessionId: cdp.page }, () => {
        const r = [...document.querySelectorAll('iframe.webview')].map((f) => f.getBoundingClientRect()).find((r) => r.width > 0);
        return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
      });
      await h.waitFor(async () => {
        await cdp.send('Input.dispatchMouseEvent', { type: 'mouseWheel', ...frame, deltaX: 0, deltaY: 240 }, cdp.page);
        return (await at()).table < -1000;
      }, { message: 'the wheel to scroll into the table' });
      await scrollEnd(cdp, ctx);
      const end = await at();
      assert.ok(Math.abs(end.head) <= 1, `the header is at the top: ${JSON.stringify(end)}`);
      assert.equal(end.violations, 0);
      if (process.env.FS_IT_SHOTS) {
        const { data } = await cdp.send('Page.captureScreenshot', { format: 'png' }, cdp.page);
        fs.writeFileSync(path.join(process.env.FS_IT_SHOTS, `${name}.png`), Buffer.from(data, 'base64'));
      }
      assert.equal(h.readBytes(uri).toString(), text, 'the file did not change');
      await h.closeAll();
      h.deleteFile(uri);
    });
  }

  test('keys with a high header: Page Down, Space and Page Up pass over no row; Shift+Up keeps the end of the selection below the header', async () => {
    const text = `# Keys\n\n${TABLE.replace('Name', 'Name of the row<br>2<br>3<br>4<br>5')}\n${'text\n\n'.repeat(60)}`;
    const uri = h.writeBytes('zz-head-keys.md', Buffer.from(text));
    const cdp = await connection();
    await h.openWith(uri);
    let ctx;
    await h.waitFor(async () => {
      for (const c of cdp.contexts.values()) if (await cdp.evaluate(c, () => document.querySelector('.md-article h1')?.textContent.includes('Keys') && !!document.querySelector('.md-head-moves')).catch(() => false)) ctx = c;
      return !!ctx;
    }, { timeout: 30_000, message: 'the table in the Preview' });
    const key = async (k, vk, shift = false) => {
      const e = { key: k, code: k === ' ' ? 'Space' : k, windowsVirtualKeyCode: vk, modifiers: shift ? 8 : 0 };
      await cdp.send('Input.dispatchKeyEvent', { type: k === ' ' ? 'keyDown' : 'rawKeyDown', ...e, ...(k === ' ' ? { text: ' ' } : {}) }, cdp.page);
      await cdp.send('Input.dispatchKeyEvent', { type: 'keyUp', ...e }, cdp.page);
    };
    /** The rows fully shown below the header, and a point in the first of them that is 200 px down. */
    const shown = () => cdp.evaluate(ctx, () => {
      const v = document.querySelector('.md-view').getBoundingClientRect();
      const table = document.querySelector('.md-article table');
      const head = table.tHead.getBoundingClientRect();
      const rows = [...table.tBodies[0].rows].map((r) => r.getBoundingClientRect());
      const at = rows.find((r) => r.top > v.top + 200);
      return { rows: rows.flatMap((r, i) => (r.top >= Math.max(v.top, head.bottom) - 1 && r.bottom <= v.bottom + 1 ? [i] : [])), head: head.bottom - v.top, x: at.left + 30, y: at.top + at.height / 2 };
    });
    const frame = await cdp.evaluate({ sessionId: cdp.page }, () => {
      const r = [...document.querySelectorAll('iframe.webview')].map((f) => f.getBoundingClientRect()).find((r) => r.width > 0);
      return { x: r.left, y: r.top };
    });
    const click = async ({ x, y }, count) => {
      for (let clickCount = 1; clickCount <= count; clickCount++) {
        for (const type of ['mousePressed', 'mouseReleased']) await cdp.send('Input.dispatchMouseEvent', { type, x: frame.x + x, y: frame.y + y, button: 'left', clickCount }, cdp.page);
      }
    };
    await click(await shown(), 1);
    for (const [k, vk] of [['PageDown', 34], ['PageUp', 33], [' ', 32]]) {
      const seen = new Set((await shown()).rows);
      for (let i = 0; i < 5; i++) {
        await key(k, vk);
        await scrollEnd(cdp, ctx); // a page scrolls smoothly
        for (const r of (await shown()).rows) seen.add(r);
      }
      const all = [...seen].sort((a, b) => a - b);
      assert.ok(all.length > 30, `${k}: ${all.length} rows`);
      assert.deepEqual(Array.from({ length: all.at(-1) - all[0] }, (_, i) => all[0] + i).filter((r) => !seen.has(r)), [], `${k}: rows never shown`);
    }
    await click(await shown(), 2);
    for (let i = 0; i < 24; i++) {
      await key('ArrowUp', 38, true);
    }
    await scrollEnd(cdp, ctx);
    const end = await cdp.evaluate(ctx, () => {
      const { focusNode, focusOffset, anchorNode } = getSelection();
      const range = document.createRange();
      range.setStart(focusNode, focusOffset);
      return { top: range.getBoundingClientRect().top - document.querySelector('.md-view').getBoundingClientRect().top, moved: focusNode !== anchorNode };
    });
    assert.ok(end.moved, 'the selection grew');
    const { head } = await shown();
    assert.ok(head > 100 && end.top >= head - 1, `the end of the selection at ${end.top}, the header down to ${head}`);
    assert.equal(h.readBytes(uri).toString(), text, 'the file did not change');
    await h.closeAll();
    h.deleteFile(uri);
  });
});
