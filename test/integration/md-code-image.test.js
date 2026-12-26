// Markdown Preview in a REAL VS Code (0.2.2): the buttons of a long code block and an image in full screen, with the CSP and
// the resource addresses of VS Code. The keys are real ones (webview-driver.js), so VS Code's own key handling takes part.
'use strict';
const assert = require('node:assert/strict');
const vscode = require('vscode');
const h = require('./helpers');
const { connection } = require('./webview-driver');

const LINE = `const text = "${'long words '.repeat(60)}";`;
const DOC = `# Code and image\n\n![Picture](images/sample.png)\n\n\`\`\`js\n${Array.from({ length: 120 }, () => LINE).join('\n')}\n\`\`\`\n`;
const CODES = { Enter: 13, Escape: 27, End: 35, '+': 187 };

suite('Markdown Preview: code block buttons and image in full screen (0.2.2, real VS Code)', () => {
  test('Copy stays in reach, a block wraps, an image opens in full screen from the keyboard; the file does not change', async () => {
    const uri = h.writeBytes('zz-code-image.md', Buffer.from(DOC));
    const mark = h.logMark();
    try {
      await h.openWith(uri);
      const cdp = await connection();
      let frame;
      await h.waitFor(async () => {
        for (const ctx of cdp.contexts.values()) if (await cdp.evaluate(ctx, () => !!document.querySelector('.md-article img')?.naturalWidth).catch(() => false)) frame = ctx;
        return !!frame;
      }, { timeout: 30_000, message: 'the picture in the Preview' });
      const page = (fn) => cdp.evaluate(frame, fn);
      const key = async (k) => {
        const event = { key: k, code: k === '+' ? 'Equal' : k, windowsVirtualKeyCode: CODES[k], ...(k === '+' ? { text: '+' } : k === 'Enter' ? { text: '\r' } : {}) };
        await cdp.send('Input.dispatchKeyEvent', { type: event.text ? 'keyDown' : 'rawKeyDown', ...event }, cdp.page);
        await cdp.send('Input.dispatchKeyEvent', { type: 'keyUp', ...event, text: undefined }, cdp.page);
      };

      await page(() => document.querySelector('.md-article img').focus());
      await key('Enter');
      await h.waitFor(() => page(() => !!document.querySelector('.fv-menu')), { message: 'the image menu' });
      await key('End');
      await key('Enter');
      await h.waitFor(() => page(() => !!document.querySelector('.md-diagram-stage > img')?.naturalWidth), { message: 'the picture in full screen' });
      await key('+');
      await h.waitFor(() => page(() => /scale\(1\.25\)/.test(document.querySelector('.md-diagram-stage > img').style.transform)), { message: 'the zoom' });
      await key('Escape');
      await h.waitFor(() => page(() => !document.querySelector('.md-diagram-full') && document.activeElement.localName === 'img'), { message: 'Escape closes it' });

      await page(() => {
        document.querySelector('.md-view').scrollTop = 1200;
        document.querySelector('.md-article pre').dispatchEvent(new PointerEvent('pointerover', { bubbles: true }));
      });
      const code = () =>
        page(() => {
          const pre = document.querySelector('.md-article pre');
          const top = document.querySelector('.md-view').getBoundingClientRect().top;
          return [Math.round(document.querySelector('.md-copy-button').getBoundingClientRect().top - top), pre.scrollWidth > pre.clientWidth];
        });
      assert.deepEqual(await code(), [7, true], 'Copy at the top of the view; the lines are too long');
      await page(() => document.querySelector('.md-wrap-button').click());
      assert.deepEqual(await code(), [7, false], 'wrapped');
      const tab = vscode.window.tabGroups.activeTabGroup.activeTab;
      assert.deepEqual([tab.isDirty, h.readBytes(uri).toString()], [false, DOC]);
      h.assertNoLogProblems(h.logSince(mark), 'the Preview');
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });
});
