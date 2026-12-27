// Markdown Preview in a REAL VS Code (0.2.2, SPEC-0.2.2-md-preview-plus, T3): Alt+Left goes back inside the Preview only
// while there is a place to go back to; else it is VS Code's own Go Back. The keys are real ones, sent to the window with
// webview-driver.js, so VS Code's own key handling of webviews takes part.
'use strict';
const assert = require('node:assert/strict');
const vscode = require('vscode');
const h = require('./helpers');
const { connection } = require('./webview-driver');

const DOC = `# Start\n\n[go](#far)\n\n${'text\n\n'.repeat(80)}## Far\n\n${'more\n\n'.repeat(80)}`;

// Alt+Left is Go Back on Windows only (Ctrl+Alt+- on Linux, Ctrl+- on macOS).
if (process.platform === 'win32') suite('Markdown Preview: Alt+Left (0.2.2, real VS Code)', () => {
  let cdp;
  let page;
  let first;
  let doc;
  setup(async () => {
    first = h.writeBytes('zz-back-first.txt', Buffer.from('first\n'));
    doc = h.writeBytes('zz-back.md', Buffer.from(DOC));
    cdp = await connection();
    page = { evaluate: (fn) => cdp.evaluate({ sessionId: cdp.page }, fn) };
  });
  teardown(async () => {
    assert.equal(h.readBytes(doc).toString(), DOC);
    await h.closeAll();
    h.deleteFile(first);
    h.deleteFile(doc);
  });

  /** The frame with our view. */
  async function viewFrame() {
    let found;
    await h.waitFor(async () => {
      for (const ctx of cdp.contexts.values()) {
        if (await cdp.evaluate(ctx, () => !!document.querySelector('.md-view .md-article h2')).catch(() => false)) found = ctx;
      }
      return !!found;
    }, { timeout: 30_000, message: 'the frame of the Preview' });
    return { evaluate: (fn) => cdp.evaluate(found, fn) };
  }
  const CODES = { Alt: 18, ArrowLeft: 37, ArrowRight: 39 };
  const send = (type, key, modifiers, autoRepeat = false) =>
    cdp.send('Input.dispatchKeyEvent', { type, key, code: key === 'Alt' ? 'AltLeft' : key, windowsVirtualKeyCode: CODES[key], modifiers, autoRepeat }, cdp.page);
  /** Alt + an arrow key; `repeats` = how often the held key repeats. */
  const altKey = async (key, repeats = 0) => {
    await send('rawKeyDown', 'Alt', 1);
    for (let i = 0; i <= repeats; i++) await send('rawKeyDown', key, 1, i > 0);
    await send('keyUp', key, 1);
    await send('keyUp', 'Alt', 0);
  };
  const altLeft = (repeats) => altKey('ArrowLeft', repeats);
  const nothingMore = () => new Promise((resolve) => setTimeout(resolve, 700)); // time for a second step that must not come
  const active = () => vscode.window.tabGroups.activeTabGroup.activeTab.input.uri.path.split('/').pop();

  test('with a place it moves the Preview and VS Code does nothing; without one VS Code goes back', async () => {
    await vscode.window.showTextDocument(first, { preview: false });
    await h.openWith(doc);
    const frame = await viewFrame();
    const top = () => frame.evaluate(() => document.querySelector('.md-view').scrollTop);
    await frame.evaluate(() => {
      const link = document.querySelector('.md-article a'); // no mouse needed: this test is about the keys
      link.focus();
      link.click();
    });
    await h.waitFor(async () => (await top()) > 500, { message: 'the jump' });
    const far = await top();
    // The jump moves only our view, not the page of VS Code around it (scrollIntoView cut 4 px of the toolbar).
    const moved = () => page.evaluate(() => [...document.querySelectorAll('.webview-overlay-content, .webview-overlay-content *')].map((e) => e.scrollTop).filter(Boolean));
    assert.deepEqual(await moved(), []);
    await altLeft();
    await h.waitFor(async () => (await top()) === 0, { message: 'the Preview to go back' });
    await nothingMore();
    assert.equal(active(), 'zz-back.md', 'the editor stays');
    // The Alt key alone must not open the menu bar: the keyboard is still in the Preview.
    const focus = await page.evaluate(() => `${document.activeElement.tagName}.${document.activeElement.className}`);
    assert.match(focus, /^IFRAME/, `the focus of the window: ${focus}`);
    await altKey('ArrowRight');
    await h.waitFor(async () => Math.abs((await top()) - far) <= 2, { message: 'Forward' });
    await altLeft(5); // a held key is one step and does not leave the file
    await h.waitFor(async () => (await top()) === 0, { message: 'the Preview to go back again' });
    await nothingMore();
    assert.deepEqual([await top(), active()], [0, 'zz-back.md']);
    await altLeft(); // the list is empty now
    await h.waitFor(() => active() === 'zz-back-first.txt', { message: "VS Code's own Go Back" });
  });
});
