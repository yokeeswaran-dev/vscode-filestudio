// Edit mode in a REAL VS Code (0.2.4): a section moved with the mouse is one change of the file and one undo step, an impossible
// place changes nothing, and Alt+Up / Alt+Down reach the editor. Mouse and keys go through the window (webview-driver.js).
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vscode = require('vscode');
const h = require('./helpers');
const { connection } = require('./webview-driver');

const A = '## One\n\nFirst text.\n\n* a\n* b\n\n';
const B = '## Two\n\n```js\nconst a = 1;\nconst b = 2;\nconst c = 3;\n```\n\n';
const DOC = `# Top\n\n${A}${B}## Three\n\nLast text.\n`;
const CODES = { Alt: 18, Control: 17, ArrowUp: 38, ArrowDown: 40, z: 90 };

suite('Markdown Edit: moving a part (0.2.4, real VS Code)', () => {
  let uri;
  let cdp;
  let ctx;
  let document;
  setup(async () => {
    uri = h.writeBytes('zz-move.md', Buffer.from(DOC));
    cdp = await connection();
    await h.openWith(uri);
    document = await vscode.workspace.openTextDocument(uri);
    const run = (c, fn, ...args) => cdp.evaluate(c, fn, args).catch(() => false);
    await h.waitFor(async () => {
      for (const c of cdp.contexts.values()) if (await run(c, () => !!document.querySelector('.md-mode-btn[data-mode="wysiwyg"]'))) ctx = c;
      return !!ctx;
    }, { timeout: 60_000, message: 'the view' });
    await h.waitFor(async () => run(ctx, () => {
      const on = document.querySelector('.md-wysiwyg:not([hidden]) .ProseMirror[contenteditable="true"] h2');
      if (!on && document.querySelector('.md-mode-btn[data-mode="wysiwyg"]')?.getAttribute('aria-checked') !== 'true') document.querySelector('.md-mode-btn[data-mode="wysiwyg"]').click();
      return !!on;
    }), { timeout: 60_000, message: 'Edit mode' });
  });
  teardown(async () => {
    ctx = undefined;
    await vscode.commands.executeCommand('workbench.action.files.revert');
    await h.closeAll();
    h.deleteFile(uri);
  });
  const inView = (fn, ...args) => cdp.evaluate(ctx, fn, args);
  const mouse = async (type, x, y, buttons = 0) => {
    const { result } = await cdp.send('Runtime.evaluate', { expression: "(() => { const r = [...document.querySelectorAll('iframe.webview')].map((f) => f.getBoundingClientRect()).find((r) => r.width > 0); return { x: r.left, y: r.top }; })()", returnByValue: true }, cdp.page);
    await cdp.send('Input.dispatchMouseEvent', { type, x: result.value.x + x, y: result.value.y + y, buttons, ...(type === 'mouseMoved' ? {} : { button: 'left', clickCount: 1 }) }, cdp.page);
  };
  const box = (text) => inView((text) => {
    const r = [...document.querySelectorAll('.md-wysiwyg .ProseMirror > *')].find((e) => e.textContent.includes(text)).getBoundingClientRect();
    return { x: r.left, y: r.top, h: r.height };
  }, text);
  /** Holds the section of `text` and moves the pointer to a point; the state is the one asked for. */
  const hold = async (text, to, possible) => {
    const b = await box(text);
    let grip;
    await h.waitFor(async () => {
      await mouse('mouseMoved', b.x + 150 + Math.random() * 4, b.y + b.h / 2);
      grip = await inView((y) => {
        const g = document.querySelector('.milkdown-block-handle[data-show="true"] .operation-item:last-child')?.getBoundingClientRect();
        return g && Math.abs(g.top + g.height / 2 - y) < 12 && { x: g.left + g.width / 2, y: g.top + g.height / 2 };
      }, b.y + b.h / 2);
      return !!grip;
    }, { message: `the handle of ${text}` });
    await mouse('mouseMoved', grip.x, grip.y);
    await mouse('mousePressed', grip.x, grip.y, 1);
    await mouse('mouseMoved', to.x, to.y - 8, 1);
    await mouse('mouseMoved', to.x, to.y, 1);
    await h.waitFor(() => inView((ok) => document.body.classList.contains('md-moving') && document.body.classList.contains('md-move-no') !== ok, possible), { message: possible ? 'a possible place' : 'an impossible place' });
  };
  const key = async (mod, bits, name) => {
    const send = (type, k, modifiers) => cdp.send('Input.dispatchKeyEvent', { type, key: k, code: k === 'z' ? 'KeyZ' : k.startsWith('Arrow') ? k : `${k}Left`, windowsVirtualKeyCode: CODES[k], modifiers }, cdp.page);
    await send('rawKeyDown', mod, bits);
    await send('rawKeyDown', name, bits);
    await send('keyUp', name, bits);
    await send('keyUp', mod, 0);
  };
  const picture = async (name) => {
    if (!process.env.FS_IT_PICTURES) return;
    const { data } = await cdp.send('Page.captureScreenshot', { format: 'png' }, cdp.page);
    fs.writeFileSync(`${process.env.FS_IT_PICTURES}/${name}.png`, Buffer.from(data, 'base64'));
  };

  test('21-24: the mouse moves a section, one undo brings it back; an impossible place changes nothing; Alt+Up', async () => {
    const code = await box('const a');
    await hold('One', { x: code.x + 200, y: code.y + code.h / 2 }, false);
    assert.equal(await inView(() => document.querySelector('.md-move-line').hidden), true);
    await picture('vscode-impossible');
    await mouse('mouseReleased', code.x + 200, code.y + code.h / 2);
    await h.waitFor(() => inView(() => !document.body.classList.contains('md-moving')), { message: 'the end of the drag' });
    assert.equal(document.getText(), DOC);
    assert.equal(document.isDirty, false);

    const three = await box('Three');
    await hold('One', { x: three.x + 200, y: three.y + 3 }, true);
    assert.equal(await inView(() => document.querySelector('.md-move-line').hidden), false);
    await picture('vscode-possible');
    await mouse('mouseReleased', three.x + 200, three.y + 3);
    const moved = `# Top\n\n${B}${A}## Three\n\nLast text.\n`;
    await h.waitFor(() => document.getText() === moved, { message: 'the move in the document' });
    await key('Control', 2, 'z');
    await h.waitFor(() => document.getText() === DOC, { message: 'one undo' });
    await h.waitFor(() => inView(() => document.querySelector('.ProseMirror > h2')?.textContent === 'One'), { message: 'the undo in the view' });

    const two = await box('Two');
    await mouse('mousePressed', two.x + 30, two.y + two.h / 2, 1);
    await mouse('mouseReleased', two.x + 30, two.y + two.h / 2);
    await h.waitFor(() => inView(() => document.getSelection().anchorNode?.parentElement?.closest('h2')?.textContent === 'Two'), { message: 'the caret' });
    await key('Alt', 1, 'ArrowUp');
    await h.waitFor(() => document.getText() === moved, { message: 'Alt+Up' });
  });
});
