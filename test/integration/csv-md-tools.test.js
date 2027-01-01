// The CSV and Markdown tools of 0.2.5 in a REAL VS Code: from the menu, with mouse and keys, to the file on the disk. Only VS Code's
// save dialog (a window of Windows) is answered by the test.
'use strict';
const assert = require('node:assert/strict');
const path = require('node:path');
const vscode = require('vscode');
const h = require('./helpers');
const { gridDriver } = require('./webview-driver');

suite('CSV and Markdown tools: menu to file (0.2.5, real VS Code)', () => {
  const { showSaveDialog } = vscode.window;
  const made = [];
  const make = (name, text) => (made.push(name), h.writeBytes(name, Buffer.from(text)));
  /** The dialog answers with the name it proposes. */
  const answerDialog = () => {
    const asked = [];
    vscode.window.showSaveDialog = async (options) => {
      asked.push(path.basename(options.defaultUri.fsPath));
      made.push(asked.at(-1));
      return options.defaultUri;
    };
    return asked;
  };
  const written = (name) => h.waitFor(() => { try { return h.readBytes(name).toString() || undefined; } catch { return undefined; } }, { timeout: 30_000, message: `the file ${name}` });
  teardown(async () => {
    vscode.window.showSaveDialog = showSaveDialog;
    await vscode.commands.executeCommand('notifications.clearAll');
    await h.closeAll();
    for (const name of made.splice(0)) h.deleteFile(name);
  });

  test('CSV: sort by two columns from the menu and save; save a copy as JSON', async () => {
    const mark = h.logMark();
    const uri = make('zz-menu.csv', 'name,qty\r\nb,1\r\na,2\r\na,10\r\n');
    await h.openWith(uri);
    const v = await gridDriver();
    await v.cell('A', 1);
    await v.press('Shift+ArrowRight');
    await v.press('Shift+F10');
    await v.menu('Sort by several columns…');
    await h.waitFor(() => v.eval(() => !!document.querySelector('[role="dialog"].fv-dialog')?.contains(document.activeElement)), { message: 'the sort box' });
    await v.press('Enter');
    const document = vscode.workspace.textDocuments.find((d) => d.uri.toString() === uri.toString());
    const sorted = 'name,qty\r\na,2\r\na,10\r\nb,1\r\n';
    await h.waitFor(() => document.getText() === sorted, { message: 'the sorted text' });
    await v.press('Control+s');
    await h.waitFor(() => h.readBytes('zz-menu.csv').toString() === sorted, { message: 'the saved file' });
    const asked = answerDialog();
    await v.press('Shift+F10');
    await v.menu('Save a copy as');
    await v.menu('JSON (.json)…');
    assert.deepEqual(JSON.parse(await written('zz-menu.json')), [{ name: 'a', qty: 2 }, { name: 'a', qty: 10 }, { name: 'b', qty: 1 }]);
    assert.deepEqual(asked, ['zz-menu.json']);
    h.assertNoLogProblems(h.logSince(mark), 'sort and save a copy');
  });

  test('CSV: cut and paste moves the cells; one undo brings them back', async () => {
    const mark = h.logMark();
    const before = 'name,qty\r\nb,1\r\na,2\r\n';
    const uri = make('zz-cut.csv', before);
    await h.openWith(uri);
    const v = await gridDriver();
    await v.cell('A', 2);
    await v.press('Shift+ArrowDown');
    await v.press('Control+x');
    await h.waitFor(() => v.eval(() => /^Cut A2:A3/.test(document.querySelector('.fv-status-msg')?.textContent ?? '')), { message: 'the cut' });
    await v.cell('D', 2);
    await v.press('Control+v');
    const document = vscode.workspace.textDocuments.find((d) => d.uri.toString() === uri.toString());
    const after = 'name,qty\r\n,1,,b\r\n,2,,a\r\n';
    await h.waitFor(() => document.getText() === after, { message: 'the moved cells' });
    await v.press('Control+z');
    await h.waitFor(() => document.getText() === before, { message: 'undo' });
    await v.press('Control+y');
    await h.waitFor(() => document.getText() === after, { message: 'redo' });
    await v.press('Control+s');
    await h.waitFor(() => h.readBytes('zz-cut.csv').toString() === after, { message: 'the saved file' });
    h.assertNoLogProblems(h.logSince(mark), 'cut and paste');
  });

  test('Markdown, Edit: Ctrl+A and Ctrl+Z in the address field of a link work on the address, not on the document', async () => {
    const mark = h.logMark();
    const before = 'hello world\n';
    const uri = make('zz-link.md', before);
    await h.openWith(uri);
    const document = vscode.workspace.textDocuments.find((d) => d.uri.toString() === uri.toString());
    const v = await gridDriver(() => !!document.querySelector('.md-app'));
    await v.click('.md-mode-btn', 'Edit');
    await h.waitFor(() => v.eval(() => !!document.querySelector('.md-wysiwyg:not([hidden]) .ProseMirror p') && !document.querySelector('.md-insert-btn').disabled), { timeout: 60_000, message: 'Edit mode' });
    await v.click('.md-wysiwyg .ProseMirror p');
    await v.press('End');
    await v.type(' new');
    const typed = 'hello world new\n';
    await h.waitFor(() => document.getText() === typed, { message: 'the typed text' });
    await v.press('Control+Shift+ArrowLeft');
    await h.waitFor(() => v.eval(() => !!document.querySelector('.milkdown-toolbar[data-show="true"] .toolbar-item')), { message: 'the toolbar' });
    await v.clickAt(await v.eval(() => { const r = [...document.querySelectorAll('.milkdown-toolbar .toolbar-item')].at(-1).getBoundingClientRect(); return { cx: r.left + r.width / 2, cy: r.top + r.height / 2 }; }));
    await h.waitFor(() => v.eval(() => document.activeElement.matches('.ProseMirror ~ * input, input.input-area')), { message: 'the address field' });
    const value = () => v.eval(() => document.activeElement.value);
    await v.type('old');
    await v.press('Control+a');
    await v.type('n');
    await h.sleep(400);
    await v.type('ew');
    assert.equal(await value(), 'new');
    await v.press('Control+z');
    await h.sleep(400);
    assert.equal(document.getText(), typed);
    assert.equal(await value(), 'old');
    await v.press('Control+y');
    await h.sleep(400);
    assert.equal(await value(), 'new');
    await v.press('Enter');
    await h.waitFor(() => document.getText() === 'hello world [new](new)\n', { message: 'the link' });
    h.assertNoLogProblems(h.logSince(mark), 'the address of a link');
  });

  test('Markdown: a callout from the Insert menu is saved; More, Save as HTML writes the page', async () => {
    const mark = h.logMark();
    const uri = make('zz-menu.md', '# Plan\n\nText.\n');
    await h.openWith(uri);
    const v = await gridDriver(() => !!document.querySelector('.md-app'));
    await v.click('.md-mode-btn', 'Edit');
    await h.waitFor(() => v.eval(() => !!document.querySelector('.md-wysiwyg:not([hidden]) .ProseMirror p') && !document.querySelector('.md-insert-btn').disabled), { timeout: 60_000, message: 'Edit mode' });
    await v.click('.md-wysiwyg .ProseMirror p');
    if (await v.eval(() => !!document.querySelector('.md-insert-btn').offsetParent)) await v.click('.md-insert-btn');
    else {
      await v.click('.md-toolbar .fv-more');
      await v.menu('Insert');
    }
    await h.waitFor(() => v.eval(() => !!document.querySelector('.milkdown-slash-menu[data-show="true"]')), { message: 'the Insert menu' });
    await v.type('tip');
    await h.waitFor(() => v.eval(() => document.querySelectorAll('.milkdown-slash-menu .menu-group li').length === 1), { message: 'one entry' });
    await v.press('Enter');
    await h.waitFor(() => v.eval(() => getSelection().toString() === 'A better way to do it.'), { message: 'the selected text' });
    await v.type('go');
    await v.press('Control+s');
    const text = '# Plan\n\nText.\n\n> [!TIP]\n> go\n';
    await h.waitFor(() => h.readBytes('zz-menu.md').toString() === text, { message: 'the saved file' });
    const asked = answerDialog();
    await v.click('.md-toolbar .fv-more');
    await v.menu('Save as HTML…');
    const html = await written('zz-menu.html');
    assert.deepEqual(asked, ['zz-menu.html']);
    assert.match(html, /<title>Plan<\/title>[\s\S]*<h1[^>]*>Plan<\/h1>[\s\S]*markdown-alert-tip[\s\S]*go/);
    assert.doesNotMatch(html, /<script|user-content-/);
    h.assertNoLogProblems(h.logSince(mark), 'callout and Save as HTML');
  });
});
