// Markdown Text edit in the panel, in a REAL VS Code (0.2.4): real key presses, VS Code's own undo, save, text codec and disk watcher. What a
// change does to the text in detail: test/webview/md-text.webview.test.js.
'use strict';
const assert = require('node:assert/strict');
const vscode = require('vscode');
const h = require('./helpers');
const { gridDriver } = require('./webview-driver');

const DOC = '# Title\n\nhello world\n\n- item\n\t- tab  \n\n😀 end\n';

suite('Markdown Text edit (0.2.4, real VS Code)', () => {
  /** @type {import('vscode').Uri[]} */
  let files = [];
  teardown(async () => {
    await h.closeAll();
    for (const uri of files) h.deleteFile(uri);
    files = [];
  });

  const editable = async (uri) => {
    const ext = h.extension();
    const api = (await ext.activate()) ?? ext.exports;
    await h.waitFor(() => {
      try {
        const state = api.state(uri.toString());
        return state.viewReady && (state.editState?.kinds?.includes('mdText') || state.editState?.canEditAnyway);
      } catch {
        return false;
      }
    }, { timeout: 30_000, message: 'the save check' });
  };
  /** A file opened in FileStudio, in Text edit; `v` presses real keys. */
  async function open(name, bytes = DOC) {
    const uri = h.writeBytes(name, Buffer.from(bytes));
    files.push(uri);
    await h.openWith(uri);
    const document = await vscode.workspace.openTextDocument(uri);
    await editable(uri);
    const v = await gridDriver(() => !!document.querySelector('.md-app'));
    v.mode = async (mode) => {
      await v.eval((m) => document.querySelector(`.md-mode-btn[data-mode="${m}"]`).click(), mode);
      await h.waitFor(() => v.eval((m) => document.querySelector('.md-app').dataset.mode === m && !!document.querySelector({ preview: '.md-view', wysiwyg: '.md-wysiwyg .ProseMirror', text: '.md-text .cm-content' }[m])?.offsetParent, mode), { timeout: 30_000, message: `mode ${mode}` });
    };
    v.lines = () => v.eval(() => [...document.querySelectorAll('.cm-line')].map((l) => l.textContent));
    /** A click at the end of a line (from 1). */
    v.endOf = async (line) => {
      const p = await v.eval((n) => { const r = document.querySelectorAll('.cm-line')[n - 1].getBoundingClientRect(); return { cx: r.right - 4, cy: r.top + r.height / 2 }; }, line);
      await v.clickAt(p);
      await h.waitFor(() => v.eval(() => document.activeElement?.classList.contains('cm-content')), { message: 'the focus in the text' });
    };
    await v.mode('text');
    return { uri, document, v };
  }
  const textIs = (document, text, message) => h.waitFor(() => document.getText() === text, { message: message ?? `the document: ${JSON.stringify(text)}` });
  const fileIs = (uri, bytes) => h.waitFor(() => h.readBytes(uri).equals(Buffer.from(bytes)), { message: 'the bytes of the file' }).catch(() => assert.equal(h.readBytes(uri).toString(), bytes.toString(), 'the bytes of the file'));

  test('typing and Ctrl+S change only the typed bytes: LF, CRLF, BOM, no final line end, tabs, trailing spaces, emoji', async () => {
    const samples = { 'zz-text-lf.md': DOC, 'zz-text-crlf.md': DOC.replace(/\n/g, '\r\n'), 'zz-text-bom.md': `\ufeff${DOC}`, 'zz-text-nofinal.md': DOC.trimEnd() };
    for (const [name, source] of Object.entries(samples)) {
      const { uri, document, v } = await open(name, source);
      await v.endOf(3);
      await v.type('xy');
      await v.press('Control+s');
      await fileIs(uri, source.replace('world', 'worldxy'));
      await h.waitFor(() => !document.isDirty, { message: `${name}: saved` });
      await h.closeAll();
    }
  });

  test('windows1252: a character it cannot hold stays out of the file and is marked, the rest is saved', async () => {
    const latin = (text) => Buffer.from(text, 'latin1');
    const uri = h.writeBytes('zz-text-1252.md', latin('# Z\u00fcrich\n\nhello\n'));
    files.push(uri);
    const first = await vscode.workspace.openTextDocument(uri, { encoding: 'windows1252' });
    assert.equal(first.encoding, 'windows1252');
    const { document, v } = await open('zz-text-1252.md', latin('# Z\u00fcrich\n\nhello\n'));
    assert.equal(document.encoding, 'windows1252');
    await v.endOf(3);
    await v.type(' \u2192 \u00e9\ud83d\ude00!');
    await textIs(document, '# Z\u00fcrich\n\nhello  \u00e9!\n');
    await h.waitFor(async () => (await v.eval(() => [...document.querySelectorAll('.mdt-lost')].map((e) => e.textContent).join(''))) === '\u2192\ud83d\ude00', { message: 'the marks' });
    await v.press('Control+s');
    await fileIs(uri, latin('# Z\u00fcrich\n\nhello  \u00e9!\n'));
    assert.equal((await v.lines())[2], 'hello \u2192 \u00e9\ud83d\ude00!');
  });

  test('windows1252: Edit leaves a character it cannot hold out of the text and says so, the rest is saved', async () => {
    const latin = (text) => Buffer.from(text, 'latin1');
    const uri = h.writeBytes('zz-edit-1252.md', latin('# Z\u00fcrich\n\nhello\n'));
    files.push(uri);
    await vscode.workspace.openTextDocument(uri, { encoding: 'windows1252' });
    const { document, v } = await open('zz-edit-1252.md', latin('# Z\u00fcrich\n\nhello\n'));
    assert.equal(document.encoding, 'windows1252');
    await v.mode('wysiwyg');
    await v.clickAt(await v.eval(() => { const r = document.querySelector('.ProseMirror p').getBoundingClientRect(); return { cx: r.left + 10, cy: r.top + r.height / 2 }; }));
    await h.waitFor(() => v.eval(() => !!document.activeElement?.closest('.ProseMirror')), { message: 'the focus in the text' });
    await v.press('End');
    await v.type('a\u2192\u0416\u00e9b');
    await v.press('Control+s');
    await fileIs(uri, latin('# Z\u00fcrich\n\nhelloa\u00e9b\n'));
    assert.equal(document.getText(), '# Z\u00fcrich\n\nhelloa\u00e9b\n');
    assert.equal(await v.eval(() => document.querySelector('.ProseMirror p').textContent), 'helloa\u00e9b');
  });

  test('mixed line ends: the text is read-only until "Edit anyway", and the file is not touched', async () => {
    const source = '# T\r\n\nhello\r\nworld\n';
    const { uri, document, v } = await open('zz-text-mixed.md', source);
    await v.endOf(3);
    await v.type('xy');
    await v.press('Control+s');
    await v.mode('preview');
    assert.equal(document.isDirty, false);
    assert.ok(h.readBytes(uri).equals(Buffer.from(source)));
    await v.mode('text');
    assert.equal(await v.eval(() => !!document.querySelector('.md-anyway:not([hidden])')), true);
  });

  test('Ctrl+Z goes back over a mode switch: Text edit, Edit, Text edit are one history', async () => {
    const { document, v } = await open('zz-text-undo.md');
    await v.endOf(3);
    await v.type('ab');
    await v.mode('wysiwyg');
    const one = DOC.replace('world', 'worldab');
    await textIs(document, one);
    const p = await v.eval(() => { const r = document.querySelector('.ProseMirror h1').getBoundingClientRect(); return { cx: r.right - 4, cy: r.top + r.height / 2 }; });
    await v.clickAt(p);
    await v.press('End');
    await v.type('Z');
    await textIs(document, one.replace('# Title', '# TitleZ'));
    await v.mode('text');
    await v.endOf(1);
    await v.press('Control+z');
    await textIs(document, one, 'the undo of the typing in Edit');
    await h.waitFor(async () => (await v.lines())[0] === '# Title', { message: 'the text on the screen' });
    for (let i = 0; i < 5 && document.getText() !== DOC; i++) {
      const before = document.version;
      await v.press('Control+z');
      await h.waitFor(() => document.version !== before, { message: 'an undo' });
    }
    assert.equal(document.getText(), DOC);
    await h.waitFor(() => !document.isDirty, { message: 'clean again' });
    await v.press('Control+y');
    await h.waitFor(() => document.getText() !== DOC, { message: 'a redo' });
  });

  test('saving while typing (Ctrl+S and Save All) loses no key', async () => {
    const { uri, document, v } = await open('zz-text-save.md');
    await v.endOf(3);
    let typed = '';
    for (let i = 0; i < 6; i++) {
      const word = `w${i}abcdef`;
      typed += word;
      await v.type(word.slice(0, 4));
      if (i % 2) await v.press('Control+s');
      else void vscode.workspace.saveAll();
      await v.type(word.slice(4));
    }
    await v.press('Control+s');
    const wanted = DOC.replace('world', `world${typed}`);
    await fileIs(uri, wanted);
    await textIs(document, wanted);
    assert.equal((await v.lines())[2], `hello world${typed}`);
  });

  test('a change from outside comes in: on the disk while the file is clean, from another extension while the user types', async () => {
    const { uri, document, v } = await open('zz-text-out.md');
    h.writeBytes('zz-text-out.md', Buffer.from(`first\n${DOC}`));
    await h.waitFor(async () => (await v.lines())[0] === 'first', { timeout: 20_000, message: 'the new text on the screen' });
    await v.endOf(4);
    await v.type('AB');
    const edit = new vscode.WorkspaceEdit();
    edit.insert(uri, new vscode.Position(0, 0), 'top ');
    const applied = vscode.workspace.applyEdit(edit);
    await v.type('CD');
    assert.equal(await applied, true);
    await textIs(document, `top first\n${DOC.replace('world', 'worldABCD')}`);
    assert.equal((await v.lines())[3], 'hello worldABCD');
  });

  test('two panels of one file show the same text, and the typing of both is kept', async () => {
    const { uri, document, v } = await open('zz-text-two.md');
    await h.openWith(uri, undefined, { viewColumn: vscode.ViewColumn.Beside, preview: false });
    await h.waitFor(() => h.allTabs().filter((tab) => tab.input?.uri?.toString() === uri.toString()).length === 2, { message: 'two tabs' });
    const right = await gridDriver(() => !!document.querySelector('.md-app') && !document.querySelector('.cm-editor'), 50);
    await right.eval(() => document.querySelector('.md-mode-btn[data-mode="text"]').click());
    await h.waitFor(() => right.eval(() => !!document.querySelector('.md-text .cm-content')?.offsetParent), { timeout: 30_000, message: 'Text edit in the second panel' });
    // Both panels type without a pause between them: each edit is made on the text the other one has changed.
    const type = (view, line, text) =>
      view.eval((n, s) => {
        const at = document.querySelectorAll('.cm-line')[n - 1];
        document.querySelector('.cm-content').focus();
        const range = document.createRange();
        range.selectNodeContents(at);
        range.collapse(false);
        getSelection().removeAllRanges();
        getSelection().addRange(range);
        document.dispatchEvent(new Event('selectionchange'));
        document.execCommand('insertText', false, s);
      }, line, text);
    await Promise.all([type(v, 3, 'LEFT'), type(right, 1, 'RIGHT')]);
    const wanted = DOC.replace('world', 'worldLEFT').replace('# Title', '# TitleRIGHT');
    await textIs(document, wanted);
    for (const view of [v, right]) await h.waitFor(async () => (await view.eval(() => [...document.querySelectorAll('.cm-line')].map((l) => l.textContent).join('\n'))) === wanted, { message: 'the same text in both panels' });
  });

  test('closing right after typing: the tab is unsaved at the first key, and with auto save every key is in the file', async () => {
    const { uri, document, v } = await open('zz-text-close.md');
    await v.endOf(3);
    await v.type('a');
    await h.waitFor(() => document.isDirty, { interval: 10, timeout: 3000, message: 'the unsaved mark' });
    await v.press('Control+s');
    await h.waitFor(() => !document.isDirty, { message: 'saved' });
    const files = vscode.workspace.getConfiguration('files');
    await files.update('autoSave', 'onFocusChange', vscode.ConfigurationTarget.Workspace);
    try {
      await v.type('bcdefg');
      await h.waitFor(() => document.isDirty, { interval: 5, message: 'the first key in VS Code' });
      await vscode.commands.executeCommand('workbench.action.closeActiveEditor');
      await fileIs(uri, DOC.replace('world', 'worldabcdefg'));
    } finally {
      await files.update('autoSave', undefined, vscode.ConfigurationTarget.Workspace);
    }
  });

  test('"Open in VS Code text editor" takes the last keys along; the way back is Text edit again', async () => {
    const { uri, document, v } = await open('zz-text-vscode.md');
    await v.endOf(3);
    await v.type('last');
    await v.eval(() => document.querySelector('.md-vscode-btn').click());
    await h.waitFor(() => vscode.window.activeTextEditor?.document.uri.toString() === uri.toString(), { message: "VS Code's text editor" });
    assert.equal(document.getText(), DOC.replace('world', 'worldlast'));
    assert.equal(document.isDirty, true);
    await vscode.commands.executeCommand('fileStudio.markdownBack');
    const back = await gridDriver(() => !!document.querySelector('.md-text .cm-content')?.offsetParent);
    await h.waitFor(async () => (await back.eval(() => document.querySelectorAll('.cm-line')[2]?.textContent)) === 'hello worldlast', { message: 'Text edit with the text' });
  });
});
