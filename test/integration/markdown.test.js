// Markdown modes in a REAL VS Code (v0.2.0, P6): the host side with VS Code's own APIs (text codec for the save check,
// applyEdit, save participants, undo, text editors beside). The webview is the real one; its typing cannot be simulated,
// so edits are delivered through the test API (`post`) as if the webview had sent them.
'use strict';
const assert = require('node:assert/strict');
const vscode = require('vscode');
const h = require('./helpers');

const DOC = '# Title\n\nhello world\n\n- item\n';

async function api() {
  const ext = h.extension();
  assert.ok(ext, 'extension loaded');
  const exp = await ext.activate();
  const value = exp ?? ext.exports;
  assert.ok(value && typeof value.post === 'function', 'the test API is available');
  return value;
}

/**
 * Waits until the real webview has reported 'ready'. A 'ready' starts a new life of the panel (the answers to edits that
 * were sent before it are dropped on purpose), so a test must not post before it. The host answers a mode request with a
 * rendering only once the webview is ready.
 */
async function webviewReady(t, uri) {
  await h.waitFor(
    async () => (await t.post(uri.toString(), { type: 'setMode', mode: 'preview' })).some((m) => m.type === 'markdownUpdate' || m.type === 'init'),
    { timeout: 30_000, message: 'the webview to be ready' },
  );
}

/** A copy of a Markdown text in the workspace, opened in FileStudio; returns the document and the test API. */
async function openCopy(name, bytes) {
  const uri = h.writeBytes(name, bytes);
  await h.openWith(uri);
  const document = await vscode.workspace.openTextDocument(uri);
  const t = await api();
  await h.waitFor(() => {
    try {
      return t.state(uri.toString()).editState && t.state(uri.toString()).editState.kinds?.includes('mdText');
    } catch {
      return false;
    }
  }, { timeout: 15_000, message: 'the save check to finish (kinds has mdText)' });
  await webviewReady(t, uri);
  return { uri, document, t };
}

let editId = 1000;
function edit(document, oldText, text) {
  const start = document.getText().indexOf(oldText);
  assert.ok(start >= 0);
  return { type: 'edit', editId: editId++, baseVersion: document.version, intent: { kind: 'mdText', edits: [{ start, end: start + oldText.length, oldText, text }] } };
}
const resultOf = (messages) => messages.find((m) => m.type === 'editResult');

suite('Markdown Edit mode host (real VS Code)', () => {
  teardown(() => h.closeAll());

  test('open -> every mode -> save: the bytes are identical (LF, CRLF, BOM, no final newline, tabs, trailing spaces)', async () => {
    const samples = {
      'zz-lf.md': Buffer.from(DOC),
      'zz-crlf.md': Buffer.from(DOC.replace(/\n/g, '\r\n')),
      'zz-bom.md': Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from(DOC)]),
      'zz-nofinal.md': Buffer.from('# T\n\nabc'),
      'zz-tabs.md': Buffer.from('# T\n\n\tindented\ttab  \n\ntrailing spaces   \n'),
    };
    for (const [name, bytes] of Object.entries(samples)) {
      const { uri, document, t } = await openCopy(name, bytes);
      try {
        for (const mode of ['wysiwyg', 'preview', 'text']) {
          await t.post(uri.toString(), { type: 'setMode', mode });
        }
        await vscode.commands.executeCommand('workbench.action.files.save');
        await h.sleep(500); // time for a change that must not come
        assert.ok(h.readBytes(uri).equals(bytes), `${name}: bytes changed`);
        assert.equal(document.isDirty, false, `${name}: dirty`);
      } finally {
        await h.closeAll();
        h.deleteFile(uri);
      }
    }
  });

  test('Edit mode edit through the host: only the typed word changes; undo restores the bytes; save writes it', async () => {
    const { uri, document, t } = await openCopy('zz-edit.md', Buffer.from(DOC));
    try {
      await t.post(uri.toString(), { type: 'setMode', mode: 'wysiwyg' });
      const result = resultOf(await t.post(uri.toString(), edit(document, 'world', 'there')));
      assert.equal(result.accepted, true);
      assert.equal(document.getText(), DOC.replace('world', 'there'));
      assert.equal(document.isDirty, true);
      await h.focusTab(h.findTab(uri));
      await t.post(uri.toString(), { type: 'command', id: 'undo' });
      await h.waitFor(() => document.getText() === DOC, { message: 'undo' });
      await h.waitFor(() => !document.isDirty, { message: 'clean after undo' });
      await t.post(uri.toString(), edit(document, 'world', 'again'));
      await t.post(uri.toString(), { type: 'command', id: 'save' });
      await h.waitFor(() => h.readBytes(uri).toString() === DOC.replace('world', 'again'), { message: 'the saved file' });
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });

  test('Tools (0.2.5): table of contents, tidy a table, a pasted picture: one undo step each, saved, the picture is a new file', async () => {
    const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
    const text = '# T\r\n\r\n|a|b|\r\n|-|-|\r\n|1|2|\r\n\r\n## One\r\n';
    const { uri, document, t } = await openCopy('zz-tools.md', Buffer.from(text));
    const pictures = [];
    try {
      await t.post(uri.toString(), { type: 'setMode', mode: 'wysiwyg' });
      await h.focusTab(h.findTab(uri));
      const tidy = text.replace('|a|b|\r\n|-|-|\r\n|1|2|', '| a   | b   |\r\n| --- | --- |\r\n| 1   | 2   |');
      await t.post(uri.toString(), { type: 'mdTool', op: 'tidyTable', line: 2 });
      assert.equal(document.getText(), tidy);
      await t.post(uri.toString(), { type: 'mdTool', op: 'toc', line: 0 });
      assert.equal(document.getText(), tidy.replace('# T\r\n', '# T\r\n\r\n<!-- toc -->\r\n\r\n- [One](#one)\r\n\r\n<!-- tocstop -->\r\n'));
      const done = document.getText();
      await t.post(uri.toString(), { type: 'command', id: 'undo' });
      await h.waitFor(() => document.getText() === tidy, { message: 'undo of the table of contents' });
      await t.post(uri.toString(), { type: 'command', id: 'undo' });
      await h.waitFor(() => document.getText() === text && !document.isDirty, { message: 'undo of the tidy table' });
      await t.post(uri.toString(), { type: 'command', id: 'redo' });
      await h.waitFor(() => document.getText() === tidy, { message: 'redo of the tidy table' });
      await t.post(uri.toString(), { type: 'command', id: 'redo' });
      await h.waitFor(() => document.getText() === done, { message: 'redo of the table of contents' });
      for (const name of ['zz-pasted.png', 'zz-pasted-1.png']) {
        const answer = (await t.post(uri.toString(), { type: 'addPicture', name: 'zz-pasted.png', data: png })).find((m) => m.type === 'mdPicture');
        assert.equal(answer?.link?.src, name, JSON.stringify(answer));
        pictures.push(name);
        assert.ok(h.readBytes(name).equals(Buffer.from(png, 'base64')));
      }
      await t.post(uri.toString(), { type: 'command', id: 'save' });
      await h.waitFor(() => h.readBytes(uri).toString() === done, { message: 'the saved file' });
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
      for (const name of pictures) h.deleteFile(name);
    }
  });

  test('a stale edit and an edit that would change another block are refused; nothing changes', async () => {
    const { uri, document, t } = await openCopy('zz-refuse.md', Buffer.from('Intro.\n\nA paragraph\n- item\n'));
    try {
      const stale = { ...edit(document, 'Intro', 'Outro'), baseVersion: document.version - 1 };
      assert.equal(resultOf(await t.post(uri.toString(), stale)).code, 'stale');
      const blocked = resultOf(await t.post(uri.toString(), edit(document, '- item', 'item')));
      assert.deepEqual([blocked.accepted, blocked.code], [false, 'blocked']);
      assert.equal(document.getText(), 'Intro.\n\nA paragraph\n- item\n');
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });

  test('mixed line breaks: the save check (real VS Code text codec) offers "Edit anyway"; accepted, the edit works', async () => {
    const uri = h.writeBytes('zz-mixed.md', Buffer.from('a\r\n\nb\r\n'));
    await h.openWith(uri);
    const document = await vscode.workspace.openTextDocument(uri);
    const t = await api();
    try {
      const state = await h.waitFor(() => {
        try {
          const s = t.state(uri.toString()).editState;
          return s && s.code === 'fidelity' && s.canEditAnyway ? s : undefined;
        } catch {
          return undefined;
        }
      }, { timeout: 15_000, message: 'the fidelity state' });
      assert.deepEqual(state.kinds, []);
      await webviewReady(t, uri);
      const refused = resultOf(await t.post(uri.toString(), edit(document, 'b', 'bb')));
      assert.equal(refused.code, 'fidelity');
      t.answer('fidelity', 'Edit anyway');
      await t.post(uri.toString(), { type: 'editAnyway' });
      await h.waitFor(() => t.state(uri.toString()).editState?.kinds?.includes('mdText'), { message: 'accepted' });
      const answered = await t.post(uri.toString(), edit(document, 'b', 'bb'));
      assert.equal(resultOf(answered)?.accepted, true, JSON.stringify(answered).slice(0, 600));
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });

  const tabsOf = (uri) =>
    vscode.window.tabGroups.all.flatMap((g) => g.tabs).filter((tab) => tab.input && tab.input.uri && tab.input.uri.toString() === uri.toString());

  test('"Open in VS Code text editor" switches the SAME tab to the plain text editor (no split view); Open with FileStudio brings FileStudio back', async () => {
    const { uri, t } = await openCopy('zz-textedit.md', Buffer.from(DOC));
    try {
      assert.equal(tabsOf(uri).length, 1);
      await t.post(uri.toString(), { type: 'setMode', mode: 'vscode' });
      await h.waitFor(() => tabsOf(uri).length === 1 && tabsOf(uri)[0].input instanceof vscode.TabInputText, { message: 'one plain text tab' });
      assert.equal(vscode.window.tabGroups.all.length, 1, 'no second editor group (no split view)');
      assert.equal(vscode.window.visibleTextEditors.filter((e) => e.document.uri.toString() === uri.toString()).length, 1);
      // back to FileStudio
      await vscode.commands.executeCommand('fileStudio.openWith', uri);
      await h.waitFor(() => tabsOf(uri).some((tab) => tab.input instanceof vscode.TabInputCustom), { message: 'the FileStudio tab' });
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });

  // Closing a dirty custom tab asks Save / Don't Save; tests answer "Don't Save", which reverted the shared document.
  for (const mode of ['preview', 'wysiwyg', 'text']) {
    test(`VS Code's text editor with unsaved changes (from ${mode}) keeps the changes and the dirty state in ONE text tab`, async () => {
      const { uri, document, t } = await openCopy(`zz-textedit-dirty-${mode}.md`, Buffer.from(DOC));
      try {
        await t.post(uri.toString(), { type: 'setMode', mode });
        assert.equal(resultOf(await t.post(uri.toString(), edit(document, 'world', 'there'))).accepted, true);
        const wanted = DOC.replace('world', 'there');
        assert.equal(document.isDirty, true);
        await t.post(uri.toString(), { type: 'setMode', mode: 'vscode' });
        await h.waitFor(() => tabsOf(uri).length === 1 && tabsOf(uri)[0].input instanceof vscode.TabInputText, { message: 'one plain text tab' });
        await h.sleep(1000);
        assert.equal(document.getText(), wanted, 'the unsaved change is kept');
        assert.equal(document.isDirty, true, 'the document is still dirty');
        assert.equal(h.readBytes(uri).toString(), DOC, 'nothing was saved');
      } finally {
        await h.closeAll();
        h.deleteFile(uri);
      }
    });
  }

  test('Save All with an Edit mode panel: the real webview answers the flush request and the save goes on', async () => {
    const { uri, document, t } = await openCopy('zz-flush.md', Buffer.from(DOC));
    try {
      await t.post(uri.toString(), { type: 'setMode', mode: 'wysiwyg' });
      await t.post(uri.toString(), edit(document, 'world', 'there'));
      const started = Date.now();
      await vscode.workspace.saveAll();
      await h.waitFor(() => h.readBytes(uri).toString() === DOC.replace('world', 'there'), { message: 'saved' });
      assert.ok(Date.now() - started < 5000);
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });

  test('Save All while an edit is still on its way: the save waits for the edit (the typing is in the saved file)', async () => {
    const { uri, document, t } = await openCopy('zz-flush2.md', Buffer.from(DOC));
    try {
      await t.post(uri.toString(), { type: 'setMode', mode: 'wysiwyg' });
      // (Save All only saves dirty documents: a first, finished edit makes it dirty)
      assert.equal(resultOf(await t.post(uri.toString(), edit(document, 'world', 'there'))).accepted, true);
      // the second edit is sent but not awaited: it is queued when VS Code starts the save; the real webview's `flushed`
      // reply must not release the save before that edit is applied (contract §9.3)
      const posted = t.post(uri.toString(), edit(document, 'item', 'thing'));
      await vscode.workspace.saveAll();
      assert.equal(resultOf(await posted).accepted, true);
      const wanted = DOC.replace('world', 'there').replace('item', 'thing');
      await h.waitFor(() => h.readBytes(uri).toString() === wanted, { message: 'the saved file has both edits' });
      assert.equal(document.isDirty, false);
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });

  test('undo is only run when the FileStudio tab is the active one (two editor groups)', async () => {
    const { uri, document, t } = await openCopy('zz-guard.md', Buffer.from(DOC));
    const other = h.writeBytes('zz-guard-other.txt', Buffer.from('another file\n'));
    try {
      await t.post(uri.toString(), { type: 'setMode', mode: 'wysiwyg' });
      assert.equal(resultOf(await t.post(uri.toString(), edit(document, 'world', 'there'))).accepted, true);
      // another editor in the group beside takes the focus: VS Code's undo would act on THAT editor
      await vscode.window.showTextDocument(other, { viewColumn: vscode.ViewColumn.Beside, preview: false });
      const active = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
      assert.ok(active instanceof vscode.TabInputText, 'the other file is active');
      const mark = h.logMark();
      await t.post(uri.toString(), { type: 'command', id: 'undo' });
      await h.waitFor(() => h.logSince(mark).some((e) => e.text.includes("'undo' for") && e.text.includes('zz-guard.md') && e.text.includes('not run')), { message: 'the refused undo in the log' });
      assert.equal(document.getText(), DOC.replace('world', 'there'), 'nothing was undone');
      assert.equal(await vscode.workspace.openTextDocument(other).then((d) => d.getText()), 'another file\n', 'the other file is untouched');
      // the other editor has an edit of its own to undo: VS Code's undo must not reach it from the FileStudio tab.
      // In real use the key press comes from the webview, which has the keyboard focus. The hidden test window often has
      // no OS focus: then the webview cannot take the focus and the text editor that had it keeps the text focus, so
      // VS Code's undo goes there (focused text editor first). So the other file is reopened without taking the focus.
      // Scope: this checks that FileStudio's own undo picks the right document, not the "text editor had the focus" case.
      await vscode.window.tabGroups.close(h.findTab(other));
      await h.waitFor(() => vscode.window.tabGroups.all.length === 1, { message: 'the other group to close' });
      await vscode.window.showTextDocument(other, { viewColumn: vscode.ViewColumn.Beside, preview: false, preserveFocus: true });
      const otherDoc = await vscode.workspace.openTextDocument(other);
      const typed = new vscode.WorkspaceEdit();
      typed.insert(other, new vscode.Position(0, 0), 'X');
      assert.equal(await vscode.workspace.applyEdit(typed), true);
      await h.focusTab(h.findTab(uri));
      await h.waitFor(() => {
        const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
        return input instanceof vscode.TabInputCustom && input.uri.toString() === uri.toString();
      }, { message: 'the FileStudio tab to be the active one' });
      await t.post(uri.toString(), { type: 'command', id: 'undo' });
      await h.waitFor(() => document.getText() === DOC || otherDoc.getText() !== 'Xanother file\n', { message: 'the undo to act on one of the files' });
      const now = JSON.stringify({ md: document.getText(), other: otherDoc.getText() });
      assert.equal(document.getText(), DOC, 'undo on the active FileStudio tab: ' + now);
      assert.equal(otherDoc.getText(), 'Xanother file\n', 'the other file keeps its edit (the undo did not reach it): ' + now);
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
      h.deleteFile(other);
    }
  });

  test('read-only (files.readonlyInclude): edits are refused and Edit mode is not offered', async () => {
    const config = vscode.workspace.getConfiguration('files');
    const { uri, document, t } = await openCopy('zz-ro.md', Buffer.from(DOC));
    try {
      await config.update('readonlyInclude', { '**/zz-ro.md': true }, vscode.ConfigurationTarget.Workspace);
      await h.waitFor(() => t.state(uri.toString()).editState?.code === 'readOnly', { message: 'the read-only state' });
      const refused = resultOf(await t.post(uri.toString(), edit(document, 'world', 'there')));
      assert.deepEqual([refused.accepted, refused.code], [false, 'readOnly']);
    } finally {
      await config.update('readonlyInclude', undefined, vscode.ConfigurationTarget.Workspace);
      await h.closeAll();
      h.deleteFile(uri);
    }
  });

  test('kill switch: Edit mode edits are refused (disabled); Text edit still works', async () => {
    const config = vscode.workspace.getConfiguration('fileStudio');
    const { uri, document, t } = await openCopy('zz-kill.md', Buffer.from(DOC));
    try {
      await config.update('markdown.editing', false, vscode.ConfigurationTarget.Workspace);
      await h.waitFor(() => t.state(uri.toString()).editState?.code === 'disabled', { message: 'the disabled state' });
      const refused = resultOf(await t.post(uri.toString(), edit(document, 'world', 'there')));
      assert.deepEqual([refused.accepted, refused.code], [false, 'disabled']);
      await t.post(uri.toString(), { type: 'setMode', mode: 'text' });
      await h.waitFor(() => vscode.window.visibleTextEditors.some((e) => e.document.uri.toString() === uri.toString()), { message: 'the text editor' });
    } finally {
      await config.update('markdown.editing', undefined, vscode.ConfigurationTarget.Workspace);
      await h.closeAll();
      h.deleteFile(uri);
    }
  });
});
