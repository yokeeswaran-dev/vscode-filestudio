// Markdown round trip FileStudio <-> Text edit in a REAL VS Code (0.2.2, SPEC-0.2.2-md-flow R1-R4): the way back swaps
// the same tab in place (clean and dirty), comes back in the mode the user left, keeps the reading line both ways, and
// undo crosses the switch. Webview messages are delivered through the test API (`post`) as if the webview sent them.
// Not covered here (no key presses or webview DOM in an extension test): Ctrl+Shift+V itself and the status bar item
// click (manual test), the scroll of the real webview (test/webview/md-flow.webview.test.js).
'use strict';
const assert = require('node:assert/strict');
const vscode = require('vscode');
const h = require('./helpers');
const { connection, markdownIdle } = require('./webview-driver');

/** 300 source lines: a paragraph on every even line, a heading every 20 lines. */
const DOC = Array.from({ length: 150 }, (_, i) => (i % 10 === 0 ? `## Heading ${i * 2}` : `Paragraph at line ${i * 2}.`)).join('\n\n') + '\n';

async function api() {
  const ext = h.extension();
  const exp = await ext.activate();
  return exp ?? ext.exports;
}

/** A copy of DOC opened in FileStudio, the save check done and the webview ready. */
async function openCopy(name, text = DOC) {
  const uri = h.writeBytes(name, Buffer.from(text));
  await h.openWith(uri);
  const document = await vscode.workspace.openTextDocument(uri);
  const t = await api();
  await h.waitFor(() => {
    try {
      return t.state(uri.toString()).editState?.kinds?.includes('mdText');
    } catch {
      return false;
    }
  }, { timeout: 15_000, message: 'the save check' });
  await webviewReady(t, uri);
  return { uri, document, t };
}

async function webviewReady(t, uri) {
  await h.waitFor(() => {
    try {
      return t.state(uri.toString()).viewReady;
    } catch {
      return false;
    }
  }, { timeout: 30_000, message: 'the webview to be ready' });
}

let editId = 5000;
function edit(document, oldText, text) {
  const start = document.getText().indexOf(oldText);
  assert.ok(start >= 0, oldText);
  return { type: 'edit', editId: editId++, baseVersion: document.version, intent: { kind: 'mdText', edits: [{ start, end: start + oldText.length, oldText, text }] } };
}
const resultOf = (messages) => messages.find((m) => m.type === 'editResult');

const tabsOf = (uri) => h.allTabs().filter((tab) => tab.input && tab.input.uri && tab.input.uri.toString() === uri.toString());
const isCustom = (tab) => tab.input instanceof vscode.TabInputCustom;
const isText = (tab) => tab.input instanceof vscode.TabInputText;

/** "Open in VS Code text editor" as More sends it; waits for the text editor of the file. */
async function textEdit(t, uri, line) {
  await markdownIdle();
  await t.post(uri.toString(), { type: 'setMode', mode: 'vscode', ...(line === undefined ? {} : { line }) });
  await h.waitFor(() => tabsOf(uri).length === 1 && isText(tabsOf(uri)[0]) && vscode.window.activeTextEditor?.document.uri.toString() === uri.toString(), {
    message: 'one text tab, its editor active',
  });
  return vscode.window.activeTextEditor;
}

/** The way back as Ctrl+Shift+V runs it (no argument: the active editor); waits for the FileStudio webview. */
async function wayBack(t, uri) {
  await vscode.commands.executeCommand('fileStudio.markdownBack');
  await h.waitFor(() => tabsOf(uri).length === 1 && isCustom(tabsOf(uri)[0]), { message: 'one FileStudio tab' });
  await webviewReady(t, uri);
}

suite('Markdown round trip with Text edit (0.2.2, real VS Code)', () => {
  teardown(() => h.closeAll());

  // VS Code resolves a key to the LAST matching entry of its default keybindings list: ours must come after the
  // built-in markdown.togglePreview, so Ctrl+Shift+V runs ours when fileStudio.markdownReturn is true.
  test("R5: Ctrl+Shift+V of FileStudio comes after VS Code's markdown.togglePreview (it wins under its when-clause)", async () => {
    await vscode.commands.executeCommand('workbench.action.openDefaultKeybindingsFile');
    await h.waitFor(() => vscode.window.activeTextEditor, { message: 'the default keybindings' });
    const lines = vscode.window.activeTextEditor.document.getText().split(/\r?\n/);
    const at = (command) => lines.findIndex((line) => line.includes('"ctrl+shift+v"') && line.includes(`"command": "${command}"`));
    const ours = at('fileStudio.markdownBack');
    const builtIn = at('markdown.togglePreview');
    assert.ok(ours >= 0, 'our keybinding is registered');
    assert.ok(builtIn >= 0, "VS Code's Markdown extension is loaded");
    assert.ok(ours > builtIn, `ours at ${ours}, markdown.togglePreview at ${builtIn}`);
    const when = lines.slice(ours, ours + 2).join(' ');
    for (const term of ['editorFocus', '!isInDiffEditor', '!notebookEditorFocused', 'fileStudio.markdownReturn']) assert.ok(when.includes(term), when);
  });

  test('R1 clean file: Text edit -> back: one tab, FileStudio, same group and same tab position', async () => {
    const other = h.writeBytes('zz-flow-other.txt', Buffer.from('other\n'));
    await vscode.window.showTextDocument(other, { preview: false });
    const { uri, t } = await openCopy('zz-flow-clean.md');
    try {
      const before = tabsOf(uri)[0];
      const column = before.group.viewColumn;
      const index = before.group.tabs.indexOf(before);
      assert.equal(index, 1);
      await textEdit(t, uri);
      await wayBack(t, uri);
      const tab = tabsOf(uri)[0];
      assert.equal(tab.input.viewType, 'fileStudio.markdown');
      assert.equal(tab.group.viewColumn, column);
      assert.equal(tab.group.tabs.indexOf(tab), index, 'same tab position');
      assert.equal(vscode.window.tabGroups.all.length, 1);
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
      h.deleteFile(other);
    }
  });

  test('R1/R4 dirty file: Edit edit A -> Text edit -> typed B -> back: one tab, dirty, both edits, file unchanged; undo B then A, redo both', async () => {
    const { uri, document, t } = await openCopy('zz-flow-dirty.md');
    try {
      await t.post(uri.toString(), { type: 'setMode', mode: 'wysiwyg' });
      assert.equal(resultOf(await t.post(uri.toString(), edit(document, 'Paragraph at line 2.', 'Paragraph A.'))).accepted, true);
      const editor = await textEdit(t, uri);
      assert.equal(await editor.edit((b) => b.insert(new vscode.Position(0, 0), 'B ')), true);
      const both = 'B ' + DOC.replace('Paragraph at line 2.', 'Paragraph A.');
      assert.equal(document.getText(), both);
      // A Save dialog would block this command: the test would time out here.
      await wayBack(t, uri);
      assert.equal(tabsOf(uri).length, 1);
      assert.equal(document.isDirty, true);
      assert.equal(document.getText(), both);
      assert.equal(h.readBytes(uri).toString(), DOC, 'nothing saved');
      // undo / redo from the FileStudio tab (what the webview sends for Ctrl+Z / Ctrl+Y)
      await t.post(uri.toString(), { type: 'command', id: 'undo' });
      await h.waitFor(() => document.getText() === DOC.replace('Paragraph at line 2.', 'Paragraph A.'), { message: 'undo removes B' });
      await t.post(uri.toString(), { type: 'command', id: 'undo' });
      await h.waitFor(() => document.getText() === DOC, { message: 'undo removes A' });
      await t.post(uri.toString(), { type: 'command', id: 'redo' });
      await t.post(uri.toString(), { type: 'command', id: 'redo' });
      await h.waitFor(() => document.getText() === both, { message: 'redo puts both back' });
      assert.equal(h.readBytes(uri).toString(), DOC, 'the file on disk is unchanged until Save');
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });

  test('R2: Edit -> Text edit -> back: the panel is in Edit mode; a plain open after that uses the default (Preview)', async () => {
    const { uri, t } = await openCopy('zz-flow-mode.md');
    try {
      await t.post(uri.toString(), { type: 'setMode', mode: 'wysiwyg' });
      await textEdit(t, uri);
      await wayBack(t, uri);
      await h.sleep(1000); // the webview would tell the host if it went to another mode
      assert.equal(t.state(uri.toString()).markdownMode, 'wysiwyg');
      await h.closeAll();
      await h.openWith(uri);
      await webviewReady(t, uri);
      assert.equal(t.state(uri.toString()).markdownMode, 'preview');
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });

  test('Edit did not load (reloadPage): the page really loads again and the panel stays in Edit', async () => {
    const { uri, t } = await openCopy('zz-flow-reload.md');
    try {
      await t.post(uri.toString(), { type: 'setMode', mode: 'wysiwyg' });
      await t.post(uri.toString(), { type: 'reloadPage', line: 120 });
      assert.equal(t.state(uri.toString()).viewReady, false, 'the old page is gone');
      await webviewReady(t, uri);
      await h.sleep(1000); // the webview would tell the host if it went to another mode
      assert.equal(t.state(uri.toString()).markdownMode, 'wysiwyg');
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });

  test('VS Code kept an empty program file (a tab closed while it loaded): Edit still opens', async () => {
    const { uri, t } = await openCopy('zz-flow-empty.md');
    const cdp = await connection();
    /** Runs `fn` in the frame of our page (`.md-app`). */
    const inPage = async (fn) => {
      for (const ctx of cdp.contexts.values()) {
        const found = await cdp.evaluate(ctx, () => !!document.querySelector('.md-app')).catch(() => false);
        if (found) return cdp.evaluate(ctx, fn);
      }
    };
    const editShown = () => inPage(() => !!document.querySelector('.md-wysiwyg:not([hidden]) .ProseMirror')).catch(() => false);
    try {
      await h.waitFor(() => inPage(() => !document.querySelector('[data-mode="wysiwyg"].md-mode-btn').hasAttribute('aria-disabled')), { message: 'the Edit button' });
      await inPage(() => document.querySelector('[data-mode="wysiwyg"].md-mode-btn').click());
      await h.waitFor(editShown, { timeout: 30_000, message: 'Edit' });
      await textEdit(t, uri);
      await wayBack(t, uri);
      await h.waitFor(editShown, { timeout: 30_000, message: 'Edit after Text edit' });
      // (VS Code puts a file in the cache a moment after the page has it.)
      await h.waitFor(() => inPage(async () => {
        const cache = await caches.open((await caches.keys()).find((name) => name.startsWith('vscode-resource-cache')));
        const file = (await cache.keys()).find((request) => /\/chunks\/table-block-/.test(request.url));
        if (file) await cache.put(file, new Response('', { headers: (await cache.match(file)).headers }));
        return !!file;
      }), { message: 'the file in the cache' });
      await textEdit(t, uri);
      await wayBack(t, uri);
      await h.waitFor(editShown, { timeout: 30_000, message: 'Edit with the empty file' });
      assert.equal(t.state(uri.toString()).markdownMode, 'wysiwyg');
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });

  test('R2: kill switch turned on while in text -> back: Preview, and the log says why', async () => {
    const config = vscode.workspace.getConfiguration('fileStudio');
    const { uri, t } = await openCopy('zz-flow-kill.md');
    try {
      await t.post(uri.toString(), { type: 'setMode', mode: 'wysiwyg' });
      await textEdit(t, uri);
      await config.update('markdown.editing', false, vscode.ConfigurationTarget.Workspace);
      const mark = h.logMark();
      await wayBack(t, uri);
      assert.equal(t.state(uri.toString()).markdownMode, 'preview');
      await h.waitFor(() => h.logSince(mark).some((e) => e.text.includes('zz-flow-kill.md: Edit mode is not available')), { message: 'the reason in the log' });
    } finally {
      await config.update('markdown.editing', undefined, vscode.ConfigurationTarget.Workspace);
      await h.closeAll();
      h.deleteFile(uri);
    }
  });

  // VS Code's "reveal at top" keeps up to 5 lines above the line for the sticky scroll headers (editor.stickyScroll,
  // on by default): the line is the first one below them, so the first visible line is 115..120.
  test('R3: line 120 -> Text edit shows it at the top (cursor there); text editor at line 60 -> back starts at that line', async () => {
    const { uri, t } = await openCopy('zz-flow-line.md');
    try {
      const editor = await textEdit(t, uri, 120);
      const top = () => editor.visibleRanges[0]?.start.line ?? -1;
      await h.waitFor(() => top() >= 113 && top() <= 122, { message: 'line 120 at the top' });
      assert.deepEqual([editor.selection.active.line, editor.selection.active.character], [120, 0]);
      editor.revealRange(new vscode.Range(60, 0, 60, 0), vscode.TextEditorRevealType.AtTop);
      await h.waitFor(() => top() >= 53 && top() <= 60, { message: 'the text editor at line 60' });
      const shown = top();
      const mark = h.logMark();
      await wayBack(t, uri);
      const entry = await h.waitFor(() => h.logSince(mark).find((e) => e.text.includes('zz-flow-line.md: back from Text edit')), { message: 'the way back in the log' });
      const line = Number(/top line (\d+)/.exec(entry.text)?.[1]);
      assert.ok(Math.abs(line - shown) <= 2, `${entry.text} (the text editor showed line ${shown})`);
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });

  // Fix round: the first visible line is up to 5 lines above the revealed line (sticky scroll); without a scroll the way
  // back must start at the revealed line, or each round trip starts 5 lines higher.
  test('R3: three round trips without a scroll keep line 120 (no drift)', async () => {
    const { uri, t } = await openCopy('zz-flow-drift.md');
    try {
      let line = 120;
      for (let cycle = 1; cycle <= 3; cycle++) {
        const editor = await textEdit(t, uri, line);
        const top = () => editor.visibleRanges[0]?.start.line ?? -1;
        await h.waitFor(() => top() >= 113 && top() <= 122, { message: `cycle ${cycle}: line ${line} at the top` });
        await h.sleep(300);
        const mark = h.logMark();
        await wayBack(t, uri);
        const entry = await h.waitFor(() => h.logSince(mark).find((e) => e.text.includes('zz-flow-drift.md: back from Text edit')), { message: 'the way back in the log' });
        line = Number(/top line (\d+)/.exec(entry.text)?.[1]);
        assert.equal(line, 120, `cycle ${cycle}: ${entry.text}`);
      }
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });
});
