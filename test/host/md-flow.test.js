// Host tests for the Markdown round trip FileStudio <-> Text edit (0.2.2, SPEC-0.2.2-md-flow R1-R8): the way back
// in place (reopenActiveEditorWith), the remembered mode and line, the reading line both ways, the context key
// fileStudio.markdownReturn, the "Back to Preview / Edit" status bar item and the lifetime of the remembered entry.
// The host code runs against test/host/fake-vscode.js. Run with `npm test`.
'use strict';
const { test, beforeEach } = require('node:test');
const assert = require('node:assert/strict');

const { vscode, T, host, extensionUri, token, writeTmp, lastOf, callsOf, waitFor, tick } = require('./load-host');

beforeEach(() => T.reset());

const DOC = Array.from({ length: 300 }, (_, i) => (i % 10 === 0 ? `## Heading ${i}` : `line ${i}`)).join('\n\n') + '\n';
const CONTEXT = 'fileStudio.markdownReturn';

/** The status bar item of the way back (the newest one the host made). */
const returnItem = () => [...T.statusItems].reverse().find((item) => item.id === 'fileStudio.markdownReturn');

/** Resolves a Markdown panel for `document` in the active tab (as VS Code does when it opens our custom editor). */
async function resolvePanel(document) {
  const panel = T.createPanel();
  new host.TextViewerProvider(extensionUri, 'markdown').resolveCustomTextEditor(document, panel, token);
  panel.send({ type: 'ready' });
  const init = await waitFor(() => lastOf(panel, 'init'), 3000, 'init');
  return { panel, init };
}

/** Opens `name` in FileStudio as the active tab; waits for the save check (Edit mode can be used). */
async function openMd(name, text = DOC) {
  const uri = writeTmp(name, text);
  const document = new T.FakeTextDocument(uri, text);
  T.textDocuments.set(uri.toString(), document);
  const tab = T.addTab({ input: new vscode.TabInputCustom(uri, 'fileStudio.markdown'), label: name, isActive: true });
  const { panel, init } = await resolvePanel(document);
  await waitFor(() => [...panel.posted].reverse().find((m) => (m.editState ?? m.state)?.kinds?.includes('mdText')), 3000, 'the save check');
  return { uri, document, tab, panel, init };
}

async function setMode(opened, mode) {
  opened.panel.posted.length = 0;
  opened.panel.send({ type: 'setMode', mode });
  await waitFor(() => lastOf(opened.panel, 'markdownUpdate'), 3000, 'markdownUpdate');
}

/** "Open in VS Code text editor" from the panel (as More sends it); answers the flush of Edit mode. */
async function textEdit(opened, line) {
  opened.panel.posted.length = 0;
  opened.panel.send({ type: 'setMode', mode: 'vscode', ...(line === undefined ? {} : { line }) });
  const done = () => opened.tab.input instanceof vscode.TabInputText;
  await waitFor(() => {
    const flush = lastOf(opened.panel, 'flushRequest');
    if (flush && !opened.flushed?.has(flush.id)) {
      (opened.flushed ??= new Set()).add(flush.id);
      opened.panel.send({ type: 'flushed', id: flush.id });
    }
    return done();
  }, 3000, 'the text tab');
  await tick(10);
}

/** Runs fileStudio.openWith like Ctrl+Shift+V / the status item; a panel resolved by the swap is returned. */
async function wayBack(opened, arg) {
  host.extension.activate({ extensionUri, subscriptions: [] });
  let resolved;
  T.commandHooks.reopenWith = async () => {
    resolved = await resolvePanel(opened.document);
  };
  await T.registrations.commands.get('fileStudio.openWith')(arg);
  return resolved;
}

// ===== R3: the protocol =====

test('R3: setMode text / vscode keeps an integer line 0 <= line < 10,000,000; a bad line is dropped (the message stays)', () => {
  const parse = host.parseWebviewMessage;
  assert.deepEqual(parse({ type: 'setMode', mode: 'text', line: 120 }), { type: 'setMode', mode: 'text', line: 120 });
  assert.deepEqual(parse({ type: 'setMode', mode: 'vscode', line: 0 }), { type: 'setMode', mode: 'vscode', line: 0 });
  for (const line of [-1, 1.5, '12', 10_000_000, NaN, null]) {
    assert.deepEqual(parse({ type: 'setMode', mode: 'text', line }), { type: 'setMode', mode: 'text' }, String(line));
  }
  assert.deepEqual(parse({ type: 'setMode', mode: 'preview', line: 3 }), { type: 'setMode', mode: 'preview' });
  assert.deepEqual(parse({ type: 'reloadPage', mode: 'text', line: 4 }, 'markdown'), { type: 'reloadPage', line: 4, mode: 'text' });
  assert.deepEqual(parse({ type: 'reloadPage', mode: 'x' }, 'markdown'), { type: 'reloadPage' });
});

// ===== R3: FileStudio -> text =====

test('R3: Text edit with a line reveals that line at the top of the text editor and puts the cursor at its start', async () => {
  const opened = await openMd('flow-reveal.md');
  await textEdit(opened, 120);
  const editor = vscode.window.activeTextEditor;
  assert.ok(editor, 'the text editor is active');
  assert.deepEqual(callsOf('revealRange').at(-1), ['revealRange', 120, vscode.TextEditorRevealType.AtTop]);
  assert.deepEqual([editor.selection.active.line, editor.selection.active.character], [120, 0]);
});

test('R3: a line after the end of the file is clamped to the last line', async () => {
  const opened = await openMd('flow-clamp.md', '# a\n\nb\n');
  await textEdit(opened, 99_999);
  const last = opened.document.lineCount - 1;
  assert.deepEqual(callsOf('revealRange').at(-1), ['revealRange', last, vscode.TextEditorRevealType.AtTop]);
});

test('R3: Text edit without a line does not move the text editor', async () => {
  const opened = await openMd('flow-noline.md');
  await textEdit(opened);
  assert.equal(callsOf('revealRange').length, 0);
});

// ===== R1 + R2 + R3: the way back =====

test('R1/R2/R3: from Edit (default Preview): the way back swaps the SAME tab in place, starts in Edit at the text editor line', async () => {
  const opened = await openMd('flow-edit.md');
  await setMode(opened, 'wysiwyg');
  await textEdit(opened, 40);
  T.fireVisibleRanges(vscode.window.activeTextEditor, 60);
  T.calls.length = 0;
  const back = await wayBack(opened);
  assert.ok(back, 'a FileStudio panel was resolved by the swap');
  const swaps = callsOf('executeCommand').filter((c) => c[1] === 'reopenActiveEditorWith');
  assert.deepEqual(swaps.map((c) => c[2]), ['fileStudio.markdown']);
  assert.equal(callsOf('executeCommand').filter((c) => c[1] === 'vscode.openWith').length, 0, 'no second tab is opened');
  assert.equal(callsOf('tabGroups.close').length, 0, 'no tab is closed');
  assert.equal(T.tabGroup.tabs.length, 1);
  assert.ok(opened.tab.input instanceof vscode.TabInputCustom);
  assert.equal(back.init.mode, 'wysiwyg', 'the remembered mode');
  assert.equal(back.init.startLine, 60, 'the top line of the text editor');
  // a plain open after that uses the default mode and no start line
  const plain = await resolvePanel(opened.document);
  assert.equal(plain.init.mode, 'preview');
  assert.equal(plain.init.startLine, undefined);
});

test('R1: a dirty text tab is swapped in place too (dirty state kept, no Save dialog, one tab)', async () => {
  const opened = await openMd('flow-dirty.md');
  await textEdit(opened, 3);
  opened.document.isDirty = true;
  opened.tab.isDirty = true;
  T.calls.length = 0;
  const back = await wayBack(opened);
  assert.ok(back);
  assert.equal(T.tabGroup.tabs.length, 1);
  assert.equal(opened.document.isDirty, true);
  assert.equal(callsOf('saveDialog').length + callsOf('tabGroups.close').length, 0);
});

test('R1: reopenActiveEditorWith missing (older VS Code): the old way (open FileStudio, close the clean text tab)', async () => {
  const opened = await openMd('flow-old.md');
  await textEdit(opened, 3);
  T.commandHooks.missing.add('reopenActiveEditorWith');
  T.calls.length = 0;
  await wayBack(opened);
  const opens = callsOf('executeCommand').filter((c) => c[1] === 'vscode.openWith');
  assert.equal(opens.length, 1);
  assert.equal(opens[0][3], 'fileStudio.markdown');
  assert.equal(callsOf('tabGroups.close').length, 1, 'the clean text tab is closed');
  assert.equal(callsOf('errorMessage').length, 0);
});

test('R1: a csv text tab comes back in place too', async () => {
  host.extension.activate({ extensionUri, subscriptions: [] });
  const uri = writeTmp('flow.csv', 'a,b\n');
  T.addTab({ input: new vscode.TabInputText(uri), label: 'flow.csv', isActive: true });
  await T.registrations.commands.get('fileStudio.openWith')();
  assert.deepEqual(callsOf('executeCommand').filter((c) => c[1] === 'reopenActiveEditorWith').map((c) => c[2]), ['fileStudio.csv']);
  assert.equal(callsOf('executeCommand').filter((c) => c[1] === 'vscode.openWith').length, 0);
});

test('R2: Edit is not available on return (kill switch): Preview, and the init says the mode the user left in', async () => {
  const opened = await openMd('flow-kill.md');
  await setMode(opened, 'wysiwyg');
  await textEdit(opened, 5);
  T.config.set('fileStudio.markdown.editing', false);
  const back = await wayBack(opened);
  assert.equal(back.init.mode, 'preview');
  assert.equal(back.init.returnMode, 'wysiwyg');
});

test('Edit did not load (reloadPage): a new page, nothing posted to the old one, then an init in Edit at the line; the next init is a normal one', async () => {
  const opened = await openMd('flow-reload.md');
  await setMode(opened, 'wysiwyg');
  const html = opened.panel.webview.html;
  opened.panel.posted.length = 0;
  opened.panel.send({ type: 'reloadPage', line: 120 });
  await waitFor(() => opened.panel.webview.html !== html, 3000, 'the new page');
  opened.panel.send({ type: 'setMode', mode: 'wysiwyg' }); // a late message of the old page
  await tick(50);
  assert.deepEqual(opened.panel.posted.filter((m) => m.type !== 'editState'), []);
  opened.panel.send({ type: 'ready' });
  const init = await waitFor(() => lastOf(opened.panel, 'init'), 3000, 'init');
  assert.deepEqual([init.mode, init.startLine, init.returnMode, init.reloaded], ['wysiwyg', 120, 'wysiwyg', true]);
  opened.panel.posted.length = 0;
  opened.panel.send({ type: 'ready' });
  const next = await waitFor(() => lastOf(opened.panel, 'init'), 3000, 'the next init');
  assert.deepEqual([next.mode, next.startLine, next.reloaded], ['wysiwyg', undefined, undefined]);
});

test('A program file did not load (startFailed): a new page with a new nonce, once; "ready" then sends a normal init', async () => {
  const opened = await openMd('flow-start.md');
  const html = opened.panel.webview.html;
  opened.panel.send({ type: 'startFailed' });
  const next = opened.panel.webview.html;
  assert.notEqual(next, html);
  assert.match(next, /<body data-again data-kind="markdown">/);
  const nonces = new Set([...next.matchAll(/nonce(?:="|-)([\w+/=-]+)/g)].map((m) => m[1]));
  assert.equal(nonces.size, 1, 'the policy and every script have the same nonce');
  assert.ok(!html.includes([...nonces][0]));
  opened.panel.send({ type: 'startFailed' });
  assert.equal(opened.panel.webview.html, next, 'only once');
  opened.panel.posted.length = 0;
  opened.panel.send({ type: 'ready' });
  assert.equal((await waitFor(() => lastOf(opened.panel, 'init'), 3000, 'init')).mode, 'preview');
});

// ===== R5, R6: context key and status bar item =====

test('R5/R6: after Text edit the context key is true and the status item says "Back to Edit" / "Back to Preview"', async () => {
  for (const mode of ['wysiwyg', 'preview']) {
    T.reset();
    const opened = await openMd(`flow-item-${mode}.md`);
    if (mode === 'wysiwyg') await setMode(opened, 'wysiwyg');
    await textEdit(opened, 1);
    const label = mode === 'wysiwyg' ? 'Edit' : 'Preview';
    assert.equal(T.contexts.get(CONTEXT), true, mode);
    const item = returnItem();
    assert.equal(item.visible, true);
    assert.equal(item.text, `$(${mode === 'wysiwyg' ? 'edit' : 'eye'}) Back to ${label}`);
    assert.match(item.tooltip, new RegExp(`^FileStudio: show this file in ${label} again \\((Ctrl|Cmd)\\+Shift\\+V\\)$`));
    // WCAG 2.5.3 (label in name): the name a screen reader or voice control uses starts with the visible words
    assert.equal(item.accessibilityInformation.label, `Back to ${label}: ${item.tooltip}`);
    assert.equal(item.alignment, vscode.StatusBarAlignment.Right);
    assert.equal(item.command.command, 'fileStudio.openWith');
    assert.equal(item.command.arguments[0].toString(), opened.uri.toString());
    assert.equal(item.color, undefined, 'theme colours only');
    assert.equal(item.backgroundColor, undefined, 'theme colours only');
  }
});

test('R5/R6: another .md text editor: context false, item hidden; back to the file: shown again', async () => {
  const opened = await openMd('flow-other.md');
  await textEdit(opened, 1);
  const editor = vscode.window.activeTextEditor;
  host.extension.activate({ extensionUri, subscriptions: [] });
  const otherUri = writeTmp('flow-other-2.md', '# other\n');
  // (the key and the item follow the active tab; VS Code changes it together with the active text editor)
  const other = T.addTab({ input: new vscode.TabInputText(otherUri), label: 'other', isActive: true });
  T.fireActiveEditor(T.makeEditor(new T.FakeTextDocument(otherUri, '# other\n')));
  assert.equal(T.contexts.get(CONTEXT), false);
  assert.equal(returnItem().visible, false);
  other.isActive = false;
  opened.tab.isActive = true;
  T.fireActiveEditor(editor);
  assert.equal(T.contexts.get(CONTEXT), true);
  assert.equal(returnItem().visible, true);
});

// ===== R8: entry lifetime =====

test('R8: the way back deletes the entry (context false, item hidden)', async () => {
  const opened = await openMd('flow-life-back.md');
  await textEdit(opened, 1);
  await wayBack(opened);
  assert.equal(T.contexts.get(CONTEXT), false);
  assert.equal(returnItem().visible, false);
  // the text editor of the same file later (Reopen as Text without Text edit): nothing remembered
  T.fireActiveEditor(T.makeEditor(opened.document));
  assert.equal(T.contexts.get(CONTEXT), false);
});

test('R8: closing the text tab deletes the entry', async () => {
  const opened = await openMd('flow-life-tab.md');
  await textEdit(opened, 1);
  host.extension.activate({ extensionUri, subscriptions: [] });
  const tab = opened.tab;
  T.tabGroup.tabs = T.tabGroup.tabs.filter((t) => t !== tab);
  T.fireTabsChanged({ closed: [tab] });
  T.fireActiveEditor(undefined);
  T.fireActiveEditor(T.makeEditor(opened.document));
  assert.equal(T.contexts.get(CONTEXT), false);
  assert.equal(returnItem().visible, false);
});

test('R8: closing the document deletes the entry', async () => {
  const opened = await openMd('flow-life-doc.md');
  await textEdit(opened, 1);
  host.extension.activate({ extensionUri, subscriptions: [] });
  T.fireCloseDocument(opened.document);
  assert.equal(T.contexts.get(CONTEXT), false);
  assert.equal(returnItem().visible, false);
  T.fireActiveEditor(T.makeEditor(opened.document));
  assert.equal(T.contexts.get(CONTEXT), false);
});

test('R8: a second Text edit overwrites the entry (new mode)', async () => {
  const opened = await openMd('flow-life-again.md');
  await textEdit(opened, 1);
  const back = await wayBack(opened);
  // the swapped tab is FileStudio again; its new panel goes to Edit and back to text
  const again = { ...opened, panel: back.panel };
  await setMode(again, 'wysiwyg');
  await textEdit(again, 2);
  assert.equal(returnItem().text, '$(edit) Back to Edit');
});

// ===== fix round (review of p15) =====

test('the way back without a scroll in the text editor starts at the stored line (no drift under sticky scroll)', async () => {
  const opened = await openMd('flow-drift.md');
  await textEdit(opened, 120);
  // VS Code shows the revealed line below up to 5 sticky header lines: the first visible line is 115
  T.fireVisibleRanges(vscode.window.activeTextEditor, 115);
  const back = await wayBack(opened);
  assert.equal(back.init.startLine, 120);
});

test('a diff of the file (same URI on the right side): no context key and no status item', async () => {
  const opened = await openMd('flow-diff.md');
  await textEdit(opened, 1);
  host.extension.activate({ extensionUri, subscriptions: [] });
  const left = writeTmp('flow-diff-left.md', '# old\n');
  const diff = T.addTab({ input: new vscode.TabInputTextDiff(left, opened.uri), label: 'diff', isActive: true });
  T.fireActiveEditor(T.makeEditor(opened.document));
  assert.equal(T.contexts.get(CONTEXT), false);
  assert.equal(returnItem().visible, false);
  // back on the text tab: shown again
  diff.isActive = false;
  opened.tab.isActive = true;
  T.fireActiveEditor(T.makeEditor(opened.document));
  assert.equal(T.contexts.get(CONTEXT), true);
  assert.equal(returnItem().visible, true);
});

test('a text editor of the file in another group: no context key and no status item', async () => {
  const opened = await openMd('flow-group.md');
  await textEdit(opened, 1);
  host.extension.activate({ extensionUri, subscriptions: [] });
  try {
    T.tabGroup.viewColumn = 2;
    T.fireActiveEditor(T.makeEditor(opened.document));
    assert.equal(T.contexts.get(CONTEXT), false);
  } finally {
    T.tabGroup.viewColumn = 1;
  }
});

test('a remote window: the shortcut text names both keys (the host platform is not the keyboard platform)', async () => {
  vscode.env.remoteName = 'wsl';
  try {
    const opened = await openMd('flow-remote.md');
    await textEdit(opened, 1);
    assert.match(returnItem().tooltip, /\(Ctrl\+Shift\+V, Cmd\+Shift\+V on macOS\)$/);
  } finally {
    delete vscode.env.remoteName;
  }
});

test('fileStudio.markdownBack (the key) runs the way back like Open with FileStudio', async () => {
  const opened = await openMd('flow-key.md');
  await setMode(opened, 'wysiwyg');
  await textEdit(opened, 7);
  host.extension.activate({ extensionUri, subscriptions: [] });
  let resolved;
  T.commandHooks.reopenWith = async () => {
    resolved = await resolvePanel(opened.document);
  };
  await T.registrations.commands.get('fileStudio.markdownBack')();
  assert.equal(resolved.init.mode, 'wysiwyg');
});
