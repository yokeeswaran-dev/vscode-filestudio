// Host tests for the Markdown Preview features of VS Code's own preview (0.2.2, SPEC-0.2.2-md-preview-parity): M3 the
// double-click setting, M7 markdown.preview.breaks / linkify / typographer / lineHeight (also when they change while the
// file is open) and M8 links to other Markdown files. The host code runs against test/host/fake-vscode.js.
'use strict';
const { test, beforeEach } = require('node:test');
const assert = require('node:assert/strict');

const { vscode, T, host, extensionUri, token, writeTmp, lastOf, callsOf, waitFor, tick } = require('./load-host');

beforeEach(() => T.reset());

const DOC = '# Doc\n\none\ntwo https://example.com "q"\n\n[next](next.md#part-two)\n';
const NEXT = '# Next\n\ntext\n\n## Part two\n\nmore\n';

async function resolvePanel(document) {
  const panel = T.createPanel();
  new host.TextViewerProvider(extensionUri, 'markdown').resolveCustomTextEditor(document, panel, token);
  panel.send({ type: 'ready' });
  await waitFor(() => lastOf(panel, 'init'), 3000, 'init');
  return panel;
}

function makeDocument(name, text) {
  const uri = writeTmp(name, text);
  const document = new T.FakeTextDocument(uri, text);
  T.textDocuments.set(uri.toString(), document);
  return document;
}

async function openMd(name = 'doc.md', text = DOC) {
  const document = makeDocument(name, text);
  T.addTab({ input: new vscode.TabInputCustom(document.uri, 'fileStudio.markdown'), label: name, isActive: true });
  const panel = await resolvePanel(document);
  await waitFor(() => [...panel.posted].reverse().find((m) => (m.editState ?? m.state)?.kinds?.includes('mdText')), 3000, 'the save check');
  return { document, panel, init: lastOf(panel, 'init') };
}

/** Changes settings while files are open, as VS Code reports it. */
function change(settings) {
  for (const [key, value] of Object.entries(settings)) T.config.set(key, value);
  T.fireConfigChange(Object.keys(settings));
}

const commandsRun = (id) => callsOf('executeCommand').filter((c) => c[1] === id);

// ===== M3 =====

const DBL = 'fileStudio.markdown.doubleClickToTextEdit';

test('M3: double-click to Text edit is off by default; the setting turns it on, also while the file is open', async () => {
  const { panel, init } = await openMd();
  assert.equal(init.preview?.doubleClickToTextEdit ?? false, false);
  panel.posted.length = 0;
  change({ [DBL]: true });
  assert.equal((await waitFor(() => lastOf(panel, 'markdownUpdate'), 1000, 'update')).preview.doubleClickToTextEdit, true);
});

// ===== M7 =====

test('M7: the init follows markdown.preview.breaks, linkify, typographer and lineHeight', async () => {
  for (const [key, value] of [['breaks', true], ['linkify', false], ['typographer', true], ['lineHeight', 2]]) T.config.set(`markdown.preview.${key}`, value);
  const { init } = await openMd();
  assert.match(init.html, /one<br>/);
  assert.doesNotMatch(init.html, /href="https:\/\/example\.com"/);
  assert.match(init.html, /“q”/);
  assert.equal(init.preview.lineHeight, 2);
});

test('M7: with the default settings the rendering is the same as before and has no line height of its own', async () => {
  const { init } = await openMd();
  assert.doesNotMatch(init.html, /<br/);
  assert.match(init.html, /href="https:\/\/example\.com"/);
  assert.equal(init.preview?.lineHeight, undefined);
  T.config.set('markdown.preview.lineHeight', 1.6); // VS Code's default
  assert.equal((await openMd('doc2.md')).init.preview?.lineHeight, undefined);
  T.config.set('markdown.preview.lineHeight', 0.1);
  assert.equal((await openMd('doc3.md')).init.preview.lineHeight, 0.6, "the smallest line height, as in VS Code's preview");
  T.config.set('markdown.preview.lineHeight', 'x');
  assert.equal((await openMd('doc4.md')).init.preview?.lineHeight, undefined);
});

test('M7: a changed setting reaches an open Preview at once; the document is not changed', async () => {
  const { document, panel } = await openMd();
  const version = document.version;
  panel.posted.length = 0;
  change({ 'markdown.preview.breaks': true });
  assert.match((await waitFor(() => lastOf(panel, 'markdownUpdate'), 1000, 'update')).html, /one<br>/);
  panel.posted.length = 0;
  change({ 'editor.fontSize': 20 });
  await tick(20);
  assert.equal(lastOf(panel, 'markdownUpdate'), undefined, 'other settings do not render again');
  assert.equal(document.version, version);
  assert.equal(document.getText(), DOC);
});

test('M7: Edit mode does not depend on the settings: no update on a change, same blocks, the edit writes only its own text', async () => {
  const { document, panel } = await openMd();
  const blocksOf = async () => {
    panel.posted.length = 0;
    panel.send({ type: 'setMode', mode: 'wysiwyg' });
    return (await waitFor(() => lastOf(panel, 'markdownUpdate'), 1000, 'Edit')).blocks;
  };
  const before = await blocksOf();
  panel.posted.length = 0;
  change({ 'markdown.preview.breaks': true, 'markdown.preview.linkify': false, 'markdown.preview.typographer': true, 'markdown.preview.lineHeight': 3 });
  await tick(20);
  assert.equal(lastOf(panel, 'markdownUpdate'), undefined, 'the editor is not touched');
  assert.deepEqual(await blocksOf(), before);
  const start = DOC.indexOf('two');
  panel.posted.length = 0;
  panel.send({ type: 'edit', editId: 1, baseVersion: document.version, intent: { kind: 'mdText', edits: [{ start, end: start + 3, oldText: 'two', text: 'TWO' }] } });
  assert.equal((await waitFor(() => lastOf(panel, 'editResult'), 3000, 'editResult')).accepted, true);
  assert.equal(document.getText(), DOC.replace('two', 'TWO'));
  // back in Preview the settings count
  panel.posted.length = 0;
  panel.send({ type: 'setMode', mode: 'preview' });
  const update = await waitFor(() => lastOf(panel, 'markdownUpdate'), 1000, 'Preview');
  assert.match(update.html, /one<br>/);
  assert.equal(update.preview.lineHeight, 3);
});

// ===== L2 (SPEC-0.2.2-md-preview-plus) =====

const FONT = ['fontSize', 'fontFamily'];
/** A setting in one scope of the user's settings (undefined = not set there). */
const setIn = (scope, key, value) => {
  T.config.set(`markdown.preview.${key}`, value);
  T.configScopes.set(`markdown.preview.${key}`, { defaultValue: 'x', [scope]: value });
};

test('L2: the init has markdown.preview.fontSize and fontFamily only when the user set them, in any scope', async () => {
  // VS Code always has a default value for both
  T.config.set('markdown.preview.fontSize', 14);
  T.config.set('markdown.preview.fontFamily', 'system-ui');
  let n = 0;
  const preview = async () => (await openMd(`font${n++}.md`)).init.preview ?? {};
  for (const key of FONT) assert.equal(key in (await preview()), false, key);
  for (const scope of ['globalValue', 'workspaceValue', 'workspaceFolderValue', 'globalLanguageValue', 'workspaceLanguageValue', 'workspaceFolderLanguageValue']) {
    setIn(scope, 'fontSize', 20);
    setIn(scope, 'fontFamily', ' Georgia, serif ');
    const got = await preview();
    assert.deepEqual([got.fontSize, got.fontFamily], [20, 'Georgia, serif'], scope);
  }
});

test('L2: bad values are ignored, a size is kept between 6 and 72', async () => {
  let n = 0;
  const get = async (key, value) => {
    setIn('globalValue', key, value);
    return (await openMd(`bad${n++}.md`)).init.preview?.[key];
  };
  for (const [value, want] of [[0, 6], [-3, 6], [1000, 72], [15.5, 15.5], [NaN, undefined], [Infinity, undefined], ['20', undefined], [null, undefined]]) assert.equal(await get('fontSize', value), want, String(value));
  for (const [value, want] of [['', undefined], ['   ', undefined], [12, undefined], ['a'.repeat(500), 'a'.repeat(500)], ['a'.repeat(501), undefined]]) assert.equal(await get('fontFamily', value), want, String(value).slice(0, 9));
});

test('L2: a changed font setting reaches an open Preview at once; the document is not changed', async () => {
  const { document, panel } = await openMd('fontchange.md');
  for (const [key, value] of [['fontSize', 20], ['fontFamily', 'Georgia']]) {
    panel.posted.length = 0;
    setIn('globalValue', key, value);
    T.fireConfigChange([`markdown.preview.${key}`]);
    assert.equal((await waitFor(() => lastOf(panel, 'markdownUpdate'), 1000, key)).preview[key], value);
  }
  assert.equal(document.getText(), DOC);
});

test('L2: a changed font setting reaches an open Edit mode at once, without a new rendering of the document', async () => {
  const { document, panel } = await openMd('fontedit.md');
  panel.posted.length = 0;
  panel.send({ type: 'setMode', mode: 'wysiwyg' });
  await waitFor(() => lastOf(panel, 'markdownUpdate'), 1000, 'Edit');
  for (const [key, value] of [['fontSize', 24], ['fontFamily', 'Georgia']]) {
    panel.posted.length = 0;
    setIn('globalValue', key, value);
    T.fireConfigChange([`markdown.preview.${key}`]);
    assert.equal((await waitFor(() => lastOf(panel, 'previewSettings'), 1000, key)).preview[key], value);
    assert.equal(lastOf(panel, 'markdownUpdate'), undefined, 'an update could cross an edit on its way');
  }
  panel.posted.length = 0;
  T.fireConfigChange(['markdown.preview.breaks', 'markdown.preview.lineHeight']);
  await tick(20);
  assert.deepEqual(panel.posted.map((m) => m.type), [], 'Edit does not use the other settings');
  assert.equal(document.getText(), DOC);
});

// ===== FULL WIDTH (0.2.3) =====

test('Full width: the choice is kept in globalState for every Markdown file, and the other open views follow it', async () => {
  const kept = new Map();
  new host.TextViewerProvider(extensionUri, 'markdown', { get: (key) => kept.get(key), update: async (key, value) => void kept.set(key, value) });
  const a = await openMd('width-a.md');
  const b = await openMd('width-b.md');
  assert.equal(a.init.preview?.fullWidth, undefined);
  a.panel.posted.length = b.panel.posted.length = 0;
  a.panel.send({ type: 'setFullWidth', on: true });
  assert.equal((await waitFor(() => lastOf(b.panel, 'previewSettings'), 1000, 'the other view')).preview.fullWidth, true);
  assert.equal(lastOf(a.panel, 'previewSettings'), undefined, 'the view of the button has it already');
  assert.deepEqual([...kept], [['markdown.fullWidth', true]]);
  assert.equal((await openMd('width-c.md')).init.preview.fullWidth, true);
  a.panel.dispose();
  b.panel.send({ type: 'setFullWidth', on: false });
  await waitFor(() => kept.get('markdown.fullWidth') === false, 1000, 'off');
  assert.equal((await openMd('width-d.md')).init.preview?.fullWidth, undefined);
  assert.equal(a.document.getText(), DOC);
});

test('0.2.4: the width of the contents is kept for every Markdown file; open views follow; a double-click forgets it', async () => {
  const kept = new Map();
  new host.TextViewerProvider(extensionUri, 'markdown', { get: (key) => kept.get(key), update: async (key, value) => void (value === undefined ? kept.delete(key) : kept.set(key, value)) });
  const a = await openMd('toc-a.md');
  const b = await openMd('toc-b.md');
  assert.equal(a.init.preview?.tocWidth, undefined);
  a.panel.posted.length = b.panel.posted.length = 0;
  a.panel.send({ type: 'setTocWidth', width: 340 });
  assert.equal((await waitFor(() => lastOf(b.panel, 'previewSettings'), 1000, 'the other view')).preview.tocWidth, 340);
  assert.equal(lastOf(a.panel, 'previewSettings'), undefined, 'the view of the separator has it already');
  assert.equal((await openMd('toc-c.md')).init.preview.tocWidth, 340);
  b.panel.send({ type: 'setTocWidth', width: null });
  await waitFor(() => !kept.size, 1000, 'forgotten');
  assert.equal((await openMd('toc-d.md')).init.preview?.tocWidth, undefined);
  assert.equal(a.document.getText(), DOC);
});

// ===== M8 =====
// (Panels of earlier tests stay open: each test links to a file of its own.)

test('M8: a link to another .md opens it in FileStudio, in Preview (also when the default mode is Edit), at the linked heading', async () => {
  T.config.set('fileStudio.markdown.defaultMode', 'edit');
  const next = makeDocument('next.md', NEXT);
  const { panel } = await openMd();
  let opened;
  T.commandHooks.openWith = async () => {
    opened = await resolvePanel(next);
  };
  panel.send({ type: 'openLink', href: 'next.md#part-two' });
  await waitFor(() => opened && lastOf(opened, 'scrollToFragment'), 3000, 'the heading');
  assert.deepEqual(commandsRun('vscode.openWith').map((c) => [c[2].fsPath, c[3]]), [[next.uri.fsPath, 'fileStudio.markdown']]);
  assert.equal(commandsRun('vscode.open').length, 0);
  assert.equal(lastOf(opened, 'init').mode, 'preview');
  assert.equal(lastOf(opened, 'scrollToFragment').fragment, 'part-two');
  assert.ok(opened.posted.findIndex((m) => m.type === 'init') < opened.posted.findIndex((m) => m.type === 'scrollToFragment'));
  // opened again later without a link: default mode, no jump
  const plain = await resolvePanel(next);
  assert.equal(lastOf(plain, 'init').mode === 'preview' && lastOf(plain, 'scrollToFragment') !== undefined, false);
  assert.equal(lastOf(plain, 'scrollToFragment'), undefined);
});

test('M8: a view made only after the command ended still gets the heading; a link without a heading does not scroll', async () => {
  const next = makeDocument('late.md', NEXT);
  const { panel } = await openMd();
  panel.send({ type: 'openLink', href: './late.md#L7' });
  await waitFor(() => commandsRun('vscode.openWith').length === 1, 3000, 'openWith');
  await tick(10);
  const late = await resolvePanel(next);
  assert.deepEqual(lastOf(late, 'scrollToFragment'), { type: 'scrollToFragment', fragment: 'L7', line: 6, opened: true });
  panel.send({ type: 'openLink', href: 'late.md' });
  await waitFor(() => commandsRun('vscode.openWith').length === 2, 3000, 'openWith');
  await tick(10);
});

test('M8: a file that is already open in this group is shown and scrolls to the heading', async () => {
  const next = makeDocument('shown.md', NEXT);
  const { panel } = await openMd();
  const shown = await resolvePanel(next);
  shown.posted.length = 0;
  panel.send({ type: 'openLink', href: 'shown.md#part-two' });
  assert.deepEqual(await waitFor(() => lastOf(shown, 'scrollToFragment'), 3000, 'the heading'), { type: 'scrollToFragment', fragment: 'part-two' });
});

test('M8: openMarkdownLinks = inEditor opens the link as before; other files and other schemes do not change', async () => {
  const next = makeDocument('editor.md', NEXT);
  const text = writeTmp('notes.txt', 'x\n');
  const { panel } = await openMd();
  panel.send({ type: 'openLink', href: 'notes.txt' });
  await waitFor(() => commandsRun('vscode.open').length === 1, 3000, 'open');
  assert.equal(commandsRun('vscode.open')[0][2].fsPath, text.fsPath);
  T.config.set('markdown.preview.openMarkdownLinks', 'inEditor');
  panel.send({ type: 'openLink', href: 'editor.md#part-two' });
  await waitFor(() => commandsRun('vscode.open').length === 2, 3000, 'open');
  const call = commandsRun('vscode.open')[1];
  assert.equal(call[2].fsPath, next.uri.fsPath);
  assert.equal(call[3].selection.start.line, 4);
  T.config.delete('markdown.preview.openMarkdownLinks');
  panel.send({ type: 'openLink', href: 'command:workbench.action.reloadWindow' });
  panel.send({ type: 'openLink', href: 'missing.md' });
  await waitFor(() => callsOf('warning').length === 2, 3000, 'warnings');
  assert.match(callsOf('warning').map((c) => c[1]).join('\n'), /"command:" links are not allowed[\s\S]*could not find/);
  assert.equal(commandsRun('vscode.openWith').length, 0);
});
