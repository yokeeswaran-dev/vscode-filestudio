// Markdown Preview in a REAL VS Code (0.2.2, SPEC-0.2.2-md-preview-parity): M8 a link to another .md file opens in the
// FileStudio Preview at the linked heading (or in the text editor with inEditor), M7 a changed markdown.preview setting
// reaches the open Preview, and nothing of it changes the files. Webview messages are delivered through the test API.
'use strict';
const assert = require('node:assert/strict');
const vscode = require('vscode');
const h = require('./helpers');

const FROM = '# From\n\none\ntwo\n\n[part](zz-mdp-to.md#part-two)\n';
const TO = `# To\n\n${'text\n\n'.repeat(80)}## Part two\n\nend\n`;

async function api() {
  const ext = h.extension();
  return (await ext.activate()) ?? ext.exports;
}

const ready = (t, uri) =>
  h.waitFor(() => {
    try {
      return t.state(uri.toString()).viewReady;
    } catch {
      return false;
    }
  }, { timeout: 30_000, message: `the view of ${uri.path}` });
/** The messages to the view of `uri` that `change` causes, up to the first of the type `type`. */
const sentBy = async (t, uri, type, change) => (await h.messagesOf(t, uri, change, ([list]) => list.some((m) => m.type === type), `a ${type} message`))[0];
const tabsOf = (uri) => h.allTabs().filter((tab) => tab.input && tab.input.uri && tab.input.uri.toString() === uri.toString());

suite('Markdown Preview: links and settings (0.2.2, real VS Code)', () => {
  let from;
  let to;
  let t;
  setup(async () => {
    from = h.writeBytes('zz-mdp-from.md', Buffer.from(FROM));
    to = h.writeBytes('zz-mdp-to.md', Buffer.from(TO));
    t = await api();
    await h.openWith(from);
    await ready(t, from);
  });
  teardown(async () => {
    await vscode.workspace.getConfiguration('markdown.preview').update('openMarkdownLinks', undefined, vscode.ConfigurationTarget.Global);
    for (const key of ['breaks', 'fontSize', 'fontFamily']) await vscode.workspace.getConfiguration('markdown.preview').update(key, undefined, vscode.ConfigurationTarget.Global);
    assert.equal(h.readBytes(from).toString(), FROM);
    assert.equal(h.readBytes(to).toString(), TO);
    await h.closeAll();
    h.deleteFile(from);
    h.deleteFile(to);
  });

  test('M8: the link opens a FileStudio Preview tab; followed again, the open tab is shown and jumps to the heading', async () => {
    await t.post(from.toString(), { type: 'openLink', href: 'zz-mdp-to.md#part-two' });
    await h.waitFor(() => tabsOf(to).length === 1, { message: 'the linked file' });
    assert.ok(tabsOf(to)[0].input instanceof vscode.TabInputCustom);
    assert.equal(tabsOf(to)[0].input.viewType, 'fileStudio.markdown');
    await ready(t, to);
    assert.equal(t.state(to.toString()).markdownMode, 'preview');
    // The view is open now: it gets the jump itself.
    await h.openWith(from);
    const sent = await sentBy(t, to, 'scrollToFragment', async () => {
      await t.post(from.toString(), { type: 'openLink', href: 'zz-mdp-to.md#part-two' });
      await h.waitFor(() => vscode.window.tabGroups.activeTabGroup.activeTab === tabsOf(to)[0], { message: 'the open tab' });
    });
    const jumps = sent.filter((m) => m.type === 'scrollToFragment');
    assert.deepEqual(jumps, [{ type: 'scrollToFragment', fragment: 'part-two' }]);
    assert.equal(tabsOf(to).length, 1);
  });

  test('M8: with openMarkdownLinks = inEditor the link opens the text editor at the heading', async () => {
    await vscode.workspace.getConfiguration('markdown.preview').update('openMarkdownLinks', 'inEditor', vscode.ConfigurationTarget.Global);
    await t.post(from.toString(), { type: 'openLink', href: 'zz-mdp-to.md#part-two' });
    await h.waitFor(() => vscode.window.activeTextEditor?.document.uri.toString() === to.toString(), { message: 'the text editor' });
    assert.ok(tabsOf(to)[0].input instanceof vscode.TabInputText);
    assert.equal(vscode.window.activeTextEditor.selection.active.line, TO.split('\n').indexOf('## Part two'));
  });

  test('M7: markdown.preview.breaks changes the open Preview at once', async () => {
    const sent = await sentBy(t, from, 'markdownUpdate', () => vscode.workspace.getConfiguration('markdown.preview').update('breaks', true, vscode.ConfigurationTarget.Global));
    const update = sent.find((m) => m.type === 'markdownUpdate');
    assert.match(update.html, /one<br>/);
  });

  test('L2: markdown.preview.fontSize and fontFamily reach the open Preview only while the user has set them', async () => {
    const config = () => vscode.workspace.getConfiguration('markdown.preview');
    assert.equal(typeof config().get('fontSize'), 'number', 'VS Code has a default size');
    const after = async (key, value) => {
      const sent = await sentBy(t, from, 'markdownUpdate', () => config().update(key, value, vscode.ConfigurationTarget.Global));
      const { fontSize, fontFamily } = sent.findLast((m) => m.type === 'markdownUpdate').preview;
      return { fontSize, fontFamily };
    };
    assert.deepEqual(await after('fontSize', 20), { fontSize: 20, fontFamily: undefined });
    assert.deepEqual(await after('fontFamily', 'Georgia'), { fontSize: 20, fontFamily: 'Georgia' });
    assert.deepEqual(await after('fontSize', undefined), { fontSize: undefined, fontFamily: 'Georgia' });
    assert.deepEqual(await after('fontFamily', undefined), { fontSize: undefined, fontFamily: undefined });
  });

  test('L2: a changed font size reaches Edit mode without a new rendering', async () => {
    await t.post(from.toString(), { type: 'setMode', mode: 'wysiwyg' });
    const all = await sentBy(t, from, 'previewSettings', async () => {
      await vscode.workspace.getConfiguration('markdown.preview').update('fontSize', 24, vscode.ConfigurationTarget.Global);
      await new Promise((resolve) => setTimeout(resolve, 1000)); // time for a rendering that must not come
    });
    const sent = all.filter((m) => m.type === 'previewSettings' || m.type === 'markdownUpdate');
    assert.deepEqual(sent.map((m) => [m.type, m.preview.fontSize]), [['previewSettings', 24]]);
  });

  test('Full width: the button of one view reaches a second open view, and VS Code keeps the choice', async () => {
    await h.openWith(to);
    await ready(t, to);
    try {
      for (const on of [true, false]) {
        const sent = await sentBy(t, to, 'previewSettings', () => t.post(from.toString(), { type: 'setFullWidth', on }));
        assert.deepEqual(sent.filter((m) => m.type === 'previewSettings').map((m) => m.preview.fullWidth ?? false), [on]);
      }
    } finally {
      await t.post(from.toString(), { type: 'setFullWidth', on: false });
    }
  });
});
