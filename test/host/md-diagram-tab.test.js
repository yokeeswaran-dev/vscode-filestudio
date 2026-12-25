// 0.2.2 M6: "Open in its own tab" of a diagram. The Markdown view asks with `openDiagram`; the host makes a webview tab with
// the same page and policy as every viewer, answers its 'ready' with the diagram, and never touches the Markdown file.
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { host, vscode, T, extensionUri, token, writeTmp, lastOf, callsOf, waitFor, tick } = require('./load-host');

const { parseWebviewMessage: parse } = host;
const SOURCE = 'flowchart LR\n  A --> B\n';
const TEXT = '# Diagram\n\n```mermaid\n' + SOURCE + '```\n';

async function openMd(name) {
  T.reset();
  const uri = writeTmp(name, TEXT);
  const document = new T.FakeTextDocument(uri, TEXT);
  T.textDocuments.set(uri.toString(), document);
  const panel = T.createPanel(2);
  new host.TextViewerProvider(extensionUri, 'markdown').resolveCustomTextEditor(document, panel, token);
  panel.send({ type: 'ready' });
  await waitFor(() => lastOf(panel, 'init'), 3000, 'init');
  return { uri, document, panel };
}
async function openTab(panel, msg = {}) {
  panel.send({ type: 'openDiagram', index: 1, source: SOURCE, ...msg });
  await tick(20);
  return T.webviewPanels[T.webviewPanels.length - 1];
}

test('openDiagram: accepted only in a Markdown view, with a number and a source of a sane size', () => {
  const msg = { type: 'openDiagram', index: 2, source: SOURCE };
  assert.deepEqual(parse(msg, 'markdown'), msg);
  assert.deepEqual(parse({ ...msg, extra: 1 }, 'markdown'), msg);
  for (const kind of ['sheet', 'csv', 'docx', 'pdf', 'pptx']) assert.equal(parse(msg, kind), undefined, kind);
  for (const bad of [{ index: 0 }, { index: 1.5 }, { index: '1' }, { source: '' }, { source: 5 }, { source: 'x'.repeat(200_001) }]) {
    assert.equal(parse({ ...msg, ...bad }, 'markdown'), undefined, JSON.stringify(bad).slice(0, 60));
  }
});

test('the diagram tab: beside the Markdown tab, same strict page, only the bundled folders, no command links', async () => {
  const { panel } = await openMd('tab-notes.md');
  const tab = await openTab(panel);
  assert.ok(tab, 'a webview tab was made');
  assert.equal(T.webviewPanels.length, 1);
  assert.equal(tab.title, 'Diagram 1 - tab-notes.md');
  assert.equal(tab.viewColumn, 2, 'the group of the Markdown tab');
  assert.equal(tab.createOptions.retainContextWhenHidden, true);
  assert.equal(tab.createOptions.enableScripts, true);
  assert.equal(tab.createOptions.enableCommandUris, false);
  assert.deepEqual(tab.createOptions.localResourceRoots.map((u) => u.path.split('/').pop()), ['dist', 'media']);
  const nonce = /script-src 'nonce-([^']+)'/.exec(tab.webview.html)[1];
  assert.ok(tab.webview.html.includes(`nonce="${nonce}" src=`));
  const csp = (html) => /Content-Security-Policy" content="([^"]*)"/.exec(html)[1].replace(/nonce-[^']+/, 'nonce-N');
  assert.equal(csp(tab.webview.html), csp(panel.webview.html), 'exactly the policy of the Preview');
  tab.send({ type: 'ready' });
  await waitFor(() => lastOf(tab, 'diagram'), 3000, 'the diagram');
  assert.deepEqual(lastOf(tab, 'diagram'), { type: 'diagram', fileName: 'tab-notes.md', index: 1, source: SOURCE });
});

test('the same diagram again shows its tab; a changed source replaces the picture in it; another diagram gets its own tab', async () => {
  const { panel } = await openMd('tab-again.md');
  const tab = await openTab(panel);
  tab.send({ type: 'ready' });
  await tick(20);
  const count = () => tab.posted.filter((m) => m.type === 'diagram').length;
  assert.equal(count(), 1);
  await openTab(panel);
  assert.deepEqual([T.webviewPanels.length, tab.reveals, count()], [1, 1, 1], 'same source: shown, zoom kept');
  await openTab(panel, { source: 'flowchart TB\n  X --> Y\n' });
  assert.deepEqual([T.webviewPanels.length, tab.reveals, count()], [1, 2, 2]);
  assert.equal(lastOf(tab, 'diagram').source, 'flowchart TB\n  X --> Y\n');
  await openTab(panel, { index: 2 });
  assert.equal(T.webviewPanels.length, 2);
});

test('the tab stays when the Markdown tab closes; a closed diagram tab is made again', async () => {
  const { panel } = await openMd('tab-close.md');
  const tab = await openTab(panel);
  panel.dispose();
  tab.send({ type: 'ready' });
  await waitFor(() => lastOf(tab, 'diagram'), 3000, 'the diagram after the Markdown tab closed');
  tab.dispose();
  const again = await openMd('tab-close.md');
  await openTab(again.panel);
  assert.equal(T.webviewPanels.length, 1, 'a new tab, not the closed one');
});

test('the tab saves the picture next to the Markdown file, follows the link policy and can change nothing', async () => {
  const { uri, document, panel } = await openMd('tab-safe.md');
  const tab = await openTab(panel);
  tab.send({ type: 'ready' });
  await tick(20);
  const PNG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13]).toString('base64');
  tab.send({ type: 'saveDiagram', format: 'png', name: 'tab-safe-diagram-1', data: PNG });
  await waitFor(() => callsOf('saveDialog')[0], 3000, 'the save dialog');
  assert.equal(callsOf('saveDialog')[0][1], vscode.Uri.joinPath(uri, '..', 'tab-safe-diagram-1.png').fsPath);
  tab.send({ type: 'openLink', href: 'command:workbench.action.quit' });
  await waitFor(() => callsOf('warning')[0], 3000, 'the refused link');
  assert.match(callsOf('warning')[0][1], /did not open the link/);
  tab.send({ type: 'toggleTask', line: 0, checked: true, version: 1 });
  tab.send({ type: 'edit', editId: 1, baseVersion: 1, intent: { kind: 'mdText', edits: [{ start: 0, end: 1, oldText: '#', text: '' }] } });
  tab.send({ type: 'setMode', mode: 'text' });
  await tick(50);
  assert.equal(document.getText(), TEXT);
  assert.equal(lastOf(tab, 'editResult').accepted, false);
  assert.deepEqual(callsOf('applyEdit'), []);
});

test('a link to another .md in the tab opens like in the Preview: in FileStudio, or in the editor when the setting says so', async () => {
  writeTmp('tab-next.md', '# Next\n');
  const { panel } = await openMd('tab-link.md');
  const tab = await openTab(panel);
  tab.send({ type: 'ready' });
  const commands = (id) => callsOf('executeCommand').filter((c) => c[1] === id);
  tab.send({ type: 'openLink', href: 'tab-next.md' });
  await waitFor(() => commands('vscode.openWith').length === 1, 3000, 'openWith');
  T.config.set('markdown.preview.openMarkdownLinks', 'inEditor');
  tab.send({ type: 'openLink', href: 'tab-next.md' });
  await waitFor(() => commands('vscode.open').length === 1, 3000, 'open');
  assert.equal(commands('vscode.openWith').length, 1);
});
