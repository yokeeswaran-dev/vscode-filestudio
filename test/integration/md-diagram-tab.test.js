// A Mermaid diagram in its own tab in a REAL VS Code (0.2.2, M6): the tab opens next to the Markdown tab, its webview starts,
// it survives the Markdown tab, and the file never changes. Not covered here (no webview DOM in an extension test): what the
// tab draws, zoom and pan (test/webview/md-media.webview.test.js).
'use strict';
const assert = require('node:assert/strict');
const vscode = require('vscode');
const h = require('./helpers');

const SOURCE = 'flowchart LR\n  A[Start] --> B[End]\n';
const DOC = '# Diagram\n\n![Picture](images/sample.png)\n\n```mermaid\n' + SOURCE + '```\n';
const diagramTabs = () => h.allTabs().filter((tab) => tab.input instanceof vscode.TabInputWebview && tab.input.viewType.endsWith('fileStudio.diagram'));

suite('Markdown diagram tab (0.2.2, real VS Code)', () => {
  test('opens once, starts, stays when the Markdown tab closes; the file does not change', async () => {
    const uri = h.writeBytes('zz-diagram-tab.md', Buffer.from(DOC));
    const mark = h.logMark();
    try {
      await h.openWith(uri);
      const ext = h.extension();
      const t = (await ext.activate()) ?? ext.exports;
      const ready = (n) => () => {
        const list = t.state(uri.toString()).viewsReady;
        return list.length === n && list.every(Boolean);
      };
      await h.waitFor(ready(1), { timeout: 30_000, message: 'the Markdown webview' });
      await t.post(uri.toString(), { type: 'openDiagram', index: 1, source: SOURCE });
      await h.waitFor(() => diagramTabs().length === 1 && diagramTabs()[0].isActive, { message: 'the diagram tab' });
      assert.equal(diagramTabs()[0].label, 'Diagram 1 - zz-diagram-tab.md');
      await h.waitFor(ready(2), { timeout: 30_000, message: 'the webview of the diagram tab' });
      await t.post(uri.toString(), { type: 'openDiagram', index: 1, source: SOURCE });
      await h.sleep(500);
      assert.equal(diagramTabs().length, 1, 'the same diagram again shows its tab');
      const md = h.allTabs().find((tab) => tab.input instanceof vscode.TabInputCustom && tab.input.uri.toString() === uri.toString());
      assert.equal(md.isDirty, false);
      await vscode.window.tabGroups.close(md);
      await h.sleep(500);
      assert.equal(diagramTabs().length, 1, 'the diagram tab stays');
      assert.equal(h.readBytes(uri).toString(), DOC, 'bytes unchanged');
      h.assertNoLogProblems(h.logSince(mark), 'the diagram tab');
    } finally {
      await h.closeAll();
      h.deleteFile(uri);
    }
  });
});
