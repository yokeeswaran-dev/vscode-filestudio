// A Markdown panel of the REAL extension host code, for webview tests: what the page posts goes to it, its answers go to the page.
'use strict';
const { T, host: code, extensionUri, token, tick, writeTmp } = require('../host/load-host');

function realHost(name, text) {
  const uri = writeTmp(name, text);
  const document = new T.FakeTextDocument(uri, text);
  T.textDocuments.set(uri.toString(), document);
  const panel = T.createPanel();
  new code.TextViewerProvider(extensionUri, 'markdown').resolveCustomTextEditor(document, panel, token);
  let at = 0;
  return {
    kind: 'markdown', fileName: name, log: [], sent: [], document, panel,
    async receive(msg) {
      if (msg.type === 'log') return void this.log.push(msg) ?? [];
      this.sent.push(msg);
      panel.send(msg);
      for (let quiet = 0, seen = panel.posted.length; quiet < 6; quiet++) {
        await tick(10);
        if (panel.posted.length !== seen) (seen = panel.posted.length), (quiet = 0);
      }
      const out = panel.posted.slice(at);
      at = panel.posted.length;
      return out;
    },
  };
}

module.exports = { realHost };
