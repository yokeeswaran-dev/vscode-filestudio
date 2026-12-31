// Webview test of "Save as HTML" (0.2.5): the page talks to the REAL extension host code, the file that comes out is opened in a
// browser page without network and looked at.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { vscode, T, host: code, extensionUri, token, tick, writeTmp, tmp, callsOf, waitFor } = require('../host/load-host');
const H = require('./harness');

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64');
const TEXT = `# Title *one*

> [!TIP]
> Go to [the end](#the-end) and $x^2$.

- [x] done

![dot](dot.png) ![far](https://example.invalid/far.png) ![none](none.png) ![up](../outside.png) [file](dot.png)

<p onclick="alert(1)"><img src="dot.png" onerror="alert(1)"><script>alert(1)</script><svg width="20" height="10"><rect width="20" height="10"/></svg></p>

\`\`\`js
const a = 1;
\`\`\`

\`\`\`mermaid
graph LR
  A[Start] --> B[Stop]
\`\`\`

\`\`\`mermaid
graph what is this
\`\`\`

## The end
`;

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

H.suite('markdown: save as HTML (0.2.5)', ({ test }) => {
  test('E1 More > Save as HTML… writes one file: pictures and diagrams inside, no script, nothing loaded', (h) => {
    writeTmp('dot.png', PNG);
    fs.writeFileSync(path.join(tmp, '..', 'outside.png'), PNG);
    const host = realHost('export.md', TEXT);
    return h.use(host, {}, async (view) => {
      T.reset();
      T.textDocuments.set(host.document.uri.toString(), host.document);
      const target = path.join(tmp, 'export-out.html');
      T.saveDialog.answer = () => vscode.Uri.file(target);
      await view.eval(() => document.querySelector('.md-toolbar .fv-more, .md-toolbar .fv-more button').click());
      await view.settle();
      await view.eval(() => [...document.querySelectorAll('.fv-menu-item')].find((b) => b.textContent.startsWith('Save as HTML')).click());
      await waitFor(() => callsOf('info')[0] || callsOf('errorMessage')[0], 30000, 'the end of the save');
      fs.rmSync(path.join(tmp, '..', 'outside.png'));
      assert.deepEqual(callsOf('errorMessage'), []);
      assert.match(callsOf('info')[0][1], /Saved a copy as export-out\.html\. 1 picture from the web is a link in it\. 2 pictures could not be put in it\./);
      const html = fs.readFileSync(target, 'utf8');
      assert.doesNotMatch(html, /<script|alert\(|onerror=|onclick=|src="(?!data:)|user-content-|\.invalid\/\d/i);

      const page = await view.page.browser().newPage();
      try {
        const asked = [];
        await page.setRequestInterception(true);
        page.on('request', (r) => (r.url().startsWith('data:') || r.url().startsWith('file:') ? r.continue() : (asked.push(r.url()), r.abort())));
        const problems = [];
        page.on('console', (m) => problems.push(m.text()));
        await page.goto(vscode.Uri.file(target).toString(true));
        const seen = await page.evaluate(() => ({
          title: document.title,
          end: !!document.getElementById('the-end') && !!document.querySelector('a[href="#the-end"]'),
          file: [...document.querySelectorAll('a')].find((a) => a.textContent === 'file').getAttribute('href'),
          far: document.querySelector('a[href="https://example.invalid/far.png"]')?.textContent,
          math: document.querySelectorAll('math msup').length,
          boxes: [...document.querySelectorAll('input')].map((i) => i.disabled && i.checked),
          pictures: [...document.images].map((i) => [i.alt, i.complete && i.naturalWidth > 0]),
          diagram: document.querySelector('.mermaid img').naturalWidth > 100,
          wrong: [...document.querySelectorAll('pre')].at(-1).textContent.trim(),
          tip: getComputedStyle(document.querySelector('.markdown-alert')).borderLeftWidth,
          keyword: getComputedStyle(document.querySelector('.hljs-keyword')).color !== getComputedStyle(document.body).color,
          wide: document.documentElement.scrollWidth <= innerWidth,
        }));
        assert.deepEqual(seen, { title: 'Title one', end: true, file: 'dot.png', far: 'far', math: 1, boxes: [true], pictures: [['dot', true], ['', true], ['Drawing', true], ['Diagram (flowchart-v2)', true]], diagram: true, wrong: 'graph what is this', tip: '4px', keyword: true, wide: true });
        assert.deepEqual([asked, problems], [[], []]);
        if (process.env.FS_SHOT) await page.screenshot({ path: process.env.FS_SHOT, fullPage: true });
      } finally {
        await page.close();
      }
    });
  });

  test('E2 code words in a label do not take the diagram out of the file; styles, links and comments that could load or run are gone', (h) => {
    const text = '```mermaid\ngraph LR\n  A["set onclick = \'go()\'"] --> B["javascript: links"]\n```\n\n<!-- c --><p style="background:u\\72l(https://a.invalid/x)">s</p>\n\n<a href="java&#x73;cript:alert(1)">l</a> <a href="data:text/html,x">d</a>\n\n<svg viewBox="0 0 9 9"><style>@import "https://a.invalid/s"</style><image href="https://a.invalid/i.png"/><a xlink:href="javascript:alert(1)"><text>x</text></a></svg>\n';
    const host = realHost('export2.md', text);
    return h.use(host, {}, async (view) => {
      T.reset();
      T.textDocuments.set(host.document.uri.toString(), host.document);
      const target = path.join(tmp, 'export2-out.html');
      T.saveDialog.answer = () => vscode.Uri.file(target);
      await view.eval(() => document.querySelector('.md-export-btn').click());
      await waitFor(() => callsOf('info')[0] || callsOf('errorMessage')[0], 30000, 'the end of the save');
      assert.deepEqual(callsOf('errorMessage'), []);
      const html = fs.readFileSync(target, 'utf8');
      assert.match(html, /alt="Diagram \(flowchart-v2\)"/);
      const body = html.slice(html.indexOf('<main>')).replace(/src="data:[^"]*"/g, '');
      assert.doesNotMatch(body, /javascript|https:|data:|<!--|72l/);
    });
  });
});
