// 0.2.1 D5: the additive `saveDiagram` message. Only a Markdown view accepts it; the host checks the bytes itself.
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { host } = require('./load-host');

const { parseWebviewMessage: parse, decodeDiagramImage: decode } = host;
const SVG = '<svg xmlns="http://www.w3.org/2000/svg"><rect width="1" height="1"/></svg>';
const PNG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13]).toString('base64');

test('saveDiagram: accepted only in a Markdown view, with a known format and non-empty data', () => {
  const msg = { type: 'saveDiagram', format: 'svg', name: 'diagram-1', data: SVG };
  assert.deepEqual(parse(msg, 'markdown'), msg);
  assert.equal(parse(msg, 'sheet'), undefined);
  assert.equal(parse(msg, 'csv'), undefined);
  assert.equal(parse({ ...msg, format: 'gif' }, 'markdown'), undefined);
  assert.equal(parse({ ...msg, data: '' }, 'markdown'), undefined);
  assert.equal(parse({ ...msg, name: 5 }, 'markdown'), undefined);
  assert.equal(parse({ ...msg, data: 'x'.repeat(32 * 1024 * 1024 + 1) }, 'markdown'), undefined);
  assert.equal(parse({ ...msg, name: 'n'.repeat(500) }, 'markdown').name.length, 200);
});

test('decodeDiagramImage: SVG without script and real PNG bytes only', () => {
  assert.equal(new TextDecoder().decode(decode('svg', SVG)), SVG);
  assert.ok(decode('svg', '<?xml version="1.0"?>\n' + SVG));
  assert.equal(decode('svg', '<html><svg></svg></html>'), undefined);
  assert.equal(decode('svg', '<svg><script>alert(1)</script></svg>'), undefined);
  assert.equal(decode('png', PNG).length, 12);
  assert.equal(decode('png', Buffer.from('not a png at all').toString('base64')), undefined);
  assert.equal(decode('svg', PNG), undefined);
});

test('decodeDiagramImage: rejects SVG that can run script (event handler, prefixed script, javascript: link, iframe)', () => {
  const bad = [
    '<svg onload="alert(1)"></svg>',
    '<svg><g ONCLICK = "x()"/></svg>',
    '<svg xmlns:s="http://www.w3.org/2000/svg"><s:script>alert(1)</s:script></svg>',
    '<svg><a href="javascript:alert(1)"><text>x</text></a></svg>',
    '<svg><a xlink:href=" JaVa\tScript:alert(1)"><text>x</text></a></svg>',
    '<svg><a href="&#106;avascript:alert(1)"><text>x</text></a></svg>',
    '<svg><foreignObject><iframe src="https://example.com"></iframe></foreignObject></svg>',
    '<svg><foreignObject><embed src="x"/></foreignObject></svg>',
    '<svg><foreignObject><object data="x"></object></foreignObject></svg>',
    // animation that writes a javascript: link, forms and a meta refresh (p14 review)
    '<svg><a><set attributeName="href" to="javascript:alert(1)"/><text>x</text></a></svg>',
    '<svg><a><animate attributeName="href" values="javascript:alert(1)"/><text>x</text></a></svg>',
    '<svg><foreignObject><form xmlns="http://www.w3.org/1999/xhtml" action="javascript:alert(1)"><input type="submit"/></form></foreignObject></svg>',
    '<svg><foreignObject><button xmlns="http://www.w3.org/1999/xhtml" formaction="javascript:alert(1)">x</button></foreignObject></svg>',
    '<svg><foreignObject><meta xmlns="http://www.w3.org/1999/xhtml" http-equiv="refresh" content="0;url=javascript:alert(1)"/></foreignObject></svg>',
  ];
  for (const svg of bad) assert.equal(decode('svg', svg), undefined, svg);
  // What Mermaid draws stays accepted: styles, HTML labels in foreignObject, links to web pages and fragments.
  const good =
    '<svg xmlns="http://www.w3.org/2000/svg" id="m1"><style>#m1 .node rect{fill:#eee;}</style><g class="node"><a href="https://example.com/a"><rect/></a>' +
    '<a href="#top"><rect/></a><foreignObject><div xmlns="http://www.w3.org/1999/xhtml"><span class="nodeLabel">Turn on x = 5, online= yes</span></div></foreignObject></g></svg>';
  assert.ok(decode('svg', good));
});

test('decodeDiagramImage: a non-ASCII namespace prefix or a raw ">" inside a quoted value does not hide script', () => {
  const bad = [
    '<svg xmlns="http://www.w3.org/2000/svg" xmlns:é="http://www.w3.org/2000/svg"><é:script>alert(1)</é:script></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg" xmlns:é="http://www.w3.org/1999/xlink"><a é:href="javascript:alert(1)"><rect/></a></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg"><a·b:script>alert(1)</a·b:script></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg"><rect title=">" onclick="alert(1)"/></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg" data-x=">" onload="alert(1)"><rect/></svg>',
    "<svg xmlns=\"http://www.w3.org/2000/svg\"><a title='>' href=\"javascript:alert(1)\"><rect/></a></svg>",
  ];
  for (const svg of bad) assert.equal(decode('svg', svg), undefined, svg);
  // A '>' in a quoted value or text that only looks like a handler stays accepted.
  assert.ok(decode('svg', '<svg xmlns="http://www.w3.org/2000/svg"><rect title="a > b"/><text>x onload= y</text></svg>'));
});

test('decodeDiagramImage: relative links with ":" or "&" after the path are kept; entities are decoded before the scheme check', () => {
  const link = (href) => `<svg xmlns="http://www.w3.org/2000/svg"><a href="${href}"><rect/></a></svg>`;
  for (const href of ['page?a=1&amp;b=2', 'docs/a:b.md', './x.md#sec:1', '../q?t=10:30&amp;x=&#49;', '#top&amp;', '?a&#x3a;b', 'a.md?x=1&#38;y=2']) {
    assert.ok(decode('svg', link(href)), href);
  }
  const schemes = ['&#106;avascript:x', 'java&#x73;cript&#58;x', 'javascript&colon;x', 'vbscript:x', 'data:text/html,x', 'file:///c:/x', 'x&#0000058;y', 'a&#x110000;:b', 'java&#9;script:x'];
  for (const href of schemes) assert.equal(decode('svg', link(href)), undefined, href);
});

// ----- MarkdownView.saveDiagram: the save flow -----

const fs = require('node:fs');
const path = require('node:path');
const { vscode, T, extensionUri, token, writeTmp, lastOf, callsOf, waitFor, tick, tmp } = require('./load-host');

async function openMd(name) {
  T.reset();
  const uri = writeTmp(name, '# Diagram\n');
  T.textDocuments.set(uri.toString(), new T.FakeTextDocument(uri, '# Diagram\n'));
  const panel = T.createPanel();
  new host.TextViewerProvider(extensionUri, 'markdown').resolveCustomTextEditor(T.textDocuments.get(uri.toString()), panel, token);
  panel.send({ type: 'ready' });
  await waitFor(() => lastOf(panel, 'init'), 3000, 'init');
  return { uri, panel };
}

async function saveWith(answer, name = 'notes-diagram-1') {
  const opened = await openMd('save-diagram.md');
  T.saveDialog.answer = answer;
  opened.panel.send({ type: 'saveDiagram', format: 'svg', name, data: SVG });
  await waitFor(() => callsOf('saveDialog')[0], 3000, 'the save dialog');
  await tick(50);
  return opened;
}

test('saveDiagram: the dialog proposes <name>.svg next to the Markdown file; a cancelled dialog writes nothing', async () => {
  await saveWith(() => undefined);
  assert.equal(path.basename(callsOf('saveDialog')[0][1]), 'notes-diagram-1.svg');
  assert.deepEqual(callsOf('fs.writeFile'), []);
  assert.deepEqual(callsOf('errorMessage'), []);
});

test('saveDiagram: a name without the extension gets it; the bytes are the SVG', async () => {
  const target = path.join(tmp, 'picked-a');
  await saveWith(() => vscode.Uri.file(target));
  assert.equal(fs.readFileSync(target + '.svg', 'utf8'), SVG);
  assert.equal(fs.existsSync(target), false);
  assert.deepEqual(callsOf('errorMessage'), []);
});

test('saveDiagram: a name without the extension never replaces an existing <name>.svg', async () => {
  const target = path.join(tmp, 'picked-b');
  fs.writeFileSync(target + '.svg', 'KEEP');
  await saveWith(() => vscode.Uri.file(target));
  assert.equal(fs.readFileSync(target + '.svg', 'utf8'), 'KEEP');
  assert.match(callsOf('errorMessage')[0][1], /already exists/);
});
