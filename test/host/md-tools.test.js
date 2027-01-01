// Host tests for the Markdown tools of 0.2.5: `mdTool` (table of contents, tidy a table) and `addPicture`.
// The host code runs against test/host/fake-vscode.js. Run with `npm test`.
'use strict';
const { test, beforeEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const { vscode, T, host, extensionUri, token, tick, writeTmp, lastOf, callsOf, waitFor, tmp } = require('./load-host');

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64');
const JPG = Buffer.from([0xff, 0xd8, 0xff, 0xe0, 1, 2, 3, 4, 5, 6, 7, 8, 9]);

/** @type {(options: any) => any} */
let pick;
beforeEach(() => {
  T.reset();
  vscode.workspace.isTrusted = true;
  pick = () => undefined;
  vscode.window.showOpenDialog = async (options) => pick(options);
});

async function openMd(name, text, encoding = 'utf8') {
  fs.rmSync(path.dirname(path.join(tmp, name)) === tmp ? path.join(tmp, name) : path.dirname(path.join(tmp, name)), { recursive: true, force: true });
  const uri = writeTmp(name, text);
  const document = new T.FakeTextDocument(uri, text);
  document.encoding = encoding;
  T.textDocuments.set(uri.toString(), document);
  const panel = T.createPanel();
  new host.TextViewerProvider(extensionUri, 'markdown').resolveCustomTextEditor(document, panel, token);
  panel.send({ type: 'ready' });
  await waitFor(() => [...panel.posted].reverse().find((m) => (m.editState ?? m.state)?.kinds?.includes('mdText') || (m.editState && !m.editState.editable)), 3000, 'the save check');
  return { uri, document, panel, dir: path.dirname(uri.fsPath) };
}

async function ask(opened, msg, type) {
  opened.panel.posted.length = 0;
  opened.panel.send(msg);
  return waitFor(() => lastOf(opened.panel, type), 3000, type);
}
const tool = (opened, op, line) => ask(opened, { type: 'mdTool', op, line }, 'mdToolResult');
const picture = (opened, extra = {}) => ask(opened, { type: 'addPicture', ...extra }, 'mdPicture');
const paste = (opened, name = 'image.png', bytes = PNG) => picture(opened, { name, data: bytes.toString('base64') });

test('messages: only for Markdown, only known tools, a size limit', () => {
  const parse = host.parseWebviewMessage;
  assert.deepEqual(parse({ type: 'mdTool', op: 'toc', line: 3, x: 1 }, 'markdown'), { type: 'mdTool', op: 'toc', line: 3 });
  for (const bad of [{ op: 'x', line: 1 }, { op: 'toc', line: -1 }, { op: 'toc' }]) assert.equal(parse({ type: 'mdTool', ...bad }, 'markdown'), undefined);
  assert.equal(parse({ type: 'mdTool', op: 'toc', line: 3 }, 'csv'), undefined);
  assert.deepEqual(parse({ type: 'mdTool', op: 'footnote', line: 3, ch: 2 }, 'markdown'), { type: 'mdTool', op: 'footnote', line: 3, ch: 2 });
  for (const ch of [undefined, -1, 'x']) assert.equal(parse({ type: 'mdTool', op: 'footnote', line: 3, ch }, 'markdown'), undefined);
  assert.deepEqual([parse({ type: 'mdExport', x: 1 }, 'markdown'), parse({ type: 'mdExport' }, 'csv')], [{ type: 'mdExport' }, undefined]);
  assert.deepEqual(parse({ type: 'mdExported', id: 1, html: 'a' }, 'markdown'), { type: 'mdExported', id: 1, html: 'a' });
  for (const bad of [{ id: 1 }, { id: -1, html: '' }, { html: '' }]) assert.equal(parse({ type: 'mdExported', ...bad }, 'markdown'), undefined);
  assert.equal(parse({ type: 'addPicture' }, 'docx'), undefined);
  assert.deepEqual(parse({ type: 'addPicture' }, 'markdown'), { type: 'addPicture' });
  assert.equal(parse({ type: 'addPicture', data: 5 }, 'markdown'), undefined);
  assert.equal(parse({ type: 'addPicture', data: 'A'.repeat(28 * 1024 * 1024) }, 'markdown'), undefined);
});

// ----- table of contents, tidy a table -----

test('mdTool toc: one WorkspaceEdit, the update with the new text, then the answer; again: up to date, no edit', async () => {
  const opened = await openMd('tool-toc/a.md', '# T\r\n\r\n## One\r\n');
  const result = await tool(opened, 'toc', 0);
  assert.match(result.text, /^Added the table of contents/);
  assert.equal(opened.document.getText(), '# T\r\n\r\n<!-- toc -->\r\n\r\n- [One](#one)\r\n\r\n<!-- tocstop -->\r\n\r\n## One\r\n');
  assert.equal(callsOf('applyEdit').length, 1);
  assert.equal(lastOf(opened.panel, 'markdownUpdate').source, opened.document.getText());
  assert.equal((await tool(opened, 'toc', 0)).text, 'The table of contents is up to date.');
  assert.equal(callsOf('applyEdit').length, 1);
});

test('mdTool tidyTable: only the changed lines; a refusal changes nothing', async () => {
  const opened = await openMd('tool-tidy/a.md', '| a | b |\n| - | - |\n|1|2|\n\nx\n');
  assert.match((await tool(opened, 'tidyTable', 4)).text, /cursor in a table/);
  assert.equal((await tool(opened, 'tidyTable', 2)).text, 'Tidied the table.');
  assert.deepEqual(callsOf('applyEdit')[0][1], [[2, 0, 2, 5, '| 1 | 2 |']]);
});

test('mdTool: refused with the kill switch', async () => {
  const opened = await openMd('tool-off/a.md', '## One\n');
  T.config.set('fileStudio.editing.enabled', false);
  assert.match((await tool(opened, 'toc', 0)).text, /turned off/);
  assert.deepEqual(callsOf('applyEdit'), []);
});

// ----- pictures -----

test('addPicture: a pasted picture is written beside the document; the next one gets a new name; nothing is replaced', async () => {
  const opened = await openMd('pic-paste/a.md', 'x\n');
  const first = await paste(opened);
  assert.deepEqual(first.link, { src: 'image.png', alt: 'image', markdown: '![image](image.png)' });
  assert.match(first.text, /“image\.png”.*Undo removes the link, not the file/);
  fs.writeFileSync(path.join(opened.dir, 'image-1.png'), 'KEEP');
  const [b, c] = [await paste(opened), await paste(opened)];
  assert.deepEqual([b.link.src, c.link.src], ['image-2.png', 'image-3.png']);
  assert.equal(fs.readFileSync(path.join(opened.dir, 'image-1.png'), 'utf8'), 'KEEP');
  assert.deepEqual(fs.readFileSync(path.join(opened.dir, 'image-3.png')), PNG);
  assert.deepEqual(callsOf('applyEdit'), [], 'the page inserts the link');
});

test('addPicture: the type comes from the bytes; the name is made safe and stays in the folder', async () => {
  const opened = await openMd('pic-name/a.md', 'x\n');
  assert.equal((await paste(opened, 'photo.png', JPG)).link.src, 'photo.jpg');
  assert.equal((await paste(opened, 'photo2.JPEG', JPG)).link.src, 'photo2.jpeg');
  assert.equal((await paste(opened, '../../evil.png')).link.src, '-..-evil.png');
  assert.equal((await paste(opened, 'CON.png')).link.src, 'CON-.png');
  assert.equal((await paste(opened, '')).link.src, 'image.png');
  const odd = (await paste(opened, 'My (new) [pic] #1 *a* தமிழ்.png')).link;
  assert.equal(odd.src, 'My%20%28new%29%20%5Bpic%5D%20%231%20-a-%20தமிழ்.png');
  assert.equal(odd.markdown, `![My (new) \\[pic\\] #1 \\*a\\* தமிழ்](${odd.src})`);
  assert.equal(fs.readdirSync(opened.dir).length, 7);
  const { renderMarkdown } = require('../.out/markdown.js');
  assert.match(renderMarkdown(odd.markdown).html, /<img[^>]*alt="My \(new\) \[pic\] #1 \*a\* தமிழ்"/);
});

test('addPicture: not a picture, too large, untrusted, untitled, read-only: refused, nothing is written', async () => {
  const opened = await openMd('pic-no/a.md', 'x\n');
  const files = () => fs.readdirSync(opened.dir);
  const svg = await paste(opened, 'x.png', Buffer.from('<svg xmlns="http://www.w3.org/2000/svg"/>'));
  assert.match(svg.text, /not a PNG/);
  assert.equal(svg.link, undefined);
  fs.writeFileSync(path.join(tmp, 'huge.png'), Buffer.concat([PNG, Buffer.alloc(20 * 1024 * 1024)]));
  pick = () => [vscode.Uri.file(path.join(tmp, 'huge.png'))];
  assert.match((await picture(opened)).text, /larger than 20 MB/);
  vscode.workspace.isTrusted = false;
  assert.match((await paste(opened)).text, /Restricted Mode/);
  vscode.workspace.isTrusted = true;
  T.config.set('files.readonlyInclude', { '**/pic-no/**': true });
  assert.match((await paste(opened)).text, /read-only/);
  T.config.delete('files.readonlyInclude');
  opened.document.uri = opened.uri.with({ scheme: 'untitled' });
  assert.match((await paste(opened)).text, /Save this file first/);
  assert.deepEqual(files(), ['a.md']);
});

test('addPicture: the dialog; cancelled = no text; a picture from another place is copied, one below the document is linked', async () => {
  const opened = await openMd('pic-pick/a.md', 'x\n');
  assert.deepEqual(await picture(opened), { type: 'mdPicture', text: '' });
  const outside = path.join(tmp, 'far away.png');
  fs.writeFileSync(outside, PNG);
  pick = () => [vscode.Uri.file(outside)];
  assert.equal((await picture(opened)).link.src, 'far%20away.png');
  assert.ok(fs.existsSync(path.join(opened.dir, 'far away.png')));
  fs.mkdirSync(path.join(opened.dir, 'img'));
  fs.writeFileSync(path.join(opened.dir, 'img', 'b.png'), PNG);
  pick = () => [vscode.Uri.file(path.join(opened.dir, 'img', 'b.png'))];
  const linked = await picture(opened);
  assert.equal(linked.link.src, 'img/b.png');
  assert.match(linked.text, /Added a link/);
  assert.deepEqual(fs.readdirSync(opened.dir).sort(), ['a.md', 'far away.png', 'img']);
});

test('addPicture: two at once in a virtual file system get two names', async () => {
  const opened = await openMd('pic-virtual/a.md', 'x\n');
  const { fs: real } = vscode.workspace;
  const files = new Map();
  opened.document.uri = opened.uri.with({ scheme: 'memfs' });
  vscode.workspace.fs = {
    ...real,
    stat: async (uri) => {
      await tick(5);
      if (!files.has(uri.path)) throw new Error('not found');
      return { size: 1 };
    },
    writeFile: async (uri, bytes) => {
      await tick(5);
      files.set(uri.path, Buffer.from(bytes));
    },
  };
  try {
    opened.panel.posted.length = 0;
    for (const bytes of [PNG, Buffer.concat([PNG, Buffer.from('2')])]) opened.panel.send({ type: 'addPicture', name: 'image.png', data: bytes.toString('base64') });
    const answers = () => opened.panel.posted.filter((m) => m.type === 'mdPicture');
    await waitFor(() => answers().length === 2, 3000, 'two answers');
    assert.deepEqual(answers().map((m) => m.link?.src), ['image.png', 'image-1.png']);
    assert.deepEqual([...files.values()].map((b) => b.length), [PNG.length, PNG.length + 1]);
  } finally {
    vscode.workspace.fs = real;
  }
});

test('addPicture: the file was closed while the dialog was open: no picture is written', async () => {
  const opened = await openMd('pic-closed/a.md', 'x\n');
  const outside = path.join(tmp, 'late.png');
  fs.writeFileSync(outside, PNG);
  let choose;
  pick = () => new Promise((resolve) => (choose = () => resolve([vscode.Uri.file(outside)])));
  opened.panel.send({ type: 'addPicture' });
  await waitFor(() => choose, 3000, 'the dialog');
  opened.panel.dispose();
  choose();
  await tick(100);
  assert.deepEqual(fs.readdirSync(opened.dir), ['a.md']);
});

test('addPicture: a picture in the same workspace folder is linked with ../, not copied', async () => {
  const opened = await openMd('pic-ws/docs/a.md', 'x\n');
  const root = path.dirname(opened.dir);
  T.workspaceFolders.push({ uri: vscode.Uri.file(root), name: 'ws', index: 0 });
  fs.mkdirSync(path.join(root, 'assets'), { recursive: true });
  fs.writeFileSync(path.join(root, 'assets', 'b c.png'), PNG);
  pick = () => [vscode.Uri.file(path.join(root, 'assets', 'b c.png'))];
  assert.equal((await picture(opened)).link.src, '../assets/b%20c.png');
  assert.deepEqual(fs.readdirSync(opened.dir), ['a.md']);
});

// ----- links, front matter -----

test('messages: links and front matter are checked', () => {
  const parse = host.parseWebviewMessage;
  for (const type of ['mdCheckLinks', 'mdFront']) assert.deepEqual([parse({ type, x: 1 }, 'markdown'), parse({ type }, 'csv')], [{ type }, undefined]);
  const save = (extra, kind = 'markdown') => parse({ type: 'mdFrontSave', version: 1, changes: [{ name: 'a', value: null, x: 1 }], ...extra }, kind);
  assert.deepEqual(save({}), { type: 'mdFrontSave', version: 1, changes: [{ name: 'a', value: null }] });
  assert.equal(save({}, 'csv'), undefined);
  for (const bad of [{ version: -1 }, { changes: 'x' }, { changes: [null] }, { changes: [{ name: '', value: 'a' }] }, { changes: [{ name: 'a' }] }, { changes: [{ name: 'a', value: 'x'.repeat(10_001) }] }, { changes: new Array(501).fill({ name: 'a', value: '1' }) }]) assert.equal(save(bad), undefined, JSON.stringify(bad).slice(0, 60));
});

test('mdCheckLinks: files, headings here and in another file; the web and other computers are not asked', async () => {
  const opened = await openMd('links/a.md', '# One\n\n[1](#one) [2](#no) [3](b.md#two) [4](b.md#no) [5](no%20file.md) ![6](p.png) ![7](no.png) [8](https://example.invalid) [9](//example.invalid/x) <a href="file://example.invalid/share/x.md">10</a> [11](command:x) [12](.) <a href="b.md?x">13</a>\n');
  fs.writeFileSync(path.join(opened.dir, 'b.md'), '# Two\n');
  fs.writeFileSync(path.join(opened.dir, 'p.png'), PNG);
  const real = vscode.workspace.fs;
  const asked = [];
  vscode.workspace.fs = { ...real, stat: (uri) => (asked.push(uri.authority), real.stat(uri)), readFile: (uri) => real.readFile(uri) };
  try {
    const r = await ask(opened, { type: 'mdCheckLinks' }, 'mdLinkReport');
    assert.deepEqual(r.broken.map((b) => `${b.line} ${b.href} ${b.why}`), ['2 #no This file has no such heading.', '2 b.md#no That file has no such heading.', '2 no file.md There is no such file.', '2 no.png There is no such file.']);
    assert.deepEqual([r.web, asked.filter(Boolean)], [2, []]);
    assert.equal(r.checked + r.web + r.skipped, 13);
  } finally {
    vscode.workspace.fs = real;
  }
});

test('mdCheckLinks: an address that Windows reads as another computer is never asked', async () => {
  const hrefs = ['file:///%5Cexample.invalid/share/x.md', 'file:///%5C%5Cexample.invalid/share/x.md', 'file:////example.invalid/share/x.md', '/%5Cexample.invalid/share/x.md', '%5C%5Cexample.invalid/share/x.md', '%2F%2Fexample.invalid/share/x.md', 'file:///%5C%3F%5CUNC%5Cexample.invalid%5Cshare%5Cx.md', 'x/..//..//%5C%5Cexample.invalid/share'];
  const opened = await openMd('unc/a.md', hrefs.map((h) => `<a href="${h}">x</a>\n`).join('\n'));
  const real = vscode.workspace.fs;
  const asked = [];
  vscode.workspace.fs = { ...real, stat: (uri) => (asked.push(uri.fsPath), real.stat(uri)) };
  try {
    const r = await ask(opened, { type: 'mdCheckLinks' }, 'mdLinkReport');
    assert.deepEqual(asked.filter((p) => /^[\\/]{2}/.test(p)), []);
    assert.equal(r.checked + r.web + r.skipped, hrefs.length);
    assert.equal(r.problem, undefined);
  } finally {
    vscode.workspace.fs = real;
  }
});

test('mdCheckLinks: a symbolic link to another computer or drive is not followed', async () => {
  const opened = await openMd('links/a.md', '# A\n\n[1](far/x.md) [2](near/b.md) [3](near/away/y.md) [4](unc/z.md)\n');
  fs.mkdirSync(path.join(opened.dir, 'real'));
  fs.writeFileSync(path.join(opened.dir, 'real', 'b.md'), '# B\n');
  const win = process.platform === 'win32';
  fs.symlinkSync(win ? 'Q:\\share' : '/', path.join(opened.dir, 'far'), 'junction');
  fs.symlinkSync(path.join(opened.dir, 'real'), path.join(opened.dir, 'near'), 'junction');
  fs.symlinkSync(win ? 'Q:\\share' : '/', path.join(opened.dir, 'real', 'away'), 'junction');
  const fsp = require('node:fs/promises');
  const { readlink } = fsp;
  // Windows lets only some users make a link to a share: this one is told.
  fsp.readlink = async (p, ...rest) => (path.basename(String(p)) === 'unc' ? '\\\\example.invalid\\share' : win ? readlink(p, ...rest) : (await readlink(p, ...rest)).replace(/^\/$/, '//example.invalid/share'));
  const real = vscode.workspace.fs;
  const asked = [];
  vscode.workspace.fs = { ...real, stat: (uri) => (asked.push(path.basename(uri.path)), real.stat(uri)) };
  try {
    const r = await ask(opened, { type: 'mdCheckLinks' }, 'mdLinkReport');
    assert.deepEqual([asked, r.checked, r.broken], [['b.md'], 1, []]);
    assert.equal(r.skipped, 3);
  } finally {
    fsp.readlink = readlink;
    vscode.workspace.fs = real;
  }
});

test('mdCheckLinks: a place that does not answer does not hold the report; another drive is not asked', async () => {
  const opened = await openMd('slow/a.md', '# A\n\n[1](b.md) [2](dead/x.md) [3](dead/y.md#z) [4](no.md)\n\n<a href="file:///q:/share/x.md">5</a>\n<a href="Q:\\share\\x.md">6</a>\n');
  fs.writeFileSync(path.join(opened.dir, 'b.md'), '# Two\n');
  const real = vscode.workspace.fs;
  const asked = [];
  vscode.workspace.fs = { ...real, stat: (uri) => (asked.push(uri.path), uri.path.includes('dead') ? new Promise(() => {}) : real.stat(uri)), readFile: (uri) => real.readFile(uri) };
  const was = { ...host.mdLinkTuning };
  if (host.mdLinkTuning) Object.assign(host.mdLinkTuning, { askMs: 60, totalMs: 1000 });
  try {
    const r = await ask(opened, { type: 'mdCheckLinks' }, 'mdLinkReport');
    assert.deepEqual([r.broken.map((b) => b.href), r.checked, r.late, r.skipped], [['no.md'], 2, 2, 2]);
    assert.deepEqual(asked.filter((p) => /^\/?q:/i.test(p)), []);
  } finally {
    vscode.workspace.fs = real;
    if (host.mdLinkTuning) Object.assign(host.mdLinkTuning, was);
  }
});

test('mdCheckLinks: the whole check ends after its time, with what it knows', async () => {
  const opened = await openMd('slow2/a.md', `[0](no.md)\n\n${Array.from({ length: 400 }, (_, i) => `[x](dead/${i}.md)`).join('\n\n')}\n`);
  const real = vscode.workspace.fs;
  let asked = 0;
  vscode.workspace.fs = { ...real, stat: (uri) => (uri.path.includes('dead') ? (asked++, new Promise(() => {})) : real.stat(uri)) };
  const was = { ...host.mdLinkTuning };
  if (host.mdLinkTuning) Object.assign(host.mdLinkTuning, { askMs: 60, totalMs: 150 });
  try {
    const r = await ask(opened, { type: 'mdCheckLinks' }, 'mdLinkReport');
    assert.deepEqual([r.broken.length, r.checked, r.late], [1, 1, 400]);
    assert.ok(asked < 200, String(asked));
  } finally {
    vscode.workspace.fs = real;
    if (host.mdLinkTuning) Object.assign(host.mdLinkTuning, was);
  }
});

test('mdFrontSave: one edit; an old version and a file that cannot be edited are refused', async () => {
  const opened = await openMd('front/a.md', '---\ntitle: a\n---\n\n# T\n');
  const { version, fields } = await ask(opened, { type: 'mdFront' }, 'mdFrontFields');
  assert.deepEqual(fields, [{ name: 'title', value: 'a', kind: 'text' }]);
  const save = (v, value) => ask(opened, { type: 'mdFrontSave', version: v, changes: [{ name: 'title', value }] }, 'mdToolResult');
  assert.deepEqual([(await save(version, 'b')).text, callsOf('applyEdit').length], ['Front matter changed.', 1]);
  assert.equal(opened.document.getText(), '---\ntitle: b\n---\n\n# T\n');
  assert.equal((await save(version, 'c')).refused, true);
  assert.equal(callsOf('applyEdit').length, 1);
  const ansi = await openMd('front/b.md', '---\ntitle: a\n---\n', 'windows1252');
  const now = await ask(ansi, { type: 'mdFront' }, 'mdFrontFields');
  const lost = await ask(ansi, { type: 'mdFrontSave', version: now.version, changes: [{ name: 'title', value: '\u0ba4' }] }, 'mdToolResult');
  assert.equal(lost.refused, true);
  assert.equal(ansi.document.getText(), '---\ntitle: a\n---\n');
});

// ===== SAVE AS HTML =====

/** Opens a file whose page answers every export at once; `saved(n)` waits for the n-th file. */
async function openForExport(name) {
  const opened = await openMd(name, '# A\n');
  let seen = 0;
  const { panel } = opened;
  const page = setInterval(() => {
    const asked = panel.posted.filter((m) => m.type === 'mdExportRender');
    for (const m of asked.slice(seen)) panel.send({ type: 'mdExported', id: m.id, html: '<p>x</p>' });
    seen = asked.length;
  }, 5);
  return { ...opened, saved: (n) => waitFor(() => callsOf('info').length >= n, 3000, `file ${n}`), end: () => clearInterval(page) };
}

test('save as HTML: a second one can start while the message of the first one is still open', async () => {
  const opened = await openForExport('twice.md');
  T.infoMessage.answer = () => new Promise(() => {}); // nobody closes it
  T.saveDialog.answer = () => vscode.Uri.file(path.join(tmp, `twice-${callsOf('saveDialog').length}.html`));
  try {
    opened.panel.send({ type: 'mdExport' });
    await opened.saved(1);
    await tick(20);
    opened.panel.send({ type: 'mdExport' });
    await opened.saved(2);
    assert.equal(callsOf('saveDialog').length, 2);
  } finally {
    opened.end();
  }
});

test('save as HTML: links still lead to their files when the HTML file is saved in another folder', async () => {
  const text = '# A\n';
  const hrefs = ['b.md', 'sub/c%20d.md#two', '../up.md?x=1&amp;y=2', 'sub/', '#a', 'https://example.invalid/b.md', 'mailto:a@example.invalid', '//example.invalid/b', './b.md', '%23x.md'];
  const save = async (to) => {
    const opened = await openMd('book/docs/a.md', text);
    T.reset();
    T.saveDialog.answer = () => vscode.Uri.file(path.join(opened.dir, to));
    fs.mkdirSync(path.dirname(path.join(opened.dir, to)), { recursive: true });
    opened.panel.send({ type: 'mdExport' });
    const m = await waitFor(() => lastOf(opened.panel, 'mdExportRender'), 3000, 'the request');
    opened.panel.send({ type: 'mdExported', id: m.id, html: hrefs.map((h) => `<a href="${h}">x</a>`).join('') });
    await waitFor(() => callsOf('info').length, 3000, 'the file');
    return [...fs.readFileSync(path.join(opened.dir, to), 'utf8').matchAll(/<a href="([^"]*)"/g)].map((x) => x[1]);
  };
  assert.deepEqual(await save('a.html'), hrefs);
  const web = hrefs.slice(4, 8);
  assert.deepEqual(await save('../out/deep/a.html'), ['../../docs/b.md', '../../docs/sub/c%20d.md#two', '../../up.md?x=1&amp;y=2', '../../docs/sub/', ...web, '../../docs/b.md', '../../docs/%23x.md']);
  assert.deepEqual(await save('sub/a.html'), ['../b.md', 'c%20d.md#two', '../../up.md?x=1&amp;y=2', './', ...web, '../b.md', '../%23x.md']);
});

test('save as HTML: a link never leads to another computer that the document did not name', async () => {
  const save = async (hrefs, to) => {
    const opened = await openMd('safe/a.md', '# A\n');
    T.reset();
    T.saveDialog.answer = () => vscode.Uri.file(path.join(opened.dir, to));
    fs.mkdirSync(path.dirname(path.join(opened.dir, to)), { recursive: true });
    opened.panel.send({ type: 'mdExport' });
    const m = await waitFor(() => lastOf(opened.panel, 'mdExportRender'), 3000, 'the request');
    const list = hrefs.map((h) => h.replace('DIR', vscode.Uri.file(opened.dir).path));
    opened.panel.send({ type: 'mdExported', id: m.id, html: list.map((h) => `<a href="${h}">x</a>`).join('') });
    await waitFor(() => callsOf('info').length, 3000, 'the file');
    const base = vscode.Uri.file(path.join(opened.dir, to)).toString().replace('%3A', ':');
    const out = [...fs.readFileSync(path.join(opened.dir, to), 'utf8').matchAll(/<a href="([^"]*)"/g)].map((x) => x[1]);
    return out.map((href) => [href, new URL(href, base)]);
  };
  const bad = ['/.//evil.invalid/share/x.html', '/x/..//evil.invalid/share', 'DIR///evil.invalid/share', 'DIR/out///evil.invalid/share', './/evil.invalid/x', 'x/..//..//%5C%5Cevil.invalid/share', '%2e/%2F%2Fevil.invalid/x'];
  for (const to of ['a.html', 'out/a.html', '../other/a.html']) {
    for (const [href, url] of await save(bad, to)) {
      assert.equal(url.host, '', href);
      assert.doesNotMatch(url.pathname, /^\/[/\\]/, `${to}: ${href}`);
    }
  }
});

test('save as HTML: a link from the top of the drive stays as it is when no folder is open', { skip: process.platform !== 'win32' }, async () => {
  const opened = await openMd('top/a.md', '# A\n');
  T.reset();
  T.saveDialog.answer = () => vscode.Uri.file(path.join(opened.dir, 'a.html'));
  opened.panel.send({ type: 'mdExport' });
  const m = await waitFor(() => lastOf(opened.panel, 'mdExportRender'), 3000, 'the request');
  opened.panel.send({ type: 'mdExported', id: m.id, html: '<a href="/docs/b.md#c">x</a>' });
  await waitFor(() => callsOf('info').length, 3000, 'the file');
  assert.match(fs.readFileSync(path.join(opened.dir, 'a.html'), 'utf8'), /<a href="\/docs\/b\.md#c"/);
});

test('save as HTML: a file that was closed, or a page that was loaded again, ends it at once', async () => {
  for (const how of ['closed', 'loaded again']) {
    const opened = await openMd('gone.md', '# A\n');
    T.reset();
    T.saveDialog.answer = () => {
      if (how === 'closed') opened.panel.dispose();
      return vscode.Uri.file(path.join(tmp, 'gone.html'));
    };
    opened.panel.send({ type: 'mdExport' });
    if (how !== 'closed') {
      await waitFor(() => lastOf(opened.panel, 'mdExportRender'), 3000, 'the request');
      opened.panel.send({ type: 'ready' });
    }
    await waitFor(() => callsOf('errorMessage').length, 3000, how);
  }
});
