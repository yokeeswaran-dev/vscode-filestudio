// Word editing through the real host path with the real engine: open, edit, undo, save, read again, view-only files.
'use strict';
const { test, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');
const { vscode, T, host, tmp, extensionUri, token, waitFor } = require('./load-host');
const { makeDocx, p, t, cell, table } = require('../docx-fixtures');

const open = [];
afterEach(() => {
  for (const doc of open.splice(0)) doc.dispose();
  T.reset();
});

let n = 0;
async function openFile(bytes) {
  const file = path.join(tmp, `docx-edit-${++n}`, 'letter.docx');
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, bytes);
  const provider = new host.DocxViewerProvider(extensionUri, vscode.Uri.file(path.join(tmp, 'storage')));
  const edits = [];
  provider.onDidChangeCustomDocument((e) => e.undo && edits.push(e));
  const doc = provider.openCustomDocument(vscode.Uri.file(file), {}, token);
  open.push(doc);
  const panel = T.createPanel();
  panel.active = true;
  provider.resolveCustomEditor(doc, panel, token);
  panel.send({ type: 'ready' });
  const next = (type, from = 0) => waitFor(() => panel.posted.slice(from).find((m) => m.type === type), 10000, `a '${type}' message`);
  const init = await next('init');
  const start = async () => {
    const from = panel.posted.length;
    panel.send({ type: 'startEdit' });
    return next('editModel', from);
  };
  let id = 0;
  const edit = async (op) => {
    const editId = ++id;
    panel.send({ type: 'edit', editId, baseVersion: doc.version, intent: { kind: 'docxEdit', op } });
    return waitFor(() => panel.posted.find((m) => m.type === 'editResult' && m.editId === editId), 10000, 'the answer');
  };
  return { file, provider, doc, panel, edits, init, start, edit };
}
const body = async (file) => (await JSZip.loadAsync(fs.readFileSync(file))).file('word/document.xml').async('string');

test('type, format, undo, redo, save and open again: the file holds the edit, the .bak the old bytes', async () => {
  const bytes = Buffer.from(await makeDocx({ body: p(t('Hello world')) + p(t('Second')) }));
  const f = await openFile(bytes);
  assert.equal(f.init.editState.editable, true);
  const { model, error } = await f.start();
  assert.equal(error, undefined);
  const id = Number(/data-b="(\d+)"/.exec(model.parts[0].blocks[0].html)[1]);
  assert.equal((await f.edit({ kind: 'text', from: { p: id, o: 5 }, to: { p: id, o: 5 }, text: ' big தமிழ் 🎉' })).accepted, true);
  assert.equal((await f.edit({ kind: 'format', from: { p: id, o: 0 }, to: { p: id, o: 5 }, set: { bold: true } })).accepted, true);
  assert.equal(f.edits.length, 2);
  await f.edits[1].undo();
  await f.edits[0].undo();
  await f.edits[0].redo();
  await f.edits[1].redo();
  assert.deepEqual(fs.readFileSync(f.file), bytes, 'nothing is written before the save');
  await f.provider.saveCustomDocument(f.doc, token);
  assert.match(await body(f.file), /<w:b\/>[^]*Hello<\/w:t>[^]* big தமிழ் 🎉 world/);
  assert.deepEqual(fs.readFileSync(`${f.file}.bak`), bytes);
  const again = await openFile(fs.readFileSync(f.file));
  assert.match(again.init.html, /<strong>Hello<\/strong> big தமிழ் 🎉 world/);
});

test('cells, format painter, case and comments: one undo step each, saved and read again; undo of all gives the old file', async () => {
  const bytes = Buffer.from(await makeDocx({ body: table([cell(p(t('One'))) + cell(p(t('Two')))], 2) + p(t('Model', '<w:b/>')) + p(t('plain text')) }));
  const f = await openFile(bytes);
  const { model } = await f.start();
  assert.equal(typeof model.author, 'string');
  const [one, two, bold, plain] = [...model.parts[0].blocks.map((b) => b.html).join('').matchAll(/<p[^>]*data-b="(\d+)"/g)].map((m) => Number(m[1]));
  const all = (a, b, n) => ({ from: { p: a, o: 0 }, to: { p: b, o: n } });
  f.panel.send({ type: 'engineRead', reqId: 5, query: { kind: 'formatCopy', ...all(bold, bold, 4) } });
  const { result: brush } = await waitFor(() => f.panel.posted.find((m) => m.type === 'engineReadResult' && m.reqId === 5), 10000, 'the number of the format');
  const ops = [
    { kind: 'cellShade', ...all(one, two, 3), fill: 'FFF2CC' },
    { kind: 'cellBorders', ...all(one, two, 3), sides: 'outside', line: { size: 1.5, color: null } },
    { kind: 'cellMerge', ...all(one, two, 3) },
    { kind: 'cellSplit', from: { p: one, o: 0 }, to: { p: one, o: 0 }, rows: 2, cols: 1 },
    { kind: 'formatPaste', brush, ...all(plain, plain, 5) },
    { kind: 'case', ...all(plain, plain, 5), mode: 'upper' },
    { kind: 'commentAdd', ...all(plain, plain, 5), text: 'Look', author: 'Kim' },
    { kind: 'commentSet', id: '8', text: 'Look here' },
  ];
  for (const op of ops) assert.deepEqual((await f.edit(op)).reason, undefined, op.kind);
  assert.equal(f.edits.length, ops.length);
  await f.provider.saveCustomDocument(f.doc, token);
  const again = await openFile(fs.readFileSync(f.file));
  const { model: now } = await again.start();
  const html = now.parts[0].blocks.map((b) => b.html).join('');
  assert.match(html, /<strong>PLAIN<\/strong>/);
  assert.match(html, /background-color:#FFF2CC/);
  assert.deepEqual(now.comments.map((c) => [c.author, c.text]), [['Ann', 'Please check'], ['Kim', 'Look here']]);
  for (const e of [...f.edits].reverse()) await e.undo();
  await f.provider.saveCustomDocument(f.doc, token);
  assert.deepEqual(fs.readFileSync(f.file), bytes);
});

test('a refused op changes nothing; a file that cannot be edited stays a view with its reason', async () => {
  const f = await openFile(await makeDocx({ body: p(t('Hello')) }));
  await f.start();
  assert.equal((await f.edit({ kind: 'text', from: { p: 99999, o: 0 }, to: { p: 99999, o: 0 }, text: 'x' })).accepted, false);
  assert.equal(f.edits.length, 0);
  const strict = await openFile(Buffer.from(await makeDocx({ settings: '<w:documentProtection w:edit="readOnly" w:enforcement="1"/>' })));
  const { error } = await strict.start();
  assert.match(error.reason, /protected/i);
  assert.match(strict.init.html, /First heading/);
});

test('a page that asks for the text again: what it sent before the answer came is stale', async () => {
  const f = await openFile(await makeDocx({ body: p(t('Hello')) }));
  const first = await f.start();
  const id = Number(/data-b="(\d+)"/.exec(first.model.parts[0].blocks[0].html)[1]);
  const from = f.panel.posted.length;
  const old = f.doc.version;
  f.panel.send({ type: 'startEdit' });
  f.panel.send({ type: 'edit', editId: 900, baseVersion: old, intent: { kind: 'docxEdit', op: { kind: 'text', from: { p: id, o: 0 }, to: { p: id, o: 0 }, text: 'x' } } });
  const answer = await waitFor(() => f.panel.posted.find((m) => m.type === 'editResult' && m.editId === 900), 10000, 'the answer');
  assert.deepEqual([answer.accepted, answer.code], [false, 'stale']);
  assert.equal(f.panel.posted.slice(from).filter((m) => m.type === 'editModel').length, 1);
  assert.equal(f.edits.length, 0);
  assert.equal((await f.edit({ kind: 'text', from: { p: id, o: 5 }, to: { p: id, o: 5 }, text: '!' })).accepted, true);
});
