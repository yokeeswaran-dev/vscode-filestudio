// The real PDF engine (src/renderers/pdf-edit.ts) in the edit and save path of the host: messages, undo, save, backup, a refused file.
'use strict';
const { test, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const { vscode, T, host, tmp, extensionUri, token, waitFor } = require('./load-host');
const { openPdfEngine } = require('../.out/pdf-edit.js');
const F = require('../unit/helpers/pdf-files.js');

const api = host.createTestApi();
const open = [];
afterEach(() => {
  for (const doc of open.splice(0)) doc.dispose();
  api.setEngine('pdf', undefined);
});

let n = 0;
async function editing(bytes, { uri, context = {}, connected = false } = {}) {
  T.reset();
  if (!connected) api.setEngine('pdf', openPdfEngine);
  if (!uri) {
    uri = vscode.Uri.file(path.join(tmp, `pdf${++n}`, 'file.pdf'));
    fs.mkdirSync(path.dirname(uri.fsPath), { recursive: true });
    fs.writeFileSync(uri.fsPath, bytes);
  }
  const provider = new host.PdfViewerProvider(extensionUri, vscode.Uri.file(path.join(tmp, 'storage')));
  const steps = [];
  provider.onDidChangeCustomDocument((e) => e.undo && steps.push(e));
  const doc = provider.openCustomDocument(uri, context, token);
  open.push(doc);
  const panel = T.createPanel();
  panel.active = true;
  panel.reveal = () => undefined;
  provider.resolveCustomEditor(doc, panel, token);
  const wait = (match) => waitFor(() => panel.posted.find(match), 5000, 'a message');
  panel.send({ type: 'ready' });
  await wait((m) => m.type === 'init' || m.type === 'error');
  panel.send({ type: 'startEdit' });
  const model = await wait((m) => m.type === 'editModel');
  let id = 0;
  const edit = (op) => {
    panel.send({ type: 'edit', editId: ++id, baseVersion: doc.version, intent: { kind: 'pdfEdit', op } });
    const mine = id;
    return wait((m) => m.type === 'editResult' && m.editId === mine);
  };
  const read = (query) => {
    const reqId = ++id;
    panel.send({ type: 'engineRead', reqId, query });
    return wait((m) => m.type === 'engineReadResult' && m.reqId === reqId);
  };
  return { uri, provider, panel, doc, steps, model, edit, read, disk: () => fs.readFileSync(uri.fsPath) };
}

test('fill in, comment, change pages, save, save again, undo all = the original bytes on disk', async () => {
  const base = F.rich({ layout: 'stream' });
  const file = await editing(base);
  const [page] = file.model.model.pages;
  const field = file.model.model.contents[0].fields[0];
  assert.equal((await file.edit({ kind: 'setField', id: field.id, value: 'Asha' })).accepted, true);
  const text = await file.edit({ kind: 'addText', page: page.id, rect: [50, 50, 200, 70], text: 'hello', color: [1, 0, 0] });
  assert.equal(text.accepted, true, text.reason);
  assert.equal(text.change.contents[0].annots.at(-1).text, 'hello');
  await file.provider.saveCustomDocument(file.doc, token);
  assert.equal(Buffer.compare(file.disk().subarray(0, base.length), base), 0);
  const saved = await openPdfEngine(file.disk(), { fileName: 'x', log() {} });
  assert.equal(saved.model().contents[0].fields[0].value, 'Asha');
  assert.deepEqual(fs.readFileSync(`${file.uri.fsPath}.bak`), base);

  const { result } = await file.read({ kind: 'file' });
  assert.equal(Buffer.compare(Buffer.concat([base, result.tail]), file.disk()), 0, 'the page can show what is saved');
  assert.equal((await file.edit({ kind: 'deletePages', pages: [file.model.model.pages[2].id] })).change.pages.length, 4);
  await file.provider.saveCustomDocument(file.doc, token);
  assert.equal(file.steps.length, 3);
  for (const step of [...file.steps].reverse()) await step.undo();
  await file.provider.saveCustomDocument(file.doc, token);
  assert.equal(Buffer.compare(file.disk(), base), 0);
});

test('a refused op answers with its reason and leaves the file clean; a backup brings the edits back', async () => {
  const base = F.rich();
  const file = await editing(base);
  const no = await file.edit({ kind: 'deletePages', pages: file.model.model.pages.map((p) => p.id) });
  assert.deepEqual([no.accepted, no.code], [false, 'blocked']);
  assert.match(no.reason, /at least one page/);
  assert.equal(file.doc.hasUnsavedChanges, false);
  await file.edit({ kind: 'addNote', page: file.model.model.pages[0].id, at: [50, 700], text: 'kept' });
  const backup = await file.provider.backupCustomDocument(file.doc, { destination: vscode.Uri.file(path.join(tmp, `pdf-backup${n}`)) }, token);
  assert.equal(Buffer.compare(file.disk(), base), 0);
  const again = await editing(null, { uri: file.uri, context: { backupId: backup.id } });
  assert.equal(again.model.model.contents[0].annots.at(-1).text, 'kept');
});

test('a signed file cannot be edited and says why', async () => {
  const base = F.write(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', '<< /Type /Page /Parent 2 0 R >>', '<< /Type /Sig /ByteRange [0 1 2 3] >>']);
  const file = await editing(base);
  assert.equal(file.model.error.code, 'blocked');
  assert.match(file.model.error.reason, /signed/);
});

test('the extension connects this engine itself, and tells the page which bytes the changes stand on', async () => {
  const base = F.rich();
  const file = await editing(base, { connected: true });
  assert.equal(file.model.error, undefined, JSON.stringify(file.model.error));
  assert.deepEqual(file.model.model.file, { size: base.length, id: crypto.createHash('sha256').update(base).digest('hex') });
  assert.equal((await file.edit({ kind: 'rotatePages', pages: [file.model.model.pages[1].id], by: 90 })).change.pages[1].rotate, 90);
  assert.equal(Buffer.compare(Buffer.from((await file.read({ kind: 'base' })).result.data), base), 0);
});

test('save pages as a new PDF: as they are now; not over the open file; messages that are not lists of pages do nothing', async () => {
  const base = F.rich();
  const file = await editing(base, { connected: true });
  const pages = file.model.model.pages.map((p) => p.id);
  await file.edit({ kind: 'addText', page: pages[1], rect: [50, 50, 200, 70], text: 'on page 2', color: [1, 0, 0] });
  const target = path.join(path.dirname(file.uri.fsPath), 'part.pdf');
  T.saveDialog.answer = async () => vscode.Uri.file(target);
  for (const wrong of [undefined, [], [1], ['x'.repeat(17)]]) file.panel.send({ type: 'extractPages', pages: wrong });
  file.panel.send({ type: 'extractPages', pages: [pages[1], pages[3]] });
  await waitFor(() => fs.existsSync(target) && fs.statSync(target).size > 0, 5000, 'the new file');
  const model = (await openPdfEngine(fs.readFileSync(target), { fileName: 'x', log() {} })).model();
  assert.equal(model.pages.length, 2);
  assert.ok(model.contents.some((c) => c.annots.some((a) => a.text === 'on page 2')));
  assert.equal(T.calls.filter((c) => c[0] === 'saveDialog').length, 1);
  T.saveDialog.answer = async () => file.uri;
  file.panel.send({ type: 'extractPages', pages: [pages[0]] });
  await waitFor(() => T.calls.some((c) => /open here/.test(JSON.stringify(c))), 5000, 'the reason');
  assert.equal(Buffer.compare(file.disk(), base), 0);
});

test('save a page as a picture and the text as a file: only a real PNG, never over an open file or without a question', async () => {
  const file = await editing(F.rich(), { connected: true });
  const dir = path.dirname(file.uri.fsPath);
  const png = new Uint8Array(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAoAAAAKCAIAAAACUFjqAAAAEklEQVR42mP8z4APMOGVHbHSAEEsAROxCnMTAAAAAElFTkSuQmCC', 'base64'));
  const picture = path.join(dir, 'page.png');
  T.saveDialog.answer = async () => vscode.Uri.file(picture);
  for (const wrong of [{ format: 'png', page: 2 }, { format: 'png', page: 'x', data: png }, { format: 'png', page: 2, data: new Uint8Array([60, 115, 118, 103]) }, { format: 'png', page: 2, data: 'iVBOR' }, { format: 'txt', text: '' }, { format: 'txt', text: 5 }, { format: 'html', text: 'a' }]) file.panel.send({ type: 'savePdfAs', ...wrong });
  file.panel.send({ type: 'savePdfAs', format: 'png', page: 2, data: png });
  await waitFor(() => fs.existsSync(picture) && fs.statSync(picture).size === png.length, 5000, 'the picture');
  const asked = () => T.calls.filter((c) => c[0] === 'saveDialog');
  assert.equal(asked().length, 1);
  assert.match(JSON.stringify(asked()[0]), /-page-2\.png/);
  // A name without the ending that is there with it already is not replaced.
  fs.writeFileSync(path.join(dir, 'notes.txt'), 'old');
  T.saveDialog.answer = async () => vscode.Uri.file(path.join(dir, 'notes'));
  file.panel.send({ type: 'savePdfAs', format: 'txt', text: 'new' });
  await waitFor(() => T.calls.some((c) => /already exists/.test(JSON.stringify(c))), 5000, 'the reason');
  assert.equal(fs.readFileSync(path.join(dir, 'notes.txt'), 'utf8'), 'old');
  T.saveDialog.answer = async () => vscode.Uri.file(path.join(dir, 'text.txt'));
  file.panel.send({ type: 'savePdfAs', format: 'txt', text: 'été தமிழ்\nline 2\n' });
  await waitFor(() => fs.existsSync(path.join(dir, 'text.txt')) && fs.statSync(path.join(dir, 'text.txt')).size > 0, 5000, 'the text');
  assert.equal(fs.readFileSync(path.join(dir, 'text.txt'), 'utf8'), 'été தமிழ்\nline 2\n');
});

test('split: every part is a new file of the same version; nothing is replaced; wrong messages do nothing', async () => {
  const base = F.rich();
  const file = await editing(base, { connected: true });
  const pages = file.model.model.pages.map((p) => p.id);
  await file.edit({ kind: 'addText', page: pages[1], rect: [50, 50, 200, 70], text: 'on page 2', color: [1, 0, 0] });
  const folder = path.join(path.dirname(file.uri.fsPath), 'out');
  fs.mkdirSync(folder);
  let asked = 0;
  const old = vscode.window.showOpenDialog;
  vscode.window.showOpenDialog = async (options) => {
    asked++;
    assert.equal(options.canSelectFolders, true);
    return [vscode.Uri.file(folder)];
  };
  try {
    for (const parts of [undefined, [], [{}], [{ pages: [] }], [{ pages: [1] }], [{ pages, title: 5 }], [null], Array(501).fill({ pages })]) file.panel.send({ type: 'splitPages', parts });
    const parts = [{ pages: pages.slice(0, 2), title: '..\\..\\a/b: "c"?  \u202e.' }, { pages: pages.slice(2) }];
    file.panel.send({ type: 'splitPages', parts });
    await waitFor(() => T.calls.some((c) => /Saved 2 files/.test(JSON.stringify(c))), 5000, 'the message');
    assert.equal(asked, 1);
    assert.deepEqual(fs.readdirSync(folder).sort(), ['file-01 .. .. a b c.pdf', 'file-02.pdf']);
    const model = async (name) => (await openPdfEngine(fs.readFileSync(path.join(folder, name)), { fileName: 'x', log() {} })).model();
    assert.equal((await model('file-02.pdf')).pages.length, 3);
    assert.ok((await model('file-01 .. .. a b c.pdf')).contents.some((c) => c.annots.some((a) => a.text === 'on page 2')));
    // The second name is taken: nothing is written.
    fs.rmSync(path.join(folder, 'file-01 .. .. a b c.pdf'));
    const was = fs.readFileSync(path.join(folder, 'file-02.pdf'));
    file.panel.send({ type: 'splitPages', parts });
    await waitFor(() => T.calls.some((c) => /file-02\.pdf is in this folder already/.test(JSON.stringify(c))), 5000, 'the reason');
    assert.deepEqual(fs.readdirSync(folder), ['file-02.pdf']);
    assert.equal(Buffer.compare(fs.readFileSync(path.join(folder, 'file-02.pdf')), was), 0);
    assert.equal(Buffer.compare(file.disk(), base), 0);
  } finally {
    vscode.window.showOpenDialog = old;
  }
});

test('bookmarks, answers, merged files, crop and new fields: saved, undone', async () => {
  const base = F.rich();
  const file = await editing(base);
  const pages = file.model.model.pages.map((p) => p.id);
  const note = file.model.model.contents[1].annots.find((a) => a.type === 'note');
  const ops = [
    { kind: 'addBookmark', title: 'Here', page: pages[2], at: [0, 200], parent: null, before: null },
    { kind: 'addReply', id: note.id, text: 'Yes', author: 'Boss' },
    { kind: 'insertFiles', files: [{ type: 'pdf', name: 'plain.pdf', data: new Uint8Array(F.plain()) }], before: null, size: null, margin: 0, bookmarks: true },
    { kind: 'cropPages', pages: [pages[0]], margins: [10, 10, 10, 10] },
    { kind: 'addField', page: pages[0], type: 'combo', rect: [300, 100, 400, 120], name: 'new', options: ['a', 'b'] },
  ];
  for (const op of ops) {
    const answer = await file.edit(op);
    assert.equal(answer.accepted, true, answer.reason);
  }
  const bad = await file.edit({ kind: 'insertFiles', files: [{ type: 'pdf', name: 'bad.pdf', data: new Uint8Array(30) }], before: null, size: null, margin: 0, bookmarks: true });
  assert.equal(bad.accepted, false);
  assert.match(bad.reason, /bad\.pdf/);
  await file.provider.saveCustomDocument(file.doc, token);
  const model = (await openPdfEngine(file.disk(), { fileName: 'x', log() {} })).model();
  assert.deepEqual(model.bookmarks.map((b) => b.title), ['First part', 'Last part', 'Here', 'plain']);
  assert.equal(model.pages.length, 6);
  assert.ok(model.pages[0].cropped);
  assert.ok(model.contents[0].fields.some((f) => f.name === 'new' && f.own));
  assert.ok(model.contents[1].annots.some((a) => a.replyTo === note.id));
  for (const step of [...file.steps].reverse()) await step.undo();
  await file.provider.saveCustomDocument(file.doc, token);
  assert.equal(Buffer.compare(file.disk(), base), 0);
});

test('shapes, a stamp, a link, new pages, numbers and a watermark: saved, in a backup, undone; an address that is not allowed is refused', async () => {
  const base = F.rich();
  const file = await editing(base, { connected: true });
  const [one, two] = file.model.model.pages.map((p) => p.id);
  const ops = [
    { kind: 'addShape', page: one, shape: 'arrow', points: [300, 100, 400, 200], color: [1, 0, 0], width: 2 },
    { kind: 'addStamp', page: one, at: [300, 400], text: 'Approved', color: [0, 0.5, 0] },
    { kind: 'addLink', page: one, rect: [300, 300, 400, 320], href: 'https://example.com/' },
    { kind: 'addPage', like: one, before: two },
    { kind: 'duplicatePages', pages: [one] },
    { kind: 'addNumbers', pages: [one, two], format: 'Page 1 of 9', start: 1, place: 'bottom-center', size: 10, color: [0, 0, 0] },
    { kind: 'addWatermark', pages: [one], text: 'DRAFT', color: [0.5, 0.5, 0.5], opacity: 0.2, diagonal: true, scale: 0.8 },
  ];
  for (const op of ops) {
    const answer = await file.edit(op);
    assert.equal(answer.accepted, true, `${op.kind}: ${answer.reason}`);
  }
  for (const href of ['javascript:alert(1)', 'file:///c:/x', 'command:workbench.action.quit', 'vscode://x/y']) assert.equal((await file.edit({ kind: 'addLink', page: one, rect: [1, 1, 50, 50], href })).accepted, false, href);
  assert.equal(file.steps.length, ops.length);
  const backup = await file.provider.backupCustomDocument(file.doc, { destination: vscode.Uri.file(path.join(tmp, `pdf-backup${n}`)) }, token);
  await file.provider.saveCustomDocument(file.doc, token);
  assert.equal(Buffer.compare(file.disk().subarray(0, base.length), base), 0);
  const saved = (await openPdfEngine(file.disk(), { fileName: 'x', log() {} })).model();
  assert.equal(saved.pages.length, 7);
  assert.deepEqual([saved.pages[0].numbers, saved.pages[0].watermark], ['Page 1 of 2', 'DRAFT']);
  assert.deepEqual(saved.contents.find((c) => c.id === saved.pages[0].id).annots.filter((a) => a.own).map((a) => a.type), ['arrow', 'stamp', 'link']);
  for (const step of [...file.steps].reverse()) await step.undo();
  await file.provider.saveCustomDocument(file.doc, token);
  assert.equal(Buffer.compare(file.disk(), base), 0);
  const again = await editing(null, { uri: file.uri, context: { backupId: backup.id }, connected: true });
  assert.equal(again.model.model.pages.length, 7);
});
