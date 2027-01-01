// The PowerPoint engine behind the real edit and save path of the host (0.2.5): edit, save, .bak, open again and compare,
// undo of everything, and files that are only viewed.
'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');
const { vscode, T, host, tmp, extensionUri, token, waitFor } = require('./load-host');

const SAMPLE = fs.readFileSync(path.join(__dirname, '..', 'samples', 'sample.pptx'));
const SLIDE = 'ppt/slides/slide1.xml';
let n = 0;

/** Opens `bytes` as VS Code does, with one panel. */
async function open(bytes, name = 'deck.pptx') {
  const file = path.join(tmp, `pptx${++n}`, name);
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, bytes);
  return openUri(vscode.Uri.file(file));
}
async function openUri(uri) {
  const provider = new host.PptxViewerProvider(extensionUri, vscode.Uri.file(path.join(tmp, 'storage')));
  const doc = provider.openCustomDocument(uri, {}, token);
  const edits = [];
  provider.onDidChangeCustomDocument((e) => e.undo && edits.push(e));
  const panel = T.createPanel();
  panel.active = true;
  provider.resolveCustomEditor(doc, panel, token);
  const ask = async (msg, type, match = () => true) => {
    const from = panel.posted.length;
    panel.send(msg);
    return waitFor(() => panel.posted.slice(from).find((m) => m.type === type && match(m)), 15000, `the answer '${type}'`);
  };
  let id = 0;
  const init = await ask({ type: 'ready' }, 'init');
  return {
    uri, doc, edits, init,
    send: (msg) => panel.send(msg),
    start: () => ask({ type: 'startEdit' }, 'editModel'),
    edit: (op) => ask({ type: 'edit', editId: ++id, baseVersion: doc.version, intent: { kind: 'pptxEdit', op } }, 'editResult', (m) => m.editId === id),
    read: (query) => ask({ type: 'engineRead', reqId: ++id, query }, 'engineReadResult', (m) => m.reqId === id),
    save: async () => {
      await provider.saveCustomDocument(doc, token);
      return fs.readFileSync(uri.fsPath);
    },
    close: () => doc.dispose(),
  };
}
const parts = async (bytes) => {
  const zip = await JSZip.loadAsync(bytes);
  return new Map(await Promise.all(Object.values(zip.files).filter((f) => !f.dir).map(async (f) => [f.name, (await f.async('nodebuffer')).toString('base64')])));
};

test('edit, save, open again: only the touched parts of the file differ, the .bak is the old file; undo of all gives the old parts', async () => {
  const a = await open(SAMPLE);
  assert.equal(a.init.editState.editable, true);
  assert.equal((await a.start()).error, undefined);
  for (const op of [
    { kind: 'text', slide: SLIDE, shape: '2', from: [0, 0], to: [0, 10], text: 'My' },
    { kind: 'format', slide: SLIDE, shape: '2', from: [0, 0], to: [0, 2], style: { bold: true, color: 'accent2' } },
    { kind: 'geometry', slide: SLIDE, items: [{ shape: '3', x: 100, y: 300 }] },
    { kind: 'notes', slide: SLIDE, text: 'Other notes' },
  ]) assert.equal((await a.edit(op)).accepted, true, JSON.stringify(op));
  const saved = await a.save();
  assert.deepEqual(fs.readFileSync(`${a.uri.fsPath}.bak`), SAMPLE);
  const [before, after] = [await parts(SAMPLE), await parts(saved)];
  const changed = [...after].filter(([name, data]) => before.get(name) !== data).map(([name]) => name);
  assert.deepEqual([...after.keys()].sort(), [...before.keys()].sort());
  assert.deepEqual(changed.sort(), ['ppt/notesSlides/notesSlide1.xml', SLIDE]);

  const b = await openUri(a.uri);
  assert.equal(b.init.deck.slides[0].title, 'My Sample Presentation');
  await b.start();
  const { paragraphs } = (await b.read({ kind: 'text', slide: SLIDE, shape: '2' })).result;
  assert.deepEqual(paragraphs[0].runs.map((r) => [r.text, r.bold]), [['My', true], [' Sample Presentation', false]]);
  const { shapes } = (await b.read({ kind: 'slide', slide: SLIDE })).result;
  assert.deepEqual([shapes[1].x, shapes[1].y, shapes[1].w], [100, 300, 720]);
  assert.equal((await b.read({ kind: 'notes', slide: SLIDE })).result.text, 'Other notes');
  b.close();

  for (const e of a.edits.reverse()) await e.undo();
  assert.deepEqual(await parts(await a.save()), before);
  a.close();
});

test('copy to another slide, group, cells, text place, crop: saved, open again; undo of all gives the old parts', async () => {
  const S = (i) => `ppt/slides/slide${i}.xml`;
  const a = await open(SAMPLE);
  await a.start();
  assert.deepEqual((await a.read({ kind: 'copy', slide: S(4), shapes: ['20'], clip: 'c1' })).result, { count: 1 });
  for (const op of [
    { kind: 'shapeDelete', slide: S(4), shapes: ['20'] }, // cut: the copy is still there
    { kind: 'shapePaste', slide: SLIDE, clip: 'c1', dx: 0, dy: 0 },
    { kind: 'shapeGroup', slide: S(3), shapes: ['10', '11'] },
    { kind: 'tableMerge', slide: S(5), shape: '10', range: [1, 0, 1, 1] },
    { kind: 'cellStyle', slide: S(5), shape: '10', range: [2, 0, 2, 1], fill: 'FF0000', anchor: 'bottom' },
    { kind: 'textAnchor', slide: S(3), shapes: ['12'], anchor: 'top' },
    { kind: 'pictureCrop', slide: S(4), shape: '21', crop: { l: 0.25 } },
  ]) assert.equal((await a.edit(op)).accepted, true, JSON.stringify(op));
  const refused = await a.edit({ kind: 'shapePaste', slide: SLIDE, clip: 'other', dx: 0, dy: 0 });
  assert.equal(refused.accepted, false);
  await a.save();

  const b = await openUri(a.uri);
  await b.start();
  const shapes = async (i) => (await b.read({ kind: 'slide', slide: S(i) })).result.shapes;
  assert.equal((await shapes(1)).filter((x) => x.kind === 'picture').length, 1);
  assert.deepEqual((await shapes(4)).filter((x) => x.kind === 'picture').map((x) => [x.id, x.crop.l]), [['21', 0.25]]);
  const group = (await shapes(3)).find((x) => x.kind === 'group');
  assert.deepEqual((await shapes(3)).filter((x) => x.parent === group.id).map((x) => x.id), ['10', '11']);
  b.close();

  assert.equal(a.edits.length, 7);
  for (const e of a.edits.reverse()) await e.undo();
  assert.deepEqual(await parts(await a.save()), await parts(SAMPLE));
  a.close();
});

test('the slide show takes Zen Mode and always gives it back', async () => {
  const ran = [];
  const old = vscode.commands.executeCommand;
  vscode.commands.executeCommand = async (id) => void ran.push(id.replace('workbench.action.', ''));
  try {
    const a = await open(SAMPLE);
    const panel = [...a.doc.views][0].session.panel;
    const send = async (on) => {
      panel.send({ type: 'present', on });
      await new Promise((r) => setTimeout(r, 20));
    };
    await send('yes');
    await send(false);
    assert.deepEqual(ran, [], 'nothing to do');
    await send(true);
    await send(true);
    assert.deepEqual(ran.splice(0).filter((x) => x !== 'toggleCenteredLayout'), ['exitZenMode', 'toggleZenMode']);
    await send(false);
    assert.deepEqual(ran.splice(0), ['exitZenMode']);
    await send(true);
    ran.length = 0;
    panel.send({ type: 'present', on: false, keep: true }); // it was on before the show
    await new Promise((r) => setTimeout(r, 20));
    assert.deepEqual(ran.splice(0).filter((x) => x !== 'toggleCenteredLayout'), []);
    await send(true);
    ran.length = 0;
    panel.dispose(); // the tab is closed in the show
    await new Promise((r) => setTimeout(r, 20));
    assert.deepEqual(ran, ['exitZenMode']);
    a.close();
  } finally {
    vscode.commands.executeCommand = old;
  }
});

test('Zen Mode does not stay on: a show that ends at once, and a window that was loaded again during the show', async () => {
  const ran = [];
  const old = vscode.commands.executeCommand;
  vscode.commands.executeCommand = async (id) => {
    await new Promise((r) => setTimeout(r, 10)); // VS Code answers later
    ran.push(id.replace('workbench.action.', ''));
  };
  const wait = () => new Promise((r) => setTimeout(r, 120));
  const values = new Map();
  const memory = { get: (key) => values.get(key), update: async (key, value) => void (value === undefined ? values.delete(key) : values.set(key, value)) };
  try {
    const a = await open(SAMPLE);
    const panel = [...a.doc.views][0].session.panel;
    panel.send({ type: 'present', on: true });
    panel.send({ type: 'present', on: false });
    await wait();
    assert.equal(ran.at(-1), 'exitZenMode', ran.join());
    a.close();

    const provider = () => new host.PptxViewerProvider(extensionUri, vscode.Uri.file(path.join(tmp, 'storage')), memory);
    const show = async (p) => {
      const doc = p.openCustomDocument(a.uri, {}, token);
      const own = T.createPanel();
      p.resolveCustomEditor(doc, own, token);
      await wait();
      return own;
    };
    const first = await show(provider());
    first.send({ type: 'present', on: true });
    await wait();
    ran.length = 0;
    const second = provider(); // the window is loaded again: the old page never says that the show is over
    await show(second);
    assert.deepEqual(ran, ['exitZenMode']);
    await show(second);
    assert.deepEqual(ran, ['exitZenMode'], 'only once');
    assert.equal(values.size, 0);
  } finally {
    vscode.commands.executeCommand = old;
  }
});

test('slides from another file: only a small enough presentation comes from the dialog; its slides go in with one undo step', async () => {
  const old = vscode.window.showOpenDialog;
  let pick;
  vscode.window.showOpenDialog = async () => pick;
  try {
    const a = await open(SAMPLE);
    assert.equal((await a.start()).error, undefined);
    const panel = [...a.doc.views][0].session.panel;
    const choose = async (uri) => {
      pick = uri && [uri];
      const from = panel.posted.length;
      panel.send({ type: 'pickSlides' });
      if (uri) return waitFor(() => panel.posted.slice(from).find((m) => m.type === 'slideSource'), 15000, 'the slides');
      await new Promise((r) => setTimeout(r, 50));
      return panel.posted.slice(from).find((m) => m.type === 'slideSource');
    };
    const file = (name, bytes) => {
      const p = path.join(tmp, name);
      fs.writeFileSync(p, bytes);
      return vscode.Uri.file(p);
    };
    assert.equal(await choose(undefined), undefined, 'nothing chosen, nothing happens');
    assert.ok((await choose(file('bad.pptx', 'no zip'))).error);
    const big = path.join(tmp, 'big.pptx');
    fs.closeSync(fs.openSync(big, 'w'));
    fs.truncateSync(big, 201 * 1024 * 1024);
    assert.match((await choose(vscode.Uri.file(big))).error, /200 MB|too (?:big|large)/i);
    fs.rmSync(big);
    const { name, source } = await choose(file('other.pptx', SAMPLE));
    assert.equal(name, 'other.pptx');
    assert.equal(source.slides.length, 8);
    const done = await a.edit({ kind: 'slideImport', source: source.id, slides: [source.slides[1].id], after: SLIDE, keepLook: true });
    assert.equal(done.error, undefined);
    assert.equal(a.edits.length, 1);
    a.close();
  } finally {
    vscode.window.showOpenDialog = old;
  }
});

test('a slide as a picture: only a real PNG, never over an open file or without a question', async () => {
  const file = await open(SAMPLE);
  const dir = path.dirname(file.uri.fsPath);
  const png = new Uint8Array(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAoAAAAKCAIAAAACUFjqAAAAEklEQVR42mP8z4APMOGVHbHSAEEsAROxCnMTAAAAAElFTkSuQmCC', 'base64'));
  const target = path.join(dir, 'slide.png');
  const asked = () => T.calls.filter((c) => c[0] === 'saveDialog');
  const before = asked().length;
  T.saveDialog.answer = async () => vscode.Uri.file(target);
  for (const wrong of [{ slide: 1 }, { slide: null, data: png }, { slide: 'x', data: png }, { slide: 1, data: new Uint8Array([60, 115, 118, 103]) }, { slide: 1, data: 'iVBOR' }]) file.send({ type: 'saveSlidePicture', ...wrong });
  file.send({ type: 'saveSlidePicture', slide: 3, data: png });
  await waitFor(() => fs.existsSync(target) && fs.statSync(target).size === png.length, 5000, 'the picture');
  assert.equal(asked().length, before + 1);
  assert.match(JSON.stringify(asked().at(-1)), /deck-slide-3\.png/);
  // A name without the ending that is there with it already is not replaced.
  fs.writeFileSync(path.join(dir, 'old.png'), 'old');
  T.saveDialog.answer = async () => vscode.Uri.file(path.join(dir, 'old'));
  file.send({ type: 'saveSlidePicture', slide: 3, data: png });
  await waitFor(() => T.calls.some((c) => /did not save slide 3: old\.png already exists/.test(JSON.stringify(c))), 5000, 'the reason');
  assert.equal(fs.readFileSync(path.join(dir, 'old.png'), 'utf8'), 'old');
  assert.equal(Buffer.compare(fs.readFileSync(file.uri.fsPath), SAMPLE), 0);
  file.close();
});

test('a file with a signature or a macro is only viewed, with the reason', async () => {
  const zip = await JSZip.loadAsync(SAMPLE);
  zip.file('_xmlsignatures/origin.sigs', '');
  zip.file('_xmlsignatures/sig1.xml', '<Signature/>');
  const signed = await zip.generateAsync({ type: 'nodebuffer' });
  const a = await open(signed);
  const model = await a.start();
  assert.match(model.error.reason, /sign/i);
  a.close();
});
