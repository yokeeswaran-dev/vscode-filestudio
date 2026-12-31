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
