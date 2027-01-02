// The edit engine of PDF files (src/renderers/pdf-edit.ts). Every result is opened again with pdf.js, which shares no code with it.
'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const zlib = require('node:zlib');
const { openPdfEngine } = require('../.out/pdf-edit.js');
const { pdfPlainText } = require('../.out/pdf.js');
const F = require('./helpers/pdf-files.js');

const RUN = { purpose: 'save', onYield() {} };
const LAYOUTS = { table: {}, stream: { layout: 'stream' }, 'CRLF, bytes before and after': { eol: '\r\n', before: 'junk\r\n', after: '\r\n' } };
const open = (bytes) => openPdfEngine(new Uint8Array(bytes), { fileName: 'a.pdf', log() {} });
const run = (engine, op) => engine.apply(engine.parse(op));
const red = [1, 0, 0];

/** Builds, lets the engine check it, checks the old bytes, and returns the new file. */
async function save(engine, base) {
  const snapshot = engine.snapshot();
  const { bytes, incremental } = await snapshot.build(RUN);
  assert.equal(incremental, true);
  assert.equal(Buffer.compare(Buffer.from(bytes.subarray(0, base.length)), Buffer.from(base)), 0, 'the old bytes are the start of the new file');
  await snapshot.verify(bytes, RUN);
  return bytes;
}

/** What pdf.js finds in a file. */
async function seen(bytes, fn) {
  const lib = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const task = lib.getDocument({ data: new Uint8Array(bytes), verbosity: 0, useSystemFonts: false, stopAtErrors: true });
  const doc = await task.promise;
  try {
    return await fn(doc, lib);
  } finally {
    await task.destroy();
  }
}
const annots = (bytes, page = 1) => seen(bytes, async (doc) => (await doc.getPage(page)).getAnnotations());
const pageTexts = (bytes) =>
  seen(bytes, async (doc) => {
    const out = [];
    for (let i = 1; i <= doc.numPages; i++) out.push((await (await doc.getPage(i)).getTextContent()).items[0]?.str);
    return out;
  });
/** The drawing commands of a page with its annotations: fails when an appearance cannot be read. */
const drawn = (bytes, page = 1) => seen(bytes, async (doc, lib) => (await (await doc.getPage(page)).getOperatorList({ annotationMode: lib.AnnotationMode.ENABLE })).fnArray.length);

function png(width, height, kind = 6) {
  const crc = (b) => { const o = Buffer.alloc(4); o.writeUInt32BE(zlib.crc32(b)); return o; };
  const chunk = (type, body) => { const t = Buffer.concat([Buffer.from(type), body]); const l = Buffer.alloc(4); l.writeUInt32BE(body.length); return Buffer.concat([l, t, crc(t)]); };
  const n = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 }[kind];
  const raw = Buffer.alloc((width * n + 1) * height);
  for (let y = 0; y < height; y++) {
    raw[y * (width * n + 1)] = y % 5; // every line filter
    for (let x = 0; x < width * n; x++) raw[y * (width * n + 1) + 1 + x] = (x * 7 + y * 13) & (kind === 3 ? 1 : 255);
  }
  const head = Buffer.alloc(13);
  head.writeUInt32BE(width, 0);
  head.writeUInt32BE(height, 4);
  head.set([8, kind, 0, 0, 0], 8);
  return new Uint8Array(Buffer.concat([Buffer.from('\x89PNG\r\n\x1a\n', 'latin1'), chunk('IHDR', head), ...(kind === 3 ? [chunk('PLTE', Buffer.from([255, 0, 0, 0, 0, 255]))] : []), chunk('IDAT', zlib.deflateSync(raw)), chunk('IEND', Buffer.alloc(0))]));
}

for (const [title, layout] of Object.entries(LAYOUTS)) {
  test(`${title}: nothing edited = the very same bytes; the model shows pages, comments and fields`, async () => {
    const base = F.rich(layout);
    const engine = await open(base);
    const built = await engine.snapshot().build(RUN);
    assert.equal(Buffer.compare(Buffer.from(built.bytes), base), 0);
    const model = structuredClone(engine.model());
    assert.deepEqual(model.pages.map((p) => [p.label, p.rotate, p.box.slice(2)]), [['i', 0, [612, 792]], ['ii', 0, [612, 792]], ['1', 0, [400, 300]], ['2', 90, [612, 792]], ['3', 90, [612, 792]]]);
    const [one, two] = model.contents;
    assert.deepEqual(one.fields.map((f) => [f.name, f.type, f.value]), [
      ['name', 'text', 'old name'], ['address', 'text', ''], ['agree', 'check', ''], ['choice', 'radio', 'a'], ['country', 'combo', 'in'], ['langs', 'list', ''], ['locked', 'text', 'read only'],
    ]);
    assert.equal(one.fields[0].maxLength, 40);
    assert.match(one.fields[6].locked, /read-only/);
    assert.deepEqual(one.fields[3].boxes.map((b) => b.state), ['a', 'b']);
    assert.deepEqual(two.annots.map((a) => [a.type, a.text, a.own]), [['note', 'An old note', false], ['highlight', '', false]]);
  });

  test(`${title}: every kind of edit is in the file for pdf.js, and undoing all gives the same bytes`, async () => {
    const base = F.rich(layout);
    const engine = await open(base);
    const model = engine.model();
    const [p1, p2] = model.pages.map((p) => p.id);
    const field = (n) => model.contents[0].fields.find((f) => f.name === n);
    const steps = [];
    const act = (op) => { const step = run(engine, op); assert.ok(step, op.kind); steps.push(step); return step; };
    act({ kind: 'setField', id: field('name').id, value: 'New (name) \\ é€' });
    act({ kind: 'setField', id: field('address').id, value: 'Line 1\nLine 2 that is long enough to need a second line in this box' });
    act({ kind: 'setField', id: field('agree').id, value: true });
    act({ kind: 'setField', id: field('choice').boxes[1].id, value: true });
    act({ kind: 'setField', id: field('country').id, value: 'fr' });
    act({ kind: 'setField', id: field('langs').id, value: ['Tamil', 'Hindi'] });
    const quads = [72, 736, 200, 736, 72, 716, 200, 716];
    act({ kind: 'addMarkup', page: p1, style: 'highlight', quads, color: [1, 1, 0], opacity: 0.6, text: 'why?' });
    act({ kind: 'addMarkup', page: p1, style: 'underline', quads, color: red });
    act({ kind: 'addMarkup', page: p1, style: 'strikeout', quads, color: red });
    act({ kind: 'addText', page: p2, rect: [100, 300, 300, 320], text: 'Typed text\nsecond (line)', color: [0, 0, 1], size: 14, bold: true, align: 'center', date: 1767225600000, author: 'தமிழ்' });
    act({ kind: 'addInk', page: p2, paths: [[10, 10, 20, 30, 40, 10], [50, 50]], color: red, width: 3 });
    act({ kind: 'addImage', page: p2, rect: [300, 300, 400, 380], data: png(6, 5), text: 'a picture' });
    act({ kind: 'addNote', page: p2, at: [50, 700], text: 'A note: தமிழ்' });
    const bytes = await save(engine, base);

    const one = await annots(bytes, 1);
    const by = (n) => one.filter((a) => a.fieldName === n);
    assert.equal(by('name')[0].fieldValue, 'New (name) \\ é€');
    assert.equal(by('agree')[0].fieldValue, 'Yes');
    assert.deepEqual(by('choice').map((a) => a.fieldValue), ['b', 'b']);
    assert.deepEqual(by('country')[0].fieldValue, ['fr']);
    assert.deepEqual(by('langs')[0].fieldValue, ['Tamil', 'Hindi']);
    const marks = one.filter((a) => a.quadPoints && a.subtype !== 'Link');
    assert.deepEqual(marks.map((a) => a.subtype), ['Highlight', 'Underline', 'StrikeOut']);
    assert.equal(marks[0].contentsObj.str, 'why?');
    const two = (await annots(bytes, 2)).filter((a) => a.subtype !== 'Popup');
    assert.deepEqual(two.map((a) => a.subtype), ['Link', 'Link', 'Text', 'Highlight', 'FreeText', 'Ink', 'Stamp', 'Text']);
    assert.deepEqual(two[4].textContent, ['Typed text', 'second (line)']);
    assert.equal(two[4].titleObj.str, 'தமிழ்');
    assert.equal(two[4].modificationDate, 'D:20260101000000Z');
    assert.equal(two[7].contentsObj.str, 'A note: தமிழ்');
    assert.ok((await drawn(bytes, 1)) > 20);
    assert.ok((await drawn(bytes, 2)) > 20);
    // What nobody edited is still there.
    await seen(bytes, async (doc) => {
      assert.equal((await doc.getOutline()).length, 2);
      assert.deepEqual(await doc.getPageLabels(), ['i', 'ii', '1', '2', '3']);
      assert.ok(await doc.getDestination('last'));
    });

    // The change of a step is what the model says for its pages.
    const now = engine.model();
    assert.deepEqual(steps.at(-1).change.contents, now.contents.filter((c) => c.id === p2));
    assert.equal(engine.model().contents[1].annots.at(-1).own, true);
    for (const step of [...steps].reverse()) engine.undo(step);
    assert.deepEqual(engine.model(), model);
    assert.equal(Buffer.compare(Buffer.from((await engine.snapshot().build(RUN)).bytes), base), 0);
    for (const step of steps) engine.redo(step);
    assert.deepEqual(engine.model(), now);
    assert.equal(Buffer.compare(Buffer.from((await engine.snapshot().build(RUN)).bytes), Buffer.from(bytes)), 0, 'the same edits give the same bytes');
  });
}

test('the file saved by FileStudio can be edited again: everything it added can be changed, moved and deleted', async () => {
  for (const layout of Object.values(LAYOUTS)) {
    const base = F.rich(layout);
    const first = await open(base);
    const page = first.model().pages[3].id; // turned by 90 degrees
    run(first, { kind: 'addText', page, rect: [100, 100, 130, 300], text: 'old text', color: [0, 0, 0], rotate: 90, font: 'serif', italic: true });
    run(first, { kind: 'addInk', page, paths: [[200, 200, 220, 240, 260, 200]], color: red, width: 2 });
    run(first, { kind: 'addImage', page, rect: [300, 300, 400, 380], data: png(4, 4, 2), rotate: 90 });
    run(first, { kind: 'addNote', page, at: [50, 700], text: 'note' });
    run(first, { kind: 'addMarkup', page, style: 'underline', quads: [10, 30, 90, 30, 10, 10, 90, 10], color: red });
    const saved = await save(first, base);

    const engine = await open(saved);
    const list = () => engine.model().contents.find((c) => c.id === page)?.annots ?? [];
    assert.deepEqual(list(), first.model().contents.find((c) => c.id === page).annots, 'the same comments after reopening');
    const [text, ink, image, note, mark] = list();
    assert.deepEqual([text.font, text.italic, text.bold, text.rotate, text.own], ['serif', true, false, 90, true]);
    run(engine, { kind: 'changeAnnot', id: text.id, text: 'new text', size: 20, color: red });
    run(engine, { kind: 'changeAnnot', id: ink.id, width: 5, rect: [100, 100, 200, 200] });
    run(engine, { kind: 'changeAnnot', id: image.id, rect: [300, 300, 350, 340] });
    run(engine, { kind: 'moveAnnots', ids: [note.id, image.id], dx: 5, dy: -7 });
    run(engine, { kind: 'changeAnnot', id: mark.id, color: [0, 0, 1], text: 'a comment' });
    const after = list();
    assert.deepEqual([after[0].text, after[0].size, after[0].color], ['new text', 20, red]);
    assert.deepEqual(after[1].rect.map(Math.round), [100, 100, 200, 200]);
    assert.deepEqual(after[2].rect, [305, 293, 355, 333]);
    assert.deepEqual(after[3].rect, [55, 673, 75, 693]);
    assert.deepEqual([after[4].text, after[4].color, after[4].quads], ['a comment', [0, 0, 1], mark.quads]);
    const again = await save(engine, saved);
    assert.deepEqual((await annots(again, 4)).map((a) => a.subtype), ['FreeText', 'Ink', 'Stamp', 'Text', 'Underline']);
    assert.ok(await drawn(again, 4));
    assert.throws(() => run(engine, { kind: 'moveAnnots', ids: [mark.id], dx: 1, dy: 1 }), /stays with its text/);
    run(engine, { kind: 'deleteAnnots', ids: after.map((a) => a.id) });
    assert.deepEqual(list(), []);
    assert.deepEqual(await annots(await save(engine, saved), 4), []);
  }
});

test('comments of other programs: deleted with their window, text changed, their look is not drawn again', async () => {
  const base = F.rich();
  const engine = await open(base);
  const [note, mark] = engine.model().contents[1].annots;
  assert.deepEqual(note.can, ['move', 'text', 'delete']);
  run(engine, { kind: 'changeAnnot', id: note.id, text: 'changed' });
  assert.throws(() => run(engine, { kind: 'changeAnnot', id: note.id, color: red }), { name: 'EngineRefusal', code: 'blocked' });
  assert.equal(engine.model().contents[1].annots[0].text, 'changed');
  run(engine, { kind: 'deleteAnnots', ids: [note.id] });
  assert.deepEqual((await annots(await save(engine, base), 2)).map((a) => a.subtype), ['Link', 'Link', 'Highlight']);
  run(engine, { kind: 'changeAnnot', id: mark.id, color: [0, 1, 0] });
  await save(engine, base);
});

test('pages: turn, delete, move; every page keeps its size, turn, name and text', async () => {
  for (const layout of Object.values(LAYOUTS)) {
    const base = F.rich({ ...layout, pages: 7 });
    const engine = await open(base);
    const start = engine.model().pages;
    const ids = start.map((p) => p.id);
    const steps = [];
    const act = (op) => steps.push(run(engine, op));
    act({ kind: 'movePages', pages: [ids[5], ids[0]], before: ids[3] });
    assert.deepEqual(steps[0].change.pages.map((p) => p.id), [1, 2, 0, 5, 3, 4, 6].map((i) => ids[i]));
    for (const p of engine.model().pages) assert.deepEqual(p, start.find((q) => q.id === p.id), 'a moved page is the same page');
    assert.deepEqual(await pageTexts(await save(engine, base)), [2, 3, 1, 6, 4, 5, 7].map((n) => `Page ${n} needle`));
    act({ kind: 'deletePages', pages: [ids[4], ids[5], ids[6], ids[3]] });
    act({ kind: 'rotatePages', pages: [ids[0], ids[2]], by: 270 });
    const bytes = await save(engine, base);
    await seen(bytes, async (doc) => {
      assert.equal(doc.numPages, 3);
      assert.deepEqual(await doc.getPageLabels(), ['ii', '1', 'i']);
      assert.deepEqual([(await doc.getPage(1)).rotate, (await doc.getPage(2)).rotate, (await doc.getPage(3)).rotate], [0, 270, 270]);
      assert.deepEqual((await doc.getPage(2)).view, [0, 0, 400, 300]);
      assert.equal((await doc.getOutline()).length, 2);
    });
    assert.throws(() => run(engine, { kind: 'deletePages', pages: [ids[0], ids[1], ids[2]] }), /at least one page/);
    assert.equal(run(engine, { kind: 'movePages', pages: [ids[1]], before: ids[2] }), null);
    for (const step of steps.reverse()) engine.undo(step);
    assert.equal(Buffer.compare(Buffer.from((await engine.snapshot().build(RUN)).bytes), base), 0);
  }
});

test('pages of another PDF: with their form, links, look; a doubled field name gets a number', async () => {
  for (const layout of Object.values(LAYOUTS)) {
    const base = F.rich(layout);
    const engine = await open(base);
    const other = F.rich({ layout: 'stream', pages: 4 });
    const before = engine.model().pages[1].id;
    const step = run(engine, { kind: 'insertPages', data: new Uint8Array(other), take: [0, 1, 3], before });
    assert.equal(step.change.pages.length, 8);
    const bytes = await save(engine, base);
    assert.deepEqual(await pageTexts(bytes), [1, 1, 2, 4, 2, 3, 4, 5].map((n) => `Page ${n} needle`));
    await seen(bytes, async (doc) => {
      assert.deepEqual((await Promise.all([1, 2, 3, 4, 5].map((i) => doc.getPage(i)))).map((p) => p.rotate), [0, 0, 0, 90, 0]);
      const fields = await doc.getFieldObjects();
      for (const n of ['name', 'name_2', 'choice_2', 'langs_2']) assert.ok(fields.has ? fields.has(n) : fields[n], n);
      const copy = await (await doc.getPage(3)).getAnnotations();
      assert.deepEqual(copy.map((a) => a.subtype).sort(), ['Highlight', 'Link', 'Link', 'Popup', 'Text']);
      const link = copy.find((a) => a.subtype === 'Link' && a.dest);
      assert.equal(await doc.getPageIndex(link.dest[0]), 2, 'the link goes to the copied page');
    });
    // The copied form works.
    const page = engine.model().contents.find((c) => c.id === step.change.pages[1].id);
    run(engine, { kind: 'setField', id: page.fields.find((f) => f.name === 'name_2').id, value: 'second' });
    assert.equal((await annots(await save(engine, base), 2)).find((a) => a.fieldName === 'name_2').fieldValue, 'second');
    assert.equal((await annots(await save(engine, base), 1)).find((a) => a.fieldName === 'name').fieldValue, 'old name');
  }
});

test('a new file with some pages: only their content is in it', async () => {
  const base = F.rich();
  const engine = await open(base);
  const ids = engine.model().pages.map((p) => p.id);
  run(engine, { kind: 'addNote', page: ids[1], at: [50, 700], text: 'keep this' });
  const { data } = engine.read({ kind: 'extract', pages: [ids[3], ids[1]] });
  assert.deepEqual(await pageTexts(data), ['Page 2 needle', 'Page 4 needle']);
  assert.ok(!Buffer.from(data).includes('Page 1 needle') && !Buffer.from(data).includes('old name'));
  const again = await open(data);
  assert.deepEqual(again.model().pages.map((p) => p.rotate), [0, 90]);
  assert.equal(again.model().contents[0].annots.at(-1).text, 'keep this');
  const form = engine.read({ kind: 'extract', pages: [ids[0]] }).data;
  assert.deepEqual((await open(form)).model().contents[0].fields.map((f) => f.name), engine.model().contents[0].fields.map((f) => f.name));
  assert.equal((await annots(form)).find((a) => a.fieldName === 'name').fieldValue, 'old name');
});

test('the tail for the page: old bytes + tail = the file that would be saved', async () => {
  const base = F.rich({ layout: 'stream' });
  const engine = await open(base);
  assert.equal(engine.read({ kind: 'file' }).tail.length, 0);
  run(engine, { kind: 'rotatePages', pages: [engine.model().pages[0].id], by: 90 });
  const { base: at, tail } = engine.read({ kind: 'file' });
  assert.equal(at, base.length);
  assert.equal(Buffer.compare(Buffer.concat([base, tail]), Buffer.from((await engine.snapshot().build(RUN)).bytes)), 0);
});

test('text outside Windows-1252 needs a picture of it; the text itself is kept', async () => {
  assert.equal(pdfPlainText('Grüße – 5 €'), true);
  assert.equal(pdfPlainText('தமிழ்'), false);
  const base = F.rich();
  const engine = await open(base);
  const page = engine.model().pages[1].id;
  const op = { kind: 'addText', page, rect: [100, 300, 200, 320], text: 'தமிழ்', color: red };
  assert.throws(() => run(engine, op), { code: 'invalid' });
  const field = engine.model().contents[0].fields[0].id;
  assert.throws(() => run(engine, { kind: 'setField', id: field, value: 'தமிழ்' }), { code: 'invalid' });
  assert.equal(Buffer.compare(Buffer.from((await engine.snapshot().build(RUN)).bytes), base), 0, 'a refused op leaves nothing behind');
  run(engine, { ...op, picture: { data: png(40, 10), width: 80, height: 20 } });
  run(engine, { kind: 'setField', id: field, value: 'தமிழ்', picture: { data: png(40, 10), width: 80, height: 12 } });
  const bytes = await save(engine, base);
  assert.equal((await annots(bytes, 2)).find((a) => a.subtype === 'FreeText').contentsObj.str, 'தமிழ்');
  assert.equal((await annots(bytes, 1)).find((a) => a.fieldName === 'name').fieldValue, 'தமிழ்');
  const text = engine.model().contents[1].annots.at(-1);
  assert.deepEqual([text.text, text.rect], ['தமிழ்', [100, 300, 180, 320]]);
});

test('PNG kinds and JPEG; other data is refused', async () => {
  const engine = await open(F.plain());
  const page = engine.model().pages[0].id;
  const add = (data) => run(engine, { kind: 'addImage', page, rect: [10, 10, 60, 60], data });
  for (const kind of [0, 2, 3, 4, 6]) assert.ok(add(png(7, 9, kind)));
  const jpeg = Buffer.concat([Buffer.from([0xff, 0xd8, 0xff, 0xc0, 0, 17, 8, 0, 9, 0, 7, 3]), Buffer.alloc(30)]);
  assert.ok(add(new Uint8Array(jpeg)));
  for (const bad of [Buffer.from('GIF89a'), Buffer.from(png(7, 9)).subarray(0, 60), jpeg.subarray(0, 8)]) assert.throws(() => add(new Uint8Array(bad)), { code: 'invalid' });
  assert.equal((await annots(await save(engine, F.plain()))).length, 6);
});

test('files that stay view-only say why', async () => {
  const refused = (bytes, text) => assert.rejects(open(bytes), (err) => err.name === 'EngineRefusal' && err.code === 'blocked' && text.test(err.message));
  const cat = (extra, more = []) => F.write([`<< /Type /Catalog /Pages 2 0 R ${extra} >>`, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 400] >>', ...more]);
  await refused(cat('/AcroForm << /Fields [4 0 R] >>', ['<< /FT /Sig /T (s) /V 5 0 R >>', '<< /Type /Sig >>']), /signed/);
  await refused(cat('', ['<< /Type /Sig /ByteRange [0 1 2 3] >>']), /signed/);
  await refused(cat('/Perms << >>'), /signed/);
  await refused(F.plain({ trailer: '/Encrypt << >>' }), /protected/);
  const plain = F.plain();
  await refused(plain.subarray(0, plain.length - 30), /small errors/);
  await refused(Buffer.from(plain.toString('latin1').replace('/Count 1', '/Count 2'), 'latin1'), /small errors/);
  await refused(Buffer.from(plain.toString('latin1').replace('%PDF-1.7\n', '%PDF-1.7\n%xyz\n'), 'latin1'), /small errors/);
  // An empty field for a signature is no signature.
  await open(cat('/AcroForm << /Fields [4 0 R] >>', ['<< /FT /Sig /T (s) >>']));
  const xfa = await open(cat('/AcroForm << /Fields [] /XFA (x) >>'));
  assert.match(xfa.model().formLocked, /XFA/);
  assert.throws(() => run(xfa, { kind: 'rotatePages', pages: ['3R'], by: 90 }), { code: 'blocked' });
});

test('wrong ops are refused and change nothing', async () => {
  const base = F.rich();
  const engine = await open(base);
  const page = engine.model().pages[0].id;
  const [name_, , agree, choice, country, langs, locked] = engine.model().contents[0].fields;
  const quads = [72, 736, 200, 736, 72, 716, 200, 716];
  const bad = [
    { kind: 'nothing' }, { kind: 'toString' },
    { kind: 'addMarkup', page, style: 'highlight', quads: quads.slice(1), color: red }, { kind: 'addMarkup', page, style: 'highlight', quads, color: [2, 0, 0] },
    { kind: 'addMarkup', page: '999R', style: 'highlight', quads, color: red }, { kind: 'addMarkup', page: '9R', style: 'highlight', quads, color: red }, { kind: 'addMarkup', page: 'x', style: 'highlight', quads, color: red },
    { kind: 'addText', page, rect: [0, 0, 10], text: 'x', color: red }, { kind: 'addText', page, rect: [5000, 0, 5100, 20], text: 'x', color: red }, { kind: 'addText', page, rect: [0, 0, 50, 20], text: 'x', color: red, rotate: 45 },
    { kind: 'addInk', page, paths: [[1, 2, 3]], color: red, width: 1 }, { kind: 'addInk', page, paths: [], color: red, width: 1 }, { kind: 'addInk', page, paths: [[1, 2]], color: red, width: 0 },
    { kind: 'setField', id: name_.id, value: 'x'.repeat(41) }, { kind: 'setField', id: name_.id, value: 'a\nb' }, { kind: 'setField', id: name_.id, value: true }, { kind: 'setField', id: agree.id, value: 'Yes' },
    { kind: 'setField', id: choice.boxes[0].id, value: false }, { kind: 'setField', id: country.id, value: 'xx' }, { kind: 'setField', id: langs.id, value: ['Klingon'] }, { kind: 'setField', id: locked.id, value: 'x' }, { kind: 'setField', id: page, value: 'x' },
    { kind: 'deleteAnnots', ids: [] }, { kind: 'deleteAnnots', ids: [name_.id] }, { kind: 'moveAnnots', ids: ['27R'], dx: 1, dy: 1 }, { kind: 'moveAnnots', ids: ['25R'], dx: 9000, dy: 1 },
    { kind: 'addShape', page, shape: 'star', points: [1, 1, 50, 50], color: red, width: 1 }, { kind: 'addShape', page, shape: 'rect', points: [1, 1, 1, 50], color: red, width: 1 }, { kind: 'addShape', page, shape: 'line', points: [1, 1, 1, 1], color: red, width: 1 }, { kind: 'addShape', page, shape: 'line', points: [1, 1, 50], color: red, width: 1 }, { kind: 'addShape', page, shape: 'rect', points: [1000, 1, 2000, 50], color: red, width: 1 }, { kind: 'addShape', page, shape: 'rect', points: [1, 1, 50, 50], color: red, width: 1, fill: 'red' },
    { kind: 'addStamp', page, at: [100, 100], text: ' \nx', color: red }, { kind: 'addStamp', page, at: [100, 100], text: 'x'.repeat(301), color: red }, { kind: 'addStamp', page, at: [100, 100], text: 'a\nb\nc\nd\ne', color: red }, { kind: 'addStamp', page, at: [100, 100], text: 'தமிழ்', color: red }, { kind: 'addStamp', page, at: [100], text: 'a', color: red },
    ...['javascript:alert(1)', 'java\nscript:x', 'file:///C:/x', 'command:x', 'vscode://x', 'ftp://x.org/', '//example.com', 'www.example.com', 'mailto:', 'http://', 'data:text/html,x', `https://e.com/${'x'.repeat(2000)}`].map((href) => ({ kind: 'addLink', page, rect: [0, 0, 50, 20], href })),
    { kind: 'addLink', page, rect: [0, 0, 50, 20] }, { kind: 'addLink', page, rect: [0, 0, 50, 20], href: 'https://e.com', to: page }, { kind: 'addLink', page, rect: [0, 0, 50, 20], to: '9R' }, { kind: 'addLink', page, rect: [0, 0, 50, 20], href: 'https://e.com', quads: [1, 2] },
    { kind: 'addPage', like: '9R', before: null }, { kind: 'addPage', like: page, before: '9R' }, { kind: 'duplicatePages', pages: [] }, { kind: 'duplicatePages', pages: ['9R'] },
    { kind: 'addNumbers', pages: [page], format: '%d', start: 1, place: 'top-left', size: 10, color: red }, { kind: 'addNumbers', pages: [page], format: '1', start: 1.5, place: 'top-left', size: 10, color: red }, { kind: 'addNumbers', pages: [page], format: '1', start: 1, place: 'middle', size: 10, color: red },
    { kind: 'addWatermark', pages: [page], text: 'a\nb', color: red, opacity: 0.2, diagonal: true, scale: 1 }, { kind: 'addWatermark', pages: [page], text: 'தமிழ்', color: red, opacity: 0.2, diagonal: true, scale: 1 }, { kind: 'addWatermark', pages: [page], text: 'a', color: red, opacity: 0, diagonal: true, scale: 1 }, { kind: 'removeMarks', what: 'all' },
    { kind: 'rotatePages', pages: [page], by: 45 }, { kind: 'movePages', pages: [page], before: '1R' }, { kind: 'insertPages', data: new Uint8Array(5), before: null }, { kind: 'insertPages', data: new Uint8Array(F.plain()), take: [1], before: null },
  ];
  for (const op of bad) assert.throws(() => run(engine, op), (err) => err.name === 'EngineRefusal' || assert.fail(`${JSON.stringify(op).slice(0, 80)}: ${err.stack}`), JSON.stringify(op).slice(0, 80));
  for (const op of [{ kind: 'setField', id: name_.id, value: 'old name' }, { kind: 'moveAnnots', ids: ['25R'], dx: 0, dy: 0 }, { kind: 'changeAnnot', id: '25R', text: 'An old note' }, { kind: 'addText', page, rect: [0, 0, 50, 20], text: ' ', color: red }, { kind: 'removeMarks', what: 'numbers' }]) assert.equal(run(engine, op), null);
  assert.equal(Buffer.compare(Buffer.from((await engine.snapshot().build(RUN)).bytes), base), 0);
});

test('verify finds a wrong file', async () => {
  const base = F.rich();
  const engine = await open(base);
  run(engine, { kind: 'addNote', page: engine.model().pages[0].id, at: [50, 700], text: 'needle in the tail' });
  const snapshot = engine.snapshot();
  const { bytes } = await snapshot.build(RUN);
  const broken = (fn) => { const b = new Uint8Array(bytes); return fn(b) ?? b; };
  const at = Buffer.from(bytes).lastIndexOf('needle in');
  await assert.rejects(snapshot.verify(broken((b) => { b[at] = 78; }), RUN));
  await assert.rejects(snapshot.verify(broken((b) => { b[100] ^= 1; }), RUN));
  await assert.rejects(snapshot.verify(broken((b) => b.subarray(0, b.length - 20)), RUN));
  await assert.rejects(snapshot.verify(new Uint8Array(base), RUN));
  // A snapshot does not see what is edited after it.
  run(engine, { kind: 'deletePages', pages: [engine.model().pages[0].id] });
  await snapshot.verify(bytes, RUN);
});

test('a hybrid file: objects that its table calls free stand in the stream next to it', async () => {
  // The form of the packed file, but with a table for old readers that knows only the first objects.
  const packed = F.rich({ layout: 'stream' });
  const text = packed.toString('latin1');
  const stream = Number(/startxref\s+(\d+)/.exec(text)[1]);
  const at = (n) => String(text.search(new RegExp(`\\n${n} 0 obj`)) + 1).padStart(10, '0');
  const size = Number(/\/Size (\d+)/.exec(text)[1]);
  const rows = Array.from({ length: size }, (_, n) => (Number(at(n)) > 0 ? `${at(n)} 00000 n \n` : '0000000000 65535 f \n')).join('');
  const table = packed.length + 1;
  const base = Buffer.concat([packed, Buffer.from(`\nxref\n0 ${size}\n${rows}trailer\n<< /Size ${size} /Root 1 0 R /XRefStm ${stream} >>\nstartxref\n${table}\n%%EOF\n`, 'latin1')]);
  const engine = await open(base);
  assert.equal(engine.model().pages.length, 5);
  run(engine, { kind: 'addNote', page: engine.model().pages[1].id, at: [50, 700], text: 'hybrid' });
  const bytes = await save(engine, base);
  assert.match(Buffer.from(bytes.subarray(base.length)).toString('latin1'), /\nxref\n[\s\S]*\/Prev/);
  assert.ok((await annots(bytes, 2)).some((a) => a.contentsObj?.str === 'hybrid'));
});

test('copied pages keep their numbers exactly', async () => {
  const other = F.plain({ page: '/VP [<< /Type /Viewport /Matrix [0.00048828125 0 0 0.00000012 0 0] >>]' });
  const engine = await open(F.plain());
  run(engine, { kind: 'insertPages', data: new Uint8Array(other), before: null });
  assert.match(Buffer.from(await save(engine, F.plain())).toString('latin1'), /\/Matrix \[0\.00048828125 0 0 0\.00000012 0 0\]/);
});

test('a form like those of Acrobat: old frame kept, font with its own letter table, comb, turned box, one field on two pages', async () => {
  const look = '0.9 g 0 0 200 20 re f\n/Tx BMC\nq BT /Helv 10 Tf (old) Tj ET Q\nEMC\n1 0 0 RG 0 0 200 20 re S';
  const box = (rect, page, more) => `<< /Type /Annot /Subtype /Widget /Rect [${rect}] /P ${page} 0 R /F 4 ${more} >>`;
  const base = F.write([
    '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Encoding << /PDFDocEncoding 13 0 R >> /Font << /Helv 12 0 R >> >> >> >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 400] /Annots [7 0 R 9 0 R 10 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 400] /Annots [8 0 R] >>',
    '<< /T (person) /Kids [6 0 R 9 0 R 10 0 R] >>',
    '<< /T (name) /Parent 5 0 R /FT /Tx /V (old) /Q 2 /Kids [7 0 R 8 0 R] >>',
    box('20 300 220 320', 3, '/Parent 6 0 R /AP << /N 11 0 R >>'),
    box('20 300 120 330', 4, '/Parent 6 0 R /DA (/Helv 9 Tf 0 0 1 rg)'),
    box('20 200 120 220', 3, '/Parent 5 0 R /T (code) /FT /Tx /Ff 16777216 /MaxLen 5'),
    box('200 100 220 200', 3, '/Parent 5 0 R /T (turned) /FT /Tx /MK << /R 90 /BC [0 0 0] >>'),
    { dict: '/Type /XObject /Subtype /Form /BBox [0 0 200 20] /Resources << /Font << /Helv 12 0 R >> /ProcSet [/PDF /Text] >>', data: Buffer.from(look) },
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Name /Helv /Encoding 13 0 R >>',
    '<< /Type /Encoding /Differences [24 /breve 128 /bullet 160 /Euro 233 /eacute] >>',
  ]);
  const engine = await open(base);
  const model = engine.model();
  const [name_, code, turned] = model.contents[0].fields;
  assert.deepEqual([name_.name, code.name, turned.name], ['person.name', 'person.code', 'person.turned']);
  assert.deepEqual(model.contents.map((c) => c.fields.find((f) => f.id === name_.id).boxes.map((b) => b.page)), model.pages.map((p) => [p.id]), 'every page lists its own boxes');
  const step = run(engine, { kind: 'setField', id: name_.id, value: 'caf\u00e9 5 \u20ac' });
  assert.equal(step.change.contents.length, 2, 'both pages');
  run(engine, { kind: 'setField', id: code.id, value: 'A1b' });
  run(engine, { kind: 'setField', id: turned.id, value: 'up' });
  const bytes = await save(engine, base);
  await seen(bytes, async (doc, lib) => {
    const texts = async (n) => {
      const ops = await (await doc.getPage(n)).getOperatorList({ annotationMode: lib.AnnotationMode.ENABLE });
      return ops.argsArray.filter((_, i) => ops.fnArray[i] === lib.OPS.showText).map(([glyphs]) => glyphs.filter((g) => typeof g === 'object').map((g) => g.unicode).join(''));
    };
    assert.deepEqual(await texts(1), ['caf\u00e9 5 \u20ac', 'A', '1', 'b', 'up']);
    assert.deepEqual(await texts(2), ['caf\u00e9 5 \u20ac']);
    assert.equal((await doc.getFieldObjects()).get('person.name')[1].value, 'caf\u00e9 5 \u20ac');
  });
  // The frame another program drew is still around the new text.
  const looks = [...Buffer.from(bytes.subarray(base.length)).toString('latin1').matchAll(/stream\n([\s\S]*?)\nendstream/g)].map((m) => zlib.inflateSync(Buffer.from(m[1], 'latin1')).toString('latin1'));
  assert.ok(looks.some((l) => l.startsWith('0.9 g 0 0 200 20 re f\n/Tx BMC') && l.endsWith('EMC\n1 0 0 RG 0 0 200 20 re S') && !l.includes('(old)')));
  if (process.env.FS_PDF_OUT) fs.writeFileSync(path.join(process.env.FS_PDF_OUT, 'acro.pdf'), bytes);
});

test('every letter the page does not send a picture for can be written with the font of the form, and is read back', async () => {
  const plain = [];
  for (let c = 32; c < 0x2200; c++) if (pdfPlainText(String.fromCharCode(c))) plain.push(String.fromCharCode(c));
  assert.ok(plain.length > 210);
  for (const encoding of [undefined, '/Encoding /MacRomanEncoding', '/Encoding /WinAnsiEncoding', '']) {
    const engine = await open(F.acrobatForm(encoding));
    for (const letter of plain) run(engine, { kind: 'setField', id: '5R', value: `a${letter}b` });
    run(engine, { kind: 'setField', id: '10R', value: ['yen'] });
  }
  const base = F.acrobatForm();
  const engine = await open(base);
  const text = 'Total £100 § ¥ «a» ¿¡ • ¶ ¢ “x” ’ – …';
  run(engine, { kind: 'setField', id: '5R', value: text });
  const read = await seen(await save(engine, base), async (doc, lib) => {
    const ops = await (await doc.getPage(1)).getOperatorList({ annotationMode: lib.AnnotationMode.ENABLE });
    return ops.argsArray.filter((_, i) => ops.fnArray[i] === lib.OPS.showText).map(([glyphs]) => glyphs.filter((g) => typeof g === 'object').map((g) => g.unicode).join(''));
  });
  assert.ok(read.includes(text), JSON.stringify(read));
});

test('hidden boxes of a form are not offered and cannot be filled in; the calculated fields are named', async () => {
  const engine = await open(F.acrobatForm());
  const model = engine.model();
  assert.deepEqual(model.contents[0].fields.map((f) => f.name), ['amount', 'price', 'total', 'coin']);
  assert.deepEqual(model.calculated, ['total']);
  for (const id of ['8R', '9R']) assert.throws(() => run(engine, { kind: 'setField', id, value: 'x' }), { code: 'invalid' });
  assert.equal((await open(F.rich())).model().calculated, undefined);
});

test('a broken reference never leads to an object that was added', async () => {
  for (const layout of ['table', 'stream']) {
    const base = F.write(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Count 1 /Kids [3 0 R] >>', '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /XObject << /Im1 6 0 R >> >> /Annots [7 0 R] >>'], { layout });
    const engine = await open(base);
    run(engine, { kind: 'addNote', page: '3R', at: [100, 300], text: 'x' });
    const added = Buffer.from((await save(engine, base)).subarray(base.length)).toString('latin1');
    const numbers = [...added.matchAll(/(\d+) 0 obj/g)].map((m) => Number(m[1]));
    assert.ok(numbers.length > 2 && !numbers.includes(6) && !numbers.includes(7), String(numbers));
    assert.equal(engine.model().contents[0].annots.length, 1);
  }
});

test('small files made to keep the engine busy are refused, or read in a moment', async () => {
  const table = (widths, index, data) => {
    const head = Buffer.from('%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n');
    const packed = zlib.deflateSync(data);
    return Buffer.concat([head, Buffer.from(`4 0 obj\n<< /Type /XRef /W [${widths}] /Index [${index}] /Size 5 /Root 1 0 R /Filter /FlateDecode /Length ${packed.length} >>\nstream\n`), packed, Buffer.from(`\nendstream\nendobj\nstartxref\n${head.length}\n%%EOF\n`)]);
  };
  const page = (more) => ['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] ${more} >>`];
  const started = performance.now();
  const bad = {
    'rows of no bytes': table('0 0 0', '0 8388607 '.repeat(200), Buffer.alloc(8)),
    'a table that unpacks to 64 MB': table('1 0 0', '0 8388607 '.repeat(32), Buffer.alloc(64e6)),
    'data whose length is the data itself': Buffer.from(F.write([...page('/Annots [4 0 R]'), '<< /Length 0 0 R >> stream']).toString('latin1').replace('<< /Length 0 0 R >> stream', '<< /Length 4 0 R >> stream'), 'latin1'),
  };
  for (const [what, bytes] of Object.entries(bad)) await assert.rejects(open(bytes), { code: 'blocked' }, what);
  const n = 20_000;
  const kids = Array.from({ length: n }, (_, i) => `${i + 5} 0 R`).join(' ');
  const objects = ['<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R] >> >>', ...page(`/Annots [${kids}]`).slice(1), `<< /T (a) /FT /Tx /Kids [${kids}] >>`, ...Array(n).fill('<< /Type /Annot /Subtype /Widget /Parent 4 0 R /Rect [1 1 9 9] >>')];
  const engine = await open(F.write(objects));
  assert.equal(engine.model().contents[0].fields[0].boxes.length, n);
  const took = performance.now() - started;
  assert.ok(took < 15_000, `${Math.round(took)} ms (about 500 ms on a free PC; it was minutes)`);
});

test('sample.pdf of the samples', async () => {
  const base = fs.readFileSync(path.join(__dirname, '..', 'samples', 'sample.pdf'));
  const engine = await open(base);
  const page = engine.model().pages[0].id;
  run(engine, { kind: 'addText', page, rect: [50, 50, 250, 70], text: 'hello', color: red });
  assert.equal((await annots(await save(engine, base))).at(-1).textContent[0], 'hello');
});

test('what the page needs to show a field: size, place of the text, a dropdown without a picture, a radio button that stays chosen', async () => {
  const engine = await open(F.rich());
  const field = (name) => engine.model().contents.flatMap((c) => c.fields).find((f) => f.name === name);
  assert.deepEqual([field('name').size, field('address').size, field('country').size, field('name').align], [11, 10, 0, 'left']);
  assert.equal(field('choice').keepOne, true);
  assert.equal(field('agree').keepOne, undefined);
  assert.equal(field('country').boxes[0].blank, true);
  assert.equal(field('name').boxes[0].blank, undefined);
  run(engine, { kind: 'setField', id: field('country').id, value: 'fr' });
  assert.equal(field('country').boxes[0].blank, undefined);
});

test('one mark over two pages is one step', async () => {
  const base = F.rich();
  const engine = await open(base);
  const [a, b] = engine.model().pages.map((p) => p.id);
  const quads = [72, 736, 160, 736, 72, 716, 160, 716];
  const marks = () => engine.model().contents.flatMap((c) => c.annots.filter((x) => x.own).map((x) => [c.id, x.type]));
  const step = run(engine, { kind: 'addMarkup', style: 'underline', page: a, quads, more: [{ page: b, quads }], color: red });
  assert.deepEqual(marks(), [[a, 'underline'], [b, 'underline']]);
  assert.equal((await annots(await save(engine, base), 2)).some((x) => x.subtype === 'Underline'), true);
  engine.undo(step);
  assert.deepEqual(marks(), []);
  assert.throws(() => run(engine, { kind: 'addMarkup', style: 'underline', page: a, quads, more: [{ page: '999R', quads }], color: red }));
  assert.deepEqual(marks(), [], 'all or nothing');
});

// ----- 0.2.5 part 3: shapes, stamps, links, more for pages -----

/** The texts of a page with their place and direction. */
const pageText = (bytes, n = 1) => seen(bytes, async (doc) => (await (await doc.getPage(n)).getTextContent()).items.filter((i) => i.str.trim()).map((i) => ({ text: i.str, at: i.transform.slice(4).map(Math.round), turn: Math.round((Math.atan2(i.transform[1], i.transform[0]) * 180) / Math.PI), width: i.width })));

test('shapes: rectangle, ellipse, line, arrow; standard annotations, changed again after reopening', async () => {
  for (const layout of Object.values(LAYOUTS)) {
    const base = F.rich(layout);
    const first = await open(base);
    const page = first.model().pages[3].id; // turned
    const add = (shape, points, more) => run(first, { kind: 'addShape', page, shape, points, color: red, width: 3, ...more });
    add('rect', [300, 200, 100, 100], { fill: [1, 1, 0], opacity: 0.5, text: 'look' });
    add('ellipse', [100, 300, 200, 350]);
    add('line', [50, 50, 150, 80]);
    add('arrow', [50, 400, 250, 300], { width: 2 });
    const saved = await save(first, base);
    const engine = await open(saved);
    const list = () => engine.model().contents.find((c) => c.id === page)?.annots ?? [];
    assert.deepEqual(list(), first.model().contents.find((c) => c.id === page).annots);
    const [rect, ellipse, line, arrow] = list();
    assert.deepEqual([rect.type, rect.rect, rect.fill, rect.opacity, rect.width, rect.text], ['rect', [100, 100, 300, 200], [1, 1, 0], 0.5, 3, 'look']);
    assert.deepEqual([ellipse.type, ellipse.fill], ['ellipse', undefined]);
    assert.deepEqual([line.type, line.points, arrow.type, arrow.points], ['line', [50, 50, 150, 80], 'arrow', [50, 400, 250, 300]]);
    for (const a of list()) assert.deepEqual(a.can, ['move', 'resize', 'style', 'text', 'delete']);
    const seenNow = await annots(saved, 4);
    assert.deepEqual(seenNow.map((a) => a.subtype), ['Square', 'Circle', 'Line', 'Line']);
    assert.deepEqual([...seenNow[3].lineCoordinates], [50, 300, 250, 400]);
    assert.deepEqual(seenNow[3].lineEndings, ['None', 'ClosedArrow']);
    assert.ok(seenNow.every((a) => a.hasAppearance));
    assert.ok(await drawn(saved, 4));
    run(engine, { kind: 'changeAnnot', id: rect.id, fill: null, opacity: 1, rect: [10, 10, 60, 40] });
    run(engine, { kind: 'changeAnnot', id: ellipse.id, color: [0, 0, 1], fill: [0, 1, 0], width: 1 });
    run(engine, { kind: 'changeAnnot', id: line.id, points: [50, 50, 60, 300], width: 6 });
    run(engine, { kind: 'moveAnnots', ids: [arrow.id, rect.id], dx: 10, dy: -5 });
    const [r, e, l, a] = list();
    assert.deepEqual([r.rect, r.fill, r.opacity], [[20, 5, 70, 35], undefined, undefined]);
    assert.deepEqual([e.color, e.fill, e.width], [[0, 0, 1], [0, 1, 0], 1]);
    assert.deepEqual([l.points, l.width], [[50, 50, 60, 300], 6]);
    assert.deepEqual(a.points, [60, 395, 260, 295]);
    assert.throws(() => run(engine, { kind: 'changeAnnot', id: line.id, rect: [1, 1, 50, 50] }), { code: 'invalid' });
    assert.throws(() => run(engine, { kind: 'changeAnnot', id: rect.id, points: [1, 1, 50, 50] }), { code: 'invalid' });
    const again = await save(engine, saved);
    assert.deepEqual([...(await annots(again, 4))[2].lineCoordinates], [50, 50, 60, 300]);
    run(engine, { kind: 'deleteAnnots', ids: list().map((x) => x.id) });
    assert.deepEqual(await annots(await save(engine, saved), 4), []);
  }
});

test('a rectangle and a line of another program stay as they are: only moved and deleted', async () => {
  const file = F.write(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 400] /Annots [4 0 R 5 0 R 6 0 R 7 0 R] >>',
    '<< /Type /Annot /Subtype /Square /Rect [10 10 50 50] /C [1 0 0] /BS << /W 2 >> /BE << /S /C /I 1 >> >>', '<< /Type /Annot /Subtype /Line /L [10 100 50 150] /LE [/Butt /ClosedArrow] /Rect [5 95 55 155] >>',
    '<< /Type /Annot /Subtype /Stamp /Name /Approved /Rect [100 100 200 130] /Contents (theirs) >>', '<< /Type /Annot /Subtype /Link /Rect [1 1 9 9] /A << /S /URI /URI (https://e.com) >> >>']);
  const engine = await open(file);
  const list = engine.model().contents[0].annots;
  assert.deepEqual(list.map((a) => [a.type, a.can.join()]), [['other', 'move,text,delete'], ['other', 'move,text,delete'], ['image', 'move,text,delete']]);
  assert.throws(() => run(engine, { kind: 'changeAnnot', id: '4R', color: red }), { code: 'blocked' });
  assert.throws(() => run(engine, { kind: 'changeAnnot', id: '7R', href: 'https://x.com' }), { code: 'invalid' });
  assert.throws(() => run(engine, { kind: 'deleteAnnots', ids: ['7R'] }), { code: 'invalid' });
});

test('stamps: ready ones, own text, date line, turned page, other letters; text, colour and size change later', async () => {
  const base = F.rich();
  const engine = await open(base);
  const [p1, , , p4] = engine.model().pages.map((p) => p.id);
  const add = (text, more) => run(engine, { kind: 'addStamp', page: p1, at: [300, 300], text, color: red, ...more });
  add('Approved');
  add('Seen by (me) – ok\n31 Dec 2026');
  add('Wide '.repeat(50)); // smaller than the page
  add('x', { at: [612, 792] }); // whole on the page
  add('Draft', { page: p4, rotate: 90 });
  add('அங்கீகாரம்', { picture: { data: png(40, 10), width: 80, height: 30 } });
  const list = () => engine.model().contents.flatMap((c) => c.annots).filter((a) => a.type === 'stamp');
  assert.deepEqual(list().map((a) => a.text.slice(0, 10)), ['Approved', 'Seen by (m', 'Wide Wide ', 'x', 'அங்கீகாரம்', 'Draft']);
  for (const a of list().slice(0, 5)) assert.ok(a.rect[0] >= 0 && a.rect[1] >= 0 && a.rect[2] <= 612 && a.rect[3] <= 792, String(a.rect));
  const turned = list()[5];
  assert.equal(turned.rotate, 90);
  assert.ok(turned.rect[3] - turned.rect[1] > turned.rect[2] - turned.rect[0], 'upright for the reader');
  const [stamp] = list();
  const high = (a) => a.rect[3] - a.rect[1];
  run(engine, { kind: 'changeAnnot', id: stamp.id, rect: [100, 100, 100 + (stamp.rect[2] - stamp.rect[0]) * 2, 100 + high(stamp) * 2] });
  run(engine, { kind: 'changeAnnot', id: stamp.id, text: 'Confidential', color: [0, 0, 1] });
  assert.ok(Math.abs(high(list()[0]) - high(stamp) * 2) < 0.1, 'a new text keeps the size');
  assert.throws(() => run(engine, { kind: 'changeAnnot', id: stamp.id, text: '' }), { code: 'invalid' });
  const bytes = await save(engine, base);
  const found = (await annots(bytes)).filter((a) => a.subtype === 'Stamp');
  assert.equal(found[0].contentsObj.str, 'Confidential');
  assert.match(Buffer.from(bytes.subarray(base.length)).toString('latin1'), /\/Name \/Confidential/);
  assert.ok(await drawn(bytes, 1));
  assert.ok(await drawn(bytes, 4));
  assert.deepEqual((await open(bytes)).model().contents, engine.model().contents);
});

test('links: web, mail and page; only the addresses the viewer opens; change, move, delete; a copied page', async () => {
  for (const layout of Object.values(LAYOUTS)) {
    const base = F.rich(layout);
    const engine = await open(base);
    const ids = engine.model().pages.map((p) => p.id);
    const add = (more) => run(engine, { kind: 'addLink', page: ids[2], rect: [50, 50, 150, 70], ...more });
    add({ href: ' https://example.com/ä b?q=(1)\\ ', quads: [50, 70, 150, 70, 50, 50, 150, 50] });
    add({ href: 'mailto:asha@example.com?subject=Hello you' });
    add({ to: ids[3] });
    const list = () => engine.model().contents.find((c) => c.id === ids[2]).annots;
    assert.deepEqual(list().map((a) => [a.type, a.href, a.to, a.can.join()]), [
      ['link', 'https://example.com/%C3%A4%20b?q=(1)\\', undefined, 'move,resize,link,delete'],
      ['link', 'mailto:asha@example.com?subject=Hello%20you', undefined, 'move,resize,link,delete'],
      ['link', undefined, ids[3], 'move,resize,link,delete'],
    ]);
    const bytes = await save(engine, base);
    assert.deepEqual((await open(bytes)).model().contents.find((c) => c.id === ids[2]).annots, list());
    await seen(bytes, async (doc) => {
      const links = await (await doc.getPage(3)).getAnnotations();
      assert.deepEqual(links.map((a) => a.unsafeUrl ?? a.dest?.[1].name), ['https://example.com/%C3%A4%20b?q=(1)\\', 'mailto:asha@example.com?subject=Hello%20you', 'XYZ']);
      assert.equal(await doc.getPageIndex(links[2].dest[0]), 3);
      assert.deepEqual(links[2].dest.slice(2), [0, 0, null], 'the top of a page turned by 90 degrees');
    });
    const [web, , inside] = list().map((a) => a.id);
    run(engine, { kind: 'moveAnnots', ids: [web], dx: 5, dy: 6 });
    run(engine, { kind: 'changeAnnot', id: inside, href: 'http://example.org' });
    run(engine, { kind: 'changeAnnot', id: web, to: ids[0] });
    assert.equal(run(engine, { kind: 'changeAnnot', id: web, to: ids[0] }), null, 'the same again is no change');
    assert.deepEqual([list()[0].to, list()[0].href, list()[0].rect, list()[2].href, list()[2].to], [ids[0], undefined, [55, 56, 155, 76], 'http://example.org/', undefined]);
    run(engine, { kind: 'changeAnnot', id: web, rect: [10, 10, 90, 30] });
    const after = (await annots(await save(engine, base), 3))[0];
    assert.deepEqual([after.rect, after.quadPoints ?? null], [[10, 10, 90, 30], null]);
    run(engine, { kind: 'deleteAnnots', ids: list().map((a) => a.id) });
    assert.deepEqual(await annots(await save(engine, base), 3), []);
    // The links that were there before are not touched.
    assert.equal((await annots(await save(engine, base), 2)).filter((a) => a.subtype === 'Link').length, 2);
  }
});

test('a blank page has the size the reader sees; with a crop box, a turned page and large units', async () => {
  const base = F.write(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /MediaBox [0 0 612 792] /CropBox [100 100 300 400] /Rotate 90 >>', '<< /Type /Page /Parent 2 0 R >>', '<< /Type /Page /Parent 2 0 R /Rotate 0 /UserUnit 2 >>']);
  const engine = await open(base);
  const [a, b] = engine.model().pages.map((p) => p.id);
  const one = run(engine, { kind: 'addPage', like: a, before: a });
  assert.deepEqual([one.change.pages.length, one.change.pages[0].box, one.change.pages[0].rotate], [3, [0, 0, 300, 200], 0]);
  run(engine, { kind: 'addPage', like: b, before: null });
  const bytes = await save(engine, base);
  await seen(bytes, async (doc) => {
    assert.equal(doc.numPages, 4);
    const pages = await Promise.all([1, 4].map((n) => doc.getPage(n)));
    assert.deepEqual(pages.map((p) => [p.view, p.rotate, p.userUnit]), [[[0, 0, 300, 200], 0, 1], [[0, 0, 200, 300], 0, 2]]);
    assert.equal((await pages[0].getTextContent()).items.length, 0);
  });
  // It is a page like any other.
  run(engine, { kind: 'addText', page: one.change.pages[0].id, rect: [10, 10, 100, 30], text: 'on the new page', color: red });
  assert.equal((await annots(await save(engine, base)))[0].textContent[0], 'on the new page');
});

test('duplicate pages: same content (once in the file), own comments, own form fields; the original stays', async () => {
  for (const layout of Object.values(LAYOUTS)) {
    const base = F.rich(layout);
    const engine = await open(base);
    const ids = engine.model().pages.map((p) => p.id);
    run(engine, { kind: 'addShape', page: ids[1], shape: 'arrow', points: [10, 10, 90, 90], color: red, width: 2 });
    const before = engine.model();
    const step = run(engine, { kind: 'duplicatePages', pages: [ids[1], ids[0]] });
    const now = step.change.pages.map((p) => p.id);
    assert.equal(now.length, 7);
    assert.deepEqual([...now.slice(0, 2), ...now.slice(4)], ids, 'the copies stand after the last chosen page');
    const bytes = await save(engine, base);
    assert.deepEqual(await pageTexts(bytes), [1, 2, 1, 2, 3, 4, 5].map((n) => `Page ${n} needle`));
    assert.ok(!Buffer.from(bytes.subarray(base.length)).includes('Page 1 needle'), 'the content is not copied');
    assert.ok(bytes.length - base.length < 14_000, String(bytes.length - base.length));
    await seen(bytes, async (doc) => {
      const [old, copy] = [await (await doc.getPage(2)).getAnnotations(), await (await doc.getPage(4)).getAnnotations()];
      assert.deepEqual(copy.map((a) => a.subtype), old.map((a) => a.subtype));
      assert.equal(copy.filter((a) => old.some((o) => o.id === a.id)).length, 0, 'no comment belongs to two pages');
      assert.equal(copy.find((a) => a.subtype === 'Text').popupRef, copy.find((a) => a.subtype === 'Popup').id);
      const link = copy.find((a) => a.subtype === 'Link' && a.dest);
      assert.ok(link);
      assert.equal((await doc.getOutline()).length, 2);
      const fields = await doc.getFieldObjects();
      for (const n of ['name', 'name_2', 'choice', 'choice_2', 'langs_2']) assert.ok(fields.has ? fields.has(n) : fields[n], n);
    });
    // Each side changes alone.
    const content = (i) => engine.model().contents.find((c) => c.id === now[i]);
    run(engine, { kind: 'setField', id: content(2).fields.find((f) => f.name === 'name_2').id, value: 'copy' });
    run(engine, { kind: 'setField', id: content(2).fields.find((f) => f.name === 'choice_2').boxes[1].id, value: true });
    run(engine, { kind: 'deleteAnnots', ids: content(3).annots.map((a) => a.id) });
    assert.equal(content(0).fields.find((f) => f.name === 'name').value, 'old name');
    assert.equal(content(0).fields.find((f) => f.name === 'choice').value, 'a');
    assert.deepEqual(content(1), before.contents.find((c) => c.id === ids[1]));
    await save(engine, base);
    run(engine, { kind: 'deletePages', pages: [ids[0], ids[1]] });
    assert.equal((await annots(await save(engine, base), 1)).find((a) => a.fieldName === 'name_2').fieldValue, 'copy');
  }
});

test('page numbers and watermark: on chosen pages, as the reader sees them, changed and taken out, also after reopening', async () => {
  for (const layout of Object.values(LAYOUTS)) {
    const base = F.rich(layout);
    const engine = await open(base);
    const start = engine.model();
    const ids = start.pages.map((p) => p.id);
    const number = (pages, more) => run(engine, { kind: 'addNumbers', pages, format: 'Page 1 of 9', start: 1, place: 'bottom-center', size: 10, color: red, ...more });
    const one = number(ids);
    assert.deepEqual(one.change.pages.map((p) => p.numbers), [1, 2, 3, 4, 5].map((n) => `Page ${n} of 5`));
    let bytes = await save(engine, base);
    const p1 = await pageText(bytes, 1);
    assert.deepEqual([p1.at(-1).text, p1.at(-1).at[1], p1.at(-1).turn], ['Page 1 of 5', 28, 0]);
    assert.ok(Math.abs(p1.at(-1).at[0] - 280) < 6, String(p1.at(-1).at));
    const p4 = (await pageText(bytes, 4)).at(-1); // turned by 90 degrees: the bottom for the reader is the right side of the page
    assert.deepEqual([p4.text, p4.at[0], p4.turn], ['Page 4 of 5', 584, 90]);
    // Other pages, another form: the old numbers go.
    number([ids[1], ids[2]], { format: '1 / 9', start: 9, place: 'top-right' });
    run(engine, { kind: 'addWatermark', pages: [ids[0], ids[1], ids[3]], text: 'DRAFT', color: red, opacity: 0.2, diagonal: true, scale: 0.8 });
    assert.deepEqual(engine.model().pages.map((p) => [p.numbers, p.watermark]), [[undefined, 'DRAFT'], ['9 / 10', 'DRAFT'], ['10 / 10', undefined], [undefined, 'DRAFT'], [undefined, undefined]]);
    bytes = await save(engine, base);
    assert.deepEqual((await pageText(bytes, 2)).slice(-2).map((t) => t.text), ['DRAFT', '9 / 10']);
    assert.deepEqual([(await pageText(bytes, 1)).at(-1).turn, (await pageText(bytes, 4)).at(-1).turn], [45, 135], 'diagonal for the reader');
    assert.equal((await pageText(bytes, 5)).length, (await pageText(base, 5)).length);

    const again = await open(bytes);
    assert.deepEqual(again.model(), { ...engine.model(), file: again.model().file });
    run(again, { kind: 'removeMarks', what: 'watermark' });
    assert.equal((await pageText(await save(again, bytes), 2)).at(-1).text, '9 / 10');
    run(again, { kind: 'removeMarks', what: 'numbers' });
    assert.deepEqual(again.model().pages, start.pages);
    const clean = await save(again, bytes);
    for (const n of [1, 2, 3, 4, 5]) assert.deepEqual(await pageText(clean, n), await pageText(base, n));
    run(engine, { kind: 'removeMarks', what: 'watermark' });
    run(engine, { kind: 'removeMarks', what: 'numbers' });
    await save(engine, base);
  }
});

test('header and footer: left, middle, right with page numbers, on turned pages, next to the other marks; changed, taken out, reopened', async () => {
  for (const layout of Object.values(LAYOUTS)) {
    const base = F.rich(layout);
    const engine = await open(base);
    const start = engine.model();
    const ids = start.pages.map((p) => p.id);
    const header = (more) => run(engine, { kind: 'addHeader', pages: ids, where: 'header', texts: ['Report', '', '{page} / {pages}'], size: 10, color: red, ...more });
    header();
    header({ where: 'footer', texts: ['', '31 Dec 2026', ''], pages: [ids[0], ids[3]] });
    run(engine, { kind: 'addNumbers', pages: ids, format: '1', start: 1, place: 'bottom-right', size: 10, color: red });
    assert.deepEqual(engine.model().pages.map((p) => [p.header, p.footer]), ids.map((_, i) => ['Report\t\t{page} / {pages}', i % 3 ? undefined : '\t31 Dec 2026\t']));
    let bytes = await save(engine, base);
    const p1 = (await pageText(bytes, 1)).slice(-4);
    assert.deepEqual(p1.map((t) => t.text), ['Report', '1 / 5', '31 Dec 2026', '1']);
    assert.ok(p1[0].at[0] === 28 && p1[0].at[1] > 750 && p1[1].at[0] > 550 && Math.abs(p1[2].at[0] - 278) < 6 && p1[2].at[1] === 28, JSON.stringify(p1));
    const p4 = (await pageText(bytes, 4)).slice(-4); // turned by 90 degrees: the top for the reader is the left side of the page
    assert.deepEqual([p4[0].text, p4[1].text, p4[0].turn], ['Report', '4 / 5', 90]);
    assert.ok(p4[0].at[0] < 40 && p4[0].at[1] === 28, JSON.stringify(p4[0]));
    // Long texts get smaller letters and do not run into each other.
    header({ texts: ['A long text on the left side of the page', 'A long text in the middle of the page', 'A long text on the right side of the page'], size: 18, pages: [ids[1]] });
    const [left, middle, right] = (await pageText(await save(engine, base), 2)).slice(-4, -1);
    assert.ok(left.at[0] + left.width < middle.at[0] && middle.at[0] + middle.width < right.at[0] && right.at[0] + right.width < 585, JSON.stringify([left, middle, right]));
    assert.equal(engine.model().pages[0].header, undefined, 'only on the chosen pages');

    bytes = await save(engine, base);
    const again = await open(bytes);
    assert.deepEqual(again.model(), { ...engine.model(), file: again.model().file });
    for (const what of ['header', 'numbers', 'footer']) run(again, { kind: 'removeMarks', what });
    assert.deepEqual(again.model().pages, start.pages);
    const clean = await save(again, bytes);
    for (const n of [1, 2, 3, 4, 5]) assert.deepEqual(await pageText(clean, n), await pageText(base, n));
  }
});

test('header: letters without a font come as a picture; wrong ones are refused', async () => {
  const engine = await open(F.rich());
  const [page] = engine.model().pages.map((p) => p.id);
  const op = { kind: 'addHeader', pages: [page], where: 'footer', texts: ['வரைவு', '', '{page}'], size: 10, color: red };
  assert.throws(() => run(engine, op), /did not send a picture/);
  const pictures = [{ data: png(8, 4), width: 40, height: 12 }, null, null];
  for (const wrong of [{ where: 'left' }, { texts: ['', ' ', ''] }, { texts: ['a\tb', '', ''] }, { texts: ['a'] }, { texts: ['வ{page}', '', ''], pictures }, { pictures: [null] }, { size: 900 }, { pages: [] }]) assert.throws(() => run(engine, { ...op, ...wrong }), (err) => err.code === 'invalid', JSON.stringify(wrong));
  run(engine, { ...op, pictures });
  assert.equal(engine.model().pages[0].footer, 'வரைவு\t\t{page}');
  assert.equal((await pageText(await save(engine, F.rich()), 1)).at(-1).text, '1');
});

test('numbers stand right on a page with a crop box, large units, content that leaves the drawing state changed, or no content', async () => {
  const page = (more) => `<< /Type /Page /Parent 2 0 R ${more} >>`;
  const contents = [
    'q 3 0 0 3 50 50 cm q 0.5 0 0 0.5 9 9 cm % Q in a comment\n/P << /A (Q \\) Q (Q)) /B <51> >> DP /Q ri', // two states left open
    '/OC /MC0 BDC 2 0 0 2 0 0 cm 1 0 0 RG',
    'q BI /W 4 /H 1 /BPC 8 /CS /G ID \x01 Q\x02 EI Q 5 0 0 5 0 0 cm', // Q inside of a picture
    'q 7 0 0 7 0 0 cm /P << /Q (>>) /R [(Q) 3 (Q)] >> DP',
  ];
  const n = contents.length;
  const base = F.write([
    '<< /Type /Catalog /Pages 2 0 R >>',
    `<< /Type /Pages /Kids [${Array.from({ length: n + 2 }, (_, i) => `${3 + i} 0 R`).join(' ')}] /Count ${n + 2} /MediaBox [0 0 612 792] /Resources 20 0 R >>`,
    ...contents.map((_, i) => page(`/Contents [${10 + i} 0 R]${i === 1 ? ' /CropBox [100 200 500 700]' : ''}${i === 2 ? ' /UserUnit 2' : ''}`)),
    page(''), page('/Contents 19 0 R'), 'null',
    ...contents.map((text) => ({ dict: '', data: Buffer.from(text, 'latin1') })), ...Array(5).fill('null'),
    { dict: '/Filter /FlateDecode', data: zlib.deflateSync(Buffer.from('q 1 0 0 1 5 5 cm Q')) },
    '<< /ProcSet [/PDF] >>',
  ]);
  const engine = await open(base);
  const ids = engine.model().pages.map((p) => p.id);
  run(engine, { kind: 'addNumbers', pages: ids, format: '1', start: 1, place: 'bottom-left', size: 12, color: red });
  const bytes = await save(engine, base);
  const places = [];
  for (let i = 1; i <= n + 2; i++) places.push((await pageText(bytes, i)).at(-1));
  assert.deepEqual(places.map((p) => [p.text, ...p.at]), [['1', 28, 28], ['2', 120, 220], ['3', 14, 14], ['4', 28, 28], ['5', 28, 28], ['6', 28, 28]]);
  run(engine, { kind: 'removeMarks', what: 'numbers' });
  assert.deepEqual(engine.model().pages.map((p) => p.numbers).filter(Boolean), []);
});

test('content that ends in a comment or a picture without a line end: the number after it is still drawn', async () => {
  for (const text of ['q 5 0 0 5 0 0 cm % a comment', 'q 9 0 0 9 0 0 cm BI /W 4 /H 1 /BPC 8 /CS /G ID \x01\x02\x03\x04 EI']) {
    const base = F.write(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 612 792] >>', '<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>', { dict: '', data: Buffer.from(text, 'latin1') }]);
    const engine = await open(base);
    run(engine, { kind: 'addNumbers', pages: ['3R'], format: '1', start: 7, place: 'bottom-left', size: 12, color: red });
    const [number] = await pageText(await save(engine, base), 1);
    assert.deepEqual([number?.text, ...(number?.at ?? [])], ['7', 28, 28], text);
  }
});

test('a page whose content closes more than it opened, or that cannot be read, gets nothing over it', async () => {
  for (const content of [{ dict: '', data: Buffer.from('q Q Q 2 0 0 2 0 0 cm') }, { dict: '/Filter /ASCII85Decode', data: Buffer.from('87cUR~>') }, { dict: '/Filter /FlateDecode', data: Buffer.from('nothing') }]) {
    const base = F.write(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /MediaBox [0 0 300 300] >>', '<< /Type /Page /Parent 2 0 R >>', '<< /Type /Page /Parent 2 0 R /Contents 5 0 R >>', content]);
    const engine = await open(base);
    const [a, b] = engine.model().pages.map((p) => p.id);
    const op = { kind: 'addWatermark', pages: [a, b], text: 'X', color: red, opacity: 0.2, diagonal: false, scale: 0.5 };
    assert.throws(() => run(engine, op), (err) => err.code === 'blocked' && /page 2/.test(err.message));
    assert.equal(Buffer.compare(Buffer.from((await engine.snapshot().build(RUN)).bytes), base), 0);
    assert.ok(run(engine, { ...op, pages: [a] }));
  }
});

// ----- flatten -----

/** F.rich without the values no picture in the file belongs to. */
const flatBase = (layout) => {
  const bytes = F.rich(layout);
  if (layout.layout === 'stream') return null;
  return Buffer.from(bytes.toString('latin1').replace('/V (read only)', '              ').replace('/V [(Tamil)] /I [0]', '                   ').replace('/V (in)', '       '), 'latin1');
};

test('flatten: comments and fields are drawn by the page, at their place, with their text; the rest stays; undone, reopened, with other marks', async () => {
  for (const layout of Object.values(LAYOUTS)) {
    const base = flatBase(layout);
    if (!base) continue;
    const engine = await open(base);
    const [one, two, , four] = engine.model().pages.map((p) => p.id);
    run(engine, { kind: 'addNumbers', pages: [one], format: '1', start: 7, place: 'bottom-left', size: 10, color: red });
    run(engine, { kind: 'addText', page: one, rect: [300, 200, 500, 240], text: 'Flat text', color: red });
    run(engine, { kind: 'addText', page: four, rect: [100, 100, 130, 300], text: 'Turned text', color: red, rotate: 90 });
    run(engine, { kind: 'addMarkup', page: two, style: 'highlight', quads: [72, 700, 160, 700, 72, 686, 160, 686], color: [1, 1, 0], text: 'a comment' });
    run(engine, { kind: 'addNote', page: one, at: [400, 500], text: 'stays' });
    run(engine, { kind: 'addReply', id: engine.model().contents.find((c) => c.id === two).annots.find((a) => a.own).id, text: 'an answer' });
    const name_ = engine.model().contents[0].fields.find((f) => f.name === 'name');
    run(engine, { kind: 'setField', id: name_.id, value: 'Kumar' });
    const before = engine.model();
    const textBefore = await seen(await save(engine, base), async (doc) => (await (await doc.getPage(1)).getAnnotations()).length);
    const step = run(engine, { kind: 'flatten', comments: true, fields: true });
    assert.equal(step.label, 'Flatten');
    const flat = engine.model();
    assert.deepEqual(flat.contents.flatMap((c) => c.fields), []);
    assert.deepEqual(flat.contents.flatMap((c) => c.annots.map((a) => a.text)).sort(), ['', 'An old note', 'stays'], 'the note, and the comments of another program');
    const bytes = await save(engine, base);
    const texts = await pageText(bytes, 1);
    assert.deepEqual(texts.slice(-4).map((t) => t.text), ['7', 'Kumar', '4', 'Flat text'], '(4: the mark of a radio button)');
    assert.ok(Math.abs(texts.at(-1).at[0] - 302) < 4 && texts.at(-1).at[1] > 222 && texts.at(-1).at[1] < 240, JSON.stringify(texts.at(-1)));
    const turned = (await pageText(bytes, 4)).at(-1);
    assert.deepEqual([turned.text, turned.turn], ['Turned text', 90]);
    assert.ok(turned.at[0] > 100 && turned.at[0] < 130 && Math.abs(turned.at[1] - 102) < 4, JSON.stringify(turned));
    assert.ok(await seen(bytes, async (doc) => (await doc.getFieldObjects()) === null && (await (await doc.getPage(1)).getAnnotations()).length < textBefore));
    // Later marks and a second flatten keep the first one.
    const again = await open(bytes);
    assert.deepEqual(again.model(), { ...flat, file: again.model().file });
    run(again, { kind: 'addText', page: one, rect: [300, 100, 500, 140], text: 'Second', color: red });
    run(again, { kind: 'flatten', comments: true, fields: false });
    run(again, { kind: 'removeMarks', what: 'numbers' });
    assert.deepEqual((await pageText(await save(again, bytes), 1)).slice(-3).map((t) => t.text), ['4', 'Flat text', 'Second']);
    assert.throws(() => run(again, { kind: 'flatten', comments: true, fields: true }), /nothing to flatten/);
    engine.undo(step);
    assert.deepEqual(engine.model(), before);
    engine.redo(step);
    assert.deepEqual(engine.model(), flat);
  }
});

test('flatten is refused with the reason when the page would look different; nothing is changed then', async () => {
  const refused = async (base, text, prepare = () => {}, what = { comments: true, fields: true }) => {
    const engine = await open(base);
    prepare(engine);
    const before = JSON.stringify(engine.model());
    const bytes = await save(engine, base);
    assert.throws(() => run(engine, { kind: 'flatten', ...what }), (err) => text.test(err.message), String(text));
    assert.equal(JSON.stringify(engine.model()), before);
    assert.equal(Buffer.compare(Buffer.from(await save(engine, base)), Buffer.from(bytes)), 0);
  };
  await refused(F.rich(), /“name” on page 1 has a value, but the file has no picture/);
  await refused(F.write(['<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R] /NeedAppearances true >> >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 300 300] >>', '<< /Type /Page /Parent 2 0 R /Annots [4 0 R] >>', '<< /Type /Annot /Subtype /Widget /FT /Tx /T (a) /Rect [10 10 90 30] >>']), /draw its fields itself/);
  await refused(F.rich(), /nothing to flatten/, undefined, { comments: true, fields: false });
  // An own highlight over the highlight of another program, which stays: it would go behind it.
  await refused(F.rich(), /page 2 something to flatten lies over/, (engine) => run(engine, { kind: 'addMarkup', page: engine.model().pages[1].id, style: 'highlight', quads: [72, 736, 160, 736, 72, 716, 160, 716], color: red }), { comments: true, fields: false });
  const engine = await open(F.rich());
  assert.throws(() => run(engine, { kind: 'flatten', comments: 1, fields: true }), { code: 'invalid' });
});

// ----- document properties -----

/** What pdf.js reads: the info dictionary and the XML description. */
const about = (bytes) => seen(bytes, async (doc) => {
  const { info, metadata } = await doc.getMetadata();
  return { info: [info.Title, info.Author, info.Subject, info.Keywords], xmp: metadata && ['dc:title', 'dc:creator', 'dc:description', 'pdf:keywords', 'dc:subject'].map((key) => metadata.get(key)), raw: metadata?.getRaw() };
});
const tree = (more = '') => ['<< /Type /Catalog /Pages 2 0 R /Metadata 4 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 300 300] >>', `<< /Type /Page /Parent 2 0 R ${more}>>`];
const xmpFile = (xml, trailer = '') => F.write([...tree(), { dict: '/Type /Metadata /Subtype /XML', data: Buffer.from(xml) }, '<< /Title (Old) /Producer (P) >>'], { trailer });
const RDF = 'xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"';
const packet = (inner) => `<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF ${RDF}>${inner}</rdf:RDF></x:xmpmeta><?xpacket end="w"?>`;

test('document properties: set, changed, taken out, undone; a file without any gets its first ones; the rest of the file stays', async () => {
  for (const layout of Object.values(LAYOUTS)) {
    const base = F.rich(layout);
    const engine = await open(base);
    const before = engine.model();
    const values = { title: 'Yearly (report) 2026', author: 'தமிழ் Asha', subject: 'été', keywords: 'one, two' };
    const step = run(engine, { kind: 'setProperties', ...values, title: '  Yearly (report)\n2026 ' });
    assert.deepEqual(step.change, { properties: values, contents: [] });
    let bytes = await save(engine, base);
    assert.deepEqual((await about(bytes)).info, Object.values(values));
    const again = await open(bytes);
    assert.deepEqual(again.model(), { ...engine.model(), file: again.model().file });
    run(again, { kind: 'setProperties', author: '' });
    assert.equal(run(again, { kind: 'setProperties', title: values.title }), null, 'nothing new');
    bytes = await save(again, bytes);
    assert.deepEqual((await about(bytes)).info.map((v) => v || ''), [values.title, '', values.subject, values.keywords]);
    engine.undo(step);
    assert.deepEqual(engine.model(), before);
    assert.equal(Buffer.compare(Buffer.from((await engine.snapshot().build(RUN)).bytes), base), 0);
    engine.redo(step);
    run(engine, { kind: 'addPage', like: before.pages[0].id, before: null });
    await save(engine, base);
    const part = await open(engine.read({ kind: 'extract', pages: [before.pages[0].id] }).data);
    assert.equal(part.model().properties.title, values.title);
  }
  const engine = await open(F.rich());
  for (const wrong of [{ title: 5 }, { author: 'x'.repeat(5001) }, { keywords: 'a\0b' }]) assert.throws(() => run(engine, { kind: 'setProperties', ...wrong }), { code: 'invalid' });
});

test('document properties: the XML description says the same afterwards, in every form it can have', async () => {
  const forms = {
    elements: packet(`<rdf:Description rdf:about="uuid:1" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:pdf="http://ns.adobe.com/pdf/1.3/" xmlns:xmp="http://ns.adobe.com/xap/1.0/"><dc:title><rdf:Alt><rdf:li xml:lang="de">Alt</rdf:li><rdf:li xml:lang="x-default">Old &amp; &#x201c;good&#8221;</rdf:li></rdf:Alt></dc:title><dc:creator><rdf:Seq><rdf:li>A</rdf:li><rdf:li>B</rdf:li></rdf:Seq></dc:creator><dc:subject><rdf:Bag><rdf:li>old</rdf:li></rdf:Bag></dc:subject><pdf:Keywords>old</pdf:Keywords><xmp:CreatorTool>Tool</xmp:CreatorTool></rdf:Description>`),
    attributes: packet(`<rdf:Description rdf:about='uuid:1' xmlns:q="http://purl.org/dc/elements/1.1/" xmlns:pdf="http://ns.adobe.com/pdf/1.3/" xmlns:xmp="http://ns.adobe.com/xap/1.0/" q:title="Old &amp; &#x201c;good&#8221;" pdf:Keywords='old' xmp:CreatorTool="Tool"/><rdf:Description rdf:about='uuid:1' xmlns:q="http://purl.org/dc/elements/1.1/"><q:creator><rdf:Seq><rdf:li>A; B</rdf:li></rdf:Seq></q:creator><q:description/></rdf:Description>`),
  };
  for (const [form, xml] of Object.entries(forms)) {
    const base = xmpFile(xml); // no info dictionary
    const engine = await open(base);
    assert.deepEqual(engine.model().properties, { title: 'Old & “good”', author: 'A; B', subject: '', keywords: 'old' }, form);
    run(engine, { kind: 'setProperties', title: 'New <b> & "c"', subject: 'About தமிழ்' });
    let bytes = await save(engine, base);
    let now = await about(bytes);
    assert.deepEqual([now.info[0], now.info[2]], ['New <b> & "c"', 'About தமிழ்']);
    const titleOf = (value) => (typeof value === 'string' ? value : value['x-default'] ?? Object.values(value)[0]);
    assert.equal(titleOf(now.xmp[0]), 'New <b> & "c"');
    assert.match(now.raw, /Tool/);
    assert.equal((now.raw.match(/:title/g) ?? []).length, 2, 'one title, opened and closed');
    assert.ok(now.raw.includes('rdf:about="uuid:1"') || now.raw.includes("rdf:about='uuid:1'"));
    run(engine, { kind: 'setProperties', title: '', author: 'Asha', keywords: 'one, two; three' });
    bytes = await save(engine, base);
    now = await about(bytes);
    assert.doesNotMatch(now.raw, /:title/);
    assert.deepEqual([now.xmp[1], now.xmp[3], now.xmp[4]].map(String), ['Asha', 'one, two; three', 'one,two,three']);
    assert.deepEqual((await open(bytes)).model().properties, { title: '', author: 'Asha', subject: 'About தமிழ்', keywords: 'one, two; three' });
  }
  // The info dictionary of the file is changed, not replaced.
  const base = xmpFile(forms.elements, '/Info 5 0 R');
  const engine = await open(base);
  assert.equal(engine.model().properties.title, 'Old');
  run(engine, { kind: 'setProperties', title: 'New' });
  assert.match(Buffer.from((await save(engine, base)).subarray(base.length)).toString('latin1'), /5 0 obj\s*<< \/Title \(New\) \/Producer \(P\) >>/);
});

test('document properties: a description that is not safe to change refuses the change with the reason; a hostile one takes no time', async () => {
  const good = '<rdf:Description xmlns:dc="http://purl.org/dc/elements/1.1/"/>';
  const bad = { doctype: `<!DOCTYPE a [<!ENTITY b "c">]>${packet(good)}`, comment: packet(`<!-- <dc:title>x</dc:title> -->${good}`), text: 'nothing', utf16: Buffer.from(packet(good), 'utf16le'), twice: packet(`${good}<rdf:Description xmlns:dc="urn:other"/>`), noend: packet('').replace('</rdf:RDF>', '') };
  for (const [form, xml] of Object.entries(bad)) {
    const base = xmpFile(xml);
    const engine = await open(base);
    assert.throws(() => run(engine, { kind: 'setProperties', title: 'a' }), (err) => err.code === 'blocked' && /XMP/.test(err.message), form);
    assert.equal(Buffer.compare(Buffer.from((await engine.snapshot().build(RUN)).bytes), base), 0);
  }
  for (const part of ['<dc:title ', '<dc:title>', '<dc:title a="', ' xmlns:dc="http://purl.org/dc/elements/1.1/"', '<rdf:li>', 'dc:title= ', 'a']) {
    const engine = await open(xmpFile(packet(good + part.repeat(Math.floor(3e6 / part.length)))));
    const start = performance.now();
    engine.model();
    try {
      run(engine, { kind: 'setProperties', title: 'a' });
    } catch (err) {
      assert.equal(err.code, 'blocked');
    }
    assert.ok(performance.now() - start < 3000, `${part}: ${performance.now() - start} ms`);
  }
});

// ----- bookmarks, answers, files, crop, making fields -----

/** The bookmarks as pdf.js reads them: [title, bold, page index, place, children]. */
const outline = (bytes) =>
  seen(bytes, async (doc) => {
    const walk = async (items) => {
      const out = [];
      for (const item of items ?? []) {
        const dest = typeof item.dest === 'string' ? await doc.getDestination(item.dest) : item.dest;
        out.push([item.title, item.bold, dest ? await doc.getPageIndex(dest[0]) : (item.url ?? null), dest ? dest.slice(2) : null, await walk(item.items)]);
      }
      return out;
    };
    return walk(await doc.getOutline());
  });
const names = (list) => list.map(([title, , , , kids]) => (kids.length ? [title, names(kids)] : title));

test('bookmarks: read, add, rename, move, point to another place, delete; one step each', async () => {
  const base = F.rich();
  const engine = await open(base);
  const model = engine.model();
  const [first, last] = model.bookmarks;
  assert.deepEqual(model.bookmarks, [
    { id: '6R', title: 'First part', level: 0, to: model.pages[0].id, view: ['Fit'] },
    { id: '7R', title: 'Last part', level: 0, to: model.pages[4].id, view: ['XYZ', 0, 700, 0] },
  ]);
  const add = run(engine, { kind: 'addBookmark', title: ' Ünder (1)\n ', page: model.pages[1].id, at: [10, 500], parent: first.id, before: null });
  const mine = add.change.bookmarks[1];
  assert.deepEqual([mine.title, mine.level, mine.to, mine.view], ['Ünder (1)', 1, model.pages[1].id, ['XYZ', 10, 500, null]]);
  run(engine, { kind: 'changeBookmark', id: last.id, title: '最後' });
  assert.deepEqual(await outline(await save(engine, base)), [['First part', false, 0, [], [['Ünder (1)', false, 1, [10, 500, null], []]]], ['最後', false, 4, [0, 700, 0], []]]);
  run(engine, { kind: 'moveBookmark', id: last.id, parent: mine.id, before: null });
  assert.deepEqual(names(await outline(await save(engine, base))), [['First part', [['Ünder (1)', ['最後']]]]]);
  assert.throws(() => run(engine, { kind: 'moveBookmark', id: first.id, parent: last.id, before: null }), /below itself/);
  assert.throws(() => run(engine, { kind: 'moveBookmark', id: first.id, parent: first.id, before: null }), /below itself/);
  assert.equal(run(engine, { kind: 'moveBookmark', id: mine.id, parent: first.id, before: mine.id }), null);
  run(engine, { kind: 'moveBookmark', id: mine.id, parent: null, before: first.id });
  run(engine, { kind: 'changeBookmark', id: mine.id, page: model.pages[2].id, at: [0, 300] });
  assert.deepEqual(names(await outline(await save(engine, base))), [['Ünder (1)', ['最後']], 'First part']);
  const step = run(engine, { kind: 'deleteBookmark', id: mine.id });
  assert.deepEqual(step.change.bookmarks.map((b) => b.title), ['First part']);
  assert.deepEqual(step.change.contents, []);
  const bytes = await save(engine, base);
  assert.deepEqual(names(await outline(bytes)), ['First part']);
  run(engine, { kind: 'deleteBookmark', id: first.id });
  assert.deepEqual(await outline(await save(engine, base)), []);
  engine.undo(step);
  // A page that is gone: its bookmark stays and says so.
  const again = await open(bytes);
  const gone = run(again, { kind: 'deletePages', pages: [model.pages[0].id] });
  assert.equal(gone.change.bookmarks[0].to, undefined);
});

test('bookmarks: the first one of a file without any; closed ones stay closed; wrong ops', async () => {
  const base = F.plain();
  const engine = await open(base);
  const page = engine.model().pages[0].id;
  const add = (title, parent = null) => run(engine, { kind: 'addBookmark', title, page, at: [0, 400], parent, before: null }).change.bookmarks.find((b) => b.title === title).id;
  const a = add('A');
  add('B', a);
  assert.deepEqual(names(await outline(await save(engine, base))), [['A', ['B']]]);
  for (const op of [
    { kind: 'addBookmark', title: ' ', page, at: [0, 0], parent: null, before: null }, { kind: 'addBookmark', title: 'x', page, at: [0, Infinity], parent: null, before: null },
    { kind: 'addBookmark', title: 'x', page: '99R', at: [0, 0], parent: null, before: null }, { kind: 'addBookmark', title: 'x', page, at: [0, 0], parent: '99R', before: null },
    { kind: 'changeBookmark', id: a, page }, { kind: 'deleteBookmark', id: page }, { kind: 'moveBookmark', id: a, parent: null }, { kind: 'addBookmark', title: 'x'.repeat(1001), page, at: [0, 0], parent: null, before: null },
  ]) assert.throws(() => run(engine, op), { name: 'EngineRefusal' });

  // Counts of closed bookmarks: negative = the number that would show.
  const list = ['<< /Type /Catalog /Pages 2 0 R /Outlines 4 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] >>', '<< /First 5 0 R /Last 5 0 R /Count 1 >>', '<< /Title (Top) /Parent 4 0 R /First 6 0 R /Last 6 0 R /Count -1 /F 2 /A << /S /URI /URI (https://example.com/) >> >>', '<< /Title (Low) /Parent 5 0 R /Dest [0 /Fit] >>'];
  const closed = await open(F.write(list));
  assert.deepEqual(closed.model().bookmarks, [{ id: '5R', title: 'Top', level: 0, href: 'https://example.com/', closed: true, bold: true }, { id: '6R', title: 'Low', level: 1, to: '3R', view: ['Fit'] }]);
  run(closed, { kind: 'addBookmark', title: 'New', page: '3R', at: [0, 9], parent: '5R', before: '6R' });
  const text = Buffer.from(await save(closed, F.write(list))).toString('latin1');
  assert.match(text, /5 0 obj[^>]*\/Count -2/);
  assert.equal(closed.model().bookmarks[0].closed, true);

  // Bookmarks that go in a circle: not changed, everything else can be.
  const ring = F.write([...list.slice(0, 5), '<< /Title (Low) /Parent 5 0 R /Next 5 0 R >>']);
  const locked = await open(ring);
  assert.match(locked.model().bookmarksLocked, /errors/);
  assert.throws(() => run(locked, { kind: 'deleteBookmark', id: '6R' }), (err) => err.code === 'blocked');
  assert.ok(run(locked, { kind: 'rotatePages', pages: ['3R'], by: 90 }));
  await save(locked, ring);
});

test('bookmarks: more levels than can be read again are refused, the others stay', async () => {
  const base = F.plain();
  const engine = await open(base);
  let parent = null;
  const add = () => run(engine, { kind: 'addBookmark', title: 'x', page: '3R', at: [0, 0], parent, before: null }).change.bookmarks.at(-1).id;
  assert.throws(() => { for (let i = 0; i < 200; i++) parent = add(); }, /too many bookmarks/);
  const { bookmarks, bookmarksLocked } = engine.model();
  assert.deepEqual([bookmarks.length, bookmarksLocked], [101, undefined]);
  await save(engine, base);
});

test('answers to comments: in the thread, hidden on the page as in Acrobat, changed and deleted', async () => {
  const base = F.rich();
  const engine = await open(base);
  const [, two] = engine.model().contents;
  const note = two.annots.find((a) => a.type === 'note');
  const link = run(engine, { kind: 'addLink', page: two.id, rect: [10, 10, 60, 20], href: 'https://example.com/' }).change.contents[0].annots.at(-1);
  const step = run(engine, { kind: 'addReply', id: note.id, text: 'Yes', author: 'Boss', date: 1e12 });
  const reply = step.change.contents[0].annots.at(-1);
  assert.deepEqual([reply.type, reply.text, reply.replyTo, reply.author, reply.hidden], ['note', 'Yes', note.id, 'Boss', true]);
  const second = run(engine, { kind: 'addReply', id: reply.id, text: 'Good', author: 'A' }).change.contents[0].annots.at(-1);
  assert.equal(second.replyTo, note.id, 'an answer to an answer hangs on the first comment');
  assert.throws(() => run(engine, { kind: 'addReply', id: link.id, text: 'x' }), /cannot have an answer/);
  assert.equal(run(engine, { kind: 'addReply', id: note.id, text: '  ' }), null);
  run(engine, { kind: 'changeAnnot', id: reply.id, text: 'Yes, please' });
  const bytes = await save(engine, base);
  const found = await seen(bytes, async (doc) => (await doc.getPage(2)).getAnnotations({ intent: 'any' }));
  assert.deepEqual(found.filter((a) => a.inReplyTo).map((a) => [a.contentsObj.str, a.inReplyTo, a.replyType, a.titleObj.str]), [['Yes, please', note.id, 'R', 'Boss'], ['Good', note.id, 'R', 'A']]);
  const gone = run(engine, { kind: 'deleteAnnots', ids: [note.id] });
  assert.equal(gone.change.contents[0].annots.some((a) => a.replyTo), false, 'the answers go with their comment');
});

test('several files as pages in one step: PDFs with their bookmarks, pictures, bookmarks for each file', async () => {
  const base = F.rich({ pages: 3 });
  const engine = await open(base);
  const ids = engine.model().pages.map((p) => p.id);
  const pdf = (bytes, name) => ({ type: 'pdf', name, data: new Uint8Array(bytes) });
  const step = run(engine, { kind: 'insertFiles', files: [pdf(F.rich({ layout: 'stream', pages: 3 }), 'other.pdf'), { type: 'picture', name: 'wide.png', data: png(200, 100) }, pdf(F.plain(), 'plain.pdf')], before: ids[1], size: null, margin: 0, bookmarks: true });
  assert.equal(step.change.pages.length, 8);
  assert.deepEqual(step.change.pages.map((p) => p.box.slice(2)), [[612, 792], [612, 792], [612, 792], [400, 300], [150, 75], [300, 400], [612, 792], [400, 300]]);
  const bytes = await save(engine, base);
  const marks = await outline(bytes);
  assert.deepEqual(names(marks), ['First part', ['other', ['First part', 'Last part']], 'wide', 'plain', 'Last part']);
  assert.deepEqual(marks.map((m) => m[2]), [0, 1, 4, 5, 7]);
  assert.deepEqual(marks[1][4].map((m) => [m[2], m[3]]), [[1, []], [3, [0, 700, 0]]]);
  assert.ok((await drawn(bytes, 5)) > 3);
  engine.undo(step);
  assert.equal(engine.model().pages.length, 3);
  const fitted = run(engine, { kind: 'insertFiles', files: [{ type: 'picture', name: 'wide.png', data: png(2000, 100) }], before: null, size: [595, 842], margin: 36, bookmarks: false });
  assert.deepEqual(fitted.change.pages.at(-1).box, [0, 0, 842, 595]);
  assert.equal(fitted.change.bookmarks.length, 2);
  // A picture with more pixels than a page has points does not make a huge page.
  assert.deepEqual(run(engine, { kind: 'insertFiles', files: [{ type: 'picture', name: 'l.png', data: png(3000, 30) }], before: null, size: null, margin: 0, bookmarks: false }).change.pages.at(-1).box.slice(2), [1191, 11.91]);
});

test('a merge with a file that is signed, encrypted, damaged or no PDF is refused whole, with its name', async () => {
  const engine = await open(F.rich());
  const before = JSON.stringify(engine.model());
  const good = { type: 'pdf', name: 'good.pdf', data: new Uint8Array(F.plain()) };
  const signed = F.write(['<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R] /SigFlags 3 >> >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /Annots [4 0 R] >>', '<< /Type /Annot /Subtype /Widget /FT /Sig /T (s) /Rect [0 0 1 1] /V << /Type /Sig /Filter /X /ByteRange [0 1 2 3] /Contents <00> >> >>']);
  for (const [name, data] of [['signed.pdf', signed], ['locked.pdf', F.plain({ trailer: '/Encrypt << /Filter /Standard >>' })], ['cut.pdf', F.rich().subarray(0, 900)], ['text.pdf', Buffer.from('hello')]]) {
    assert.throws(() => run(engine, { kind: 'insertFiles', files: [good, { type: 'pdf', name, data: new Uint8Array(data) }], before: null, size: null, margin: 0, bookmarks: true }), (err) => err.code === 'blocked' && err.message.includes(name));
  }
  assert.throws(() => run(engine, { kind: 'insertFiles', files: [good, { type: 'picture', name: 'bad.png', data: new Uint8Array(20) }], before: null, size: null, margin: 0, bookmarks: true }), /bad\.png/);
  assert.equal(JSON.stringify(engine.model()), before);
});

test('crop: as the reader sees the page, turned pages too; hidden, not removed; taken away again', async () => {
  const base = F.rich();
  const engine = await open(base);
  const [one, , , turned] = engine.model().pages;
  const step = run(engine, { kind: 'cropPages', pages: [one.id, turned.id], margins: [10, 20, 30, 40] });
  assert.deepEqual([step.change.pages[0].box, step.change.pages[0].cropped], [[10, 40, 582, 772], true]);
  // Turned by 90: the reader's left side is the bottom of the paper.
  assert.deepEqual(step.change.pages[3].box, [20, 10, 572, 762]);
  assert.equal(step.change.pages[1].cropped, undefined);
  const bytes = await save(engine, base);
  await seen(bytes, async (doc) => {
    assert.deepEqual((await doc.getPage(1)).view, [10, 40, 582, 772]);
    assert.equal((await (await doc.getPage(1)).getTextContent()).items[0].str, 'Page 1 needle', 'the text is still in the file');
  });
  run(engine, { kind: 'cropPages', pages: [one.id], margins: [5, 0, 0, 0] });
  assert.deepEqual(engine.model().pages[0].box, [15, 40, 582, 772]);
  assert.throws(() => run(engine, { kind: 'cropPages', pages: [one.id], margins: [300, 0, 300, 0] }), /too small/);
  assert.throws(() => run(engine, { kind: 'cropPages', pages: [one.id], margins: [-1, 0, 0, 0] }), { name: 'EngineRefusal' });
  assert.equal(run(engine, { kind: 'cropPages', pages: [one.id], margins: [0, 0, 0, 0] }), null);
  run(engine, { kind: 'uncropPages', pages: engine.model().pages.map((p) => p.id) });
  assert.ok(engine.model().pages.every((p) => !p.cropped));
  assert.deepEqual(engine.model().pages[0].box, [0, 0, 612, 792]);
  assert.equal(run(engine, { kind: 'uncropPages', pages: [one.id] }), null);
  // Large units: the margins are points of the paper, not of the page.
  const large = await open(F.plain({ page: '/UserUnit 2' }));
  assert.equal(large.model().pages[0].unit, 2);
  assert.deepEqual(run(large, { kind: 'cropPages', pages: ['3R'], margins: [20, 40, 0, 0] }).change.pages[0].box, [10, 0, 300, 380]);
  // A crop box that comes from the page tree.
  const tree = F.write(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 /CropBox [50 50 200 200] >>', '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] >>']);
  const other = await open(tree);
  assert.equal(other.model().pages[0].cropped, true);
  run(other, { kind: 'uncropPages', pages: ['3R'] });
  assert.deepEqual((await seen(await save(other, tree), async (doc) => (await doc.getPage(1)).view)), [0, 0, 300, 300]);
});

for (const [title, make] of [['with a form', () => F.rich()], ['without a form', () => F.plain()]]) {
  test(`making form fields in a file ${title}: text, check box, dropdown, signature place; filled in, changed, moved, deleted`, async () => {
    const base = make();
    let engine = await open(base);
    const page = engine.model().pages[0].id;
    const old = engine.model().contents[0]?.fields.length ?? 0;
    const add = (type, y, more = {}) => run(engine, { kind: 'addField', page, type, rect: [50, y, 200, y + 24], name: `my ${type}`, ...more }).change.contents[0].fields.at(-1);
    const text = add('text', 300, { label: 'Your name', required: true });
    const check = run(engine, { kind: 'addField', page, type: 'check', rect: [50, 250, 64, 264], name: 'my check' }).change.contents[0].fields.at(-1);
    const combo = add('combo', 200, { options: ['Tea', 'Coffee'], size: 0 });
    const sign = add('signature', 100);
    assert.deepEqual([text, check, combo, sign].map((f) => [f.type, f.own, f.locked]), [['text', true, undefined], ['check', true, undefined], ['combo', true, undefined], ['signature', true, sign.locked]]);
    assert.deepEqual([text.required, text.label, combo.options.map((o) => o.value)], [true, 'Your name', ['Tea', 'Coffee']]);
    run(engine, { kind: 'setField', id: text.id, value: 'Asha' });
    run(engine, { kind: 'setField', id: check.boxes[0].id, value: true });
    run(engine, { kind: 'setField', id: combo.id, value: 'Coffee' });
    let bytes = await save(engine, base);
    const seenFields = (await annots(bytes)).filter((a) => a.fieldName?.startsWith('my '));
    assert.deepEqual(seenFields.map((a) => [a.fieldName, a.fieldType, a.fieldValue]), [['my text', 'Tx', 'Asha'], ['my check', 'Btn', 'Yes'], ['my combo', 'Ch', ['Coffee']], ['my signature', 'Sig', null]]);
    assert.ok((await drawn(bytes)) > 10);
    assert.doesNotMatch(Buffer.from(bytes.subarray(base.length)).toString('latin1'), /NeedAppearances|SigFlags/);

    // The file is opened again: the fields are still ours.
    engine = await open(bytes);
    const fields = engine.model().contents[0].fields;
    assert.deepEqual(fields.filter((f) => f.own).map((f) => f.name), ['my text', 'my check', 'my combo', 'my signature']);
    for (const op of [{ name: 'my check' }, { name: 'a.b' }, { name: '' }]) assert.throws(() => run(engine, { kind: 'changeField', id: text.id, ...op }), { name: 'EngineRefusal' });
    if (old) {
      const other = fields.find((f) => !f.own);
      assert.throws(() => run(engine, { kind: 'deleteFields', ids: [other.id] }), /another program/);
      assert.throws(() => run(engine, { kind: 'moveFields', ids: [other.id], dx: 1, dy: 1 }), /another program/);
      assert.throws(() => run(engine, { kind: 'addField', page, type: 'text', rect: [0, 0, 50, 20], name: 'name' }), /already/);
    }
    run(engine, { kind: 'changeField', id: text.id, name: 'new name', label: '', required: false, multiline: true, size: 9, rect: [60, 300, 260, 360] });
    run(engine, { kind: 'changeField', id: combo.id, options: ['Tea', 'Water'] });
    run(engine, { kind: 'changeField', id: check.id, rect: [50, 250, 80, 280] });
    run(engine, { kind: 'moveFields', ids: [text.id, sign.id], dx: 5, dy: -5 });
    const now = Object.fromEntries(engine.model().contents[0].fields.map((f) => [f.id, f]));
    assert.deepEqual([now[text.id].name, now[text.id].label, now[text.id].required, now[text.id].multiline, now[text.id].value, now[text.id].boxes[0].rect], ['new name', undefined, undefined, true, 'Asha', [65, 295, 265, 355]]);
    assert.deepEqual([now[combo.id].value, now[combo.id].options.length, now[check.id].value], ['', 2, 'Yes']);
    const again = await save(engine, bytes);
    assert.ok((await drawn(again)) > 8);
    const step = run(engine, { kind: 'deleteFields', ids: [text.id, check.id, combo.id, sign.id] });
    assert.equal(step.change.contents[0].fields.length, old);
    const left = await save(engine, bytes);
    const boxes = async (file) => (await annots(file)).filter((a) => a.fieldType).map((a) => a.id);
    assert.deepEqual(await boxes(left), await boxes(base), 'only the boxes of the original file are left');
  });
}

test('a page is deleted: the name of a field FileStudio made on it is free again; undo brings the field back', async () => {
  const base = F.rich();
  const engine = await open(base);
  const [one, two] = engine.model().pages.map((p) => p.id);
  const add = (page) => run(engine, { kind: 'addField', page, type: 'text', rect: [10, 10, 100, 30], name: 'Text 1' });
  add(two);
  const before = JSON.stringify(engine.model());
  const gone = run(engine, { kind: 'deletePages', pages: [two] });
  const again = add(one);
  assert.deepEqual((await annots(await save(engine, base))).filter((a) => a.fieldName === 'Text 1').length, 1);
  engine.undo(again);
  engine.undo(gone);
  assert.equal(JSON.stringify(engine.model()), before);
  assert.throws(() => add(one), /already/);
});

test('making form fields: what is not possible says why', async () => {
  const engine = await open(F.plain());
  const page = engine.model().pages[0].id;
  const op = { kind: 'addField', page, type: 'text', rect: [10, 10, 100, 30], name: 'a' };
  for (const more of [{ type: 'button' }, { rect: [900, 900, 950, 950] }, { name: 'x'.repeat(201) }, { type: 'combo' }, { type: 'combo', options: ['a', 'a'] }, { type: 'combo', options: [''] }, { size: 999 }]) assert.throws(() => run(engine, { ...op, ...more }), { name: 'EngineRefusal' });
  run(engine, op);
  assert.throws(() => run(engine, op), /already/);
});

// ----- review of flatten and properties -----

/** One page with a form. `kids`: the annotations, from object 5 on; object 4 is an empty drawing. */
const formFile = (annots, objects) => F.write([
  `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${objects.map((_, i) => `${i + 5} 0 R`).join(' ')}] /DA (/Helv 0 Tf 0 g) >> >>`,
  '<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 300 300] >>',
  `<< /Type /Page /Parent 2 0 R /Annots [${annots}] >>`,
  { dict: '/Type /XObject /Subtype /Form /BBox [0 0 10 10]', data: Buffer.from('0 0 10 10 re f') },
  ...objects,
]);

/** The form is not flattened and nothing changes. */
const notFlattened = async (base, text) => {
  const engine = await open(base);
  assert.throws(() => run(engine, { kind: 'flatten', comments: false, fields: true }), (err) => err.code === 'blocked' && text.test(err.message));
  assert.equal(Buffer.compare(Buffer.from((await engine.snapshot().build(RUN)).bytes), base), 0);
};

test('flatten: a chosen list entry without a picture is not lost silently', async () => {
  await notFlattened(formFile('5 0 R', ['<< /Type /Annot /Subtype /Widget /FT /Ch /T (langs) /Rect [10 10 90 60] /Opt [(Tamil) (Hindi)] /V [(Tamil)] >>']), /“langs” on page 1 has a value/);
});

test('flatten: a box that stands directly in the page is not lost silently', async () => {
  const direct = '<< /Type /Annot /Subtype /Widget /Parent 5 0 R /Rect [10 10 90 30] /AP << /N 4 0 R >> >>';
  await notFlattened(formFile(direct, ['<< /FT /Tx /T (name) /V (Asha) >>']), /Page 1 has a form field/);
});

test('flatten: a comment of FileStudio whose picture another program took out is not lost silently', async () => {
  const base = formFile('5 0 R', ['<< /Type /Annot /Subtype /Square /Rect [10 10 90 60] /C [1 0 0] /NM (filestudio-1) /F 4 >>']);
  const engine = await open(base);
  assert.throws(() => run(engine, { kind: 'flatten', comments: true, fields: false }), /comment on page 1 has no picture/);
  const [{ annots: [mark] }] = engine.model().contents;
  run(engine, { kind: 'changeAnnot', id: mark.id, color: [0, 0, 1] });
  run(engine, { kind: 'flatten', comments: true, fields: false });
  await save(engine, base);
});

test('flatten: a radio button or check box that is off and has no picture for it is just empty', async () => {
  const button = (on, as, x) => `<< /Type /Annot /Subtype /Widget /Parent 5 0 R /Rect [${x} 10 ${x + 10} 20] /F 4 /AS /${as} /AP << /N << /${on} 4 0 R >> >> >>`;
  const base = formFile('6 0 R 7 0 R', ['<< /FT /Btn /Ff 49152 /T (choice) /V /a /Kids [6 0 R 7 0 R] >>', button('a', 'a', 10), button('b', 'Off', 30)]);
  const engine = await open(base);
  run(engine, { kind: 'flatten', comments: false, fields: true });
  const bytes = await save(engine, base);
  assert.deepEqual(await annots(bytes), []);
  const forms = await seen(bytes, async (doc, lib) => (await (await doc.getPage(1)).getOperatorList()).fnArray.filter((fn) => fn === lib.OPS.paintFormXObjectBegin).length);
  assert.equal(forms, 1, 'only the chosen one is drawn');
});

test('a missing info dictionary with the next free number: a new object does not become the properties of the document', async () => {
  const base = F.write(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 300 300] >>', '<< /Type /Page /Parent 2 0 R >>'], { trailer: '/Info 5 0 R' });
  const engine = await open(base);
  const page = engine.model().pages[0].id;
  for (const title of ['One', 'Two']) run(engine, { kind: 'addBookmark', title, page, at: [0, 300], parent: null, before: null });
  assert.equal(engine.model().properties.title, '');
  assert.equal((await about(await save(engine, base))).info[0], undefined);
});

test('a description full of brackets or titles takes no time', async () => {
  const dc = 'xmlns:dc="http://purl.org/dc/elements/1.1/"';
  for (const xml of [
    packet(`<rdf:Description ${dc}><dc:title>${'<'.repeat(400_000)}</dc:title></rdf:Description>`),
    packet(`<rdf:Description ${dc} dc:title="${'<'.repeat(400_000)}"/>`),
    packet(`<rdf:Description ${dc}>${'<dc:title/>'.repeat(300_000)}</rdf:Description>`),
  ]) {
    const engine = await open(xmpFile(xml));
    const start = performance.now();
    engine.model();
    const read = performance.now() - start;
    try {
      run(engine, { kind: 'setProperties', title: 'a' });
    } catch (err) {
      assert.equal(err.code, 'blocked');
    }
    const all = performance.now() - start;
    assert.ok(all < 3000, `${xml.length}: ${read} ms, ${all} ms`);
  }
});

test('flatten 2,000 marks on 200 pages in one step', async () => {
  const base = F.rich({ pages: 200 });
  const engine = await open(base);
  const { pages } = engine.model();
  const parts = Array.from({ length: 2000 }, (_, i) => ({ page: pages[3 + (i % 20)].id, quads: [72, 700 - (i % 97), 160, 700 - (i % 97), 72, 690 - (i % 97), 160, 690 - (i % 97)] }));
  const [first, ...more] = parts;
  run(engine, { kind: 'addMarkup', style: 'highlight', ...first, more, color: red });
  const start = performance.now();
  run(engine, { kind: 'flatten', comments: true, fields: false });
  const time = performance.now() - start;
  await save(engine, base);
  assert.ok(time < 5000, `${time} ms`);
});

test('pages that share content, resources and drawings: header and flatten on one page leave the other as it is', async () => {
  const base = F.write([
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /MediaBox [0 0 300 300] /Resources 6 0 R >>',
    '<< /Type /Page /Parent 2 0 R /Contents 5 0 R >>',
    '<< /Type /Page /Parent 2 0 R /Contents 5 0 R >>',
    { dict: '', data: Buffer.from('q BT /F1 12 Tf 10 100 Td (Shared) Tj ET /X Do') },
    '<< /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> /XObject 7 0 R >>',
    '<< /X 8 0 R >>',
    { dict: '/Type /XObject /Subtype /Form /BBox [0 0 10 10]', data: Buffer.from('0 0 10 10 re f') },
  ]);
  const engine = await open(base);
  const [one] = engine.model().pages.map((p) => p.id);
  run(engine, { kind: 'addText', page: one, rect: [100, 200, 200, 230], text: 'Flat', color: red });
  run(engine, { kind: 'flatten', comments: true, fields: false });
  run(engine, { kind: 'addHeader', pages: [one], where: 'header', texts: ['', 'Head', ''], size: 10, color: red });
  const bytes = await save(engine, base);
  assert.deepEqual((await pageText(bytes, 1)).map((t) => t.text), ['Shared', 'Head', 'Flat']);
  assert.deepEqual((await pageText(bytes, 2)).map((t) => t.text), ['Shared']);
});

test('a broken info dictionary or XML description locks only the properties; everything else can be edited, saved and split', async () => {
  const good = F.write([...tree(), { dict: '/Type /Metadata /Subtype /XML', data: Buffer.from(packet('')) }, '<< /Title (Old) /Producer (P) >>', '<< /Type /Page /Parent 2 0 R >>'].with(1, '<< /Type /Pages /Kids [3 0 R 6 0 R] /Count 2 /MediaBox [0 0 300 300] >>'), { trailer: '/Info 5 0 R' }).toString('latin1');
  const files = { text: ['(Old) /Producer (P) >>', '(Old) /Producer (P) <<'], number: ['5 0 obj', '7 0 obj'], xml: ['4 0 obj', '8 0 obj'] };
  for (const [what, [from, to]] of Object.entries(files)) {
    assert.ok(good.includes(from), what);
    const base = Buffer.from(good.replace(from, to), 'latin1');
    const engine = await open(base);
    const { properties, propertiesLocked, pages } = engine.model();
    assert.deepEqual(properties, { title: '', author: '', subject: '', keywords: '' }, what);
    assert.match(propertiesLocked, /errors/, what);
    assert.throws(() => run(engine, { kind: 'setProperties', title: 'New' }), { code: 'blocked', message: propertiesLocked });
    run(engine, { kind: 'addNote', page: pages[0].id, at: [50, 200], text: 'still works' });
    assert.equal((await annots(await save(engine, base)))[0].contentsObj.str, 'still works', what);
    assert.equal((await open(engine.read({ kind: 'extract', pages: [pages[0].id] }).data)).model().pages.length, 1, what);
  }
  assert.equal((await open(Buffer.from(good, 'latin1'))).model().propertiesLocked, undefined);
});

test('flatten: a field that shows only in print is not lost silently; a hidden one and an empty one are no problem', async () => {
  const look = { dict: '/Type /XObject /Subtype /Form /BBox [0 0 80 20]', data: Buffer.from('0 0 80 20 re f') };
  const form = (flags, more) => F.write([
    '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R] >> >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 300 300] >>', '<< /Type /Page /Parent 2 0 R /Annots [4 0 R] >>',
    `<< /Type /Annot /Subtype /Widget /FT /Tx /T (stamp) /Rect [10 10 90 30] /F ${flags} ${more} >>`, look,
  ]);
  const flat = async (base) => {
    const engine = await open(base);
    run(engine, { kind: 'flatten', comments: false, fields: true });
    return engine;
  };
  for (const more of ['/V (Paid) /AP << /N 5 0 R >>', '/V (Paid)', '/AP << /N 5 0 R >>']) await assert.rejects(flat(form(36, more)), { code: 'blocked', message: /“stamp” on page 1 shows only in print/ }, more);
  for (const [flags, more] of [[36, ''], [2, '/V (x) /AP << /N 5 0 R >>'], [38, '/V (x)'], [32, '/V (x)']]) assert.deepEqual((await flat(form(flags, more))).model().contents, [], `${flags} ${more}`);
});

test('flatten: a field for the screen only would be printed afterwards: refused; without anything to draw it is no problem', async () => {
  const look = { dict: '/Type /XObject /Subtype /Form /BBox [0 0 80 20]', data: Buffer.from('0 0 80 20 re f') };
  const form = (flags, more) => F.write([
    '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R] >> >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 300 300] >>', '<< /Type /Page /Parent 2 0 R /Annots [4 0 R] >>',
    `<< /Type /Annot /Subtype /Widget /FT /Btn /Ff 65536 /T (print me) /Rect [10 10 90 30] ${flags} ${more} >>`, look,
  ]);
  const flat = async (base) => {
    const engine = await open(base);
    run(engine, { kind: 'flatten', comments: false, fields: true });
    return engine;
  };
  for (const flags of ['', '/F 0', '/F 64']) await assert.rejects(flat(form(flags, '/AP << /N 5 0 R >>')), { code: 'blocked', message: /“print me” on page 1 shows only on the screen/ }, flags);
  for (const [flags, more] of [['/F 4', '/AP << /N 5 0 R >>'], ['', '']]) assert.deepEqual((await flat(form(flags, more))).model().contents, [], flags);
});

// 1 Cover -> page 1; 2 Secret -> page 2, below it 2.1 -> page 3 (bold, closed, with 2.1.1 -> page 4) and a web address; Part (goes nowhere) with 3 -> page 5; Gone.
const book = (more = '') => F.write([
  `<< /Type /Catalog /Pages 2 0 R /Outlines 20 0 R /Names << /Dests << /Names [(five) [7 0 R /XYZ 10 200 null]] >> >> ${more} >>`,
  '<< /Type /Pages /Kids [3 0 R 4 0 R 5 0 R 6 0 R 7 0 R] /Count 5 /MediaBox [0 0 300 300] >>',
  ...Array(5).fill('<< /Type /Page /Parent 2 0 R >>'), ...Array(12).fill('null'),
  '<< /Type /Outlines /First 21 0 R /Last 28 0 R /Count 6 >>',
  '<< /Title (Cover) /Parent 20 0 R /Next 22 0 R /Dest [3 0 R /Fit] >>',
  '<< /Title (Secret) /Parent 20 0 R /Prev 21 0 R /Next 26 0 R /First 23 0 R /Last 25 0 R /Count 2 /A << /S /GoTo /D [4 0 R /Fit] >> >>',
  '<< /Title (Inner) /Parent 22 0 R /Next 25 0 R /First 24 0 R /Last 24 0 R /Count -1 /F 2 /Dest [5 0 R /FitH 120] >>',
  '<< /Title (Deep) /Parent 23 0 R /Dest [6 0 R /Fit] >>',
  '<< /Title (Web) /Parent 22 0 R /Prev 23 0 R /A << /S /URI /URI (https://example.com/) >> >>',
  '<< /Title (Part) /Parent 20 0 R /Prev 22 0 R /Next 28 0 R /First 27 0 R /Last 27 0 R /Count 1 >>',
  '<< /Title (Five) /Parent 26 0 R /Dest (five) >>',
  '<< /Title (Gone) /Parent 20 0 R /Prev 26 0 R /Dest (nowhere) >>',
]);

test('a new file with some pages: its bookmarks and page names come along, nothing of the other pages does', async () => {
  const engine = await open(book('/PageLabels << /Nums [0 << /S /r >> 2 << /S /D /P (A-) /St 5 >>] >>'));
  const ids = engine.model().pages.map((p) => p.id);
  const part = async (...take) => {
    const bytes = engine.read({ kind: 'extract', pages: take.map((n) => ids[n - 1]) }).data;
    const { bookmarks, pages } = (await open(bytes)).model();
    const at = (id) => pages.findIndex((p) => p.id === id) + 1;
    assert.equal(await seen(bytes, async (doc) => JSON.stringify(await doc.getPageLabels())), JSON.stringify(pages.map((p) => p.label)));
    return { bytes, names: pages.map((p) => p.label), marks: bookmarks.map((b) => [b.level, b.title, b.to ? at(b.to) : 0, ...(b.view ?? [])]), bookmarks };
  };
  const some = await part(3, 4, 5);
  assert.deepEqual(some.marks, [[0, 'Inner', 1, 'FitH', 120], [1, 'Deep', 2, 'Fit'], [0, 'Part', 0], [1, 'Five', 3, 'XYZ', 10, 200, null]]);
  assert.deepEqual([some.bookmarks[0].bold, some.bookmarks[0].closed], [true, true]);
  assert.deepEqual(some.names, ['A-5', 'A-6', 'A-7']);
  assert.ok(!/Secret|Cover|Web|example|Gone/.test(Buffer.from(some.bytes).toString('latin1')));
  const outline = await seen(some.bytes, (doc) => doc.getOutline());
  assert.deepEqual(outline.map((m) => [m.title, m.count, m.items.map((i) => i.title)]), [['Inner', -1, ['Deep']], ['Part', 1, ['Five']]]);
  const first = await part(2, 4);
  assert.deepEqual([first.marks, first.names], [[[0, 'Secret', 1, 'Fit'], [1, 'Deep', 2, 'Fit']], ['ii', 'A-6']]);
  // Edited, not saved yet: the new file has the state on the screen.
  run(engine, { kind: 'movePages', pages: [ids[4]], before: ids[0] });
  run(engine, { kind: 'addBookmark', title: 'Mine', page: ids[4], at: [0, 300], parent: null, before: null });
  const moved = await part(5, 1);
  assert.deepEqual([moved.marks.map((m) => m.slice(0, 3)), moved.names], [[[0, 'Cover', 2], [0, 'Part', 0], [1, 'Five', 1], [0, 'Mine', 1]], ['A-7', 'i']]);
});

test('a new file with some pages: no bookmarks or names where there are none; wrong bookmarks do not stop it', async () => {
  const plain = await open(F.write(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /MediaBox [0 0 300 300] >>', '<< /Type /Page /Parent 2 0 R >>', '<< /Type /Page /Parent 2 0 R >>']));
  assert.ok(!/Outlines|PageLabels/.test(Buffer.from(plain.read({ kind: 'extract', pages: ['3R'] }).data).toString('latin1')));
  const wrong = await open(Buffer.from(book().toString('latin1').replace('/Prev 21 0 R /Next 26 0 R', '/Prev 21 0 R /Next 21 0 R'), 'latin1'));
  assert.match(wrong.model().bookmarksLocked, /errors/);
  assert.deepEqual((await open(wrong.read({ kind: 'extract', pages: ['3R'] }).data)).model().bookmarks, []);
  // 20,000 bookmarks, 200 files: the same list is read for each of them.
  const count = 20_000;
  const many = await open(F.write([
    '<< /Type /Catalog /Pages 2 0 R /Outlines 203 0 R >>', `<< /Type /Pages /Kids [${Array.from({ length: 200 }, (_, i) => `${i + 3} 0 R`).join(' ')}] /Count 200 /MediaBox [0 0 300 300] >>`,
    ...Array(200).fill('<< /Type /Page /Parent 2 0 R >>'), `<< /First 204 0 R /Last ${203 + count} 0 R /Count ${count} >>`,
    ...Array.from({ length: count }, (_, i) => `<< /Title (Mark ${i}) /Parent 203 0 R ${i ? `/Prev ${203 + i} 0 R` : ''} ${i < count - 1 ? `/Next ${205 + i} 0 R` : ''} /Dest [${3 + (i % 200)} 0 R /Fit] >>`),
  ]));
  const start = performance.now();
  for (let i = 0; i < 200; i++) many.read({ kind: 'extract', pages: [`${i + 3}R`] });
  const time = performance.now() - start;
  assert.ok(time < 10_000, `${time} ms`);
});

test('the name on a note made here can be changed, not the one on a note of another program', async () => {
  const base = F.rich();
  const engine = await open(base);
  const page = engine.model().pages[1].id;
  const find = (text) => engine.model().contents.flatMap((c) => c.annots).find((a) => a.text === text);
  run(engine, { kind: 'addNote', page, at: [50, 700], text: 'mine', author: 'Asha' });
  run(engine, { kind: 'changeAnnot', id: find('mine').id, author: 'Boss' });
  assert.equal(find('mine').author, 'Boss');
  assert.equal((await annots(await save(engine, base), 2)).find((a) => a.contentsObj.str === 'mine').titleObj.str, 'Boss');
  run(engine, { kind: 'changeAnnot', id: find('mine').id, author: '' });
  assert.equal(find('mine').author, undefined);
  assert.throws(() => run(engine, { kind: 'changeAnnot', id: find('An old note').id, author: 'Boss' }), { code: 'blocked' });
  assert.throws(() => run(engine, { kind: 'changeAnnot', id: find('mine').id, author: 'x'.repeat(201) }), { code: 'invalid' });
});

const PAGES2 = '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /MediaBox [0 0 300 300] >>';
const extract = (engine, ...pages) => engine.read({ kind: 'extract', pages }).data;
const latin = (bytes) => Buffer.from(bytes).toString('latin1');

test('a new file with some pages: a button that names fields, comments or a page left out (or deleted) brings nothing of them along', async () => {
  const actions = { reset: '/S /ResetForm /Fields [6 0 R]', submit: '/S /SubmitForm /F (https://example.com/) /Fields [6 0 R]', hide: '/S /Hide /T [8 0 R]', goTo: '/S /GoTo /D [4 0 R /Fit]' };
  for (const [what, action] of Object.entries(actions)) {
    const engine = await open(F.write([
      '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R 6 0 R] >> >>', PAGES2, '<< /Type /Page /Parent 2 0 R /Annots [5 0 R] >>', '<< /Type /Page /Parent 2 0 R /Annots [6 0 R 8 0 R] /Contents 7 0 R >>',
      `<< /Type /Annot /Subtype /Widget /FT /Btn /Ff 65536 /T (go) /Rect [0 0 90 20] /P 3 0 R /A << ${action} >> >>`,
      '<< /Type /Annot /Subtype /Widget /FT /Tx /T (pay) /V (Secret value) /Rect [0 0 90 20] /P 4 0 R >>',
      { dict: '', data: Buffer.from('BT (Secret text) Tj ET') }, '<< /Type /Annot /Subtype /Text /Contents (Secret note) /Rect [0 0 20 20] >>',
    ]));
    const part = extract(engine, '3R');
    assert.doesNotMatch(latin(part), /Secret/, what);
    assert.equal((await annots(part))[0].fieldName, 'go');
    run(engine, { kind: 'deletePages', pages: ['4R'] });
    assert.doesNotMatch(latin(extract(engine, '3R')), /Secret/, `${what}, page deleted`);
  }
});

test('a new file with some pages: of a list of pictures for all pages only those its pages draw come along', async () => {
  const draw = (text, more = '') => ({ dict: `/Type /XObject /Subtype /Form /BBox [0 0 90 20] ${more}`, data: Buffer.from(text) });
  const file = (one, more = {}) => F.write([
    '<< /Type /Catalog /Pages 2 0 R >>', PAGES2.replace('>>', '/Resources 5 0 R >>'), '<< /Type /Page /Parent 2 0 R /Contents [8 0 R 14 0 R] /Annots [13 0 R] >>', '<< /Type /Page /Parent 2 0 R /Contents 9 0 R >>',
    '<< /XObject << /A#20a 6 0 R /B 7 0 R /C 10 0 R /D 11 0 R /E 12 0 R >> >>',
    draw('/C Do % One'), draw('% Secret'), one, { dict: '', data: Buffer.from('/B Do') },
    draw('% Three', '/Resources 5 0 R'), draw('% Four'), draw('% Five'),
    '<< /Type /Annot /Subtype /Stamp /Rect [0 0 90 20] /AP << /N 15 0 R >> >>', { dict: '', data: Buffer.from('/D Do') }, draw('/E Do'),
  ], more);
  const engine = await open(file({ dict: '', data: Buffer.from('/A#20a Do') }));
  const part = extract(engine, '3R');
  for (const word of ['One', 'Three', 'Four', 'Five']) assert.ok(latin(part).includes(`% ${word}`), word);
  assert.doesNotMatch(latin(part), /Secret/);
  assert.ok(await drawn(part) > 0);
  assert.match(latin(extract(engine, '3R', '4R')), /Secret/);
  // A content that cannot be read: nothing is left out, and the pages can still be saved.
  for (const dict of ['/Filter /FlateDecode', '/Filter /ASCIIHexDecode']) assert.match(latin(extract(await open(file({ dict, data: Buffer.from('2F42') })), '3R')), /Secret/);
});

test('a new file with some pages: an error in the target or the colour of a bookmark does not stop it', async () => {
  for (const more of ['/Dest 7 0 R', '/Dest [3 0 R /Fit] /C 7 0 R']) {
    const base = F.write(['<< /Type /Catalog /Pages 2 0 R /Outlines 5 0 R >>', PAGES2, '<< /Type /Page /Parent 2 0 R >>', '<< /Type /Page /Parent 2 0 R >>',
      '<< /First 6 0 R /Last 8 0 R /Count 2 >>', '<< /Title (First) /Parent 5 0 R /Next 8 0 R /Dest [3 0 R /Fit] >>', '[1 0 0]', `<< /Title (Wrong) /Parent 5 0 R /Prev 6 0 R ${more} >>`]);
    const part = extract(await open(Buffer.from(latin(base).replace('7 0 obj', '9 0 obj'), 'latin1')), '3R');
    assert.doesNotMatch(latin(part), /First|Wrong/, more);
    assert.equal(await seen(part, (doc) => doc.numPages), 1);
  }
});

test('lists of page labels and of named places that lead to the same list again and again do not hang', async () => {
  const levels = Array.from({ length: 60 }, (_, i) => `<< /Kids [${i + 7} 0 R ${i + 7} 0 R] >>`);
  const file = (root) => F.write([`<< /Type /Catalog /Pages 2 0 R ${root} >>`, PAGES2, '<< /Type /Page /Parent 2 0 R /Annots [5 0 R] >>', '<< /Type /Page /Parent 2 0 R >>',
    '<< /Type /Annot /Subtype /Link /Rect [0 0 90 20] /Dest (place) >>', ...levels, '<< /Nums [0 << /S /D >>] /Names [(other) [3 0 R /Fit]] >>']);
  const start = performance.now();
  const labels = await open(file('/PageLabels 6 0 R'));
  assert.throws(() => labels.model(), { code: 'blocked' });
  const names = await open(file('/Names << /Dests 6 0 R >>'));
  assert.equal((await open(extract(names, '3R'))).model().pages.length, 1);
  assert.ok(performance.now() - start < 2000);
});

test('flatten: a field that stands directly in the list of a page and shows only in print is not lost silently', async () => {
  const engine = await open(F.write(['<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [] >> >>', PAGES2, '<< /Type /Page /Parent 2 0 R /Annots [<< /Type /Annot /Subtype /Widget /FT /Tx /T (stamp) /V (Paid) /F 36 /Rect [0 0 90 20] >>] >>', '<< /Type /Page /Parent 2 0 R >>']));
  assert.throws(() => run(engine, { kind: 'flatten', comments: false, fields: true }), { code: 'blocked', message: /“stamp” on page 1 shows only in print/ });
});

const stream = (dict, text) => ({ dict, data: Buffer.from(text) });
const drawing = (text, more = '') => stream(`/Type /XObject /Subtype /Form /BBox [0 0 90 20] ${more}`, text);
const widget = (more) => `<< /Type /Annot /Subtype /Widget /Rect [0 0 90 20] ${more} >>`;
const button = (action, more = '') => widget(`/FT /Btn /Ff 65536 /T (go) /A << ${action} >> ${more}`);
const LIST = '/Resources 5 0 R';
/** What is left out of a new file: objects from number 5 on, entries of the page that is saved (3), of the one that is not (4) and of the catalog; `stay`: the "Kept" words that come along. */
const LEFT_OUT = {
  'one list of patterns, looks and marked parts for all pages': {
    objs: ['<< /ExtGState << /GS1 7 0 R /GS2 8 0 R >> /Pattern << /P1 11 0 R /P2 12 0 R >> /Properties << /MC1 << /ActualText (Kept words) >> /MC2 << /ActualText (Secret words) >> >> /Font << /F1 13 0 R /F2 14 0 R >> /Shading << /S1 << /Kept (Kept shade) /ShadingType 2 >> /S2 << /X (Secret shade) /ShadingType 2 >> >> /ColorSpace << /CS1 [/Separation /KeptInk /DeviceGray 15 0 R] /DefaultRGB [/CalRGB << /WhitePoint [1 1 1] /X (Kept default) >>] >> >>',
      stream('', '/GS1 gs /Pattern cs /P1 scn /CS1 cs /S1 sh /F1 9 Tf /Span /MC1 BDC (A) Tj EMC'), '<< /SMask << /S /Alpha /G 9 0 R >> >>', '<< /SMask << /S /Alpha /G 10 0 R >> >>', drawing('% Kept mask'), drawing('% Secret mask'),
      stream('/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 9 9] /XStep 9 /YStep 9 /Resources << >>', '% Kept tile'), stream('/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 9 9] /XStep 9 /YStep 9 /Resources << >>', '% Secret tile'),
      '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /X (Kept font) >>', '<< /Type /Font /Subtype /Type1 /BaseFont /SecretFont >>', '<< /FunctionType 2 /Domain [0 1] /C0 [0] /C1 [1] /N 1 >>'],
    kept: `${LIST} /Contents 6 0 R`, left: LIST, stay: ['words', 'mask', 'tile', 'font', 'shade', 'Ink', 'default'],
  },
  'a font of drawings that uses the list of all pages': {
    objs: ['<< /XObject << /X1 7 0 R /X2 8 0 R >> /Font << /F1 9 0 R >> >>', stream('', 'BT /F1 9 Tf (a) Tj ET'), drawing('% Kept a'), drawing('% Secret b'), '<< /Type /Font /Subtype /Type3 /FontBBox [0 0 1 1] /FontMatrix [1 0 0 1 0 0] /Encoding << /Differences [97 /a] >> /FirstChar 97 /LastChar 97 /Widths [1] /CharProcs << /a 10 0 R >> /Resources 5 0 R >>', stream('', '1 0 d0 /X1 Do')],
    kept: `${LIST} /Contents 6 0 R`, left: LIST, stay: ['a'],
  },
  'a font of drawings without a list of its own': {
    objs: ['<< /XObject << /X1 7 0 R /X2 8 0 R >> /Font << /F1 9 0 R >> >>', stream('', 'BT /F1 9 Tf (a) Tj ET'), drawing('% Kept a'), drawing('% Secret b'), '<< /Type /Font /Subtype /Type3 /FontBBox [0 0 1 1] /FontMatrix [1 0 0 1 0 0] /Encoding << /Differences [97 /a] >> /FirstChar 97 /LastChar 97 /Widths [1] /CharProcs << /a 10 0 R >> >>', stream('', '1 0 d0 /X1 Do')],
    kept: `${LIST} /Contents 6 0 R`, left: LIST, stay: ['a'],
  },
  'a mask and a pattern without a list of their own': {
    objs: ['<< /XObject << /X1 7 0 R /X2 8 0 R /X3 9 0 R >> /ExtGState << /G1 << /SMask << /G 10 0 R >> >> >> /Pattern << /P1 11 0 R >> >>', stream('', '/G1 gs /Pattern cs /P1 scn'), drawing('% Kept a'), drawing('% Secret b'), drawing('% Kept c'), drawing('/X1 Do'), stream('/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 9 9] /XStep 9 /YStep 9', '/X3 Do')],
    kept: `${LIST} /Contents 6 0 R`, left: LIST, stay: ['a', 'c'],
  },
  'private data of a program (Illustrator keeps all its pages in it)': {
    objs: [stream('', '/X1 Do'), stream('', 'Secret page of Illustrator'), drawing('% Kept drawing', '/PieceInfo << /App << /Private 6 0 R >> >>')],
    kept: '/Contents 5 0 R /Resources << /XObject << /X1 7 0 R >> >> /PieceInfo << /Illustrator << /Private 6 0 R >> >>', left: '', stay: ['drawing'],
  },
  'an article': {
    objs: [button('/S /Thread /D 6 0 R', '/TU (Kept button)'), '<< /F 7 0 R /I << /Title (Secret article) >> >>', '<< /T 6 0 R /N 7 0 R /V 7 0 R /P 4 0 R /R [0 0 9 9] >>', button('/S /Thread /D (Secret article)')],
    kept: '/Annots [5 0 R 8 0 R]', left: '/B [7 0 R]', root: '/Threads [6 0 R]', stay: ['button'],
  },
  'names of fields and places in actions': {
    objs: [button('/S /ResetForm /Fields [(go) (Secret.pay)] /Next << /S /GoTo /D (Secret chapter) >>'), widget('/FT /Tx /T (Kept field)'), '<< /T (Secret) /Kids [8 0 R] >>', widget('/FT /Tx /T (pay) /Parent 7 0 R'), button('/S /Hide /T (Secret.pay)'), button('/S /Hide /T [(Kept field) (Secret.pay)] /Next [<< /S /GoTo /D (Secret chapter) >>]'),
      '<< /Type /Annot /Subtype /Link /Rect [0 0 9 9] /A << /S /URI /URI (https://kept.example/) /Next << /S /GoTo /D (Secret chapter) >> >> /PA << /S /GoTo /D (Secret chapter) >> >>'],
    kept: '/Annots [5 0 R 6 0 R 9 0 R 10 0 R 11 0 R << /Type /Annot /Subtype /Link /Rect [0 0 9 9] /Dest (Secret chapter) >>] /AA << /O << /S /GoTo /D (Secret chapter) >> >>', left: '/Annots [8 0 R]', root: '/AcroForm << /Fields [5 0 R 6 0 R 7 0 R 9 0 R 10 0 R] >> /Names << /Dests << /Names [(Secret chapter) [4 0 R /Fit]] >> >>', stay: ['field'],
  },
  'a page deleted before, without its type': {
    objs: [button('/S /GoTo /D [6 0 R /Fit]', '/TU (Kept button)'), '<< /Parent 2 0 R /MediaBox [0 0 9 9] /Contents 7 0 R >>', stream('', '(Secret text) Tj')],
    kept: '/Annots [5 0 R]', left: '', stay: ['button'],
  },
  'layers a button switches': {
    objs: [button('/S /SetOCGState /State [/OFF 6 0 R /Toggle 7 0 R]'), '<< /Type /OCG /Name (Kept layer) >>', '<< /Type /OCG /Name (Secret layer) >>', stream('', '/OC /L1 BDC EMC')],
    kept: '/Annots [5 0 R] /Contents 8 0 R /Resources << /Properties << /L1 6 0 R >> >>', left: '/Resources << /Properties << /L2 7 0 R >> >>', root: '/OCProperties << /OCGs [6 0 R 7 0 R] /D << /Order [6 0 R 7 0 R] >> >>', stay: ['layer'],
  },
  'the choices of a radio button over two pages': {
    objs: ['<< /FT /Btn /Ff 49152 /T (choice) /V /0 /Opt [(Kept answer) (Secret answer)] /Kids [6 0 R 7 0 R] >>', widget('/Parent 5 0 R /AS /0 /AP << /N << /0 8 0 R >> >>'), widget('/Parent 5 0 R /AS /Off /AP << /N << /1 8 0 R >> >>'), drawing('')],
    kept: '/Annots [6 0 R]', left: '/Annots [7 0 R]', root: '/AcroForm << /Fields [5 0 R] >>', stay: ['answer'],
  },
  'a font of drawings of the form': {
    objs: [widget('/FT /Tx /T (Kept field) /DA (/Helv 9 Tf 0 g)'), '<< /Type /Font /Subtype /Type3 /FontBBox [0 0 1 1] /FontMatrix [1 0 0 1 0 0] /Encoding << /Differences [97 /a] >> /FirstChar 97 /LastChar 97 /Widths [1] /CharProcs << /a 7 0 R >> /Resources << /XObject << /X 8 0 R >> >> >>', stream('', '/X Do'), drawing('% Secret b'), '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'],
    kept: '/Annots [5 0 R]', left: '', root: '/AcroForm << /Fields [5 0 R] /DR << /Font << /T3 6 0 R /Helv 9 0 R >> >> >>', stay: ['field'],
  },
  'things of other kinds with the name of a used font or the kind of a marked text': {
    objs: ['<< /Font << /N1 7 0 R >> /XObject << /N1 8 0 R /Span 8 0 R >> /Pattern << /P 9 0 R /P1 10 0 R >> >>', stream('', 'BT /N1 %size\n9 Tf (a) Tj ET /P << /MCID 0 >> BDC EMC /Span << /E (x) >> BDC EMC /Pattern cs 0.5 1 0 /P1 scn'), '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /X (Kept font) >>', drawing('% Secret drawing'),
      stream('/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 9 9] /XStep 9 /YStep 9 /Resources << >>', '% Secret tile'), stream('/PatternType 1 /PaintType 2 /TilingType 1 /BBox [0 0 9 9] /XStep 9 /YStep 9 /Resources << >>', '% Kept tile')],
    kept: `${LIST} /Contents [6 0 R]`, left: LIST, stay: ['tile', 'font'],
  },
  'names in a signature field, parts of the document and comments that actions use': {
    objs: [widget('/FT /Sig /T (Kept place) /Lock << /Type /SigFieldLock /Action /Include /Fields [(Secret.pay) (Kept place)] >>'), button('/S /GoToDp /Dp 7 0 R', '/TU (Kept part)'), '<< /Start 4 0 R /Parent 8 0 R /DPM << /X (Secret part) >> >>', '<< /DParts [[7 0 R]] >>',
      button('/S /Rendition /OP 0 /AN 10 0 R /R << /S /MR /N (Secret film) >> /Next << /S /Movie /T (Secret movie) /Annotation 10 0 R >>'), '<< /Type /Annot /Subtype /Screen /Rect [0 0 9 9] >>', button('/S /RichMediaExecute /TA 10 0 R /TI << /Asset << /F (Secret.swf) >> >> /Next << /S /GoToE /T << /R /C /P (Secret chapter) /A (Secret file) >> >>'),
      button('/S /Rendition /OP 0 /AN 13 0 R /R << /S /MR /N (Kept film) >>'), '<< /Type /Annot /Subtype /Screen /Rect [0 0 9 9] >>'],
    kept: '/Annots [5 0 R 6 0 R 9 0 R 11 0 R 12 0 R 13 0 R]', left: '/Annots [10 0 R] /DPart 7 0 R', root: '/AcroForm << /Fields [5 0 R] >> /DPartRoot << /DPartRootNode 8 0 R >>', stay: ['place', 'part', 'film'],
  },
  'the chosen box of a radio button, and more answers than boxes': {
    objs: ['<< /FT /Btn /Ff 49152 /T (Kept choice) /V /SecretYes /DV /SecretYes /Opt [(Kept answer) (Secret answer) (Secret more)] /Kids [6 0 R 7 0 R] >>', widget('/Parent 5 0 R /AS /Off /AP << /N << /a 8 0 R >> >>'), widget('/Parent 5 0 R /AS /SecretYes /AP << /N << /SecretYes 8 0 R >> >>'), drawing('')],
    kept: '/Annots [6 0 R]', left: '/Annots [7 0 R]', root: '/AcroForm << /Fields [5 0 R] >>', stay: ['choice', 'answer'],
  },
  'a comment whose page is one that was deleted, without its type': {
    objs: ['<< /Type /Annot /Subtype /Text /Contents (Kept note) /Rect [0 0 9 9] /P 6 0 R >>', '<< /Parent 2 0 R /Contents 7 0 R >>', stream('', '(Secret text) Tj')],
    kept: '/Annots [5 0 R]', left: '', stay: ['note'],
  },
  'settings of the view that lead to a page': {
    objs: ['<< /DisplayDocTitle true /X 4 0 R >>'], kept: '/LastModified (Kept date)', left: '/X (Secret page)', root: '/ViewerPreferences 5 0 R', stay: ['date'],
  },
  'bookmarks that open their page in another way': {
    objs: ['<< /Type /Outlines /First 6 0 R /Last 8 0 R /Count 2 >>', '<< /Title (Secret script) /Parent 5 0 R /Next 8 0 R /First 7 0 R /Last 7 0 R /Count 1 /A << /S /JavaScript /JS (this.pageNum = 1) >> >>', '<< /Title (Kept one) /Parent 6 0 R /Dest [3 0 R /Fit] >>', '<< /Title (Secret part) /Parent 5 0 R /Prev 6 0 R /First 9 0 R /Last 9 0 R /Count 1 /SE 10 0 R >>', '<< /Title (Kept two) /Parent 8 0 R /Dest [3 0 R /Fit] >>', '<< /S /H1 /Pg 4 0 R /Alt (Secret alternative) >>'],
    kept: '', left: '', root: '/Outlines 5 0 R', stay: ['one', 'two'],
  },
  'one list of colour spaces for all pages': {
    objs: [
      `<< /ColorSpace << /Used 7 0 R /Secret1 [/Indexed /DeviceRGB 1 8 0 R] /DefaultRGB [/CalRGB << /WhitePoint [1 1 1] /X (Kept default) >>] /Inline [/Indexed /DeviceRGB 1 10 0 R] /Base [/CalRGB << /WhitePoint [1 1 1] /X (Kept base) >>]
        /Tint [/CalGray << /WhitePoint [1 1 1] /X (Kept tint) >>] /Mask [/CalGray << /WhitePoint [1 1 1] /X (Kept group) >>] /N1 [/CalGray << /WhitePoint [1 1 1] /X (Secret name) >>] >> /Shading << /S1 << /ShadingType 2 /ColorSpace /Tint >> >> /XObject << /N1 11 0 R >> >>`,
      stream('', '/Used cs 0 sc /S1 sh /N1 Do BI /W 1 /H 1 /BPC 8 /CS /Inline ID x EI'), '[/Indexed /Base 1 9 0 R]', stream('', 'Secret palette'), stream('', 'Kept palette'), stream('', 'Kept inline'),
      drawing('% Kept form', '/Group << /S /Transparency /CS /Mask >>')],
    kept: `${LIST} /Contents 6 0 R`, left: LIST, stay: ['default', 'palette', 'base', 'inline', 'tint', 'group', 'form'],
  },
  'everything that hangs on the page or on the file': {
    objs: [stream('/Type /Metadata /Subtype /XML', 'Secret data'), stream('/Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8', 'Secret thumb'), '<< /Type /Filespec /F (Secret.txt) /EF << /F 8 0 R >> >>', stream('/Type /EmbeddedFile', 'Secret file'), '<< /Type /Annot /Subtype /FileAttachment /FS 7 0 R /Rect [0 0 9 9] >>', '<< /S /Document /K [<< /S /Figure /Pg 4 0 R /Alt (Secret alternative) >>] >>', stream('', '(Secret text) Tj'), '<< /Type /Annot /Subtype /Text /Contents (Kept note) /Rect [0 0 9 9] /Popup 13 0 R /IRT 9 0 R >>', '<< /Type /Annot /Subtype /Popup /Parent 12 0 R /Rect [0 0 9 9] >>', stream('/Type /Metadata /Subtype /XML', 'Kept data')],
    kept: '/Annots [12 0 R 13 0 R] /Metadata 14 0 R /StructParents 0', left: '/Metadata 5 0 R /Thumb 6 0 R /Annots [9 0 R] /Contents 11 0 R /AA << /O << /S /JavaScript /JS (Secret code) >> >> /AF [7 0 R]',
    root: '/Metadata 5 0 R /Names << /EmbeddedFiles << /Names [(Secret) 7 0 R] >> /JavaScript << /Names [(Secret) << /S /JavaScript /JS (Secret code) >>] >> >> /AF [7 0 R] /StructTreeRoot << /Type /StructTreeRoot /K 10 0 R >> /OpenAction << /S /JavaScript /JS (Secret code) >> /Collection << /D (Secret) >>', stay: ['note', 'data'],
  },
};

for (const [what, { objs, kept, left, root = '', stay }] of Object.entries(LEFT_OUT)) {
  test(`a new file with some pages: ${what}: nothing of the other page comes along`, async () => {
    for (const layout of ['table', 'stream']) {
      const engine = await open(F.write([`<< /Type /Catalog /Pages 2 0 R ${root} >>`, PAGES2, `<< /Type /Page /Parent 2 0 R ${kept} >>`, `<< /Type /Page /Parent 2 0 R ${left} >>`, ...objs], { layout }));
      const part = extract(engine, '3R');
      assert.deepEqual(latin(part).match(/Secret[\w .]*/g), null);
      for (const word of stay) assert.match(latin(part), new RegExp(`Kept ?${word}`));
      assert.equal((await open(part)).model().pages.length, 1);
    }
  });
}

test('links and bookmarks that give their page as a number go to the same page after pages moved, and in a new file', async () => {
  const link = (more) => `<< /Type /Annot /Subtype /Link /Rect [0 0 9 9] ${more} >>`;
  const base = F.write([
    '<< /Type /Catalog /Pages 2 0 R /Outlines 6 0 R /Names << /Dests << /Names [(there) [2 /Fit]] >> >> >>', '<< /Type /Pages /Kids [3 0 R 4 0 R 5 0 R] /Count 3 /MediaBox [0 0 300 300] >>',
    '<< /Type /Page /Parent 2 0 R /Annots [8 0 R 9 0 R 10 0 R 11 0 R] >>', '<< /Type /Page /Parent 2 0 R >>', '<< /Type /Page /Parent 2 0 R >>',
    '<< /Type /Outlines /First 7 0 R /Last 7 0 R /Count 1 >>', '<< /Title (Third) /Parent 6 0 R /Dest [2 /XYZ 0 100 null] >>',
    link('/Dest [2 /XYZ 0 100 null]'), link('/A << /S /GoTo /D [2 /Fit] /Next << /S /Named /N /Print >> >>'), link('/Dest (there)'), link('/A << /S /GoToR /F (other.pdf) /D [2 /Fit] >>'),
  ]);
  /** The pages (from 0) the links of page `from` and the bookmark go to. */
  const targets = (bytes, from) => seen(bytes, async (doc) => {
    const numbers = async (dest) => {
      const [to] = typeof dest === 'string' ? await doc.getDestination(dest) : dest;
      return typeof to === 'number' ? to : doc.getPageIndex(to);
    };
    const links = (await (await doc.getPage(from)).getAnnotations()).filter((a) => a.dest && !a.url);
    return Promise.all([...links.slice(0, 3).map((a) => a.dest), ...((await doc.getOutline()) ?? []).map((mark) => mark.dest)].map(numbers));
  });
  assert.deepEqual(await targets(base, 1), [2, 2, 2, 2]);
  const engine = await open(base);
  run(engine, { kind: 'movePages', pages: ['5R'], before: '3R' });
  const moved = await save(engine, base);
  assert.deepEqual(await targets(moved, 2), [0, 0, 0, 0]);
  assert.match(latin(moved.subarray(base.length)), /\/Next << \/S \/Named/);
  run(engine, { kind: 'addPage', like: '3R', before: '5R' });
  run(engine, { kind: 'duplicatePages', pages: ['3R'] });
  assert.deepEqual(await targets(await save(engine, base), 4), [1, 1, 1, 1], 'a copy of the page');
  const again = await open(base);
  assert.deepEqual(await targets(extract(again, '3R', '5R'), 1), [1, 1, 1, 1]);
  assert.equal(latin(extract(again, '3R')).includes('/Dest'), false);
  // In another file: in front of its pages and after them.
  for (const before of ['3R', null]) {
    const other = await open(F.rich());
    run(other, { kind: 'insertPages', data: new Uint8Array(base), before: before && other.model().pages[0].id });
    const from = before ? 1 : 6;
    assert.deepEqual((await targets(await save(other, F.rich()), from)).slice(0, 3), [from + 1, from + 1, from + 1]);
  }
});

test('a new file with some pages: a list that many buttons share is written once', async () => {
  for (const [action, item] of [['/S /ResetForm /Fields', '(Secret.pay) '], ['/S /SetOCGState /State', '/Toggle ']]) {
    const base = F.write(['<< /Type /Catalog /Pages 2 0 R >>', PAGES2, `<< /Type /Page /Parent 2 0 R /Annots [${Array.from({ length: 50 }, (_, i) => `${i + 6} 0 R`).join(' ')}] >>`, '<< /Type /Page /Parent 2 0 R >>', `[${item.repeat(5000)}]`, ...Array.from({ length: 50 }, () => button(`${action} 5 0 R`))]);
    const part = extract(await open(base), '3R');
    assert.ok(part.length < base.length * 1.5, `${base.length} -> ${part.length}`);
    assert.doesNotMatch(latin(part), /Secret/);
  }
});

test('a new file with some pages: one list of 2000 pictures for 2000 pages takes no minutes', async () => {
  const n = 2000;
  const each = (fn) => Array.from({ length: n }, (_, i) => fn(i));
  const engine = await open(F.write(['<< /Type /Catalog /Pages 2 0 R >>', `<< /Type /Pages /Kids [${each((i) => `${i + 5} 0 R`).join(' ')}] /Count ${n} /MediaBox [0 0 300 300] /Resources 3 0 R >>`, `<< /XObject << ${each((i) => `/I${i} 4 0 R`).join(' ')} >> >>`, drawing(''),
    ...each((i) => `<< /Type /Page /Parent 2 0 R /Contents ${i + 5 + n} 0 R >>`), ...each((i) => stream('', `/I${i} Do`))]));
  const at = Date.now();
  const part = extract(engine, ...each((i) => `${i + 5}R`));
  assert.ok(Date.now() - at < 12_000, `${Date.now() - at} ms`);
  assert.match(latin(part), /\/XObject << \/I1999 \d+ 0 R >>/);
});

test('a new file and pages of another file: commands over two parts of a page, a button for its layers, and the place of the text in fields', async () => {
  const base = F.write(['<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R 13 0 R] /DA (/Helv 9 Tf) /Q 2 >> /OCProperties << /OCGs [12 0 R] /D << >> >> >>', PAGES2, '<< /Type /Page /Parent 2 0 R /Annots [5 0 R 13 0 R] /Contents [6 0 R 7 0 R 8 0 R] /Resources << /Font << /F1 9 0 R >> /XObject << /X1 10 0 R >> /Pattern << /P1 11 0 R >> /Properties << /L1 12 0 R >> >> >>', '<< /Type /Page /Parent 2 0 R >>',
    button('/S /SetOCGState /State [/Toggle 12 0 R]'), stream('', '/OC /L1 BDC BT /F1'), stream('', '9 Tf 10 10 Td (Hello) Tj ET EMC /X1 %'), stream('', 'Do /Pattern cs /P1\nscn 0 0 50 50 re f'), '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>', drawing('0 0 5 5 re f'),
    stream('/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 9 9] /XStep 9 /YStep 9 /Resources << >>', '0 0 4 4 re f'), '<< /Type /OCG /Name (One) >>', widget('/FT /Tx /T (sum)')]);
  const commands = (bytes, page) => seen(bytes, async (doc) => (await (await doc.getPage(page)).getOperatorList()).fnArray);
  const part = extract(await open(base), '3R');
  const engine = await open(F.plain());
  const at = engine.model().pages.length + 1;
  run(engine, { kind: 'insertPages', data: new Uint8Array(base), before: null });
  const all = await save(engine, F.plain());
  for (const [bytes, page] of [[part, 1], [all, at]]) {
    assert.deepEqual(await commands(bytes, page), await commands(base, 1));
    assert.match(latin(bytes), /\/State \[\/Toggle \d+ 0 R\]/);
    assert.match(latin(bytes), /\/Q 2/);
  }
});

test('a new file with some pages: a small file whose commands unpack to very much is refused, not read for minutes', async () => {
  const data = Array.from({ length: 12 }, (_, i) => zlib.deflateSync(Buffer.alloc(20e6, `/a${i % 10} `)));
  const engine = await open(F.write(['<< /Type /Catalog /Pages 2 0 R >>', PAGES2, `<< /Type /Page /Parent 2 0 R /Contents [${data.map((_, i) => `${i + 6} 0 R`).join(' ')}] /Resources << /XObject << /X1 5 0 R >> >> >>`, '<< /Type /Page /Parent 2 0 R >>', drawing(''), ...data.map((part) => ({ dict: '/Filter /FlateDecode', data: part }))]));
  assert.throws(() => extract(engine, '3R'), { code: 'blocked', message: /too many drawing commands/ });
});

test('a new file with some pages: colour spaces that lead to each other again and again do not hang', async () => {
  const width = Array.from({ length: 50 }, () => 0);
  const levels = Array.from({ length: 8 }, (_, i) => `[${width.map(() => `${i + 7} 0 R`).join(' ')}]`);
  const names = Array.from({ length: 2000 }, (_, i) => `/C${i} [/Indexed /C${i + 1} 6 0 R]`).join(' ');
  const engine = await open(F.write(['<< /Type /Catalog /Pages 2 0 R >>', PAGES2, '<< /Type /Page /Parent 2 0 R /Contents 5 0 R /Resources << /ColorSpace << ' + names + ' >> >> >>', '<< /Type /Page /Parent 2 0 R >>', stream('', '/C0 cs'), ...levels, '/C7']));
  const start = performance.now();
  assert.match(latin(extract(engine, '3R')), /\/C1999 /);
  assert.ok(performance.now() - start < 2000);
});

test('a new file with some pages: a font of the form that leads on and on is refused like other damage', async () => {
  const engine = await open(F.write(['<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R] /DR << /Font << /F 6 0 R >> >> >> >>', PAGES2, '<< /Type /Page /Parent 2 0 R /Annots [5 0 R] >>', '<< /Type /Page /Parent 2 0 R >>', widget('/FT /Tx /T (a)'), ...Array.from({ length: 30_000 }, (_, i) => `<< /N ${i + 7} 0 R >>`), '(end)']));
  assert.throws(() => extract(engine, '3R'), { code: 'blocked' });
});
