// Random edits, undo and redo of PDF files: every state can be saved and read by pdf.js, untouched objects stay where they are, and
// undoing everything gives the same bytes. FS_FUZZ=<rounds> runs more; FS_FUZZ_PDF=<folder> uses the files there too.
'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { openPdfEngine } = require('../.out/pdf-edit.js');
const F = require('./helpers/pdf-files.js');

const ROUNDS = Number(process.env.FS_FUZZ) || 4;
const RUN = { purpose: 'save', onYield() {} };

/** mulberry32: the same numbers in every run. */
const random = (seed) => () => {
  seed = (seed + 0x6d2b79f5) | 0;
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
};

const WORDS = ['alpha', 'bé(ta)', '\\back', 'one two three four five', 'x\ny', '€ – “q”', ')', '', '%c', 'a'.repeat(60)];

function randomOp(rnd, model, other) {
  const pick = (list) => list[Math.floor(rnd() * list.length)];
  const between = (a, b) => a + rnd() * (b - a);
  const page = pick(model.pages);
  const [x1, y1, x2, y2] = page.box;
  const x = between(x1, x2 - 5);
  const y = between(y1, y2 - 5);
  const color = [rnd(), rnd(), rnd()];
  const pages = model.pages.filter(() => rnd() < 0.3).map((p) => p.id);
  const all = model.contents.flatMap((c) => c.annots);
  const fields = model.contents.flatMap((c) => c.fields);
  const annot = pick(all);
  const text = pick(WORDS);
  const mark = pick(model.bookmarks);
  const own = pick(fields.filter((f) => f.own));
  switch (Math.floor(rnd() * 33)) {
    case 0:
    case 1: {
      const f = pick(fields);
      if (!f) return null;
      if (f.type === 'check' || f.type === 'radio') return { kind: 'setField', id: pick(f.boxes).id, value: rnd() < 0.6 };
      if (f.type === 'list') return { kind: 'setField', id: f.id, value: f.options.filter(() => rnd() < 0.4).map((o) => o.value) };
      return { kind: 'setField', id: f.id, value: f.type === 'combo' ? pick(f.options).value : text };
    }
    case 2: {
      const quads = [x, y + 12, x + 60, y + 12, x, y, x + 60, y];
      return { kind: 'addMarkup', page: page.id, style: pick(['highlight', 'underline', 'strikeout']), quads: rnd() < 0.3 ? [...quads, ...quads.map((v) => v + 15)] : quads, color, opacity: rnd() < 0.5 ? 1 : 0.4, text };
    }
    case 3:
      return { kind: 'addText', page: page.id, rect: [x, y, x + between(5, 200), y + between(5, 60)], text, color, size: between(4, 40), font: pick(['sans', 'serif', 'mono']), bold: rnd() < 0.5, italic: rnd() < 0.5, align: pick(['left', 'center', 'right']), rotate: pick([0, 90, 180, 270]) };
    case 4:
      return { kind: 'addInk', page: page.id, paths: Array.from({ length: 1 + Math.floor(rnd() * 3) }, () => Array.from({ length: 2 * (1 + Math.floor(rnd() * 30)) }, (_, i) => (i % 2 ? y : x) + between(0, 40))), color, width: between(0.5, 8), opacity: between(0.1, 1) };
    case 5:
      return { kind: 'addNote', page: page.id, at: [x, y + 5], text, color, author: 'me', date: Math.floor(rnd() * 1e12) };
    case 6:
      return annot && { kind: 'changeAnnot', id: annot.id, ...pick([{ text }, { color }, { opacity: 0.5 }, { size: 9 }, { bold: true }, { width: 4 }, { rect: [x, y, x + 50, y + 40] }, { align: 'right', text }, { fill: rnd() < 0.5 ? null : color }, { points: [x, y, x + 40, y - 30] }, { href: 'https://example.com/b' }, { to: page.id }]) };
    case 7:
      return annot && { kind: 'moveAnnots', ids: [annot.id], dx: between(-60, 60), dy: between(-60, 60) };
    case 8:
      return annot && { kind: 'deleteAnnots', ids: [annot.id, ...(rnd() < 0.3 ? [pick(all).id] : [])] };
    case 9:
      return pages.length ? { kind: 'rotatePages', pages, by: pick([90, 180, 270]) } : null;
    case 10:
      return pages.length && rnd() < 0.6 ? { kind: 'deletePages', pages } : null;
    case 11:
      return pages.length ? { kind: 'movePages', pages, before: rnd() < 0.3 ? null : page.id } : null;
    case 12:
    case 13:
      return { kind: 'addShape', page: page.id, shape: pick(['rect', 'ellipse', 'line', 'arrow']), points: [x, y, x + between(-60, 60), y + between(-60, 60)], color, width: between(0.2, 20), opacity: rnd() < 0.5 ? 1 : 0.4, fill: rnd() < 0.5 ? null : color };
    case 14:
      return { kind: 'addStamp', page: page.id, at: [x, y], text: pick(['Approved', 'My (own) stamp\n31 Dec 2026', text]), color, rotate: page.rotate, date: 1e12 };
    case 15:
      return { kind: 'addLink', page: page.id, rect: [x, y, x + 50, y + 12], ...(rnd() < 0.5 ? { href: 'https://example.com/ä?q=(1)' } : { to: pick(model.pages).id }), ...(rnd() < 0.5 ? { quads: [x, y + 12, x + 50, y + 12, x, y, x + 50, y] } : {}) };
    case 16:
      return model.pages.length < 30 ? { kind: 'addPage', like: page.id, before: rnd() < 0.3 ? null : pick(model.pages).id } : null;
    case 17:
      return pages.length && model.pages.length < 30 ? { kind: 'duplicatePages', pages } : null;
    case 18:
      return pages.length ? { kind: 'addNumbers', pages, format: pick(['1', '1 / 9', 'Page 1', 'Page 1 of 9']), start: Math.floor(rnd() * 12), place: pick(['top-left', 'top-center', 'bottom-right', 'bottom-center']), size: between(6, 30), color } : null;
    case 19:
      return pages.length ? { kind: 'addWatermark', pages, text: pick(['DRAFT', 'été (1)']), color, opacity: 0.2, diagonal: rnd() < 0.5, scale: between(0.2, 1) } : null;
    case 20:
      return rnd() < 0.5 ? { kind: 'removeMarks', what: pick(['numbers', 'watermark', 'header', 'footer']) } : null;
    case 30:
      return pages.length ? { kind: 'addHeader', pages, where: pick(['header', 'footer']), texts: [pick(['', 'été (1)']), pick(['{page} / {pages}', 'My long title of this file']), pick(['', '31 Dec 2026'])], size: between(6, 30), color } : null;
    case 32:
      return rnd() < 0.3 ? { kind: 'flatten', comments: true, fields: rnd() < 0.3 } : null;
    case 31:
      return { kind: 'setProperties', [pick(['title', 'author', 'subject', 'keywords'])]: pick(['', 'My (own) file', 'தமிழ் <&> "x"', 'one, two']) };
    case 21:
      return { kind: 'addBookmark', title: pick(WORDS), page: page.id, at: [x, y], parent: rnd() < 0.5 ? null : (mark?.id ?? null), before: null };
    case 22:
      return mark && { kind: 'moveBookmark', id: mark.id, parent: rnd() < 0.4 ? null : pick(model.bookmarks).id, before: rnd() < 0.5 ? null : pick(model.bookmarks).id };
    case 23:
      return mark && (rnd() < 0.3 ? { kind: 'deleteBookmark', id: mark.id } : { kind: 'changeBookmark', id: mark.id, title: text, ...(rnd() < 0.5 ? { page: page.id, at: [x, y] } : {}) });
    case 24:
      return annot && { kind: 'addReply', id: annot.id, text, author: 'you' };
    case 25:
      return pages.length ? (rnd() < 0.7 ? { kind: 'cropPages', pages, margins: [between(0, 80), between(0, 80), between(0, 80), between(0, 80)] } : { kind: 'uncropPages', pages }) : null;
    case 26:
    case 27:
      return { kind: 'addField', page: page.id, type: pick(['text', 'check', 'combo', 'signature']), rect: [x, y, x + between(8, 150), y + between(8, 50)], name: `f${Math.floor(rnd() * 1e6)}`, options: ['a', 'b (c)'], multiline: rnd() < 0.5, rotate: page.rotate, size: pick([0, 9]) };
    case 28:
      return own && pick([{ kind: 'moveFields', ids: [own.id], dx: between(-60, 60), dy: between(-60, 60) }, { kind: 'deleteFields', ids: [own.id] }, { kind: 'changeField', id: own.id, name: `g${Math.floor(rnd() * 1e6)}`, required: rnd() < 0.5, options: ['x', 'a'], multiline: rnd() < 0.5, rect: [x, y, x + 40, y + 20] }]);
    case 29:
      return model.pages.length < 30 ? { kind: 'insertFiles', files: [{ type: 'pdf', name: 'o.pdf', data: other }, ...(rnd() < 0.5 ? [{ type: 'pdf', name: 'p.pdf', data: new Uint8Array(F.plain()) }] : [])], before: rnd() < 0.3 ? null : page.id, size: null, margin: 0, bookmarks: rnd() < 0.7 } : null;
    default:
      return rnd() < 0.5 && model.pages.length < 30 ? { kind: 'insertPages', data: other, take: rnd() < 0.5 ? undefined : [Math.floor(rnd() * 3)], before: rnd() < 0.3 ? null : page.id } : null;
  }
}

async function round(base, seed, other) {
  const lib = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const rnd = random(seed);
  const engine = await openPdfEngine(new Uint8Array(base), { fileName: 'f.pdf', log() {} });
  const first = JSON.stringify(engine.model());
  const done = [];
  const undone = [];
  const count = {};
  for (let i = 0; i < 40; i++) {
    const what = rnd();
    const before = JSON.stringify(engine.model());
    if (what < 0.15 && done.length) {
      const step = done.pop();
      engine.undo(step);
      undone.push(step);
    } else if (what < 0.25 && undone.length) {
      const step = undone.pop();
      engine.redo(step);
      done.push(step);
    } else {
      const op = randomOp(rnd, JSON.parse(before), other);
      if (!op) continue;
      let step;
      try {
        step = engine.apply(engine.parse(op));
      } catch (err) {
        if (err.name !== 'EngineRefusal') throw err;
        assert.equal(JSON.stringify(engine.model()), before, 'a refused op changed something');
        continue;
      }
      if (!step) {
        assert.equal(JSON.stringify(engine.model()), before, 'an op without a step changed something');
        continue;
      }
      count[op.kind] = (count[op.kind] ?? 0) + 1;
      done.push(step);
      undone.length = 0;
      const after = JSON.stringify(engine.model());
      engine.undo(step);
      assert.equal(JSON.stringify(engine.model()), before, `undo of ${op.kind}`);
      engine.redo(step);
      assert.equal(JSON.stringify(engine.model()), after, `redo of ${op.kind}`);
      const contents = new Map(JSON.parse(after).contents.map((c) => [c.id, c]));
      for (const c of step.change.contents) assert.deepEqual(contents.get(c.id) ?? { id: c.id, annots: [], fields: [] }, JSON.parse(JSON.stringify(c)));
    }
    if (i % 8 !== 7) continue;
    const snapshot = engine.snapshot();
    const { bytes } = await snapshot.build(RUN);
    assert.equal(Buffer.compare(Buffer.from(bytes.subarray(0, base.length)), base), 0);
    await snapshot.verify(bytes, RUN);
    const model = engine.model();
    const task = lib.getDocument({ data: new Uint8Array(bytes), verbosity: 0, stopAtErrors: true });
    const doc = await task.promise;
    assert.equal(doc.numPages, model.pages.length);
    assert.deepEqual((await doc.getPageLabels()) ?? [], model.pages.flatMap((p) => p.label ?? []));
    const titles = (items) => (items ?? []).flatMap((item) => [item.title, ...titles(item.items)]);
    assert.deepEqual(titles(await doc.getOutline()), model.bookmarks.map((b) => b.title));
    for (const [n, info] of model.pages.entries()) {
      const page = await doc.getPage(n + 1);
      assert.equal(`${page.ref.num}R`, info.id);
      assert.deepEqual([page.rotate, page.view], [info.rotate, info.box]);
      const annots = await page.getAnnotations({ intent: 'any' }); // (answers have the hidden flag)
      const content = model.contents.find((c) => c.id === info.id);
      const ids = annots.map((a) => a.id);
      for (const a of content?.annots ?? []) {
        assert.ok(ids.includes(a.id), `${a.type} ${a.id}`);
        assert.equal(annots.find((x) => x.id === a.id).contentsObj.str, a.text.replace(/\n/g, '\n'));
      }
      await page.getOperatorList({ annotationMode: lib.AnnotationMode.ENABLE });
    }
    await task.destroy();
  }
  const last = await engine.snapshot().build(RUN);
  while (done.length) engine.undo(done.pop());
  assert.equal(JSON.stringify(engine.model()), first);
  assert.equal(Buffer.compare(Buffer.from((await engine.snapshot().build(RUN)).bytes), base), 0, 'undo of all = the same bytes');
  return { last: last.bytes, count };
}

const files = { table: F.rich(), stream: F.rich({ layout: 'stream', pages: 9 }), crlf: F.rich({ eol: '\r\n', before: 'junk\r\n', after: '\r\n', pages: 3 }), plain: F.plain() };
if (process.env.FS_FUZZ_PDF) for (const f of fs.readdirSync(process.env.FS_FUZZ_PDF).filter((n) => n.endsWith('.pdf'))) files[f] = fs.readFileSync(path.join(process.env.FS_FUZZ_PDF, f));

for (const [title, base] of Object.entries(files)) {
  test(`random edits: ${title}`, async () => {
    const other = new Uint8Array(F.rich({ layout: 'stream', pages: 3 }));
    const total = {};
    for (let i = 0; i < ROUNDS; i++) {
      const seed = i * 7919 + title.length;
      const { last, count } = await round(base, seed, other).catch((err) => {
        err.message = `seed ${seed}: ${err.message}`;
        throw err;
      });
      for (const [kind, n] of Object.entries(count)) total[kind] = (total[kind] ?? 0) + n;
      // The result is a file like any other: edit it again.
      if (i % 2 === 0) await round(Buffer.from(last), seed + 1, other);
    }
    if (process.env.FS_FUZZ) console.log(title, JSON.stringify(total));
  });
}
