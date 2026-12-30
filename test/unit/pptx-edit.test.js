// Edit engine of .pptx files (openPptxEngine in src/renderers/pptx.ts).
// Run with `npm test` (it bundles the renderers into test/.out/ first).
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');

const { openPptxEngine, renderPptx } = require('../.out/pptx.js');
const { parseZip } = require('../.out/sheet.js');

const sample = (name) => new Uint8Array(fs.readFileSync(path.join(__dirname, '..', 'samples', name)));
const RUN = { purpose: 'save', onYield() {} };
const PNG = new Uint8Array(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg==', 'base64'));

const open = (bytes) => openPptxEngine(bytes, { fileName: 'a.pptx', log() {} });

/** sample.pptx (or `from`) with `edit(zip, change)` applied. */
async function patched(edit, from = sample('sample.pptx')) {
  const zip = await JSZip.loadAsync(from);
  await edit(zip, async (part, f) => {
    const xml = await zip.file(part).async('string');
    const next = f(xml);
    assert.notEqual(next, xml, `${part} must change`);
    zip.file(part, next);
  });
  return zip.generateAsync({ type: 'uint8array' });
}

/** An open deck with short helpers. */
async function deck(bytes = sample('sample.pptx')) {
  const engine = await open(bytes);
  const slides = engine.model().slides.map((s) => s.id);
  const steps = [];
  const d = {
    engine,
    slides,
    steps,
    async op(op) {
      const step = await engine.apply(engine.parse(op));
      if (step) steps.push(step);
      return step?.change ?? null;
    },
    shapes: async (slide) => (await engine.read({ kind: 'slide', slide })).shapes,
    text: async (slide, shape, cell) => (await engine.read({ kind: 'text', slide, shape, ...(cell ? { cell } : {}) })).paragraphs,
    async plain(slide, shape, cell) {
      return (await d.text(slide, shape, cell)).map((p) => p.text).join('\n');
    },
    async build() {
      const snapshot = engine.snapshot();
      const built = await snapshot.build(RUN);
      await snapshot.verify(built.bytes, RUN);
      return built;
    },
    async part(name) {
      const file = (await JSZip.loadAsync((await d.build()).bytes)).file(name);
      return file ? file.async('string') : null;
    },
    /** Undo everything: the file must be the old one byte for byte; then redo gives the same new bytes. */
    async roundTrip() {
      const before = await d.build();
      for (const step of [...steps].reverse()) engine.undo(step);
      const undone = await d.build();
      assert.deepEqual(undone.parts, { changed: [], added: [], removed: [] });
      assert.equal(Buffer.compare(undone.bytes, bytes), 0, 'undo of everything gives the original file');
      for (const step of steps) engine.redo(step);
      assert.equal(Buffer.compare((await d.build()).bytes, before.bytes), 0, 'redo gives the same bytes');
      return before;
    },
  };
  return d;
}

/** Every part the build does not name is stored with the same bytes. */
function assertOthersIdentical(base, built) {
  const a = parseZip(base);
  const b = parseZip(built.bytes);
  const named = new Set([...built.parts.changed, ...built.parts.removed]);
  for (const entry of a.entries) {
    if (named.has(entry.name)) continue;
    const now = b.get(entry.name);
    assert.ok(now, `${entry.name} is still there`);
    assert.equal(Buffer.compare(a.buf.subarray(entry.lho, entry.spanEnd), b.buf.subarray(now.lho, now.spanEnd)), 0, `${entry.name} is unchanged`);
  }
  assert.deepEqual(b.entries.filter((e) => !a.get(e.name)).map((e) => e.name).sort(), [...built.parts.added].sort());
}

const refused = (re, code = 'blocked') => (err) => err.name === 'EngineRefusal' && err.code === code && re.test(err.message);
const byName = (shapes, re) => {
  const shape = shapes.find((s) => re.test(s.name));
  assert.ok(shape, `a shape like ${re}`);
  return shape;
};

// ----- addresses -----

test('every drawn element of the sample decks belongs to a shape of the slide, at the same place', async () => {
  for (const name of ['sample.pptx', 'Performance_Optimization_Report_v2.pptx']) {
    const d = await deck(sample(name));
    const whole = await renderPptx(sample(name));
    let count = 0;
    for (const [i, slide] of d.slides.entries()) {
      const view = await d.engine.read({ kind: 'slide', slide });
      const plain = (elements) => JSON.stringify(elements, (key, value) => (key === 'order' ? undefined : value));
      assert.equal(plain(view.slide.elements), plain(whole.getSlide(i).elements), 'the slide alone looks like the slide in the deck');
      const byId = new Map(view.shapes.map((s) => [s.id, s]));
      const check = (elements, top) => {
        for (const el of elements) {
          const shape = byId.get(el.id);
          assert.ok(shape, `${name} ${slide}: ${el.type} ${el.id}`);
          assert.equal(shape.parent === undefined, top);
          if (top && shape.x !== undefined) {
            for (const [a, b] of [[shape.x, el.left], [shape.y, el.top], [shape.w, el.width], [shape.h, el.height]]) assert.ok(Math.abs(a - b) < 0.6, `${el.id}: ${a} / ${b}`);
          }
          if (el.type === 'group') check(el.elements, false);
          count++;
        }
      };
      check(view.slide.elements.filter((el) => !el.layout), true);
    }
    assert.ok(count > 40);
  }
});

test('doubled and missing ids: every shape has its own address, the first edit writes the ids', async () => {
  const bytes = await patched((_zip, change) =>
    change('ppt/slides/slide3.xml', (xml) => {
      let n = 0;
      return xml.replace(/<p:cNvPr id="\d+"/g, (tag) => (n++ === 0 ? tag : n === 3 ? '<p:cNvPr' : '<p:cNvPr id="5"'));
    }),
  );
  const d = await deck(bytes);
  const slide = d.slides[2];
  const before = await d.shapes(slide);
  assert.equal(new Set(before.map((s) => s.id)).size, before.length);
  const drawn = (await d.engine.read({ kind: 'slide', slide })).slide.elements.filter((el) => !el.layout);
  assert.deepEqual(drawn.map((el) => el.id), before.filter((s) => !s.parent).map((s) => s.id), 'the drawn elements have the same addresses');
  const rect = byName(before, /./);
  await d.op({ kind: 'altText', slide, shape: rect.id, text: 'x' });
  const after = await d.shapes(slide);
  assert.deepEqual(after.map((s) => [s.id, s.name]), before.map((s) => [s.id, s.name]));
  const xml = await d.part('ppt/slides/slide3.xml');
  const ids = [...xml.matchAll(/<p:cNvPr[^>]*\sid="(\d+)"/g)].map((m) => m[1]);
  assert.equal(new Set(ids).size, ids.length);
  await d.roundTrip();
});

// ----- text -----

test('typing changes only the paragraph; every other part keeps its bytes', async () => {
  const bytes = sample('sample.pptx');
  const d = await deck(bytes);
  const slide = d.slides[0];
  const [title] = await d.shapes(slide);
  const change = await d.op({ kind: 'text', slide, shape: title.id, from: [0, 0], to: [0, 10], text: 'My <first> & "best"' });
  assert.deepEqual(change.touched, [slide]);
  assert.equal(change.slides[0].title, 'My <first> & "best" Sample Presentation');
  const built = await d.build();
  assert.deepEqual(built.parts, { changed: [slide], added: [], removed: [] });
  assertOthersIdentical(bytes, built);
  const old = await (await JSZip.loadAsync(bytes)).file(slide).async('string');
  assert.equal(await d.part(slide), old.replace('FileStudio Sample', 'My &lt;first&gt; &amp; "best" Sample'));
  const doc = await renderPptx(built.bytes);
  assert.equal(doc.meta.slides[0].title, 'My <first> & "best" Sample Presentation');
  await d.roundTrip();
});

test('Enter splits, Backspace joins, the format of the text stays', async () => {
  const d = await deck();
  const slide = d.slides[1];
  const body = (await d.shapes(slide)).find((s) => s.text && s.placeholder && s.placeholder !== 'title');
  const old = await d.text(slide, body.id);
  const at = Math.floor(old[0].text.length / 2);
  await d.op({ kind: 'text', slide, shape: body.id, from: [0, at], to: [0, at], text: '\n' });
  let now = await d.text(slide, body.id);
  assert.equal(now.length, old.length + 1);
  assert.equal(now[0].text + now[1].text, old[0].text);
  assert.deepEqual([now[1].level, now[1].bullet, now[1].runs.at(-1).size], [old[0].level, old[0].bullet, old[0].runs.at(-1).size]);
  await d.op({ kind: 'text', slide, shape: body.id, from: [0, at], to: [1, 0], text: '' });
  now = await d.text(slide, body.id);
  assert.deepEqual(now.map((p) => p.text), old.map((p) => p.text));
  // The whole text deleted: the format of the first run waits in the empty paragraph.
  await d.op({ kind: 'text', slide, shape: body.id, from: [0, 0], to: [now.length - 1, now.at(-1).text.length], text: '' });
  now = await d.text(slide, body.id);
  assert.deepEqual([now.length, now[0].text, now[0].end.size, now[0].end.bold], [1, '', old[0].runs[0].size, old[0].runs[0].bold]);
  await d.op({ kind: 'text', slide, shape: body.id, from: [0, 0], to: [0, 0], text: 'one\vtwo\nthree 😀\ttab' });
  now = await d.text(slide, body.id);
  assert.deepEqual(now.map((p) => p.text), ['one\vtwo', 'three 😀\ttab']);
  assert.deepEqual(now[0].runs.map((r) => r.type), ['text', 'break', 'text']);
  await d.roundTrip();
});

test('text ops with a wrong range, a half character or characters XML cannot hold are refused', async () => {
  const d = await deck();
  const slide = d.slides[0];
  const [{ id: shape }] = await d.shapes(slide);
  const op = (from, to, text) => d.op({ kind: 'text', slide, shape, from, to, text });
  await op([0, 0], [0, 0], '😀');
  await assert.rejects(op([0, 1], [0, 1], 'x'), refused(/inside a character/, 'invalid'));
  await assert.rejects(op([0, 0], [0, 9999], 'x'), refused(/not the same/, 'invalid'));
  await assert.rejects(op([7, 0], [7, 0], 'x'), refused(/not the same/, 'invalid'));
  await assert.rejects(op([0, 5], [0, 2], 'x'), refused(/range/, 'invalid'));
  await assert.rejects(op([0, 0], [0, 0], 'a\u0001'), refused(/control/, 'invalid'));
  await assert.rejects(op([0, 0], [0, 0], '\uFFFC'), refused(/object/, 'invalid'));
  assert.equal(await op([0, 0], [0, 0], ''), null, 'nothing changed: no undo step');
  await assert.rejects(d.op({ kind: 'text', slide: 'ppt/slides/slide99.xml', shape, from: [0, 0], to: [0, 0], text: 'x' }), refused(/not in the presentation/));
  await assert.rejects(d.op({ kind: 'text', slide, shape: '999', from: [0, 0], to: [0, 0], text: 'x' }), refused(/not on the slide/));
  assert.equal(d.steps.length, 1);
  await d.roundTrip();
});

test('fields and equations are one locked character: text goes beside them, never over them', async () => {
  const field = '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"/><a:t>12</a:t></a:fld>';
  const math = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><a14:m/></mc:Choice><mc:Fallback/></mc:AlternateContent>';
  const d = await deck(await patched((_zip, change) => change('ppt/slides/slide1.xml', (xml) => xml.replace(/(<a:p>[\s\S]*?)<\/a:p>/, `$1${field}<a:r><a:t>after</a:t></a:r>${math}</a:p>`))));
  const slide = d.slides[0];
  const [{ id: shape }] = await d.shapes(slide);
  const [p] = await d.text(slide, shape);
  const at = p.text.indexOf('\uFFFC');
  assert.equal(p.text.slice(at), '\uFFFCafter\uFFFC');
  assert.equal(p.runs.find((r) => r.type === 'locked').shown, '12');
  await assert.rejects(d.op({ kind: 'text', slide, shape, from: [0, at - 1], to: [0, at + 1], text: '' }), refused(/locked piece/));
  await d.op({ kind: 'text', slide, shape, from: [0, at], to: [0, at], text: ' before ' });
  await d.op({ kind: 'text', slide, shape, from: [0, at + 9], to: [0, at + 14], text: 'behind' });
  await d.op({ kind: 'format', slide, shape, style: { bold: true } });
  const xml = await d.part(slide);
  assert.ok(xml.includes(math), 'the equation is the same');
  assert.match(xml, /type="slidenum"><a:rPr lang="en-US" b="1"\/><a:t>12<\/a:t><\/a:fld>/);
  assert.match(await d.plain(slide, shape), / before \uFFFCbehind\uFFFC$/);
  await d.roundTrip();
});

test('text format: set, inherited again, cleared; the order of the elements is the one of the schema', async () => {
  const d = await deck();
  const slide = d.slides[0];
  const [{ id: shape }] = await d.shapes(slide);
  const target = { slide, shape };
  const old = (await d.text(slide, shape))[0].runs[0];
  await d.op({ kind: 'format', ...target, from: [0, 0], to: [0, 4], style: { bold: !old.bold, italic: true, underline: true, strike: true, size: 33.5, font: 'Georgia', color: 'accent2', highlight: 'ffff00', script: 1 } });
  const [run, rest] = (await d.text(slide, shape))[0].runs;
  assert.deepEqual([run.text, run.bold, run.italic, run.underline, run.strike, run.size, run.font, run.highlight, run.script], ['File', !old.bold, true, true, true, 33.5, 'Georgia', 'FFFF00', 1]);
  assert.equal(run.color, d.engine.model().themeColors.accent2);
  assert.deepEqual([rest.size, rest.font, rest.color], [old.size, old.font, old.color]);
  const rPr = /<a:rPr\b[^>]*>(.*?)<\/a:rPr>/.exec(await d.part(slide))[1];
  assert.deepEqual([...rPr.matchAll(/<a:(solidFill|highlight|latin|cs)\b/g)].map((m) => m[1]), ['solidFill', 'highlight', 'latin', 'cs']);
  await d.op({ kind: 'format', ...target, from: [0, 0], to: [0, 4], style: { bold: false, size: null, color: null } });
  const again = (await d.text(slide, shape))[0].runs[0];
  assert.deepEqual([again.bold, again.italic], [false, true]);
  await d.op({ kind: 'format', ...target, style: {}, clear: true });
  assert.ok((await d.text(slide, shape))[0].runs.every((r) => !r.italic && !r.strike && r.script === 0 && r.highlight === undefined));
  for (const style of [{ size: 0 }, { color: 'red' }, { color: '"/>' }, { bold: 1 }, { font: '' }]) assert.throws(() => d.engine.parse({ kind: 'format', ...target, style }), refused(/could not read/, 'invalid'));
  await d.roundTrip();
});

test('paragraph format: alignment, level, bullets, spacing', async () => {
  const d = await deck();
  const slide = d.slides[0];
  const [{ id: shape }] = await d.shapes(slide);
  const set = (style) => d.op({ kind: 'paragraph', slide, shape, style });
  await set({ align: 'right', level: 2, before: 6, after: 3, lineSpacing: 150, bullet: { number: 'arabicPeriod', start: 3 } });
  let [p] = await d.text(slide, shape);
  assert.deepEqual([p.align, p.level, p.bullet], ['right', 2, { number: 'arabicPeriod', start: 3 }]);
  const pPr = /<a:pPr\b[^>]*>.*?<\/a:pPr>/.exec(await d.part(slide))[0];
  assert.deepEqual([...pPr.matchAll(/<a:(lnSpc|spcBef|spcAft|buFont|buAutoNum)\b/g)].map((m) => m[1]), ['lnSpc', 'spcBef', 'spcAft', 'buFont', 'buAutoNum']);
  await set({ bullet: { char: '•' } });
  [p] = await d.text(slide, shape);
  assert.deepEqual(p.bullet, { char: '•' });
  await set({ bullet: 'none', align: null });
  [p] = await d.text(slide, shape);
  assert.equal(p.bullet, 'none');
  assert.throws(() => d.engine.parse({ kind: 'paragraph', slide, shape, style: { bullet: { number: 'x"/>' } } }), refused(/could not read/, 'invalid'));
  await d.roundTrip();
});

test('an object or cell without a text body can get a text', async () => {
  const d = await deck(await patched((_zip, change) => change('ppt/slides/slide1.xml', (xml) => xml.replace(/<p:txBody>[\s\S]*?<\/p:txBody>/, ''))));
  const slide = d.slides[0];
  const [shape] = await d.shapes(slide);
  assert.equal(shape.text, true);
  assert.equal(await d.plain(slide, shape.id), '');
  assert.equal(d.steps.length, 0);
  await d.op({ kind: 'text', slide, shape: shape.id, from: [0, 0], to: [0, 0], text: 'Now' });
  assert.equal(await d.plain(slide, shape.id), 'Now');
  assert.match(await d.part(slide), /<\/p:spPr>|<p:spPr\/>\s*<p:txBody>/);
  await d.roundTrip();
});

// ----- slides -----

test('slides: add, duplicate, move, hide, delete keep order, relations and content types right', async () => {
  const bytes = sample('sample.pptx');
  const d = await deck(bytes);
  const ids = () => d.engine.model().slides.map((s) => s.id);
  const added = (await d.op({ kind: 'slideAdd', after: d.slides[0] })).select.slide;
  assert.deepEqual(ids().slice(0, 3), [d.slides[0], added, d.slides[1]]);
  const copy = (await d.op({ kind: 'slideDuplicate', slides: [d.slides[5]] })).select.slide;
  assert.equal(ids().indexOf(copy), ids().indexOf(d.slides[5]) + 1);
  const model = d.engine.model().slides;
  assert.equal(model.find((s) => s.id === copy).title, model.find((s) => s.id === d.slides[5]).title);
  assert.equal(model.find((s) => s.id === copy).hasNotes, true);
  let built = await d.build();
  assertOthersIdentical(bytes, built);
  const zip = await JSZip.loadAsync(built.bytes);
  const chartOf = async (slide) => /Target="(\.\.\/charts\/[^"]+)"/.exec(await zip.file(slide.replace('slides/', 'slides/_rels/') + '.rels').async('string'))[1];
  assert.notEqual(await chartOf(copy), await chartOf(d.slides[5]), 'the copy has its own chart');
  assert.equal((await renderPptx(built.bytes)).meta.slideCount, 10);

  await d.op({ kind: 'slideMove', slides: [d.slides[7], d.slides[0]], before: d.slides[2] });
  assert.deepEqual(ids().slice(0, 5), [added, d.slides[1], d.slides[0], d.slides[7], d.slides[2]]);
  assert.equal(await d.op({ kind: 'slideMove', slides: [added], before: d.slides[1] }), null);
  await d.op({ kind: 'slideHide', slides: [added], hidden: true });
  await d.op({ kind: 'slideDelete', slides: [copy, d.slides[5]] });
  built = await d.build();
  assert.deepEqual(built.parts.removed.filter((n) => /charts/.test(n)).length > 0, true, 'charts of a deleted slide go with it');
  const doc = await renderPptx(built.bytes);
  assert.deepEqual(doc.meta.slides.map((s) => s.part), ids());
  assert.equal(doc.meta.slides[0].hidden, true);
  await assert.rejects(d.op({ kind: 'slideDelete', slides: ids() }), refused(/at least one slide/));
  // A name is not used again, so the address of a deleted slide never means another slide.
  const last = (await d.op({ kind: 'slideAdd', after: null })).select.slide;
  assert.equal(ids()[0], last);
  assert.ok(![copy, d.slides[5]].includes(last));
  await d.roundTrip();
});

test('sections, custom shows and links follow the slides', async () => {
  const rid = (xml, i) => [...xml.matchAll(/<p:sldId [^>]*>/g)].map((m) => [/ id="(\d+)"/.exec(m[0])[1], /r:id="([^"]+)"/.exec(m[0])[1]])[i];
  let shown;
  const bytes = await patched(async (_zip, change) => {
    await change('ppt/presentation.xml', (xml) => {
      const all = [0, 1, 2, 3, 4, 5, 6, 7].map((i) => rid(xml, i));
      shown = all[1][1];
      const section = (name, from, to) => `<p14:section name="${name}" id="{00000000-0000-0000-0000-00000000000${from}}"><p14:sldIdLst>${all.slice(from, to).map(([id]) => `<p14:sldId id="${id}"/>`).join('')}</p14:sldIdLst></p14:section>`;
      const lst = `<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">${section('A', 0, 2)}${section('B', 2, 8)}</p14:sectionLst></p:ext></p:extLst>`;
      return xml
        .replace(/<p:extLst>[\s\S]*<\/p:extLst>/, '')
        .replace(/(<p:notesSz[^>]*>)/, `$1<p:custShowLst><p:custShow name="S" id="0"><p:sldLst><p:sld r:id="${shown}"/><p:sld r:id="${all[2][1]}"/></p:sldLst></p:custShow></p:custShowLst>`)
        .replace('</p:presentation>', `${lst}</p:presentation>`);
    });
    await change('ppt/slides/_rels/slide1.xml.rels', (xml) => xml.replace('</Relationships>', '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide2.xml"/></Relationships>'));
    await change('ppt/slides/slide1.xml', (xml) => xml.replace(/<a:rPr([^>]*?)\/>/, '<a:rPr$1><a:hlinkClick r:id="rId90" action="ppaction://hlinksldjump"/></a:rPr>'));
  });
  const d = await deck(bytes);
  const sections = async () => {
    const xml = await d.part('ppt/presentation.xml');
    return [...xml.matchAll(/<p14:section [\s\S]*?<\/p14:section>/g)].map((m) => (m[0].match(/<p14:sldId /g) ?? []).length);
  };
  await d.op({ kind: 'slideAdd', after: d.slides[1] });
  assert.deepEqual(await sections(), [3, 6]);
  await d.op({ kind: 'slideMove', slides: [d.slides[0]], before: null });
  assert.deepEqual(await sections(), [2, 7]);
  await d.op({ kind: 'slideDelete', slides: [d.slides[1]] });
  assert.deepEqual(await sections(), [1, 7]);
  const presentation = await d.part('ppt/presentation.xml');
  assert.equal(presentation.includes(`"${shown}"`), false);
  assert.match(await d.part(d.slides[0]), /<a:hlinkClick r:id="" action="ppaction:\/\/noaction"\/>/);
  assert.equal((await d.part('ppt/slides/_rels/slide1.xml.rels')).includes('slide2.xml'), false);
  await d.roundTrip();
});

test('speaker notes: only the changed piece is replaced; a slide without notes gets a notes page', async () => {
  const d = await deck();
  const slide = d.slides[0];
  const old = (await d.engine.read({ kind: 'notes', slide })).text;
  assert.match(old, /^Speaker notes/);
  const change = await d.op({ kind: 'notes', slide, text: `${old}\nOne more line & "more"` });
  assert.deepEqual([change.touched, change.notes], [[], [slide]]);
  const without = d.slides[2];
  const first = await d.op({ kind: 'notes', slide: without, text: 'New\nnotes' });
  assert.equal(first.slides[2].hasNotes, true);
  assert.equal(await d.op({ kind: 'notes', slide: without, text: 'New\nnotes' }), null);
  const doc = await renderPptx((await d.build()).bytes);
  assert.deepEqual([doc.getSlide(0).notes, doc.getSlide(2).notes], [`${old}\nOne more line & "more"`, 'New\nnotes']);
  await d.roundTrip();
});

test('a deck without a notes master gets one', async () => {
  const bytes = await patched(async (zip, change) => {
    for (const name of Object.keys(zip.files)) if (/notes(?:Slide|Master)/.test(name)) zip.remove(name);
    await change('[Content_Types].xml', (xml) => xml.replace(/<Override[^>]*notes[^>]*>/g, ''));
    await change('ppt/_rels/presentation.xml.rels', (xml) => xml.replace(/<Relationship [^>]*notesMaster[^>]*>/g, ''));
    await change('ppt/presentation.xml', (xml) => xml.replace(/<p:notesMasterIdLst>[\s\S]*?<\/p:notesMasterIdLst>/, ''));
    for (const name of Object.keys(zip.files)) if (/slides\/_rels\/slide[1268]\./.test(name)) await change(name, (xml) => xml.replace(/<Relationship [^>]*notesSlide[^>]*>/g, ''));
  });
  const d = await deck(bytes);
  await d.op({ kind: 'notes', slide: d.slides[3], text: 'first' });
  await d.op({ kind: 'notes', slide: d.slides[4], text: 'second' });
  const built = await d.build();
  assert.equal(built.parts.added.filter((n) => /^ppt\/notesMasters\/[^/]+$/.test(n)).length, 1);
  assert.match(await d.part('ppt/presentation.xml'), /<\/p:sldMasterIdLst>\s*<p:notesMasterIdLst><p:notesMasterId r:id="rId\d+"\/><\/p:notesMasterIdLst>/);
  assert.equal((await renderPptx(built.bytes)).getSlide(4).notes, 'second');
  await d.roundTrip();
});

test('slide background: colour and back to the layout', async () => {
  const d = await deck();
  await d.op({ kind: 'slideBackground', slides: [d.slides[0]], color: '112233' });
  const view = await d.engine.read({ kind: 'slide', slide: d.slides[0] });
  assert.equal(view.slide.background.value.toLowerCase(), '#112233');
  await d.op({ kind: 'slideBackground', slides: [d.slides[0]], color: null });
  assert.equal((await d.part(d.slides[0])).includes('<p:bg>'), false);
  await d.roundTrip();
});

// ----- objects -----

test('objects: a placeholder that takes its place from the layout can be moved; sizes that were not sent stay exact', async () => {
  const d = await deck();
  const slide = d.slides[0];
  const [title] = await d.shapes(slide);
  assert.ok(title.w > 0, 'inherited size');
  await d.op({ kind: 'geometry', slide, items: [{ shape: title.id, x: 10.5, rot: -30, flipH: true }] });
  const [now] = await d.shapes(slide);
  assert.deepEqual([now.x, now.y, now.w, now.h, now.rot, now.flipH], [10.5, title.y, title.w, title.h, 330, true]);
  assert.equal(await d.op({ kind: 'geometry', slide, items: [{ shape: title.id, x: now.x, y: now.y, w: now.w, h: now.h }] }), null);
  await d.roundTrip();
});

test('groups: the group moves with its children, a child alone is refused but its text can be edited', async () => {
  const d = await deck();
  for (const slide of d.slides) {
    const shapes = await d.shapes(slide);
    const child = shapes.find((s) => s.parent && s.text);
    if (!child) continue;
    const group = shapes.find((s) => s.id === child.parent);
    await assert.rejects(d.op({ kind: 'geometry', slide, items: [{ shape: child.id, x: 1 }] }), refused(/group/));
    await assert.rejects(d.op({ kind: 'shapeDelete', slide, shapes: [child.id] }), refused(/group/));
    await d.op({ kind: 'text', slide, shape: child.id, from: [0, 0], to: [0, 0], text: 'Hi ' });
    await d.op({ kind: 'geometry', slide, items: [{ shape: group.id, w: group.w * 2, h: group.h * 2 }] });
    const elements = (await d.engine.read({ kind: 'slide', slide })).slide.elements;
    const drawn = elements.find((el) => el.id === group.id && !el.layout);
    assert.ok(Math.abs(drawn.width - group.w * 2) < 0.6);
    assert.ok(drawn.elements.find((el) => el.id === child.id).content.includes('Hi'));
    await d.roundTrip();
    return;
  }
  assert.fail('the sample has a group with text');
});

test('objects: insert, duplicate, order, style, delete', async () => {
  const d = await deck();
  const slide = d.slides[0];
  const made = [];
  for (const type of ['text', 'rect', 'roundRect', 'ellipse', 'line', 'arrow']) {
    made.push(...(await d.op({ kind: 'shapeInsert', slide, type, x: 10, y: 20, w: 100, h: 50, text: type === 'text' ? 'a\nb' : undefined })).select.shapes);
  }
  let shapes = await d.shapes(slide);
  assert.deepEqual(shapes.slice(-6).map((s) => s.kind), ['shape', 'shape', 'shape', 'shape', 'line', 'line']);
  assert.equal(await d.plain(slide, made[0]), 'a\nb');
  await d.op({ kind: 'shapeStyle', slide, shapes: made.slice(1, 3), fill: 'FF8800', line: 'accent1', lineWidth: 3 });
  shapes = await d.shapes(slide);
  assert.deepEqual([shapes.at(-5).fill, shapes.at(-5).line, shapes.at(-5).lineWidth], ['FF8800', 'accent1', 3]);
  await assert.rejects(d.op({ kind: 'shapeStyle', slide, shapes: [made[4]], fill: 'FF0000' }), refused(/no fill/));
  await d.op({ kind: 'shapeOrder', slide, shapes: [made[1], made[3]], to: 'back' });
  assert.deepEqual((await d.shapes(slide)).slice(0, 2).map((s) => s.id), [made[1], made[3]]);
  await d.op({ kind: 'shapeOrder', slide, shapes: [made[1]], to: 'forward' });
  assert.deepEqual((await d.shapes(slide)).slice(0, 2).map((s) => s.id), [made[3], made[1]]);
  const copies = (await d.op({ kind: 'shapeDuplicate', slide, shapes: [made[1], made[4]], dx: 5, dy: 7 })).select.shapes;
  shapes = await d.shapes(slide);
  const copy = shapes.find((s) => s.id === copies[0]);
  assert.deepEqual([copy.x, copy.y, copy.fill], [15, 27, 'FF8800']);
  await d.op({ kind: 'shapeDelete', slide, shapes: [...made, ...copies] });
  assert.equal((await d.shapes(slide)).length, shapes.length - 8);
  await d.roundTrip();
});

test('deleting an animated object removes its effects, and an empty p:timing', async () => {
  const effect = (id, spid, extra = '') =>
    `<p:par><p:cTn id="${id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${id + 1}" fill="hold"><p:childTnLst><p:par><p:cTn id="${id + 2}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:childTnLst><p:set><p:cBhvr><p:cTn id="${id + 3}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="${spid}">${extra}</p:spTgt></p:tgtEl></p:cBhvr></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
  const timing = (effects, builds) =>
    `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${effects}</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst>${builds}</p:bldLst></p:timing></p:sld>`;
  const range = (n) => `<p:txEl><p:pRg st="${n}" end="${n}"/></p:txEl>`;
  const plain = await deck();
  const [a, b] = (await plain.shapes(plain.slides[1])).map((s) => s.id);
  const bytes = await patched((_zip, change) =>
    change('ppt/slides/slide2.xml', (xml) =>
      xml.replace('</p:sld>', timing(effect(3, a) + effect(10, b, range(0)) + effect(20, b, range(1)) + effect(30, b, range(2)), `<p:bldP spid="${a}" grpId="0"/><p:bldP spid="${b}" grpId="0" build="p"/>`)),
    ),
  );
  const d = await deck(bytes);
  const slide = d.slides[1];
  const ranges = async () => [...(await d.part(slide)).matchAll(/<p:pRg st="(\d+)" end="(\d+)"/g)].map((m) => Number(m[1]));
  // A new paragraph after the first one: the effects of the later ones move on.
  await d.op({ kind: 'text', slide, shape: b, from: [0, 0], to: [0, 0], text: 'x\n' });
  assert.deepEqual(await ranges(), [0, 2, 3]);
  // Paragraphs 1 and 2 joined to 0: the effect of paragraph 2 goes.
  await d.op({ kind: 'text', slide, shape: b, from: [0, 0], to: [2, 0], text: '' });
  assert.deepEqual(await ranges(), [0, 1]);
  await d.op({ kind: 'shapeDelete', slide, shapes: [a] });
  let xml = await d.part(slide);
  assert.equal(xml.includes(`spid="${a}"`), false);
  assert.ok(xml.includes(`<p:bldP spid="${b}"`));
  await d.op({ kind: 'shapeDelete', slide, shapes: [b] });
  xml = await d.part(slide);
  assert.equal(xml.includes('<p:timing'), false);
  await d.roundTrip();
});

test('pictures: insert, replace (own proportions, old picture removed), alternative text', async () => {
  const d = await deck();
  const slide = d.slides[3];
  const [id] = (await d.op({ kind: 'pictureInsert', slide, data: PNG, x: 5, y: 6, w: 40, h: 30, alt: 'A "b" <c>' })).select.shapes;
  let shape = (await d.shapes(slide)).find((s) => s.id === id);
  assert.deepEqual([shape.kind, shape.alt, shape.x, shape.w], ['picture', 'A "b" <c>', 5, 40]);
  let built = await d.build();
  const [media] = built.parts.added;
  assert.match(media, /^ppt\/media\/image\d+\.png$/);
  await d.op({ kind: 'pictureReplace', slide, shape: id, data: PNG });
  shape = (await d.shapes(slide)).find((s) => s.id === id);
  assert.deepEqual([shape.x, shape.y, shape.w, shape.h], [10, 6, 30, 30]);
  built = await d.build();
  assert.equal(built.parts.added.length, 1);
  assert.notEqual(built.parts.added[0], media, 'the name of the first picture is not used again');
  await d.op({ kind: 'altText', slide, shape: id, text: '' });
  assert.equal((await d.shapes(slide)).find((s) => s.id === id).alt, '');
  await assert.rejects(d.op({ kind: 'pictureInsert', slide, data: new Uint8Array(100), x: 0, y: 0, w: 1, h: 1 }), refused(/Only PNG, JPEG and GIF/));
  const known = (await d.engine.read({ kind: 'slide', slide })).slide.elements.filter((el) => el.type === 'image' && !el.layout);
  const again = (await d.engine.read({ kind: 'slide', slide, known: [known[0].ref] })).slide.elements.filter((el) => el.type === 'image' && !el.layout);
  assert.deepEqual([again[0].base64, again[0].pictureKnown], ['', true]);
  await d.roundTrip();
});

// ----- tables -----

test('tables: cell text, rows and columns', async () => {
  const d = await deck();
  const slide = d.slides[4];
  const table = (await d.shapes(slide)).find((s) => s.kind === 'table');
  const target = { slide, shape: table.id };
  const cell = (r, c) => d.plain(slide, table.id, [r, c]);
  const old = await cell(3, 0);
  await d.op({ kind: 'text', ...target, cell: [3, 0], from: [0, 0], to: [0, 0], text: 'New ' });
  assert.equal(await cell(3, 0), `New ${old}`);
  await d.op({ kind: 'tableInsert', ...target, what: 'row', at: 3 });
  assert.equal(await cell(3, 0), '');
  assert.equal(await cell(4, 0), `New ${old}`);
  const size = () => d.shapes(slide).then((all) => all.find((s) => s.id === table.id));
  assert.deepEqual([(await size()).rows, (await size()).columns], [table.rows + 1, table.columns]);
  await d.op({ kind: 'tableDelete', ...target, what: 'row', at: 3, count: 1 });
  assert.equal(await cell(3, 0), `New ${old}`);
  await assert.rejects(d.op({ kind: 'tableDelete', ...target, what: 'row', at: 0, count: table.rows }), refused(/Delete the table instead|merged/));
  await assert.rejects(d.op({ kind: 'text', ...target, cell: [99, 0], from: [0, 0], to: [0, 0], text: 'x' }), refused(/does not exist/));
  await d.op({ kind: 'geometry', slide, items: [{ shape: table.id, w: 300 }] });
  const grid = [...(await d.part(slide)).matchAll(/<a:gridCol\b[^>]*\bw="(\d+)"/g)].reduce((sum, m) => sum + Number(m[1]), 0);
  assert.equal(grid, 300 * 12700);
  await d.roundTrip();
});

test('merged cells are not torn apart', async () => {
  const cell = (attrs, text) => `<a:tc${attrs}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`;
  const rows = [
    cell('', 'a') + cell(' gridSpan="2"', 'b') + cell(' hMerge="1"', ''),
    cell(' rowSpan="2"', 'd') + cell('', 'e') + cell('', 'f'),
    cell(' vMerge="1"', '') + cell('', 'h') + cell('', 'i'),
  ];
  const tbl = `<a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="100"/><a:gridCol w="100"/><a:gridCol w="100"/></a:tblGrid>${rows.map((r) => `<a:tr h="100">${r}</a:tr>`).join('')}</a:tbl>`;
  const d = await deck(await patched((_zip, change) => change('ppt/slides/slide5.xml', (xml) => xml.replace(/<a:tbl>[\s\S]*?<\/a:tbl>/, tbl))));
  const slide = d.slides[4];
  const shape = (await d.shapes(slide)).find((s) => s.kind === 'table').id;
  const op = (kind, what, at, count) => d.op({ kind, slide, shape, what, at, ...(count ? { count } : {}) });
  await assert.rejects(op('tableInsert', 'row', 2), refused(/merged/));
  await assert.rejects(op('tableInsert', 'column', 2), refused(/merged/));
  await assert.rejects(op('tableDelete', 'row', 1, 1), refused(/merged/));
  await assert.rejects(op('tableDelete', 'column', 2, 1), refused(/merged/));
  await assert.rejects(d.text(slide, shape, [0, 2]), refused(/merged/));
  await op('tableInsert', 'row', 1);
  await op('tableInsert', 'column', 1);
  await op('tableInsert', 'row', 4);
  assert.deepEqual([(await d.shapes(slide)).find((s) => s.id === shape).rows, (await d.shapes(slide)).find((s) => s.id === shape).columns], [5, 4]);
  const xml = await d.part(slide);
  assert.equal((xml.match(/gridSpan="2"/g) ?? []).length, 2, 'the new row under the first one has the same merged cells');
  await d.roundTrip();
});

// ----- find and replace -----

test('find and replace: across runs, in cells and notes, in one step', async () => {
  const d = await deck();
  const find = async (query) => (await d.engine.read({ kind: 'find', query })).matches;
  const all = await find({ text: 'slide', notes: true });
  assert.ok(all.some((m) => m.shape === undefined) && all.some((m) => m.shape !== undefined));
  assert.ok((await find({ text: 'slide', matchCase: true })).length < all.length);
  assert.ok((await find({ text: 'lide', wholeWord: true })).length === 0);
  const slide = d.slides[0];
  const [{ id: shape }] = await d.shapes(slide);
  await d.op({ kind: 'format', slide, shape, from: [0, 2], to: [0, 6], style: { italic: true } });
  assert.equal((await find({ text: 'FileStudio', matchCase: true })).filter((m) => m.shape === shape && m.slide === slide).length, 1);
  await d.op({ kind: 'replaceAll', query: { text: 'filestudio', notes: true }, text: 'X$& <y>' });
  assert.match(await d.plain(slide, shape), /^X\$& <y> Sample/);
  assert.equal((await find({ text: 'filestudio', notes: true })).length, 0);
  assert.equal(await d.op({ kind: 'replaceAll', query: { text: 'not there at all' }, text: 'x' }), null);
  await d.roundTrip();
});

// ----- files that stay view-only -----

test('signed, macro, protected, Strict and damaged files are refused with a reason', async () => {
  const refusal = async (edit, re) => assert.rejects(open(await patched(edit)), refused(re));
  await refusal((zip) => zip.file('_xmlsignatures/sig1.xml', '<x/>'), /signed/);
  await refusal((zip) => zip.file('ppt/vbaProject.bin', 'x'), /macros/);
  await refusal((_z, change) => change('ppt/presentation.xml', (xml) => xml.replace(/(<p:notesSz[^>]*>)/, '$1<p:modifyVerifier/>')), /password/);
  await refusal((_z, change) => change('ppt/presentation.xml', (xml) => xml.replace('http://schemas.openxmlformats.org/presentationml/2006/main', 'http://purl.oclc.org/ooxml/presentationml/main')), /Strict/);
  await refusal((_z, change) => change('ppt/presentation.xml', (xml) => xml.slice(0, 400)), /damaged/);
  await refusal((_z, change) => change('ppt/presentation.xml', (xml) => xml.replace('?>', '?><!DOCTYPE p [<!ENTITY a "b">]>')), /damaged/);
  await assert.rejects(open(new TextEncoder().encode('hello')), refused(/cannot be edited/));
});

test('a slide the engine cannot read is locked; the others can be edited and it can be moved', async () => {
  const d = await deck(await patched((_zip, change) => change('ppt/slides/slide2.xml', (xml) => xml.slice(0, 600))));
  const [, bad, other] = d.slides;
  assert.match(d.engine.model().slides[1].locked, /cannot edit/);
  await assert.rejects(d.op({ kind: 'slideBackground', slides: [bad], color: 'FF0000' }), refused(/cannot edit/));
  await assert.rejects(d.op({ kind: 'slideDuplicate', slides: [bad] }), refused(/cannot edit/));
  assert.deepEqual((await d.engine.read({ kind: 'slide', slide: bad })).shapes, []);
  await d.op({ kind: 'slideMove', slides: [bad], before: null });
  await d.op({ kind: 'slideBackground', slides: [other], color: 'FF0000' });
  await d.roundTrip();
});

test('verify notices a file that is not the expected one', async () => {
  const d = await deck();
  await d.op({ kind: 'slideAdd', after: null });
  const snapshot = d.engine.snapshot();
  const { bytes } = await snapshot.build(RUN);
  await d.op({ kind: 'slideDelete', slides: [d.slides[1]] });
  await snapshot.verify(bytes, RUN); // later edits do not change a snapshot
  await assert.rejects(d.engine.snapshot().verify(bytes, RUN), /check of the new file failed/);
  const broken = await patched((_zip, change) => change(d.engine.model().slides[0].id, (xml) => xml.replace('<p:spPr/>', '<p:spPr></p:spPr>')), bytes);
  await assert.rejects(snapshot.verify(broken, RUN), /has other content/);
});

test('unknown or malformed ops are refused before anything happens', async () => {
  const { engine, slides } = await deck();
  const slide = slides[0];
  for (const op of [
    { kind: 'nothing' },
    { kind: 'text', slide, shape: '2', from: [0], to: [0, 0], text: '' },
    { kind: 'text', slide, shape: '2', from: [0, -1], to: [0, 0], text: '' },
    { kind: 'geometry', slide, items: [] },
    { kind: 'geometry', slide, items: [{ shape: '2', w: -5 }] },
    { kind: 'slideDelete', slides: [] },
    { kind: 'shapeStyle', slide, shapes: ['2'], fill: 'none"' },
    { kind: 'pictureInsert', slide, data: 'abc', x: 0, y: 0, w: 1, h: 1 },
    { kind: 'replaceAll', query: { text: '' }, text: '' },
  ]) {
    assert.throws(() => engine.parse(op), refused(/./, 'invalid'), JSON.stringify(op));
  }
  assert.deepEqual(engine.parse({ kind: 'slideHide', slides: [slide], hidden: true, extra: 1 }), { kind: 'slideHide', slides: [slide], hidden: true });
});

// ----- damaged but usable decks, old positions -----

const doubledIds = (from) => patched((_zip, change) => change('ppt/slides/slide1.xml', (xml) => {
  let n = 0;
  return xml.replace(/<p:cNvPr id="\d+"/g, (tag) => (++n === 3 ? '<p:cNvPr id="2"' : tag));
}), from);

/** sample.pptx with a link from slide 1 to slide 3. */
const linked = () => patched(async (_zip, change) => {
  await change('ppt/slides/_rels/slide1.xml.rels', (xml) => xml.replace('</Relationships>', '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide3.xml"/></Relationships>'));
  await change('ppt/slides/slide1.xml', (xml) => xml.replace(/(<p:cNvPr id="2"[^>]*?)\/>/, '$1><a:hlinkClick r:id="rId77" action="ppaction://hlinksldjump"/></p:cNvPr>'));
});

test('doubled ids: Replace All, a duplicate and the link to a deleted slide can be saved', async () => {
  const bytes = await doubledIds(await linked());
  for (const op of [
    { kind: 'replaceAll', query: { text: 'Sample' }, text: 'Example' },
    { kind: 'slideDuplicate', slides: ['ppt/slides/slide1.xml'] },
    { kind: 'slideDelete', slides: ['ppt/slides/slide3.xml'] },
  ]) {
    const d = await deck(bytes);
    const ids = (await d.shapes(d.slides[0])).map((s) => s.id);
    await d.op(op);
    assert.deepEqual((await d.shapes(d.slides[0])).map((s) => s.id), ids, 'the addresses stay');
    await d.roundTrip();
  }
});

test('a duplicate of a slide with a dead relationship can be saved', async () => {
  for (const edit of [
    (_zip, change) => change('ppt/slides/_rels/slide1.xml.rels', (xml) => xml.replace('</Relationships>', '<Relationship Id="rId98" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/NULL"/></Relationships>')),
    (_zip, change) => change('ppt/slides/slide1.xml', (xml) => xml.replace(/(<p:cNvPr id="2"[^>]*?)\/>/, '$1><a:hlinkClick r:id="rId99"/></p:cNvPr>')),
  ]) {
    const d = await deck(await patched(edit));
    await d.op({ kind: 'slideDuplicate', slides: [d.slides[0]] });
    await d.op({ kind: 'slideDuplicate', slides: [d.engine.model().slides[1].id] });
    await d.roundTrip();
  }
});

test('an edit that could not be saved is refused at once', async () => {
  // An undeclared prefix: the parser of the edit code takes it, a real XML parser does not.
  const d = await deck(await patched((_zip, change) => change('ppt/slides/slide1.xml', (xml) => xml.replace('</p:cSld>', '<foo:bar/></p:cSld>'))));
  await assert.rejects(d.op({ kind: 'text', slide: d.slides[0], shape: '2', from: [0, 0], to: [0, 0], text: 'x' }), refused(/could not save it after this change.*foo/));
  await d.op({ kind: 'slideBackground', slides: [d.slides[1]], color: 'FF0000' });
  await d.roundTrip();
});

test('a slide that is collapsed in the outline view can be deleted', async () => {
  const d = await deck(await patched(async (zip) => {
    const view = zip.file('ppt/viewProps.xml') ? await zip.file('ppt/viewProps.xml').async('string') : null;
    assert.ok(view);
    const list = '<p:outlineViewPr><p:cViewPr><p:scale><a:sx n="33" d="100"/><a:sy n="33" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr><p:sldLst><p:sld r:id="rId1" collapse="1"/><p:sld r:id="rId2" collapse="1"/></p:sldLst></p:outlineViewPr>';
    zip.file('ppt/viewProps.xml', view.replace(/<p:outlineViewPr>[\s\S]*?<\/p:outlineViewPr>/, '').replace(/(<p:notesTextViewPr|<p:slideSorterViewPr|<p:gridSpacing|<\/p:viewPr>)/, `${list}$1`));
    const rel = (n) => `<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${n}.xml"/>`;
    zip.file('ppt/_rels/viewProps.xml.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel(1)}${rel(2)}</Relationships>`);
  }));
  await d.op({ kind: 'slideDelete', slides: [d.slides[1]] });
  assert.match(await d.part('ppt/viewProps.xml'), /<p:sldLst><p:sld r:id="rId1" collapse="1"\/><\/p:sldLst>/);
  assert.doesNotMatch(await d.part('ppt/_rels/viewProps.xml.rels'), /slide2/);
  await d.roundTrip();
});

test('a tag with a very long run of spaces is changed fast', async () => {
  const spaces = ' '.repeat(300_000);
  for (const tag of [`<p:cNvPr id="2" name="${spaces}"/>`, `<p:cNvPr id="2" name="a"${spaces}/>`]) {
    const d = await deck(await patched((_zip, change) => change('ppt/slides/slide1.xml', (xml) => xml.replace(/<p:cNvPr id="2"[^>]*\/>/, tag))));
    const start = performance.now();
    await d.op({ kind: 'altText', slide: d.slides[0], shape: '2', text: 'alt' });
    assert.ok(performance.now() - start < 2000, `${Math.round(performance.now() - start)} ms`);
    assert.match(await d.part(d.slides[0]), / descr="alt"\/>/);
  }
});

test('an op made on an older text goes to the right place of the text of now', async () => {
  const slide = 'ppt/slides/slide1.xml';
  /** The text `now` after an edit that was made on `was`. */
  const run = async (was, now, op) => {
    const d = await deck();
    const old = await d.plain(slide, '2');
    if (now !== old) await d.op({ kind: 'text', slide, shape: '2', from: [0, 0], to: [0, old.length], text: now });
    await d.op({ slide, shape: '2', was, ...op });
    await d.roundTrip();
    return d;
  };
  const type = async (was, now, from, to, text) => (await run(was, now, { kind: 'text', from: [0, from], to: [0, to], text })).plain(slide, '2');
  assert.equal(await type('Sample deck', 'My Sample deck', 11, 11, '!'), 'My Sample deck!');
  assert.equal(await type('one two', 'one', 7, 7, ' x'), 'one x');
  assert.equal(await type('a b c d', 'X b Y c d', 2, 3, 'B'), 'X B Y c d');
  assert.equal(await type('one two three', 'one new two three', 0, 13, 'Z'), 'Znew ', 'what the other one wrote stays');
  assert.equal(await type('one two', 'two', 0, 4, ''), 'two');
  const bold = await run('one two', 'zero one two', { kind: 'format', from: [0, 4], to: [0, 7], style: { italic: true } });
  assert.deepEqual((await bold.text(slide, '2'))[0].runs.filter((r) => r.italic).map((r) => r.text), ['two']);
  await assert.rejects(run('one two', 'one', { kind: 'format', from: [0, 4], to: [0, 7], style: { italic: true } }), refused(/not the same/, 'invalid'));
  const lines = await run('a\nb', 'new\na\nb', { kind: 'paragraph', from: 1, to: 1, style: { align: 'right' } });
  assert.deepEqual((await lines.text(slide, '2')).map((p) => p.align === 'right'), [false, false, true]);

  const d = await deck();
  await d.op({ kind: 'notes', slide, text: 'OTHER one\ntwo' });
  await d.op({ kind: 'notes', slide, text: 'one\ntwo typed', was: 'one\ntwo' });
  assert.equal((await d.engine.read({ kind: 'notes', slide })).text, 'OTHER one\ntwo typed');
  await d.roundTrip();
});

test('text typed into a table cell never goes into another cell', async () => {
  const d = await deck();
  const slide = d.slides[4];
  const table = (await d.shapes(slide)).find((s) => s.kind === 'table').id;
  const was = await d.plain(slide, table, [0, 0]);
  const op = { kind: 'text', slide, shape: table, cell: [0, 0], was, from: [0, was.length], to: [0, was.length], text: '!' };
  await d.op({ kind: 'tableInsert', slide, shape: table, what: 'row', at: 0 });
  await assert.rejects(d.op(op), refused(/not the same/, 'invalid'));
});

// ----- random edits -----

test('random edits: every state can be saved and read back, undo of everything gives the same bytes', async () => {
  let seed = Number(process.env.FS_FUZZ_SEED ?? 7);
  const random = (n) => {
    seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
    return Math.floor((seed / 2 ** 32) * n);
  };
  const pick = (list) => list[random(list.length)];
  for (let round = 0; round < Number(process.env.FS_FUZZ_ROUNDS ?? 3); round++) {
    const bytes = round % 2 ? await doubledIds() : sample('sample.pptx');
    const d = await deck(bytes);
    for (let i = 0; i < 60; i++) {
      const slides = d.engine.model().slides.map((s) => s.id);
      const slide = pick(slides);
      const shapes = await d.shapes(slide);
      const top = shapes.filter((s) => !s.parent).map((s) => s.id);
      const kind = pick(['text', 'text', 'text', 'format', 'paragraph', 'notes', 'slideAdd', 'slideDuplicate', 'slideDelete', 'slideMove', 'geometry', 'shapeDelete', 'shapeDuplicate', 'shapeOrder', 'shapeInsert', 'pictureInsert', 'shapeStyle', 'tableInsert', 'replaceAll']);
      let op = { kind, slide };
      if (['text', 'format', 'paragraph'].includes(kind)) {
        const shape = pick(shapes.filter((s) => s.text));
        if (!shape) continue;
        const target = { slide, shape: shape.id, ...(shape.kind === 'table' ? { cell: [0, 0] } : {}) };
        const paragraphs = await d.text(slide, shape.id, target.cell);
        const spot = () => {
          const p = random(paragraphs.length);
          return [p, random(paragraphs[p].text.length + 1)];
        };
        const [from, to] = [spot(), spot()].sort((a, b) => a[0] - b[0] || a[1] - b[1]);
        if (kind === 'text') op = { kind, ...target, from, to, text: pick(['a', 'x\ny', '', '\v', '<&>"', 'word ']) };
        if (kind === 'format') op = { kind, ...target, from, to, style: pick([{ bold: true }, { color: 'accent1', size: 20 }, { font: 'Arial', highlight: 'FFFF00' }]) };
        if (kind === 'paragraph') op = { kind, ...target, style: pick([{ align: 'center' }, { bullet: { char: '•' } }, { level: 1 }]) };
      } else if (kind === 'notes') op.text = pick(['', 'a\nb', 'note']);
      else if (kind === 'slideAdd') op = { kind, after: slide };
      else if (kind === 'slideDuplicate' || kind === 'slideDelete') op = { kind, slides: [slide] };
      else if (kind === 'slideMove') op = { kind, slides: [slide], before: pick([...slides, null]) };
      else if (kind === 'geometry') op.items = [{ shape: pick(top) ?? '', x: random(500), y: random(300), w: 50 + random(200), h: 50 + random(100) }];
      else if (kind === 'shapeOrder') Object.assign(op, { shapes: [pick(top) ?? ''], to: pick(['front', 'back', 'forward', 'backward']) });
      else if (kind === 'shapeInsert') Object.assign(op, { type: pick(['text', 'ellipse', 'arrow']), x: 1, y: 2, w: 30, h: 40, text: 'n' });
      else if (kind === 'pictureInsert') Object.assign(op, { data: PNG, x: 1, y: 2, w: 30, h: 40 });
      else if (kind === 'replaceAll') op = { kind, query: { text: pick(['e', 'the']) }, text: pick(['E', '']) };
      else if (kind === 'tableInsert') Object.assign(op, { shape: shapes.find((s) => s.kind === 'table')?.id ?? '', what: pick(['row', 'column']), at: 1 });
      else Object.assign(op, { shapes: [pick(top) ?? ''], ...(kind === 'shapeDuplicate' ? { dx: 5, dy: 5 } : {}), ...(kind === 'shapeStyle' ? { line: 'FF0000' } : {}) });
      try {
        await d.op(op);
      } catch (err) {
        if (err.name !== 'EngineRefusal') throw err;
      }
      if (i % 15 === 0) await d.build();
    }
    assert.ok(d.steps.length > 20);
    const built = await d.roundTrip();
    assertOthersIdentical(bytes, built);
    const doc = await renderPptx(built.bytes);
    assert.deepEqual(doc.meta.slides.map((s) => s.part), d.engine.model().slides.map((s) => s.id));
  }
});
