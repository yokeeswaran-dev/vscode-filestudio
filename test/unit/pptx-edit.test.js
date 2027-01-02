// Edit engine of .pptx files (openPptxEngine in src/renderers/pptx.ts).
// Run with `npm test` (it bundles the renderers into test/.out/ first).
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');

const { openPptxEngine, renderPptx } = require('../.out/pptx.js');
const { parseZip } = require('../.out/sheet.js');
const { chartDeck, chartBook } = require('../pptx-chart-fixture');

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

test('sections: add, rename, move, remove, delete with slides; slides move into a section; undo gives the old file back', async () => {
  const d = await deck();
  const [s1, s2, s3, s4] = d.slides;
  const n = d.slides.length;
  const list = () => d.engine.model().sections.map((s) => [s.name, s.start]);
  const id = (name) => d.engine.model().sections.find((s) => s.name === name).id;
  const order = () => d.engine.model().slides.map((s) => s.id);
  const inFile = async () => {
    const xml = await d.part('ppt/presentation.xml');
    return [...xml.matchAll(/<p14:section [^>]*name="([^"]*)"[\s\S]*?<\/p14:section>/g)].map((m) => [m[1], (m[0].match(/<p14:sldId /g) ?? []).length]);
  };
  assert.deepEqual(list(), []);
  const change = await d.op({ kind: 'sectionAdd', from: s3, name: ' Results & <more> ' });
  assert.deepEqual(change.sections.map((s) => [s.name, s.start]), [['Default Section', 0], ['Results & <more>', 2]]);
  assert.deepEqual(await inFile(), [['Default Section', 2], ['Results &amp; &lt;more&gt;', n - 2]]);
  assert.match(await d.part('ppt/presentation.xml'), /<p:ext uri="\{521415D9-36F7-43E2-AB2F-B90AF26B5E84\}"><p14:sectionLst xmlns:p14="http:\/\/schemas\.microsoft\.com\/office\/powerpoint\/2010\/main">/);
  await d.op({ kind: 'sectionRename', section: id('Results & <more>'), name: 'Results' });
  await d.op({ kind: 'sectionAdd', from: s4, name: 'End' });
  assert.deepEqual(list(), [['Default Section', 0], ['Results', 2], ['End', 3]]);
  // At a border the section says where the slide belongs: the order of the slides does not change.
  await d.op({ kind: 'slideMove', slides: [s3], before: s4, section: id('End') });
  assert.deepEqual([order(), list()], [d.slides, [['Default Section', 0], ['Results', 2], ['End', 2]]]);
  assert.equal(await d.op({ kind: 'slideMove', slides: [s3], before: s4, section: id('End') }), null);
  await d.op({ kind: 'slideMove', slides: [s1], before: s3, section: id('Results') });
  assert.deepEqual([order().slice(0, 3), list()], [[s2, s1, s3], [['Default Section', 0], ['Results', 1], ['End', 2]]]);
  await d.op({ kind: 'sectionMove', section: id('Results'), before: null });
  assert.deepEqual([order()[0], order().at(-1), list()], [s2, s1, [['Default Section', 0], ['End', 1], ['Results', n - 1]]]);
  await d.op({ kind: 'sectionMove', section: id('Results'), before: id('Default Section') });
  assert.deepEqual([order().slice(0, 2), list().map((x) => x[0])], [[s1, s2], ['Results', 'Default Section', 'End']]);
  assert.equal(await d.op({ kind: 'sectionMove', section: id('Results'), before: id('Default Section') }), null);
  // The first section goes: its slides belong to the next one.
  await d.op({ kind: 'sectionDelete', section: id('Results'), slides: false });
  assert.deepEqual(list(), [['Default Section', 0], ['End', 2]]);
  assert.deepEqual(await inFile(), [['Default Section', 2], ['End', n - 2]]);
  await d.op({ kind: 'sectionDelete', section: id('Default Section'), slides: true });
  assert.deepEqual([order(), list()], [d.slides.slice(2), [['End', 0]]]);
  assert.deepEqual((await renderPptx((await d.build()).bytes)).meta.sections.map((s) => [s.name, s.start]), [['End', 0]]);
  await assert.rejects(d.op({ kind: 'sectionDelete', section: id('End'), slides: true }), /at least one slide/);
  await d.op({ kind: 'sectionDelete', section: id('End'), slides: false });
  assert.deepEqual(list(), []);
  assert.equal((await d.part('ppt/presentation.xml')).includes('521415D9'), false);
  assert.equal((await renderPptx((await d.build()).bytes)).meta.sections, undefined);
  await d.roundTrip();
  await d.op({ kind: 'sectionAdd', from: s3, name: 'All' });
  assert.deepEqual(await inFile(), [['All', n - 2]]);
  await d.op({ kind: 'sectionAdd', from: s4, name: 'Two' });
  await d.op({ kind: 'sectionDelete', section: null, slides: false });
  assert.deepEqual(list(), []);
  for (const op of [
    { kind: 'sectionAdd', from: s3, name: ' ' },
    { kind: 'sectionAdd', from: s3, name: 'a\nb' },
    { kind: 'sectionAdd', from: 'ppt/slides/nothing.xml', name: 'a' },
    { kind: 'sectionRename', section: '#0', name: 'a' },
    { kind: 'sectionDelete', section: null, slides: true },
    { kind: 'slideMove', slides: [s3], before: null, section: 'x' },
  ]) await assert.rejects(async () => d.op(op), { name: 'EngineRefusal' }, JSON.stringify(op));
});

test('sections of other programs: other prefix, no id, damaged lists are kept and refused', async () => {
  const ids = [];
  const make = (inner) => patched((_zip, change) =>
    change('ppt/presentation.xml', (xml) => {
      ids.splice(0, 9, ...[...xml.matchAll(/<p:sldId [^>]*?\bid="(\d+)"/g)].map((m) => m[1]));
      return xml.replace(/<p:extLst>[\s\S]*<\/p:extLst>/, '').replace('</p:presentation>', `<p:extLst><p:ext uri="{OTHER}"/><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><x:sectionLst xmlns:x="http://schemas.microsoft.com/office/powerpoint/2010/main">${inner()}</x:sectionLst></p:ext></p:extLst></p:presentation>`);
    }));
  const slides = (from, to) => `<x:sldIdLst>${ids.slice(from, to).map((id) => `<x:sldId id="${id}"/>`).join('')}</x:sldIdLst>`;
  const d = await deck(await make(() => `<x:section name="A">${slides(0, 1)}<x:extLst><x:ext uri="{K}"/></x:extLst></x:section><x:section name="B">${slides(1, 9)}</x:section>`));
  assert.deepEqual(d.engine.model().sections, [{ id: '#0', name: 'A', start: 0 }, { id: '#1', name: 'B', start: 1 }]);
  await d.op({ kind: 'sectionRename', section: '#0', name: 'First' });
  await d.op({ kind: 'sectionAdd', from: d.slides[2], name: 'C' });
  await d.op({ kind: 'sectionMove', section: '#0', before: null });
  const xml = await d.part('ppt/presentation.xml');
  assert.match(xml, /<x:section name="First"><x:sldIdLst>.*?<\/x:sldIdLst><x:extLst><x:ext uri="\{K\}"\/>/);
  assert.match(xml, /<x:section name="C" id="\{[0-9A-F-]{36}\}">/);
  await d.op({ kind: 'sectionDelete', section: null, slides: false });
  assert.match(await d.part('ppt/presentation.xml'), /<p:extLst><p:ext uri="\{OTHER\}"\/><\/p:extLst>/);
  await d.roundTrip();
  const bad = await deck(await make(() => `<x:section name="A"/><x:section name="B">${slides(0, 9)}</x:section>`));
  assert.equal(bad.engine.model().sections.length, 2);
  await assert.rejects(bad.op({ kind: 'sectionMove', section: '#0', before: null }), /damaged/);
  await assert.rejects(bad.op({ kind: 'sectionAdd', from: bad.slides[1], name: 'C' }), /damaged/);
});

/** sample.pptx with its own list of sections. `make(ids)`: the content of p:extLst. */
const withSections = (make) => patched((_zip, change) =>
  change('ppt/presentation.xml', (xml) => {
    const ids = [...xml.matchAll(/<p:sldId [^>]*?\bid="(\d+)"/g)].map((m) => m[1]);
    return xml.replace(/<p:extLst>[\s\S]*<\/p:extLst>/, '').replace('</p:presentation>', `<p:extLst>${make(ids)}</p:extLst></p:presentation>`);
  }));
const sectionExt = (inner) => `<p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">${inner}</p14:sectionLst></p:ext>`;
const sectionXml = (name, ids, id = `{${name}}`) => `<p14:section name="${name}"${id ? ` id="${id}"` : ''}><p14:sldIdLst>${ids.map((x) => `<p14:sldId id="${x}"/>`).join('')}</p14:sldIdLst></p14:section>`;
const sectionView = (d) => [d.engine.model().slides.map((s) => d.slides.indexOf(s.id) + 1).join(''), d.engine.model().sections.map((s) => `${s.name}${s.start}`).join(' ')];

test('sections: slides in no section, in two sections or in another order are changed as the strip shows them', async () => {
  // Another program added the slides 4-8 and did not write them into the sections.
  const loose = () => withSections((ids) => sectionExt(sectionXml('A', ids.slice(0, 2)) + sectionXml('B', ids.slice(2, 3))));
  let d = await deck(await loose());
  assert.deepEqual(sectionView(d), ['12345678', 'A0 B2']);
  await d.op({ kind: 'sectionMove', section: '{B}', before: '{A}' });
  assert.deepEqual(sectionView(d), ['34567812', 'B0 A6']);
  await d.roundTrip();
  d = await deck(await loose());
  await d.op({ kind: 'sectionDelete', section: '{B}', slides: true });
  assert.deepEqual(sectionView(d), ['12', 'A0']);
  await d.roundTrip();
  d = await deck(await loose());
  await d.op({ kind: 'sectionAdd', from: d.slides[4], name: 'N' });
  assert.deepEqual(sectionView(d), ['12345678', 'A0 B2 N4']);
  await d.roundTrip();
  // Slide 2 is in both: it is shown in A and stays when B is deleted.
  d = await deck(await withSections((ids) => sectionExt(sectionXml('A', ids.slice(0, 2)) + sectionXml('B', ids.slice(1)))));
  assert.deepEqual(sectionView(d), ['12345678', 'A0 B2']);
  await d.op({ kind: 'sectionDelete', section: '{B}', slides: true });
  assert.deepEqual(sectionView(d), ['12', 'A0']);
  await d.roundTrip();
  d = await deck(await withSections((ids) => sectionExt(sectionXml('A', [ids[2], ids[0], ids[1], ...ids.slice(3)]))));
  await d.op({ kind: 'sectionAdd', from: d.slides[1], name: 'N' });
  assert.deepEqual(sectionView(d), ['12345678', 'A0 N1']);
  // The first section begins behind slide 1.
  d = await deck(await withSections((ids) => sectionExt(sectionXml('B', ids.slice(2)))));
  await d.op({ kind: 'sectionAdd', from: d.slides[0], name: 'N' });
  assert.deepEqual(sectionView(d), ['12345678', 'N0 B2']);
});

test('sections: an id like the number of another section, and a list FileStudio cannot read', async () => {
  let d = await deck(await withSections((ids) => sectionExt(sectionXml('A', ids.slice(0, 2), '#1') + sectionXml('B', ids.slice(2), ''))));
  const ids = d.engine.model().sections.map((s) => s.id);
  assert.equal(new Set(ids).size, 2, String(ids));
  await d.op({ kind: 'sectionRename', section: ids[1], name: 'X' });
  assert.deepEqual(sectionView(d), ['12345678', 'A0 X2']);
  // One place for sections in the file, never a second one beside it.
  d = await deck(await withSections(() => '<p:ext uri="{521415d9-36F7-43E2-AB2F-B90AF26B5E84}"/>'));
  await d.op({ kind: 'sectionAdd', from: d.slides[1], name: 'N' });
  assert.equal((await d.part('ppt/presentation.xml')).match(/521415D9/gi).length, 1);
  d = await deck(await withSections((all) => sectionExt(sectionXml('A', all)).replace('xmlns:p14', 'xmlns').replace(/p14:/g, '')));
  await assert.rejects(d.op({ kind: 'sectionAdd', from: d.slides[1], name: 'N' }), refused(/sections of this presentation are damaged/));
  await assert.rejects(async () => d.op({ kind: 'sectionAdd', from: d.slides[1], name: 'x'.repeat(256) }), refused(/255 characters at most/, 'invalid'));
});

test('sections: a small file with a huge number of sections opens in a short time', async () => {
  const bytes = await withSections(() => sectionExt(Array.from({ length: 60_000 }, (_, i) => `<p14:section name="s" id="{${i}}"><p14:sldIdLst/></p14:section>`).join('')));
  const start = Date.now();
  assert.equal((await renderPptx(bytes)).meta.sections.length, 60_000);
  assert.ok(Date.now() - start < 8000, `${Date.now() - start} ms`);
});

test('text typed before the page knew the text: behind it, or in its place', async () => {
  const d = await deck();
  const at = { slide: d.slides[0], shape: '2' };
  const before = await d.plain(at.slide, at.shape);
  await d.op({ kind: 'text', ...at, at: 'end', text: ' more\nline' });
  assert.equal(await d.plain(at.slide, at.shape), `${before} more\nline`);
  await d.op({ kind: 'text', ...at, at: 'all', text: 'New' });
  assert.equal(await d.plain(at.slide, at.shape), 'New');
  assert.deepEqual([d.engine.rebases(d.engine.parse({ kind: 'text', ...at, at: 'end', text: 'a' })), d.engine.rebases(d.engine.parse({ kind: 'text', ...at, cell: [0, 0], at: 'end', text: 'a' }))], [true, false]);
  assert.equal(d.engine.rebases(d.engine.parse({ kind: 'text', ...at, from: [0, 0], to: [0, 0], text: 'a' })), false, 'a place without the text it is for');
  await assert.rejects(async () => d.op({ kind: 'text', ...at, at: 'start', text: 'a' }), { name: 'EngineRefusal' });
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

test('groups: the group moves with its children, a child alone cannot be deleted but its text can be edited', async () => {
  const d = await deck();
  for (const slide of d.slides) {
    const shapes = await d.shapes(slide);
    const child = shapes.find((s) => s.parent && s.text);
    if (!child) continue;
    const group = shapes.find((s) => s.id === child.parent);
    await assert.rejects(d.op({ kind: 'geometry', slide, items: [{ shape: child.id, x: 1 }, { shape: group.id, x: 1 }] }), refused(/items/, 'invalid'));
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

const TABLE = (rows, columns, cell) => {
  const text = (r, c) => {
    const [attrs, t, props = '<a:tcPr/>'] = cell(r, c);
    return `<a:tc${attrs}><a:txBody><a:bodyPr/><a:lstStyle/>${t.split('\n').map((x) => (x ? `<a:p><a:r><a:rPr b="1"/><a:t>${x}</a:t></a:r></a:p>` : '<a:p/>')).join('')}</a:txBody>${props}</a:tc>`;
  };
  const list = (n, f) => Array.from({ length: n }, (_v, i) => f(i)).join('');
  return `<a:tbl><a:tblPr/><a:tblGrid>${list(columns, (c) => `<a:gridCol w="${(c + 1) * 100001}"><a:extLst><a:ext uri="{9D8B030D-6E8A-4147-A177-3AD203B41FA5}"><a16:colId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" val="${c + 7}"/></a:ext></a:extLst></a:gridCol>`)}</a:tblGrid>${list(rows, (r) => `<a:tr h="100001">${list(columns, (c) => text(r, c))}</a:tr>`)}</a:tbl>`;
};
/** slide 5 with another table; `grid()`: the span attributes of every cell ('2x1' = rows x columns, 'h' / 'v' = covered). */
async function tableDeck(tbl) {
  const d = await deck(await patched((_zip, change) => change('ppt/slides/slide5.xml', (xml) => xml.replace(/<a:tbl>[\s\S]*?<\/a:tbl>/, tbl))));
  const slide = d.slides[4];
  const shape = (await d.shapes(slide)).find((s) => s.kind === 'table').id;
  const grid = async () =>
    [...(await d.part(slide)).matchAll(/<a:tr [^>]*>[\s\S]*?<\/a:tr>/g)].map((row) =>
      [...row[0].matchAll(/<a:tc( [^>]*)?>/g)].map(([, a = '']) => {
        const n = (name) => /="(\d+)"/.exec(new RegExp(`${name}="\\d+"`).exec(a)?.[0] ?? '')?.[1] ?? '1';
        return `${/hMerge="1"/.test(a) ? 'h' : ''}${/vMerge="1"/.test(a) ? 'v' : ''}${n('rowSpan')}x${n('gridSpan')}`;
      }).join(' '),
    );
  return Object.assign(d, { target: { slide, shape }, cell: (r, c) => d.plain(slide, shape, [r, c]), grid });
}

test('merge cells: no text is lost, a merged cell that is touched goes in as a whole; split gives the cells back', async () => {
  const d = await tableDeck(TABLE(3, 4, (r, c) => ['', r === 1 && c === 1 ? '' : `${r}${c}${r === 0 && c === 0 ? '\nmore' : ''}`]));
  const { target } = d;
  await d.op({ kind: 'tableMerge', ...target, range: [0, 0, 1, 1] });
  assert.deepEqual(await d.grid(), ['2x2 h2x1 1x1 1x1', 'v1x2 hv1x1 1x1 1x1', '1x1 1x1 1x1 1x1']);
  assert.equal(await d.cell(0, 0), '00\nmore\n01\n10');
  assert.ok((await d.text(target.slide, target.shape, [0, 0])).every((p) => p.runs[0].bold), 'every piece keeps its format');
  // Touches the merged cell: 3 rows x 3 columns.
  await d.op({ kind: 'tableMerge', ...target, range: [1, 1, 2, 2] });
  assert.deepEqual(await d.grid(), ['3x3 h3x1 h3x1 1x1', 'v1x3 hv1x1 hv1x1 1x1', 'v1x3 hv1x1 hv1x1 1x1']);
  assert.equal(await d.cell(0, 0), '00\nmore\n01\n10\n02\n12\n20\n21\n22');
  assert.equal(await d.op({ kind: 'tableMerge', ...target, range: [0, 0, 1, 1] }), null, 'one cell already');
  await assert.rejects(d.op({ kind: 'tableMerge', ...target, range: [0, 3, 0, 3] }), refused(/two or more/));
  await assert.rejects(d.op({ kind: 'tableMerge', ...target, range: [0, 3, 9, 3] }), refused(/does not exist/));
  await assert.rejects(d.op({ kind: 'tableMerge', ...target, range: [1, 1, 0, 1] }), refused(/range/, 'invalid'));
  await assert.rejects(d.op({ kind: 'tableSplit', ...target, cell: [1, 1], into: 'rows' }), refused(/covered/));
  const drawn = (await d.engine.read({ kind: 'slide', slide: target.slide })).slide.elements.find((el) => el.id === target.shape);
  assert.deepEqual([drawn.data[0][0].rowSpan, drawn.data[0][0].colSpan], [3, 3]);
  await d.op({ kind: 'tableSplit', ...target, cell: [0, 0], into: 'rows' });
  assert.deepEqual(await d.grid(), Array(3).fill('1x1 1x1 1x1 1x1'));
  assert.equal(await d.cell(0, 0), '00\nmore\n01\n10\n02\n12\n20\n21\n22');
  assert.equal(await d.cell(2, 2), '');
  await d.roundTrip();
});

test('text under a merged cell of the file stays where it is, and the outer lines of the last cells go on', async () => {
  const line = (side, color) => `<a:${side} w="12700"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:${side}>`;
  const cells = [[' gridSpan="2"', 'a'], [' hMerge="1"', 'hidden'], ['', 'c', `<a:tcPr>${line('lnL', '00AA00')}${line('lnR', 'FF0000')}</a:tcPr>`]];
  const d = await tableDeck(TABLE(2, 3, (r, c) => (r ? ['', 'x', `<a:tcPr anchor="b">${line('lnB', '0000FF')}<a:noFill/></a:tcPr>`] : cells[c])));
  await d.op({ kind: 'tableMerge', ...d.target, range: [0, 0, 0, 2] });
  assert.equal(await d.cell(0, 0), 'a\nc');
  let xml = await d.part(d.target.slide);
  assert.ok(xml.includes('<a:t>hidden</a:t>'));
  assert.ok(new RegExp(`<a:tc gridSpan="3">.*?<a:tcPr>${line('lnR', 'FF0000')}</a:tcPr></a:tc>`).test(xml), xml.slice(xml.indexOf('<a:tr'), xml.indexOf('<a:tr') + 900));
  await d.op({ kind: 'cellStyle', ...d.target, range: [0, 0, 0, 0], fill: 'accent2', anchor: 'middle' });
  xml = await d.part(d.target.slide);
  assert.equal((xml.match(/<a:tcPr anchor="ctr">/g) ?? []).length, 3, 'all cells under the merged one');
  await d.op({ kind: 'cellStyle', ...d.target, range: [1, 1, 1, 2], fill: 'FFEE00' });
  xml = await d.part(d.target.slide);
  assert.equal(xml.split(`<a:tcPr anchor="b">${line('lnB', '0000FF')}<a:solidFill><a:srgbClr val="FFEE00"/></a:solidFill></a:tcPr>`).length, 3);
  await d.op({ kind: 'cellStyle', ...d.target, range: [1, 1, 1, 1], fill: null });
  const { data } = (await d.engine.read({ kind: 'slide', slide: d.target.slide })).slide.elements.find((el) => el.id === d.target.shape);
  assert.match(data[1][2].fillColor, /^#ffee00/i);
  assert.doesNotMatch(data[1][1].fillColor ?? '', /^#ffee00/i);
  assert.equal(data[0][0].vAlign, 'mid');
  await d.roundTrip();
});

test('insert a table (S8): drawn with its style, can be typed into, the style part is made once', async () => {
  const noStyles = await patched(async (zip, change) => {
    zip.remove('ppt/tableStyles.xml');
    await change('[Content_Types].xml', (x) => x.replace(/<Override PartName="\/ppt\/tableStyles\.xml"[^>]*>/, ''));
    await change('ppt/_rels/presentation.xml.rels', (x) => x.replace(/<Relationship [^>]*tableStyles\.xml[^>]*>/, ''));
  });
  for (const bytes of [sample('sample.pptx'), noStyles]) {
    const d = await deck(bytes);
    const slide = d.slides[1];
    const change = await d.op({ kind: 'tableCreate', slide, rows: 4, columns: 3, x: 100, y: 90, w: 600, h: 120 });
    const [id] = change.select.shapes;
    const view = await d.engine.read({ kind: 'slide', slide });
    const info = view.shapes.find((s) => s.id === id);
    assert.deepEqual([info.kind, info.rows, info.columns, info.x, info.y, info.w, info.h], ['table', 4, 3, 100, 90, 600, 120]);
    const drawn = view.slide.elements.find((el) => el.id === id);
    assert.equal(drawn.data.length, 4);
    assert.ok(drawn.data[0][0].fillColor && drawn.data[1][0].fillColor && drawn.data[0][0].fillColor !== drawn.data[1][0].fillColor, 'head row and bands have their colours');
    await d.op({ kind: 'text', slide, shape: id, cell: [0, 1], from: [0, 0], to: [0, 0], text: 'Head' });
    assert.equal(await d.plain(slide, id, [0, 1]), 'Head');
    await d.op({ kind: 'tableInsert', slide, shape: id, what: 'row', at: 4 });
    await d.op({ kind: 'tableCreate', slide: d.slides[2], rows: 1, columns: 1, x: 0, y: 0, w: 50, h: 20 });
    const styles = await d.part('ppt/tableStyles.xml');
    assert.equal(styles.match(/<a:tblStyle /g).length, 1);
    assertOthersIdentical(bytes, await d.roundTrip());
  }
  const d = await deck();
  for (const [rows, columns] of [[0, 1], [76, 1], [1, 2.5], ['3', 3]]) await assert.rejects(d.op({ kind: 'tableCreate', slide: d.slides[0], rows, columns, x: 0, y: 0, w: 10, h: 10 }), refused(/could not read/, 'invalid'));
});

test('links on text (S9): web, mail, slide and jump; the whole link at the caret; undo; nothing is left over', async () => {
  const bytes = sample('sample.pptx');
  const d = await deck(bytes);
  const slide = d.slides[0];
  const shape = '2';
  const was = await d.plain(slide, shape);
  const link = (from, to) => d.engine.read({ kind: 'link', slide, shape, from: [0, from], to: [0, to] });
  assert.equal((await link(2, 2)).link, null);
  const rels = async () => (await d.part('ppt/slides/_rels/slide1.xml.rels')).match(/<Relationship /g).length;
  const before = await rels();
  await d.op({ kind: 'link', slide, shape, was, from: [0, 2], to: [0, 6], link: { url: 'https://example.com/a b?x="1"&y=ü%' } });
  const url = 'https://example.com/a%20b?x=%221%22&y=%C3%BC%25';
  for (const at of [2, 4, 6]) assert.deepEqual(await link(at, at), { link: { url }, from: [0, 2], to: [0, 6] });
  assert.deepEqual(await link(0, 3), { link: { url }, from: [0, 0], to: [0, 3] });
  assert.equal(await d.plain(slide, shape), was);
  const drawn = (await d.engine.read({ kind: 'slide', slide })).slide.elements.find((el) => el.id === shape);
  assert.ok(drawn.content.includes('href="https://example.com/a%20b'), drawn.content);
  // Another target for the same words: the old address is not left in the file.
  await d.op({ kind: 'link', slide, shape, was, from: [0, 2], to: [0, 6], link: { slide: d.slides[3] } });
  assert.deepEqual((await link(3, 3)).link, { slide: d.slides[3] });
  assert.equal(await rels(), before + 1);
  assert.match(await d.part('ppt/slides/slide1.xml'), /<a:hlinkClick r:id="rId\d+" action="ppaction:\/\/hlinksldjump"\/>/);
  await d.op({ kind: 'link', slide, shape, was, from: [0, 2], to: [0, 6], link: { jump: 'last' } });
  assert.deepEqual((await link(3, 3)).link, { jump: 'last' });
  assert.equal(await rels(), before);
  // Words that are not there yet; a mail address.
  await d.op({ kind: 'link', slide, shape, was, from: [0, was.length], to: [0, was.length], text: 'Mail & me', link: { url: 'mailto:a@example.com' } });
  assert.equal(await d.plain(slide, shape), `${was}Mail & me`);
  assert.deepEqual((await link(was.length + 4, was.length + 4)).link, { url: 'mailto:a@example.com' });
  await d.op({ kind: 'link', slide, shape, from: [0, 0], to: [0, was.length + 9], link: null });
  assert.doesNotMatch(await d.part('ppt/slides/slide1.xml'), /hlinkClick/);
  assert.equal(await rels(), before);
  assertOthersIdentical(bytes, await d.roundTrip());
});

test('links on objects (S9), and addresses that are refused', async () => {
  const bytes = sample('sample.pptx');
  const d = await deck(bytes);
  const slide = d.slides[2];
  const [shape] = (await d.shapes(slide)).filter((s) => s.canLink && !s.link);
  const link = async () => (await d.shapes(slide)).find((s) => s.id === shape.id).link;
  const drawn = async () => (await d.engine.read({ kind: 'slide', slide })).slide.elements.find((el) => el.id === shape.id).link;
  for (const [to, shown] of [[{ url: 'https://example.com/' }, /^https:/], [{ url: 'mailto:a@example.com' }, /^mailto:/], [{ slide: d.slides[0] }, /slide1\.xml$/], [{ jump: 'next' }, /jump=nextslide/]]) {
    await d.op({ kind: 'link', slide, shape: shape.id, link: to });
    assert.deepEqual(await link(), to);
    assert.match(await drawn(), shown);
  }
  // The slide it leads to is deleted: no dead link is left.
  await d.op({ kind: 'link', slide, shape: shape.id, link: { slide: d.slides[5] } });
  await d.op({ kind: 'slideDelete', slides: [d.slides[5]] });
  assert.deepEqual(await link(), { other: 'ppaction://noaction' });
  await d.op({ kind: 'link', slide, shape: shape.id, link: null });
  assert.equal(await link(), undefined);
  assertOthersIdentical(bytes, await d.roundTrip());
  const bad = (link, re = /not a web or e-mail address/) => assert.rejects(d.op({ kind: 'link', slide, shape: shape.id, link }), refused(re, 'invalid'));
  for (const url of ['javascript:alert(1)', 'file:///c:/a.exe', 'command:x', 'example.com', 'https://', 'mailto:', `https://a.b/${'x'.repeat(1990)}`]) await bad({ url }, /address|could not read/);
  await bad({ jump: 'macro' }, /could not read/);
  await assert.rejects(d.op({ kind: 'link', slide, shape: shape.id, link: { slide: 'ppt/slides/slide99.xml' } }), refused(/not in the presentation/));
  const table = byName(await d.shapes(d.slides[4]), /Table/);
  await assert.rejects(d.op({ kind: 'link', slide: d.slides[4], shape: table.id, link: { jump: 'next' } }), refused(/cannot have a link/));
});

test('look of objects (S10): dashes, arrow heads, transparency and shadow are written, drawn and undone', async () => {
  const bytes = sample('sample.pptx');
  const d = await deck(bytes);
  const slide = d.slides[2];
  const add = async (type) => (await d.op({ kind: 'shapeInsert', slide, type, x: 50, y: 50, w: 120, h: 60 })).select.shapes[0];
  const style = (shape, more) => d.op({ kind: 'shapeStyle', slide, shapes: [shape], ...more });
  const drawn = async (id) => (await d.engine.read({ kind: 'slide', slide })).slide.elements.find((el) => el.id === id);
  const info = async (id) => (await d.shapes(slide)).find((s) => s.id === id);
  const rect = await add('rect');
  // The colour of the theme style becomes the object's own, so that it can be transparent.
  await style(rect, { transparency: 40, lineTransparency: 25, dash: 'dash', shadow: 'bottomRight' });
  let el = await drawn(rect);
  assert.match(el.fill.value, /^#[0-9a-f]{6}99$/i);
  assert.match(el.borderColor, /^#[0-9a-f]{6}bf$/i);
  assert.equal(el.borderStrokeDasharray, '5');
  assert.ok(el.shadow.blur === 4 && el.shadow.h > 2);
  assert.deepEqual((({ fill, transparency, lineTransparency, dash, shadow, ends }) => ({ fill, transparency, lineTransparency, dash, shadow, ends }))(await info(rect)), { fill: 'accent1', transparency: 40, lineTransparency: 25, dash: 'dash', shadow: 'bottomRight', ends: undefined });
  // Another colour keeps the transparency.
  await style(rect, { fill: 'FF0000' });
  assert.equal((await drawn(rect)).fill.value.toLowerCase(), '#ff000099');
  await style(rect, { transparency: 0, shadow: 'none', dash: 'solid' });
  el = await drawn(rect);
  assert.equal(el.fill.value.toLowerCase(), '#ff0000');
  assert.equal(el.shadow, undefined);
  await assert.rejects(style(rect, { tailEnd: 'arrow' }), refused(/Only a line/));
  await style(rect, { fill: 'none' });
  await assert.rejects(style(rect, { transparency: 50 }), refused(/no fill/));
  const line = await add('line');
  await style(line, { startEnd: 'oval', tailEnd: 'stealth' });
  assert.deepEqual((await info(line)).ends, ['oval', 'stealth']);
  el = await drawn(line);
  assert.deepEqual([el.headEnd.type, el.tailEnd.type], ['oval', 'stealth']);
  await assert.rejects(style(line, { transparency: 50 }), refused(/no fill/));
  for (const bad of [{ dash: 'x' }, { transparency: 101 }, { shadow: 'big' }, { startEnd: 3 }]) await assert.rejects(style(line, bad), refused(/could not read/, 'invalid'));
  // A picture is transparent too, with a shadow.
  const pictures = d.slides[3];
  const picture = (await d.shapes(pictures)).find((s) => s.kind === 'picture' && s.style);
  await d.op({ kind: 'shapeStyle', slide: pictures, shapes: [picture.id], transparency: 60, shadow: 'bottom' });
  el = (await d.engine.read({ kind: 'slide', slide: pictures })).slide.elements.find((x) => x.id === picture.id);
  assert.equal(el.opacity, 0.4);
  assert.ok(Math.abs(el.shadow.v - 3) < 0.01 && el.shadow.color === '#00000066');
  assertOthersIdentical(bytes, await d.roundTrip());
});

test('more shapes (S10): each one is drawn with its own form', async () => {
  const d = await deck();
  const slide = d.slides[2];
  const types = ['triangle', 'rtTriangle', 'diamond', 'parallelogram', 'trapezoid', 'pentagon', 'hexagon', 'octagon', 'plus', 'heart', 'cloud', 'star5', 'rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'chevron', 'homePlate', 'wedgeRectCallout', 'wedgeRoundRectCallout', 'wedgeEllipseCallout'];
  const lines = { doubleArrow: 'straightConnector1', elbow: 'bentConnector3', curve: 'curvedConnector3' };
  const ids = {};
  for (const type of [...types, ...Object.keys(lines)]) ids[type] = (await d.op({ kind: 'shapeInsert', slide, type, x: 50, y: 50, w: 120, h: 60 })).select.shapes[0];
  const { elements } = (await d.engine.read({ kind: 'slide', slide })).slide;
  const forms = new Set();
  for (const [type, id] of Object.entries(ids)) {
    const el = elements.find((x) => x.id === id);
    assert.equal(el.shapType, lines[type] ?? type);
    forms.add(el.path);
  }
  assert.ok(forms.size >= types.length, 'no form is the fallback of another');
  const arrow = elements.find((x) => x.id === ids.doubleArrow);
  assert.deepEqual([arrow.headEnd.type, arrow.tailEnd.type], ['triangle', 'triangle']);
  await assert.rejects(d.op({ kind: 'shapeInsert', slide, type: 'constructor', x: 0, y: 0, w: 1, h: 1 }), refused(/could not read/, 'invalid'));
  await d.roundTrip();
});

test('slides of another presentation (S11): with their look, or with the look of this one', async () => {
  const bytes = sample('sample.pptx');
  // The other file: another accent colour, a layout this one does not have, a link from slide 1 to slide 2.
  const other = await patched(async (zip, change) => {
    const themes = Object.keys(zip.files).filter((n) => /^ppt\/theme\/theme\d+\.xml$/.test(n));
    for (const theme of themes) await change(theme, (x) => x.replace(/<a:accent1>[\s\S]*?<\/a:accent1>/, '<a:accent1><a:srgbClr val="123456"/></a:accent1>'));
  });
  const src = await deck(other);
  await src.op({ kind: 'link', slide: src.slides[0], shape: '2', from: [0, 0], to: [0, 3], link: { slide: src.slides[1] } });
  await src.op({ kind: 'link', slide: src.slides[2], shape: byName(await src.shapes(src.slides[2]), /Title/).id, from: [0, 0], to: [0, 3], link: { slide: src.slides[0] } });
  const theirs = (await src.build()).bytes;
  const plain = (elements) => JSON.stringify(elements, (key, value) => (['order', 'id', 'ref', 'link', 'content'].includes(key) ? undefined : value));
  for (const keepLook of [true, false]) {
    const d = await deck(bytes);
    const source = await d.engine.read({ kind: 'source', id: 's1', data: theirs });
    assert.equal(source.slides.length, 8);
    assert.deepEqual([source.width, source.height], [d.engine.model().width, d.engine.model().height]);
    const layouts = d.engine.model().layouts.length;
    const picks = source.slides.map((s) => s.id);
    const change = await d.op({ kind: 'slideImport', source: 's1', slides: [picks[5], picks[0], picks[2], picks[4]], after: d.slides[1], keepLook });
    const now = d.engine.model().slides;
    assert.equal(now.length, 12);
    assert.equal(change.select.slide, now[2].id);
    assert.deepEqual(now.slice(2, 6).map((s) => s.title), [0, 2, 4, 5].map((i) => source.slides[i].title), 'in the order of the other file');
    assert.equal(d.engine.model().layouts.length, keepLook ? 2 * layouts : layouts);
    assert.equal(change.layouts?.length, keepLook ? 2 * layouts : undefined);
    for (const [i, k] of [0, 2, 4, 5].entries()) {
      const mine = (await d.engine.read({ kind: 'slide', slide: now[2 + i].id })).slide;
      const that = await d.engine.read({ kind: 'sourceSlide', source: 's1', slide: picks[k] });
      if (keepLook) assert.equal(plain(mine.elements), plain(that.elements), `slide ${k + 1} looks the same`);
      assert.equal((await d.engine.read({ kind: 'notes', slide: now[2 + i].id })).text, (await src.engine.read({ kind: 'notes', slide: src.slides[k] })).text);
    }
    // A link to a slide that came along leads to its copy; the other one leads nowhere.
    const dead = await d.engine.read({ kind: 'link', slide: now[2].id, shape: '2', from: [0, 1], to: [0, 1] });
    assert.deepEqual(dead.link, { other: 'ppaction://noaction' });
    const title = byName(await d.shapes(now[3].id), /Title/).id;
    assert.deepEqual((await d.engine.read({ kind: 'link', slide: now[3].id, shape: title, from: [0, 1], to: [0, 1] })).link, { slide: now[2].id });
    // The second time the master is here already.
    await d.op({ kind: 'slideImport', source: 's1', slides: [picks[3]], after: null, keepLook });
    assert.equal(d.engine.model().layouts.length, keepLook ? 2 * layouts : layouts);
    const built = await d.roundTrip();
    assertOthersIdentical(bytes, built);
    const whole = await renderPptx(built.bytes);
    assert.equal(whole.meta.slideCount, 13);
    const xml = await d.part('ppt/presentation.xml');
    const zip = await JSZip.loadAsync(built.bytes);
    const ids = [xml, ...(await Promise.all(Object.keys(zip.files).filter((n) => /^ppt\/slideMasters\/[^/]+\.xml$/.test(n)).map((n) => zip.file(n).async('string'))))].flatMap((x) => [...x.matchAll(/<p:sld(?:Master|Layout)Id\s[^>]*?\bid="(\d+)"/g)].map((m) => m[1]));
    assert.equal(new Set(ids).size, ids.length, 'masters and layouts have numbers of their own');
  }
});

test('slides of another presentation (S11): the same design is not copied again; media, protected files, wrong names', async () => {
  const bytes = sample('sample.pptx');
  const d = await deck(bytes);
  const source = await d.engine.read({ kind: 'source', id: 's1', data: bytes });
  assert.equal(source.slides.some((s) => s.own), false);
  const layouts = d.engine.model().layouts.length;
  await d.op({ kind: 'slideImport', source: 's1', slides: source.slides.map((s) => s.id), after: d.slides[7], keepLook: true });
  assert.equal(d.engine.model().slides.length, 16);
  assert.equal(d.engine.model().layouts.length, layouts);
  assertOthersIdentical(bytes, await d.roundTrip());
  // A file that is only viewed can still give its slides; a deck without table styles gets the ones the tables use.
  const report = await d.engine.read({ kind: 'source', id: 's2', data: sample('Performance_Optimization_Report_v2.pptx') });
  await d.op({ kind: 'slideImport', source: 's2', slides: report.slides.slice(0, 3).map((s) => s.id), after: null, keepLook: false });
  assert.equal(d.engine.model().slides.length, 19);
  await d.roundTrip();
  const locked = await patched((_zip, change) => change('ppt/presentation.xml', (x) => x.replace('</p:presentation>', '<p:modifyVerifier/></p:presentation>')));
  assert.equal((await d.engine.read({ kind: 'source', id: 's3', data: locked })).slides.length, 8);
  await assert.rejects(d.op({ kind: 'slideImport', source: 's1', slides: ['ppt/slides/slide1.xml'], after: null, keepLook: true }), refused(/Choose it again/));
  await assert.rejects(d.op({ kind: 'slideImport', source: 's3', slides: ['ppt/theme/theme1.xml'], after: null, keepLook: true }), refused(/could not read/, 'invalid'));
  await assert.rejects(d.engine.read({ kind: 'source', id: 's4', data: new Uint8Array([1, 2, 3]) }), refused(/Slides of that file cannot be inserted/));
});

// ----- charts -----

/** sample.pptx, slide 6 with the workbooks of its charts. */
async function charts(o) {
  const bytes = await chartDeck(o);
  const d = await deck(bytes);
  const slide = d.slides[5];
  const [first, second] = (await d.shapes(slide)).filter((s) => s.kind === 'chart').map((s) => s.id);
  const view = (shape = first) => d.engine.read({ kind: 'chart', slide, shape });
  const change = (o, shape = first) => d.op({ kind: 'chartEdit', slide, shape, ...o });
  const drawn = async (shape = first) => (await d.engine.read({ kind: 'slide', slide })).slide.elements.find((e) => e.id === shape);
  return { d, bytes, slide, first, second, view, change, drawn };
}

test('numbers of a chart (S12): chart, workbook and table say the same after more and fewer rows and series', async () => {
  for (const table of [false, true]) {
    const { d, bytes, slide, first, view, change, drawn } = await charts({ table });
    const old = await view();
    assert.deepEqual(old, {
      title: 'Units sold per quarter',
      type: 'column',
      data: { categories: ['Q1', 'Q2', 'Q3', 'Q4'], series: [{ name: '2023', values: [120, 135, 128, 150] }, { name: '2024', values: [132, 148, 141, 167] }] },
    });
    assert.equal(await change({ data: old.data }), null, 'the same numbers are no change');
    const more = { categories: ['Q1', 'Q2 & <up>', 'Q3', 'Q4', 'Q5', 'Q6'], series: [{ name: '2023', values: [120, 1.5, null, 150, -7, 1e-7] }, { name: 'Plan "A"', values: [1, 2, 3, 4, 5, 6] }, { name: 'New', values: [6, 5, 4, 3, null, 1] }] };
    const step = await change({ data: more });
    assert.deepEqual(step.touched, [slide], 'the slide with the chart is drawn again');
    assert.deepEqual((await view()).data, more);
    let built = await d.roundTrip();
    assertOthersIdentical(bytes, built);
    assert.deepEqual([...built.parts.changed].sort(), ['ppt/charts/chart1.xml', 'ppt/embeddings/Microsoft_Excel_Sheet1.xlsx']);
    let book = await chartBook(built.bytes);
    assert.deepEqual(book.cells.map((r) => r.slice(1)), [['2023', 'Plan "A"', 'New'], [120, 1, 6], [1.5, 2, 5], [null, 3, 4], [150, 4, 3], [-7, 5], [1e-7, 6, 1]]);
    assert.deepEqual(book.cells.slice(1).map((r) => r[0]), more.categories);
    if (table) assert.equal(book.sheet.getTable('Table1').table.tableRef, 'A1:D7');
    const xml = await d.part('ppt/charts/chart1.xml');
    assert.deepEqual([...xml.matchAll(/<c:f>(.*?)<\/c:f>/g)].map((m) => m[1]).slice(-3), ['Sheet1!$D$1', 'Sheet1!$A$2:$A$7', 'Sheet1!$D$2:$D$7']);
    assert.deepEqual([...xml.matchAll(/<c:(idx|order) val="(\d)"/g)].map((m) => m[2]).join(''), '001122');
    assert.match(xml.slice(xml.lastIndexOf('<c:ser>')), /accent3/, 'a new series has its own colour');
    assert.ok(await drawn());
    // Fewer than at the start; the cells that are not used any more are empty.
    const less = { categories: ['Only'], series: [{ name: 'One', values: [9] }] };
    await change({ data: less });
    built = await d.roundTrip();
    book = await chartBook(built.bytes);
    assert.deepEqual(book.cells.map((r) => r.slice(1).filter((x) => x !== null)), [['One'], [9], [], [], [], [], []].slice(0, book.cells.length));
    if (table) assert.equal(book.sheet.getTable('Table1').table.tableRef, 'A1:B2');
    const again = await deck(built.bytes);
    assert.deepEqual((await again.engine.read({ kind: 'chart', slide, shape: first })).data, less, 'opened again');
  }
});

test('type and title of a chart (S12): every type is written, drawn and can be changed again', async () => {
  const { d, second, view, change, drawn } = await charts();
  const plots = { columnStacked: 'barChart', bar: 'barChart', barStacked: 'barChart', line: 'lineChart', area: 'areaChart', areaStacked: 'areaChart', pie: 'pieChart', doughnut: 'doughnutChart', column: 'barChart' };
  const { data } = await view();
  for (const shape of [undefined, second]) {
    for (const [type, plot] of Object.entries(plots)) {
      await change({ type }, shape);
      const now = await view(shape);
      assert.equal(now.type, type);
      if (!shape) assert.deepEqual(now.data, data);
      assert.equal(now.dataLocked, undefined);
      const xml = await d.part(`ppt/charts/chart${shape ? 2 : 1}.xml`);
      assert.deepEqual([...xml.matchAll(/<c:(\w+Chart)>/g)].map((m) => m[1]), [plot]);
      const round = type === 'pie' || type === 'doughnut';
      assert.deepEqual([...xml.matchAll(/<c:(catAx|valAx)>[\s\S]*?<c:axPos val="(\w)"/g)].map((m) => m[1] + m[2]), round ? [] : /^bar/.test(type) ? ['catAxl', 'valAxb'] : ['catAxb', 'valAxl']);
      assert.equal((await drawn(shape)).type, 'chart');
    }
  }
  for (const title of ['Sales & <profit>', null, 'Back again']) {
    await change({ title });
    assert.equal((await view()).title, title);
    const xml = await d.part('ppt/charts/chart1.xml');
    assert.equal((xml.match(/<c:title>/g) ?? []).length, title === null ? 0 : 1);
    assert.match(xml, new RegExp(`<c:autoTitleDeleted val="${title === null ? 1 : 0}"/>`));
  }
  await d.roundTrip();
});

test('a chart as PowerPoint writes it (S12): an automatic title keeps its look, ids of series and points stay', async () => {
  const uid = (n) => `<c:extLst><c:ext uri="{C3380CC4-5D6E-409C-BE32-E72D297353CC}" xmlns:c16="http://schemas.microsoft.com/office/drawing/2014/chart"><c16:uniqueId val="{0000000${n}-93AA-4F2B-9D3C-1B7C6E7A8F01}"/></c:ext></c:extLst>`;
  const look = '<c:txPr><a:bodyPr rot="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1862" b="1"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>';
  const { d, view, change } = await charts({
    table: true,
    zip: async (zip) => {
      let n = 0;
      const xml = await zip.file('ppt/charts/chart1.xml').async('string');
      zip.file('ppt/charts/chart1.xml', xml.replace(/<c:title>[\s\S]*?<\/c:title>/, `<c:title><c:overlay val="0"/>${look}</c:title>`).replace(/<\/c:ser>/g, () => `${uid(n++)}</c:ser>`));
    },
  });
  const { data } = await view();
  await change({ title: 'Own title', data: { ...data, series: [...data.series, { name: 'New', values: [1, 2, 3, 4] }] } });
  const xml = await d.part('ppt/charts/chart1.xml');
  const title = /<c:title>[\s\S]*?<\/c:title>/.exec(xml)[0];
  assert.match(title, /<c:rich><a:bodyPr rot="0" anchor="ctr"\/><a:lstStyle\/><a:p><a:pPr><a:defRPr sz="1862" b="1"\/><\/a:pPr><a:r>.*<a:t>Own title<\/a:t>/);
  assert.doesNotMatch(title, /c:txPr/);
  assert.deepEqual([...xml.matchAll(/uniqueId val="\{(\d+)-/g)].map((m) => m[1]), ['00000000', '00000001'], 'the new series has no id of another one');
  await d.roundTrip();
});

test('charts that cannot be changed safely are locked with a reason (S12)', async () => {
  const chart1 = (f) => async (zip) => zip.file('ppt/charts/chart1.xml', f(await zip.file('ppt/charts/chart1.xml').async('string')));
  const cases = [
    [{ book: (sheet) => (sheet.getCell('F9').value = { formula: 'SUM(B2:B5)', result: 533 }) }, /formulas/],
    [{ book: (sheet) => sheet.mergeCells('F8:G9') }, /merged cells/],
    [{ book: (sheet) => (sheet.getCell('B3').value = 999) }, /other numbers than its workbook/],
    [{ zip: async (zip) => zip.remove('ppt/embeddings/Microsoft_Excel_Sheet1.xlsx') }, /no workbook/],
    [{ zip: async (zip) => void zip.file('ppt/embeddings/Microsoft_Excel_Sheet1.xlsx', 'hello') }, /could not be read/],
    [{ zip: chart1((x) => x.replace('Sheet1!$C$2:$C$5', 'Sheet1!$D$2:$D$5')) }, /usual places/],
    [{ zip: chart1((x) => x.replace('<c:roundedCorners val="0"/>', '<c:roundedCorners val="0"/><c:pivotSource><c:name>x</c:name><c:fmtId val="0"/></c:pivotSource>')) }, /filters/, /pivot/],
    [{ zip: chart1((x) => x.replace(/c:barChart/g, 'c:bar3DChart')) }, /only/, /keeps its type/],
    [{ zip: async (zip) => zip.file('ppt/charts/_rels/chart2.xml.rels', await zip.file('ppt/charts/_rels/chart1.xml.rels').async('string')) }, /Several charts/],
  ];
  for (const [o, data, type] of cases) {
    const { view, change } = await charts(o);
    const now = await view();
    assert.match(now.dataLocked, data);
    if (type) assert.match(now.typeLocked, type);
    else assert.equal(now.typeLocked, undefined);
    await assert.rejects(change({ data: { categories: ['a'], series: [{ name: 'x', values: [1] }] } }), refused(data));
    if (type) await assert.rejects(change({ type: 'line' }), refused(type));
    else await change({ type: 'line' });
    await change({ title: 'The title can always be changed' });
    assert.equal((await view()).title, 'The title can always be changed');
  }
  // Other cells in the way, wrong names, wrong sizes.
  const { d, slide, view, change } = await charts({ book: (sheet) => (sheet.getCell('D2').value = 'note') });
  const { data } = await view();
  const wider = { ...data, series: [...data.series, { name: 'New', values: [1, 2, 3, 4] }] };
  await assert.rejects(change({ data: wider }), refused(/other cells/));
  const bad = (data, re) => assert.rejects(change({ data }), refused(re, 'invalid'));
  await bad({ ...data, series: [data.series[0], { ...data.series[0] }] }, /same name/);
  await bad({ ...data, series: [{ name: ' ', values: [1, 2, 3, 4] }] }, /needs a name/);
  await bad({ ...data, series: [{ name: 'a', values: [1] }] }, /./);
  await bad({ ...data, series: [{ name: 'a', values: [1, 2, 3, 'x'] }] }, /./);
  await bad({ categories: [], series: [] }, /./);
  const other = (await d.shapes(slide)).find((s) => s.kind !== 'chart');
  await assert.rejects(change({ title: 'x' }, other.id), refused(/not a chart/));
  assert.deepEqual((await d.build()).parts, { changed: [], added: [], removed: [] });
});

/** The chart part `n` of a deck with `f` applied (for chartDeck). */
const inChart = (n, f) => async (zip) => zip.file(`ppt/charts/chart${n}.xml`, f(await zip.file(`ppt/charts/chart${n}.xml`).async('string')));

test('a title for a chart that says nothing about one stands before autoTitleDeleted', async () => {
  const { d, change } = await charts({ zip: inChart(1, (x) => x.replace(/<c:title>[\s\S]*?<\/c:title>/, '').replace(/<c:autoTitleDeleted[^>]*>/, '').replace(/<c:chart>\s+/, '<c:chart>')) });
  await change({ title: 'New' });
  assert.match(await d.part('ppt/charts/chart1.xml'), /<c:chart><c:title>.*?<\/c:title><c:autoTitleDeleted val="0"\/><c:plotArea>/s);
});

test('numbers as categories (years) and as names stay numbers in the workbook of the chart', async () => {
  const years = [2021, 2022, 2023, 2024];
  const cat = `<c:cat><c:numRef><c:f>Sheet1!$A$2:$A$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="4"/>${years.map((y, i) => `<c:pt idx="${i}"><c:v>${y}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:cat>`;
  const { d, view, change } = await charts({
    book: (sheet, _workbook, n) => n === 1 && [...years.map((y, i) => [`A${i + 2}`, y]), ['B1', 2023], ['C1', 2024]].forEach(([at, y]) => (sheet.getCell(at).value = y)),
    zip: inChart(1, (x) => x.replace(/<c:cat>[\s\S]*?<\/c:cat>/g, () => cat)),
  });
  const { data } = await view();
  data.series[0].values[0] = 5;
  data.categories.push('2025');
  for (const s of data.series) s.values.push(1);
  await change({ data });
  const { cells } = await chartBook((await d.build()).bytes);
  assert.deepEqual(cells.map((r) => r[0]).slice(1), [...years, 2025]);
  assert.deepEqual(cells[0].slice(1), [2023, 2024]);
  // "007" is a text: then all categories are, in the chart as in the workbook, and the numbers can be changed again.
  data.categories[3] = '007';
  await change({ data });
  const now = await view();
  assert.equal(now.dataLocked, undefined);
  assert.deepEqual(now.data.categories, data.categories);
  await d.roundTrip();
});

test('slides of another presentation: its bytes are not kept; missing and damaged parts, a password', async () => {
  const zip = await JSZip.loadAsync(sample('sample.pptx'));
  zip.file('ppt/media/large.bin', Buffer.alloc(5_000_000));
  const big = await zip.generateAsync({ type: 'uint8array', compression: 'STORE' });
  const d = await deck();
  const take = async (data, slide = 3) => {
    const { slides } = await d.engine.read({ kind: 'source', id: 's', data });
    return d.op({ kind: 'slideImport', source: 's', slides: [slides[slide].id], after: null, keepLook: true });
  };
  await take(big);
  const pictures = [...d.engine.parts.over.values()].filter((x) => x.data instanceof Uint8Array);
  assert.ok(pictures.length > 0);
  for (const { name, data } of pictures) assert.ok(data.buffer.byteLength < 1_000_000, `${name} keeps ${data.buffer.byteLength} bytes`);
  await d.engine.read({ kind: 'sourceClose', id: 'other' });
  assert.ok(d.engine.source);
  await d.engine.read({ kind: 'sourceClose', id: 's' });
  assert.equal(d.engine.source, undefined);

  const steps = d.steps.length;
  // The slide or its layout shows a picture that is not in the file.
  await assert.rejects(take(await patched((_zip, change) => change('ppt/slides/_rels/slide4.xml.rels', (x) => x.replace(/media\/[^"]+/, 'media/gone.png')))), refused(/of that file .*gone\.png.* missing/));
  const layout = /slideLayout\d+\.xml/.exec(await zip.file('ppt/slides/_rels/slide4.xml.rels').async('string'))[0];
  const noPicture = await patched(async (_zip, change) => {
    await change(`ppt/slideLayouts/_rels/${layout}.rels`, (x) => x.replace('</Relationships>', '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/gone.png"/></Relationships>'));
    await change(`ppt/slideLayouts/${layout}`, (x) => x.replace(/(<p:cSld[^>]*>)/, '$1<p:bg><p:bgPr><a:blipFill><a:blip r:embed="rId77"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>'));
  });
  await assert.rejects(take(noPicture), refused(/of that file .*gone\.png.* missing/));
  const damaged = Buffer.from(big);
  const entry = parseZip(damaged).get('ppt/media/image1.png');
  damaged[entry.dataStart + entry.csize - 1] ^= 255;
  await assert.rejects(take(damaged), refused(/of that file .*damaged/));
  const locked = Buffer.alloc(4096);
  locked.write('d0cf11e0a1b11ae1', 'hex');
  await assert.rejects(d.engine.read({ kind: 'source', id: 's', data: locked }), refused(/password/));
  assert.equal(d.steps.length, steps);
  await d.roundTrip();
});

test('a deck without a table style part opens, also with a table that names a style; a part with another name is used', async () => {
  const without = (rename) => patched(async (zip, change) => {
    await change('ppt/slides/slide5.xml', (x) => x.replace(/<a:tblPr([^>]*)\/>/, `<a:tblPr$1><a:tableStyleId>${ID}</a:tableStyleId></a:tblPr>`));
    if (rename === null) return;
    const styles = await zip.file('ppt/tableStyles.xml').async('string');
    zip.remove('ppt/tableStyles.xml');
    if (rename) {
      zip.file('ppt/tableStyles7.xml', styles);
      await change('[Content_Types].xml', (x) => x.replace('/ppt/tableStyles.xml', '/ppt/tableStyles7.xml'));
      await change('ppt/_rels/presentation.xml.rels', (x) => x.replace('tableStyles.xml', 'tableStyles7.xml'));
    } else {
      await change('[Content_Types].xml', (x) => x.replace(/<Override PartName="\/ppt\/tableStyles\.xml"[^>]*>/, ''));
      await change('ppt/_rels/presentation.xml.rels', (x) => x.replace(/<Relationship [^>]*tableStyles\.xml[^>]*>/, ''));
    }
  });
  const ID = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';
  const table = async (bytes) => JSON.stringify((await renderPptx(bytes)).getSlide(4).elements.find((e) => e.type === 'table'), (key, value) => (key === 'order' ? undefined : value));
  assert.ok(await table(await without(false)));
  assert.deepEqual(await table(await without(true)), await table(await without(null)));
  const d = await deck(await without(false));
  assert.ok((await d.engine.read({ kind: 'slide', slide: 'ppt/slides/slide5.xml' })).slide.elements.some((e) => e.type === 'table'));
});

test('split a cell into two rows or columns: the others of the row and column span over both', async () => {
  const d = await tableDeck(TABLE(3, 3, (r, c) => [r === 0 && c < 2 ? [' gridSpan="2"', ' hMerge="1"'][c] : c === 2 && r > 0 ? [' rowSpan="2"', ' vMerge="1"'][r - 1] : '', `${r}${c}`]));
  const { target } = d;
  await d.op({ kind: 'tableSplit', ...target, cell: [1, 1], into: 'columns' });
  assert.deepEqual(await d.grid(), ['1x3 h1x1 h1x1 1x1', '1x1 1x1 1x1 2x1', '1x1 1x2 h1x1 v1x1']);
  await d.op({ kind: 'tableSplit', ...target, cell: [1, 2], into: 'rows' });
  assert.deepEqual(await d.grid(), ['1x3 h1x1 h1x1 1x1', '2x1 2x1 1x1 3x1', 'v1x1 v1x1 1x1 v1x1', '1x1 1x2 h1x1 v1x1']);
  assert.deepEqual([await d.cell(1, 1), await d.cell(1, 2), await d.cell(2, 2), await d.cell(1, 3)], ['11', '', '', '12']);
  const xml = await d.part(target.slide);
  assert.deepEqual([...xml.matchAll(/<a:gridCol w="(\d+)"/g)].map((m) => Number(m[1])), [100001, 100001, 100001, 300003]);
  assert.deepEqual([...xml.matchAll(/<a:tr h="(\d+)"/g)].map((m) => Number(m[1])), [100001, 50001, 50000, 100001]);
  const ids = [...xml.matchAll(/colId [^>]*val="(\d+)"/g)].map((m) => m[1]);
  assert.equal(new Set(ids).size, 4);
  await d.op({ kind: 'tableInsert', ...target, what: 'row', at: 0 });
  await d.roundTrip();
});

// ----- groups -----

const nearly = (a, b, by = 0.01) => assert.ok(Math.abs(a - b) <= by, `${a} is about ${b}`);
const sameBox = (a, b, by) => {
  for (const k of ['x', 'y', 'w', 'h']) nearly(a[k], b[k], by);
  nearly(((a.rot - b.rot + 540) % 360) - 180, 0);
  assert.deepEqual([a.flipH, a.flipV], [b.flipH, b.flipV]);
};

test('group and ungroup: nothing moves, the ids stay, the order is the one of the top object', async () => {
  const d = await deck();
  const slide = d.slides[0];
  const made = [];
  for (const [type, x, y] of [['rect', 100, 100], ['ellipse', 300, 150], ['arrow', 50, 400], ['text', 500, 300]]) made.push(...(await d.op({ kind: 'shapeInsert', slide, type, x, y, w: 100, h: 50, text: 'g' })).select.shapes);
  await d.op({ kind: 'geometry', slide, items: [{ shape: made[0], rot: 30 }, { shape: made[1], rot: 90, flipH: true }] });
  const before = new Map((await d.shapes(slide)).map((s) => [s.id, s]));
  const [group] = (await d.op({ kind: 'shapeGroup', slide, shapes: [made[2], made[0], made[1]] })).select.shapes;
  let now = await d.shapes(slide);
  assert.deepEqual(now.slice(-5).map((s) => [s.id, s.parent]), [[group, undefined], [made[0], group], [made[1], group], [made[2], group], [made[3], undefined]]);
  for (const id of made) sameBox(now.find((s) => s.id === id), before.get(id));
  const box = now.find((s) => s.id === group);
  nearly(box.x, 50);
  nearly(box.x + box.w, 375);
  // The group is turned, mirrored and made larger; ungrouping keeps every object at its place.
  await d.op({ kind: 'geometry', slide, items: [{ shape: group, rot: 40, flipV: true, w: box.w * 1.5, h: box.h * 1.5 }] });
  const turnedBoxes = new Map((await d.shapes(slide)).map((s) => [s.id, s]));
  const free = (await d.op({ kind: 'shapeUngroup', slide, shapes: [group] })).select.shapes;
  assert.deepEqual(free, made.slice(0, 3));
  now = await d.shapes(slide);
  assert.ok(now.every((s) => !s.parent && s.id !== group));
  for (const id of free) sameBox(now.find((s) => s.id === id), turnedBoxes.get(id));
  nearly(now.find((s) => s.id === made[0]).rot, 10);
  await assert.rejects(d.op({ kind: 'shapeUngroup', slide, shapes: [made[0]] }), refused(/Only a group/));
  await assert.rejects(d.op({ kind: 'shapeGroup', slide, shapes: [made[0]] }), refused(/two or more/));
  const title = now.find((s) => s.placeholder).id;
  await assert.rejects(d.op({ kind: 'shapeGroup', slide, shapes: [made[0], title] }), refused(/layout/));
  await d.roundTrip();
});

test('an object in a group is moved, sized and turned on the slide; the groups around it fit again, the others stay', async () => {
  const d = await deck();
  const slide = d.slides[0];
  const made = [];
  for (const [x, y] of [[100, 100], [300, 150], [500, 300], [600, 60]]) made.push(...(await d.op({ kind: 'shapeInsert', slide, type: 'rect', x, y, w: 80, h: 40 })).select.shapes);
  const [inner] = (await d.op({ kind: 'shapeGroup', slide, shapes: made.slice(0, 2) })).select.shapes;
  let all = await d.shapes(slide);
  await d.op({ kind: 'geometry', slide, items: [{ shape: inner, rot: 25, flipH: true, w: all.find((s) => s.id === inner).w * 2, h: all.find((s) => s.id === inner).h * 2 }] });
  const [outer] = (await d.op({ kind: 'shapeGroup', slide, shapes: [inner, made[2], made[3]] })).select.shapes;
  await d.op({ kind: 'geometry', slide, items: [{ shape: outer, rot: 310 }] });
  const before = new Map((await d.shapes(slide)).map((s) => [s.id, s]));
  assert.ok(before.get(made[0]).move && !before.get(made[0]).arrange);
  const old = before.get(made[0]);
  const next = { x: old.x - 420, y: old.y + 33, w: 100, h: 90, rot: (old.rot + 50) % 360 };
  const change = await d.op({ kind: 'geometry', slide, items: [{ shape: made[0], ...next }] });
  assert.deepEqual(change.select.shapes, [made[0]]);
  all = new Map((await d.shapes(slide)).map((s) => [s.id, s]));
  sameBox(all.get(made[0]), { ...old, ...next });
  for (const id of made.slice(1)) sameBox(all.get(id), before.get(id));
  assert.notEqual(all.get(outer).w, before.get(outer).w);
  // The outer group is as large as what is in it.
  const xml = await d.part(slide);
  assert.ok(/<a:chExt cx="[1-9]/.test(xml));
  assert.equal(await d.op({ kind: 'geometry', slide, items: [{ shape: made[0], x: next.x, y: next.y }] }), null, 'the same place is no change');
  // What is drawn (the children of a group are drawn in its space) has the size of the object.
  const drawn = (await d.engine.read({ kind: 'slide', slide })).slide.elements.find((el) => el.id === outer);
  const child = drawn.elements.find((el) => el.id === made[2]);
  nearly(child.width, 80, 0.1);
  await d.roundTrip();
});

test('what a group would lose is refused: animation, effect, locks, tables', async () => {
  const d = await deck(await patched((_zip, change) => change('ppt/slides/slide4.xml', (xml) => xml.replace('</p:sld>', '<p:timing><p:tnLst><p:par><p:cTn id="1"><p:childTnLst><p:set><p:cBhvr><p:cTn id="2"/><p:tgtEl><p:spTgt spid="10"/></p:tgtEl></p:cBhvr></p:set></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing></p:sld>').replace(/(<p:cNvPr id="11"[^>]*\/>)/, '$1'))));
  const slide = d.slides[3];
  const shapes = await d.shapes(slide);
  const group = shapes.find((s) => s.kind === 'group');
  assert.equal(group.id, '10');
  await assert.rejects(d.op({ kind: 'shapeUngroup', slide, shapes: ['10'] }), refused(/animation/));
  const picture = shapes.find((s) => s.kind === 'picture').id;
  await assert.rejects(d.op({ kind: 'shapeGroup', slide, shapes: ['10', picture] }), refused(/animation/));
  const e = await deck(await patched((_zip, change) => change('ppt/slides/slide4.xml', (xml) => xml.replace(/(<p:grpSpPr>\s*<a:xfrm>\s*<a:off x="[1-9][\s\S]*?<\/a:xfrm>)/, '$1<a:effectLst><a:glow rad="1"/></a:effectLst>'))));
  await assert.rejects(e.op({ kind: 'shapeUngroup', slide, shapes: ['10'] }), refused(/effect/));
  const table = (await d.shapes(d.slides[4])).find((s) => s.kind === 'table').id;
  const [box] = (await d.op({ kind: 'shapeInsert', slide: d.slides[4], type: 'rect', x: 1, y: 1, w: 9, h: 9 })).select.shapes;
  await assert.rejects(d.op({ kind: 'shapeGroup', slide: d.slides[4], shapes: [table, box] }), refused(/table/));
});

// ----- copy to another slide -----

const copy = (d, slide, shapes, clip = 'c1') => d.engine.read({ kind: 'copy', slide, shapes, clip });

test('paste on another slide: pictures are shared, a chart gets its own parts, all ids are free', async () => {
  const d = await deck();
  const [first, , , pictures] = d.slides;
  const chartSlide = await (async () => {
    for (const s of d.slides) if ((await d.shapes(s)).some((x) => x.kind === 'chart')) return s;
    return null;
  })();
  assert.ok(chartSlide);
  const old = await d.shapes(first);
  const from = await d.shapes(pictures);
  const [picture, group] = [from.find((s) => s.kind === 'picture'), from.find((s) => s.kind === 'group')];
  assert.deepEqual(await copy(d, pictures, [picture.id, group.id]), { count: 2 });
  const change = await d.op({ kind: 'shapePaste', slide: first, clip: 'c1', dx: 0, dy: 0 });
  assert.deepEqual([change.select.slide, change.select.shapes.length, change.touched], [first, 2, [first]]);
  let now = await d.shapes(first);
  assert.equal(new Set(now.map((s) => s.id)).size, now.length);
  const pasted = now.find((s) => s.kind === 'picture');
  sameBox(pasted, picture);
  assert.equal(now.length, old.length + 1 + 1 + from.filter((s) => s.parent).length);
  let built = await d.build();
  assert.deepEqual(built.parts.added, [], 'the picture is not stored twice');
  const drawn = (await d.engine.read({ kind: 'slide', slide: first })).slide.elements.find((el) => el.id === pasted.id);
  assert.match(drawn.base64, /^data:image/);
  const chart = (await d.shapes(chartSlide)).find((s) => s.kind === 'chart');
  await copy(d, chartSlide, [chart.id], 'c2');
  await d.op({ kind: 'shapePaste', slide: first, clip: 'c2', dx: 3, dy: 4 });
  built = await d.build();
  assert.ok(built.parts.added.some((n) => /charts\/chart\d+\.xml$/.test(n)) , JSON.stringify(built.parts.added));
  now = await d.shapes(first);
  nearly(now.find((s) => s.kind === 'chart').x, chart.x + 3);
  await assert.rejects(d.op({ kind: 'shapePaste', slide: first, clip: 'c1', dx: 0, dy: 0 }), refused(/Copy them again/));
  await d.roundTrip();
});

test('cut and paste: the objects come back with their picture and chart, also after the slide they were on is gone', async () => {
  const d = await deck();
  const [first, , , pictures] = d.slides;
  let chartSlide;
  for (const s of d.slides) if ((await d.shapes(s)).some((x) => x.kind === 'chart')) chartSlide ??= s;
  const picture = (await d.op({ kind: 'pictureInsert', slide: pictures, data: PNG, x: 5, y: 6, w: 40, h: 30, alt: 'cut' })).select.shapes[0];
  await copy(d, pictures, [picture]);
  await d.op({ kind: 'shapeDelete', slide: pictures, shapes: [picture] });
  assert.deepEqual((await d.build()).parts.added, []);
  await d.op({ kind: 'shapePaste', slide: first, clip: 'c1', dx: 0, dy: 0 });
  await d.op({ kind: 'shapePaste', slide: first, clip: 'c1', dx: 14, dy: 14 });
  assert.equal((await d.build()).parts.added.length, 1, 'one picture for both');
  const chart = (await d.shapes(chartSlide)).find((s) => s.kind === 'chart').id;
  await copy(d, chartSlide, [chart], 'c2');
  await d.op({ kind: 'slideDelete', slides: [chartSlide] });
  await d.op({ kind: 'shapePaste', slide: first, clip: 'c2', dx: 0, dy: 0 });
  const el = (await d.engine.read({ kind: 'slide', slide: first })).slide.elements.find((x) => x.type === 'chart');
  assert.ok(el.data.length > 0);
  await d.roundTrip();
});

test('links on a pasted object: web address, slide, a slide that is gone; a line leaves the object it was attached to', async () => {
  const RELS = 'ppt/slides/_rels/slide3.xml.rels';
  const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const bytes = await patched(async (_zip, change) => {
    await change(RELS, (xml) => xml.replace('</Relationships>', `<Relationship Id="rId71" Type="${T}/hyperlink" Target="https://example.com/?a=1&amp;b=2" TargetMode="External"/><Relationship Id="rId72" Type="${T}/slide" Target="slide2.xml"/></Relationships>`));
    await change('ppt/slides/slide3.xml', (xml) =>
      xml
        .replace('<p:sld ', '<p:sld xmlns:zz="urn:zz" ')
        .replace(/<\/p:spTree>/, `${[['801', 'rId71', ''], ['802', 'rId72', ' action="ppaction://hlinksldjump"']].map(([id, r, a]) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="L${id}"><a:hlinkClick r:id="${r}"${a}/><a:extLst><a:ext uri="{X}"><zz:own v="1"/></a:ext></a:extLst></p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="1" y="1"/><a:ext cx="99999" cy="99999"/></a:xfrm></p:spPr></p:sp>`).join('')}<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="803" name="C"/><p:cNvCxnSpPr><a:stCxn id="801" idx="1"/><a:endCxn id="10" idx="2"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="1" y="1"/><a:ext cx="99999" cy="99999"/></a:xfrm></p:spPr></p:cxnSp></p:spTree>`));
  });
  const d = await deck(bytes);
  const [first, second, third] = d.slides;
  await copy(d, third, ['801', '802', '803']);
  const ids = (await d.op({ kind: 'shapePaste', slide: first, clip: 'c1', dx: 0, dy: 0 })).select.shapes;
  let xml = await d.part(first);
  assert.equal(xml.includes(`<a:stCxn id="${ids[0]}" idx="1"/></p:cNvCxnSpPr>`), true, 'one end follows the copy, the other is free');
  assert.equal((xml.match(/<p:sp xmlns:zz="urn:zz">/g) ?? []).length, 2);
  const rels = await d.part('ppt/slides/_rels/slide1.xml.rels');
  assert.match(rels, /Target="https:\/\/example\.com\/\?a=1&amp;b=2" TargetMode="External"/);
  assert.match(rels, /relationships\/slide" Target="slide2\.xml"/);
  await d.op({ kind: 'slideDelete', slides: [second] });
  const [, dead] = (await d.op({ kind: 'shapePaste', slide: first, clip: 'c1', dx: 9, dy: 9 })).select.shapes;
  xml = await d.part(first);
  assert.match(xml, new RegExp(`<p:cNvPr id="${dead}"[^>]*><a:hlinkClick r:id="" action="ppaction://noaction"/>`));
  await d.roundTrip();
});

test('a placeholder on a slide with another layout becomes an object of its own that looks the same', async () => {
  const d = await deck();
  const [first, second, third] = d.slides;
  const body = (await d.shapes(second)).find((s) => s.text && s.placeholder && s.placeholder !== 'title');
  const old = await d.text(second, body.id);
  await copy(d, second, [body.id]);
  const [id] = (await d.op({ kind: 'shapePaste', slide: first, clip: 'c1', dx: 0, dy: 0 })).select.shapes;
  const now = (await d.shapes(first)).find((s) => s.id === id);
  assert.equal(now.placeholder, undefined);
  sameBox(now, body);
  const look = (list) => list.map((p) => [p.text, p.level, p.bullet, p.align, p.runs.map((r) => [r.text, r.size, r.font, r.color, r.bold])]);
  assert.deepEqual(look(await d.text(first, id)), look(old));
  const el = async (slide, shape) => (await d.engine.read({ kind: 'slide', slide })).slide.elements.find((x) => x.id === shape && !x.layout);
  assert.equal((await el(first, id)).vAlign, (await el(second, body.id)).vAlign);
  // The same layout: the title is taken there, so the copy is an object too; on a slide without one it stays a title.
  const title = (await d.shapes(second)).find((s) => s.placeholder === 'title');
  await copy(d, second, [title.id]);
  const same = d.engine.model().slides.filter((s) => s.id !== second && s.layout === d.engine.model().slides[1].layout).map((s) => s.id)[0] ?? (await d.op({ kind: 'slideAdd', after: second, layout: d.engine.model().slides[1].layout })).select.slide;
  const [taken] = (await d.op({ kind: 'shapePaste', slide: same, clip: 'c1', dx: 0, dy: 0 })).select.shapes;
  assert.equal((await d.shapes(same)).find((s) => s.id === taken).placeholder, undefined);
  await d.op({ kind: 'shapeDelete', slide: same, shapes: (await d.shapes(same)).filter((s) => s.placeholder === 'title').map((s) => s.id) });
  const [kept] = (await d.op({ kind: 'shapePaste', slide: same, clip: 'c1', dx: 0, dy: 0 })).select.shapes;
  assert.equal((await d.shapes(same)).find((s) => s.id === kept).placeholder, 'title');
  assert.ok(third);
  await d.roundTrip();
});

const NEW_RECT = (id, x, inside = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="R${id}">${inside}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="1000000"/><a:ext cx="500000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>`;
const NEW_GROUP = (inside, link = '') =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="800" name="G">${link}</p:cNvPr><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="1000000" y="1000000"/><a:ext cx="2500000" cy="400000"/><a:chOff x="1000000" y="1000000"/><a:chExt cx="2500000" cy="400000"/></a:xfrm></p:grpSpPr>${inside}</p:grpSp>`;
/** sample.pptx with `xml` as the last objects of slide 1. */
const withObjects = (xml, more = (s) => s) => patched((_zip, change) => change('ppt/slides/slide1.xml', (s) => more(s.replace('</p:spTree>', () => `${xml}</p:spTree>`))));

test('a copy never gets the creation id of another copy, also when the number of a deleted copy is used again', async () => {
  const id = (n) => `<a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{${n}AAAAAAA-1111-2222-3333-444444444444}"/></a:ext></a:extLst>`;
  const bytes = await withObjects(NEW_RECT(700, 1000000, id(1)) + NEW_RECT(701, 3000000, id(2)));
  for (const clip of [false, true]) {
    const d = await deck(bytes);
    const slide = d.slides[0];
    const twice = async (shapes) => {
      if (!clip) return (await d.op({ kind: 'shapeDuplicate', slide, shapes, dx: 9, dy: 9 })).select.shapes;
      await d.engine.read({ kind: 'copy', slide, shapes, clip: 'x' });
      return (await d.op({ kind: 'shapePaste', slide, clip: 'x', dx: 9, dy: 9 })).select.shapes;
    };
    const [, second] = await twice(['700', '701']);
    await d.op({ kind: 'shapeDelete', slide, shapes: [second] });
    await twice(['700']);
    const ids = [...(await d.part(slide)).matchAll(/creationId [^>]*id="([^"]+)"/g)].map((m) => m[1]);
    assert.equal(ids.length, 4);
    assert.equal(new Set(ids).size, 4, ids.join());
    await d.roundTrip();
  }
});

test('ungroup is refused when the group has a link or an object of an unknown kind: they would be lost', async () => {
  for (const [xml, re] of [
    [NEW_GROUP(NEW_RECT(801, 1000000) + NEW_RECT(802, 3000000), '<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"/>'), /link/],
    [NEW_GROUP(`${NEW_RECT(801, 1000000)}<p:contentPart r:id=""/>${NEW_RECT(802, 3000000)}`), /keeps as it is/],
  ]) {
    const d = await deck(await withObjects(xml));
    await assert.rejects(d.op({ kind: 'shapeUngroup', slide: d.slides[0], shapes: ['800'] }), refused(re));
  }
});

test('a pasted object brings the prefixes that only mc:Choice Requires names', async () => {
  const either = `<mc:AlternateContent><mc:Choice Requires="p14">${NEW_RECT(802, 3000000)}</mc:Choice><mc:Fallback>${NEW_RECT(802, 3000000)}</mc:Fallback></mc:AlternateContent>`;
  const d = await deck(await withObjects(NEW_GROUP(NEW_RECT(801, 1000000) + either), (s) => s.replace('<p:sld ', '<p:sld xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" ')));
  await d.engine.read({ kind: 'copy', slide: d.slides[0], shapes: ['800'], clip: 'x' });
  await d.op({ kind: 'shapePaste', slide: d.slides[1], clip: 'x', dx: 0, dy: 0 });
  assert.match(await d.part(d.slides[1]), /<p:grpSp [^>]*xmlns:p14="http:\/\/schemas\.microsoft\.com\/office\/powerpoint\/2010\/main"/);
  await d.roundTrip();
});

test('split: the new cell does not have the id of the old one', async () => {
  const slide = 'ppt/slides/slide5.xml';
  const d = await deck(await patched((_zip, change) => change(slide, (xml) => xml.replace(/<a:tr\b[\s\S]*?<\/a:tr>/g, (row) => row.replace('<a:tc>', '<a:tc id="c1">')))));
  const table = (await d.shapes(slide)).find((s) => s.kind === 'table').id;
  const count = async () => (await d.part(slide)).split('id="c1"').length;
  const before = await count();
  await d.op({ kind: 'tableSplit', slide, shape: table, cell: [3, 0], into: 'columns' });
  await d.op({ kind: 'tableSplit', slide, shape: table, cell: [4, 0], into: 'rows' });
  assert.equal(await count(), before);
  await d.roundTrip();
});

// ----- text position, crop -----

test('the text of a shape stands at the top, in the middle or at the bottom', async () => {
  const d = await deck();
  const slide = d.slides[0];
  const [title] = await d.shapes(slide);
  const [box, line] = [...(await d.op({ kind: 'shapeInsert', slide, type: 'rect', x: 1, y: 1, w: 90, h: 90, text: 'x' })).select.shapes, ...(await d.op({ kind: 'shapeInsert', slide, type: 'line', x: 1, y: 1, w: 90, h: 90 })).select.shapes];
  await d.op({ kind: 'textAnchor', slide, shapes: [title.id, box], anchor: 'bottom' });
  const el = async (id) => (await d.engine.read({ kind: 'slide', slide })).slide.elements.find((x) => x.id === id && !x.layout);
  assert.deepEqual([(await el(title.id)).vAlign, (await el(box)).vAlign], ['down', 'down']);
  assert.equal(await d.op({ kind: 'textAnchor', slide, shapes: [box], anchor: 'bottom' }), null);
  await d.op({ kind: 'textAnchor', slide, shapes: [box], anchor: 'top' });
  assert.equal((await el(box)).vAlign, 'up');
  await assert.rejects(d.op({ kind: 'textAnchor', slide, shapes: [line], anchor: 'top' }), refused(/no text/));
  await d.roundTrip();
});

test('crop: what stays of the picture does not move or change its size, also turned and mirrored', async () => {
  const d = await deck();
  const slide = d.slides[0];
  const [id] = (await d.op({ kind: 'pictureInsert', slide, data: PNG, x: 100, y: 100, w: 200, h: 100 })).select.shapes;
  const shape = async () => (await d.shapes(slide)).find((s) => s.id === id);
  assert.deepEqual((await shape()).crop, { l: 0, t: 0, r: 0, b: 0 });
  await d.op({ kind: 'pictureCrop', slide, shape: id, crop: { l: 0.25, b: 0.5 } });
  let now = await shape();
  assert.deepEqual([now.x, now.y, now.w, now.h, now.crop], [150, 100, 150, 50, { l: 0.25, t: 0, r: 0, b: 0.5 }]);
  assert.match(await d.part(slide), /<a:blip r:embed="[^"]+"\/><a:srcRect l="25000" b="50000"\/><a:stretch>/);
  assert.equal(await d.op({ kind: 'pictureCrop', slide, shape: id, crop: { l: 0.25 } }), null);
  await d.op({ kind: 'pictureCrop', slide, shape: id, crop: null });
  now = await shape();
  assert.deepEqual([now.x, now.y, now.w, now.h], [100, 100, 200, 100]);
  assert.equal((await d.part(slide)).includes('srcRect l'), false);
  // Mirrored: the left side of the picture is on the right.
  await d.op({ kind: 'geometry', slide, items: [{ shape: id, flipH: true }] });
  await d.op({ kind: 'pictureCrop', slide, shape: id, crop: { l: 0.25 } });
  now = await shape();
  assert.deepEqual([now.x, now.w], [100, 150]);
  await d.op({ kind: 'pictureCrop', slide, shape: id, crop: null });
  // Turned by 90 degrees: the top of the picture is on the right.
  await d.op({ kind: 'geometry', slide, items: [{ shape: id, flipH: false, rot: 90 }] });
  await d.op({ kind: 'pictureCrop', slide, shape: id, crop: { t: 0.5 } });
  now = await shape();
  nearly(now.x + now.w / 2, 175);
  nearly(now.y + now.h / 2, 150);
  await assert.rejects(d.op({ kind: 'pictureCrop', slide, shape: id, crop: { t: 0.6, b: 0.6 } }), refused(/Nothing of the picture/));
  await assert.rejects(d.op({ kind: 'pictureCrop', slide, shape: id, crop: { t: 1 } }), refused(/\(t\)/, 'invalid'));
  const [title] = await d.shapes(slide);
  await assert.rejects(d.op({ kind: 'pictureCrop', slide, shape: title.id, crop: { t: 0.1 } }), refused(/not a picture/));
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
      const kind = pick(['text', 'text', 'text', 'format', 'paragraph', 'notes', 'slideAdd', 'slideDuplicate', 'slideDelete', 'slideMove', 'geometry', 'shapeDelete', 'shapeDuplicate', 'shapeOrder', 'shapeInsert', 'pictureInsert', 'shapeStyle', 'tableInsert', 'replaceAll', 'tableMerge', 'tableSplit', 'cellStyle', 'textAnchor', 'shapePaste', 'shapePaste', 'shapeGroup', 'shapeUngroup', 'childMove', 'pictureCrop']);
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
      else if (['tableMerge', 'cellStyle'].includes(kind)) Object.assign(op, { shape: shapes.find((s) => s.kind === 'table')?.id ?? '', range: [random(2), random(2), 1 + random(3), 1 + random(3)], ...(kind === 'cellStyle' ? { fill: 'accent3' } : {}) });
      else if (kind === 'tableSplit') Object.assign(op, { shape: shapes.find((s) => s.kind === 'table')?.id ?? '', cell: [random(4), random(4)], into: pick(['rows', 'columns']) });
      else if (kind === 'textAnchor') Object.assign(op, { shapes: [pick(shapes)?.id ?? ''], anchor: pick(['top', 'middle', 'bottom']) });
      else if (kind === 'shapePaste') {
        const other = pick(slides);
        const free = (await d.shapes(other)).filter((s) => !s.parent).map((s) => s.id);
        const got = free.length ? await copy(d, other, [pick(free), pick(free)], 'z').catch((err) => assert.equal(err.name, 'EngineRefusal')) : undefined;
        if (!got) continue;
        if (random(2)) await d.op({ kind: 'slideDuplicate', slides: [other] });
        Object.assign(op, { clip: 'z', dx: random(20), dy: 0 });
      } else if (kind === 'shapeGroup') Object.assign(op, { shapes: [pick(top) ?? '', pick(top) ?? '', pick(top) ?? ''] });
      else if (kind === 'shapeUngroup') Object.assign(op, { shapes: [shapes.find((s) => s.kind === 'group' && !s.parent)?.id ?? ''] });
      else if (kind === 'childMove') op = { kind: 'geometry', slide, items: [{ shape: shapes.find((s) => s.parent)?.id ?? '', x: random(400), rot: random(360) }] };
      else if (kind === 'pictureCrop') Object.assign(op, { shape: shapes.find((s) => s.kind === 'picture')?.id ?? '', crop: pick([null, { l: random(9) / 20, b: 0.1 }]) });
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

// ----- lines attached to shapes -----

/** The corners of a connector on the slide (points), from the path of its preset (presetShapeDefinitions.xml of ECMA-376). */
async function corners(d, slide, id, part = undefined) {
  const xml = /<p:cxnSp>(?:(?!<\/p:cxnSp>).)*?<p:cNvPr id="ID".*?<\/p:cxnSp>/s.source.replace('ID', id);
  const line = new RegExp(xml, 's').exec(part ?? (await d.part(slide)))[0];
  const attr = (re) => Number(re.exec(line)?.[1] ?? 0);
  const [x, y, w, h] = [attr(/<a:off x="(-?\d+)"/), attr(/<a:off [^>]*y="(-?\d+)"/), attr(/<a:ext cx="(\d+)"/), attr(/<a:ext [^>]*cy="(\d+)"/)].map((v) => v / 12700);
  const [rot, flipH, flipV] = [(attr(/<a:xfrm[^>]* rot="(\d+)"/) / 60000 / 180) * Math.PI, / flipH="1"/.test(line), / flipV="1"/.test(line)];
  const prst = /prst="(\w+)"/.exec(line)[1];
  const adj = [...line.matchAll(/fmla="val (-?\d+)"/g)].map((m) => m[1] / 100000);
  const [a, b, c] = [adj[0] ?? 0.5, adj[1] ?? 0.5, adj[2] ?? 0.5];
  const way = { 1: [[0, 0], [1, 1]], 2: [[0, 0], [1, 0], [1, 1]], 3: [[0, 0], [a, 0], [a, 1], [1, 1]], 4: [[0, 0], [a, 0], [a, b], [1, b], [1, 1]], 5: [[0, 0], [a, 0], [a, b], [c, b], [c, 1], [1, 1]] }[/Connector(\d)$/.exec(prst)?.[1] ?? 1];
  const points = way.map(([u, v]) => {
    const [px, py] = [(u - 0.5) * w * (flipH ? -1 : 1), (v - 0.5) * h * (flipV ? -1 : 1)];
    return [x + w / 2 + px * Math.cos(rot) - py * Math.sin(rot), y + h / 2 + px * Math.sin(rot) + py * Math.cos(rot)];
  });
  return { points, prst, glue: [...line.matchAll(/<a:(st|end)Cxn id="(\d+)" idx="(\d+)"\/>/g)].map((m) => m.slice(1).join(':')) };
}
const nearPoint = (p, q, what, by = 0.02) => assert.ok(Math.hypot(p[0] - q[0], p[1] - q[1]) <= by, `${what}: ${p} is at ${q}`);

test('a line attached to two shapes follows them: straight, elbow and curve; out of each shape on its side', async () => {
  const d = await deck();
  const slide = d.slides[0];
  const make = async (x, y) => (await d.op({ kind: 'shapeInsert', slide, type: 'rect', x, y, w: 100, h: 60 })).select.shapes[0];
  const [a, b] = [await make(300, 200), await make(600, 300)];
  const sides = [[50, 0], [0, 30], [50, 60], [100, 30]]; // top, left, bottom, right (ECMA-376)
  const out = [[0, -1], [-1, 0], [0, 1], [1, 0]];
  const sign = (n) => (Math.abs(n) < 0.02 ? 0 : Math.sign(n));
  const check = async (id, i, j, A, B, part) => {
    const { points, prst, glue } = await corners(d, slide, id, part);
    assert.deepEqual(glue, [`st:${a}:${i}`, `end:${b}:${j}`]);
    const what = `${prst} ${i} -> ${j}, ${B}`;
    nearPoint(points[0], [A[0] + sides[i][0], A[1] + sides[i][1]], `${what} start`);
    nearPoint(points.at(-1), [B[0] + sides[j][0], B[1] + sides[j][1]], `${what} end`);
    if (!/Connector/.test(prst) || prst === 'straightConnector1') return;
    const dir = (p, q) => [sign(q[0] - p[0]), sign(q[1] - p[1])];
    const different = points.filter((p, n) => !n || Math.hypot(p[0] - points[n - 1][0], p[1] - points[n - 1][1]) > 0.02);
    assert.deepEqual(dir(different[0], different[1]), out[i], `${what}: leaves on its side`);
    assert.deepEqual(dir(different.at(-1), different.at(-2)), out[j], `${what}: comes in on its side`);
  };
  const all = [0, 1, 2, 3].flatMap((i) => [0, 1, 2, 3].map((j) => [i, j]));
  const lines = [];
  for (const type of ['arrow', 'elbow', 'curve']) {
    for (const [i, j] of type === 'arrow' ? [[3, 1], [0, 2]] : all) lines.push([(await d.op({ kind: 'shapeInsert', slide, type, x: 1, y: 1, w: 1, h: 1, start: { shape: a, site: i }, end: { shape: b, site: j } })).select.shapes[0], i, j]);
  }
  for (const [x, y] of [[600, 300], [100, 350], [300, 400], [120, 50], [700, 60], [320, 210]]) {
    await d.op({ kind: 'geometry', slide, items: [{ shape: b, x, y }] });
    const part = await d.part(slide);
    for (const [id, i, j] of lines) await check(id, i, j, [300, 200], [x, y], part);
  }
  await d.roundTrip();
});

test('attached lines: turned and grouped shapes, a moved line comes loose, a deleted shape, a crop; wrong places are refused', async () => {
  const d = await deck();
  const slide = d.slides[0];
  const [a] = (await d.op({ kind: 'shapeInsert', slide, type: 'ellipse', x: 300, y: 200, w: 100, h: 60 })).select.shapes;
  const [b] = (await d.op({ kind: 'shapeInsert', slide, type: 'triangle', x: 600, y: 300, w: 100, h: 60 })).select.shapes;
  const [line] = (await d.op({ kind: 'shapeInsert', slide, type: 'line', x: 1, y: 1, w: 9, h: 9, start: { shape: a, site: 6 }, end: { shape: b, site: 1 } })).select.shapes;
  const at = async () => (await corners(d, slide, line)).points;
  let p = await at();
  nearPoint(p[0], [400, 230], 'right of the ellipse');
  nearPoint(p[1], [625, 330], 'left side of the triangle');
  const info = (await d.shapes(slide)).find((s) => s.id === line);
  assert.deepEqual([info.start, info.end], [a, b]);
  await d.op({ kind: 'geometry', slide, items: [{ shape: a, rot: 90 }] });
  nearPoint((await at())[0], [350, 280], 'turned: right is below');
  // In a group: the group moves, and the shape in it.
  const [other] = (await d.op({ kind: 'shapeInsert', slide, type: 'rect', x: 20, y: 400, w: 50, h: 50 })).select.shapes;
  const [group] = (await d.op({ kind: 'shapeGroup', slide, shapes: [a, other] })).select.shapes;
  const box = (await d.shapes(slide)).find((s) => s.id === group);
  await d.op({ kind: 'geometry', slide, items: [{ shape: group, x: box.x + 30, y: box.y - 20 }] });
  nearPoint((await at())[0], [380, 260], 'with the group');
  await d.op({ kind: 'geometry', slide, items: [{ shape: a, flipV: true, x: 340, y: 200 }] });
  p = await at();
  // Both are moved together: they stay attached. The line alone: loose at that end only when it is not there any more.
  await d.op({ kind: 'geometry', slide, items: [{ shape: group, x: 10 }, { shape: b, x: 500, y: 310 }, { shape: line, x: 0, y: 0 }] });
  assert.deepEqual((await corners(d, slide, line)).glue, []);
  await d.op({ kind: 'geometry', slide, items: [{ shape: line, x: 5, y: 5, w: 100, h: 100, rot: 0, flipH: false, flipV: false, end: { shape: b, site: 0 } }] });
  p = await corners(d, slide, line);
  assert.deepEqual(p.glue, [`end:${b}:0`]);
  nearPoint(p.points[0], [5, 5], 'the loose end stays');
  nearPoint(p.points[1], [550, 310], 'the top of the triangle');
  await d.op({ kind: 'geometry', slide, items: [{ shape: line, x: 5, y: 5, w: 100, h: 100, end: null }] });
  assert.deepEqual((await corners(d, slide, line)).glue, []);
  for (const end of [{ shape: b, site: 9 }, { shape: '999', site: 0 }, { shape: line, site: 0 }, { shape: group, site: 0 }]) await assert.rejects(d.op({ kind: 'geometry', slide, items: [{ shape: line, end }] }), refused(/cannot be attached/));
  await assert.rejects(d.op({ kind: 'geometry', slide, items: [{ shape: b, end: { shape: a, site: 0 } }] }), refused(/./, 'invalid'));
  assert.throws(() => d.engine.parse({ kind: 'shapeInsert', slide, type: 'line', x: 1, y: 1, w: 1, h: 1, start: { shape: a, site: -1 } }), refused(/./, 'invalid'));
  // One end is pulled by a page that does not know yet that the shape of the other end has moved: that end stays at its shape.
  await d.op({ kind: 'geometry', slide, items: [{ shape: line, start: { shape: b, site: 0 } }] });
  await d.op({ kind: 'geometry', slide, items: [{ shape: b, x: 400, y: 100 }] });
  await d.op({ kind: 'geometry', slide, items: [{ shape: line, x: 300, y: 310, w: 250, h: 90, rot: 0, flipH: true, flipV: false, end: null }] });
  p = await corners(d, slide, line);
  assert.deepEqual(p.glue, [`st:${b}:0`]);
  nearPoint(p.points[0], [450, 100], 'the attached end');
  nearPoint(p.points[1], [300, 400], 'the pulled end');
  await d.op({ kind: 'geometry', slide, items: [{ shape: line, start: null, end: { shape: b, site: 0 } }] });
  await d.op({ kind: 'shapeDelete', slide, shapes: [b] });
  assert.deepEqual((await corners(d, slide, line)).glue, []);
  // A picture that is cropped.
  const four = d.slides[3];
  const [arrow] = (await d.op({ kind: 'shapeInsert', slide: four, type: 'arrow', x: 1, y: 1, w: 1, h: 1, start: { shape: '23', site: 0 }, end: { shape: '20', site: 1 } })).select.shapes;
  nearPoint((await corners(d, four, arrow)).points[1], [480, 210], 'left of the picture');
  await d.op({ kind: 'pictureCrop', slide: four, shape: '20', crop: { l: 0.25 } });
  nearPoint((await corners(d, four, arrow)).points[1], [540, 210], 'left of what is seen');
  await d.roundTrip();
});

// ----- comments -----

const MODERN = 'http://schemas.microsoft.com/office/powerpoint/2018/8/main';
/** sample.pptx with a comment of Microsoft 365 and an answer on slide 1, as PowerPoint writes them. */
const modernDeck = (text = '<a:p><a:r><a:rPr lang="en-US"/><a:t>First</a:t></a:r></a:p>') =>
  patched(async (zip, change) => {
    const head = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n`;
    const ns = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p188="${MODERN}"`;
    zip.file('ppt/authors.xml', `${head}<p188:authorLst ${ns}><p188:author id="{11111111-2222-3333-4444-555555555555}" name="Ann &amp; Co" initials="AC" userId="S::ann@example.com::1" providerId="AD"/></p188:authorLst>`);
    const body = (x) => `<p188:txBody><a:bodyPr/><a:lstStyle/>${x}</p188:txBody>`;
    zip.file('ppt/comments/modernComment_100_0.xml', `${head}<p188:cmLst ${ns}><p188:cm id="{AAAAAAAA-0000-0000-0000-000000000001}" authorId="{11111111-2222-3333-4444-555555555555}" status="resolved" created="2026-05-04T10:11:12.345">` +
      '<pc:sldMkLst xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docMk/><pc:sldMk cId="0" sldId="256"/></pc:sldMkLst>' +
      `<p188:replyLst><p188:reply id="{AAAAAAAA-0000-0000-0000-000000000002}" authorId="{11111111-2222-3333-4444-555555555555}" created="2026-05-05T10:11:12.345">${body('<a:p><a:r><a:rPr lang="en-US"/><a:t>An answer</a:t></a:r></a:p>')}</p188:reply></p188:replyLst>${body(text)}</p188:cm></p188:cmLst>`);
    await change('[Content_Types].xml', (x) => x.replace('</Types>', '<Override PartName="/ppt/authors.xml" ContentType="application/vnd.ms-powerpoint.authors+xml"/><Override PartName="/ppt/comments/modernComment_100_0.xml" ContentType="application/vnd.ms-powerpoint.comments+xml"/></Types>'));
    await change('ppt/_rels/presentation.xml.rels', (x) => x.replace('</Relationships>', '<Relationship Id="rId900" Type="http://schemas.microsoft.com/office/2018/10/relationships/authors" Target="authors.xml"/></Relationships>'));
    await change('ppt/slides/_rels/slide1.xml.rels', (x) => x.replace('</Relationships>', '<Relationship Id="rId900" Type="http://schemas.microsoft.com/office/2018/10/relationships/comments" Target="../comments/modernComment_100_0.xml"/></Relationships>'));
    await change('ppt/slides/slide1.xml', (x) => x.replace('</p:sld>', `<p:extLst><p:ext uri="{6950BFC3-D8DA-4A85-94F7-54DA5524770B}"><p188:commentRel xmlns:p188="${MODERN}" r:id="rId900"/></p:ext></p:extLst></p:sld>`));
  });
const commentsOf = async (d, slide) => (await d.engine.read({ kind: 'comments', slide })).list;
const short = (list) => list.map((c) => [c.author, c.text, ...c.replies.map((r) => [r.author, r.text])]);

test('comments: the first one of a presentation, an answer, a change, a delete; the old form with its authors', async () => {
  const base = sample('sample.pptx');
  const d = await deck(base);
  const [slide, other] = d.slides;
  assert.deepEqual(await commentsOf(d, slide), []);
  let change = await d.op({ kind: 'commentAdd', slide, text: '  Is this <right> & "final"?\r\nSecond line ', author: 'Ann Lee' });
  assert.deepEqual(change.comments, [slide]);
  assert.deepEqual(change.touched, [], 'the slide looks the same');
  assert.equal(change.slides[0].comments, 1);
  const [first] = await commentsOf(d, slide);
  assert.equal(first.text, 'Is this <right> & "final"?\nSecond line');
  assert.ok(Math.abs(Date.parse(first.date) - Date.now()) < 60_000, 'its time is the local one');
  await d.op({ kind: 'commentReply', slide, comment: first.id, text: 'Yes', author: 'Bob' });
  await d.op({ kind: 'commentAdd', slide: other, text: 'Other slide', author: 'Ann Lee' });
  await d.op({ kind: 'commentAdd', slide, text: 'Two', author: 'Bob' });
  // An answer to an answer belongs to the same comment.
  await d.op({ kind: 'commentReply', slide, comment: (await commentsOf(d, slide))[0].replies[0].id, text: 'Thanks', author: 'Ann Lee' });
  assert.deepEqual(short(await commentsOf(d, slide)), [['Ann Lee', first.text, ['Bob', 'Yes'], ['Ann Lee', 'Thanks']], ['Bob', 'Two']]);
  const authors = await d.part('ppt/commentAuthors.xml');
  assert.deepEqual([...authors.matchAll(/<p:cmAuthor id="(\d)" name="([^"]+)" initials="(\w+)" lastIdx="(\d)" clrIdx="\d"\/>/g)].map((m) => m.slice(1)), [['0', 'Ann Lee', 'AL', '3'], ['1', 'Bob', 'B', '2']]);
  const xml = await d.part('ppt/comments/comment1.xml');
  assert.match(xml, /<p:cm authorId="1" dt="[\d\-T:.]+" idx="1"><p:pos x="10" y="10"\/><p:text>Yes<\/p:text><p:extLst><p:ext uri="\{C676402C-5697-4E1C-873F-D02D1690AC5C\}"><p15:threadingInfo [^>]*timeZoneBias="-?\d+"><p15:parentCm authorId="0" idx="1"\/>/);
  const types = await d.part('[Content_Types].xml');
  assert.match(types, /\/ppt\/commentAuthors\.xml" ContentType="application\/vnd\.openxmlformats-officedocument\.presentationml\.commentAuthors\+xml"/);
  assert.match(types, /\/ppt\/comments\/comment1\.xml" ContentType="application\/vnd\.openxmlformats-officedocument\.presentationml\.comments\+xml"/);
  change = await d.op({ kind: 'commentEdit', slide, comment: first.id, text: 'Changed' });
  assert.deepEqual(change.comments, [slide]);
  assert.equal(await d.op({ kind: 'commentEdit', slide, comment: first.id, text: 'Changed' }), null, 'no step without a change');
  const built = await d.roundTrip();
  assertOthersIdentical(base, built);
  // The Preview and a new editor see the same.
  const preview = await renderPptx(built.bytes);
  assert.deepEqual(short(preview.getSlide(0).comments), [['Ann Lee', 'Changed', ['Bob', 'Yes'], ['Ann Lee', 'Thanks']], ['Bob', 'Two']]);
  assert.deepEqual(preview.meta.slides.slice(0, 3).map((s) => s.comments), [4, 1, undefined]);
  assert.equal(preview.meta.lossy.includes('Comments'), false);
  const again = await deck(built.bytes);
  assert.deepEqual(await commentsOf(again, slide), await commentsOf(d, slide));
  // A comment goes with its answers, the last one with its part.
  await again.op({ kind: 'commentDelete', slide, comment: first.id });
  assert.deepEqual(short(await commentsOf(again, slide)), [['Bob', 'Two']]);
  change = await again.op({ kind: 'commentDelete', slide, comment: (await commentsOf(again, slide))[0].id });
  assert.deepEqual([change.comments, change.slides[0].comments], [[slide], undefined]);
  assert.equal(await again.part('ppt/comments/comment1.xml'), null);
  assert.doesNotMatch(await again.part(`ppt/slides/_rels/${path.basename(slide)}.rels`), /comments/);
  await again.roundTrip();
  // A number is not used again.
  await again.op({ kind: 'commentAdd', slide, text: 'New', author: 'Bob' });
  assert.equal((await commentsOf(again, slide))[0].id, '1:3');
});

test('comments of Microsoft 365: read, answered, changed and added in their own form', async () => {
  const base = await modernDeck();
  const d = await deck(base);
  const [slide, other] = d.slides;
  const list = await commentsOf(d, slide);
  assert.deepEqual(short(list), [['Ann & Co', 'First', ['Ann & Co', 'An answer']]]);
  assert.deepEqual([list[0].done, list[0].date], [true, '2026-05-04T10:11:12.345Z']);
  assert.equal((await renderPptx(base)).meta.slides[0].comments, 2);
  await d.op({ kind: 'commentEdit', slide, comment: list[0].id, text: 'Line 1\n\n<3>' });
  await d.op({ kind: 'commentReply', slide, comment: list[0].id, text: 'Mine', author: 'Me Too' });
  await d.op({ kind: 'commentAdd', slide, text: 'Third', author: 'Ann & Co' });
  const change = await d.op({ kind: 'commentAdd', slide: other, text: 'On slide 2', author: 'Me Too' });
  assert.deepEqual(change.comments, [other]);
  assert.deepEqual(short(await commentsOf(d, slide)), [['Ann & Co', 'Line 1\n\n<3>', ['Ann & Co', 'An answer'], ['Me Too', 'Mine']], ['Ann & Co', 'Third']]);
  const xml = await d.part('ppt/comments/modernComment_100_0.xml');
  assert.match(xml, /status="resolved" created="2026-05-04T10:11:12\.345"><pc:sldMkLst /, 'what is not changed stays as it was');
  assert.match(xml, /<p188:cm id="\{[0-9A-F-]{36}\}" authorId="\{11111111-2222-3333-4444-555555555555\}" created="[\d\-T:.]+"><pc:sldMkLst xmlns:pc="[^"]+"><pc:docMk\/><pc:sldMk cId="\d+" sldId="256"\/><\/pc:sldMkLst><p188:txBody/);
  assert.equal((await d.part('ppt/authors.xml')).split('<p188:author ').length, 3);
  assert.equal(await d.part('ppt/commentAuthors.xml'), null);
  const slide2 = await d.part(other);
  const rid = /<p:ext uri="\{6950BFC3-D8DA-4A85-94F7-54DA5524770B\}"><p188:commentRel [^>]*r:id="(rId\d+)"\/><\/p:ext><\/p:extLst><\/p:sld>/.exec(slide2)[1];
  assert.match(await d.part('ppt/slides/_rels/slide2.xml.rels'), new RegExp(`Id="${rid}" Type="http://schemas.microsoft.com/office/2018/10/relationships/comments" Target="../comments/modernComment`));
  const built = await d.roundTrip();
  assertOthersIdentical(base, built);
  // A copy of the slide, here or in another presentation, has no comments.
  const copy = (await d.op({ kind: 'slideDuplicate', slides: [slide] })).select.slide;
  const to = await deck();
  const [first] = (await to.engine.read({ kind: 'source', id: 's', data: built.bytes })).slides;
  const taken = (await to.op({ kind: 'slideImport', source: 's', slides: [first.id], after: null, keepLook: true })).select.slide;
  for (const [deckOf, part] of [[d, copy], [to, taken]]) {
    assert.deepEqual(await commentsOf(deckOf, part), []);
    assert.doesNotMatch(await deckOf.part(part), /commentRel/);
    await deckOf.op({ kind: 'commentAdd', slide: part, text: 'New', author: 'B' });
    assert.equal((await commentsOf(deckOf, part)).length, 1);
  }
  const again = await deck(built.bytes);
  // The answer that is alone goes with the list of answers.
  await again.op({ kind: 'commentDelete', slide, comment: list[0].replies[0].id });
  await again.op({ kind: 'commentDelete', slide, comment: (await commentsOf(again, slide))[0].replies[0].id });
  assert.doesNotMatch(await again.part('ppt/comments/modernComment_100_0.xml'), /replyLst/);
  for (const c of await commentsOf(again, slide)) await again.op({ kind: 'commentDelete', slide, comment: c.id });
  assert.equal(await again.part('ppt/comments/modernComment_100_0.xml'), null);
  assert.doesNotMatch(await again.part(slide), /commentRel|<p:extLst/);
  await again.roundTrip();
});

test('comments: what cannot be written exactly stays as it is, with the reason', async () => {
  const d = await deck(await modernDeck('<a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId5"/></a:rPr><a:t>A link</a:t></a:r></a:p>'));
  const [slide] = d.slides;
  const [c] = await commentsOf(d, slide);
  assert.match(c.fixed, /more than text/);
  await assert.rejects(d.op({ kind: 'commentEdit', slide, comment: c.id, text: 'x' }), refused(/more than text/));
  await d.op({ kind: 'commentReply', slide, comment: c.id, text: 'An answer is possible', author: 'B' });
  await assert.rejects(d.op({ kind: 'commentEdit', slide, comment: '9:9', text: 'x' }), refused(/not on the slide any more/));
  await assert.rejects(async () => d.op({ kind: 'commentAdd', slide, text: ' \n ', author: 'B' }), refused(/no text/, 'invalid'));
  await assert.rejects(async () => d.op({ kind: 'commentAdd', slide, text: 'x'.repeat(20_001), author: 'B' }), refused(/./, 'invalid'));
  const strange = await patched(async (zip, change) => change('ppt/comments/modernComment_100_0.xml', (x) => x.replaceAll('/2018/8/main', '/2099/1/main')), await modernDeck());
  const e = await deck(strange);
  const read = await e.engine.read({ kind: 'comments', slide });
  assert.deepEqual([read.list, read.unknown], [[], true]);
  await assert.rejects(e.op({ kind: 'commentAdd', slide, text: 'x', author: 'B' }), refused(/does not know/));
  assert.ok((await renderPptx(strange)).meta.lossy.includes('Comments'));
  // Answers that lead in a ring are shown and can be deleted.
  const ring = await deck();
  await ring.op({ kind: 'commentAdd', slide, text: 'a', author: 'A' });
  await ring.op({ kind: 'commentReply', slide, comment: '0:1', text: 'b', author: 'A' });
  const bytes = await patched(async (zip, change) => change('ppt/comments/comment1.xml', (x) => x.replace(/<\/p15:threadingInfo>/, '<p15:parentCm authorId="0" idx="2"/></p15:threadingInfo>')), (await ring.build()).bytes);
  const r = await deck(bytes);
  assert.equal((await commentsOf(r, slide)).length, 2);
  await r.op({ kind: 'commentDelete', slide, comment: '0:1' });
  await r.roundTrip();
});

test('comments: text as CDATA is read and changed; the place of the mark is in points (the file has 1/8 points)', async () => {
  const first = await deck();
  const [slide] = first.slides;
  await first.op({ kind: 'commentAdd', slide, text: 'One', author: 'Ann' });
  await first.op({ kind: 'commentReply', slide, comment: '0:1', text: 'Two', author: 'Ann' });
  const base = await patched((_zip, change) => change('ppt/comments/comment1.xml', (x) => x.replace('<p:text>One</p:text>', '<p:text>A &amp; <![CDATA[<b> &amp; ]]]><!-- no --> C</p:text>').replace(/<p:pos [^>]*>/, '<p:pos x="2880" y="576"/>')), (await first.build()).bytes);
  const d = await deck(base);
  const [c] = await commentsOf(d, slide);
  assert.equal(c.text, 'A & <b> &amp; ] C');
  assert.deepEqual([c.at, c.replies[0].at], [[360, 72], undefined]);
  await d.op({ kind: 'commentEdit', slide, comment: c.id, text: 'New <x>' });
  assert.match(await d.part('ppt/comments/comment1.xml'), /<p:text>New &lt;x&gt;<\/p:text>/);
  await d.op({ kind: 'slideSize', width: 720, height: 540, scale: true });
  assert.deepEqual((await commentsOf(d, slide))[0].at, [270, 54 + 67.5]);
  await d.roundTrip();
});

// ----- slide size -----

const sizes = (xml) => [...xml.matchAll(/<a:(?:rPr|defRPr|endParaRPr)\b[^>]*? sz="(\d+)"/g)].map((m) => Number(m[1]));
const places = (xml) => [...xml.matchAll(/<(?:a|p):xfrm[^>]*><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>(<a:chOff[^>]*\/><a:chExt[^>]*\/>)?/g)].map((m) => [...m.slice(1, 5).map(Number), m[5]]);

test('slide size: everything gets smaller with the slide and stands in the middle; the way back gives the old places', async () => {
  const base = sample('sample.pptx');
  const d = await deck(base);
  const zip = await JSZip.loadAsync(base);
  const old = (name) => zip.file(name).async('string');
  assert.deepEqual([d.engine.model().width, d.engine.model().height], [960, 540]);
  const shapes = new Map();
  for (const slide of d.slides) shapes.set(slide, await d.shapes(slide));
  const change = await d.op({ kind: 'slideSize', width: 720, height: 540, scale: true });
  assert.deepEqual(change.size, { width: 720, height: 540 });
  assert.deepEqual(change.touched, d.slides);
  assert.deepEqual([d.engine.model().width, d.engine.model().height], [720, 540]);
  for (const slide of d.slides) {
    for (const [i, now] of (await d.shapes(slide)).entries()) {
      const was = shapes.get(slide)[i];
      if (was.x === undefined) continue;
      assert.ok([was.x * 0.75, was.y * 0.75 + 67.5, was.w * 0.75, was.h * 0.75].every((v, k) => Math.abs(v - [now.x, now.y, now.w, now.h][k]) < 0.01), `${slide} ${was.name}`);
    }
  }
  const deckXml = await d.part('ppt/presentation.xml');
  assert.match(deckXml, /<p:sldSz cx="9144000" cy="6858000" type="screen4x3"\/>/);
  // 13.33 x 7.5 in -> 10 x 7.5 in: 3/4, and an eighth of the height free above and below.
  const layouts = Object.keys(zip.files).filter((n) => /^ppt\/slideLayouts\/[^/]+\.xml$/.test(n));
  for (const part of [...d.slides, ...layouts, 'ppt/slideMasters/slideMaster1.xml']) {
    const [a, b] = [await old(part), await d.part(part) ?? await old(part)];
    const [pa, pb] = [places(a), places(b)];
    assert.deepEqual(pb.map((x) => x[4]), pa.map((x) => x[4]), `${part}: the space of a group stays`);
    if (/Layout|Master/.test(part)) {
      for (const [i, [x, y, w, h]] of pa.entries()) if (w > 0) assert.ok([x * 0.75, y * 0.75 + 857250, w * 0.75, h * 0.75].every((v, k) => Math.abs(v - pb[i][k]) <= 1), `${part}: ${pa[i]} -> ${pb[i]}`);
    }
    assert.deepEqual(sizes(b), sizes(a).map((s) => Math.max(100, Math.round(s * 0.75))), part);
  }
  assert.deepEqual(new Set(sizes(/<p:defaultTextStyle>.*<\/p:defaultTextStyle>/s.exec(deckXml)[0])), new Set([1350]));
  const built = await d.roundTrip();
  await renderPptx(built.bytes);
  // Back: the same places up to a rounding of one unit.
  await d.op({ kind: 'slideSize', width: 960, height: 540, scale: false });
  for (const [i, [x, y, w, h]] of places(await d.part(d.slides[0])).entries()) {
    const [ox, oy, ow, oh] = places(await old(d.slides[0]))[i];
    if (!ow) continue;
    assert.ok(Math.abs(x - (ox * 0.75 + 1524000)) <= 2 && Math.abs(y - (oy * 0.75 + 857250)) <= 2 && Math.abs(w - ow * 0.75) <= 1 && Math.abs(h - oh * 0.75) <= 1, 'without scaling the size stays');
  }
  assert.equal(await d.op({ kind: 'slideSize', width: 960, height: 540, scale: true }), null);
});

test('slide size: smaller without scaling and back: titles of the layout have their old place and width', async () => {
  const d = await deck();
  const places = async () => (await Promise.all([1, 2, 3].map(async (n) => [...(await d.part(`ppt/slideLayouts/slideLayout${n}.xml`)).matchAll(/<a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/g)].map((m) => m.slice(1).join())))).flat();
  const before = await places();
  await d.op({ kind: 'slideSize', width: 720, height: 540, scale: false });
  assert.notDeepEqual(await places(), before);
  await d.op({ kind: 'slideSize', width: 960, height: 540, scale: true });
  assert.deepEqual(await places(), before);
  await d.roundTrip();
});

test('slide size: text margins, table cells, groups, bands of a layout, motion paths, notes and comments follow', async () => {
  const d = await deck(await patched(async (zip, change) => {
    await change('ppt/slideLayouts/slideLayout1.xml', (x) => x.replace('</p:spTree>', '<p:sp><p:nvSpPr><p:cNvPr id="90" name="Band"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp></p:spTree>'));
    await change('ppt/presentation.xml', (x) => x.replace(/<p:defaultTextStyle>.*<\/p:defaultTextStyle>/s, ''));
  }));
  const [slide] = d.slides;
  const { select: box } = await d.op({ kind: 'shapeInsert', slide, type: 'text', x: 100, y: 100, w: 200, h: 50, text: 'Text' });
  const { select: rect } = await d.op({ kind: 'shapeInsert', slide, type: 'rect', x: 400, y: 100, w: 100, h: 100 });
  await d.op({ kind: 'shapeGroup', slide, shapes: [...box.shapes, ...rect.shapes] });
  const { select: table } = await d.op({ kind: 'tableCreate', slide, rows: 1, columns: 2, x: 100, y: 300, w: 400, h: 40 });
  await d.op({ kind: 'text', slide, shape: table.shapes[0], cell: [0, 0], at: 'all', text: 'Cell' });
  await d.op({ kind: 'notes', slide, text: 'Notes' });
  await d.op({ kind: 'commentAdd', slide, text: 'Comment', author: 'A' });
  const before = await d.shapes(slide);
  await d.op({ kind: 'slideSize', width: 480, height: 270, scale: true });
  const after = new Map((await d.shapes(slide)).map((s) => [s.id, s]));
  for (const s of before) {
    const now = after.get(s.id);
    for (const key of ['x', 'y', 'w', 'h']) assert.ok(Math.abs(now[key] - s[key] / 2) < 0.01, `${s.name} ${key}: ${s[key]} -> ${now[key]}`);
  }
  const xml = await d.part(slide);
  assert.match(xml, /<a:bodyPr[^>]* lIns="45720" tIns="22860" rIns="45720" bIns="22860"/);
  assert.match(xml, /<a:gridCol w="1270000"/);
  assert.match(xml, /<a:tcPr marL="45720" marR="45720" marT="22860" marB="22860"/);
  assert.match(await d.part('ppt/slideLayouts/slideLayout1.xml'), /name="Band".*?<a:off x="0" y="0"\/><a:ext cx="6096000" cy="200000"\/>/s);
  assert.match(await d.part('ppt/presentation.xml'), /<p:defaultTextStyle><a:lvl1pPr><a:defRPr sz="900"\/><\/a:lvl1pPr>/);
  assert.match(await d.part('ppt/comments/comment1.xml'), /<p:pos x="5" y="5"\/>/);
  await d.op({ kind: 'slideSize', width: 720, height: 540, scale: false });
  assert.match(await d.part('ppt/slideLayouts/slideLayout1.xml'), /name="Band".*?<a:off x="0" y="1714500"\/><a:ext cx="9144000" cy="200000"\/>/s, 'from edge to edge, not higher');
  await d.roundTrip();
  for (const bad of [{ width: 71 }, { height: 4033 }, { width: NaN }, { width: '960' }, { scale: 1 }]) assert.throws(() => d.engine.parse({ kind: 'slideSize', width: 960, height: 540, scale: true, ...bad }), refused(/./, 'invalid'));
  const moving = await deck(await patched(async (zip, change) => change(d.slides[0], (x) => x.replace(/<p:timing>.*<\/p:timing>/s, '').replace('</p:sld>', '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:animMotion origin="layout" path="M 0 0 L 0.25 -0.1 E" pathEditMode="relative"><p:cBhvr><p:cTn id="2" dur="500"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cBhvr><p:rCtr x="12500" y="-5000"/></p:animMotion></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing></p:sld>'))));
  await moving.op({ kind: 'slideSize', width: 720, height: 540, scale: false });
  assert.match(await moving.part(slide), /path="M 0 0 L 0\.33333 -0\.1 E".*<p:rCtr x="16667" y="-5000"\/>/s, 'the same way in points');
});

// ----- comments and slide size: damaged and unusual files -----

const OLD_COMMENTS = 'ppt/comments/comment1.xml';
/** sample.pptx with the comments 'a' and 'b' of one author on slide 1, and `change` applied to their part. */
const oldDeck = async (edit) => {
  const d = await deck();
  for (const text of ['a', 'b']) await d.op({ kind: 'commentAdd', slide: d.slides[0], text, author: 'A' });
  return patched((_zip, change) => change(OLD_COMMENTS, edit), (await d.build()).bytes);
};
const oldComment = (idx, text, parent) =>
  `<p:cm authorId="0" idx="${idx}"><p:pos x="1" y="1"/><p:text>${text}</p:text><p:extLst><p:ext uri="{C676402C-5697-4E1C-873F-D02D1690AC5C}"><p15:threadingInfo xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" timeZoneBias="0">${parent ? `<p15:parentCm authorId="0" idx="${parent}"/>` : ''}</p15:threadingInfo></p:ext></p:extLst></p:cm>`;

test('comments with the same number: all are shown, and the last one on the screen does not take another with it', async () => {
  const d = await deck(await oldDeck((x) => x.replace('idx="2"', 'idx="1"')));
  const [slide] = d.slides;
  const list = await commentsOf(d, slide);
  assert.deepEqual(short(list), [['A', 'a'], ['A', 'b']]);
  await assert.rejects(d.op({ kind: 'commentReply', slide, comment: list[1].id, text: 'x', author: 'A' }), refused(/same number/));
  await d.op({ kind: 'commentEdit', slide, comment: list[1].id, text: 'b2' });
  await d.op({ kind: 'commentDelete', slide, comment: list[0].id });
  assert.deepEqual(short(await commentsOf(d, slide)), [['A', 'b2']]);
  await d.roundTrip();
  const part = 'ppt/comments/modernComment_100_0.xml';
  const m = await deck(await patched((_zip, change) => change(part, (x) => x.replace(/<p188:cm .*<\/p188:cm>/s, (cm) => cm + cm.replace('>First<', '>Second<'))), await modernDeck()));
  await m.op({ kind: 'commentDelete', slide, comment: (await commentsOf(m, slide))[0].id });
  assert.deepEqual(short(await commentsOf(m, slide)), [['Ann & Co', 'Second', ['Ann & Co', 'An answer']]]);
  await m.roundTrip();
});

test('comments: what answers a deleted answer stays with its comment', async () => {
  const d = await deck(await oldDeck((x) => x.replace(/<p:cm .*<\/p:cm>/s, oldComment(1, 'a') + oldComment(2, 'b', 1) + oldComment(3, 'c', 2))));
  const [slide] = d.slides;
  assert.deepEqual(short(await commentsOf(d, slide)), [['A', 'a', ['A', 'b'], ['A', 'c']]]);
  await d.op({ kind: 'commentDelete', slide, comment: '0:2' });
  assert.deepEqual(short(await commentsOf(d, slide)), [['A', 'a', ['A', 'c']]]);
  await d.roundTrip();
});

test('comments: thousands of answers, each to the one before, do not hold up the program', async () => {
  const n = 6000;
  const bytes = await oldDeck((x) => x.replace(/<p:cm .*<\/p:cm>/s, Array.from({ length: n }, (_v, i) => oldComment(i + 1, 't', i)).join('')));
  const start = performance.now();
  const d = await deck(bytes);
  const [first] = await commentsOf(d, d.slides[0]);
  assert.equal(first.replies.length, n - 1);
  assert.ok(performance.now() - start < 5000, `${Math.round(performance.now() - start)} ms`);
});

test('comments: no number that the file format does not allow', async () => {
  for (const last of ['4294967295', '1e999']) {
    const d = await deck(await patched((_zip, change) => change('ppt/commentAuthors.xml', (x) => x.replace(/lastIdx="\d+"/, `lastIdx="${last}"`)), await oldDeck((x) => x.replace('>a<', '>z<'))));
    await assert.rejects(d.op({ kind: 'commentAdd', slide: d.slides[0], text: 'x', author: 'A' }), refused(/Use another name/));
    await d.op({ kind: 'commentAdd', slide: d.slides[0], text: 'x', author: 'Another' });
  }
});

test('slide size: a presentation without the prefix a at its top, and with a damaged chart', async () => {
  const d = await deck(await patched(async (_zip, change) => {
    await change('ppt/presentation.xml', (x) => x.replace(/<p:defaultTextStyle>.*<\/p:defaultTextStyle>/s, '').replace(/ xmlns:a="[^"]*"/, ''));
    await change('ppt/charts/chart1.xml', (x) => x.slice(0, -30));
  }));
  await d.op({ kind: 'slideSize', width: 720, height: 540, scale: true });
  assert.match(await d.part('ppt/presentation.xml'), /<p:presentation [^>]*xmlns:a="http[^>]*>.*<p:defaultTextStyle><a:lvl1pPr><a:defRPr sz="1350"/s);
  await d.roundTrip();
});

test('slide size: from the smallest to the largest slide no length is over the limit of the file format', async () => {
  const d = await deck(await patched(async (_zip, change) => {
    await change('ppt/presentation.xml', (x) => x.replace('cx="12192000" cy="6858000"', 'cx="1625600" cy="914400"'));
    await change('ppt/slideMasters/slideMaster1.xml', (x) => x.replace(/<a:spcPts val="\d+"/, '<a:spcPts val="6000"').replace(/<a:defRPr sz="\d+"/, '<a:defRPr sz="9600" spc="20000"'));
  }));
  await d.op({ kind: 'slideSize', width: 4032, height: 2268, scale: true });
  const xml = (await d.part('ppt/slideMasters/slideMaster1.xml')) + (await d.part('ppt/presentation.xml'));
  const most = (re) => Math.max(...[...xml.matchAll(re)].map((m) => Math.abs(Number(m[1]))));
  assert.equal(most(/<a:(?:lvl\dpPr|pPr)\b[^>]*? marL="(-?\d+)"/g), 51206400);
  assert.equal(most(/<a:spcPts val="(\d+)"/g), 158400);
  assert.equal(most(/ sz="(\d+)"/g), 302400);
  assert.equal(most(/ spc="(-?\d+)"/g), 400000);
});
