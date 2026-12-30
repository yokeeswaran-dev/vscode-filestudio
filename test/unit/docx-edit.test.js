// Edit engine of Word files (src/renderers/docx.ts, section EDIT ENGINE): every op, undo, save, protection, and a fuzz with
// random edits. FS_DOCX_FUZZ=<runs> and FS_DOCX_SEED=<n> make the fuzz longer; FS_DOCX_OUT=<folder> keeps its files (for Word).
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');

const { openDocxEngine, renderDocx } = require('../.out/docx.js');
const { checkEngineBuild } = require('../.out/engine.js');
const { makeDocx, PNG, p, t, li, cell, table, field, HEAD, NS } = require('../docx-fixtures.js');

const SAMPLE = new Uint8Array(fs.readFileSync(path.join(__dirname, '..', 'samples', 'sample.docx')));
const RUN = { purpose: 'save', onYield() {} };
const open = async (o) => openDocxEngine(o instanceof Uint8Array ? o : await makeDocx(o), { fileName: 'a.docx', log() {} });

/** Checks an op the way the host does, applies it, and keeps the steps. */
function session(engine) {
  const steps = [];
  const view = structuredClone(engine.model());
  const s = {
    engine,
    steps,
    view,
    async do(op) {
      const step = await engine.apply(engine.parse(structuredClone(op)));
      if (step) {
        follow(view, structuredClone(step.change));
        steps.push(step);
      }
      return step;
    },
    async undo() {
      const step = steps.pop();
      follow(view, structuredClone(await engine.undo(step)));
      return step;
    },
    async redo(step) {
      follow(view, structuredClone(await engine.redo(step)));
      steps.push(step);
    },
    /** Text of every paragraph of the body: "id:text". */
    texts: () => paras(engine).map((x) => x.text),
    async xml(name = 'word/document.xml') {
      return (await unzip((await save(engine)).bytes))[name]?.toString('utf8');
    },
  };
  return s;
}

/** Applies a change to a model, like the page does with its DOM. */
function follow(view, change) {
  if (change.allParts) view.parts = change.allParts;
  for (const c of change.parts) {
    const part = view.parts.find((x) => x.part === c.part);
    if (c.splice) part.blocks.splice(c.splice.at, c.splice.remove, ...c.splice.insert);
    for (const set of c.set ?? []) for (const b of part.blocks) b.html = swap(b.html, set.id, set.html);
  }
  if (change.extras) Object.assign(view, change.extras);
}

function swap(html, id, next) {
  const m = new RegExp(`<(p|h[1-6]|table) data-b="${id}"`).exec(html);
  if (!m) return html;
  let depth = 0;
  const re = new RegExp(`<(/?)${m[1]}\\b`, 'g');
  re.lastIndex = m.index;
  for (let x; (x = re.exec(html)); ) {
    depth += x[1] ? -1 : 1;
    if (!depth) return html.slice(0, m.index) + next + html.slice(html.indexOf('>', x.index) + 1);
  }
  throw new Error('unbalanced html');
}

const unhtml = (h) => h.replace(/<br data-fill="1">/g, '').replace(/<br>/g, '\v').replace(/<img[^>]*>/g, '\ufffc').replace(/<(span|sup|ins|del|a)(?=[^>]*data-len)[^>]*>.*?<\/\1>/g, '\ufffc').replace(/<[^>]*>/g, '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');

function paras(engine, part = 'body') {
  const out = [];
  for (const b of engine.model().parts.find((x) => x.part === part).blocks) {
    for (const m of b.html.matchAll(/<(p|h[1-6]) (data-b="(\d+)" data-n="(\d+)"[^>]*)>(.*?)<\/\1>/gs)) out.push({ id: Number(m[3]), n: Number(m[4]), html: m[5], attrs: m[2], text: unhtml(m[5]), locked: m[2].includes('data-locked') });
  }
  return out;
}

const cells = (engine) => engine.model().parts.flatMap((x) => x.blocks).flatMap((b) => Array.from(b.html.matchAll(/<t[dh] data-b="(\d+)"/g), (m) => Number(m[1])));

async function save(engine) {
  const snap = engine.snapshot();
  const built = await snap.build(RUN);
  await snap.verify(built.bytes, RUN);
  await snap.verify(built.bytes, { ...RUN, purpose: 'backup' });
  return built;
}

async function unzip(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  return Object.fromEntries(await Promise.all(Object.keys(zip.files).filter((n) => !zip.files[n].dir).map(async (n) => [n, await zip.files[n].async('nodebuffer')])));
}

/** Position of a text in the body: { p, o } of its start, and of its end. */
function at(engine, text, part) {
  for (const x of paras(engine, part)) {
    const o = x.text.indexOf(text);
    if (o >= 0) return { from: { p: x.id, o }, to: { p: x.id, o: o + text.length }, para: x };
  }
  throw new Error(`"${text}" is not in the document`);
}

const type = (from, text, to = from) => ({ kind: 'text', from, to, text });

test('open: model of the body and header, nothing changed = the same bytes', async () => {
  const base = await makeDocx();
  const e = await open(base);
  const m = e.model();
  assert.deepEqual(m.parts.map((x) => [x.part, x.kind]), [['body', 'body'], ['word/header1.xml', 'header']]);
  assert.equal(m.revisions, 3);
  assert.deepEqual(m.canAdd, ['footer']);
  assert.equal(m.notes[0].text, 'The note.');
  assert.equal(m.comments[0].text, 'Please check');
  const built = await save(e);
  assert.equal(built.bytes, base);
  assert.deepEqual(built.parts, { changed: [], added: [], removed: [] });
  // Offsets of the model fit the shown text.
  for (const x of paras(e)) assert.equal(x.text.length, x.n, x.text);
});

test('text: type, replace, delete, special characters; only the paragraph changes', async () => {
  const s = session(await open());
  const before = (await unzip(await makeDocx()))['word/document.xml'].toString();
  const { to } = at(s.engine, 'Plain text');
  await s.do(type(to, ' <new> & "x"'));
  let xml = await s.xml();
  assert.ok(xml.includes('Plain text &lt;new&gt; &amp; "x" with '));
  const cut = (x) => x.slice(0, x.indexOf('Plain text')) + x.slice(x.indexOf(' with </w:t>'));
  assert.equal(cut(xml), cut(before));
  const word = at(s.engine, 'red 14pt');
  await s.do(type(word.from, 'blue', word.to));
  assert.match(await s.xml(), /<w:color w:val="FF0000"\/><w:sz w:val="28"\/><\/w:rPr><w:t>blue<\/w:t>/);
  await s.do(type(at(s.engine, 'words').from, 'a\tb\vc\u2011d\u0007'));
  assert.ok(s.texts().some((x) => x.includes('a\tb\vc\u2011dwords')));
  xml = await s.xml();
  assert.match(xml, /a<\/w:t><w:tab\/><w:t>b<\/w:t><w:br\/><w:t>c<\/w:t><w:noBreakHyphen\/>/);
  const all = at(s.engine, 'bold');
  await s.do(type(all.from, '', all.to));
  assert.ok(!(await s.xml()).includes('>bold<'));
});

test('text: Enter splits, after a heading comes normal text, Backspace joins', async () => {
  const s = session(await open());
  const h = at(s.engine, 'First heading');
  const step = await s.do(type(h.to, '\n'));
  assert.equal(paras(s.engine)[1].text, '');
  assert.match(paras(s.engine)[1].attrs, /data-style="normal"/);
  assert.equal(step.change.caret.p, paras(s.engine)[1].id);
  await s.do(type({ p: h.from.p, o: 5 }, '\n'));
  assert.deepEqual(s.texts().slice(0, 3), ['First', ' heading', '']);
  assert.match(paras(s.engine)[1].attrs, /data-style="heading1"/);
  await s.do({ kind: 'text', from: { p: h.from.p, o: 5 }, to: { p: paras(s.engine)[1].id, o: 0 }, text: '' });
  assert.equal(s.texts()[0], 'First heading');
  // The bookmark of the heading survives.
  assert.match(await s.xml(), /w:name="_Toc1".*w:bookmarkEnd w:id="0"/s);
});

test('text: marks at the edge of joined paragraphs stay: comment, bookmark, permission', async () => {
  const ref = (id) => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
  const MARK_RE = /<w:(?:bookmark|commentRange|perm|commentReference)(?:Start|End)? w:id="\d+"/g;
  // Every kind ends at the end of the first paragraph; a bookmark starts at the start of the last one.
  const body = p('<w:commentRangeStart w:id="0"/><w:bookmarkStart w:id="1" w:name="_Toc1"/><w:permStart w:id="2" w:edGrp="everyone"/>' + t('Table') + `<w:permEnd w:id="2"/><w:bookmarkEnd w:id="1"/><w:commentRangeEnd w:id="0"/>${ref(0)}`)
    + p('<w:bookmarkStart w:id="4" w:name="mid"/>' + t('Middle') + '<w:bookmarkEnd w:id="4"/>')
    + p('<w:bookmarkStart w:id="3" w:name="next"/>' + t('Next text') + '<w:bookmarkEnd w:id="3"/>');
  for (const [text, last, from, to] of [['', 1, 5, 0], ['', 2, 5, 4], ['', 2, 0, 9], ['x', 2, 3, 0], ['\n', 2, 5, 4], ['a\nb', 1, 2, 6], ['', 2, 0, 0]]) {
    const s = session(await open({ bare: true, body }));
    const before = (await s.xml()).match(MARK_RE).sort();
    const list = paras(s.engine);
    await s.do({ kind: 'text', from: { p: list[0].id, o: from }, to: { p: list[last].id, o: to }, text });
    const xml = await s.xml();
    assert.deepEqual(xml.match(MARK_RE).sort(), before, JSON.stringify([text, last, from, to]));
    for (const id of ['0', '1', '2', '3', '4']) {
      const at = [...xml.matchAll(new RegExp(`(Start|End) w:id="${id}"`, 'g'))].map((m) => m[1]);
      assert.deepEqual(at, ['Start', 'End'], `the marks ${id} are in order`);
    }
  }
});

test('a build that lost a mark is refused; an accepted deletion keeps the comment in it', async () => {
  const body = p('<w:commentRangeStart w:id="0"/>' + t('Table') + '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>') + p(t('Next'));
  const s = session(await open({ bare: true, body }));
  await s.do({ kind: 'text', from: { p: paras(s.engine)[0].id, o: 0 }, to: { p: paras(s.engine)[0].id, o: 0 }, text: 'x' });
  for (const cut of ['<w:commentRangeEnd w:id="0"/>', '<w:r><w:commentReference w:id="0"/></w:r>']) {
    const snap = s.engine.snapshot();
    snap.changed.set('word/document.xml', snap.changed.get('word/document.xml').replace(cut, ''));
    await assert.rejects(async () => snap.verify((await snap.build(RUN)).bytes, RUN), /not complete|no reference/);
  }
  const d = session(await open({ bare: true, body: p('<w:commentRangeStart w:id="0"/>' + t('Text ') + '<w:del w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>gone</w:delText></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:del>') }));
  await d.do({ kind: 'revision', what: 'accept' });
  const xml = await d.xml();
  assert.ok(!xml.includes('gone') && xml.includes('<w:commentRangeEnd w:id="0"/>') && xml.includes('<w:commentReference w:id="0"/>'));
});

test('text: a section break stays with the end of its section, w14:paraId is not doubled', async () => {
  const s = session(await open());
  const e = at(s.engine, 'End of section one.');
  await s.do(type({ p: e.from.p, o: 3 }, '\n'));
  const xml = await s.xml();
  assert.match(xml, /<w:p><w:r><w:t( xml:space="preserve")?>End<\/w:t><\/w:r><\/w:p><w:p><w:pPr><w:sectPr>/);
  const next = paras(s.engine).findIndex((x) => x.text === ' of section one.');
  await assert.rejects(async () => s.do({ kind: 'text', from: { p: paras(s.engine)[next].id, o: 3 }, to: { p: at(s.engine, 'Hebrew').from.p, o: 1 }, text: '' }), /section break/);
  const pretty = at(s.engine, 'Pretty');
  await s.do(type(pretty.to, '\n'));
  assert.equal((await s.xml()).match(/1A2B3C4D/g).length, 1);
});

test('text: list items: Enter makes the next one, Enter in an empty one leaves the list', async () => {
  const s = session(await open());
  const one = at(s.engine, 'Item one');
  await s.do(type(one.to, '\n'));
  let list = paras(s.engine).filter((x) => x.attrs.includes('data-list'));
  assert.deepEqual(list.map((x) => /data-label="([^"]*)"/.exec(x.attrs)[1]).slice(0, 4), ['1.', '2.', '2.1', '3.']);
  await s.do(type({ p: list[1].id, o: 0 }, '\n'));
  assert.ok(!paras(s.engine).find((x) => x.id === list[1].id).attrs.includes('data-list'));
  // Level 2: first one level out.
  const sub = at(s.engine, 'Item one a');
  const step = await s.do(type(sub.to, '\n'));
  await s.do(type(step.change.caret, '\n'));
  assert.match(paras(s.engine).find((x) => x.id === step.change.caret.p).attrs, /data-level="0"/);
});

test('text: paste with several lines, delete over paragraphs and a table', async () => {
  const s = session(await open());
  const { from } = at(s.engine, 'with ');
  await s.do(type(from, 'one\r\ntwo\n\nthree'));
  assert.deepEqual(s.texts().slice(1, 5), ['Plain text one', 'two', '', 'threewith bold and red 14pt words.']);
  const a = at(s.engine, 'Item two');
  const z = at(s.engine, 'Picture');
  await s.do({ kind: 'text', from: a.from, to: z.to, text: 'X' });
  assert.ok(s.texts().includes('X: \ufffc and box \ufffc'));
  assert.ok(!(await s.xml()).includes('B2 wide'));
  await s.undo();
  await s.undo();
  assert.equal((await save(s.engine)).parts.changed.length, 0);
});

test('protected content: a field, note, control, equation, tracked change or box is never deleted', async () => {
  const s = session(await open());
  for (const text of ['page \ufffc', 'note\ufffc', 'control \ufffc', 'x\ufffc', 'Tracked: \ufffc', 'box \ufffc']) {
    const x = at(s.engine, text);
    await assert.rejects(async () => s.do(type(x.from, '', x.to)), { name: 'EngineRefusal', code: 'blocked' }, text);
  }
  const locked = paras(s.engine).find((x) => x.text === 'In a block control');
  await assert.rejects(async () => s.do(type({ p: locked.id, o: 0 }, 'a')), { code: 'blocked' });
  const toc = paras(s.engine).find((x) => x.text === 'Contents line 2');
  await assert.rejects(async () => s.do(type({ p: toc.id, o: 0 }, 'a')), { code: 'blocked' });
  assert.equal(s.steps.length, 0);
  assert.equal((await save(s.engine)).parts.changed.length, 0);
  // Text around them can change; comment marks stay.
  const c = at(s.engine, 'commented');
  await s.do(type(c.from, '', c.to));
  const xml = await s.xml();
  assert.match(xml, /commentRangeStart w:id="7"/);
  assert.match(xml, /commentReference w:id="7"/);
  // A page break and a picture are deleted like a character.
  const pic = at(s.engine, 'Picture: \ufffc');
  await s.do(type({ p: pic.from.p, o: 9 }, '', pic.to));
  assert.ok(!(await s.xml()).includes('r:embed'));
});

test('selection over a cell edge is refused', async () => {
  const s = session(await open());
  await assert.rejects(async () => s.do({ kind: 'text', from: at(s.engine, 'B1').from, to: at(s.engine, 'C1').to, text: '' }), /different table cells/);
});

test('format: on, off, size, colour, font, clear; styles are respected', async () => {
  const s = session(await open());
  const w = at(s.engine, 'text with');
  await s.do({ kind: 'format', from: w.from, to: w.to, set: { bold: true, italic: true, color: '#00ff00', size: 20, font: 'Georgia', highlight: 'yellow', underline: true, strike: true, vert: 'super' } });
  assert.match(await s.xml(), /<w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:cs="Georgia"\/><w:b\/><w:bCs\/><w:i\/><w:iCs\/><w:strike\/><w:color w:val="00FF00"\/><w:sz w:val="40"\/><w:szCs w:val="40"\/><w:highlight w:val="yellow"\/><w:u w:val="single"\/><w:vertAlign w:val="superscript"\/><\/w:rPr>/);
  const state = await s.engine.read({ kind: 'state', from: w.from, to: w.to });
  assert.deepEqual([state.bold, state.italic, state.underline, state.strike, state.color, state.size, state.font, state.highlight, state.vert], [true, true, true, true, '00FF00', 20, 'Georgia', 'yellow', 'super']);
  await s.do({ kind: 'format', from: w.from, to: w.to, clear: true });
  assert.match(await s.xml(), /Plain text with /); // one run again
  // The heading style is bold: "not bold" needs w:val=0, "bold" removes it.
  const h = at(s.engine, 'heading');
  assert.equal((await s.engine.read({ kind: 'state', from: h.from, to: h.to })).bold, true);
  await s.do({ kind: 'format', from: h.from, to: h.to, set: { bold: false } });
  assert.match(await s.xml(), /<w:b w:val="0"\/><w:bCs w:val="0"\/>/);
  await s.do({ kind: 'format', from: h.from, to: h.to, set: { bold: true } });
  assert.ok(!/<w:b w:val="0"/.test(await s.xml()));
  const mixed = at(s.engine, 'with bold');
  assert.equal((await s.engine.read({ kind: 'state', from: mixed.from, to: mixed.to })).bold, null);
  // A format for the next typed text, also in an empty paragraph.
  const empty = paras(s.engine).find((x) => !x.n && !x.attrs.includes('list'));
  await s.do({ ...type({ p: empty.id, o: 0 }, 'big'), format: { size: 30 } });
  assert.match(await s.xml(), /<w:sz w:val="60"\/><w:szCs w:val="60"\/><\/w:rPr><w:t>big/);
});

test('format over several paragraphs skips locked ones, and nothing changed = no step', async () => {
  const s = session(await open());
  const all = paras(s.engine);
  await s.do({ kind: 'format', from: { p: all[0].id, o: 0 }, to: { p: all[all.length - 1].id, o: 5 }, set: { italic: true } });
  await save(s.engine);
  const w = at(s.engine, 'Plain text');
  assert.equal(await s.do({ kind: 'format', from: w.from, to: w.to, set: { italic: true } }), null);
  assert.equal(await s.do(type(w.from, 'Plain text', w.to)), null);
  assert.equal(await s.do(type(w.from, '')), null);
});

test('paragraph: styles (made when missing), alignment, indent, spacing', async () => {
  const s = session(await open());
  const x = at(s.engine, 'Plain').para;
  await s.do({ kind: 'para', ps: [x.id], set: { style: 'heading1' } });
  assert.match(await s.xml(), /<w:pStyle w:val="berschrift1"\/>/); // the document's own id of "heading 1"
  await s.do({ kind: 'para', ps: [x.id], set: { style: 'heading3' } });
  assert.match(await s.xml('word/styles.xml'), /w:styleId="Heading3"><w:name w:val="heading 3"\/><w:basedOn w:val="Normal"\/>/);
  assert.match(paras(s.engine).find((y) => y.id === x.id).attrs, /data-style="heading3"/);
  await s.do({ kind: 'para', ps: [x.id], set: { style: 'normal', align: 'center', indentLeft: 36, indentFirst: -18, before: 6, after: 12, line: 1.5 } });
  assert.match(await s.xml(), /<w:pPr><w:spacing w:before="120" w:after="240" w:line="360" w:lineRule="auto"\/><w:ind w:left="720" w:hanging="360"\/><w:jc w:val="center"\/><\/w:pPr>/);
  await s.do({ kind: 'para', ps: [x.id], set: { align: null, indentLeft: null, indentFirst: null, before: null, after: null, line: null } });
  assert.match(await s.xml(), /<w:p><w:r><w:t xml:space="preserve">Plain text with /);
  await s.do({ kind: 'para', ps: [x.id], set: { indentBy: 1 } });
  await s.do({ kind: 'para', ps: [x.id], set: { indentBy: 1 } });
  assert.match(await s.xml(), /<w:ind w:left="1440"\/>/);
  await s.do({ kind: 'para', ps: [x.id], set: { indentBy: -1 } });
  assert.match(await s.xml(), /<w:ind w:left="720"\/>/);
  // Right-to-left: what the user sees is mirrored in the file.
  const heb = at(s.engine, 'Hebrew').para;
  assert.equal((await s.engine.read({ kind: 'state', from: { p: heb.id, o: 0 }, to: { p: heb.id, o: 0 } })).align, 'left');
  await s.do({ kind: 'para', ps: [heb.id], set: { align: 'right' } });
  assert.match(paras(s.engine).find((y) => y.id === heb.id).attrs, /dir="rtl"/);
  assert.equal((await s.engine.read({ kind: 'state', from: { p: heb.id, o: 0 }, to: { p: heb.id, o: 0 } })).align, 'right');
});

test('lists: new, join the one above, level, off; also without a numbering part', async () => {
  for (const base of [await makeDocx(), await makeDocx({ bare: true, body: p(t('a')) + p(t('b')) + p(t('c')) + p(t('d')) })]) {
    const s = session(await open(base));
    const [a, b] = paras(s.engine).slice(0, 2);
    await s.do({ kind: 'list', ps: [a.id, b.id], list: 'number' });
    const labels = () => paras(s.engine).slice(0, 3).map((x) => /data-label="([^"]*)"/.exec(x.attrs)?.[1] ?? '');
    assert.deepEqual(labels(), ['1.', '2.', '']);
    await s.do({ kind: 'para', ps: [b.id], set: { indentBy: 1 } });
    assert.deepEqual(labels(), ['1.', 'a.', '']);
    const c = paras(s.engine)[2];
    await s.do({ kind: 'list', ps: [c.id], list: 'number' });
    assert.deepEqual(labels(), ['1.', 'a.', '2.']);
    await s.do({ kind: 'list', ps: [c.id], list: 'number', start: 'new' });
    assert.deepEqual(labels(), ['1.', 'a.', '1.']);
    await s.do({ kind: 'list', ps: [a.id, b.id, c.id], list: 'bullet' });
    assert.deepEqual(labels(), ['\u2022', '\u25e6', '\u2022']);
    await save(s.engine);
    await s.do({ kind: 'list', ps: [a.id, b.id, c.id], list: 'none' });
    assert.deepEqual(labels(), ['', '', '']);
    while (s.steps.length) await s.undo();
    assert.equal((await save(s.engine)).bytes, base);
  }
});

test('find, replace all, word count', async () => {
  const s = session(await open());
  const found = await s.engine.read({ kind: 'find', find: 'TEXT' });
  assert.equal(found.more, false);
  assert.ok(found.matches.length >= 2);
  assert.equal((await s.engine.read({ kind: 'find', find: 'TEXT', matchCase: true })).matches.length, 0);
  assert.equal((await s.engine.read({ kind: 'find', find: 'hea', wholeWord: true })).matches.length, 0);
  await s.do({ kind: 'replaceAll', find: 'item', replace: 'Entry $1' });
  assert.deepEqual(s.texts().filter((x) => x.startsWith('Entry')), ['Entry $1 one', 'Entry $1 one a', 'Entry $1 two']);
  assert.equal(await s.do({ kind: 'replaceAll', find: 'not there', replace: 'x' }), null);
  // A match over a link keeps the link.
  await s.do({ kind: 'replaceAll', find: 'link', replace: 'LINK' });
  assert.match(await s.xml(), /<w:hyperlink r:id="rIdLink"><w:r><w:rPr><w:u w:val="single"\/><\/w:rPr><w:t>LINK/);
  const e = await open({ bare: true, body: p(t('Two words')) + p(t('\u65e5\u672c a-b')) + p('') });
  assert.deepEqual(await e.read({ kind: 'count' }), { words: 5, chars: 15, charsNoSpaces: 13, paragraphs: 2 });
  const [a] = paras(e);
  assert.equal((await e.read({ kind: 'count', from: { p: a.id, o: 0 }, to: { p: a.id, o: 3 } })).words, 1);
});

test('tables: insert, rows, columns, merged cells, delete', async () => {
  const s = session(await open());
  const shape = async () => {
    const xml = await s.xml();
    const tbl = xml.slice(xml.indexOf('<w:tbl>'), xml.indexOf('B2 wide') + 4000);
    return tbl;
  };
  const cellOf = (text) => {
    const html = s.engine.model().parts[0].blocks.map((b) => b.html).join('');
    const i = html.indexOf(`>${text}<`);
    return Number([...html.slice(0, i).matchAll(/<t[dh] data-b="(\d+)"/g)].pop()[1]);
  };
  // A row inside the merged block of A1 joins it.
  await s.do({ kind: 'tableEdit', cell: cellOf('B1'), what: 'rowAfter' });
  assert.match(s.engine.model().parts[0].blocks.map((b) => b.html).join(''), /rowspan="3"/);
  await s.do({ kind: 'tableEdit', cell: cellOf('B1'), what: 'rowBefore' });
  assert.match(s.engine.model().parts[0].blocks.map((b) => b.html).join(''), /rowspan="3"/);
  // A column inside the wide cell widens it.
  await s.do({ kind: 'tableEdit', cell: cellOf('B1'), what: 'colAfter' });
  assert.match(await shape(), /<w:gridSpan w:val="3"\/>/);
  await save(s.engine);
  await s.do({ kind: 'tableEdit', cell: cellOf('B1'), what: 'colDelete' });
  assert.ok(!(await s.xml()).includes('B1 second'));
  assert.match(await shape(), /<w:gridSpan w:val="2"\/>/);
  await s.do({ kind: 'tableEdit', cell: cellOf('A1'), what: 'colDelete' });
  assert.ok(!(await s.xml()).includes('A3'));
  while (s.steps.length) await s.undo();
  // Deleting the row where a merged cell starts: the next row takes it over.
  await s.do({ kind: 'tableEdit', cell: cellOf('C1'), what: 'rowDelete' });
  const xml = await s.xml();
  assert.ok(!xml.includes('C1') && !/<w:vMerge/.test(xml));
  await s.do({ kind: 'tableEdit', cell: cellOf('C3'), what: 'tableDelete' });
  assert.ok(!(await s.xml()).includes('<w:tbl>'));

  const step = await s.do({ kind: 'tableInsert', at: at(s.engine, 'Plain').to, rows: 2, cols: 3 });
  await s.do(type(step.change.caret, 'cell'));
  assert.equal(cells(s.engine).length, 6);
  await s.do({ kind: 'tableEdit', cell: cells(s.engine)[0], what: 'colBefore' });
  assert.equal(cells(s.engine).length, 8);
  // Deleting everything column by column removes the table.
  for (let i = 0; i < 4; i++) await s.do({ kind: 'tableEdit', cell: cells(s.engine)[0], what: 'colDelete' });
  assert.equal(cells(s.engine).length, 0);
});

test('table whose rows do not start at the same column: rows can change, columns not', async () => {
  const tbl = table([cell(p(t('long'))) + cell(p(t('b'))), `<w:trPr><w:gridBefore w:val="1"/></w:trPr>${cell(p(t('c')))}`], 2);
  const s = session(await open({ body: tbl + p('') }));
  await assert.rejects(async () => s.do({ kind: 'tableEdit', cell: cells(s.engine)[0], what: 'colAfter' }), { code: 'blocked' });
  await s.do({ kind: 'tableEdit', cell: cells(s.engine)[2], what: 'rowAfter' });
  assert.equal((await s.xml()).match(/w:gridBefore/g).length, 2);
});

test('table at the end of a cell or document: a paragraph always follows', async () => {
  const s = session(await open({ bare: true, body: p(t('only')) }));
  await s.do({ kind: 'tableInsert', at: { p: paras(s.engine)[0].id, o: 4 }, rows: 1, cols: 1 });
  assert.match(await s.xml(), /<\/w:tbl><w:p\/?>/);
  const inner = paras(s.engine)[1];
  await s.do(type({ p: inner.id, o: 0 }, 'x'));
  await s.do({ kind: 'tableInsert', at: { p: inner.id, o: 1 }, rows: 1, cols: 2 });
  assert.match(await s.xml(), /<\/w:tbl><w:p(\/|><\/w:p)><\/w:tc>/);
  assert.match(await s.xml('word/styles.xml'), /Table Grid/);
});

test('pictures: insert, resize, alt text, replace, delete; the same picture is stored once', async () => {
  const s = session(await open());
  const { to } = at(s.engine, 'Plain');
  const step = await s.do({ kind: 'pictureInsert', at: to, data: PNG, alt: 'A "new" one' });
  assert.deepEqual(step.change.caret, { p: to.p, o: to.o + 1 });
  await s.do({ kind: 'pictureInsert', at: at(s.engine, 'Header', 'word/header1.xml').to, data: PNG, width: 100 });
  const files = await unzip((await save(s.engine)).bytes);
  assert.deepEqual(Object.keys(files).filter((n) => n.includes('media')), ['word/media/image1.png', 'word/media/image2.png']);
  assert.ok(files['word/_rels/header1.xml.rels']);
  const img = /data-img="([^"]*)" alt="A &quot;new&quot; one"/.exec(paras(s.engine)[1].html);
  assert.equal((await s.engine.read({ kind: 'image', path: img[1] })).data.length, PNG.length);
  assert.equal(await s.engine.read({ kind: 'image', path: 'word/document.xml' }), null);
  await s.do({ kind: 'pictureSet', at: to, width: 72 });
  assert.match(await s.xml(), /<wp:extent cx="914400" cy="457200"\/>/);
  await s.do({ kind: 'pictureSet', at: to, alt: '', data: new Uint8Array(await require('node:fs/promises').readFile(path.join(__dirname, '..', 'samples', 'images', fs.readdirSync(path.join(__dirname, '..', 'samples', 'images')).find((n) => n.endsWith('.png'))))) });
  await save(s.engine);
  await s.do({ kind: 'pictureDelete', at: to });
  await assert.rejects(async () => s.do({ kind: 'pictureInsert', at: to, data: new Uint8Array([1, 2, 3, 4, 5]) }), /PNG, JPEG, GIF or BMP/);
  while (s.steps.length) await s.undo();
  assert.equal((await save(s.engine)).parts.added.length, 0);
});

test('links: add, change, remove, new text', async () => {
  const s = session(await open());
  const w = at(s.engine, 'text with bold');
  await s.do({ kind: 'link', from: w.from, to: w.to, url: 'https://a.example/?x=1&y=2' });
  assert.match(await s.xml('word/_rels/document.xml.rels'), /Target="https:\/\/a.example\/\?x=1&amp;y=2" TargetMode="External"/);
  assert.equal((await s.engine.read({ kind: 'state', from: w.from, to: w.to })).link, 'https://a.example/?x=1&y=2');
  const inside = { p: w.from.p, o: w.from.o + 3 };
  await s.do({ kind: 'link', from: inside, to: inside, url: 'mailto:a@b.example' });
  assert.equal((await s.engine.read({ kind: 'state', from: w.from, to: w.to })).link, 'mailto:a@b.example');
  await s.do({ kind: 'link', from: inside, to: inside, url: null });
  const xml = await s.xml();
  assert.ok(!/w:rStyle w:val="Hyperlink"/.test(xml));
  assert.match(xml, /<w:b\/><\/w:rPr><w:t( xml:space="preserve")?>bold/);
  const end = { p: w.from.p, o: 0 };
  await s.do({ kind: 'link', from: end, to: end, url: 'https://b.example/', text: 'Site' });
  assert.match(paras(s.engine)[1].html, /^<a href="https:\/\/b.example\/">Site<\/a>/);
  for (const url of ['javascript:alert(1)', 'file:///c:/x', 'https://', 'data:text/html,x', 'a b']) await assert.rejects(async () => s.do({ kind: 'link', from: end, to: end, url }), { code: 'invalid' }, url);
});

test('page break, horizontal line, header and footer', async () => {
  const s = session(await open({ bare: true, body: p(t('before after')) }));
  const a = paras(s.engine)[0].id;
  await s.do({ kind: 'pageBreak', at: { p: a, o: 6 } });
  assert.match(await s.xml(), /before<\/w:t><\/w:r><w:r><w:br w:type="page"\/><\/w:r><\/w:p><w:p>/);
  await s.do({ kind: 'line', at: { p: a, o: 0 } });
  assert.match(await s.xml(), /<w:pBdr><w:bottom /);
  const step = await s.do({ kind: 'headerAdd', which: 'header' });
  assert.equal(step.change.allParts.length, 2);
  await s.do(type(step.change.caret, 'My header'));
  await s.do({ kind: 'headerAdd', which: 'footer' });
  assert.match(await s.xml(), /<w:sectPr><w:headerReference w:type="default" r:id="rId1"\/><w:footerReference w:type="default" r:id="rId2"\/>/);
  assert.match(await s.xml('word/header1.xml'), /My header/);
  await assert.rejects(async () => s.do({ kind: 'headerAdd', which: 'header' }), /already/);
  while (s.steps.length) await s.undo();
  assert.equal(s.engine.model().parts.length, 1);
  assert.equal((await save(s.engine)).parts.added.length, 0);
  // With sections: the reference goes into the first one.
  const f = session(await open());
  await f.do({ kind: 'headerAdd', which: 'footer' });
  assert.match(await f.xml(), /End of section one/);
  assert.match(await f.xml(), /<w:sectPr><w:headerReference [^>]*\/><w:footerReference /);
});

test('tracked changes: one, all, rows and paragraph marks', async () => {
  const s = session(await open());
  const x = at(s.engine, 'Tracked: \ufffc');
  await s.do({ kind: 'revision', what: 'accept', at: { p: x.from.p, o: 9 } });
  assert.ok(s.texts().some((y) => y.startsWith('Tracked: new and ')));
  await s.do({ kind: 'revision', what: 'reject' });
  assert.ok(s.texts().some((y) => y === 'Tracked: new and old textshiny'));
  assert.equal(s.engine.model().revisions, 0);
  assert.ok(!/w:(ins|del|rPrChange) /.test(await s.xml()));
  const id = 'w:author="A" w:date="2026-01-01T00:00:00Z"';
  const body =
    p(t('a'), `<w:rPr><w:del w:id="1" ${id}/></w:rPr>`) + p(t('b'), `<w:jc w:val="center"/><w:pPrChange w:id="2" ${id}><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange>`) +
    p(t('c'), `<w:rPr><w:ins w:id="3" ${id}/></w:rPr>`) + p(t('d')) +
    table([cell(p(t('r1')))], 1).replace('<w:tr>', `<w:tr><w:trPr><w:ins w:id="4" ${id}/></w:trPr>`) + p(t('e'));
  const all = session(await open({ body }));
  await all.do({ kind: 'revision', what: 'accept' });
  assert.deepEqual(all.texts(), ['ab', 'c', 'd', 'r1', 'e']);
  await all.undo();
  await all.do({ kind: 'revision', what: 'reject' });
  assert.deepEqual(all.texts(), ['a', 'b', 'cd', 'e']);
  assert.match(await all.xml(), /<w:jc w:val="right"\/><\/w:pPr><w:r><w:t[^>]*>b/);
  assert.equal(all.engine.model().revisions, 0);
});

test('files that stay view-only', async () => {
  const no = (o, re) => assert.rejects(open(o), (err) => err.name === 'EngineRefusal' && err.code === 'blocked' && re.test(err.message), String(re));
  await no(new Uint8Array(0), /empty/);
  await no(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0]), /password/);
  await no(new Uint8Array(Buffer.from('hello')), /zip/);
  await no({ parts: { '_xmlsignatures/sig1.xml': '<a/>' } }, /signed/);
  await no({ parts: { 'word/vbaProject.bin': 'x' } }, /macros/);
  await no({ settings: '<w:documentProtection w:edit="readOnly" w:enforcement="1"/>' }, /protected/);
  await open({ settings: '<w:documentProtection w:edit="readOnly" w:enforcement="0"/><w:trackRevisions/>' });
  await no({ body: '<w:p><w:r></w:p>' }, /damaged/);
  await no({ parts: { 'word/document.xml': `${HEAD}<!DOCTYPE x [<!ENTITY a "b">]><w:document ${NS}><w:body><w:p/></w:body></w:document>` } }, /document type/);
  await no({ parts: { 'word/document.xml': `${HEAD}<document xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><body><p/></body></document>` } }, /unusual/);
  await no({ parts: { 'word/document.xml': `${HEAD}<w:document ${NS}><w:body>${'<w:customXml>'.repeat(300)}${'</w:customXml>'.repeat(300)}</w:body></w:document>` } }, /too deep/);
  await no({ parts: { 'word/document.xml': Buffer.from([0xff, 0xfe, 0x3c, 0]) } }, /UTF-8/);
});

/** The document with one part changed. */
async function patched(bytes, edits) {
  const zip = await JSZip.loadAsync(bytes);
  for (const [name, change] of Object.entries(edits)) zip.file(name, change(zip.file(name) ? await zip.file(name).async('string') : ''));
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

test('files that stay view-only: a part that names another encoding', async () => {
  for (const name of ['ISO-8859-1', 'us-ascii', 'windows-1252']) {
    const bytes = await patched(await makeDocx({ body: p(t('Hello')) }), { 'word/document.xml': (x) => x.replace('encoding="UTF-8"', `encoding="${name}"`) });
    await assert.rejects(open(bytes), { name: 'EngineRefusal', code: 'blocked', message: /UTF-8/ }, name);
  }
  await open(await patched(await makeDocx({ body: p(t('Hello')) }), { 'word/document.xml': (x) => x.replace('encoding="UTF-8"', "encoding='utf-8'") }));
  await open(await patched(await makeDocx({ body: p(t('Hello')) }), { 'word/document.xml': (x) => x.replace(/^<\?xml[^>]*\?>/, '') }));
});

test('files that stay view-only: the limit is for all parts together, and never stops a save', async () => {
  const headers = (n, paras) => {
    const ids = Array.from({ length: n }, (_, i) => i);
    return makeDocx({
      body: ids.map((i) => p('', `<w:sectPr><w:headerReference w:type="default" r:id="h${i}"/></w:sectPr>`)).join('') + p(t('x')),
      parts: Object.fromEntries(ids.map((i) => [`word/h${i}.xml`, `<w:hdr ${NS}>${'<w:p/>'.repeat(paras)}</w:hdr>`])),
    }).then((b) => patched(b, { 'word/_rels/document.xml.rels': (x) => x.replace('</Relationships>', ids.map((i) => `<Relationship Id="h${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="h${i}.xml"/>`).join('') + '</Relationships>') }));
  };
  await assert.rejects(open(await headers(20, 60_000)), { name: 'EngineRefusal', code: 'blocked', message: /too large/ });
  await open(await headers(3, 1000));
  // Just under the limit: an edit takes the document over it, and it can still be saved.
  const s = await open({ bare: true, body: p('<w:r/>'.repeat(999_960)) + p(t('x')) });
  const id = paras(s).at(-1).id;
  await s.apply(s.parse(type({ p: id, o: 0 }, 'line\n'.repeat(40))));
  const snap = s.snapshot();
  const built = await snap.build(RUN);
  await snap.verify(built.bytes, RUN);
  await assert.rejects(open(built.bytes), /too large/);
});

test('format: the font of Chinese, Japanese and Korean text', async () => {
  const s = session(await open({ body: p(t('\u65e5\u672c\u8a9e')) + p(t('Mix \ud55c\uad6d', '<w:rFonts w:eastAsiaTheme="minorEastAsia"/>')) + p(t('Latin')) }));
  const font = async (text) => (await s.engine.read({ kind: 'state', from: at(s.engine, text).from, to: at(s.engine, text).to })).font;
  for (const text of ['\u65e5\u672c\u8a9e', 'Mix \ud55c\uad6d', 'Latin']) {
    const { from, to } = at(s.engine, text);
    await s.do({ kind: 'format', from, to, set: { font: 'Yu Gothic' } });
    assert.equal(await font(text), 'Yu Gothic');
  }
  assert.deepEqual((await s.xml()).match(/<w:rFonts[^>]*>/g), [
    '<w:rFonts w:ascii="Yu Gothic" w:hAnsi="Yu Gothic" w:cs="Yu Gothic" w:eastAsia="Yu Gothic"/>',
    '<w:rFonts w:ascii="Yu Gothic" w:hAnsi="Yu Gothic" w:cs="Yu Gothic" w:eastAsia="Yu Gothic"/>',
    '<w:rFonts w:ascii="Yu Gothic" w:hAnsi="Yu Gothic" w:cs="Yu Gothic"/>',
  ]);
  // The font shown is the one Word uses for these letters.
  const e = session(await open({ body: p(t('\u65e5\u672c and', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="MS Mincho"/>')) }));
  const { from } = at(e.engine, '\u65e5\u672c and');
  const read = async (a, b) => (await e.engine.read({ kind: 'state', from: { p: from.p, o: a }, to: { p: from.p, o: b } })).font;
  assert.deepEqual([await read(0, 2), await read(3, 6), await read(0, 6)], ['MS Mincho', 'Arial', null]);
  assert.match(paras(e.engine)[0].html, /font-family:'Arial','MS Mincho'/);
  // Typed with a font chosen before.
  await e.do({ kind: 'text', from, to: from, text: '\u4e2d', format: { font: 'SimSun' } });
  assert.match(await e.xml(), /w:eastAsia="SimSun" w:cs="SimSun"\/><\/w:rPr><w:t>\u4e2d</);
});

test('format: bold of a table style can be turned off', async () => {
  const styled = await patched(await makeDocx({ body: table([cell(p(t('Head')))], 1) + p(t('Out')) }), { 'word/styles.xml': (x) => x.replace('w:styleId="TableGrid"><w:name w:val="Table Grid"/>', '$&<w:rPr><w:b/></w:rPr>') });
  const s = session(await open(styled));
  for (const text of ['Head', 'Out']) {
    const { from, to } = at(s.engine, text);
    await s.do({ kind: 'format', from, to, set: { bold: true } });
    await s.do({ kind: 'format', from, to, set: { bold: false } });
  }
  const xml = await s.xml();
  assert.match(xml, /<w:b w:val="0"\/><w:bCs w:val="0"\/><\/w:rPr><w:t[^>]*>Head/);
  assert.match(xml, /<w:r><w:t[^>]*>Out/);
});

test('header and footer in a document without section settings', async () => {
  for (const which of ['header', 'footer']) {
    const s = session(await open({ body: p(t('a')) + p(t('b')), sect: '' }));
    await s.do({ kind: 'headerAdd', which });
    assert.match(await s.xml(), new RegExp(`b</w:t></w:r></w:p><w:sectPr><w:${which}Reference w:type="default" r:id="[^"]+"/></w:sectPr></w:body>`));
    await s.undo();
    assert.equal((await save(s.engine)).parts.changed.length, 0);
  }
});

test('replace all: thousands of matches in one paragraph, marks and formats stay in place', async () => {
  const s = session(await open({ body: p(t('ab '.repeat(40_000))) }));
  const start = performance.now();
  await s.do({ kind: 'replaceAll', find: 'a', replace: 'zz' });
  assert.ok(performance.now() - start < 8000); // (59 s before)
  assert.equal(s.texts()[0], 'zzb '.repeat(40_000));
  const body = p(`${t('xa')}<w:bookmarkStart w:id="5" w:name="m"/>${t('a', '<w:b/>')}<w:bookmarkEnd w:id="5"/>${t('ba', '<w:i/>')}<w:hyperlink r:id="rIdLink">${t('aab')}</w:hyperlink>${t('end a')}`);
  const m = session(await open({ body }));
  const step = await m.do({ kind: 'replaceAll', find: 'a', replace: 'QQ' });
  assert.equal(m.texts()[0], 'xQQQQbQQQQQQbend QQ');
  assert.deepEqual(step.change.caret, { p: paras(m.engine)[0].id, o: 19 });
  assert.match(await m.xml(), /xQQ<\/w:t><\/w:r><w:bookmarkStart[^>]*><w:r><w:rPr><w:b\/><\/w:rPr><w:t>QQ<\/w:t><\/w:r><w:bookmarkEnd[^>]*><w:r><w:rPr><w:i\/><\/w:rPr><w:t>bQQ<\/w:t><\/w:r><w:hyperlink r:id="rIdLink"><w:r><w:t>QQQQb<\/w:t>/);
  await m.do({ kind: 'replaceAll', find: 'QQ', replace: '' });
  assert.equal(m.texts()[0], 'xbbend ');
  assert.match(await m.xml(), /<w:bookmarkStart[^>]*><w:bookmarkEnd/);
});

test('a copied or cut picture is pasted as it was, also into a header', async () => {
  const s = session(await open());
  const { to } = at(s.engine, 'Picture: ');
  const clip = await s.engine.read({ kind: 'pictureCopy', at: to });
  await s.do({ kind: 'text', from: to, to: { p: to.p, o: to.o + 1 }, text: '' });
  const plain = at(s.engine, 'Plain').to;
  const step = await s.do({ kind: 'picturePaste', at: plain, clip });
  assert.deepEqual(step.change.caret, { p: plain.p, o: plain.o + 1 });
  assert.match(paras(s.engine)[1].html, /<img data-len="1" data-obj="image" data-img="word\/media\/image1.png" alt="A small picture" width="100" height="50">/);
  const head = at(s.engine, 'Header', 'word/header1.xml').to;
  await s.do({ kind: 'picturePaste', at: head, clip });
  const { bytes, parts } = await save(s.engine);
  const files = await unzip(bytes);
  assert.deepEqual(parts.added, ['word/_rels/header1.xml.rels']);
  assert.match(files['word/_rels/header1.xml.rels'].toString(), /Target="\/word\/media\/image1.png"/);
  const ids = Array.from(files['word/document.xml'].toString().matchAll(/<wp:docPr id="(\d+)"/g), (x) => x[1]);
  assert.equal(new Set(ids).size, ids.length);
  while (s.steps.length) await s.undo();
  assert.equal((await save(s.engine)).parts.changed.length, 0);
  // A header without the prefixes of the picture.
  const e = session(await open(await patched(await makeDocx(), { 'word/header1.xml': () => `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${p(t('Header'))}</w:hdr>` })));
  const no = await e.engine.read({ kind: 'pictureCopy', at: at(e.engine, 'Picture: ').to });
  await e.do({ kind: 'picturePaste', at: at(e.engine, 'Header', 'word/header1.xml').to, clip: no });
  await save(e.engine);
  // The picture came with an edit that is undone.
  const u = session(await open({ body: p(t('One')) }));
  const one = at(u.engine, 'One').to;
  await u.do({ kind: 'pictureInsert', at: one, data: Buffer.concat([PNG, Buffer.from('x')]) });
  const gone = await u.engine.read({ kind: 'pictureCopy', at: one });
  await u.undo();
  await assert.rejects(async () => u.do({ kind: 'picturePaste', at: one, clip: gone }), { code: 'blocked', message: /Copy it again/ });
  await assert.rejects(async () => u.do({ kind: 'picturePaste', at: one, clip: 99 }), { code: 'blocked' });
  await assert.rejects(async () => u.engine.read({ kind: 'pictureCopy', at: { p: one.p, o: 0 } }), { name: 'EngineRefusal' });
});

test('the undo of a format has no caret: the page keeps its selection', async () => {
  const s = session(await open());
  const { from, to, para } = at(s.engine, 'Plain');
  for (const op of [{ kind: 'format', from, to, set: { bold: true } }, { kind: 'para', ps: [para.id], set: { align: 'center' } }, { kind: 'list', ps: [para.id], list: 'bullet' }]) {
    const step = await s.engine.apply(s.engine.parse(op));
    assert.deepEqual([step.change.caret, (await s.engine.undo(step)).caret], [undefined, undefined], op.kind);
  }
  assert.deepEqual((await s.engine.undo(await s.engine.apply(s.engine.parse(type(to, 'x'))))).caret, to);
});

test('bad ops are refused and change nothing', async () => {
  const s = session(await open());
  const id = paras(s.engine)[1].id;
  const ok = { p: id, o: 0 };
  for (const op of [
    { kind: 'nothing' }, { kind: 'text', from: ok, to: ok }, { kind: 'text', from: { p: id, o: -1 }, to: ok, text: 'a' }, { kind: 'text', from: { p: id, o: 1e6 }, to: { p: id, o: 1e6 }, text: 'a' },
    { kind: 'text', from: { p: 9999, o: 0 }, to: ok, text: 'a' }, { kind: 'text', from: { p: id, o: 3 }, to: ok, text: 'a' }, { kind: 'format', from: ok, to: ok, set: { color: 'red' } },
    { kind: 'format', from: ok, to: ok, set: { size: 0 } }, { kind: 'format', from: ok, to: ok, set: { font: 'a"b' } }, { kind: 'para', ps: [], set: {} }, { kind: 'para', ps: [id], set: { style: 'nope' } },
    { kind: 'list', ps: [id], list: 'x' }, { kind: 'replaceAll', find: '', replace: 'x' }, { kind: 'tableInsert', at: ok, rows: 0, cols: 1 }, { kind: 'tableEdit', cell: id, what: 'rowAfter' },
    { kind: 'pictureSet', at: ok, width: 10 }, { kind: 'revision', what: 'accept', at: ok },
  ]) await assert.rejects(async () => s.do(op), { name: 'EngineRefusal', code: 'invalid' }, JSON.stringify(op));
  // An offset inside an emoji.
  const emo = at(s.engine, '\ud83c\udf89');
  await assert.rejects(async () => s.do(type({ p: emo.from.p, o: emo.from.o + 1 }, 'x')), { code: 'invalid' });
  assert.equal((await save(s.engine)).parts.changed.length, 0);
});

test('a snapshot does not change with later edits', async () => {
  const s = session(await open());
  const { to } = at(s.engine, 'Plain');
  await s.do(type(to, ' ONE'));
  const snap = s.engine.snapshot();
  await s.do(type(to, ' TWO'));
  const built = await snap.build(RUN);
  await snap.verify(built.bytes, RUN);
  const xml = (await unzip(built.bytes))['word/document.xml'].toString();
  assert.ok(xml.includes('ONE') && !xml.includes('TWO'));
  await assert.rejects(s.engine.snapshot().verify(built.bytes, RUN));
});

// ----- fuzz -----

function rng(seed) {
  let a = seed >>> 0;
  const next = () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let x = Math.imul(a ^ (a >>> 15), 1 | a);
    x = (x + Math.imul(x ^ (x >>> 7), 61 | x)) ^ x;
    return ((x ^ (x >>> 14)) >>> 0) / 4294967296;
  };
  return { int: (n) => Math.floor(next() * n), pick: (list) => list[Math.floor(next() * list.length)], chance: (x) => next() < x };
}

function randomOp(engine, r) {
  const parts = engine.model().parts;
  const list = paras(engine, r.pick(parts).part);
  const i = r.int(list.length);
  const a = list[i];
  const b = r.chance(0.7) ? a : list[Math.min(list.length - 1, i + r.int(4))];
  const from = { p: a.id, o: r.int(a.n + 1) };
  let to = { p: b.id, o: r.int(b.n + 1) };
  if (a === b && to.o < from.o) to = from;
  const ps = list.slice(i, i + 1 + r.int(3)).map((x) => x.id);
  const text = r.pick(['x', 'Hello ', ' & <b>', '\n', '\n', 'a\nb\n', '\t', 'one\vtwo', '\u05d0\u05d1', '\ud83d\ude00', ' ', '', '']);
  const tcs = cells(engine);
  switch (r.int(16)) {
    case 0: case 1: case 2: case 3: return { kind: 'text', from, to: r.chance(0.5) ? from : to, text, ...(r.chance(0.2) ? { format: { bold: r.chance(0.5), size: 9 } } : {}) };
    case 4: return { kind: 'text', from, to, text: '' };
    case 5: case 6: return { kind: 'format', from, to, set: r.pick([{ bold: true }, { bold: false }, { italic: true, color: '112233' }, { underline: r.chance(0.5) }, { size: 14, font: 'Arial' }, { highlight: 'cyan' }, { strike: true, vert: 'sub' }, { color: null, highlight: null, size: null, font: null, vert: null }]) };
    case 7: return { kind: 'format', from, to, clear: true };
    case 8: return { kind: 'para', ps, set: r.pick([{ style: 'heading2' }, { style: 'normal' }, { style: 'quote' }, { align: 'center' }, { align: null }, { indentBy: 1 }, { indentBy: -1 }, { before: 6, after: 0, line: 2 }]) };
    case 9: return { kind: 'list', ps, list: r.pick(['bullet', 'number', 'none']), ...(r.chance(0.3) ? { start: r.pick(['new', 'continue']) } : {}) };
    case 10: return { kind: 'replaceAll', find: r.pick(['e', 'text', 'one', ' ']), replace: r.pick(['', 'E', 'long text']) };
    case 11: return tcs.length && r.chance(0.8) ? { kind: 'tableEdit', cell: r.pick(tcs), what: r.pick(['rowBefore', 'rowAfter', 'rowDelete', 'colBefore', 'colAfter', 'colDelete', 'tableDelete']) } : { kind: 'tableInsert', at: from, rows: 1 + r.int(3), cols: 1 + r.int(3) };
    case 12: return { kind: 'pictureInsert', at: from, data: PNG, width: 10 + r.int(100) };
    case 13: return { kind: 'link', from, to, url: r.pick([null, 'https://example.com/', '#between']) };
    case 14: return r.pick([{ kind: 'pageBreak', at: from }, { kind: 'line', at: from }]);
    default: return r.pick([{ kind: 'headerAdd', which: 'footer' }, { kind: 'headerAdd', which: 'header' }, { kind: 'revision', what: r.pick(['accept', 'reject']) }]);
  }
}

/** Every mark that must never get lost: how often it is in the XML. */
const KEEP = ['w:fldCharType="begin"', 'w:fldCharType="end"', '<w:sdt>', '<m:oMath>', '<w:footnoteReference', '<mc:AlternateContent>', '<w:commentReference', '<w:sectPr>'];

/** Bookmarks, comments and permissions that start and end at the edges of paragraphs, also over several of them. */
const MARKS = (() => {
  const start = (id, kind) => (kind === 'bookmark' ? `<w:bookmarkStart w:id="${id}" w:name="b${id}"/>` : `<w:${kind}Start w:id="${id}"/>`);
  const end = (id, kind) => `<w:${kind}End w:id="${id}"/>${kind === 'commentRange' ? `<w:r><w:commentReference w:id="7"/></w:r>` : ''}`; // (the fixture has the comment 7)
  const [b, c, m] = ['bookmark', 'commentRange', 'perm'];
  return p(start(50, b) + start(51, c) + t('One text') + end(51, c) + end(50, b))
    + p(start(52, b) + start(53, m) + t('two ') + start(54, c) + t('words', '<w:b/>') + end(53, m))
    + p(end(52, b) + t('three') + start(55, b) + end(55, b))
    + p(end(54, c) + start(56, b))
    + p(t('four one') + end(56, b) + start(57, c))
    + p(t('five') + end(57, c));
})();
const marksOf = (xml) => [...xml.matchAll(/<w:(bookmark|commentRange|perm|commentReference)(Start|End|) [^>]*?w:id="(\d+)"/g)].map((m) => `${m[3]} ${m[1]} ${m[2]}`);

async function fuzz(base, seed, count, out) {
  const r = rng(seed);
  const s = session(await open(base));
  const first = await s.xml();
  const kept = (xml) => KEEP.map((k) => xml.split(k).length - (k === '<w:sectPr>' && !xml.includes(k) ? 0 : 1));
  let done = 0;
  const log = [];
  try {
    for (let i = 0; i < count; i++) {
      const op = randomOp(s.engine, r);
      log.push(op);
      let step = null;
      try {
        step = await s.do(op);
      } catch (err) {
        if (err.name !== 'EngineRefusal') throw err;
      }
      if (step) done++;
      if (r.chance(0.1) && s.steps.length) {
        const back = await s.undo();
        if (r.chance(0.7)) await s.redo(back);
      }
      assert.deepEqual(s.view, structuredClone(s.engine.model()), 'the page and the engine show the same');
      for (const x of paras(s.engine)) assert.equal(x.text.length, x.n, 'offsets fit the shown text');
    }
    const built = await save(s.engine);
    const xml = (await unzip(built.bytes))[Object.keys(await unzip(built.bytes)).find((n) => /word\/document\.xml$/.test(n))].toString();
    assert.deepEqual(kept(xml).slice(0, 7), kept(first).slice(0, 7), 'protected content is complete');
    const open = new Set();
    for (const m of xml.matchAll(/<w:bookmark(Start|End) [^>]*?w:id="(\d+)"/g)) assert.ok(m[1] === 'Start' ? open.size < open.add(m[2]).size : open.delete(m[2]), `bookmark ${m[2]} is a pair`);
    assert.equal(open.size, 0, 'every bookmark ends');
    if (first.includes(MARKS)) {
      const marks = marksOf(xml);
      assert.deepEqual([...marks].sort(), marksOf(first).sort(), 'no mark is lost or doubled');
      for (const m of marks) if (m.endsWith('Start')) assert.ok(marks.indexOf(m) < marks.indexOf(m.replace('Start', 'End')), `${m} is before its end`);
    }
    await renderDocx(new Uint8Array(built.bytes));
    if (out) {
      fs.writeFileSync(path.join(out, `fuzz-${seed}.docx`), built.bytes);
      fs.writeFileSync(path.join(out, `fuzz-${seed}.docx.json`), JSON.stringify(paras(s.engine).map((x) => ({ text: x.text, label: /data-label="([^"]*)"/.exec(x.attrs)?.[1] }))));
    }
    await checkEngineBuild('docx', base, built); // everything the save did not name is the same stored bytes
    const undone = [];
    while (s.steps.length) undone.push(await s.undo());
    const clean = await save(s.engine);
    assert.equal(clean.bytes, base, 'undo of everything gives the same file');
    while (undone.length) await s.redo(undone.pop());
    assert.ok(Buffer.from((await save(s.engine)).bytes).equals(Buffer.from(built.bytes)), 'redo of everything gives the same file again');
  } catch (err) {
    err.message = `seed ${seed}, op ${log.length} ${JSON.stringify(log[log.length - 1], (k, v) => (v?.type === 'Buffer' ? '<png>' : v))}: ${err.message}`;
    throw err;
  }
  return done;
}

test('fuzz: random edits, undo all, redo all', async () => {
  const runs = Number(process.env.FS_DOCX_FUZZ ?? 16);
  const seed = Number(process.env.FS_DOCX_SEED ?? 1);
  const files = [await makeDocx(), SAMPLE, await makeDocx({ bare: true, body: p(t('One')) + li('no list', 9) + p(field('DATE', t('today'))) }), await makeDocx({ body: MARKS }), ...(process.env.FS_DOCX_FILES ?? '').split(';').filter(Boolean).map((f) => new Uint8Array(fs.readFileSync(f)))];
  let done = 0;
  for (let i = 0; i < runs; i++) done += await fuzz(files[i % files.length], seed + i, 30, process.env.FS_DOCX_OUT);
  assert.ok(done > runs * 10, `${done} edits were made`);
});
