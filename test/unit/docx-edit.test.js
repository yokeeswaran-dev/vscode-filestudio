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

// ----- cells, format painter, case, comments -----

/** The document with a table; `c` = the address in the paragraph with a text, `area` = from one text to another. */
async function withTable(rows, cols, rest = p('')) {
  const s = session(await open({ body: table(rows, cols) + rest }));
  const c = (text) => at(s.engine, text).from;
  return Object.assign(s, { c, area: (a, b = a) => ({ from: c(a), to: at(s.engine, b).to }), tbl: async () => (await s.xml()).match(/<w:tbl>.*<\/w:tbl>/s)[0] });
}
const letters = (from, rows, cols) => Array.from({ length: rows }, (_, y) => Array.from({ length: cols }, (_x, x) => cell(p(t(`${String.fromCharCode(from.charCodeAt(0) + x)}${y + 1}`)))).join(''));
/** Every row covers the whole grid, every w:tc ends with a paragraph, every merged part has a start above it. */
function checkTable(xml, cols) {
  let above = [];
  for (const [, row] of xml.matchAll(/<w:tr>(.*?)<\/w:tr>/gs)) {
    const now = [];
    let x = 0;
    for (const [, tc] of row.matchAll(/<w:tc>(.*?)<\/w:tc>/gs)) {
      const span = Number(/<w:gridSpan w:val="(\d+)"/.exec(tc)?.[1] ?? 1);
      const merge = /<w:vMerge(?: w:val="(\w+)")?\/>/.exec(tc);
      if (merge) now.push(`${x}+${span}`);
      if (merge && merge[1] !== 'restart') assert.ok(above.includes(`${x}+${span}`), 'a merged part continues the cell above');
      assert.match(tc, /<\/w:p>$|<w:p\/>$/);
      x += span;
    }
    assert.equal(x, cols);
    above = now;
  }
  assert.equal(xml.match(/<w:gridCol /g).length, cols);
}

test('merge cells: all content is kept, in reading order; undo gives the same file', async () => {
  const s = await withTable(letters('A', 3, 3), 3);
  assert.deepEqual((await s.engine.read({ kind: 'state', ...s.area('A1', 'B2') })).cells, { ids: [...cells(s.engine).slice(0, 2), ...cells(s.engine).slice(3, 5)], rows: 2, cols: 2, fill: '' });
  const before = await s.xml();
  const step = await s.do({ kind: 'cellMerge', ...s.area('A1', 'B2') });
  assert.equal(step.label, 'Merge Cells');
  assert.equal(step.change.caret.p, paras(s.engine)[0].id);
  assert.deepEqual(s.texts(), ['A1', 'B1', 'A2', 'B2', 'C1', 'C2', 'A3', 'B3', 'C3', '']);
  let xml = await s.tbl();
  checkTable(xml, 3);
  assert.match(xml, /<w:tcW w:w="4000" w:type="dxa"\/><w:gridSpan w:val="2"\/><w:vMerge w:val="restart"\/>/);
  assert.match(s.engine.model().parts[0].blocks[0].html, /colspan="2" rowspan="2"|rowspan="2" colspan="2"/);
  // A part of the block with a cell outside: the whole block grows.
  await s.do({ kind: 'cellMerge', ...s.area('B1', 'C1') });
  xml = await s.tbl();
  checkTable(xml, 3);
  assert.deepEqual(s.texts(), ['A1', 'B1', 'A2', 'B2', 'C1', 'C2', 'A3', 'B3', 'C3', '']);
  await s.undo();
  await s.undo();
  assert.equal(await s.xml() ?? before, before);
  assert.equal((await save(s.engine)).parts.changed.length, 0);
  await assert.rejects(s.do({ kind: 'cellMerge', ...s.area('A1') }), { code: 'invalid' });
});

test('merge cells: empty cells give no empty lines, a nested table and hidden text of a merged part stay', async () => {
  const rows = [cell(p('')) + cell(table([cell(p(t('inner')))], 1) + p('')) + cell(p(t('x')), '<w:vMerge w:val="restart"/>'), cell(p('')) + cell(p('')) + cell(p(t('hidden')), '<w:vMerge/>')];
  const s = await withTable(rows, 3);
  const [first] = paras(s.engine);
  await s.do({ kind: 'cellMerge', from: { p: first.id, o: 0 }, to: at(s.engine, 'x').to });
  const xml = await s.tbl();
  assert.ok(xml.includes('hidden'));
  assert.deepEqual(s.texts(), ['inner', '', 'x', 'hidden', '']);
  await save(s.engine);
});

test('merge cells: refused when a field or a bookmark would break, and in tracked tables', async () => {
  const begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>';
  const cases = [
    [cell(p(t('A1') + begin)) + cell(p(t('B1') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'))],
    [cell(p(t('A1'))) + cell(p(t('B1')), '<w:cellIns w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/>')],
    [cell(p('<w:bookmarkEnd w:id="5"/>')) + cell(p(t('B1')))],
  ];
  for (const rows of cases.slice(0, 2)) {
    const s = await withTable(rows, 2);
    await assert.rejects(s.do({ kind: 'cellMerge', from: { p: paras(s.engine)[0].id, o: 0 }, to: { p: paras(s.engine)[1].id, o: 1 } }), { code: 'blocked' });
    assert.equal((await save(s.engine)).parts.changed.length, 0);
  }
  // A bookmark from A2 to B1: the order of its ends changes.
  const s = await withTable([cell(p(t('A1'))) + cell(p(`<w:bookmarkStart w:id="5" w:name="x"/>${t('B1')}`)), cell(p(`${t('A2')}<w:bookmarkEnd w:id="5"/>`)) + cell(p(t('B2')))], 2);
  await s.do({ kind: 'cellMerge', ...s.area('A1', 'B2') });
  await save(s.engine);
});

test('split a cell: into columns and rows, more or fewer than the merged cell has', async () => {
  const s = await withTable(letters('A', 2, 2), 2);
  await s.do({ kind: 'cellSplit', ...s.area('A1'), rows: 2, cols: 3 });
  checkTable(await s.tbl(), 4);
  assert.equal((await s.tbl()).match(/<w:tr>/g).length, 3);
  assert.deepEqual(s.texts(), ['A1', '', '', 'B1', '', '', '', 'A2', 'B2', '']);
  assert.equal([...(await s.tbl()).matchAll(/<w:gridCol w:w="(\d+)"/g)].reduce((n, m) => n + Number(m[1]), 0), 4000);
  await save(s.engine);
  await s.undo();
  assert.equal((await save(s.engine)).parts.changed.length, 0);

  // A merged cell goes back into its parts.
  await s.do({ kind: 'cellMerge', ...s.area('A1', 'B2') });
  await s.do({ kind: 'cellSplit', ...s.area('A1'), rows: 2, cols: 2 });
  checkTable(await s.tbl(), 2);
  assert.ok(!/vMerge|gridSpan/.test(await s.tbl()));
  assert.deepEqual(s.texts(), ['A1', 'B1', 'A2', 'B2', '', '', '', '']);
  await s.undo();
  await s.do({ kind: 'cellSplit', ...s.area('A1'), rows: 1, cols: 2 });
  checkTable(await s.tbl(), 2);
  assert.equal((await s.tbl()).match(/<w:vMerge w:val="restart"\/>/g).length, 2);
  await s.undo();
  await s.do({ kind: 'cellSplit', ...s.area('A1'), rows: 3, cols: 1 });
  checkTable(await s.tbl(), 2);
  assert.equal((await s.tbl()).match(/<w:tr>/g).length, 3);
  await assert.rejects(s.do({ kind: 'cellSplit', ...s.area('A1'), rows: 1, cols: 1 }), { code: 'invalid' });
  while (s.steps.length) await s.undo();
  await assert.rejects(s.do({ kind: 'cellSplit', ...s.area('A1', 'B1'), rows: 1, cols: 2 }), { code: 'invalid' });
});

test('cell colour: set, shown, none; the order in w:tcPr', async () => {
  const s = await withTable([cell(p(t('A1')), '<w:vAlign w:val="center"/>') + cell(p(t('B1')))], 2);
  await s.do({ kind: 'cellShade', ...s.area('A1', 'B1'), fill: '#1f3864' });
  assert.match(await s.tbl(), /<w:shd w:val="clear" w:color="auto" w:fill="1F3864"\/><w:vAlign/);
  assert.match(s.engine.model().parts[0].blocks[0].html, /class="docx-fill docx-fill-dark"[^>]*background-color:#1F3864/);
  assert.equal((await s.engine.read({ kind: 'state', ...s.area('A1') })).cells.fill, '1F3864');
  await save(s.engine);
  await s.do({ kind: 'cellShade', ...s.area('A1'), fill: null });
  assert.equal((await s.engine.read({ kind: 'state', ...s.area('A1') })).cells.fill, '');
  assert.equal((await s.engine.read({ kind: 'state', ...s.area('A1', 'B1') })).cells.fill, null);
  assert.equal(await s.do({ kind: 'cellShade', ...s.area('A1'), fill: null }), null);
});

test('borders: both sides of a line, the order in w:tcBorders, none', async () => {
  const s = await withTable(letters('A', 3, 3), 3);
  const of = async (text) => {
    const tc = (await s.tbl()).match(/<w:tc>.*?<\/w:tc>/gs).find((x) => x.includes(`>${text}<`));
    return [...(/<w:tcBorders>(.*?)<\/w:tcBorders>/.exec(tc)?.[1] ?? '').matchAll(/<w:(\w+) w:val="(\w+)"/g)].map((m) => `${m[1]} ${m[2]}`).join();
  };
  await s.do({ kind: 'cellBorders', ...s.area('B2'), sides: 'outside', line: { size: 3, color: '#C00000' } });
  assert.equal(await of('B2'), 'top single,left single,bottom single,right single');
  assert.equal(await of('A2'), 'right single');
  assert.equal(await of('B1'), 'bottom single');
  assert.equal(await of('B3'), 'top single');
  assert.equal(await of('C2'), 'left single');
  assert.equal(await of('A1'), '');
  assert.match(await s.tbl(), /<w:top w:val="single" w:sz="24" w:space="0" w:color="C00000"\/>/);
  assert.match(s.engine.model().parts[0].blocks[0].html, /border-top-width:4px;border-top-color:#C00000/);
  await save(s.engine);
  await s.undo();
  await s.do({ kind: 'cellBorders', ...s.area('A1', 'B2'), sides: 'inside', line: null });
  assert.equal(await of('A1'), 'bottom nil,right nil');
  assert.equal(await of('B2'), 'top nil,left nil');
  assert.match(s.engine.model().parts[0].blocks[0].html, /data-none="rb"/);
  await s.do({ kind: 'cellBorders', ...s.area('A1', 'C3'), sides: 'bottom', line: { size: 0.5, color: null } });
  assert.equal(await of('C3'), 'bottom single');
  assert.equal(await of('C2'), '');
  await save(s.engine);
});

test('superscript of a style can be turned off', async () => {
  const s = session(await open());
  const { from, to } = at(s.engine, 'Plain');
  await s.do({ kind: 'format', from, to, set: { vert: 'super' } });
  assert.match(await s.xml(), /<w:vertAlign w:val="superscript"\/><\/w:rPr><w:t[^>]*>Plain/);
  await s.do({ kind: 'format', from, to, set: { vert: 'sub' } });
  assert.match(await s.xml(), /<w:vertAlign w:val="subscript"\/><\/w:rPr><w:t[^>]*>Plain/);
  await s.do({ kind: 'format', from, to, set: { vert: null } });
  assert.ok(!(await s.xml()).includes('subscript'));
});

test('format painter: letters, a whole paragraph, a link, an old copy', async () => {
  const s = session(await open());
  const copy = (r) => s.engine.read({ kind: 'formatCopy', from: r.from, to: r.to });
  const look = (text, r = at(s.engine, text)) => s.engine.read({ kind: 'state', from: r.from, to: r.to });
  // Letters: only the look of the letters.
  let brush = await copy(at(s.engine, 'red 14pt'));
  await s.do({ kind: 'formatPaste', brush, ...at(s.engine, 'commented') });
  let now = await look('commented');
  assert.deepEqual([now.size, now.color, now.bold], [14, 'FF0000', false]);
  assert.equal(now.style, 'normal');
  assert.match(await s.xml(), /<w:commentRangeStart w:id="7"\/><w:r><w:rPr><w:color w:val="FF0000"\/><w:sz w:val="28"\/>/);
  // From a caret in a heading: the paragraph too, and a word painted from it alone gets the look of the heading.
  const head = at(s.engine, 'heading').from;
  brush = await copy({ from: head, to: head });
  await s.do({ kind: 'formatPaste', brush, ...at(s.engine, 'Pretty') });
  now = await look('Pretty');
  assert.deepEqual([now.style, now.bold, now.size], ['normal', true, 16]);
  await s.do({ kind: 'formatPaste', brush, ...at(s.engine, 'Pretty'), click: true });
  now = await look('printed');
  assert.deepEqual([now.style, now.bold, now.size], ['heading1', true, 16]);
  // The section break and the text of the target stay.
  await s.do({ kind: 'formatPaste', brush, ...at(s.engine, 'End of section one.') });
  assert.equal(((await s.xml()).match(/<w:sectPr>/g) ?? []).length, 2);
  // Bold of the heading is taken away by a plain copy.
  brush = await copy(at(s.engine, 'words'));
  await s.do({ kind: 'formatPaste', brush, ...at(s.engine, 'heading') });
  now = await look('heading');
  assert.deepEqual([now.style, now.bold, now.size, now.color], ['heading1', false, 11, '']);
  await save(s.engine);
  await assert.rejects(s.do({ kind: 'formatPaste', brush: brush - 1, ...at(s.engine, 'heading') }), { code: 'blocked' });
  while (s.steps.length) await s.undo();
  assert.equal((await save(s.engine)).parts.changed.length, 0);
});

test('change case: same length, words, sentences, locked content stays', async () => {
  const s = session(await open({ body: p(t('hello WORLD. ') + t("it's stra\u00dfe 3rd", '<w:b/>') + field('PAGE', t('abc')) + t(' o\u2019neil e\u0301cole! end')) }));
  const [x] = paras(s.engine);
  const all = { from: { p: x.id, o: 0 }, to: { p: x.id, o: x.n } };
  const as = async (mode, range = all) => {
    await s.do({ kind: 'case', ...range, mode });
    return s.texts()[0];
  };
  assert.equal(await as('upper'), "HELLO WORLD. IT'S STRA\u00dfE 3RD\ufffc O\u2019NEIL E\u0301COLE! END");
  assert.equal(await as('lower'), "hello world. it's stra\u00dfe 3rd\ufffc o\u2019neil e\u0301cole! end");
  assert.equal(await as('title'), "Hello World. It's Stra\u00dfe 3rd\ufffc O\u2019neil E\u0301cole! End");
  assert.equal(await as('sentence'), "Hello world. It's stra\u00dfe 3rd\ufffc o\u2019neil e\u0301cole! End");
  assert.equal(await as('toggle', { from: { p: x.id, o: 0 }, to: { p: x.id, o: 5 } }), "hELLO world. It's stra\u00dfe 3rd\ufffc o\u2019neil e\u0301cole! End");
  const xml = await s.xml();
  assert.ok(xml.includes('<w:t>abc</w:t>') || xml.includes('>abc<'));
  assert.match(xml, /<w:rPr><w:b\/><\/w:rPr><w:t[^>]*>It's/);
  assert.equal(await s.do({ kind: 'case', from: all.from, to: { p: x.id, o: 1 }, mode: 'lower' }), null);
});

test('format painter: a style or a list that was undone after the copy is not pasted', async () => {
  for (const op of [{ kind: 'para', set: { style: 'title' } }, { kind: 'list', list: 'bullet' }]) {
    const s = session(await open({ bare: true, body: p(t('One')) + p(t('Two')) }));
    await s.do({ ...op, ps: [paras(s.engine)[0].id] });
    const brush = await s.engine.read({ kind: 'formatCopy', ...at(s.engine, 'One') });
    const step = await s.undo();
    await assert.rejects(s.do({ kind: 'formatPaste', brush, ...at(s.engine, 'Two') }), { code: 'blocked' });
    await s.redo(step);
    await s.do({ kind: 'formatPaste', brush, ...at(s.engine, 'Two') });
    await save(s.engine);
  }
});

test('change case: Turkish has an i with and without a dot', async () => {
  const s = session(await open({ body: p(t('istanbul \u0131l\u0131k', '<w:lang w:val="tr-TR"/>')) + p(t('istanbul', '<w:lang w:val="en-US"/>')) }));
  const as = async (mode, i = 0) => {
    const x = paras(s.engine)[i];
    await s.do({ kind: 'case', from: { p: x.id, o: 0 }, to: { p: x.id, o: x.n }, mode });
    return s.texts()[i];
  };
  assert.equal(await as('upper'), '\u0130STANBUL ILIK');
  assert.equal(await as('lower'), 'istanbul \u0131l\u0131k');
  assert.equal(await as('title'), '\u0130stanbul Il\u0131k');
  assert.equal(await as('upper', 1), 'ISTANBUL');
});

test('comments: a name with emoji can be saved', async () => {
  const s = session(await open());
  await s.do({ kind: 'commentAdd', ...at(s.engine, 'Plain'), text: 'x', author: 'A \ud83d\ude00 \ud83d\ude00 b c' });
  assert.match(await s.xml('word/comments.xml'), /w:initials="A\ud83d\ude00\ud83d\ude00B"/);
});

const NS15 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"';
/** Comment 1 with the answer 2, and comment 3, with the parts that newer Word versions keep beside them. */
async function threads(o = {}) {
  const base = await makeDocx();
  const zip = await JSZip.loadAsync(base);
  const text = (n) => zip.file(n).async('string');
  const c = (id, para, inner) => `<w:comment w:id="${id}" w:author="Ann" w:date="2026-01-02T03:04:05Z" w:initials="A">${p(t(`First line ${id}`))}<w:p w14:paraId="${para}">${inner}</w:p></w:comment>`;
  const mark = (id) => `<w:commentRangeStart w:id="${id}"/>`;
  const end = (id) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
  zip.file('word/document.xml', (await text('word/document.xml')).replace(/<w:body>.*<w:sectPr>/s, `<w:body>${p(mark(1) + mark(2) + t('about this') + end(1) + end(2) + t(' and '))}${mark(3)}${p(t('that') + end(3))}<w:sectPr>`));
  zip.file('word/comments.xml', `${HEAD}<w:comments ${NS}>${c(1, '00000001', t('One'))}${c(2, '00000002', t('Two'))}${c(3, '00000003', o.rich ?? t('Three'))}</w:comments>`);
  zip.file('word/commentsExtended.xml', o.broken ?? `${HEAD}<w15:commentsEx ${NS15}><w15:commentEx w15:paraId="00000001" w15:done="0"/><w15:commentEx w15:paraId="00000002" w15:paraIdParent="00000001" w15:done="0"/><w15:commentEx w15:paraId="00000003" w15:done="0"/></w15:commentsEx>`);
  zip.file('word/commentsIds.xml', `${HEAD}<w16cid:commentsIds ${NS15}>${[1, 2, 3].map((n) => `<w16cid:commentId w16cid:paraId="0000000${n}" w16cid:durableId="1000000${n}"/>`).join('')}</w16cid:commentsIds>`);
  zip.file('word/commentsExtensible.xml', `${HEAD}<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">${[1, 2, 3].map((n) => `<w16cex:commentExtensible w16cex:durableId="1000000${n}" w16cex:dateUtc="2026-01-02T03:04:05Z"/>`).join('')}</w16cex:commentsExtensible>`);
  const add = async (name, find, more) => zip.file(name, (await text(name)).replace(find, more + find));
  await add('[Content_Types].xml', '</Types>', ['Extended', 'Ids', 'Extensible'].map((n) => `<Override PartName="/word/comments${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments${n}+xml"/>`).join(''));
  await add('word/_rels/document.xml.rels', '</Relationships>', `<Relationship Id="rIdX1" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/><Relationship Id="rIdX2" Type="http://schemas.microsoft.com/office/2016/09/relationships/commentsIds" Target="commentsIds.xml"/><Relationship Id="rIdX3" Type="http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible" Target="commentsExtensible.xml"/>`);
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
}

test('comments: add in a document without any, change, delete, undo as one step', async () => {
  const s = session(await open({ bare: true, body: p(t('One two')) + p(t('three')) }));
  const step = await s.do({ kind: 'commentAdd', from: at(s.engine, 'two').from, to: at(s.engine, 'three').to, text: 'Why <this> & "that"?\nSecond line', author: 'Bo "B" Li' });
  assert.equal(step.label, 'Add Comment');
  const files = await unzip((await save(s.engine)).bytes);
  const doc = files['word/document.xml'].toString();
  assert.match(doc, /One <\/w:t><\/w:r><w:commentRangeStart w:id="0"\/>/);
  assert.match(doc, /three<\/w:t><\/w:r><w:commentRangeEnd w:id="0"\/><w:r><w:commentReference w:id="0"\/><\/w:r>/);
  assert.match(files['word/comments.xml'].toString(), /w:id="0" w:author="Bo &quot;B&quot; Li" w:date="\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ" w:initials="B&quot;L"/);
  assert.match(files['[Content_Types].xml'].toString(), /PartName="\/word\/comments.xml"/);
  assert.match(files['word/_rels/document.xml.rels'].toString(), /relationships\/comments" Target="comments.xml"/);
  const [c] = s.view.comments;
  assert.deepEqual([c.id, c.author, c.text, c.p], ['0', 'Bo "B" Li', 'Why <this> & "that"?\nSecond line', paras(s.engine)[1].id]);

  await s.do({ kind: 'commentAdd', from: at(s.engine, 'One').from, to: at(s.engine, 'One').from, text: 'At a place', author: 'Bo' });
  assert.deepEqual(s.view.comments.map((x) => x.id), ['0', '1']);
  await s.do({ kind: 'commentSet', id: '0', text: 'Why this?\nNew\nSecond line' });
  assert.equal(s.view.comments[0].text, 'Why this?\nNew\nSecond line');
  await s.do({ kind: 'commentSet', id: '0', text: 'Only' });
  assert.match(await s.xml('word/comments.xml'), /<w:comment w:id="0"[^>]*><w:p><w:r><w:annotationRef\/><\/w:r><w:r><w:t>Only<\/w:t><\/w:r><\/w:p><\/w:comment>/);
  assert.equal(await s.do({ kind: 'commentSet', id: '0', text: 'Only' }), null);
  await s.do({ kind: 'commentDelete', id: '0' });
  assert.ok(!(await s.xml()).includes('w:id="0"'));
  assert.equal(s.view.comments.length, 1);
  while (s.steps.length) await s.undo();
  assert.equal(s.view.comments.length, 0);
  assert.equal((await save(s.engine)).parts.changed.length, 0);
});

test('comments: an answer and the parts of newer Word versions', async () => {
  const s = session(await open(await threads()));
  assert.deepEqual(s.view.comments.map((x) => x.replyTo), [undefined, '1', undefined]);
  await s.do({ kind: 'commentSet', id: '1', text: 'First line 1\nNew middle\nChanged' });
  let xml = await s.xml('word/comments.xml');
  assert.match(xml, /New middle.*<w:p w14:paraId="00000001"><w:r><w:t[^>]*>Changed/);
  assert.equal(s.view.comments[1].replyTo, '1');
  await s.do({ kind: 'commentDelete', id: '1' });
  const files = await unzip((await save(s.engine)).bytes);
  for (const n of ['comments', 'commentsExtended', 'commentsIds', 'commentsExtensible']) {
    xml = files[`word/${n}.xml`].toString();
    assert.ok(!/[01]000000[12]"/.test(xml) && /[01]0000003"/.test(xml), n);
  }
  assert.deepEqual(marksOf(files['word/document.xml'].toString()), ['3 commentRange Start', '3 commentRange End', '3 commentReference ']);
  await s.do({ kind: 'commentDelete', id: '3' });
  assert.equal(marksOf(await s.xml()).length, 0);
  assert.deepEqual(s.texts(), ['about this and ', 'that']);
  await s.undo();
  await s.undo();
  assert.equal(s.view.comments.length, 3);
});

test('comments: reply in a document of an old Word, undo as one step, delete with its replies', async () => {
  const s = session(await open());
  await s.do({ kind: 'commentReply', id: '7', text: 'Yes,\ndone', author: 'Bob Ray' });
  assert.deepEqual(s.view.comments.map((x) => [x.id, x.author, x.text, x.replyTo]), [['7', 'Ann', 'Please check', undefined], ['8', 'Bob Ray', 'Yes,\ndone', '7']]);
  const files = await unzip((await save(s.engine)).bytes);
  const doc = files['word/document.xml'].toString();
  assert.deepEqual(marksOf(doc).filter((x) => /comment/.test(x)), ['7 commentRange Start', '8 commentRange Start', '7 commentRange End', '7 commentReference ', '8 commentRange End', '8 commentReference ']);
  const ex = files['word/commentsExtended.xml'].toString();
  const [, top, answer, parent] = /<w15:commentEx w15:paraId="(\w{8})" w15:done="0"\/><w15:commentEx w15:paraId="(\w{8})" w15:paraIdParent="(\w{8})" w15:done="0"\/>/.exec(ex);
  assert.equal(parent, top);
  assert.match(files['word/comments.xml'].toString(), new RegExp(`w14:paraId="${top}".*w14:paraId="${answer}"`));
  assert.match(files['[Content_Types].xml'].toString(), /commentsExtended\+xml/);
  assert.match(files['word/_rels/document.xml.rels'].toString(), /Type="http:\/\/schemas.microsoft.com\/office\/2011\/relationships\/commentsExtended"/);
  await s.do({ kind: 'commentReply', id: '8', text: 'A reply to a reply stands in the same thread', author: 'Ann' });
  assert.equal(s.view.comments[2].replyTo, '7');
  assert.equal((await open(new Uint8Array((await save(s.engine)).bytes))).model().comments[2].replyTo, '7');
  await s.do({ kind: 'commentDelete', id: '8' });
  assert.deepEqual(s.view.comments.map((x) => x.id), ['7', '9']);
  await s.do({ kind: 'commentDelete', id: '7' });
  assert.equal(s.view.comments.length, 0);
  while (s.steps.length) await s.undo();
  assert.equal((await save(s.engine)).parts.changed.length, 0);
});

test('comments: resolve and open again, with the whole thread', async () => {
  const s = session(await open(await threads()));
  await s.do({ kind: 'commentDone', id: '2', done: true });
  assert.deepEqual(s.view.comments.map((x) => x.done), [true, true, undefined]);
  assert.equal((await s.xml('word/commentsExtended.xml')).match(/w15:done="1"/g).length, 2);
  assert.equal((await open(new Uint8Array((await save(s.engine)).bytes))).model().comments[0].done, true);
  assert.equal(await s.do({ kind: 'commentDone', id: '1', done: true }), null);
  await s.do({ kind: 'commentDone', id: '1', done: false });
  assert.deepEqual(s.view.comments.map((x) => x.done), [undefined, undefined, undefined]);
  await s.do({ kind: 'commentReply', id: '1', text: 'More', author: 'Bob' });
  assert.deepEqual(marksOf(await s.xml()).slice(0, 9), ['1 commentRange Start', '2 commentRange Start', '4 commentRange Start', '1 commentRange End', '1 commentReference ', '2 commentRange End', '2 commentReference ', '4 commentRange End', '4 commentReference ']);
  const old = session(await open());
  await old.do({ kind: 'commentDone', id: '7', done: true });
  assert.equal(old.view.comments[0].done, true);
  await assert.rejects(old.do({ kind: 'commentDone', id: '99', done: true }), { code: 'invalid' });
  await assert.rejects(old.do({ kind: 'commentReply', id: '7', text: ' ', author: 'B' }), { code: 'invalid' });
  assert.throws(() => old.engine.parse({ kind: 'commentDone', id: '7', done: 'yes' }), { code: 'invalid' });
  const broken = session(await open(await threads({ broken: '<w15:commentsEx' })));
  await assert.rejects(broken.do({ kind: 'commentReply', id: '1', text: 'x', author: 'A' }), { code: 'blocked' });
});

test('comments: what cannot be changed', async () => {
  let s = session(await open(await threads({ rich: field('DATE', t('today')) })));
  assert.equal(s.view.comments[2].fixed, true);
  await assert.rejects(s.do({ kind: 'commentSet', id: '3', text: 'x' }), { code: 'blocked' });
  await s.do({ kind: 'commentDelete', id: '3' });
  // A damaged part beside the comments: the document can be edited, the comments not.
  s = session(await open(await threads({ broken: '<w15:commentsEx' })));
  await s.do(type(at(s.engine, 'about').to, 'x'));
  await assert.rejects(s.do({ kind: 'commentDelete', id: '3' }), { code: 'blocked' });
  await assert.rejects(s.do({ kind: 'commentAdd', ...at(s.engine, 'that'), text: 'x', author: 'A' }), { code: 'blocked' });
  // A comment on the text of a footnote: its mark could not be taken out.
  const note = (id, type, inner) => `<w:footnote ${type && `w:type="${type}" `}w:id="${id}">${p(inner)}</w:footnote>`;
  s = session(await open({ parts: { 'word/footnotes.xml': `${HEAD}<w:footnotes ${NS}>${note(0, 'separator', '<w:r><w:separator/></w:r>')}${note(1, 'continuationSeparator', '<w:r><w:continuationSeparator/></w:r>')}${note(2, '', `<w:commentRangeStart w:id="7"/>${t('note')}<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>`)}</w:footnotes>` } }));
  await assert.rejects(s.do({ kind: 'commentDelete', id: '7' }), { code: 'blocked' });
  // Word has no comments in headers.
  s = session(await open());
  const head = s.engine.model().parts.find((x) => x.kind === 'header').part;
  await assert.rejects(s.do({ kind: 'commentAdd', ...at(s.engine, 'Header', head), text: 'x', author: 'A' }), { code: 'blocked' });
  await assert.rejects(s.do({ kind: 'commentAdd', ...at(s.engine, 'In a block control'), text: 'x', author: 'A' }), { code: 'blocked' });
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
    { kind: 'cellMerge', from: ok, to: ok }, { kind: 'cellSplit', from: ok, to: ok, rows: 0, cols: 2 }, { kind: 'cellSplit', from: ok, to: ok, rows: 1, cols: 64 }, { kind: 'cellShade', from: ok, to: ok, fill: 'red' },
    { kind: 'cellBorders', from: ok, to: ok, sides: 'x', line: null }, { kind: 'cellBorders', from: ok, to: ok, sides: 'all', line: { size: 99, color: null } }, { kind: 'case', from: ok, to: ok, mode: 'x' },
    { kind: 'formatPaste', from: ok, to: ok, brush: 'a' }, { kind: 'commentAdd', from: ok, to: ok, text: ' \n ', author: 'A' }, { kind: 'commentSet', id: '99', text: 'a' }, { kind: 'commentSet', id: '7', text: '' }, { kind: 'commentDelete', id: '99' },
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

async function randomOp(engine, r) {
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
  const inTables = [];
  for (const x of list) if ((await engine.read({ kind: 'state', from: { p: x.id, o: 0 }, to: { p: x.id, o: 0 } })).cells) inTables.push(x);
  if (inTables.length && r.chance(0.25)) {
    const j = r.int(inTables.length);
    const [c, d] = [inTables[j], inTables[Math.min(inTables.length - 1, j + r.int(5))]];
    const area = { from: { p: c.id, o: 0 }, to: { p: d.id, o: d.n } };
    return r.pick([
      { kind: 'cellMerge', ...area }, { kind: 'cellMerge', ...area }, { kind: 'cellSplit', from: area.from, to: area.from, rows: 1 + r.int(3), cols: 1 + r.int(3) }, { kind: 'cellSplit', from: area.from, to: area.from, rows: 1 + r.int(3), cols: 1 + r.int(3) },
      { kind: 'cellShade', ...area, fill: r.pick(['FFFF00', '000080', null]) },
      { kind: 'cellBorders', ...area, sides: r.pick(['all', 'outside', 'inside', 'top', 'bottom', 'left', 'right']), line: r.pick([null, { size: 0.5, color: null }, { size: 3, color: 'C00000' }]) },
    ]);
  }
  if (r.chance(0.2)) {
    const { comments } = engine.model();
    const own = comments.filter((c) => c.author === 'Fuzz');
    return r.pick([
      { kind: 'case', from, to, mode: r.pick(['upper', 'lower', 'sentence', 'title', 'toggle']) },
      { kind: 'formatPaste', brush: await engine.read({ kind: 'formatCopy', from, to }), from: { p: list[0].id, o: 0 }, to, ...(r.chance(0.5) ? { click: true } : {}) },
      { kind: 'commentAdd', from, to, text: r.pick(['Note', 'a\nb', '<&>']), author: 'Fuzz' },
      { kind: 'commentAdd', from, to, text: 'Other', author: 'Fuzz' },
      ...(comments.length ? [{ kind: 'commentReply', id: r.pick(comments).id, text: 'Answer', author: 'Fuzz' }, { kind: 'commentDone', id: r.pick(comments).id, done: r.chance(0.6) }] : []),
      ...(own.length ? [{ kind: 'commentDelete', id: r.pick(own).id }, { kind: 'commentSet', id: r.pick(own).id, text: r.pick(['Note 2', 'b', 'a\nx\nb']) }] : []),
    ]);
  }
  switch (r.int(16)) {
    case 0: case 1: case 2: case 3: return { kind: 'text', from, to: r.chance(0.5) ? from : to, text, ...(r.chance(0.2) ? { format: { bold: r.chance(0.5), size: 9 } } : {}) };
    case 4: return { kind: 'text', from, to, text: '' };
    case 5: case 6: return { kind: 'format', from, to, set: r.pick([{ bold: true }, { bold: false }, { italic: true, color: '112233' }, { underline: r.chance(0.5) }, { size: 14, font: 'Arial' }, { highlight: 'cyan' }, { strike: true, vert: 'sub' }, { color: null, highlight: null, size: null, font: null, vert: null }]) };
    case 7: return { kind: 'format', from, to, clear: true };
    case 8: return { kind: 'para', ps, set: r.pick([{ style: 'heading2' }, { style: 'normal' }, { style: 'quote' }, { align: 'center' }, { align: null }, { indentBy: 1 }, { indentBy: -1 }, { before: 6, after: 0, line: 2 }]) };
    case 9: return { kind: 'list', ps, list: r.pick(['bullet', 'number', 'none']), ...(r.chance(0.3) ? { start: r.pick(['new', 'continue']) } : {}) };
    case 10: return { kind: 'replaceAll', find: r.pick(['e', 'text', 'one', ' ']), replace: r.pick(['', 'E', 'long text']) };
    case 11: return tcs.length && r.chance(0.8) ? { kind: 'tableEdit', cell: r.pick(tcs), what: r.pick(['rowBefore', 'rowAfter', 'rowDelete', 'colBefore', 'colAfter', 'colDelete', 'tableDelete']) } : { kind: 'tableInsert', at: from, rows: 1 + r.int(3), cols: 1 + r.int(3) };
    case 12: {
      const notes = engine.model().notes.filter((n) => /^(A note|a\nb)/.test(n.text));
      if (r.chance(0.4)) return r.pick([...['page', 'pages', 'date'].map((field) => ({ kind: 'fieldInsert', at: from, field })), { kind: 'fieldDelete', at: from }, { kind: 'contents', what: r.pick(['insert', 'update', 'delete']), at: from }]);
      if (r.chance(0.5)) return r.pick([{ kind: 'noteAdd', at: from, note: r.pick(['footnote', 'endnote']), text: r.pick(['A note', 'a\nb']) }, ...(notes.length ? [{ kind: 'noteSet', id: r.pick(notes).id, text: 'A note 2' }, { kind: 'noteDelete', id: r.pick(notes).id }] : [])]);
    }
    // falls through
    case -1: return { kind: 'pictureInsert', at: from, data: PNG, width: 10 + r.int(100) };
    case 13: {
      const para = () => ({ runs: [{ text: r.pick(['pasted', '', 'two\vlines']), ...(r.chance(0.5) ? { format: { bold: true, size: 9 } } : {}), ...(r.chance(0.2) ? { url: 'https://example.com/p' } : {}) }, { text: ' x' }], ...(r.chance(0.2) ? { style: 'heading2' } : {}), ...(r.chance(0.3) ? { list: { kind: r.pick(['bullet', 'number']), level: r.int(3), ...(r.chance(0.3) ? { first: true } : {}) } } : {}) });
      const tbl = () => ({ rows: Array.from({ length: 1 + r.int(3) }, () => ({ cells: Array.from({ length: 1 + r.int(3) }, () => ({ paras: [para()], ...(r.chance(0.2) ? { cols: 2 } : {}), ...(r.chance(0.2) ? { rows: 2 } : {}) })) })) });
      if (r.chance(0.5)) return { kind: 'paste', from, to: r.chance(0.5) ? from : to, blocks: Array.from({ length: 1 + r.int(4) }, () => (r.chance(0.2) ? tbl() : para())) };
    }
    // falls through
    case -2: return { kind: 'link', from, to, url: r.pick([null, 'https://example.com/', '#between']) };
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
  const ownIds = new Set(marksOf(first).filter((m) => m.includes('comment')).map((m) => m.split(' ')[0]));
  const newNotes = () => new Set(s.engine.model().notes.filter((n) => /^(A note|a\nb)/.test(n.text)).map((n) => n.id));
  // Every second document gets and loses page numbers, dates and a table of contents: only its other fields are counted.
  const fields = seed % 2 === 1;
  const own = /<w:fldChar w:fldCharType="begin"[^>]*\/>(?=(?:(?!w:fldCharType)[\s\S])*?<w:instrText[^>]*>\s*(PAGE|NUMPAGES|DATE|TOC|PAGEREF)\b)/g;
  const kept = (all) => KEEP.map((k) => {
    const mine = newNotes();
    if (fields && k === 'w:fldCharType="end"') return;
    if (fields) all = all.replace(own, '').replace(/<w:sdt><w:sdtPr><w:id w:val="\d+"\/><w:docPartObj>/g, '');
    const xml = all.replace(/<w:footnoteReference w:id="(\d+)"\/>/g, (m, id) => (mine.has(`footnote:${id}`) ? '' : m));
    return xml.split(k).length - (k === '<w:sectPr>' && !xml.includes(k) ? 0 : 1);
  });
  let done = 0;
  const log = [];
  try {
    for (let i = 0; i < count; i++) {
      const op = await randomOp(s.engine, r);
      if (!fields && /^(field|contents)/.test(op.kind)) continue;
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
    const all = (await unzip(built.bytes))[Object.keys(await unzip(built.bytes)).find((n) => /word\/document\.xml$/.test(n))].toString();
    const added = new Set(s.view.comments.filter((c) => c.author === 'Fuzz').map((c) => c.id));
    const xml = all.replace(/<w:comment(RangeStart|RangeEnd|Reference) w:id="(\d+)"\/>/g, (m, _, id) => (added.has(id) && !ownIds.has(id) ? '' : m)); // without the new comments
    assert.deepEqual(kept(xml).slice(0, 7), kept(first).slice(0, 7), 'protected content is complete');
    const open = new Set();
    for (const m of xml.matchAll(/<w:bookmark(Start|End) [^>]*?w:id="(\d+)"/g)) assert.ok(m[1] === 'Start' ? open.size < open.add(m[2]).size : open.delete(m[2]), `bookmark ${m[2]} is a pair`);
    assert.equal(open.size, 0, 'every bookmark ends');
    if (first.includes(MARKS)) {
      const toc = new Set([...xml.matchAll(/<w:bookmarkStart w:id="(\d+)" w:name="_Toc\d+"\/>/g)].map((m) => m[1])); // (a new table of contents marks its headings; the fixture has no such names)
      const marks = marksOf(xml).filter((m) => !(m.includes(' bookmark ') && toc.has(m.split(' ')[0])));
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

// ----- track changes -----

const { DOMParser } = require('@xmldom/xmldom');

/** The body as a reader of the file sees it: per paragraph the format, the texts with their format, the links and pictures. */
async function canon(engine) {
  const xml = (await unzip((await save(engine)).bytes))['word/document.xml'].toString();
  const dom = new DOMParser().parseFromString(xml, 'text/xml');
  const out = [];
  const els = (n) => Array.from(n.childNodes).filter((c) => c.nodeType === 1);
  const flat = (n) => String(n).replace(/ xmlns:\w+="[^"]*"/g, '');
  const para = (p) => {
    const runs = [];
    const add = (key, text) => (runs.length && runs[runs.length - 1][0] === key ? (runs[runs.length - 1][1] += text) : runs.push([key, text]));
    let pPr = '';
    const walk = (n, link) => {
      for (const c of els(n)) {
        if (c.nodeName === 'w:pPr') pPr = els(c).filter((x) => x.nodeName !== 'w:rPr').map(flat).sort().join('');
        else if (c.nodeName === 'w:r') {
          const pr = els(c).find((x) => x.nodeName === 'w:rPr');
          const key = `${link}|${pr ? els(pr).map(flat).sort().join('') : ''}`;
          for (const x of els(c)) if (!/^w:(rPr|commentReference|lastRenderedPageBreak)$/.test(x.nodeName)) add(key, x.nodeName === 'w:t' ? x.textContent : `[${flat(x)}]`);
        } else if (/^w:(hyperlink|smartTag|sdt|sdtContent|ins|del)$/.test(c.nodeName)) walk(c, c.nodeName === 'w:hyperlink' ? flat(c).split('>')[0] : link);
      }
    };
    walk(p, '');
    out.push([pPr, ...runs.filter(([, x]) => x)]);
  };
  const blocks = (n) => {
    for (const c of els(n)) {
      if (c.nodeName === 'w:p') para(c);
      else if (c.nodeName === 'w:tr') out.push('row'), blocks(c);
      else if (c.nodeName !== 'w:sectPr') blocks(c);
    }
  };
  blocks(dom.documentElement);
  return out;
}
/** The text that stays when every change is accepted / rejected, one string per paragraph. */
async function settled(engine, what) {
  const copy = session(await open(new Uint8Array((await save(engine)).bytes)));
  if (copy.view.revisions) await copy.do({ kind: 'revision', what });
  assert.equal(copy.engine.model().revisions, 0, `nothing tracked is left after ${what}`);
  return copy;
}
const tracked = async (o) => {
  const s = session(await open(o));
  await s.engine.read({ kind: 'author', name: 'Zoë & "Co"' });
  s.view.author = 'Zoë & "Co"';
  await s.do({ kind: 'track', on: true });
  return s;
};
/** Accept all gives `now`, reject all gives the document before. */
async function both(s, now, before) {
  assert.deepEqual((await settled(s.engine, 'accept')).texts(), now, 'accept all');
  assert.deepEqual((await settled(s.engine, 'reject')).texts(), before, 'reject all');
}
const plain = (...list) => ({ bare: true, body: list.map((x) => (x.startsWith('<') ? x : p(t(x)))).join('') });

test('track: the switch is a step, stands in the settings, and is on again after opening', async () => {
  const s = session(await open());
  assert.equal(s.view.track, false);
  await s.do({ kind: 'track', on: true });
  assert.equal(s.view.track, true);
  assert.match(await s.xml('word/settings.xml'), /<w:trackRevisions\/><w:footnotePr>/);
  const again = await open(new Uint8Array((await save(s.engine)).bytes));
  assert.equal(again.model().track, true);
  await s.do({ kind: 'track', on: false });
  assert.doesNotMatch(await s.xml('word/settings.xml'), /trackRevisions/);
  await s.undo();
  await s.undo();
  assert.equal((await save(s.engine)).parts.changed.length, 0);
  const bare = session(await open(plain('one')));
  await bare.do({ kind: 'track', on: true });
  assert.match(await bare.xml('word/settings.xml'), /<w:trackRevisions\/>/);
});

test('track: typed, deleted and replaced text; the author; own text goes without a trace', async () => {
  const s = await tracked(plain('Hello big world'));
  const [a] = paras(s.engine);
  const pos = (o) => ({ p: a.id, o });
  await s.do(type(pos(5), ' my'));
  await s.do(type(pos(8), ' own'));
  let xml = await s.xml();
  assert.equal(xml.match(/<w:ins /g).length, 1, 'typing goes on in the same insertion');
  assert.match(xml, /<w:ins w:id="\d+" w:author="Zoë &amp; &quot;Co&quot;" w:date="[\dT:-]+Z">/);
  await s.do(type(pos(8), '', pos(12)));
  assert.doesNotMatch(await s.xml(), /<w:del /, 'an own insertion leaves nothing');
  await s.do(type(at(s.engine, 'big').from, 'small', at(s.engine, 'big').to));
  xml = await s.xml();
  assert.match(xml, /<w:delText[^>]*>big<\/w:delText>/);
  assert.match(xml, />small<\/w:t><\/w:r><\/w:ins><w:del /, 'the new text stands before the deleted text');
  await both(s, ['Hello my small world'], ['Hello big world']);
  await s.do(type(pos(0), '', pos(paras(s.engine)[0].n)));
  assert.equal(paras(s.engine)[0].n, 1, 'one deletion');
  await both(s, [''], ['Hello big world']);
  while (s.steps.length) await s.undo();
  assert.equal((await save(s.engine)).parts.changed.length, 0);
});

test('track: Enter, joined paragraphs, several lines', async () => {
  const s = await tracked(plain('one two', 'three', 'four'));
  await s.do(type(at(s.engine, ' two').from, '\n'));
  await both(s, ['one', ' two', 'three', 'four'], ['one two', 'three', 'four']);
  await s.do(type(at(s.engine, 'one').to, '', at(s.engine, ' two').from));
  assert.doesNotMatch(await s.xml(), /<w:(ins|del) /, 'the own Enter is gone again');
  await s.do(type(at(s.engine, 'one two').to, '', at(s.engine, 'three').from));
  assert.equal(paras(s.engine).length, 3, 'the deleted paragraph mark stays');
  await both(s, ['one twothree', 'four'], ['one two', 'three', 'four']);
  await s.do(type(at(s.engine, 'ree').from, 'A\nB\nC', at(s.engine, 'four').to));
  await both(s, ['one twothA', 'B', 'C'], ['one two', 'three', 'four']);
});

test('track: Enter at the end of a heading, also of the last paragraph', async () => {
  for (const more of ['', p(t('after'))]) {
    const s = await tracked({ body: p(t('Head'), '<w:pStyle w:val="berschrift1"/>') + more });
    const step = await s.do(type(at(s.engine, 'Head').to, '\n'));
    await s.do(type(step.change.caret, 'text'));
    const [accept, reject] = [await settled(s.engine, 'accept'), await settled(s.engine, 'reject')];
    assert.deepEqual(accept.texts(), ['Head', 'text', ...(more ? ['after'] : [])]);
    assert.match(paras(accept.engine)[0].attrs, /heading1/);
    assert.match(paras(accept.engine)[1].attrs, /data-style="normal"/);
    assert.deepEqual(reject.texts(), ['Head', ...(more ? ['after'] : [])]);
    assert.match(paras(reject.engine)[0].attrs, /heading1/);
  }
});

test('track: formats of text and of paragraphs, lists, case, replace all', async () => {
  const s = await tracked(plain('one two one', 'item'));
  const before = await canon(s.engine);
  await s.do({ kind: 'format', ...at(s.engine, 'two'), set: { bold: true } });
  assert.match(await s.xml(), /<w:b\/>(<w:bCs\/>)?<w:rPrChange [^>]*><w:rPr\/><\/w:rPrChange>/);
  assert.match(paras(s.engine)[0].html, /data-rev="format"/);
  await s.do({ kind: 'para', ps: [paras(s.engine)[0].id], set: { align: 'center' } });
  await s.do({ kind: 'list', ps: [paras(s.engine)[1].id], list: 'bullet' });
  assert.match(paras(s.engine)[1].attrs, /data-rev-para/);
  await s.do({ kind: 'case', ...at(s.engine, 'item'), mode: 'upper' });
  await s.do({ kind: 'replaceAll', find: 'one', replace: '1' });
  const accept = await settled(s.engine, 'accept');
  assert.deepEqual(accept.texts(), ['1 two 1', 'ITEM']);
  assert.match(await accept.xml(), /<w:b\/>/);
  assert.match(await accept.xml(), /<w:jc w:val="center"\/>/);
  assert.match(await accept.xml(), /<w:numPr>/);
  assert.deepEqual(await canon((await settled(s.engine, 'reject')).engine), before);
  // Back by hand = no change.
  await s.do({ kind: 'para', ps: [paras(s.engine)[0].id], set: { align: null } });
  assert.doesNotMatch(paras(s.engine)[0].attrs, /data-rev-para/);
});

test('track: tables, links, pictures', async () => {
  const s = await tracked({ body: p(t('start here')) + table([cell(p(t('a'))) + cell(p(t('b'))), cell(p(t('c'))) + cell(p(t('d')))], 2) + p(t('end')) });
  const before = await canon(s.engine);
  const tc = () => cells(s.engine);
  await s.do({ kind: 'tableEdit', cell: tc()[0], what: 'rowAfter' });
  await s.do({ kind: 'tableEdit', cell: tc()[4], what: 'rowDelete' });
  assert.match(s.engine.model().parts[0].blocks[1].html, /data-rev-row="ins"[^]*data-rev-row="del"/);
  await assert.rejects(s.do({ kind: 'tableEdit', cell: tc()[0], what: 'colAfter' }), { code: 'blocked' });
  await s.do({ kind: 'link', ...at(s.engine, 'here'), url: 'https://example.com/' });
  await s.do({ kind: 'pictureInsert', at: at(s.engine, 'end').to, data: PNG });
  await s.do({ kind: 'tableInsert', at: at(s.engine, 'end').from, rows: 1, cols: 1 });
  const accept = await settled(s.engine, 'accept');
  assert.deepEqual(accept.texts(), ['start here', 'a', 'b', '', '', 'end\ufffc', '', '']);
  assert.deepEqual(await canon((await settled(s.engine, 'reject')).engine), before);
  await s.do({ kind: 'tableEdit', cell: tc()[0], what: 'tableDelete' });
  assert.deepEqual((await settled(s.engine, 'accept')).texts(), ['start here', 'end\ufffc', '', '']);
  assert.deepEqual(await canon((await settled(s.engine, 'reject')).engine), before);
});

test('track: one change at its place is accepted or rejected', async () => {
  const s = await tracked(plain('one two three', 'four'));
  await s.do(type(at(s.engine, 'two').from, 'NEW ', at(s.engine, 'two').from));
  await s.do({ kind: 'format', ...at(s.engine, 'three'), set: { italic: true } });
  await s.do(type(at(s.engine, 'two').from, '', at(s.engine, 'two').to));
  await s.do(type(at(s.engine, 'four').to, '\n'));
  const go = async (what, pos) => { await s.do({ kind: 'revision', what, at: pos }); };
  await go('reject', at(s.engine, 'NEW').from);
  assert.deepEqual(s.texts().slice(0, 1), ['one \ufffc three']);
  await go('accept', at(s.engine, 'hree').from);
  assert.match(await s.xml(), /<w:i\/>/);
  assert.doesNotMatch(await s.xml(), /rPrChange/);
  await go('reject', { p: paras(s.engine)[0].id, o: 4 });
  assert.deepEqual(s.texts(), ['one two three', 'four', '']);
  await go('reject', at(s.engine, 'four').to);
  assert.deepEqual(s.texts(), ['one two three', 'four']);
  assert.equal(s.engine.model().revisions, 0);
  await assert.rejects(s.do({ kind: 'revision', what: 'accept', at: at(s.engine, 'one').from }), { code: 'invalid' });
});

test('track: switched off, a document with changes behaves as before', async () => {
  const base = await makeDocx();
  const e = await open(base);
  assert.doesNotMatch(e.model().parts[0].blocks.map((b) => b.html).join(''), /data-rev|data-mark/);
  const s = session(e);
  await s.do(type(at(e, 'Plain').to, '!'));
  assert.equal((await s.xml()).match(/<w:ins /g).length, 1);
});

test('notes: add, change and delete footnotes and endnotes; the numbers follow', async () => {
  const s = session(await open());
  assert.deepEqual(s.view.notes.map((n) => [n.id, n.n, n.text]), [['footnote:2', '1', 'The note.']]);
  const step = await s.do({ kind: 'noteAdd', at: at(s.engine, 'Plain text').to, note: 'footnote', text: 'New <one>\nsecond line' });
  assert.deepEqual(step.change.caret, { p: at(s.engine, 'Plain text').to.p, o: 11 });
  assert.deepEqual(s.view.notes.map((n) => [n.id, n.n, n.text, n.p]), [['footnote:3', '1', 'New <one>\nsecond line', step.change.caret.p], ['footnote:2', '2', 'The note.', paras(s.engine)[2].id]]);
  let xml = await s.xml('word/footnotes.xml');
  assert.match(xml, /<w:footnote w:id="3"><w:p><w:pPr><w:pStyle w:val="FootnoteText"\/><\/w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"\/><\/w:rPr><w:footnoteRef\/><\/w:r><w:r><w:t xml:space="preserve"> New &lt;one&gt;<\/w:t><\/w:r><\/w:p>/);
  assert.match(await s.xml(), /Plain text<\/w:t><\/w:r><w:r><w:rPr><w:rStyle w:val="FootnoteReference"\/><\/w:rPr><w:footnoteReference w:id="3"\/><\/w:r>/);
  assert.match(await s.xml('word/styles.xml'), /<w:name w:val="footnote text"\/>.*<w:name w:val="footnote reference"\/>/s);
  await s.do({ kind: 'noteSet', id: 'footnote:3', text: 'New two' });
  xml = await s.xml('word/footnotes.xml');
  assert.match(xml, /<w:footnoteRef\/><\/w:r><w:r><w:t xml:space="preserve"> New two</);
  assert.doesNotMatch(xml, /second line/);
  await s.do({ kind: 'noteSet', id: 'footnote:2', text: 'The old note.' });
  assert.equal(await s.do({ kind: 'noteSet', id: 'footnote:2', text: 'The old note.' }), null);
  const files = await unzip((await save(s.engine)).bytes);
  assert.ok(!files['word/endnotes.xml']);
  await s.do({ kind: 'noteAdd', at: at(s.engine, 'Plain').from, note: 'endnote', text: 'End' });
  const more = await unzip((await save(s.engine)).bytes);
  assert.match(more['word/endnotes.xml'].toString(), /w:type="separator" w:id="-1".*w:type="continuationSeparator" w:id="0".*<w:endnote w:id="1">/);
  assert.match(more['[Content_Types].xml'].toString(), /endnotes\+xml/);
  assert.equal(s.view.notes.find((n) => n.kind === 'endnote').n, 'i');
  await s.do({ kind: 'noteDelete', id: 'footnote:3' });
  assert.doesNotMatch(await s.xml(), /footnoteReference w:id="3"/);
  assert.doesNotMatch(await s.xml('word/footnotes.xml'), /w:id="3"/);
  assert.deepEqual(s.view.notes.map((n) => n.id).sort(), ['endnote:1', 'footnote:2']);
  while (s.steps.length) await s.undo();
  assert.equal((await save(s.engine)).parts.changed.length, 0);
});

test('notes: in a document without any; what is refused', async () => {
  const s = session(await open({ bare: true, body: p(t('only')) }));
  const pos = { p: paras(s.engine)[0].id, o: 4 };
  await s.do({ kind: 'noteAdd', at: pos, note: 'footnote', text: 'x' });
  assert.equal((await open(new Uint8Array((await save(s.engine)).bytes))).model().notes[0].text, 'x');
  await assert.rejects(s.do({ kind: 'noteAdd', at: pos, note: 'footnote', text: ' ' }), { code: 'invalid' });
  await assert.rejects(s.do({ kind: 'noteDelete', id: 'footnote:9' }), { code: 'invalid' });
  await assert.rejects(s.do({ kind: 'noteDelete', id: 'x' }), { code: 'invalid' });
  assert.throws(() => s.engine.parse({ kind: 'noteAdd', at: pos, note: 'side', text: 'x' }), { code: 'invalid' });
  const full = session(await open());
  const head = full.engine.model().parts.find((x) => x.kind === 'header').part;
  await assert.rejects(full.do({ kind: 'noteAdd', at: at(full.engine, 'Header', head).from, note: 'footnote', text: 'x' }), { code: 'blocked' });
  // A note with a field or a comment.
  const note = (id, type, inner) => `<w:footnote ${type && `w:type="${type}" `}w:id="${id}">${p(inner)}</w:footnote>`;
  const rich = session(await open({ parts: { 'word/footnotes.xml': `${HEAD}<w:footnotes ${NS}>${note(0, 'separator', '<w:r><w:separator/></w:r>')}${note(2, '', `<w:r><w:footnoteRef/></w:r>${t(' see ')}${field('DATE', t('today'))}<w:r><w:commentReference w:id="7"/></w:r>`)}</w:footnotes>` } }));
  assert.equal(rich.view.notes[0].fixed, true);
  await assert.rejects(rich.do({ kind: 'noteSet', id: 'footnote:2', text: 'x' }), { code: 'blocked' });
  await assert.rejects(rich.do({ kind: 'noteDelete', id: 'footnote:2' }), { code: 'blocked' });
});

test('notes: with Track changes the mark is the change; the text of a note is not', async () => {
  const s = await tracked();
  await s.do({ kind: 'noteAdd', at: at(s.engine, 'Plain').to, note: 'footnote', text: 'mine' });
  assert.match(await s.xml(), /<w:ins [^>]*><w:r><w:rPr><w:rStyle w:val="FootnoteReference"\/><\/w:rPr><w:footnoteReference w:id="3"\/>/);
  await assert.rejects(s.do({ kind: 'noteSet', id: 'footnote:2', text: 'x' }), { code: 'blocked' });
  await s.do({ kind: 'noteDelete', id: 'footnote:2' });
  assert.match(await s.xml(), /<w:del [^>]*><w:r><w:rPr>.{0,60}<\/w:rPr><w:footnoteReference w:id="2"\/>/);
  assert.match(await s.xml('word/footnotes.xml'), /The note/);
  const [yes, no] = [await settled(s.engine, 'accept'), await settled(s.engine, 'reject')];
  assert.deepEqual(yes.view.notes.map((n) => n.id), ['footnote:3']);
  assert.doesNotMatch(await yes.xml('word/footnotes.xml'), /The note/);
  assert.deepEqual(no.view.notes.map((n) => n.id), ['footnote:2']);
  assert.doesNotMatch(await no.xml('word/footnotes.xml'), /mine/);
  await s.do({ kind: 'noteDelete', id: 'footnote:3' });
  assert.doesNotMatch(await s.xml('word/footnotes.xml'), /mine/);
});

const run$ = (text, format, url) => ({ text, ...(format ? { format } : {}), ...(url ? { url } : {}) });
const pasted = (...blocks) => blocks.map((b) => (typeof b === 'string' ? { runs: [run$(b)] } : b));
const whole$ = (engine) => ({ from: { p: paras(engine)[0].id, o: 0 }, to: { p: paras(engine).at(-1).id, o: paras(engine).at(-1).n } });

test('paste with format: words into a line keep their format, the line keeps its own', async () => {
  const s = session(await open({ body: p(t('one three'), '<w:pStyle w:val="berschrift1"/>') + p(t('end')) }));
  const pos = at(s.engine, 'three').from;
  const step = await s.do({ kind: 'paste', from: pos, to: pos, blocks: [{ style: 'quote', align: 'center', runs: [run$('b', { bold: true, color: 'FF0000' }), run$('\nlink', undefined, 'https://example.com/x'), run$(' ')] }] });
  assert.deepEqual(step.change.caret, { p: pos.p, o: pos.o + 7 });
  assert.deepEqual(s.texts(), ['one b\vlink three', 'end']);
  assert.match(paras(s.engine)[0].attrs, /heading1/);
  assert.doesNotMatch(paras(s.engine)[0].attrs, /center/);
  const xml = await s.xml();
  assert.match(xml, /<w:color w:val="FF0000"\/><\/w:rPr><w:t>b</);
  assert.match(xml, /<w:hyperlink r:id="\w+" w:history="1">/);
  await s.undo();
  assert.equal((await save(s.engine)).parts.changed.length, 0);
});

test('paste with format: headings, lists with levels, alignment; the text around it keeps its format', async () => {
  const s = session(await open(plain('one two', 'end')));
  const pos = at(s.engine, ' two').from;
  await s.do({ kind: 'paste', from: pos, to: pos, blocks: pasted('A', { style: 'heading2', runs: [run$('Head')] }, { runs: [run$('mid')], align: 'right' },
    { runs: [run$('x')], list: { kind: 'number', level: 0, first: true } }, { runs: [run$('y')], list: { kind: 'bullet', level: 1 } }, { runs: [run$('z')], list: { kind: 'number', level: 0 } },
    { runs: [run$('new')], list: { kind: 'number', level: 0, first: true } }, 'B') });
  assert.deepEqual(s.texts(), ['oneA', 'Head', 'mid', 'x', 'y', 'z', 'new', 'B two', 'end']);
  const look = paras(s.engine).map((x) => [/data-style="(\w+)"/.exec(x.attrs)[1], /data-label="([^"]*)"/.exec(x.attrs)?.[1], /text-align:(\w+)/.exec(x.attrs)?.[1]]);
  assert.deepEqual(look.map((x) => x[0]), ['normal', 'heading2', 'normal', 'ListParagraph', 'ListParagraph', 'ListParagraph', 'ListParagraph', 'normal', 'normal']);
  assert.deepEqual([look[3][1], look[5][1], look[6][1]], ['1.', '2.', '1.']);
  assert.match(paras(s.engine)[4].attrs, /data-list="bullet" data-level="1"/);
  assert.equal(look[2][2], 'right');
  await save(s.engine);
  // Into a heading: normal text stays normal text.
  const h = session(await open({ body: p(t('Head'), '<w:pStyle w:val="berschrift1"/>') + p('') }));
  const end = at(h.engine, 'Head').to;
  await h.do({ kind: 'paste', from: end, to: end, blocks: pasted('!', 'text') });
  assert.deepEqual(paras(h.engine).map((x) => /data-style="(\w+)"/.exec(x.attrs)[1]), ['heading1', 'normal', 'normal']);
});

test('paste with format: tables with merged cells, alone, side by side and between text', async () => {
  const s = session(await open(plain('one two')));
  const c = (text, o) => ({ paras: text === null ? [] : [{ runs: [run$(text)] }], ...o });
  const tbl = { rows: [{ cells: [c('A', { cols: 2 }), c('B', { rows: 2 })] }, { cells: [c('C'), { paras: [{ runs: [run$('D', { bold: true })], align: 'center' }, { runs: [run$('item')], list: { kind: 'bullet', level: 0, first: true } }] }] }] };
  const pos = at(s.engine, ' two').from;
  await s.do({ kind: 'paste', from: pos, to: pos, blocks: [tbl, tbl] });
  assert.deepEqual(s.texts(), ['one', 'A', 'B', 'C', 'D', 'item', '', 'A', 'B', 'C', 'D', 'item', ' two']);
  const html = s.engine.model().parts[0].blocks[1].html;
  assert.match(html, /colspan="2"/);
  assert.match(html, /rowspan="2"/);
  assert.match(html, /<strong>D<\/strong>/);
  assert.match(await s.xml(), /<w:gridSpan w:val="2"\/>.*<w:vMerge w:val="restart"\/>.*<w:vMerge\/>/s);
  await s.undo();
  await s.do({ kind: 'paste', ...whole$(s.engine), blocks: [tbl] });
  assert.deepEqual(s.texts(), ['A', 'B', 'C', 'D', 'item', '']);
  await save(s.engine);
});

test('paste with format: with Track changes everything is one insertion', async () => {
  const s = await tracked({ body: p(t('one two')) + p(t('end')) });
  const before = await canon(s.engine);
  const { from, to } = at(s.engine, 'two');
  await s.do({ kind: 'paste', from, to, blocks: pasted('A', { style: 'heading1', runs: [run$('H', { italic: true }), run$('l', undefined, 'https://example.com/')] }, { rows: [{ cells: [{ paras: pasted('c1') }, { paras: pasted('c2') }] }] }, { runs: [run$('li')], list: { kind: 'number', level: 0, first: true } }) });
  const yes = await settled(s.engine, 'accept');
  assert.deepEqual(yes.texts(), ['one A', 'Hl', 'c1', 'c2', 'li', 'end']);
  assert.match(paras(yes.engine)[1].attrs, /heading1/);
  assert.deepEqual(await canon((await settled(s.engine, 'reject')).engine), before);
  while (s.steps.length) await s.undo();
  assert.equal((await save(s.engine)).parts.changed.length, 0);
});

test('paste with format: a bad op is refused, protected text stays', async () => {
  const s = session(await open());
  const pos = at(s.engine, 'Plain').from;
  for (const blocks of [[], 'x', [{}], [{ runs: [{ text: 5 }] }], [{ runs: [], style: 'evil' }], [{ runs: [{ text: 'x', url: 'javascript:alert(1)' }] }], [{ rows: [] }], [{ runs: [], list: { kind: 'x', level: 0 } }], [{ runs: [], list: { kind: 'bullet', level: 1.5 } }], [{ rows: [{ cells: [{ paras: [], cols: 99 }] }] }]]) assert.throws(() => s.engine.parse({ kind: 'paste', from: pos, to: pos, blocks }), { name: 'EngineRefusal' }, JSON.stringify(blocks));
  const lock = at(s.engine, 'In a block').from;
  await assert.rejects(s.do({ kind: 'paste', from: lock, to: lock, blocks: pasted('x') }), { code: 'blocked' });
  await assert.rejects(s.do({ kind: 'paste', from: { p: paras(s.engine)[2].id, o: 0 }, to: { p: paras(s.engine)[2].id, o: paras(s.engine)[2].n }, blocks: pasted('x') }), { code: 'blocked' });
  assert.equal((await save(s.engine)).parts.changed.length, 0);
});

/** The text without deletions (\n = a paragraph end), and how much of it stands before a place. */
function live(engine, part, pos) {
  let text = '';
  let before;
  for (const x of paras(engine, part)) {
    const pieces = x.html.replace(/<del class="docx-lock"[^>]*>.*?<\/del>/g, '\ue000');
    const shown = unhtml(pieces);
    if (x.id === pos.p) before = text.length + shown.slice(0, pos.o).replace(/\ue000/g, '').length;
    text += shown.replace(/\ue000/g, '') + (/data-mark="del"/.test(x.html) ? '' : '\n');
  }
  return { text, before };
}

const HEADS = () => ({ body: p(t('Title')) + p(t('One'), '<w:pStyle w:val="berschrift1"/>') + p(t('Text')) + p(`<w:bookmarkStart w:id="70" w:name="_Toc777"/>${t('Two')}<w:bookmarkEnd w:id="70"/>`, '<w:outlineLvl w:val="1"/>') + p('', '<w:pStyle w:val="berschrift1"/>') + p(t('End')) });
const bodyId = (s, i) => paras(s.engine)[i].id;

test('fields: page number, number of pages and date; deleted again; other fields stay', async () => {
  const s = session(await open(plain('one two')));
  await s.do({ kind: 'fieldInsert', at: { p: bodyId(s, 0), o: 3 }, field: 'page' });
  await s.do({ kind: 'fieldInsert', at: { p: bodyId(s, 0), o: 8 }, field: 'pages' });
  await s.do({ kind: 'fieldInsert', at: { p: bodyId(s, 0), o: 0 }, field: 'date' });
  const xml = await s.xml();
  assert.match(xml, /<w:r><w:fldChar w:fldCharType="begin"\/><\/w:r><w:r><w:instrText xml:space="preserve"> PAGE <\/w:instrText><\/w:r><w:r><w:fldChar w:fldCharType="separate"\/><\/w:r><w:r><w:t>1<\/w:t><\/w:r><w:r><w:fldChar w:fldCharType="end"\/><\/w:r>/);
  assert.match(xml, / NUMPAGES .* DATE \\@ "d MMMM yyyy" |DATE \\@ "d MMMM yyyy" .* NUMPAGES /);
  assert.equal((await session(await open(new Uint8Array((await save(s.engine)).bytes))).xml()).length, xml.length);
  assert.match(s.view.parts[0].blocks[0].html, new RegExp(`data-simple="1"[^>]*>\\d+ \\S+ ${new Date().getFullYear()}<`));
  await s.do({ kind: 'fieldDelete', at: { p: bodyId(s, 0), o: 0 } });
  await s.do({ kind: 'fieldDelete', at: { p: bodyId(s, 0), o: 3 } });
  await s.do({ kind: 'fieldDelete', at: { p: bodyId(s, 0), o: 7 } });
  assert.doesNotMatch(await s.xml(), /fldChar/);
  while (s.steps.length) await s.undo();
  assert.equal((await save(s.engine)).parts.changed.length, 0);
  await assert.rejects(async () => s.do({ kind: 'fieldDelete', at: { p: bodyId(s, 0), o: 0 } }), /Only page numbers/);
  const link = session(await open({ body: p(field('REF there', t('x'))) }));
  await assert.rejects(async () => link.do({ kind: 'fieldDelete', at: { p: bodyId(link, 0), o: 0 } }), /Only page numbers/);
});

test('fields: with Track changes they are an insertion and a deletion', async () => {
  const s = await tracked(plain('one two', p(`${t('at ')}${field('PAGE', t('4'))}${t(' end')}`)));
  await s.do({ kind: 'fieldInsert', at: { p: bodyId(s, 0), o: 3 }, field: 'page' });
  await s.do({ kind: 'fieldDelete', at: { p: bodyId(s, 1), o: 3 } });
  assert.match(await s.xml(), /<w:ins [^>]*>(<w:r>.{1,80}<\/w:r>){5}<\/w:ins>.*<w:delInstrText/);
  await both(s, ['one\ufffc two', 'at  end'], ['one two', 'at \ufffc end']);
  await s.do({ kind: 'fieldDelete', at: { p: bodyId(s, 0), o: 3 } });
  assert.equal(s.view.revisions, 1, 'an own field goes without a trace');
});

test('contents: insert, update and delete; bookmarks, levels, page numbers', async () => {
  const s = session(await open(HEADS()));
  assert.equal(s.view.contents, false);
  await s.do({ kind: 'contents', what: 'insert', at: { p: bodyId(s, 1), o: 0 } });
  assert.equal(s.view.contents, true);
  assert.deepEqual(s.texts().map((x) => x.replace(/\ufffc/g, '').trim()), ['Title', 'Contents', 'One', 'Two', '', 'One', 'Text', 'Two', '', 'End']);
  let xml = await s.xml();
  assert.match(xml, /<w:docPartGallery w:val="Table of Contents"\/>/);
  assert.match(xml, /<w:fldChar w:fldCharType="begin" w:dirty="true"\/><\/w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u <\/w:instrText>/);
  assert.match(xml, /<w:hyperlink w:anchor="_Toc200000001" w:history="1">.*PAGEREF _Toc200000001 \\h/);
  assert.match(xml, /<w:hyperlink w:anchor="_Toc777"/);
  assert.match(xml, /<w:bookmarkStart w:id="\d+" w:name="_Toc200000001"\/>/);
  assert.match(await s.xml('word/styles.xml'), /<w:name w:val="toc 2"\/>.*<w:ind w:left="220"\/>/s);
  await assert.rejects(async () => s.do({ kind: 'contents', what: 'insert', at: { p: bodyId(s, 0), o: 0 } }), /already/);
  // A new heading, and one that changed.
  const i = s.texts().indexOf('Text');
  await s.do({ kind: 'para', ps: [bodyId(s, i)], set: { style: 'heading1' } });
  await s.do({ kind: 'text', from: { p: bodyId(s, i), o: 4 }, to: { p: bodyId(s, i), o: 4 }, text: ' new' });
  await s.do({ kind: 'contents', what: 'update', at: { p: bodyId(s, 0), o: 0 } });
  assert.deepEqual(s.texts().slice(1, 7).map((x) => x.replace(/\ufffc/g, '').trim()), ['Contents', 'One', 'Text new', 'Two', '', 'One']);
  assert.equal(await s.do({ kind: 'contents', what: 'update', at: { p: bodyId(s, 0), o: 0 } }), null, 'nothing to do');
  await s.do({ kind: 'contents', what: 'delete', at: { p: bodyId(s, 0), o: 0 } });
  assert.deepEqual(s.texts(), ['Title', 'One', 'Text new', 'Two', '', 'End']);
  assert.equal(s.view.contents, false);
  const steps = [];
  while (s.steps.length) steps.unshift(await s.undo());
  assert.equal((await save(s.engine)).parts.changed.length, 0);
  for (const step of steps) await s.redo(step);
  assert.deepEqual(s.view, structuredClone(s.engine.model()));
});

test('contents: a table of Word keeps its options, looks and page numbers; the end may stand in the last line', async () => {
  const entry = (name, text, page, more = '') => p(`${more}<w:hyperlink w:anchor="${name}">${t(text)}<w:r><w:tab/></w:r>${field(`PAGEREF ${name} \\h`, t(page))}</w:hyperlink>`, '<w:pStyle w:val="Toc7"/><w:tabs><w:tab w:val="right" w:pos="5000"/></w:tabs>');
  const start = (instr) => field(instr, '').replace('<w:r><w:fldChar w:fldCharType="end"/></w:r>', '');
  const end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const head = (name, text) => p(`<w:bookmarkStart w:id="80" w:name="${name}"/>${t(text)}<w:bookmarkEnd w:id="80"/>`, '<w:pStyle w:val="berschrift1"/>');
  const toc = (instr, last = p(end)) => entry('_Toc1', 'Old', '12', start(instr)) + last + head('_Toc1', 'Now') + p(t('x'));
  const s = session(await open({ body: toc('TOC \\o "1-1" \\h') }));
  await s.do({ kind: 'contents', what: 'update', at: { p: bodyId(s, 0), o: 0 } });
  assert.match(await s.xml(), /TOC \\o "1-1" \\h .*Now.*PAGEREF _Toc1 \\h .*<w:t>12<\/w:t>/);
  assert.equal(s.texts().length, 4);
  const one = session(await open({ body: toc('TOC \\o', entry('_Toc2', 'Gone', '13').replace('</w:p>', `${end}</w:p>`)) }));
  await one.do({ kind: 'contents', what: 'update', at: { p: bodyId(one, 0), o: 0 } });
  assert.deepEqual([one.texts().length, (await one.xml()).includes('Gone')], [3, false]);
  await one.do({ kind: 'contents', what: 'delete', at: { p: bodyId(one, 0), o: 0 } });
  assert.deepEqual(one.texts(), ['Now', 'x']);
  const odd = session(await open({ body: toc('TOC \\o "1-1" \\t "Mine;1"') }));
  await assert.rejects(async () => odd.do({ kind: 'contents', what: 'update', at: { p: bodyId(odd, 0), o: 0 } }), /special options/);
  const none = session(await open(plain('a')));
  await assert.rejects(async () => none.do({ kind: 'contents', what: 'insert', at: { p: bodyId(none, 0), o: 0 } }), /no headings/);
  await assert.rejects(async () => none.do({ kind: 'contents', what: 'update', at: { p: bodyId(none, 0), o: 0 } }), /no table of contents/);
  const on = await tracked(HEADS());
  await assert.rejects(async () => on.do({ kind: 'contents', what: 'insert', at: { p: bodyId(on, 0), o: 0 } }), /Track changes/);
});

test('paste with format: thousands of formatted pieces and links in one paragraph, and a table that is too wide, are quick', async () => {
  const s = session(await open(plain('a')));
  const [{ id }] = paras(s.engine);
  const at = { p: id, o: 1 };
  const runs = Array.from({ length: 10_000 }, (_, i) => ({ text: `w${i} `, ...(i % 2 ? { format: { bold: true } } : i % 4 ? { url: `https://example.com/${i}` } : {}) }));
  const start = Date.now();
  await s.do({ kind: 'paste', from: at, to: at, blocks: [{ runs }] });
  const xml = await s.xml();
  assert.equal(xml.split('<w:hyperlink ').length - 1, 2500);
  assert.equal(xml.split('<w:b/>').length - 1, 5000);
  assert.equal(s.texts()[0], `a${runs.map((r) => r.text).join('')}`);
  const ids = [...(await s.xml('word/_rels/document.xml.rels')).matchAll(/ Id="([^"]*)"/g)].map((m) => m[1]);
  assert.equal(new Set(ids).size, ids.length);
  // (the grid had a place for every column and row of it before it was refused)
  const wide = { rows: Array.from({ length: 150 }, () => ({ cells: Array.from({ length: 63 }, () => ({ paras: [], cols: 63, rows: 500 })) })) };
  await assert.rejects(async () => s.do({ kind: 'paste', from: at, to: at, blocks: [wide] }), /63 columns/);
  assert.ok(Date.now() - start < 30_000, `${Date.now() - start} ms`);
  while (s.steps.length) await s.undo();
  assert.equal((await save(s.engine)).parts.changed.length, 0);
});

test('fields: a simple field deleted with Track changes stands in runs, as w:del needs it', async () => {
  const s = await tracked(plain(p(`${t('Page ')}<w:fldSimple w:instr=" PAGE ">${t('3', '<w:b/>')}</w:fldSimple>${t(' end')}`)));
  await s.do({ kind: 'fieldDelete', at: { p: paras(s.engine)[0].id, o: 5 } });
  const del = /<w:del .*?<\/w:del>/s.exec(await s.xml())[0];
  assert.doesNotMatch(del, /fldSimple|<w:t[ >]|<w:instrText/);
  assert.match(del, /<w:rPr><w:b\/><\/w:rPr><w:delInstrText[^>]*> PAGE <\/w:delInstrText>.*<w:delText[^>]*>3<\/w:delText>/s);
  assert.deepEqual((await settled(s.engine, 'accept')).texts(), ['Page  end']);
  assert.match(await (await settled(s.engine, 'reject')).xml(), /<w:instrText[^>]*> PAGE <\/w:instrText>/);
});

test('comments: an answer to an answer (from another program) belongs to the thread', async () => {
  const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
  const list = [['1', '0000000A', ''], ['2', '0000000B', '0000000A'], ['3', '0000000C', '0000000B'], ['4', '0000000D', '0000000E'], ['5', '0000000E', '0000000D']];
  const mark = (id) => `<w:commentRangeStart w:id="${id}"/>${t(`x${id}`)}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
  const base = await makeDocx({
    body: p(list.map(([id]) => mark(id)).join('')),
    parts: {
      'word/comments.xml': `${HEAD}<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ${W14}>${list.map(([id, para]) => `<w:comment w:id="${id}" w:author="A"><w:p w14:paraId="${para}">${t(`C${id}`)}</w:p></w:comment>`).join('')}</w:comments>`,
      'word/commentsExtended.xml': `${HEAD}<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">${list.map(([, para, up]) => `<w15:commentEx w15:paraId="${para}"${up && ` w15:paraIdParent="${up}"`} w15:done="0"/>`).join('')}</w15:commentsEx>`,
    },
  });
  const zip = await JSZip.loadAsync(base);
  const rels = await zip.file('word/_rels/document.xml.rels').async('string');
  zip.file('word/_rels/document.xml.rels', rels.replace('</Relationships>', '<Relationship Id="rIdMore" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/></Relationships>'));
  const s = session(await open(await zip.generateAsync({ type: 'uint8array' })));
  // (4 and 5 answer each other: both are shown)
  assert.deepEqual(s.view.comments.map((c) => [c.id, c.replyTo]), [['1', undefined], ['2', '1'], ['3', '1'], ['4', undefined], ['5', undefined]]);
  await s.do({ kind: 'commentDone', id: '3', done: true });
  assert.deepEqual(s.view.comments.map((c) => Boolean(c.done)), [true, true, true, false, false]);
});

test('track fuzz: accept all is the edit, reject all is the document before', async () => {
  const runs = Number(process.env.FS_DOCX_FUZZ ?? 16);
  const seed0 = Number(process.env.FS_DOCX_SEED ?? 1);
  const files = [await makeDocx(), await makeDocx({ body: p(t('Head line'), '<w:pStyle w:val="berschrift1"/>') + p(`${t('Some ')}${t('bold', '<w:b/>')}${t(' text one ')}<w:hyperlink r:id="rIdLink">${t('a link')}</w:hyperlink>`) + li('Item one', 1) + li('Item two', 1) + p('') + table([cell(p(t('A1')) + p(t('A1 b'))) + cell(p(t('B1'))), cell(p(t('A2'))) + cell(p(''))], 2) + p(t('Middle text')) + p(t('last one'), '<w:jc w:val="center"/>') }), await makeDocx({ body: MARKS })];
  let done = 0;
  for (let i = 0; i < runs; i++) {
    const seed = seed0 + i;
    const base = files[seed % files.length];
    const r = rng(seed);
    const start = await settled(await open(base), 'reject');
    const before = await canon(start.engine);
    const s = await tracked(base);
    const log = [];
    try {
      for (let k = 0; k < 25; k++) {
        const op = await randomOp(s.engine, r);
        if (/^revision|headerAdd$/.test(op.kind)) continue;
        log.push(op);
        const part = op.kind === 'text' && s.engine.model().parts.find((x) => paras(s.engine, x.part).some((y) => y.id === op.from.p)).part;
        const was = part && [live(s.engine, part, op.from), live(s.engine, part, op.to)];
        let step;
        try {
          step = await s.do(op);
        } catch (err) {
          if (err.name !== 'EngineRefusal') throw err;
          continue;
        }
        if (step) done++;
        assert.deepEqual(s.view, structuredClone(s.engine.model()), 'the page and the engine show the same');
        for (const x of paras(s.engine)) assert.equal(x.text.length, x.n, 'offsets fit the shown text');
        if (part && op.text !== '\n') assert.equal(live(s.engine, part, op.from).text, was[0].text.slice(0, was[0].before) + op.text + was[0].text.slice(was[1].before), 'the edit');
        if (step && r.chance(0.1)) await s.redo(await s.undo());
      }
      const back = await canon((await settled(s.engine, 'reject')).engine);
      assert.deepEqual(back, before, 'reject all');
      if (!/data-rev-row="del"/.test(JSON.stringify(s.view.parts).replace(/\\"/g, '"'))) {
        const want = live(s.engine, 'body', {}).text.replace(/\n$/, '').split('\n');
        assert.deepEqual((await settled(s.engine, 'accept')).texts(), want, 'accept all');
      }
      if (process.env.FS_DOCX_OUT) {
        const out = path.join(process.env.FS_DOCX_OUT, `track-${seed}`);
        fs.writeFileSync(`${out}.docx`, (await save(s.engine)).bytes);
        for (const what of ['accept', 'reject']) fs.writeFileSync(`${out}-${what}.docx`, (await save((await settled(s.engine, what)).engine)).bytes);
      }
      while (s.steps.length) await s.undo();
      assert.equal((await save(s.engine)).parts.changed.length, 0);
    } catch (err) {
      err.message = `seed ${seed}, op ${log.length} ${JSON.stringify(log.at(-1), (k, v) => (v?.type === 'Buffer' ? '<png>' : v))}: ${err.message}`;
      throw err;
    }
  }
  assert.ok(done > runs * 8, `${done} edits were made`);
});

// ----- round 5 -----

const markOf = (kind) => `<w:rPr><w:${kind} w:id="900" w:author="Ann" w:date="2026-01-01T00:00:00Z"/></w:rPr>`;

test('a table after a paragraph whose end is a tracked change is refused: accept all and reject all go on to work', async () => {
  for (const kind of ['ins', 'del', 'moveFrom', 'moveTo']) {
    const body = p(t('One'), markOf(kind)) + p('') + p(t('Two'), '<w:outlineLvl w:val="0"/>');
    const ops = [
      (id) => ({ kind: 'tableInsert', at: { p: id(0), o: 3 }, rows: 1, cols: 1 }),
      (id) => ({ kind: 'tableInsert', at: { p: id(1), o: 0 }, rows: 1, cols: 1 }),
      (id) => ({ kind: 'contents', what: 'insert', at: { p: id(1), o: 0 } }),
      (id) => ({ kind: 'paste', from: { p: id(1), o: 0 }, to: { p: id(1), o: 0 }, blocks: [{ rows: [{ cells: [{ paras: [{ runs: [{ text: 'x' }] }] }] }] }] }),
    ];
    for (const op of ops) {
      const s = session(await open({ bare: true, body }));
      await assert.rejects(s.do(op((i) => bodyId(s, i))), /tracked change/, kind);
      assert.equal((await save(s.engine)).parts.changed.length, 0, 'nothing was changed');
      // Somewhere else it works, and so does the line (a paragraph).
      await s.do({ kind: 'tableInsert', at: { p: bodyId(s, 2), o: 3 }, rows: 1, cols: 1 });
      await s.do({ kind: 'line', at: { p: bodyId(s, 0), o: 3 } });
      for (const what of ['accept', 'reject']) {
        assert.ok(await s.do({ kind: 'revision', what }), what);
        await s.undo();
      }
    }
  }
  // An empty paragraph with such an end stops nothing.
  const s = session(await open({ bare: true, body: p('', markOf('del')) + p('') + p(t('Two')) }));
  await s.do({ kind: 'tableInsert', at: { p: bodyId(s, 1), o: 0 }, rows: 1, cols: 1 });
  assert.ok(await s.do({ kind: 'revision', what: 'accept' }));
});

test('the outline level of a line is known: from its style, its own level, or none', async () => {
  const style = (id, name, more) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/>${more}</w:style>`;
  const styles = `${HEAD}<w:styles ${NS}>${style('H1', 'heading 1', '<w:pPr><w:outlineLvl w:val="0"/></w:pPr>')}${style('Chapter', 'Chapter', '<w:basedOn w:val="H1"/>')}${style('T', 'TOC Heading', '<w:basedOn w:val="H1"/><w:pPr><w:outlineLvl w:val="9"/></w:pPr>')}</w:styles>`;
  const s = session(await open({ parts: { 'word/styles.xml': styles }, body: [['H1', ''], ['Chapter', ''], ['T', ''], ['H1', '<w:outlineLvl w:val="9"/>'], ['', '<w:outlineLvl w:val="2"/>'], ['', '']].map(([id, own]) => p(t('x'), (id && `<w:pStyle w:val="${id}"/>`) + own)).join('') }));
  assert.deepEqual(paras(s.engine).map((x) => /data-outline="(\d)"/.exec(x.attrs)?.[1]), [undefined, '1', undefined, '0', '3', undefined]);
});

test('a link over a piece that holds a link leaves that piece alone', async () => {
  const inner = '<w:hyperlink w:anchor="a"><w:r><w:t>mid</w:t></w:r></w:hyperlink>';
  for (const piece of [`<w:ins w:id="5" w:author="Ann">${inner}</w:ins>`, `<w:sdt><w:sdtContent>${inner}</w:sdtContent></w:sdt>`, field('HYPERLINK "https://x.example/"', 'mid')]) {
    const s = session(await open({ bare: true, body: p(t('left ') + piece + t(' right')) }));
    const id = bodyId(s, 0);
    await s.do({ kind: 'link', from: { p: id, o: 0 }, to: { p: id, o: 12 }, url: 'https://new.example/' });
    const xml = String((await unzip((await save(s.engine)).bytes))['word/document.xml']);
    assert.doesNotMatch(xml, /<w:hyperlink (?:(?!<\/w:hyperlink>).)*<w:hyperlink /, 'no link in a link');
    assert.doesNotMatch(xml, /<w:hyperlink (?:(?!<\/w:hyperlink>).)*fldChar/, 'no field link in a link');
    assert.match(xml, /left <\/w:t><\/w:r><\/w:hyperlink>/);
    assert.match(xml, /> right<\/w:t><\/w:r><\/w:hyperlink>/);
    await s.undo();
    await assert.rejects(s.do({ kind: 'link', from: { p: id, o: 5 }, to: { p: id, o: 6 }, url: 'https://new.example/' }), /link already/);
  }
});

/** The looks of real Word for these tables (checked with its PDF export). */
const TABLE_STYLES = (() => {
  const line = (side, color, size = 4) => `<w:${side} w:val="single" w:sz="${size}" w:space="0" w:color="${color}"/>`;
  const part = (type, fill, run = '', lines = '') => `<w:tblStylePr w:type="${type}">${run && `<w:rPr>${run}</w:rPr>`}<w:tblPr/><w:tcPr>${lines && `<w:tcBorders>${lines}</w:tcBorders>`}<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/></w:tcPr></w:tblStylePr>`;
  const parts = part('firstRow', 'FF0000', '<w:b/><w:color w:val="FFFFFF"/>', `${line('bottom', '00AA00', 24)}<w:insideV w:val="nil"/>`) + part('lastRow', '00FF00') + part('firstCol', '0000FF', '<w:i/>') + part('lastCol', 'FFFF00') + part('band1Vert', 'FFCCFF') + part('band2Vert', 'CCFFFF') + part('band1Horz', 'DDDDDD', '', line('top', 'FF8800', 24)) + part('band2Horz', '999999');
  const style = (id, base, inner) => `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="${base}"/>${inner}</w:style>`;
  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => line(s, '000000')).join('');
  return `${HEAD}<w:styles ${NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Fat"><w:name w:val="Fat"/><w:rPr><w:b/></w:rPr></w:style>${style('SP', 'X', `<w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr>${parts}`)}${style('SC', 'SP', part('nwCell', 'FF8800') + part('seCell', '8800FF'))}${style('S2', 'SP', '<w:tblPr><w:tblStyleRowBandSize w:val="2"/></w:tblPr>')}</w:styles>`;
})();
const styled = (style, look, { own = '', tcPr = () => '', pPr = '' } = {}) => {
  const n = [0, 1, 2, 3, 4];
  return `<w:tbl><w:tblPr><w:tblStyle w:val="${style}"/><w:tblW w:w="5000" w:type="dxa"/>${own}${look}</w:tblPr><w:tblGrid>${'<w:gridCol w:w="1000"/>'.repeat(5)}</w:tblGrid>${n.map((y) => `<w:tr>${n.map((x) => cell(p(t(`${y}${x}`), pPr), tcPr(y, x))).join('')}</w:tr>`).join('')}</w:tbl>`;
};
const openStyled = async (...args) => session(await open({ body: styled(...args) + p(''), parts: { 'word/styles.xml': TABLE_STYLES } }));
/** The fills of the cells by first letters, row by row. */
const fillsOf = (s) => {
  const names = { FF0000: 'R', '00FF00': 'G', '0000FF': 'B', FFFF00: 'Y', FFCCFF: 'p', CCFFFF: 'c', DDDDDD: 'l', 999999: 'd', FF8800: 'O', '8800FF': 'V' };
  return s.engine.model().parts[0].blocks[0].html.match(/<tr .*?<\/tr>/gs).map((tr) => tr.match(/<t[dh] [^>]*>/g).map((td) => names[/background-color:#(\w+)/.exec(td)?.[1]] ?? '-').join('')).join(' ');
};
const tblLook = (v) => `<w:tblLook w:val="${v}"/>`;

test('a table style is shown: header row, bands, first and last column, corners, as in Word', async () => {
  assert.equal(fillsOf(await openStyled('SP', tblLook('01E0'))), 'RRRRR BpcpY BpcpY BpcpY GGGGG');
  assert.equal(fillsOf(await openStyled('SC', tblLook('05E0'))), 'ORRRR BlllY BdddY BlllY GGGGV');
  assert.equal(fillsOf(await openStyled('SP', tblLook('0420'))), 'RRRRR lllll ddddd lllll ddddd');
  assert.equal(fillsOf(await openStyled('SP', '')), 'RRRRR Bllll Bdddd Bllll Bdddd', 'without tblLook Word takes 04A0');
  assert.equal(fillsOf(await openStyled('SP', tblLook('0600'))), '----- ----- ----- ----- -----');
  assert.equal(fillsOf(await openStyled('SP', '<w:tblLook w:val="0600" w:firstRow="1" w:noHBand="0"/>')), 'RRRRR lllll ddddd lllll ddddd', 'the single switches win');
  assert.equal(fillsOf(await openStyled('S2', tblLook('0420'))), 'RRRRR lllll lllll ddddd ddddd', 'bands of two rows');
  const shade = (fill) => (y, x) => (y === 0 && x === 1 ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : '');
  assert.equal(fillsOf(await openStyled('SP', tblLook('0420'), { tcPr: shade('FFFF00') })).slice(0, 5), 'RYRRR', 'the colour of the cell wins');
  assert.equal(fillsOf(await openStyled('SP', tblLook('0420'), { tcPr: shade('auto') })).slice(0, 5), 'R-RRR');
});

test('the lines and the text format of a table style are shown, and follow a new row', async () => {
  const blue = `<w:tblBorders>${['top', 'insideH', 'insideV'].map((n) => `<w:${n} w:val="single" w:sz="12" w:space="0" w:color="00CCFF"/>`).join('')}</w:tblBorders>`;
  const s = await openStyled('SP', tblLook('0420'), { own: blue });
  const td = (text) => new RegExp(`<td [^>]*>(?=<p [^>]*>(?:<[^>]*>)*${text}<)`).exec(s.engine.model().parts[0].blocks[0].html)[0];
  assert.match(td('01'), /border-bottom-color:#00AA00/, 'a part of the style wins over the lines of the table');
  assert.match(td('01'), /data-none="rl"/);
  assert.match(td('01'), /border-top-color:#00CCFF/, 'the lines of the table win over the style for all cells');
  assert.match(td('01'), /font-weight:700;color:#FFFFFF/);
  assert.match(td('31'), /border-top-color:#FF8800/);
  const state = (text, o = 1) => s.engine.read({ kind: 'state', from: { p: at(s.engine, text).from.p, o }, to: { p: at(s.engine, text).from.p, o } });
  const head = await state('01');
  assert.deepEqual([head.bold, head.color], [true, 'FFFFFF'], 'the toolbar says it too');
  assert.equal((await state('11')).bold, false);
  const id = at(s.engine, '01').from.p;
  await s.do({ kind: 'format', from: { p: id, o: 0 }, to: { p: id, o: 2 }, set: { bold: false } });
  assert.match(s.engine.model().parts[0].blocks[0].html, /font-weight:400"?>01</);
  assert.equal((await state('01')).bold, false);
  await s.undo();
  const tc = cells(s.engine)[5];
  await s.do({ kind: 'tableEdit', cell: tc, what: 'rowBefore' });
  assert.equal(fillsOf(s), 'RRRRR lllll ddddd lllll ddddd lllll', 'the bands move');
  await save(s.engine);
  await s.undo();
  assert.equal((await save(s.engine)).parts.changed.length, 0);
  // Word: bold of the table style and of the paragraph style cancel each other out.
  const fat = await openStyled('SP', tblLook('0420'), { pPr: '<w:pStyle w:val="Fat"/>' });
  assert.match(fat.engine.model().parts[0].blocks[0].html, /<p [^>]*style="[^"]*font-weight:400[^"]*">01</);
});

test('with Track changes on, a table after a deleted paragraph end is refused: the deletion of any author stays', async () => {
  for (const author of ['Ann', 'Zoë & "Co"']) {
    const mark = markOf('del').replace('Ann', author.replace('&', '&amp;').replace(/"/g, '&quot;'));
    const s = await tracked({ bare: true, body: p(t('One'), mark) + p('') + p(t('Two')) });
    const before = await s.xml();
    const empty = { p: bodyId(s, 1), o: 0 };
    for (const op of [
      { kind: 'tableInsert', at: { p: bodyId(s, 0), o: 3 }, rows: 1, cols: 1 },
      { kind: 'tableInsert', at: empty, rows: 1, cols: 1 },
      { kind: 'paste', from: empty, to: empty, blocks: [{ rows: [{ cells: [{ paras: [{ runs: [{ text: 'x' }] }] }] }] }] },
    ]) await assert.rejects(s.do(op), /tracked change/);
    assert.equal(await s.xml(), before);
    // A line is a paragraph: it is possible, and the deletion stays too.
    await s.do({ kind: 'line', at: { p: bodyId(s, 0), o: 3 } });
    assert.match(await s.xml(), /<w:del w:id="900"/);
    await both(s, ['One', '', 'Two'], ['One', '', 'Two']);
    await s.undo();
    await s.do({ kind: 'tableInsert', at: { p: bodyId(s, 2), o: 3 }, rows: 1, cols: 1 });
    assert.match(await s.xml(), /<w:del w:id="900"/);
  }
});

test('tables: a broken number of empty columns does not stop FileStudio, and one cell merged down thousands of rows is quick', async () => {
  const bad = (n) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:trPr><w:gridBefore w:val="${n}"/></w:trPr>${cell(p(t('a')))}</w:tr></w:tbl>`;
  for (const n of [1e8, -5]) assert.equal(cells((await open({ bare: true, body: bad(n) + p('') }))).length, 1);
  const rows = Array.from({ length: 20_000 }, (_, y) => cell(p(t('x')), y ? '<w:vMerge/>' : '<w:vMerge w:val="restart"/>') + cell(p(t(`r${y}`))));
  const s = session(await open({ body: table(rows, 2) + p(t('end')) }));
  const time = async (body) => {
    const start = process.cpuUsage().user;
    await s.do(type({ p: bodyId(s, body), o: 0 }, 'z'));
    return (process.cpuUsage().user - start) / 1000;
  };
  const ms = await time(1);
  assert.ok(ms < 4000, `${ms} ms`);
});

// ----- looks of own styles, bookmarks, page setup -----

const withStyles = async (styles, body) => {
  const base = (await unzip(await makeDocx()))['word/styles.xml'].toString();
  return session(await open({ body, parts: { 'word/styles.xml': base.replace('</w:styles>', `${styles}</w:styles>`) } }));
};
const ownStyle = (id, run, more = '') => `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="My ${id}"/><w:basedOn w:val="Normal"/>${more}<w:rPr>${run}</w:rPr></w:style>`;

test('a paragraph style of the user shows its letters; what a run says instead wins', async () => {
  const s = await withStyles(ownStyle('Box', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:i/><w:caps/><w:color w:val="C00000"/><w:sz w:val="30"/>') + ownStyle('Calm', '<w:b w:val="0"/><w:color w:val="auto"/>'),
    p(t('Loud') + t('thin', '<w:b w:val="0"/><w:caps w:val="0"/><w:color w:val="auto"/>'), '<w:pStyle w:val="Box"/>') + p(t('Calm'), '<w:pStyle w:val="Calm"/>') + p(t('Normal')) + p(t('Head'), '<w:pStyle w:val="berschrift1"/>'));
  const [loud, calm, normal, head] = paras(s.engine);
  for (const css of ['font-weight:700', 'font-style:italic', 'color:#C00000', 'font-size:15pt', "font-family:'Arial'", 'text-transform:uppercase']) assert.ok(loud.attrs.includes(css), `${css} in ${loud.attrs}`);
  const thin = /<span style="([^"]*)">thin/.exec(loud.html)[1];
  for (const css of ['font-weight:400', 'text-transform:none', 'color:#000000']) assert.ok(thin.includes(css), `${css} in ${thin}`);
  for (const x of [calm, normal, head]) assert.ok(!/font-|color:|text-transform/.test(x.attrs), x.attrs);
  // The style is given and taken away.
  await s.do({ kind: 'para', ps: [loud.id], set: { style: 'normal' } });
  assert.ok(!/font-|color:/.test(paras(s.engine)[0].attrs));
});

const marksIn = (s) => s.view.bookmarks.map((b) => b.name);

test('bookmarks: listed, found, added to a place, a range and over paragraphs, deleted; undo', async () => {
  const base = await makeDocx();
  const s = session(await open(base));
  assert.deepEqual(marksIn(s), ['between']);
  const shalom = at(s.engine, '\u05e9\u05dc\u05d5\u05dd').from.p;
  assert.deepEqual(await s.engine.read({ kind: 'bookmark', name: 'BETWEEN' }), { p: shalom, o: 0 });
  assert.equal(await s.engine.read({ kind: 'bookmark', name: 'nothing' }), null);
  const w = at(s.engine, 'text with');
  await s.do({ kind: 'bookmarkAdd', from: w.from, to: w.to, name: 'Price_1' });
  assert.match(await s.xml(), /<w:t xml:space="preserve">Plain <\/w:t><\/w:r><w:bookmarkStart w:id="\d+" w:name="Price_1"\/><w:r><w:t[^>]*>text with<\/w:t><\/w:r><w:bookmarkEnd w:id="\d+"\/>/);
  assert.deepEqual(await s.engine.read({ kind: 'bookmark', name: 'Price_1' }), w.from);
  await s.do({ kind: 'bookmarkAdd', from: w.from, to: w.from, name: '\u0bb5\u0bbf\u0bb2\u0bc8' });
  await s.do({ kind: 'bookmarkAdd', from: w.from, to: at(s.engine, 'last  words').to, name: 'Long' });
  assert.deepEqual(marksIn(s).sort(), ['Long', 'Price_1', 'between', '\u0bb5\u0bbf\u0bb2\u0bc8'].sort());
  const ids = [...(await s.xml()).matchAll(/<w:bookmarkStart w:id="(\d+)"/g)].map((m) => m[1]);
  assert.equal(new Set(ids).size, ids.length);
  await assert.rejects(s.do({ kind: 'bookmarkAdd', from: w.from, to: w.to, name: 'price_1' }), /already/);
  for (const name of ['', '1a', '_x', 'a b', 'a-b', 'a'.repeat(41), 'a"b']) await assert.rejects(async () => s.do({ kind: 'bookmarkAdd', from: w.from, to: w.to, name }), { code: 'invalid' }, name);
  await assert.rejects(s.do({ kind: 'bookmarkAdd', from: w.to, to: w.from, name: 'back' }), { code: 'invalid' });
  for (const name of ['Long', 'between', 'Price_1', '\u0bb5\u0bbf\u0bb2\u0bc8']) await s.do({ kind: 'bookmarkDelete', name });
  assert.deepEqual(marksIn(s), []);
  assert.deepEqual((await s.xml()).match(/<w:bookmark\w+/g), ['<w:bookmarkStart', '<w:bookmarkEnd'], 'the hidden one of Word stays');
  await assert.rejects(s.do({ kind: 'bookmarkDelete', name: 'Long' }), /not in the document/);
  while (s.steps.length) await s.undo();
  assert.deepEqual(marksIn(s), ['between']);
  assert.equal(await s.xml(), (await unzip(base))['word/document.xml'].toString());
});

test('bookmarks: one that ends in a content control is not deleted here', async () => {
  const s = session(await open({ body: p(`<w:bookmarkStart w:id="5" w:name="half"/>${t('One')}`) + `<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${p(t('Two') + '<w:bookmarkEnd w:id="5"/>')}</w:sdtContent></w:sdt>` }));
  const before = await s.xml();
  await assert.rejects(s.do({ kind: 'bookmarkDelete', name: 'half' }), /protected part/);
  assert.equal(await s.xml(), before);
});

test('links in the document: to a bookmark, to a heading, also from the heading itself; tracked changes stay', async () => {
  const s = session(await open({ settings: '<w:trackRevisions/>', body: p(t('See the chapter')) + p(t('One'), '<w:pStyle w:val="berschrift1"/>') + p(`<w:ins w:id="90" w:author="Ann" w:date="2026-01-02T03:04:05Z">${t('New')}</w:ins>${t(' end')}`, '<w:pStyle w:val="berschrift1"/>') }));
  const w = at(s.engine, 'chapter');
  const [, one, two] = paras(s.engine);
  await s.do({ kind: 'link', from: w.from, to: w.to, heading: two.id });
  let xml = await s.xml();
  assert.match(xml, /<w:bookmarkStart w:id="\d+" w:name="_Ref200000001"\/><w:ins w:id="90".*?<w:t[^>]*> end<\/w:t><\/w:r><w:bookmarkEnd/s, 'the tracked change stays');
  assert.match(xml, /w:anchor="_Ref200000001"/);
  assert.deepEqual(marksIn(s), [], 'the hidden one is not listed');
  assert.equal((await s.engine.read({ kind: 'bookmark', name: '_Ref200000001' })).p, paras(s.engine)[2].id);
  const see = at(s.engine, 'See');
  await s.do({ kind: 'link', from: see.from, to: see.to, heading: paras(s.engine)[2].id });
  assert.equal((await s.xml()).split('w:bookmarkStart').length, 2, 'the same bookmark again');
  const self = at(s.engine, 'One');
  await s.do({ kind: 'link', from: self.from, to: self.to, heading: one.id });
  assert.match(await s.xml(), /w:anchor="_Ref200000002"/);
  await s.do({ kind: 'bookmarkAdd', from: at(s.engine, 'the').from, to: at(s.engine, 'the').to, name: 'Here' });
  await s.do({ kind: 'link', from: see.from, to: see.to, url: '#Here' });
  assert.match(await s.xml(), /w:anchor="Here"/);
  await assert.rejects(async () => s.do({ kind: 'link', from: see.from, to: see.to, heading: 'x' }), { code: 'invalid' });
  while (s.steps.length) await s.undo();
  assert.ok(!/_Ref|w:hyperlink/.test(await s.xml()));
});

const SECT = (w, h, more = '', margins = 'w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"') => `<w:sectPr w:rsidR="00AA"><w:pgSz w:w="${w}" w:h="${h}"${more}/><w:pgMar ${margins}/><w:cols w:space="708"/></w:sectPr>`;
const TWO = () => ({ body: p(t('First')) + p(t('Wide'), SECT(15840, 12240, ' w:orient="landscape" w:code="1"')) + p(t('Last')), sect: SECT(11906, 16838) });
const sects = (xml) => xml.match(/<w:sectPr.*?<\/w:sectPr>/gs);

test('page setup: the section at the cursor, only what changes; the whole document; undo', async () => {
  const base = await makeDocx(TWO());
  const s = session(await open(base));
  const where = (text) => at(s.engine, text).from;
  assert.deepEqual(await s.engine.read({ kind: 'page', at: where('First') }), { width: 792, height: 612, top: 72, right: 72, bottom: 72, left: 72, section: 1, sections: 2 });
  assert.equal((await s.engine.read({ kind: 'page', at: where('Last') })).section, 2);
  const [first, last] = sects(await s.xml());
  await s.do({ kind: 'pageSetup', at: where('First'), all: false, set: { left: 36.05 } });
  assert.deepEqual(sects(await s.xml()), [first.replace('w:left="1440"', 'w:left="721"'), last]);
  await s.undo();
  // A4 for all: the wide section stays wide, and the one that has it already does not change.
  await s.do({ kind: 'pageSetup', at: where('First'), all: true, set: { size: [595.3, 841.9] } });
  assert.deepEqual(sects(await s.xml()), [first.replace('w:w="15840" w:h="12240" w:orient="landscape" w:code="1"', 'w:w="16838" w:h="11906" w:orient="landscape"'), last]);
  await s.undo();
  await s.do({ kind: 'pageSetup', at: where('Last'), all: true, set: { landscape: true } });
  assert.deepEqual(sects(await s.xml()), [first, last.replace('w:w="11906" w:h="16838"', 'w:w="16838" w:h="11906" w:orient="landscape"')]);
  await s.undo();
  await s.do({ kind: 'pageSetup', at: where('First'), all: false, set: { landscape: false } });
  assert.equal(sects(await s.xml())[0], first.replace('w:w="15840" w:h="12240" w:orient="landscape"', 'w:w="12240" w:h="15840"'));
  await s.undo();
  assert.equal(await s.do({ kind: 'pageSetup', at: where('Last'), all: false, set: { top: 72, landscape: false } }), null, 'nothing changes: no step');
  assert.equal((await save(s.engine)).bytes, base);
  await assert.rejects(s.do({ kind: 'pageSetup', at: where('Last'), all: true, set: { left: 300, right: 290 } }), /no room/);
  assert.equal((await save(s.engine)).bytes, base, 'a refused one leaves nothing');
  for (const set of [{ size: [10, 800] }, { size: [600] }, { size: [600, 2000] }, { top: -1 }, { left: 'a' }, { landscape: 1 }, null]) await assert.rejects(async () => s.do({ kind: 'pageSetup', at: where('Last'), all: false, set }), { code: 'invalid' }, JSON.stringify(set));
});

test('page setup: a document without page settings, a header; with Track changes on it says why not', async () => {
  const s = session(await open({ body: p(t('Only')), sect: '' }));
  const only = at(s.engine, 'Only').from;
  assert.deepEqual(await s.engine.read({ kind: 'page', at: only }), { width: 612, height: 792, top: 72, right: 72, bottom: 72, left: 72, section: 1, sections: 1 });
  await s.do({ kind: 'pageSetup', at: only, all: false, set: { landscape: true, top: 36 } });
  assert.match(await s.xml(), /<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"\/><w:pgMar w:top="720" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"\/><\/w:sectPr><\/w:body>/);
  const tracked = session(await open({ settings: '<w:trackRevisions/>', body: p(t('Only')) }));
  const there = { p: paras(tracked.engine)[0].id, o: 0 };
  assert.match((await tracked.engine.read({ kind: 'page', at: there })).reason, /Track changes off/);
  await assert.rejects(tracked.do({ kind: 'pageSetup', at: there, all: false, set: { top: 36 } }), /Track changes off/);
  const h = session(await open());
  const head = at(h.engine, 'Header', 'word/header1.xml').from;
  assert.equal((await h.engine.read({ kind: 'page', at: head })).section, 1, 'the section that shows the header');
});

test('page setup: refused with a reason where the settings cannot be read', async () => {
  const cases = [
    [/tracked change/, { body: p(t('X')), sect: SECT(11906, 16838).replace('</w:sectPr>', '<w:sectPrChange w:id="5" w:author="A"><w:sectPr/></w:sectPrChange></w:sectPr>') }],
    [/unusual form/, { body: p(t('X')), sect: SECT('21cm', 16838) }],
    [/twice/, { body: p(t('X')), sect: SECT(11906, 16838).replace('<w:cols', '<w:pgSz w:w="1" w:h="1"/><w:cols') }],
    [/content control/, { body: `<w:sdt><w:sdtPr/><w:sdtContent>${p(t('X'), SECT(11906, 16838))}</w:sdtContent></w:sdt>` + p(t('Y')) }],
  ];
  for (const [why, o] of cases) {
    const s = session(await open(o));
    const x = { p: paras(s.engine)[0].id, o: 0 };
    assert.match((await s.engine.read({ kind: 'page', at: x })).reason ?? '', why);
    const before = await s.xml();
    await assert.rejects(s.do({ kind: 'pageSetup', at: x, all: true, set: { top: 50 } }), why);
    assert.equal(await s.xml(), before);
  }
  const own = session(await open({ body: p(t('X')), sect: SECT(11906, 16838).replace('<w:cols w:space="708"/>', '<w:cols w:num="2" w:equalWidth="0"><w:col w:w="2000" w:space="500"/><w:col w:w="6526"/></w:cols>') }));
  const x = { p: paras(own.engine)[0].id, o: 0 };
  await assert.rejects(own.do({ kind: 'pageSetup', at: x, all: false, set: { left: 50 } }), /columns/);
  await own.do({ kind: 'pageSetup', at: x, all: false, set: { top: 50 } });
});

// ----- review of round 11: bookmarks in unusual places, names of other programs -----

const ROW = (x, more = '') => `<w:tr>${more}${cell(p(t(x)))}</w:tr>`;
const ROWS = (inner) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${inner}</w:tbl>`;
const BM = (name, id = 5) => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>`;
const BM_END = (id = 5) => `<w:bookmarkEnd w:id="${id}"/>`;

test('bookmarks: one between the rows or cells of a table is listed and found', async () => {
  for (const tbl of [ROWS(ROW('r1') + BM('rows') + ROW('r2') + BM_END() + ROW('r3')), ROWS(ROW('r1') + ROW('r2', BM('rows')) + BM_END() + ROW('r3'))]) {
    const s = session(await open({ body: p(t('x')) + tbl + p(t('end')) }));
    const place = at(s.engine, 'r2').from;
    assert.deepEqual(s.view.bookmarks, [{ name: 'rows', p: place.p }]);
    assert.deepEqual(await s.engine.read({ kind: 'bookmark', name: 'rows' }), place);
    await s.do({ kind: 'bookmarkDelete', name: 'rows' });
    assert.deepEqual(s.view.bookmarks, []);
    assert.doesNotMatch(await s.xml(), /w:bookmark/);
  }
});

test('tables: a part with one end of a bookmark between its rows, cells or paragraphs is not deleted; the file can be saved', async () => {
  const end = p(BM_END() + t('end'));
  const cases = [
    ['tableDelete', p(t('x')) + ROWS(ROW('r1') + BM('half') + ROW('r2')) + end],
    ['rowDelete', p(t('x')) + ROWS(ROW('r1', BM('half')) + ROW('r2')) + end],
    ['rowDelete', p(t('x')) + ROWS(`<w:tr>${cell(BM('half') + p(t('r1')))}</w:tr>` + ROW('r2')) + end],
    ['colDelete', p(t('x')) + ROWS(`<w:tr>${cell(BM('half') + p(t('r1')))}${cell(p(t('b')))}</w:tr>`).replace('<w:gridCol w:w="2000"/>', '$&$&') + end],
  ];
  for (const [what, body] of cases) {
    const s = session(await open({ body }));
    await assert.rejects(s.do({ kind: 'tableEdit', cell: cells(s.engine)[0], what }), /ends in another place/, what);
    assert.equal((await save(s.engine)).parts.changed.length, 0);
  }
  // A whole one goes with its rows.
  const s = session(await open({ body: p(t('x')) + ROWS(ROW('r1') + BM('whole') + ROW('r2') + BM_END()) + p(t('end')) }));
  await s.do({ kind: 'tableEdit', cell: cells(s.engine)[0], what: 'tableDelete' });
  assert.doesNotMatch(await s.xml(), /w:bookmark/);
});

test('bookmarks: one in a text box is listed once; there and between the lines of a content control it is not deleted here', async () => {
  const box = (await unzip(await makeDocx()))['word/document.xml'].toString().match(/<w:r><mc:AlternateContent>.*?<\/mc:AlternateContent><\/w:r>/s)[0].replaceAll(`${t('Text in a box')}</w:p>`, `${BM('boxed')}${t('Text in a box')}${BM_END()}</w:p>`);
  const cases = [['boxed', p(t('a') + box)], ['held', `<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${BM('held')}${p(t('Two'))}${BM_END()}</w:sdtContent></w:sdt>${p(t('x'))}`]];
  for (const [name, body] of cases) {
    const s = session(await open({ body }));
    assert.deepEqual(marksIn(s), [name]);
    await assert.rejects(s.do({ kind: 'bookmarkDelete', name }), /protected part/);
    assert.equal((await save(s.engine)).parts.changed.length, 0);
  }
});

test('links to a bookmark whose name has other characters (from another program)', async () => {
  for (const name of ['my mark', 'x|y', 'a<b>&"c"', "o'n", 'a%20b', '100% \u00e9', 'a#b']) {
    const s = session(await open({ body: p(BM(name.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')) + t('there') + BM_END()) + p(t('go')) }));
    const w = at(s.engine, 'go');
    await s.do({ kind: 'link', from: w.from, to: w.to, url: `#${name}` });
    await save(s.engine);
    const { link } = await s.engine.read({ kind: 'state', from: w.from, to: w.to });
    assert.equal(link, `#${name}`);
    assert.deepEqual(await s.engine.read({ kind: 'bookmark', name: link.slice(1) }), at(s.engine, 'there').from);
  }
  const s = session(await open({ body: p(t('go')) }));
  const w = at(s.engine, 'go');
  for (const url of ['#', '##a', '#a\nb', 'https://a b', 'javascript:x#a b']) await assert.rejects(async () => s.do({ kind: 'link', from: w.from, to: w.to, url }), { code: 'invalid' }, url);
});

test('tracked changes: a bookmark that starts in new paragraphs and ends in or before a new table is complete after a reject', async () => {
  const INS = 'w:author="Ann" w:date="2026-01-01T00:00:00Z"';
  const added = `<w:rPr><w:ins w:id="900" ${INS}/></w:rPr>`;
  const grid = ROWS(`<w:tr><w:trPr><w:ins w:id="901" ${INS}/></w:trPr>${cell(p(t('cell') + BM_END(6), added))}</w:tr>`);
  for (const settings of ['', '<w:trackRevisions/>']) {
    const s = session(await open({ settings, body: p(t('One')) + p(BM('a') + BM('b', 6) + `<w:ins w:id="902" ${INS}>${t('new')}</w:ins>`, added) + BM_END() + grid + p(t('end')) }));
    await s.do({ kind: 'revision', what: 'reject' });
    assert.match(await s.xml(), /One.*name="a".*name="b".*<w:bookmarkEnd w:id="5"\/>.*<w:bookmarkEnd w:id="6"\/>.*end/s);
    assert.deepEqual(marksIn(s), ['a', 'b']);
  }
});
