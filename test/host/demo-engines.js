// Tiny edit engines (src/renderers/engine.ts) for the tests of EngineDocument: one text of a .docx / .pptx, one note object
// appended to a .pdf. They show what an engine must do; the real ones are in src/renderers/. Used by test/host and test/integration.
'use strict';
const path = require('node:path');
const Module = require('node:module');

const RENDERERS = path.join(__dirname, '..', '..', 'src', 'renderers');
let zipCode;
/** The zip functions of sheet.ts (bundled here, so the tests in a real VS Code need no test/.out). */
function zipTools() {
  if (zipCode) return zipCode;
  const built = require('esbuild').buildSync({ entryPoints: [path.join(RENDERERS, 'sheet.ts')], bundle: true, platform: 'node', format: 'cjs', write: false, logLevel: 'silent' });
  const mod = new Module(path.join(__dirname, 'demo-sheet.js'));
  mod.paths = module.paths;
  mod._compile(built.outputFiles[0].text, path.join(__dirname, 'demo-sheet.js'));
  return (zipCode = mod.exports);
}

function refusal(code, message) {
  return Object.assign(new Error(message), { name: 'EngineRefusal', code });
}
const escapeXml = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const unescapeXml = (s) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

/** Ops: { kind: 'setText', index, text } sets the n-th text element of `part`. The text "LOCKED" cannot be changed. */
function zipTextEngine(part, tag, hooks) {
  return async (base, context) => {
    const { parseZip, readEntry, writeZip } = zipTools();
    const zip = parseZip(base);
    if (zip.get('_xmlsignatures/origin.sigs')) throw refusal('blocked', 'This file is signed. Editing would break the signature.');
    const entry = zip.get(part);
    if (!entry) throw refusal('blocked', `This file has no ${part}.`);
    const original = (await readEntry(zip, entry)).toString('utf8');
    const re = new RegExp(`(<${tag}(?: [^>]*)?>)([^<]*)(</${tag}>)`, 'g');
    const textsOf = (xml) => [...xml.matchAll(re)].map((m) => unescapeXml(m[2]));
    let xml = original;
    context.log('info', 'demo engine open');
    hooks.opened++;
    const change = () => ({ texts: textsOf(xml) });
    return {
      ops: ['setText'],
      parse(raw) {
        if (raw.kind !== 'setText' || !Number.isInteger(raw.index) || raw.index < 0 || typeof raw.text !== 'string' || raw.text.length > 10000) throw refusal('invalid', 'Bad op.');
        return { index: raw.index, text: raw.text };
      },
      async apply({ index, text }) {
        if (hooks.beforeApply) await hooks.beforeApply();
        const texts = textsOf(xml);
        if (index >= texts.length) throw refusal('invalid', 'No such text.');
        if (texts[index] === 'LOCKED') throw refusal('blocked', 'This text is locked.');
        if (texts[index] === text) return null;
        const before = xml;
        let i = 0;
        xml = xml.replace(re, (all, open, _old, close) => (i++ === index ? open + escapeXml(text) + close : all));
        return { label: 'Demo typing', change: change(), undo: { before, after: xml } };
      },
      undo(step) {
        if (hooks.failUndo) throw new Error('demo undo failed');
        xml = step.undo.before;
        return change();
      },
      redo(step) {
        xml = step.undo.after;
        return change();
      },
      model: change,
      read(query) {
        if (query.kind !== 'count') throw refusal('invalid', 'Bad question.');
        return textsOf(xml).length;
      },
      snapshot() {
        const now = xml;
        return {
          async build() {
            hooks.builds++;
            if (hooks.beforeBuild) await hooks.beforeBuild();
            const changed = now === original ? [] : [part];
            const alter = new Map(changed.map((name) => [name, [Buffer.from(now, 'utf8')]]));
            if (hooks.touchOther) alter.set(hooks.touchOther, [Buffer.from('<x/>')]);
            const { bytes } = await writeZip(zip, alter);
            return { bytes, parts: { changed, added: [], removed: [] } };
          },
          async verify(bytes) {
            const again = parseZip(bytes);
            if (hooks.failVerify || (await readEntry(again, again.get(part))).toString('utf8') !== now) throw new Error('demo verify failed');
          },
        };
      },
      dispose: () => void hooks.closed++,
    };
  };
}

/** Op: { kind: 'note', text } appends a text object in one incremental section (not shown by a reader; the file stays valid). */
function pdfNoteEngine(hooks) {
  return async (base) => {
    const text = Buffer.from(base).toString('latin1');
    const from = [...text.matchAll(/startxref\s+(\d+)/g)].pop();
    const root = [...text.matchAll(/\/Root\s+(\d+ \d+ R)/g)].pop();
    const size = Math.max(...[...text.matchAll(/\/Size\s+(\d+)/g)].map((m) => Number(m[1])));
    if (!from || !root) throw refusal('blocked', 'The demo cannot edit this PDF.');
    hooks.opened++;
    let notes = [];
    const change = () => ({ notes: [...notes] });
    const section = (list) => {
      const pad = Buffer.from('\n');
      const at = base.length + pad.length;
      const object = `${size} 0 obj\n<${Buffer.from(list.join('\n'), 'utf8').toString('hex')}>\nendobj\n`;
      const tail = `xref\n${size} 1\n${String(at).padStart(10, '0')} 00000 n \ntrailer\n<< /Size ${size + 1} /Root ${root[1]} /Prev ${from[1]} >>\nstartxref\n${at + object.length}\n%%EOF\n`;
      return Buffer.concat([base, pad, Buffer.from(object + tail, 'latin1')]);
    };
    return {
      ops: ['note'],
      parse(raw) {
        if (raw.kind !== 'note' || typeof raw.text !== 'string') throw refusal('invalid', 'Bad op.');
        return raw.text;
      },
      apply(note) {
        notes = [...notes, note];
        return { label: 'Demo note', change: change(), undo: note };
      },
      undo() {
        notes = notes.slice(0, -1);
        return change();
      },
      redo(step) {
        notes = [...notes, step.undo];
        return change();
      },
      model: change,
      snapshot() {
        const now = notes;
        return {
          build: async () => ({ bytes: section(now), incremental: true }),
          async verify(bytes) {
            if (!Buffer.from(bytes).toString('latin1').includes(Buffer.from(now.join('\n'), 'utf8').toString('hex'))) throw new Error('demo verify failed');
          },
        };
      },
      dispose: () => void hooks.closed++,
    };
  };
}

/** Fresh engines and their hooks (counters, and switches that make a step fail). */
function demoEngines() {
  const hooks = { opened: 0, closed: 0, builds: 0 };
  return {
    hooks,
    docx: zipTextEngine('word/document.xml', 'w:t', hooks),
    pptx: zipTextEngine('ppt/slides/slide1.xml', 'a:t', hooks),
    pdf: pdfNoteEngine(hooks),
  };
}

module.exports = { demoEngines, zipTools };
