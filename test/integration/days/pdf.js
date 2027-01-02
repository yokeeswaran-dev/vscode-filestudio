// A day with a PDF in a real VS Code: random actions with mouse, keys and menus, saves in between, undo and redo of everything, Auto Save,
// Preview, a second panel, closed and opened again. What the file must hold is written down here step by step (`doc`), and every saved
// file is read with pdf.js, which shares no code with the engine.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const vscode = require('vscode');
const h = require('../helpers');
const { gridDriver } = require('../webview-driver');
const F = require('../../unit/helpers/pdf-files');

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAoAAAAKCAIAAAACUFjqAAAAEklEQVR42mP8z4APMOGVHbHSAEEsAROxCnMTAAAAAElFTkSuQmCC', 'base64');
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const TAMIL = ['வணக்கம்', 'சென்னை', 'நன்றி', 'தமிழ் உரை'];
const isPlain = (text) => /^[\x20-\x7e\n]*$/.test(text);
/** Text without spaces and line ends: a line can be broken at another place. */
const tight = (text) => text.replace(/\s+/g, '');

function random(seed) {
  let a = (seed * 0x9e3779b9) >>> 0;
  const next = () => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  const int = (from, to) => from + Math.floor(next() * (to - from + 1));
  return { next, int, chance: (p) => next() < p, pick: (list) => list[int(0, list.length - 1)] };
}

// ----- places: u, v = part of the page from the left and from the top, as the reader sees it -----

const toPdf = ({ box: [x1, y1, x2, y2], rotate }, u, v) => {
  const [w, hh] = [x2 - x1, y2 - y1];
  return rotate === 90 ? [x1 + v * w, y1 + u * hh] : rotate === 180 ? [x2 - u * w, y1 + v * hh] : rotate === 270 ? [x2 - v * w, y2 - u * hh] : [x1 + u * w, y2 - v * hh];
};
const rectOf = (page, [u1, v1, u2, v2]) => {
  const [a, b] = [toPdf(page, u1, v1), toPdf(page, u2, v2)];
  return [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[0], b[0]), Math.max(a[1], b[1])];
};
const near = (a, b, by) => a.length === b.length && a.every((v, i) => Math.abs(v - b[i]) <= by);

// ----- reading a file with pdf.js -----

/** What a file holds: pages with their text and comments, values, bookmarks, properties. */
async function read(bytes) {
  const lib = await import('pdfjs-dist/legacy/build/pdf.mjs');
  lib.GlobalWorkerOptions.workerSrc = pathToFileURL(require.resolve('pdfjs-dist/legacy/build/pdf.worker.mjs')).href;
  const task = lib.getDocument({ data: new Uint8Array(bytes), verbosity: 0, stopAtErrors: true });
  const pdf = await task.promise;
  try {
    const keys = new Map();
    const refs = [];
    for (let i = 1; i <= pdf.numPages; i++) {
      const { ref } = await pdf.getPage(i);
      keys.set(`${ref.num}R${ref.gen}`, i - 1);
      refs.push(ref);
    }
    const target = async (dest) => {
      if (typeof dest === 'string') dest = await pdf.getDestination(dest);
      const to = dest?.[0];
      return to && typeof to === 'object' ? keys.get(`${to.num}R${to.gen}`) ?? null : Number.isInteger(to) ? to : null;
    };
    const pages = [];
    const fields = {};
    for (let i = 1; i <= pdf.numPages; i++) {
      const page = await pdf.getPage(i);
      const { items } = await page.getTextContent();
      const annots = [];
      const widgets = [];
      for (const a of await page.getAnnotations({ intent: 'any' })) {
        if (a.subtype === 'Widget') {
          widgets.push({ id: a.id, name: a.fieldName, type: a.fieldType, rect: a.rect, state: a.checkBox ? a.exportValue : a.radioButton ? a.buttonValue : undefined });
          fields[a.fieldName] = a.fieldValue;
        } else if (a.subtype !== 'Popup') {
          annots.push({ id: a.id, type: a.subtype, text: a.contentsObj?.str ?? '', rect: a.rect, ...(a.subtype === 'Link' ? { href: a.unsafeUrl ?? a.url ?? null, to: a.dest ? await target(a.dest) : null } : {}), ...(a.inReplyTo ? { replyTo: a.inReplyTo } : {}) });
        }
      }
      pages.push({ text: items.map((item) => item.str).join(' '), box: page.view, rotate: page.rotate, annots, widgets });
    }
    const marks = async (list) => Promise.all((list ?? []).map(async (mark) => ({ title: mark.title, to: await target(mark.dest), kids: await marks(mark.items) })));
    const { info } = await pdf.getMetadata();
    return { pages, fields, marks: await marks(await pdf.getOutline()), props: { Title: info.Title ?? '', Author: info.Author ?? '' } };
  } finally {
    await task.destroy();
  }
}

/** The same as what this file writes down. `keys`: a name for each page that stays with it. */
function docOf(found, newKey) {
  const keys = found.pages.map(() => newKey());
  const to = (i) => (i === null || i === undefined ? null : keys[i]);
  const marks = (list) => list.map((mark) => ({ title: mark.title, to: to(mark.to), kids: marks(mark.kids) }));
  return {
    pages: found.pages.map((page, i) => ({
      key: keys[i], texts: page.text ? [page.text] : [], exact: true, box: page.box, full: page.box, rotate: page.rotate, marks: {},
      annots: page.annots.map((a) => ({ ...a, ...(a.type === 'Link' ? { to: to(a.to) } : {}), own: false })),
      widgets: page.widgets.map((w) => ({ ...w, own: false })),
    })),
    fields: found.fields, names: [...new Set(found.pages.flatMap((page) => page.widgets.map((w) => w.name)))], marks: marks(found.marks), props: found.props,
  };
}

/** Compares a file with what is written down; the ids of copies are taken over. */
async function compare(bytes, doc, what) {
  const found = await read(bytes);
  const is = (a, b, more) => assert.deepEqual(a, b, `${what}: ${more}\n  file:     ${JSON.stringify(a)}\n  expected: ${JSON.stringify(b)}`);
  is(found.pages.length, doc.pages.length, 'number of pages');
  const at = (key) => {
    const i = doc.pages.findIndex((page) => page.key === key);
    return i < 0 ? null : i;
  };
  doc.pages.forEach((page, i) => {
    const now = found.pages[i];
    const name = `page ${i + 1}`;
    is(now.rotate, page.rotate, `${name}, rotation`);
    assert.ok(near(now.box, page.box, 0.6), `${what}: ${name}, box ${now.box} instead of ${page.box}`);
    const parts = [...page.texts, ...Object.values(page.marks).flat()].filter(isPlain).map(tight);
    const text = tight(now.text);
    const cut = !near(page.box, page.full, 0.01);
    if (page.exact && !cut) is([...text].sort().join(''), [...parts.join('')].sort().join(''), `${name}, letters of the text ("${now.text}" / "${parts.join('|')}")`);
    // (pdf.js does not read what is cropped away: there can be less, but nothing else)
    for (const part of cut ? [] : parts) assert.ok(text.includes(part), `${what}: ${name}, the text "${part}" is not in "${now.text}"`);
    if (page.exact && cut) {
      const rest = [...parts.join('')];
      for (const letter of text) assert.ok(rest.includes(letter) && rest.splice(rest.indexOf(letter), 1), `${what}: ${name}, "${now.text}" is not a part of "${parts.join('|')}"`);
    }
    const left = [...now.annots];
    const same = (a, b) => a.type === b.type && a.text === b.text && (!a.rect || near(a.rect, b.rect, 1.6));
    const missing = [];
    for (const annot of [...page.annots].sort((a, b) => !a.id - !b.id)) {
      const n = left.findIndex((b) => (annot.id ? b.id === annot.id : !page.annots.some((a) => a.id === b.id) && same(annot, b)));
      if (n < 0 || !same(annot, left[n])) {
        missing.push(`${JSON.stringify(annot)} (there: ${JSON.stringify(left[n])})`);
        continue;
      }
      const [b] = left.splice(n, 1);
      annot.id = b.id;
      if (annot.type === 'Link') is([b.href ?? null, b.to], [annot.href ?? null, annot.to === null ? null : at(annot.to)], `${name}, target of the link ${annot.id}`);
      annot.found = b;
    }
    assert.ok(!missing.length && !left.length, `${what}: ${name}, comments\n  missing: ${missing.join('\n           ')}\n  too many: ${JSON.stringify(left)}`);
    for (const annot of page.annots) {
      if (annot.replyTo) is(annot.found.replyTo, annot.replyTo.id ?? annot.replyTo, `${name}, answer to`);
      delete annot.found;
    }
    is(now.widgets.map((w) => w.name).sort(), page.widgets.map((w) => w.name).sort(), `${name}, form fields`);
    for (const w of page.widgets) {
      const b = now.widgets.find((x) => (w.id ? x.id === w.id : x.name === w.name && near(x.rect, w.rect, 1.6)));
      assert.ok(b && near(b.rect, w.rect, 1.6), `${what}: ${name}, place of the field ${w.name}: ${b?.rect} instead of ${w.rect}`);
      w.id = b.id;
    }
  });
  for (const name of new Set(doc.pages.flatMap((page) => page.widgets.map((w) => w.name)))) is(found.fields[name] ?? '', doc.fields[name] ?? '', `value of the field ${name}`);
  const marks = (list, by) => list.map((mark) => ({ title: mark.title, to: by(mark.to), kids: marks(mark.kids, by) }));
  is(marks(found.marks, (to) => to), marks(doc.marks, (to) => (to === null ? null : at(to))), 'bookmarks');
  is(found.props, doc.props, 'properties');
}

// ----- the day -----

module.exports = async (seed, steps) => {
  const R = random(seed);
  let count = 0;
  const newKey = () => `p${++count}`;
  const word = (kind) => `${kind}${seed}x${++count}`;
  const log = [];
  const say = (text) => log.push(`${log.length}. ${text}`);
  const ext = h.extension();
  const api = ext.isActive ? ext.exports : await ext.activate();
  await h.closeAll();
  const mark = h.logMark();
  const name = `day-${seed}.pdf`;
  const uri = h.fileUri(name);
  const { fsPath } = uri;
  const original = process.env.FS_IT_DAYS_FILE ? fs.readFileSync(process.env.FS_IT_DAYS_FILE) : F.rich({ pages: 6, layout: seed % 2 ? 'table' : 'stream' });
  fs.writeFileSync(fsPath, original);
  const other = F.rich({ pages: 3 });
  const small = F.write(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 400] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>', { dict: '', data: Buffer.from('BT /F1 20 Tf 40 200 Td (Small file) Tj ET') }, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>']);

  let doc = docOf(await read(original), newKey);
  /** States before each step: null = one in the middle of a typed text, which is not compared. */
  let undo = [];
  let redo = [];
  let base = original; // the bytes of the file when it was opened
  const copyOf = (value) => structuredClone(value);
  const config = vscode.workspace.getConfiguration('files');
  let auto = false;
  let t;
  const state = () => api.state(uri.toString());

  // ----- the page -----
  const drawn = () => h.waitFor(() => t.eval(() => !document.querySelector('.pe-ghost, .pe-pending, .pe-curtain, .pe-layer[aria-busy]') && !!document.querySelector('.pdfViewer .page[data-loaded="true"]')), { timeout: 30_000, message: 'the page to be drawn' });
  const driver = async (shows, last) => {
    const made = await gridDriver(shows, 1, last);
    // (the scripted mouse is faster than the drawing of a list that was just scrolled)
    made.click = async (sel, label, opts) => {
      let last;
      const box = await h.waitFor(async () => {
        const now = await made.need('box', sel, label);
        const same = last && Math.abs(now.cx - last.cx) < 1 && Math.abs(now.cy - last.cy) < 1;
        last = now;
        return same && now;
      }, { interval: 30, message: `${sel} ${label ?? ''} to stay where it is` });
      await made.clickAt(box, opts);
    };
    return made;
  };
  const connect = async () => {
    t = await driver(() => !!document.querySelector('.pdfViewer .page[data-loaded="true"]') && document.visibilityState !== undefined);
  };
  const openPanel = () => t.eval(() => (document.querySelector('.pe-pages:not([hidden])') ? 'pages' : document.querySelector('.pe-comments:not([hidden])') ? 'comments' : document.querySelector('.pdf-sidebar:not([hidden])') ? 'marks' : ''));
  const edit = async () => {
    await t.click('.pdf-modes button', 'Edit');
    await t.need('box', '.pe-tools');
    await still();
  };
  /** Until all pages are loaded they have the size of the first one, and everything moves. */
  const still = async () => {
    let before;
    await h.waitFor(async () => {
      const now = await t.eval(() => document.querySelectorAll('.pe-page').length && JSON.stringify([...document.querySelectorAll('.pdfViewer .page, .pe-page')].map((e) => Object.values(e.getBoundingClientRect().toJSON()).map(Math.round))));
      const same = now && now === before;
      before = now;
      return same;
    }, { timeout: 30_000, interval: 150, message: 'the pages to stay where they are' });
  };
  const wide = ['workbench.action.closeSidebar', 'workbench.action.closeAuxiliaryBar'];
  const open = async () => {
    await h.openWith(uri);
    await h.waitFor(() => state().viewReady, { timeout: 60_000, message: 'the page to be ready' });
    await connect();
    await edit();
  };
  const status = () => t.eval(() => document.querySelector('.pdf-say:not([hidden])')?.textContent ?? '');

  /** Why the last step was not done; other sentences on the page are no refusal. */
  const reason = async () => {
    const text = await status();
    return /^(Collecting|This form (checks|calculates))/.test(text) ? '' : text;
  };

  /**
   * One step of the user. `act`: what the user does; `change`: what is in the file afterwards. false: it was refused with a reason.
   * `more`: a typed text that Auto Save may have sent in parts.
   */
  const step = async (what, act, change, { more = false, many = 1, wait = !R.chance(0.3) } = {}) => {
    say(what);
    const from = state().version;
    const before = copyOf(doc);
    const record = api.record(uri.toString());
    await act();
    const end = Date.now() + 15_000;
    let refused = '';
    while (state().version < from + many && !refused) {
      if (Date.now() > end) throw new Error(`"${what}": the host got ${state().version - from} of ${many} changes. The page says: "${await status()}"`);
      await sleep(40);
      refused = await reason();
    }
    // (a refusal can come with a new version too: the page gets the whole state again)
    if (!refused && wait) {
      await drawn();
      refused = await reason();
    }
    if (refused) {
      say(`  refused: ${refused}`);
      console.log(`    [seed ${seed}] refused: ${what}: ${refused}`);
      await drawn();
      return false;
    }
    if (wait || more) await drawn();
    for (let last = -1; more && last !== state().version; await sleep(400)) last = state().version;
    const made = state().version - from;
    if (process.env.FS_IT_DAYS_TRACE) say(`  host, version ${from} -> ${state().version}: ${JSON.stringify(record.stop().flat().map((m) => ({ ...m, change: undefined, model: undefined, contents: m.change?.contents?.flatMap((c) => c.annots.map((a) => `${a.id} ${a.rect}`)) }))).slice(0, 3000)}`);
    else record.stop();
    if (!more) assert.equal(made, many, `"${what}": number of changes`);
    undo.push(before, ...Array(made - 1).fill(null));
    redo = [];
    await change();
    return true;
  };

  /** Goes to a page (number from 0) and returns free places there. */
  const go = async (n) => {
    if (await t.eval(() => document.querySelector('.pdf-page-input').disabled)) await drawn();
    await t.click('.pdf-page-input');
    await selectAll();
    await t.type(String(n + 1));
    await t.press('Enter');
    await drawn();
    const top = R.next();
    await t.eval((n, top) => {
      const c = document.querySelector('.pdf-container');
      const p = document.querySelectorAll('.pdfViewer .page')[n];
      c.scrollTop = p.offsetTop + Math.max(0, p.offsetHeight - c.clientHeight) * top;
    }, n, top);
    await h.waitFor(() => t.eval((n) => !!document.querySelector(`.pe-page[aria-label^="Page ${n + 1}:"]`) && document.querySelectorAll('.pdfViewer .page')[n].dataset.loaded === 'true', n), { message: `page ${n + 1} on the screen` });
    await drawn();
  };
  /** A place for a box of this size (pixels) on the page where nothing else is. */
  const free = (n, w, hh) => t.eval((n, w, hh, tries) => {
    const el = document.querySelector(`.pe-page[aria-label^="Page ${n + 1}:"]`);
    if (!el) return null;
    const [r, c] = [el.getBoundingClientRect(), document.querySelector('.pdf-container').getBoundingClientRect()];
    const area = [Math.max(r.left, c.left) + 14, Math.max(r.top, c.top) + 14, Math.min(r.right, c.right - 20) - 14, Math.min(r.bottom, c.bottom - 20) - 14];
    const taken = [...document.querySelectorAll('.pe-annot, .pe-field, .pe-hit, .pdf-say:not([hidden]), .pdf-findbar:not([hidden])')].map((e) => e.getBoundingClientRect());
    for (const [a, b] of tries) {
      const [x, y] = [area[0] + a * (area[2] - area[0] - w), area[1] + b * (area[3] - area[1] - hh)];
      if (x < area[0] || y < area[1] || taken.some((q) => q.left < x + w + 8 && q.right > x - 8 && q.top < y + hh + 8 && q.bottom > y - 8)) continue;
      return { cx: x, cy: y, to: { cx: x + w, cy: y + hh }, part: [(x - r.left) / r.width, (y - r.top) / r.height, (x + w - r.left) / r.width, (y + hh - r.top) / r.height] };
    }
    return null;
  }, n, w, hh, Array.from({ length: 60 }, () => [R.next(), R.next()]));
  /** The comments (or fields made here) on the screen of a page, with their places. */
  const shown = (n) => t.eval((n) => {
    const el = document.querySelector(`.pe-page[aria-label^="Page ${n + 1}:"]`);
    if (!el) return [];
    const r = el.getBoundingClientRect();
    return [...el.querySelectorAll('.pe-annot')].map((e) => {
      const b = e.getBoundingClientRect();
      return { id: e.dataset.id, kind: /pe-annot-(\w+)/.exec(e.className)[1], part: [(b.left - r.left) / r.width, (b.top - r.top) / r.height, (b.right - r.left) / r.width, (b.bottom - r.top) / r.height] };
    });
  }, n);
  /** Not written down yet. (the comments of a copied page get their ids with the next save: they are known by their place) */
  const unknown = (page, a) => !page.annots.some((b) => b.id === a.id || (!b.id && b.rect && near(b.rect, rectOf(page, a.part), 3)));
  /** Writes down a comment that the page shows now. */
  const added = async (n, type, entries) => {
    const page = doc.pages[n];
    const fresh = await h.waitFor(async () => {
      const list = (await shown(n)).filter((a) => unknown(page, a) && a.kind !== 'field');
      return list.length === 1 && list;
    }, { message: `the new ${type} on page ${n + 1}` }).catch(async (err) => {
      err.message += ` (there: ${JSON.stringify(await t.eval(() => [document.querySelector('.pdf-container').scrollTop, ...[...document.querySelectorAll('.pe-page')].map((e) => [e.getAttribute('aria-label'), ...[...e.querySelectorAll('.pe-annot')].map((a) => `${a.dataset.id} ${a.className}`)])]))})`;
      throw err;
    });
    page.annots.push({ id: fresh[0].id, type, rect: rectOf(page, fresh[0].part), own: true, ...entries });
    return page.annots.at(-1);
  };
  const side = async (want) => {
    const panel = await openPanel(); // '', 'pages', 'comments' or 'marks'
    if (panel === want) return;
    const button = { pages: ['.pe-tools button', 'Pages'], comments: ['.pe-tools button', 'Comments'], marks: ['.pdf-toolbar button', 'Outline'] };
    await t.click(...button[want || panel]);
    if (want === 'pages') await h.waitFor(() => t.eval((n) => document.querySelectorAll('.pe-thumb-item').length === n, doc.pages.length), { message: 'the pages in the panel' });
    await still();
  };
  const escape = async () => {
    for (let i = 0; i < 3; i++) await t.press('Escape');
    await t.eval(() => document.querySelector('.pdf-container').focus({ preventScroll: true }));
  };
  /** VS Code selects the text a moment after the key: letters typed before that would be lost. */
  const selectAll = async () => {
    await t.press('Control+a');
    await h.waitFor(() => t.eval(() => { const e = document.activeElement; return typeof e.value !== 'string' || e.type === 'number' || (e.selectionStart === 0 && e.selectionEnd === e.value.length); }), { interval: 20, message: 'the text to be selected' });
    await sleep(60);
  };
  const typeText = async (text) => {
    const stop = R.chance(0.3) ? R.int(1, text.length - 1) : -1;
    for (const [i, ch] of [...text].entries()) {
      if (i === stop) await sleep(R.int(200, 900));
      if (ch === '\n') await t.press('Enter');
      else await t.type(ch);
    }
  };
  const somePage = () => R.int(0, doc.pages.length - 1);
  const someText = (kind) => `${word(kind)}${R.chance(0.3) ? ` ${R.pick(TAMIL)}` : ''}${R.chance(0.2) ? '\nsecond line' : ''}`;
  const fill = async (sel, text) => {
    await t.eval((sel) => { const e = document.querySelector(sel); e.focus(); e.select?.(); }, sel);
    await selectAll();
    if (text) await typeText(text);
    else await t.press('Delete');
  };
  const choose = (sel, value) => t.eval((sel, value) => { const e = document.querySelector(sel); e.focus(); e.value = value; e.dispatchEvent(new Event('input', { bubbles: true })); e.dispatchEvent(new Event('change', { bubbles: true })); }, sel, value);
  const okay = () => t.click('.pe-dialog-buttons button:not(.fv-btn-secondary)');
  const menuItem = (part) => h.waitFor(() => t.eval((part) => { const b = [...document.querySelectorAll('.pe-menu [role^="menuitem"]')].find((b) => b.textContent.includes(part)); if (!b) return false; if (b.disabled || b.getAttribute('aria-disabled') === 'true') throw new Error(`"${part}" is off: ${b.title}`); const r = b.getBoundingClientRect(); return { cx: r.left + r.width / 2, cy: r.top + r.height / 2 }; }, part), { message: `"${part}" in the menu` }).then((p) => t.clickAt(p));
  const pagesTool = async (label) => {
    const p = await h.waitFor(() => t.eval((label) => { const b = [...document.querySelectorAll('.pe-pages-bar button')].find((b) => b.getAttribute('aria-label').startsWith(label)); if (!b || b.disabled) return false; const r = b.getBoundingClientRect(); return { cx: r.left + r.width / 2, cy: r.top + r.height / 2 }; }, label), { message: `the page tool "${label}"` });
    await t.clickAt(p);
  };
  const thumb = async (n, opts) => {
    await side('pages');
    await t.click('.pe-thumb-item', `Page ${n + 1}`, opts);
    const chosen = () => t.eval(() => [...document.querySelectorAll('.pe-thumb-item[aria-selected="true"]')].map((e) => e.getAttribute('aria-label')));
    await h.waitFor(async () => (await chosen()).at(-1) === `Page ${n + 1}`, { timeout: 3000, message: 'the click' }).catch(async () => { throw new Error(`a click on page ${n + 1} in the panel chose ${await chosen()}`); });
  };
  /** The next question for a file is answered with these. */
  const files = (list) => t.eval((list) => {
    const { click } = HTMLInputElement.prototype;
    HTMLInputElement.prototype.click = function () {
      HTMLInputElement.prototype.click = click;
      const data = new DataTransfer();
      for (const [name, text] of list) data.items.add(new File([Uint8Array.from(atob(text), (c) => c.charCodeAt(0))], name, { type: name.endsWith('.pdf') ? 'application/pdf' : 'image/png' }));
      this.files = data.files;
      this.dispatchEvent(new Event('change'));
    };
  }, list.map(([name, bytes]) => [name, bytes.toString('base64')]));
  /** Pages that go in front of `at`; their fields get free names. */
  const putIn = (pages, fields, at) => {
    const names = new Map();
    for (const old of new Set(pages.flatMap((page) => page.widgets.map((w) => w.name)))) {
      let now = old;
      for (let i = 2; doc.names.includes(now); i++) now = `${old}_${i}`;
      doc.names.push(now);
      names.set(old, now);
      doc.fields[now] = copyOf(fields[old]);
    }
    for (const page of pages) for (const w of page.widgets) w.name = names.get(w.name);
    doc.pages.splice(at, 0, ...pages);
  };
  /** Copies of pages with new names; links to pages that do not come along go nowhere. */
  const fresh = (pages, stay = false) => {
    const keys = new Map(pages.map((page) => [page.key, newKey()]));
    return pages.map((page) => {
      const next = copyOf(page);
      next.key = keys.get(page.key);
      const ids = new Map();
      for (const a of next.annots) {
        ids.set(a.id, a);
        a.id = null;
        if (a.type === 'Link' && a.to) a.to = keys.get(a.to) ?? (stay ? a.to : null);
      }
      for (const a of next.annots) if (a.replyTo) a.replyTo = ids.get(a.replyTo) ?? a.replyTo;
      for (const w of next.widgets) w.id = null;
      return next;
    });
  };

  // ----- saving and comparing -----
  const check = async (what) => {
    const bytes = fs.readFileSync(fsPath);
    assert.equal(Buffer.compare(bytes.subarray(0, base.length), base), 0, `${what}: the old bytes are the start of the file`);
    await compare(bytes, doc, what);
    for (const page of doc.pages) for (const a of page.annots) if (a.replyTo?.id) a.replyTo = a.replyTo.id;
  };
  const save = async (what = 'save') => {
    say(what);
    await t.press('Control+s');
    await h.waitFor(() => !state().dirty && !h.isDirty(uri), { timeout: 90_000, message: 'the save' }); // (Windows can hold a new file for many seconds)
    await check(what);
  };
  const back = async (n, key = 'Control+z', [from, to] = [undo, redo]) => {
    for (let i = 0; i < n && from.length; i++) {
      const { version } = state();
      await t.press(key);
      await h.waitFor(() => state().version > version, { message: `${key}, step ${i + 1} of ${n}` });
      to.push(doc);
      doc = from.pop();
    }
  };
  const forward = (n) => back(n, 'Control+y', [redo, undo]);
  /** The state now is one in the middle of a typed text when its snapshot was null. */
  const known = (list, n) => list.length >= n && list[list.length - n] !== null;

  // ----- actions -----
  const actions = {
    text: [7, async () => {
      const n = somePage();
      await go(n);
      const at = await free(n, 190, 60);
      if (!at) return false;
      const text = someText('Box');
      return step(`text box on page ${n + 1}: ${JSON.stringify(text)}`, async () => {
        await t.click('.pe-tools button', 'Add text');
        await t.clickAt(at);
        await typeText(text);
        await t.press('Escape');
      }, () => added(n, 'FreeText', { text }), { more: auto });
    }],
    ink: [4, async () => {
      const n = somePage();
      await go(n);
      const many = R.chance(0.4) ? 3 : 1;
      const at = await free(n, 120, 30 * many);
      if (!at) return false;
      // Quickly after each other, without waiting for the answers.
      return step(`${many} drawing(s) on page ${n + 1}`, async () => {
        await t.click('.pe-tools button', 'Draw');
        for (let i = 0; i < many; i++) await t.drag({ cx: at.cx, cy: at.cy + i * 30 }, { cx: at.cx + 110, cy: at.cy + i * 30 + 12 });
        await t.press('Escape');
      }, async () => {
        const page = doc.pages[n];
        const list = await h.waitFor(async () => {
          const list = (await shown(n)).filter((a) => unknown(page, a));
          return list.length === many && list;
        }, { message: 'the drawings' });
        for (const a of list) page.annots.push({ id: a.id, type: 'Ink', text: '', rect: rectOf(page, a.part), own: true });
        for (let i = 1; i < many; i++) {
          const middle = copyOf(doc);
          middle.pages[n].annots.length -= many - i;
          undo[undo.length - many + i] = middle;
        }
      }, { many });
    }],
    shape: [5, async () => {
      const n = somePage();
      await go(n);
      const at = await free(n, R.int(50, 130), R.int(30, 70));
      if (!at) return false;
      const [label, type] = R.pick([['Rectangle', 'Square'], ['Ellipse', 'Circle'], ['Line', 'Line'], ['Arrow', 'Line']]);
      return step(`${label} on page ${n + 1}`, async () => {
        await t.click('.pe-tools button', 'Add shape');
        await menuItem(label);
        await t.drag(at, at.to);
      }, async () => {
        const made = await added(n, type, { text: '' });
        const drawnAt = rectOf(doc.pages[n], at.part);
        if (type !== 'Line') assert.ok(near(made.rect, drawnAt, 4), `${label}: ${made.rect} instead of ${drawnAt}`);
      });
    }],
    stamp: [3, async () => {
      const n = somePage();
      await go(n);
      const text = R.pick(['Approved', 'Draft', 'Confidential', null]) ?? `${word('S')}${R.chance(0.5) ? ` ${R.pick(TAMIL)}` : ''}`;
      const place = await middle();
      if (place < 0) return false;
      return step(`stamp "${text}"`, async () => {
        await t.click('.pe-tools button', 'Add stamp');
        if (/^S\d/.test(text)) {
          await menuItem('Own text');
          await t.need('box', '.pe-dialog');
          await typeText(text);
          await okay();
        } else await menuItem(text);
      }, () => added(place, 'Stamp', { text }));
    }],
    note: [4, async () => {
      const n = somePage();
      await go(n);
      const at = await free(n, 30, 30);
      if (!at) return false;
      const text = someText('Note');
      return step(`note on page ${n + 1}: ${JSON.stringify(text)}`, async () => {
        await t.click('.pe-tools button', 'Add note');
        await t.clickAt({ cx: at.cx + 8, cy: at.cy + 20 });
        await t.need('box', '.pe-note textarea');
        await typeText(text);
        await t.press(R.pick(['Escape', 'Control+Enter']));
      }, () => added(n, 'Text', { text }), { more: auto });
    }],
    answer: [4, async () => {
      const found = doc.pages.flatMap((page, n) => page.annots.filter((a) => a.id && a.type !== 'Link' && !a.replyTo).map((a) => ({ a, n })));
      if (!found.length) return false;
      const { a, n } = R.pick(found);
      const text = someText('Answer');
      await drawn();
      await side('comments');
      await t.need('box', `[data-part="${a.id}"] [data-do="reply"]`);
      await t.eval((id) => document.querySelector(`[data-part="${id}"]`).scrollIntoView({ block: 'center' }), a.id);
      return step(`answer to ${a.id} on page ${n + 1}`, async () => {
        await t.click(`[data-part="${a.id}"] [data-do="reply"]`);
        await t.need('box', '.pe-comment-write textarea');
        await typeText(text);
        await t.press('Control+Enter');
      }, async () => {
        const page = doc.pages[n];
        const id = await h.waitFor(() => t.eval((thread, known) => [...document.querySelectorAll(`.pe-comment[data-thread="${thread}"] .pe-comment-answer`)].map((e) => e.dataset.part).find((id) => !known.includes(id)), a.id, page.annots.map((x) => x.id)), { message: 'the answer in the list' });
        page.annots.push({ id, type: 'Text', text, replyTo: a.id, rect: null, own: true });
      }, { more: auto });
    }],
    link: [4, async () => {
      const n = somePage();
      await go(n);
      const at = await free(n, 90, 24);
      if (!at) return false;
      const to = R.chance(0.5) ? somePage() : null;
      return step(`link on page ${n + 1} to ${to === null ? 'the web' : `page ${to + 1}`}`, async () => {
        await t.click('.pe-tools button', 'Add link');
        await t.drag(at, at.to);
        await t.need('box', '.pe-dialog');
        if (to === null) await t.type('example.org/a');
        else {
          await choose('.pe-dialog select', 'page');
          await fill('.pe-dialog input[type="number"]', String(to + 1));
        }
        await t.press('Enter');
      }, () => added(n, 'Link', { text: '', href: to === null ? 'https://example.org/a' : null, to: to === null ? null : doc.pages[to].key }));
    }],
    highlight: [4, async () => {
      const n = R.pick(doc.pages.map((page, i) => (/needle|Small/.test(page.texts.join()) ? i : -1)).filter((i) => i >= 0).concat(-1));
      if (n < 0) return false;
      await go(n);
      const line = await t.eval((n) => {
        const c = document.querySelector('.pdf-container').getBoundingClientRect();
        const span = [...document.querySelectorAll('.pdfViewer .page')[n].querySelectorAll('.textLayer span:not(.markedContent)')].find((e) => /^(Page \d+ needle|Small file)$/.test(e.textContent));
        const r = span?.getBoundingClientRect();
        if (!r || r.top < c.top + 5 || r.bottom > c.bottom - 25 || r.left < c.left + 5 || r.right > c.right - 25) return null;
        const wide = r.width > r.height;
        const [a, b] = wide ? [[r.left + 1, r.top + r.height / 2], [r.right - 1, r.top + r.height / 2]] : [[r.left + r.width / 2, r.top + 1], [r.left + r.width / 2, r.bottom - 1]];
        return [a, b].every(([x, y]) => document.elementFromPoint(x, y) === span) ? [{ cx: a[0], cy: a[1] }, { cx: b[0], cy: b[1] }] : null;
      }, n);
      if (!line) return false;
      const [tool, type] = R.pick([['Highlight text', 'Highlight'], ['Underline text', 'Underline'], ['Strike through text', 'StrikeOut']]);
      const tools = await t.labels('.pe-tools button');
      const label = tools.find((x) => x.startsWith(tool.split(' ')[0])) ?? tool;
      return step(`${label} on page ${n + 1}`, async () => {
        await t.click('.pe-tools button', label);
        await t.drag(...line);
      }, async () => {
        await added(n, type, { text: undefined });
        const a = doc.pages[n].annots.at(-1);
        a.text = await t.eval((id) => document.querySelector(`.pe-annot[data-id="${id}"]`).getAttribute('aria-label').replace(/^[^:]*:? ?/, ''), a.id);
        await t.press('Escape');
      });
    }],
    signature: [3, async () => {
      await go(somePage());
      const n = await middle();
      if (n < 0) return false;
      const typed = R.chance(0.5);
      return step(`signature, ${typed ? 'typed' : 'drawn'}`, async () => {
        await t.click('.pe-tools button', 'Add signature');
        const pad = await t.need('box', '.pe-pad');
        if (typed) await fill('.pe-sign-name', 'Asha Rao');
        else {
          await fill('.pe-sign-name', '');
          await t.drag({ cx: pad.x + 40, cy: pad.y + 40 }, { cx: pad.x + 180, cy: pad.y + 90 });
        }
        await okay();
      }, () => added(n, typed ? 'Stamp' : 'Ink', { text: 'Signature' }));
    }],
    picture: [3, async () => {
      await go(somePage());
      const n = await middle();
      if (n < 0) return false;
      await files([['red.png', PNG]]);
      return step('picture', () => t.click('.pe-tools button', 'Add picture'), () => added(n, 'Stamp', { text: '' }));
    }],
    field: [9, async () => {
      const list = doc.pages.flatMap((page, n) => page.widgets.filter((w) => w.id && ['Tx', 'Btn', 'Ch'].includes(w.type) && !/^locked/.test(w.name)).map((w) => ({ w, n })));
      if (!list.length) return false;
      const { w, n } = R.pick(list);
      await go(n);
      const sel = `.pe-field[data-box="${w.id}"]`;
      if (!(await t.eval((sel) => !!document.querySelector(`${sel} input, ${sel} textarea, ${sel} select`), sel))) return false; // cropped away
      await t.eval((sel) => document.querySelector(sel).scrollIntoView({ block: 'center' }), sel);
      await sleep(100);
      const kind = await t.eval((sel) => { const e = document.querySelector(sel).querySelector('input, textarea, select'); return e.type; }, sel);
      const box = await t.need('box', sel);
      if (!(await t.eval((x, y, sel) => !!document.elementFromPoint(x, y)?.closest(sel), box.cx, box.cy, sel))) return false; // something lies over it
      if (kind === 'text' || kind === 'textarea') {
        const text = kind === 'text' ? `${word('V')}${R.chance(0.3) ? ` ${R.pick(TAMIL)}` : ''}` : someText('V');
        return step(`field ${w.name}: ${JSON.stringify(text)}`, async () => {
          await t.clickAt(box);
          await selectAll();
          await typeText(text);
          await t.press('Tab');
        }, () => { doc.fields[w.name] = text; }, { more: auto });
      }
      if (kind === 'checkbox') return step(`check box ${w.name}`, () => t.clickAt(box), () => { doc.fields[w.name] = doc.fields[w.name] === w.state ? 'Off' : w.state; });
      if (kind === 'radio') {
        if (doc.fields[w.name] === w.state) return false; // one has to stay chosen
        return step(`radio button ${w.name}: ${w.state}`, () => t.clickAt(box), () => { doc.fields[w.name] = w.state; });
      }
      const options = await t.eval((sel) => [...document.querySelector(`${sel} select`).options].map((o) => o.value), sel);
      if (kind === 'select-one') {
        const now = [].concat(doc.fields[w.name])[0] ?? '';
        const at = Math.max(0, options.indexOf(now));
        const key = at < options.length - 1 ? 'ArrowDown' : 'ArrowUp';
        return step(`dropdown ${w.name}: ${key}`, async () => {
          await t.eval((sel) => document.querySelector(`${sel} select`).focus(), sel);
          await t.press(key);
        }, () => { doc.fields[w.name] = [options[at + (key === 'ArrowDown' ? 1 : -1)]]; });
      }
      // (a list: the first key chooses the next entry and nothing else)
      await t.eval((sel) => document.querySelector(`${sel} select`).focus(), sel);
      const text = R.pick(options.filter((o) => o !== [].concat(doc.fields[w.name]).join()));
      return step(`list ${w.name}: ${text}`, async () => {
        await t.eval((sel, text) => { const s = document.querySelector(`${sel} select`); for (const o of s.options) o.selected = o.value === text; s.dispatchEvent(new Event('input', { bubbles: true })); }, sel, text);
        await t.press('Tab');
      }, () => { doc.fields[w.name] = [text]; });
    }],
    change: [8, async () => {
      const found = doc.pages.flatMap((page, n) => page.annots.filter((a) => a.id && a.own && !a.replyTo && !['Highlight', 'Underline', 'StrikeOut'].includes(a.type)).map((a) => ({ a, n })));
      if (!found.length) return false;
      const { a, n } = R.pick(found);
      const page = () => doc.pages[n];
      await go(n);
      const sel = `.pe-annot[data-id="${a.id}"]`;
      if (!(await t.eval((sel) => !!document.querySelector(sel), sel))) return false; // cropped away
      await t.eval((sel) => { document.querySelector(sel).scrollIntoView({ block: 'center' }); document.querySelector(sel).focus(); }, sel);
      await t.press(' ');
      await h.waitFor(() => t.eval((sel) => document.querySelector(sel)?.getAttribute('aria-pressed') === 'true', sel), { message: 'the comment to be selected' });
      const place = async () => {
        const now = (await shown(n)).find((x) => x.id === a.id);
        return now && rectOf(page(), now.part);
      };
      const mine = () => page().annots.find((x) => x.id === a.id);
      const way = R.pick(['drag', 'keys', 'delete', 'text', 'colour', 'size']);
      if (way === 'delete') return step(`delete ${a.type} ${a.id} on page ${n + 1}`, () => t.press('Delete'), () => { page().annots = page().annots.filter((x) => x.id !== a.id && x.replyTo !== a.id); });
      if (way === 'keys') {
        const old = await place();
        return step(`move ${a.type} ${a.id} with the keys`, async () => {
          const [x, y] = [R.pick(['ArrowLeft', 'ArrowRight']), R.pick(['ArrowUp', 'ArrowDown'])];
          for (let i = 0; i < 3; i++) await t.press(x);
          await t.press(`Shift+${y}`);
        }, async () => {
          await drawn();
          mine().rect = await place();
          assert.notDeepEqual(mine().rect, old);
        }, { wait: true });
      }
      if (way === 'drag' && a.type !== 'Line' && a.type !== 'Square') {
        const b = await t.need('box', sel);
        const old = await place();
        if (!(await t.eval((x, y, sel) => { const e = document.elementFromPoint(x, y); return !!e?.closest(sel) && !e.dataset.side; }, b.cx, b.cy, sel))) return false; // (the handles of a very small one cover it)
        const r = await t.eval((n) => { const r = document.querySelector(`.pe-page[aria-label^="Page ${n + 1}:"]`).getBoundingClientRect(); return [r.width, r.height]; }, n);
        const [dx, dy] = [R.pick([-40, 30]), R.pick([-25, 35])];
        return step(`drag ${a.type} ${a.id} by ${dx}, ${dy}`, () => t.drag(b, { cx: b.cx + dx, cy: b.cy + dy }), async () => {
          await drawn();
          const now = await place();
          const [p, q] = [toPdf(page(), 0, 0), toPdf(page(), dx / r[0], dy / r[1])];
          const inside = [now[0] - page().box[0], now[1] - page().box[1], page().box[2] - now[2], page().box[3] - now[3]].every((v) => v > 2);
          if (inside) assert.ok(near(now, old.map((v, i) => v + q[i % 2] - p[i % 2]), 2), `dragged to ${now} from ${old} by ${q[0] - p[0]}, ${q[1] - p[1]}`);
          mine().rect = now;
        }, { wait: true });
      }
      if (way === 'text' && ['FreeText', 'Text', 'Square', 'Circle', 'Ink', 'Line'].includes(a.type)) {
        const text = someText('New');
        return step(`new text for ${a.type} ${a.id}: ${JSON.stringify(text)}`, async () => {
          await t.press('Enter');
          await t.need('box', a.type === 'FreeText' ? '.pe-typing' : '.pe-note textarea');
          await selectAll();
          await typeText(text);
          await t.press('Escape');
        }, async () => {
          await drawn();
          mine().text = text;
          if (a.type === 'FreeText') mine().rect = await place();
        }, { more: auto, wait: true });
      }
      const options = await t.labels('.pe-options button');
      if (way === 'colour' && options.some((x) => /^(Colour|Line colour)$/.test(x))) {
        const now = await t.eval(() => document.querySelector('.pe-options .pe-dot').style.backgroundColor);
        await t.click('.pe-options [data-opt="color"]');
        await t.need('box', '.pe-colors button');
        const pick = await t.eval((now) => { const list = [...document.querySelectorAll('.pe-colors button')].filter((b) => b.querySelector('.pe-dot').style.backgroundColor !== now && b.getAttribute('aria-checked') !== 'true'); return list.map((b) => b.getAttribute('aria-label')); }, now);
        return step(`colour of ${a.type} ${a.id}`, () => t.click('.pe-colors button', R.pick(pick)), async () => {
          await drawn();
          mine().rect = await place();
        }, { wait: true });
      }
      if (way === 'size') {
        const handle = await t.box('.pe-handle-se, .pe-handle-e, .pe-handle[data-side="end"]');
        if (!handle) return false;
        const old = await place();
        return step(`size of ${a.type} ${a.id}`, () => t.drag(handle, { cx: handle.cx + 25, cy: handle.cy + 15 }), async () => {
          await drawn();
          mine().rect = await place();
          assert.notDeepEqual(mine().rect, old);
        }, { wait: true });
      }
      return false;
    }],
    pages: [10, async () => {
      const n = somePage();
      const way = R.pick(['right', 'left', 'copy', 'blank', 'delete', 'up', 'down', 'drag']);
      await thumb(n);
      const pages = () => doc.pages;
      const ready = () => h.waitFor(() => t.eval((n) => document.querySelectorAll('.pe-thumb-item').length === n && document.querySelectorAll('.pdfViewer .page').length === n, pages().length), { timeout: 20_000, message: 'the pages' });
      if (way === 'right' || way === 'left') return step(`turn page ${n + 1} ${way}`, () => pagesTool(`Turn ${way}`), () => { pages()[n].rotate = (pages()[n].rotate + (way === 'right' ? 90 : 270)) % 360; });
      if (way === 'copy') {
        if (pages().length > 14) return false;
        return step(`copy of page ${n + 1}`, () => (R.chance(0.5) ? t.press('Control+d') : pagesTool('Duplicate pages')), async () => {
          putIn(fresh([pages()[n]], true), doc.fields, n + 1);
          await ready();
        });
      }
      if (way === 'blank') return step(`blank page after ${n + 1}`, () => pagesTool('Add a blank page'), async () => {
        const { box: [x1, y1, x2, y2], rotate } = pages()[n];
        const box = rotate % 180 ? [0, 0, y2 - y1, x2 - x1] : [0, 0, x2 - x1, y2 - y1];
        pages().splice(n + 1, 0, { key: newKey(), texts: [], exact: true, box, full: box, rotate: 0, marks: {}, annots: [], widgets: [] });
        await ready();
      });
      if (way === 'delete') {
        if (pages().length < 4) return false;
        return step(`delete page ${n + 1}`, async () => {
          if (R.chance(0.5)) await t.press('Delete');
          else await pagesTool('Delete pages');
          await t.need('box', '.pe-dialog');
          await okay();
        }, async () => {
          const own = pages()[n].widgets.filter((w) => w.own).map((w) => w.name);
          doc.names = doc.names.filter((x) => !own.includes(x));
          pages().splice(n, 1);
          await ready();
        });
      }
      const order = async () => {
        await drawn();
        await ready();
      };
      if (way === 'drag') {
        const to = R.int(Math.max(0, n - 1), Math.min(pages().length - 1, n + 1));
        if (to === n) return false;
        await t.eval((a, b) => [...document.querySelectorAll('.pe-thumb-item')].find((e) => e.getAttribute('aria-label') === `Page ${Math.max(a, b)}`).scrollIntoView({ block: 'end' }), n + 1, to + 1);
        await sleep(150);
        const at = (i) => t.eval((i) => { const r = [...document.querySelectorAll('.pe-thumb-item')].find((e) => e.getAttribute('aria-label') === `Page ${i}`).getBoundingClientRect(); const c = document.querySelector('.pe-pages').getBoundingClientRect(); return { cx: r.left + r.width / 2, cy: r.top + r.height / 2, h: r.height, top: c.top + 90, bottom: c.bottom - 40 }; }, i);
        const [a, b] = [await at(n + 1), await at(to + 1)];
        const end = b.cy + (to > n ? b.h * 0.3 : -b.h * 0.3);
        if (a.cy < a.top || end < a.top || end > a.bottom || a.cy > a.bottom) return false;
        return step(`drag page ${n + 1} to ${to + 1}`, () => t.drag(a, { cx: b.cx, cy: end }), async () => {
          pages().splice(to, 0, ...pages().splice(n, 1));
          await order();
        });
      }
      const to = way === 'up' ? n - 1 : n + 1;
      if (to < 0 || to >= pages().length) return false;
      return step(`move page ${n + 1} ${way}`, () => (R.chance(0.5) ? t.press(`Alt+Arrow${way === 'up' ? 'Up' : 'Down'}`) : pagesTool(`Move ${way}`)), async () => {
        pages().splice(to, 0, ...pages().splice(n, 1));
        await order();
      });
    }],
    crop: [3, async () => {
      const n = somePage();
      const page = doc.pages[n];
      await thumb(n);
      const cropped = !near(page.box, page.full, 0.01);
      if (cropped && R.chance(0.6)) {
        await pagesTool('More');
        return step(`the whole page ${n + 1} again`, () => menuItem('whole page'), () => { doc.pages[n].box = [...doc.pages[n].full]; });
      }
      const cut = [0, 1, 2, 3].map(() => R.pick([0, 5, 10]));
      const size = [page.box[2] - page.box[0], page.box[3] - page.box[1]];
      if (!cut.some(Boolean) || Math.min(...size) < 200) return false;
      await pagesTool('More');
      await menuItem('Crop');
      await t.need('box', '.pe-dialog');
      return step(`crop page ${n + 1}: ${cut}`, async () => {
        for (const [i, name] of ['Left', 'Top', 'Right', 'Bottom'].entries()) await fill(`.pe-dialog [aria-label="${name}, millimetres"]`, String(cut[i]));
        await okay();
      }, () => {
        const now = doc.pages[n];
        const [l, top, r, b] = cut.map((v) => (v * 72) / 25.4);
        const [w, hh] = now.rotate % 180 ? [size[1], size[0]] : size;
        now.box = rectOf(now, [l / w, top / hh, 1 - r / w, 1 - b / hh]);
      });
    }],
    insert: [3, async () => {
      if (doc.pages.length > 12) return false;
      const n = somePage();
      await thumb(n);
      const single = R.chance(0.5);
      const from = docOf(await read(single ? other : small), newKey);
      const at = n + 1;
      if (single) {
        const take = R.pick([[0], [1, 2], [0, 1, 2], [2, 0]]);
        await files([['rich.pdf', other]]);
        await pagesTool('Insert pages');
        await t.need('box', '.pe-dialog');
        return step(`insert pages ${take.map((i) => i + 1)} of another PDF after page ${n + 1}`, async () => {
          await fill('.pe-dialog input[aria-label="Pages to insert"]', take.map((i) => i + 1).join(', '));
          await okay();
        }, () => putIn(fresh(take.map((i) => from.pages[i])), from.fields, at));
      }
      const rich = docOf(await read(other), newKey);
      await files([['small.pdf', small], ['photo.png', PNG], ['rich.pdf', other]]);
      await pagesTool('More');
      await menuItem('Merge files');
      await t.need('box', '.pe-dialog .pe-file-row');
      return step(`merge three files after page ${n + 1}`, okay, () => {
        const pages = [...from.pages];
        pages.push({ key: newKey(), texts: [], exact: true, box: [0, 0, 7.5, 7.5], full: [0, 0, 7.5, 7.5], rotate: 0, marks: {}, annots: [], widgets: [] });
        pages.push(...rich.pages);
        for (const page of pages) {
          for (const a of page.annots) {
            if (a.replyTo) a.replyTo = page.annots.find((b) => b.id === a.replyTo);
          }
          for (const a of page.annots) a.id = null;
          for (const w of page.widgets) w.id = null;
        }
        const after = new Set(doc.pages.slice(at).map((page) => page.key));
        putIn(pages, rich.fields, at);
        const place = at < doc.pages.length - pages.length ? doc.marks.findIndex((m) => after.has(m.to)) : -1;
        doc.marks.splice(place < 0 ? doc.marks.length : place, 0, { title: 'small', to: pages[0].key, kids: [] }, { title: 'photo', to: pages[1].key, kids: [] }, { title: 'rich', to: pages[2].key, kids: rich.marks });
      });
    }],
    saveAs: [3, async () => {
      const n = R.int(0, doc.pages.length - 2);
      const last = R.int(n, Math.min(doc.pages.length - 2, n + 2));
      await drawn();
      await thumb(n);
      if (last > n) await thumb(last, { shift: true });
      const target = h.fileUri(`${word('part')}.pdf`);
      const { showSaveDialog, showOpenDialog } = vscode.window;
      const part = (pages) => {
        const own = fresh(pages);
        const keys = new Map(pages.map((page, i) => [page.key, own[i].key]));
        const marks = (list) => list.flatMap((mark) => (keys.has(mark.to) ? [{ title: mark.title, to: keys.get(mark.to), kids: marks(mark.kids) }] : marks(mark.kids)));
        return { pages: own, fields: doc.fields, marks: marks(doc.marks), props: { Title: doc.props.Title, Author: '' } };
      };
      try {
        if (R.chance(0.6)) {
          say(`save pages ${n + 1} to ${last + 1} as a new PDF`);
          vscode.window.showSaveDialog = async () => target;
          await pagesTool('Save the selected pages');
          await h.waitFor(() => fs.existsSync(target.fsPath) && fs.statSync(target.fsPath).size > 0, { timeout: 20_000, message: 'the new PDF' });
          await sleep(200);
          await compare(fs.readFileSync(target.fsPath), part(doc.pages.slice(n, last + 1)), `pages ${n + 1} to ${last + 1} as a new PDF`);
          fs.rmSync(target.fsPath);
        } else {
          say('split into files of 2 pages');
          const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'fs-day-'));
          vscode.window.showOpenDialog = async () => [vscode.Uri.file(dir)];
          await pagesTool('More');
          await menuItem('Split');
          await t.need('box', '.pe-dialog');
          await fill('.pe-dialog [aria-label="Pages in each file"]', '2');
          await okay();
          const many = Math.ceil(doc.pages.length / 2);
          await h.waitFor(() => fs.readdirSync(dir).length === many, { timeout: 30_000, message: `${many} files` });
          await sleep(300);
          for (const [i, file] of fs.readdirSync(dir).sort().entries()) await compare(fs.readFileSync(path.join(dir, file)), part(doc.pages.slice(i * 2, i * 2 + 2)), `split, file ${i + 1}`);
          fs.rmSync(dir, { recursive: true, force: true });
        }
      } finally {
        Object.assign(vscode.window, { showSaveDialog, showOpenDialog });
        await vscode.commands.executeCommand('notifications.clearAll');
        await t.eval(() => document.querySelector('.pdf-container').focus({ preventScroll: true }));
      }
      return true;
    }],
    marks: [6, async () => {
      await side('marks');
      const flat = [];
      const walk = (list, parent) => list.forEach((m, i) => { flat.push({ m, list, i, parent }); walk(m.kids, { m, list, i, parent }); });
      walk(doc.marks, null);
      const links = await t.eval(() => [...document.querySelectorAll('.pdf-outline-link')].map((a) => a.textContent));
      assert.deepEqual(links, flat.map(({ m }) => m.title), 'the bookmarks on the screen');
      const pick = (i) => t.eval((i) => { const a = document.querySelectorAll('.pdf-outline-link')[i]; for (let li = a.closest('.pdf-outline-item').parentElement.closest('.pdf-outline-item'); li; li = li.parentElement.closest('.pdf-outline-item')) li.querySelector('[aria-expanded="false"]')?.click(); a.scrollIntoView({ block: 'nearest' }); a.focus(); }, i);
      const n = flat.length ? R.int(0, flat.length - 1) : -1;
      const way = n < 0 ? 'add' : R.pick(['add', 'rename', 'up', 'down', 'in', 'out', 'delete']);
      await drawn();
      const title = `${word('Mark')}${R.chance(0.3) ? ` ${R.pick(TAMIL)}` : ''}`;
      if (n >= 0) await pick(n);
      const at = flat[n];
      // (found again in the state the step works on)
      const same = () => { const all = []; const walk = (list, parent) => list.forEach((m, i) => { const x = { m, list, i, parent }; all.push(x); walk(m.kids, x); }); walk(doc.marks, null); return all[n]; };
      if (way === 'add') {
        // (the place at the top of the view; the toolbar shows the page that takes the most room)
        const page = await t.eval(() => { const top = document.querySelector('.pdf-container').getBoundingClientRect().top; return 1 + [...document.querySelectorAll('.pdfViewer .page')].findIndex((e) => e.getBoundingClientRect().bottom > top + 1); });
        return step(`bookmark "${title}"`, async () => {
          await t.click('.pe-marks button', 'Add a bookmark for this place');
          await typeText(title);
          await t.press('Enter');
        }, async () => {
          const made = { title, to: null, kids: [] };
          if (n < 0) doc.marks.push(made);
          else {
            const { list, i } = same();
            list.splice(i + 1, 0, made);
          }
          made.to = doc.pages[page - 1].key;
        });
      }
      if (way === 'rename') return step(`rename a bookmark to "${title}"`, async () => {
        await t.press('F2');
        await typeText(title);
        await t.press('Enter');
      }, () => { same().m.title = title; });
      if (way === 'delete') return step(`delete the bookmark "${at.m.title}"`, () => t.press('Delete'), () => { const { list, i } = same(); list.splice(i, 1); });
      if (way === 'up' ? at.i === 0 : way === 'down' ? at.i === at.list.length - 1 : way === 'in' ? at.i === 0 : !at.parent) return false;
      return step(`move the bookmark "${at.m.title}" ${way}`, () => t.press(`Alt+Arrow${{ up: 'Up', down: 'Down', in: 'Right', out: 'Left' }[way]}`), () => {
        const { m, list, i, parent } = same();
        list.splice(i, 1);
        if (way === 'up') list.splice(i - 1, 0, m);
        else if (way === 'down') list.splice(i + 1, 0, m);
        else if (way === 'in') list[i - 1].kids.push(m);
        else parent.list.splice(parent.i + 1, 0, m);
      });
    }],
    onPages: [5, async () => {
      const what = R.pick(['numbers', 'watermark', 'header', 'footer']);
      await side('pages');
      const all = doc.pages.length;
      const list = R.chance(0.6) ? doc.pages.map((_, i) => i) : [0, all - 1];
      const has = doc.pages.some((page) => page.marks[what]);
      if (what === 'numbers' || what === 'watermark') await pagesTool(what === 'numbers' ? 'Page numbers' : 'Watermark');
      else {
        await pagesTool('More');
        await menuItem('Header and footer');
      }
      await t.need('box', '.pe-dialog');
      if (what === 'footer') await choose('.pe-dialog [aria-label="Place"]', 'footer');
      if (has && R.chance(0.3)) return step(`no ${what} any more`, () => t.click('.pe-dialog-buttons button', 'Remove from all pages'), () => { for (const page of doc.pages) delete page.marks[what]; });
      const text = word(what);
      const tamil = what !== 'numbers' && R.chance(0.3);
      return step(`${what} on ${list.length} pages${tamil ? ', Tamil' : ''}`, async () => {
        await fill('.pe-dialog [aria-label="Pages"]', list.length === all ? `1-${all}` : `1, ${all}`);
        if (what === 'watermark') await fill('.pe-dialog [aria-label="Text"]', tamil ? TAMIL[0] : text);
        else if (what !== 'numbers') {
          await fill('.pe-dialog [aria-label="Left"]', tamil ? TAMIL[1] : text);
          await fill('.pe-dialog [aria-label="Centre"]', '');
          await fill('.pe-dialog [aria-label="Right"]', '{page} of {pages}');
        }
        await okay();
      }, () => {
        doc.pages.forEach((page, i) => {
          delete page.marks[what];
          const n = list.indexOf(i);
          if (n < 0) return;
          page.marks[what] = what === 'numbers' ? [`Page ${n + 1} of ${list.length}`] : what === 'watermark' ? [tamil ? TAMIL[0] : text] : [tamil ? TAMIL[1] : text, `${i + 1} of ${all}`];
        });
      });
    }],
    makeField: [4, async () => {
      const n = somePage();
      await go(n);
      const at = await free(n, 130, 26);
      if (!at) return false;
      const [label, type] = R.pick([['Text field', 'Tx'], ['Check box', 'Btn'], ['Dropdown', 'Ch'], ['Place for a signature', 'Sig']]);
      const id = word('F');
      const done = await step(`make a field: ${label} ${id} on page ${n + 1}`, async () => {
        await t.click('.pe-tools button', 'Make form fields');
        await menuItem(label === 'Place for a signature' ? 'ignature' : label);
        await t.drag(at, at.to);
        await t.need('box', '.pe-dialog');
        await fill('.pe-dialog [aria-label="Name"]', id);
        if (type === 'Ch') {
          await t.eval(() => document.querySelector('.pe-dialog textarea').focus());
          await typeText('Tea\nCoffee');
        }
        await okay();
      }, async () => {
        const made = await h.waitFor(() => t.eval((n, name) => {
          const el = document.querySelector(`.pe-page[aria-label^="Page ${n + 1}:"]`);
          const r = el.getBoundingClientRect();
          const e = [...el.querySelectorAll('.pe-annot-field')].find((e) => e.getAttribute('aria-label').endsWith(name));
          const b = e?.getBoundingClientRect();
          return b && { id: e.dataset.id, part: [(b.left - r.left) / r.width, (b.top - r.top) / r.height, (b.right - r.left) / r.width, (b.bottom - r.top) / r.height] };
        }, n, id), { message: 'the new field' });
        const page = doc.pages[n];
        page.widgets.push({ id: made.id, name: id, type, rect: rectOf(page, made.part), own: true, state: 'Yes' });
        doc.names.push(id);
        doc.fields[id] = type === 'Btn' ? 'Off' : type === 'Ch' ? [] : '';
      });
      if (done && R.chance(0.25)) await step(`delete the field ${id}`, () => t.press('Delete'), () => {
        doc.pages[n].widgets = doc.pages[n].widgets.filter((w) => w.name !== id);
        doc.names = doc.names.filter((x) => x !== id);
      });
      await escape();
      return done;
    }],
    flatten: [1, async () => {
      await side('pages');
      const [comments, fields] = R.pick([[true, false], [true, false], [false, true]]);
      const ours = (a) => a.own && !a.replyTo && a.type !== 'Text' && a.type !== 'Link';
      if (comments ? !doc.pages.some((page) => page.annots.some(ours)) : !doc.pages.some((page) => page.widgets.length)) return false;
      await pagesTool('More');
      await menuItem('Flatten');
      await t.need('box', '.pe-dialog');
      return step(`flatten ${comments ? 'comments' : 'the form'}`, async () => {
        await t.eval((want) => document.querySelectorAll('.pe-dialog .pe-check input').forEach((box, i) => box.checked !== want[i] && box.click()), [comments, fields]);
        await okay();
      }, () => {
        for (const page of doc.pages) {
          if (comments) {
            const gone = page.annots.filter(ours);
            if (gone.length) page.exact = false;
            page.texts.push(...gone.filter((a) => a.type === 'FreeText' || (a.type === 'Stamp' && !['', 'Signature'].includes(a.text))).filter((a) => isPlain(a.text)).map((a) => a.text));
            page.annots = page.annots.filter((a) => !gone.includes(a) && !gone.some((b) => b.id && b.id === a.replyTo));
          } else {
            if (page.widgets.length) page.exact = false;
            for (const w of page.widgets) if (w.type === 'Tx' && doc.fields[w.name] && isPlain(doc.fields[w.name])) page.texts.push(doc.fields[w.name]);
            page.widgets = [];
          }
        }
        if (fields) doc.names = [];
      }, { wait: true }); // (it can be refused)
    }],
    props: [2, async () => {
      await side('pages');
      await pagesTool('More');
      await menuItem('Document properties');
      await t.need('box', '.pe-dialog');
      const title = someText('Title').split('\n')[0];
      return step(`title "${title}"`, async () => {
        await fill('.pe-dialog [aria-label="Title"]', title);
        await t.press('Enter');
      }, () => { doc.props.Title = title; });
    }],
    undo: [8, async () => {
      if (!undo.length) return false;
      let n = Math.min(undo.length, R.int(1, 4));
      while (n < undo.length && !known(undo, n)) n++;
      say(`undo ${n}`);
      await escape();
      await back(n);
      if (R.chance(0.6)) {
        const m = R.int(1, n);
        if (known(redo, m)) {
          say(`redo ${m}`);
          await forward(m);
        }
      }
      await drawn();
      return true;
    }],
    save: [5, () => save().then(() => true)],
    preview: [2, async () => {
      say('Preview, then Edit');
      await t.click('.pdf-modes button', 'Preview');
      await h.waitFor(() => t.eval(() => !document.querySelector('.pe-tools')), { message: 'the Preview' });
      await edit();
      return true;
    }],
    again: [2, async () => {
      await save('save, close and open again');
      await h.closeAll();
      base = fs.readFileSync(fsPath);
      [undo, redo] = [[], []];
      await open();
      assert.equal(h.isDirty(uri), false);
      return true;
    }],
    autoSave: [2, async () => {
      auto = !auto;
      say(`Auto Save ${auto ? 'on' : 'off'}`);
      await config.update('autoSaveDelay', auto ? 300 : undefined, vscode.ConfigurationTarget.Global);
      await config.update('autoSave', auto ? 'afterDelay' : undefined, vscode.ConfigurationTarget.Global);
      return true;
    }],
    second: [1, async () => {
      await drawn();
      say('a second panel: a stamp there, then it is closed');
      await t.eval(() => { window.__first = true; });
      for (const command of wide) await vscode.commands.executeCommand(command);
      await still();
      await vscode.commands.executeCommand('workbench.action.splitEditorRight');
      await h.waitFor(() => state().viewsReady.length === 2 && state().viewsReady.every(Boolean), { timeout: 30_000, message: 'the second panel' });
      const first = t;
      try {
        t = await driver(() => !window.__first && !!document.querySelector('.pdfViewer .page[data-loaded="true"]'), true);
        if (!(await t.eval(() => !!document.querySelector('.pe-tools')))) await edit();
        await actions.stamp[1]();
        await drawn();
      } finally {
        await vscode.commands.executeCommand('workbench.action.focusSecondEditorGroup');
        await vscode.commands.executeCommand('workbench.action.closeEditorsInGroup');
        await h.waitFor(() => vscode.window.tabGroups.all.length === 1, { message: 'one group' });
        t = first;
      }
      await vscode.commands.executeCommand('workbench.action.focusActiveEditorGroup');
      await still();
      return true;
    }],
    zoom: [2, async () => {
      say('zoom');
      const label = R.pick(['Zoom in', 'Zoom out', 'Fit width']);
      if (!(await t.box('.pdf-toolbar button', label))) return false;
      await t.click('.pdf-toolbar button', label);
      await still();
      await drawn();
      return true;
    }],
  };
  /** Things without a place go to the page whose number the toolbar shows. */
  const middle = () => t.eval(() => Number(document.querySelector('.pdf-page-input').value) - 1);

  const bag = Object.entries(actions).flatMap(([key, [weight]]) => Array(weight).fill(key));
  const only = process.env.FS_IT_DAYS_ONLY?.split(',');
  try {
    await vscode.commands.executeCommand('workbench.view.explorer');
    if (seed % 2) for (const command of wide) await vscode.commands.executeCommand(command);
    await open();
    for (let done = 0, tries = 0; done < steps && tries < steps * 5; tries++) {
      const key = R.pick(only ? bag.filter((x) => only.includes(x)) : bag);
      if (!(await actions[key][1]())) {
        // Nothing to do there now: whatever was opened for it is closed.
        await escape();
        continue;
      }
      done++;
      if (auto) await h.waitFor(() => !state().dirty && !h.isDirty(uri), { timeout: 90_000, message: 'Auto Save' }).then(() => check('Auto Save'));
      // Once in the day, in the middle: everything back, and everything again.
      if (done === Math.floor(steps / 2) && undo.length && known(undo, undo.length)) {
        if (auto) await actions.autoSave[1]();
        await escape();
        await save('save before undo of everything');
        const n = undo.length;
        say(`undo of everything (${n})`);
        await back(n);
        await save('save after undo of everything');
        assert.equal(Buffer.compare(fs.readFileSync(fsPath), base), 0, 'undo of everything gives the file as it was opened');
        say(`redo of everything (${n})`);
        await forward(n);
        await save('save after redo of everything');
      }
    }
    await drawn();
    if (auto) await actions.autoSave[1]();
    await escape();
    await save('the last save');
    await h.closeAll();
    base = fs.readFileSync(fsPath);
    await open();
    // What the page shows after all is what the file holds.
    for (const [n, page] of doc.pages.entries()) {
      await go(n);
      const inside = ({ rect: [x1, y1, x2, y2] }) => x1 < page.box[2] && x2 > page.box[0] && y1 < page.box[3] && y2 > page.box[1];
      const ids = (await shown(n)).map((a) => a.id).sort();
      assert.deepEqual(ids, page.annots.filter((a) => !a.replyTo && (a.own || a.type !== 'Link') && inside(a)).map((a) => a.id).sort(), `comments on the screen of page ${n + 1}`);
    }
    assert.equal(h.isDirty(uri), false);
    assert.deepEqual(await t.eval(() => window.__csp), []);
    await h.closeAll();
    // (a PC that is busy: the page needed more than 2 seconds; nothing is lost, the next save has the text)
    const [late, problems] = [true, false].map((want) => h.logSince(mark).filter((e) => /did not answer the flush request in time/.test(e.text) === want));
    if (late.length) console.log(`    [seed ${seed}] ${late.length} late answers to a save`);
    h.assertNoLogProblems(problems, `the day ${seed}`);
  } catch (err) {
    const out = process.env.FS_IT_DAYS_OUT;
    if (out) {
      fs.mkdirSync(out, { recursive: true });
      await t?.screenshot(path.join(out, `pdf-${seed}.png`)).catch(() => {});
      try { fs.copyFileSync(fsPath, path.join(out, `pdf-${seed}.pdf`)); } catch { /* not there */ }
      fs.writeFileSync(path.join(out, `pdf-${seed}.log`), `${log.join('\n')}\n\n${err.stack}\n`);
    }
    err.message += `\n  The day so far:\n  ${log.slice(-25).join('\n  ')}`;
    err.stack = `${err.message}\n${(err.stack ?? '').split('\n').filter((line) => /^\s+at /.test(line)).slice(0, 8).join('\n')}`;
    throw err;
  } finally {
    await config.update('autoSave', undefined, vscode.ConfigurationTarget.Global);
    await config.update('autoSaveDelay', undefined, vscode.ConfigurationTarget.Global);
  }
  console.log(`    [seed ${seed}] ${log.length} steps, ${doc.pages.length} pages, ${doc.pages.reduce((n, page) => n + page.annots.length, 0)} comments`);
};
