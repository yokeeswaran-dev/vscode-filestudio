// A whole work day in the PowerPoint editor: many mixed actions with mouse and keys in a REAL VS Code, in an order from a
// seed. Runs only with FS_IT_DAYS=pptx:<seed or first-last>:<steps> (for example pptx:1-10:60).
// What must be in the file is worked out here (`deck`, changed by each action) and compared with what pptx-reader.js reads
// from the saved file; neither uses code of FileStudio. After each action the page must show the same slide, and one action
// must be one step for Ctrl+Z. FS_IT_DAYS_KEEP=<folder>: the files at the end are copied there.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');
const vscode = require('vscode');
const h = require('../helpers');
const { gridDriver } = require('../webview-driver');
const { chartDeck } = require('../../pptx-chart-fixture');
const { readDeck, problems } = require('./pptx-reader');

const [, seeds, count] = process.env.FS_IT_DAYS.split(':');
const [first, last = first] = seeds.split('-').map(Number);
const STEPS = Number(count) || 60;
const COLORS = { Red: 'FF0000', Green: '00B050', Orange: 'FFC000', 'Accent 2': 'accent2', 'Light blue': 'D2E4F5' };
const WORDS = ['plan', 'Umsatz', 'Q3', 'über', 'the slide', 'a < b & c', '10 %', '"ok"', 'naïve', 'Ende.'];

const clone = (x) => structuredClone(x);
const near = (a, b, tol) => Math.abs(a - b) <= tol;
const plain = (paras) => paras.map((p) => p.runs.map((r) => r.t).join('')).join('\n');
function* tree(shapes) {
  for (const s of shapes) {
    yield s;
    if (s.kids) yield* tree(s.kids);
  }
}
/** The texts of a slide that Find looks at. */
const textsOf = (slide) => [...tree(slide.shapes)].flatMap((s) => [...(s.text ? [s.text] : []), ...(s.table ?? []).flat().map((c) => c.text)]);
/** Changes the box of an object; what is in a group goes with it. */
function setBox(s, b) {
  const was = { x: s.x, y: s.y, w: s.w, h: s.h };
  Object.assign(s, b);
  const [kx, ky] = [was.w ? s.w / was.w : 1, was.h ? s.h / was.h : 1];
  for (const k of s.kids ?? []) setBox(k, { x: s.x + (k.x - was.x) * kx, y: s.y + (k.y - was.y) * ky, w: k.w * kx, h: k.h * ky });
}
/** The box around a turned object. */
function bounds(s) {
  const a = (s.rot * Math.PI) / 180;
  const w = Math.abs(s.w * Math.cos(a)) + Math.abs(s.h * Math.sin(a));
  const hh = Math.abs(s.w * Math.sin(a)) + Math.abs(s.h * Math.cos(a));
  const [cx, cy] = [s.x + s.w / 2, s.y + s.h / 2];
  return { l: cx - w / 2, t: cy - hh / 2, r: cx + w / 2, b: cy + hh / 2 };
}
// Lines attached to shapes: the sites of the presets in the order of ECMA-376 (presetShapeDefinitions.xml).
const SIDES = [[0.5, 0], [0, 0.5], [0.5, 1], [1, 0.5]];
const D = Math.SQRT1_2 / 2;
const SITES = { rect: SIDES, roundRect: SIDES, ellipse: [[0.5, 0], [0.5 - D, 0.5 - D], [0, 0.5], [0.5 - D, 0.5 + D], [0.5, 1], [0.5 + D, 0.5 + D], [1, 0.5], [0.5 + D, 0.5 - D]] };
const sitesOf = (s) => (s.tag === 'sp' && s.geom ? SITES[s.geom] : undefined);
/** A place of the unturned box on the slide. */
function pointOf(s, [u, v]) {
  const a = (s.rot * Math.PI) / 180;
  const [x, y] = [(u - 0.5) * s.w * (s.flipH ? -1 : 1), (v - 0.5) * s.h * (s.flipV ? -1 : 1)];
  return [s.x + s.w / 2 + x * Math.cos(a) - y * Math.sin(a), s.y + s.h / 2 + x * Math.sin(a) + y * Math.cos(a)];
}
const between = ([ax, ay], [bx, by]) => ({ x: Math.min(ax, bx), y: Math.min(ay, by), w: Math.abs(ax - bx), h: Math.abs(ay - by), rot: 0, flipH: ax > bx, flipV: ay > by });
/** After an action: attached (straight) lines go with their shapes; an end that the user moved away is loose. */
function follow(slide, before) {
  const all = new Map([...tree(slide.shapes)].map((s) => [s.id, s]));
  const old = before && new Map([...tree(before.shapes)].map((s) => [s.id, s]));
  for (const line of all.values()) {
    if (!line.st && !line.end) continue;
    const was = old?.get(line.id);
    const moved = was && ['x', 'y', 'w', 'h', 'rot', 'flipH', 'flipV'].some((k) => was[k] !== line[k]);
    let change = false;
    const ends = [['st', [0, 0]], ['end', [1, 1]]].map(([key, corner]) => {
      const here = pointOf(line, corner);
      const [id, site] = (line[key] ?? '').split(':');
      const target = id && all.get(id);
      if (!target) {
        delete line[key];
        return here;
      }
      const there = pointOf(target, sitesOf(target)[site]);
      const tol = (line.tol ?? 0) + (target.tol ?? 0) + 0.3;
      if (Math.hypot(there[0] - here[0], there[1] - here[1]) <= tol) return here;
      if (moved) {
        delete line[key];
        return here;
      }
      change = true;
      line.tol = tol;
      return there;
    });
    if (change) Object.assign(line, between(...ends));
  }
}
/** Neighbours with the same format are one run, as in the reader. */
function joined(runs) {
  const out = [];
  for (const r of runs) {
    const before = out[out.length - 1];
    const same = (x) => JSON.stringify(Object.entries({ ...x, t: '' }).filter(([, v]) => v !== undefined && v !== false).sort());
    if (before && same(before) === same(r)) before.t += r.t;
    else if (r.t) out.push({ ...r });
  }
  return out;
}

/** The differences between the deck that is expected and the one in the file. */
function differences(want, got) {
  const out = [];
  const say = (at, a, b) => out.push(`${at}: expected ${JSON.stringify(a)}, the file has ${JSON.stringify(b)}`);
  const eq = (at, a, b) => JSON.stringify(a) !== JSON.stringify(b) && say(at, a, b);
  const paras = (at, a, b) => {
    if (plain(a) !== plain(b)) return say(`${at} text`, plain(a), plain(b));
    a.forEach((p, i) => {
      const q = b[i];
      eq(`${at} paragraph ${i + 1}`, [p.algn ?? 'l', p.lvl, p.bu], [q.algn ?? 'l', q.lvl, q.bu]);
      if (p.any) return;
      const look = (r) => Object.fromEntries(Object.entries(r).filter(([, v]) => v !== undefined && v !== false).map(([k, v]) => [k, k === 'sz' ? Math.round(v) : v]).sort());
      eq(`${at} paragraph ${i + 1} format`, joined(p.runs).map(look), joined(q.runs).map(look));
    });
  };
  const shapes = (at, a, b) => {
    if (a.length !== b.length) return say(`${at} objects`, a.map((s) => s.id), b.map((s) => s.id));
    a.forEach((s, i) => {
      const q = b[i];
      const here = `${at} object ${s.id ?? '(new)'}`;
      if (s.id !== undefined) eq(`${here} id`, s.id, q.id);
      for (const key of ['tag', 'geom', 'fill', 'line', 'alt', 'link', 'flipH', 'flipV']) if (!s.any?.includes(key)) eq(`${here} ${key}`, s[key], q[key]);
      for (const key of ['x', 'y', 'w', 'h']) if (!s.any?.includes(key) && !near(s[key], q[key], (s.tol ?? 0) + 0.06)) say(`${here} ${key} (± ${(s.tol ?? 0) + 0.06})`, s[key], q[key]);
      if (!near(((s.rot - q.rot + 540) % 360) - 180, 0, 0.1)) say(`${here} turned`, s.rot, q.rot);
      if (s.tag === 'cxnSp') eq(`${here} attached to`, [s.st, s.end], [q.st, q.end]);
      if (s.text || q.text) paras(here, s.text ?? [], q.text ?? []);
      if (s.crop && !s.crop.every((v, n) => near(v, q.crop[n], 0.005))) say(`${here} crop`, s.crop, q.crop);
      if (s.kids) shapes(here, s.kids, q.kids);
      if (s.table) {
        eq(`${here} cells`, s.table.map((r) => r.map((c) => c.span + (c.merged ? 'm' : ''))), q.table.map((r) => r.map((c) => c.span + (c.merged ? 'm' : ''))));
        if (s.table.length === q.table.length && s.table[0].length === q.table[0].length) s.table.forEach((r, y) => r.forEach((c, x) => {
          eq(`${here} cell ${y},${x} fill`, c.fill, q.table[y][x].fill);
          paras(`${here} cell ${y},${x}`, c.text, q.table[y][x].text);
        }));
      }
      if (s.chart) eq(`${here} chart`, s.chart, q.chart);
    });
  };
  if (!near(want.w, got.w, 0.01) || !near(want.h, got.h, 0.01)) say('slide size', [want.w, want.h], [got.w, got.h]);
  eq('sections', want.sections, got.sections);
  if (want.slides.length !== got.slides.length) say('slides', want.slides.length, got.slides.length);
  else want.slides.forEach((s, i) => {
    const q = got.slides[i];
    const at = `slide ${i + 1}`;
    for (const key of ['hidden', 'bg', 'notes']) eq(`${at} ${key}`, s[key], q[key]);
    if (s.layout) eq(`${at} layout`, s.layout, q.layout);
    eq(`${at} comments`, s.comments.map((c) => [c.answer, c.text]), q.comments.map((c) => [c.answer, c.text]));
    shapes(at, s.shapes, q.shapes);
  });
  return out;
}

/** The presentation of a seed: the sample with workbooks behind its charts; every second one has the comments of Microsoft 365. */
async function source(seed) {
  return Buffer.from(await chartDeck({
    table: true,
    zip: seed % 2 ? undefined : async (zip) => {
      const edit = async (name, f) => zip.file(name, f(await zip.file(name).async('string')));
      zip.file('ppt/authors.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p188:authorLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main"><p188:author id="{7A5D1B2C-0C55-4B0B-9C5D-6D7E8F901234}" name="Ann Lee" initials="AL" userId="Ann Lee" providerId="None"/></p188:authorLst>');
      await edit('ppt/_rels/presentation.xml.rels', (x) => x.replace('</Relationships>', '<Relationship Id="rId900" Type="http://schemas.microsoft.com/office/2018/10/relationships/authors" Target="authors.xml"/></Relationships>'));
      await edit('[Content_Types].xml', (x) => x.replace('</Types>', '<Override PartName="/ppt/authors.xml" ContentType="application/vnd.ms-powerpoint.authors+xml"/></Types>'));
    },
  }));
}

suite('A day in PowerPoint', () => {
  let api;
  suiteSetup(async () => {
    const ext = h.extension();
    api = ext.isActive ? ext.exports : await ext.activate();
    await h.closeAll();
    // Room for the slide: beside the lists of VS Code and the comments it is 80 pixels wide in the small test window.
    for (const id of ['closeSidebar', 'closeAuxiliaryBar', 'closePanel']) await vscode.commands.executeCommand?.(`workbench.action.${id}`);
  });
  teardown(async () => {
    await vscode.workspace.getConfiguration('files').update('autoSave', undefined, vscode.ConfigurationTarget.Global);
    await h.closeAll();
  });
  for (let seed = first; seed <= last; seed++) test(`seed ${seed}, ${STEPS} steps`, { timeout: 120_000 + STEPS * 20_000 }, () => day(api, seed).catch(async (err) => {
    if (process.env.FS_IT_DAYS_KEEP && shot) await shot(path.join(process.env.FS_IT_DAYS_KEEP, `bad-${seed}.png`)).catch(() => {});
    err.message += `\n  steps: ${steps.join(' | ')}`;
    console.log(`    ${err.message}`); // at once: the next seeds take their time
    throw err;
  }));
});

/** What was done in the session that runs. */
let steps = [];
/** Takes a picture of the window. */
let shot;

async function day(api, seed) {
  let state = seed * 2654435761;
  const random = (n) => {
    state = (state + 0x6d2b79f5) | 0;
    let t = Math.imul(state ^ (state >>> 15), 1 | state);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) % n;
  };
  const pick = (list) => list[random(list.length)];
  const bytes = await source(seed);
  const uri = h.writeBytes(`zz-day-${seed}.pptx`, bytes);
  const log = (steps = []);
  /** What the file must hold now, and the same before each step that Ctrl+Z takes back (`n` steps of VS Code). */
  let deck = await readDeck(bytes);
  for (const [i, s] of deck.slides.entries()) s.key = `slide ${i + 1}`;
  const start = clone(deck);
  let past = [];
  let future = [];
  let at = 0;
  let v;
  const version = () => api.state(uri.toString()).version;
  const cur = () => deck.slides[at];
  const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
  const all = (sel) => v.eval((sel) => document.querySelectorAll(sel).length, sel);
  const until = (check, message, timeout = 15_000) => h.waitFor(check, { timeout, message: `${message} (seed ${seed}, step ${log.length}: ${log.slice(-4).join(' | ')})` });

  // ----- what the page shows -----

  const shownNow = () => v.eval(() => {
    const words = (el) => {
      const copy = el.cloneNode(true);
      for (const x of copy.querySelectorAll('.pptx-bullet')) x.remove();
      const text = copy.textContent.replace(/[\u200b\ufeff]/g, '');
      return !text.trim() ? '' : text.replace(/\u00a0/g, ' ');
    };
    const texts = (el) => [...el.querySelectorAll('p')].map(words).join('\n');
    const list = [...document.querySelectorAll('.pptx-frame [data-shape]')].filter((e) => !e.parentElement.closest('[data-shape]'));
    const box = document.querySelector('.pptx-frame .pptx-slide').getBoundingClientRect();
    return {
      shape: (box.width / box.height).toFixed(2),
      page: Number(document.querySelector('.pptx-page-input').value),
      total: Number(/\d+/.exec(document.querySelector('.pptx-page-total').textContent)[0]),
      shapes: list.map((e) => [e.dataset.shape, e.querySelector('.pptx-chart, .pptx-ghost-hint') || e.matches('.pptx-chart, .pptx-ghost-hint') ? '' : e.querySelector('[data-cell]') ? [...e.querySelectorAll('[data-cell]')].map(texts).join('|') : texts(e)]),
      // (An empty placeholder is drawn by the editor, over the others.)
      ghosts: list.filter((e) => e.matches('.pptx-ghost')).map((e) => e.dataset.shape),
    };
  });
  const wanted = () => ({
    shape: (deck.w / deck.h).toFixed(2),
    page: at + 1,
    total: deck.slides.length,
    shapes: cur().shapes.map((s) => [s.id ?? '?', s.table ? s.table.flat().filter((c) => !c.merged).map((c) => plain(c.text)).join('|') : s.kids ? [...tree(s.kids)].filter((k) => k.text).map((k) => plain(k.text)).join('\n') : s.text ? plain(s.text) : ''].map((x) => x.replace(/\v/g, ''))),
  });
  /** Waits until the page shows the slide as it must be; new objects get their ids from it. */
  async function shown(what, preview = false) {
    let got;
    const fits = async () => {
      const { ghosts, ...page } = await shownNow();
      got = page;
      const want = wanted();
      // (The Preview does not draw an object without text, fill and line.)
      if (preview) for (const x of [got, want]) x.shapes = x.shapes.filter(([, text]) => text);
      // New objects get their ids, in the order of the page.
      const fresh = got.shapes.map(([id]) => id).filter((id) => !want.shapes.some((x) => x[0] === id));
      if (got.shapes.length === want.shapes.length) for (const x of want.shapes) if (x[0] === '?') x[0] = fresh.shift();
      const order = (list) => [...list.filter(([id]) => !ghosts.includes(id)), ...list.filter(([id]) => ghosts.includes(id)).sort()];
      got.shapes = order(got.shapes);
      if (JSON.stringify(got) !== JSON.stringify({ ...want, shapes: order(want.shapes) })) return false;
      if (!preview) cur().shapes.forEach((s, i) => (s.id = want.shapes[i][0]));
      return true;
    };
    try {
      await h.waitFor(fits, { timeout: 15_000, interval: 60, message: 'x' });
    } catch {
      assert.deepEqual(got, wanted(), `the page after "${what}" (seed ${seed}, step ${log.length}: ${log.slice(-5).join(' | ')}); ${await v.eval(() => document.querySelector('.pptx-flash')?.textContent ?? '')}`);
    }
  }

  /** For messages: what is open and what has the keys. */
  const seen = () => v.eval(() => JSON.stringify({ open: [...document.querySelectorAll('.pptx-dialog, .fv-menu, .pptx-find, .pptx-frame .pptx-editor, .pptx-overlay .pptx-sel, .pptx-crop, .pptx-show')].map((e) => `${e.className} ${e.dataset.id ?? ''}`), focus: `${document.activeElement?.tagName} ${document.activeElement?.className}`, hasFocus: document.hasFocus(), flash: document.querySelector('.pptx-flash:not([hidden])')?.textContent }));

  // ----- steps -----

  /** One action: `run` does it, `change` says what it must do to the deck. `free`: typing and arrow keys can be more than one step when the PC is slow. */
  async function act(what, run, change, { free = false } = {}) {
    log.push(what);
    const from = version();
    const before = clone(deck);
    const page = at;
    await run();
    change();
    const was = before.slides.find((x) => x.key === cur().key);
    follow(cur(), was);
    await until(() => version() > from, `"${what}" to change the presentation`);
    await shown(what);
    if (free) await until(async () => {
      const n = version();
      await sleep(700);
      return version() === n;
    }, 'the typing to end');
    else await sleep(60);
    const n = version() - from;
    if (!free) assert.equal(n, 1, `"${what}" is one step (seed ${seed}, step ${log.length})`);
    past.push({ what, before, page, n });
    future = [];
  }

  async function open(mode) {
    await h.openWith(uri);
    await until(() => api.state(uri.toString()).viewReady, 'the page to be ready', 60_000);
    v = await gridDriver(() => !!document.querySelector('.pptx-app'));
    shot = v.screenshot;
    await until(() => all('.pptx-frame [data-shape]'), 'the first slide', 60_000);
    if (mode === 'edit') await edit();
    at = (await v.eval(() => Number(document.querySelector('.pptx-page-input').value))) - 1;
  }
  async function edit() {
    for (let tries = 1; ; tries++) {
      const record = api.record?.(uri.toString());
      await v.click('.pptx-mode-btn[data-mode="edit"]');
      const there = await until(() => all('.pptx-editing'), 'Edit', record && tries < 4 ? 6000 : 60_000).catch((err) => err);
      const told = record?.stop().flat().some((m) => m.type === 'editModel');
      if (!(there instanceof Error)) return;
      // A new Preview that comes between the press and the release of the button takes the button away: the user clicks again.
      if (!record || tries === 4 || told) throw new Error(`${there.message}; the host ${told ? 'has' : 'has not'} sent the editor`);
      log.push('Edit clicked again');
    }
  }
  const selected = () => v.eval(() => [...document.querySelectorAll('.pptx-overlay .pptx-sel')].map((e) => e.dataset.id));
  const typing = () => v.eval(() => !!document.querySelector('.pptx-frame .pptx-editor'));
  /** Nothing open and nothing selected; the keys go to the slide. */
  async function rest() {
    for (let i = 0; i < 120; i++) {
      const busy = await v.eval(() => {
        const text = document.querySelector('.pptx-frame .pptx-editor');
        if (document.querySelector('.pptx-dialog, .fv-menu, .pptx-find') || text?.contains(document.activeElement)) return 'key';
        document.querySelector('.pptx-stage').focus({ preventScroll: true }); // (from the notes, a panel or the bar)
        if (document.querySelector('.pptx-overlay .pptx-sel, .pptx-crop')) return 'key';
        return text ? 'wait' : ''; // closed, but not drawn again yet
      });
      if (!busy) return;
      if (busy === 'key') await v.press('Escape');
      await sleep(40);
    }
    throw new Error(`the editor does not come to rest (seed ${seed}: ${log.slice(-4).join(' | ')}); ${await seen()}`);
  }
  const middle = (sel) => v.eval((sel) => {
    const e = document.querySelector(sel);
    if (!e) return null;
    e.scrollIntoView({ block: 'nearest' });
    const r = e.getBoundingClientRect();
    return { cx: r.x + r.width / 2, cy: r.y + r.height / 2 };
  }, sel);
  const px = () => v.eval((w) => document.querySelector('.pptx-frame .pptx-slide').getBoundingClientRect().width / w, deck.w);
  /** Selects objects: with the mouse, and with Tab when something else lies over the middle. */
  async function select(...shapes) {
    await rest();
    for (const [i, s] of shapes.entries()) {
      const want = shapes.slice(0, i + 1).map((x) => x.id).sort().join();
      await v.clickAt(await middle(`.pptx-frame [data-shape="${s.id}"]`), { shift: i > 0 });
      await sleep(30);
      if ((await selected()).sort().join() === want) continue;
      if (i > 0) return false;
      await rest();
      for (let n = 0; n <= cur().shapes.length && (await selected()).join() !== s.id; n++) await v.press('Tab');
      if ((await selected()).join() !== s.id) return false;
    }
    return true;
  }
  /** A tool of the bar; in a narrow window it is in "More tools". */
  const tool = async (key) => {
    const hidden = await v.eval((key) => {
      const b = document.querySelector(`.pptx-tool-${key}`);
      return b.offsetParent ? null : b.getAttribute('aria-label');
    }, key);
    if (!hidden) return v.click(`.pptx-tool-${key}`);
    await v.click('.pptx-tools .fv-more');
    await choose(hidden);
  };
  const menu = async (key, ...labels) => {
    await tool(key);
    for (const label of labels) await choose(label);
  };
  const choose = async (label) => {
      await until(() => v.eval((label) => {
        const item = [...document.querySelectorAll('.fv-menu [role^="menuitem"]')].find((x) => (x.querySelector('.fv-menu-label')?.textContent ?? x.getAttribute('aria-label') ?? x.textContent).trim() === label);
        if (!item) return false;
        item.scrollIntoView({ block: 'nearest' });
        item.click();
        return true;
      }, label), `"${label}" in the menu`);
      await sleep(30);
  };
  const dialog = () => until(() => all('.pptx-dialog'), 'the dialog');
  const goto = async (i) => {
    if (i === at) return;
    await v.eval((i) => document.querySelector('.pptx-page-input').focus(), i);
    await v.press('Control+a');
    await v.type(String(i + 1));
    await v.press('Enter');
    at = i;
    await shown(`go to slide ${i + 1}`);
    await v.eval(() => document.querySelector('.pptx-stage').focus({ preventScroll: true }));
  };
  const strip = async () => {
    await rest();
    await v.clickAt(await middle(`.pptx-thumb[data-index="${at}"]`) ?? (await middle('.pptx-thumb-current')));
    await until(() => v.eval(() => document.querySelector('.pptx-thumbs').contains(document.activeElement)), 'the strip to have the keys');
  };
  const own = (f) => cur().shapes.filter(f);
  const word = () => `${pick(WORDS)}${random(90) + 10}`;

  /** The sections after slides came or went: `order` = old numbers of the slides, undefined = a new one (it belongs to the section of the slide before it). */
  const resection = (order, into) => {
    if (!deck.sections.length) return;
    const home = new Map(deck.sections.flatMap((s, i) => s.slides.map((n) => [n, i])));
    const next = deck.sections.map(() => []);
    let now = 0;
    order.forEach((old, i) => {
      if (into?.has(old)) now = into.get(old);
      else if (old !== undefined) now = home.get(old);
      next[now].push(i);
    });
    deck.sections.forEach((s, i) => (s.slides = next[i]));
  };
  const numbers = () => deck.slides.map((_, i) => i);

  const ACTIONS = {
    async type() {
      const s = pick(own((x) => x.text && x.tag === 'sp'));
      const end = s && s.text[s.text.length - 1];
      if (!s || end.any || end.runs[end.runs.length - 1]?.link || end.runs[end.runs.length - 1]?.sup || !(await select(s))) return false;
      const text = word();
      const more = random(3) === 0 ? word() : '';
      await act(`type "${text}"${more ? ' Enter' : ''} into ${s.id}`, async () => {
        await v.press(random(2) ? 'Enter' : 'F2');
        if (random(2)) await until(typing, 'the text to open'); // else the letters come before it is open
        await v.press('Control+End');
        await v.type(text);
        if (more) {
          await v.press('Enter');
          await v.type(more);
        }
      }, () => {
        if (end.runs.length) end.runs[end.runs.length - 1].t += text;
        else Object.assign(end, { runs: [{ t: text }], any: true });
        if (more) s.text.push({ ...clone(end), runs: [{ ...end.runs[end.runs.length - 1], t: more }] });
      }, { free: true });
      if (random(2)) await v.press('Escape');
    },
    async retype() {
      const s = pick(own((x) => x.text && x.tag === 'sp' && x.text[0].runs.length && !x.text[0].runs[0].link && !x.text[0].runs[0].sup));
      if (!s || !(await select(s))) return false;
      const text = word();
      await act(`write "${text}" over the text of ${s.id}`, async () => {
        await v.press('F2');
        await until(typing, 'the text to open');
        await v.press('Control+a');
        await v.type(text);
      }, () => (s.text = [{ ...s.text[0], runs: [{ ...s.text[0].runs[0], t: text }] }]), { free: true });
    },
    async format() {
      const s = pick(own((x) => x.text && x.tag === 'sp' && plain(x.text).trim() && !x.text.some((p) => p.any || p.runs.some((r) => r.link))));
      if (!s || !(await select(s))) return false;
      const [name, color] = pick(Object.entries(COLORS));
      const size = pick([12, 20, 28]);
      const runs = s.text.flatMap((p) => p.runs);
      const toggle = (key) => [async () => v.press(`Control+${key}`), () => {
        const on = !runs.every((r) => r[key]);
        for (const r of runs) r[key] = on;
      }];
      const way = pick(['b', 'i', 'u', 'color', 'size', 'clear']);
      if (way === 'color' && runs.every((r) => r.color === color)) return false;
      if (way === 'size' && runs.every((r) => r.sz === size)) return false;
      if (way === 'clear' && !runs.some((r) => r.b || r.i || r.u || r.color || r.sz)) return false;
      const [run, change] = { b: toggle('b'), i: toggle('i'), u: toggle('u'), color: [() => menu('color', name), () => runs.forEach((r) => (r.color = color))], size: [() => menu('size', String(size)), () => runs.forEach((r) => (r.sz = size))], clear: [() => tool('clear'), () => s.text.forEach((p) => (p.runs = p.runs.map((r) => ({ t: r.t }))))] }[way];
      await act(`${way} on ${s.id}`, run, change);
    },
    async paragraph() {
      const s = pick(own((x) => x.text && x.tag === 'sp' && plain(x.text).trim()));
      if (!s || !(await select(s))) return false;
      const [key, algn] = pick([['e', 'ctr'], ['r', 'r'], ['j', 'just']]);
      const way = pick(['align', 'bullet', 'level']);
      if (way === 'align') {
        if (s.text.every((p) => p.algn === algn)) return false;
        return act(`align ${algn} ${s.id}`, () => v.press(`Control+${key}`), () => s.text.forEach((p) => (p.algn = algn)));
      }
      if (way === 'bullet') {
        const [label, bu] = pick([['✓   Check mark', '✓'], ['a.  b.  c.', 'alphaLcPeriod']]);
        if (s.text.some((p) => p.bu === bu)) return false;
        return act(`bullet ${bu} ${s.id}`, () => menu('bullets', label), () => s.text.forEach((p) => (p.bu = bu)));
      }
      if (s.text.some((p) => p.lvl > 7)) return false;
      await act(`level of ${s.id}`, () => tool('indent'), () => s.text.forEach((p) => p.lvl++));
    },
    async draw() {
      if (cur().shapes.length > 24) return false;
      await rest();
      const [label, geom] = pick([['Rectangle', 'rect'], ['Ellipse', 'ellipse'], ['Rounded rectangle', 'roundRect'], ['Line', 'line'], ['Arrow', 'straightConnector1']]);
      const line = ['line', 'straightConnector1'].includes(geom);
      const k = await px();
      const a = { x: 40 + random(500), y: 90 + random(200) };
      const d = { x: 60 + random(200), y: 40 + random(120) };
      const o = await v.eval(() => (({ x, y }) => ({ x, y }))(document.querySelector('.pptx-frame .pptx-slide').getBoundingClientRect()));
      const to = (p) => ({ cx: o.x + p.x * k, cy: o.y + p.y * k });
      await act(`draw ${geom}`, async () => {
        await menu('shapes', label);
        await v.drag(to(a), to({ x: a.x + d.x, y: a.y + d.y }), { alt: line }); // (a line would attach itself to a shape here)
      }, () => cur().shapes.push({ tag: line ? 'cxnSp' : 'sp', geom, ...a, w: d.x, h: d.y, rot: 0, flipH: false, flipV: false, alt: '', tol: 2, any: ['fill', 'line', 'geom'], ...(line ? {} : { text: [{ runs: [], lvl: 0, algn: 'ctr' }] }) }));
      const s = cur().shapes.at(-1);
      if (!line && random(2)) {
        const text = word();
        await act(`type "${text}" on the new ${geom}`, () => v.type(text), () => (s.text = [{ ...s.text[0], runs: [{ t: text }] }]), { free: true });
      }
    },
    async textBox() {
      if (cur().shapes.length > 24) return false;
      await rest();
      const text = word();
      const k = await px();
      const o = await v.eval(() => (({ x, y }) => ({ x, y }))(document.querySelector('.pptx-frame .pptx-slide').getBoundingClientRect()));
      const a = { x: 60 + random(500), y: 60 + random(350) };
      await act('a text box', async () => {
        await tool('textBox');
        await v.clickAt({ cx: o.x + a.x * k, cy: o.y + a.y * k });
      }, () => cur().shapes.push({ tag: 'sp', geom: 'rect', ...a, w: 260, h: 36, rot: 0, flipH: false, flipV: false, alt: '', tol: 2, fill: 'none', any: ['line', 'w', 'h'], text: [{ runs: [], lvl: 0 }] }));
      const s = cur().shapes.at(-1);
      await act(`type "${text}" into it`, () => v.type(text), () => (s.text = [{ runs: [{ t: text }], lvl: 0 }]), { free: true });
    },
    async move() {
      const s = pick(cur().shapes);
      if (!s || !(await select(s))) return false;
      const k = await px();
      const d = { x: s.x > 300 ? -20 - random(150) : 20 + random(150), y: s.y > 200 ? -15 - random(80) : 15 + random(80) };
      if (random(2)) {
        const seen = await v.eval((id) => (({ width, height }) => Math.min(width, height))(document.querySelector(`.pptx-frame [data-shape="${id}"]`).getBoundingClientRect()), s.id);
        if (seen < 14) return false; // (the picture of 2 pixels is as small as its handles: with the keys)
        const from = await middle(`.pptx-frame [data-shape="${s.id}"]`);
        // (Through the empty middle of an object the mouse takes the text below it: only where nothing else lies.)
        const there = await v.eval((p) => [...new Set(document.elementsFromPoint(p.cx, p.cy).map((e) => e.closest('.pptx-frame [data-shape]')?.dataset.shape).filter(Boolean))], from);
        if (there.join() !== s.id) return false;
        const under = await v.eval((p, id) => JSON.stringify([document.elementFromPoint(p.cx, p.cy)?.className, p, document.querySelector(`.pptx-frame [data-shape="${id}"]`).getBoundingClientRect(), document.querySelector('.pptx-frame .pptx-slide').getBoundingClientRect()]), from, s.id);
        assert.doesNotMatch(under, /^\["pptx-(?:handle|rotate)/, `the middle of ${s.id} is free: ${under}`);
        return act(`drag ${s.id} by ${d.x}, ${d.y}`, () => v.drag(from, { cx: from.cx + d.x * k, cy: from.cy + d.y * k }, { alt: true }), () => {
          setBox(s, { x: s.x + d.x, y: s.y + d.y });
          s.tol = (s.tol ?? 0) + 1.6;
        });
      }
      const n = 1 + random(5);
      const [key, dx, dy] = pick([['ArrowRight', 5, 0], ['ArrowLeft', -5, 0], ['ArrowDown', 0, 5], ['Control+ArrowUp', 0, -1]]);
      await act(`${n} × ${key} on ${s.id}`, async () => {
        for (let i = 0; i < n; i++) await v.press(key);
      }, () => setBox(s, { x: s.x + n * dx, y: s.y + n * dy }), { free: true });
    },
    async size() {
      const s = pick(own((x) => x.tag === 'sp' || x.tag === 'pic' || x.tag === 'grpSp'));
      if (!s || !(await select(s))) return false;
      const n = 1 + random(4);
      await act(`${n} × Shift+ArrowRight on ${s.id}`, async () => {
        for (let i = 0; i < n; i++) await v.press('Shift+ArrowRight');
      }, () => setBox(s, { w: s.w + 5 * n }), { free: true });
    },
    async turn() {
      const s = pick(own((x) => x.tag !== 'graphicFrame' && !x.kids));
      if (!s || !(await select(s))) return false;
      const [label, change] = pick([['Turn right 90°', () => (s.rot = (s.rot + 90) % 360)], ['Turn left 90°', () => (s.rot = (s.rot + 270) % 360)], ['Flip left to right', () => (s.flipH = !s.flipH)], ['Flip upside down', () => (s.flipV = !s.flipV)]]);
      await act(`${label} ${s.id}`, () => menu('arrange', label), change);
    },
    async arrange() {
      const list = own((x) => x.tag === 'sp');
      if (list.length < 3) return false;
      const some = [0, 1, 2].map(() => list.splice(random(list.length), 1)[0]);
      if (!(await select(...some))) return false;
      const b = some.map(bounds);
      const [l, t, r, d] = [Math.min(...b.map((x) => x.l)), Math.min(...b.map((x) => x.t)), Math.max(...b.map((x) => x.r)), Math.max(...b.map((x) => x.b))];
      const tol = Math.max(...some.map((s) => s.tol ?? 0)) + 0.1;
      const set = (f) => some.forEach((s, i) => Object.assign(s, f(s, b[i]), { tol }));
      const [label, change, same] = pick([
        ['Left', () => set((s, x) => ({ x: s.x + l - x.l }))], ['Right', () => set((s, x) => ({ x: s.x + r - x.r }))], ['Middle', () => set((s) => ({ y: (t + d) / 2 - s.h / 2 }))],
        ['Bottom', () => set((s, x) => ({ y: s.y + d - x.b }))], ['Same width', () => set((s) => ({ w: some[0].w })), some.every((s) => near(s.w, some[0].w, 0.5))],
        ['Distribute across', () => {
          const order = some.map((s, i) => ({ s, b: b[i] })).sort((p, q) => p.b.l - q.b.l);
          const end = order[2].b.r;
          const gap = (end - l - order.reduce((n, x) => n + x.b.r - x.b.l, 0)) / 2;
          let x = l;
          for (const o of order) {
            Object.assign(o.s, { x: o.s.x + x - o.b.l, tol: 2 * tol + 0.2 });
            x += o.b.r - o.b.l + gap;
          }
        }],
      ]);
      // (A list that stands so already is no step.)
      const was = JSON.stringify(some.map((s) => [s.x, s.y, s.w].map(Math.round)));
      const copy = some.map((s) => ({ ...s }));
      change();
      const moved = JSON.stringify(some.map((s) => [s.x, s.y, s.w].map(Math.round))) !== was;
      some.forEach((s, i) => Object.assign(s, copy[i], { tol: copy[i].tol }));
      if (same || !moved) return false;
      await act(`${label} ${some.map((s) => s.id)}`, () => menu('arrange', label), change);
    },
    async group() {
      const groups = own((x) => x.kids && !x.rot && !x.flipH && !x.flipV);
      if (groups.length && random(2)) {
        const g = pick(groups);
        if (!(await select(g))) return false;
        return act(`ungroup ${g.id}`, () => v.press('Control+Shift+g'), () => cur().shapes.splice(cur().shapes.indexOf(g), 1, ...g.kids.map((k) => ({ ...k, tol: (k.tol ?? 0) + (g.tol ?? 0) + 0.1 }))));
      }
      const list = own((x) => (x.tag === 'sp' && !x.any?.includes('h')) || x.tag === 'pic');
      if (list.length < 3) return false;
      const some = [0, 1].map(() => list.splice(random(list.length), 1)[0]);
      // A placeholder does not go into a group in PowerPoint either.
      if (!(await select(...some)) || some.some((s) => s.geom === undefined && s.tag === 'sp')) return false;
      const b = some.map(bounds);
      const box = { x: Math.min(...b.map((x) => x.l)), y: Math.min(...b.map((x) => x.t)) };
      await act(`group ${some.map((s) => s.id)}`, () => v.press('Control+g'), () => {
        const kids = cur().shapes.filter((s) => some.includes(s));
        const top = cur().shapes.indexOf(kids[1]);
        cur().shapes.splice(top, 1, { tag: 'grpSp', ...box, w: Math.max(...b.map((x) => x.r)) - box.x, h: Math.max(...b.map((x) => x.b)) - box.y, rot: 0, flipH: false, flipV: false, alt: '', tol: 2 * Math.max(...some.map((s) => s.tol ?? 0)) + 0.1, kids });
        cur().shapes.splice(cur().shapes.indexOf(kids[0]), 1);
      });
    },
    async copy() {
      if (cur().shapes.length > 24) return false;
      const s = pick(own((x) => !x.chart));
      if (!s || !(await select(s))) return false;
      const fast = random(3) === 0;
      const twin = () => {
        const c = clone(s);
        for (const x of tree([c])) for (const key of ['id', 'st', 'end']) delete x[key]; // (a line alone is attached to nothing)
        for (const x of tree([c])) x.any = [...(x.any ?? []), 'geom'];
        setBox(c, { x: c.x + 14, y: c.y + 14 });
        cur().shapes.push(c);
        return c;
      };
      await act(`duplicate ${s.id}`, () => v.press('Control+d'), twin);
      if (fast) await act('delete the copy', () => v.press('Delete'), () => cur().shapes.pop());
    },
    async remove() {
      const s = pick(cur().shapes);
      if (cur().shapes.length < 4 || !(await select(s))) return false;
      await act(`delete ${s.id}`, () => v.press(pick(['Delete', 'Backspace'])), () => cur().shapes.splice(cur().shapes.indexOf(s), 1));
    },
    async order() {
      const list = cur().shapes;
      const s = pick(list);
      if (list.length < 3 || !(await select(s))) return false;
      const i = list.indexOf(s);
      const [label, to] = pick([['Bring to front', list.length - 1], ['Send to back', 0], ['Bring forward', i + 1], ['Send backward', i - 1]]);
      if (to === i || to < 0 || to >= list.length) return false;
      await act(`${label} ${s.id}`, () => menu('arrange', label), () => list.splice(to, 0, ...list.splice(i, 1)));
    },
    async look() {
      const s = pick(own((x) => x.tag === 'sp' && x.geom));
      if (!s || !(await select(s))) return false;
      const [name, color] = pick([...Object.entries(COLORS), ['none', 'none']]);
      const key = pick(['fill', 'line']);
      if (s[key] === color) return false;
      await act(`${key} ${name} ${s.id}`, () => menu(key, color === 'none' ? (key === 'fill' ? 'No fill' : 'No line') : name), () => {
        s[key] = color;
        s.any = s.any?.filter((x) => x !== key);
      });
    },
    async alt() {
      const s = pick(cur().shapes);
      if (!s || !(await select(s))) return false;
      const text = `About ${word()}`;
      await act(`alternative text of ${s.id}`, async () => {
        await menu('arrange', 'Alternative text…');
        await dialog();
        await v.press('Control+a');
        await v.type(text);
        await v.press('Control+Enter');
      }, () => (s.alt = text));
    },
    async link() {
      const s = pick(own((x) => x.tag === 'sp' && x.geom));
      if (!s || !(await select(s))) return false;
      const name = `www.example.com/${random(900)}`;
      await act(`link on ${s.id}`, async () => {
        await v.press('Control+k');
        await dialog();
        await v.press('Control+a');
        await v.type(name);
        await v.press('Enter');
      }, () => (s.link = `https://${name}`));
    },
    async connect() {
      const list = own((x) => sitesOf(x));
      if (list.length < 2 || cur().shapes.length > 24) return false;
      const two = [0, 1].map(() => list.splice(random(list.length), 1)[0]);
      if (!(await select(...two))) return false;
      const pairs = sitesOf(two[0]).flatMap((a, i) => sitesOf(two[1]).map((b, j) => {
        const [p, q] = [pointOf(two[0], a), pointOf(two[1], b)];
        return { i, j, p, q, far: Math.hypot(p[0] - q[0], p[1] - q[1]) };
      })).sort((a, b) => a.far - b.far);
      if (pairs[1].far - pairs[0].far < 8) return false; // two ways that are as good
      const [{ i, j, p, q }] = pairs;
      await act(`connect ${two.map((s) => s.id)}`, () => menu('arrange', 'Connect with an arrow'), () => cur().shapes.push({ tag: 'cxnSp', geom: 'straightConnector1', ...between(p, q), alt: '', tol: (two[0].tol ?? 0) + (two[1].tol ?? 0), any: ['fill', 'line'], st: `${two[0].id}:${i}`, end: `${two[1].id}:${j}` }));
    },
    async picture() {
      const png = 'iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg==';
      if (cur().shapes.length > 24) return false;
      await rest();
      // (No clipboard here: the page gets the event with its own data.)
      await act('a picture', () => v.eval((png) => {
        const dt = new DataTransfer();
        dt.items.add(new File([Uint8Array.from(atob(png), (c) => c.charCodeAt(0))], 'a.png', { type: 'image/png' }));
        document.querySelector('.pptx-stage').dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
      }, png), () => cur().shapes.push({ tag: 'pic', x: 0, y: 0, w: 1, h: 1, rot: 0, flipH: false, flipV: false, alt: '', any: ['x', 'y', 'w', 'h', 'alt', 'geom', 'line', 'fill'], crop: [0, 0, 0, 0] }));
    },
    async crop() {
      const s = pick(own((x) => x.tag === 'pic' && x.crop.every((c) => c === 0) && !x.any && !x.rot && !x.flipH && !x.flipV && x.w > 60));
      if (!s || !(await select(s))) return false;
      const n = 1 + random(4);
      await act(`crop ${s.id}`, async () => {
        await menu('arrange', 'Crop');
        await until(() => all('.pptx-crop-frame'), 'the crop frame');
        for (let i = 0; i < n; i++) await v.press('ArrowRight'); // the left side
        await v.press('Enter');
      }, () => {
        s.crop = [(5 * n) / s.w, 0, 0, 0];
        setBox(s, { x: s.x + 5 * n, w: s.w - 5 * n });
      });
    },
    async table() {
      let s = pick(own((x) => x.table));
      if (!s) {
        if (cur().shapes.length > 24) return false;
        await rest();
        const cell = () => ({ text: [{ runs: [], lvl: 0 }], span: '1x1' });
        await act('a table', async () => {
          await menu('shapes', 'Table…');
          await dialog();
          await v.type('2');
          await v.press('Enter');
        }, () => cur().shapes.push({ tag: 'graphicFrame', x: 96, y: 0, w: 768, h: 0, rot: 0, flipH: false, flipV: false, alt: '', any: ['x', 'w', 'y', 'h'], table: [0, 1, 2].map(() => [cell(), cell()]) }));
        s = cur().shapes.at(-1);
        const [a, b] = [word(), word()];
        return act(`type "${a}" Tab "${b}" into it`, async () => {
          await v.press('Enter');
          await v.type(a);
          await v.press('Tab');
          await v.type(b);
        }, () => {
          s.table[0][0].text = [{ runs: [{ t: a }], lvl: 0 }];
          s.table[0][1].text = [{ runs: [{ t: b }], lvl: 0 }];
        }, { free: true });
      }
      await rest();
      const cells = s.table.flatMap((r, y) => r.map((c, x) => ({ c, x, y })).filter(({ c }) => c.span === '1x1' && !c.merged));
      const { c, x, y } = pick(cells);
      const where = `.pptx-frame [data-shape="${s.id}"] [data-cell="${y},${x}"]`;
      const mid = await middle(where);
      await v.clickAt(mid);
      await sleep(40);
      if ((await selected()).join() !== s.id) return false;
      const marked = await v.eval((where) => [document.querySelector('.pptx-sel-cells'), document.querySelector(where)].map((e) => e && (({ x, y, width, height }) => [x, y, width, height].map(Math.round))(e.getBoundingClientRect())), where);
      assert.ok(marked[0] && marked[1].every((n, i) => near(n, marked[0][i], 4)), `the clicked cell ${y},${x} is the marked one: ${JSON.stringify(marked)}, clicked ${JSON.stringify(mid)}`);
      const simple = s.table.every((r) => r.every((k) => k.span === '1x1' && !k.merged));
      const way = pick(['type', 'row', 'column', 'fill', ...(simple ? ['delete', 'merge'] : [])]);
      const fresh = (from) => ({ text: [{ runs: [], lvl: 0, algn: from.text[0].algn }], span: '1x1', fill: from.fill });
      s.any = [...(s.any ?? []), 'x', 'y', 'w', 'h'];
      if (way === 'type') {
        const text = word();
        const run = c.text.at(-1).runs.at(-1);
        return act(`type "${text}" into the cell ${y},${x}`, async () => {
          await v.press('F2');
          await until(typing, 'the cell to open');
          await v.press('Control+End');
          await v.type(text);
        }, () => {
          if (run) run.t += text;
          else Object.assign(c.text.at(-1), { runs: [{ t: text }], any: true });
        }, { free: true });
      }
      if (way === 'fill') {
        const [name, color] = pick(Object.entries(COLORS));
        if (c.fill === color) return false;
        return act(`cell ${y},${x} ${name}`, () => menu('fill', name), () => (c.fill = color));
      }
      if (way === 'row') {
        if (!simple) return false;
        return act(`row below ${y}`, () => menu('table', 'Row below'), () => s.table.splice(y + 1, 0, s.table[y].map(fresh)));
      }
      if (way === 'column') {
        if (!simple) return false;
        return act(`column right of ${x}`, () => menu('table', 'Column on the right'), () => s.table.forEach((r) => r.splice(x + 1, 0, fresh(r[x]))));
      }
      if (way === 'delete') {
        if (s.table.length < 3) return false;
        return act(`delete row ${y}`, () => menu('table', 'Delete row'), () => s.table.splice(y, 1));
      }
      if (x + 1 >= s.table[0].length) return false;
      await act(`merge ${y},${x} with the right one`, () => menu('table', 'Merge with the cell on the right'), () => {
        const other = s.table[y][x + 1];
        const filled = (k) => plain(k.text).length > 0;
        c.text = filled(c) ? (filled(other) ? [...c.text, ...other.text] : c.text) : filled(other) ? other.text : c.text;
        c.span = '1x2';
        Object.assign(other, { text: [{ runs: [], lvl: 0, any: true }], merged: true });
        // (What is under a merged cell is not seen: its format does not matter.)
        other.text[0].algn = c.text[0].algn;
      });
    },
    async chart() {
      const s = pick(own((x) => x.chart));
      if (!s || !(await select(s))) return false;
      const title = `Chart ${word()}`;
      const value = random(900);
      const label = `${s.chart.series[0].name}, ${s.chart.cats[1]}`;
      await act(`chart ${s.id}: title, ${label} = ${value}`, async () => {
        await v.press('Enter');
        await until(() => all('.pptx-chart-grid'), 'the chart dialog');
        await v.click('.pptx-dialog input');
        await v.press('Control+a');
        await v.type(title);
        await v.click(`.pptx-chart-grid [aria-label="${label}"]`);
        await v.press('Control+a');
        await v.type(String(value));
        await v.press('Control+Enter');
      }, () => {
        s.chart.title = title;
        s.chart.series[0].values[1] = value;
      });
    },
    async notes() {
      await rest();
      if (!(await v.eval(() => !!document.querySelector('.pptx-notes')?.offsetParent))) return false;
      const text = word();
      await until(async () => {
        await v.clickAt(await middle('.pptx-notes-body'));
        await sleep(200);
        return v.eval(() => !!document.activeElement?.closest('.pptx-notes .pptx-editor'));
      }, 'the caret in the notes');
      const over = random(2) === 0;
      await act(`notes "${text}"`, async () => {
        await v.press(over ? 'Control+a' : 'Control+End');
        await v.type(text);
      }, () => (cur().notes = over ? text : cur().notes + text), { free: true });
      if (random(2)) await v.press('Escape');
    },
    async comment() {
      const list = cur().comments;
      const way = list.length ? pick(['new', 'answer', 'change', 'delete']) : 'new';
      const text = `Is ${word()} right?`;
      await rest();
      const button = (start, i) => until(() => v.eval((start, i) => {
        const b = [...document.querySelectorAll(`.pptx-comments [aria-label^="${start}"]`)][i];
        b?.click();
        return !!b;
      }, start, i), `the button "${start}"`);
      const write = async () => {
        await dialog();
        await v.press('Control+a');
        await v.type(text);
        await v.press('Control+Enter');
      };
      if (way !== 'new' && !(await v.eval(() => !!document.querySelector('.pptx-comments')?.offsetParent))) await v.click('.pptx-comments-btn');
      const tops = list.map((c, i) => i).filter((i) => !list[i].answer);
      const n = random(way === 'answer' ? tops.length : list.length);
      const end = (i) => {
        let e = i + 1;
        while (list[e]?.answer) e++;
        return e;
      };
      if (way === 'new') return act('a comment', async () => {
        await v.press('Control+Alt+m');
        await write();
      }, () => list.push({ answer: false, text }));
      if (way === 'answer') return act(`answer comment ${n}`, async () => {
        await button('Answer the comment', n);
        await write();
      }, () => list.splice(end(tops[n]), 0, { answer: true, text }));
      if (way === 'change') return act(`change comment ${n}`, async () => {
        await button('Change the', n);
        await write();
      }, () => (list[n].text = text));
      await act(`delete comment ${n}`, () => button('Delete the', n), () => list.splice(n, list[n].answer ? 1 : end(n) - n));
    },
    async slideNew() {
      if (deck.slides.length > 14) return false;
      await rest();
      await act('a new slide', () => v.press('Control+m'), () => {
        const order = numbers();
        order.splice(at + 1, 0, undefined);
        resection(order);
        // The layout of the slide before; after a title slide the one for content.
        const only = /slideLayout3\.xml$/.test(cur().layout);
        const layout = only ? cur().layout : FRESH.layout;
        deck.slides.splice(++at, 0, { ...FRESH, key: `new ${log.length}`, layout, shapes: clone(FRESH.shapes.slice(0, only ? 1 : 2)), comments: [] });
      });
    },
    async slideCopy() {
      if (deck.slides.length > 14) return false;
      await strip();
      await act(`duplicate slide ${at + 1}`, () => v.press('Control+d'), () => {
        const order = numbers();
        order.splice(at + 1, 0, undefined);
        resection(order);
        deck.slides.splice(at + 1, 0, { ...clone(cur()), key: `copy ${log.length}`, comments: [] }); // (a copy has no comments, as FileStudio says)
        at++;
      });
    },
    async slideMove() {
      if (deck.slides.length < 3) return false;
      await strip();
      const dir = pick([-1, 1]);
      const home = (i) => deck.sections.findIndex((s) => s.slides.includes(i));
      const sec = home(at);
      const edge = sec >= 0 && (dir < 0 ? deck.sections[sec].slides[0] === at : deck.sections[sec].slides.at(-1) === at);
      const order = numbers();
      const key = `Alt+Arrow${dir < 0 ? 'Up' : 'Down'}`;
      if (edge) {
        if (!deck.sections[sec + dir]) return false;
        return act(`slide ${at + 1} into the section ${dir < 0 ? 'above' : 'below'}`, () => v.press(key), () => resection(order, new Map([[at, sec + dir]])));
      }
      if (!order.includes(at + dir)) return false;
      await act(`slide ${at + 1} ${dir < 0 ? 'up' : 'down'}`, () => v.press(key), () => {
        [order[at], order[at + dir]] = [order[at + dir], order[at]];
        deck.slides = order.map((i) => deck.slides[i]);
        resection(order, sec >= 0 ? new Map([[at, sec]]) : undefined);
        at += dir;
      });
    },
    async slideHide() {
      await rest();
      await act(`${cur().hidden ? 'show' : 'hide'} slide ${at + 1}`, () => menu('slide', cur().hidden ? 'Show' : 'Hide'), () => (cur().hidden = !cur().hidden));
    },
    async slideDelete() {
      if (deck.slides.length < 6) return false;
      await strip();
      await act(`delete slide ${at + 1}`, () => v.press('Delete'), () => {
        const order = numbers();
        order.splice(at, 1);
        resection(order);
        deck.slides.splice(at, 1);
        at = Math.min(at, deck.slides.length - 1);
        // (A link to a slide that is gone goes too; the sample has none.)
      });
    },
    async background() {
      const [name, color] = pick(Object.entries(COLORS));
      if (cur().bg === color) return false;
      await rest();
      await act(`background ${name}`, () => menu('slide', 'Background colour…', name), () => (cur().bg = color));
    },
    async section() {
      const secs = deck.sections;
      const sec = secs.findIndex((s) => s.slides.includes(at));
      await rest();
      const name = word().replace(/[<"]/g, '');
      const ask = async () => {
        await dialog();
        await v.press('Control+a');
        await v.type(name);
        await v.press('Enter');
      };
      const way = pick(sec >= 0 ? ['add', 'rename', 'remove', 'move'] : ['add']);
      if (way === 'add') {
        if (secs.length > 4) return false;
        return act(`section "${name}" from slide ${at + 1}`, async () => {
          await menu('slide', 'Section…', 'Add section here…');
          await ask();
        }, () => {
          if (sec < 0) return void (deck.sections = [...(at > 0 ? [{ name: 'Default Section', slides: numbers().slice(0, at) }] : []), { name, slides: numbers().slice(at) }]);
          const own = secs[sec].slides;
          secs.splice(sec + 1, 0, { name, slides: own.filter((i) => i >= at) });
          secs[sec] = { ...secs[sec], slides: own.filter((i) => i < at) };
        });
      }
      if (way === 'rename') return act(`rename section ${sec}`, async () => {
        await menu('slide', 'Section…', 'Rename section…');
        await ask();
      }, () => (secs[sec].name = name));
      if (way === 'remove') return act(`remove section ${sec}`, () => menu('slide', 'Section…', 'Remove section, keep slides'), () => {
        const [gone] = secs.splice(sec, 1);
        if (!secs.length) return;
        const to = secs[Math.max(0, sec - 1)];
        to.slides = [...to.slides, ...gone.slides].sort((a, b) => a - b);
      });
      const dir = pick([-1, 1]);
      if (!secs[sec + dir]) return false;
      await act(`section ${sec} ${dir < 0 ? 'up' : 'down'}`, () => menu('slide', 'Section…', `Move section ${dir < 0 ? 'up' : 'down'}`), () => {
        const shownSlide = cur();
        secs.splice(sec + dir, 0, ...secs.splice(sec, 1));
        const order = secs.flatMap((s) => s.slides);
        deck.slides = order.map((i) => deck.slides[i]);
        let n = 0;
        for (const s of secs) s.slides = s.slides.map(() => n++);
        at = deck.slides.indexOf(shownSlide);
      });
    },
    async slideSize() {
      const wide = deck.w > 900;
      const fit = random(3) > 0;
      await rest();
      await act(`slide size ${wide ? '4:3' : '16:9'} ${fit ? 'fit' : 'keep'}`, async () => {
        await menu('slide', 'Slide size…');
        await dialog();
        await v.press(wide ? 'ArrowDown' : 'ArrowUp');
        if (!fit) await v.click('.pptx-dialog input[value="keep"]');
        await v.press('Control+Enter');
      }, () => {
        const to = wide ? 720 : 960;
        const k = fit ? Math.min(to / deck.w, 1) : 1;
        const [dx, dy] = [(to - deck.w * k) / 2, (540 - 540 * k) / 2];
        const change = (shapes) => {
          for (const s of shapes) {
            Object.assign(s, { x: s.x * k + dx, y: s.y * k + dy, w: s.w * k, h: s.h * k, tol: (s.tol ?? 0) + 0.1 });
            if (s.kids) change(s.kids);
          }
        };
        for (const slide of [...deck.slides, FRESH]) {
          change(slide.shapes);
          for (const text of textsOf(slide)) for (const p of text) for (const r of p.runs) if (r.sz) r.sz *= k;
        }
        deck.w = to;
      });
    },
    async replace() {
      const find = pick(['slide', 'a', 'Q', 'plan']);
      const into = word();
      const pattern = new RegExp(find, 'gi');
      const split = deck.slides.some((s) => textsOf(s).some((text) => text.some((p) => {
        const whole = p.runs.map((r) => r.t).join('');
        return (whole.match(pattern) ?? []).length !== p.runs.reduce((n, r) => n + (r.t.match(pattern) ?? []).length, 0);
      })));
      const any = deck.slides.some((s) => textsOf(s).some((t) => t.some((p) => p.runs.some((r) => r.t.match(pattern)))) || s.notes.match(pattern));
      if (!any || split) return false;
      await rest();
      await act(`replace all "${find}" with "${into}"`, async () => {
        await v.press('Control+f');
        await until(() => v.eval(() => !!document.activeElement?.closest('.pptx-find')), 'the find bar');
        await v.press('Control+a');
        await v.type(find);
        await v.click('.pptx-find [aria-label="Replace with"]');
        await v.press('Control+a');
        await v.type(into);
        // (Off while it searches for what was typed last.)
        await sleep(300);
        await until(() => v.eval(() => [...document.querySelectorAll('.pptx-find button')].some((b) => b.textContent === 'Replace all' && !b.disabled)), 'the matches');
        await v.click('.pptx-find button', 'Replace all');
      }, () => {
        for (const s of deck.slides) {
          for (const text of textsOf(s)) for (const p of text) for (const r of p.runs) r.t = r.t.replace(pattern, () => into);
          s.notes = s.notes.replace(pattern, () => into);
        }
      });
    },
    async undo() {
      if (!past.length) return false;
      if (await all('.pptx-find')) await rest(); // its fields have their own undo
      const n = Math.min(past.length, 1 + random(4));
      log.push(`undo ${n}`);
      for (let i = 0; i < n; i++) await back();
    },
    async redo() {
      if (!future.length) return false;
      if (await all('.pptx-find')) await rest();
      const n = Math.min(future.length, 1 + random(4));
      log.push(`redo ${n}`);
      for (let i = 0; i < n; i++) await again();
    },
    async go() {
      await rest();
      const to = random(deck.slides.length);
      log.push(`go to slide ${to + 1}`);
      await goto(to);
    },
    async mode() {
      log.push('Preview and back');
      await rest();
      await v.click('.pptx-mode-btn[data-mode="preview"]');
      await until(async () => !(await all('.pptx-editing')), 'the Preview');
      await shown('the Preview', true);
      await edit();
      await shown('Edit again');
    },
    async show() {
      const open = numbers().filter((i) => !deck.slides[i].hidden);
      if (!open.length) return false;
      log.push('the show');
      await rest();
      const is = (text) => until(async () => (await v.eval(() => document.querySelector('.pptx-show-count')?.textContent ?? '')) === text, `the show at "${text}"`, 6000);
      // (VS Code can take the keys for a moment while it changes the window: then the user presses again.)
      const press = async (key, want) => {
        for (let tries = 1; ; tries++) {
          await v.press(key);
          if (await is(want).then(() => true, () => false)) return;
          log.push(`${key} did nothing: ${await seen()}`);
          assert.ok(tries < 3, `${key} in the show`);
        }
      };
      await v.press('F5');
      await is(`${open[0] + 1} / ${deck.slides.length}`);
      await until(() => v.eval(() => document.hasFocus() && !!document.activeElement?.closest('.pptx-show')), 'the show to have the keys');
      if (open.length > 1) {
        await press('ArrowRight', `${open[1] + 1} / ${deck.slides.length}`); // (hidden ones are left out)
      }
      await press('Escape', '');
      await sleep(600); // the window changes back in steps
      at = open[1] ?? open[0]; // the slide that was shown last
      await shown('the show');
    },
    async save() {
      log.push('save');
      await v.press('Control+s');
      await check('a save');
    },
    async typeAndSave() {
      // Nothing between the last letter and Ctrl+S.
      const s = own((x) => x.text && x.tag === 'sp' && x.text.at(-1).runs.length && !x.text.at(-1).any && !x.text.at(-1).runs.at(-1).link && !x.text.at(-1).runs.at(-1).sup)[0];
      if (!s || !(await select(s))) return false;
      const text = word();
      await act(`type "${text}" into ${s.id} and save at once`, async () => {
        await v.press('F2');
        await until(typing, 'the text to open');
        await v.press('Control+End');
        await v.type(text);
        await v.press('Control+s');
      }, () => (s.text.at(-1).runs.at(-1).t += text), { free: true });
      await check('the save');
    },
  };
  /** What a new slide holds: the placeholders of the layout "content". */
  const FRESH = (() => {
    const s = clone(deck.slides[1]);
    return { layout: s.layout, hidden: false, notes: '', bg: undefined, shapes: s.shapes.map((x) => ({ ...x, text: [{ runs: [], lvl: 0 }] })) };
  })();

  const freshStart = clone(FRESH);

  // ----- undo, save, compare -----

  async function back() {
    const step = past.pop();
    const from = version();
    for (let i = 0; i < step.n; i++) {
      const n = version();
      await v.press('Control+z');
      await until(() => version() > n, `Ctrl+Z of "${step.what}"`);
    }
    future.push({ ...step, after: deck, afterPage: at, fresh: clone(FRESH) });
    deck = clone(step.before);
    if (step.freshBefore) Object.assign(FRESH, step.freshBefore);
    assert.equal(version() - from, step.n);
    await settle(`undo of "${step.what}"`);
  }
  async function again() {
    const step = future.pop();
    for (let i = 0; i < step.n; i++) {
      const n = version();
      await v.press('Control+y');
      await until(() => version() > n, `Ctrl+Y of "${step.what}"`);
    }
    past.push({ what: step.what, before: step.before, page: step.page, n: step.n, freshBefore: step.freshBefore });
    deck = step.after;
    await settle(`redo of "${step.what}"`);
  }
  /** Undo and redo may go to the slide of the change. */
  async function settle(what) {
    await sleep(60);
    await until(async () => (await shownNow()).total === deck.slides.length, `${deck.slides.length} slides after ${what}`);
    await sleep(60);
    at = (await shownNow()).page - 1;
    await shown(what);
  }

  async function check(what) {
    await until(() => !h.isDirty(uri), 'the save', 30_000);
    const saved = h.readBytes(uri);
    const got = await readDeck(saved);
    const wrong = [...differences(deck, got), ...(await problems(saved))];
    if (wrong.length) {
      if (process.env.FS_IT_DAYS_KEEP) fs.writeFileSync(path.join(process.env.FS_IT_DAYS_KEEP, `bad-${seed}-${log.length}.pptx`), saved);
      assert.fail(`after ${what} (seed ${seed}, step ${log.length}):\n  ${wrong.slice(0, 12).join('\n  ')}\n  steps: ${log.join(' | ')}`);
    }
    // From here on the places are the exact ones of the file.
    adopt(deck, got);
  }
  function adopt(want, got) {
    want.slides.forEach((s, i) => {
      const take = (a, b) => a.forEach((x, n) => {
        for (const key of ['x', 'y', 'w', 'h', 'rot', 'id', 'geom', 'fill', 'line', 'alt', 'flipH', 'flipV']) x[key] = b[n][key];
        delete x.tol;
        delete x.any;
        if (x.text) x.text = b[n].text;
        if (x.table) x.table = b[n].table;
        if (x.crop) x.crop = b[n].crop;
        if (x.kids) take(x.kids, b[n].kids);
      });
      take(s.shapes, got.slides[i].shapes);
      s.layout = got.slides[i].layout;
    });
  }

  /** A second editor of the same file is told about an edit of the first one. */
  async function secondEditor() {
    await rest();
    const group = vscode.window.tabGroups.activeTabGroup.viewColumn;
    await h.openWith(uri, undefined, { viewColumn: group + 1, preserveFocus: true });
    await until(() => api.state(uri.toString()).viewsReady.length === 2 && api.state(uri.toString()).viewsReady.every(Boolean), 'the second editor', 60_000);
    await h.focusTab(h.allTabs().find((t) => t.group.viewColumn === group && t.input?.uri?.toString() === uri.toString()));
    await sleep(500);
    let record = api.record(uri.toString());
    await goto(0);
    await ACTIONS.slideHide();
    await sleep(300);
    // (The second one is in the Preview: it gets a new one a moment later.)
    const told = [];
    await until(() => {
      for (const [i, list] of record.stop().entries()) (told[i] ??= []).push(...list.map((m) => m.type));
      record = api.record(uri.toString());
      return told.length === 2 && told[0].includes('editResult') && told[1].includes('init');
    }, 'both editors to get the change').finally(() => record.stop());
    await vscode.window.tabGroups.close(h.allTabs().find((t) => t.group.viewColumn === group + 1));
    await v.press('Control+s');
    await check('the edit beside a second editor');
  }

  // ----- the day -----

  const WEIGHTS = { type: 5, retype: 2, format: 5, paragraph: 3, draw: 4, textBox: 2, move: 6, size: 2, turn: 3, arrange: 3, group: 4, copy: 3, connect: 4, remove: 2, order: 3, look: 3, alt: 1, link: 1, picture: 2, crop: 2, table: 7, chart: 2, notes: 3, comment: 5, slideNew: 2, slideCopy: 2, slideMove: 3, slideHide: 1, slideDelete: 2, background: 1, section: 4, slideSize: 2, replace: 2, undo: 5, redo: 4, go: 8, mode: 2, show: 1, save: 4, typeAndSave: 2 };
  const only = process.env.FS_IT_DAYS_ONLY?.split(',');
  const bag = Object.entries(WEIGHTS).filter(([name]) => !only || only.includes(name)).flatMap(([name, n]) => Array(n).fill(name));
  const auto = seed % 3 === 0 && !api.single;
  if (auto) await vscode.workspace.getConfiguration('files').update('autoSave', 'afterDelay', vscode.ConfigurationTarget.Global);
  const mark = h.logMark();
  await open('edit');
  await shown('the start');
  for (let n = 0, tries = 0; n < STEPS; tries++) {
    assert.ok(tries < STEPS * 20, 'too many actions that cannot be done');
    const freshBefore = clone(FRESH);
    const done = past.length;
    if ((await ACTIONS[pick(bag)]()) === false) continue;
    for (const s of past.slice(done)) s.freshBefore = freshBefore;
    n++;
  }
  await rest();
  if (auto) await until(() => !h.isDirty(uri), 'Auto Save', 30_000);
  else if (h.isDirty(uri)) await v.press('Control+s');
  await check('the day');
  await vscode.workspace.getConfiguration('files').update('autoSave', undefined, vscode.ConfigurationTarget.Global);

  if (!api.single) await secondEditor();

  // Close, open again: the same file; the Preview shows its first slide.
  const end = h.readBytes(uri);
  await h.closeAll();
  await open('preview');
  await shown('open again', true);
  assert.deepEqual(h.readBytes(uri), end, 'opening writes nothing');
  assert.equal(h.isDirty(uri), false);
  await h.closeAll();
  if (process.env.FS_IT_DAYS_KEEP) fs.copyFileSync(uri.fsPath, path.join(process.env.FS_IT_DAYS_KEEP, `day-${seed}.pptx`));

  // The same steps again without a break, then undo of everything and redo of everything.
  h.writeBytes(uri, bytes);
  deck = clone(start);
  Object.assign(FRESH, clone(freshStart));
  past = [];
  future = [];
  await open('edit');
  const some = Math.min(25, STEPS);
  for (let n = 0, tries = 0; n < some; tries++) {
    const name = pick(bag);
    if (['undo', 'redo', 'save', 'typeAndSave', 'show', 'mode'].includes(name)) continue;
    const freshBefore = clone(FRESH);
    const done = past.length;
    if ((await ACTIONS[name]()) === false) continue;
    for (const s of past.slice(done)) s.freshBefore = freshBefore;
    n++;
  }
  await rest();
  log.push('undo all');
  while (past.length) await back();
  await v.press('Control+s');
  await check('undo of everything');
  const [a, b] = await Promise.all([bytes, h.readBytes(uri)].map(async (x) => {
    const zip = await JSZip.loadAsync(x);
    return Promise.all(Object.keys(zip.files).sort().map(async (name) => [name, await zip.file(name)?.async('base64')]));
  }));
  assert.deepEqual(b.map(([name]) => name), a.map(([name]) => name), 'undo of everything: the same parts');
  for (const [i, [name, data]] of a.entries()) assert.ok(b[i][1] === data, `undo of everything: ${name} is as at the start`);
  log.push('redo all');
  while (future.length) await again();
  await v.press('Control+s');
  await check('redo of everything');
  h.assertNoLogProblems(h.logSince(mark), `seed ${seed}`);
  await h.closeAll();
  for (const file of [uri.fsPath, `${uri.fsPath}.bak`]) fs.rmSync(file, { force: true });
  console.log(`    seed ${seed}: ${log.length} actions${auto ? ', Auto Save' : ''}`);
}
