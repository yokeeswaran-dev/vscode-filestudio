// Editing a PDF as a user does it (0.2.5): real mouse and keys in the real page, the real engine behind it (H.pdfEditHost).
// After every action the saved file is opened again: what the page shows has to be in it.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const H = require('./harness');
const F = require('../unit/helpers/pdf-files');

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAoAAAAKCAIAAAACUFjqAAAAEklEQVR42mP8z4APMOGVHbHSAEEsAROxCnMTAAAAAElFTkSuQmCC', 'base64'); // 10 x 10, red

const EDIT = '.pdf-modes [data-label="Edit"]';
const ready = (view) => view.page.waitForSelector('.pdfViewer .page[data-loaded="true"]', { timeout: 20000 });
/** Waits until every change is answered and drawn. */
const drawn = (view) =>
  view.page.waitForFunction(() => window.__fsIdle() && !document.querySelector('.pe-ghost, .pe-pending, .pe-curtain, .pe-layer[aria-busy]') && [...document.querySelectorAll('.pdfViewer .page[data-loaded="true"]')].length > 0, { timeout: 20000, polling: 50 });
const edited = (name, opts, fn, bytes = () => F.rich(), state) => async (h) => {
  const host = H.pdfEditHost(name, async () => bytes(), state);
  await h.use(host, { width: 1200, height: 1300, ...opts }, async (view) => {
    await ready(view);
    if (!state?.editState) {
      await view.page.click(EDIT);
      await view.page.waitForSelector('.pe-page .pe-fields');
      await view.settle();
    }
    await fn(view, host);
  });
};
/** The same, after the host got `n` changes in all (a drag and the arrow keys send theirs a moment later). */
const sent = async (view, n) => {
  await view.page.waitForFunction((n) => window.__posted.filter((m) => m.type === 'edit').length >= n, { timeout: 10000, polling: 30 }, n);
  await drawn(view);
};
/** Client position of a PDF point of the first page (612 x 792, not turned). */
const spot = (view, x, y, index = 0) =>
  view.eval(([x, y, index]) => {
    const r = document.querySelectorAll('.pe-page')[index].getBoundingClientRect();
    return [r.left + (x / 612) * r.width, r.top + ((792 - y) / 792) * r.height];
  }, [x, y, index]);
const click = async (view, x, y, opts) => view.page.mouse.click(...(await spot(view, x, y)), opts);
const drag = async (view, from, to) => {
  const [a, b] = [await spot(view, ...from), await spot(view, ...to)];
  await view.page.mouse.move(...a);
  await view.page.mouse.down();
  await view.page.mouse.move((a[0] + b[0]) / 2, (a[1] + b[1]) / 2, { steps: 4 });
  await view.page.mouse.move(...b, { steps: 4 });
  await view.page.mouse.up();
};
const press = async (view, keys) => {
  const all = keys.split('+');
  const last = all.pop();
  for (const k of all) await view.page.keyboard.down(k);
  await view.page.keyboard.press(last);
  for (const k of all.reverse()) await view.page.keyboard.up(k);
};
const tool = (view, label) => view.page.click(`.pe-tools [aria-label="${label}"]`);
const field = (host, name, n = 0) => {
  const f = host.engine.model().contents.flatMap((c) => c.fields).find((x) => x.name === name);
  return { ...f, sel: `.pe-field[data-box="${f.boxes[n].id}"]` };
};
const annots = (host) => host.engine.model().contents.flatMap((c) => c.annots.map((a) => ({ ...a, page: c.id })));
const newOnes = (host) => annots(host).filter((a) => a.own);
/** Saves, opens the saved bytes in a new engine and compares: the same pages, comments and values. */
async function reopened(host) {
  const bytes = await host.bytes();
  const again = H.pdfEditHost('again.pdf', async () => bytes);
  const [m] = await again.receive({ type: 'startEdit' });
  assert.equal(m.error, undefined, JSON.stringify(m.error));
  const old = host.engine.model();
  assert.deepEqual(m.model.pages, old.pages);
  assert.deepEqual(m.model.bookmarks, old.bookmarks);
  const clean = (model) => model.contents.filter((c) => c.annots.length || c.fields.length).sort((a, b) => (a.id < b.id ? -1 : 1));
  assert.deepEqual(JSON.parse(JSON.stringify(clean(m.model))), JSON.parse(JSON.stringify(clean(old))));
  return bytes;
}
const values = (view) =>
  view.eval(() => [...document.querySelectorAll('.pe-field')].map((f) => { const i = f.querySelector('input, select, textarea'); return !i ? null : i.type === 'checkbox' || i.type === 'radio' ? i.checked : i.multiple ? [...i.selectedOptions].map((o) => o.value) : i.value; }));
/** Is there ink of this kind around a PDF point of the drawn page? @returns the average colour */
const pixel = (view, x, y, w = 2, hh = 2) =>
  view.eval(([x, y, w, hh]) => {
    const c = document.querySelector('.pdfViewer .page canvas');
    const k = c.width / 612;
    const d = c.getContext('2d').getImageData(Math.round((x - w / 2) * k), Math.round((792 - y - hh / 2) * k), Math.max(1, Math.round(w * k)), Math.max(1, Math.round(hh * k))).data;
    const sum = [0, 0, 0];
    for (let i = 0; i < d.length; i += 4) for (let n = 0; n < 3; n++) sum[n] += d[i + n];
    return sum.map((v) => Math.round(v / (d.length / 4)));
  }, [x, y, w, hh]);
/** Presses something that asks for a file, and gives it one. */
const giveFile = async (view, name, bytes, act) => giveFiles(view, [[name, bytes]], act);
const giveFiles = async (view, files, act, then) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'fs-pdf-'));
  try {
    for (const [name, bytes] of files) fs.writeFileSync(path.join(dir, name), bytes);
    const [chooser] = await Promise.all([view.page.waitForFileChooser(), act()]);
    await chooser.accept(files.map(([name]) => path.join(dir, name)));
    await view.settle();
    await then?.(); // (what still reads the files)
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
};
/** Replaces the text of an input. */
const fill = async (view, sel, text) => {
  await view.page.focus(sel);
  await view.eval((sel) => document.querySelector(sel).select(), sel);
  if (/^[\x20-\x7e]*$/.test(text)) await view.page.keyboard.type(text);
  else await view.page.keyboard.sendCharacter(text);
};
const undoAll = async (view, host, before) => {
  await view.page.focus('.pdf-container');
  for (let i = host.undoStack.length; i > 0; i--) {
    await press(view, 'Control+z');
    await view.page.waitForFunction(() => window.__fsIdle());
  }
  await drawn(view);
  assert.equal(host.undoStack.length, 0);
  assert.equal(Buffer.compare(await host.bytes(), before), 0, 'undo of everything gives the bytes of the file');
};

H.suite('pdf editing', ({ test }) => {
  test('the switch: Preview has no tools; Edit asks the host once; back in Preview nothing is left behind', async (h) => {
    const host = H.pdfEditHost('a.pdf', async () => F.rich());
    await h.use(host, {}, async (view) => {
      await ready(view);
      assert.equal(await view.eval(() => document.querySelectorAll('.pe-tools, .pe-layer').length), 0);
      await view.page.click(EDIT);
      await view.page.waitForSelector('.pe-tools');
      assert.equal((await view.posted('startEdit')).length, 1);
      await view.page.click('.pdf-modes [data-label="Preview"]');
      await view.page.waitForFunction(() => !document.querySelector('.pe-tools, .pe-layer, .pe-pages'));
      assert.equal((await view.posted('stopEdit')).length, 1);
      assert.equal((await view.posted('edit')).length, 0);
    });
  });

  test('a click on Edit before the PDF is loaded starts Edit when it is there; Preview takes it back', async (h) => {
    for (const back of [false, true]) {
      const host = H.pdfEditHost('a.pdf', async () => F.rich());
      await h.use(host, { ready: false, before: (page) => page.evaluateOnNewDocument((back) => {
        // The first moment the switch is on the page: the PDF is not loaded yet.
        new MutationObserver((_, o) => {
          const edit = document.querySelector('.pdf-modes [data-label="Edit"]');
          if (!edit || edit.parentElement.hidden) return;
          o.disconnect();
          edit.click();
          window.__early = edit.getAttribute('aria-checked');
          if (back) document.querySelector('.pdf-modes [data-label="Preview"]').click();
        }).observe(document, { subtree: true, childList: true, attributes: true });
      }, back) }, async (view) => {
        await ready(view);
        assert.equal(await view.eval(() => window.__early), 'true');
        if (!back) await view.page.waitForSelector('.pe-tools');
        await view.settle();
        assert.equal((await view.posted('startEdit')).length, back ? 0 : 1);
      });
    }
  });

  test('F8 the buttons of the pages panel stand in two rows, none is cut off', edited('pages.pdf', {}, async (view) => {
    await tool(view, 'Pages');
    const [tops, cut] = await view.eval(() => {
      const bar = document.querySelector('.pe-pages-bar').getBoundingClientRect();
      const all = [...document.querySelectorAll('.pe-pages-bar button')].map((b) => b.getBoundingClientRect());
      return [all.map((r) => r.top), all.filter((r) => r.left < bar.left || r.right > bar.right).length];
    });
    assert.equal(new Set(tops).size, 2, String(tops));
    assert.equal(cut, 0);
  }));

  test('a file that cannot be edited: the switch says why', edited('locked.pdf', {}, async (view) => {
    await view.page.click(EDIT);
    await view.page.waitForFunction(() => /signed/.test(document.querySelector('.pdf-say')?.textContent ?? ''));
    assert.equal((await view.posted('startEdit')).length, 0);
    assert.equal(await view.eval(() => document.querySelector('.pdf-modes [data-label="Edit"]').getAttribute('aria-disabled')), 'true');
  }, undefined, { editState: { editable: false, reason: 'This PDF is signed. A change would break the signature.', kinds: [] } }));

  // ----- F10 to F14 -----
  const near = (is, want, by = 3) => assert.ok(is.length === want.length && is.every((v, i) => Math.abs(v - want[i]) < by), `${is} is not near ${want}`);
  const choose = async (view, button, item) => {
    await tool(view, button);
    await view.page.waitForSelector('.pe-menu [role^="menuitem"]');
    await view.eval((item) => [...document.querySelectorAll('.pe-menu [role^="menuitem"]')].find((b) => b.textContent.includes(item)).click(), item);
  };
  const okay = (view) => view.page.click('.pe-dialog-buttons .fv-btn:first-child');

  test('F10 rectangle and ellipse: drag, colour, fill, width, size, move; reopen; undo', edited('shapes.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    await choose(view, 'Add shape', 'Rectangle');
    assert.equal(await view.eval(() => document.querySelector('.pdf-app').dataset.tool), 'rect');
    await drag(view, [300, 380], [420, 300]);
    await sent(view, 1);
    let [box] = newOnes(host);
    assert.equal(box.type, 'rect');
    near(box.rect, [300, 300, 420, 380]);
    assert.equal(await view.eval(() => document.querySelector('.pdf-app').dataset.tool), 'select');
    assert.equal(await view.eval(() => document.querySelector('.pe-annot[aria-pressed="true"]')?.getAttribute('aria-label')), 'Rectangle');
    assert.ok((await pixel(view, 360, 340, 20, 20)).every((v) => v > 250), 'empty inside');
    await view.page.click('.pe-options [data-opt="fill"]');
    await view.page.click('.pe-colors [aria-label="Blue"]');
    await sent(view, 2);
    let c = await pixel(view, 360, 340, 20, 20);
    assert.ok(c[2] > c[0] + 60, `blue inside: ${c}`);
    await view.page.click('.pe-options [data-opt="color"]');
    await view.page.click('.pe-colors [aria-label="Black"]');
    await sent(view, 3);
    await view.page.select('.pe-options select[data-opt="width"]', '6');
    await sent(view, 4);
    c = await pixel(view, 360, box.rect[1] + 3, 20, 1);
    assert.ok(c.every((v) => v < 60), `black line: ${c}`);
    // The size with the handle, the place with the mouse.
    const handle = await view.eval(() => { const r = document.querySelector('.pe-handle-se').getBoundingClientRect(); return [r.left + 4, r.top + 4]; });
    const [px, py] = await spot(view, 500, 300);
    await view.page.mouse.move(...handle);
    await view.page.mouse.down();
    await view.page.mouse.move(px, py, { steps: 5 });
    await view.page.mouse.up();
    await sent(view, 5);
    [box] = newOnes(host);
    near(box.rect, [300, 300, 500, 380], 8);
    await drag(view, [360, 340], [340, 300]);
    await sent(view, 6);
    near(newOnes(host)[0].rect, [box.rect[0] - 20, box.rect[1] - 40, box.rect[2] - 20, box.rect[3] - 40]);
    // "No fill" makes it hollow again: what is inside can be clicked.
    await view.page.click('.pe-options [data-opt="fill"]');
    await view.page.click('.pe-colors [aria-label="No fill"]');
    await sent(view, 7);
    assert.equal(newOnes(host)[0].fill, undefined);
    await click(view, 380, 300);
    await view.page.waitForFunction(() => document.querySelectorAll('.pe-annot[aria-pressed="true"]').length === 0, { timeout: 5000 });
    // An ellipse with Shift is a circle.
    await press(view, 'e');
    await view.page.keyboard.down('Shift');
    await drag(view, [300, 200], [400, 150]);
    await view.page.keyboard.up('Shift');
    await sent(view, 8);
    const oval = newOnes(host).find((a) => a.type === 'ellipse');
    assert.ok(Math.abs(oval.rect[2] - oval.rect[0] - (oval.rect[3] - oval.rect[1])) < 0.5, String(oval.rect));
    assert.deepEqual(host.refused, []);
    await reopened(host);
    await undoAll(view, host, before);
  }));

  test('F10 line and arrow: without a mouse, the ends, a comment; a click picks only the line', edited('lines.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    await view.page.focus('.pdf-container');
    await press(view, 'a');
    await press(view, 'Enter');
    await sent(view, 1);
    const [arrow] = newOnes(host);
    assert.equal(arrow.type, 'arrow');
    near([arrow.points[2] - arrow.points[0], arrow.points[3] - arrow.points[1]], [120, 0]);
    for (let i = 0; i < 2; i++) await press(view, 'Control+Shift+ArrowDown');
    await sent(view, 2);
    near(newOnes(host)[0].points, [arrow.points[0], arrow.points[1], arrow.points[2], arrow.points[3] - 20], 0.5);
    await press(view, 'Enter');
    await view.page.waitForSelector('.pe-note textarea');
    await view.page.keyboard.type('Look here');
    await press(view, 'Control+Enter');
    await sent(view, 3);
    assert.equal(newOnes(host)[0].text, 'Look here');
    await press(view, 'Delete');
    await sent(view, 4);
    await choose(view, 'Add shape', 'Line');
    await drag(view, [300, 100], [500, 200]);
    await sent(view, 5);
    near(newOnes(host)[0].points, [300, 100, 500, 200]);
    const c = await pixel(view, 400, 150, 3, 3);
    assert.ok(c[0] > c[2] + 60, `red line: ${c}`);
    const end = await view.eval(() => { const r = document.querySelector('.pe-handle[data-side="end"]').getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; });
    near(end, await spot(view, 500, 200), 4);
    await view.page.mouse.move(...end);
    await view.page.mouse.down();
    await view.page.mouse.move(...(await spot(view, 520, 120)), { steps: 5 });
    await view.page.mouse.up();
    await sent(view, 6);
    near(newOnes(host)[0].points, [300, 100, 520, 120]);
    await click(view, 330, 118); // in the box of the line, not on it
    await view.page.waitForFunction(() => document.querySelectorAll('.pe-annot[aria-pressed="true"]').length === 0, { timeout: 5000 });
    await click(view, 410, 110);
    await view.page.waitForFunction(() => document.querySelectorAll('.pe-annot[aria-pressed="true"]').length === 1, { timeout: 5000 });
    await drag(view, [410, 110], [410, 160]);
    await sent(view, 7);
    near(newOnes(host)[0].points, [300, 150, 520, 170]);
    assert.deepEqual(host.refused, []);
    await reopened(host);
    await undoAll(view, host, before);
  }));

  test('F10 a line from edge to edge goes only where the arrow key points', edited('edge.pdf', {}, async (view, host) => {
    await choose(view, 'Add shape', 'Line');
    await drag(view, [0, 300], [612, 300]);
    await sent(view, 1);
    const [line] = newOnes(host);
    await press(view, 'Shift+ArrowDown');
    await sent(view, 2);
    near(newOnes(host)[0].points, line.points.map((v, i) => (i % 2 ? v - 10 : v)), 0.01);
  }));

  test('F11 stamps: ready, own text with the date, other letters; colour and text changed later', edited('stamps.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    await choose(view, 'Add stamp', 'Approved');
    await sent(view, 1);
    let [stamp] = newOnes(host);
    assert.deepEqual([stamp.type, stamp.text], ['stamp', 'Approved']);
    await view.page.click('.pe-options [data-opt="color"]');
    await view.page.click('.pe-colors [aria-label="Blue"]');
    await sent(view, 2);
    assert.ok(newOnes(host)[0].color[2] > 0.6);
    await press(view, 'Delete');
    await sent(view, 3);
    await view.page.focus('.pdf-container');
    await press(view, 'm');
    await view.page.waitForSelector('.pe-menu [role="menuitem"]');
    await press(view, 'End');
    await press(view, 'Enter');
    await view.page.waitForSelector('.pe-dialog');
    assert.match(await view.eval(() => document.querySelector('.pe-dialog').textContent), /not a signature and does not protect/);
    assert.equal(await view.eval(() => document.querySelector('.pe-dialog-buttons .fv-btn').disabled), true);
    await fill(view, '.pe-dialog .fv-field', 'சரி');
    await view.page.click('.pe-check input');
    await okay(view);
    await sent(view, 4);
    [stamp] = newOnes(host);
    assert.match(stamp.text, /^சரி\n.*\d{4}/);
    const [x, y] = [(stamp.rect[0] + stamp.rect[2]) / 2, (stamp.rect[1] + stamp.rect[3]) / 2];
    const c = await pixel(view, x, y, stamp.rect[2] - stamp.rect[0] - 10, stamp.rect[3] - stamp.rect[1] - 10);
    assert.ok(c[0] > c[1] + 5, `the letters are drawn: ${c}`);
    await view.page.focus('.pdf-container');
    await press(view, 'Enter');
    await view.page.waitForSelector('.pe-note textarea');
    await press(view, 'Control+a');
    await view.page.keyboard.type('Checked');
    await press(view, 'Control+Enter');
    await sent(view, 5);
    assert.equal(newOnes(host)[0].text, 'Checked');
    assert.deepEqual(host.refused, []);
    await reopened(host);
    await undoAll(view, host, before);
  }));

  test('F12 a blank page and a copy of a page; Ctrl+D', edited('blank.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    const ids = () => host.engine.model().pages.map((p) => p.id);
    const start = ids();
    await openPages(view);
    await pageTool(view, 'Add a blank page');
    await drawn(view);
    assert.equal(ids().length, 6);
    assert.equal(ids()[0], start[0]);
    assert.equal(ids()[2], start[1]);
    assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.pe-thumb-item[aria-selected="true"]')].map((t) => t.getAttribute('aria-label'))), ['Page 2']);
    await thumb(view, 1);
    await press(view, 'Control+d');
    await drawn(view);
    await sent(view, 2);
    assert.equal(ids().length, 7);

    assert.equal(ids()[0], start[0]);
    assert.deepEqual(host.refused, []);
    await view.page.waitForFunction(() => document.querySelectorAll('.pdfViewer .page').length === 7);
    await reopened(host);
    await undoAll(view, host, before);
  }));

  test('F13 page numbers and a watermark: on all or some pages, replaced, taken away; the text of the page is new', edited('numbers.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    const pages = () => host.engine.model().pages;
    const text = () => view.eval(() => document.querySelector('.pdfViewer .page .textLayer').textContent);
    await openPages(view);
    await pageTool(view, 'Page numbers');
    await view.page.waitForSelector('.pe-dialog');
    assert.match(await view.eval(() => document.querySelector('.pe-dialog').textContent), /do not change by themselves/);
    await okay(view);
    await sent(view, 1);
    assert.deepEqual(pages().map((p) => p.numbers), ['Page 1 of 5', 'Page 2 of 5', 'Page 3 of 5', 'Page 4 of 5', 'Page 5 of 5']);
    await view.page.waitForFunction(() => /Page 1 of 5/.test(document.querySelector('.pdfViewer .page .textLayer').textContent));
    await pageTool(view, 'Watermark');
    await view.page.waitForSelector('.pe-dialog');
    assert.match(await view.eval(() => document.querySelector('.pe-dialog').textContent), /hides nothing and does not protect/);
    await fill(view, '.pe-dialog [aria-label="Pages"]', '9');
    assert.equal(await view.eval(() => document.querySelector('.pe-dialog-buttons .fv-btn').disabled), true);
    await fill(view, '.pe-dialog [aria-label="Pages"]', '1-2, 2');
    await fill(view, '.pe-dialog [aria-label="Text"]', 'வரைவு');
    await okay(view);
    await sent(view, 2);
    assert.deepEqual(pages().map((p) => p.watermark), ['வரைவு', 'வரைவு', undefined, undefined, undefined]);
    await pageTool(view, 'Watermark');
    await view.page.waitForSelector('.pe-dialog');
    await fill(view, '.pe-dialog [aria-label="Text"]', 'COPY');
    await okay(view);
    await sent(view, 3);
    assert.equal(pages()[4].watermark, 'COPY');
    await view.page.waitForFunction(() => /COPY/.test(document.querySelector('.pdfViewer .page .textLayer').textContent));
    await reopened(host);
    await pageTool(view, 'Page numbers');
    await view.page.waitForSelector('.pe-dialog');
    await view.page.click('.pe-dialog-buttons .fv-btn-secondary');
    await sent(view, 4);
    assert.ok(pages().every((p) => p.numbers === undefined && p.watermark === 'COPY'));
    await view.page.waitForFunction(() => !/of 5/.test(document.querySelector('.pdfViewer .page .textLayer').textContent));
    assert.match(await text(), /needle/);
    assert.deepEqual(host.refused, []);
    await reopened(host);
    await undoAll(view, host, before);
  }));

  test('F13 the text of the page follows: numbers moved to the top, numbers that come while the page is drawn, a file that is read again', edited('numbers2.pdf', {}, async (view, host) => {
    const op = (place) => ({ kind: 'addNumbers', pages: host.engine.model().pages.map((p) => p.id), format: 'Page 1 of 9', start: 1, place, size: 10, color: [0, 0, 0] });
    /** Waits until the number stands there in the text of page 1: 0 = top, 1 = bottom, null = it is not there. */
    const stands = (want) => view.page.waitForFunction((want) => {
      const page = document.querySelector('.pdfViewer .page');
      const span = [...page.querySelectorAll('.textLayer span:not(.markedContent)')].find((el) => el.textContent === 'Page 1 of 5');
      if (!page.querySelector('.textLayer span')?.getBoundingClientRect().height) return false; // not laid out yet
      return (span ? Math.round((span.getBoundingClientRect().top - page.getBoundingClientRect().top) / page.clientHeight) : null) === want;
    }, { timeout: 5000, polling: 50 }, want);
    const change = (step) => ({ type: 'engineChange', version: host.version, change: structuredClone(step), origin: 'edit' });
    const apply = (o) => {
      const step = host.engine.apply(host.engine.parse(o));
      host.minBase = ++host.version;
      return change(step.change);
    };
    // The numbers come after the answer for the drawing before them.
    const receive = host.receive;
    host.receive = async (msg) => {
      const out = await receive(msg);
      if (msg.type !== 'engineRead') return out;
      host.receive = receive;
      return [...out, apply(op('bottom-center'))];
    };
    await tool(view, 'Draw');
    await drag(view, [300, 380], [420, 375]);
    await sent(view, 1);
    await stands(1);
    await view.push(apply(op('top-center')));
    await drawn(view);
    await stands(0);
    // Revert File: the same file, without the edits.
    host.engine = null;
    for (const m of await host.receive({ type: 'startEdit' })) await view.push({ ...m, version: (host.minBase = ++host.version) });
    await drawn(view);
    await stands(null);
    assert.match(await view.eval(() => document.querySelector('.pdfViewer .page .textLayer').textContent), /needle/);
  }));

  test('F14 a link on selected text or in a box; to the web or a page; wrong addresses are not taken', edited('links.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    await selectLine(view, 0);
    await tool(view, 'Add link');
    await view.page.waitForSelector('.pe-dialog');
    for (const bad of ['javascript:alert(1)', 'file:///c:/x', 'hello', '']) {
      await fill(view, '.pe-dialog [aria-label="Address"]', bad || ' ');
      await okay(view);
      assert.match(await view.eval(() => document.querySelector('.pe-dialog-error').textContent), /Type a web or e-mail address/, bad);
    }
    assert.equal(host.ops.length, 0);
    await fill(view, '.pe-dialog [aria-label="Address"]', 'example.org/a');
    await press(view, 'Enter');
    await sent(view, 1);
    let [link] = newOnes(host);
    assert.deepEqual([link.type, link.href], ['link', 'https://example.org/a']);
    assert.ok(Math.abs(link.rect[0] - 72) < 3, String(link.rect));
    await click(view, 100, 725);
    assert.match(await view.eval(() => document.querySelector('.pe-options').textContent), /example\.org/);
    await press(view, 'Enter');
    await view.page.waitForSelector('.pe-dialog');
    await view.page.select('.pe-dialog select', 'page');
    await fill(view, '.pe-dialog input[type="number"]', '3');
    await okay(view);
    await sent(view, 2);
    [link] = newOnes(host);
    assert.deepEqual([link.href, link.to], [undefined, host.engine.model().pages[2].id]);
    assert.equal(await view.eval((id) => document.querySelector(`.pe-annot[data-id="${id}"]`).getAttribute('aria-label'), link.id), 'Link: Page 3');
    // A box; Escape in the window leaves nothing on the page.
    await press(view, 'Escape');
    await tool(view, 'Add link');
    await drag(view, [300, 380], [400, 350]);
    await view.page.waitForSelector('.pe-dialog');
    await press(view, 'Escape');
    assert.equal(await view.eval(() => document.querySelectorAll('.pe-dialog, .pe-ghost').length), 0);
    await tool(view, 'Add link');
    await drag(view, [300, 380], [400, 350]);
    await view.page.waitForSelector('.pe-dialog');
    await fill(view, '.pe-dialog [aria-label="Address"]', 'asha@example.com');
    await okay(view);
    await sent(view, 3);
    near(newOnes(host)[1].rect, [300, 350, 400, 380]);
    assert.equal(newOnes(host)[1].href, 'mailto:asha@example.com');
    assert.deepEqual(host.refused, []);
    await reopened(host);
    await view.page.click('.pdf-modes [data-label="Preview"]');
    await view.page.waitForSelector('.annotationLayer .linkAnnotation a[href^="mailto:asha"], .annotationLayer .linkAnnotation a[title^="mailto:asha"]', { timeout: 15000 });
    await view.page.click(EDIT);
    await view.page.waitForSelector('.pe-page .pe-fields');
    await view.settle();
    await undoAll(view, host, before);
  }));

  test('F10 to F14 fit in a narrow window; every new button has a name and a tooltip', edited('narrow.pdf', { width: 360, height: 700 }, async (view, host) => {
    for (const [name, item] of [['Add shape', 'Arrow'], ['Add stamp', 'Other text']]) {
      await choose(view, name, item);
    }
    await view.page.waitForSelector('.pe-dialog');
    const wide = () => view.eval(() => [...document.querySelectorAll('.pe-dialog, .pe-dialog *')].filter((el) => { const r = el.getBoundingClientRect(); return r.width && (r.left < 0 || r.right > innerWidth); }).length);
    assert.equal(await wide(), 0, 'stamp');
    await press(view, 'Escape');
    await tool(view, 'Pages');
    for (const name of ['Page numbers', 'Watermark']) {
      await pageTool(view, name);
      await view.page.waitForSelector('.pe-dialog');
      assert.equal(await wide(), 0, name);
      await press(view, 'Escape');
    }
    assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.pe-tools button, .pe-pages-bar button')].filter((b) => !b.getAttribute('aria-label') || !b.title).length), 0);
    assert.equal(host.ops.length, 0);
  }));

  // ----- F1 -----
  test('F1 letters typed while the other pages still load and the zoom changes: none is lost, the tab is unsaved with the first one', async (h) => {
    const host = H.pdfEditHost('late.pdf', async () => F.rich());
    const before = (page) => page.evaluateOnNewDocument(() => {
      const held = [];
      const post = Worker.prototype.postMessage;
      window.__letGo = () => { window.__open = true; for (const send of held.splice(0)) send(); };
      Worker.prototype.postMessage = function (msg, ...more) {
        if (!window.__open && msg?.action === 'GetPage' && msg.data.pageIndex > 0) held.push(() => post.call(this, msg, ...more));
        else post.call(this, msg, ...more);
      };
    });
    await h.use(host, { width: 700, height: 1000, before }, async (view) => {
      await ready(view);
      await view.page.click(EDIT);
      const sel = '.pe-field [aria-label="address"]';
      await view.page.waitForSelector(sel);
      const width = () => view.eval((s) => document.querySelector(s).getBoundingClientRect().width, sel);
      await view.settle();
      const wide = await width();
      await view.page.click(sel);
      await view.page.keyboard.press('A');
      await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'draftTyped'));
      await view.eval(() => window.__letGo());
      await view.page.waitForFunction((s, w) => document.querySelector(s).getBoundingClientRect().width < w - 20, { timeout: 10000 }, sel, wide); // (pages 4 and 5 are wider)
      await view.page.keyboard.type('sha Rao');
      assert.deepEqual(await view.eval((s) => [document.activeElement === document.querySelector(s), document.activeElement.value], sel), [true, 'Asha Rao']);
      await view.push({ type: 'flushRequest', id: 7 });
      await sent(view, 1);
      assert.equal(field(host, 'address').value, 'Asha Rao');
      assert.equal(host.drafts, 1);
    });
  });

  test('F1 a value is refused while the user types in the next field: that text stays; a file that is read again replaces it', async (h) => {
    const host = H.pdfEditHost('slow.pdf', async () => F.rich());
    const receive = host.receive;
    let answer;
    const late = new Promise((resolve) => (answer = resolve));
    host.receive = async (msg) => {
      if (msg.type !== 'edit' || host.refused.length) return receive(msg);
      await late;
      return receive({ ...msg, intent: { ...msg.intent, op: { ...msg.intent.op, value: 7 } } });
    };
    await h.use(host, { width: 1200, height: 1300 }, async (view) => {
      await ready(view);
      await view.page.click(EDIT);
      const sel = '.pe-field [aria-label="address"]';
      await view.page.waitForSelector(sel);
      await fill(view, '.pe-field [aria-label="name"]', 'Wrong');
      await view.page.focus(sel);
      await view.page.keyboard.type('12 Long');
      answer();
      await view.page.waitForFunction(() => /could not read/.test(document.querySelector('.pdf-say')?.textContent ?? ''));
      await view.settle();
      await view.page.keyboard.type(' Street');
      assert.equal(await view.eval((s) => document.querySelector(s).value, sel), '12 Long Street');
      await view.push({ type: 'flushRequest', id: 7 });
      await sent(view, 2);
      assert.equal(field(host, 'address').value, '12 Long Street');
      assert.equal(field(host, 'name').value, 'old name');
      await view.page.keyboard.type(' 9');
      await view.push((await receive({ type: 'startEdit' }))[0]);
      await view.settle();
      assert.equal(await view.eval((s) => document.querySelector(s).value, sel), '12 Long Street');
    });
  });

  test('F1 every kind of field: type, tick, choose; the tab is unsaved with the first letter; save, reopen, undo', edited('form.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    const { page } = view;
    await page.click(`${field(host, 'name').sel} input`);
    await press(view, 'Control+a');
    await page.keyboard.type('N');
    assert.equal(host.drafts, 1, 'the host knows after one letter');
    assert.equal(host.ops.length, 0);
    await page.keyboard.type('eela (Rao) é');
    await page.keyboard.press('Tab');
    await page.keyboard.type('Line 1\nLine 2');
    await page.click(`${field(host, 'agree').sel} input`);
    await page.click(`${field(host, 'choice', 1).sel} input`);
    await page.select(`${field(host, 'country').sel} select`, 'fr');
    await page.focus(`${field(host, 'langs').sel} select`);
    await page.select(`${field(host, 'langs').sel} select`, 'English', 'Hindi');
    await page.focus('.pdf-container');
    await drawn(view);
    assert.deepEqual(host.refused, []);
    assert.deepEqual(['name', 'address', 'agree', 'choice', 'country'].map((n) => field(host, n).value), ['Neela (Rao) é', 'Line 1\nLine 2', 'Yes', 'b', 'fr']);
    assert.deepEqual(field(host, 'langs').values, ['English', 'Hindi']);
    assert.equal(host.ops.length, 6, JSON.stringify(host.ops));
    assert.ok((await pixel(view, 79, 497, 10, 10))[0] < 235, 'the tick is drawn');
    const now = await values(view);
    await reopened(host);
    await undoAll(view, host, before);
    assert.notDeepEqual(await values(view), now);
    for (let i = 0; i < 6; i++) await press(view, 'Control+y');
    await drawn(view);
    assert.deepEqual(await values(view), now);
  }));

  test('F1 Escape in a field takes the typed text back; a locked field has no input and says why', edited('form.pdf', {}, async (view, host) => {
    const { sel } = field(host, 'name');
    await view.page.click(`${sel} input`);
    await view.page.keyboard.type('xyz');
    await view.page.keyboard.press('Escape');
    assert.equal(await view.eval((sel) => document.querySelector(`${sel} input`).value, sel), 'old name');
    await view.settle();
    assert.equal(host.ops.length, 0);
    const locked = await view.eval((sel) => ({ input: !!document.querySelector(`${sel} input`), text: document.querySelector(sel).textContent }), field(host, 'locked').sel);
    assert.equal(locked.input, false);
    assert.match(locked.text, /read only/);
  }));

  test('F1 letters the PDF fonts do not have (Tamil) are kept as text and shown as a picture', edited('form.pdf', {}, async (view, host) => {
    await fill(view, `${field(host, 'name').sel} input`, 'வணக்கம் 你好');
    await view.page.focus('.pdf-container');
    await drawn(view);
    assert.deepEqual(host.refused, []);
    assert.equal(field(host, 'name').value, 'வணக்கம் 你好');
    await reopened(host);
  }));

  test('F1 what is typed is saved with Ctrl+S and in a hidden tab, without leaving the field', edited('form.pdf', {}, async (view, host) => {
    await fill(view, `${field(host, 'name').sel} input`, 'typed');
    await view.push({ type: 'flushRequest', id: 7 });
    await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'flushed'));
    const order = (await view.posted()).filter((m) => m.type === 'edit' || m.type === 'flushed').map((m) => m.type);
    assert.deepEqual(order, ['edit', 'flushed']);
    await drawn(view);
    assert.equal(field(host, 'name').value, 'typed');
  }));

  test('F1 a dropdown whose value has no picture in the file shows it', edited('form.pdf', {}, async (view, host) => {
    const { sel, boxes } = field(host, 'country');
    assert.equal(boxes[0].blank, true);
    const look = (sel) => { const f = document.querySelector(sel); const s = f.querySelector('select'); return [f.classList.contains('pe-blank'), s.selectedOptions[0].textContent, getComputedStyle(s).color]; };
    assert.deepEqual(await view.eval(look, sel), [true, 'India', 'rgb(31, 31, 31)']);
    await view.page.select(`${sel} select`, 'jp');
    await sent(view, 1);
    assert.equal((await view.eval(look, sel))[0], false, 'the page shows it now');
  }));

  test('F1 a refused value: the page shows the old one again; a radio button that has to stay chosen sends nothing', edited('form.pdf', {}, async (view, host) => {
    await view.page.click(`${field(host, 'choice').sel} input`);
    await view.settle();
    assert.equal((await view.posted('edit')).length, 0);
    const apply = host.engine.apply;
    host.engine.apply = () => { throw Object.assign(new Error('No.'), { code: 'blocked' }); };
    await view.page.click(`${field(host, 'agree').sel} input`);
    await sent(view, 1);
    host.engine.apply = apply;
    assert.equal(await view.eval((sel) => document.querySelector(`${sel} input`).checked, field(host, 'agree').sel), false);
  }));

  // ----- F2 -----
  const selectLine = async (view, n) => {
    const box = await view.eval((n) => { const r = document.querySelectorAll('.pdfViewer .page .textLayer span[dir]')[n].getBoundingClientRect(); return [r.left, r.top, r.right, r.bottom]; }, n);
    await view.page.mouse.move(box[0] + 1, (box[1] + box[3]) / 2);
    await view.page.mouse.down();
    await view.page.mouse.move(box[2] - 1, (box[1] + box[3]) / 2, { steps: 5 });
    await view.page.mouse.up();
  };
  test('F2 select text, press the button: marked at once; or choose the tool and drag; click selects the mark, colour and Del work', edited('marks.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    await selectLine(view, 0);
    await tool(view, 'Highlight text');
    await drawn(view);
    assert.equal(host.ops.length, 1);
    const [mark] = newOnes(host);
    assert.equal(mark.type, 'highlight');
    assert.ok(Math.abs(mark.rect[0] - 72) < 3 && mark.rect[1] < 720 && mark.rect[3] > 730, JSON.stringify(mark.rect));
    const c = await pixel(view, (mark.rect[0] + mark.rect[2]) / 2, mark.rect[3] - 1, 20, 1);
    assert.ok(c[2] < 150 && c[0] > 200, `yellow: ${c}`);
    await press(view, 'Escape');
    await tool(view, 'Underline text');
    await selectLine(view, 1);
    await sent(view, 2);
    assert.equal(newOnes(host).length, 2);
    assert.equal(await view.eval(() => document.querySelector('.pdf-app').dataset.tool), 'underline', 'the tool stays for the next text');
    await press(view, 'Escape');
    assert.equal(await view.eval(() => document.querySelector('.pdf-app').dataset.tool), 'select');
    await click(view, 100, 725);
    await view.page.waitForSelector('.pe-options [data-opt="color"]');
    await view.page.click('.pe-options [data-opt="color"]');
    await view.page.click('.pe-colors [aria-label="Pink"]');
    await drawn(view);
    assert.ok(newOnes(host).find((a) => a.type === 'highlight').color[1] < 0.8);
    await reopened(host);
    await press(view, 'Delete');
    await drawn(view);
    assert.deepEqual(newOnes(host).map((a) => a.type), ['underline']);
    await undoAll(view, host, before);
  }));

  test('F2 without a mouse: find the text, then H marks the match', edited('marks.pdf', {}, async (view, host) => {
    await view.page.focus('.pdf-container');
    await press(view, 'Control+f');
    await view.page.keyboard.type('needle');
    await view.page.waitForSelector('.textLayer .highlight.selected');
    await view.page.focus('.pdf-container');
    await press(view, 'h');
    await drawn(view);
    const [mark] = newOnes(host);
    assert.equal(mark?.type, 'highlight');
    assert.ok(mark.rect[2] - mark.rect[0] < 80 && mark.rect[0] > 110, 'only the word');
  }));

  test('F23 mark all matches of Find: on every page, turned and cropped ones too, as the mark by hand; once only; one undo', edited('find.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    const press23 = () => view.page.click('.pdf-findbar [aria-label="Mark all matches"]');
    const said = (part) => view.page.waitForFunction((t) => document.querySelector('.pdf-say').textContent.includes(t), {}, part);
    const marks = () => host.engine.model().contents.map((c) => c.annots.filter((a) => a.own && a.type === 'highlight'));
    await view.page.focus('.pdf-container');
    await press(view, 'Control+f');
    await press23();
    await said('Type the text');
    await view.page.type('.pdf-find-input', 'needle');
    await press23(); // (the search is still running)
    await sent(view, 1);
    await said('Marked 5 matches');
    assert.equal(host.ops.length, 1);
    const all = marks();
    assert.deepEqual(all.map((list) => list.length), [1, 1, 1, 1, 1]);
    // The same place as the mark by hand: pdf.js selects the match on the first page, H marks it.
    const quads = all[0][0].quads;
    await view.eval(() => document.querySelector('.pdfViewer .page[data-page-number="1"] .textLayer .highlight').classList.add('selected'));
    await view.page.focus('.pdf-container');
    await press(view, 'h');
    await sent(view, 2);
    near(marks()[0][1].quads, quads, 1.5);
    await press(view, 'Control+z');
    await drawn(view);
    // Where the word stands in the file: after "Page 1 ", 18 points high. Page 3 is cropped, 4 and 5 are turned.
    for (const [i, [mark]] of all.entries()) near(mark.rect, [134, i === 2 ? 196 : 716, 188, i === 2 ? 215 : 735], 4);
    await press23();
    await said('marked already');
    assert.equal(marks().flat().length, 5);
    await view.eval(() => document.querySelector('.pdf-find-input').select());
    await view.page.keyboard.type('Zebra');
    await press23();
    await said('nothing to mark');
    await reopened(host);
    await undoAll(view, host, before);
    await view.page.click('.pdf-modes [data-label="Preview"]');
    await view.page.waitForFunction(() => !document.querySelector('.pdf-findbar [aria-label="Mark all matches"]'));
  }, () => Buffer.from(F.rich().toString('latin1').replace('/MediaBox [0 0 400 300]', '/CropBox [9 90 400 300]'), 'latin1')));

  test('F23 mark all matches on a page with large units: the marks stand on the words', edited('findunit.pdf', {}, async (view, host) => {
    await view.page.focus('.pdf-container');
    await press(view, 'Control+f');
    await view.page.type('.pdf-find-input', 'needle');
    await view.page.click('.pdf-findbar [aria-label="Mark all matches"]');
    await sent(view, 1);
    const marks = host.engine.model().contents.flatMap((c) => c.annots.filter((a) => a.own));
    assert.equal(marks.length, 5);
    near(marks[2].rect, [134, 196, 188, 215], 4);
  }, () => Buffer.from(F.rich().toString('latin1').replace('/MediaBox [0 0 400 300]', '/UserUnit 2'.padEnd(23)), 'latin1')));

  test('F24 flatten: every kind of comment and the form look exactly the same afterwards, on turned and cropped pages too; one undo', edited('flat.pdf', {}, async (view, host) => {
    const { page } = view;
    const before = await host.bytes();
    const menu = async (part) => {
      await pageTool(view, 'More');
      await view.eval((t) => [...document.querySelectorAll('.pe-menu [role="menuitem"]')].find((b) => b.textContent.includes(t)).click(), part);
    };
    const pictures = async () => {
      const out = [];
      for (const n of [1, 3, 4]) {
        await thumb(view, n);
        const have = host.saved.length;
        await menu(`page ${n} as a picture`);
        for (let i = 0; host.saved.length === have && i < 1500; i++) await new Promise((resolve) => setTimeout(resolve, 20));
        out.push(Buffer.from(host.saved.at(-1).data).toString('base64'));
      }
      return out;
    };
    await openPages(view);
    const old = await pictures();
    await menu('Flatten');
    await page.waitForSelector('.pe-dialog');
    assert.match(await text(view, '.pe-dialog'), /Comments made with FileStudio \(\d\d\).*Form fields \(7\).*hides nothing/s);
    await okay(view);
    await sent(view, 1);
    assert.deepEqual(host.refused, []);
    assert.deepEqual(host.engine.model().contents.flatMap((c) => [...c.fields, ...c.annots.filter((a) => a.own)]), []);
    assert.equal(await view.eval(() => document.querySelectorAll('.pe-field').length), 0);
    const now = await pictures();
    // pdf.js smooths the letters of a comment with colours at their edges and those of a page without: that must not count, so
    // the mean brightness of 3 x 3 dots is compared. Equal pictures give 9, letters that stand one dot (0.36 pt) away 85.
    const differ = await view.eval(async (pairs) => {
      const pixels = async (data) => {
        const bitmap = await createImageBitmap(new Blob([Uint8Array.fromBase64(data)], { type: 'image/png' }));
        const ctx = new OffscreenCanvas(bitmap.width, bitmap.height).getContext('2d');
        ctx.drawImage(bitmap, 0, 0);
        const { data: d, width: w, height: hh } = ctx.getImageData(0, 0, bitmap.width, bitmap.height);
        const grey = Float32Array.from({ length: w * hh }, (_, i) => (d[i * 4] + d[i * 4 + 1] + d[i * 4 + 2]) / 3);
        return grey.map((v, i) => (i < w || i >= w * (hh - 1) ? v : (grey[i - w - 1] + grey[i - w] + grey[i - w + 1] + grey[i - 1] + v + grey[i + 1] + grey[i + w - 1] + grey[i + w] + grey[i + w + 1]) / 9));
      };
      const out = [];
      for (const [a, b] of pairs) {
        const [x, y] = [await pixels(a), await pixels(b)];
        let [most, ink] = [0, 0];
        for (let i = 0; i < x.length; i++) {
          most = Math.max(most, Math.abs(x[i] - y[i]));
          if (x[i] < 200) ink++;
        }
        out.push([x.length === y.length, Math.round(most), ink > 20000]);
      }
      return out;
    }, old.map((data, i) => [data, now[i]]));
    for (const [same, most, ink] of differ) assert.ok(same && most <= 25 && ink, JSON.stringify(differ));
    await reopened(host);
    await undoAll(view, host, before);
  }, async () => {
    const base = Buffer.from(F.rich().toString('latin1').replace('/MediaBox [0 0 400 300]', '/CropBox [9 90 400 300]').replace('/V (read only)', '              '), 'latin1');
    const host = H.pdfEditHost('a.pdf', async () => base);
    await host.receive({ type: 'startEdit' });
    const { pages, contents: [{ fields }] } = host.engine.model();
    const run = (op) => host.engine.apply(host.engine.parse(op));
    const color = [0.9, 0.1, 0.2];
    for (const name of ['name', 'address', 'country', 'langs', 'agree']) {
      const f = fields.find((x) => x.name === name);
      run({ kind: 'setField', id: name === 'agree' ? f.boxes[0].id : f.id, value: { country: 'fr', langs: ['Hindi'], agree: true }[name] ?? 'Hello (one)\u0020two' });
    }
    for (const { id, rotate } of [pages[0], pages[2], pages[3]]) {
      const own = { page: id, color, date: 1e12 };
      run({ kind: 'addMarkup', ...own, style: 'highlight', quads: [72, 216, 180, 216, 72, 196, 180, 196], opacity: 0.6 });
      run({ kind: 'addMarkup', ...own, style: 'highlight', quads: [120, 210, 220, 210, 120, 190, 220, 190], color: [1, 1, 0] });
      run({ kind: 'addMarkup', ...own, style: 'underline', quads: [72, 186, 180, 186, 72, 166, 180, 166] });
      run({ kind: 'addInk', ...own, paths: [[230, 100, 260, 150, 300, 110, 330, 170]], width: 6, opacity: 0.5 });
      run({ kind: 'addShape', ...own, shape: 'ellipse', points: [250, 200, 380, 280], width: 3, opacity: 0.4, fill: [0, 0.5, 1] });
      run({ kind: 'addShape', ...own, shape: 'arrow', points: [30, 110, 200, 160], width: 2 });
      run({ kind: 'addText', ...own, rect: [60, 230, 200, 290], text: 'Text (box)\nfür dich', rotate });
      run({ kind: 'addStamp', ...own, at: [300, 140], text: 'Approved\n31 Dec 2026', rotate });
      run({ kind: 'addImage', page: id, rect: [20.3, 100.7, 71.9, 131.1], data: new Uint8Array(PNG), rotate });
    }
    return host.bytes();
  }));

  // ----- F3 -----
  test('F3 text box: click, type, click away; change text and style; reopen and change it again', edited('text.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    await tool(view, 'Add text');
    await click(view, 300, 380);
    await view.page.keyboard.type('Hello wörld\nsecond line');
    assert.equal(host.drafts, 1);
    await click(view, 500, 250);
    await drawn(view);
    let [box] = newOnes(host);
    assert.equal(box.text, 'Hello wörld\nsecond line');
    assert.equal(box.size, 14);
    assert.ok(Math.abs(box.rect[0] - 300) < 2, JSON.stringify(box.rect));
    await click(view, 310, 380);
    await view.page.click('.pe-options [data-opt="bold-true"]');
    await view.page.select('.pe-options [data-opt="size"]', '24');
    await drawn(view);
    [box] = newOnes(host);
    assert.deepEqual([box.bold, box.size], [true, 24]);
    await press(view, 'Enter');
    await view.page.waitForSelector('.pe-typing');
    await view.page.keyboard.type('Other');
    await view.page.keyboard.press('Escape');
    await drawn(view);
    [box] = newOnes(host);
    assert.equal(box.text, 'Other');
    const bytes = await reopened(host);
    await undoAll(view, host, before);
    // A new session with the saved file.
    const second = H.pdfEditHost('again.pdf', async () => bytes);
    await second.receive({ type: 'startEdit' });
    const [saved] = second.engine.model().contents.flatMap((c) => c.annots).filter((a) => a.own);
    assert.deepEqual([saved.text, saved.bold, saved.size, saved.can.includes('text')], ['Other', true, 24, true]);
  }));

  test('F3 Ctrl+B and Ctrl+I while the text is typed and on the selected box; VS Code does not get the keys', edited('text.pdf', {}, async (view, host) => {
    await view.eval(() => {
      window.__leaked = [];
      window.addEventListener('keydown', (e) => e.ctrlKey && e.key !== 'Control' && window.__leaked.push(e.key));
    });
    await tool(view, 'Add text');
    await click(view, 300, 380);
    await view.page.keyboard.type('abc');
    for (const key of ['b', 'i', 'u']) await press(view, `Control+${key}`);
    await view.page.keyboard.type('d');
    assert.equal(await view.eval(() => document.querySelector('.pe-options [data-opt="bold-true"]').getAttribute('aria-pressed')), 'true');
    await view.page.keyboard.press('Escape');
    await drawn(view);
    let [box] = newOnes(host);
    assert.deepEqual([box.text, box.bold, box.italic], ['abcd', true, true]);
    await press(view, 'Control+b');
    await drawn(view);
    [box] = newOnes(host);
    assert.deepEqual([box.text, box.bold, box.italic], ['abcd', false, true]);
    assert.deepEqual(await view.eval(() => window.__leaked), []);
  }));

  test('F3 the drawn text stands where it was typed', edited('text.pdf', {}, async (view) => {
    await tool(view, 'Add text');
    await click(view, 300, 380);
    await view.page.keyboard.type('HHHHHH');
    const typed = await view.eval(() => { const r = document.querySelector('.pe-typing').getBoundingClientRect(); return [r.left, r.top, r.width, r.height]; });
    await view.page.keyboard.press('Escape');
    await drawn(view);
    const ink = await view.eval(([l, t, w, hh]) => {
      const c = document.querySelector('.pdfViewer .page canvas');
      const r = c.getBoundingClientRect();
      const k = c.width / r.width;
      const d = c.getContext('2d').getImageData((l - r.left - 6) * k, (t - r.top - 4) * k, (w + 12) * k, (hh + 8) * k);
      let [x1, y1, x2, y2] = [1e9, 1e9, -1, -1];
      for (let i = 0; i < d.data.length; i += 4) if (d.data[i] < 110 && d.data[i + 1] < 110 && d.data[i + 2] < 110) { const x = (i / 4) % d.width; const y = Math.floor(i / 4 / d.width); x1 = Math.min(x1, x); x2 = Math.max(x2, x); y1 = Math.min(y1, y); y2 = Math.max(y2, y); }
      return [x1 / k - 6, y1 / k - 4, x2 / k - 6, y2 / k - 4];
    }, typed);
    assert.ok(ink[0] > -1 && ink[0] < 5 && ink[2] < typed[2] + 2 && ink[2] > typed[2] - 8, `${ink} in ${typed}`);
    assert.ok(ink[1] > 0 && ink[3] < typed[3], `${ink} in ${typed}`);
  }));

  test('F3 Tamil text box: kept as text, resized with a new picture', edited('text.pdf', {}, async (view, host) => {
    await tool(view, 'Add text');
    await click(view, 300, 380);
    await view.page.keyboard.sendCharacter('வணக்கம் உலகம்');
    await view.page.keyboard.press('Escape');
    await drawn(view);
    let [box] = newOnes(host);
    assert.equal(box.text, 'வணக்கம் உலகம்');
    const old = box.rect;
    const handle = await view.eval(() => { const r = document.querySelector('.pe-handle-e').getBoundingClientRect(); return [(r.left + r.right) / 2, (r.top + r.bottom) / 2]; });
    await view.page.mouse.move(...handle);
    await view.page.mouse.down();
    await view.page.mouse.move(handle[0] - 40, handle[1], { steps: 5 });
    await view.page.mouse.up();
    await drawn(view);
    [box] = newOnes(host);
    assert.ok(box.rect[2] < old[2] - 20 && box.rect[3] - box.rect[1] > old[3] - old[1] + 5, 'narrower and two lines high');
    await reopened(host);
  }));

  test('F3 letters typed before the text box has a place start no other tool; a tool does not move the pages', edited('text.pdf', { width: 420, height: 860 }, async (view, host) => {
    const size = () => view.eval(() => document.querySelector('.pdf-container').clientHeight);
    const before = await size();
    await tool(view, 'Add text');
    assert.equal(await size(), before);
    await view.page.keyboard.type('ask');
    assert.deepEqual(await view.eval(() => [document.querySelector('.pdf-app').dataset.tool, !!document.querySelector('.pe-dialog')]), ['text', false]);
    for (const label of ['Draw', 'Highlight text', 'Select']) {
      await tool(view, label);
      assert.equal(await size(), before, label);
    }
    assert.equal(host.ops.length, 0);
  }));

  // ----- F4, F7 -----
  test('F4 draw; F7 move with the mouse and the arrows, change the size, delete', edited('ink.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    await tool(view, 'Draw');
    await drag(view, [300, 380], [400, 330]);
    await drag(view, [420, 380], [500, 330]);
    await sent(view, 2);
    assert.equal(newOnes(host).length, 2, 'the tool stays: two lines');
    const c = await pixel(view, 350, 355, 8, 8);
    assert.ok(c[2] > c[0] + 20, `blue line: ${c}`);
    await press(view, 'Escape');
    await drag(view, [350, 355], [370, 335]);
    await sent(view, 3);
    let line = newOnes(host)[0];
    assert.ok(Math.abs(line.rect[0] - 318) < 4, JSON.stringify(line.rect));
    const was = line.rect;
    for (let i = 0; i < 3; i++) await press(view, 'ArrowRight');
    await press(view, 'Shift+ArrowDown');
    await sent(view, 4);
    line = newOnes(host)[0];
    assert.ok(Math.abs(line.rect[0] - was[0] - 3) < 0.1 && Math.abs(line.rect[1] - was[1] + 10) < 0.1);
    assert.equal(host.ops.filter((o) => o.kind === 'moveAnnots').length, 2, 'the steps of the arrows are one edit');
    await press(view, 'Control+Shift+ArrowRight');
    await sent(view, 5);
    assert.ok(newOnes(host)[0].rect[2] > line.rect[2] + 5);
    await reopened(host);
    await press(view, 'ArrowRight');
    await press(view, 'Delete');
    await press(view, 'Delete');
    await drawn(view);
    assert.deepEqual([newOnes(host).length, host.refused.length], [1, 0]);
    await undoAll(view, host, before);
  }));

  // ----- F5 -----
  test('F5 picture from a file', edited('picture.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    await giveFile(view, 'x.png', PNG, () => tool(view, 'Add picture'));
    await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'edit'));
    await drawn(view);
    const [pic] = newOnes(host);
    assert.equal(pic?.type, 'image');
    const c = await pixel(view, (pic.rect[0] + pic.rect[2]) / 2, (pic.rect[1] + pic.rect[3]) / 2, 3, 3);
    assert.ok(c[0] > 200 && c[1] < 60, `red: ${c}`);
    await reopened(host);
    await undoAll(view, host, before);
  }));

  test('F5 signature: drawn or typed; the window says that it is not a digital signature', edited('sign.pdf', {}, async (view, host) => {
    await tool(view, 'Add signature');
    assert.match(await view.eval(() => document.querySelector('.pe-dialog').textContent), /not a digital signature/);
    const r = await view.eval(() => { const b = document.querySelector('.pe-pad').getBoundingClientRect(); return [b.left, b.top]; });
    await view.page.mouse.move(r[0] + 60, r[1] + 60);
    await view.page.mouse.down();
    await view.page.mouse.move(r[0] + 160, r[1] + 100, { steps: 6 });
    await view.page.mouse.up();
    await view.page.click('.pe-dialog-buttons .fv-btn:first-child');
    await drawn(view);
    assert.equal(newOnes(host)[0]?.type, 'ink');
    await tool(view, 'Add signature');
    await fill(view, '.pe-sign-name', 'Asha Rao');
    await view.page.click('.pe-dialog-buttons .fv-btn:first-child');
    await view.page.waitForFunction(() => window.__posted.filter((m) => m.type === 'edit').length === 2);
    await drawn(view);
    assert.deepEqual(newOnes(host).map((a) => [a.type, a.text]), [['ink', 'Signature'], ['image', 'Signature']]);
    await reopened(host);
  }));

  // ----- F6 -----
  test('F6 note: add, change, delete; an old note of another program too', edited('note.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    await tool(view, 'Add note');
    await click(view, 300, 380);
    await view.page.keyboard.type('Please check');
    assert.equal(host.drafts, 1);
    await press(view, 'Control+Enter');
    await drawn(view);
    let [note] = newOnes(host);
    assert.deepEqual([note.type, note.text], ['note', 'Please check']);
    await view.page.click(`.pe-annot[data-id="${note.id}"]`, { count: 2 });
    await view.page.waitForSelector('.pe-note textarea');
    await press(view, 'Control+a');
    await view.page.keyboard.type('Checked');
    await press(view, 'Escape');
    await drawn(view);
    [note] = newOnes(host);
    assert.equal(note.text, 'Checked');
    const old = annots(host).find((a) => a.text === 'An old note');
    await view.eval((id) => document.querySelector(`.pe-annot[data-id="${id}"]`).scrollIntoView({ block: 'center' }), old.id);
    await view.page.click(`.pe-annot[data-id="${old.id}"]`, { count: 2 });
    await view.page.waitForSelector('.pe-note textarea');
    assert.match(await view.eval(() => document.querySelector('.pe-note-about').textContent), /Asha/);
    await view.page.click('.pe-note .fv-btn-secondary');
    await drawn(view);
    assert.equal(annots(host).some((a) => a.text === 'An old note'), false);
    await reopened(host);
    await undoAll(view, host, before);
  }));

  // ----- F8 -----
  const openPages = async (view) => {
    await tool(view, 'Pages');
    await view.page.waitForFunction(() => document.querySelectorAll('.pe-thumb canvas').length >= 2, { timeout: 15000 });
  };
  const thumb = (view, n) => view.page.click(`.pe-thumb-item[aria-label="Page ${n}"]`);
  const pageTool = (view, label) => view.page.click(`.pe-pages-bar [aria-label^="${label}"]`);
  test('F8 turn, move, delete, insert, save as a new file; reopen; undo', edited('pages.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    const ids = () => host.engine.model().pages.map((p) => p.id);
    const start = ids();
    await openPages(view);
    await thumb(view, 2);
    await pageTool(view, 'Turn right');
    await drawn(view);
    assert.equal(host.engine.model().pages[1].rotate, 90);
    assert.equal(await view.eval(() => document.querySelectorAll('.pe-curtain').length), 0);
    await pageTool(view, 'Move up');
    await drawn(view);
    assert.deepEqual(ids(), [start[1], start[0], ...start.slice(2)]);
    await thumb(view, 3);
    await view.page.keyboard.down('Shift');
    await thumb(view, 4);
    await view.page.keyboard.up('Shift');
    await pageTool(view, 'Save the selected pages');
    await view.settle();
    assert.equal(host.extracted.length, 1);
    await press(view, 'Delete');
    await view.page.waitForSelector('.pe-dialog');
    assert.match(await view.eval(() => document.querySelector('.pe-dialog').textContent), /stays inside the saved file/);
    await view.page.click('.pe-dialog-buttons .fv-btn:first-child');
    await drawn(view);
    assert.deepEqual(ids(), [start[1], start[0], start[4]]);
    assert.equal(await view.eval(() => document.querySelector('.pdf-toolbar').textContent.includes('of 3')), true);
    await thumb(view, 1);
    await giveFile(view, 'x.pdf', Buffer.from(host.extracted[0]), () => pageTool(view, 'Insert pages'));
    await view.page.waitForSelector('.pe-dialog');
    await fill(view, '.pe-dialog input', '2');
    await view.page.click('.pe-dialog-buttons .fv-btn:first-child');
    await view.page.waitForFunction(() => document.querySelectorAll('.pe-thumb-item').length === 4);
    await drawn(view);
    assert.equal(ids().length, 4);
    assert.equal(ids()[0], start[1]);
    assert.deepEqual(host.refused, []);
    await reopened(host);
    await undoAll(view, host, before);
    assert.deepEqual(ids(), start);
    await view.page.waitForFunction(() => document.querySelectorAll('.pdfViewer .page').length === 5);
  }));

  test('F8 drag a page to another place; the keyboard moves it with Alt+arrow', edited('pages.pdf', {}, async (view, host) => {
    const start = host.engine.model().pages.map((p) => p.id);
    await openPages(view);
    const at = (n) => view.eval((n) => { const r = document.querySelector(`.pe-thumb-item[aria-label="Page ${n}"] .pe-thumb`).getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; }, n);
    const [a, b] = [await at(1), await at(2)];
    await view.page.mouse.move(...a);
    await view.page.mouse.down();
    await view.page.mouse.move(b[0], b[1] + 30, { steps: 8 });
    await view.page.mouse.up();
    await drawn(view);
    assert.deepEqual(host.engine.model().pages.map((p) => p.id), [start[1], start[0], ...start.slice(2)]);
    await press(view, 'Alt+ArrowUp');
    await drawn(view);
    assert.deepEqual(host.engine.model().pages.map((p) => p.id), start);
  }));

  // ----- F9 and the edges -----
  test('F9 undo scrolls to the change; undo in a field with typed letters stays in the field', edited('undo.pdf', {}, async (view, host) => {
    const { sel } = field(host, 'name');
    await view.page.click(`${sel} input`);
    await view.page.keyboard.type('abc');
    await press(view, 'Control+z');
    assert.equal((await view.posted('command')).length, 0, 'the browser takes the letters back');
    await view.page.focus('.pdf-container');
    await tool(view, 'Draw');
    await drag(view, [300, 380], [400, 330]);
    await drawn(view);
    await view.eval(() => (document.querySelector('.pdf-container').scrollTop = 1e6));
    await view.page.waitForFunction(() => !document.querySelector('.pe-page[aria-label^="Page 1:"]'));
    await view.page.focus('.pdf-container');
    await press(view, 'Control+z');
    await view.page.waitForFunction(() => document.querySelector('.pe-page[aria-label^="Page 1:"]'));
    await drawn(view);
  }));

  test('an edit in a second tab of the file comes in while a field is typed in: both stay', edited('two.pdf', {}, async (view, host) => {
    const { sel } = field(host, 'address');
    await view.page.click(`${sel} textarea`);
    await view.page.keyboard.type('half');
    const step = host.engine.apply(host.engine.parse({ kind: 'addNote', page: host.engine.model().pages[0].id, at: [400, 700], text: 'from the other tab', date: 1 }));
    await view.push({ type: 'engineChange', version: ++host.version, change: step.change, origin: 'edit' });
    await view.page.waitForSelector('.pe-annot-note[title="from the other tab"]');
    await drawn(view);
    await view.page.keyboard.type(' done');
    await view.page.focus('.pdf-container');
    await sent(view, 1);
    assert.equal(field(host, 'address').value, 'half done');
    assert.equal(newOnes(host).length, 1);
    // The file changed on disk: the page starts again in the Preview, without what was there.
    await view.push(...(await host.receive({ type: 'ready' })));
    await view.page.waitForFunction(() => !document.querySelector('.pe-layer, .pe-tools'));
    await ready(view);
  }));

  test('a refused edit: the reason is shown and the page shows the file as it is', edited('refused.pdf', {}, async (view, host) => {
    const apply = host.engine.apply;
    host.engine.apply = () => { throw Object.assign(new Error('Not possible here.'), { code: 'invalid' }); };
    await fill(view, `${field(host, 'name').sel} input`, 'new');
    await view.page.focus('.pdf-container');
    await view.page.waitForFunction(() => document.querySelector('.pdf-say')?.textContent.includes('Not possible here.'));
    host.engine.apply = apply;
    await drawn(view);
    const { sel } = field(host, 'name');
    const look = (sel) => { const i = document.querySelector(`${sel} input`); return [i.value, i.getAttribute('aria-invalid'), getComputedStyle(i).color, getComputedStyle(i.parentElement).outlineColor]; };
    assert.deepEqual(await view.eval(look, sel), ['new', 'true', 'rgb(31, 31, 31)', 'rgb(196, 43, 28)'], 'the typed text stays, marked');
    assert.equal(field(host, 'name').value, 'old name');
    // Corrected: it is sent again.
    await view.page.click(`${sel} input`);
    await press(view, 'End');
    await view.page.keyboard.type('er');
    await view.page.focus('.pdf-container');
    await drawn(view);
    assert.equal(field(host, 'name').value, 'newer');
    assert.equal((await view.eval(look, sel))[1], 'false');
  }));

  // A save asks for the typed text (Auto Save: a second after a letter). It must not end the typing.
  const flush = async (view, id) => {
    await view.push({ type: 'flushRequest', id });
    await view.page.waitForFunction((id) => window.__posted.some((m) => m.type === 'flushed' && m.id === id), { timeout: 10000, polling: 20 }, id);
  };
  const open = (view) => view.eval(() => [document.activeElement.className, document.activeElement.value, document.querySelector('.pdf-app').dataset.tool]);
  test('Auto Save while a text box is typed: every save has the text so far, the box stays open and grows', edited('auto.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    await tool(view, 'Add text');
    await click(view, 300, 380);
    await view.page.keyboard.type('Dear Sir');
    await flush(view, 1);
    assert.deepEqual(newOnes(host).map((a) => a.text), ['Dear Sir'], 'in the host before the answer');
    assert.deepEqual(await open(view), ['pe-typing', 'Dear Sir', 'select']);
    await view.page.keyboard.type(', sold and put in ');
    await flush(view, 2);
    await flush(view, 3); // nothing new
    await press(view, 'Backspace');
    await view.page.keyboard.type(' de');
    // Two saves at once, with letters between them, and the end of the typing while the host still answers.
    await view.push({ type: 'flushRequest', id: 4 }, { type: 'flushRequest', id: 5 });
    await view.page.keyboard.type('pth');
    await press(view, 'Escape');
    await drawn(view);
    const [box, ...rest] = newOnes(host);
    assert.equal(rest.length, 0, 'one box');
    assert.equal(box.text, 'Dear Sir, sold and put in depth');
    assert.ok(box.rect[3] - box.rect[1] < 20 && box.rect[2] - box.rect[0] > 150, `one line, as on the page: ${box.rect}`);
    assert.deepEqual([...new Set(host.ops.map((o) => o.kind))], ['addText', 'changeAnnot']);
    assert.deepEqual([host.refused.length, await view.eval(() => document.querySelectorAll('.pe-typing').length)], [0, 0]);
    await reopened(host);
    // The same with a box that is there already, and with other letters (a picture goes with them).
    await view.page.click(`.pe-annot[data-id="${box.id}"]`, { count: 2 });
    await view.page.waitForSelector('.pe-typing');
    await view.page.keyboard.sendCharacter('வணக்கம்');
    await flush(view, 6);
    await view.page.keyboard.type(' ok');
    await click(view, 500, 200);
    await drawn(view);
    assert.deepEqual(newOnes(host).map((a) => [a.id, a.text]), [[box.id, 'வணக்கம் ok']]);
    await undoAll(view, host, before);
  }));

  test('Auto Save while a text box is typed: Ctrl+Z belongs to the letters; a box emptied or undone meanwhile', edited('auto2.pdf', {}, async (view, host) => {
    await tool(view, 'Add text');
    await click(view, 300, 380);
    await view.page.keyboard.type('one');
    await flush(view, 1);
    await press(view, 'Control+z');
    assert.equal((await view.posted('command')).length, 0);
    assert.equal((await open(view))[0], 'pe-typing');
    await press(view, 'Control+a');
    await press(view, 'Backspace');
    await flush(view, 2);
    assert.equal(newOnes(host).length, 0, 'empty = gone');
    await view.page.keyboard.type('two');
    await flush(view, 3);
    assert.deepEqual(newOnes(host).map((a) => a.text), ['two']);
    // Undone from another place (the menu of VS Code): the open box brings it back with the next letters.
    await view.push(...(await host.receive({ type: 'command', id: 'undo' })));
    assert.equal(newOnes(host).length, 0);
    await view.page.keyboard.type('!');
    await press(view, 'Escape');
    await drawn(view);
    assert.deepEqual(newOnes(host).map((a) => a.text), ['two!']);
    assert.equal(host.refused.length, 0);
  }));

  test('Auto Save while a note is typed: it stays open', edited('auto3.pdf', {}, async (view, host) => {
    await tool(view, 'Add note');
    await click(view, 300, 380);
    await view.page.keyboard.type('Please');
    await flush(view, 1);
    assert.deepEqual(newOnes(host).map((a) => a.text), ['Please']);
    await view.page.keyboard.type(' kindly');
    await flush(view, 2);
    assert.deepEqual((await open(view)).slice(1), ['Please kindly', 'select']);
    await view.page.keyboard.type(' check');
    await press(view, 'Escape');
    await drawn(view);
    assert.deepEqual(newOnes(host).map((a) => [a.type, a.text]), [['note', 'Please kindly check']]);
    const [{ id }] = newOnes(host);
    await view.page.click(`.pe-annot[data-id="${id}"]`, { count: 2 });
    await view.page.waitForSelector('.pe-note textarea');
    await press(view, 'End');
    await view.page.keyboard.type('!');
    await flush(view, 3);
    assert.equal(newOnes(host)[0].text, 'Please kindly check!');
    await view.page.click('.pe-note .fv-btn-secondary'); // Delete
    await drawn(view);
    assert.deepEqual([newOnes(host).length, host.refused.length], [0, 0]);
    assert.equal(await view.eval(() => document.querySelectorAll('.pe-note, .pe-pin').length), 0);
  }));

  test('a drag goes on when the answer to an earlier one comes in the middle of it', edited('slow.pdf', {}, async (view, host) => {
    for (const x of [320, 460]) {
      await tool(view, 'Add text');
      await click(view, x, 380);
      await view.page.keyboard.type('box');
      await press(view, 'Escape');
      await drawn(view);
    }
    const receive = host.receive;
    let answer;
    host.receive = async (msg) => {
      if (msg.type === 'edit') await new Promise((resolve) => (answer = resolve));
      return receive(msg);
    };
    const before = newOnes(host).map((a) => a.rect[1]);
    await drag(view, [325, 372], [325, 312]);
    const from = await spot(view, 465, 372);
    const to = await spot(view, 465, 252);
    await view.page.mouse.move(...from);
    await view.page.mouse.down();
    await view.page.mouse.move(from[0], (from[1] + to[1]) / 2, { steps: 4 });
    host.receive = receive;
    answer();
    await view.page.waitForFunction(() => !document.querySelector('.pe-ghost:not(.pe-moved)') && window.__fsIdle());
    await view.page.waitForFunction(() => document.querySelectorAll('.pe-moved').length === 1); // the first one is drawn
    await view.page.mouse.move(...to, { steps: 4 });
    await view.page.mouse.up();
    await sent(view, 4);
    const after = newOnes(host).map((a) => a.rect[1]);
    assert.ok(Math.abs(before[0] - after[0] - 60) < 2 && Math.abs(before[1] - after[1] - 120) < 2, JSON.stringify([before, after]));
  }));

  test('letters, arrows and Delete in a check box are not for the tools or the selected comment', edited('keys.pdf', {}, async (view, host) => {
    await tool(view, 'Add note');
    await click(view, 400, 380);
    await view.page.keyboard.type('stay');
    await press(view, 'Control+Enter');
    await drawn(view);
    await view.page.click('.pe-annot-note');
    await view.page.focus(`${field(host, 'agree').sel} input`);
    for (const key of ['d', 's', 'p', 'Delete', 'ArrowUp']) await press(view, key);
    await drawn(view);
    assert.equal(await view.eval(() => document.querySelector('.pdf-app').dataset.tool), 'select');
    assert.equal(await view.eval(() => document.querySelectorAll('.pe-modal').length), 0);
    assert.equal(newOnes(host).length, 1);
    assert.equal(host.ops.length, 1);
  }));

  test('a form that calculates: the first change says which field keeps its old value; hidden fields are not shown', edited('sum.pdf', {}, async (view, host) => {
    assert.equal(await view.eval(() => document.querySelectorAll('.pe-field').length), 4);
    await fill(view, `${field(host, 'amount').sel} input`, 'Total £100');
    await press(view, 'Tab');
    await view.page.waitForFunction(() => /“total” with a script/.test(document.querySelector('.pdf-say')?.textContent ?? ''));
    await drawn(view);
    assert.equal(field(host, 'amount').value, 'Total £100');
    assert.equal(host.refused.length, 0);
  }, () => F.acrobatForm()));

  test('edits in quick order: the page keeps its text, also when a change comes while it is still drawn', edited('quick.pdf', {}, async (view, host) => {
    for (let i = 0; i < 8; i++) view.push({ type: 'editState', state: host.editState });
    await tool(view, 'Draw');
    for (let i = 0; i < 6; i++) await drag(view, [300, 380 - i * 12], [420, 375 - i * 12]);
    await press(view, 'Control+Equal');
    await press(view, 'Control+z');
    await press(view, 'Control+Minus');
    await press(view, 'Control+z');
    await sent(view, 6);
    await view.page.waitForFunction(() => /Page 1 needle/.test(document.querySelector('.pdfViewer .page .textLayer')?.textContent ?? ''));
    assert.equal(newOnes(host).length, 4);
    assert.equal(await view.eval(() => document.querySelectorAll('.pe-annot-ink').length), 4);
  }));

  test('a zoom and a turned page: a click still lands on the same place', edited('turned.pdf', {}, async (view, host) => {
    await view.page.focus('.pdf-container');
    await fill(view, '.pdf-page-input', '4');
    await press(view, 'Enter');
    await view.page.waitForSelector('.pe-page[aria-label^="Page 4:"]');
    await press(view, 'Control+Minus');
    await view.settle();
    await tool(view, 'Add text');
    const p = await view.eval(() => { const r = document.querySelector('.pe-page[aria-label^="Page 4:"]').getBoundingClientRect(); return [r.left + r.width / 2, r.top + 120]; });
    await view.page.mouse.click(...p);
    await view.page.keyboard.type('Upright');
    await view.page.keyboard.press('Escape');
    await drawn(view);
    const [box] = newOnes(host);
    assert.equal(box.rotate, 90);
    const r = await view.eval(() => { const b = document.querySelector('.pe-annot[aria-pressed="true"]').getBoundingClientRect(); return [b.left, b.top, b.width, b.height]; });
    assert.ok(Math.abs(r[0] - p[0]) < 6 && Math.abs(r[1] + r[3] / 2 - p[1]) < 8, `${r} at ${p}`);
    assert.ok(r[2] > r[3], 'the text lies as the reader sees it');
    await reopened(host);
  }));

  // ----- F15 to F19 -----
  const text = (view, sel) => view.eval((sel) => document.querySelector(sel)?.textContent ?? null, sel);
  /** The bookmarks as the panel shows them, with their level. */
  const shownMarks = (view) => view.eval(() => [...document.querySelectorAll('.pdf-outline-link')].map((a) => { let n = -1; for (let e = a; e; e = e.parentElement) if (e.matches('.pdf-outline-list')) n++; return `${'-'.repeat(n)}${a.textContent}`; }));
  const markTool = async (view, label) => {
    await view.page.click(`.pe-marks [aria-label^="${label}"]`);
    await view.settle();
  };
  const mark = async (view, title) => view.eval((title) => [...document.querySelectorAll('.pdf-outline-link')].find((a) => a.textContent === title).focus(), title);

  test('F15 bookmarks: add, rename, move, set the place, delete; reopen; undo; Preview shows them', edited('marks.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    const page = view.page;
    await page.click('.pdf-toolbar [aria-label="Outline"]');
    assert.deepEqual(await shownMarks(view), ['First part', 'Last part']);
    await mark(view, 'First part');
    await markTool(view, 'Add a bookmark');
    assert.equal(await view.eval(() => document.activeElement.value), 'Page 1');
    await page.keyboard.type('Neu ä');
    await press(view, 'Enter');
    await drawn(view);
    assert.deepEqual(await shownMarks(view), ['First part', 'Neu ä', 'Last part']);
    assert.equal(await view.eval(() => document.activeElement.textContent), 'Neu ä');
    await press(view, 'Alt+ArrowRight');
    await drawn(view);
    assert.deepEqual(await shownMarks(view), ['First part', '-Neu ä', 'Last part']);
    await press(view, 'F2');
    await page.keyboard.type('Second');
    await press(view, 'Escape');
    assert.deepEqual(await shownMarks(view), ['First part', '-Neu ä', 'Last part'], 'Escape keeps the title');
    await press(view, 'F2');
    await page.keyboard.type('Second');
    await press(view, 'Enter');
    await drawn(view);
    await press(view, 'Alt+ArrowLeft');
    await drawn(view);
    await press(view, 'Alt+ArrowDown');
    await drawn(view);
    assert.deepEqual(await shownMarks(view), ['First part', 'Last part', 'Second']);
    await press(view, 'Alt+ArrowUp');
    await drawn(view);
    assert.deepEqual(await shownMarks(view), ['First part', 'Second', 'Last part']);
    assert.equal(await view.eval(() => document.activeElement.textContent), 'Second', 'the focus goes with it');
    // To the place in view, and there with a click.
    await view.eval(() => { const c = document.querySelector('.pdf-container'); c.scrollTop = c.querySelectorAll('.page')[2].offsetTop + 30; });
    await view.settle();
    await markTool(view, 'Let the bookmark go');
    await drawn(view);
    assert.equal(host.engine.model().bookmarks[1].to, host.engine.model().pages[2].id);
    await view.eval(() => { document.querySelector('.pdf-container').scrollTop = 0; });
    await view.settle();
    await view.eval(() => [...document.querySelectorAll('.pdf-outline-link')].find((a) => a.textContent === 'Second').click());
    await page.waitForFunction(() => { const c = document.querySelector('.pdf-container'); return Math.abs(c.scrollTop - c.querySelectorAll('.page')[2].offsetTop) < 60; }, { timeout: 5000 });
    await reopened(host);
    // A page is turned: the list stays, and its links find the pages.
    await openPages(view);
    await thumb(view, 1);
    await pageTool(view, 'Turn right');
    await drawn(view);
    assert.equal(await view.eval(() => document.querySelector('.pe-pages').hidden), false, 'the panel with the pages stays open');
    await page.click('.pdf-toolbar [aria-label="Outline"]');
    await mark(view, 'Second');
    await press(view, 'Delete');
    await drawn(view);
    assert.deepEqual(await shownMarks(view), ['First part', 'Last part']);
    assert.equal(await view.eval(() => document.activeElement.textContent), 'Last part');
    await page.keyboard.press('v');
    assert.equal(host.ops.at(-1).kind, 'deleteBookmark', 'letters are not for the tools here');
    await undoAll(view, host, before);
  }));

  test('F15 while a title is typed: Auto Save, a redrawn page and the arrow keys leave the field alone', edited('typed.pdf', {}, async (view, host) => {
    const { page } = view;
    const field = () => view.eval(() => { const i = document.querySelector('.pe-mark-input'); return i && [i.value, i.selectionStart, document.activeElement === i]; });
    await page.click('.pdf-toolbar [aria-label="Outline"]');
    await mark(view, 'Last part');
    await press(view, 'F2');
    await page.keyboard.type('Chap');
    await view.push({ type: 'flushRequest', id: 8 });
    await view.settle();
    assert.deepEqual([host.flushed.at(-1), await field()], [8, ['Chap', 4, true]]);
    for (const key of ['ArrowLeft', 'Home', 'ArrowRight', 'ArrowUp', 'End']) await press(view, key);
    assert.deepEqual(await field(), ['Chap', 4, true]);
    // An undo or an edit of another tab comes in, then the pages are drawn again.
    await view.push({ type: 'engineChange', version: ++host.version, change: structuredClone(host.engine.apply(host.engine.parse({ kind: 'rotatePages', pages: [host.engine.model().pages[0].id], by: 90 })).change), origin: 'edit' });
    await drawn(view);
    assert.deepEqual(await field(), ['Chap', 4, true]);
    await press(view, 'Backspace');
    await page.keyboard.type('pter');
    assert.equal(host.ops.length, 0, 'nothing is sent before the end');
    await press(view, 'Enter');
    await drawn(view);
    assert.deepEqual(await shownMarks(view), ['First part', 'Chapter']);
    assert.equal(await view.eval(() => document.activeElement.textContent), 'Chapter');
    // A new one, taken back.
    await markTool(view, 'Add a bookmark');
    await press(view, 'Escape');
    assert.deepEqual([await field(), await shownMarks(view), host.ops.length], [null, ['First part', 'Chapter'], 1]);
    assert.equal(await view.eval(() => document.activeElement.textContent), 'Chapter');
  }));

  test('F15 the first bookmark of a file, from selected text; it is there in the Preview', edited('first.pdf', {}, async (view, host) => {
    await view.page.click('.pdf-toolbar [aria-label="Outline"]');
    assert.match(await text(view, '.pe-marks'), /No bookmarks yet/);
    await markTool(view, 'Add a bookmark');
    await press(view, 'Enter');
    await drawn(view);
    assert.deepEqual(await shownMarks(view), ['Page 1']);
    await reopened(host);
    await view.page.click('.pdf-modes [data-label="Preview"]');
    await view.page.waitForFunction(() => !document.querySelector('.pe-layer') && document.querySelector('.pdf-outline-link')?.textContent === 'Page 1', { timeout: 10000 });
    assert.equal(await view.eval(() => !!document.querySelector('.pe-marks')), false);
  }, () => F.plain()));

  test('F15 a bookmark to a web page opens it; other addresses of the file do nothing', edited('web.pdf', {}, async (view) => {
    await view.page.click('.pdf-toolbar [aria-label="Outline"]');
    assert.deepEqual(await shownMarks(view), ['Web', 'Bad', 'Script']);
    for (const title of ['Bad', 'Script', 'Web']) await view.eval((title) => [...document.querySelectorAll('.pdf-outline-link')].find((a) => a.textContent === title).click(), title);
    await view.settle();
    assert.deepEqual((await view.posted('openLink')).map((m) => m.href), ['https://example.com/x']);
  }, () => F.write([
    '<< /Type /Catalog /Pages 2 0 R /Outlines 4 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] >>', '<< /First 5 0 R /Last 7 0 R /Count 3 >>',
    '<< /Title (Web) /Parent 4 0 R /Next 6 0 R /A << /S /URI /URI (https://example.com/x) >> >>', '<< /Title (Bad) /Parent 4 0 R /Prev 5 0 R /Next 7 0 R /A << /S /URI /URI (command:workbench.action.quit) >> >>', '<< /Title (Script) /Parent 4 0 R /Prev 6 0 R /A << /S /URI /URI (javascript:alert\\(1\\)) >> >>',
  ])));

  const row = (host, id) => `.pe-comment-part[data-part="${id}"]`;
  test('F16 comments: list, search, filter, jump, answer, change, delete; undo', edited('talk.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    const { page } = view;
    await tool(view, 'Add note');
    await click(view, 300, 300);
    await page.keyboard.type('My question');
    await page.click('.pe-note .fv-btn:not(.fv-btn-secondary)');
    await drawn(view);
    await tool(view, 'Comments');
    assert.match(await text(view, '.pe-comments'), /3 comments/);
    assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.pe-comments-page')].map((x) => x.textContent)), ['Page 1', 'Page 2']);
    const old = annots(host).find((a) => a.text === 'An old note');
    // Jump with the keyboard.
    await page.focus(`[data-go="${old.id}"]`);
    await press(view, 'Enter');
    await view.settle();
    await page.waitForFunction((id) => document.querySelector(`.pe-annot[data-id="${id}"]`)?.getAttribute('aria-pressed') === 'true', {}, old.id);
    assert.equal(await view.eval((id) => { const r = document.querySelector(`.pe-annot[data-id="${id}"]`).getBoundingClientRect(); return r.top > 0 && r.bottom < innerHeight; }, old.id), true);
    assert.equal(await view.eval(() => !!document.querySelector('.pe-comment-on')), true);
    // Answer.
    await page.click(`${row(host, old.id)} [data-do="reply"]`);
    await fill(view, '.pe-comment-name input', 'Boss');
    await page.focus('.pe-comment-write textarea');
    await page.keyboard.type('I agree\nwith you');
    await press(view, 'Control+Enter');
    await drawn(view);
    const answer = annots(host).find((a) => a.replyTo);
    assert.deepEqual([answer.replyTo, answer.author, answer.text], [old.id, 'Boss', 'I agree\nwith you']);
    assert.match(await text(view, row(host, answer.id)), /Boss.*I agree/s);
    assert.equal(await view.eval((id) => !!document.querySelector(`.pe-annot[data-id="${id}"]`), answer.id), false, 'an answer is not on the page');
    // Change the answer.
    await page.click(`${row(host, answer.id)} [data-do="edit"]`);
    await fill(view, '.pe-comment-write textarea', 'Done');
    await press(view, 'Control+Enter');
    await drawn(view);
    assert.equal(annots(host).find((a) => a.id === answer.id).text, 'Done');
    await reopened(host);
    // Search and filters.
    await fill(view, '.pe-comments-search', 'done');
    assert.match(await text(view, '.pe-comments'), /1 of 3 comments/);
    await view.eval(() => { const s = document.querySelector('.pe-comments-search'); s.value = ''; s.dispatchEvent(new Event('input')); });
    await page.select('.pe-comments [aria-label="Kind"]', 'highlight');
    assert.match(await text(view, '.pe-comments'), /1 of 3 comments/);
    await page.select('.pe-comments [aria-label="Kind"]', '');
    await page.select('.pe-comments [aria-label="Author"]', '=Boss');
    assert.match(await text(view, '.pe-comments'), /1 of 3 comments/);
    await page.select('.pe-comments [aria-label="Author"]', '');
    // Delete the thread.
    await page.click(`${row(host, old.id)} [data-do="delete"]`);
    await drawn(view);
    assert.equal(annots(host).some((a) => a.id === old.id || a.id === answer.id), false);
    assert.match(await text(view, '.pe-comments'), /2 comments/);
    await undoAll(view, host, before);
  }));

  test('a page number or a search was typed just before: Escape ends the tool, Ctrl+Z takes back the drawing, a new stamp is selected', edited('focus.pdf', {}, async (view, host) => {
    for (const into of ['page', 'find']) {
      if (into === 'page') await view.page.click('.pdf-page-input');
      else await press(view, 'Control+f');
      await view.page.keyboard.type('1');
      await press(view, 'Enter');
      await tool(view, 'Draw');
      await drag(view, [300, 380], [400, 330]);
      await drawn(view);
      assert.equal(host.undoStack.length, 1, into);
      await press(view, 'Control+z');
      await view.page.waitForFunction(() => !document.querySelector('.pe-annot-ink'));
      assert.equal(host.undoStack.length, 0, into);
      await drawn(view);
      if (into === 'find') await press(view, 'Escape'); // the find bar
      await press(view, 'Escape');
      assert.equal(await view.eval(() => document.querySelector('.pdf-app').dataset.tool), 'select', into);
    }
    await view.page.click('.pdf-page-input');
    await choose(view, 'Add stamp', 'Approved');
    await drawn(view);
    assert.equal(await view.eval(() => document.querySelector('.pe-annot-stamp').getAttribute('aria-pressed')), 'true');
    await press(view, 'Delete');
    await drawn(view);
    assert.equal(newOnes(host).length, 0);
  }));

  test('back to Preview after a turned page and two comments: no closed document is read for the outline', edited('outline.pdf', {}, async (view, host) => {
    await openPages(view);
    await thumb(view, 1);
    await pageTool(view, 'Turn right');
    await drawn(view);
    for (const text of ['one', 'two', 'three']) {
      const step = host.engine.apply(host.engine.parse({ kind: 'addNote', page: host.engine.model().pages[0].id, at: [300, 700], text, date: 1 }));
      host.undoStack.push(step);
      await view.push({ type: 'engineChange', version: ++host.version, change: structuredClone(step.change), origin: 'edit' });
      await drawn(view);
    }
    await view.page.click('.pdf-modes [data-label="Preview"]');
    await view.page.waitForFunction(() => !document.querySelector('.pe-tools'));
    await ready(view);
    await view.settle();
    assert.deepEqual((await view.posted('log')).filter((m) => m.level !== 'info'), []);
    assert.deepEqual(await view.eval(() => [...document.querySelectorAll('.pdf-outline-link')].map((a) => a.textContent)), ['First part', 'Last part']);
  }));

  test('the panels with pages and comments do not jump while they are drawn or after a change', edited('jump.pdf', {}, async (view, host) => {
    const el = (sel) => view.eval((sel) => { const e = document.querySelector(sel); return [e.scrollHeight, e.scrollTop]; }, sel);
    await view.eval(() => {
      window.__heights = [];
      const look = () => { const e = document.querySelector('.pe-pages'); if (!e.hidden) window.__heights.push(e.scrollHeight); requestAnimationFrame(look); };
      look();
    });
    await openPages(view);
    await view.eval(() => document.querySelector('.pe-pages').scrollTo(0, 1e6));
    await view.settle();
    const heights = await view.eval(() => [...new Set(window.__heights)]);
    assert.ok(Math.max(...heights) - Math.min(...heights) <= 6, `heights of the list: ${heights}`);
    // Going up with the keys: nothing hides below the bar of the panel.
    const clear = (sel, bar) => view.eval((sel, bar) => document.activeElement.closest(sel).getBoundingClientRect().top - document.querySelector(bar).getBoundingClientRect().bottom, sel, bar);
    await press(view, 'End');
    for (let i = 0; i < 8; i++) await press(view, 'ArrowUp');
    await view.settle();
    let room = await clear('.pe-thumb-item', '.pe-pages-bar');
    assert.ok(room >= 0, `page: ${room}`);
    const page = host.engine.model().pages[0].id;
    for (let i = 0; i < 60; i++) {
      const step = host.engine.apply(host.engine.parse({ kind: 'addNote', page, at: [300, 780 - i * 12], text: `Note ${i}${i % 3 ? '' : '\nwith\nmore\nlines'}`, date: 1 }));
      await view.push({ type: 'engineChange', version: ++host.version, change: step.change, origin: 'edit' });
    }
    await drawn(view);
    await tool(view, 'Comments');
    await view.eval(() => document.querySelector('.pe-comments').scrollTo(0, 1e6));
    await view.settle();
    const [, before] = await el('.pe-comments');
    const last = await view.eval(() => [...document.querySelectorAll('.pe-comment')].at(-4).dataset.thread);
    await view.page.click(`${row(host, last)} [data-do="delete"]`);
    await drawn(view);
    await view.settle();
    const [, after] = await el('.pe-comments');
    assert.ok(Math.abs(after - before) <= 160, `the list was at ${before} and is at ${after}`);
    // The focus is on its neighbour: the next Delete takes that one, not the first of the list.
    const count = await view.eval(() => document.querySelectorAll('.pe-comment').length);
    assert.equal(await view.eval(() => [...document.querySelectorAll('.pe-comment')].indexOf(document.activeElement.closest('.pe-comment'))), count - 3);
    for (let i = 0; i < 20; i++) await press(view, 'ArrowUp');
    await view.settle();
    room = await clear('.pe-comment', '.pe-comments-bar');
    assert.ok(room >= 0, `comment: ${room}`);
  }, () => F.rich({ pages: 30 })));

  test('F16 Auto Save while an answer is typed: the box stays open with its focus, the text is saved', edited('talk.pdf', {}, async (view, host) => {
    await tool(view, 'Comments');
    const old = annots(host).find((a) => a.text === 'An old note');
    await view.page.click(`${row(host, old.id)} [data-do="reply"]`);
    await view.page.keyboard.type('Half');
    await view.push({ type: 'flushRequest', id: 7 });
    await view.settle();
    assert.equal(annots(host).find((a) => a.replyTo)?.text, 'Half');
    await view.page.keyboard.type(' and whole');
    await press(view, 'Control+Enter');
    await drawn(view);
    assert.deepEqual(annots(host).filter((a) => a.replyTo).map((a) => a.text), ['Half and whole']);
  }));

  test('F17 several files at once: order, a bookmark for each, a picture as a page; a refused file keeps the list', edited('merge.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    await openPages(view);
    const signed = F.write(['<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R] /SigFlags 3 >> >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /Annots [4 0 R] >>', '<< /Type /Annot /Subtype /Widget /FT /Sig /T (s) /Rect [0 0 1 1] /V << /Type /Sig /ByteRange [0 1 2 3] /Contents <00> >> >>']);
    await giveFiles(view, [['one.pdf', F.plain()], ['photo.png', PNG], ['signed.pdf', signed]], () => pageTool(view, 'Insert pages'), async () => {
    await view.page.waitForSelector('.pe-file-row');
    const names = () => view.eval(() => [...document.querySelectorAll('.pe-file-name')].map((x) => x.textContent));
    assert.deepEqual(await names(), ['one.pdf', 'photo.png', 'signed.pdf']);
    await view.page.click('[aria-label="Move photo.png up"]');
    await view.page.select('.pe-dialog [aria-label="Page of a picture"]', '595 842');
    await okay(view);
    await view.page.waitForFunction(() => /signed\.pdf/.test(document.querySelector('.pe-dialog-error')?.textContent ?? ''), { timeout: 10000 });
    assert.equal(host.ops.length, 0);
    assert.deepEqual(await names(), ['photo.png', 'one.pdf', 'signed.pdf']);
    await view.page.click('[aria-label="Leave signed.pdf out"]');
    await okay(view);
    await view.page.waitForFunction(() => document.querySelectorAll('.pe-thumb-item').length === 7);
    });
    await drawn(view);
    assert.equal(host.ops.length, 1, 'one step');
    const model = host.engine.model();
    assert.deepEqual(model.pages.slice(1, 3).map((p) => p.box), [[0, 0, 595, 842], [0, 0, 300, 400]]);
    assert.deepEqual(model.bookmarks.map((b) => b.title), ['First part', 'photo', 'one', 'Last part']);
    await reopened(host);
    await undoAll(view, host, before);
  }));

  test('F17 split: every few pages, by numbers, by bookmarks; the host gets the parts', edited('split.pdf', {}, async (view, host) => {
    const ids = host.engine.model().pages.map((p) => p.id);
    await openPages(view);
    const open = async () => {
      await pageTool(view, 'More');
      await view.eval(() => [...document.querySelectorAll('.pe-menu [role="menuitem"]')].find((b) => b.textContent.includes('Split')).click());
      await view.page.waitForSelector('.pe-dialog');
    };
    await open();
    await fill(view, '.pe-dialog [aria-label="Pages in each file"]', '2');
    assert.match(await text(view, '.pe-dialog'), /3 new files/);
    await okay(view);
    await open();
    await view.page.select('.pe-dialog [aria-label="Split"]', 'ranges');
    await fill(view, '.pe-dialog [aria-label="Pages of the files"]', '1-9');
    assert.equal(await view.eval(() => document.querySelector('.pe-dialog-buttons .fv-btn').disabled), true);
    await fill(view, '.pe-dialog [aria-label="Pages of the files"]', '5, 1-3');
    await okay(view);
    await open();
    await view.page.select('.pe-dialog [aria-label="Split"]', 'marks');
    await okay(view);
    await view.settle();
    assert.deepEqual(host.split, [
      [{ pages: ids.slice(0, 2) }, { pages: ids.slice(2, 4) }, { pages: ids.slice(4) }],
      [{ pages: [ids[4]] }, { pages: ids.slice(0, 3) }],
      [{ pages: ids.slice(0, 4), title: 'First part' }, { pages: ids.slice(4), title: 'Last part' }],
    ]);
    assert.equal(host.ops.length, 0);
  }));

  test('F20 header and footer: the dialog, page numbers in it, letters without a font, changed, taken away; undo', edited('header.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    const pages = () => host.engine.model().pages;
    const shown = (part) => view.page.waitForFunction((t) => document.querySelector('.pdfViewer .page .textLayer').textContent.includes(t), {}, part);
    const open = async () => {
      await pageTool(view, 'More');
      await view.eval(() => [...document.querySelectorAll('.pe-menu [role="menuitem"]')].find((b) => b.textContent.includes('Header')).click());
      await view.page.waitForSelector('.pe-dialog');
    };
    const insert = (name) => view.eval((n) => [...document.querySelectorAll('.pe-dialog [aria-label="Insert"] button')].find((b) => b.textContent === n).click(), name);
    const okOff = () => view.eval(() => document.querySelector('.pe-dialog-buttons .fv-btn').disabled);
    await openPages(view);
    await open();
    assert.equal(await okOff(), true, 'nothing typed yet');
    await fill(view, '.pe-dialog [aria-label="Left"]', 'அறிக்கை');
    await insert('Page number');
    assert.equal(await okOff(), true);
    assert.match(await text(view, '.pe-dialog-error'), /another part of the line/);
    await fill(view, '.pe-dialog [aria-label="Left"]', 'அறிக்கை');
    await view.page.focus('.pe-dialog [aria-label="Centre"]');
    await insert('File name');
    await fill(view, '.pe-dialog [aria-label="Right"]', 'Page ');
    await insert('Page number');
    await view.page.keyboard.type(' of ');
    await insert('Number of pages');
    await okay(view);
    await sent(view, 1);
    assert.deepEqual(pages().map((p) => p.header), Array(5).fill('அறிக்கை\theader.pdf\tPage {page} of {pages}'));
    await shown('Page 1 of 5');
    await open();
    assert.equal(await view.eval(() => document.querySelector('.pe-dialog [aria-label="Right"]').value), 'Page {page} of {pages}', 'the dialog shows what is there');
    await view.page.select('.pe-dialog [aria-label="Place"]', 'footer');
    assert.equal(await view.eval(() => document.querySelector('.pe-dialog [aria-label="Right"]').value), '');
    await fill(view, '.pe-dialog [aria-label="Centre"]', 'Internal');
    await fill(view, '.pe-dialog [aria-label="Pages"]', '1, 3');
    await okay(view);
    await sent(view, 2);
    assert.deepEqual(pages().map((p) => p.footer), ['\tInternal\t', undefined, '\tInternal\t', undefined, undefined]);
    await shown('Internal');
    await reopened(host);
    await open();
    await view.page.click('.pe-dialog-buttons .fv-btn-secondary');
    await sent(view, 3);
    assert.ok(pages().every((p) => p.header === undefined));
    assert.deepEqual(host.refused, []);
    await reopened(host);
    await undoAll(view, host, before);
  }));

  test('F21 save a page as a picture and the text as a file, with the last change in it', edited('export.pdf', {}, async (view, host) => {
    const { page } = view;
    const menu = async (part) => {
      await pageTool(view, 'More');
      await view.eval((t) => [...document.querySelectorAll('.pe-menu [role="menuitem"]')].find((b) => b.textContent.includes(t)).click(), part);
    };
    const saved = async (n) => {
      for (let i = 0; host.saved.length < n && i < 300; i++) await new Promise((resolve) => setTimeout(resolve, 20));
      return host.saved[n - 1];
    };
    await openPages(view);
    await thumb(view, 4); // turned by 90 degrees
    // The change is on its way when the picture is asked for.
    await pageTool(view, 'Turn right');
    await menu('page 4 as a picture');
    const { data, ...rest } = await saved(1);
    assert.deepEqual(rest, { type: 'savePdfAs', format: 'png', page: 4 });
    assert.deepEqual([...data.subarray(0, 4)], [137, 80, 78, 71]);
    const size = Buffer.from(data).readUInt32BE(16) / Buffer.from(data).readUInt32BE(20);
    const [x1, y1, x2, y2] = host.engine.model().pages[3].box;
    near([size], [(x2 - x1) / (y2 - y1)], 0.01);
    assert.equal(Math.round((Buffer.from(data).readUInt32BE(16) / (x2 - x1)) * 72), 200, 'dots per inch');
    await menu('text of all pages');
    const { text: all } = await saved(2);
    assert.ok(all.startsWith('Page 1 needle\nsome (more) text\n\nPage 2 '), JSON.stringify(all.slice(0, 60)));
    await page.keyboard.down('Shift');
    await thumb(view, 5);
    await page.keyboard.up('Shift');
    await menu('text of 2 pages');
    assert.ok((await saved(3)).text.length < all.length);
    assert.deepEqual(host.refused, []);
  }));

  test('F20 header and footer: a typed text stays when the place is changed', edited('place.pdf', {}, async (view, host) => {
    const open = async () => {
      await pageTool(view, 'More');
      await view.eval(() => [...document.querySelectorAll('.pe-menu [role="menuitem"]')].find((b) => b.textContent.includes('Header')).click());
      await view.page.waitForSelector('.pe-dialog');
    };
    const lines = () => view.eval(() => ['Left', 'Centre', 'Right'].map((l) => document.querySelector(`.pe-dialog [aria-label="${l}"]`).value));
    const place = (v) => view.page.select('.pe-dialog [aria-label="Place"]', v);
    const button = () => text(view, '.pe-dialog-buttons .fv-btn');
    await openPages(view);
    await open();
    await fill(view, '.pe-dialog [aria-label="Left"]', 'Draft 3');
    await place('footer');
    assert.deepEqual(await lines(), ['Draft 3', '', '']);
    await okay(view);
    await sent(view, 1);
    assert.deepEqual(host.ops.map((op) => [op.where, op.texts]), [['footer', ['Draft 3', '', '']]]);
    // Nothing typed: the dialog shows what stands at each place.
    await open();
    assert.deepEqual([await lines(), await button()], [['', '', ''], 'Add']);
    await place('footer');
    assert.deepEqual([await lines(), await button()], [['Draft 3', '', ''], 'Replace']);
    await place('header');
    assert.deepEqual(await lines(), ['', '', '']);
    await fill(view, '.pe-dialog [aria-label="Centre"]', 'Top');
    await place('footer');
    assert.deepEqual([await lines(), await button()], [['', 'Top', ''], 'Replace']);
    await place('header');
    assert.deepEqual([await lines(), await button()], [['', 'Top', ''], 'Add']);
  }));

  test('F22 document properties: seen, changed, saved, undone', edited('props.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    const open = async () => {
      await pageTool(view, 'More');
      await view.eval(() => [...document.querySelectorAll('.pe-menu [role="menuitem"]')].find((b) => b.textContent.includes('properties')).click());
      await view.page.waitForSelector('.pe-dialog');
    };
    const values = () => view.eval(() => [...document.querySelectorAll('.pe-dialog input')].map((i) => i.value));
    await openPages(view);
    await open();
    assert.deepEqual(await values(), Object.values(host.engine.model().properties));
    await okay(view);
    assert.equal(host.ops.length, 0, 'nothing changed');
    await open();
    await fill(view, '.pe-dialog [aria-label="Title"]', ' Yearly report ');
    await fill(view, '.pe-dialog [aria-label="Author"]', 'ஆஷா');
    await view.page.keyboard.press('Enter');
    await sent(view, 1);
    assert.deepEqual(host.ops, [{ kind: 'setProperties', title: 'Yearly report', author: 'ஆஷா' }]);
    await reopened(host);
    await open();
    assert.deepEqual((await values()).slice(0, 2), ['Yearly report', 'ஆஷா']);
    await view.page.keyboard.press('Escape');
    await undoAll(view, host, before);
    await open();
    assert.deepEqual(await values(), ['', '', '', '']);
  }));

  test('F22 document properties: a file with errors in them can be edited, only this menu entry is off', edited('broken-info.pdf', {}, async (view, host) => {
    await openPages(view);
    await pageTool(view, 'More');
    const [off, why] = await view.eval(() => { const b = [...document.querySelectorAll('.pe-menu [role="menuitem"]')].find((x) => x.textContent.includes('properties')); return [b.disabled || b.getAttribute('aria-disabled') === 'true', b.title]; });
    assert.equal(off, true);
    assert.match(why, /properties of this PDF have errors/);
    await view.page.keyboard.press('Escape');
    await view.page.focus('.pdf-container');
    await press(view, 'n');
    await view.page.keyboard.press('Enter');
    await view.page.waitForSelector('.pe-note');
    await view.page.keyboard.type('works');
    await view.page.keyboard.press('Escape');
    await sent(view, 1);
    assert.equal(newOnes(host)[0].text, 'works');
  }, () => Buffer.from(F.write(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [4 0 R 5 0 R] /Count 2 /MediaBox [0 0 612 792] >>', '<< /Title (Old) >>', ...Array(2).fill('<< /Type /Page /Parent 2 0 R >>')], { trailer: '/Info 3 0 R' }).toString('latin1').replace('(Old) >>', '(Old) <<'), 'latin1')));

  test('a new note has the name of its writer: proposed, changed, kept for the next one, changed after an Auto Save too', edited('name.pdf', {}, async (view, host) => {
    const note = async (words, name, save) => {
      await view.page.focus('.pdf-container');
      await press(view, 'n');
      await view.page.keyboard.press('Enter');
      await view.page.waitForSelector('.pe-note');
      const proposed = await view.eval(() => document.querySelector('.pe-note [aria-label="Your name"]').value);
      await view.page.keyboard.type(words);
      if (save) {
        await view.push({ type: 'flushRequest', id: 7 });
        await view.settle();
        assert.equal(newOnes(host).at(-1).text, words);
      }
      if (name) {
        await view.page.keyboard.press('Tab');
        await view.page.keyboard.down('Control');
        await view.page.keyboard.press('a');
        await view.page.keyboard.up('Control');
        await view.page.keyboard.type(name);
      }
      const n = host.ops.length;
      await view.eval(() => [...document.querySelectorAll('.pe-note button')].find((b) => b.textContent === 'Done').click());
      await view.page.waitForFunction(() => !document.querySelector('.pe-note'));
      if (!save || name) await view.page.waitForFunction((k) => window.__posted.filter((m) => m.type === 'edit').length > k, {}, n);
      await drawn(view);
      return proposed;
    };
    const { author } = host.engine.model();
    assert.equal(await note('one'), author);
    await note('two', 'Boss');
    assert.equal(await note('three', 'Asha', true), 'Boss');
    assert.deepEqual(newOnes(host).map((a) => [a.text, a.author]), [['one', author || undefined], ['two', 'Boss'], ['three', 'Asha']]);
    // An old note: its name is shown, there is no field for it.
    const three = newOnes(host).find((a) => a.text === 'three');
    await view.page.focus(`.pe-annot[data-id="${three.id}"]`);
    await view.page.keyboard.press('Enter');
    await view.page.keyboard.press('Enter');
    await view.page.waitForSelector('.pe-note');
    assert.equal(await view.eval(() => document.querySelector('.pe-note [aria-label="Your name"]')), null);
    assert.match(await text(view, '.pe-note-about'), /Asha/);
  }));

  test('F22 document properties: a value of several lines stays as it is when another one is changed', edited('lines.pdf', {}, async (view, host) => {
    await openPages(view);
    await pageTool(view, 'More');
    await view.eval(() => [...document.querySelectorAll('.pe-menu [role="menuitem"]')].find((b) => b.textContent.includes('properties')).click());
    await view.page.waitForSelector('.pe-dialog');
    await fill(view, '.pe-dialog [aria-label="Title"]', 'New');
    await okay(view);
    await sent(view, 1);
    assert.deepEqual(host.ops, [{ kind: 'setProperties', title: 'New' }]);
    assert.equal(host.engine.model().properties.subject, 'one\ntwo');
  }, () => F.write(['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [4 0 R 5 0 R 6 0 R 7 0 R 8 0 R] /Count 5 /MediaBox [0 0 300 400] >>', '<< /Title (Old) /Subject (one\\ntwo) >>', ...Array(5).fill('<< /Type /Page /Parent 2 0 R >>')], { trailer: '/Info 3 0 R' })));

  test('F18 crop: with a box on the page and with numbers; what is hidden is said; the whole page again; undo', edited('crop.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    await view.page.focus('.pdf-container');
    await press(view, 'c');
    await drag(view, [60, 760], [500, 400]);
    await view.page.waitForSelector('.pe-dialog');
    assert.match(await text(view, '.pe-dialog'), /only hides.*stays in the file/s);
    await okay(view);
    await view.page.waitForFunction(() => window.__posted.some((m) => m.type === 'edit'));
    await drawn(view);
    near(host.engine.model().pages[0].box, [60, 400, 500, 760]);
    // The page is drawn cropped, and the overlay stands on it: a field in the cut part is gone, the others can be used.
    const size = await view.eval(() => { const p = document.querySelector('.pdfViewer .page').getBoundingClientRect(); const o = document.querySelector('.pe-page').getBoundingClientRect(); return [p.width / p.height, o.width / o.height]; });
    near(size, [440 / 360, 440 / 360], 0.05);
    await view.page.click(`${field(host, 'agree').sel} input`);
    await drawn(view);
    assert.equal(field(host, 'agree').value, 'Yes');
    await openPages(view);
    await thumb(view, 1);
    await pageTool(view, 'More');
    await view.eval(() => [...document.querySelectorAll('.pe-menu [role="menuitem"]')].find((b) => b.textContent.includes('whole page')).click());
    await drawn(view);
    assert.deepEqual(host.engine.model().pages[0].box, [0, 0, 612, 792]);
    await pageTool(view, 'More');
    await view.eval(() => [...document.querySelectorAll('.pe-menu [role="menuitem"]')].find((b) => b.textContent.includes('Crop')).click());
    await view.page.waitForSelector('.pe-dialog');
    await fill(view, '.pe-dialog [aria-label="Top, millimetres"]', '25.4');
    await fill(view, '.pe-dialog [aria-label="Pages"]', '1-2');
    await okay(view);
    await drawn(view);
    near(host.engine.model().pages[1].box, [0, 0, 612, 720], 0.5);
    await reopened(host);
    await undoAll(view, host, before);
  }));

  test('F18 crop: a page with large units keeps what the box holds, and the margins are millimetres of the paper', edited('large.pdf', {}, async (view, host) => {
    await view.page.focus('.pdf-container');
    await press(view, 'c');
    await drag(view, [61.2, 712.8], [550.8, 79.2]); // a tenth from each side
    await view.page.waitForSelector('.pe-dialog');
    assert.equal(await view.eval(() => document.querySelector('.pe-dialog [aria-label="Left, millimetres"]').value), '21.2');
    await okay(view);
    await sent(view, 1);
    near(host.engine.model().pages[0].box, [30, 40, 270, 360]);
    await reopened(host);
  }, () => F.plain({ page: '/UserUnit 2' })));

  test('F19 make fields: text, check box, dropdown, signature; fill in, move, resize, change, delete; undo', edited('make.pdf', {}, async (view, host) => {
    const before = await host.bytes();
    const { page } = view;
    const own = () => host.engine.model().contents.flatMap((c) => c.fields).filter((f) => f.own);
    await choose(view, 'Make form fields', 'Text field');
    await drag(view, [300, 340], [460, 316]);
    await page.waitForSelector('.pe-dialog');
    await fill(view, '.pe-dialog [aria-label="Name"]', 'name');
    await okay(view);
    assert.match(await text(view, '.pe-dialog-error'), /already/);
    await fill(view, '.pe-dialog [aria-label="Name"]', 'City');
    await okay(view);
    await sent(view, 1);
    assert.deepEqual(own().map((f) => [f.name, f.type]), [['City', 'text']]);
    near(own()[0].boxes[0].rect, [300, 316, 460, 340]);
    await page.waitForSelector('.pe-annot-field[aria-pressed="true"]');
    // Move with the mouse and the keys.
    await drag(view, [380, 328], [380, 278]);
    await sent(view, 2);
    near(own()[0].boxes[0].rect, [300, 266, 460, 290]);
    await press(view, 'ArrowRight');
    await sent(view, 3);
    near(own()[0].boxes[0].rect, [301, 266, 461, 290], 1);
    const handle = await view.eval(() => { const r = document.querySelector('.pe-handle-se').getBoundingClientRect(); return [r.left + 5, r.top + 5]; });
    await page.mouse.move(...handle);
    await page.mouse.down();
    await page.mouse.move(handle[0] + 40, handle[1] + 10, { steps: 4 });
    await page.mouse.up();
    await sent(view, 4);
    assert.ok(own()[0].boxes[0].rect[2] > 480);
    // The other kinds: a click, and without a mouse.
    await choose(view, 'Make form fields', 'Check box');
    await click(view, 300, 220);
    await page.waitForSelector('.pe-dialog');
    await okay(view);
    await sent(view, 5);
    await choose(view, 'Make form fields', 'Dropdown');
    await click(view, 380, 180);
    await page.waitForSelector('.pe-dialog');
    await okay(view);
    assert.match(await text(view, '.pe-dialog-error'), /at least one/);
    await page.focus('.pe-dialog textarea');
    await page.keyboard.type('Tea');
    await press(view, 'Enter');
    await page.keyboard.type('Coffee');
    await okay(view);
    await sent(view, 6);
    await choose(view, 'Make form fields', 'signature');
    await page.focus('.pdf-container');
    await press(view, 'Enter');
    await page.waitForSelector('.pe-dialog');
    assert.match(await text(view, '.pe-dialog'), /cannot sign/);
    await okay(view);
    await sent(view, 7);
    assert.deepEqual(own().map((f) => f.type), ['text', 'check', 'combo', 'signature']);
    // Fill them in.
    await page.focus('.pdf-container');
    await press(view, 'Escape');
    assert.equal(await view.eval(() => document.querySelectorAll('.pe-annot-field').length), 0);
    await page.click(`${field(host, 'City').sel} input`);
    await page.keyboard.type('சென்னை');
    await press(view, 'Tab');
    await sent(view, 8);
    await page.click(`${field(host, 'Check 1').sel} input`);
    await page.select(`${field(host, 'Choice 1').sel} select`, 'Coffee');
    await sent(view, 10);
    assert.deepEqual(own().map((f) => f.value).slice(0, 3), ['சென்னை', 'Yes', 'Coffee']);
    await reopened(host);
    // Change: only fields made here are offered.
    await choose(view, 'Make form fields', 'Move or change');
    assert.equal(await view.eval(() => document.querySelectorAll('.pe-annot-field').length), 4);
    await page.focus(`.pe-annot[data-id="${own()[0].id}"]`);
    await press(view, 'Enter');
    await press(view, 'Enter');
    await page.waitForSelector('.pe-dialog');
    await fill(view, '.pe-dialog [aria-label="Name"]', 'Town');
    await page.click('.pe-dialog .pe-check:last-child input');
    await okay(view);
    await sent(view, 11);
    assert.deepEqual([own()[0].name, own()[0].multiline, own()[0].value], ['Town', true, 'சென்னை']);
    await page.focus('.pdf-container');
    await press(view, 'Delete');
    await sent(view, 12);
    assert.equal(own().length, 3);
    await reopened(host);
    await undoAll(view, host, before);
  }));

  test('F15 to F19 fit in a narrow window; every button has a name and a tooltip', edited('narrow.pdf', { width: 360, height: 700 }, async (view, host) => {
    const wide = () => view.eval(() => [...document.querySelectorAll('.pe-dialog, .pe-dialog *, .pe-comments:not([hidden]) *, .pdf-sidebar:not([hidden]) *')].filter((el) => { const r = el.getBoundingClientRect(); return r.width && (r.left < -0.5 || r.right > innerWidth + 0.5); }).length);
    for (const item of ['Text field', 'Dropdown', 'signature']) {
      await choose(view, 'Make form fields', item);
      await view.page.focus('.pdf-container');
      await press(view, 'Enter');
      await view.page.waitForSelector('.pe-dialog');
      assert.equal(await wide(), 0, item);
      await press(view, 'Escape');
    }
    await view.page.focus('.pdf-container');
    await press(view, 'Escape');
    await press(view, 'c');
    await view.page.focus('.pdf-container');
    await press(view, 'Enter');
    await view.page.waitForSelector('.pe-dialog');
    assert.equal(await wide(), 0, 'crop');
    await press(view, 'Escape');
    await tool(view, 'Comments');
    assert.equal(await wide(), 0, 'comments');
    await view.eval(() => document.querySelector('.pdf-toolbar [aria-label="Outline"]').click());
    assert.equal(await view.eval(() => document.querySelector('.pe-comments').hidden), true, 'one panel at a time');
    assert.equal(await wide(), 0, 'bookmarks');
    assert.equal(await view.eval(() => [...document.querySelectorAll('.pe-tools button, .pe-marks button, .pe-comments button')].filter((b) => !b.getAttribute('aria-label') || (!b.title && !b.dataset.go)).length), 0);
    assert.equal(host.ops.length, 0);
  }));

  test('back to Preview: the page shows the changes, at the same place', edited('back.pdf', {}, async (view, host) => {
    await tool(view, 'Add text');
    await click(view, 300, 380);
    await view.page.keyboard.type('Kept');
    await view.page.click('.pdf-modes [data-label="Preview"]');
    await view.page.waitForFunction(() => !document.querySelector('.pe-layer'));
    assert.equal(newOnes(host)[0].text, 'Kept');
    await view.page.waitForFunction(() => window.__fsIdle() && document.querySelector('.pdfViewer .page[data-loaded="true"]'));
    const [box] = newOnes(host);
    await view.page.waitForFunction(() => document.querySelector('.pdfViewer .page canvas'));
    const c = await pixel(view, (box.rect[0] + box.rect[2]) / 2, (box.rect[1] + box.rect[3]) / 2, 30, 10);
    assert.ok(c[0] < 250, `text is drawn: ${c}`);
  }));
});
