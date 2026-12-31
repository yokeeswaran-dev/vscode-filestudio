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
const giveFile = async (view, name, bytes, act) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'fs-pdf-'));
  try {
    fs.writeFileSync(path.join(dir, name), bytes);
    const [chooser] = await Promise.all([view.page.waitForFileChooser(), act()]);
    await chooser.accept([path.join(dir, name)]);
    await view.settle();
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
    for (const [name, item] of [['Add shape', 'Arrow'], ['Add stamp', 'Own text']]) {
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
